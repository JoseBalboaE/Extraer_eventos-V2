import argparse
import datetime as dt
import os
import sys

import msal
import requests
import yaml


CONFIG_PATH = os.path.join(os.path.dirname(__file__), "config.yaml")


def load_mailbox(default=None):
    """Read mailbox from config.yaml if available."""
    try:
        with open(CONFIG_PATH, encoding="utf-8") as fh:
            cfg = yaml.safe_load(fh) or {}
        return cfg.get("params", {}).get("mail", default)
    except FileNotFoundError:
        return default
    except Exception as exc:  # Keep going even if config is not readable
        print(f"Warning: no se pudo leer config.yaml ({exc})")
        return default


def build_range(year: int, month: int):
    """Return ISO8601 window for the month in UTC suffix."""
    start = dt.datetime(year, month, 1)
    if month == 12:
        end = dt.datetime(year + 1, 1, 1) - dt.timedelta(seconds=1)
    else:
        end = dt.datetime(year, month + 1, 1) - dt.timedelta(seconds=1)
    return start.isoformat(timespec="seconds") + "Z", end.isoformat(timespec="seconds") + "Z"


def acquire_token(client_id: str, tenant_id: str, scopes):
    authority = f"https://login.microsoftonline.com/{tenant_id}"
    app = msal.PublicClientApplication(client_id, authority=authority)
    result = app.acquire_token_interactive(scopes=scopes, prompt="select_account")
    if "access_token" not in result:
        raise RuntimeError(f"No token: {result.get('error')} - {result.get('error_description')}")
    return result["access_token"]


def fetch_messages(token: str, mailbox: str, start_iso: str, end_iso: str, top: int):
    url = f"https://graph.microsoft.com/v1.0/users/{mailbox}/mailFolders/Inbox/messages"
    params = {
        "$filter": f"receivedDateTime ge {start_iso} and receivedDateTime le {end_iso}",
        "$orderby": "receivedDateTime desc",
        "$top": top,
        "$select": "receivedDateTime,subject,from",
    }
    resp = requests.get(url, headers={"Authorization": f"Bearer {token}"}, params=params, timeout=30)
    if resp.status_code >= 400:
        raise RuntimeError(f"Graph error {resp.status_code}: {resp.text}")
    data = resp.json()
    return data.get("value", []), data.get("@odata.nextLink")


def main():
    parser = argparse.ArgumentParser(description="Prueba rapida de lectura de Inbox via Microsoft Graph.")
    parser.add_argument("--client-id", default=os.environ.get("GRAPH_CLIENT_ID"), help="App (client) ID")
    parser.add_argument("--tenant-id", default=os.environ.get("GRAPH_TENANT_ID"), help="Tenant ID")
    parser.add_argument("--mailbox", default=os.environ.get("GRAPH_MAILBOX"), help="Buzon a consultar")
    parser.add_argument("--year", type=int, required=True, help="Ano a revisar, ej 2025")
    parser.add_argument("--month", type=int, required=True, help="Mes a revisar (1-12)")
    parser.add_argument("--top", type=int, default=10, help="Maximo de correos a listar")
    args = parser.parse_args()

    if not args.client_id or not args.tenant_id:
        parser.error("Falta client-id o tenant-id (usa argumentos o vars GRAPH_CLIENT_ID/GRAPH_TENANT_ID).")
    for name, value in (("client-id", args.client_id), ("tenant-id", args.tenant_id)):
        if isinstance(value, str) and "coloca" in value.lower():
            parser.error(f"Reemplaza el placeholder de {name} con el valor real (ahora: {value}).")

    mailbox = args.mailbox or load_mailbox()
    if not mailbox:
        parser.error("Falta mailbox (usa --mailbox, GRAPH_MAILBOX o params.mail en config.yaml).")

    if args.month < 1 or args.month > 12:
        parser.error("Mes fuera de rango (1-12).")

    start_iso, end_iso = build_range(args.year, args.month)
    scopes = ["Mail.Read", "Mail.Read.Shared"]
    print(f"Mailbox: {mailbox}")
    print(f"Ventana: {start_iso} .. {end_iso}")
    print(f"Scopes: {', '.join(scopes)}")

    token = acquire_token(args.client_id, args.tenant_id, scopes)
    messages, next_link = fetch_messages(token, mailbox, start_iso, end_iso, args.top)
    print(f"Mensajes devueltos: {len(messages)}")
    for msg in messages:
        sender = msg.get("from", {}).get("emailAddress", {}).get("address")
        print(f"- {msg.get('receivedDateTime')} | {sender} | {msg.get('subject')}")

    if next_link:
        print("Hay mas resultados (nextLink presente). Ajusta --top o pagina con Graph.")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print("Error en prueba Graph:", exc)
        sys.exit(1)
