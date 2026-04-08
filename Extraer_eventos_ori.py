import win32com.client
import os
import re
import yaml
import csv
from datetime import datetime, timedelta
import joblib 

# Define parameters
#subject_pattern = r"informa aspectos relevantes de programación intradiaria *"
#start_marker = "Eventos incorporados:"
#end_marker = "Resultados"

def strip_bullet_prefix(line):
    # Remove common bullet/enumeration patterns at the start of a line
    return re.sub(r"^\s*([0-9]+[\.\)]|[-•*])\s+", "", line)


#Año mes filtro correo
AnoFiltro=int(input('Ingrese año a revisar: '))
MesFiltro=int(input('Ingrese mes a revisar (ejemplo: 1 para enero): '))


formato_fecha="%d/%m/%Y"

start_date=datetime(AnoFiltro,MesFiltro,1,0,0) + timedelta(days=-1)
end_date=datetime(AnoFiltro,MesFiltro+1,1,23,59)+timedelta(days=-1)

"""
Usar filtro DASL (@SQL) con urn:schemas:httpmail:datereceived para evitar
dependencias regionales en el formato de fecha de Outlook.
Además, se agrega diagnóstico del mensaje más reciente disponible en Inbox.
"""


#start_date=(datetime.strptime(r'12/07/2025',formato_fecha)+timedelta(days=-1)).date()
#end_date=start_date+timedelta(days=2)

# Connect to Outlook
outlook = win32com.client.Dispatch("Outlook.Application")
namespace = outlook.GetNamespace("MAPI")

# Obtener la ruta del directorio donde está este archivo .py
base_dir = os.path.dirname(os.path.abspath(__file__))
config_path = os.path.join(base_dir, 'config.yaml')

    #leer archivo yaml
with open(config_path,'r',encoding='utf-8') as f:
    config= yaml.safe_load(f)

workpath_in=config['paths']['workpath_in']
workpath_out=config['paths']['workpath_out']

# Define parameters
subject_pattern = config['params']['subject_pattern']
pid_pattern=config['params']['pid_pattern']
start_marker = config['params']['start_marker']
end_marker = config['params']['end_marker']
mail= config['params']['mail']


# Access the shared mailbox
recipient = namespace.CreateRecipient(mail)  # <-- replace this
recipient.Resolve()
if not recipient.Resolved:
    raise Exception("Could not resolve shared mailbox.")

shared_inbox = namespace.GetSharedDefaultFolder(recipient, 6)  # 6 is the Inbox
#shared_inbox.Sort("[ReceivedTime]",True)
# Resultados almacenados
resultados = []

# Diagnóstico: ver el mensaje más nuevo disponible sin filtro
try:
    _diag_items = None
    _diag_items = outlook.GetNamespace("MAPI").GetSharedDefaultFolder(namespace.CreateRecipient(mail), 6).Items
    _diag_items.Sort("[ReceivedTime]", True)
    _diag_newest = _diag_items.GetFirst()
    print("Más reciente en Inbox (sin filtro):", getattr(_diag_newest, "ReceivedTime", None), "|", getattr(_diag_newest, "Subject", ""))
except Exception as _e:
    print("No fue posible obtener diagnóstico de Inbox:", _e)

# Filtro DASL con propiedad estándar httpmail
prop = '"urn:schemas:httpmail:datereceived"'
start_date_str = start_date.strftime("%Y-%m-%d %H:%M:%S")
end_date_str = end_date.strftime("%Y-%m-%d %H:%M:%S")
filter_query = (
    f"@SQL={prop} >= '{start_date_str}' AND {prop} <= '{end_date_str}'"
)
print(f"filtro DASL (httpmail): {filter_query}")

# Pre-filtro: correo entre fechas
items=shared_inbox.Items
items.Sort("[ReceivedTime]", True)
filtered_items = items.Restrict(filter_query)
print (f'{len(filtered_items)} en pre-filtro')
count=0

# Loop through emails
for item in filtered_items:
    #print(f'{item.ReceivedTime}  {item.subject.lower()}')
    if item.Class != 43:  # 43 means MailItem
        continue
    
    index=item.Subject.lower().find(subject_pattern)
    
    if index==-1:
        continue
    else:
        print(f"match en correo: {item.Subject}")
        
        #Genera nombre PID
        try:
            asunto=item.Subject
            fechapid=asunto[asunto.lower().find("intradiaria")+11:].strip()
            dia=int(fechapid.split()[0])
            vAno=fechapid.split()[4][0:4]
            mes=fechapid.split()[2]
        except:
            continue
        periodo=int(fechapid.split()[-1][0:2])
        try:
            mes_num=['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'].index(mes.lower())+1
        except:
            mes_num=mes
        mes_num=format(mes_num,'02')
        Pid=f'PID{vAno}{mes_num}{dia:02}_{periodo:02}'
        
        body = item.Body
        # Extract lines between markers
        lines = body.splitlines()
        capture = False
        extracted_lines = []

        for line in lines:
            line = strip_bullet_prefix(line) 
            if len(line)>1:
                if pid_pattern in line.lower().replace(",",""):
                    #print(line)
                    fechapid=line[line.lower().find("para el día")+11:].replace(",","").split()
                    dia=int(fechapid[0])
                    mes=fechapid[2]
                    vAno=fechapid[4]
                    periodo=fechapid[-1][:-1]

                    try:
                        mes_num=['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'].index(mes.lower())+1
                    except:
                        mes_num=mes
                    mes_num=format(mes_num,'02')
                    Pid=f'PID{vAno}{mes_num}{dia:02}_{periodo:02}'
                if start_marker in line.lower().split()[0]:
                    capture = True
                    count=count+1
                    #print ('inicio captura')
                    continue
                if end_marker in line.lower().split()[0]:
                    capture = False
                    #print('término captura')
                    break
                if capture and len(line)>1 and mes_num == format(MesFiltro,'02'):
                # if mes_num == format(MesFiltro,'02'):
                    modelo = joblib.load("modelo_clasificador.pkl")
                    line=line.strip()
                    categoria = modelo.predict([line])[0]
                    resultados.append({
                                    "PID":Pid,
                                    "Evento": line,
                                    "Categoria": categoria
                                    })
                    #print(f"PID: {Pid}")
                    #print(f"Evento: {line}")

#csv_output_path = f"{workpath_out}\\{año}{MesFiltro:02}_EventosPID.csv"
print(f"Identificados {count} correos")
ruta_salida = os.path.join(f'{workpath_out}\\EventosPID', f'{AnoFiltro}{MesFiltro:02}')

isExist = os.path.exists(ruta_salida)

if not isExist:
    # Create a new directory because it does not exist
    os.makedirs(ruta_salida)

def guardar_resultados_en_csv(resultados, ruta_salida_csv):
    with open(ruta_salida_csv, mode='w', newline='', encoding='utf-8-sig') as csvfile:
        fieldnames = ["PID","Evento","Categoria"]
        writer = csv.DictWriter(csvfile, fieldnames=fieldnames)
        
        writer.writeheader()  # Escribir encabezados
        for r in resultados:
            writer.writerow(r)

    print(f"Resultados guardados exitosamente en '{ruta_salida_csv}' ✅")


guardar_resultados_en_csv(resultados, os.path.join(ruta_salida,fr'{AnoFiltro}{MesFiltro:02}_EventosPID.csv'))

#
#with open(csv_output_path, mode='w', newline='', encoding='utf-8-sig') as csvfile:
#    fieldnames = ["PID","Evento"]
#    writer = csv.DictWriter(csvfile, fieldnames=fieldnames)
#    
#    writer.writeheader()  # Escribir encabezados
#    for r in resultados:
#        writer.writerow(r)

#print(f"\nResultados guardados exitosamente en '{csv_output_path}' ✅")
