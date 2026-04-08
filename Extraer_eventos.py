import win32com.client
import os
import re
import yaml
import csv
from calendar import monthrange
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

#start_date=datetime(AnoFiltro,MesFiltro,1,0,0) + timedelta(days=-1)
#end_date=datetime(AnoFiltro,MesFiltro+1,1,23,59)+timedelta(days=-1)

start_date=datetime(AnoFiltro,MesFiltro,1,0,0) + timedelta(days=-1)
last_day=monthrange(AnoFiltro,MesFiltro)[1]
end_date=datetime(AnoFiltro,MesFiltro,last_day,23,59)


start_date_str=start_date.strftime("%m/%d/%Y %H:%M")
end_date_str=end_date.strftime("%m/%d/%Y %H:%M")

# Build date filter for Restrict (in UTC format mm/dd/yyyy hh:mm)
#filter_query = f"[ReceivedTime] >= '{start_date} 00:00' AND [ReceivedTime] <= '{end_date} 23:59'"
filter_query = f"[ReceivedTime] >= '{start_date_str}' AND [ReceivedTime] <= '{end_date_str}'"
print(f"filtro: {filter_query}")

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

# Diagnóstico: ver el mensaje más reciente disponible sin filtro
try:
    print("Buzón apuntado:", shared_inbox.Parent.Store.DisplayName)
    print("Total ítems en Inbox (sesión actual):", shared_inbox.Items.Count)
    diag_items = shared_inbox.Items
    diag_items.Sort("[ReceivedTime]", True)
    diag_newest = diag_items.GetFirst()
    print("Más reciente en Inbox (sin filtro):", getattr(diag_newest, "ReceivedTime", None), "|", getattr(diag_newest, "Subject", ""))
except Exception as e:
    print("No fue posible obtener diagnóstico de Inbox:", e)


# Apply filter
#olMailItem=43
#filtered_items = [item for item in shared_inbox.Items if item.Class == olMailItem and start_date<=item.ReceivedTime.replace(tzinfo=None) <= end_date]
target_folder = shared_inbox.Folders["Programación PID"]
items = target_folder.Items
items.Sort("[ReceivedTime]", True)
filtered_items = items.Restrict(filter_query)
print (f'{len(filtered_items)} en filtro de fechas')

count=0

# Loop through emails
for item in filtered_items:
#    print(item.Subject.lower())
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


        #Se carga el modelo clasificador
        modelo = joblib.load("modelo_clasificador.pkl")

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
#                print (line)
                if len(line.split())>=1:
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
