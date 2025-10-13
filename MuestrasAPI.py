"""

"""
import requests, keyring, json, sys, os
from __myLIMS_class__ import *
import pandas as pd
from tkinter import filedialog
from datetime import datetime

version_actual = "0.01"

wd = os.path.dirname(os.path.realpath(__file__))
fecha = datetime.now().strftime('%Y_%m_%d-%H_%M')

api_url = "https://hidrolab.mylimsweb.cloud/api/v2/"
token = keyring.get_password('mylims_app', 'secret7')

file_path = os.path.join(wd,"Base de datos implementación ADL.xlsx")
nombreLOG = os.path.join(wd,"log", f"reporte_{fecha}" )

if not os.path.exists(file_path):
    print("Archivo Excel no encontrado, seleccionar...")
    file_path = filedialog.askopenfilename(
        title="Selecciona el archivo excel 'Base de datos'",
        initialdir=wd,
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )
    
    if not file_path:  # si el usuario cierra sin seleccionar
        input("No se seleccionó ningún archivo. Enter para salir...")
        exit(1)
        
    # input("EL archivo \"Base de datos implementación ADL.xlsx\" no existe en el directorio actual. Enter para salir...")
    # exit(1)

if not token:
    input("No se encontro token de API. Enter para cerrar...")
    exit(1)

if not os.path.isdir( os.path.join(wd,"log") ): os.mkdir(os.path.join(wd,"log"))

def eprint(string="", end="\n"):
    utf = str(string).replace("á","a").replace("é","e").replace("í","i").replace("ó","o").replace("ú","u")
    print(f"\n{datetime.now().strftime(f'[%H:%M:%S] [{version_actual}]')}\n"+utf, end=end, file=sys.stderr)
    print(string, end=end)

def logprint(string="", end="\n"):
    utf = str(string).replace("á","a").replace("é","e").replace("í","i").replace("ó","o").replace("ú","u")
    print(f"\n{datetime.now().strftime(f'[%H:%M:%S] [{version_actual}] [log]')}\n"+utf, end=end, file=sys.stderr)

log_file = open(nombreLOG+".txt", "a")
sys.stderr = log_file

def slog():
    print(f"\n{datetime.now().strftime(f'[%H:%M:%S] [LOG RECARGADO] [log]')}", file=sys.stderr)
    global log_file
    log_file.flush()
    log_file.close()
    log_file = open(nombreLOG+".txt", "a")
    sys.stderr = log_file

eprint("[Leyendo Excel]")


try:
    practicante_df = pd.read_excel(file_path, sheet_name='Muestras')
    analisis_df = pd.read_excel(file_path, sheet_name='Análisis')
    maestro_df = pd.read_excel(file_path, sheet_name='Maestro Tabla comparativa')
    
except ValueError as e:
    input(e)
    exit(1)

eprint("[Procesando Datos]")

maestro_dict = dict(zip(maestro_df['Valor'], maestro_df['Id']))

def parse_account(value):
    if pd.isna(value):
        return None
    if isinstance(value, str) and value.strip().isalpha():
        return "N/A"
    if isinstance(value, (int, float)) and value == 0:
        return None
    try:
        return int(value)
    except ValueError:
        return "N/A"

# Function to process Practicante sheet and extract main information
def process_practicante(df):
    records = []
    for _, row in df.iterrows():
        try:
            record = {
                "PK": str(row["ID de muestra"]),
                "Identification": str(row["Identificación de muestra"]),
                "ControlIdentification": None,
                "TakenDateTime": None,
                "SampleTypeId": row["Matriz"],
                "ServiceCenterId": 20,
                "CollectionPointId": None,
                "PriceListId": 51,
                "ConclusionTime": None,
                "ConclusionTimeFixed": False,
                "AccountId": row["Empresa"],
                "RelatedAccountId": parse_account(row["Cuenta Relacionada"]),
                "SampleReasonId": parse_account(row["Motivo"]),#"N/A" if not str(row["Motivo"]).isdigit() else (None if int(row["Motivo"]) == 0 else int(row["Motivo"])),
                "ReferenceKey": None,
                "SyncPortal": True,
                "Latitude": None,
                "Altitude": None,
                "Longitude": None,
                "groupId": None,
                "UpdateTermAndPrice": True,
                "Infos": [
                    #{"InfoId": 13139, "DisplayValue": None , "Attribute": None, "InfoGroupId": 102},
                    {"InfoId": 13139, 
                    "DisplayValue": "N/A" if row["Cliente solicitante (en caso de ser consultora)"] == "N-A" else row["Cliente solicitante (en caso de ser consultora)"], 
                    "Attribute": None, "InfoGroupId": 102},

                    {"InfoId": 11268, 
                    "DisplayValue": "N/A" if row["Lugar de Muestreo"] == "N-A" else row["Lugar de muestreo"], 
                    "Attribute": None, "InfoGroupId": 2},

                    {"InfoId": 11269, 
                    "DisplayValue": "N/A" if row["Punto de muestreo"] == "N-A" else row["Punto de muestreo"], 
                    "Attribute": None, "InfoGroupId": 2},

                    {"InfoId": 11270, 
                    "DisplayValue": "N/A" if row["Dirección de muestreo"] == "N-A" else row["Dirección de muestreo"], 
                    "Attribute": None, "InfoGroupId": 2},

                    {"InfoId": 13098, 
                    "DisplayValue": "N/A" if row["Proyecto"] == "N-A" else row["Proyecto"], 
                    "Attribute": None, "InfoGroupId": 2},

                    {"InfoId": 11262, 
                    "DisplayValue": None if row["Región"] == "Pendiente" else row["Región"], 
                    "Attribute": None, "InfoGroupId": 2},

                    {"InfoId": 11209, 
                    "DisplayValue": None if row["Comuna"] == "Pendiente" else row["Comuna"], 
                    "Attribute": None, "InfoGroupId": 2},

                    {"InfoId": 11263, 
                    "DisplayValue": "N/A" if row["ETFA"] == "N-A" else row["ETFA"], 
                    "Attribute": 2, "InfoGroupId": 102},

                    {"InfoId": 13097, 
                    "DisplayValue": "N/A" if row["Instrumento ambiental"] == "N-A" else row["Instrumento ambiental"], 
                    "Attribute": None, "InfoGroupId": 2},

                    {"InfoId": 13145, 
                    "DisplayValue": "N/A" if row["Tipo de muestreo"] == "N-A" else row["Tipo de muestreo"], 
                    "Attribute": None, "InfoGroupId": 2},

                    {"InfoId": 13609, 
                    "DisplayValue": "N/A" if row["Consultora?"] == "N-A" else row["Consultora?"], 
                    "Attribute": 2, "InfoGroupId": 102},

                    {"InfoId": 11044, 
                    "DisplayValue": None if row["Coordenadas"] == "N-A" else row["Coordenadas"], 
                    "Attribute": 0, "InfoGroupId": 2},

                    {"InfoId": 474, 
                    "DisplayValue": None if row["Resp Muestreo"] == "N-A" else row["Resp Muestreo"], 
                    "Attribute": None, "InfoGroupId": 102}
                ],
                "Analyses": []
            }
            
            # Check if "Tabla Comparativa" column has a value and find corresponding Id in maestro_dict
            tabla_comparativa_value = row["Tabla comparativa"]
            if pd.notna(tabla_comparativa_value) and tabla_comparativa_value in maestro_dict:
                record["Specifications"] = [{"SpecificationId": maestro_dict[tabla_comparativa_value]}]
        
        except KeyError as e:
            input(f"Error en nombre de columna, {e} no encontrada")
            exit(1)

        records.append(record)
    return records
    
# Function to process Analisis sheet and extract analysis information
def process_analisis(df):
    analyses = {}
    for _, row in df.iterrows():
        sample_id = str(row["ID muestra"])  # Ensure sample_id is string
        analysis = {
            "MethodId": int(row["MetodoId"]) if not pd.isna(row["MetodoId"]) else None,
            "AnalysisGroupId": None if pd.isna(row["Id Grupo"]) or row["Id Grupo"] == 0 else int(row["Id Grupo"]),
            "InfoId": int(row["AnalisisId"]) if not pd.isna(row["AnalisisId"]) else None,
            "MeasurementUnitId": int(row["UMedidaId"]) if not pd.isna(row["UMedidaId"]) else None,
        }
        if sample_id not in analyses:
            analyses[sample_id] = []
        analyses[sample_id].append(analysis)
    return analyses

# Process the data
practicante_records = process_practicante(practicante_df)
analyses_data = process_analisis(analisis_df)

eprint("[Construyendo solicitudes]")
lista_solicitud = {}
lista_errores = []

# Combine the data and generate the output text files
for record in practicante_records:
    sample_id_str = record["PK"]  # Direct comparison using ID de muestra
    if sample_id_str in analyses_data:
        record["Analyses"] = analyses_data[sample_id_str]

    # Remove "PK" from the record before writing to the output
    del record["PK"]

    # Generate a separate output file for each sample ID
    
    lista_solicitud = lista_solicitud | {sample_id_str:json.dumps(record, indent=4, ensure_ascii=False)} 
    # lista_solicitud.append(json.dumps(record, indent=4, ensure_ascii=False))

eprint("[Creando muestras con API]")

def api_get(endpoint):
    #Enviar solicitud GET a la API
    out = requests.get(api_url+endpoint, 
                    headers = {
                        "Content-Type": "application/json",
                        "x-access-key": token
                    })
    return out

def api_post(endpoint, body):
    out = requests.post(
        api_url + endpoint,
        headers={
            "Content-Type": "application/json",
            "x-access-key": token
        },
        data=body
    )
    eprint(body)
    return out

total_lista = len(lista_solicitud)

df_salida = practicante_df.copy()

for n, (idx, solicitud) in enumerate(lista_solicitud.items(), start=1):
    eprint(f"{n}/{len(lista_solicitud)}")

    data_api = api_post("samples", body=solicitud)
    status = int(data_api.status_code)
    
    if status < 200 or status >= 300:
        eprint(f"Error muestra {idx} - estado API: {status}")
        lista_errores.append(data_api)
        n_muestra = "ERROR"
    else:
        n_muestra = int(data_api.json())
        eprint(f"[Muestra {n_muestra} creada ({status})]")

    # df_salida.loc[df_salida["ID de muestra"] == idx, "N° en Mylims"] = n_muestr    
    df_salida.loc[df_salida["ID de muestra"].astype(int) == int(idx), "N° en Mylims"] = n_muestra

df_salida.to_excel(os.path.join(wd, f"salida_{fecha}.xlsx"))

eprint("[Archivo Excel de salida creado]")
input("Enter para cerrar...")

if lista_errores:
    eprint(f"{len(lista_errores)}/{total_lista} errores")

    with open(os.path.join(wd, f"errores_{fecha}.txt"), "w", encoding="utf-8") as salida:
        for data in lista_errores:
            salida.write(f"Error código: {data.status_code}\n")
            salida.write(f"Cabecera:\n{data.headers}\n\n")
            salida.write(f"Contenido:\n{data.text}\n")

