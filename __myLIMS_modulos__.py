import requests, keyring, json, sys, os, pandas as pd, traceback, re
from __mylims_class__.py import *

from win11toast import notify
from tkinter import filedialog
from datetime import datetime
from time import sleep
from time import time
from git import Repo

wd = os.path.dirname(os.path.realpath(__file__))
file_name = os.path.basename(__file__)

tags = sorted(Repo(wd).tags, key=lambda t: t.commit.committed_datetime)
version_actual = tags[-1].name if tags else None

#Excepciones para interrupción
class ExcepcionDeMuestra(Exception):
    pass

class ExcepcionDeCarga(Exception):
    pass

class ExcepcionArchivo(Exception):
    pass

class ExcepcionDeCodigo(Exception):
    pass

def FormatoExcepcion(e):
    return f'{traceback.format_exc()}__________________\nExcepción:\t{sys.exc_info()[0]}\nMensaje:\t{e}\nInfo:\t\t{e.__traceback__}\n__________________\n'


def MensajeInicial(filename, funcion_log=None, funcion_print=print, config=None):

    funcion_print(f'-------------------------\n'+
                  f'Programa {filename} - Versión: {version_actual} - venv: {sys.prefix != sys.base_prefix}\n'+
                  f'Versión Python: {sys.version}\n'+
                  f"Fecha Actual: {datetime.now().strftime('%a %d/%m %H:%M:%S')}\n"+
                #   f"Fecha Actual: {datetime.now().strftime('%a %-d de %B %H:%M:%S')}\n"+
                #   f'Dirección Objetivo para myLIMS: {init_url}\n'+
                  f'-------------------------\n')
    
    if funcion_log != None and config != None:
        funcion_log(f"Config:\n{'\n'.join(f'- {x}: {y}' for x,y in config.items())}"+
                    f'-------------------------\n')

    sleep(3)

def api_get(endpoint, APIdomain, token):
    #Enviar solicitud GET a la API
    out = requests.get(APIdomain+endpoint, 
                    headers = {
                        "Content-Type": "application/json",
                        "x-access-key": token
                    })
    return out

def api_post(endpoint, body, APIdomain, token, funcion_print=print):
    out = requests.post(
        APIdomain + endpoint,
        headers={
            "Content-Type": "application/json",
            "x-access-key": token
        },
        data=body
    )
    if funcion_print != None:
        funcion_print(body)
        
    return out

def FormatoDF(muestras, grupo_analisis, formato_columnas, paisActual):
    sample_records = []
    for muestra in muestras:

        info_records = [
            SampleInfoInsert(),
            SampleInfoInsert(),
        ]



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
def process_practicante(df,maestro_dict):
    records = []
    # input(df.columns)
    for _, row in df.iterrows():
        try:
            record = {
                "PK": str(row["N.°"]),
                "Identification": str(row["Identificación de muestra"]),
                "ControlIdentification": None,
                "TakenDateTime": None,
                "SampleTypeId": row["Matriz"],
                "ServiceCenterId": 25, # MTY
                "CollectionPointId": None,
                "PriceListId": 107, # MTY
                "ConclusionTime": None,
                "ConclusionTimeFixed": False,
                "AccountId": row["Empresa"],
                "RelatedAccountId": parse_account(row["Cuenta relacionada"]),
                "SampleReasonId": parse_account(row["Motivo"]),#"N/A" if not str(row["Motivo"]).isdigit() else (None if int(row["Motivo"]) == 0 else int(row["Motivo"])),
                "ReferenceKey": None,
                "SyncPortal": True,
                "Latitude": None,
                "Altitude": None,
                "Longitude": None,
                "groupId": None,
                "UpdateTermAndPrice": True,
                "Infos": [
                    # Cliente solicitante
                    {"InfoId": 14596, # MTY
                    "DisplayValue": "N/A" if row["Cliente solicitante"] == "N-A" else row["Cliente solicitante"], 
                    "Attribute": 0, "InfoGroupId": 102}, # SCL:"Atribute None" MTY: None

                    # Lugar de Muestreo
                    {"InfoId": 11268, 
                    "DisplayValue": "N/A" if row["Lugar de muestreo"] == "N-A" else row["Lugar de muestreo"], 
                    "Attribute": None, "InfoGroupId": 2},

                    # Punto de muestreo
                    {"InfoId": 11269, 
                    "DisplayValue": "N/A" if row["Punto de muestreo"] == "N-A" else row["Punto de muestreo"], 
                    "Attribute": None, "InfoGroupId": 2},

                    # Dirección de muestreo
                    {"InfoId": 11270, 
                    "DisplayValue": "N/A" if row["Dirección de muestreo"] == "N-A" else row["Dirección de muestreo"], 
                    "Attribute": None, "InfoGroupId": 2},

                    # Estado
                    {"InfoId": 14569, 
                    "DisplayValue": None if row["Estado"] == "N-A" else row["Estado"], 
                    "Attribute": None, "InfoGroupId": 2},

                    # Municipio
                    {"InfoId": 14570, 
                    "DisplayValue": None if row["Municipio"] == "Pendiente" else row["Municipio"], 
                    "Attribute": None, "InfoGroupId": 2},

                    # Formato informe Siralab
                    {"InfoId": 14566, 
                    "DisplayValue": "N/A" if row["Siralab"] == "N-A" or row["Siralab"] == "" else row["Siralab"], 
                    "Attribute": None, "InfoGroupId": 102}, #Vacio?

                    # Instrumento ambiental
                    # {"InfoId": 13097,  
                    # "DisplayValue": "N/A" if row["Instrumento ambiental"] == "N-A" else row["Instrumento ambiental"], 
                    # "Attribute": None, "InfoGroupId": 2},

                    #
                    {"InfoId": 13145, 
                    "DisplayValue": "N/A" if row["Tipo de muestreo"] == "N-A" else row["Tipo de muestreo"], 
                    "Attribute": None, "InfoGroupId": 2},

                    #
                    {"InfoId": 13609, 
                    "DisplayValue": "N/A" if row["Consultora?"] == "N-A" else row["Consultora?"], 
                    "Attribute": 2, "InfoGroupId": 102},

                    #
                    {"InfoId": 11044, 
                    "DisplayValue": "" if row["Coordenadas"] == "N-A" else row["Coordenadas"], 
                    "Attribute": 0, "InfoGroupId": 2},

                    # Responsabilidad de Muestreo
                    {"InfoId": 474, 
                    "DisplayValue": None if row["Resp Muestreo"] == "N-A" else row["Resp Muestreo"], 
                    "Attribute": 0, "InfoGroupId": 102}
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
    input(df.columns)
    for _, row in df.iterrows():
        # sample_id = str(row["ID muestra"])  # Ensure sample_id is string
        sample_id = str(row["N.°"])  # Ensure sample_id is string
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

#Devolver diccionario con variables del código
def GetConfig(dirConfig):
    
    with open(dirConfig,"r", encoding="utf-8") as configTXT:
        lineas = [_.split(":") for _ in configTXT.read().split("\n") if "#" not in _ and _ != ""]
        configDict = {}

        for items in lineas:
            
            llave = items[0].replace(" ","").replace("\t","")

            valor = re.sub(r'^[ \t]+', '', ":".join(items[1:]))
            
            try:
                configDict[llave] = int(valor)
            except ValueError:
                configDict[llave] = valor

            if str(valor).lower() in ("true", "verdadero"):
                configDict[llave] = True

            if str(valor).lower() in ("false", "falso"):
                configDict[llave] = False

    return configDict