import requests, keyring, json, sys, os, pandas as pd, traceback
from tkinter import filedialog
from datetime import datetime

wd = os.path.dirname(os.path.realpath(__file__))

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

#Devolver diccionario con variables del código
def GetConfig(dirConfig):
    
    with open(dirConfig,"r", encoding="utf-8") as configTXT:
        lineas = [_.split(":") for _ in configTXT.read().split("\n") if "#" not in _ and _ != ""]
        configDict = {}

        for items in lineas:
            
            llave = items[0].replace(" ","").replace("\t","")
            valor = ":".join(items[1:]).replace(" ","").replace("\t","")
            
            try:
                configDict[llave] = int(valor)
            except ValueError:
                configDict[llave] = valor

            if "true" in str(valor).lower() or "verdadero" in str(valor).lower():
                configDict[llave] = True
            
            if "false" in str(valor).lower() or "falso" in str(valor).lower():
                configDict[llave] = False 

    return configDict