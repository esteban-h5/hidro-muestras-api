import requests, json, sys, os, pandas as pd, traceback, re
from keyring import get_password as get
from typing import Type, TypeVar
from myLIMS_class import *

from openpyxl import load_workbook
from zipfile import BadZipFile
from tkinter import filedialog
from win11toast import notify
from datetime import datetime
from time import sleep
from time import time

###############

version_actual = "2.0.1"
fecha_version = "viernes 14 de noviembre 2025"

changelog = [
    "id de SampleReason motivo consultado en api",
]

###############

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
                    f'\n-------------------------\n')

    sleep(3)

def api_get(endpoint, APIdomain, token, model: Type[T]) -> T:
    
    response = requests.get(APIdomain+endpoint, 
                headers = {
                    "Content-Type": "application/json",
                    "x-access-key": token
                })
    
    response.raise_for_status()
    data = response.json()
    return model.model_validate(data)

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

def get_samplereason(identification: str, APIdomain, token, funcion_print=print) -> PageResult[SampleReasonBasic]:
    respuesta = api_get(f"samplereasons?$filter=Identification eq '{identification}' and Active eq true", APIdomain, token, PageResult[SampleReasonBasic])

    if respuesta.Count < 1:
        funcion_print(f"NO SE ENCONTRARON RESULTADOS PARA MOTIVO {identification}")
        empty_obj = SampleReasonBasic(**{f: None for f in SampleReasonBasic.model_fields})
        return empty_obj

    if respuesta.Count > 1:
        funcion_print(f"SE ENCONTRO MAS DE 1 RESULTADO\nSe encontro tambien: {' - '.join(_.Identification for _ in respuesta.Result[1:])}")

    return respuesta.Result[0]

def get_account(identification: str, APIdomain, token, funcion_print=print) -> PageResult[AccountDetail]:
    respuesta = api_get(f"Accounts?$filter=Identification eq '{identification}'", APIdomain, token, PageResult[AccountDetail])

    if respuesta.Count < 1:
        funcion_print(f"NO SE ENCONTRARON RESULTADOS PARA CUENTA {identification}")
        empty_obj = AccountDetail(**{f: None for f in AccountDetail.model_fields})
        return empty_obj

    if respuesta.Count > 1:
        funcion_print(f"SE ENCONTRO MAS DE 1 RESULTADO\nSe encontro tambien: {' - '.join(_.Identification for _ in respuesta.Result[1:])}")

    return respuesta.Result[0]

def get_sampletype(identification: str, APIdomain, token, funcion_print=print) -> PageResult[SampleTypeBasic]:
    respuesta = api_get(f"SampleTypes?$filter=Identification eq '{identification}'", APIdomain, token, PageResult[SampleTypeBasic])

    if respuesta.Count < 1:
        funcion_print(f"NO SE ENCONTRARON RESULTADOS PARA TIPO DE MUESTRA {identification}")
        empty_obj = SampleTypeBasic(**{f: None for f in SampleTypeBasic.model_fields})
        return empty_obj

    if respuesta.Count > 1:
        funcion_print(f"SE ENCONTRO MAS DE 1 RESULTADO\nSe encontro tambien: {' - '.join(_.Identification for _ in respuesta.Result[1:])}")

    return respuesta.Result[0]

def get_specification(identification: str, APIdomain, token, funcion_print=print) -> PageResult[SpecificationBasic]:
    respuesta = api_get(f"Specifications?$filter=Identification eq '{identification}' and Active eq true", APIdomain, token, PageResult[SampleTypeBasic])

    if respuesta.Count < 1:
        funcion_print(f"NO SE ENCONTRARON RESULTADOS PARA LA ESPECIFICACION {identification}")
        empty_obj = SpecificationBasic(**{f: None for f in SpecificationBasic.model_fields})
        return empty_obj

    if respuesta.Count > 1:
        funcion_print(f"SE ENCONTRO MAS DE 1 RESULTADO\nSe encontro tambien: {' - '.join(_.Identification for _ in respuesta.Result[1:])}")

    return respuesta.Result[0]


def FormatoDF(muestras, col_fmt, paisActual, getdomain, gettoken, funcion_print=print, funcion_log=print):
    sample_records = []

    ############################
    # Definir variables de paises
    ############################

    if paisActual == "colombia":
        centro_servicio = 24
        lista_precio = 106
        info_lista= lambda df: [

            SampleInfoInsert(DisplayValue=df[col_fmt["col-cliente_solicitante"]],
                InfoId=13139,Attribute=None,InfoGroupId=102),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-lugar_muestreo"]],
                InfoId=11268,Attribute=None,InfoGroupId=2),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-punto_muestreo"]],
                InfoId=11269,Attribute=None,InfoGroupId=2),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-direccion_muestreo"]],
                InfoId=11270,Attribute=None,InfoGroupId=2),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-proyecto"]],
                InfoId=13098,Attribute=None,InfoGroupId=2),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-departamento"]],
                InfoId=11262,Attribute=None,InfoGroupId=2),
                
            SampleInfoInsert(DisplayValue=df[col_fmt["col-ciudad"]],
                InfoId=11209,Attribute=None,InfoGroupId=2),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-instrumento_ambiental"]],
                InfoId=13097,Attribute=None,InfoGroupId=2),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-tipo_muestreo"]],
                InfoId=13145,Attribute=None,InfoGroupId=2),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-consultora"]],
                InfoId=13609,Attribute=2,InfoGroupId=102),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-coordenadas"]],
                InfoId=11044,Attribute=0,InfoGroupId=2),
                
            SampleInfoInsert(DisplayValue=df[col_fmt["col-resp_muestreo"]],
                InfoId=474,Attribute=None,InfoGroupId=102),
        ]

    
    if paisActual == "mexico":
        centro_servicio = 25
        lista_precio = 107
        info_lista= lambda df: [

            SampleInfoInsert(DisplayValue=df[col_fmt["col-cliente_solicitante"]],
                InfoId=14596,Attribute=0,InfoGroupId=102),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-lugar_muestreo"]],
                InfoId=11268,Attribute=None,InfoGroupId=2),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-punto_muestreo"]],
                InfoId=11269,Attribute=None,InfoGroupId=2),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-direccion_muestreo"]],
                InfoId=11270,Attribute=None,InfoGroupId=2),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-estado"]],
                InfoId=14569,Attribute=None,InfoGroupId=2),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-municipio"]],
                InfoId=14570,Attribute=None,InfoGroupId=2),
                
            SampleInfoInsert(DisplayValue=df[col_fmt["col-siralab"]],
                InfoId=14566,Attribute=None,InfoGroupId=102),

            # SampleInfoInsert(DisplayValue=df[col_fmt["col-instrumento_ambiental"]],
                # InfoId=13097,Attribute=None,InfoGroupId=2),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-tipo_muestreo"]],
                InfoId=13145,Attribute=None,InfoGroupId=2),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-consultora"]],
                InfoId=13609,Attribute=2,InfoGroupId=102),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-coordenadas"]],
                InfoId=11044,Attribute=0,InfoGroupId=2),
                
            SampleInfoInsert(DisplayValue=df[col_fmt["col-resp_muestreo"]],
                InfoId=474,Attribute=0,InfoGroupId=102),
        ]

    elif paisActual == "chile": # Asumir Chile
        centro_servicio = 20
        lista_precio = 51
        info_lista= lambda df: [
            
            SampleInfoInsert(DisplayValue=df[col_fmt["col-cliente_solicitante"]],
                InfoId=13139,Attribute=None,InfoGroupId=102),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-lugar_muestreo"]],
                InfoId=11268,Attribute=None,InfoGroupId=2),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-punto_muestreo"]],
                InfoId=11269,Attribute=None,InfoGroupId=2),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-direccion_muestreo"]],
                InfoId=11270,Attribute=None,InfoGroupId=2),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-proyecto"]],
                InfoId=13098,Attribute=None,InfoGroupId=2),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-region"]],
                InfoId=11262,Attribute=None,InfoGroupId=2),
                
            SampleInfoInsert(DisplayValue=df[col_fmt["col-comuna"]],
                InfoId=11209,Attribute=None,InfoGroupId=2),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-etfa"]],
                InfoId=11263,Attribute=2,InfoGroupId=102),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-instrumento_ambiental"]],
                InfoId=13097,Attribute=None,InfoGroupId=2),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-tipo_muestreo"]],
                InfoId=13145,Attribute=None,InfoGroupId=2),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-consultora"]],
                InfoId=13609,Attribute=2,InfoGroupId=102),

            SampleInfoInsert(DisplayValue=df[col_fmt["col-coordenadas"]],
                InfoId=11044,Attribute=0,InfoGroupId=2),
                
            SampleInfoInsert(DisplayValue=df[col_fmt["col-resp_muestreo"]],
                InfoId=474,Attribute=None,InfoGroupId=102),
        ]

    else:
        raise ExcepcionDeCarga(f"País {paisActual} no se reconoce")


    #########################################
    # Recorrer filas para construir solicitud
    #########################################
    total_muestras = len(muestras)
    
    for idx, (_, muestra) in enumerate(muestras.iterrows(), start=1):
        try:
            
            comp = str(muestra[col_fmt["col-motivo"]])
            if comp == "nan": account_id = None
            else:
                if comp.isdigit(): 
                    samplereason_id = int(comp)
                else:
                    samplereason_info    = get_samplereason(comp, APIdomain=getdomain, token=gettoken, funcion_print=funcion_print)
                    samplereason_id      = samplereason_info.Id

            comp = str(muestra[col_fmt["col-empresa"]])
            if comp == "nan": account_id = None
            else:
                if comp.isdigit(): 
                    account_id = int(comp)
                else:
                    account_info    = get_account(comp, APIdomain=getdomain, token=gettoken, funcion_print=funcion_print)
                    account_id      = account_info.Id

            comp = str(muestra[col_fmt["col-matriz"]])
            if comp == "nan": sample_t_id = None
            else:
                if comp.isdigit():
                    sample_t_id = int(comp)
                else:
                    sample_type     = get_sampletype(comp, APIdomain=getdomain, token=gettoken, funcion_print=funcion_print)
                    sample_t_id     = sample_type.Id

            comp = str(muestra[col_fmt["col-tabla_comp"]])
            if comp == "nan": spec_id = None
            else:
                if comp.isdigit():
                    spec_id = int(comp)
                else:
                    spec_type   = get_specification(comp, APIdomain=getdomain, token=gettoken, funcion_print=funcion_print)
                    spec_id     = spec_type.Id


            specification_record  = SampleSpecificationInsert( 
                                        SpecificationId=spec_id
                                    )

            solicitud = SampleInsert(
                Identification=         muestra[col_fmt["col-identificacion"]],
                ControlIdentification=  None,
                TakenDateTime=          None,
                SampleTypeId=           sample_t_id,
                ServiceCenterId=        centro_servicio,
                CollectionPointId=      None,
                PriceListId=            lista_precio,
                ConclusionTime=         None,
                ConclusionTimeFixed=    False,
                AccountId=              account_id,
                RelatedAccountId=       muestra[col_fmt["col-cuenta_relacionada"]],
                SampleReasonId=         samplereason_id,
                ReferenceKey=           None,
                SyncPortal=             True,
                Latitude=               None,
                Altitude=               None,
                Longitude=              None,
                groupId=                None,
                UpdateTermAndPrice=     True,
                Infos=                  info_lista(muestra),
                Analyses=               muestra["col-infos"],
                Specifications=         specification_record
            )

            sample_records.append([ muestra[col_fmt["col-indice_m"]], solicitud.model_dump_json()])

        except ValidationError as e:
            funcion_print(f"Error para muestra {idx} de {total_muestras} {e.errors()}")
            funcion_log(f"-----------\n{e.json()}\n-----------\n")
            sample_records.append('ERROR')

    return sample_records
    

#Devolver diccionario con variables del código
def GetConfig(dirConfig, encode="utf-8"):
    
    with open(dirConfig, "r", encoding=encode) as configTXT:
        lineas = []
        for linea in configTXT.read().split("\n"):

            if linea[0] == "#" or linea == "" : continue
            if "#" in linea: linea = linea.split("#")[0].strip()
                
            lineas.append( linea.split(":") )
        
        configDict = {}

        for items in lineas:
            # llave = items[0].strip().replace("\t","")
            # valor = re.sub(r'^[ \t]+', '', ":".join(items[1:]))
            
            llave = items[0].strip()
            valor = ":".join(items[1:]).strip()
            
            if valor.isdigit():
                configDict[llave] = int(valor)
                continue

            elif str(valor).lower() in ("true", "verdadero"):
                configDict[llave] = True
                continue

            elif str(valor).lower() in ("false", "falso"):
                configDict[llave] = False
                continue
            
            else:
                configDict[llave] = valor

    return configDict


if __name__ == '__main__':
    changelog = '\n'.join(changelog)
    input(f"VERSION PROGRAMAS AUTOMATIZACIÓN {version_actual}\n\n"+
          f"VERSION PYTHON {sys.version}\n\n"+
          f"Fecha de versión:\n{fecha_version}\n\n"+
          f"Lista de cambios:\n{changelog}\n\n"+
          f"Enter para cerrar")
    

def AbrirXLSX(dirExcel, colnames, except_kill=True, except_create=True, except_alert=True):
    try:
        regExcel = pd.read_excel(dirExcel, keep_default_na=False)

        if colnames != regExcel.columns.to_list() and except_alert:
            if except_kill: raise ExcepcionArchivo(f"La cantidad de columnas no coincide, los datos pueden quedar corridos\nSe esparaba: {colnames}\nSe lee: {regExcel.columns.to_list()}\n")
            else: 
              print(f"La cantidad de columnas no coincide, los datos pueden quedar corridos\nSe esparaba: {colnames}\nSe lee: {regExcel.columns.to_list()}\n")
              
        return regExcel
    
    except FileNotFoundError as e:
      if not except_create: raise ExcepcionArchivo("No se encontro el archivo")
      else:
        if except_alert: print("No se encontro el archivo, se creara uno nuevo...\n")

    except BadZipFile as e:
        print("El archivo dirExcel parece estar corrupto debido a un cierre inesperado al guardar\nVolviendo a crear el archivo...\n")
        os.remove(dirExcel)

    regExcel = pd.DataFrame(columns=[colnames])
    regExcel.columns = colnames
    regExcel.to_excel(dirExcel, index=False)
    insertarFiltro(dirExcel, colnames)
      
    return regExcel


def ListaMuestraXLSX(dirExcel, colname, colnames, except_kill=False, except_create=True, except_alert=False):
    regExcel = AbrirXLSX(dirExcel, colnames=colnames, except_kill=except_kill, except_create=except_create, except_alert=except_alert)
    try:
      # return [str(_) if type(_)!=list else _[0] for _ in regExcel[colname].values.tolist()]
      return [str(_).replace(" ","") for _ in regExcel[colname].values.tolist() if str(_).replace(" ","").isdigit()]
    
    except KeyError:
      if except_kill: raise ExcepcionArchivo(f"Error al obtener lista, la columna {colname} no existe")
      else: 
        print(f"Error al obtener lista, la columna {colname} no existe")
        return []

#Excepcion al no encontrar en diccionario, indicar valor no encontrado
def obtener_llave_por_valor(dic, valor):
    for k, v in dic.items():
        if v == valor:
            return k
    return None

#Insertar filtro automaticamente al inicio de la columna
def insertarFiltro(dirExcel, colnames):
    wb = load_workbook(dirExcel)
    ws = wb.active
    ws.auto_filter.ref = f"A1:{chr(64+len(colnames))}{ws.max_row}"
    wb.save(dirExcel)


def FilaAgregarXLSX(dirExcel, valores_fila, colnames, except_kill=False, except_create=True):

  regExcel = AbrirXLSX(dirExcel, colnames=colnames, except_kill=except_kill, except_create=except_create)

  try:    
    regExcel.loc[len(regExcel.index)] = valores_fila
  
  except ValueError as e:

    if except_kill: 
      raise ExcepcionArchivo("La cantidad de columnas no coincide")
    else:
      print(f"Error al guardar el archivo, la cantidad e columnas no coincide {e}")
  
  while True:
      try:
          regExcel.drop_duplicates().to_excel(dirExcel, index=False)
          insertarFiltro(dirExcel, colnames)
          break
      
      except PermissionError:
          if except_kill: raise ExcepcionArchivo("Error de permisos, se abrio el archivo con otra aplicación, favor cerrar y presionar enter para continuar")
          else:
            notify("Error de permisos", "Se abrio el archivo con otra aplicación, favor cerrar y presionar enter para continuar")
            input("Error de permisos, se abrio el archivo con otra aplicación, favor cerrar y presionar enter para continuar")


def log_status(status_code, funcion_print):
    match status_code:

        case 200:
            funcion_print("200 OK - No error, successful operation")
        case 201:
            funcion_print("201 Created - Successfully creating a resource")
        case 202:
            funcion_print("202 Accepted - The request was received")
        case 204:
            funcion_print("204 No Content - Request processed successfully, no response body required")
        case 301:
            funcion_print("301 Moved Permanently - Feature has moved")
        case 304:
            funcion_print("304 Not Modified - Resource has not been modified")
        case 400:
            funcion_print("400 Bad Request - Malformed syntax or a bad query")
        case 401:
            funcion_print("401 Unauthorized - Action requires user authentication")
        case 403:
            funcion_print("403 Forbidden - Authentication failed or invalid application ID")
        case 404:
            funcion_print("404 Not Found - Resource not found")
        case 405:
            funcion_print("405 Not Allowed - Method not allowed on this resource")
        case 406:
            funcion_print("406 Not Acceptable - Requested representation is not available for the resource")
        case 408:
            funcion_print("408 Request Timeout - The request expired")
        case 410:
            funcion_print("410 Gone - The URI used refers to a resource no longer available")
        case 415:
            funcion_print("415 Unsupported Media Type - Representation is not supported for the resource")
        case 500:
            funcion_print("500 Internal Server Error - Server encountered an unexpected condition")
        case 501:
            funcion_print("501 Not Implemented - The requested HTTP operation is not supported")
        case _:
            funcion_print(f"{status_code} - Código de estado no esperado")