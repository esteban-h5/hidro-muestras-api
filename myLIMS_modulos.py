import requests, json, sys, os, pandas as pd, traceback, re
from keyring import get_password as get
from typing import Type, TypeVar
from myLIMS_class import *

from win11toast import notify
from tkinter import filedialog
from datetime import datetime
from time import sleep
from time import time

###############

version_actual = "0.5.0"
fecha_version = "miercoles 29 de octubre 2025"

changelog = [
    "SampleTypeId y AccountID consultados en API, asociar estructura",
    "ID y casos de colombia",
    "Caso valores vacios y Eliminar atributos en caso de no existir",
    "Formatos columnas en config",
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
        funcion_print(f"NO SE ENCONTRARON RESULTADOS PARA TIPO DE MUESTRA {identification}")
        empty_obj = SpecificationBasic(**{f: None for f in SpecificationBasic.model_fields})
        return empty_obj

    if respuesta.Count > 1:
        funcion_print(f"SE ENCONTRO MAS DE 1 RESULTADO\nSe encontro tambien: {' - '.join(_.Identification for _ in respuesta.Result[1:])}")

    return respuesta.Result[0]

def FormatoDF(muestras, tabla_maestros, col_fmt, paisActual, getdomain, gettoken, funcion_print=print, funcion_log=print):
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

            SampleInfoInsert(DisplayValue=df[col_fmt["col-instrumento_ambiental"]],
                InfoId=13097,Attribute=None,InfoGroupId=2),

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
            
            if muestra[col_fmt["col-empresa"]].isdigit():
                account_id = int(muestra[col_fmt["col-empresa"]])
            else:
                account_info    = get_account(muestra[col_fmt["col-empresa"]], APIdomain=getdomain, token=gettoken, funcion_print=funcion_print)
                account_id      = account_info.Id


            if muestra[col_fmt["col-matriz"]].isdigit():
                sample_t_id = int(muestra[col_fmt["col-matriz"]])
            else:
                sample_type     = get_sampletype(muestra[col_fmt["col-matriz"]], APIdomain=getdomain, token=gettoken, funcion_print=funcion_print)
                sample_t_id     = sample_type.Id


            if muestra[col_fmt["col-tabla_comparativa"]].isdigit():
                spec_id = int(muestra[col_fmt["col-matriz"]])
            else:
                spec_type     = get_specification(muestra[col_fmt["col-tabla_comparativa"]], APIdomain=getdomain, token=gettoken, funcion_print=funcion_print)
                spec_id     = spec_type.Id


            specification_record  = SampleSpecificationInsert( 
                                        # Asociar ID en df_muestras para tabla maestro coparativa y obtener valor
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
                SampleReasonId=         muestra[col_fmt["col-motivo"]],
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

            sample_records.append(solicitud.model_dump_json())

        except ValidationError as e:
            funcion_print(f"Error para muestra {idx} de {total_muestras}")
            funcion_log(f"-----------\n{e.json()}\n-----------\n")
            sample_records.append({"ERROR":"ERROR"})

    return sample_records
    

#Devolver diccionario con variables del código
def GetConfig(dirConfig, encode="utf-8"):
    
    with open(dirConfig, "r", encoding=encode) as configTXT:
        lineas = [_.split(":") for _ in configTXT.read().split("\n") if _ != "" and _[0] != "#"]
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
    