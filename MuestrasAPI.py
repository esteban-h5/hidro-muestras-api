from myLIMS_modulos import *

fecha = datetime.now().strftime('%Y_%m_%d-%H_%M')
token = get('mylims_app', 'secret7')

file_name = os.path.basename(__file__)
file_path = os.path.join(wd,"") #Excel entrada
nombreLOG = os.path.join(wd,"log", f"reporte_{fecha}" )

eprint = print

try:
    config = GetConfig( dirConfig=os.path.join(wd,"config.txt") )
    try:
        paisActual      =   config["paisActual"].replace("é","e").replace("ú","u").lower()
        APIdomain       =   config["api-url"] 

        ExcelEntrada    =   config["ExcelEntrada"]
        ExcelObjetivo   =   config["ExcelObjetivo"]

        HojaIM          =   config["HojaIM"]
        HojaA           =   config["HojaA"]

    except KeyError as e:
        raise Exception(f"Error en archivo de configuración, falta el valor de {e}\n\nEnter para cerrar...")
    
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

    MensajeInicial(file_name, funcion_print=eprint, config=config, funcion_log=logprint)
    eprint(f"[País Actual: {paisActual}]")
    
    col_fmt = {
        "col-indice_m"              : config["COL-indice_m"].lower(),
        "col-id_muestras"           : config["COL-id_muestras"].lower(),
        "col-identificacion"        : config["COL-identificacion"].lower(),
        "col-matriz"                : config["COL-matriz"].lower(),
        "col-empresa"               : config["COL-empresa"].lower(),
        "col-cuenta_relacionada"    : config["COL-cuenta_relacionada"].lower(),
        "col-motivo"                : config["COL-motivo"].lower(),
        "col-cliente_solicitante"   : config["COL-cliente_solicitante"].lower(),
        "col-lugar_muestreo"        : config["COL-lugar_muestreo"].lower(),
        "col-punto_muestreo"        : config["COL-punto_muestreo"].lower(),
        "col-direccion_muestreo"    : config["COL-direccion_muestreo"].lower(),
        "col-estado"                : config["COL-estado"].lower(),
        "col-municipio"             : config["COL-municipio"].lower(),
        "col-siralab"               : config["COL-siralab"].lower(),
        "col-instrumento_ambiental" : config["COL-instrumento_ambiental"].lower(),
        "col-tipo_muestreo"         : config["COL-tipo_muestreo"].lower(),
        "col-consultora"            : config["COL-consultora"].lower(),
        "col-coordenadas"           : config["COL-coordenadas"].lower(),
        "col-resp_muestreo"         : config["COL-resp_muestreo"].lower(),
        "col-proyecto"              : config["COL-proyecto"].lower(),
        "col-region"                : config["COL-region"].lower(),
        "col-departamento"          : config["COL-departamento"].lower(),
        "col-comuna"                : config["COL-comuna"].lower(),
        "col-etfa"                  : config["COL-etfa"].lower(),
        "col-tabla_comp"            : config["COL-tabla_comp"].lower(),

        "col-indice_a"              : config["COL-indice_a"].lower(),
        "col-metodo_id"             : config["COL-metodo_id"].lower(),
        "col-grupo_id"              : config["COL-grupo_id"].lower(),
        "col-analisis_id"           : config["COL-analisis_id"].lower(),
        "col-u_medida_id"           : config["COL-u_medida_id"].lower(),

        "col-std_id_muestra"        : config["COL-std_id_muestra"],
    }

    ExcelEntrada = os.path.join(wd,ExcelEntrada)
    if not os.path.exists(ExcelEntrada):
        eprint("Archivo Excel no encontrado, seleccionar...")
        ExcelEntrada = filedialog.askopenfilename(
            title="Selecciona el archivo excel 'Base de datos'",
            initialdir=wd,
            filetypes=[("Excel files", "*.xlsx *.xls")]
        )
        if not ExcelEntrada:  # si el usuario cierra sin seleccionar
            input("No se seleccionó ningún archivo. Enter para salir...")
            exit(1)
    
    #Comprobar excel de salida, volver a abrir al terminar
    if ExcelObjetivo:
        if not os.path.exists(ExcelObjetivo):
            eprint(f"Excel para guardar muestras no encontrado!\n\tDirectorio: {ExcelObjetivo}")
            ExcelObjetivo = ""
        else:
            eprint(f"[Guardando muestras en {os.path.basename(ExcelObjetivo)}]")
        
            listaExcel = ListaMuestraXLSX(dirExcel=ExcelObjetivo, colnames=[col_fmt["col-std_id_muestra"]], colname=col_fmt["col-std_id_muestra"], except_kill=False, except_create=True)
            
            if listaExcel:
                eprint(f"EXCEL CONTIENE {len(listaExcel)} MUESTRAS GUARDADAS, concatenando muestras a lista [ultimo elemento {listaExcel[-1]}]")    

    if not token:
        input("No se encontro token de API. Enter para cerrar...")
        exit(1)

    eprint("[Leyendo Excel]")

    try:
        #Leer dataframes con columnas en minusculas y filas con PK no vacía
        informacion_muestras_df = pd.read_excel(ExcelEntrada, sheet_name=HojaIM)
        analisis_df = pd.read_excel(ExcelEntrada, sheet_name=HojaA)

    except ValueError as e:
        input(e)
        exit(1)

    try:
        eprint("[Formateando Datos]")

        informacion_muestras_df.columns = informacion_muestras_df.columns.str.lower()
        analisis_df.columns = analisis_df.columns.str.lower()
        
        informacion_muestras_df = informacion_muestras_df.dropna(subset=[col_fmt["col-indice_m"]])
        analisis_df = analisis_df.dropna(subset=[col_fmt["col-indice_a"]])
        
        analisis_group = (
            analisis_df.groupby(col_fmt["col-indice_a"])
            .apply(lambda df: [
                SampleAnalysisInsert(
                    MethodId=           fila[col_fmt["col-metodo_id"]],
                    AnalysisGroupId=    fila[col_fmt["col-grupo_id"]],
                    InfoId=             fila[col_fmt["col-analisis_id"]],
                    MeasurementUnitId=  fila[col_fmt["col-u_medida_id"]],
                )
                for _, fila in df.iterrows()
            ])
            .to_dict()
        )

        informacion_muestras_df["col-infos"] = informacion_muestras_df[col_fmt["col-indice_m"]].map(analisis_group)

        eprint(f"[Construyendo solicitudes: {len(informacion_muestras_df)}]")
        sample_records = FormatoDF(informacion_muestras_df, col_fmt, paisActual, getdomain=APIdomain, gettoken=token, funcion_log=logprint, funcion_print=eprint)

    except KeyError as e:
        valor = e.args[0]
        llave = obtener_llave_por_valor(col_fmt, valor)
        if llave:
            input(f"Error columna de config '{llave}' ('{valor}') no encontrada, enter para cerrar...")
        else:
            input(f"Error columna {valor} no encontrada, enter para cerrar...")
        exit(1)

    eprint("[Subiendo Solicitudes]")

    total_solicitudes = len(sample_records)
    lista_errores = []

    df_salida = informacion_muestras_df.copy()
    del df_salida["col-infos"]

    for idx, (id_muestra, record) in enumerate(sample_records, start=1):
        eprint(f"{idx}/{total_solicitudes} -> procesando indice {id_muestra}")

        #Subida API
        if "ERROR" in record:
            eprint("Saltando Error")
            continue

        data = json.loads(record)
        
        # eprint(f"=>{json.dumps(data, indent=4, ensure_ascii=False)}")
        # eprint(f"=>{data}")

        data_api = api_post("samples", body=record, token=token, APIdomain=APIdomain, funcion_print=None)
        status = int(data_api.status_code)
        
        log_status(status, funcion_print=logprint)

        if status < 200 or status >= 300:
            eprint(f"Error muestra {idx} - estado API: {status}")
            lista_errores.append(data_api)
            n_muestra = "ERROR"
        else:
            n_muestra = int(data_api.json())
            eprint(f"[Muestra {n_muestra} creada ({status})]")
        
        if ExcelObjetivo:
            FilaAgregarXLSX(ExcelObjetivo, n_muestra, colnames=[col_fmt["col-std_id_muestra"]], except_kill=False, except_create=True)
        
        df_salida.loc[df_salida[col_fmt["col-indice_m"]] == int(id_muestra), col_fmt["col-id_muestras"]] = n_muestra

    #AGREGAR VARIAS HOJAS
    df_salida.to_excel(os.path.join(wd, f"salida_{fecha}.xlsx"))

    eprint("[Archivo Excel de salida creado]")
    input("Enter para cerrar...")

    if lista_errores:
        eprint(f"{len(lista_errores)}/{total_solicitudes} errores")

        with open(os.path.join(wd, f"errores_{fecha}.txt"), "w", encoding="utf-8") as salida:
            for data in lista_errores:
                salida.write(f"Error código: {data.status_code}\n")
                salida.write(f"Cabecera:\n{data.headers}\n\n")
                salida.write(f"Contenido:\n{data.text}\n")

except Exception as e:

    notify(title="Problemas en programa", body=type(e).__name__)
    eprint(f"Problemas en programa: {FormatoExcepcion(e)}\n")
    eprint("Log exportado")
    sleep(3)
    exit(1)