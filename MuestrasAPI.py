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

        HojaTC          =   config["HojaTC"]
        HojaIM          =   config["HojaIM"]
        HojaA           =   config["HojaA"]

    except KeyError as e:
        raise (f"Error en archivo de configuración, falta el valor de {e}\n\nEnter para cerrar...")
    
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
    ExcelEntrada = os.path.join(wd,ExcelEntrada)

    if not os.path.exists(ExcelEntrada):
        print("Archivo Excel no encontrado, seleccionar...")
        ExcelEntrada = filedialog.askopenfilename(
            title="Selecciona el archivo excel 'Base de datos'",
            initialdir=wd,
            filetypes=[("Excel files", "*.xlsx *.xls")]
        )
        
        if not ExcelEntrada:  # si el usuario cierra sin seleccionar
            input("No se seleccionó ningún archivo. Enter para salir...")
            exit(1)
    
    if ExcelObjetivo and not os.path.exists(ExcelObjetivo):
        print(f"Excel para guardar muestras no encontrado!\n\tDirectorio: {ExcelObjetivo}")
        ExcelObjetivo = ""

    if not token:
        input("No se encontro token de API. Enter para cerrar...")
        exit(1)

    eprint("[Leyendo Excel]")


    col_fmt = {
        "col-indice_m"              : config["COL-indice_m"],
        "col-id_muestras"           : config["COL-id_muestras"],
        "col-identificacion"        : config["COL-identificacion"],
        "col-matriz"                : config["COL-matriz"],
        "col-empresa"               : config["COL-empresa"],
        "col-cuenta_relacionada"    : config["COL-cuenta_relacionada"],
        "col-motivo"                : config["COL-motivo"],
        "col-cliente_solicitante"   : config["COL-cliente_solicitante"],
        "col-lugar_muestreo"        : config["COL-lugar_muestreo"],
        "col-punto_muestreo"        : config["COL-punto_muestreo"],
        "col-direccion_muestreo"    : config["COL-direccion_muestreo"],
        "col-estado"                : config["COL-estado"],
        "col-municipio"             : config["COL-municipio"],
        "col-siralab"               : config["COL-siralab"],
        "col-instrumento_ambiental" : config["COL-instrumento_ambiental"],
        "col-tipo_muestreo"         : config["COL-tipo_muestreo"],
        "col-consultora"            : config["COL-consultora"],
        "col-coordenadas"           : config["COL-coordenadas"],
        "col-resp_muestreo"         : config["COL-resp_muestreo"],
        "col-proyecto"              : config["COL-proyecto"],
        "col-region"                : config["COL-region"],
        "col-departamento"          : config["COL-departamento"],
        "col-comuna"                : config["COL-comuna"],
        "col-etfa"                  : config["COL-etfa"],

        "col-indice_a"              : config["COL-indice_a"],
        "col-metodo_id"             : config["COL-metodo_id"],
        "col-grupo_id"              : config["COL-grupo_id"],
        "col-analisis_id"           : config["COL-analisis_id"],
        "col-u_medida_id"           : config["COL-u_medida_id"],

        "col-tabla_comparativa"     : config["COL-tabla_comparativa"],
        "col-spec_id"               : config["COL-spec_id"],
        "col-spec_valor"            : config["COL-spec_valor"],
    }

    try:
        informacion_muestras_df = pd.read_excel(ExcelEntrada, sheet_name=HojaIM).dropna(subset=[col_fmt["col-indice_m"]])
        tabla_comparativa_df = pd.read_excel(ExcelEntrada, sheet_name=HojaTC).dropna(subset=[col_fmt["col-spec_id"]])
        analisis_df = pd.read_excel(ExcelEntrada, sheet_name=HojaA).dropna(subset=[col_fmt["col-indice_a"]])

    except ValueError as e:
        input(e)
        exit(1)

    eprint("[Formateando Datos]")

    try:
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
        sample_records = FormatoDF(informacion_muestras_df, tabla_comparativa_df, col_fmt, paisActual, getdomain=APIdomain, gettoken=token, funcion_log=logprint, funcion_print=eprint)

    except KeyError as e:
        input(f"Error columna {e} no encontrada, enter para cerrar...")
        exit(1)

    eprint("[Subiendo Solicitudes]")

    total_solicitudes = len(sample_records)
    lista_errores = []

    df_salida = informacion_muestras_df.copy()
    del df_salida["col-infos"]
    
    for idx, record in enumerate(sample_records, start=1):
        eprint(f"{idx}/{total_solicitudes}")

        #Subida API
        data = json.loads(record)
        # eprint(f"=>{json.dumps(data, indent=4, ensure_ascii=False)}")
        eprint(f"=>{data}")

        # """
        data_api = api_post("samples", body=record, token=token, APIdomain=APIdomain, funcion_print=None)
        status = int(data_api.status_code)
        
        if status < 200 or status >= 300:
            eprint(f"Error muestra {idx} - estado API: {status}")
            lista_errores.append(data_api)
            n_muestra = "ERROR"
        else:
            n_muestra = int(data_api.json())
            eprint(f"[Muestra {n_muestra} creada ({status})]")

        df_salida.loc[df_salida[col_fmt["col-indice_m"]] == int(idx), col_fmt["col-id_muestras"]] = n_muestra
        input("Enter para continuar...")
        # """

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