import oracledb
import pandas as pd
from pathlib import Path
from datetime import datetime
from openpyxl import load_workbook
import shutil

archivo_backup = None

# ==== CONFIGURACIÓN ====
user = ""
password = ""
host1 = ""
port1 = ""
sid1 = ""

archivo_excel = ""
carpeta_base = Path(archivo_excel).parent
archivo_log = carpeta_base / "Logs" / "logs_datos_baterias.txt"

# Tamaño seguro para evitar el límite de Oracle de 1000 elementos en IN
TAMANO_BLOQUE = 900


# ==== LOG ====
def escribir_log(
    archivo_log,
    mensaje="OK",
    filas_anteriores=0,
    filas_nuevas=0,
    filas_finales=0,
    archivo_backup=None
):
    fecha_log = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    archivo_log = Path(archivo_log)
    archivo_log.parent.mkdir(parents=True, exist_ok=True)

    if archivo_backup is None:
        nombre_backup = "Sin backup"
    else:
        nombre_backup = archivo_backup.name

    linea = (
        f"{fecha_log} | "
        f"{mensaje} | "
        f"Filas anteriores: {filas_anteriores} | "
        f"Filas nuevas agregadas: {filas_nuevas} | "
        f"Filas finales: {filas_finales} | "
        f"Backup: {nombre_backup}\n"
    )

    with open(archivo_log, "a", encoding="utf-8") as log:
        log.write(linea)


# ==== BUSCAR ARCHIVO QUE EMPIEZA CON "Nomina ZP" ====
def buscar_archivo_nomina(carpeta):
    archivos = [
        archivo for archivo in carpeta.glob("Nomina ZP*.xlsx")
        if not archivo.name.startswith("~$")
    ]

    if not archivos:
        raise FileNotFoundError(
            f"No se encontró ningún archivo que empiece con 'Nomina ZP' en: {carpeta}"
        )

    return max(archivos, key=lambda x: x.stat().st_mtime)


# ==== LEER AMID DESDE LA NÓMINA ====
def leer_amid_desde_nomina(archivo_nomina):
    df_nomina = pd.read_excel(archivo_nomina)

    columnas_normalizadas = {
        col: str(col).strip().upper()
        for col in df_nomina.columns
    }

    posibles_columnas = ["AMID", "VALIDADOR", "NIDAS", "ATA_NIDAS"]

    columna_amid = None

    for col_original, col_normalizada in columnas_normalizadas.items():
        if col_normalizada in posibles_columnas:
            columna_amid = col_original
            break

    if columna_amid is None:
        raise ValueError(
            f"No encontré una columna AMID en {archivo_nomina.name}. "
            f"Columnas encontradas: {list(df_nomina.columns)}"
        )

    amid_list = (
        df_nomina[columna_amid]
        .dropna()
        .astype(str)
        .str.replace(".0", "", regex=False)
        .str.strip()
    )

    amid_list = [int(x) for x in amid_list if x.isdigit()]

    if not amid_list:
        raise ValueError("El archivo de nómina no contiene AMID válidos.")

    # Elimina AMID repetidos sin perder el orden
    amid_list = list(dict.fromkeys(amid_list))

    return amid_list


# ==== ARMAR QUERY ====
def construir_query(amid_list):
    placeholders = [f":amid{i}" for i in range(len(amid_list))]
    placeholders_sql = ", ".join(placeholders)

    query = f"""
    SELECT 
        a.ata_nidas AS AMID,
        TO_CHAR(a.ata_dfecultdescarga, 'dd/mm/yyyy hh24:mi:ss') AS FEC_DESCARGA,
        TO_CHAR(a.ata_dfecultestado, 'dd/mm/yyyy hh24:mi:ss') AS FEC_ESTADO,
        a.ata_nidsitio AS BUSID,
        a.ata_nidentidad AS OP,
        a.ata_sveraplicacion AS VERSION,
        a.ata_snomsitio AS PATENTE,
        a.ata_nidversiontd1 AS TD01,
        a.ata_nidversiontd4 AS TD04,
        e.edt_ntabladifusion AS TABLA,
        e.edt_sversiontabla AS VER_TABLA,
        e.edt_snombrecomponente AS NOMBRE,
        TO_CHAR(e.edt_dfechastatus, 'DD-MM-YYYY HH24:MI:SS') AS FECHA_HORA_ESTADO
    FROM dbtablero.antena_tablero a
    LEFT JOIN dbtablero.estado_ds_tablero e
        ON a.ata_nidas = e.edt_nidval
       AND e.edt_ntabladifusion = 16
       AND e.edt_snombrecomponente LIKE '%"porcentajeBateria":%'
    WHERE a.ata_nidas IN ({placeholders_sql})
    ORDER BY a.ata_nidas
    """

    params = {
        f"amid{i}": amid
        for i, amid in enumerate(amid_list)
    }

    return query, params


# ==== EJECUTAR CONSULTA ====
def ejecutar_consulta(user, password, host, port, sid, query, params):
    dsn = oracledb.makedsn(host, port, sid=sid)

    with oracledb.connect(user=user, password=password, dsn=dsn) as conn:
        df = pd.read_sql(query, conn, params=params)

    return df


# ==== EJECUTAR CONSULTA POR BLOQUES ====
def ejecutar_consulta_por_bloques(user, password, host, port, sid, amid_list):
    bloques = [
        amid_list[i:i + TAMANO_BLOQUE]
        for i in range(0, len(amid_list), TAMANO_BLOQUE)
    ]

    dfs = []

    print(f"Cantidad total de AMID a consultar: {len(amid_list)}")
    print(f"Cantidad de bloques: {len(bloques)}")

    for numero_bloque, bloque_amid in enumerate(bloques, start=1):
        print(
            f"Consultando bloque {numero_bloque}/{len(bloques)} "
            f"con {len(bloque_amid)} AMID..."
        )

        query, params = construir_query(bloque_amid)
        df_bloque = ejecutar_consulta(
            user=user,
            password=password,
            host=host,
            port=port,
            sid=sid,
            query=query,
            params=params
        )

        print(f"Bloque {numero_bloque} terminado. Registros obtenidos: {len(df_bloque)}")

        dfs.append(df_bloque)

    if dfs:
        df_final = pd.concat(dfs, ignore_index=True)
    else:
        df_final = pd.DataFrame()

    return df_final


# ==== EXTRAER PORCENTAJE DE BATERÍA DESDE TEXTO ====
def extraer_bateria(valor):
    if pd.isna(valor):
        return None

    texto = str(valor)

    # Ejemplo esperado: "porcentajeBateria":100}
    try:
        parte = texto.split('"porcentajeBateria":')[1]
        numero = parte.replace("}", "").replace('"', "").strip()
        return int(float(numero))
    except Exception:
        return None


'''
# ==== CREAR BACKUP DEL EXCEL ACTUAL ====
# No lo usaremos porque el mantenimiento histórico ya me hace los backups

carpeta_backup = carpeta_base / "backup"

def crear_backup_excel(archivo_excel):
    archivo = Path(archivo_excel)

    if not archivo.exists():
        return None

    carpeta_backup.mkdir(exist_ok=True)

    fecha_backup = datetime.now().strftime("%Y%m%d_%H%M%S")

    archivo_backup = carpeta_backup / f"{archivo.stem}_backup_{fecha_backup}{archivo.suffix}"

    shutil.copy2(archivo, archivo_backup)

    return archivo_backup
'''


# ==== GUARDAR HISTÓRICO ====
def guardar_historico(df_nuevo, archivo_excel):
    archivo = Path(archivo_excel)

    filas_anteriores = 0
    archivo_backup = None

    if archivo.exists():
        df_historico = pd.read_excel(archivo_excel)
        filas_anteriores = len(df_historico)

        df_final = pd.concat([df_historico, df_nuevo], ignore_index=True)
    else:
        df_final = df_nuevo

    # Evita duplicados si el script se ejecuta dos veces con la misma FECHA_CAPTURA y AMID
    columnas_clave = ["FECHA_CAPTURA", "AMID"]

    if all(col in df_final.columns for col in columnas_clave):
        df_final = df_final.drop_duplicates(subset=columnas_clave, keep="last")

    filas_finales = len(df_final)
    filas_nuevas = filas_finales - filas_anteriores

    df_final.to_excel(archivo_excel, index=False)

    return filas_anteriores, filas_nuevas, filas_finales, archivo_backup


# ==== AJUSTAR ANCHO DE COLUMNAS ====
def ajustar_excel(archivo_excel):
    wb = load_workbook(archivo_excel)
    ws = wb.active

    for column_cells in ws.columns:
        max_length = 0
        column = column_cells[0].column_letter

        for cell in column_cells:
            if cell.value is not None:
                max_length = max(max_length, len(str(cell.value)))

        ws.column_dimensions[column].width = max_length + 2

    wb.save(archivo_excel)


# ==== PROCESO PRINCIPAL ====
try:
    # 1. Buscar nómina
    try:
        archivo_nomina = buscar_archivo_nomina(carpeta_base)
        print(f"Archivo de nómina encontrado: {archivo_nomina}")
    except Exception as e:
        escribir_log(
            archivo_log=archivo_log,
            mensaje=(
                "ERROR | Etapa: Buscar nómina | "
                "Detalle: No se encontró o no se pudo leer la nómina | "
                f"Error técnico: {e}"
            )
        )
        raise

    # 2. Leer AMID
    try:
        amid_list = leer_amid_desde_nomina(archivo_nomina)
        print(f"Cantidad de AMID únicos encontrados en nómina: {len(amid_list)}")
    except Exception as e:
        escribir_log(
            archivo_log=archivo_log,
            mensaje=(
                "ERROR | Etapa: Leer AMID | "
                "Detalle: No se pudo armar la lista de AMID | "
                f"Error técnico: {e}"
            )
        )
        raise

    # 3. Consultar Oracle por bloques
    try:
        df = ejecutar_consulta_por_bloques(
            user=user,
            password=password,
            host=host1,
            port=port1,
            sid=sid1,
            amid_list=amid_list
        )

        print(f"Registros capturados en esta ejecución: {len(df)}")

    except Exception as e:
        escribir_log(
            archivo_log=archivo_log,
            mensaje=(
                "ERROR | Etapa: Consulta Oracle | "
                "Detalle: No se pudo hacer la consulta por bloques | "
                f"Error técnico: {e}"
            )
        )
        raise

    # 4. Agregar fecha de captura y batería numérica
    fecha_captura = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    df.insert(0, "FECHA_CAPTURA", fecha_captura)

    if "NOMBRE" in df.columns:
        df["BATERIA"] = df["NOMBRE"].apply(extraer_bateria)
    else:
        df["BATERIA"] = None

    # 5. Guardar histórico
    try:
        filas_anteriores, filas_nuevas, filas_finales, archivo_backup = guardar_historico(
            df,
            archivo_excel
        )
    except Exception as e:
        escribir_log(
            archivo_log=archivo_log,
            mensaje=(
                "ERROR | Etapa: Guardar Excel | "
                "Detalle: No se pudo actualizar datos.xlsx | "
                f"Error técnico: {e}"
            ),
            filas_nuevas=len(df)
        )
        raise

    # 6. Ajustar formato
    try:
        ajustar_excel(archivo_excel)
    except Exception as e:
        escribir_log(
            archivo_log=archivo_log,
            mensaje=(
                "ERROR | Etapa: Formato Excel | "
                "Detalle: Se guardó el archivo, pero no se pudo ajustar el ancho de columnas | "
                f"Error técnico: {e}"
            ),
            filas_anteriores=filas_anteriores,
            filas_nuevas=filas_nuevas,
            filas_finales=filas_finales,
            archivo_backup=archivo_backup
        )
        raise

    # 7. Log OK
    escribir_log(
        archivo_log=archivo_log,
        mensaje="OK | Ejecución completada correctamente",
        filas_anteriores=filas_anteriores,
        filas_nuevas=filas_nuevas,
        filas_finales=filas_finales,
        archivo_backup=archivo_backup
    )

    print(f"Filas anteriores: {filas_anteriores}")
    print(f"Filas nuevas agregadas: {filas_nuevas}")
    print(f"Filas finales: {filas_finales}")
    print(f"Histórico actualizado en: {archivo_excel}")

    if archivo_backup:
        print(f"Backup creado: {archivo_backup}")
    else:
        print("No se creó backup porque no existía un datos.xlsx anterior.")

    print(f"Log actualizado en: {archivo_log}")

except Exception as e:
    print(f"Ocurrió un error: {e}")
    print(f"El error fue registrado en: {archivo_log}")