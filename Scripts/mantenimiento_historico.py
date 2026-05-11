import pandas as pd
from pathlib import Path
from datetime import datetime, timedelta
import shutil
from openpyxl import load_workbook

# ==== CONFIGURACIÓN ====
carpeta_base = ""

archivo_datos = carpeta_base / "datos.xlsx"

carpeta_historico = carpeta_base / "Historico"
carpeta_backup = carpeta_base / "backup" / "diarios"
carpeta_logs = carpeta_base / "Logs"

carpeta_historico.mkdir(exist_ok=True)
carpeta_backup.mkdir(parents=True, exist_ok=True)
carpeta_logs.mkdir(exist_ok=True)

archivo_historico_csv = carpeta_historico / "historial_baterias.csv"
archivo_log = carpeta_logs / "logs_mantenimiento_historico.txt"

DIAS_CONSERVAR_EN_EXCEL = 14
DIAS_CONSERVAR_BACKUPS = 30


# ==== LOG ====
def escribir_log(mensaje):
    fecha = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    with open(archivo_log, "a", encoding="utf-8") as log:
        log.write(f"{fecha} | {mensaje}\n")


# ==== AJUSTAR ANCHO EXCEL ====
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


# ==== CREAR BACKUP DIARIO ====
def crear_backup_diario():
    if not archivo_datos.exists():
        raise FileNotFoundError(f"No existe {archivo_datos}")

    fecha_backup = datetime.now().strftime("%Y%m%d_%H%M%S")
    mes_backup = datetime.now().strftime("%Y-%m")

    carpeta_mes = carpeta_backup / mes_backup
    carpeta_mes.mkdir(exist_ok=True)

    archivo_backup = carpeta_mes / f"datos_backup_{fecha_backup}.xlsx"

    shutil.copy2(archivo_datos, archivo_backup)

    return archivo_backup


# ==== PARSEAR FECHA ====
def convertir_fecha_estado(serie):
    # Primero intenta formato típico: 08/05/2026 11:55:59
    fecha = pd.to_datetime(
        serie,
        format="%d/%m/%Y %H:%M:%S",
        errors="coerce"
    )

    # Si algunas vienen con guion: 08-05-2026 11:55:59
    faltantes = fecha.isna()

    if faltantes.any():
        fecha_alt = pd.to_datetime(
            serie[faltantes],
            format="%d-%m-%Y %H:%M:%S",
            errors="coerce"
        )
        fecha.loc[faltantes] = fecha_alt

    return fecha


# ==== GUARDAR EN HISTÓRICO CSV ====
def actualizar_historico_csv(df_datos):
    if archivo_historico_csv.exists():
        df_historico = pd.read_csv(
            archivo_historico_csv,
            sep=";",
            encoding="utf-8-sig"
        )

        df_final = pd.concat([df_historico, df_datos], ignore_index=True)
    else:
        df_final = df_datos.copy()

    # Evita duplicar datos si el mantenimiento corre más de una vez
    columnas_clave = ["FECHA_CAPTURA", "AMID"]

    if all(col in df_final.columns for col in columnas_clave):
        df_final = df_final.drop_duplicates(
            subset=columnas_clave,
            keep="last"
        )
    else:
        df_final = df_final.drop_duplicates(keep="last")

    df_final.to_csv(
        archivo_historico_csv,
        sep=";",
        index=False,
        encoding="utf-8-sig"
    )

    return len(df_final)


# ==== LIMPIAR DATOS.XLSX POR FEC_ESTADO ====
def limpiar_datos_xlsx(df_datos):
    if "FEC_ESTADO" not in df_datos.columns:
        raise ValueError("No existe la columna FEC_ESTADO en datos.xlsx")

    df = df_datos.copy()

    df["FEC_ESTADO_DT"] = convertir_fecha_estado(df["FEC_ESTADO"])

    fecha_limite = datetime.now() - timedelta(days=DIAS_CONSERVAR_EN_EXCEL)

    df_reciente = df[
        (df["FEC_ESTADO_DT"].notna()) &
        (df["FEC_ESTADO_DT"] >= fecha_limite)
    ].copy()

    filas_originales = len(df)
    filas_recientes = len(df_reciente)
    filas_eliminadas = filas_originales - filas_recientes

    df_reciente = df_reciente.drop(columns=["FEC_ESTADO_DT"])

    df_reciente.to_excel(archivo_datos, index=False)
    ajustar_excel(archivo_datos)

    return filas_originales, filas_recientes, filas_eliminadas


# ==== ELIMINAR BACKUPS ANTIGUOS ====
def eliminar_backups_antiguos():
    limite = datetime.now() - timedelta(days=DIAS_CONSERVAR_BACKUPS)

    eliminados = 0

    for archivo in carpeta_backup.rglob("datos_backup_*.xlsx"):
        try:
            fecha_modificacion = datetime.fromtimestamp(archivo.stat().st_mtime)

            if fecha_modificacion < limite:
                archivo.unlink()
                eliminados += 1

        except Exception as e:
            escribir_log(
                f"ADVERTENCIA | No se pudo eliminar backup {archivo.name} | Detalle: {e}"
            )

    return eliminados


# ==== PROCESO PRINCIPAL ====
try:
    if not archivo_datos.exists():
        raise FileNotFoundError(f"No existe el archivo: {archivo_datos}")

    # 1. Leer datos actuales
    df_datos = pd.read_excel(archivo_datos)
    filas_leidas = len(df_datos)

    # 2. Crear backup diario antes de tocar nada
    archivo_backup = crear_backup_diario()

    # 3. Agregar todo al histórico CSV
    filas_historico_final = actualizar_historico_csv(df_datos)

    # 4. Limpiar datos.xlsx dejando solo FEC_ESTADO últimos 14 días
    filas_originales, filas_recientes, filas_eliminadas = limpiar_datos_xlsx(df_datos)

    # 5. Eliminar backups mayores a 30 días
    backups_eliminados = eliminar_backups_antiguos()

    escribir_log(
        f"OK | Mantenimiento completado | "
        f"Filas leídas datos.xlsx: {filas_leidas} | "
        f"Filas histórico CSV final: {filas_historico_final} | "
        f"Filas conservadas en datos.xlsx: {filas_recientes} | "
        f"Filas eliminadas de datos.xlsx: {filas_eliminadas} | "
        f"Backups eliminados: {backups_eliminados} | "
        f"Backup creado: {archivo_backup.name}"
    )

    print("Mantenimiento completado correctamente.")
    print(f"Filas leídas: {filas_leidas}")
    print(f"Filas conservadas en datos.xlsx: {filas_recientes}")
    print(f"Filas eliminadas de datos.xlsx: {filas_eliminadas}")
    print(f"Histórico CSV: {archivo_historico_csv}")
    print(f"Backup creado: {archivo_backup}")

except Exception as e:
    escribir_log(f"ERROR | No se pudo ejecutar mantenimiento | Detalle: {e}")
    print(f"Ocurrió un error: {e}")