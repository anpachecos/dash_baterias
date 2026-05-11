import pandas as pd
from pathlib import Path
from datetime import datetime
import shutil
from openpyxl import load_workbook

# ==== CONFIGURACIÓN ====
carpeta_base =""
archivo_limpio = carpeta_base / "datos_limpios.xlsx"
archivo_dashboard = carpeta_base / "dashboard_baterias.html"
archivo_datos = carpeta_base / "datos.xlsx"

carpeta_temp = carpeta_base / "temp"
carpeta_logs = carpeta_base / "Logs"

carpeta_temp.mkdir(exist_ok=True)
carpeta_logs.mkdir(exist_ok=True)

archivo_log = carpeta_logs / "logs_limpieza_datos.txt"


# ==== LOG ====
def escribir_log(mensaje):
    fecha = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    with open(archivo_log, "a", encoding="utf-8") as log:
        log.write(f"{fecha} | {mensaje}\n")


# ==== LIMPIAR CARPETA TEMP ====
def limpiar_carpeta_temp():
    carpeta_temp.mkdir(exist_ok=True)

    for archivo in carpeta_temp.glob("*.xlsx"):
        try:
            archivo.unlink()
        except Exception as e:
            escribir_log(
                f"ADVERTENCIA | No se pudo eliminar temporal {archivo.name} | Detalle: {e}"
            )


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


# ==== ELIMINAR DUPLICADOS ====
def eliminar_duplicados(df):
    filas_antes = len(df)

    columnas_clave = ["AMID", "FECHA_HORA_ESTADO", "BATERIA"]

    columnas_clave_existentes = [
        col for col in columnas_clave
        if col in df.columns
    ]

    if columnas_clave_existentes:
        df = df.drop_duplicates(
            subset=columnas_clave_existentes,
            keep="last"
        )
    else:
        df = df.drop_duplicates(keep="last")

    filas_despues = len(df)
    duplicados_eliminados = filas_antes - filas_despues

    return df, duplicados_eliminados


# ==== LIMPIEZA ====
def limpiar_datos():
    archivo_origen = Path(archivo_datos)

    # Limpiar temporales anteriores para dejar solo el nuevo
    limpiar_carpeta_temp()

    if not archivo_origen.exists():
        raise FileNotFoundError(f"No existe el archivo: {archivo_origen}")

    # Crear copia temporal para no leer directamente datos.xlsx
    fecha_temp = datetime.now().strftime("%Y%m%d_%H%M%S")
    archivo_temp = carpeta_temp / f"datos_temp_{fecha_temp}.xlsx"

    shutil.copy2(archivo_origen, archivo_temp)

    # Leer copia temporal
    df = pd.read_excel(archivo_temp)

    filas_originales = len(df)

    # Eliminar columnas que no quieres conservar
    columnas_eliminar = [
        "FEC_DESCARGA",
        "FEC_ESTADO",
        "PATENTE",
        "NOMBRE",
        "FECHA_HORA",
        "FECHA_CAPTURA",
        "BUSID",
        "OP",
        "VERSION",
        "TD01",
        "TD04",
        "TABLA",
        "VER_TABLA"
    ]

    columnas_existentes_para_eliminar = [
        col for col in columnas_eliminar
        if col in df.columns
    ]

    df = df.drop(columns=columnas_existentes_para_eliminar)

    # Separar FECHA_HORA_ESTADO en día, mes, año y hora
    if "FECHA_HORA_ESTADO" in df.columns:
        df["FECHA_HORA_ESTADO_DT"] = pd.to_datetime(
            df["FECHA_HORA_ESTADO"],
            format="%d-%m-%Y %H:%M:%S",
            errors="coerce"
        )

        df["DIA"] = df["FECHA_HORA_ESTADO_DT"].dt.day
        df["MES"] = df["FECHA_HORA_ESTADO_DT"].dt.month
        df["AÑO"] = df["FECHA_HORA_ESTADO_DT"].dt.year
        df["HORA"] = df["FECHA_HORA_ESTADO_DT"].dt.strftime("%H:%M:%S")

        # Eliminar columna auxiliar
        df = df.drop(columns=["FECHA_HORA_ESTADO_DT"])

    else:
        escribir_log("ADVERTENCIA | No existe la columna FECHA_HORA_ESTADO.")

    # ==== ELIMINAR DUPLICADOS ANTES DE GUARDAR ====
    df, duplicados_eliminados = eliminar_duplicados(df)

    # Guardar archivo limpio ya sin duplicados
    df.to_excel(archivo_limpio, index=False)

    ajustar_excel(archivo_limpio)

    escribir_log(
        f"OK | Limpieza completada | "
        f"Filas leídas: {filas_originales} | "
        f"Duplicados eliminados: {duplicados_eliminados} | "
        f"Filas finales: {len(df)} | "
        f"Columnas eliminadas: {columnas_existentes_para_eliminar} | "
        f"Archivo generado: {archivo_limpio.name}"
    )

    print("Limpieza completada correctamente.")
    print(f"Filas procesadas: {filas_originales}")
    print(f"Duplicados eliminados: {duplicados_eliminados}")
    print(f"Filas finales: {len(df)}")
    print(f"Archivo limpio generado: {archivo_limpio}")


# ==== EJECUTAR ====
try:
    limpiar_datos()

except Exception as e:
    escribir_log(f"ERROR | No se pudo limpiar datos | Detalle: {e}")
    print(f"Ocurrió un error: {e}")