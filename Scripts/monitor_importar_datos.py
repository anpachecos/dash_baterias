import subprocess
import threading
from pathlib import Path
from datetime import datetime, timedelta
import tkinter as tk
from tkinter import ttk
import traceback

# ==== CONFIGURACIÓN ====
EJECUTAR_AL_ABRIR = True

PYTHON_EXE = ""

CARPETA_SCRIPTS = ""

SCRIPTS_MEDIA_HORA = [
    "importar_datos.py",
    "limpiar_datos.py",
    "generar_dashboard.py"
]

SCRIPT_MANTENIMIENTO = "mantenimiento_historico.py"

HORA_MANTENIMIENTO = 18
MINUTO_MANTENIMIENTO = 15


# ==== RUTAS ====
carpeta_actual = Path(CARPETA_SCRIPTS)

proxima_ejecucion = None
proximo_mantenimiento = None
ejecutando = False


# ==== CALCULAR PRÓXIMA MEDIA HORA ====
def calcular_proxima_media_hora():
    ahora = datetime.now()

    if ahora.minute < 30:
        return ahora.replace(minute=30, second=0, microsecond=0)
    else:
        return (ahora + timedelta(hours=1)).replace(minute=0, second=0, microsecond=0)


# ==== CALCULAR PRÓXIMO MANTENIMIENTO ====
def calcular_proximo_mantenimiento():
    ahora = datetime.now()

    mantenimiento = ahora.replace(
        hour=HORA_MANTENIMIENTO,
        minute=MINUTO_MANTENIMIENTO,
        second=0,
        microsecond=0
    )

    if mantenimiento <= ahora:
        mantenimiento += timedelta(days=1)

    return mantenimiento


# ==== EJECUTAR UN SCRIPT ====
def ejecutar_script(nombre_script):
    ruta_script = carpeta_actual / nombre_script

    if not Path(PYTHON_EXE).exists():
        raise FileNotFoundError(f"No se encontró Python en: {PYTHON_EXE}")

    if not carpeta_actual.exists():
        raise FileNotFoundError(f"No se encontró la carpeta de scripts: {carpeta_actual}")

    if not ruta_script.exists():
        raise FileNotFoundError(f"No se encontró el archivo: {ruta_script}")

    resultado = subprocess.run(
        [PYTHON_EXE, str(ruta_script)],
        cwd=str(carpeta_actual),
        capture_output=True,
        text=True
    )

    if resultado.returncode != 0:
        print(f"==== ERROR EN {nombre_script} STDOUT ====")
        print(resultado.stdout)
        print(f"==== ERROR EN {nombre_script} STDERR ====")
        print(resultado.stderr)

        raise RuntimeError(f"Falló {nombre_script}. Revisa sus logs.")

    return resultado


# ==== VENTANA ====
root = tk.Tk()
root.title("Monitor datos")
root.geometry("390x210")
root.resizable(True, True)
root.attributes("-topmost", True)

estado_var = tk.StringVar(value="Iniciando monitor...")
ultima_var = tk.StringVar(value="Última ejecución: aún no ejecutado")
proxima_var = tk.StringVar(value="Próxima actualización: calculando...")
mantenimiento_var = tk.StringVar(value="Mantenimiento diario: calculando...")
contador_var = tk.StringVar(value="")
resultado_var = tk.StringVar(value="")


# ==== EJECUTAR PROCESO CADA MEDIA HORA ====
def ejecutar_proceso_media_hora():
    global ejecutando, proxima_ejecucion

    if ejecutando:
        return

    ejecutando = True
    estado_var.set("Ejecutando actualización...")
    resultado_var.set("")

    def tarea():
        global ejecutando, proxima_ejecucion

        try:
            for script in SCRIPTS_MEDIA_HORA:
                estado_var.set(f"Ejecutando {script}...")
                root.update_idletasks()
                ejecutar_script(script)

            fin = datetime.now()
            ultima_var.set(f"Última ejecución: {fin.strftime('%d-%m-%Y %H:%M:%S')}")
            estado_var.set("Actualización completada correctamente.")
            resultado_var.set("Estado: OK")

        except Exception as e:
            estado_var.set("Error en actualización.")
            resultado_var.set(f"Error: {e}")

            print("==== ERROR MONITOR ====")
            print(traceback.format_exc())

        finally:
            ejecutando = False
            proxima_ejecucion = calcular_proxima_media_hora()
            proxima_var.set(
                f"Próxima actualización: {proxima_ejecucion.strftime('%d-%m-%Y %H:%M:%S')}"
            )

    threading.Thread(target=tarea, daemon=True).start()


# ==== EJECUTAR MANTENIMIENTO DIARIO ====
def ejecutar_mantenimiento_diario():
    global ejecutando, proximo_mantenimiento

    if ejecutando:
        return

    ejecutando = True
    estado_var.set("Ejecutando mantenimiento diario...")
    resultado_var.set("")

    def tarea():
        global ejecutando, proximo_mantenimiento

        try:
            ejecutar_script(SCRIPT_MANTENIMIENTO)

            # Después del mantenimiento, regenerar limpieza y dashboard
            estado_var.set("Regenerando limpieza...")
            root.update_idletasks()
            ejecutar_script("limpiar_datos.py")

            estado_var.set("Regenerando dashboard...")
            root.update_idletasks()
            ejecutar_script("generar_dashboard.py")

            fin = datetime.now()
            ultima_var.set(f"Último mantenimiento: {fin.strftime('%d-%m-%Y %H:%M:%S')}")
            estado_var.set("Mantenimiento completado correctamente.")
            resultado_var.set("Mantenimiento: OK")

        except Exception as e:
            estado_var.set("Error en mantenimiento.")
            resultado_var.set(f"Error: {e}")

            print("==== ERROR MANTENIMIENTO ====")
            print(traceback.format_exc())

        finally:
            ejecutando = False
            proximo_mantenimiento = calcular_proximo_mantenimiento()
            mantenimiento_var.set(
                f"Mantenimiento diario: {proximo_mantenimiento.strftime('%d-%m-%Y %H:%M:%S')}"
            )

    threading.Thread(target=tarea, daemon=True).start()


# ==== ACTUALIZAR CONTADOR ====
def actualizar_contador():
    global proxima_ejecucion, proximo_mantenimiento

    ahora = datetime.now()

    if ahora >= proxima_ejecucion and not ejecutando:
        ejecutar_proceso_media_hora()

    if ahora >= proximo_mantenimiento and not ejecutando:
        ejecutar_mantenimiento_diario()

    restante = proxima_ejecucion - ahora

    if restante.total_seconds() > 0:
        minutos = int(restante.total_seconds() // 60)
        segundos = int(restante.total_seconds() % 60)
        contador_var.set(f"Faltan: {minutos:02d}:{segundos:02d}")
    else:
        contador_var.set("Ejecutando...")

    root.after(1000, actualizar_contador)


# ==== BOTONES ====
def ejecutar_ahora():
    ejecutar_proceso_media_hora()


def ejecutar_mantenimiento_ahora():
    ejecutar_mantenimiento_diario()


def salir():
    root.destroy()


# ==== INTERFAZ ====
frame = ttk.Frame(root, padding=8)
frame.pack(fill="both", expand=True)

titulo = ttk.Label(
    frame,
    text="Monitor actualización",
    font=("Segoe UI", 10, "bold")
)
titulo.pack(pady=(0, 5))

label_estado = ttk.Label(frame, textvariable=estado_var, font=("Segoe UI", 8))
label_estado.pack(pady=1)

label_ultima = ttk.Label(frame, textvariable=ultima_var, font=("Segoe UI", 8))
label_ultima.pack(pady=1)

label_proxima = ttk.Label(frame, textvariable=proxima_var, font=("Segoe UI", 8))
label_proxima.pack(pady=1)

label_mantenimiento = ttk.Label(frame, textvariable=mantenimiento_var, font=("Segoe UI", 8))
label_mantenimiento.pack(pady=1)

label_contador = ttk.Label(frame, textvariable=contador_var, font=("Segoe UI", 9, "bold"))
label_contador.pack(pady=4)

label_resultado = ttk.Label(frame, textvariable=resultado_var, font=("Segoe UI", 8))
label_resultado.pack(pady=1)

botones = ttk.Frame(frame)
botones.pack(pady=5)

btn_ejecutar = ttk.Button(botones, text="Ejecutar ahora", command=ejecutar_ahora)
btn_ejecutar.grid(row=0, column=0, padx=3)

btn_mantenimiento = ttk.Button(botones, text="Mantención", command=ejecutar_mantenimiento_ahora)
btn_mantenimiento.grid(row=0, column=1, padx=3)

btn_salir = ttk.Button(botones, text="Salir", command=salir)
btn_salir.grid(row=0, column=2, padx=3)


# ==== INICIO ====
proxima_ejecucion = calcular_proxima_media_hora()
proximo_mantenimiento = calcular_proximo_mantenimiento()

proxima_var.set(
    f"Próxima actualización: {proxima_ejecucion.strftime('%d-%m-%Y %H:%M:%S')}"
)

mantenimiento_var.set(
    f"Mantenimiento diario: {proximo_mantenimiento.strftime('%d-%m-%Y %H:%M:%S')}"
)

if EJECUTAR_AL_ABRIR:
    ejecutar_proceso_media_hora()
else:
    estado_var.set("Monitor activo.")

actualizar_contador()
root.mainloop()