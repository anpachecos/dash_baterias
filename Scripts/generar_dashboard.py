import pandas as pd
from pathlib import Path
from datetime import datetime
import shutil
import json

# ==== CONFIGURACIÓN ====
archivo_limpio = "ingresar_aqui_el_nombre_del_archivo_limpio.xlsx"  

carpeta_base = Path(archivo_limpio).parent
archivo_limpio = carpeta_base / "datos_limpios.xlsx"
archivo_dashboard = carpeta_base / "dashboard_baterias.html"

carpeta_temp = carpeta_base / "temp"
carpeta_logs = carpeta_base / "Logs"

carpeta_temp.mkdir(exist_ok=True)
carpeta_logs.mkdir(exist_ok=True)

archivo_log = carpeta_logs / "logs_dashboard_baterias.txt"


# ==== LOG ====
def escribir_log(mensaje):
    fecha = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    with open(archivo_log, "a", encoding="utf-8") as log:
        log.write(f"{fecha} | {mensaje}\n")


# ==== LIMPIAR TEMP ====
def limpiar_carpeta_temp(carpeta_temp):
    carpeta_temp.mkdir(exist_ok=True)

    for archivo in carpeta_temp.glob("*.xlsx"):
        try:
            archivo.unlink()
        except Exception as e:
            print(f"No se pudo eliminar temporal {archivo}: {e}")


# ==== LEER DATOS DESDE COPIA TEMPORAL ====
def leer_datos():
    origen = Path(archivo_limpio)

    if not origen.exists():
        raise FileNotFoundError(f"No existe el archivo limpio: {origen}")

    limpiar_carpeta_temp(carpeta_temp)

    fecha_temp = datetime.now().strftime("%Y%m%d_%H%M%S")
    archivo_temp = carpeta_temp / f"datos_limpios_temp_{fecha_temp}.xlsx"

    shutil.copy2(origen, archivo_temp)

    df = pd.read_excel(archivo_temp)

    return df


# ==== PREPARAR DATOS ====
def preparar_datos(df):
    columnas_requeridas = [
        "AMID",
        "FECHA_HORA_ESTADO",
        "BATERIA",
        "DIA",
        "MES",
        "AÑO",
        "HORA"
    ]

    columnas_faltantes = [
        col for col in columnas_requeridas
        if col not in df.columns
    ]

    if columnas_faltantes:
        raise ValueError(f"Faltan columnas en datos_limpios.xlsx: {columnas_faltantes}")

    df = df.copy()

    df["AMID"] = (
        df["AMID"]
        .astype(str)
        .str.replace(".0", "", regex=False)
        .str.strip()
    )

    df["BATERIA"] = pd.to_numeric(df["BATERIA"], errors="coerce")

    df["FECHA_DT"] = pd.to_datetime(
        df["FECHA_HORA_ESTADO"],
        format="%d-%m-%Y %H:%M:%S",
        errors="coerce"
    )

    # BATERIA = 0 es válido. Solo se eliminan nulos reales.
    df = df.dropna(subset=["AMID", "FECHA_DT", "BATERIA"])

    df["BATERIA"] = df["BATERIA"].astype(float)

    df = df.sort_values(["AMID", "FECHA_DT"])

    datos = []

    for _, row in df.iterrows():
        fecha_dt = row["FECHA_DT"]
        bateria = row["BATERIA"]

        if pd.notna(bateria) and float(bateria).is_integer():
            bateria = int(bateria)
        else:
            bateria = float(bateria)

        datos.append({
            "amid": str(row["AMID"]),
            "fecha_hora_estado": fecha_dt.strftime("%d-%m-%Y %H:%M:%S"),
            "dt_iso": fecha_dt.strftime("%Y-%m-%dT%H:%M:%S"),
            "fecha_key": fecha_dt.strftime("%Y-%m-%d"),
            "fecha_label": fecha_dt.strftime("%d-%m-%Y"),
            "dia": int(fecha_dt.day),
            "mes": int(fecha_dt.month),
            "anio": int(fecha_dt.year),
            "hora": fecha_dt.strftime("%H:%M:%S"),
            "bateria": bateria
        })

    return datos


# ==== GENERAR HTML ====
def generar_html(datos):
    datos_json = json.dumps(datos, ensure_ascii=False)

    html = f"""
<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="UTF-8">
    <title>Dashboard Baterías Validadores</title>

    <style>
        body {{
            margin: 0;
            font-family: Segoe UI, Arial, sans-serif;
            background: #f4f6f8;
            color: #222;
        }}

        header {{
            background: #1f2937;
            color: white;
            padding: 16px 24px;
        }}

        header h1 {{
            margin: 0;
            font-size: 22px;
        }}

        header p {{
            margin: 4px 0 0 0;
            color: #d1d5db;
            font-size: 13px;
        }}

        .contenedor {{
            padding: 20px;
        }}

        .panel {{
            background: white;
            border-radius: 12px;
            padding: 16px;
            margin-bottom: 18px;
            box-shadow: 0 2px 8px rgba(0,0,0,0.08);
        }}

        .filtros,
        .tabla-controles {{
            display: flex;
            gap: 10px;
            flex-wrap: wrap;
            align-items: end;
        }}

        .grupo {{
            display: flex;
            flex-direction: column;
            gap: 5px;
        }}

        label {{
            font-size: 13px;
            font-weight: 600;
        }}

        input, select {{
            padding: 8px;
            border: 1px solid #cbd5e1;
            border-radius: 8px;
            min-width: 90px;
        }}

        input#inputAmid {{
            min-width: 180px;
        }}

        button {{
            padding: 9px 12px;
            border: none;
            border-radius: 8px;
            cursor: pointer;
            background: #e5e7eb;
            font-weight: 600;
        }}

        button:hover {{
            opacity: 0.9;
        }}

        .kpis {{
            display: grid;
            grid-template-columns: repeat(4, minmax(160px, 1fr));
            gap: 12px;
        }}

        .kpi {{
            background: #f9fafb;
            border-radius: 10px;
            padding: 12px;
            border: 1px solid #e5e7eb;
        }}

        .kpi .titulo {{
            font-size: 12px;
            color: #6b7280;
        }}

        .kpi .valor {{
            font-size: 22px;
            font-weight: 700;
            margin-top: 4px;
        }}

        .normal {{
            color: #166534;
        }}

        .revisar {{
            color: #b45309;
        }}

        .peligroso {{
            color: #b91c1c;
        }}

        .sin-hoy {{
            color: #b91c1c;
        }}

        .con-hoy {{
            color: #166534;
        }}

        .alerta-urgente {{
            margin-top: 12px;
            padding: 12px 14px;
            border-radius: 10px;
            background: #fee2e2;
            border: 1px solid #fca5a5;
            color: #7f1d1d;
            font-size: 13px;
        }}

        .alerta-urgente strong {{
            display: block;
            font-size: 15px;
            margin-bottom: 6px;
        }}

        .alerta-urgente ul {{
            margin: 6px 0 0 18px;
            padding: 0;
        }}

        .alerta-urgente li {{
            margin-bottom: 4px;
        }}

        .tabla-wrap {{
            overflow-x: auto;
            max-width: 100%;
        }}

        table {{
            border-collapse: collapse;
            width: 100%;
            table-layout: fixed;
            font-size: 10px;
            background: white;
        }}

        th, td {{
            border: 1px solid #d1d5db;
            padding: 3px 3px;
            text-align: center;
            white-space: nowrap;
        }}

        th {{
            background: #f3f4f6;
            font-size: 10px;
        }}

        th:first-child,
        td:first-child {{
            background: #f9fafb;
            font-weight: 700;
            width: 75px;
        }}

        .critica {{
            background: #fecaca;
            color: #7f1d1d;
            font-weight: 700;
        }}

        .baja {{
            background: #fed7aa;
        }}

        .media {{
            background: #fef3c7;
        }}

        .buena {{
            background: #dcfce7;
        }}

        .sin-dato {{
            color: #991b1b;
            background: #fee2e2;
            font-weight: 900;
            font-size: 14px;
        }}

        .mensaje {{
            color: #6b7280;
            font-size: 14px;
            margin-top: 8px;
        }}

        .footer {{
            color: #6b7280;
            font-size: 12px;
            margin-top: 8px;
        }}

        .graficos-grid {{
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 18px;
        }}

        .grafico-card {{
            background: white;
            border-radius: 12px;
            padding: 12px;
            border: 1px solid #e5e7eb;
        }}

        .grafico-card h3 {{
            margin: 0 0 8px 0;
            font-size: 16px;
        }}

        .chart-wrap {{
            width: 100%;
            overflow-x: hidden;
        }}

        svg {{
            width: 100%;
            height: 330px;
            background: white;
        }}

        .leyenda {{
            display: flex;
            gap: 14px;
            flex-wrap: wrap;
            font-size: 12px;
            color: #4b5563;
            margin-top: 6px;
        }}

        .leyenda-item {{
            display: flex;
            align-items: center;
            gap: 6px;
        }}

        .linea-real {{
            width: 22px;
            height: 3px;
            background: #2563eb;
            display: inline-block;
        }}

        .linea-esperada {{
            width: 22px;
            height: 3px;
            border-top: 3px dashed #f97316;
            display: inline-block;
        }}

        @media (max-width: 1000px) {{
            .graficos-grid {{
                grid-template-columns: 1fr;
            }}

            .kpis {{
                grid-template-columns: repeat(2, minmax(160px, 1fr));
            }}
        }}
    </style>
</head>

<body>
    <header>
        <h1>Dashboard de Baterías de Validadores</h1>
        <p>Visualización generada automáticamente desde datos_limpios.xlsx</p>
    </header>

    <div class="contenedor">

        <div class="panel">
            <div class="filtros">
                <div class="grupo">
                    <label for="inputAmid">AMID / Validador</label>
                    <input id="inputAmid" type="text" placeholder="Ej: 7400637">
                </div>

                <div class="grupo">
                    <label>&nbsp;</label>
                    <button onclick="actualizarVistaCompleta()">Actualizar</button>
                </div>
            </div>

            <div class="footer" id="infoGeneral"></div>

            <div id="alertaCaidasUrgentes" class="alerta-urgente" style="display:none;"></div>
        </div>

        <div class="panel">
            <div class="kpis">
                <div class="kpi">
                    <div class="titulo">Última batería</div>
                    <div class="valor" id="kpiUltima">-</div>
                </div>

                <div class="kpi">
                    <div class="titulo">Caída máxima último día</div>
                    <div class="valor" id="kpiCaidaMaxima">-</div>
                </div>

                <div class="kpi">
                    <div class="titulo">Estatus hoy</div>
                    <div class="valor" id="kpiEstadoHoy">-</div>
                </div>

                <div class="kpi">
                    <div class="titulo">Última fecha estado</div>
                    <div class="valor" id="kpiFecha" style="font-size:14px;">-</div>
                </div>
            </div>
        </div>

        <div class="panel">
            <h2>Reporte por medias horas</h2>

            <div class="tabla-controles">
                <div class="grupo">
                    <label for="selectDia">Día</label>
                    <select id="selectDia" onchange="actualizarPorCambioFecha()"></select>
                </div>

                <div class="grupo">
                    <label for="selectMes">Mes</label>
                    <select id="selectMes" onchange="actualizarMesesDiasYTabla()"></select>
                </div>

                <div class="grupo">
                    <label for="selectAnio">Año</label>
                    <select id="selectAnio" onchange="actualizarAniosMesesDiasYTabla()"></select>
                </div>

                <div class="grupo">
                    <label for="selectHoraDesde">Desde</label>
                    <select id="selectHoraDesde" onchange="actualizarTodo(false)"></select>
                </div>

                <div class="grupo">
                    <label for="selectHoraHasta">Hasta</label>
                    <select id="selectHoraHasta" onchange="actualizarTodo(false)"></select>
                </div>

                <div class="grupo">
                    <label>&nbsp;</label>
                    <button onclick="sugerirHorarioTabla(); actualizarTodo(false);">Sugerir horario</button>
                </div>

                <div class="grupo">
                    <label>&nbsp;</label>
                    <button onclick="mostrarTodasLasHoras(); actualizarTodo(false);">Todas las horas</button>
                </div>
            </div>

            <p class="mensaje">
                La tabla se ajusta al día seleccionado. Al actualizar, se sugiere automáticamente un rango horario según las lecturas de ese día.
            </p>

            <div class="tabla-wrap" id="tablaMediasHoras"></div>
        </div>

        <div class="panel">
            <h2>Visualización de batería</h2>

            <div class="graficos-grid">
                <div class="grafico-card">
                    <h3>Hoy</h3>
                    <div class="chart-wrap">
                        <svg id="graficoHoy" viewBox="0 0 520 330"></svg>
                    </div>
                    <div class="leyenda">
                        <div class="leyenda-item"><span class="linea-real"></span> Batería real</div>
                        <div class="leyenda-item" id="leyendaEsperada"><span class="linea-esperada"></span> Curva esperada -3 pts cada 30 min</div>
                    </div>
                    <div class="mensaje" id="mensajeGraficoHoy"></div>
                </div>

                <div class="grafico-card">
                    <h3>Últimos datos disponibles</h3>
                    <div class="chart-wrap">
                        <svg id="graficoUltimos" viewBox="0 0 520 330"></svg>
                    </div>
                    <div class="leyenda">
                        <div class="leyenda-item"><span class="linea-real"></span> Últimas lecturas</div>
                    </div>
                    <div class="mensaje" id="mensajeGraficoUltimos"></div>
                </div>
            </div>
        </div>

    </div>

<script>
const DATA = {datos_json};

const inputAmid = document.getElementById("inputAmid");
const selectDia = document.getElementById("selectDia");
const selectMes = document.getElementById("selectMes");
const selectAnio = document.getElementById("selectAnio");
const selectHoraDesde = document.getElementById("selectHoraDesde");
const selectHoraHasta = document.getElementById("selectHoraHasta");

function parseDateLocal(iso) {{
    return new Date(iso);
}}

function pad(n) {{
    return String(n).padStart(2, "0");
}}

function fechaKey(date) {{
    return date.getFullYear() + "-" + pad(date.getMonth() + 1) + "-" + pad(date.getDate());
}}

function fechaLabelDesdeKey(key) {{
    const partes = key.split("-");
    return partes[2] + "-" + partes[1] + "-" + partes[0];
}}

function horaLabel(date) {{
    return pad(date.getHours()) + ":" + pad(date.getMinutes());
}}

function fechaHoraLabel(date) {{
    return pad(date.getDate()) + "-" + pad(date.getMonth() + 1) + " " + horaLabel(date);
}}

function formatearBateria(valor) {{
    if (valor === null || valor === undefined || valor === "" || Number.isNaN(Number(valor))) {{
        return "-";
    }}

    const n = Number(valor);

    if (Number.isInteger(n)) {{
        return n + "%";
    }}

    return n.toFixed(1) + "%";
}}

function obtenerAmid() {{
    return inputAmid.value.trim();
}}

function datosAmidCompleto() {{
    const amid = obtenerAmid();

    if (!amid) return [];

    return DATA
        .filter(d => String(d.amid) === String(amid))
        .map(d => ({{
            ...d,
            dt: parseDateLocal(d.dt_iso)
        }}))
        .sort((a, b) => a.dt - b.dt);
}}

function datosDeHoy() {{
    const hoy = fechaKey(new Date());

    return datosAmidCompleto()
        .filter(d => fechaKey(d.dt) === hoy);
}}

function obtenerUltimoDiaConDatos() {{
    const datos = datosAmidCompleto();

    if (datos.length === 0) return "";

    return fechaKey(datos[datos.length - 1].dt);
}}

function datosUltimoDiaConDatos() {{
    const ultimoDia = obtenerUltimoDiaConDatos();

    if (!ultimoDia) return [];

    return datosAmidCompleto()
        .filter(d => fechaKey(d.dt) === ultimoDia);
}}

function obtenerFechaTablaKey() {{
    const anio = selectAnio.value;
    const mes = pad(selectMes.value);
    const dia = pad(selectDia.value);

    if (!anio || !mes || !dia) return "";

    return `${{anio}}-${{mes}}-${{dia}}`;
}}

function datosFechaTabla() {{
    const key = obtenerFechaTablaKey();

    if (!key) return [];

    return datosAmidCompleto()
        .filter(d => fechaKey(d.dt) === key);
}}

function redondearMediaHora(date) {{
    const d = new Date(date);
    d.setSeconds(0, 0);

    const minutos = d.getMinutes();

    if (minutos < 15) {{
        d.setMinutes(0);
    }} else if (minutos < 45) {{
        d.setMinutes(30);
    }} else {{
        d.setHours(d.getHours() + 1);
        d.setMinutes(0);
    }}

    return d;
}}

function diferenciaMs(a, b) {{
    return Math.abs(a.getTime() - b.getTime());
}}

function generarSlotsDiaCompleto() {{
    const slots = [];

    for (let h = 0; h < 24; h++) {{
        slots.push(pad(h) + ":00");
        slots.push(pad(h) + ":30");
    }}

    return slots;
}}

function minutosDeSlot(slot) {{
    const partes = slot.split(":");
    return Number(partes[0]) * 60 + Number(partes[1]);
}}

function obtenerSlotsTabla() {{
    const slots = generarSlotsDiaCompleto();

    const desde = selectHoraDesde.value || "07:00";
    const hasta = selectHoraHasta.value || "18:30";

    const minDesde = minutosDeSlot(desde);
    const minHasta = minutosDeSlot(hasta);

    if (minDesde <= minHasta) {{
        return slots.filter(s => minutosDeSlot(s) >= minDesde && minutosDeSlot(s) <= minHasta);
    }}

    return slots.filter(s => minutosDeSlot(s) >= minDesde || minutosDeSlot(s) <= minHasta);
}}

function cargarSelectHoras() {{
    const slots = generarSlotsDiaCompleto();

    selectHoraDesde.innerHTML = "";
    selectHoraHasta.innerHTML = "";

    slots.forEach(slot => {{
        const optionDesde = document.createElement("option");
        optionDesde.value = slot;
        optionDesde.textContent = slot;
        selectHoraDesde.appendChild(optionDesde);

        const optionHasta = document.createElement("option");
        optionHasta.value = slot;
        optionHasta.textContent = slot;
        selectHoraHasta.appendChild(optionHasta);
    }});

    selectHoraDesde.value = "07:00";
    selectHoraHasta.value = "18:30";
}}

function sugerirHorarioTabla() {{
    const datos = datosFechaTabla();

    if (datos.length === 0) {{
        selectHoraDesde.value = "07:00";
        selectHoraHasta.value = "18:30";
        return;
    }}

    const bloques = datos.map(d => redondearMediaHora(d.dt));
    bloques.sort((a, b) => a - b);

    const primero = bloques[0];
    const ultimo = bloques[bloques.length - 1];

    selectHoraDesde.value = horaLabel(primero);
    selectHoraHasta.value = horaLabel(ultimo);
}}

function mostrarTodasLasHoras() {{
    selectHoraDesde.value = "00:00";
    selectHoraHasta.value = "23:30";
}}

function obtenerFechasDisponiblesAmid() {{
    const datos = datosAmidCompleto();
    const hoy = new Date();

    const fechas = datos.map(d => ({{
        anio: d.dt.getFullYear(),
        mes: d.dt.getMonth() + 1,
        dia: d.dt.getDate(),
        key: fechaKey(d.dt)
    }}));

    fechas.push({{
        anio: hoy.getFullYear(),
        mes: hoy.getMonth() + 1,
        dia: hoy.getDate(),
        key: fechaKey(hoy)
    }});

    const keys = new Set();
    const unicas = [];

    fechas.forEach(f => {{
        if (!keys.has(f.key)) {{
            keys.add(f.key);
            unicas.push(f);
        }}
    }});

    return unicas.sort((a, b) => a.key.localeCompare(b.key));
}}

function actualizarSelectorFechaTabla(forzarHoy=true) {{
    const fechas = obtenerFechasDisponiblesAmid();

    const fechaHoy = new Date();
    const hoyKey = fechaKey(fechaHoy);

    const valorActual = obtenerFechaTablaKey();

    selectAnio.innerHTML = "";
    selectMes.innerHTML = "";
    selectDia.innerHTML = "";

    if (fechas.length === 0) return;

    const anios = Array.from(new Set(fechas.map(f => f.anio))).sort((a, b) => a - b);

    anios.forEach(anio => {{
        const option = document.createElement("option");
        option.value = anio;
        option.textContent = anio;
        selectAnio.appendChild(option);
    }});

    let fechaObjetivo = fechas[fechas.length - 1];

    const fechaHoyDisponible = fechas.find(f => f.key === hoyKey);

    if (forzarHoy && fechaHoyDisponible) {{
        fechaObjetivo = fechaHoyDisponible;
    }} else if (valorActual) {{
        const existente = fechas.find(f => f.key === valorActual);
        if (existente) {{
            fechaObjetivo = existente;
        }}
    }}

    selectAnio.value = fechaObjetivo.anio;
    actualizarMesesPorAnio(false);
    selectMes.value = fechaObjetivo.mes;
    actualizarDiasPorMesAnio(false);
    selectDia.value = fechaObjetivo.dia;
}}

function actualizarMesesPorAnio(resetear=true) {{
    const fechas = obtenerFechasDisponiblesAmid();
    const anio = Number(selectAnio.value);

    const meses = Array.from(new Set(
        fechas
            .filter(f => f.anio === anio)
            .map(f => f.mes)
    )).sort((a, b) => a - b);

    const valorAnterior = Number(selectMes.value);

    selectMes.innerHTML = "";

    meses.forEach(mes => {{
        const option = document.createElement("option");
        option.value = mes;
        option.textContent = mes;
        selectMes.appendChild(option);
    }});

    if (!resetear && meses.includes(valorAnterior)) {{
        selectMes.value = valorAnterior;
    }} else if (meses.length > 0) {{
        selectMes.value = meses[meses.length - 1];
    }}
}}

function actualizarDiasPorMesAnio(resetear=true) {{
    const fechas = obtenerFechasDisponiblesAmid();
    const anio = Number(selectAnio.value);
    const mes = Number(selectMes.value);

    const dias = Array.from(new Set(
        fechas
            .filter(f => f.anio === anio && f.mes === mes)
            .map(f => f.dia)
    )).sort((a, b) => a - b);

    const valorAnterior = Number(selectDia.value);

    selectDia.innerHTML = "";

    dias.forEach(dia => {{
        const option = document.createElement("option");
        option.value = dia;
        option.textContent = dia;
        selectDia.appendChild(option);
    }});

    if (!resetear && dias.includes(valorAnterior)) {{
        selectDia.value = valorAnterior;
    }} else if (dias.length > 0) {{
        selectDia.value = dias[dias.length - 1];
    }}
}}

function actualizarPorCambioFecha() {{
    sugerirHorarioTabla();
    actualizarTodo(false);
}}

function actualizarMesesDiasYTabla() {{
    actualizarDiasPorMesAnio();
    sugerirHorarioTabla();
    actualizarTodo(false);
}}

function actualizarAniosMesesDiasYTabla() {{
    actualizarMesesPorAnio();
    actualizarDiasPorMesAnio();
    sugerirHorarioTabla();
    actualizarTodo(false);
}}

function calcularCaidaMaxima(datos) {{
    let caidaMaxima = 0;

    for (let i = 1; i < datos.length; i++) {{
        const anterior = Number(datos[i - 1].bateria);
        const actual = Number(datos[i].bateria);

        const diferencia = anterior - actual;

        if (diferencia > caidaMaxima) {{
            caidaMaxima = diferencia;
        }}
    }}

    return caidaMaxima;
}}

function clasificarCaida(caida) {{
    if (caida <= 4) {{
        return {{
            texto: `${{caida}} pts - Normal`,
            clase: "normal"
        }};
    }}

    if (caida <= 10) {{
        return {{
            texto: `${{caida}} pts - Revisar`,
            clase: "revisar"
        }};
    }}

    return {{
        texto: `${{caida}} pts - Peligroso`,
        clase: "peligroso"
    }};
}}

function detectarCaidasUrgentes() {{
    const datos = datosAmidCompleto();
    const caidas = [];

    for (let i = 1; i < datos.length; i++) {{
        const anterior = datos[i - 1];
        const actual = datos[i];

        const bateriaAnterior = Number(anterior.bateria);
        const bateriaActual = Number(actual.bateria);

        const diferencia = bateriaAnterior - bateriaActual;

        // SOLO casos urgentes: caída mayor a 10 puntos
        if (diferencia > 10) {{
            caidas.push({{
                fecha: actual.fecha_label,
                bateriaAnterior: bateriaAnterior,
                bateriaActual: bateriaActual,
                diferencia: diferencia,
                horaAnterior: anterior.hora,
                horaActual: actual.hora
            }});
        }}
    }}

    return caidas;
}}

function actualizarAlertaCaidasUrgentes() {{
    const contenedor = document.getElementById("alertaCaidasUrgentes");
    const caidas = detectarCaidasUrgentes();

    if (caidas.length === 0) {{
        contenedor.style.display = "none";
        contenedor.innerHTML = "";
        return;
    }}

    contenedor.style.display = "block";

    let html = "<strong>Alerta: bajadas urgentes de batería detectadas</strong>";
    html += "<ul>";

    caidas.forEach(c => {{
        html += `<li>${{c.fecha}} -> Batería bajó de ${{c.bateriaAnterior}}% a ${{c.bateriaActual}}% entre ${{c.horaAnterior}} y ${{c.horaActual}}. Caída: ${{c.diferencia}} pts.</li>`;
    }});

    html += "</ul>";

    contenedor.innerHTML = html;
}}

function actualizarKpis() {{
    const datos = datosAmidCompleto();
    const datosHoy = datosDeHoy();
    const datosUltimoDia = datosUltimoDiaConDatos();

    if (datos.length === 0) {{
        document.getElementById("kpiUltima").textContent = "-";
        document.getElementById("kpiFecha").textContent = "-";
        document.getElementById("kpiCaidaMaxima").textContent = "-";
        document.getElementById("kpiCaidaMaxima").className = "valor";
    }} else {{
        const ultimoGlobal = datos[datos.length - 1];

        document.getElementById("kpiUltima").textContent = formatearBateria(ultimoGlobal.bateria);
        document.getElementById("kpiFecha").textContent = ultimoGlobal.fecha_hora_estado;

        const caidaMaxima = calcularCaidaMaxima(datosUltimoDia);
        const caidaInfo = clasificarCaida(caidaMaxima);

        const kpiCaida = document.getElementById("kpiCaidaMaxima");
        kpiCaida.textContent = caidaInfo.texto;
        kpiCaida.className = "valor " + caidaInfo.clase;
    }}

    const kpiEstado = document.getElementById("kpiEstadoHoy");

    if (datosHoy.length === 0) {{
        kpiEstado.textContent = "SIN DATOS HOY";
        kpiEstado.className = "valor sin-hoy";
    }} else {{
        kpiEstado.textContent = "VALIDADOR CON ESTATUS";
        kpiEstado.className = "valor con-hoy";
    }}
}}

function claseBateria(valor) {{
    if (valor === null || valor === undefined || valor === "" || Number.isNaN(Number(valor))) {{
        return "sin-dato";
    }}

    const n = Number(valor);

    if (n <= 20) return "critica";
    if (n <= 40) return "baja";
    if (n <= 70) return "media";
    return "buena";
}}

function construirTablaMediasHoras() {{
    const contenedor = document.getElementById("tablaMediasHoras");
    const amid = obtenerAmid();
    const diaSeleccionado = obtenerFechaTablaKey();

    if (!amid || !diaSeleccionado) {{
        contenedor.innerHTML = "<p class='mensaje'>Selecciona un AMID y una fecha.</p>";
        return;
    }}

    const datos = datosFechaTabla();

    if (datos.length === 0) {{
        const hoy = fechaKey(new Date());

        if (diaSeleccionado === hoy) {{
            contenedor.innerHTML = "<p class='mensaje'>No hay datos hoy para este validador.</p>";
        }} else {{
            contenedor.innerHTML = "<p class='mensaje'>No hay datos para la fecha seleccionada.</p>";
        }}

        return;
    }}

    const slots = obtenerSlotsTabla();
    const mapa = new Map();

    datos.forEach(d => {{
        const bloque = redondearMediaHora(d.dt);
        const keyHora = horaLabel(bloque);
        const distancia = diferenciaMs(d.dt, bloque);

        if (!mapa.has(keyHora)) {{
            mapa.set(keyHora, {{ valor: d.bateria, distancia, dt: d.dt }});
        }} else {{
            const actual = mapa.get(keyHora);

            if (
                distancia < actual.distancia ||
                (distancia === actual.distancia && d.dt > actual.dt)
            ) {{
                mapa.set(keyHora, {{ valor: d.bateria, distancia, dt: d.dt }});
            }}
        }}
    }});

    let html = "<table>";
    html += "<thead><tr>";
    html += "<th>AMID</th>";

    slots.forEach(slot => {{
        html += `<th>${{slot}}</th>`;
    }});

    html += "</tr></thead>";
    html += "<tbody><tr>";
    html += `<td>${{amid}}</td>`;

    slots.forEach(slot => {{
        const item = mapa.get(slot);
        const valor = item ? item.valor : null;
        const clase = claseBateria(valor);
        const texto = formatearBateria(valor);

        html += `<td class="${{clase}}">${{texto}}</td>`;
    }});

    html += "</tr></tbody></table>";

    contenedor.innerHTML = html;
}}

function prepararPuntosPorBloque(datos, usarFechaHora=false) {{
    const porBloque = new Map();

    datos.forEach(d => {{
        const bloque = redondearMediaHora(d.dt);
        const key = fechaKey(bloque) + " " + horaLabel(bloque);
        const distancia = diferenciaMs(d.dt, bloque);

        if (!porBloque.has(key)) {{
            porBloque.set(key, {{ d, bloque, distancia }});
        }} else {{
            const actual = porBloque.get(key);

            if (
                distancia < actual.distancia ||
                (distancia === actual.distancia && d.dt > actual.d.dt)
            ) {{
                porBloque.set(key, {{ d, bloque, distancia }});
            }}
        }}
    }});

    return Array.from(porBloque.values())
        .sort((a, b) => a.bloque - b.bloque)
        .map(item => ({{
            x: usarFechaHora ? fechaHoraLabel(item.bloque) : horaLabel(item.bloque),
            y: item.d.bateria,
            dt: item.bloque
        }}));
}}

function prepararUltimosPuntos(datos, cantidad=30) {{
    return datos
        .slice(-cantidad)
        .map(d => ({{
            x: fechaHoraLabel(d.dt),
            y: d.bateria,
            dt: d.dt
        }}));
}}

function prepararCurvaEsperada(puntos) {{
    if (puntos.length < 2) {{
        return [];
    }}

    const primerPunto = puntos[0];
    const primerValor = Number(primerPunto.y);
    const primeraFecha = primerPunto.dt;

    return puntos.map((p) => {{
        const diferenciaMs = p.dt.getTime() - primeraFecha.getTime();
        const mediasHorasTranscurridas = Math.round(diferenciaMs / (30 * 60 * 1000));
        const esperado = Math.max(0, primerValor - (mediasHorasTranscurridas * 3));

        return {{
            x: p.x,
            y: esperado,
            dt: p.dt
        }};
    }});
}}

function dibujarGrafico(svgId, mensajeId, puntos, opciones) {{
    const svg = document.getElementById(svgId);
    const mensaje = document.getElementById(mensajeId);

    svg.innerHTML = "";

    const W = 520;
    const H = 330;
    const margin = {{ left: 50, right: 20, top: 20, bottom: 60 }};
    const plotW = W - margin.left - margin.right;
    const plotH = H - margin.top - margin.bottom;

    if (puntos.length === 0) {{
        mensaje.textContent = opciones.mensajeVacio;
        return;
    }}

    mensaje.textContent = "";

    function sx(i) {{
        if (puntos.length === 1) return margin.left + plotW / 2;
        return margin.left + (i / (puntos.length - 1)) * plotW;
    }}

    function sy(v) {{
        return margin.top + plotH - (v / 100) * plotH;
    }}

    svg.insertAdjacentHTML("beforeend", `
        <rect x="0" y="0" width="${{W}}" height="${{H}}" fill="white"></rect>
    `);

    for (let y = 0; y <= 100; y += 20) {{
        const yy = sy(y);

        svg.insertAdjacentHTML("beforeend", `
            <line x1="${{margin.left}}" y1="${{yy}}" x2="${{W - margin.right}}" y2="${{yy}}"
                  stroke="#e5e7eb" stroke-width="1"></line>
            <text x="${{margin.left - 8}}" y="${{yy + 4}}" text-anchor="end"
                  font-size="10" fill="#4b5563">${{y}}%</text>
        `);
    }}

    svg.insertAdjacentHTML("beforeend", `
        <line x1="${{margin.left}}" y1="${{margin.top}}" x2="${{margin.left}}" y2="${{H - margin.bottom}}"
              stroke="#374151" stroke-width="1"></line>
        <line x1="${{margin.left}}" y1="${{H - margin.bottom}}" x2="${{W - margin.right}}" y2="${{H - margin.bottom}}"
              stroke="#374151" stroke-width="1"></line>
    `);

    if (opciones.mostrarEsperada) {{
        const curvaEsperada = prepararCurvaEsperada(puntos);

        if (curvaEsperada.length > 0) {{
            const puntosEsperados = curvaEsperada
                .map((p, i) => `${{sx(i)}},${{sy(p.y)}}`)
                .join(" ");

            svg.insertAdjacentHTML("beforeend", `
                <polyline points="${{puntosEsperados}}" fill="none" stroke="#f97316" stroke-width="3"
                          stroke-dasharray="7 6"></polyline>
            `);
        }}
    }}

    const polyline = puntos
        .map((p, i) => `${{sx(i)}},${{sy(p.y)}}`)
        .join(" ");

    svg.insertAdjacentHTML("beforeend", `
        <polyline points="${{polyline}}" fill="none" stroke="#2563eb" stroke-width="3"></polyline>
    `);

    puntos.forEach((p, i) => {{
        svg.insertAdjacentHTML("beforeend", `
            <circle cx="${{sx(i)}}" cy="${{sy(p.y)}}" r="3.5" fill="#2563eb">
                <title>${{p.x}} | ${{formatearBateria(p.y)}}</title>
            </circle>
        `);
    }});

    const maxLabels = 6;
    const salto = Math.max(1, Math.ceil(puntos.length / maxLabels));

    puntos.forEach((p, i) => {{
        if (i % salto === 0 || i === puntos.length - 1) {{
            const xx = sx(i);
            const yy = H - margin.bottom + 16;

            svg.insertAdjacentHTML("beforeend", `
                <text x="${{xx}}" y="${{yy}}" text-anchor="end"
                      transform="rotate(-45 ${{xx}},${{yy}})"
                      font-size="9" fill="#4b5563">${{p.x}}</text>
            `);
        }}
    }});
}}

function actualizarGraficos() {{
    const hoy = datosDeHoy();
    const todos = datosAmidCompleto();

    const puntosHoy = prepararPuntosPorBloque(hoy, false);
    const puntosUltimos = prepararUltimosPuntos(todos, 30);

    dibujarGrafico(
        "graficoHoy",
        "mensajeGraficoHoy",
        puntosHoy,
        {{
            mostrarEsperada: true,
            mensajeVacio: "No hay datos hoy para este AMID."
        }}
    );

    dibujarGrafico(
        "graficoUltimos",
        "mensajeGraficoUltimos",
        puntosUltimos,
        {{
            mostrarEsperada: false,
            mensajeVacio: "No hay datos disponibles para este AMID."
        }}
    );
}}

function actualizarTodo(sugerirHorario=false) {{
    if (sugerirHorario) {{
        sugerirHorarioTabla();
    }}

    actualizarKpis();
    actualizarAlertaCaidasUrgentes();
    construirTablaMediasHoras();
    actualizarGraficos();

    const info = document.getElementById("infoGeneral");
    info.textContent = `Total registros cargados en dashboard: ${{DATA.length}}`;
}}

function actualizarVistaCompleta() {{
    actualizarSelectorFechaTabla(true);
    sugerirHorarioTabla();
    actualizarTodo(false);
}}

function inicializar() {{
    const amids = Array.from(new Set(DATA.map(d => String(d.amid)))).sort();

    if (amids.length > 0) {{
        inputAmid.value = amids[0];
    }}

    cargarSelectHoras();
    actualizarSelectorFechaTabla(true);
    sugerirHorarioTabla();
    actualizarTodo(false);

    inputAmid.addEventListener("keyup", function(event) {{
        if (event.key === "Enter") {{
            actualizarVistaCompleta();
        }}
    }});
}}

inicializar();
</script>

</body>
</html>
"""

    with open(archivo_dashboard, "w", encoding="utf-8") as f:
        f.write(html)


# ==== PROCESO PRINCIPAL ====
try:
    df = leer_datos()
    datos = preparar_datos(df)
    generar_html(datos)

    escribir_log(
        f"OK | Dashboard generado | Registros usados: {len(datos)} | Archivo: {archivo_dashboard.name}"
    )

    print("Dashboard generado correctamente.")
    print(f"Registros usados: {len(datos)}")
    print(f"Archivo generado: {archivo_dashboard}")

except Exception as e:
    escribir_log(f"ERROR | No se pudo generar dashboard | Detalle: {e}")
    print(f"Ocurrió un error: {e}")