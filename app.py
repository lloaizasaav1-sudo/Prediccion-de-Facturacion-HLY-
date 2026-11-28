"""
Aplicación web: Proyección de facturación hospitalaria (CRISP-DM)
E.S.E. Hospital Local de Yotoco
Autora: Laura Juliana Loaiza Saavedra · UNIMINUTO

Ejecutar en local:   streamlit run app.py
"""
import hashlib
import io
import os
import sys
from pathlib import Path

import pandas as pd
import streamlit as st

st.set_page_config(page_title="Proyección de facturación · Hospital Local de Yotoco",
                   page_icon="🏥", layout="wide")

# Busca motor.py y reporte.py en src/ o en la raíz del repositorio
RAIZ = Path(__file__).resolve().parent
for carpeta in (RAIZ / "src", RAIZ):
    if str(carpeta) not in sys.path:
        sys.path.insert(0, str(carpeta))
try:
    import motor  # noqa: E402
    import reporte  # noqa: E402
except Exception as e:  # muestra el problema en pantalla en lugar de "Oh no"
    st.error(f"No se pudieron cargar los módulos de la aplicación: {type(e).__name__}: {e}")
    archivos = sorted(str(p.relative_to(RAIZ)) for p in RAIZ.rglob("*")
                      if p.is_file() and ".git" not in p.parts)
    st.write("Archivos encontrados en el repositorio:", archivos)
    st.info("Verifique que existan src/motor.py, src/reporte.py y requirements.txt en la raíz.")
    st.stop()

LOGO1_DEFECTO = RAIZ / "assets" / "logo1.png"
LOGO2_DEFECTO = RAIZ / "assets" / "logo2.png"


# ==============================================================================
# UTILIDADES
# ==============================================================================
def leer_logo(subido, defecto):
    if subido is not None:
        return subido.getvalue()
    for ext in (".png", ".jpg", ".jpeg"):
        p = defecto.with_suffix(ext)
        if p.exists():
            return p.read_bytes()
    return None


@st.cache_data(show_spinner=False)
def ejecutar_analisis(archivos, gasto, margen, capita_real, anio_obj, mes_obj):
    """archivos: tupla de (nombre, bytes). Se cachea para no recalcular al cambiar de pestaña."""
    partes = [motor.cargar_excel(io.BytesIO(b)) for _, b in archivos]
    df_raw = pd.concat(partes, ignore_index=True)
    r = motor.analizar(df_raw, gasto, margen, capita_real or None, anio_obj, mes_obj)
    r.pop("df")  # no se necesita en la interfaz y pesa en memoria
    g = reporte.todas_las_graficas(r)
    return r, g


FORMATOS = {
    "Facturado": "${:,.0f}", "Proyección": "${:,.0f}", "Meta equilibrio": "${:,.0f}", "Meta ganancia": "${:,.0f}",
    "Brecha": "${:,.0f}", "Meta por día hábil": "${:,.0f}", "Valor promedio": "${:,.0f}",
    "Participación": "{:.1%}", "Cantidad": "{:,.0f}", "Unidades meta": "{:,.0f}", "Por día hábil": "{:,.1f}",
    "Facturado evento": "${:,.0f}", "Meta evento equilibrio": "${:,.0f}",
    "MAE CV": "${:,.0f}", "RMSE CV": "${:,.0f}", "R² CV": "{:.3f}", "MAE prueba": "${:,.0f}",
    "RMSE prueba": "${:,.0f}", "R² prueba": "{:.3f}", "Error semana prueba %": "{:+.1f} %",
}


def mostrar_tabla(df):
    fmt = {c: f for c, f in FORMATOS.items() if c in df.columns}
    st.dataframe(df.style.format(fmt), use_container_width=True)


# ==============================================================================
# BARRA LATERAL: PARÁMETROS
# ==============================================================================
with st.sidebar:
    st.header("⚙️ Parámetros")
    gasto = st.number_input("Gasto mensual del hospital ($)", min_value=0, value=581_014_027, step=1_000_000,
                            help="Nómina, insumos y demás gastos de operación. Es la meta de equilibrio.")
    margen = st.slider("Margen de ganancia deseado", 0, 30, 10, format="%d %%") / 100
    capita_real = st.number_input("Valor real mensual de la cápita ($) - opcional", min_value=0, value=0,
                                  step=1_000_000,
                                  help="Si se deja en 0, se usa lo facturado en contratos capitados.")
    elegir_mes = st.checkbox("Elegir el mes a proyectar", value=False,
                             help="Por defecto se proyecta el mes siguiente al último mes cargado.")
    anio_obj = mes_obj = None
    if elegir_mes:
        c1, c2 = st.columns(2)
        anio_obj = c1.number_input("Año", 2024, 2035, 2026)
        mes_obj = c2.selectbox("Mes", list(range(1, 13)), format_func=lambda m: motor.MESES[m].capitalize())

    st.divider()
    st.subheader("🖼️ Logos del informe")
    logo1_sub = st.file_uploader("Logo 1 (izquierda)", type=["png", "jpg", "jpeg"])
    logo2_sub = st.file_uploader("Logo 2 (derecha)", type=["png", "jpg", "jpeg"])
    st.caption("Si no sube logos, se usan los de la carpeta `assets/` del repositorio.")

logo1 = leer_logo(logo1_sub, LOGO1_DEFECTO)
logo2 = leer_logo(logo2_sub, LOGO2_DEFECTO)

# ==============================================================================
# ENCABEZADO
# ==============================================================================
c1, c2, c3 = st.columns([1, 4, 1])
if logo1:
    c1.image(logo1, use_container_width=True)
if logo2:
    c3.image(logo2, use_container_width=True)
c2.markdown("<h2 style='text-align:center;margin-bottom:0'>Proyección de facturación hospitalaria</h2>"
            "<p style='text-align:center;color:#666'>E.S.E. Hospital Local de Yotoco · Metodología CRISP-DM</p>",
            unsafe_allow_html=True)

st.markdown(
    "**¿Cómo funciona?** Suba el consolidado de facturación del mes (Excel con la hoja *Plantilla De Informe*). "
    "Puede subir varios meses a la vez: con más historia, la proyección mejora. La aplicación entrena y compara "
    "tres modelos (Regresión Lineal, Random Forest y Gradient Boosting), elige el mejor y calcula cuánto debería "
    "facturarse el mes siguiente por **área, tipo de consulta, programa, médico, especialidad, EPS, régimen y tipo "
    "de servicio**. Al final puede descargar el informe en **PDF** y en **Excel**."
)

archivos = st.file_uploader("📂 Consolidado(s) de facturación (.xlsx)", type=["xlsx", "xls"],
                            accept_multiple_files=True)

if not archivos:
    st.info("Suba al menos un archivo para comenzar.")
    st.stop()

datos_archivos = tuple((a.name, a.getvalue()) for a in archivos)
clave = hashlib.md5(b"".join(b for _, b in datos_archivos)).hexdigest()

if st.button("🚀 Generar proyección", type="primary") or st.session_state.get("clave") == clave:
    st.session_state["clave"] = clave
    try:
        with st.spinner("Preparando datos, entrenando y comparando modelos… (puede tardar 1 minuto)"):
            r, graficas = ejecutar_analisis(datos_archivos, float(gasto), margen, float(capita_real),
                                            anio_obj, mes_obj)
    except ValueError as e:
        st.error(f"No se pudo procesar el archivo: {e}")
        st.stop()
else:
    st.stop()

txt = motor.explicaciones(r)
a_ref, m_ref = r["mes_ref"]
a_obj, m_obj = r["mes_obj"]
brecha = r["meta_eq"] - r["proyeccion"]

# ==============================================================================
# INDICADORES
# ==============================================================================
st.subheader(f"Resultado: proyección para {motor.nombre_mes(a_obj, m_obj)}")
k1, k2, k3, k4 = st.columns(4)
k1.metric(f"Facturado {motor.MESES[m_ref]}", motor.millones(r["total_ref"]))
k2.metric(f"Proyección {motor.MESES[m_obj]}", motor.millones(r["proyeccion"]),
          delta=motor.millones(r["proyeccion"] - r["total_ref"]))
k3.metric("Meta de equilibrio", motor.millones(r["meta_eq"]))
k4.metric("Brecha para el equilibrio", motor.millones(brecha),
          delta=motor.pct(r["meta_eq"] / r["proyeccion"] - 1) + " más", delta_color="inverse")

# ==============================================================================
# DESCARGAS
# ==============================================================================
d1, d2 = st.columns(2)
nombre_base = f"proyeccion_facturacion_{a_obj}_{m_obj:02d}"
with st.spinner("Generando informe…"):
    pdf = reporte.pdf_bytes(r, logo1, logo2, graficas)
    xlsx = reporte.excel_bytes(r)
d1.download_button("⬇️ Descargar informe PDF", pdf, f"{nombre_base}.pdf", "application/pdf",
                   use_container_width=True)
d2.download_button("⬇️ Descargar metas en Excel", xlsx, f"{nombre_base}.xlsx",
                   "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)

# ==============================================================================
# PESTAÑAS
# ==============================================================================
pestañas = st.tabs(["📋 Resumen", "🤖 Modelo", "🏥 Áreas", "🩺 Consultas", "📌 Programas", "👩‍⚕️ Médicos",
                    "🏢 EPS y régimen", "🧪 Servicios", "⚖️ Cápita vs. evento", "🔎 Datos"])
m = r["metas"]

with pestañas[0]:
    st.markdown(txt["resumen"])
    c1, c2 = st.columns(2)
    c1.image(graficas["proyeccion"], use_container_width=True)
    c2.image(graficas["diaria"], use_container_width=True)

with pestañas[1]:
    st.markdown(txt["modelo"])
    st.image(graficas["modelos"], use_container_width=True)
    mostrar_tabla(r["evaluacion"]["tabla"])
    st.image(graficas["prueba"], use_container_width=True)
    p = r["evaluacion"]["particion"]
    st.caption(f"Partición temporal: entrenamiento {p['entrenamiento']} filas · validación {p['validacion']} · "
               f"prueba {p['prueba']} (desde {p['desde_prueba']}). Hiperparámetros elegidos: "
               f"{r['evaluacion']['params']}")

with pestañas[2]:
    st.markdown(txt["areas"])
    st.image(graficas["areas"], use_container_width=True)
    mostrar_tabla(m["Área de servicio"])

with pestañas[3]:
    st.markdown(txt["consultas"])
    st.markdown("**Por tipo de consulta** (primera vez, control de programa, urgencias, prioritaria)")
    mostrar_tabla(m["Tipo de consulta"])
    st.markdown("**Las 15 consultas más facturadas**")
    mostrar_tabla(m["Consultas más facturadas"])

with pestañas[4]:
    st.markdown(txt["programas"])
    st.image(graficas["programas"], use_container_width=True)
    mostrar_tabla(m["Programas"])

with pestañas[5]:
    st.markdown(txt["medicos"])
    st.image(graficas["medicos"], use_container_width=True)
    mostrar_tabla(m["Médicos / profesionales"])
    st.markdown("**Por especialidad**")
    mostrar_tabla(m["Especialidad"])

with pestañas[6]:
    st.markdown(txt["eps"])
    st.image(graficas["eps"], use_container_width=True)
    mostrar_tabla(m["EPS"])
    st.markdown("**Por régimen**")
    mostrar_tabla(m["Régimen"])

with pestañas[7]:
    st.image(graficas["servicios"], use_container_width=True)
    mostrar_tabla(m["Tipo de servicio"])

with pestañas[8]:
    st.markdown(txt["capita"])
    esc = r["escenario"]
    e1, e2, e3 = st.columns(3)
    e1.metric("Cápita (ingreso fijo)", motor.millones(esc["capita"]), motor.pct(esc["pct_capita"], 0) + " del total",
              delta_color="off")
    e2.metric("Evento actual", motor.millones(esc["evento_actual"]))
    e3.metric("Evento necesario (equilibrio)", motor.millones(esc["evento_meta_eq"]),
              motor.pct(esc["crec_eq"], 0, True), delta_color="inverse")
    mostrar_tabla(m["Escenario evento por EPS"])

with pestañas[9]:
    c = r["calidad"]
    st.markdown(
        f"- Registros leídos: **{motor.num(c['registros_leidos'])}**\n"
        f"- Registros válidos (documentos cerrados con valor positivo): **{motor.num(c['registros_validos'])}**\n"
        f"- Ítems de alto valor (atípicos, se conservan): **{motor.num(c['atipicos'])}**\n"
        f"- Meses cargados: **{', '.join(motor.nombre_mes(a, mm) for a, mm in c['meses'])}**")
    st.info(txt["limitaciones"])

st.divider()
st.caption("Proyecto aplicado · Diplomado en Analítica de Datos · UNIMINUTO · Laura Juliana Loaiza Saavedra. "
           "Las proyecciones son un apoyo a la decisión administrativa y asistencial, no la reemplazan.")
