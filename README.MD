# 🏥 Proyección de facturación del próximo mes

**E.S.E. Hospital Local de Yotoco** · Laura Juliana Loaiza Saavedra · Corporación Universitaria Minuto de Dios (UNIMINUTO)

Programa web para **calcular cuánto debería facturar el hospital el mes siguiente**. Se sube el consolidado de facturación del mes y el programa entrega la proyección, la meta para cubrir los gastos y el detalle por **área de servicio, tipo de consulta, programa, médico, especialidad, EPS, régimen y tipo de servicio**, con una explicación de cada resultado. El informe se descarga en **PDF** (con los logos institucionales) y en **Excel**.

## Cómo se usa

1. Abra el programa en Streamlit.
2. En la barra lateral revise el **gasto mensual** (por defecto \$581.014.027) y la **ganancia deseada** (10 %).
3. Suba el Excel del consolidado de facturación (hoja *Plantilla De Informe*). Puede subir varios meses a la vez.
4. Haga clic en **Generar proyección**.
5. Revise los resultados por pestañas y descargue el **informe PDF** y las **metas en Excel**.

## Qué entrega

| Sección | Contenido |
|---|---|
| Resumen | Facturado del mes, proyección del mes siguiente, meta de equilibrio y lo que falta |
| Área de servicio | Proyección, meta y meta por día hábil de cada área |
| Tipo de consulta | Primera vez, control / programa, urgencias y prioritaria, con consultas necesarias por día hábil |
| Consultas más facturadas | Las 15 consultas principales y cuántas se necesitan en el mes |
| Programas | Hipertensión y diabetes, materno-perinatal, infancia, adolescencia, adultez, planificación, salud oral, vacunación |
| Médicos / profesionales | Meta por profesional |
| Especialidad, EPS y régimen | Meta por cada grupo |
| Tipo de servicio | Meta y servicios necesarios |
| Cápita vs. evento | Cuánto debe crecer la facturación por evento si la cápita es un ingreso fijo |
| Cómo se calculó | Método, prueba de precisión y promedio diario por área y tipo de día |

## Cómo calcula

1. Toma los documentos **cerrados** con valor facturado.
2. Calcula cuánto factura en promedio **cada área según el tipo de día**: lunes a viernes, sábado, domingo y festivo.
3. Aplica esos promedios al **calendario del mes siguiente**, con los **festivos de Colombia** calculados automáticamente para cualquier año.
4. Reparte la meta (gasto mensual y ganancia) según el peso de cada área, consulta, programa, médico o EPS.
5. Mide su precisión prediciendo la última semana cargada con los días anteriores.

Con los datos de agosto de 2026 proyecta **\$451,3 M** para septiembre, frente a un gasto de \$581,0 M: faltan **\$129,7 M** para el equilibrio.

## Archivos del repositorio

| Archivo | Para qué sirve |
|---|---|
| `app.py` | El programa completo |
| `requirements.txt` | Librerías que instala Streamlit |
| `logo1.png` / `logo2.png` | Logos del encabezado (izquierda y derecha) |
| `CONSOLIDADO.xlsx` | Archivo de ejemplo **anonimizado** para probar el programa |
| `README.md` | Este documento |

## Publicarlo en Streamlit (gratis)

1. Entre a [share.streamlit.io](https://share.streamlit.io) con su cuenta de GitHub.
2. Haga clic en **Create app → Deploy a public app from GitHub**.
3. Elija este repositorio, la rama `main` y en **Main file path** escriba `app.py`.
4. Haga clic en **Deploy** y espere 2 a 3 minutos.

Para ejecutarlo en un computador: `pip install -r requirements.txt` y luego `streamlit run app.py`.

## Privacidad
El archivo que se sube se procesa en memoria y no se guarda. El archivo de ejemplo del repositorio no contiene nombres, documentos, direcciones ni teléfonos de pacientes (Ley 1581 de 2012).
