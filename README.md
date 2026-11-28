# 🏥 Proyección de facturación hospitalaria con CRISP-DM

**E.S.E. Hospital Local de Yotoco** · Proyecto aplicado del Diplomado en Analítica de Datos
**Autora:** Laura Juliana Loaiza Saavedra · ID 428429 · Corporación Universitaria Minuto de Dios (UNIMINUTO)

Aplicación web y cuaderno de análisis para **predecir cuánto facturará el hospital el mes siguiente** y **cuánto debería facturar** para cubrir su gasto mensual. La meta se desglosa por área de servicio, tipo de consulta, programa, médico, especialidad, EPS, régimen y tipo de servicio.

---

## ✨ ¿Qué hace la aplicación?

1. **Sube** el consolidado de facturación del mes (Excel exportado del software de facturación, hoja *Plantilla De Informe*). Se pueden subir varios meses a la vez.
2. **Prepara los datos:** limpia, imputa y detecta atípicos, y crea variables de calendario con los festivos de Colombia, calculados automáticamente para cualquier año.
3. **Entrena y compara tres modelos** (Regresión Lineal, Random Forest y Gradient Boosting) con partición temporal entrenamiento / validación / prueba y validación cruzada agrupada por día. Después elige el mejor.
4. **Proyecta el mes siguiente** y lo compara con el gasto mensual (meta de equilibrio) y con una meta de ganancia configurable.
5. **Calcula las metas** por categoría, explicadas en lenguaje sencillo:

| Pestaña | Contenido |
|---|---|
| Resumen | Facturado, proyección, meta y brecha; facturación diaria proyectada |
| Modelo | Comparación de los 3 modelos (MAE, RMSE, R²) y prueba con datos no vistos |
| Áreas | Proyección, meta y meta por día hábil de cada área |
| Consultas | Primera vez, control de programa, urgencias y prioritaria, con número de consultas por día hábil |
| Programas | Hipertensión y diabetes, materno-perinatal, infancia, adolescencia, adultez, planificación, salud oral, vacunación |
| Médicos | Meta por profesional y por especialidad |
| EPS y régimen | Meta por pagador y por régimen |
| Servicios | Meta por tipo de servicio, con unidades necesarias |
| Cápita vs. evento | Cuánto debe crecer la facturación por evento si la cápita es fija |
| Datos | Calidad de los datos y limitaciones |

6. **Descarga** el informe completo en **PDF** (con los logos institucionales) y las metas en **Excel** (12 hojas).

---

## 📁 Estructura del repositorio

```
├── app.py                          # Aplicación web (Streamlit)
├── src/
│   ├── motor.py                    # Preparación, festivos, modelos, proyección y metas
│   └── reporte.py                  # Gráficas e informes PDF y Excel
├── assets/                         # logo1.png y logo2.png (ver assets/LEEME.md)
├── notebooks/
│   └── CRISP_DM_Facturacion_Hospital.ipynb   # Desarrollo paso a paso de las 6 fases CRISP-DM
├── data/
│   └── CONSOLIDADO_anonimizado.xlsx          # Base de ejemplo sin datos personales
├── docs/
│   ├── GUIA_DESPLIEGUE.md          # Cómo publicar el repositorio y la app
│   └── MANUAL_USUARIO.md           # Cómo usar la app cada mes
├── .streamlit/config.toml          # Colores de la app
├── requirements.txt
└── README.md
```

---

## 🚀 Cómo usarla

### Opción A: en línea (recomendada)
La app se publica gratis en **Streamlit Community Cloud**. Los pasos están en [`docs/GUIA_DESPLIEGUE.md`](docs/GUIA_DESPLIEGUE.md). Después solo hay que abrir el enlace, subir el Excel y descargar el informe.

### Opción B: en su computador
```bash
pip install -r requirements.txt
streamlit run app.py
```
Se abre en el navegador en `http://localhost:8501`.

### Formato del archivo de entrada
Excel con la hoja **`Plantilla De Informe`** (o la primera hoja), que debe tener al menos estas columnas:
`ANO`, `MES`, `DIA`, `VALOR FACTURADO`, `C. COSTOS DETALLE`, `ESTADO DEL DOCUMENTO`.

Para el análisis completo se usan también: `TIPO SERVICIO`, `CONCEPTO_RIPS`, `NOMBRE ARTICULO`, `NOMBRE PROFESIONAL`, `ESPECIALIDAD`, `NOMBRE ENTIDAD`, `TIPO ENTIDAD`, `RUBRO ENTIDAD` y `CANTIDAD`.

---

## 📊 Resultados con los datos de agosto de 2026

| Indicador | Valor |
|---|---|
| Facturado en agosto | \$410,5 M (70,7 % del gasto) |
| Gasto mensual (meta de equilibrio) | \$581.014.027 |
| Proyección septiembre 2026 | \$453,2 M |
| Brecha para el equilibrio | \$127,8 M (28 % más) |
| Mejor modelo | Random Forest (RMSE CV ≈ \$1,40 M; R² prueba 0,65) |
| Consultas necesarias por día hábil | ≈ 92 de primera vez y 63 de control de programa |
| Facturación en cápita | 60 %: la facturación por evento debe crecer ≈ 103 % |

| Modelo | RMSE CV | R² CV | R² prueba |
|---|---|---|---|
| Regresión Lineal | \$1,92 M | 0,07 | 0,43 |
| **Random Forest** | **\$1,40 M** | **0,49** | 0,65 |
| Gradient Boosting | \$1,53 M | 0,31 | 0,70 |

---

## 🔒 Privacidad (Ley 1581 de 2012)
- El repositorio **no** contiene la base original. La versión de `data/` no tiene nombres, documentos, direcciones ni teléfonos de pacientes, y los profesionales aparecen como `PROFESIONAL_01`, `PROFESIONAL_02`, etc.
- La aplicación procesa el archivo **en memoria**: no lo guarda ni lo comparte.
- `.gitignore` impide subir por error el archivo `CONSOLIDADO.xlsx` original.

## ⚠️ Limitaciones
Con un solo mes de datos, el modelo aprende el efecto del calendario (días hábiles, fines de semana y festivos), pero no tendencias ni estacionalidad. Cargue varios meses para mejorar la proyección. Las metas por categoría suponen que se mantiene la mezcla actual de servicios. Las proyecciones son un **apoyo** a la decisión administrativa y asistencial, no la reemplazan.

## 📚 Referencias
- Chapman, P. et al. (2000). *CRISP-DM 1.0: Step-by-step data mining guide*. SPSS Inc.
- Breiman, L. (2001). Random forests. *Machine Learning, 45*(1), 5–32.
- Friedman, J. H. (2001). Greedy function approximation: A gradient boosting machine. *Annals of Statistics, 29*(5).
- Pedregosa, F. et al. (2011). Scikit-learn: Machine learning in Python. *JMLR, 12*, 2825–2830.
