# Guía de despliegue: de GitHub a una app en línea

Tiempo estimado: 15 minutos. Necesita una cuenta de GitHub (gratis).

## Parte 1: Poner los logos

1. Guarde los dos logos con los nombres **`logo1.png`** (izquierda) y **`logo2.png`** (derecha).
2. Cópielos en la carpeta **`assets/`** del proyecto.

## Parte 2: Subir el proyecto a GitHub

1. Entre a [github.com](https://github.com) e inicie sesión.
2. Arriba a la derecha haga clic en **+ → New repository**.
3. Nombre: `facturacion-hospital-crispdm`. Visibilidad: **Public**, porque Streamlit gratis necesita repositorio público. No marque ninguna otra opción y haga clic en **Create repository**.
4. En la página del repositorio vacío haga clic en **uploading an existing file**.
5. Descomprima el `.zip` del proyecto y **arrastre todo el contenido de la carpeta**: `app.py`, `src`, `assets`, `data`, `docs`, `notebooks`, `.streamlit`, `requirements.txt`, `README.md` y `.gitignore`.
   - Si las carpetas que empiezan con punto (`.streamlit`, `.gitignore`) no se ven, en Windows active *Vista → Elementos ocultos*. Si no logra subirlas, la app funciona igual; solo cambian los colores.
6. Abajo escriba un mensaje, por ejemplo «Versión final del proyecto», y haga clic en **Commit changes**.
7. Verifique que el README se vea en la página principal del repositorio.

> ⚠️ **Nunca suba el archivo `CONSOLIDADO.xlsx` original**: tiene datos personales de pacientes. Use solo `data/CONSOLIDADO_anonimizado.xlsx`.

## Parte 3: Publicar la app en Streamlit Community Cloud (gratis)

1. Entre a [share.streamlit.io](https://share.streamlit.io) y haga clic en **Continue with GitHub**. Autorice el acceso.
2. Haga clic en **Create app → Deploy a public app from GitHub**.
3. Complete:
   - **Repository:** `su-usuario/facturacion-hospital-crispdm`
   - **Branch:** `main`
   - **Main file path:** `app.py`
   - **App URL:** por ejemplo, `facturacion-yotoco`
4. En **Advanced settings**, elija **Python 3.12**.
5. Haga clic en **Deploy**. La primera vez tarda 2 a 4 minutos instalando librerías.
6. Copie el enlace (algo como `https://facturacion-yotoco.streamlit.app`) y péguelo en el README y en el informe.

## Parte 4: Probar

1. Abra la app y suba `data/CONSOLIDADO_anonimizado.xlsx`.
2. Haga clic en **Generar proyección** y espere aproximadamente 1 minuto.
3. Revise las pestañas y descargue el PDF y el Excel.

## Problemas frecuentes

| Problema | Solución |
|---|---|
| `ModuleNotFoundError` al desplegar | Verifique que `requirements.txt` esté en la raíz del repositorio |
| «Al archivo le faltan estas columnas» | El Excel debe tener la hoja *Plantilla De Informe* con las columnas indicadas en el README |
| La app «se duerme» | Es normal en el plan gratis tras días sin uso: haga clic en **Wake up** |
| No aparecen los logos | Revise que estén en `assets/` con los nombres exactos `logo1.png` y `logo2.png`, o súbalos desde la barra lateral |
| Archivo muy grande | El límite es 50 MB; se puede cambiar en `.streamlit/config.toml` |

## Ejecutar en el computador (opcional)

```bash
pip install -r requirements.txt
streamlit run app.py
```
