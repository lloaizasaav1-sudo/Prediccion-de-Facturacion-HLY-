"""
Motor de análisis: preparación de datos, modelos predictivos y metas de facturación.
Proyecto CRISP-DM - E.S.E. Hospital Local de Yotoco
Autora: Laura Juliana Loaiza Saavedra (UNIMINUTO)
"""
from datetime import date, timedelta

import numpy as np
import pandas as pd
from sklearn.compose import ColumnTransformer
from sklearn.ensemble import GradientBoostingRegressor, RandomForestRegressor
from sklearn.linear_model import LinearRegression
from sklearn.metrics import mean_absolute_error, mean_squared_error, r2_score
from sklearn.model_selection import GroupKFold, ParameterGrid, cross_validate
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import OneHotEncoder, StandardScaler

TARGET = "VALOR FACTURADO"
HOJA = "Plantilla De Informe"
MESES = ["", "enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
         "agosto", "septiembre", "octubre", "noviembre", "diciembre"]
COLUMNAS_REQUERIDAS = ["ANO", "MES", "DIA", TARGET, "C. COSTOS DETALLE", "ESTADO DEL DOCUMENTO"]


# ==============================================================================
# 1. FESTIVOS DE COLOMBIA (Ley 51 de 1983 - "Ley Emiliani"), para cualquier año
# ==============================================================================
def _pascua(anio):
    a, b, c = anio % 19, anio // 100, anio % 100
    d, e = b // 4, b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i, k = c // 4, c % 4
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    mes = (h + l - 7 * m + 114) // 31
    dia = ((h + l - 7 * m + 114) % 31) + 1
    return date(anio, mes, dia)


def _al_lunes(d):
    return d + timedelta(days=(7 - d.weekday()) % 7)


def festivos_colombia(anio):
    fijos = [date(anio, 1, 1), date(anio, 5, 1), date(anio, 7, 20), date(anio, 8, 7),
             date(anio, 12, 8), date(anio, 12, 25)]
    trasladables = [date(anio, 1, 6), date(anio, 3, 19), date(anio, 6, 29), date(anio, 8, 15),
                    date(anio, 10, 12), date(anio, 11, 1), date(anio, 11, 11)]
    p = _pascua(anio)
    semana_santa = [p - timedelta(3), p - timedelta(2)]
    moviles = [p + timedelta(43), p + timedelta(64), p + timedelta(71)]  # Ascensión, Corpus, Sagrado Corazón
    return set(fijos + [_al_lunes(d) for d in trasladables] + semana_santa + moviles)


# ==============================================================================
# 2. CALENDARIO
# ==============================================================================
def dias_del_mes(anio, mes):
    ini = date(anio, mes, 1)
    fin = date(anio + (mes == 12), mes % 12 + 1, 1)
    return [ini + timedelta(d) for d in range((fin - ini).days)]


def calendario(fechas):
    fechas = pd.to_datetime(pd.Series(fechas))
    fest = set()
    for a in fechas.dt.year.unique():
        fest |= festivos_colombia(int(a))
    c = pd.DataFrame({"FECHA": fechas.values})
    c["dia_semana"] = c["FECHA"].dt.dayofweek
    c["dia_mes"] = c["FECHA"].dt.day
    c["es_festivo"] = c["FECHA"].dt.date.isin(fest).astype(int)
    c["es_habil"] = ((c["dia_semana"] < 5) & (c["es_festivo"] == 0)).astype(int)
    c["semana_mes"] = (c["dia_mes"] - 1) // 7 + 1
    mes_id = c["FECHA"].dt.to_period("M")
    c["ordinal_habil"] = c.groupby(mes_id)["es_habil"].cumsum() * c["es_habil"]
    previo = c["es_habil"].shift(1, fill_value=1)
    c["post_descanso"] = ((c["es_habil"] == 1) & (previo == 0)).astype(int)
    return c


VARS_NUM = ["dia_semana", "dia_mes", "es_festivo", "es_habil", "semana_mes", "ordinal_habil", "post_descanso"]
VARS_CAT = ["AREA"]


# ==============================================================================
# 3. CARGA Y PREPARACIÓN
# ==============================================================================
def cargar_excel(archivo):
    """Lee la hoja 'Plantilla De Informe' (o la primera hoja si no existe)."""
    try:
        df = pd.read_excel(archivo, sheet_name=HOJA)
    except ValueError:
        df = pd.read_excel(archivo, sheet_name=0)
    df.columns = df.columns.astype(str).str.strip()
    faltan = [c for c in COLUMNAS_REQUERIDAS if c not in df.columns]
    if faltan:
        raise ValueError(f"Al archivo le faltan estas columnas: {faltan}")
    return df


def _quitar_codigo(s):
    s = str(s)
    return s.split("-", 1)[1].strip() if "-" in s[:5] else s


def _tipo_consulta(rips, articulo):
    if rips != "01-CONSULTA":
        return "No es consulta"
    n = str(articulo).upper()
    if "URGENCIA" in n:
        return "Urgencias"
    if "PRIORITARIA" in n:
        return "Prioritaria"
    if "CONTROL" in n or "CTROL" in n or "INGRESO PROGRAMA" in n:
        return "Control / programa"
    if "PRIMERA VEZ" in n or "1A VEZ" in n or "INSCRIPCION" in n:
        return "Primera vez"
    return "Otras consultas"


_PROGRAMAS = [
    ("Hipertensión y diabetes", ["HIPERTENSION", "HTA", "DIABETES", " DM"]),
    ("Materno-perinatal", ["PRENATAL", "MATERNA", "PUERPERIO", "RECIEN NACIDO", "EMBARAZ"]),
    ("Primera infancia e infancia", ["INFANCIA"]),
    ("Adolescencia y juventud", ["ADOLESCEN", "JOVEN", "JUVENTUD"]),
    ("Adultez y vejez", ["ADULTEZ", "VEJEZ", "ADULTO"]),
    ("Planificación familiar", ["PLANIFICACION"]),
    ("Salud oral", ["ODONTO", "PLACA", "SELLANTE", "FLUOR", "DETARTRAJE", "HIGIENE ORAL"]),
    ("Vacunación", ["VACUNA"]),
]


def _programa(articulo, servicio):
    n = " " + str(articulo).upper()
    for nombre, claves in _PROGRAMAS:
        if any(k in n for k in claves):
            return nombre
    if "PYP" in str(servicio).upper():
        return "Otras actividades PyP"
    return "Sin programa"


def _grupo_eps(nombre):
    n = str(nombre).upper()
    for clave, grupo in [("EMSSANAR", "EMSSANAR"), ("NUEVA EPS", "NUEVA EPS"), ("SOS", "SOS"),
                         ("SURA", "SURA"), ("COOSALUD", "COOSALUD"), ("SALUD TOTAL", "SALUD TOTAL"),
                         ("SOAT", "SOAT"), ("PARTICULAR", "PARTICULAR"), ("A.R.L", "ARL")]:
        if clave in n:
            return grupo
    return "OTRAS"


def preparar(df_raw):
    """Limpieza, imputación e ingeniería de características. Devuelve (df, resumen_calidad)."""
    df = df_raw.copy()
    n0 = len(df)
    df[TARGET] = pd.to_numeric(df[TARGET], errors="coerce")
    df = df[df["ESTADO DEL DOCUMENTO"].astype(str).str.upper().eq("CERRADO")]
    df = df[df[TARGET] > 0]
    df["FECHA"] = pd.to_datetime(dict(year=df["ANO"], month=df["MES"], day=df["DIA"]), errors="coerce")
    df = df.dropna(subset=["FECHA"])

    for c in ["CANTIDAD", "EDAD"]:
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors="coerce")
            df[c] = df[c].fillna(df[c].median())
        else:
            df[c] = 1
    texto = ["C. COSTOS DETALLE", "TIPO SERVICIO", "CONCEPTO_RIPS", "NOMBRE ARTICULO", "NOMBRE PROFESIONAL",
             "ESPECIALIDAD", "NOMBRE ENTIDAD", "TIPO ENTIDAD", "RUBRO ENTIDAD"]
    for c in texto:
        if c not in df.columns:
            df[c] = "SIN DATO"
        df[c] = df[c].fillna("SIN DATO").astype(str).str.strip()

    q1, q3 = df[TARGET].quantile([.25, .75])
    lim_sup = q3 + 1.5 * (q3 - q1)

    df["AREA"] = df["C. COSTOS DETALLE"].map(_quitar_codigo)
    df["TIPO_CONSULTA"] = [_tipo_consulta(r, a) for r, a in zip(df["CONCEPTO_RIPS"], df["NOMBRE ARTICULO"])]
    df["PROGRAMA"] = [_programa(a, s) for a, s in zip(df["NOMBRE ARTICULO"], df["TIPO SERVICIO"])]
    df["EPS_GRUPO"] = df["NOMBRE ENTIDAD"].map(_grupo_eps)
    df["REGIMEN"] = df["TIPO ENTIDAD"].map(_quitar_codigo)
    df["ESPECIALIDAD"] = df["ESPECIALIDAD"].map(_quitar_codigo)
    df["MODALIDAD"] = np.where(df["RUBRO ENTIDAD"].str.upper().str.startswith("CAPITADO"), "Cápita", "Evento")
    df["ES_ATIPICO"] = (df[TARGET] > lim_sup).astype(int)

    calidad = {
        "registros_leidos": n0,
        "registros_validos": len(df),
        "registros_excluidos": n0 - len(df),
        "atipicos": int(df["ES_ATIPICO"].sum()),
        "limite_atipicos": float(lim_sup),
        "meses": sorted({(int(a), int(m)) for a, m in zip(df["FECHA"].dt.year, df["FECHA"].dt.month)}),
    }
    return df, calidad


def tabla_modelado(df):
    """Facturación por día y por área (incluye días sin facturación en cero)."""
    fechas = pd.date_range(df["FECHA"].min().replace(day=1),
                           df["FECHA"].max() + pd.offsets.MonthEnd(0), freq="D")
    cal = calendario(fechas)
    areas = sorted(df["AREA"].unique())
    rejilla = cal.merge(pd.DataFrame({"AREA": areas}), how="cross")
    fact = df.groupby(["FECHA", "AREA"], as_index=False)[TARGET].sum()
    datos = rejilla.merge(fact, on=["FECHA", "AREA"], how="left").fillna({TARGET: 0})
    return datos, areas


# ==============================================================================
# 4. MODELADO Y EVALUACIÓN
# ==============================================================================
def _pipeline(modelo):
    prep = ColumnTransformer([
        ("cat", OneHotEncoder(handle_unknown="ignore"), VARS_CAT),
        ("num", StandardScaler(), VARS_NUM),
    ])
    return Pipeline([("prep", prep), ("modelo", modelo)])


def _rmse(a, b):
    return mean_squared_error(a, b) ** 0.5


ESPACIOS = {
    "Regresión Lineal": (lambda **p: LinearRegression(), [{}]),
    "Random Forest": (lambda **p: RandomForestRegressor(random_state=42, n_jobs=-1, **p),
                      list(ParameterGrid({"n_estimators": [300], "max_depth": [None, 8],
                                          "min_samples_leaf": [1, 2, 4]}))),
    "Gradient Boosting": (lambda **p: GradientBoostingRegressor(random_state=42, subsample=0.9, **p),
                          list(ParameterGrid({"n_estimators": [200, 400], "learning_rate": [0.03, 0.05, 0.1],
                                              "max_depth": [2, 3]}))),
}


def entrenar_y_evaluar(datos):
    """Partición temporal: últimos 7 días = prueba, 7 anteriores = validación, resto = entrenamiento."""
    X, y = datos[VARS_CAT + VARS_NUM], datos[TARGET]
    fecha = datos["FECHA"]
    f_max = fecha.max()
    te = fecha > f_max - pd.Timedelta(days=7)
    va = (fecha > f_max - pd.Timedelta(days=14)) & ~te
    tr = ~(te | va)
    trva = tr | va
    grupos = fecha.dt.strftime("%Y%m%d")

    modelos, params, filas, pred_test = {}, {}, [], {}
    for nombre, (fabrica, grilla) in ESPACIOS.items():
        mejor = (np.inf, {})
        for p in grilla:
            m = _pipeline(fabrica(**p)).fit(X[tr], y[tr])
            err = _rmse(y[va], np.clip(m.predict(X[va]), 0, None))
            if err < mejor[0]:
                mejor = (err, p)
        params[nombre] = mejor[1]
        modelos[nombre] = fabrica(**mejor[1])

        cv = cross_validate(_pipeline(modelos[nombre]), X[trva], y[trva], groups=grupos[trva],
                            cv=GroupKFold(n_splits=5),
                            scoring=["neg_mean_absolute_error", "neg_root_mean_squared_error", "r2"])
        m = _pipeline(modelos[nombre]).fit(X[trva], y[trva])
        yp = np.clip(m.predict(X[te]), 0, None)
        pred_test[nombre] = yp
        filas.append({
            "Modelo": nombre,
            "MAE CV": -cv["test_neg_mean_absolute_error"].mean(),
            "RMSE CV": -cv["test_neg_root_mean_squared_error"].mean(),
            "R² CV": cv["test_r2"].mean(),
            "MAE prueba": mean_absolute_error(y[te], yp),
            "RMSE prueba": _rmse(y[te], yp),
            "R² prueba": r2_score(y[te], yp),
            "Error semana prueba %": (yp.sum() - y[te].sum()) / max(y[te].sum(), 1) * 100,
        })
    tabla = pd.DataFrame(filas).set_index("Modelo")
    mejor = tabla["RMSE CV"].idxmin()
    final = _pipeline(modelos[mejor]).fit(X, y)

    prueba = datos.loc[te, ["FECHA"]].copy()
    prueba["Real"] = y[te].values
    for n, v in pred_test.items():
        prueba[n] = v
    prueba = prueba.groupby("FECHA").sum()

    particion = {"entrenamiento": int(tr.sum()), "validacion": int(va.sum()), "prueba": int(te.sum()),
                 "desde_prueba": (f_max - pd.Timedelta(days=6)).date()}
    return {"tabla": tabla, "mejor": mejor, "modelo_final": final, "params": params,
            "prueba": prueba, "particion": particion}


def proyectar(modelo, areas, anio, mes):
    c = calendario(dias_del_mes(anio, mes)).merge(pd.DataFrame({"AREA": areas}), how="cross")
    c["PREDICCION"] = np.clip(modelo.predict(c[VARS_CAT + VARS_NUM]), 0, None)
    cal = calendario(dias_del_mes(anio, mes))
    return c, int(cal["es_habil"].sum()), int(cal["es_festivo"].sum()), len(cal)


# ==============================================================================
# 5. METAS
# ==============================================================================
def tabla_metas(df_base, columna, total_ref, proyeccion, meta_eq, meta_gn, habiles, top=None, unidades=False):
    g = df_base.groupby(columna).agg(Facturado=(TARGET, "sum"), Cantidad=("CANTIDAD", "sum"))
    g = g.sort_values("Facturado", ascending=False)
    if top and len(g) > top:
        otros = g.iloc[top:].sum()
        g = g.iloc[:top]
        g.loc["OTROS"] = otros
    g["Participación"] = g["Facturado"] / total_ref
    g["Proyección"] = g["Participación"] * proyeccion
    g["Meta equilibrio"] = g["Participación"] * meta_eq
    g["Meta ganancia"] = g["Participación"] * meta_gn
    g["Brecha"] = g["Meta equilibrio"] - g["Proyección"]
    cols = ["Facturado", "Participación", "Proyección", "Meta equilibrio", "Meta ganancia", "Brecha"]
    if unidades:
        g["Valor promedio"] = g["Facturado"] / g["Cantidad"].replace(0, np.nan)
        g["Unidades meta"] = g["Meta equilibrio"] / g["Valor promedio"]
        g["Por día hábil"] = g["Unidades meta"] / max(habiles, 1)
        cols += ["Cantidad", "Valor promedio", "Unidades meta", "Por día hábil"]
    g.index.name = columna
    return g[cols]


def analizar(df_raw, gasto, margen=0.10, capita_real=None, anio_obj=None, mes_obj=None):
    """Flujo completo. Devuelve un diccionario con todos los resultados."""
    df, calidad = preparar(df_raw)
    datos, areas = tabla_modelado(df)
    ev = entrenar_y_evaluar(datos)

    ult = df["FECHA"].max()
    if anio_obj is None or mes_obj is None:
        anio_obj, mes_obj = (ult.year + 1, 1) if ult.month == 12 else (ult.year, ult.month + 1)
    futuro, habiles, festivos, n_dias = proyectar(ev["modelo_final"], areas, anio_obj, mes_obj)

    # Referencia: el último mes cargado
    ref = df[(df["FECHA"].dt.year == ult.year) & (df["FECHA"].dt.month == ult.month)]
    total_ref = ref[TARGET].sum()
    proyeccion = futuro["PREDICCION"].sum()
    meta_eq, meta_gn = gasto, gasto * (1 + margen)

    args = dict(total_ref=total_ref, proyeccion=proyeccion, meta_eq=meta_eq, meta_gn=meta_gn, habiles=habiles)

    por_area = ref.groupby("AREA")[TARGET].sum().rename("Facturado").to_frame()
    por_area["Proyección"] = futuro.groupby("AREA")["PREDICCION"].sum()
    por_area["Participación"] = por_area["Proyección"] / proyeccion
    por_area["Meta equilibrio"] = por_area["Participación"] * meta_eq
    por_area["Meta ganancia"] = por_area["Participación"] * meta_gn
    por_area["Brecha"] = por_area["Meta equilibrio"] - por_area["Proyección"]
    por_area["Meta por día hábil"] = por_area["Meta equilibrio"] / max(habiles, 1)
    por_area = por_area.sort_values("Meta equilibrio", ascending=False)
    por_area.index.name = "AREA"

    consultas = ref[ref["TIPO_CONSULTA"] != "No es consulta"]
    con_programa = ref[ref["PROGRAMA"] != "Sin programa"]
    metas = {
        "Área de servicio": por_area,
        "Tipo de consulta": tabla_metas(consultas, "TIPO_CONSULTA", unidades=True, **args),
        "Consultas más facturadas": tabla_metas(consultas, "NOMBRE ARTICULO", top=15, unidades=True, **args),
        "Programas": tabla_metas(con_programa, "PROGRAMA", unidades=True, **args),
        "Médicos / profesionales": tabla_metas(ref, "NOMBRE PROFESIONAL", top=20, **args),
        "Especialidad": tabla_metas(ref, "ESPECIALIDAD", **args),
        "EPS": tabla_metas(ref, "EPS_GRUPO", **args),
        "Régimen": tabla_metas(ref, "REGIMEN", **args),
        "Tipo de servicio": tabla_metas(ref, "TIPO SERVICIO", top=15, unidades=True, **args),
    }

    mod = ref.groupby("MODALIDAD")[TARGET].sum()
    capita = capita_real if capita_real else float(mod.get("Cápita", 0))
    evento = float(mod.get("Evento", 0))
    escenario = {
        "capita": capita, "capita_es_real": bool(capita_real), "evento_actual": evento,
        "evento_meta_eq": meta_eq - capita, "evento_meta_gn": meta_gn - capita,
        "crec_eq": (meta_eq - capita) / evento - 1 if evento else np.nan,
        "crec_gn": (meta_gn - capita) / evento - 1 if evento else np.nan,
        "pct_capita": capita / total_ref if total_ref else 0,
    }
    ev_df = ref[ref["MODALIDAD"] == "Evento"]
    t_ev = ev_df.groupby("EPS_GRUPO")[TARGET].sum().sort_values(ascending=False).rename("Facturado evento").to_frame()
    t_ev["Participación"] = t_ev["Facturado evento"] / max(evento, 1)
    t_ev["Meta evento equilibrio"] = t_ev["Participación"] * escenario["evento_meta_eq"]
    t_ev["Brecha"] = t_ev["Meta evento equilibrio"] - t_ev["Facturado evento"]
    t_ev.index.name = "EPS"
    metas["Escenario evento por EPS"] = t_ev

    diaria = ref.groupby("FECHA")[TARGET].sum()
    proy_diaria = futuro.groupby("FECHA")["PREDICCION"].sum()

    return {
        "df": df, "calidad": calidad, "evaluacion": ev, "metas": metas, "escenario": escenario,
        "gasto": gasto, "margen": margen, "meta_eq": meta_eq, "meta_gn": meta_gn,
        "mes_ref": (ult.year, ult.month), "mes_obj": (anio_obj, mes_obj),
        "total_ref": total_ref, "proyeccion": proyeccion, "habiles": habiles, "festivos": festivos,
        "n_dias": n_dias, "diaria_ref": diaria, "proy_diaria": proy_diaria,
        "habiles_ref": int(calendario(dias_del_mes(ult.year, ult.month))["es_habil"].sum()),
    }


# ==============================================================================
# 6. TEXTOS EXPLICATIVOS
# ==============================================================================
def pesos(x):
    return f"${x:,.0f}".replace(",", ".")


def millones(x):
    return f"${x/1e6:,.1f} M".replace(".", ",") if abs(x) < 1e9 else pesos(x)


def pct(x, dec=1, signo=False):
    s = f"{x*100:+.{dec}f}" if signo else f"{x*100:.{dec}f}"
    return s.replace(".", ",") + " %"


def num(x, dec=0):
    return f"{x:,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def nombre_mes(anio, mes):
    return f"{MESES[mes]} de {anio}"


def explicaciones(r):
    ev, esc = r["evaluacion"], r["escenario"]
    t = ev["tabla"]
    a_ref, m_ref = r["mes_ref"]
    a_obj, m_obj = r["mes_obj"]
    brecha = r["meta_eq"] - r["proyeccion"]
    area = r["metas"]["Área de servicio"]
    top3 = area.head(3)
    tc = r["metas"]["Tipo de consulta"]
    txt = {}
    txt["resumen"] = (
        f"En {nombre_mes(a_ref, m_ref)} el hospital facturó {millones(r['total_ref'])}, que cubren el "
        f"{pct(r['total_ref']/r['gasto'])} del gasto mensual de {pesos(r['gasto'])}. "
        f"Para {nombre_mes(a_obj, m_obj)} ({r['habiles']} días hábiles y {('ningún festivo' if r['festivos'] == 0 else ('1 festivo' if r['festivos'] == 1 else str(r['festivos']) + ' festivos'))}) el modelo "
        f"proyecta {millones(r['proyeccion'])} si la operación sigue igual. "
        + (f"Para alcanzar el equilibrio hay que facturar {millones(brecha)} más ({pct(r['meta_eq']/r['proyeccion']-1)} "
           f"por encima de lo proyectado)." if brecha > 0 else
           f"La proyección supera el punto de equilibrio en {millones(-brecha)}.")
        + f" Para una ganancia del {pct(r['margen'], 0)} la meta es {millones(r['meta_gn'])}."
    )
    txt["modelo"] = (
        f"Se compararon Regresión Lineal, Random Forest y Gradient Boosting con una partición temporal "
        f"(entrenamiento, validación y prueba con los últimos 7 días) y validación cruzada agrupada por día. "
        f"El mejor modelo fue {ev['mejor']}, con RMSE en validación cruzada de {millones(t.loc[ev['mejor'], 'RMSE CV'])} "
        f"por día y área y R² de {num(t.loc[ev['mejor'], 'R² prueba'], 2)} en la semana de prueba. "
        f"La regresión lineal suele quedar atrás porque no capta que el fin de semana afecta distinto a cada área."
    )
    txt["areas"] = (
        "Las mayores brechas para el equilibrio están en "
        + ", ".join(f"{i.lower()} ({millones(v)})" for i, v in top3["Brecha"].items())
        + ". La columna «Meta por día hábil» indica cuánto debe facturar cada área en promedio cada día hábil."
    )
    if len(tc):
        partes = []
        for k in ["Primera vez", "Control / programa", "Urgencias"]:
            if k in tc.index:
                partes.append(f"{num(tc.loc[k, 'Unidades meta'])} consultas de {k.lower()} "
                              f"(≈ {num(tc.loc[k, 'Por día hábil'])} por día hábil)")
        txt["consultas"] = "Para el equilibrio se necesitan cerca de " + "; ".join(partes) + "."
    else:
        txt["consultas"] = "No se encontraron consultas en el archivo."
    txt["programas"] = ("Los programas agrupan las consultas y actividades de promoción y prevención y de control "
                        "de enfermedades crónicas. La meta en unidades se calcula con el valor promedio de cada programa.")
    txt["medicos"] = ("La meta de cada profesional mantiene su peso actual en la facturación. Sirve como referencia "
                      "de productividad; debe ajustarse según agenda, contrato y tipo de servicio que presta.")
    txt["eps"] = ("La meta por EPS muestra cuánto debería facturarse a cada pagador. Revise la columna de régimen: "
                  "en los contratos capitados facturar más no aumenta el ingreso.")
    txt["capita"] = (
        f"El {pct(esc['pct_capita'], 0)} de lo facturado es cápita ({millones(esc['capita'])}), un ingreso fijo. "
        f"Si se mantiene, la facturación por evento debe pasar de {millones(esc['evento_actual'])} a "
        f"{millones(esc['evento_meta_eq'])} ({pct(esc['crec_eq'], 0, True)}) para el equilibrio. "
        + ("Se usó el valor real del contrato de cápita." if esc["capita_es_real"] else
           "Supuesto: lo facturado en cápita equivale al pago del contrato; ingrese el valor real si lo conoce.")
    )
    txt["limitaciones"] = (
        f"El modelo se entrenó con {len(r['calidad']['meses'])} mes(es) de datos. Aprende el efecto del calendario "
        "(días hábiles, fines de semana y festivos), pero con pocos meses no capta tendencias ni estacionalidad. "
        "Cargue más meses para mejorar la proyección."
    )
    return txt
