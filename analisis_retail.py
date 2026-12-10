# -*- coding: utf-8 -*-
"""
Actividad 1 · Análisis de ventas y propuestas de mejora en tiendas Retail de Movistar
Autor: Paul Andres Melo Ramos

QUÉ HACE ESTE SCRIPT (en orden)
  1. Lee el archivo histórico de ventas (CSV): una fila = una compra.
  2. Calcula todos los indicadores del trabajo (descriptivos, campañas, perfiles,
     fidelización, calendario) y las pruebas estadísticas de apoyo.
  3. Dibuja los gráficos y los guarda en la carpeta "graficos".
  4. Construye la presentación PowerPoint en la carpeta "salidas".

CÓMO SE LEE EL CÓDIGO
  - Cada bloque empieza con un comentario que explica QUÉ se calcula y POR QUÉ.
  - Las palabras clave en mayúsculas (CAMPANAS, PALETA...) son constantes que puedes cambiar.
  - Los textos de la presentación están escritos dentro de las funciones "diapositiva_..."
    para que sea fácil leer qué dice cada slide y de dónde sale cada cifra.

USO
  python analisis_retail.py                       (usa data/historico_ventas_Retail.csv)
  python analisis_retail.py --datos "ruta\\al\\archivo.csv"
"""

import argparse
from pathlib import Path

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")  # genera imágenes sin abrir ventanas
import matplotlib.pyplot as plt
from matplotlib.colors import TwoSlopeNorm
from scipy import stats
import statsmodels.formula.api as smf
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

# ---------------------------------------------------------------------------
# CONSTANTES
# ---------------------------------------------------------------------------
# Paleta tomada del diseño del equipo (tema de la presentación de referencia).
NAVY, BLUE, LIGHT_BLUE = "#13294B", "#1A7FD4", "#8EC5F0"
GREEN, RED, GRAY = "#1F9E78", "#C8384F", "#6B7785"
INK, PALE, WHITE = "#1F2A37", "#EEF3F8", "#FFFFFF"

# Meses con campaña de marketing local según el enunciado (año, mes).
CAMPANAS = [(2021, 4), (2022, 9), (2023, 2)]
NOMBRE_CAMPANA = {(2021, 4): "Abril 2021", (2022, 9): "Septiembre 2022", (2023, 2): "Febrero 2023"}
MESES_CORTOS = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
MESES_LARGOS = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
                "agosto", "septiembre", "octubre", "noviembre", "diciembre"]
CATEGORIAS_PLAN = ["Paquetes Internet", "Teléfonos"]  # categorías donde la cita online tiene efecto
# Tramos de edad (los datos van de 18 a 70 años). pd.cut incluye el límite derecho de cada tramo.
LIMITES_EDAD = [17, 29, 44, 59, 200]
TRAMOS_EDAD = ["18-29", "30-44", "45-59", "60-70"]
# Perfiles que se comparan en el ejercicio 3: (título, columna, [(valor en los datos, etiqueta)]).
PERFILES = [
    ("Cita online", "Cita_Online", [("No", "Sin cita"), ("Sí", "Con cita")]),
    ("Nivel socioeconómico", "Nivel_Socioeconomico", [("Bajo", "Bajo"), ("Medio", "Medio"), ("Alto", "Alto")]),
    ("Género", "Género", [("Femenino", "Femenino"), ("Masculino", "Masculino"),
                          ("No especificado", "No especificado")]),
    ("Tramo de edad", "Tramo_Edad", [(t, t) for t in TRAMOS_EDAD]),
]
# Nombre exacto del coeficiente "cita online" en el modelo de regresión (statsmodels lo genera así).
CLAVE_CITA = 'C(Cita_Online, Treatment("No"))[T.Sí]'

CARPETA = Path(__file__).resolve().parent
DATOS_DEFECTO = CARPETA / "data" / "historico_ventas_Retail.csv"
CARPETA_GRAFICOS = CARPETA / "graficos"
CARPETA_SALIDAS = CARPETA / "salidas"


# ---------------------------------------------------------------------------
# FORMATO DE NÚMEROS EN ESTILO ESPAÑOL (1.234,5)
# ---------------------------------------------------------------------------
def es(x, decimales=0):
    """Convierte 1234.5 en '1.234,5' (punto para miles, coma para decimales)."""
    s = f"{x:,.{decimales}f}"
    return s.replace(",", "§").replace(".", ",").replace("§", ".")


def pct(x, decimales=1):
    return f"{es(x, decimales)} %"


def eur(x, decimales=0):
    return f"{es(x, decimales)} €"


# ---------------------------------------------------------------------------
# 1. CARGA Y PREPARACIÓN DE DATOS
# ---------------------------------------------------------------------------
def cargar_datos(ruta):
    """Lee el CSV y prepara las columnas que usaremos.

    - sep=None detecta si el archivo usa coma o punto y coma.
    - Renombramos la columna con tilde para escribir el código sin errores.
    - Convertimos la fecha de texto a fecha real para poder agrupar por mes y año.
    - Marcamos cada compra como "Campaña" si ocurrió en uno de los 3 meses con campaña.
    """
    df = pd.read_csv(ruta, sep=None, engine="python")
    df = df.rename(columns={"Nivel_Socioeconómico": "Nivel_Socioeconomico"})
    df["Fecha"] = pd.to_datetime(df["Fecha_Compra"])
    df["Año"] = df["Fecha"].dt.year
    df["Mes"] = df["Fecha"].dt.month
    df["Campaña"] = [(a, m) in CAMPANAS for a, m in zip(df["Año"], df["Mes"])]
    df["Tramo_Edad"] = pd.cut(df["Edad"], bins=LIMITES_EDAD, labels=TRAMOS_EDAD).astype(str)
    return df


# ---------------------------------------------------------------------------
# 2. CÁLCULO DE INDICADORES
# ---------------------------------------------------------------------------
def calcular(df):
    """Devuelve un diccionario R con todas las cifras que aparecen en la presentación.

    Concepto clave: hay DOS unidades de análisis.
      - La COMPRA: cada fila. Sirve para "qué se vende" y "cuánto vale un ticket".
      - El CLIENTE: se agrupan sus compras. Sirve para "quién compra" y "cuánto gasta".
    Mezclarlas cambia la conclusión (por ejemplo, el efecto de la fidelización).
    """
    R = {}

    # --- 2.1 Datos generales ------------------------------------------------
    R["n_compras"] = len(df)
    R["n_clientes"] = df["ID_Cliente"].nunique()
    R["n_tiendas"] = df["ID_Tienda"].nunique()
    R["n_productos"] = df["ID_Producto"].nunique()
    R["ventas"] = df["Precio"].sum()
    R["fecha_min"], R["fecha_max"] = df["Fecha"].min(), df["Fecha"].max()
    R["nulos"] = int(df.isna().sum().sum())
    R["duplicados"] = int(df.duplicated().sum())

    # --- 2.2 Una fila por cliente (agregación) ------------------------------
    # "first" toma el valor del cliente (edad, género...). Comprobamos que no cambia.
    cl = df.groupby("ID_Cliente").agg(
        edad=("Edad", "first"), genero=("Género", "first"),
        nse=("Nivel_Socioeconomico", "first"), fid=("Fidelizacion", "first"),
        compras=("Precio", "size"), gasto=("Precio", "sum"))
    cl["cita"] = df.groupby("ID_Cliente")["Cita_Online"].apply(lambda s: (s == "Sí").mean())
    cl["fid_bin"] = (cl["fid"] == "Sí").astype(int)
    R["clientes"] = cl
    R["perfil_estable"] = int((df.groupby("ID_Cliente")[["Edad", "Género", "Nivel_Socioeconomico",
                                                         "Fidelizacion"]].nunique() > 1).sum().sum())
    R["edad_media"] = df["Edad"].mean()
    R["edad_cliente_q"] = cl["edad"].quantile([.25, .75]).tolist()
    R["compras_cliente_media"] = cl["compras"].mean()
    R["compras_cliente_mediana"] = cl["compras"].median()
    R["pct_cliente_1_compra"] = (cl["compras"] == 1).mean() * 100
    R["pct_clientes_fid"] = (cl["fid"] == "Sí").mean() * 100
    R["pct_compras_fid"] = (df["Fidelizacion"] == "Sí").mean() * 100
    R["pct_ingresos_fid"] = df.loc[df["Fidelizacion"] == "Sí", "Precio"].sum() / R["ventas"] * 100
    R["pct_clientes_sin_genero"] = (cl["genero"] == "No especificado").mean() * 100

    # --- 2.3 Importe por compra (dispersión y forma) ------------------------
    # La MEDIA se arrastra con los importes muy altos; la MEDIANA es más representativa.
    p = df["Precio"]
    R["ticket_media"], R["ticket_mediana"] = p.mean(), p.median()
    R["ticket_q1"], R["ticket_q3"] = p.quantile(.25), p.quantile(.75)
    R["ticket_sd"] = p.std()
    R["ticket_min"], R["ticket_max"] = p.min(), p.max()
    R["ticket_cv"] = p.std() / p.mean() * 100      # coeficiente de variación (dispersión relativa)
    R["ticket_asimetria"] = p.skew()               # > 0 = cola hacia importes altos

    # --- 2.4 Qué se vende: categorías --------------------------------------
    cat = df.groupby("Categoría").agg(compras=("Precio", "size"), ventas=("Precio", "sum"),
                                      ticket=("Precio", "mean"))
    cat["pct_compras"] = cat["compras"] / cat["compras"].sum() * 100
    cat["pct_ventas"] = cat["ventas"] / cat["ventas"].sum() * 100
    R["categorias"] = cat
    R["pct_pago_domiciliacion"] = (df["Método_Pago"] == "Domiciliación bancaria").mean() * 100

    # --- 2.5 Campañas: ¿han funcionado? ------------------------------------
    # Un mes = una observación. Hay 36 meses: 3 con campaña y 33 sin campaña.
    mon = df.groupby(["Año", "Mes"]).agg(compras=("Precio", "size"),
                                         ingresos=("Precio", "sum")).reset_index()
    mon["Campaña"] = [(a, m) in CAMPANAS for a, m in zip(mon["Año"], mon["Mes"])]
    R["mensual"] = mon
    sc = mon[~mon["Campaña"]]
    cc = mon[mon["Campaña"]]
    R["sc_compras_media"], R["sc_compras_sd"] = sc["compras"].mean(), sc["compras"].std()
    R["sc_ingresos_media"] = sc["ingresos"].mean()
    # t de Welch: compara dos medias sin suponer varianzas iguales.
    # Con solo 3 meses de campaña el resultado es frágil: se debe interpretar con cautela.
    t_c = stats.ttest_ind(cc["compras"], sc["compras"], equal_var=False)
    R["t_compras"], R["p_compras"] = t_c.statistic, t_c.pvalue
    t_i = stats.ttest_ind(cc["ingresos"], sc["ingresos"], equal_var=False)
    R["t_ingresos"], R["p_ingresos"] = t_i.statistic, t_i.pvalue
    R["incr_compras"] = (cc["compras"].mean() / sc["compras"].mean() - 1) * 100
    R["incr_ingresos"] = (cc["ingresos"].mean() / sc["ingresos"].mean() - 1) * 100
    # Ticket: ¿cambia el importe medio de la compra en meses con campaña?
    t_tk = stats.ttest_ind(df.loc[df["Campaña"], "Precio"], df.loc[~df["Campaña"], "Precio"],
                           equal_var=False)
    R["p_ticket_campana"] = t_tk.pvalue
    R["ticket_campana"] = df.loc[df["Campaña"], "Precio"].mean()
    R["ticket_no_campana"] = df.loc[~df["Campaña"], "Precio"].mean()

    filas_campana = []
    for a, m in CAMPANAS:
        fila = mon[(mon["Año"] == a) & (mon["Mes"] == m)].iloc[0]
        mismo_mes_otros = mon[(mon["Mes"] == m) & (mon["Año"] != a)]["compras"].mean()
        filas_campana.append({
            "nombre": NOMBRE_CAMPANA[(a, m)],
            "compras": int(fila["compras"]),
            "vs_media": (fila["compras"] / R["sc_compras_media"] - 1) * 100,
            "vs_mismo_mes": (fila["compras"] / mismo_mes_otros - 1) * 100,
            # z = a cuántas desviaciones típicas queda el mes sobre la media de los meses sin campaña.
            "z": (fila["compras"] - R["sc_compras_media"]) / R["sc_compras_sd"],
            "ingresos": fila["ingresos"],
            "ticket": fila["ingresos"] / fila["compras"],
            "ingreso_extra": fila["ingresos"] - R["sc_ingresos_media"],
        })
    R["campanas"] = filas_campana

    # Ranking de los meses con más compras (para destacar que 3 de los 4 primeros son de campaña)
    R["top4_meses"] = mon.sort_values("compras", ascending=False).head(4)

    # Efecto por tienda: compras medias por mes, con y sin campaña.
    tm = df.groupby(["ID_Tienda", "Año", "Mes"]).agg(compras=("Precio", "size"),
                                                     ingresos=("Precio", "sum"),
                                                     camp=("Campaña", "max")).reset_index()
    s_n = tm.groupby(["ID_Tienda", "camp"])["compras"].mean().unstack()
    s_i = tm.groupby(["ID_Tienda", "camp"])["ingresos"].mean().unstack()
    R["efecto_tienda_compras"] = ((s_n[True] / s_n[False] - 1) * 100).sort_values()
    R["efecto_tienda_ingresos"] = ((s_i[True] / s_i[False] - 1) * 100).sort_values()

    # --- 2.6 Perfiles de gasto y probabilidades condicionadas ---------------
    df["mas_600"] = df["Precio"] > 600
    R["p600_cita"] = df.groupby("Cita_Online")["mas_600"].mean() * 100
    R["p600_nse"] = df.groupby("Nivel_Socioeconomico")["mas_600"].mean() * 100
    R["ticket_nse"] = df.groupby("Nivel_Socioeconomico")["Precio"].mean()
    R["ticket_cita"] = df.groupby("Cita_Online")["Precio"].mean()
    R["ticket_cat_cita"] = df.groupby(["Categoría", "Cita_Online"])["Precio"].mean().unstack()
    R["ticket_cat_nse"] = df.groupby(["Categoría", "Nivel_Socioeconomico"])["Precio"].mean().unstack()
    R["ticket_tienda"] = df.groupby("ID_Tienda")["Precio"].mean()
    R["n_cat_cita"] = df.groupby(["Categoría", "Cita_Online"]).size().unstack()

    # Medidas descriptivas del importe en cada perfil (lo que se ve en los diagramas de caja).
    # p600 = P(compra > 600 € | grupo): probabilidad condicionada.
    filas_perfil = []
    for variable, columna, niveles in PERFILES:
        for valor, etiqueta in niveles:
            x = df.loc[df[columna] == valor, "Precio"]
            filas_perfil.append({"variable": variable, "grupo": etiqueta, "n": len(x), "media": x.mean(),
                                 "mediana": x.median(), "q1": x.quantile(.25), "q3": x.quantile(.75),
                                 "p600": (x > 600).mean() * 100})
    R["perfiles"] = filas_perfil

    # Tamaño del efecto d de Cohen: cuánto se separan las medias en unidades de desviación.
    def cohen_d(a, b):
        return (a.mean() - b.mean()) / np.sqrt((a.var() + b.var()) / 2)

    R["d_cita"] = cohen_d(df.loc[df["Cita_Online"] == "Sí", "Precio"],
                          df.loc[df["Cita_Online"] == "No", "Precio"])
    t_cita = stats.ttest_ind(df.loc[df["Cita_Online"] == "Sí", "Precio"],
                             df.loc[df["Cita_Online"] == "No", "Precio"], equal_var=False)
    R["t_cita"] = t_cita.statistic

    # ANOVA: ¿el nivel socioeconómico cambia la media? η² = % de la variación del importe
    # que explica el nivel (cuanto más pequeño, menos "explica" aunque sea significativo).
    grupos_nse = [g["Precio"].values for _, g in df.groupby("Nivel_Socioeconomico")]
    R["anova_nse"] = stats.f_oneway(*grupos_nse)
    mu = df["Precio"].mean()
    ss_total = ((df["Precio"] - mu) ** 2).sum()
    ss_entre = sum(len(g) * (g["Precio"].mean() - mu) ** 2
                   for _, g in df.groupby("Nivel_Socioeconomico"))
    R["eta2_nse"] = ss_entre / ss_total * 100
    R["anova_genero"] = stats.f_oneway(*[g["Precio"].values for _, g in df.groupby("Género")])
    R["anova_tienda"] = stats.f_oneway(*[g["Precio"].values for _, g in df.groupby("ID_Tienda")])
    R["pearson_edad"] = stats.pearsonr(df["Edad"], df["Precio"])

    # --- 2.7 Fidelización: por compra y por cliente -------------------------
    R["ticket_fid"] = df.groupby("Fidelizacion")["Precio"].mean()
    R["t_ticket_fid"] = stats.ttest_ind(df.loc[df["Fidelizacion"] == "Sí", "Precio"],
                                        df.loc[df["Fidelizacion"] == "No", "Precio"],
                                        equal_var=False)
    por_fid = cl.groupby("fid").agg(compras=("compras", "mean"), gasto=("gasto", "mean"))
    R["cliente_fid"] = por_fid
    R["t_compras_fid"] = stats.ttest_ind(cl.loc[cl["fid"] == "Sí", "compras"],
                                         cl.loc[cl["fid"] == "No", "compras"], equal_var=False)
    R["t_gasto_fid"] = stats.ttest_ind(cl.loc[cl["fid"] == "Sí", "gasto"],
                                       cl.loc[cl["fid"] == "No", "gasto"], equal_var=False)
    R["d_gasto_fid"] = cohen_d(cl.loc[cl["fid"] == "Sí", "gasto"],
                               cl.loc[cl["fid"] == "No", "gasto"])
    R["pct_gasto_1500"] = cl.assign(g=cl["gasto"] > 1500).groupby("fid")["g"].mean() * 100
    # Segmentación de valor por frecuencia (valor añadido): cuánto ingreso aporta cada grupo.
    seg = pd.cut(cl["compras"], bins=[0, 1, 3, 6], labels=["1 compra", "2-3 compras", "4-6 compras"])
    R["valor_por_frecuencia"] = cl.groupby(seg, observed=False)["gasto"].sum() / cl["gasto"].sum() * 100
    R["clientes_por_frecuencia"] = cl.groupby(seg, observed=False).size() / len(cl) * 100

    # --- 2.8 Regresiones (apoyo, no obligatorias según el enunciado) --------
    # Ticket por compra: ¿qué factores explican el importe?
    # Cada coeficiente = cuántos euros más (o menos) se paga frente a la categoría de referencia.
    mod_t = smf.ols('Precio ~ C(Nivel_Socioeconomico, Treatment("Bajo")) '
                    '+ C(Género, Treatment("Femenino")) + C(Cita_Online, Treatment("No")) '
                    '+ C(Fidelizacion, Treatment("No"))', data=df).fit()
    R["reg_ticket"] = mod_t
    # Gasto por cliente: el mismo análisis pero una fila por cliente.
    mod_c = smf.ols('gasto ~ C(nse, Treatment("Bajo")) + C(genero, Treatment("Femenino")) '
                    '+ cita + fid_bin', data=cl.reset_index()).fit()
    R["reg_gasto_cliente"] = mod_c

    # Compras por día: efecto de la campaña controlando mes y año.
    cal = pd.date_range("2021-01-01", "2023-12-31")
    diario = df.groupby("Fecha").size().reindex(cal, fill_value=0).to_frame("n")
    diario["Mes"], diario["Año"] = diario.index.month, diario.index.year
    diario["camp"] = [int((a, m) in CAMPANAS) for a, m in zip(diario["Año"], diario["Mes"])]
    mod_d = smf.ols("n ~ camp + C(Mes) + C(Año)", data=diario.reset_index()).fit()
    R["reg_diaria"] = mod_d
    # Mismo modelo con datos mensuales (36 observaciones): aquí el R² sube mucho.
    mon_reg = mon.assign(camp=mon["Campaña"].astype(int))
    R["reg_mensual"] = smf.ols("compras ~ camp + C(Mes) + C(Año)", data=mon_reg).fit()
    R["anova_dia_sin_campana"] = stats.f_oneway(*[
        diario[(diario["Mes"] == k) & (diario["camp"] == 0) & (diario["n"] > 0)]["n"].values
        for k in range(1, 13)])

    # --- 2.9 Calendario: patrones mensuales ---------------------------------
    # Índice = compras medias de ese mes / media mensual × 100.  100 = mes normal.
    # Se calcula SIN los meses de campaña para que no contaminen el patrón.
    media_sc = sc["compras"].mean()
    R["indice_mes"] = sc.groupby("Mes")["compras"].mean() / media_sc * 100
    R["compras_por_anio"] = df.groupby("Año").size()
    ingresos_trim = df.groupby(df["Fecha"].dt.quarter)["Precio"].sum()
    R["pct_ingresos_q4"] = ingresos_trim.loc[4] / df["Precio"].sum() * 100

    # Índice por categoría y mes (pregunta del ejercicio 4: "repite el gráfico por categoría").
    tab = df.groupby(["Categoría", "Año", "Mes"]).size().rename("n").reset_index()
    rejilla = pd.MultiIndex.from_product([df["Categoría"].unique(), range(2021, 2024), range(1, 13)],
                                         names=["Categoría", "Año", "Mes"])
    tab = tab.set_index(["Categoría", "Año", "Mes"]).reindex(rejilla, fill_value=0).reset_index()
    tab["Campaña"] = [(a, m) in CAMPANAS for a, m in zip(tab["Año"], tab["Mes"])]
    base = tab[~tab["Campaña"]]
    medio_cat = base.groupby("Categoría")["n"].mean()
    mes_medio_cat = base.groupby(["Categoría", "Mes"])["n"].mean().unstack("Mes")
    R["indice_cat_mes"] = mes_medio_cat.div(medio_cat, axis=0) * 100

    # --- 2.9b Datos del avance del equipo --------------------------------------
    # Subida de cada categoría en cada campaña frente a su media sin campaña.
    en_campana = tab[tab["Campaña"]].set_index("Categoría")["n"]
    subida_cat = (en_campana / medio_cat.reindex(en_campana.index) - 1) * 100
    R["subida_cat_min"], R["subida_cat_max"] = subida_cat.min(), subida_cat.max()
    # Lo mismo por tienda y campaña (sin promediar las tres campañas).
    con = tm["camp"].astype(bool)
    base_tienda = tm[~con].groupby("ID_Tienda")["compras"].mean()
    efecto = (tm[con]["compras"].values / base_tienda.loc[tm[con]["ID_Tienda"]].values - 1) * 100
    R["tienda_campana_min"], R["tienda_campana_max"] = efecto.min(), efecto.max()
    # Regresión de compras por día: compras del mes / días de calendario, con campaña, mes y año.
    dias = [pd.Period(f"{a}-{m:02d}").days_in_month for a, m in zip(mon["Año"], mon["Mes"])]
    por_dia = mon.assign(por_dia=mon["compras"] / dias, camp=mon["Campaña"].astype(int))
    R["reg_por_dia"] = smf.ols("por_dia ~ camp + C(Mes) + C(Año)", data=por_dia).fit()
    R["compras_dia_media"] = por_dia["por_dia"].mean()
    # Tendencia: pendiente de las compras mensuales a lo largo de los 36 meses.
    R["p_tendencia"] = stats.linregress(np.arange(len(mon)), mon["compras"]).pvalue
    pagos = df["Método_Pago"].value_counts(normalize=True) * 100
    R["pct_pago_tarjeta"] = pagos["Tarjeta de débito"] + pagos["Tarjeta de crédito"]
    R["pct_pago_efectivo"], R["pct_pago_financiacion"] = pagos["Efectivo"], pagos["Financiación"]

    # --- 2.10 Valor añadido: escenario de cita online (ilustrativo, NO causal) ----
    # Idea: si sube 10 puntos la proporción de compras con cita en Teléfonos e internet,
    # ¿cuánto ingreso adicional aparece? Usa la diferencia de ticket observada con/sin cita.
    # Advertencia: la asociación puede venir de que compran con cita los clientes de más gasto.
    delta = R["ticket_cat_cita"]["Sí"] - R["ticket_cat_cita"]["No"]
    n_cat = df["Categoría"].value_counts()
    extra_3_anios = 0.10 * sum(n_cat[c] * delta[c] for c in CATEGORIAS_PLAN)
    R["escenario_cita_anual"] = extra_3_anios / 3
    R["cita_actual_plan"] = (df.loc[df["Categoría"].isin(CATEGORIAS_PLAN), "Cita_Online"] == "Sí").mean() * 100
    R["delta_cita"] = delta

    # --- 2.11 Valor añadido: punto de equilibrio de las campañas ----------------
    # Coste máximo rentable = ingreso extra × margen bruto. El margen NO está en los datos:
    # se prueban tres márgenes supuestos (20 %, 30 % y 40 %).
    R["margenes"] = [0.20, 0.30, 0.40]
    return R


# ---------------------------------------------------------------------------
# 3. GRÁFICOS (imágenes PNG con la paleta del equipo)
# ---------------------------------------------------------------------------
def estilo_ejes(ax):
    """Quita los bordes superior y derecho para un aspecto más limpio."""
    for lado in ["top", "right"]:
        ax.spines[lado].set_visible(False)
    ax.tick_params(colors=INK, labelsize=11)
    ax.grid(axis="y", alpha=0.25)


def preparar_matplotlib():
    plt.rcParams.update({"font.family": ["Arial", "DejaVu Sans"], "font.size": 11,
                         "axes.edgecolor": GRAY, "axes.labelcolor": INK})


def grafico_histograma(df, R, ruta):
    """Histograma de importes por compra: muestra la cola hacia importes altos."""
    fig, ax = plt.subplots(figsize=(7.6, 4.5), dpi=200)
    bins = np.arange(0, df["Precio"].max() + 50, 50)
    ax.hist(df["Precio"], bins=bins, color=BLUE, edgecolor="white", linewidth=0.3)
    ax.axvline(R["ticket_media"], color=RED, lw=2, ls="--")
    ax.axvline(R["ticket_mediana"], color=NAVY, lw=2)
    ax.text(R["ticket_media"] + 15, ax.get_ylim()[1] * 0.92,
            f"Media {eur(R['ticket_media'], 2)}", color=RED, fontsize=11, fontweight="bold")
    ax.text(R["ticket_mediana"] + 15, ax.get_ylim()[1] * 0.80,
            f"Mediana {eur(R['ticket_mediana'], 2)}", color=NAVY, fontsize=11, fontweight="bold")
    ax.set_xlabel("Importe por compra (€), tramos de 50 €")
    ax.set_ylabel("Número de compras")
    ax.set_xlim(0, 1600)
    estilo_ejes(ax)
    fig.tight_layout()
    fig.savefig(ruta)
    plt.close(fig)


def grafico_categorias(R, ruta):
    """Compara el peso de cada categoría en número de compras frente a importe."""
    cat = R["categorias"].sort_values("pct_ventas")
    fig, ax = plt.subplots(figsize=(7.6, 4.5), dpi=200)
    y = np.arange(len(cat))
    alto = 0.38
    ax.barh(y + alto / 2, cat["pct_compras"], height=alto, color=LIGHT_BLUE, label="% de compras")
    ax.barh(y - alto / 2, cat["pct_ventas"], height=alto, color=NAVY, label="% de ventas (€)")
    for i, (c, v) in enumerate(zip(cat["pct_compras"], cat["pct_ventas"])):
        ax.text(c + 0.8, i + alto / 2, pct(c), va="center", fontsize=10, color=INK)
        ax.text(v + 0.8, i - alto / 2, pct(v), va="center", fontsize=10, color=NAVY, fontweight="bold")
    ax.set_yticks(y)
    ax.set_yticklabels(cat.index)
    ax.set_xlabel("Porcentaje del total")
    ax.legend(frameon=False, loc="lower right")
    estilo_ejes(ax)
    ax.grid(axis="x", alpha=0.25)
    ax.grid(axis="y", alpha=0)
    fig.tight_layout()
    fig.savefig(ruta)
    plt.close(fig)


def grafico_frecuencia_clientes(R, ruta):
    """Cuántos clientes compraron 1, 2, ... 6 veces (la mayoría compra 2-4 veces)."""
    cl = R["clientes"]
    conteo = cl["compras"].value_counts().sort_index()
    fig, ax = plt.subplots(figsize=(6.2, 3.45), dpi=200)  # baja: deja sitio a la tarjeta inferior
    colores = [RED if k == 1 else BLUE for k in conteo.index]
    ax.bar(conteo.index.astype(str), conteo.values, color=colores, width=0.65)
    for x, v in zip(conteo.index.astype(str), conteo.values):
        ax.text(x, v + 80, es(v), ha="center", fontsize=10, color=INK)
    ax.set_xlabel("Número de compras del cliente en 2021-2023")
    ax.set_ylabel("Número de clientes")
    estilo_ejes(ax)
    fig.tight_layout()
    fig.savefig(ruta)
    plt.close(fig)


def grafico_campanas(R, ruta):
    """36 meses: barras de compras; los meses con campaña resaltados y banda de ±1 desviación."""
    mon = R["mensual"]
    etiquetas = [f"{MESES_CORTOS[m - 1]}\n{str(a)[2:]}" for a, m in zip(mon["Año"], mon["Mes"])]
    colores = [BLUE if c else LIGHT_BLUE for c in mon["Campaña"]]
    fig, ax = plt.subplots(figsize=(12.1, 4.1), dpi=200)
    ax.bar(range(len(mon)), mon["compras"], color=colores, width=0.7)
    ax.axhline(R["sc_compras_media"], color=NAVY, lw=1.6, ls="--")
    ax.axhspan(R["sc_compras_media"] - R["sc_compras_sd"], R["sc_compras_media"] + R["sc_compras_sd"],
               color=GRAY, alpha=0.12)
    ax.set_ylim(mon["compras"].min() * 0.9, mon["compras"].max() * 1.05)
    ax.set_xticks(range(len(mon)))
    ax.set_xticklabels(etiquetas, fontsize=7.5)
    ax.set_ylabel("Compras al mes")
    ax.text(len(mon) - 0.5, R["sc_compras_media"] + 12,
            f"Media sin campaña: {es(R['sc_compras_media'], 1)}", ha="right", color=NAVY, fontsize=10)
    estilo_ejes(ax)
    fig.tight_layout()
    fig.savefig(ruta)
    plt.close(fig)


def grafico_efecto_tienda(R, ruta):
    """Efecto de la campaña en compras por tienda (% de cambio medio mensual)."""
    serie = R["efecto_tienda_compras"]
    fig, ax = plt.subplots(figsize=(7.6, 4.6), dpi=200)
    colores = [GREEN if v > 0 else RED for v in serie.values]
    ax.barh(serie.index, serie.values, color=colores, height=0.6)
    for i, v in enumerate(serie.values):
        ax.text(v + 0.3, i, f"+{es(v, 1)} %", va="center", fontsize=10, color=INK)
    media = R["incr_compras"]
    ax.axvline(media, color=NAVY, ls="--", lw=1.5)
    ax.set_xlabel(f"Cambio en compras medias mensuales con campaña (%)\n"
                  f"Línea discontinua = media de todas las tiendas: +{es(media, 1)} %")
    ax.set_xlim(0, max(serie.values) + 4)
    estilo_ejes(ax)
    ax.grid(axis="x", alpha=0.25)
    ax.grid(axis="y", alpha=0)
    fig.tight_layout()
    fig.savefig(ruta)
    plt.close(fig)


def grafico_cita_categoria(R, ruta):
    """Ticket medio por categoría, con y sin cita online."""
    tk = R["ticket_cat_cita"].loc[["Teléfonos", "Paquetes Internet", "Contenidos Multimedia", "Accesorios"]]
    fig, ax = plt.subplots(figsize=(7.6, 4.5), dpi=200)
    x = np.arange(len(tk))
    ancho = 0.38
    ax.bar(x - ancho / 2, tk["No"], ancho, color=GRAY, label="Sin cita online")
    ax.bar(x + ancho / 2, tk["Sí"], ancho, color=BLUE, label="Con cita online")
    for i, (a, b) in enumerate(zip(tk["No"], tk["Sí"])):
        ax.text(i - ancho / 2, a + 12, es(a), ha="center", fontsize=9.5, color=INK)
        ax.text(i + ancho / 2, b + 12, es(b), ha="center", fontsize=9.5, color=BLUE, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(["Teléfonos", "Paquetes\nInternet", "Contenidos\nMultimedia", "Accesorios"])
    ax.set_ylabel("Ticket medio por compra (€)")
    ax.set_title("Ticket medio según cita online", fontsize=13, color=NAVY, fontweight="bold")
    ax.legend(frameon=False, loc="upper right")
    estilo_ejes(ax)
    fig.tight_layout()
    fig.savefig(ruta)
    plt.close(fig)


def grafico_telefonos_nivel(R, ruta):
    """Ticket medio de Teléfonos según el nivel socioeconómico del cliente."""
    tk = R["ticket_cat_nse"].loc["Teléfonos", ["Bajo", "Medio", "Alto"]]
    fig, ax = plt.subplots(figsize=(7.6, 4.5), dpi=200)
    ax.bar(tk.index, tk.values, color=BLUE, width=0.6)
    for i, v in enumerate(tk.values):
        ax.text(i, v + 12, eur(v, 2), ha="center", fontsize=11, color=INK, fontweight="bold")
    ax.set_title("Ticket medio de Teléfonos por nivel socioeconómico", fontsize=13, color=NAVY,
                 fontweight="bold")
    ax.set_ylabel("Ticket medio por compra (€)")
    ax.set_ylim(0, tk.max() * 1.15)
    estilo_ejes(ax)
    fig.tight_layout()
    fig.savefig(ruta)
    plt.close(fig)


def dibujar_cajas(ax, datos, etiquetas, colores):
    """Diagrama de caja: la caja es el 50 % central, la línea la mediana y el rombo la media."""
    cajas = ax.boxplot(datos, patch_artist=True, showmeans=True, widths=0.6,
                       meanprops={"marker": "D", "markerfacecolor": "white", "markeredgecolor": INK,
                                  "markersize": 6},
                       medianprops={"color": INK, "linewidth": 2},
                       flierprops={"marker": ".", "markersize": 2, "markeredgecolor": GRAY, "alpha": 0.25})
    for caja, color in zip(cajas["boxes"], colores):
        caja.set_facecolor(color)
    ax.set_xticks(range(1, len(etiquetas) + 1))
    ax.set_xticklabels(etiquetas)


def grafico_fidelizacion(df, R, ruta):
    """Tres paneles: importe por compra, compras por cliente y gasto por cliente."""
    cl = R["clientes"]
    cf = R["cliente_fid"].loc[["No", "Sí"]]
    fig, (a1, a2, a3) = plt.subplots(1, 3, figsize=(7.8, 4.5), dpi=200)
    etiquetas = ["No\nfidelizado", "Fidelizado"]
    colores = [LIGHT_BLUE, BLUE]
    dibujar_cajas(a1, [df.loc[df["Fidelizacion"] == k, "Precio"] for k in ("No", "Sí")], etiquetas, colores)
    a1.set_title("Importe por compra (€)", fontsize=11, color=NAVY, fontweight="bold")
    a2.bar(etiquetas, cf["compras"], color=colores, width=0.6)
    a2.set_title("Compras por cliente", fontsize=11, color=NAVY, fontweight="bold")
    for i, v in enumerate(cf["compras"]):
        a2.text(i, v + 0.05, es(v, 2), ha="center", fontsize=11, fontweight="bold", color=INK)
    dibujar_cajas(a3, [cl.loc[cl["fid"] == k, "gasto"] for k in ("No", "Sí")], etiquetas, colores)
    a3.set_title("Gasto por cliente (€)", fontsize=11, color=NAVY, fontweight="bold")
    for a in (a1, a2, a3):
        estilo_ejes(a)
        a.tick_params(labelsize=9.5)
    fig.tight_layout()
    fig.savefig(ruta)
    plt.close(fig)


def grafico_cajas_perfiles(df, ruta):
    """Importe por compra según cita online, nivel socioeconómico, género y tramo de edad."""
    anchos = [len(niveles) for _, _, niveles in PERFILES]
    fig, ejes = plt.subplots(1, len(PERFILES), figsize=(12.1, 4.4), dpi=200, sharey=True,
                             gridspec_kw={"width_ratios": anchos})
    for ax, (variable, columna, niveles) in zip(ejes, PERFILES):
        datos = [df.loc[df[columna] == valor, "Precio"] for valor, _ in niveles]
        etiquetas = [etiqueta.replace("No especificado", "No espe-\ncificado") for _, etiqueta in niveles]
        dibujar_cajas(ax, datos, etiquetas, [LIGHT_BLUE] * len(niveles))
        ax.set_title(variable, fontsize=11, color=NAVY, fontweight="bold")
        estilo_ejes(ax)
        ax.tick_params(axis="x", labelsize=9)
    ejes[0].set_ylabel("Importe por compra (€)")
    fig.tight_layout()
    fig.savefig(ruta)
    plt.close(fig)


def grafico_perfil_clientes(R, ruta):
    """Perfil sociodemográfico: % de clientes por tramo de edad, género y nivel socioeconómico."""
    cl = R["clientes"]
    edad = pd.cut(cl["edad"], bins=LIMITES_EDAD, labels=TRAMOS_EDAD).astype(str)
    paneles = [
        ("Edad", edad.value_counts(normalize=True).reindex(TRAMOS_EDAD) * 100, TRAMOS_EDAD),
        ("Género", cl["genero"].value_counts(normalize=True).reindex(
            ["Femenino", "Masculino", "No especificado"]) * 100, ["Femenino", "Masculino", "No especificado"]),
        ("Nivel socioeconómico", cl["nse"].value_counts(normalize=True).reindex(
            ["Bajo", "Medio", "Alto"]) * 100, ["Bajo", "Medio", "Alto"]),
    ]
    fig, ejes = plt.subplots(1, 3, figsize=(12.1, 2.7), dpi=200)
    for ax, (titulo, serie, etiquetas) in zip(ejes, paneles):
        ax.bar(etiquetas, serie.values, color=BLUE, width=0.65)
        for i, v in enumerate(serie.values):
            ax.text(i, v + 1, pct(v), ha="center", fontsize=9.5, color=INK)
        ax.set_title(f"{titulo} (% de clientes)", fontsize=11, color=NAVY, fontweight="bold")
        ax.set_ylim(0, serie.max() * 1.22)
        estilo_ejes(ax)
        ax.tick_params(labelsize=9.5)
        ax.set_yticks([])
        ax.spines["left"].set_visible(False)
    fig.tight_layout()
    fig.savefig(ruta)
    plt.close(fig)


def grafico_indice_mes(R, ruta):
    """Índice mensual sin campañas: 100 = mes medio. Picos y valle destacados."""
    idx = R["indice_mes"]
    colores = [BLUE if v >= 105 else (RED if v <= 95 else LIGHT_BLUE) for v in idx.values]
    fig, ax = plt.subplots(figsize=(7.6, 4.5), dpi=200)
    ax.bar(MESES_CORTOS, idx.values, color=colores, width=0.7)
    ax.axhline(100, color=NAVY, ls="--", lw=1.4)
    for i, v in enumerate(idx.values):
        ax.text(i, v + 0.8, es(v, 0), ha="center", fontsize=10, color=INK)
    ax.set_ylim(80, 118)
    ax.set_ylabel("Índice (100 = mes medio)")
    estilo_ejes(ax)
    fig.tight_layout()
    fig.savefig(ruta)
    plt.close(fig)


def grafico_mapa_calor(R, ruta):
    """Mapa de calor: categoría × mes. Azul = por encima de la media; rojo = por debajo."""
    idx = R["indice_cat_mes"]
    orden = ["Teléfonos", "Paquetes Internet", "Contenidos Multimedia", "Accesorios"]
    datos = idx.loc[orden].values
    fig, ax = plt.subplots(figsize=(12.1, 3.9), dpi=200)
    im = ax.imshow(datos, cmap="RdBu_r", norm=TwoSlopeNorm(vmin=70, vcenter=100, vmax=130), aspect="auto")
    ax.set_xticks(range(12))
    ax.set_xticklabels(MESES_CORTOS)
    ax.set_yticks(range(len(orden)))
    ax.set_yticklabels(orden)
    for i in range(datos.shape[0]):
        for j in range(datos.shape[1]):
            v = datos[i, j]
            ax.text(j, i, es(v, 0), ha="center", va="center", fontsize=10,
                    color="white" if abs(v - 100) > 14 else INK, fontweight="bold")
    for lado in ["top", "right", "left", "bottom"]:
        ax.spines[lado].set_visible(False)
    fig.colorbar(im, ax=ax, fraction=0.025, pad=0.01, label="Índice (100 = media de la categoría)")
    fig.tight_layout()
    fig.savefig(ruta)
    plt.close(fig)


# ---------------------------------------------------------------------------
# 4. CONSTRUCCIÓN DE LA PRESENTACIÓN
# ---------------------------------------------------------------------------
def rgb(hex_):
    """Convierte '#13294B' (formato de matplotlib) al color que espera PowerPoint."""
    return RGBColor.from_string(hex_.lstrip("#"))


def texto(slide, x, y, w, h, contenido, size=14, bold=False, color=INK,
          align=None, anchor=None):
    """Añade un cuadro de texto. 'contenido' puede ser una cadena o una lista de párrafos."""
    caja = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = caja.text_frame
    tf.word_wrap = True
    if anchor is not None:
        tf.vertical_anchor = anchor
    parrafos = contenido if isinstance(contenido, list) else [contenido]
    for i, linea in enumerate(parrafos):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        run = p.add_run()
        run.text = linea
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.name = "Calibri"
        run.font.color.rgb = rgb(color)
        if align is not None:
            p.alignment = align
        p.space_after = Pt(4)
    return caja


def rectangulo(slide, x, y, w, h, color, forma=MSO_SHAPE.ROUNDED_RECTANGLE):
    sh = slide.shapes.add_shape(forma, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = rgb(color)
    sh.line.fill.background()
    sh.shadow.inherit = False
    if forma == MSO_SHAPE.ROUNDED_RECTANGLE:
        sh.adjustments[0] = 0.08
    return sh


def cabecera(slide, etiqueta, titulo):
    """Encabezado de cada diapositiva: etiqueta pequeña (ejercicio) + título con la conclusión."""
    texto(slide, 0.6, 0.32, 10.0, 0.34, etiqueta, size=13, bold=True, color=BLUE)
    texto(slide, 0.6, 0.66, 12.13, 0.8, titulo, size=26, bold=True, color=NAVY)


def pie(slide, fuente, numero):
    texto(slide, 0.6, 6.98, 11.4, 0.32, "Fuente: " + fuente, size=10, color=GRAY)
    texto(slide, 12.33, 7.0, 0.5, 0.3, str(numero), size=10, color=GRAY, align=PP_ALIGN.RIGHT)


def tarjeta_kpi(slide, x, y, w, h, numero, etiqueta, color=NAVY, fondo=PALE, n_size=26):
    """Tarjeta con un número grande arriba y una explicación debajo."""
    rectangulo(slide, x, y, w, h, fondo)
    texto(slide, x + 0.2, y + 0.1, w - 0.4, 0.6, numero, size=n_size, bold=True, color=color)
    texto(slide, x + 0.2, y + 0.8, w - 0.4, h - 0.85, etiqueta, size=12, color=INK)


def tarjeta(slide, x, y, w, h, titulo, cuerpo, color=NAVY, fondo=PALE, t_size=14, c_size=12):
    rectangulo(slide, x, y, w, h, fondo)
    texto(slide, x + 0.2, y + 0.12, w - 0.4, 0.4, titulo, size=t_size, bold=True, color=color)
    texto(slide, x + 0.2, y + 0.5, w - 0.4, h - 0.6, cuerpo, size=c_size, color=INK)


def fila_numerada(slide, y, numero, titulo, cuerpo, h=0.86):
    rectangulo(slide, 0.6, y, 12.13, h, PALE)
    circulo = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.8), Inches(y + (h - 0.5) / 2),
                                     Inches(0.5), Inches(0.5))
    circulo.fill.solid()
    circulo.fill.fore_color.rgb = rgb(BLUE)
    circulo.line.fill.background()
    tf = circulo.text_frame
    tf.text = str(numero)
    tf.paragraphs[0].alignment = PP_ALIGN.CENTER
    tf.paragraphs[0].runs[0].font.size = Pt(16)
    tf.paragraphs[0].runs[0].font.bold = True
    tf.paragraphs[0].runs[0].font.color.rgb = rgb(WHITE)
    texto(slide, 1.5, y, 2.4, h, titulo, size=15, bold=True, color=NAVY, anchor=MSO_ANCHOR.MIDDLE)
    texto(slide, 3.9, y, 8.7, h, cuerpo, size=13, color=INK, anchor=MSO_ANCHOR.MIDDLE)


def tabla(slide, x, y, ancho_total, filas, anchos, tam=12, alto_fila=0.4):
    """Tabla con cabecera azul marino y filas alternadas, como en el diseño del equipo."""
    n_f, n_c = len(filas), len(filas[0])
    gt = slide.shapes.add_table(n_f, n_c, Inches(x), Inches(y), Inches(ancho_total),
                                Inches(alto_fila * n_f))
    t = gt.table
    for j, a in enumerate(anchos):
        t.columns[j].width = Inches(a)
    for i, fila in enumerate(filas):
        for j, valor in enumerate(fila):
            celda = t.cell(i, j)
            celda.margin_left = celda.margin_right = Inches(0.08)
            celda.margin_top = celda.margin_bottom = Inches(0.03)
            celda.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf = celda.text_frame
            tf.word_wrap = True
            tf.paragraphs[0].text = ""
            run = tf.paragraphs[0].add_run()
            run.text = str(valor)
            run.font.size = Pt(tam)
            run.font.name = "Calibri"
            celda.fill.solid()
            if i == 0:
                celda.fill.fore_color.rgb = rgb(NAVY)
                run.font.bold = True
                run.font.color.rgb = rgb(WHITE)
            else:
                celda.fill.fore_color.rgb = rgb(PALE if i % 2 == 0 else WHITE)
                run.font.color.rgb = rgb(INK)
    return t


def nueva_diapositiva(prs, fondo=None):
    diap = prs.slides.add_slide(prs.slide_layouts[6])  # diseño en blanco
    if fondo:
        diap.background.fill.solid()
        diap.background.fill.fore_color.rgb = rgb(fondo)
    return diap


def construir_presentacion(R, carpeta_graficos, ruta_salida):
    """Crea las diapositivas. Cada función 'diapositiva' escribe un slide del análisis."""
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    prs.core_properties.author = "Paul"
    prs.core_properties.last_modified_by = "Paul"
    prs.core_properties.title = "Análisis de ventas y propuestas de mejora en tiendas Retail de Movistar"
    n = [0]

    def siguiente():
        n[0] += 1
        return n[0]

    g = carpeta_graficos
    camp = R["campanas"]
    cat = R["categorias"]
    tel, paq = cat.loc["Teléfonos"], cat.loc["Paquetes Internet"]
    acc = cat.loc["Accesorios"]

    # ---- 1. Portada -------------------------------------------------------
    s = nueva_diapositiva(prs, NAVY)
    siguiente()
    texto(s, 0.6, 0.8, 8.5, 0.4, "Actividad 1 · Estadística Descriptiva e Inferencial para los Negocios",
          size=16, bold=True, color=LIGHT_BLUE)
    texto(s, 0.6, 1.55, 8.4, 2.1, "Análisis de ventas y propuestas de mejora en tiendas Retail de Movistar",
          size=38, bold=True, color=WHITE)
    texto(s, 0.6, 3.75, 8.2, 0.9,
          "Del diagnóstico descriptivo a la evidencia: qué funciona, qué no y cómo medirlo.",
          size=18, color=WHITE)
    texto(s, 0.6, 5.05, 8.4, 1.8, [
        "Equipo: Jorge Andrés García Ríos · Jaime Eduardo Bravo Calderón · Jorge Luis Blanco Lambruschini · "
        "Gerson Herrera Gallo · Paul Andres Melo Ramos",
        "Profesor: Plácido Manuel Arenas Fernández · Diciembre de 2026"], size=14, color=WHITE)
    for i, (num, eti) in enumerate([(es(R["n_compras"]), "compras analizadas"),
                                    (es(R["n_clientes"]), "clientes distintos"),
                                    (f"{es(R['ventas'] / 1e6, 2)} M€", "ventas 2021–2023")]):
        y = 1.55 + i * 1.65
        rectangulo(s, 9.35, y, 3.4, 1.38, "#1D3D6B")
        texto(s, 9.55, y + 0.12, 3.1, 0.6, num, size=30, bold=True, color=WHITE)
        texto(s, 9.55, y + 0.78, 3.1, 0.5, eti, size=13, color=LIGHT_BLUE)

    # ---- 2. Resumen ejecutivo ---------------------------------------------
    s = nueva_diapositiva(prs)
    cabecera(s, "Resumen ejecutivo",
             "Las tiendas atraen tráfico; el valor crece con la frecuencia y el canal")
    filas_resumen = [
        ("Clientes y ventas",
         f"Base de {es(R['n_clientes'])} clientes ({es(R['edad_media'])} años de media). Teléfonos aporta el "
         f"{pct(tel['pct_ventas'])} de las ventas; Accesorios, el {pct(acc['pct_compras'])} de las compras pero "
         f"solo el {pct(acc['pct_ventas'])} del importe."),
        ("Campañas",
         f"Los meses con campaña suman un {pct(R['incr_compras'])} más de compras (p < 0,001); el ticket no cambia "
         f"(p = {es(R['p_ticket_campana'], 2)}). Efecto de tráfico, no de importe; sin grupo de control no es prueba causal."),
        ("Factores de gasto",
         f"Cita online: ticket {pct((R['ticket_cita']['Sí'] / R['ticket_cita']['No'] - 1) * 100, 0)} superior. Nivel alto: "
         f"+{pct((R['ticket_nse']['Alto'] / R['ticket_nse']['Bajo'] - 1) * 100, 0)} frente al bajo. Fidelizado: compra "
         f"{es(R['cliente_fid'].loc['Sí', 'compras'], 1)} veces frente a {es(R['cliente_fid'].loc['No', 'compras'], 1)}, pero no paga más por compra."),
        ("Calendario",
         f"Mayo y noviembre son picos; enero, el valle. En teléfonos el pico de noviembre llega a "
         f"+{es(R['indice_cat_mes'].loc['Teléfonos', 11] - 100, 0)} %. Sin tendencia en tres años."),
        ("Propuestas",
         "Cinco acciones medibles: campañas en enero con tiendas de control, cita online, fidelización orientada "
         "a la recompra, refuerzo en mayo y noviembre y oferta por nivel."),
    ]
    for i, (t, c) in enumerate(filas_resumen):
        fila_numerada(s, 1.62 + i * 1.0, i + 1, t, c)
    pie(s, "histórico de ventas Retail, 01/01/2021–28/12/2023 (55.793 compras). Cálculos en analisis_retail.py.", siguiente())

    # ---- 4. Punto de partida ----------------------------------------------
    s = nueva_diapositiva(prs)
    cabecera(s, "Punto de partida",
             "Tres años de compras en diez tiendas, sin valores nulos ni duplicados")
    kpis = [(es(R["n_compras"]), "compras (1 fila = 1 compra)"), (es(R["n_clientes"]), "clientes distintos"),
            (str(R["n_tiendas"]), "tiendas"), (str(R["n_productos"]), "productos"), ("36", "meses (2021–2023)")]
    for i, (num, eti) in enumerate(kpis):
        tarjeta_kpi(s, 0.6 + i * 2.45, 1.6, 2.25, 1.35, num, eti)
    tarjeta(s, 0.6, 3.2, 5.9, 3.5, "Variables por tipo", [
        "Identificadores: tienda, cliente y producto.",
        "Numéricas continuas: edad y precio (€).",
        "Categóricas nominales: género, categoría y método de pago.",
        "Ordinal: nivel socioeconómico (bajo < medio < alto).",
        "Binarias: fidelización, tipo de pago y cita online.",
        "Temporal: fecha de compra, convertida a fecha para analizar meses y años."], c_size=13)
    tarjeta(s, 6.83, 3.2, 5.9, 3.5, "Calidad del dato y enfoque", [
        f"Sin valores nulos ni filas duplicadas. Cada cliente mantiene su perfil en todas sus compras.",
        f"{pct(R['pct_clientes_sin_genero'])} de los clientes no tiene género registrado: limita cualquier lectura por sexo.",
        "Dos unidades de análisis: la compra (qué se vende) y el cliente (quién compra y cuánto gasta).",
        "Herramientas: Python (pandas, SciPy, statsmodels) para calcular y graficar."], c_size=13)
    pie(s, "histórico de ventas Retail (13 variables).", siguiente())

    # ---- 5. Ej.1 Perfil del cliente ---------------------------------------
    s = nueva_diapositiva(prs)
    cabecera(s, "Ejercicio 1 · Perfil del cliente",
             "Cliente adulto, de nivel medio y con un tercio sin género registrado")
    tarjeta_kpi(s, 0.6, 1.45, 3.9, 1.35, f"{es(R['edad_media'])} años",
                f"edad media (mitad central entre {es(R['edad_cliente_q'][0])} y {es(R['edad_cliente_q'][1])})")
    tarjeta_kpi(s, 4.72, 1.45, 3.9, 1.35, f"{es(R['compras_cliente_media'], 1)}",
                "compras por cliente en tres años (de 1 a 6)")
    tarjeta_kpi(s, 8.84, 1.45, 3.9, 1.35, f"{pct(R['pct_clientes_fid'])} → {pct(R['pct_compras_fid'])}",
                "fidelizados: % de clientes frente a % de compras", n_size=24)
    s.shapes.add_picture(str(g / "perfil_clientes.png"), Inches(0.6), Inches(2.95), width=Inches(12.13))
    tarjeta(s, 0.6, 5.8, 12.13, 1.1, "Lectura de negocio", [
        "Lo que distingue a los clientes es cómo compran (frecuencia y canal), no quiénes son. "
        f"Los fidelizados generan el {pct(R['pct_ingresos_fid'])} de los ingresos."], c_size=13)
    pie(s, "histórico de ventas Retail. Perfil por cliente (n = 20.000); compras e ingresos por compra (n = 55.793).", siguiente())

    # ---- 6. Ej.1 Importe por compra ---------------------------------------
    s = nueva_diapositiva(prs)
    cabecera(s, "Ejercicio 1 · Importe por compra",
             "Importe asimétrico: la mediana describe mejor que la media")
    s.shapes.add_picture(str(g / "histograma.png"), Inches(0.6), Inches(1.6), width=Inches(7.6))
    tarjeta_kpi(s, 8.55, 1.6, 4.18, 1.3, f"{eur(R['ticket_mediana'], 2)} vs {eur(R['ticket_media'], 2)}",
                "mediana frente a media: los teléfonos caros alargan la cola", n_size=22)
    tarjeta_kpi(s, 8.55, 3.05, 4.18, 1.3, f"{eur(R['ticket_q1'])} – {eur(R['ticket_q3'])}",
                f"rango intercuartílico (Q1–Q3); desviación típica {eur(R['ticket_sd'], 2)}", n_size=22)
    tarjeta_kpi(s, 8.55, 4.5, 4.18, 1.3, f"CV {pct(R['ticket_cv'])}",
                f"coeficiente de variación; asimetría +{es(R['ticket_asimetria'], 2)}", n_size=22)
    texto(s, 8.55, 5.95, 4.2, 0.9,
          "Los picos en 100, 250, 400, 600 y 1.000 € son tarifas cerradas de internet y contenidos.",
          size=12, color=GRAY)
    pie(s, f"histórico de ventas Retail (n = {es(R['n_compras'])} compras). Histograma con tramos de 50 €.", siguiente())

    # ---- 7. Ej.1 Qué se vende ---------------------------------------------
    s = nueva_diapositiva(prs)
    cabecera(s, "Ejercicio 1 · Qué se vende",
             f"Teléfonos e internet generan el {pct(tel['pct_ventas'] + paq['pct_ventas'], 0)} de las ventas")
    s.shapes.add_picture(str(g / "categorias.png"), Inches(0.6), Inches(1.6), width=Inches(7.6))
    tarjeta_kpi(s, 8.55, 1.6, 4.18, 1.5, f"{eur(tel['ticket'], 2)}",
                "ticket medio de Teléfonos (150–1.500 €): motor de ingresos", n_size=24)
    tarjeta_kpi(s, 8.55, 3.25, 4.18, 1.5, f"{eur(acc['ticket'], 2)}",
                "ticket medio de Accesorios: mucho volumen, poco valor; puerta de la venta cruzada", n_size=24)
    tarjeta_kpi(s, 8.55, 4.9, 4.18, 1.8, pct(R["pct_pago_domiciliacion"]),
                "de las compras se pagan por domiciliación (cuotas anuales). El resto: tarjeta "
                f"{pct(R['pct_pago_tarjeta'])}, efectivo {pct(R['pct_pago_efectivo'])} y financiación "
                f"{pct(R['pct_pago_financiacion'])}.", n_size=24)
    pie(s, f"histórico de ventas Retail (n = {es(R['n_compras'])} compras; ventas totales {es(R['ventas'], 2)} €).", siguiente())

    # ---- 8. Ej.1 Por compra frente a por cliente ---------------------------
    s = nueva_diapositiva(prs)
    cabecera(s, "Ejercicio 1 · Por compra frente a por cliente",
             f"Un cliente gasta casi tres veces el ticket medio")
    cl = R["clientes"]
    gasto_medio_cliente = cl["gasto"].mean()
    filas = [
        ["Indicador", "Por compra", "Por cliente"],
        ["Unidades", es(R["n_compras"]), es(R["n_clientes"])],
        ["Importe medio", eur(R["ticket_media"], 2), eur(gasto_medio_cliente, 2)],
        ["Mediana", eur(R["ticket_mediana"], 2), eur(cl["gasto"].median(), 2)],
        ["Desviación típica", eur(R["ticket_sd"], 2), eur(cl["gasto"].std(), 2)],
        ["Coeficiente de variación", pct(R["ticket_cv"]), pct(cl["gasto"].std() / gasto_medio_cliente * 100)],
        ["Rango", f"{es(R['ticket_min'])} – {eur(R['ticket_max'])}",
         f"{es(cl['gasto'].min())} – {eur(cl['gasto'].max(), 2)}"],
        ["Compras medias", "1", es(R["compras_cliente_media"], 2)],
        ["Clientes con una sola compra", "—", pct(R["pct_cliente_1_compra"])],
    ]
    tabla(s, 0.6, 1.5, 6.0, filas, [2.6, 1.6, 1.8], tam=12, alto_fila=0.35)
    s.shapes.add_picture(str(g / "frecuencia_clientes.png"), Inches(7.0), Inches(1.6), width=Inches(5.7))
    seg = R["valor_por_frecuencia"]
    cli = R["clientes_por_frecuencia"]
    tarjeta(s, 0.6, 4.9, 12.13, 1.8, "Valor añadido: la frecuencia concentra el ingreso", [
        f"Clientes de 1 compra: {pct(cli.iloc[0])} de los clientes, {pct(seg.iloc[0])} de los ingresos. "
        f"Clientes de 4-6 compras: {pct(cli.iloc[2])} de los clientes, {pct(seg.iloc[2])} de los ingresos.",
        "Margen claro para la recompra: pasar a un cliente de una compra a dos es la palanca más directa."], c_size=13)
    pie(s, "histórico de ventas Retail. Gasto por cliente = suma de sus compras 2021–2023.", siguiente())

    # ---- 9. Ej.2 Campañas: meses ------------------------------------------
    s = nueva_diapositiva(prs)
    cabecera(s, "Ejercicio 2 · Campañas de marketing",
             "Tres campañas, tres de los cuatro meses con más compras")
    s.shapes.add_picture(str(g / "campanas.png"), Inches(0.6), Inches(1.5), width=Inches(12.13))
    top = R["top4_meses"]
    cajas = []
    for (a, m), fila in zip(top.set_index(["Año", "Mes"]).index, top.itertuples()):
        es_camp = (a, m) in CAMPANAS
        etiqueta = f"{MESES_CORTOS[m - 1]} {a}"
        cajas.append((etiqueta, f"{es(fila.compras)} compras · {'con campaña' if es_camp else 'sin campaña'}", es_camp))
    for i, (titulo, cuerpo, es_camp) in enumerate(cajas):
        rectangulo(s, 0.6 + i * 3.05, 5.75, 2.9, 1.0, BLUE if es_camp else LIGHT_BLUE)
        texto(s, 0.75 + i * 3.05, 5.8, 2.7, 0.9, [titulo, cuerpo], size=13, bold=False,
              color=WHITE if es_camp else NAVY)
    pie(s, f"histórico de ventas Retail, compras por mes (36 meses). Media de los 33 meses sin campaña: "
           f"{es(R['sc_compras_media'], 1)} ± {es(R['sc_compras_sd'], 1)} compras.", siguiente())

    # ---- 10. Ej.2 Contraste -----------------------------------------------
    s = nueva_diapositiva(prs)
    cabecera(s, "Ejercicio 2 · ¿Han funcionado las campañas?",
             "Las campañas suben las compras un 12 %, no el ticket")
    filas = [["Campaña", "Compras", "Frente a media sin campaña", "Frente al mismo mes otros años", "Ingresos", "Ticket"]]
    for c in camp:
        filas.append([c["nombre"], es(c["compras"]), f"+{pct(c['vs_media'])} (z = {es(c['z'], 1)})",
                      f"+{pct(c['vs_mismo_mes'])}",
                      eur(c["ingresos"]), eur(c["ticket"], 2)])
    filas.append(["Media de 33 meses sin campaña", es(R["sc_compras_media"], 1), "—", "—",
                  eur(R["sc_ingresos_media"]), eur(R["ticket_no_campana"], 2)])
    tabla(s, 0.6, 1.6, 12.13, filas, [3.1, 1.4, 2.3, 2.5, 1.8, 1.03], tam=13, alto_fila=0.46)
    extra_dia = R["reg_por_dia"].params["camp"]
    tarjeta(s, 0.6, 4.1, 5.9, 2.75, "Evidencia a favor", [
        f"Compras +{pct(R['incr_compras'])} (t = {es(R['t_compras'], 2)}, p < 0,001); ingresos "
        f"+{pct(R['incr_ingresos'])} (p = {es(R['p_ingresos'], 3)}).",
        f"Compras por día, descontando mes y año: +{es(extra_dia, 2)} "
        f"(≈ {pct(extra_dia / R['compras_dia_media'] * 100, 0)}), p < 0,001; R² = {es(R['reg_por_dia'].rsquared, 2)}.",
        f"Suben las cuatro categorías (+{es(R['subida_cat_min'])} % a +{pct(R['subida_cat_max'], 0)} según campaña) "
        "y el número de clientes distintos.",
        f"Ticket: {eur(R['ticket_campana'], 2)} con campaña frente a {eur(R['ticket_no_campana'], 2)} sin ella (p = {es(R['p_ticket_campana'], 2)}): no cambia."],
        c_size=12)
    tarjeta(s, 6.83, 4.1, 5.9, 2.75, "Cautelas", [
        "Solo 3 meses de campaña y sin tiendas de control: es asociación, no prueba causal.",
        "Noviembre alcanza volúmenes parecidos sin campaña: el calendario también explica parte del pico.",
        "No se conoce el coste de las campañas: no se puede calcular el retorno real."],
        color=RED, c_size=13)
    pie(s, f"histórico de ventas Retail. z = desviaciones típicas sobre la media sin campaña "
           f"({es(R['sc_compras_sd'], 1)} compras). Compras por día = compras del mes / días del calendario.", siguiente())

    # ---- 11. Ej.2 Valor añadido: efecto por tienda ------------------------
    s = nueva_diapositiva(prs)
    cabecera(s, "Ejercicio 2 · Valor añadido: efecto por tienda",
             f"La respuesta a la campaña varía por tienda: de +{pct(R['efecto_tienda_compras'].min())} a "
             f"+{pct(R['efecto_tienda_compras'].max())}")
    s.shapes.add_picture(str(g / "efecto_tienda.png"), Inches(0.6), Inches(1.6), width=Inches(7.6))
    tot = R["efecto_tienda_compras"]
    tarjeta(s, 8.55, 1.6, 4.18, 2.3, "Qué significa", [
        f"Las tiendas con mayor respuesta ({tot.index[-1]}, {tot.index[-2]} y {tot.index[-3]}) "
        f"superan el +{pct(tot.iloc[-3])}.",
        f"{tot.index[0]} apenas responde (+{pct(tot.iloc[0])}).",
        f"Campaña por campaña, el rango va de {es(R['tienda_campana_min'], 1).replace('-', '−')} % "
        f"a +{pct(R['tienda_campana_max'])}."], c_size=12)
    tarjeta(s, 8.55, 4.1, 4.18, 2.6, "Cómo usarlo", [
        "Elegir tiendas piloto y de control con perfiles parecidos, en lugar de tomarlas al azar sin criterio.",
        "Estudiar qué hace distinta a Tienda_10 (surtido, tráfico o personal)."], c_size=13)
    pie(s, "histórico de ventas Retail. Cambio en compras medias mensuales de cada tienda, con campaña frente a sin campaña.", siguiente())

    # ---- 12. Ej.2 Retorno: punto de equilibrio y diseño -------------------
    s = nueva_diapositiva(prs)
    cabecera(s, "Ejercicio 2 · ¿Repetirlas? Punto de equilibrio",
             "Una campaña compensa si cuesta menos que el margen que genera")
    filas = [["Campaña", "Ingreso extra"] + [f"Coste máximo con margen {int(m * 100)} %" for m in R["margenes"]]]
    for c in camp:
        filas.append([c["nombre"], eur(c["ingreso_extra"])] +
                     [eur(c["ingreso_extra"] * m) for m in R["margenes"]])
    tabla(s, 0.6, 1.65, 12.13, filas, [2.9, 2.2, 2.34, 2.34, 2.35], tam=13, alto_fila=0.46)
    texto(s, 0.6, 3.5, 12.13, 0.5,
          "Los márgenes son supuestos (el histórico no incluye costes). Sustituye el margen real del negocio para obtener el dato exacto.",
          size=12, color=GRAY)
    tarjeta(s, 0.6, 4.15, 5.9, 2.6, "Decisión", [
        "Repetir sí, pero como experimento y en meses valle (enero), no en picos que ya venden solos.",
        "Registrar el coste de cada campaña desde el primer día."], c_size=13)
    tarjeta(s, 6.83, 4.15, 5.9, 2.6, "Diseño propuesto", [
        "Próxima campaña en 5 tiendas al azar; las otras 5 como control.",
        "Medir compras y clientes por día y tienda: antes, durante y después.",
        "Analizar con diferencias en diferencias y t de Welch.",
        "Repetir solo si el efecto es significativo y el retorno es positivo."], c_size=13)
    pie(s, "histórico de ventas Retail. Ingreso extra de la tabla de contraste; margen supuesto.", siguiente())

    # ---- Ej.3 Diagramas de caja por perfil --------------------------------
    s = nueva_diapositiva(prs)
    cabecera(s, "Ejercicio 3 · Diagramas de caja por perfil",
             "La cita online y el nivel alto suben el gasto; género y edad, no")
    s.shapes.add_picture(str(g / "cajas_perfiles.png"), Inches(0.6), Inches(1.5), width=Inches(12.13))
    texto(s, 0.6, 6.1, 12.13, 0.6,
          "Cada caja contiene el 50 % central de las compras; la línea es la mediana y el rombo, la media. "
          "Los puntos son importes atípicos.", size=12, color=NAVY, bold=True)
    pie(s, f"histórico de ventas Retail (n = {es(R['n_compras'])} compras). Importe por compra.", siguiente())

    # ---- Ej.3 Medidas descriptivas y probabilidad condicionada ------------
    s = nueva_diapositiva(prs)
    cabecera(s, "Ejercicio 3 · Medidas y probabilidades por perfil",
             "Con cita online, superar los 600 € es casi tres veces más probable")
    filas = [["Perfil", "Grupo", "Compras", "Media", "Mediana", "Mitad central (Q1–Q3)", "P(compra > 600 €)"]]
    for f in R["perfiles"]:
        filas.append([f["variable"], f["grupo"], es(f["n"]), eur(f["media"], 2), eur(f["mediana"], 2),
                      f"{es(f['q1'])} – {eur(f['q3'])}", pct(f["p600"])])
    tabla(s, 0.6, 1.45, 12.13, filas, [2.3, 1.9, 1.2, 1.4, 1.4, 2.13, 1.8], tam=11, alto_fila=0.37)
    texto(s, 0.6, 6.45, 12.13, 0.4,
          "P(compra > 600 € | grupo) = compras de más de 600 € del grupo / total de compras del grupo.",
          size=12, color=GRAY)
    pie(s, "histórico de ventas Retail. Edad según la registrada en cada compra.", siguiente())

    # ---- Ej.3 Factores: pruebas -------------------------------------------
    s = nueva_diapositiva(prs)
    cabecera(s, "Ejercicio 3 · Factores asociados al gasto",
             "Cita online, nivel socioeconómico y fidelización separan el gasto; el resto, no")
    an = R["anova_nse"]
    ag = R["anova_genero"]
    at = R["anova_tienda"]
    pe = R["pearson_edad"]
    filas = [
        ["Factor", "Prueba", "Resultado", "¿Diferencia?", "Lectura"],
        ["Cita online (ticket)", "t de Welch", f"t = {es(R['t_cita'], 2)} · p < 0,001 · d = {es(R['d_cita'], 2)}", "Sí, media",
         f"{eur(R['ticket_cita']['Sí'], 2)} con cita frente a {eur(R['ticket_cita']['No'], 2)} sin cita (+{pct((R['ticket_cita']['Sí'] / R['ticket_cita']['No'] - 1) * 100, 0)})"],
        ["Nivel socioeconómico (ticket)", "ANOVA", f"F = {es(an.statistic, 1)} · p < 0,001 · η² = {pct(R['eta2_nse'])}", "Sí, pequeña",
         f"Alto {eur(R['ticket_nse']['Alto'], 2)} · Medio {eur(R['ticket_nse']['Medio'], 2)} · Bajo {eur(R['ticket_nse']['Bajo'], 2)}"],
        ["Fidelización (gasto por cliente)", "t de Welch", f"t = {es(R['t_gasto_fid'].statistic, 2)} · p < 0,001 · d = {es(R['d_gasto_fid'], 2)}", "Sí, grande",
         f"{eur(R['cliente_fid'].loc['Sí', 'gasto'], 2)} frente a {eur(R['cliente_fid'].loc['No', 'gasto'], 2)} en tres años"],
        ["Fidelización (ticket por compra)", "t de Welch", f"t = {es(R['t_ticket_fid'].statistic, 2)} · p = {es(R['t_ticket_fid'].pvalue, 3)}", "No",
         f"{eur(R['ticket_fid']['Sí'], 2)} frente a {eur(R['ticket_fid']['No'], 2)}"],
        ["Género (ticket)", "ANOVA", f"F = {es(ag.statistic, 2)} · p = {es(ag.pvalue, 3)}", "No",
         "Medias prácticamente iguales entre géneros"],
        ["Edad (ticket)", "Correlación de Pearson", f"r = {es(pe.statistic, 3)} · p = {es(pe.pvalue, 3)}", "No", "Sin relación lineal con el importe"],
        ["Tienda (ticket)", "ANOVA (10 tiendas)", f"F = {es(at.statistic, 2)} · p = {es(at.pvalue, 3)}", "No",
         f"Tickets medios entre {eur(R['ticket_tienda'].min(), 1)} y {eur(R['ticket_tienda'].max(), 1)}"],
    ]
    tabla(s, 0.6, 1.6, 12.13, filas, [2.6, 2.1, 3.3, 1.5, 2.63], tam=11, alto_fila=0.54)
    texto(s, 0.6, 6.2, 12.13, 0.7,
          "Con muestras tan grandes casi todo sale significativo: por eso se reporta también el tamaño del efecto (d de Cohen: 0,2 pequeño, 0,5 medio, 0,8 grande; η²).",
          size=12, color=NAVY, bold=True)
    pie(s, "histórico de ventas Retail. α = 0,05.", siguiente())

    # ---- 14. Ej.3 Cita online y categoría ---------------------------------
    s = nueva_diapositiva(prs)
    cabecera(s, "Ejercicio 3 · Cita online y nivel socioeconómico",
             "La cita online eleva el ticket donde hay asesoría: teléfonos e internet")
    s.shapes.add_picture(str(g / "cita_categoria.png"), Inches(0.6), Inches(1.45), width=Inches(5.95))
    s.shapes.add_picture(str(g / "telefonos_nivel.png"), Inches(6.78), Inches(1.45), width=Inches(5.95))
    tarjeta(s, 0.6, 5.1, 5.95, 1.75, "Probabilidad condicionada", [
        f"Con cita, P(compra > 600 €) pasa de {pct(R['p600_cita']['No'])} a {pct(R['p600_cita']['Sí'])} (×{es(R['p600_cita']['Sí'] / R['p600_cita']['No'], 1)}).",
        f"Tipos de cliente: P(> 600 € | nivel alto) = {pct(R['p600_nse']['Alto'])}; bajo = {pct(R['p600_nse']['Bajo'])}."],
        c_size=12)
    tarjeta(s, 6.78, 5.1, 5.95, 1.75, "Lectura de negocio", [
        "Todos los niveles compran el mismo mix de categorías.",
        "El nivel alto elige modelos más caros dentro de cada una.",
        "En accesorios y contenidos la cita no cambia el importe."], c_size=12)
    pie(s, "histórico de ventas Retail (n = 55.793 compras). Ticket medio por compra.", siguiente())

    # ---- 15. Ej.3 Fidelización --------------------------------------------
    s = nueva_diapositiva(prs)
    cabecera(s, "Ejercicio 3 · Plan de fidelización",
             "La fidelización mueve la frecuencia, no el ticket")
    s.shapes.add_picture(str(g / "fidelizacion.png"), Inches(0.6), Inches(1.6), width=Inches(7.2))
    pg = R["pct_gasto_1500"]
    tarjeta_kpi(s, 8.1, 1.6, 4.63, 1.35, f"{pct(pg['Sí'])} vs {pct(pg['No'])}",
                "clientes con gasto acumulado > 1.500 € (fidelizados frente a no fidelizados)", n_size=22)
    tarjeta_kpi(s, 8.1, 3.1, 4.63, 1.35, f"{eur(R['ticket_fid']['Sí'], 2)} vs {eur(R['ticket_fid']['No'], 2)}",
                "ticket por compra: no hay diferencia (p = " + es(R['t_ticket_fid'].pvalue, 2) + ")", n_size=22)
    tarjeta(s, 8.1, 4.6, 4.63, 2.1, "Cuidado con la causalidad", [
        "Puede haber sesgo de selección: se inscribe quien ya compraba más.",
        "El efecto causal del programa debe medirse con un grupo de control."], color=RED, c_size=12)
    pie(s, f"histórico de ventas Retail. Fidelizados: {es(int((R['clientes']['fid'] == 'Sí').sum()))} clientes; "
           f"no fidelizados: {es(int((R['clientes']['fid'] == 'No').sum()))}. En las cajas, línea = mediana y rombo = media.", siguiente())

    # ---- 16. Ej.3 Regresión -----------------------------------------------
    s = nueva_diapositiva(prs)
    cabecera(s, "Ejercicio 3 · Modelo de regresión lineal (apoyo)",
             "Al controlar todo a la vez, se mantienen los mismos factores")
    mt = R["reg_ticket"]
    mc = R["reg_gasto_cliente"]

    def coef(mod, clave):
        return mod.params[clave], mod.pvalues[clave]

    def fmt_coef(mod, clave):
        b, p = coef(mod, clave)
        marca = " *" if p < 0.001 else (f" (p = {es(p, 3)})" if p >= 0.001 else "")
        signo = "+" if b >= 0 else "−"
        return f"{signo}{es(abs(b), 2)} €{marca}"

    filas = [
        ["Variable", "Ticket por compra", "Gasto por cliente"],
        ["Cita online", fmt_coef(mt, "C(Cita_Online, Treatment(\"No\"))[T.Sí]"), fmt_coef(mc, "cita")],
        ["Nivel alto (vs bajo)", fmt_coef(mt, 'C(Nivel_Socioeconomico, Treatment("Bajo"))[T.Alto]'),
         fmt_coef(mc, 'C(nse, Treatment("Bajo"))[T.Alto]')],
        ["Nivel medio (vs bajo)", fmt_coef(mt, 'C(Nivel_Socioeconomico, Treatment("Bajo"))[T.Medio]'),
         fmt_coef(mc, 'C(nse, Treatment("Bajo"))[T.Medio]')],
        ["Fidelizado", fmt_coef(mt, 'C(Fidelizacion, Treatment("No"))[T.Sí]'), fmt_coef(mc, "fid_bin")],
        ["Edad y género", "no significativos", "no significativos"],
        ["R²", es(mt.rsquared, 3), es(mc.rsquared, 3)],
    ]
    tabla(s, 0.6, 1.6, 7.4, filas, [2.8, 2.3, 2.3], tam=13, alto_fila=0.5)
    texto(s, 0.6, 5.3, 7.4, 0.6, "* p < 0,001. Referencias: nivel bajo, género femenino, cliente no fidelizado, sin cita.",
          size=11, color=GRAY)
    tarjeta(s, 8.3, 1.6, 4.43, 4.9, "Lectura de negocio", [
        f"El R² es bajo ({es(mt.rsquared, 2)} por compra): el importe depende sobre todo del producto elegido.",
        "El perfil y el canal desplazan el gasto, pero no lo determinan.",
        "Son palancas para orientar la oferta, no para predecir cada compra.",
        "Tanto el ticket como el gasto por cliente confirman: cita online y nivel socioeconómico sí, fidelización solo en gasto total."],
        c_size=13)
    pie(s, "histórico de ventas Retail. Regresión por mínimos cuadrados (OLS). Apoyo, no requerido por el enunciado.", siguiente())

    # ---- 17. Ej.4 Patrón temporal -----------------------------------------
    s = nueva_diapositiva(prs)
    cabecera(s, "Ejercicio 4 · Patrones temporales",
             "Mayo y noviembre, picos; enero, el valle; sin tendencia de crecimiento")
    s.shapes.add_picture(str(g / "indice_mes.png"), Inches(0.6), Inches(1.6), width=Inches(7.6))
    an_d = R["anova_dia_sin_campana"]
    tarjeta_kpi(s, 8.55, 1.6, 4.18, 1.4, f"F = {es(an_d.statistic, 2)}",
                f"el mes del año sí cambia las ventas (ANOVA sobre compras por día, p < 0,001)", n_size=24)
    cpa = R["compras_por_anio"]
    tarjeta_kpi(s, 8.55, 3.15, 4.18, 1.4, f"{es(cpa.iloc[0])} · {es(cpa.iloc[1])} · {es(cpa.iloc[2])}",
                f"compras en 2021, 2022 y 2023: variación de ±1 %, sin tendencia (p = {es(R['p_tendencia'], 3)})",
                n_size=20)
    tarjeta_kpi(s, 8.55, 4.7, 4.18, 1.4, pct(R["pct_ingresos_q4"]),
                "de los ingresos cae en el cuarto trimestre", n_size=24)
    texto(s, 0.6, 6.25, 7.6, 0.6, "Índice = compras medias del mes / media mensual × 100, sin los 3 meses de campaña.",
          size=11, color=GRAY)
    pie(s, "histórico de ventas Retail (36 meses; ANOVA sobre compras por día sin campañas y con compras > 0).", siguiente())

    # ---- 18. Ej.4 Por categoría (valor añadido) ---------------------------
    s = nueva_diapositiva(prs)
    cabecera(s, "Ejercicio 4 · Patrones por categoría",
             "No todas las categorías siguen el mismo patrón: teléfonos concentra el pico")
    s.shapes.add_picture(str(g / "mapa_calor.png"), Inches(0.6), Inches(1.6), width=Inches(12.13))
    idx = R["indice_cat_mes"]
    tel_idx = idx.loc["Teléfonos"]
    paq_idx = idx.loc["Paquetes Internet"]
    tarjeta(s, 0.6, 5.5, 5.9, 1.35, "Teléfonos", [
        f"Pico en noviembre ({es(tel_idx[11], 0)}) y mayo ({es(tel_idx[5], 0)}); valle en enero ({es(tel_idx[1], 0)})."],
        c_size=13)
    tarjeta(s, 6.83, 5.5, 5.9, 1.35, "Paquetes internet", [
        f"Patrón más plano: el mejor mes llega a {es(paq_idx.max(), 0)} y el peor baja a {es(paq_idx.min(), 0)}. "
        "Las cuotas anuales no siguen el calendario."], c_size=13)
    pie(s, "histórico de ventas Retail. Índice por categoría sin campañas (100 = media mensual de esa categoría).", siguiente())

    # ---- 19. Ej.5 Propuestas ----------------------------------------------
    s = nueva_diapositiva(prs)
    cabecera(s, "Ejercicio 5 · Propuestas de mejora",
             "Cinco acciones que se apoyan en la evidencia y se pueden medir")
    filas = [
        ["Propuesta", "Se apoya en", "Indicador clave", "Cómo se evalúa"],
        ["1. Campañas locales en meses valle (enero), con 5 tiendas de control",
         f"Ej. 2: +{pct(R['incr_compras'], 0)} de compras; Ej. 4: enero {es(R['indice_mes'][1], 0)}",
         "Compras y clientes por día y tienda; coste de campaña", "Diferencias en diferencias; retorno"],
        ["2. Cita online con asesor para teléfonos e internet",
         f"Ej. 3: +{eur(R['reg_ticket'].params[CLAVE_CITA])} por compra; "
         f"P(> 600 €) ×{es(R['p600_cita']['Sí'] / R['p600_cita']['No'], 1)}",
         f"% de compras con cita (hoy {pct(R['cita_actual_plan'], 0)} en estas categorías); ticket",
         "Tiendas piloto frente a control; t de Welch"],
        ["3. Fidelización orientada a la recompra",
         f"Ej. 1: {pct(R['pct_cliente_1_compra'], 0)} compra una vez; Ej. 3: {es(R['cliente_fid'].loc['Sí', 'compras'], 2)} frente a {es(R['cliente_fid'].loc['No', 'compras'], 2)} compras",
         "Compras por cliente; tasa de recompra a 12 meses", "Grupo de control al azar entre elegibles"],
        ["4. Calendario: stock y personal en mayo y noviembre; pack teléfono + accesorio",
         f"Ej. 4: teléfonos {es(tel_idx[5], 1)} (mayo) y {es(tel_idx[11], 1)} (nov.); Ej. 1: accesorio {eur(acc['ticket'], 2)}",
         "Accesorios por teléfono vendido; roturas de stock", "Mismo mes del año anterior"],
        ["5. Oferta por nivel: gama premium en alto, financiación en medio y bajo",
         f"Ej. 3: teléfono {eur(R['ticket_cat_nse'].loc['Teléfonos', 'Alto'], 2)} (alto) frente a "
         f"{eur(R['ticket_cat_nse'].loc['Teléfonos', 'Bajo'], 2)} (bajo)",
         "Ticket y mix por nivel; uso de financiación", "Antes y después, por nivel"],
    ]
    tabla(s, 0.6, 1.5, 12.13, filas, [3.6, 3.4, 2.9, 2.23], tam=11, alto_fila=0.62)
    texto(s, 0.6, 5.35, 12.13, 0.4,
          "Prioridad: las propuestas 1 a 3 actúan sobre tráfico, canal y frecuencia, las palancas con mayor efecto en los datos.",
          size=13, bold=True, color=NAVY)
    tarjeta(s, 0.6, 5.8, 12.13, 1.05, "Valor añadido: escenario de cita online (ilustrativo, no causal)", [
        f"Si sube 10 puntos la proporción de compras con cita en teléfonos e internet, el ingreso adicional sería de "
        f"≈ {es(R['escenario_cita_anual'] / 1000, 0)} mil € al año. Medirlo con tiendas piloto antes de escalar."],
        c_size=13)
    pie(s, "conclusiones de los ejercicios 1 a 4. Cada indicador se mide antes y después, con grupo de comparación cuando es posible.", siguiente())

    # ---- 20. Ej.5 Plan de evaluación --------------------------------------
    s = nueva_diapositiva(prs)
    cabecera(s, "Ejercicio 5 · Plan de evaluación",
             "Pre y posanálisis: medir antes de escalar")
    pasos = [
        ("1", "Preanálisis", ["Línea base de 12 meses por tienda y cliente", "Hipótesis y efecto mínimo esperado",
                              "Tamaño de muestra necesario"]),
        ("2", "Diseño", ["Tiendas o clientes asignados al azar", "Grupo de acción y grupo de control",
                         "Misma ventana de tiempo"]),
        ("3", "Ejecución", ["Piloto de 3 meses", "Registro diario de compras", "Registro del coste de cada acción"]),
        ("4", "Posanálisis", ["Diferencias en diferencias; t de Welch", "ANOVA por segmento",
                              "Escalar solo si p < 0,05 y el retorno es positivo"]),
    ]
    for i, (num, titulo, items) in enumerate(pasos):
        x = 0.6 + i * 3.05
        rectangulo(s, x, 1.7, 2.9, 3.0, PALE)
        c = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x + 0.2), Inches(1.9), Inches(0.5), Inches(0.5))
        c.fill.solid(); c.fill.fore_color.rgb = rgb(BLUE); c.line.fill.background()
        c.text_frame.text = num
        c.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        c.text_frame.paragraphs[0].runs[0].font.size = Pt(16)
        c.text_frame.paragraphs[0].runs[0].font.bold = True
        c.text_frame.paragraphs[0].runs[0].font.color.rgb = rgb(WHITE)
        texto(s, x + 0.85, 1.9, 2.0, 0.5, titulo, size=15, bold=True, color=NAVY, anchor=MSO_ANCHOR.MIDDLE)
        texto(s, x + 0.2, 2.6, 2.6, 2.0, ["• " + it for it in items], size=12, color=INK)
    rectangulo(s, 0.6, 4.95, 12.13, 1.7, WHITE)
    texto(s, 0.8, 5.0, 11.7, 0.4, "Tablero de seguimiento mensual", size=15, bold=True, color=NAVY)
    indicadores = [("Compras por día y tienda", "campañas"), ("Ticket medio", "cita online y oferta"),
                   ("Compras por cliente", "fidelización"), ("Tasa de recompra", "fidelización"),
                   ("% de compras con cita", "canal"), ("Retorno de la acción", "todas")]
    for i, (a, b) in enumerate(indicadores):
        col, fila = i % 3, i // 3
        texto(s, 0.8 + col * 3.95, 5.45 + fila * 0.6, 3.8, 0.55, [f"{a}", f"  {b}"], size=12, color=INK)
    pie(s, "diseño propuesto a partir de grupos de acción y control. α = 0,05.", siguiente())

    # ---- 21. Conclusiones (cierre) ----------------------------------------
    s = nueva_diapositiva(prs, NAVY)
    siguiente()
    texto(s, 0.6, 0.45, 10.0, 0.4, "Conclusiones", size=13, bold=True, color=LIGHT_BLUE)
    # (la portada y el cierre usan fondo navy; el resto usa el fondo blanco del diseño)
    texto(s, 0.6, 0.82, 12.13, 0.8, "De más visitas a más valor por cliente", size=28, bold=True, color=WHITE)
    conclusiones = [
        ("Tráfico", f"Las campañas suben un {pct(R['incr_compras'], 0)} las compras (p < 0,001) sin mover el ticket. "
                    "Merece la pena repetirlas como experimento medido."),
        ("Canal", f"La cita online es el factor que más separa el ticket: +{pct((R['ticket_cita']['Sí'] / R['ticket_cita']['No'] - 1) * 100, 0)} "
                  f"y casi el triple de compras de más de 600 €."),
        ("Frecuencia", f"El fidelizado no compra más caro, compra más veces: "
                       f"{es(R['cliente_fid'].loc['Sí', 'compras'], 2)} frente a {es(R['cliente_fid'].loc['No', 'compras'], 2)} "
                       f"y un {pct((R['cliente_fid'].loc['Sí', 'gasto'] / R['cliente_fid'].loc['No', 'gasto'] - 1) * 100, 0)} más de gasto total."),
        ("Calendario", "Mayo y noviembre concentran la venta de producto; enero es el valle a activar. "
                       "Sin tendencia en tres años, y teléfonos marca el pico de noviembre."),
    ]
    for i, (t, c) in enumerate(conclusiones):
        y = 1.9 + i * 1.05
        rectangulo(s, 0.6, y, 12.13, 0.9, "#1D3D6B")
        texto(s, 0.85, y, 2.3, 0.9, t, size=16, bold=True, color=LIGHT_BLUE, anchor=MSO_ANCHOR.MIDDLE)
        texto(s, 3.2, y, 9.3, 0.9, c, size=14, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
    texto(s, 0.6, 6.25, 12.13, 0.7,
          "Los resultados muestran asociaciones en datos históricos. Para atribuir causas, cada acción debe probarse "
          "con grupo de control antes de escalarla.", size=13, color=LIGHT_BLUE)
    texto(s, 12.33, 7.0, 0.5, 0.3, str(n[0]), size=10, color=LIGHT_BLUE, align=PP_ALIGN.RIGHT)

    # ---- 22. Anexo: notas metodológicas -----------------------------------
    s = nueva_diapositiva(prs)
    cabecera(s, "Anexo", "Notas metodológicas, limitaciones y uso de IA")
    tarjeta(s, 0.6, 1.6, 6.0, 5.2, "Notas metodológicas", [
        "Unidades: la compra para qué se vende; el cliente para quién compra y cuánto gasta.",
        "Índices calculados sin los 3 meses de campaña para que no contaminen el patrón estacional.",
        "El enunciado no pide contrastes ni modelos: las pruebas se incluyen como apoyo y la conclusión principal es descriptiva.",
        "Con solo 3 meses de campaña, los contrastes son frágiles: se prefiere el diseño con grupo de control.",
        "Asociación no es causalidad (cita online, fidelización)."], c_size=13)
    tarjeta(s, 6.83, 1.6, 5.9, 5.2, "Limitaciones y uso de IA", [
        "No hay costes de campaña ni márgenes: el punto de equilibrio usa márgenes supuestos.",
        "Sin tiendas de control, el efecto de campaña se interpreta como asociación.",
        "Declaración de IA: el análisis se ejecutó en Google Colab con el asistente Gemini, que generó el código a partir "
        "de instrucciones en lenguaje natural de los integrantes del equipo.",
        "Se utilizó Claude (Anthropic, 2026) para elaborar versiones de la presentación, verificar las cifras con Python, "
        "calcular los contrastes de hipótesis y las regresiones, unificar las dos versiones preparadas por integrantes "
        "del equipo y generar los gráficos de esta versión.",
        "El equipo definió el enfoque y las preguntas de análisis, decidió los criterios de tratamiento de los datos "
        "(no había nulos y no se eliminaron atípicos), revisó los resultados y ajustó la redacción final.",
        "Referencias: Anthropic. (2026). Claude [Sonnet 5.5]. https://claude.ai · Google. (2026). Gemini en Google "
        "Colab [Asistente de código]. https://colab.research.google.com"], c_size=12)
    pie(s, "elaboración propia.", siguiente())

    prs.save(str(ruta_salida))
    return n[0]


# ---------------------------------------------------------------------------
# 5. PROGRAMA PRINCIPAL
# ---------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="Análisis y presentación de la Actividad 1 (Retail Movistar).")
    ap.add_argument("--datos", default=str(DATOS_DEFECTO), help="Ruta al CSV histórico de ventas.")
    ap.add_argument("--salida", default=str(CARPETA_SALIDAS / "Actividad1_Estadistica_Retail_Movistar_v2.pptx"),
                    help="Ruta del PowerPoint a generar.")
    args = ap.parse_args()

    datos = Path(args.datos)
    if not datos.exists():
        raise SystemExit(f"No encuentro el archivo de datos: {datos}\n"
                         f"Colócalo en la carpeta 'data' o usa --datos \"ruta\\al\\archivo.csv\"")

    CARPETA_GRAFICOS.mkdir(exist_ok=True)
    Path(args.salida).parent.mkdir(exist_ok=True, parents=True)
    preparar_matplotlib()

    print("1/3 Leyendo datos y calculando indicadores...")
    df = cargar_datos(datos)
    R = calcular(df)
    print(f"    compras={es(R['n_compras'])}  clientes={es(R['n_clientes'])}  ventas={eur(R['ventas'], 2)}")
    print(f"    incremento de compras con campaña: +{pct(R['incr_compras'])} (p={es(R['p_compras'], 4)})")
    print(f"    efecto por tienda (compras): {pct(R['efecto_tienda_compras'].min())} a {pct(R['efecto_tienda_compras'].max())}")
    print(f"    escenario cita online: {eur(R['escenario_cita_anual'])} al año (ilustrativo)")

    print("2/3 Generando gráficos...")
    grafico_histograma(df, R, CARPETA_GRAFICOS / "histograma.png")
    grafico_categorias(R, CARPETA_GRAFICOS / "categorias.png")
    grafico_frecuencia_clientes(R, CARPETA_GRAFICOS / "frecuencia_clientes.png")
    grafico_campanas(R, CARPETA_GRAFICOS / "campanas.png")
    grafico_efecto_tienda(R, CARPETA_GRAFICOS / "efecto_tienda.png")
    grafico_cita_categoria(R, CARPETA_GRAFICOS / "cita_categoria.png")
    grafico_telefonos_nivel(R, CARPETA_GRAFICOS / "telefonos_nivel.png")
    grafico_fidelizacion(df, R, CARPETA_GRAFICOS / "fidelizacion.png")
    grafico_cajas_perfiles(df, CARPETA_GRAFICOS / "cajas_perfiles.png")
    grafico_perfil_clientes(R, CARPETA_GRAFICOS / "perfil_clientes.png")
    grafico_indice_mes(R, CARPETA_GRAFICOS / "indice_mes.png")
    grafico_mapa_calor(R, CARPETA_GRAFICOS / "mapa_calor.png")

    print("3/3 Construyendo la presentación...")
    diapositivas = construir_presentacion(R, CARPETA_GRAFICOS, args.salida)
    print(f"Listo: {diapositivas} diapositivas en {args.salida}")


if __name__ == "__main__":
    main()
