# Dashboard Macroeconómico del Ecuador – versión web (Streamlit)
# Usa el mismo código del notebook de Colab. Cambios: fig.show() -> st.plotly_chart(...) y el menú lateral.
import streamlit as st
st.set_page_config(page_title="Dashboard Macroeconómico del Ecuador", layout="wide")

# ===================== CONFIGURACIÓN (igual que en Colab) =====================
import pandas as pd
import numpy as np
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import plotly.io as pio

# ---------- 1. Cargar la base ----------
ARCHIVO = "Base_Dashboard_Macro_Ecuador.xlsx"
@st.cache_data
def cargar_base():
    return pd.read_excel(ARCHIVO, sheet_name="Base_larga")

base = cargar_base()

# Separar datos anuales y mensuales (los mensuales tienen "AAAA-MM" en la columna Año)
mensual = base[base["Hoja"] == "EEUU_Mensual"].copy()
anual = base[base["Hoja"] != "EEUU_Mensual"].copy()
anual["Año"] = anual["Año"].astype(int)
mensual["Fecha"] = pd.to_datetime(mensual["Año"].astype(str) + "-01")


# ---------- 2. Función principal: indicador -> tabla años x países ----------
def serie(codigo, paises=None):
    """Devuelve una tabla con años en filas y países (ISO3) en columnas."""
    d = anual[anual["Código"] == codigo]
    if paises is not None:
        d = d[d["ISO3"].isin(paises)]
    t = d.pivot_table(index="Año", columns="ISO3", values="Valor")
    if paises is not None:   # respetar el orden de países pedido
        t = t.reindex(columns=[p for p in paises if p in t.columns])
    return t

def serie_mensual(codigo):
    """Serie mensual de EE.UU. (FRED) con la fecha como índice."""
    d = mensual[mensual["Código"] == codigo]
    return d.set_index("Fecha")["Valor"].sort_index()

def existe(codigo):
    return codigo in set(base["Código"])

# ---------- 3. Nombres y grupos de países (según las instrucciones) ----------
NOMBRES = {"ECU": "Ecuador", "COL": "Colombia", "PER": "Perú", "CHL": "Chile", "MEX": "México",
           "USA": "EE.UU.", "KOR": "Corea del Sur", "CHN": "China", "ARG": "Argentina",
           "VEN": "Venezuela", "BRA": "Brasil"}
W1 = ["ECU", "COL", "PER", "CHL", "MEX", "USA", "KOR"]   # Semana 1
W3 = ["ECU", "CHL", "PER", "KOR", "CHN", "USA"]          # Semana 3
W5 = ["ECU", "ARG", "VEN", "BRA", "CHL", "USA"]          # Semana 5

# ---------- 4. Colores y estilo ----------
AZUL = "#2a78d6"     # Ecuador (siempre)
GRIS = "#b3b2ab"     # países de comparación
CATEG = ["#2a78d6", "#eb6834", "#1baf7a", "#eda100", "#e87ba4", "#008300", "#6250d6", "#e34948"]
SUPERFICIE, TINTA, TINTA2, TENUE = "#fcfcfb", "#0b0b0b", "#52514e", "#898781"
GRILLA, EJE = "#e1e0d9", "#c3c2b7"

pio.templates["dashboard"] = go.layout.Template(layout=dict(
    font=dict(family="Arial, Helvetica, sans-serif", size=13, color=TINTA2),
    title=dict(font=dict(size=17, color=TINTA), x=0.01, xanchor="left", y=0.97, yanchor="top"),
    paper_bgcolor=SUPERFICIE, plot_bgcolor=SUPERFICIE, colorway=CATEG,
    xaxis=dict(showgrid=False, linecolor=EJE, ticks="outside", tickcolor=EJE, zeroline=False, automargin=True),
    yaxis=dict(gridcolor=GRILLA, zeroline=True, zerolinecolor=EJE, zerolinewidth=1, automargin=True),
    legend=dict(orientation="h", yanchor="bottom", y=1.0, x=0, title_text=""),
    hoverlabel=dict(bgcolor="white", font_size=12), separators=",.",
    margin=dict(l=70, r=120, t=110, b=90), height=500))
pio.templates.default = "dashboard"

FIGS = {}   # aquí se guardan todos los gráficos para exportarlos al final

# ---------- 5. Funciones de ayuda ----------
def fmt(v, d=1):
    """Número con formato español: 12.345,6"""
    return f"{v:,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".")

def titulo(fig, conclusion, subtitulo, fuente):
    """Título = conclusión del gráfico; subtítulo = qué se mide; fuente al pie."""
    fig.update_layout(title_text=f"<b>{conclusion}</b><br><span style='font-size:13px;color:{TINTA2}'>{subtitulo}</span>")
    fig.add_annotation(text=f"Fuente: {fuente}", xref="paper", yref="paper", x=0, y=0,
                       yshift=-62, xanchor="left", yanchor="top", showarrow=False,
                       font=dict(size=11, color=TENUE))

def sombrear(fig, anios, **kw):
    """Sombrea en gris los años indicados (recesiones)."""
    for a in anios:
        fig.add_vrect(x0=a - 0.5, x1=a + 0.5, fillcolor=TENUE, opacity=0.14,
                      line_width=0, layer="below", **kw)

def marcar_dolarizacion(fig):
    fig.add_vline(x=2000, line=dict(color=TENUE, dash="dot", width=1.2))
    fig.add_annotation(x=2000, y=1, yref="paper", text="Dolarización (2000)", showarrow=False,
                       xanchor="left", yanchor="top", xshift=4, font=dict(size=11, color=TENUE))

def ticks_log(fig, vmin, vmax, eje="y"):
    """Marcas legibles para un eje logarítmico (1-2-5 o 1-3, según el rango)."""
    decadas = np.log10(vmax / vmin)
    mult = (1, 3) if decadas > 2.5 else (1, 2, 5)
    vals = [m * 10.0 ** e for e in range(-2, 7) for m in mult if vmin * 0.7 <= m * 10.0 ** e <= vmax * 1.3]
    txt = [fmt(v, 1) if v < 1 else fmt(v, 0) for v in vals]
    (fig.update_yaxes if eje == "y" else fig.update_xaxes)(tickvals=vals, ticktext=txt)

def separar_etiquetas(posiciones, separacion):
    """Evita que las etiquetas al final de las líneas se encimen: las separa verticalmente."""
    orden = sorted(posiciones, key=lambda p: p[1])
    for i in range(1, len(orden)):
        if orden[i][1] - orden[i - 1][1] < separacion:
            orden[i] = (orden[i][0], orden[i - 1][1] + separacion, orden[i][2])
    return orden

def lineas_resaltadas(tabla, ytitulo, log=False, sufijo="", dec=1):
    """Ecuador en azul grueso; los demás en gris fino, con el nombre al final de cada línea."""
    fig = go.Figure()
    orden = [c for c in tabla.columns if c != "ECU"] + (["ECU"] if "ECU" in tabla.columns else [])
    leyenda_gris = False
    etiquetas, todos = [], []
    for iso in orden:
        s = tabla[iso].dropna()
        if log:
            s = s[s > 0]          # la escala logarítmica no admite valores <= 0
        if s.empty:
            continue
        ecu = iso == "ECU"
        fig.add_trace(go.Scatter(
            x=s.index, y=s.values, mode="lines", name="Ecuador" if ecu else "Países de comparación",
            line=dict(color=AZUL if ecu else GRIS, width=3 if ecu else 1.6),
            legendgroup="ecu" if ecu else "otros", showlegend=ecu or not leyenda_gris,
            customdata=[NOMBRES[iso]] * len(s),
            hovertemplate=f"%{{customdata}}: %{{y:,.{dec}f}}{sufijo}<extra></extra>"))
        leyenda_gris = leyenda_gris or not ecu
        yv = np.log10(s.iloc[-1]) if log else s.iloc[-1]   # en eje log la anotación va en log10
        etiquetas.append((iso, yv, s.index[-1]))
        todos.extend(np.log10(s.values) if log else s.values)
    # separar las etiquetas que terminan en años cercanos para que no se encimen
    ult = max(e[2] for e in etiquetas)
    finales = [e for e in etiquetas if e[2] >= ult - 3]
    otras = [e for e in etiquetas if e[2] < ult - 3]
    sep = (max(todos) - min(todos)) * 0.045
    for iso, yv, x in separar_etiquetas(finales, sep) + otras:
        fig.add_annotation(x=x, y=yv, text=NOMBRES[iso], showarrow=False, xanchor="left", xshift=6,
                           font=dict(size=11, color=TINTA if iso == "ECU" else TINTA2))
    fig.update_layout(hovermode="x unified", yaxis_title=ytitulo)
    fig.update_xaxes(range=[tabla.dropna(how="all").index.min() - 0.5, ult + 0.5])
    if log:
        fig.update_yaxes(type="log")
        ticks_log(fig, 10 ** min(todos), 10 ** max(todos))
    return fig

# Años de recesión en Ecuador (crecimiento del PIB real < 0), usados en varios gráficos
crec_ecu = serie("NY.GDP.MKTP.KD.ZG", ["ECU"])["ECU"]
RECESIONES = list(crec_ecu[crec_ecu < 0].index)


# ===================== PÁGINA =====================
st.title("Dashboard Macroeconómico del Ecuador")
st.caption("Principios de Macroeconomía (ECN 2201) · Universidad San Francisco de Quito · Valentina Espinoza y Melany Gallo")

SEMANAS = ["Semana 12: Sector externo y dolarización"]
semana = st.sidebar.radio("Elija una semana", SEMANAS)

if semana.startswith("Semana 12"):
    st.header(semana)
    # %% ===================== CELDA A – Datos de la Semana 12 (ejecutar primero) =====================
    def ecu(codigo):
        """Serie anual de Ecuador para un código."""
        return serie(codigo, ["ECU"])["ECU"]

    # Exportaciones de bienes por producto (BCE, millones de USD FOB)
    expo = pd.DataFrame({"Petróleo (crudo y derivados)": ecu("BCE.EXP_CRUDO") + ecu("BCE.EXP_DERIV"),
                         "Camarón": ecu("BCE.EXP_CAMARON"), "Banano y plátano": ecu("BCE.EXP_BANANO"),
                         "Cacao": ecu("BCE.EXP_CACAO"), "Oro": ecu("BCE.EXP_ORO"), "Total": ecu("BCE.EXP_TOTAL")}).dropna()
    expo["Otros productos"] = expo["Total"] - expo.drop(columns="Total").sum(axis=1)
    expo["Peso del petróleo (%)"] = expo["Petróleo (crudo y derivados)"] / expo["Total"] * 100

    # Balanza de pagos (Banco Mundial, millones de USD y % del PIB)
    bp = pd.DataFrame({"Exportaciones": ecu("BX.GSR.GNFS.CD"), "Importaciones": ecu("BM.GSR.GNFS.CD"),
                       "Cuenta corriente (% PIB)": ecu("BN.CAB.XOKA.GD.ZS"), "Remesas (% PIB)": ecu("BX.TRF.PWKR.DT.GD.ZS"),
                       "IED (% PIB)": ecu("BX.KLT.DINV.WD.GD.ZS"), "Reservas": ecu("FI.RES.TOTL.CD")}).loc[2000:]
    bp["Balanza comercial"] = bp["Exportaciones"] - bp["Importaciones"]
    print("Exportaciones por producto (millones de USD):")
    print(expo.loc[[2000, 2008, 2014, 2016, 2020, 2025]].round(0).to_string())
    print("\nBalanza de pagos:")
    print(bp.loc[[2008, 2014, 2015, 2016, 2020, 2024, 2025]].round(1).to_string())


    # %% ===================== GRÁFICO 12.1 – De dónde vienen los dólares: exportaciones por producto =====================
    COL_EXP = {"Petróleo (crudo y derivados)": TINTA2, "Camarón": "#e87ba4", "Banano y plátano": "#eda100",
               "Cacao": "#8a5a3c", "Oro": "#c9a227", "Otros productos": "#d6d5ce"}
    fig = go.Figure()
    for k, col in COL_EXP.items():
        fig.add_trace(go.Scatter(x=expo.index, y=expo[k] / 1000, name=k, stackgroup="x", mode="lines",
                                 line=dict(width=0.5, color=SUPERFICIE), fillcolor=col,
                                 hovertemplate=f"{k}: %{{y:,.1f}} mil millones<extra></extra>"))
    for a in [2008, 2016, 2025]:
        fig.add_annotation(x=a, y=expo.loc[a, "Total"] / 1000, text=f"{a}: petróleo {fmt(expo.loc[a, 'Peso del petróleo (%)'], 0)} %",
                           showarrow=True, arrowhead=0, arrowcolor=EJE, ax=0, ay=-30, font=dict(size=11, color=TINTA))
    titulo(fig, "El petróleo pasó de 62 % de las exportaciones en 2008 a 21 % en 2025, y el camarón ya supera al crudo",
           "Exportaciones de bienes por producto, miles de millones de USD (FOB)",
           "Banco Central del Ecuador")
    fig.update_layout(hovermode="x unified", yaxis_title="Miles de millones de USD", legend=dict(orientation="h", y=1.02, x=0))
    FIGS["G12.1_exportaciones_producto"] = fig
    st.plotly_chart(fig, use_container_width=True)


    # %% ===================== GRÁFICO 12.2 – Cuando salen dólares, se ajustan las importaciones =====================
    fig = go.Figure()
    fig.add_trace(go.Bar(x=bp.index, y=bp["Balanza comercial"] / 1000, name="Balanza comercial",
                         marker_color=[AZUL if v >= 0 else "#e34948" for v in bp["Balanza comercial"]], opacity=0.55,
                         hovertemplate="Balanza: %{y:,.1f} mil millones<extra></extra>"))
    for k, col in [("Exportaciones", AZUL), ("Importaciones", "#e34948")]:
        fig.add_trace(go.Scatter(x=bp.index, y=bp[k] / 1000, name=k, mode="lines", line=dict(color=col, width=2.6),
                                 hovertemplate=f"{k}: %{{y:,.1f}} mil millones<extra></extra>"))
    caida = (bp.loc[2016, "Importaciones"] / bp.loc[2014, "Importaciones"] - 1) * 100
    fig.add_annotation(x=2016, y=bp.loc[2016, "Importaciones"] / 1000, text=f"Importaciones 2014–2016: {fmt(caida, 0)} %",
                       showarrow=True, arrowhead=0, arrowcolor=EJE, ax=0, ay=45, font=dict(size=11, color=TINTA))
    sombrear(fig, [a for a in RECESIONES if a >= 2000])
    titulo(fig, "Cuando cayó el petróleo en 2015, el ajuste llegó por las importaciones: cayeron un tercio en dos años",
           "Exportaciones e importaciones de bienes y servicios (líneas) y balanza comercial (barras), miles de millones de USD. Franjas grises: recesiones",
           "Banco Mundial (balanza de pagos)")
    fig.update_layout(hovermode="x unified", yaxis_title="Miles de millones de USD", bargap=0.3, legend=dict(orientation="h", y=1.02, x=0))
    FIGS["G12.2_balanza_comercial"] = fig
    st.plotly_chart(fig, use_container_width=True)


    # %% ===================== GRÁFICO 12.3 – Otras fuentes de dólares y reservas =====================
    fig = make_subplots(rows=2, cols=1, shared_xaxes=True, vertical_spacing=0.12, row_heights=[0.55, 0.45],
                        subplot_titles=("Cuenta corriente, remesas e IED (% del PIB)",
                                        "Reservas internacionales (meses de importaciones), frente a Colombia, Perú y Chile"))
    fig.add_trace(go.Bar(x=bp.index, y=bp["Cuenta corriente (% PIB)"], name="Cuenta corriente",
                         marker_color=[AZUL if v >= 0 else "#e34948" for v in bp["Cuenta corriente (% PIB)"]],
                         hovertemplate="Cuenta corriente: %{y:.1f} % del PIB<extra></extra>"), row=1, col=1)
    for k, col, dash in [("Remesas (% PIB)", "#1baf7a", "solid"), ("IED (% PIB)", TINTA, "dot")]:
        fig.add_trace(go.Scatter(x=bp.index, y=bp[k], name=k.replace(" (% PIB)", ""), mode="lines+markers",
                                 line=dict(color=col, width=2.2, dash=dash), marker=dict(size=4),
                                 hovertemplate=f"{k}: %{{y:.1f}}<extra></extra>"), row=1, col=1)
    resm = serie("FI.RES.TOTL.MO", ["ECU", "COL", "PER", "CHL"]).loc[2000:]
    print("Reservas en meses de importaciones, 2025:", resm.loc[2025].round(1).rename(NOMBRES).to_dict())
    for iso in ["COL", "PER", "CHL", "ECU"]:
        sr = resm[iso].dropna(); es = iso == "ECU"
        fig.add_trace(go.Scatter(x=sr.index, y=sr.values, mode="lines", name=NOMBRES[iso], showlegend=False,
                                 line=dict(color=AZUL if es else GRIS, width=2.8 if es else 1.4),
                                 hovertemplate=f"{NOMBRES[iso]}: %{{y:.1f}} meses<extra></extra>"), row=2, col=1)
        fig.add_annotation(x=sr.index[-1], y=sr.iloc[-1], text=NOMBRES[iso], showarrow=False, xanchor="left", xshift=5,
                           font=dict(size=10.5, color=TINTA if es else TINTA2), row=2, col=1)
    titulo(fig, "Las remesas son una fuente estable de dólares, la IED casi no llega y las reservas alcanzan para menos de 3 meses",
           "Ecuador, 2000–2025. Cuenta corriente en azul (superávit) o rojo (déficit)",
           "Banco Mundial")
    fig.update_layout(height=640, hovermode="x unified", bargap=0.3, legend=dict(orientation="h", y=1.05, x=0), margin=dict(t=130, r=90))
    fig.update_annotations(selector=dict(text="Cuenta corriente, remesas e IED (% del PIB)"), font=dict(size=12, color=TINTA2), x=0, xanchor="left")
    fig.update_annotations(selector=dict(text="Reservas internacionales (meses de importaciones), frente a Colombia, Perú y Chile"), font=dict(size=12, color=TINTA2), x=0, xanchor="left")
    fig.update_yaxes(gridcolor=GRILLA)
    FIGS["G12.3_flujos_reservas"] = fig
    st.plotly_chart(fig, use_container_width=True)


    # %% ===================== GRÁFICO 12.4 – Competitividad: tipo de cambio real efectivo =====================
    tcr = serie("Bruegel REER", ["ECU", "COL", "PER", "CHL"]).loc[2000:]
    cambio = (tcr.loc[2016] / tcr.loc[2014] - 1) * 100
    print("Cambio del tipo de cambio real 2014–2016 (%, + = apreciación):", cambio.round(1).rename(NOMBRES).to_dict())
    fig = lineas_resaltadas(tcr, "Índice 2010 = 100")
    fig.add_vrect(x0=2014, x1=2016, fillcolor="#eda100", opacity=0.15, line_width=0, layer="below")
    fig.add_annotation(x=2015, y=0.08, yref="paper", yanchor="bottom", showarrow=False, align="center",
                       text=f"2014–2016<br>Ecuador +{fmt(cambio['ECU'], 0)} %<br>Colombia {fmt(cambio['COL'], 0)} %",
                       font=dict(size=11, color=TINTA))
    titulo(fig, "Con el dólar fuerte, Ecuador se encareció 19 % frente a sus socios entre 2014 y 2016, y Colombia se abarató 20 %",
           "Tipo de cambio real efectivo, índice 2010 = 100 (sube = apreciación, el país se vuelve más caro). Ecuador en azul",
           "Bruegel, Real effective exchange rates database")
    FIGS["G12.4_tipo_cambio_real"] = fig
    st.plotly_chart(fig, use_container_width=True)


    # %% ===================== GRÁFICO 12.5 – El ajuste real: producto, inversión, importaciones y precios =====================
    aj = pd.DataFrame({"PIB": ecu("NY.GDP.MKTP.KD.ZG"), "Inversión": ecu("NE.GDI.FTOT.KD.ZG"),
                       "Importaciones": ecu("NE.IMP.GNFS.KD.ZG"), "Inflación": ecu("FP.CPI.TOTL.ZG")}).loc[2012:2021]
    print("Ajuste real tras la caída del petróleo (%):"); print(aj.round(1).to_string())
    fig = make_subplots(rows=2, cols=1, shared_xaxes=True, vertical_spacing=0.12, row_heights=[0.6, 0.4],
                        subplot_titles=("Crecimiento real del PIB, la inversión y las importaciones (%)", "Inflación anual (%)"))
    for k, col in [("PIB", TINTA2), ("Inversión", AZUL), ("Importaciones", "#e34948")]:
        fig.add_trace(go.Bar(x=aj.index, y=aj[k], name=k, marker=dict(color=col, cornerradius=2),
                             hovertemplate=f"{k}: %{{y:.1f}} %<extra></extra>"), row=1, col=1)
    fig.add_trace(go.Scatter(x=aj.index, y=aj["Inflación"], name="Inflación", mode="lines+markers+text",
                             line=dict(color="#eda100", width=2.6), marker=dict(size=6),
                             text=[fmt(v) for v in aj["Inflación"]], textposition="top center", textfont=dict(size=10, color=TINTA2),
                             showlegend=False, hovertemplate="Inflación: %{y:.1f} %<extra></extra>"), row=2, col=1)
    fig.add_vrect(x0=2014.5, x1=2016.5, fillcolor="#eda100", opacity=0.13, line_width=0, layer="below")
    fig.add_annotation(x=2015.5, y=1, yref="paper", yanchor="top", showarrow=False, text="Caída del petróleo",
                       font=dict(size=11, color=TINTA2))
    titulo(fig, "Sin poder devaluar, Ecuador se ajustó con menos inversión, menos importaciones y precios que dejaron de subir",
           "Ecuador, 2012–2021. Barras: crecimiento real anual; línea: inflación del IPC",
           "Banco Mundial")
    fig.update_layout(barmode="group", bargap=0.25, height=620, hovermode="x unified", legend=dict(orientation="h", y=1.04, x=0),
                      margin=dict(t=130))
    fig.update_annotations(selector=dict(text="Crecimiento real del PIB, la inversión y las importaciones (%)"), font=dict(size=12, color=TINTA2), x=0, xanchor="left")
    fig.update_annotations(selector=dict(text="Inflación anual (%)"), font=dict(size=12, color=TINTA2), x=0, xanchor="left")
    fig.update_yaxes(gridcolor=GRILLA)
    fig.update_yaxes(range=[-1.5, 6.5], row=2, col=1)
    fig.update_xaxes(dtick=1)
    FIGS["G12.5_ajuste_real"] = fig
    st.plotly_chart(fig, use_container_width=True)
