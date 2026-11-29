# =====================================================================================
# Dashboard Macroeconómico del Ecuador – versión web (Streamlit)
# Principios de Macroeconomía (ECN 2201) – Universidad San Francisco de Quito
#
# Esta página NO copia el código de los gráficos: lee el notebook de Colab (.ipynb) que está
# en el mismo repositorio, ejecuta sus celdas y muestra los gráficos y textos de cada semana.
# Para actualizar la página basta con subir a GitHub la versión nueva del notebook.
# =====================================================================================
import glob, json, re, io, contextlib
import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(page_title="Dashboard Macroeconómico del Ecuador", page_icon="📊", layout="wide",
                   initial_sidebar_state="expanded")

AZUL, MARINO, AMBAR, VERDE, ROJO = "#2a78d6", "#13294b", "#eda100", "#1baf7a", "#e34948"
COLORES = {"ECU": AZUL, "COL": "#eb6834", "PER": VERDE, "CHL": AMBAR, "MEX": "#e87ba4", "USA": "#52514e",
           "KOR": "#6250d6", "CHN": ROJO, "ARG": "#5ab3e6", "VEN": "#8a5a2b", "BRA": "#008300"}
# Títulos de las semanas (si una semana nueva no está aquí, se usa el título del notebook)
TITULOS = {1: "Cuentas nacionales y crecimiento", 2: "Mercado laboral", 3: "Crecimiento a largo plazo y convergencia",
           4: "IA, capital humano y productividad", 5: "Inflación", 6: "Tasas de interés, crédito y condiciones financieras",
           7: "Ciclo económico y recesiones del Ecuador", 9: "Choques macroeconómicos", 10: "Política fiscal",
           11: "Tasas de interés y riesgo país", 12: "Sector externo y dolarización",
           13: "Vulnerabilidad externa, crisis e inteligencia artificial"}

# ------------------------------------------------------------------ estilo
st.markdown(f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
html, body, [class*="css"], .stMarkdown, .stMetric {{ font-family: 'Inter', sans-serif; }}
.block-container {{ padding-top: 1.6rem; max-width: 1350px; }}
section[data-testid="stSidebar"] {{ background: {MARINO}; }}
section[data-testid="stSidebar"] * {{ color: #e8eefa !important; }}
section[data-testid="stSidebar"] .stRadio label p {{ font-size: 0.95rem; }}
.hero {{ background: linear-gradient(120deg, {MARINO} 0%, #1f4f9c 60%, {AZUL} 100%); color: white;
        border-radius: 18px; padding: 34px 38px; margin-bottom: 22px; position: relative; overflow: hidden; }}
.hero:after {{ content: ""; position: absolute; right: -60px; top: -60px; width: 260px; height: 260px;
        border-radius: 50%; background: rgba(237,161,0,.18); }}
.hero .eti {{ text-transform: uppercase; letter-spacing: .14em; font-size: .78rem; opacity: .8; font-weight: 600; }}
.hero h1 {{ color: white; font-size: 2.3rem; font-weight: 800; margin: 6px 0 8px; line-height: 1.15; }}
.hero p {{ font-size: 1.05rem; opacity: .92; max-width: 860px; margin: 0; }}
div[data-testid="stMetric"] {{ background: white; border: 1px solid #e3e6ee; border-radius: 14px; padding: 14px 16px;
        box-shadow: 0 1px 3px rgba(19,41,75,.06); border-top: 4px solid {AZUL}; }}
div[data-testid="stMetricLabel"] p {{ font-weight: 600; color: #52514e; }}
div[data-testid="stMetricValue"] {{ font-weight: 800; color: {MARINO}; }}
.tarjeta {{ background: white; border: 1px solid #e3e6ee; border-radius: 14px; padding: 18px 20px; height: 100%;
        box-shadow: 0 1px 3px rgba(19,41,75,.05); }}
.tarjeta .num {{ color: {AZUL}; font-weight: 800; font-size: .8rem; letter-spacing: .1em; text-transform: uppercase; }}
.tarjeta h4 {{ margin: 4px 0 8px; font-size: 1.05rem; color: {MARINO}; }}
.tarjeta p {{ font-size: .9rem; color: #52514e; margin: 0; }}
.pregunta {{ background: #eef4fc; border-left: 6px solid {AZUL}; border-radius: 12px; padding: 18px 22px; height: 100%; }}
.respuesta {{ background: #fff7e6; border-left: 6px solid {AMBAR}; border-radius: 12px; padding: 18px 22px; height: 100%; }}
.pregunta .k, .respuesta .k {{ font-size: .75rem; text-transform: uppercase; letter-spacing: .12em; font-weight: 700; }}
.pregunta .k {{ color: {AZUL}; }} .respuesta .k {{ color: #b07800; }}
.pregunta .t {{ font-size: 1.25rem; font-weight: 700; color: {MARINO}; margin-top: 6px; line-height: 1.35; }}
.respuesta .t {{ font-size: 1rem; color: #3a3a3a; margin-top: 6px; line-height: 1.5; }}
.lectura {{ background: #f6f7f9; border-radius: 10px; padding: 12px 16px; margin: 6px 0 4px; font-size: .97rem; color: #2c2c2c; }}
.lectura b {{ color: {AZUL}; }}
.cabeza {{ display: flex; align-items: baseline; gap: 14px; margin-bottom: 14px; }}
.cabeza .n {{ background: {AZUL}; color: white; font-weight: 800; border-radius: 10px; padding: 6px 12px; font-size: .9rem; }}
.cabeza h2 {{ margin: 0; color: {MARINO}; font-weight: 800; }}
.stTabs [data-baseweb="tab-list"] {{ gap: 6px; }}
.stTabs [data-baseweb="tab"] {{ background: #f1f3f7; border-radius: 10px 10px 0 0; padding: 8px 16px; font-weight: 600; }}
.stTabs [aria-selected="true"] {{ background: {AZUL}; color: white !important; }}
.pie {{ color: #898781; font-size: .82rem; margin-top: 26px; border-top: 1px solid #e3e6ee; padding-top: 10px; }}
</style>""", unsafe_allow_html=True)


# ------------------------------------------------------------------ ejecutar el notebook
def leer_notebook():
    archivos = sorted(glob.glob("*.ipynb"))
    if not archivos:
        st.error("No se encontró el notebook (.ipynb) en el repositorio.")
        st.stop()
    with open(archivos[0], encoding="utf-8") as f:
        return json.load(f), archivos[0]


@st.cache_resource(show_spinner="Cargando los datos y los gráficos del dashboard…")
def construir(texto_nb):
    nb = json.loads(texto_nb)
    semanas, actual, ns, mostrados = [], None, {}, []
    original = go.Figure.show
    go.Figure.show = lambda self, *a, **k: mostrados.append(self)      # fig.show() -> se guarda la figura
    try:
        for celda in nb["cells"]:
            src = "".join(celda["source"])
            if celda["cell_type"] == "markdown":
                m = re.match(r"^\s*#*\s*SEMANA\s+(\d+)\s*[:.–-]\s*(.+)", src, re.I)
                if m:
                    n = int(m.group(1))
                    actual = {"n": n, "titulo": TITULOS.get(n, m.group(2).strip().split("\n")[0].capitalize()),
                              "texto": "", "figs": [], "errores": []}
                    semanas.append(actual)
                elif actual is not None:
                    actual["texto"] += "\n\n" + src
                continue
            codigo = "\n".join(l for l in src.splitlines() if not l.lstrip().startswith(("!", "%")))
            antes = len(mostrados)
            try:
                with contextlib.redirect_stdout(io.StringIO()):
                    exec(codigo, ns)
            except Exception as e:
                if actual is not None:
                    actual["errores"].append(f"{type(e).__name__}: {e}")
                else:
                    raise
            if actual is not None:
                actual["figs"] += mostrados[antes:]
    finally:
        go.Figure.show = original
    return semanas, ns


def partes(texto):
    """Separa el texto de la semana en pregunta, lectura (viñetas) y respuesta."""
    t = texto.strip()
    preg = re.search(r"\*\*Pregunta:?\*\*:?\s*(.+?)(?=\n\s*\n|\*\*Lectura|\Z)", t, re.S)
    resp = re.search(r"\*\*Respuesta:?\*\*:?\s*(.+)", t, re.S)
    lect = re.search(r"\*\*Lectura[^*]*\*\*:?\s*(.+?)(?=\*\*Respuesta|\Z)", t, re.S)
    vin = [re.sub(r"^\s*[-*]\s*", "", l).strip() for l in (lect.group(1).splitlines() if lect else []) if l.strip().startswith(("-", "*"))]
    md = lambda s: re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", s.strip()) if s else ""
    return md(preg.group(1) if preg else ""), [md(v) for v in vin], md(resp.group(1) if resp else "")


nb, nombre_nb = leer_notebook()
SEMANAS, NS = construir(json.dumps(nb))
anual = NS["anual"]
NOMBRES = NS.get("NOMBRES", {})

# ------------------------------------------------------------------ menú lateral
st.sidebar.markdown("## 📊 Dashboard\n### Macroeconómico del Ecuador")
st.sidebar.markdown("---")
opciones = ["🏠  Inicio y explorador"] + [f"Semana {s['n']} · {s['titulo']}" for s in SEMANAS]
if "pagina" not in st.session_state:
    st.session_state.pagina = opciones[0]
pagina = st.sidebar.radio("Ir a", opciones, key="pagina", label_visibility="collapsed")
st.sidebar.markdown("---")
st.sidebar.caption("Principios de Macroeconomía (ECN 2201)\n\nUniversidad San Francisco de Quito\n\nValentina Espinoza · Melany Gallo")


def ir(op):
    st.session_state.pagina = op


def ultimo(codigo, iso="ECU"):
    d = anual[(anual["Código"] == codigo) & (anual["ISO3"] == iso)].dropna(subset=["Valor"]).sort_values("Año")
    return (None, None, None) if len(d) < 2 else (int(d["Año"].iloc[-1]), d["Valor"].iloc[-1], d["Valor"].iloc[-2])


def num(v, d=1):
    return f"{v:,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".")


# ================================================================== INICIO
if pagina == opciones[0]:
    st.markdown("""<div class="hero"><div class="eti">Principios de Macroeconomía · USFQ</div>
    <h1>Dashboard Macroeconómico del Ecuador</h1>
    <p>Una economía pequeña, dolarizada y dependiente del petróleo: cómo crece, cómo se ajusta a los choques externos
    y qué tan preparada está para la inteligencia artificial, comparada con sus vecinos.</p></div>""", unsafe_allow_html=True)

    st.markdown("#### Ecuador en cifras · último dato disponible")
    KPI = [("NY.GDP.MKTP.KD.ZG", "Crecimiento del PIB real", "%", "normal"),
           ("FP.CPI.TOTL.ZG", "Inflación anual", "%", "inverse"),
           ("INEC.DESEMP", "Desempleo (INEC)", "%", "inverse"),
           ("BN.CAB.XOKA.GD.ZS", "Cuenta corriente", "% del PIB", "normal"),
           ("IMF.GGXWDG_NGDP", "Deuda pública", "% del PIB", "inverse"),
           ("FI.RES.TOTL.MO", "Reservas", "meses de import.", "normal")]
    cols = st.columns(len(KPI) + (1 if "embi_anual" in NS else 0))
    for c, (cod, nom, uni, sentido) in zip(cols, KPI):
        a, v, v0 = ultimo(cod)
        if a:
            c.metric(f"{nom} ({a})", f"{num(v)} {uni}", f"{num(v - v0)} frente a {a - 1}", delta_color=sentido)
    if "embi_anual" in NS:
        e = NS["embi_anual"]["ECU"].dropna()
        e = e[e.index <= 2025]
        cols[-1].metric(f"Riesgo país ({int(e.index[-1])})", f"{num(e.iloc[-1], 0)} pb",
                        f"{num(e.iloc[-1] - e.iloc[-2], 0)} frente a {int(e.index[-2])}", delta_color="inverse")
    st.caption("La flecha compara con el año anterior; el color indica si el cambio es favorable (verde) o desfavorable (rojo).")

    # -------- tarjetas de las semanas
    st.markdown("#### Recorrido del dashboard")
    st.write("Cada semana responde una pregunta del curso con datos. Elija una en el menú de la izquierda o aquí:")
    for i in range(0, len(SEMANAS), 4):
        fila = st.columns(4)
        for c, s in zip(fila, SEMANAS[i:i + 4]):
            preg, _, _ = partes(s["texto"])
            with c:
                st.markdown(f"""<div class="tarjeta"><div class="num">Semana {s['n']}</div><h4>{s['titulo']}</h4>
                <p>{preg or 'Gráficos de la semana.'}</p></div>""", unsafe_allow_html=True)
                st.button("Ver semana →", key=f"b{s['n']}", on_click=ir, args=(f"Semana {s['n']} · {s['titulo']}",),
                          use_container_width=True)
        st.write("")

    # -------- explorador
    st.markdown("#### 🔎 Explorador de indicadores")
    st.write("Elija cualquier indicador de la base de datos y compare a Ecuador con otros países.")
    orden = lambda h: int(re.match(r"S(\d+)", h).group(1)) if re.match(r"S(\d+)", h) else 99
    cat = (anual.dropna(subset=["Valor"]).assign(o=anual["Hoja"].map(orden))
           .sort_values(["o", "Indicador"]).drop_duplicates("Código"))
    etiqueta = {r["Código"]: f"{r['Indicador']} ({r['Unidad']})" for _, r in cat.iterrows()}
    c1, c2 = st.columns([3, 2])
    cod = c1.selectbox("Indicador", list(etiqueta), format_func=etiqueta.get,
                       index=list(etiqueta).index("NY.GDP.MKTP.KD.ZG") if "NY.GDP.MKTP.KD.ZG" in etiqueta else 0)
    d = anual[(anual["Código"] == cod)].dropna(subset=["Valor"]).drop_duplicates(["ISO3", "Año"])
    disp = sorted(d["ISO3"].unique(), key=lambda x: (x != "ECU", NOMBRES.get(x, x)))
    pre = [p for p in ["ECU", "COL", "PER", "CHL"] if p in disp] or disp[:1]
    paises = c2.multiselect("Países", disp, default=pre, format_func=lambda x: NOMBRES.get(x, x))
    a0, a1 = int(d["Año"].min()), int(d["Año"].max())
    c3, c4, c5 = st.columns([3, 1, 1])
    rango = c3.slider("Años", a0, a1, (max(a0, 1990), a1)) if a1 > a0 else (a0, a1)
    tipo = c4.radio("Gráfico", ["Líneas", "Barras"], horizontal=True)
    log = c5.toggle("Escala logarítmica")

    fig = go.Figure()
    for iso in paises:
        s = d[(d["ISO3"] == iso) & d["Año"].between(*rango)].sort_values("Año")
        kw = dict(x=s["Año"], y=s["Valor"], name=NOMBRES.get(iso, iso),
                  hovertemplate=f"{NOMBRES.get(iso, iso)}: %{{y:,.2f}}<extra></extra>")
        if tipo == "Líneas":
            fig.add_trace(go.Scatter(mode="lines", line=dict(color=COLORES.get(iso, "#898781"), width=3.4 if iso == "ECU" else 1.8), **kw))
        else:
            fig.add_trace(go.Bar(marker_color=COLORES.get(iso, "#898781"), **kw))
    info = cat[cat["Código"] == cod].iloc[0]
    fig.update_layout(title=dict(text=f"<b>{info['Indicador']}</b><br><span style='font-size:13px;color:#52514e'>{info['Unidad']}</span>", x=0.01),
                      template="plotly_white", height=480, hovermode="x unified", barmode="group", separators=",.",
                      legend=dict(orientation="h", y=-0.15), margin=dict(l=60, r=20, t=80, b=60),
                      yaxis_type="log" if log else "linear", font=dict(family="Inter, Arial"))
    st.plotly_chart(fig, use_container_width=True, theme=None)
    tabla = d[d["ISO3"].isin(paises) & d["Año"].between(*rango)].pivot_table(index="Año", columns="ISO3", values="Valor")
    st.download_button("⬇️ Descargar estos datos (CSV)", tabla.rename(columns=NOMBRES).to_csv(sep=";", decimal=","),
                       file_name=f"{cod}.csv", mime="text/csv")
    st.caption(f"Fuente: {info['Fuente']} · Código: {cod} · Hoja de la base: {info['Hoja']}")

# ================================================================== SEMANAS
else:
    i = opciones.index(pagina) - 1
    s = SEMANAS[i]
    st.markdown(f"""<div class="cabeza"><span class="n">SEMANA {s['n']}</span><h2>{s['titulo']}</h2></div>""",
                unsafe_allow_html=True)
    preg, vinetas, resp = partes(s["texto"])
    if preg or resp:
        c1, c2 = st.columns([2, 3])
        c1.markdown(f"""<div class="pregunta"><div class="k">Pregunta</div><div class="t">{preg}</div></div>""", unsafe_allow_html=True)
        c2.markdown(f"""<div class="respuesta"><div class="k">Respuesta</div><div class="t">{resp}</div></div>""", unsafe_allow_html=True)
        st.write("")

    if s["figs"]:
        nombres = [f"Gráfico {s['n']}.{k}" for k in range(1, len(s["figs"]) + 1)]
        for k, (tab, fig) in enumerate(zip(st.tabs(nombres), s["figs"]), 1):
            with tab:
                lect = [v for v in vinetas if re.search(rf"Gráficos?\s+[^)]*\b{s['n']}\.{k}\b", v)]
                for v in lect:
                    st.markdown(f"<div class='lectura'>📌 {re.sub(r'\s*\(Gráfico[^)]*\)', '', v)}</div>", unsafe_allow_html=True)
                st.plotly_chart(fig, use_container_width=True, theme=None)
    else:
        st.info("Esta semana todavía no tiene gráficos.")

    if vinetas:
        with st.expander("📖 Lectura completa de los gráficos"):
            st.markdown("\n".join(f"- {v}" for v in vinetas), unsafe_allow_html=True)
    if s["errores"]:
        with st.expander("⚠️ Avisos al ejecutar el código de esta semana"):
            for e in s["errores"]:
                st.code(e)

    st.write("")
    c1, _, c3 = st.columns([1, 2, 1])
    if i > 0:
        c1.button(f"← Semana {SEMANAS[i - 1]['n']}", on_click=ir, args=(opciones[i],), use_container_width=True)
    if i < len(SEMANAS) - 1:
        c3.button(f"Semana {SEMANAS[i + 1]['n']} →", on_click=ir, args=(opciones[i + 2],), use_container_width=True)

st.markdown("<div class='pie'>Datos: Banco Mundial, FMI, Banco Central del Ecuador, INEC, FRED, EIA, BCRP y BIS. "
            "Los gráficos se generan con el mismo código del notebook de Google Colab.</div>", unsafe_allow_html=True)
