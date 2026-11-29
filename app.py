# =====================================================================================
# Ecuador en datos – Dashboard Macroeconómico del Ecuador (Streamlit)
# Melany Gallo · Valentina Espinoza
#
# La página lee el notebook de Colab (.ipynb) que está en este repositorio, ejecuta sus celdas
# y muestra los gráficos y textos de cada semana. Para actualizarla basta con subir el notebook nuevo.
# =====================================================================================
import glob, json, re, io, contextlib
import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(page_title="Ecuador en datos · Dashboard macroeconómico", layout="wide", initial_sidebar_state="expanded")

ARCHIVO = "Base_Dashboard_Macro_Ecuador.xlsx"
COLAB_URL = ""          # pegar aquí el enlace de Colab (como lector) para que aparezca en "Metodología"
APP_URL = ""            # pegar aquí el enlace de esta página (…streamlit.app) para la forma de citar
ACTUALIZACION = "octubre de 2026"
CREDITOS = "Melany Gallo · Valentina Espinoza"

# Paleta: tinta cálida, marfil, terracota, azafrán y verde petróleo
TINTA, TINTA2, MARFIL, PAPEL = "#16120f", "#231c17", "#f4eee4", "#fbf8f3"
TERRA, AZAFRAN, PETROLEO, SALVIA, PIEDRA = "#c4532f", "#e3a72f", "#1e6b6f", "#8fa88b", "#8a8178"
COLORES = {"ECU": AZAFRAN, "COL": "#e07a5f", "PER": "#5fb3b3", "CHL": "#a3b18a", "MEX": "#c08bb8", "USA": "#cfc6b8",
           "KOR": "#8fa3d8", "CHN": "#d96c6c", "ARG": "#7fc8d8", "VEN": "#b8895a", "BRA": "#7fae6a", "WLD": "#9a9086"}
TITULOS = {1: "Cuentas nacionales y crecimiento", 2: "Mercado laboral", 3: "Crecimiento a largo plazo y convergencia",
           4: "IA, capital humano y productividad", 5: "Inflación", 6: "Tasas de interés, crédito y condiciones financieras",
           7: "Ciclo económico y recesiones del Ecuador", 9: "Choques macroeconómicos", 10: "Política fiscal",
           11: "Tasas de interés y riesgo país", 12: "Sector externo y dolarización",
           13: "Vulnerabilidad externa, crisis e inteligencia artificial"}

FUENTES_CSS = "https://fonts.googleapis.com/css2?family=Fraunces:opsz,wght@9..144,500;9..144,700;9..144,900&family=Manrope:wght@400;500;600;700;800&display=swap"

# ------------------------------------------------------------------ estilo
st.markdown(f"""
<style>
@import url('{FUENTES_CSS}');
html, body, [class*="css"], .stMarkdown, button, input, select, textarea {{ font-family: 'Manrope', sans-serif; }}
.stApp {{ background: {PAPEL}; }}
.block-container {{ padding-top: 1.1rem; max-width: 1380px; }}
h1, h2, h3, h4 {{ font-family: 'Fraunces', serif; color: {TINTA}; letter-spacing: -.015em; }}
/* menú lateral */
section[data-testid="stSidebar"] {{ background: {TINTA}; border-right: 1px solid #2e2620; }}
section[data-testid="stSidebar"] * {{ color: #d9cfc1 !important; }}
section[data-testid="stSidebar"] .marca {{ font-family: 'Fraunces', serif; font-size: 2rem; line-height: 1; color: {MARFIL} !important; font-weight: 900; }}
section[data-testid="stSidebar"] .marca em {{ color: {AZAFRAN} !important; font-style: italic; font-weight: 500; }}
section[data-testid="stSidebar"] .sub {{ font-size: .7rem; letter-spacing: .2em; text-transform: uppercase; color: #8a7f72 !important; }}
section[data-testid="stSidebar"] label[data-baseweb="radio"] > div:first-child {{ display: none; }}
section[data-testid="stSidebar"] label[data-baseweb="radio"] {{ padding: 9px 12px; border-radius: 6px; margin: 1px 0; border-left: 2px solid transparent;
        transition: background .2s, border-color .2s; width: 100%; }}
section[data-testid="stSidebar"] label[data-baseweb="radio"]:hover {{ background: {TINTA2}; }}
section[data-testid="stSidebar"] label[data-baseweb="radio"]:has(input:checked) {{ background: {TINTA2}; border-left-color: {AZAFRAN}; }}
section[data-testid="stSidebar"] label[data-baseweb="radio"]:has(input:checked) p {{ color: {MARFIL} !important; font-weight: 700; }}
/* botones */
.stButton > button {{ border: 1px solid {TINTA}; background: transparent; color: {TINTA}; border-radius: 999px; font-weight: 700;
        transition: all .25s; }}
.stButton > button:hover {{ background: {TINTA}; color: {MARFIL}; border-color: {TINTA}; transform: translateY(-1px); }}
.stButton > button p {{ font-size: .88rem; }}
/* encabezado de sección */
.banda {{ background: {TINTA}; color: {MARFIL}; border-radius: 4px; padding: 34px 40px 30px; margin-bottom: 26px; position: relative; overflow: hidden; }}
.banda:before {{ content: ""; position: absolute; inset: 0; background:
        radial-gradient(600px 220px at 92% 0%, rgba(196,83,47,.35), transparent 70%),
        radial-gradient(500px 200px at 70% 120%, rgba(30,107,111,.45), transparent 70%); }}
.banda > * {{ position: relative; }}
.banda .eti {{ font-size: .72rem; letter-spacing: .22em; text-transform: uppercase; color: {AZAFRAN}; font-weight: 800; }}
.banda h2 {{ font-family: 'Fraunces', serif; color: {MARFIL}; font-size: 2.4rem; font-weight: 900; margin: 8px 0 8px; line-height: 1.05; }}
.banda p {{ color: #cbbfae; font-size: 1.02rem; max-width: 820px; margin: 0; line-height: 1.6; }}
.banda .num {{ font-family: 'Fraunces', serif; font-size: 5.4rem; line-height: .85; color: transparent; -webkit-text-stroke: 1.5px {AZAFRAN};
        font-weight: 900; float: left; margin-right: 26px; }}
/* títulos de bloque */
.rotulo {{ font-size: .72rem; letter-spacing: .22em; text-transform: uppercase; color: {TERRA}; font-weight: 800; margin: 22px 0 4px; }}
.titulo {{ font-family: 'Fraunces', serif; font-size: 2rem; color: {TINTA}; font-weight: 900; margin: 0 0 16px; line-height: 1.1; }}
/* tarjetas de datos */
.dato {{ background: white; border: 1px solid #e8e0d4; border-radius: 4px; padding: 22px 22px 18px; min-height: 190px;
        transition: transform .25s, box-shadow .25s, border-color .25s; position: relative; }}
.dato:after {{ content: ""; position: absolute; left: 0; top: 0; height: 3px; width: 0; background: {TERRA}; transition: width .35s; }}
.dato:hover {{ transform: translateY(-4px); box-shadow: 0 18px 30px -18px rgba(22,18,15,.35); border-color: #d9cdbd; }}
.dato:hover:after {{ width: 100%; }}
.dato .big {{ font-family: 'Fraunces', serif; font-size: 2.3rem; font-weight: 900; color: {TINTA}; line-height: 1; }}
.dato .big span {{ color: {TERRA}; }}
.dato .tx {{ font-size: .9rem; color: #5b524a; margin-top: 12px; line-height: 1.5; }}
.dato .fu {{ font-size: .7rem; color: #a39a8f; margin-top: 12px; letter-spacing: .04em; text-transform: uppercase; }}
.semana {{ background: white; border: 1px solid #e8e0d4; border-radius: 4px; padding: 20px 22px; min-height: 200px;
        transition: transform .25s, box-shadow .25s; }}
.semana:hover {{ transform: translateY(-4px); box-shadow: 0 18px 30px -18px rgba(22,18,15,.35); }}
.semana .n {{ font-family: 'Fraunces', serif; font-size: 2.6rem; font-weight: 900; color: transparent; -webkit-text-stroke: 1.2px {TERRA}; line-height: 1; }}
.semana h4 {{ margin: 8px 0 8px; font-size: 1.08rem; color: {TINTA}; font-family: 'Fraunces', serif; }}
.semana p {{ font-size: .86rem; color: #6a6158; margin: 0; line-height: 1.5; }}
/* semana */
.pregunta {{ background: {TINTA}; color: {MARFIL}; border-radius: 4px; padding: 24px 26px; }}
.pregunta .k, .respuesta .k {{ font-size: .7rem; text-transform: uppercase; letter-spacing: .22em; font-weight: 800; }}
.pregunta .k {{ color: {AZAFRAN}; }}
.pregunta .t {{ font-family: 'Fraunces', serif; font-size: 1.5rem; line-height: 1.3; margin-top: 10px; }}
.respuesta {{ background: {MARFIL}; border-left: 4px solid {TERRA}; border-radius: 4px; padding: 24px 26px; }}
.respuesta .k {{ color: {TERRA}; }}
.respuesta .t {{ font-size: 1.02rem; color: #2c2520; margin-top: 10px; line-height: 1.6; }}
.lectura {{ border-left: 3px solid {AZAFRAN}; background: white; padding: 12px 16px; margin: 10px 0 8px; font-size: .97rem; color: #2c2520; }}
.stTabs [data-baseweb="tab-list"] {{ gap: 2px; border-bottom: 1px solid #e0d6c8; }}
.stTabs [data-baseweb="tab"] {{ background: transparent; padding: 10px 18px; font-weight: 700; color: #8a7f72; }}
.stTabs [aria-selected="true"] {{ color: {TINTA} !important; }}
.stTabs [data-baseweb="tab-highlight"] {{ background: {TERRA}; }}
/* explorador */
.stat {{ background: {TINTA}; border-radius: 4px; padding: 14px 16px; border-top: 2px solid {AZAFRAN}; }}
.stat .n {{ font-size: .68rem; color: #a3978a; text-transform: uppercase; letter-spacing: .12em; font-weight: 700; }}
.stat .v {{ font-family: 'Fraunces', serif; font-size: 1.6rem; color: {MARFIL}; font-weight: 700; margin-top: 4px; }}
.stat .a {{ font-size: .78rem; color: #a3978a; }}
/* cronología */
.linea {{ border-left: 2px solid #ddd2c3; margin-left: 40px; padding-left: 30px; position: relative; padding-bottom: 22px; }}
.linea:before {{ content: ""; position: absolute; left: -7px; top: 10px; width: 12px; height: 12px; border-radius: 50%; background: {TERRA};
        box-shadow: 0 0 0 4px {PAPEL}, 0 0 0 5px {TERRA}; }}
.linea .an {{ font-family: 'Fraunces', serif; font-size: 2rem; font-weight: 900; color: {TINTA}; }}
.linea .ch {{ display: inline-block; font-size: .7rem; font-weight: 800; padding: 4px 10px; border-radius: 999px; background: {MARFIL};
        color: {TERRA}; margin-left: 10px; vertical-align: middle; letter-spacing: .06em; text-transform: uppercase; }}
.linea .ca {{ background: white; border: 1px solid #e8e0d4; border-radius: 4px; padding: 16px 20px; margin-top: 8px; transition: box-shadow .25s; }}
.linea .ca:hover {{ box-shadow: 0 14px 26px -18px rgba(22,18,15,.4); }}
.linea .ca p {{ margin: 5px 0; font-size: .93rem; color: #3d352e; }}
.term {{ background: white; border: 1px solid #e8e0d4; border-radius: 4px; padding: 16px 20px; margin-bottom: 12px; transition: border-color .2s; }}
.term:hover {{ border-color: {TERRA}; }}
.term b {{ font-family: 'Fraunces', serif; color: {TINTA}; font-size: 1.1rem; }} .term p {{ margin: 6px 0 0; color: #5b524a; font-size: .93rem; line-height: 1.55; }}
.pie {{ border-top: 1px solid #e0d6c8; color: #8a7f72; padding: 18px 0 6px; margin-top: 40px; font-size: .82rem; }}
.pie b {{ color: {TINTA}; font-family: 'Fraunces', serif; }}
</style>""", unsafe_allow_html=True)


# ------------------------------------------------------------------ ejecutar el notebook
def leer_notebook():
    archivos = sorted(glob.glob("*.ipynb"))
    if not archivos:
        st.error("No se encontró el notebook (.ipynb) en el repositorio.")
        st.stop()
    with open(archivos[0], encoding="utf-8") as f:
        return f.read()


@st.cache_resource(show_spinner="Cargando los datos y los gráficos del dashboard…")
def construir(texto_nb):
    nb = json.loads(texto_nb)
    semanas, actual, ns, mostrados = [], None, {}, []
    original = go.Figure.show
    go.Figure.show = lambda self, *a, **k: mostrados.append(self)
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
                if actual is None:
                    raise
                actual["errores"].append(f"{type(e).__name__}: {e}")
            if actual is not None:
                actual["figs"] += mostrados[antes:]
    finally:
        go.Figure.show = original
    return semanas, ns


@st.cache_data
def cronologia():
    try:
        c = pd.read_excel(ARCHIVO, sheet_name="S9_Tabla_Choques", header=4).dropna(subset=["Año de mayor impacto"])
        return c
    except Exception:
        return pd.DataFrame()


def partes(texto):
    t = texto.strip()
    preg = re.search(r"\*\*Pregunta:?\*\*:?\s*(.+?)(?=\n\s*\n|\*\*Lectura|\Z)", t, re.S)
    resp = re.search(r"\*\*Respuesta:?\*\*:?\s*(.+)", t, re.S)
    lect = re.search(r"\*\*Lectura[^*]*\*\*:?\s*(.+?)(?=\*\*Respuesta|\Z)", t, re.S)
    vin = [re.sub(r"^\s*[-*]\s*", "", l).strip() for l in (lect.group(1).splitlines() if lect else []) if l.strip().startswith(("-", "*"))]
    md = lambda s: re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", s.strip()) if s else ""
    return md(preg.group(1) if preg else ""), [md(v) for v in vin], md(resp.group(1) if resp else "")


SEMANAS, NS = construir(leer_notebook())
anual = NS["anual"]
NOMBRES = {**{"WLD": "Mundo"}, **NS.get("NOMBRES", {})}
RECESIONES = NS.get("RECESIONES", [])
NUMS = [s["n"] for s in SEMANAS]


def num(v, d=1):
    return f"{v:,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def serie_ecu(codigo, iso="ECU"):
    d = anual[(anual["Código"] == codigo) & (anual["ISO3"] == iso)].dropna(subset=["Valor"])
    return d.drop_duplicates("Año").set_index("Año")["Valor"].sort_index()


# ------------------------------------------------------------------ navegación
PAGINAS = ["Inicio", "Dashboard por semanas", "Explorador de indicadores", "Comparador de países",
           "Ecuador en cifras", "Cronología de choques", "Glosario", "Metodología"]
st.session_state.setdefault("pagina", PAGINAS[0])
st.session_state.setdefault("semana", NUMS[0] if NUMS else 1)


def ir(pagina, semana=None):
    st.session_state.pagina = pagina
    if semana is not None:
        st.session_state.semana = semana


with st.sidebar:
    st.markdown("<div class='marca'>Ecuador<br><em>en datos</em></div><div class='sub' style='margin-top:10px'>Dashboard macroeconómico</div>",
                unsafe_allow_html=True)
    st.write("")
    pagina = st.radio("Secciones", PAGINAS, key="pagina", label_visibility="collapsed")
    st.markdown("---")
    st.markdown(f"<div class='sub'>Elaborado por</div><div style='margin-top:6px;font-weight:600'>{CREDITOS}</div>", unsafe_allow_html=True)


def banda(eti, titulo, texto="", numero=None):
    n = f"<div class='num'>{numero:02d}</div>" if numero is not None else ""
    st.markdown(f"<div class='banda'>{n}<div class='eti'>{eti}</div><h2>{titulo}</h2>{f'<p>{texto}</p>' if texto else ''}"
                "<div style='clear:both'></div></div>", unsafe_allow_html=True)


def pie():
    st.markdown(f"<div class='pie'><b>Ecuador en datos</b> · Dashboard macroeconómico · {CREDITOS}<br>"
                f"Fuentes: Banco Mundial, FMI, Banco Central del Ecuador, INEC, FRED, EIA, BCRP, BIS y Bruegel. Datos actualizados a {ACTUALIZACION}.</div>",
                unsafe_allow_html=True)


def estilo_pagina(fig):
    """Mismo gráfico de Colab (datos, colores, títulos y notas iguales); solo cambian el fondo y la tipografía."""
    f = go.Figure(fig)
    f.update_layout(paper_bgcolor=PAPEL, plot_bgcolor=PAPEL, font_family="Manrope, Arial, sans-serif",
                    title_font_family="Fraunces, Georgia, serif", hoverlabel_font_family="Manrope, Arial, sans-serif")
    return f


def tema_oscuro(fig, alto=470):
    fig.update_layout(template="plotly_dark", paper_bgcolor=TINTA, plot_bgcolor=TINTA, height=alto,
                      font=dict(family="Manrope, Arial", color="#d9cfc1"), separators=",.", hovermode="x unified",
                      legend=dict(orientation="h", y=-0.14, bgcolor="rgba(0,0,0,0)"),
                      margin=dict(l=60, r=24, t=30, b=50), hoverlabel=dict(bgcolor=TINTA2, bordercolor=AZAFRAN))
    fig.update_xaxes(gridcolor="#2e2620", linecolor="#3a3029", showgrid=False)
    fig.update_yaxes(gridcolor="#2e2620", zerolinecolor="#4a3e35")
    return fig


# ================================================================== INICIO
def portada():
    """Portada animada: indicadores que corren, cifras que cuentan y la historia del crecimiento que se dibuja."""
    KPI = [("NY.GDP.MKTP.KD.ZG", "Crecimiento del PIB", "%", 1, 1), ("FP.CPI.TOTL.ZG", "Inflación", "%", -1, 1),
           ("INEC.DESEMP", "Desempleo", "%", -1, 1), ("BN.CAB.XOKA.GD.ZS", "Cuenta corriente", "% PIB", 1, 1),
           ("IMF.GGXWDG_NGDP", "Deuda pública", "% PIB", -1, 1), ("FI.RES.TOTL.MO", "Reservas", "meses", 1, 1)]
    k = []
    for cod, nom, uni, bueno, dec in KPI:
        s = serie_ecu(cod)
        if len(s) > 1:
            k.append(dict(n=nom, u=uni, v=float(s.iloc[-1]), dv=float(s.iloc[-1] - s.iloc[-2]), a=int(s.index[-1]), b=bueno, d=dec))
    if "embi_anual" in NS:
        e = NS["embi_anual"]["ECU"].dropna()
        e = e[e.index <= 2025]
        k.append(dict(n="Riesgo país", u="pb", v=float(e.iloc[-1]), dv=float(e.iloc[-1] - e.iloc[-2]), a=int(e.index[-1]), b=-1, d=0))
    g = serie_ecu("NY.GDP.MKTP.KD.ZG").loc[1961:]
    pts = [[int(a), round(float(v), 2)] for a, v in g.items()]
    html = (PORTADA.replace("__KPI__", json.dumps(k, ensure_ascii=False)).replace("__PTS__", json.dumps(pts))
            .replace("__FUENTES__", FUENTES_CSS).replace("__ACT__", ACTUALIZACION))
    for nombre, valor in dict(TINTA=TINTA, TINTA2=TINTA2, MARFIL=MARFIL, TERRA=TERRA, AZAFRAN=AZAFRAN, PETROLEO=PETROLEO).items():
        html = html.replace(f"__{nombre}__", valor)
    components.html(html, height=740, scrolling=False)


PORTADA = """<!doctype html><html><head><meta charset="utf-8"><link href="__FUENTES__" rel="stylesheet">
<style>
*{box-sizing:border-box;margin:0;padding:0}
body{background:__TINTA__;color:__MARFIL__;font-family:Manrope,sans-serif;overflow:hidden;border-radius:4px}
.cinta{border-bottom:1px solid #3a3029;white-space:nowrap;overflow:hidden;font-size:13px;padding:10px 0;color:#cbbfae}
.cinta .mov{display:inline-block;animation:corre 38s linear infinite}
.cinta span{margin:0 26px}.cinta b{color:__MARFIL__;font-weight:700;margin-left:6px}.up{color:#7fc28a}.dn{color:#e8836a}
@keyframes corre{from{transform:translateX(0)}to{transform:translateX(-50%)}}
.fondo{position:absolute;inset:0;background:radial-gradient(700px 300px at 88% 10%,rgba(196,83,47,.38),transparent 70%),
radial-gradient(600px 260px at 10% 110%,rgba(30,107,111,.5),transparent 70%);pointer-events:none}
.cuerpo{position:relative;padding:38px 46px 0}
.eti{font-size:12px;letter-spacing:.24em;text-transform:uppercase;color:__AZAFRAN__;font-weight:800;opacity:0;animation:sube .8s .1s forwards}
h1{font-family:Fraunces,serif;font-weight:900;font-size:64px;line-height:.98;margin:14px 0 16px;letter-spacing:-.02em;opacity:0;animation:sube .9s .25s forwards}
h1 em{font-style:italic;font-weight:500;color:__AZAFRAN__}
p.lead{max-width:640px;color:#cbbfae;font-size:17px;line-height:1.6;opacity:0;animation:sube .9s .45s forwards}
@keyframes sube{from{opacity:0;transform:translateY(18px)}to{opacity:1;transform:none}}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(118px,1fr));gap:0;margin-top:30px;border-top:1px solid #3a3029}
.kpi{padding:16px 14px 4px 0;border-right:1px solid #3a3029;padding-left:14px}.kpi:first-child{padding-left:0}.kpi:last-child{border-right:0}
.kpi .n{font-size:11px;letter-spacing:.14em;text-transform:uppercase;color:#a3978a;font-weight:700}
.kpi .v{font-family:Fraunces,serif;font-size:36px;font-weight:700;margin:6px 0 2px}.kpi .v small{font-family:Manrope;font-size:13px;color:#a3978a;margin-left:4px;font-weight:600}
.kpi .d{font-size:12px;font-weight:700}
.graf{position:absolute;left:0;right:0;bottom:0;height:190px}
.graf svg{width:100%;height:100%}
.linea{fill:none;stroke:__AZAFRAN__;stroke-width:2.2;stroke-dasharray:4000;stroke-dashoffset:4000;animation:dibuja 3.2s .6s ease-out forwards}
.area{opacity:0;animation:aparece 1.5s 2.4s forwards}
@keyframes dibuja{to{stroke-dashoffset:0}}@keyframes aparece{to{opacity:1}}
.tip{position:absolute;pointer-events:none;background:__TINTA2__;border:1px solid __AZAFRAN__;color:__MARFIL__;font-size:12px;padding:6px 9px;border-radius:3px;opacity:0;transition:opacity .15s;white-space:nowrap}
.leyenda{position:absolute;right:46px;bottom:166px;font-size:11px;color:#a3978a;letter-spacing:.08em;text-transform:uppercase}
.leyenda i{display:inline-block;width:10px;height:10px;background:rgba(196,83,47,.55);margin:0 5px 0 14px;vertical-align:-1px}
</style></head><body>
<div class="fondo"></div>
<div class="cinta"><div class="mov" id="mov"></div></div>
<div class="cuerpo">
 <div class="eti">Dashboard macroeconómico · 1960–2025 · Datos a __ACT__</div>
 <h1>La economía del Ecuador,<br><em>en datos.</em></h1>
 <p class="lead">Una economía pequeña, dolarizada y dependiente del petróleo. Cómo crece, cómo se ajusta a los choques externos y qué tan
 preparada está para la inteligencia artificial, frente a sus vecinos y al mundo.</p>
 <div class="kpis" id="kpis"></div>
</div>
<div class="leyenda">Crecimiento del PIB real, % anual<i></i>Recesión</div>
<div class="graf" id="graf"></div><div class="tip" id="tip"></div>
<script>
const K=__KPI__, P=__PTS__;
const f=(v,d)=>v.toLocaleString('es-ES',{minimumFractionDigits:d,maximumFractionDigits:d,useGrouping:true});
let cinta="";for(const k of K){const up=k.dv>=0,bien=k.dv*k.b>0;cinta+=`<span>${k.n} ${k.a}<b>${f(k.v,k.d)} ${k.u}</b> <span class="${bien?'up':'dn'}" style="margin:0">${up?'▲':'▼'} ${f(Math.abs(k.dv),k.d)}</span></span>`;}
document.getElementById("mov").innerHTML=cinta+cinta+cinta+cinta;
const kp=document.getElementById("kpis");
for(const k of K){const bien=k.dv*k.b>0;kp.insertAdjacentHTML("beforeend",`<div class="kpi"><div class="n">${k.n} · ${k.a}</div>
<div class="v"><span data-v="${k.v}" data-d="${k.d}">0</span><small>${k.u}</small></div>
<div class="d ${bien?'up':'dn'}">${k.dv>=0?'▲':'▼'} ${f(Math.abs(k.dv),k.d)} frente a ${k.a-1}</div></div>`);}
document.querySelectorAll("[data-v]").forEach(el=>{const v=+el.dataset.v,d=+el.dataset.d,t0=performance.now(),T=1600;
 const paso=t=>{const x=Math.min(1,(t-t0)/T),e=1-Math.pow(1-x,3);el.textContent=f(v*e,d);if(x<1)requestAnimationFrame(paso);};
 setTimeout(()=>requestAnimationFrame(paso),500);});
// gráfico del crecimiento
const W=1200,H=190,pad=10,ys=P.map(p=>p[1]),mn=Math.min(...ys,-8),mx=Math.max(...ys,15);
const X=i=>pad+i*(W-2*pad)/(P.length-1),Y=v=>H-12-(v-mn)/(mx-mn)*(H-40);
let rec="",d="",a="";P.forEach((p,i)=>{d+=(i?"L":"M")+X(i).toFixed(1)+" "+Y(p[1]).toFixed(1);
 if(p[1]<0)rec+=`<rect x="${(X(i)-4.5).toFixed(1)}" y="20" width="9" height="${H-32}" fill="rgba(196,83,47,.38)"/>`;});
a=d+`L${X(P.length-1)} ${Y(mn)} L${X(0)} ${Y(mn)}Z`;
document.getElementById("graf").innerHTML=`<svg viewBox="0 0 ${W} ${H}" preserveAspectRatio="none">
<defs><linearGradient id="gr" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="__AZAFRAN__" stop-opacity=".28"/><stop offset="1" stop-color="__AZAFRAN__" stop-opacity="0"/></linearGradient></defs>
${rec}<line x1="0" x2="${W}" y1="${Y(0)}" y2="${Y(0)}" stroke="#4a3e35" stroke-dasharray="3 4"/>
<path class="area" d="${a}" fill="url(#gr)"/><path class="linea" d="${d}" vector-effect="non-scaling-stroke"/>
<line id="guia" x1="0" x2="0" y1="14" y2="${H}" stroke="#cbbfae" stroke-width="1" opacity="0" vector-effect="non-scaling-stroke"/></svg>`;
const g=document.getElementById("graf"),tip=document.getElementById("tip"),guia=document.getElementById("guia");
g.addEventListener("mousemove",ev=>{const r=g.getBoundingClientRect(),fx=(ev.clientX-r.left)/r.width*W;
 const i=Math.max(0,Math.min(P.length-1,Math.round((fx-pad)/((W-2*pad)/(P.length-1)))));
 guia.setAttribute("x1",X(i));guia.setAttribute("x2",X(i));guia.setAttribute("opacity",.6);
 tip.innerHTML=`<b>${P[i][0]}</b> · PIB ${P[i][1]>=0?'+':''}${f(P[i][1],1)} %`;tip.style.opacity=1;
 tip.style.left=Math.min(r.width-150,ev.clientX-r.left+12)+"px";tip.style.top=(window.innerHeight-H+Y(P[i][1])-36)+"px";});
g.addEventListener("mouseleave",()=>{tip.style.opacity=0;guia.setAttribute("opacity",0);});
</script></body></html>"""

if pagina == PAGINAS[0]:
    portada()

    # -------- ocho cifras
    st.markdown("<div class='rotulo'>Datos de interés</div><div class='titulo'>Ocho cifras para entender al Ecuador</div>", unsafe_allow_html=True)
    datos = []

    def agrega(f):
        try:
            datos.append(f())
        except Exception:
            pass

    def d1():
        p = anual[(anual["Código"] == "NY.GDP.PCAP.PP.KD") & anual["ISO3"].isin(["ECU", "COL", "PER", "CHL", "MEX"])].dropna(subset=["Valor"])
        a = int(p[p["ISO3"] == "ECU"]["Año"].max()); p = p[p["Año"] == a].drop_duplicates("ISO3").set_index("ISO3")["Valor"]
        pos = int(p.rank(ascending=False)["ECU"])
        return (f"<span>$</span>{num(p['ECU'], 0)}", f"PIB per cápita PPA en {a}: puesto {pos} de {len(p)} frente a Colombia, Perú, Chile y México.", "Banco Mundial")

    def d2():
        s = serie_ecu("FP.CPI.TOTL.ZG")
        return (f"{num(s.loc[1990:1999].mean(), 0)}<span>%</span> a {num(s.loc[2003:].mean(), 1)}<span>%</span>",
                f"Inflación promedio de los noventa frente a la de 2003–{int(s.index[-1])}, después de la dolarización.", "Banco Mundial")

    def d3():
        c, cr, de = serie_ecu("BCE.EXP_CAMARON"), serie_ecu("BCE.EXP_CRUDO"), serie_ecu("BCE.EXP_DERIV")
        a = int(c.index[-1]); pe = cr[a] + de.get(a, 0)
        return (f"{num(c[a] / 1000, 1)}<span> mil M</span>",
                f"dólares exportó el camarón en {a}, más que el petróleo ({num(pe / 1000, 1)} mil millones).", "Banco Central del Ecuador")

    def d4():
        t, cr, de = serie_ecu("BCE.EXP_TOTAL"), serie_ecu("BCE.EXP_CRUDO"), serie_ecu("BCE.EXP_DERIV")
        w = ((cr + de.reindex(cr.index).fillna(0)) / t * 100).dropna()
        return (f"{num(w[2008], 0)}<span>%</span> a {num(w.iloc[-1], 0)}<span>%</span>",
                f"Peso del petróleo en las exportaciones de bienes, de 2008 a {int(w.index[-1])}.", "Banco Central del Ecuador")

    def d5():
        r, m = serie_ecu("BX.TRF.PWKR.DT.GD.ZS"), serie_ecu("BX.TRF.PWKR.CD.DT")
        a = int(r.index[-1])
        return (f"{num(r[a])}<span>%</span>", f"del PIB llegó en remesas en {a}: unos {num(m[a] / 1000, 1)} mil millones de dólares enviados por migrantes.", "Banco Mundial")

    def d6():
        e = NS["tm"]["EMBI_ECU"].dropna()
        return (f"{num(e.max(), 0)}<span> pb</span>", f"Récord del riesgo país ({e.idxmax():%m-%Y}). Cada 100 puntos equivalen a 1 punto de interés adicional frente a EE.UU.", "BCRP · EMBIG")

    def d7():
        s = serie_ecu("IT.NET.USER.ZS")
        return (f"{num(s[2014], 0)}<span>%</span> a {num(s.iloc[-1], 0)}<span>%</span>", f"Personas que usan Internet, de 2014 a {int(s.index[-1])}.", "Banco Mundial")

    def d8():
        ad, de = serie_ecu("INEC.EMP_ADEC"), serie_ecu("INEC.DESEMP")
        a = int(ad.index[-1])
        return (f"{num(ad[a], 0)}<span> de 100</span>", f"trabajadores tienen empleo adecuado ({a}), aunque el desempleo es solo {num(de[a])} %.", "INEC")

    for f in (d1, d2, d3, d4, d5, d6, d7, d8):
        agrega(f)
    for i in range(0, len(datos), 4):
        for c, (big, tx, fu) in zip(st.columns(4), datos[i:i + 4]):
            c.markdown(f"<div class='dato'><div class='big'>{big}</div><div class='tx'>{tx}</div><div class='fu'>{fu}</div></div>",
                       unsafe_allow_html=True)
        st.write("")

    # -------- semanas
    st.markdown("<div class='rotulo'>El dashboard</div><div class='titulo'>Doce preguntas sobre la economía ecuatoriana</div>",
                unsafe_allow_html=True)
    for i in range(0, len(SEMANAS), 4):
        for c, s in zip(st.columns(4), SEMANAS[i:i + 4]):
            preg, _, _ = partes(s["texto"])
            with c:
                st.markdown(f"<div class='semana'><div class='n'>{s['n']:02d}</div><h4>{s['titulo']}</h4>"
                            f"<p>{preg or 'Gráficos de la semana.'}</p></div>", unsafe_allow_html=True)
                st.button("Abrir", key=f"b{s['n']}", on_click=ir, args=(PAGINAS[1], s["n"]), use_container_width=True)
        st.write("")

    # -------- más secciones
    st.write("")
    banda("Para seguir explorando", "Más allá del dashboard",
          "Consulte cualquier indicador de la base, compare países, revise las cifras clave del Ecuador, recorra los grandes choques "
          "desde 1973 o repase los conceptos en el glosario.")
    for c, p in zip(st.columns(6), PAGINAS[2:]):
        c.button(p, on_click=ir, args=(p,), use_container_width=True)
    pie()

# ================================================================== DASHBOARD POR SEMANAS
elif pagina == PAGINAS[1]:
    if st.session_state.semana not in NUMS:
        st.session_state.semana = NUMS[0]
    c1, _ = st.columns([2, 3])
    c1.selectbox("Semana", NUMS, key="semana", format_func=lambda n: f"Semana {n} · {TITULOS.get(n, '')}")
    s = SEMANAS[NUMS.index(st.session_state.semana)]
    i = NUMS.index(s["n"])
    banda(f"Semana {s['n']}", s["titulo"], numero=s["n"])
    preg, vinetas, resp = partes(s["texto"])
    if preg or resp:
        a, b = st.columns([2, 3])
        a.markdown(f"<div class='pregunta'><div class='k'>Pregunta</div><div class='t'>{preg}</div></div>", unsafe_allow_html=True)
        b.markdown(f"<div class='respuesta'><div class='k'>Respuesta</div><div class='t'>{resp}</div></div>", unsafe_allow_html=True)
        st.write("")
    if s["figs"]:
        for k, (tab, fig) in enumerate(zip(st.tabs([f"Gráfico {s['n']}.{k}" for k in range(1, len(s["figs"]) + 1)]), s["figs"]), 1):
            with tab:
                for v in [v for v in vinetas if re.search(rf"Gráficos?\s+[^)]*\b{s['n']}\.{k}\b", v)]:
                    limpio = re.sub(r"\s*\(Gráfico[^)]*\)", "", v)
                    st.markdown(f"<div class='lectura'>{limpio}</div>", unsafe_allow_html=True)
                st.plotly_chart(estilo_pagina(fig), use_container_width=True, theme=None)
    else:
        st.info("Esta semana todavía no tiene gráficos.")
    if vinetas:
        with st.expander("Lectura completa de los gráficos"):
            st.markdown("\n".join(f"- {v}" for v in vinetas), unsafe_allow_html=True)
    if s["errores"]:
        with st.expander("Avisos al ejecutar el código de esta semana"):
            for e in s["errores"]:
                st.code(e)
    a, _, b = st.columns([1, 2, 1])
    if i > 0:
        a.button(f"Semana {NUMS[i - 1]}", on_click=ir, args=(PAGINAS[1], NUMS[i - 1]), use_container_width=True)
    if i < len(NUMS) - 1:
        b.button(f"Semana {NUMS[i + 1]}", on_click=ir, args=(PAGINAS[1], NUMS[i + 1]), use_container_width=True)
    pie()

# ================================================================== EXPLORADOR
elif pagina == PAGINAS[2]:
    banda("Explorador", "Cualquier indicador, cualquier país",
          "Elija el indicador, los países y el período. Puede ver el nivel, la variación anual o un índice con base 100.")
    orden = lambda h: int(re.match(r"S(\d+)", h).group(1)) if re.match(r"S(\d+)", h) else 99
    cat = (anual.dropna(subset=["Valor"]).assign(o=anual["Hoja"].map(orden)).sort_values(["o", "Indicador"]).drop_duplicates("Código"))
    etiqueta = {r["Código"]: f"{r['Indicador']} · {r['Unidad']}" for _, r in cat.iterrows()}
    c1, c2 = st.columns([3, 2])
    cod = c1.selectbox("Indicador", list(etiqueta), format_func=etiqueta.get,
                       index=list(etiqueta).index("NY.GDP.MKTP.KD.ZG") if "NY.GDP.MKTP.KD.ZG" in etiqueta else 0)
    d = anual[anual["Código"] == cod].dropna(subset=["Valor"]).drop_duplicates(["ISO3", "Año"])
    disp = sorted(d["ISO3"].unique(), key=lambda x: (x != "ECU", NOMBRES.get(x, x)))
    paises = c2.multiselect("Países", disp, default=[p for p in ["ECU", "COL", "PER", "CHL"] if p in disp] or disp[:1],
                            format_func=lambda x: NOMBRES.get(x, x))
    a0, a1 = int(d["Año"].min()), int(d["Año"].max())
    c3, c4, c5, c6 = st.columns([3, 2, 1, 1])
    rango = c3.slider("Período", a0, a1, (max(a0, 1990), a1)) if a1 > a0 else (a0, a1)
    vista = c4.radio("Mostrar", ["Nivel", "Variación anual (%)", "Índice (inicio = 100)"], horizontal=True)
    tipo = c5.radio("Gráfico", ["Líneas", "Barras"])
    log = c6.toggle("Escala log")
    rec = c6.toggle("Recesiones", value=True)

    tabla = d[d["ISO3"].isin(paises)].pivot_table(index="Año", columns="ISO3", values="Valor").sort_index()
    if vista.startswith("Variación"):
        tabla = tabla.pct_change(fill_method=None) * 100
    tabla = tabla.loc[rango[0]:rango[1]]
    if vista.startswith("Índice"):
        tabla = tabla / tabla.apply(lambda c: c.dropna().iloc[0] if c.notna().any() else np.nan) * 100
    if "ECU" in tabla and tabla["ECU"].notna().any():
        e = tabla["ECU"].dropna()
        est = [("Ecuador · último", num(e.iloc[-1], 2), int(e.index[-1])), ("Mínimo", num(e.min(), 2), int(e.idxmin())),
               ("Máximo", num(e.max(), 2), int(e.idxmax())), ("Promedio", num(e.mean(), 2), f"{int(e.index[0])}–{int(e.index[-1])}")]
        if len(e) > 5:
            ch = e.iloc[-1] - e.iloc[-6]
            est.append(("Cambio en 5 años", f"{'+' if ch >= 0 else ''}{num(ch, 2)}", f"frente a {int(e.index[-6])}"))
        for c, (n, v, a) in zip(st.columns(len(est)), est):
            c.markdown(f"<div class='stat'><div class='n'>{n}</div><div class='v'>{v}</div><div class='a'>{a}</div></div>", unsafe_allow_html=True)
        st.write("")
    fig = go.Figure()
    for iso in tabla.columns:
        s = tabla[iso].dropna()
        kw = dict(x=s.index, y=s.values, name=NOMBRES.get(iso, iso), hovertemplate=f"{NOMBRES.get(iso, iso)}: %{{y:,.2f}}<extra></extra>")
        if tipo == "Líneas":
            fig.add_trace(go.Scatter(mode="lines", line=dict(color=COLORES.get(iso, "#9a9086"), width=3.6 if iso == "ECU" else 1.7), **kw))
        else:
            fig.add_trace(go.Bar(marker_color=COLORES.get(iso, "#9a9086"), **kw))
    if rec:
        for a in RECESIONES:
            if rango[0] <= a <= rango[1]:
                fig.add_vrect(x0=a - .5, x1=a + .5, fillcolor=TERRA, opacity=.22, line_width=0, layer="below")
    tema_oscuro(fig).update_layout(barmode="group", yaxis_type="log" if log else "linear")
    st.plotly_chart(fig, use_container_width=True, theme=None)
    info = cat[cat["Código"] == cod].iloc[0]
    st.caption(f"Fuente: {info['Fuente']} · Código: {cod}" + (" · Franjas: años de recesión en Ecuador (PIB real < 0)" if rec else ""))
    with st.expander("Ver la tabla de datos"):
        st.dataframe(tabla.rename(columns=NOMBRES).round(2), use_container_width=True)
    pie()

# ================================================================== COMPARADOR
elif pagina == PAGINAS[3]:
    banda("Comparador", "¿Dónde está el Ecuador frente a los demás?", "Elija un indicador y un año para ver la posición de cada país.")
    cnt = anual.dropna(subset=["Valor"]).groupby("Código")["ISO3"].nunique()
    cat = anual[anual["Código"].isin(cnt[cnt >= 3].index)].drop_duplicates("Código").sort_values("Indicador")
    etiqueta = {r["Código"]: f"{r['Indicador']} · {r['Unidad']}" for _, r in cat.iterrows()}
    c1, c2 = st.columns([3, 1])
    cod = c1.selectbox("Indicador", list(etiqueta), format_func=etiqueta.get,
                       index=list(etiqueta).index("NY.GDP.PCAP.PP.KD") if "NY.GDP.PCAP.PP.KD" in etiqueta else 0)
    d = anual[anual["Código"] == cod].dropna(subset=["Valor"]).drop_duplicates(["ISO3", "Año"])
    anios = sorted(d["Año"].unique())
    anio = c2.selectbox("Año", anios[::-1])
    v = d[d["Año"] == anio].set_index("ISO3")["Valor"].sort_values()
    fig = go.Figure(go.Bar(x=v.values, y=[NOMBRES.get(i, i) for i in v.index], orientation="h",
                           marker_color=[AZAFRAN if i == "ECU" else "#4a3e35" for i in v.index],
                           text=[num(x, 1) for x in v.values], textposition="outside", cliponaxis=False,
                           hovertemplate="%{y}: %{x:,.2f}<extra></extra>"))
    tema_oscuro(fig, alto=120 + 44 * len(v)).update_layout(hovermode="closest", margin=dict(l=120, r=60, t=20, b=40))
    st.plotly_chart(fig, use_container_width=True, theme=None)
    if "ECU" in v.index:
        pos = int(v.rank(ascending=False)["ECU"])
        st.markdown(f"<div class='lectura'>En {anio}, Ecuador registra <b>{num(v['ECU'], 2)}</b> y ocupa el puesto <b>{pos} de {len(v)}</b> "
                    f"(de mayor a menor). El promedio de los demás países es {num(v.drop('ECU').mean(), 2)}.</div>", unsafe_allow_html=True)
    pie()

# ================================================================== ECUADOR EN CIFRAS
elif pagina == PAGINAS[4]:
    banda("Ficha de país", "Ecuador en cifras", "Las cifras clave por tema: último valor, el de hace diez años y la tendencia.")
    TEMAS = {"Producción": ["NY.GDP.MKTP.KD.ZG", "NY.GDP.PCAP.PP.KD", "NE.GDI.FTOT.ZS", "NV.AGR.TOTL.ZS", "NV.IND.MANF.ZS", "NV.SRV.TOTL.ZS"],
             "Empleo": ["INEC.DESEMP", "INEC.EMP_ADEC", "INEC.SUBEMP", "INEC.INFORMAL", "SL.EMP.VULN.ZS"],
             "Precios y finanzas": ["FP.CPI.TOTL.ZG", "FR.INR.LEND", "FR.INR.RINR", "FD.AST.PRVT.GD.ZS"],
             "Sector público": ["IMF.GGXWDG_NGDP", "IMF.GGR_NGDP", "IMF.GGX_NGDP", "BCE.SPNF_RES", "BCE.SPNF_ING_PETRO"],
             "Sector externo": ["BN.CAB.XOKA.GD.ZS", "BX.TRF.PWKR.DT.GD.ZS", "BX.KLT.DINV.WD.GD.ZS", "FI.RES.TOTL.MO", "BCE.EXP_TOTAL", "BCE.EXP_CAMARON"],
             "Tecnología y capital humano": ["IT.NET.USER.ZS", "IT.NET.BBND.P2", "SE.TER.ENRR", "SL.GDP.PCAP.EM.KD", "IMF.AI_PI"]}
    for tab, (tema, cods) in zip(st.tabs(list(TEMAS)), TEMAS.items()):
        with tab:
            filas = []
            for cod in cods:
                s = serie_ecu(cod)
                if s.empty:
                    continue
                info = anual[anual["Código"] == cod].iloc[0]
                a = int(s.index[-1])
                filas.append({"Indicador": info["Indicador"], "Unidad": info["Unidad"], "Año": str(a), "Último valor": round(s.iloc[-1], 2),
                              "Hace 10 años": round(s.get(a - 10, np.nan), 2), "Tendencia (últimos 25 años)": s.loc[a - 25:].round(2).tolist()})
            st.dataframe(pd.DataFrame(filas), use_container_width=True, hide_index=True,
                         column_config={"Tendencia (últimos 25 años)": st.column_config.LineChartColumn(width="medium"),
                                        "Último valor": st.column_config.NumberColumn(format="%.2f"),
                                        "Hace 10 años": st.column_config.NumberColumn(format="%.2f")})
    pie()

# ================================================================== CRONOLOGÍA
elif pagina == PAGINAS[5]:
    banda("Historia económica", "Cronología de los grandes choques",
          "Los episodios que más movieron la economía ecuatoriana desde 1973: qué pasó, por qué canal llegó y qué efecto tuvo.")
    c = cronologia()
    if c.empty:
        st.info("No se encontró la hoja S9_Tabla_Choques en la base.")
    filtro = st.radio("Tipo de choque", ["Todos", "Externo", "Oferta", "Combinado"], horizontal=True)
    for _, r in c.iterrows():
        if filtro != "Todos" and not str(r["Tipo de choque"]).startswith(filtro):
            continue
        pib = r.get("PIB real (% anual)")
        pib_tx = f"<p><b>PIB real:</b> {num(pib)} %</p>" if pd.notna(pib) and isinstance(pib, (int, float)) else ""
        st.markdown(f"""<div class="linea"><span class="an">{int(r['Año de mayor impacto'])}</span><span class="ch">{r['Tipo de choque']}</span>
          <div class="ca"><p style="font-weight:700;color:{TINTA}">{r['Choque']}</p><p><b>Período:</b> {r['Período']}</p>
          <p><b>Mecanismo:</b> {r['Mecanismo de transmisión']}</p><p><b>Resultado:</b> {r['Resultado']}</p>{pib_tx}</div></div>""",
                    unsafe_allow_html=True)
    st.caption("Fuente: hoja S9_Tabla_Choques de la base de datos (elaboración propia con datos del Banco Mundial, BCE, EIA y FRED).")
    pie()

# ================================================================== GLOSARIO
elif pagina == PAGINAS[6]:
    banda("Glosario", "Los conceptos, en palabras simples", "Busque un término para ver qué significa y cómo se mide.")
    G = {
        "PIB (producto interno bruto)": "Valor de todos los bienes y servicios finales producidos en un país durante un año. El PIB real descuenta la inflación y permite medir el crecimiento.",
        "PIB per cápita PPA": "PIB dividido para la población y expresado en paridad de poder adquisitivo, es decir, corrigiendo las diferencias de precios entre países para comparar niveles de vida.",
        "Inflación": "Aumento sostenido del nivel general de precios. Se mide como la variación porcentual del Índice de Precios al Consumidor (IPC).",
        "Dolarización": "Uso del dólar de EE.UU. como moneda oficial. Ecuador dolarizó en el año 2000; desde entonces no tiene política monetaria ni tipo de cambio propios.",
        "Desempleo": "Porcentaje de la fuerza laboral que no trabaja pero busca empleo.",
        "Empleo adecuado": "Según el INEC, personas que trabajan al menos 40 horas a la semana y ganan al menos el salario básico, o que ganan eso trabajando menos horas sin desear trabajar más.",
        "Subempleo": "Personas ocupadas que ganan menos del salario básico o trabajan menos de 40 horas, y que desean y están disponibles para trabajar más.",
        "Informalidad": "Empleo en unidades productivas que no están registradas ante la administración tributaria; suele tener menor productividad y protección social.",
        "Productividad laboral": "Producción por trabajador (PIB dividido para el número de ocupados). Es el principal motor del crecimiento de largo plazo.",
        "Convergencia": "Idea de que los países pobres pueden crecer más rápido que los ricos y acercarse a su nivel de ingreso, si acumulan capital y adoptan tecnología.",
        "Cuenta corriente": "Registro de las transacciones con el exterior por comercio de bienes y servicios, rentas y transferencias (como las remesas). Un superávit significa que entran más dólares de los que salen por esos conceptos.",
        "Balanza comercial": "Diferencia entre exportaciones e importaciones.",
        "Remesas": "Dinero que los migrantes envían a sus familias en el país de origen.",
        "Inversión extranjera directa (IED)": "Inversión de empresas extranjeras para crear o adquirir empresas en el país, con intención de largo plazo.",
        "Reservas internacionales": "Activos externos líquidos del banco central. En meses de importaciones indican cuánto tiempo podría pagar el país sus compras al exterior con ellas.",
        "Riesgo país (EMBIG)": "Diferencia entre el rendimiento de los bonos de un país y el de los bonos del Tesoro de EE.UU., en puntos básicos. 100 puntos básicos = 1 punto porcentual de interés extra.",
        "Tasa de fondos federales (Fed)": "Tasa de interés de referencia de la Reserva Federal de EE.UU. Influye en el costo del crédito en todo el mundo.",
        "Tipo de cambio real efectivo": "Mide cuán caros o baratos son los bienes de un país frente a los de sus socios comerciales. Si sube, el país pierde competitividad.",
        "Resultado fiscal global y primario": "Ingresos menos gastos del sector público. El resultado primario excluye el pago de intereses de la deuda.",
        "Política fiscal procíclica": "Cuando el gobierno gasta más en las bonanzas y recorta en las crisis, lo que amplifica el ciclo económico en lugar de suavizarlo.",
        "Recesión": "Caída de la actividad económica. En este dashboard, un año de recesión es aquel en que el PIB real de Ecuador cae.",
        "Choque externo": "Cambio que viene de fuera del país, como una caída del precio del petróleo o una subida de las tasas de interés internacionales.",
        "Índice de Preparación para la IA (FMI)": "Índice de 0 a 1 que mide si un país está listo para aprovechar la inteligencia artificial: infraestructura digital, capital humano, innovación y regulación.",
    }
    q = st.text_input("Buscar término", placeholder="Por ejemplo: riesgo país, dolarización, PIB").lower().strip()
    a, b = st.columns(2)
    k = 0
    for t, dsc in G.items():
        if q and q not in t.lower() and q not in dsc.lower():
            continue
        (a if k % 2 == 0 else b).markdown(f"<div class='term'><b>{t}</b><p>{dsc}</p></div>", unsafe_allow_html=True)
        k += 1
    if k == 0:
        st.info("No se encontró ese término.")
    pie()

# ================================================================== METODOLOGÍA
else:
    banda("Transparencia", "Metodología", "De dónde vienen los datos y cómo se procesaron.")
    n_ind = anual["Código"].nunique()
    n_obs = len(anual.dropna(subset=["Valor"]))
    for col, (v, t) in zip(st.columns(3), [(f"{n_ind}", "indicadores anuales"), (f"{num(n_obs, 0)}", "datos (país, año e indicador)"),
                                           (f"{len(SEMANAS)}", "semanas en el dashboard")]):
        col.markdown(f"<div class='dato' style='min-height:120px'><div class='big'>{v}</div><div class='tx'>{t}</div></div>", unsafe_allow_html=True)
    st.write("")
    st.markdown("""
#### Fuentes
- **Banco Mundial**, World Development Indicators: cuentas nacionales, empleo, inflación, sector externo y tecnología.
- **Fondo Monetario Internacional**: World Economic Outlook, Public Finances in Modern History e Índice de Preparación para la IA.
- **Banco Central del Ecuador**: sector público no financiero, exportaciones por producto y tasas de interés activas.
- **INEC**: Encuesta Nacional de Empleo, Desempleo y Subempleo (ENEMDU).
- **FRED** (Reserva Federal de St. Louis): tasa de la Fed, bonos del Tesoro e inflación de EE.UU.
- **EIA y Energy Institute**: precio del petróleo. **BCRP**: riesgo país EMBIG. **BIS**: tasas de política monetaria. **Bruegel**: tipo de cambio real efectivo.

#### Cómo se construyó
1. Los datos se descargaron de las fuentes oficiales y se guardaron sin modificar.
2. En Excel se organizaron por semana y se calcularon los indicadores derivados con fórmulas activas.
3. El notebook de Google Colab lee la base y genera los gráficos con Plotly; esta página ejecuta ese mismo notebook.
""")
    st.markdown(f"""
#### Actualización
Los datos corresponden a la última versión publicada por cada fuente a {ACTUALIZACION}. El último año completo es 2025.

#### Cómo citar este dashboard
""")
    st.markdown(f"<div class='lectura'>Gallo, M. y Espinoza, V. (2026). <i>Ecuador en datos: dashboard macroeconómico del Ecuador</i> "
                f"[Aplicación web]. {APP_URL or 'https://…streamlit.app'}</div>", unsafe_allow_html=True)
    if COLAB_URL:
        st.write("")
        st.link_button("Abrir el notebook en Google Colab", COLAB_URL)
    pie()
