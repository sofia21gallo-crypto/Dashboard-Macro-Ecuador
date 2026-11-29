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

import base64
from PIL import Image
ICONO = Image.open(io.BytesIO(base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAIAAAACACAYAAADDPmHLAAAC6ElEQVR4Xu3cP2sTYRzA8bsgQgdtydChgwi+BF+BuNmts3M7OHX2Bbg4uOorEBE3XRWcfQUidBIpWCwdWhyspJBwTe7f0zvyPHff7we6NZcmv29/Sa5N8qwn29PNy54OpRaOT07zFt/WqNNBHHoausQQHIBDT1toDJOQm+Pw0xc6o1YbIPSgSkObbdC4ARz+cLWZXW0AbQ6gtDXNsDKApgtqOOpmWRqAwx+fqpmuBODwx6tsto1PAjVu1wLwt3/8lme8CMDhcxRn7UMAnAHAXQXg+ueZz9wNAGcAcLnrn80NAGcAcAYAZwBwBgBnAHAGAGcAcLdi3/6D3a1s/8lW7B8jihdvf2fvv55Fue45NwCcAcAZAJwBwBkAXPRXAa8//rn6qnO4N82ePr7beVRvPjVfV9/ubEyyLy/v9X3Y3rgB4AwAzgDgDADOAOAMAM4A4AwAzgDgop8JHLuz83/Zw2dHyd5MNwCcAcAZAJzPAW7gwc7t7N3zndJL7r/6lX37fnGDo8bhBoAzADgDgDMAOAOAMwA4A4AzADjUiaDZm1Cpb0St4gaAMwA4A4AzADgDgEO9CujrzaF1fw4eGjcAnAHAGQCcAcAZAJwBwBkAnAHAoU4E9eXHz79Jv98vhBsAzgDgDADOAOAMAM4A4AwAzgDgDADOM4FrkPInirgB4AwAzgDgDADOAOAMAM4A4AwAzgDgop8JPNhd38e2+BExq9wAcAYAZwBwBgBnAHD59nTzEn4foLkB4AwAzgDgDADOAOAMAM4A4AwAzgDgDAAu2j+EfHh0H37Xr9r7fLT2+8QNADc5PjnN4fcB1mz2bgA4A4BbrH//L4Bl/tDvBoAzALhFAL4a4CjO+toGMILxW56xDwFwKwG4BcarbLalG8AIxqdqppUPAUYwHnWzrH0OYATD1zTD2gBmmg6gdLWZXdBfAj1dPAxtBj/XuAGKQg6sOEJnFLQBlrkR0hA69KJOARQZw3p1GXrRfw4Dn5gj/mAeAAAAAElFTkSuQmCC")))
st.set_page_config(page_title="Ecuador en datos · Dashboard macroeconómico", page_icon=ICONO, layout="wide",
                   initial_sidebar_state="expanded")

ARCHIVO = "Base_Dashboard_Macro_Ecuador.xlsx"
COLAB_URL = ""          # pegar aquí el enlace de Colab (como lector) para que aparezca en "Metodología"
APP_URL = ""            # pegar aquí el enlace de esta página (…streamlit.app) para la forma de citar
ACTUALIZACION = "octubre de 2026"
CREDITOS = "Melany Gallo · Valentina Espinoza"

# Paleta: tinta cálida, marfil, terracota, azafrán y verde petróleo
TINTA, TINTA2, MARFIL, PAPEL = "#16120f", "#231c17", "#f4eee4", "#fbf8f3"
TERRA, AZAFRAN, PETROLEO, SALVIA, PIEDRA = "#c4532f", "#e3a72f", "#1e6b6f", "#8fa88b", "#8a8178"
COLORES = {"ECU": "#b23a1f", "COL": "#1f5f8b", "PER": "#4f7f3a", "CHL": "#c48a1c", "MEX": "#6d4c8a", "USA": "#5b5b5b",
           "KOR": "#2f8f8a", "CHN": "#8c2d3f", "ARG": "#5c9bd1", "VEN": "#8a6a3b", "BRA": "#2e7d32", "WLD": "#9a9a9a"}
ACENTO = "#b23a1f"     # color de Ecuador y de los enlaces
TITULOS = {1: "Cuentas nacionales y crecimiento", 2: "Mercado laboral", 3: "Crecimiento a largo plazo y convergencia",
           4: "IA, capital humano y productividad", 5: "Inflación", 6: "Tasas de interés, crédito y condiciones financieras",
           7: "Ciclo económico y recesiones del Ecuador", 9: "Choques macroeconómicos", 10: "Política fiscal",
           11: "Tasas de interés y riesgo país", 12: "Sector externo y dolarización",
           13: "Vulnerabilidad externa, crisis e inteligencia artificial"}

FUENTES_CSS = "https://fonts.googleapis.com/css2?family=Newsreader:opsz,wght@6..72,400;6..72,500;6..72,600;6..72,700;6..72,800&family=Lato:wght@400;700;900&display=swap"

# ------------------------------------------------------------------ estilo
st.markdown(f"""
<style>
@import url('{FUENTES_CSS}');
html, body, [class*="css"], .stMarkdown, button, input, select, textarea {{ font-family: 'Lato', sans-serif; }}
.stApp {{ background: {PAPEL}; }}
.block-container {{ padding: 0 2.6rem 3rem; max-width: none; }}
header[data-testid="stHeader"] {{ background: transparent; }}
[data-testid="stToolbar"], [data-testid="stToolbarActions"] {{ display: none !important; }}
.girar {{ display: none; }}
.st-key-chips [data-testid="stHorizontalBlock"] {{ flex-wrap: wrap !important; flex-direction: row !important; gap: 6px !important; }}
.st-key-chips [data-testid="stColumn"], .st-key-chips [data-testid="column"] {{ flex: 1 1 0 !important; min-width: 0 !important; }}
.st-key-chips button {{ padding: 4px 0 !important; min-height: 2.3rem; }}
@media (max-width: 760px) {{
  .block-container {{ padding: 0 1rem 2rem; }}
  .banda, .doce {{ margin-left: -1rem; margin-right: -1rem; padding-left: 1.2rem; padding-right: 1.2rem; }}
  div[data-testid="stElementContainer"]:has(iframe), div.element-container:has(iframe) {{ margin-left: -1rem; margin-right: -1rem; width: calc(100% + 2rem) !important; }}
  .banda {{ padding-top: 36px; }} .banda h2, .doce h2 {{ font-size: 1.8rem; }} .banda .num {{ font-size: 3.4rem; }}
  .titulo {{ font-size: 1.6rem; }}
  .st-key-chips [data-testid="stColumn"], .st-key-chips [data-testid="column"] {{ flex: 0 0 calc(16.66% - 6px) !important; width: calc(16.66% - 6px) !important; }}
  .girar {{ display: block; font-size: .8rem; color: #8a7f72; margin: 4px 0 6px; font-style: italic; }}
}}
header[data-testid="stHeader"] * {{ color: #d9cfc1; }}
/* la portada y las bandas ocupan todo el ancho, de borde a borde */
div[data-testid="stElementContainer"]:has(iframe), div.element-container:has(iframe) {{
        margin-left: -2.6rem; margin-right: -2.6rem; width: calc(100% + 5.2rem) !important; max-width: none; }}
h1, h2, h3, h4 {{ font-family: 'Newsreader', serif; color: {TINTA}; letter-spacing: -.015em; }}
/* menú lateral */
section[data-testid="stSidebar"] {{ background: {TINTA}; border-right: 1px solid #2e2620; }}
section[data-testid="stSidebar"] * {{ color: #d9cfc1 !important; }}
section[data-testid="stSidebar"] .marca {{ font-family: 'Newsreader', serif; font-size: 2rem; line-height: 1; color: {MARFIL} !important; font-weight: 900; }}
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
.banda {{ background: {TINTA}; color: {MARFIL}; border-radius: 0; padding: 46px 2.6rem 40px; margin: 0 -2.6rem 28px; position: relative; overflow: hidden; }}
.banda:before {{ content: ""; position: absolute; inset: 0; background:
        radial-gradient(600px 220px at 92% 0%, rgba(196,83,47,.35), transparent 70%),
        radial-gradient(500px 200px at 70% 120%, rgba(30,107,111,.45), transparent 70%); }}
.banda > * {{ position: relative; }}
.banda .eti {{ font-size: .72rem; letter-spacing: .22em; text-transform: uppercase; color: {AZAFRAN}; font-weight: 800; }}
.banda h2 {{ font-family: 'Newsreader', serif; color: {MARFIL}; font-size: 2.4rem; font-weight: 900; margin: 8px 0 8px; line-height: 1.05; }}
.banda p {{ color: #cbbfae; font-size: 1.02rem; max-width: 820px; margin: 0; line-height: 1.6; }}
.banda .preg {{ font-family: 'Newsreader', serif; font-style: italic; font-weight: 500; font-size: 1.45rem; color: #e9c98a; margin-top: 4px; line-height: 1.35; max-width: 900px; }}
.banda .num {{ font-family: 'Newsreader', serif; font-size: 5.4rem; line-height: .85; color: transparent; -webkit-text-stroke: 1.5px {AZAFRAN};
        font-weight: 900; float: left; margin-right: 26px; }}
/* títulos de bloque */
.rotulo {{ font-size: .72rem; letter-spacing: .22em; text-transform: uppercase; color: {TERRA}; font-weight: 800; margin: 22px 0 4px; }}
.titulo {{ font-family: 'Newsreader', serif; font-size: 2rem; color: {TINTA}; font-weight: 900; margin: 0 0 16px; line-height: 1.1; }}
/* tarjetas de datos */
.dato {{ background: white; border: 1px solid #e8e0d4; border-radius: 4px; padding: 22px 22px 18px; min-height: 190px;
        transition: transform .25s, box-shadow .25s, border-color .25s; position: relative; }}
.dato:after {{ content: ""; position: absolute; left: 0; top: 0; height: 3px; width: 0; background: {TERRA}; transition: width .35s; }}
.dato:hover {{ transform: translateY(-4px); box-shadow: 0 18px 30px -18px rgba(22,18,15,.35); border-color: #d9cdbd; }}
.dato:hover:after {{ width: 100%; }}
.dato .big {{ font-family: 'Newsreader', serif; font-size: 2.3rem; font-weight: 900; color: {TINTA}; line-height: 1; }}
.dato .big span {{ color: {TERRA}; }}
.dato .viz {{ margin-top: 14px; min-height: 40px; }}
.dato .viz svg {{ font-family: Lato, sans-serif; }}
.dato .tx {{ font-size: .9rem; color: #5b524a; margin-top: 12px; line-height: 1.5; }}
.dato .fu {{ font-size: .7rem; color: #a39a8f; margin-top: 12px; letter-spacing: .04em; text-transform: uppercase; }}
.semana {{ background: white; border: 1px solid #e8e0d4; border-radius: 4px; padding: 20px 22px; min-height: 200px;
        transition: transform .25s, box-shadow .25s; }}
.semana:hover {{ transform: translateY(-4px); box-shadow: 0 18px 30px -18px rgba(22,18,15,.35); }}
.semana .n {{ font-family: 'Newsreader', serif; font-size: 2.6rem; font-weight: 900; color: transparent; -webkit-text-stroke: 1.2px {TERRA}; line-height: 1; }}
.semana h4 {{ margin: 8px 0 8px; font-size: 1.08rem; color: {TINTA}; font-family: 'Newsreader', serif; }}
.semana p {{ font-size: .86rem; color: #6a6158; margin: 0; line-height: 1.5; }}
/* semana */
.pregunta {{ background: {TINTA}; color: {MARFIL}; border-radius: 4px; padding: 24px 26px; }}
.pregunta .k, .respuesta .k {{ font-size: .7rem; text-transform: uppercase; letter-spacing: .22em; font-weight: 800; }}
.pregunta .k {{ color: {AZAFRAN}; }}
.pregunta .t {{ font-family: 'Newsreader', serif; font-size: 1.5rem; line-height: 1.3; margin-top: 10px; }}
.respuesta {{ background: white; border: 1px solid #e3d9ca; border-left: 5px solid {TERRA}; border-radius: 4px; padding: 26px 30px;
        box-shadow: 0 18px 30px -24px rgba(22,18,15,.45); }}
.respuesta .k {{ font-family: 'Newsreader', serif; font-style: italic; font-weight: 700; font-size: 1.45rem; color: {TERRA};
        text-transform: none; letter-spacing: 0; }}
.respuesta .t {{ font-family: 'Lato', sans-serif; font-size: 1.1rem; font-weight: 500; color: #231c17; margin-top: 10px; line-height: 1.7; }}
/* bloque "preguntas" de la portada */
.doce {{ background: {TINTA}; margin: 34px -2.6rem 0; padding: 56px 2.6rem 60px; position: relative; overflow: hidden; }}
.doce:before {{ content: ""; position: absolute; inset: 0; pointer-events: none; background:
        radial-gradient(700px 300px at 100% 0%, rgba(227,167,47,.16), transparent 70%),
        radial-gradient(600px 300px at 0% 100%, rgba(30,107,111,.4), transparent 70%); }}
.doce > * {{ position: relative; }}
.doce > .eti {{ font-size: .72rem; letter-spacing: .22em; text-transform: uppercase; color: {AZAFRAN}; font-weight: 800; }}
.doce h2 {{ font-family: 'Newsreader', serif; color: {MARFIL}; font-size: 2.5rem; font-weight: 900; margin: 8px 0 8px; }}
.doce > p {{ color: #cbbfae; font-size: 1.02rem; margin: 0 0 28px; }}
.doce .grid {{ display: grid; grid-template-columns: repeat(auto-fill, minmax(250px, 1fr)); gap: 16px; }}
.tq {{ display: flex; flex-direction: column; text-decoration: none !important; background: var(--c); border-radius: 6px; padding: 22px 22px 18px;
        min-height: 250px; position: relative; overflow: hidden; border: 1px solid rgba(255,255,255,.08);
        transition: transform .3s, box-shadow .3s; }}
.tq:before {{ content: ""; position: absolute; inset: 0; background: radial-gradient(260px 160px at 100% 0%, rgba(227,167,47,.25), transparent 70%);
        opacity: .5; transition: opacity .3s; }}
.tq > * {{ position: relative; }}
.tq:hover {{ transform: translateY(-6px); box-shadow: 0 26px 40px -22px rgba(0,0,0,.8); }}
.tq:hover:before {{ opacity: 1; }}
.tq .n {{ font-family: 'Newsreader', serif; font-size: 3.4rem; font-weight: 900; line-height: .9; color: transparent; -webkit-text-stroke: 1.3px {AZAFRAN}; }}
.tq .eti {{ font-size: .66rem; letter-spacing: .2em; text-transform: uppercase; color: rgba(244,238,228,.6); font-weight: 800; margin-top: 12px; }}
.tq h4 {{ font-family: 'Newsreader', serif; color: {MARFIL} !important; font-size: 1.2rem; margin: 6px 0 8px; line-height: 1.2; }}
.tq p {{ color: #e6d6b8 !important; font-size: .88rem; line-height: 1.5; margin: 0; flex: 1; }}
.tq .ir {{ margin-top: 16px; font-size: .78rem; font-weight: 800; letter-spacing: .14em; text-transform: uppercase; color: {AZAFRAN}; }}
.tq .ir span {{ display: inline-block; transition: transform .3s; }}
.tq:hover .ir span {{ transform: translateX(6px); }}
/* más allá del dashboard */
.mas {{ background: linear-gradient(135deg, #7a2f17 0%, {TERRA} 55%, #d9822b 100%); margin: 0 -2.6rem; padding: 60px 2.6rem 64px; position: relative; overflow: hidden; }}
.mas:before {{ content: ""; position: absolute; inset: 0; pointer-events: none;
        background-image: linear-gradient(rgba(255,255,255,.07) 1px, transparent 1px), linear-gradient(90deg, rgba(255,255,255,.07) 1px, transparent 1px);
        background-size: 46px 46px; mask-image: linear-gradient(180deg, #000, transparent 85%); }}
.mas > * {{ position: relative; }}
.mas > .eti {{ font-size: .72rem; letter-spacing: .22em; text-transform: uppercase; color: #fde7c2; font-weight: 800; }}
.mas h2 {{ font-family: 'Newsreader', serif; color: white; font-size: 3rem; font-weight: 900; margin: 8px 0 6px; line-height: 1; }}
.mas .lead {{ color: #fde7c2; font-size: 1.05rem; margin: 0 0 30px; }}
.mas .grid {{ display: grid; grid-template-columns: repeat(auto-fill, minmax(300px, 1fr)); gap: 16px; }}
.mc {{ display: block; text-decoration: none !important; background: var(--c); border-radius: 6px; padding: 22px 24px 20px;
        border: 1px solid rgba(255,255,255,.14); box-shadow: 0 20px 40px -26px rgba(0,0,0,.9); transition: transform .3s, box-shadow .3s; }}
.mc:hover {{ transform: translateY(-6px) rotate(-.4deg); box-shadow: 0 30px 50px -24px rgba(0,0,0,.95); }}
.mc .cab {{ display: flex; justify-content: space-between; align-items: center; }}
.mc .sec {{ font-size: .74rem; letter-spacing: .2em; text-transform: uppercase; color: {AZAFRAN}; font-weight: 800; }}
.mc .fl {{ width: 34px; height: 34px; border-radius: 50%; border: 1px solid rgba(255,255,255,.3); color: {MARFIL}; display: flex;
        align-items: center; justify-content: center; transition: all .3s; }}
.mc:hover .fl {{ background: {AZAFRAN}; color: {TINTA}; border-color: {AZAFRAN}; transform: translateX(4px); }}
.mc .cifra {{ font-family: 'Newsreader', serif; font-size: 3.3rem; font-weight: 900; color: {MARFIL}; line-height: 1; margin: 16px 0 8px; }}
.mc .cifra small {{ font-family: 'Lato', sans-serif; font-size: .95rem; font-weight: 600; color: #e6d6b8; margin-left: 8px; }}
.mc p {{ color: #e6d6b8 !important; font-size: .9rem; line-height: 1.5; margin: 0; }}
@media (max-width: 760px) {{ .mas {{ margin: 0 -1rem; padding: 44px 1.2rem 48px; }} .mas h2 {{ font-size: 2.1rem; }} }}
/* parte inferior de cada semana */
.sec-sem {{ display: flex; align-items: baseline; gap: 12px; margin: 26px 0 4px; }}
.sec-sem span {{ font-family: 'Newsreader', serif; font-size: 1.7rem; font-weight: 900; color: {TINTA}; }}
.sec-sem b {{ font-size: .75rem; background: {TINTA}; color: {AZAFRAN}; border-radius: 999px; padding: 3px 10px; letter-spacing: .08em; }}
.stTabs [data-baseweb="tab-list"] {{ gap: 8px !important; border-bottom: 0 !important; flex-wrap: wrap; }}
.stTabs [data-baseweb="tab"] {{ background: white !important; border: 1px solid #ddd2c3 !important; border-radius: 999px !important;
        padding: 6px 18px !important; height: auto !important; }}
.stTabs [aria-selected="true"] {{ background: {TINTA} !important; border-color: {TINTA} !important; }}
.stTabs [aria-selected="true"] p {{ color: {AZAFRAN} !important; }}
.stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"] {{ display: none !important; }}
.nota-graf {{ display: flex; gap: 18px; align-items: center; background: var(--c); color: {MARFIL}; border-radius: 6px;
        padding: 16px 22px; margin: 12px 0 12px; box-shadow: 0 16px 28px -22px rgba(0,0,0,.8); }}
.nota-graf .ng {{ font-family: 'Newsreader', serif; font-weight: 900; font-size: 2.2rem; color: transparent; -webkit-text-stroke: 1.2px {AZAFRAN};
        line-height: 1; flex: 0 0 auto; }}
.nota-graf .nt {{ font-size: 1.02rem; line-height: 1.55; color: #f4eee4; }}
.nota-graf .nt b {{ color: {AZAFRAN}; }}
div[class*="st-key-marco"] {{ background: #fffdf9; border: 1px solid #e3d9ca; border-radius: 6px; padding: 10px 10px 4px;
        box-shadow: 0 24px 40px -32px rgba(22,18,15,.6); }}
.vacia {{ background: white; border: 1px dashed #cdbfab; border-radius: 6px; padding: 30px; text-align: center; color: #8a7f72;
        font-family: 'Newsreader', serif; font-style: italic; font-size: 1.2rem; margin-top: 20px; }}
.resumen {{ background: var(--c); margin: 36px -2.6rem 0; padding: 48px 2.6rem 50px; position: relative; overflow: hidden; }}
.resumen:before {{ content: ""; position: absolute; inset: 0; pointer-events: none;
        background: radial-gradient(600px 260px at 100% 0%, rgba(227,167,47,.2), transparent 70%); }}
.resumen > * {{ position: relative; }}
.resumen .eti {{ font-size: .72rem; letter-spacing: .22em; text-transform: uppercase; color: {AZAFRAN}; font-weight: 800; }}
.resumen h3 {{ font-family: 'Newsreader', serif; color: {MARFIL}; font-size: 2.1rem; font-weight: 900; margin: 6px 0 24px; }}
.hgrid {{ display: grid; grid-template-columns: repeat(auto-fill, minmax(300px, 1fr)); gap: 14px; }}
.hall {{ display: flex; gap: 14px; background: rgba(0,0,0,.22); border: 1px solid rgba(255,255,255,.1); border-radius: 6px; padding: 18px 18px;
        transition: transform .25s, background .25s; }}
.hall:hover {{ transform: translateY(-4px); background: rgba(0,0,0,.32); }}
.hall .hn {{ font-family: 'Newsreader', serif; font-size: 1.9rem; font-weight: 900; color: {AZAFRAN}; line-height: 1; }}
.hall .ht {{ color: #efe4d2; font-size: .95rem; line-height: 1.55; }}
.hall .ht b {{ color: white; }}
.vecinas {{ display: grid; grid-template-columns: 1fr 1fr; gap: 0; margin: 0 -2.6rem; }}
.vecina {{ display: flex; flex-direction: column; text-decoration: none !important; background: var(--c); padding: 30px 2.6rem 34px;
        position: relative; overflow: hidden; transition: filter .3s; border-top: 1px solid rgba(255,255,255,.08); }}
.vecina:hover {{ filter: brightness(1.18); }}
.vecina.der {{ text-align: right; align-items: flex-end; border-left: 1px solid rgba(255,255,255,.08); }}
.vecina .dir {{ font-size: .72rem; letter-spacing: .2em; text-transform: uppercase; color: {AZAFRAN}; font-weight: 800; }}
.vecina .vn {{ font-family: 'Newsreader', serif; font-size: 3rem; font-weight: 900; color: transparent; -webkit-text-stroke: 1.2px {MARFIL}; line-height: 1.1; }}
.vecina .vt {{ font-family: 'Newsreader', serif; color: {MARFIL}; font-size: 1.25rem; font-weight: 700; }}
@media (max-width: 760px) {{
  .resumen, .vecinas {{ margin-left: -1rem; margin-right: -1rem; }} .resumen {{ padding: 36px 1.2rem 40px; }}
  .vecinas {{ grid-template-columns: 1fr; }} .vecina {{ padding: 24px 1.2rem; }} .vecina.der {{ border-left: 0; }}
  .nota-graf {{ flex-direction: column; align-items: flex-start; gap: 6px; }}
}}
/* tarjeta de puntaje */
.punt {{ display: flex; gap: 16px; align-items: center; padding: 10px 0; border-bottom: 1px solid #3a3029; }}
.punt .pos {{ font-family: 'Newsreader', serif; font-size: 2.1rem; font-weight: 900; min-width: 64px; line-height: 1; }}
.punt .pos span {{ font-size: 1rem; color: #8a7f72; font-weight: 500; }}
.punt .nd {{ color: {MARFIL}; font-weight: 700; font-size: .98rem; }}
.punt .vd {{ color: #a3978a; font-size: .82rem; margin-top: 2px; }}
.nota-p {{ color: #8a7f72 !important; font-size: .8rem !important; margin-top: 14px; line-height: 1.5; }}
/* barra de navegación superior */
div[data-testid="stElementContainer"]:has(nav.barra), div.element-container:has(nav.barra) {{ position: sticky; top: 0; z-index: 1000001; }}
/* la cabecera transparente de Streamlit tapaba la barra y no dejaba hacer clic: se deja pasar el clic, salvo en sus botones */
header[data-testid="stHeader"] {{ pointer-events: none; }}
header[data-testid="stHeader"] button, header[data-testid="stHeader"] a, [data-testid="stSidebarCollapsedControl"],
[data-testid="stExpandSidebarButton"] {{ pointer-events: auto; }}
nav.barra a {{ position: relative; z-index: 2; cursor: pointer; }}
nav.barra {{ display: flex; align-items: center; gap: 22px; background: rgba(22,18,15,.94); backdrop-filter: blur(8px);
        margin: 0 -2.6rem; padding: 12px 2.6rem 12px 4rem; border-bottom: 1px solid #3a3029; }}
nav.barra a {{ text-decoration: none !important; }}
nav.barra .logo {{ font-family: 'Newsreader', serif; font-weight: 900; font-size: 1.15rem; color: {MARFIL} !important; white-space: nowrap; }}
nav.barra .logo em {{ color: {AZAFRAN}; font-weight: 500; }}
nav.barra .links {{ display: flex; gap: 4px; overflow-x: auto; scrollbar-width: none; flex: 1; }}
nav.barra .links::-webkit-scrollbar {{ display: none; }}
nav.barra .links a {{ color: #cbbfae !important; font-size: .84rem; font-weight: 600; padding: 6px 11px; border-radius: 999px; white-space: nowrap;
        transition: background .2s, color .2s; }}
nav.barra .links a:hover {{ background: #2e2620; color: {MARFIL} !important; }}
nav.barra .links a.act {{ color: {TINTA} !important; background: {AZAFRAN}; }}
nav.barra .volver {{ color: {AZAFRAN} !important; font-size: .84rem; font-weight: 800; border: 1px solid {AZAFRAN}; padding: 6px 14px;
        border-radius: 999px; white-space: nowrap; transition: all .2s; }}
nav.barra .volver:hover {{ background: {AZAFRAN}; color: {TINTA} !important; }}
@media (max-width: 760px) {{
  nav.barra {{ margin: 0 -1rem; padding: 10px 1rem 10px 3.2rem; gap: 12px; flex-wrap: wrap; }}
  nav.barra .logo {{ font-size: 1rem; }}
  nav.barra .links {{ order: 3; flex-basis: 100%; }}
}}
/* selector de semanas */
.selector {{ font-size: .72rem; letter-spacing: .22em; text-transform: uppercase; color: {TERRA}; font-weight: 800; margin: 6px 0 6px; }}
.stButton > button[kind="primary"], button[data-testid="stBaseButton-primary"] {{ background: {AZAFRAN}; border: 1px solid {AZAFRAN}; color: {TINTA}; box-shadow: 0 8px 18px -10px rgba(227,167,47,.9); }}
.stButton > button[kind="primary"]:hover, button[data-testid="stBaseButton-primary"]:hover {{ background: {TINTA}; color: {AZAFRAN}; border-color: {TINTA}; }}
.lectura {{ border-left: 3px solid {AZAFRAN}; background: white; padding: 12px 16px; margin: 10px 0 8px; font-size: .97rem; color: #2c2520; }}
.stTabs [data-baseweb="tab-list"] {{ gap: 2px; border-bottom: 1px solid #e0d6c8; }}
.stTabs [data-baseweb="tab"] {{ background: transparent; padding: 10px 18px; font-weight: 700; color: #8a7f72; }}
.stTabs [aria-selected="true"] {{ color: {TINTA} !important; }}
.stTabs [data-baseweb="tab-highlight"] {{ background: {TERRA}; }}
/* explorador */
.stat {{ background: {TINTA}; border-radius: 4px; padding: 14px 16px; border-top: 2px solid {AZAFRAN}; }}
.stat .n {{ font-size: .68rem; color: #a3978a; text-transform: uppercase; letter-spacing: .12em; font-weight: 700; }}
.stat .v {{ font-family: 'Newsreader', serif; font-size: 1.6rem; color: {MARFIL}; font-weight: 700; margin-top: 4px; }}
.stat .a {{ font-size: .78rem; color: #a3978a; }}
/* cronología */
.linea {{ border-left: 2px solid #ddd2c3; margin-left: 40px; padding-left: 30px; position: relative; padding-bottom: 22px; }}
.linea:before {{ content: ""; position: absolute; left: -7px; top: 10px; width: 12px; height: 12px; border-radius: 50%; background: {TERRA};
        box-shadow: 0 0 0 4px {PAPEL}, 0 0 0 5px {TERRA}; }}
.linea .an {{ font-family: 'Newsreader', serif; font-size: 2rem; font-weight: 900; color: {TINTA}; }}
.linea .ch {{ display: inline-block; font-size: .7rem; font-weight: 800; padding: 4px 10px; border-radius: 999px; background: {MARFIL};
        color: {TERRA}; margin-left: 10px; vertical-align: middle; letter-spacing: .06em; text-transform: uppercase; }}
.linea .ca {{ background: white; border: 1px solid #e8e0d4; border-radius: 4px; padding: 16px 20px; margin-top: 8px; transition: box-shadow .25s; }}
.linea .ca:hover {{ box-shadow: 0 14px 26px -18px rgba(22,18,15,.4); }}
.linea .ca p {{ margin: 5px 0; font-size: .93rem; color: #3d352e; }}
.term {{ background: white; border: 1px solid #e8e0d4; border-radius: 4px; padding: 16px 20px; margin-bottom: 12px; transition: border-color .2s; }}
.term:hover {{ border-color: {TERRA}; }}
.term b {{ font-family: 'Newsreader', serif; color: {TINTA}; font-size: 1.1rem; }} .term p {{ margin: 6px 0 0; color: #5b524a; font-size: .93rem; line-height: 1.55; }}
.pie {{ border-top: 1px solid #e0d6c8; color: #8a7f72; padding: 18px 0 6px; margin-top: 40px; font-size: .82rem; }}
.pie b {{ color: {TINTA}; font-family: 'Newsreader', serif; }}
</style>""", unsafe_allow_html=True)

# ------------------------------------------------------------------ estilo formal (sobrescribe lo anterior)
st.markdown(f"""<style>
.stApp {{ background: #ffffff; }}
html, body, [class*="css"], .stMarkdown, p, li {{ color: #222; }}
h1, h2, h3, h4 {{ font-family: 'Newsreader', Georgia, serif; color: #111; letter-spacing: 0; }}
.stButton > button {{ border-radius: 2px; border: 1px solid #999; font-weight: 700; color: #222; background: white; }}
.stButton > button:hover {{ background: #111; color: white; border-color: #111; transform: none; }}
/* encabezado de página: claro, con filete */
.banda {{ background: none !important; color: #111; margin: 0 0 22px; padding: 28px 0 16px; border-bottom: 1px solid #111; }}
.banda:before {{ display: none !important; }}
.banda .eti {{ color: {ACENTO}; font-size: .78rem; letter-spacing: .08em; text-transform: uppercase; font-weight: 900; }}
.banda h2 {{ color: #111; font-size: 2.3rem; font-weight: 700; margin: 4px 0 6px; }}
.banda p {{ color: #444; font-size: 1.05rem; }}
.banda .num {{ display: none; }}
.rotulo {{ color: {ACENTO}; letter-spacing: .08em; font-weight: 900; font-size: .78rem; margin: 30px 0 2px; }}
.titulo {{ font-size: 1.6rem; font-weight: 700; color: #111; border-bottom: 1px solid #111; padding-bottom: 6px; margin-bottom: 14px; }}
.lectura {{ background: #f5f5f3; border-left: 3px solid {ACENTO}; color: #222; }}
/* explorador y comparador en claro */
.stat {{ background: white; border: 0; border-top: 2px solid #111; border-radius: 0; padding: 10px 0; }}
.stat .n {{ color: #666; }} .stat .v {{ color: #111; }} .stat .a {{ color: #666; }}
.punt {{ border-bottom: 1px solid #ddd; }} .punt .nd {{ color: #111; }} .punt .vd {{ color: #666; }} .punt .pos span {{ color: #999; }}
.nota-p {{ color: #666 !important; }}
.linea .ca, .term {{ border-radius: 0; }}
.pie {{ border-top: 1px solid #111; color: #666; }}
/* portada: tablas e índices */
.sec-tit {{ font-family: 'Newsreader', Georgia, serif; font-size: 1.35rem; font-weight: 700; color: #111; border-top: 3px solid #111;
        padding-top: 8px; margin: 26px 0 10px; display: flex; justify-content: space-between; align-items: baseline; }}
.sec-tit small {{ font-family: 'Lato', sans-serif; font-size: .75rem; color: #777; font-weight: 400; }}
table.ind {{ width: 100%; border-collapse: collapse; font-size: .92rem; }}
table.ind th {{ text-align: right; font-size: .72rem; text-transform: uppercase; letter-spacing: .05em; color: #777; font-weight: 700;
        border-bottom: 1px solid #111; padding: 6px 6px; }}
table.ind th:first-child, table.ind td:first-child {{ text-align: left; }}
table.ind td {{ border-bottom: 1px solid #e2e2e2; padding: 7px 6px; text-align: right; color: #222; }}
table.ind td.v {{ font-weight: 700; }}
table.ind td.u {{ color: #777; font-size: .8rem; }}
table.ind tr:hover td {{ background: #f7f7f5; }}
.sube {{ color: #2e7d32; }} .baja {{ color: #b23a1f; }} .igual {{ color: #777; }}
.noti {{ border-bottom: 1px solid #e2e2e2; padding: 9px 0; }}
.noti a {{ font-family: 'Newsreader', Georgia, serif; font-size: 1.02rem; color: #111 !important; text-decoration: none; font-weight: 600; line-height: 1.3; }}
.noti a:hover {{ color: {ACENTO} !important; text-decoration: underline; }}
.noti .m {{ font-size: .75rem; color: #777; margin-top: 3px; }}
.aviso {{ font-size: .75rem; color: #888; margin-top: 6px; }}
.destacados {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 0 28px; }}
.dest {{ border-top: 1px solid #111; padding: 12px 0 18px; }}
.dest .big {{ font-family: 'Newsreader', Georgia, serif; font-size: 2rem; font-weight: 700; color: #111; line-height: 1.05; }}
.dest .big span {{ color: {ACENTO}; }}
.dest .tx {{ font-size: .9rem; color: #333; margin-top: 8px; line-height: 1.45; }}
.dest .fu {{ font-size: .72rem; color: #888; margin-top: 6px; }}
.dest .viz {{ margin-top: 10px; }}
.indice {{ display: grid; grid-template-columns: 1fr 1fr; gap: 0 36px; }}
.art {{ display: block; border-bottom: 1px solid #e2e2e2; padding: 13px 0; text-decoration: none !important; }}
.art .k {{ font-size: .72rem; text-transform: uppercase; letter-spacing: .06em; color: {ACENTO}; font-weight: 900; }}
.art h4 {{ font-size: 1.22rem; margin: 3px 0 4px; color: #111; font-weight: 700; }}
.art p {{ font-size: .92rem; color: #444 !important; margin: 0; }}
.art:hover h4 {{ color: {ACENTO}; text-decoration: underline; }}
.herr {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 0 36px; }}
.herr a {{ display: block; border-top: 1px solid #111; padding: 12px 0 16px; text-decoration: none !important; }}
.herr b {{ font-family: 'Newsreader', Georgia, serif; font-size: 1.15rem; color: #111; }}
.herr a:hover b {{ color: {ACENTO}; text-decoration: underline; }}
.herr span {{ display: block; font-size: .88rem; color: #444; margin-top: 4px; }}
/* páginas de semana: formato de artículo */
.miga {{ font-size: .8rem; color: #777; margin: 18px 0 4px; }}
.miga a {{ color: #555 !important; text-decoration: none; }} .miga a:hover {{ text-decoration: underline; }}
.art-cab {{ border-bottom: 1px solid #111; padding: 6px 0 16px; margin-bottom: 10px; }}
.art-cab .kick {{ font-size: .78rem; text-transform: uppercase; letter-spacing: .08em; color: {ACENTO}; font-weight: 900; }}
.art-cab h1 {{ font-size: 2.6rem; font-weight: 700; margin: 4px 0 8px; line-height: 1.1; color: #111; }}
.art-cab .dek {{ font-family: 'Newsreader', Georgia, serif; font-style: italic; font-size: 1.3rem; color: #444; margin: 0 0 10px; line-height: 1.4; }}
.art-cab .firma {{ font-size: .82rem; color: #666; }}
.art-res {{ font-family: 'Newsreader', Georgia, serif; font-size: 1.22rem; line-height: 1.6; color: #222; margin: 18px 0 8px; max-width: 920px; }}
.art-res b {{ color: #111; }}
.fig-cab {{ border-top: 1px solid #111; margin-top: 28px; padding-top: 8px; }}
.fig-cab .n {{ font-size: .78rem; text-transform: uppercase; letter-spacing: .06em; color: {ACENTO}; font-weight: 900; }}
.fig-cab p {{ font-size: 1rem; color: #333; margin: 4px 0 0; max-width: 920px; }}
.claves {{ margin: 34px 0 0; border-top: 3px solid #111; padding-top: 8px; }}
.claves h3 {{ font-size: 1.35rem; margin: 0 0 6px; }}
.claves ol {{ margin: 0; padding-left: 20px; }} .claves li {{ padding: 6px 0; border-bottom: 1px solid #e2e2e2; line-height: 1.5; }}
.art-nav {{ display: flex; justify-content: space-between; gap: 20px; border-top: 1px solid #111; margin-top: 30px; padding-top: 12px; }}
.art-nav a {{ text-decoration: none !important; color: #111 !important; max-width: 48%; }}
.art-nav a small {{ display: block; font-size: .72rem; text-transform: uppercase; letter-spacing: .06em; color: #777; }}
.art-nav a b {{ font-family: 'Newsreader', Georgia, serif; font-size: 1.1rem; }}
.art-nav a:hover b {{ color: {ACENTO}; text-decoration: underline; }}
@media (max-width: 760px) {{
  .destacados {{ grid-template-columns: 1fr 1fr; }} .indice, .herr {{ grid-template-columns: 1fr; }}
  .art-cab h1 {{ font-size: 1.9rem; }} .art-cab .dek {{ font-size: 1.1rem; }}
}}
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
    def md(s):
        if not s:
            return ""
        s = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", s.strip())
        m = re.search(r"[A-Za-zÁÉÍÓÚÑáéíóúñ]", s)          # primera letra en mayúscula (también después de ¿)
        return s[:m.start()] + s[m.start()].upper() + s[m.start() + 1:] if m else s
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
# Navegación por enlaces: ?p=N abre la sección N, ?semana=N abre esa semana, ?de=N recuerda de dónde venía (para "Volver")
qp = st.query_params
try:
    if "p" in qp and 0 <= int(qp["p"]) < len(PAGINAS):
        st.session_state.pagina = PAGINAS[int(qp["p"])]
    if "semana" in qp and int(qp["semana"]) in NUMS:
        st.session_state.pagina, st.session_state.semana = PAGINAS[1], int(qp["semana"])
    if "de" in qp and 0 <= int(qp["de"]) < len(PAGINAS):
        st.session_state.anterior = PAGINAS[int(qp["de"])]
except ValueError:
    pass
for k_ in ("p", "semana", "de"):
    if k_ in qp:
        del qp[k_]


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

# historial para el botón "Volver" (también cuando se navega con el menú lateral)
if st.session_state.get("_ultima") not in (None, pagina):
    st.session_state.anterior = st.session_state._ultima
st.session_state._ultima = pagina
YO = PAGINAS.index(pagina)
CORTOS = ["Inicio", "Dashboard", "Explorador", "Comparador", "Ecuador en cifras", "Cronología", "Glosario", "Metodología"]
enlaces = "".join(f"<a href='?p={k}&de={YO}' target='_self' class='{'act' if k == YO else ''}'>{c}</a>" for k, c in enumerate(CORTOS))
ant = st.session_state.get("anterior")
volver = (f"<a class='volver' href='?p={PAGINAS.index(ant)}&de={YO}' target='_self'>&larr; Volver</a>"
          if ant in PAGINAS and ant != pagina else "")
st.markdown(f"<nav class='barra'><a class='logo' href='?p=0&de={YO}' target='_self'>Ecuador <em>en datos</em></a>"
            f"<div class='links'>{enlaces}</div>{volver}</nav>", unsafe_allow_html=True)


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
    f.update_layout(paper_bgcolor="white", plot_bgcolor="white", font_family="Lato, Arial, sans-serif",
                    title_font_family="Newsreader, Georgia, serif", hoverlabel_font_family="Lato, Arial, sans-serif")
    return f


def modo_oscuro():
    """(Desactivado: todas las secciones usan fondo claro.)"""
    return
    st.markdown(f"""<style>
    .stApp {{ background: {TINTA}; }}
    .stApp p, .stApp label, .stApp li, .stApp h4, [data-testid="stCaptionContainer"], [data-testid="stWidgetLabel"] p {{ color: #d9cfc1 !important; }}
    [data-baseweb="select"] > div, [data-baseweb="input"] > div, .stTextInput input {{ background: {TINTA2} !important; border-color: #3a3029 !important; color: {MARFIL} !important; }}
    [data-baseweb="select"] span, [data-baseweb="select"] div {{ color: {MARFIL}; }}
    [data-baseweb="tag"] {{ background: {TERRA} !important; }}
    [data-testid="stExpander"] details {{ background: {TINTA2}; border-color: #3a3029; }}
    .banda {{ border: 1px solid #3a3029; }}
    .stButton > button {{ border-color: {MARFIL}; color: {MARFIL}; }}
    .stButton > button:hover {{ background: {MARFIL}; color: {TINTA}; }}
    .lectura {{ background: {TINTA2}; color: {MARFIL}; }}
    .linea {{ border-left-color: #3a3029; }}
    .linea:before {{ box-shadow: 0 0 0 4px {TINTA}, 0 0 0 5px {TERRA}; }}
    .linea .an {{ color: {MARFIL}; }}
    .linea .ch {{ background: #3a3029; color: {AZAFRAN}; }}
    .linea .ca {{ background: {TINTA2}; border-color: #3a3029; }}
    .linea .ca p {{ color: #d9cfc1; }}
    .linea .ca p b {{ color: {MARFIL}; }}
    .pie {{ border-top-color: #3a3029; }} .pie b {{ color: {MARFIL}; }}
    </style>""", unsafe_allow_html=True)


def tema_oscuro(fig, alto=470):
    """Estilo de los gráficos de las secciones de consulta (fondo blanco, rejilla gris)."""
    fig.update_layout(template="plotly_white", paper_bgcolor="white", plot_bgcolor="white", height=alto,
                      font=dict(family="Lato, Arial", color="#333"), separators=",.", hovermode="x unified",
                      legend=dict(orientation="h", y=-0.14, bgcolor="rgba(0,0,0,0)"),
                      margin=dict(l=60, r=24, t=30, b=50), hoverlabel=dict(bgcolor="white", bordercolor="#999"))
    fig.update_xaxes(gridcolor="#eee", linecolor="#999", showgrid=False, ticks="outside", tickcolor="#999")
    fig.update_yaxes(gridcolor="#e6e6e6", zerolinecolor="#999")
    return fig



# ------------------------------------------------------------------ datos en vivo (se actualizan solos)
@st.cache_data(ttl=900, show_spinner=False)
def mercados():
    """Últimos cierres de algunos precios internacionales que afectan al Ecuador (Yahoo Finance, con retraso)."""
    try:
        import yfinance as yf
    except Exception:
        return []
    T = [("Petróleo WTI", "CL=F", "USD/barril", 2), ("Petróleo Brent", "BZ=F", "USD/barril", 2), ("Oro", "GC=F", "USD/onza", 0),
         ("Bono del Tesoro EE.UU. 10 años", "^TNX", "%", 2), ("Índice del dólar (DXY)", "DX-Y.NYB", "puntos", 2), ("S&P 500", "^GSPC", "puntos", 0)]
    out = []
    for nom, tk, u, d in T:
        try:
            h = yf.Ticker(tk).history(period="1mo", interval="1d")["Close"].dropna()
            if len(h) >= 2:
                out.append(dict(n=nom, u=u, d=d, v=float(h.iloc[-1]), p=float(h.iloc[-2]), f=h.index[-1].strftime("%d-%m-%Y"),
                                serie=[float(x) for x in h.values]))
        except Exception:
            continue
    return out


@st.cache_data(ttl=1800, show_spinner=False)
def noticias(n=8):
    """Titulares recientes sobre la economía ecuatoriana (Google Noticias, RSS)."""
    import urllib.request, xml.etree.ElementTree as ET
    from email.utils import parsedate_to_datetime
    url = "https://news.google.com/rss/search?q=econom%C3%ADa+Ecuador&hl=es-419&gl=EC&ceid=EC:es-419"
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=8) as r:
            raiz = ET.fromstring(r.read())
    except Exception:
        return []
    MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]
    out = []
    for it in raiz.iter("item"):
        t, l, f, fu = it.findtext("title") or "", it.findtext("link") or "", it.findtext("pubDate") or "", it.findtext("source") or ""
        if fu and t.endswith(" - " + fu):
            t = t[: -len(" - " + fu)]
        try:
            dt = parsedate_to_datetime(f); fecha = f"{dt.day} {MESES[dt.month - 1]} {dt.year}"; orden = dt.timestamp()
        except Exception:
            fecha, orden = "", 0
        out.append(dict(t=t, l=l, fu=fu, f=fecha, o=orden))
    return sorted(out, key=lambda x: -x["o"])[:n]

# ================================================================== PORTADA DE CADA SEMANA
COLOR_SEMANA = ["#173f42", "#5b2618", "#24304a", "#3b4122", "#3d2338", "#1f3a2e"]


def portada_semana(s, preg, vinetas, i):
    """Portada animada de la semana: número que se dibuja, título que sube y las lecturas que corren abajo."""
    limpio = lambda t: re.sub(r"<[^>]+>", "", t)
    frases = [limpio(re.sub(r"\s*\(Gráfico[^)]*\)", "", v)) for v in vinetas] or [f"Semana {s['n']}: {s['titulo']}"]
    cinta = "".join(f"<span>{f}</span><i></i>" for f in frases)
    html = (PORTADA_SEMANA.replace("__FUENTES__", FUENTES_CSS).replace("__COLOR__", COLOR_SEMANA[i % len(COLOR_SEMANA)])
            .replace("__N__", f"{s['n']:02d}").replace("__SEM__", f"Semana {s['n']} · {i + 1} de {len(NUMS)}")
            .replace("__TITULO__", s["titulo"]).replace("__PREG__", limpio(preg)).replace("__CINTA__", cinta * 2)
            .replace("__NG__", str(len(s["figs"]))))
    for nombre, valor in dict(TINTA=TINTA, MARFIL=MARFIL, TERRA=TERRA, AZAFRAN=AZAFRAN).items():
        html = html.replace(f"__{nombre}__", valor)
    components.html(html, height=380, scrolling=False)


PORTADA_SEMANA = """<!doctype html><html><head><meta charset="utf-8"><link href="__FUENTES__" rel="stylesheet">
<style>
*{box-sizing:border-box;margin:0;padding:0}
body{background:__COLOR__;color:__MARFIL__;font-family:Lato,sans-serif;overflow:hidden;height:380px;position:relative}
.fondo{position:absolute;inset:0;background:radial-gradient(640px 300px at 90% 0%,rgba(227,167,47,.22),transparent 70%),
radial-gradient(520px 260px at 0% 120%,rgba(0,0,0,.35),transparent 70%);pointer-events:none}
.rejilla{position:absolute;inset:0;background-image:linear-gradient(rgba(255,255,255,.04) 1px,transparent 1px),
linear-gradient(90deg,rgba(255,255,255,.04) 1px,transparent 1px);background-size:44px 44px;mask-image:linear-gradient(90deg,transparent,#000 60%)}
.cuerpo{position:relative;display:flex;gap:34px;align-items:flex-start;padding:52px 42px 0}
svg.num{flex:0 0 auto;width:210px;height:170px}
svg.num text{font-family:Newsreader,serif;font-weight:900;font-size:170px;fill:transparent;stroke:__AZAFRAN__;stroke-width:1.6;
stroke-dasharray:900;stroke-dashoffset:900;animation:traza 2.2s .1s ease-out forwards}
@keyframes traza{to{stroke-dashoffset:0}}
.eti{font-size:12px;letter-spacing:.24em;text-transform:uppercase;color:__AZAFRAN__;font-weight:800;opacity:0;animation:sube .7s .2s forwards}
h1{font-family:Newsreader,serif;font-weight:900;font-size:46px;line-height:1.02;margin:12px 0 14px;letter-spacing:-.02em;opacity:0;animation:sube .8s .35s forwards}
.preg{font-family:Newsreader,serif;font-style:italic;font-weight:500;font-size:22px;line-height:1.35;color:#f0d79f;max-width:820px;opacity:0;animation:sube .8s .6s forwards}
.meta{margin-top:16px;font-size:12px;color:rgba(244,238,228,.65);letter-spacing:.08em;text-transform:uppercase;opacity:0;animation:sube .8s .8s forwards}
.meta b{color:__MARFIL__}
@keyframes sube{from{opacity:0;transform:translateY(16px)}to{opacity:1;transform:none}}
.cinta{position:absolute;left:0;right:0;bottom:0;border-top:1px solid rgba(255,255,255,.12);background:rgba(0,0,0,.22);
white-space:nowrap;overflow:hidden;padding:13px 0;font-size:14px;color:rgba(244,238,228,.85)}
.cinta .mov{display:inline-block;animation:corre 70s linear infinite}
.cinta span{margin:0 18px}.cinta i{display:inline-block;width:6px;height:6px;border-radius:50%;background:__AZAFRAN__;vertical-align:2px}
.cinta:hover .mov{animation-play-state:paused}
@keyframes corre{from{transform:translateX(0)}to{transform:translateX(-50%)}}
@media (max-width:760px){
 .cuerpo{flex-direction:column;gap:0;padding:22px 20px 0}
 svg.num{width:96px;height:78px}
 h1{font-size:27px;margin:8px 0 10px}
 .preg{font-size:16px}
 .meta{display:none}
 .cinta{font-size:12.5px;padding:10px 0}
}
</style></head><body><div class="fondo"></div><div class="rejilla"></div>
<div class="cuerpo"><svg class="num" viewBox="0 0 210 170"><text x="0" y="150">__N__</text></svg>
<div><div class="eti">__SEM__</div><h1>__TITULO__</h1><div class="preg">__PREG__</div>
<div class="meta"><b>__NG__</b> gráficos interactivos · pase el mouse sobre la cinta para detenerla</div></div></div>
<div class="cinta"><div class="mov">__CINTA__</div></div>
</body></html>"""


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
    kt = list(k) + [dict(n=m["n"], u=m["u"], v=m["v"], dv=m["v"] - m["p"], a=m["f"][:5], b=1, d=m["d"]) for m in mercados()]
    html = (PORTADA.replace("__KPI__", json.dumps(k, ensure_ascii=False)).replace("__KT__", json.dumps(kt, ensure_ascii=False))
            .replace("__PTS__", json.dumps(pts))
            .replace("__FUENTES__", FUENTES_CSS).replace("__ACT__", ACTUALIZACION))
    for nombre, valor in dict(TINTA=TINTA, TINTA2=TINTA2, MARFIL=MARFIL, TERRA=TERRA, AZAFRAN=AZAFRAN, PETROLEO=PETROLEO).items():
        html = html.replace(f"__{nombre}__", valor)
    components.html(html, height=740, scrolling=False)


PORTADA = """<!doctype html><html><head><meta charset="utf-8"><link href="__FUENTES__" rel="stylesheet">
<style>
*{box-sizing:border-box;margin:0;padding:0}
body{background:__TINTA__;color:__MARFIL__;font-family:Lato,sans-serif;overflow:hidden}
.cinta{border-bottom:1px solid #3a3029;white-space:nowrap;overflow:hidden;font-size:13px;padding:10px 0;color:#cbbfae}
.cinta .mov{display:inline-block;animation:corre 38s linear infinite}
.cinta span{margin:0 26px}.cinta b{color:__MARFIL__;font-weight:700;margin-left:6px}.up{color:#7fc28a}.dn{color:#e8836a}
@keyframes corre{from{transform:translateX(0)}to{transform:translateX(-50%)}}
.fondo{position:absolute;inset:0;background:radial-gradient(700px 300px at 88% 10%,rgba(196,83,47,.38),transparent 70%),
radial-gradient(600px 260px at 10% 110%,rgba(30,107,111,.5),transparent 70%);pointer-events:none}
.cuerpo{position:relative;padding:38px 42px 0}
.eti{font-size:12px;letter-spacing:.24em;text-transform:uppercase;color:__AZAFRAN__;font-weight:800;opacity:0;animation:sube .8s .1s forwards}
h1{font-family:Newsreader,serif;font-weight:900;font-size:64px;line-height:.98;margin:14px 0 16px;letter-spacing:-.02em;opacity:0;animation:sube .9s .25s forwards}
h1 em{font-style:italic;font-weight:500;color:__AZAFRAN__}
p.lead{max-width:640px;color:#cbbfae;font-size:17px;line-height:1.6;opacity:0;animation:sube .9s .45s forwards}
@keyframes sube{from{opacity:0;transform:translateY(18px)}to{opacity:1;transform:none}}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(118px,1fr));gap:0;margin-top:30px;border-top:1px solid #3a3029}
.kpi{padding:16px 14px 4px 0;border-right:1px solid #3a3029;padding-left:14px}.kpi:first-child{padding-left:0}.kpi:last-child{border-right:0}
.kpi .n{font-size:11px;letter-spacing:.14em;text-transform:uppercase;color:#a3978a;font-weight:700}
.kpi .v{font-family:Newsreader,serif;font-size:36px;font-weight:700;margin:6px 0 2px}.kpi .v small{font-family:Lato;font-size:13px;color:#a3978a;margin-left:4px;font-weight:600}
.kpi .d{font-size:12px;font-weight:700}
.graf{position:absolute;left:0;right:0;bottom:0;height:190px}
.graf svg{width:100%;height:100%}
.linea{fill:none;stroke:__AZAFRAN__;stroke-width:2.2;stroke-dasharray:4000;stroke-dashoffset:4000;animation:dibuja 3.2s .6s ease-out forwards}
.area{opacity:0;animation:aparece 1.5s 2.4s forwards}
@keyframes dibuja{to{stroke-dashoffset:0}}@keyframes aparece{to{opacity:1}}
@media (max-width:760px){
 .cinta{font-size:12px;padding:8px 0}
 .cuerpo{padding:24px 20px 0}
 .eti{font-size:10px;letter-spacing:.18em}
 h1{font-size:38px;margin:10px 0 12px}
 p.lead{display:none}
 .kpis{grid-template-columns:1fr 1fr;margin-top:14px}
 .kpi{border-right:0;border-bottom:1px solid #3a3029;padding:10px 8px 8px 0!important}
 .kpi:nth-child(odd){border-right:1px solid #3a3029}.kpi:nth-child(even){padding-left:12px!important}
 .kpi .n{font-size:9.5px;letter-spacing:.1em}.kpi .v{font-size:26px;margin:3px 0 1px}.kpi .d{font-size:10.5px}
 .graf{height:120px}.leyenda{display:none}
}
.tip{position:absolute;pointer-events:none;background:__TINTA2__;border:1px solid __AZAFRAN__;color:__MARFIL__;font-size:12px;padding:6px 9px;border-radius:3px;opacity:0;transition:opacity .15s;white-space:nowrap}
.leyenda{position:absolute;right:42px;bottom:166px;font-size:11px;color:#a3978a;letter-spacing:.08em;text-transform:uppercase}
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
const K=__KPI__, KT=__KT__, P=__PTS__;
const f=(v,d)=>v.toLocaleString('es-ES',{minimumFractionDigits:d,maximumFractionDigits:d,useGrouping:true});
let cinta="";for(const k of KT){const up=k.dv>=0,bien=k.dv*k.b>0;cinta+=`<span>${k.n} ${k.a}<b>${f(k.v,k.d)} ${k.u}</b> <span class="${bien?'up':'dn'}" style="margin:0">${up?'▲':'▼'} ${f(Math.abs(k.dv),k.d)}</span></span>`;}
document.getElementById("mov").innerHTML=cinta+cinta+cinta+cinta;
const kp=document.getElementById("kpis");
for(const k of K){const bien=k.dv*k.b>0;kp.insertAdjacentHTML("beforeend",`<div class="kpi"><div class="n">${k.n} · ${k.a}</div>
<div class="v"><span data-v="${k.v}" data-d="${k.d}">0</span><small>${k.u}</small></div>
<div class="d ${bien?'up':'dn'}">${k.dv>=0?'▲':'▼'} ${f(Math.abs(k.dv),k.d)} frente a ${k.a-1}</div></div>`);}
document.querySelectorAll("[data-v]").forEach(el=>{const v=+el.dataset.v,d=+el.dataset.d,t0=performance.now(),T=1600;
 const paso=t=>{const x=Math.min(1,(t-t0)/T),e=1-Math.pow(1-x,3);el.textContent=f(v*e,d);if(x<1)requestAnimationFrame(paso);};
 setTimeout(()=>requestAnimationFrame(paso),500);});
// gráfico del crecimiento
const W=1200,H=(window.innerWidth<760?120:190),pad=10,ys=P.map(p=>p[1]),mn=Math.min(...ys,-8),mx=Math.max(...ys,15);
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

    # -------- indicadores clave, mercados y noticias
    c_izq, c_der = st.columns([7, 5], gap="large")
    FILAS = [("NY.GDP.MKTP.KD.ZG", "Crecimiento del PIB real", "%", 1, 1), ("NY.GDP.PCAP.PP.KD", "PIB per cápita (PPA)", "USD", 0, 1),
             ("FP.CPI.TOTL.ZG", "Inflación anual", "%", 1, -1), ("INEC.DESEMP", "Tasa de desempleo", "%", 1, -1),
             ("INEC.EMP_ADEC", "Empleo adecuado", "% de la PEA", 1, 1), ("BN.CAB.XOKA.GD.ZS", "Cuenta corriente", "% del PIB", 1, 1),
             ("IMF.GGXWDG_NGDP", "Deuda pública", "% del PIB", 1, -1), ("FI.RES.TOTL.MO", "Reservas internacionales", "meses de import.", 1, 1),
             ("BX.TRF.PWKR.DT.GD.ZS", "Remesas recibidas", "% del PIB", 1, 1), ("BX.KLT.DINV.WD.GD.ZS", "Inversión extranjera directa", "% del PIB", 1, 1),
             ("BCE.EXP_TOTAL", "Exportaciones de bienes", "millones USD", 0, 1)]
    filas = ""
    for cod, nom, uni, dec, bueno in FILAS:
        s_ = serie_ecu(cod)
        if len(s_) < 2:
            continue
        dv = s_.iloc[-1] - s_.iloc[-2]
        cl = "igual" if abs(dv) < 1e-9 else ("sube" if dv * bueno > 0 else "baja")
        filas += (f"<tr><td>{nom}</td><td class='v'>{num(s_.iloc[-1], dec)}</td><td>{num(s_.iloc[-2], dec)}</td>"
                  f"<td class='{cl}'>{'+' if dv > 0 else ''}{num(dv, dec)}</td><td>{int(s_.index[-1])}</td><td class='u'>{uni}</td></tr>")
    if "embi_anual" in NS:
        e = NS["embi_anual"]["ECU"].dropna(); e = e[e.index <= 2025]
        dv = e.iloc[-1] - e.iloc[-2]
        filas += (f"<tr><td>Riesgo país (EMBIG, promedio)</td><td class='v'>{num(e.iloc[-1], 0)}</td><td>{num(e.iloc[-2], 0)}</td>"
                  f"<td class='{'baja' if dv > 0 else 'sube'}'>{'+' if dv > 0 else ''}{num(dv, 0)}</td><td>{int(e.index[-1])}</td><td class='u'>puntos básicos</td></tr>")
    c_izq.markdown(f"<div class='sec-tit'>Indicadores clave del Ecuador<small>Datos anuales · {ACTUALIZACION}</small></div>"
                   f"<table class='ind'><tr><th>Indicador</th><th>Último</th><th>Anterior</th><th>Cambio</th><th>Año</th><th>Unidad</th></tr>{filas}</table>"
                   "<div class='aviso'>Verde: cambio favorable frente al año anterior; rojo: desfavorable. Fuentes: Banco Mundial, FMI, BCE, INEC y BCRP.</div>",
                   unsafe_allow_html=True)

    mk = mercados()
    if mk:
        fm = ""
        for m in mk:
            dv = m["v"] - m["p"]; pc = dv / m["p"] * 100
            fm += (f"<tr><td>{m['n']}</td><td class='v'>{num(m['v'], m['d'])}</td>"
                   f"<td class='{'sube' if dv >= 0 else 'baja'}'>{'+' if dv >= 0 else ''}{num(pc, 2)} %</td><td class='u'>{m['u']}</td></tr>")
        c_der.markdown(f"<div class='sec-tit'>Mercados internacionales<small>Cierre del {mk[0]['f']}</small></div>"
                       f"<table class='ind'><tr><th>Precio</th><th>Último</th><th>Var. diaria</th><th>Unidad</th></tr>{fm}</table>"
                       "<div class='aviso'>Precios con retraso. Fuente: Yahoo Finance. Se actualizan cada 15 minutos.</div>", unsafe_allow_html=True)
    nt = noticias()
    if nt:
        lista = "".join(f"<div class='noti'><a href='{x['l']}' target='_blank' rel='noopener'>{x['t']}</a>"
                        f"<div class='m'>{x['fu']}{' · ' + x['f'] if x['f'] else ''}</div></div>" for x in nt)
        c_der.markdown(f"<div class='sec-tit'>Noticias económicas<small>Google Noticias</small></div>{lista}"
                       "<div class='aviso'>Titulares de medios externos; se actualizan cada 30 minutos.</div>", unsafe_allow_html=True)
    if not mk and not nt:
        c_der.markdown("<div class='sec-tit'>Mercados y noticias</div><div class='aviso'>No se pudo conectar con las fuentes en este momento.</div>",
                       unsafe_allow_html=True)

    # -------- datos destacados
    datos = []

    def agrega(f):
        try:
            datos.append(f())
        except Exception:
            pass

    GRIS = "#e8e0d4"

    def barras_h(vals, etiquetas, resaltar):
        mx = max(vals); h = 13; svg = ""
        for k, (v, e) in enumerate(zip(vals, etiquetas)):
            w = v / mx * 150; col = TERRA if k == resaltar else "#cfc4b5"
            svg += (f"<text x='0' y='{k * (h + 5) + 10}' font-size='10' fill='#6a6158'>{e}</text>"
                    f"<rect x='34' y='{k * (h + 5)}' width='{w:.1f}' height='{h}' fill='{col}'/>"
                    f"<text x='{38 + w:.1f}' y='{k * (h + 5) + 10}' font-size='10' fill='#6a6158'>{num(v / 1000, 1)}k</text>")
        return f"<svg width='100%' height='{len(vals) * (h + 5)}' viewBox='0 0 230 {len(vals) * (h + 5)}'>{svg}</svg>"

    def dos_barras(a, b, ea, eb, col_a=TERRA, col_b=PETROLEO):
        mx = max(a, b)
        fila = lambda y, v, e, c: (f"<text x='0' y='{y + 11}' font-size='10' fill='#6a6158'>{e}</text>"
                                   f"<rect x='70' y='{y}' width='{max(v / mx * 150, 2):.1f}' height='14' fill='{c}'/>")
        return f"<svg width='100%' height='38' viewBox='0 0 230 38'>{fila(0, a, ea, col_a)}{fila(20, b, eb, col_b)}</svg>"

    def anillo(p0, p1, e0, e1):
        c = 2 * np.pi * 26
        arco = lambda p, r, col: (f"<circle cx='34' cy='34' r='{r}' fill='none' stroke='{GRIS}' stroke-width='7'/>"
                                  f"<circle cx='34' cy='34' r='{r}' fill='none' stroke='{col}' stroke-width='7' stroke-dasharray='{p / 100 * 2 * np.pi * r:.1f} 999' transform='rotate(-90 34 34)'/>")
        return (f"<svg width='100%' height='70' viewBox='0 0 230 70'>{arco(p0, 26, '#cfc4b5')}{arco(p1, 16, TERRA)}"
                f"<circle cx='84' cy='24' r='4' fill='#cfc4b5'/><text x='94' y='28' font-size='11' fill='#6a6158'>{e0}</text>"
                f"<circle cx='84' cy='44' r='4' fill='{TERRA}'/><text x='94' y='48' font-size='11' fill='{TERRA}'>{e1}</text></svg>")

    def progreso(a, b, ea, eb):
        return (f"<svg width='100%' height='34' viewBox='0 0 230 34'><rect x='0' y='8' width='230' height='10' fill='{GRIS}'/>"
                f"<rect x='0' y='8' width='{b * 2.3:.1f}' height='10' fill='{PETROLEO}'/><rect x='0' y='8' width='{a * 2.3:.1f}' height='10' fill='{TERRA}'/>"
                f"<text x='0' y='32' font-size='10' fill='{TERRA}'>{ea}</text><text x='230' y='32' font-size='10' fill='{PETROLEO}' text-anchor='end'>{eb}</text></svg>")

    def spark(serie, ultimo=False):
        v = serie.values; x = np.linspace(0, 230, len(v)); y = 50 - (v - v.min()) / (v.max() - v.min()) * 46
        d = "M" + " L".join(f"{a:.1f} {b:.1f}" for a, b in zip(x, y))
        k = len(v) - 1 if ultimo else int(np.argmax(v))
        return (f"<svg width='100%' height='56' viewBox='0 0 230 56'><path d='{d}' fill='none' stroke='{TINTA}' stroke-width='1.2'/>"
                f"<circle cx='{x[k]:.1f}' cy='{y[k]:.1f}' r='4' fill='{TERRA}'/></svg>")

    def puntos(n):
        svg = "".join(f"<circle cx='{(k % 25) * 9 + 4}' cy='{(k // 25) * 9 + 4}' r='3.2' fill='{TERRA if k < n else GRIS}'/>" for k in range(100))
        return f"<svg width='100%' height='38' viewBox='0 0 225 38'>{svg}</svg>"

    def d1():
        p = anual[(anual["Código"] == "NY.GDP.PCAP.PP.KD") & anual["ISO3"].isin(["ECU", "COL", "PER", "CHL", "MEX"])].dropna(subset=["Valor"])
        a = int(p[p["ISO3"] == "ECU"]["Año"].max()); p = p[p["Año"] == a].drop_duplicates("ISO3").set_index("ISO3")["Valor"].sort_values(ascending=False)
        pos = list(p.index).index("ECU") + 1
        viz = barras_h(list(p.values), [NOMBRES.get(i, i)[:3] for i in p.index], pos - 1)
        return (f"<span>$</span>{num(p['ECU'], 0)}", f"PIB per cápita PPA en {a}: puesto {pos} de {len(p)} frente a Colombia, Perú, Chile y México.", "Banco Mundial", viz)

    def d2():
        s = serie_ecu("FP.CPI.TOTL.ZG"); a, b = s.loc[1990:1999].mean(), s.loc[2003:].mean()
        return (f"{num(a, 0)}<span>%</span> a {num(b, 1)}<span>%</span>",
                f"Inflación promedio de los noventa frente a la de 2003–{int(s.index[-1])}, después de la dolarización.", "Banco Mundial",
                dos_barras(a, b, "1990–1999", f"2003–{int(s.index[-1])}"))

    def d3():
        c, cr, de = serie_ecu("BCE.EXP_CAMARON"), serie_ecu("BCE.EXP_CRUDO"), serie_ecu("BCE.EXP_DERIV")
        a = int(c.index[-1]); pe = cr[a] + de.get(a, 0)
        return (f"{num(c[a] / 1000, 1)}<span> mil M</span>",
                f"dólares exportó el camarón en {a}, más que el petróleo ({num(pe / 1000, 1)} mil millones).", "Banco Central del Ecuador",
                dos_barras(c[a], pe, "Camarón", "Petróleo"))

    def d4():
        t, cr, de = serie_ecu("BCE.EXP_TOTAL"), serie_ecu("BCE.EXP_CRUDO"), serie_ecu("BCE.EXP_DERIV")
        w = ((cr + de.reindex(cr.index).fillna(0)) / t * 100).dropna()
        return (f"{num(w[2008], 0)}<span>%</span> a {num(w.iloc[-1], 0)}<span>%</span>",
                f"Peso del petróleo en las exportaciones de bienes, de 2008 a {int(w.index[-1])}.", "Banco Central del Ecuador",
                anillo(w[2008], w.iloc[-1], f"2008: {num(w[2008], 0)} %", f"{int(w.index[-1])}: {num(w.iloc[-1], 0)} %"))

    def d5():
        r, m = serie_ecu("BX.TRF.PWKR.DT.GD.ZS"), serie_ecu("BX.TRF.PWKR.CD.DT")
        a = int(r.index[-1])
        return (f"{num(r[a])}<span>%</span>", f"del PIB llegó en remesas en {a}: unos {num(m[a] / 1000, 1)} mil millones de dólares enviados por migrantes.",
                "Banco Mundial", spark(r.loc[2000:], ultimo=True))

    def d6():
        e = NS["tm"]["EMBI_ECU"].dropna()
        return (f"{num(e.max(), 0)}<span> pb</span>", f"Récord del riesgo país ({e.idxmax():%m-%Y}). Cada 100 puntos equivalen a 1 punto de interés adicional frente a EE.UU.",
                "BCRP · EMBIG", spark(e))

    def d7():
        s = serie_ecu("IT.NET.USER.ZS")
        return (f"{num(s[2014], 0)}<span>%</span> a {num(s.iloc[-1], 0)}<span>%</span>", f"Personas que usan Internet, de 2014 a {int(s.index[-1])}.", "Banco Mundial",
                progreso(s[2014], s.iloc[-1], f"2014: {num(s[2014], 0)} %", f"{int(s.index[-1])}: {num(s.iloc[-1], 0)} %"))

    def d8():
        ad, de = serie_ecu("INEC.EMP_ADEC"), serie_ecu("INEC.DESEMP")
        a = int(ad.index[-1])
        return (f"{num(ad[a], 0)}<span> de 100</span>", f"trabajadores tienen empleo adecuado ({a}), aunque el desempleo es solo {num(de[a])} %.", "INEC",
                puntos(round(ad[a])))

    for f in (d1, d2, d3, d4, d5, d6, d7, d8):
        agrega(f)
    tarj = "".join(f"<div class='dest'><div class='big'>{big}</div><div class='viz'>{viz}</div><div class='tx'>{tx}</div><div class='fu'>Fuente: {fu}</div></div>"
                   for big, tx, fu, viz in datos)
    st.markdown(f"<div class='sec-tit'>Datos destacados<small>Cifras de la base de datos del proyecto</small></div><div class='destacados'>{tarj}</div>",
                unsafe_allow_html=True)

    # -------- análisis por semana
    items = ""
    for s_ in SEMANAS:
        preg, _, _ = partes(s_["texto"])
        items += (f"<a class='art' href='?semana={s_['n']}&de=0' target='_self'><div class='k'>Semana {s_['n']}</div><h4>{s_['titulo']}</h4>"
                  f"<p>{preg or 'Gráficos y datos de la semana.'}</p></a>")
    st.markdown(f"<div class='sec-tit'>Análisis por semana<small>{len(SEMANAS)} temas del curso</small></div><div class='indice'>{items}</div>",
                unsafe_allow_html=True)

    # -------- herramientas de datos
    HERR = [(2, "Explorador de indicadores", f"{anual['Código'].nunique()} indicadores anuales por país y período."),
            (3, "Comparador de países", "Mapa, ranking y tarjeta de puntaje frente a Colombia, Perú y Chile."),
            (4, "Ecuador en cifras", "Ficha del país por temas, con la evolución de cada indicador."),
            (5, "Cronología de choques", f"{len(cronologia())} episodios desde 1973 y su efecto en el crecimiento."),
            (6, "Glosario", "Los conceptos de macroeconomía usados en el sitio."),
            (7, "Metodología", "Fuentes, procesamiento de los datos y forma de citar.")]
    st.markdown("<div class='sec-tit'>Herramientas de datos</div><div class='herr'>" +
                "".join(f"<a href='?p={k}&de=0' target='_self'><b>{t}</b><span>{d}</span></a>" for k, t, d in HERR) + "</div>",
                unsafe_allow_html=True)
    pie()

# ================================================================== DASHBOARD POR SEMANAS
elif pagina == PAGINAS[1]:
    if st.session_state.semana not in NUMS:
        st.session_state.semana = NUMS[0]
    s = SEMANAS[NUMS.index(st.session_state.semana)]
    i = NUMS.index(s["n"])
    preg, vinetas, resp = partes(s["texto"])
    sin_ref = lambda v: re.sub(r"\s*\(Gráficos?[^)]*\)", "", v)
    st.markdown(f"<div class='miga'><a href='?p=0' target='_self'>Inicio</a> &rsaquo; Dashboard &rsaquo; Semana {s['n']}</div>"
                f"<div class='art-cab'><div class='kick'>Semana {s['n']} · {i + 1} de {len(NUMS)}</div><h1>{s['titulo']}</h1>"
                + (f"<p class='dek'>{preg}</p>" if preg else "") +
                f"<div class='firma'>{CREDITOS.replace(' · ', ' y ')} · Datos a {ACTUALIZACION} · {len(s['figs'])} gráficos</div></div>",
                unsafe_allow_html=True)
    c1, _ = st.columns([2, 3])
    c1.selectbox("Ir a otra semana", NUMS, key="semana", format_func=lambda n: f"Semana {n}: {TITULOS.get(n, '')}")
    if resp:
        st.markdown(f"<div class='art-res'>{resp}</div>", unsafe_allow_html=True)
    if s["figs"]:
        for k, fig in enumerate(s["figs"], 1):
            lect = [sin_ref(v) for v in vinetas if re.search(rf"Gráficos?\s+[^)]*\b{s['n']}\.{k}\b", v)]
            st.markdown(f"<div class='fig-cab'><div class='n'>Gráfico {s['n']}.{k}</div>" + "".join(f"<p>{x}</p>" for x in lect) + "</div>",
                        unsafe_allow_html=True)
            st.plotly_chart(estilo_pagina(fig), use_container_width=True, theme=None, config={"displayModeBar": False})
        st.markdown("<div class='girar'>En el celular, gire la pantalla para ver mejor los gráficos.</div>", unsafe_allow_html=True)
    else:
        st.info("Los gráficos de esta semana están en preparación.")
    if s["errores"]:
        with st.expander("Avisos al ejecutar el código de esta semana"):
            for e in s["errores"]:
                st.code(e)
    izq = (f"<a href='?semana={NUMS[i - 1]}' target='_self'><small>&larr; Semana anterior</small><b>{SEMANAS[i - 1]['titulo']}</b></a>"
           if i > 0 else "<span></span>")
    der = (f"<a href='?semana={NUMS[i + 1]}' target='_self' style='text-align:right'><small>Semana siguiente &rarr;</small><b>{SEMANAS[i + 1]['titulo']}</b></a>"
           if i < len(NUMS) - 1 else "<span></span>")
    st.markdown(f"<div class='art-nav'>{izq}{der}</div>", unsafe_allow_html=True)
    pie()

# ================================================================== EXPLORADOR
elif pagina == PAGINAS[2]:
    modo_oscuro()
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
                fig.add_vrect(x0=a - .5, x1=a + .5, fillcolor="#999", opacity=.15, line_width=0, layer="below")
    tema_oscuro(fig).update_layout(barmode="group", yaxis_type="log" if log else "linear")
    st.plotly_chart(fig, use_container_width=True, theme=None)
    info = cat[cat["Código"] == cod].iloc[0]
    st.caption(f"Fuente: {info['Fuente']} · Código: {cod}" + (" · Franjas: años de recesión en Ecuador (PIB real < 0)" if rec else ""))
    with st.expander("Ver la tabla de datos"):
        st.dataframe(tabla.rename(columns=NOMBRES).round(2), use_container_width=True)
    pie()

# ================================================================== COMPARADOR
elif pagina == PAGINAS[3]:
    modo_oscuro()
    banda("Comparador", "¿Dónde está el Ecuador frente a los demás?",
          "Primero, una tarjeta de puntaje con seis dimensiones; después, cualquier indicador en el mapa y en el ranking.")

    # -------- tarjeta de puntaje: Ecuador frente a Colombia, Perú y Chile
    P4 = ["ECU", "COL", "PER", "CHL"]
    def ultimo_valor(cod, prom=None):
        d = anual[(anual["Código"] == cod) & anual["ISO3"].isin(P4)].dropna(subset=["Valor"]).drop_duplicates(["ISO3", "Año"])
        t = d.pivot_table(index="Año", columns="ISO3", values="Valor")
        if prom:
            return t.loc[prom[0]:prom[1]].mean(), f"promedio {prom[0]}–{prom[1]}"
        a = int(t.dropna(how="any").index.max()) if t.dropna(how="any").size else int(t.index.max())
        return t.loc[a], str(a)
    DIM = [("Crecimiento del PIB", "NY.GDP.MKTP.KD.ZG", (2015, 2025), True, "%"),
           ("Inflación baja", "FP.CPI.TOTL.ZG", (2015, 2025), False, "%"),
           ("Ingreso por persona", "NY.GDP.PCAP.PP.KD", None, True, "USD PPA"),
           ("Deuda pública baja", "IMF.GGXWDG_NGDP", None, False, "% PIB"),
           ("Reservas", "FI.RES.TOTL.MO", None, True, "meses"),
           ("Preparación para la IA", "IMF.AI_PI", None, True, "índice")]
    filas = []
    for nom, cod, prom, alto, uni in DIM:
        try:
            v, per = ultimo_valor(cod, prom)
            v = v.reindex(P4).dropna()
            if "ECU" not in v or len(v) < 3:
                continue
            pts = (v - v.min()) / (v.max() - v.min()) if v.max() > v.min() else v * 0 + .5
            pts = 20 + 80 * (pts if alto else 1 - pts)          # el peor de los cuatro = 20, el mejor = 100
            filas.append(dict(nom=nom, per=per, uni=uni, v=v, pts=pts, pos=int(v.rank(ascending=not alto)["ECU"]), n=len(v)))
        except Exception:
            pass
    if filas:
        c1, c2 = st.columns([3, 2])
        th = [f["nom"] for f in filas] + [filas[0]["nom"]]
        fig = go.Figure()
        for iso, col, w, fill in [("CHL", COLORES["CHL"], 1.4, None), ("PER", COLORES["PER"], 1.4, None), ("COL", COLORES["COL"], 1.4, None),
                                  ("ECU", COLORES["ECU"], 3, "toself")]:
            r = [f["pts"].get(iso, np.nan) for f in filas]
            cd = [f"{num(f['v'].get(iso, np.nan), 2 if f['uni'] == 'índice' else (0 if f['uni'] == 'USD PPA' else 1))} {f['uni']}" for f in filas]
            fig.add_trace(go.Scatterpolar(r=r + r[:1], theta=th, name=NOMBRES.get(iso, iso), mode="lines+markers", customdata=cd + cd[:1],
                                          line=dict(color=col, width=w), marker=dict(size=7 if iso == "ECU" else 4),
                                          fill=fill, fillcolor="rgba(178,58,31,.12)",
                                          hovertemplate=NOMBRES.get(iso, iso) + " · %{theta}: %{customdata}<extra></extra>"))
        fig.update_layout(polar=dict(bgcolor="white", radialaxis=dict(range=[0, 100], showticklabels=False, gridcolor="#ddd", linecolor="#ddd"),
                                     angularaxis=dict(gridcolor="#ddd", linecolor="#bbb", tickfont=dict(size=12, color="#333"))),
                          paper_bgcolor="white", height=470, margin=dict(l=70, r=70, t=30, b=40), font=dict(family="Lato", color="#333"),
                          legend=dict(orientation="h", y=-0.08, x=.5, xanchor="center"), showlegend=True)
        c1.markdown("<div class='rotulo'>Tarjeta de puntaje</div><div class='titulo'>"
                    "Ecuador frente a Colombia, Perú y Chile</div>", unsafe_allow_html=True)
        c1.plotly_chart(fig, use_container_width=True, theme=None, config={"displayModeBar": False})
        lista = ""
        for f in filas:
            col = "#2e7d32" if f["pos"] == 1 else (COLORES["ECU"] if f["pos"] == f["n"] else "#333")
            val = num(f["v"]["ECU"], 2 if f["uni"] == "índice" else (0 if f["uni"] == "USD PPA" else 1))
            lista += (f"<div class='punt'><div class='pos' style='color:{col}'>{f['pos']}<span>/{f['n']}</span></div>"
                      f"<div><div class='nd'>{f['nom']}</div><div class='vd'>Ecuador: {val} {f['uni']} · {f['per']}</div></div></div>")
        c2.markdown(f"<div style='margin-top:86px'>{lista}</div><p class='nota-p'>Puesto de Ecuador entre los cuatro países (1 = mejor). "
                    "En el gráfico, en cada eje el borde exterior es el mejor de los cuatro y el centro, el peor. El empleo no se incluye porque la base solo tiene "
                    "datos comparables de desempleo para Ecuador.</p>", unsafe_allow_html=True)
        st.write("")
    st.markdown("<div class='rotulo'>Mapa y ranking</div><div class='titulo'>Elija un indicador</div>",
                unsafe_allow_html=True)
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
    LATAM = ["ECU", "COL", "PER", "CHL", "MEX", "ARG", "VEN", "BRA", "BOL", "URY", "PRY"]
    vl = v[v.index.isin(LATAM)]
    if len(vl) >= 2:
        mapa = go.Figure(go.Choropleth(locations=vl.index, z=vl.values, locationmode="ISO-3",
                                       colorscale=[[0, "#f2e6d9"], [.5, "#d98e5f"], [1, "#7a1f0f"]],
                                       marker_line_color=["#111" if i == "ECU" else "white" for i in vl.index],
                                       marker_line_width=[3 if i == "ECU" else .6 for i in vl.index],
                                       text=[NOMBRES.get(i, i) for i in vl.index], hovertemplate="%{text}: %{z:,.2f}<extra></extra>",
                                       colorbar=dict(thickness=10, len=.6, tickfont=dict(color="#333"), outlinewidth=0, x=.02, xanchor="left")))
        mapa.update_geos(projection_type="mercator", lonaxis_range=[-118, -32], lataxis_range=[-56, 33], bgcolor="white",
                         showland=True, landcolor="#eeeeee", showcountries=True, countrycolor="white", showocean=True, oceancolor="white",
                         showlakes=False, showframe=False, coastlinecolor="#cccccc")
        mapa.update_layout(height=620, margin=dict(l=0, r=0, t=0, b=0), paper_bgcolor="white", font=dict(family="Lato", color="#333"),
                           hoverlabel=dict(bgcolor="white", bordercolor="#999"))
        m1, m2 = st.columns([3, 2])
        m1.plotly_chart(mapa, use_container_width=True, theme=None, config={"displayModeBar": False})
        zona = m2
    else:
        zona = st
    fig = go.Figure(go.Bar(x=v.values, y=[NOMBRES.get(i, i) for i in v.index], orientation="h",
                           marker_color=[COLORES["ECU"] if i == "ECU" else "#b9b9b9" for i in v.index],
                           text=[num(x, 1) for x in v.values], textposition="outside", cliponaxis=False,
                           hovertemplate="%{y}: %{x:,.2f}<extra></extra>"))
    tema_oscuro(fig, alto=max(320, 120 + 44 * len(v))).update_layout(hovermode="closest", margin=dict(l=110, r=60, t=20, b=40))
    zona.plotly_chart(fig, use_container_width=True, theme=None, config={"displayModeBar": False})
    if "ECU" in v.index:
        pos = int(v.rank(ascending=False)["ECU"])
        st.markdown(f"<div class='lectura'>En {anio}, Ecuador registra <b>{num(v['ECU'], 2)}</b> y ocupa el puesto <b>{pos} de {len(v)}</b> "
                    f"(de mayor a menor). El promedio de los demás países es {num(v.drop('ECU').mean(), 2)}.</div>", unsafe_allow_html=True)
    pie()

# ================================================================== ECUADOR EN CIFRAS
elif pagina == PAGINAS[4]:
    banda("Ficha de país", "Ecuador en cifras", "Las cifras clave por tema: el último dato, cuánto cambió en diez años y su evolución desde 2000.")
    TEMAS = {"Producción": ["NY.GDP.MKTP.KD.ZG", "NY.GDP.PCAP.PP.KD", "NE.GDI.FTOT.ZS", "NV.AGR.TOTL.ZS", "NV.IND.MANF.ZS", "NV.SRV.TOTL.ZS"],
             "Empleo": ["INEC.DESEMP", "INEC.EMP_ADEC", "INEC.SUBEMP", "INEC.INFORMAL", "SL.EMP.VULN.ZS"],
             "Precios y finanzas": ["FP.CPI.TOTL.ZG", "FR.INR.LEND", "FR.INR.RINR", "FD.AST.PRVT.GD.ZS"],
             "Sector público": ["IMF.GGXWDG_NGDP", "IMF.GGR_NGDP", "IMF.GGX_NGDP", "BCE.SPNF_RES", "BCE.SPNF_ING_PETRO"],
             "Sector externo": ["BN.CAB.XOKA.GD.ZS", "BX.TRF.PWKR.DT.GD.ZS", "BX.KLT.DINV.WD.GD.ZS", "FI.RES.TOTL.MO", "BCE.EXP_TOTAL", "BCE.EXP_CAMARON"],
             "Tecnología y capital humano": ["IT.NET.USER.ZS", "IT.NET.BBND.P2", "SE.TER.ENRR", "SL.GDP.PCAP.EM.KD", "IMF.AI_PI"]}
    def mini(serie, unidad):
        s = serie.loc[serie.index.max() - 25:]
        f = go.Figure(go.Scatter(x=s.index, y=s.values, mode="lines", line=dict(color=TERRA, width=2.4), fill="tozeroy",
                                 fillcolor="rgba(196,83,47,.10)", hovertemplate="%{x}: %{y:,.2f} " + unidad + "<extra></extra>"))
        f.add_trace(go.Scatter(x=[s.index[-1]], y=[s.iloc[-1]], mode="markers", marker=dict(size=9, color=TERRA, line=dict(color="white", width=2)),
                               hoverinfo="skip"))
        lo, hi = s.min(), s.max(); m = (hi - lo) * .15 or 1
        f.update_layout(height=190, margin=dict(l=8, r=8, t=6, b=24), paper_bgcolor="white", plot_bgcolor="white", showlegend=False,
                        separators=",.", font=dict(family="Lato, Arial", size=11, color="#8a7f72"), hoverlabel=dict(bgcolor=TINTA))
        f.update_xaxes(showgrid=False, linecolor="#e8e0d4", tickvals=[s.index[0], s.index[len(s) // 2], s.index[-1]])
        f.update_yaxes(gridcolor="#f1ebe2", zeroline=False, range=[lo - m if lo < 0 or lo - m > 0 else 0, hi + m], nticks=4)
        return f

    def ficha(cod):
        s = serie_ecu(cod)
        if s.empty:
            return
        info = anual[anual["Código"] == cod].iloc[0]
        a = int(s.index[-1]); v = s.iloc[-1]; v10 = s.get(a - 10, np.nan)
        cambio = (f"<span style='color:{PETROLEO if v - v10 >= 0 else TERRA};font-weight:700'>{'▲' if v - v10 >= 0 else '▼'} "
                  f"{num(abs(v - v10), 1)}</span> frente a {a - 10}") if pd.notna(v10) else "&nbsp;"
        with st.container(border=True):
            st.markdown(f"<div style='font-size:.78rem;letter-spacing:.06em;text-transform:uppercase;color:#8a7f72;font-weight:700;min-height:34px'>{info['Indicador']}</div>"
                        f"<div style='font-family:Newsreader,serif;font-size:2.2rem;font-weight:900;color:{TINTA};line-height:1.1'>{num(v, 1 if abs(v) < 1000 else 0)}"
                        f"<span style='font-family:Lato;font-size:.8rem;color:#8a7f72;font-weight:600;margin-left:6px'>{info['Unidad']} · {a}</span></div>"
                        f"<div style='font-size:.8rem;color:#8a7f72;margin-top:2px'>{cambio}</div>", unsafe_allow_html=True)
            st.plotly_chart(mini(s, ""), use_container_width=True, theme=None, config={"displayModeBar": False})

    def destacado_produccion():
        cods = {"Agricultura": "NV.AGR.TOTL.ZS", "Industria": "NV.IND.TOTL.ZS", "Servicios": "NV.SRV.TOTL.ZS"}
        v = {k: serie_ecu(c) for k, c in cods.items()}
        a = int(min(x.index[-1] for x in v.values()))
        f = go.Figure(go.Pie(labels=list(v), values=[x[a] for x in v.values()], hole=.64, sort=False,
                             marker=dict(colors=[SALVIA, TERRA, PETROLEO], line=dict(color="white", width=3)),
                             texttemplate="%{label}<br><b>%{value:.1f} %</b>", textposition="outside", hovertemplate="%{label}: %{value:.1f} % del PIB<extra></extra>"))
        f.update_layout(height=340, showlegend=False, margin=dict(l=20, r=20, t=20, b=20), paper_bgcolor=PAPEL, separators=",.",
                        font=dict(family="Lato", size=13, color=TINTA),
                        annotations=[dict(text=f"<b>{a}</b><br>valor agregado<br>(% del PIB)", showarrow=False, font=dict(size=13, color="#8a7f72"))])
        return f, "Estructura de la economía: la mayor parte de lo que produce Ecuador son servicios."

    def destacado_empleo():
        k = {"Empleo adecuado": ("INEC.EMP_ADEC", PETROLEO), "Subempleo": ("INEC.SUBEMP", AZAFRAN), "Desempleo": ("INEC.DESEMP", TERRA)}
        t = pd.DataFrame({n: serie_ecu(c) for n, (c, _) in k.items()}).dropna()
        t["Otras formas de empleo"] = 100 - t.sum(axis=1)
        f = go.Figure()
        for n, col in [(n, c) for n, (_, c) in k.items()] + [("Otras formas de empleo", "#cfc4b5")]:
            f.add_trace(go.Bar(y=[str(a) for a in t.index], x=t[n], name=n, orientation="h", marker_color=col,
                               text=[f"{num(x, 0)} %" if x >= 6 else "" for x in t[n]], textposition="inside", insidetextanchor="middle", textangle=0,
                               hovertemplate=n + ": %{x:.1f} %<extra></extra>"))
        f.update_layout(barmode="stack", height=340, margin=dict(l=40, r=20, t=10, b=70), paper_bgcolor=PAPEL, plot_bgcolor=PAPEL,
                        legend=dict(orientation="h", y=-0.22, traceorder="normal"), font=dict(family="Lato", size=12, color=TINTA), separators=",.")
        f.update_xaxes(range=[0, 100], ticksuffix=" %", showgrid=False)
        return f, "De cada 100 personas de la fuerza laboral, cuántas tienen empleo adecuado, subempleo o desempleo (INEC)."

    def destacado_externo():
        k = {"Camarón": ["BCE.EXP_CAMARON"], "Petróleo y derivados": ["BCE.EXP_CRUDO", "BCE.EXP_DERIV"], "Banano y plátano": ["BCE.EXP_BANANO"],
             "Cacao": ["BCE.EXP_CACAO"], "Oro": ["BCE.EXP_ORO"]}
        tot = serie_ecu("BCE.EXP_TOTAL"); a = int(tot.index[-1])
        v = {n: sum(serie_ecu(c).get(a, 0) for c in cs) for n, cs in k.items()}
        v["Otros productos"] = tot[a] - sum(v.values())
        v = dict(sorted(v.items(), key=lambda x: x[1]))
        f = go.Figure(go.Bar(x=[x / 1000 for x in v.values()], y=list(v), orientation="h",
                             marker_color=[TERRA if n == "Camarón" else ("#cfc4b5" if n == "Otros productos" else PETROLEO) for n in v],
                             text=[f"{num(x / 1000, 1)} mil M" for x in v.values()], textposition="outside", cliponaxis=False,
                             hovertemplate="%{y}: %{x:.2f} mil millones USD<extra></extra>"))
        f.update_layout(height=320, margin=dict(l=10, r=70, t=10, b=30), paper_bgcolor=PAPEL, plot_bgcolor=PAPEL,
                        font=dict(family="Lato", size=13, color=TINTA), separators=",.")
        f.update_xaxes(showgrid=False, showticklabels=False)
        return f, f"Exportaciones de bienes por producto en {a}, en miles de millones de dólares (BCE)."

    DESTACADOS = {"Producción": destacado_produccion, "Empleo": destacado_empleo, "Sector externo": destacado_externo}
    for tab, (tema, cods) in zip(st.tabs(list(TEMAS)), TEMAS.items()):
        with tab:
            if tema in DESTACADOS:
                try:
                    f, txt = DESTACADOS[tema]()
                    st.markdown(f"<div class='lectura'>{txt}</div>", unsafe_allow_html=True)
                    st.plotly_chart(f, use_container_width=True, theme=None, config={"displayModeBar": False})
                except Exception:
                    pass
            validos = [c for c in cods if not serie_ecu(c).empty]
            for i in range(0, len(validos), 3):
                for col, cod in zip(st.columns(3), validos[i:i + 3]):
                    with col:
                        ficha(cod)
    pie()

# ================================================================== CRONOLOGÍA
elif pagina == PAGINAS[5]:
    modo_oscuro()
    banda("Historia económica", "Cronología de los grandes choques",
          "Los episodios que más movieron la economía ecuatoriana desde 1973: qué pasó, por qué canal llegó y qué efecto tuvo.")
    c = cronologia()
    if c.empty:
        st.info("No se encontró la hoja S9_Tabla_Choques en la base.")
    if not c.empty:
        g = serie_ecu("NY.GDP.MKTP.KD.ZG").loc[1970:]
        COL_T = {"Externo": "#1f5f8b", "Oferta": "#4f7f3a", "Combinado": "#b23a1f"}
        fig = go.Figure(go.Scatter(x=g.index, y=g.values, mode="lines", line=dict(color="#8a7f72", width=1.6), name="PIB real",
                                   hovertemplate="%{x}: %{y:.1f} %<extra></extra>"))
        for t, col in COL_T.items():
            sub = c[c["Tipo de choque"].astype(str).str.startswith(t)]
            anios = [int(x) for x in sub["Año de mayor impacto"] if int(x) in g.index]
            fig.add_trace(go.Scatter(x=anios, y=[g[x] for x in anios], mode="markers+text", name=t,
                                     text=[str(x) for x in anios], textposition="top center", textfont=dict(color=col, size=11),
                                     marker=dict(size=12, color=col, line=dict(color="white", width=2)),
                                     customdata=sub[sub["Año de mayor impacto"].astype(int).isin(anios)]["Choque"],
                                     hovertemplate="%{x}: %{y:.1f} %<br>%{customdata}<extra></extra>"))
        tema_oscuro(fig, alto=380).update_layout(hovermode="closest", yaxis_title="Crecimiento del PIB real (%)",
                                                 hoverlabel=dict(namelength=0), legend=dict(y=-0.2))
        st.plotly_chart(fig, use_container_width=True, theme=None)
        st.caption("Crecimiento del PIB real del Ecuador y año de mayor impacto de cada choque, según su tipo. Pase el mouse sobre cada punto.")
        st.write("")
    filtro = st.radio("Tipo de choque", ["Todos", "Externo", "Oferta", "Combinado"], horizontal=True)
    for _, r in c.iterrows():
        if filtro != "Todos" and not str(r["Tipo de choque"]).startswith(filtro):
            continue
        pib = r.get("PIB real (% anual)")
        pib_tx = f"<p><b>PIB real:</b> {num(pib)} %</p>" if pd.notna(pib) and isinstance(pib, (int, float)) else ""
        st.markdown(f"""<div class="linea"><span class="an">{int(r['Año de mayor impacto'])}</span><span class="ch">{r['Tipo de choque']}</span>
          <div class="ca"><p style="font-weight:700;font-size:1rem">{r['Choque']}</p><p><b>Período:</b> {r['Período']}</p>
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
    n_obs = len(NS["base"].dropna(subset=["Valor"])) if "base" in NS else len(anual.dropna(subset=["Valor"]))
    for col, (v, t) in zip(st.columns(4), [("162", "indicadores en la base de datos"), ("52", "indicadores usados en el dashboard"),
                                           (f"{num(n_obs, 0)}", "datos (país, período e indicador)"),
                                           (f"{len(SEMANAS)}", f"temas semanales (semanas {NUMS[0]} a {NUMS[-1]})")]):
        col.markdown(f"<div class='dato' style='min-height:120px'><div class='big'>{v}</div><div class='tx'>{t}</div></div>", unsafe_allow_html=True)
    st.write("")
    try:
        base = NS["base"]
        inst = base.drop_duplicates("Código")["Fuente"].astype(str).str.split(r" – | - |\(|,").str[0].str.strip()
        inst = inst.replace({"Maddison Project Database 2023": "Maddison", "U.S. Energy Information Administration": "EIA",
                            "BP Statistical Review of World Energy 2016": "BP", "Global Macro Database": "Global Macro DB"}).value_counts()
        inst = pd.concat([inst.head(7), pd.Series({"Otras": inst.iloc[7:].sum()})]) if len(inst) > 8 else inst
        fig = go.Figure(go.Pie(labels=inst.index, values=inst.values, hole=.62, sort=False, textinfo="value",
                               marker=dict(colors=[TINTA, TERRA, AZAFRAN, PETROLEO, SALVIA, "#c08bb8", "#8fa3d8", "#cfc4b5"],
                                           line=dict(color=PAPEL, width=3)),
                               hovertemplate="%{label}: %{value} indicadores<extra></extra>"))
        fig.update_layout(height=340, paper_bgcolor=PAPEL, font=dict(family="Lato", color=TINTA), margin=dict(l=10, r=10, t=40, b=10),
                          title=dict(text="<b>Indicadores de la página por institución</b>", font=dict(family="Newsreader", size=17), x=0),
                          legend=dict(orientation="v", x=1, y=.5),
                          annotations=[dict(text=f"<b>{inst.sum()}</b><br>series", showarrow=False, font=dict(size=18, family="Newsreader"))])
        st.plotly_chart(fig, use_container_width=True, theme=None)
    except Exception:
        pass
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
