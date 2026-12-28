# -*- coding: utf-8 -*-
"""
Дашборд: заказы бондового склада (Uzum) — Streamlit. Дизайн «Uzum Light».
Источник данных — всегда Google Таблица (доступ «Все, у кого есть ссылка — читатель»).
Запуск:  streamlit run app.py
requirements.txt: streamlit>=1.50, pandas, openpyxl, xlsxwriter, pdfplumber, requests, plotly
"""
import html
import io
import numbers
import os
import pickle
import re
import tempfile
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from string import Template
from zoneinfo import ZoneInfo

import pandas as pd
import pdfplumber
import plotly.express as px
import plotly.graph_objects as go
import requests
import streamlit as st

# ═════════════════════════ НАСТРОЙКИ ═════════════════════════
SHEET_URL = "https://docs.google.com/spreadsheets/d/1GfRdpsd-9bUkSGcHE_pEQZ_Z0fHmUEBsH9Wuzhz7a8U/edit?gid=0#gid=0"
HIDE_SELLERS = ["UZUM TEST SELLER"]          # тестовые данные — нигде не показываем
CACHE_SECONDS = 300                           # как часто перечитывать таблицу
MIN_ROWS_RATIO = 0.8                          # если в таблице меньше 80% строк от последних полных данных — она «пересобирается»
ACCEPT_AFTER_MIN = 30                         # но если так держится дольше 30 минут — принимаем новые данные
SNAP_FILE = os.path.join(tempfile.gettempdir(), "bond_uzum_last_good.pkl")
_LOCK = threading.Lock()
TZ = ZoneInfo("Asia/Tashkent")
PDF_WORKERS = 8
MAX_HTML_ROWS = 400                           # строк в таблице на экране (в Excel — все)

C_STAGE, C_ORDER, C_TRACK = "Этап", "Номер заказа", "Трек-код"
C_CREATED = "Создан"
C_SELLER, C_QTY, C_SUM = "Продавец", "Штук", "Стоимость продажи, сум"
C_INV, C_TPO = "Ссылка на счёт на оплату", "Ссылка на ТПО"
REQUIRED = [C_STAGE, C_ORDER, C_CREATED, C_SELLER, C_QTY, C_SUM]

METRICS = {"Заказы": (C_ORDER, "nunique"), "Штук": (C_QTY, "sum"), "Сумма, сум": (C_SUM, "sum")}
GRANS = {"День": "Дни", "Неделя": "Недели", "Месяц": "Месяцы"}
MONTHS = ["янв", "фев", "мар", "апр", "май", "июн", "июл", "авг", "сен", "окт", "ноя", "дек"]

PAGES = ["Сводная по продавцам", "ТПО и счета", "Заказы"]
NAV_ICONS = {"Сводная по продавцам": "📊", "ТПО и счета": "🧾", "Заказы": "📦"}

# Палитра «Uzum Light»: лавандовый фон, фирменный фиолетовый, фиолетовая шапка
P = dict(ink="#1D1233", paper="#F3EEFF", card="#FFFFFF", line="#E3D9FA", mute="#6F6591", done="#12C48B",
         left="#FF9F1C", track="#EDE4FF", head="#F0E9FF", accent="#7000FF", accent_soft="#EADCFF",
         accent_ink="#5A00D1", side="#FFFFFF", g1="#7000FF", g2="#A24DFF", glow="rgba(112,0,255,.28)")
COLORWAY = ["#7000FF", "#FF3D9A", "#00B8D9", "#FFB300", "#12C48B", "#3D7BFF", "#A24DFF", "#FF6B4A"]

st.set_page_config(page_title="Бонд · Uzum — заказы", page_icon="📦", layout="wide")

CSS = Template("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
html, body, .stApp, .stApp button, .stApp input { font-family:'Inter', sans-serif; }
.stApp { color:$ink; color-scheme:light;
  background: radial-gradient(1000px 520px at 85% -10%, rgba(162,77,255,.22), transparent 60%),
              radial-gradient(800px 480px at 0% 0%, rgba(112,0,255,.10), transparent 55%), $paper; }
#MainMenu, footer, [data-testid="stDecoration"], [data-testid="stToolbarActions"],
[data-testid="stAppDeployButton"], [data-testid="stMainMenu"] { display:none !important; }
header[data-testid="stHeader"] { background:transparent; }
.block-container { max-width:1280px; padding:1rem 1rem 3rem; }
.stApp p, .stApp label, .stApp li, .stApp [data-testid="stWidgetLabel"] p,
.stApp [data-testid="stMarkdownContainer"] p { color:$ink; }
.stApp [data-testid="stCaptionContainer"], .stApp [data-testid="stCaptionContainer"] p { color:$mute; }

/* кнопки и поля */
.stApp .stButton > button, .stApp .stDownloadButton > button {
  background:$card; color:$ink; border:1.5px solid $line; border-radius:12px; font-weight:600; }
.stApp .stButton > button:hover, .stApp .stDownloadButton > button:hover { border-color:$accent; color:$accent; }
.stApp .stButton > button p, .stApp .stDownloadButton > button p { color:inherit; }
.stApp .stDownloadButton > button { background:linear-gradient(135deg,$g1,$g2); color:#fff; border:none;
  box-shadow:0 8px 22px $glow; }
.stApp .stDownloadButton > button:hover { color:#fff; filter:brightness(1.08); }
.stApp [data-baseweb="select"] > div, .stApp [data-baseweb="input"], .stApp [data-baseweb="base-input"], .stApp input {
  background:$card !important; color:$ink !important; border-color:$line !important; border-radius:12px !important; }
.stApp [data-baseweb="select"] * { color:$ink !important; }
.stApp [data-baseweb="select"] svg { fill:$accent !important; }
.stApp [data-baseweb="tag"] { background:$accent !important; }
.stApp [data-baseweb="tag"] * { color:#fff !important; }
[data-baseweb="popover"] ul, [data-baseweb="popover"] li, [data-baseweb="menu"], [data-baseweb="calendar"] {
  background:$card !important; color:$ink !important; }
[data-baseweb="popover"] li * { color:$ink !important; }
[data-baseweb="popover"] li:hover, [data-baseweb="popover"] li[aria-selected="true"] { background:$accent_soft !important; }
.stApp [data-testid="stAlert"] { background:$card; border:1px solid $line; border-radius:12px; }
.stApp [data-testid="stRadio"] label p { color:$ink; }
.stApp [data-testid="stProgress"] > div > div > div > div { background:linear-gradient(90deg,$g1,$g2) !important; }

/* боковая панель */
section[data-testid="stSidebar"] { width:270px !important; min-width:270px !important; background:$side;
                                   border-right:1px solid $line; box-shadow:4px 0 24px rgba(112,0,255,.06); }
[data-testid="stSidebar"] > div:first-child { padding-top:.6rem; }
[data-testid="stSidebar"] .stButton > button {
  justify-content:flex-start; gap:12px; text-align:left; background:transparent; border:1px solid transparent;
  color:$mute; border-radius:12px; padding:.66rem .9rem; font-weight:600; }
[data-testid="stSidebar"] .stButton > button:hover { background:$head; color:$accent; border-color:$line; }
[data-testid="stSidebar"] .stButton > button[kind="primary"] {
  background:linear-gradient(135deg,$g1,$g2); color:#fff; border:none; box-shadow:0 8px 22px $glow; }
[data-testid="stSidebar"] .stButton > button[kind="primary"] p { color:#fff; }
.side-h { font-size:.68rem; font-weight:800; letter-spacing:.08em; text-transform:uppercase; color:$mute; margin:16px 0 6px; }
.sidecard { margin-top:14px; padding:12px 14px; border-radius:14px; border:1px solid rgba(18,196,139,.40);
            background:linear-gradient(135deg, rgba(18,196,139,.18), rgba(18,196,139,.05)); font-size:.75rem; color:$mute; }
.sidecard b { display:flex; align-items:center; gap:7px; color:$ink; font-size:.84rem; margin-bottom:3px; }
.sidecard i { width:7px; height:7px; border-radius:50%; background:#12C48B; box-shadow:0 0 8px #12C48B; display:inline-block;
              animation:livepulse 1.4s ease-in-out infinite; }
@keyframes livepulse { 0% { opacity:1; } 50% { opacity:.35; } 100% { opacity:1; } }

/* фиолетовая шапка страницы */
.top { position:relative; overflow:hidden; display:flex; flex-direction:column; gap:3px; margin-bottom:18px;
       padding:22px 26px; border-radius:22px; background:linear-gradient(120deg,$g1 0%,$g2 100%);
       box-shadow:0 14px 34px $glow; }
.top::before { content:""; position:absolute; right:-50px; top:-70px; width:240px; height:240px; border-radius:50%;
               background:rgba(255,255,255,.13); }
.top::after { content:""; position:absolute; right:120px; bottom:-90px; width:180px; height:180px; border-radius:50%;
              background:rgba(255,255,255,.09); }
.top > * { position:relative; z-index:1; }
.top .crumb { font-size:.8rem; font-weight:700; letter-spacing:.06em; text-transform:uppercase; color:rgba(255,255,255,.78); }
.top h1 { font-size:1.85rem; font-weight:800; letter-spacing:-0.02em; margin:0; padding:0; color:#fff; }
.top h1 span { color:#fff; }
.top .upd { font-size:.82rem; color:rgba(255,255,255,.85); }
.sec { font-weight:800; font-size:1.05rem; margin:20px 0 8px; color:$ink; padding-left:10px;
       border-left:4px solid $accent; }

/* KPI */
.kpi { background:$card; border:1px solid $line; border-radius:18px; padding:14px 16px; min-height:104px;
       display:flex; gap:14px; align-items:center; box-shadow:0 6px 20px rgba(112,0,255,.08); }
.kpi .ico { width:44px; height:44px; border-radius:14px; flex:none; display:flex; align-items:center; justify-content:center;
            font-size:1.2rem; background:linear-gradient(135deg,$g1,$g2); box-shadow:0 8px 18px $glow; }
.kpi .v { font-size:1.65rem; font-weight:800; letter-spacing:-0.02em; line-height:1.1; color:$ink; }
.kpi .l { font-size:.8rem; font-weight:600; margin-top:3px; color:$mute; }

/* таблицы */
.tbl-wrap { max-height:70vh; overflow:auto; border:1px solid $line; border-radius:18px; background:$card;
            box-shadow:0 6px 20px rgba(112,0,255,.07); }
table.tbl { border-collapse:collapse; width:100%; font-size:.84rem; color:$ink; }
.tbl th { position:sticky; top:0; z-index:2; background:$head; text-align:left; padding:10px 12px; font-weight:800;
          white-space:nowrap; color:$accent_ink; border-bottom:2px solid $accent_soft; }
.tbl td { padding:8px 12px; border-top:1px solid $line; vertical-align:top; color:$ink; white-space:nowrap; }
.tbl .num { text-align:right; font-variant-numeric:tabular-nums; }
.tbl th.num { text-align:right; }
.tbl tr:hover td { background:#F8F4FF; }
.tbl tr.total td { font-weight:800; background:$accent_soft; border-top:2px solid $accent; color:$accent_ink; }
.tbl td.tc { font-weight:800; }
.tbl td.first { font-weight:700; }
.tbl.stick td:first-child, .tbl.stick th:first-child { position:sticky; left:0; background:$head; z-index:3; }
.tbl a { color:$accent; font-weight:700; text-decoration:none; }
.tbl-note { font-size:.76rem; color:$mute; margin:6px 2px 0; }

/* вкладки */
.stTabs [data-baseweb="tab-list"] { gap:8px; border-bottom:none; }
.stTabs [data-baseweb="tab"] { background:$card; border:1.5px solid $line; border-radius:999px; padding:6px 18px;
                               font-weight:700; height:auto; }
.stTabs [data-baseweb="tab"]:hover { border-color:$accent; }
.stTabs [data-baseweb="tab"] p { color:$mute; }
.stTabs [aria-selected="true"] { background:linear-gradient(135deg,$g1,$g2); border-color:transparent;
                                 box-shadow:0 6px 16px $glow; }
.stTabs [aria-selected="true"] p { color:#fff !important; }
.stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"] { display:none; }

/* ── принудительно тёмный текст на светлом фоне (даже если у Streamlit включена тёмная тема) ── */
.stApp, .stApp [data-testid="stAppViewContainer"], .stApp [data-testid="stMain"] { color:$ink; }
.stApp :is(p, span, label, li, small, h1, h2, h3, h4, h5, h6, summary, legend) { color:$ink; }
.stApp [data-testid="stCaptionContainer"] *, .stApp [data-testid="stCaptionContainer"] { color:$mute !important; }
.stApp [data-testid="stWidgetLabel"] *, .stApp [data-testid="stRadio"] label *, .stApp [data-testid="stCheckbox"] label *,
.stApp [data-testid="stAlert"] *, .stApp [data-testid="stProgress"] *, .stApp [data-testid="stSpinner"] *,
.stApp [data-testid="stNotification"] *, .stApp [data-testid="stExpander"] * { color:$ink !important; }
[data-testid="stSidebar"], [data-testid="stSidebarContent"] { background:$side !important; }
[data-testid="stSidebar"] :is(p, span, label, div) { color:$ink; }
[data-testid="stSidebar"] .stButton > button p { color:$mute; }
[data-testid="stSidebar"] .stButton > button:hover p { color:$accent; }
[data-testid="stSidebar"] .stButton > button[kind="primary"] p { color:#fff !important; }
[data-testid="stSidebar"] .side-h { color:$mute; }
[data-testid="stSidebar"] .sidecard { color:$mute; }
[data-testid="stSidebar"] .sidecard b { color:$ink; }
header[data-testid="stHeader"] svg, [data-testid="stSidebarCollapseButton"] *, [data-testid="stExpandSidebarButton"] * {
  color:$accent !important; fill:$accent !important; }
.stApp [data-baseweb="input"] input, .stApp [data-baseweb="base-input"] input, .stApp input::placeholder {
  color:$ink !important; -webkit-text-fill-color:$ink !important; opacity:1; }
.stApp input::placeholder { color:$mute !important; -webkit-text-fill-color:$mute !important; }
/* всплывающие окна (календарь, списки) рисуются вне .stApp */
[data-baseweb="popover"], [data-baseweb="popover"] > div, [data-baseweb="calendar"], [data-baseweb="calendar"] * ,
[data-baseweb="menu"], [data-baseweb="menu"] * , [data-baseweb="select"] [role="listbox"], [data-baseweb="select"] [role="listbox"] * {
  background-color:$card !important; color:$ink !important; }
[data-baseweb="popover"] { border:1px solid $line; border-radius:12px; box-shadow:0 12px 32px rgba(112,0,255,.18); }
[data-baseweb="calendar"] [aria-selected="true"], [data-baseweb="calendar"] [aria-selected="true"] * {
  background-color:$g1 !important; color:#fff !important; }
[data-baseweb="tooltip"], [data-baseweb="tooltip"] * { background:$ink !important; color:#fff !important; }
.stApp .stDownloadButton > button, .stApp .stDownloadButton > button * { color:#fff !important; }
.tbl th { color:$accent_ink; }
.tbl td { color:$ink; }
.tbl tr.total td { color:$accent_ink; }
.tbl a { color:$accent !important; }
.top .crumb { color:rgba(255,255,255,.78) !important; }
.top .upd { color:rgba(255,255,255,.88) !important; }
.top h1, .top h1 span { color:#fff !important; -webkit-text-fill-color:#fff !important; }
.kpi .l, .tbl-note, .side-h { color:$mute !important; }
.kpi .v, .sec { color:$ink !important; }
.warnbar { background:#FFF3DF; border:1px solid #FFB84D; color:#8A5200 !important;
           border-radius:14px; padding:10px 14px; margin:0 0 14px; font-size:.85rem; font-weight:600; }
.sidecard.warn { border-color:rgba(255,159,28,.55); background:linear-gradient(135deg, rgba(255,159,28,.20), rgba(255,159,28,.05)); }
.sidecard.warn i { background:#FF9F1C; box-shadow:0 0 8px #FF9F1C; }

/* ── «живой» слой: анимации, карточки графиков, спарклайны ── */
.top { background-size:220% 220%; animation:hdrshift 16s ease infinite; }
@keyframes hdrshift { 0% { background-position:0% 50%; } 50% { background-position:100% 50%; } 100% { background-position:0% 50%; } }
.kpi { position:relative; flex-wrap:wrap; align-content:space-between; gap:6px 14px;
       transition:transform .18s ease, box-shadow .18s ease, border-color .18s ease; }
.kpi:hover { transform:translateY(-3px); border-color:$accent; box-shadow:0 16px 34px rgba(112,0,255,.20); }
.kpi .spark { flex:1 1 100%; height:30px; display:block; margin-top:2px; }
[data-testid="stPlotlyChart"] { background:$card; border:1px solid $line; border-radius:20px; padding:10px 12px 4px;
                                box-shadow:0 6px 22px rgba(112,0,255,.08); transition:box-shadow .2s ease; }
[data-testid="stPlotlyChart"]:hover { box-shadow:0 14px 34px rgba(112,0,255,.16); }
.ct { font-weight:800; font-size:.98rem; color:$ink !important; margin:4px 0 6px; }
.ct small { color:$mute !important; font-weight:600; margin-left:6px; }
.stApp [data-testid="stRadio"] [role="radiogroup"] label { background:$card; border:1.5px solid $line; border-radius:999px;
                                                            padding:4px 14px; transition:all .15s ease; }
.stApp [data-testid="stRadio"] [role="radiogroup"] label:hover { border-color:$accent; }
.stApp [data-testid="stRadio"] [role="radiogroup"] label:has(input:checked) { background:$accent_soft; border-color:$accent; }
.stApp [data-testid="stRadio"] [role="radiogroup"] label > div:first-child { display:none; }
</style>
""").safe_substitute(P)


# ═════════════════════════ УТИЛИТЫ ═════════════════════════
def fmt(x):
    if x is None or pd.isna(x):
        return ""
    return f"{x:,.0f}".replace(",", "\u00a0")


def spark_svg(vals, uid="s"):
    vals = [float(v) for v in list(vals)[-30:]]
    if len(vals) < 2:
        return ""
    lo, hi = min(vals), max(vals)
    rng = (hi - lo) or 1.0
    pts = [(i * 100 / (len(vals) - 1), 27 - (v - lo) / rng * 22) for i, v in enumerate(vals)]
    line = " ".join(f"{x:.2f},{y:.2f}" for x, y in pts)
    return (f'<svg class="spark" viewBox="0 0 100 30" preserveAspectRatio="none">'
            f'<defs><linearGradient id="sg{uid}" x1="0" x2="0" y1="0" y2="1"><stop offset="0" stop-color="#7000FF" stop-opacity=".30"/>'
            f'<stop offset="1" stop-color="#7000FF" stop-opacity="0"/></linearGradient></defs>'
            f'<polygon points="0,30 {line} 100,30" fill="url(#sg{uid})"/>'
            f'<polyline points="{line}" fill="none" stroke="#7000FF" stroke-width="2" vector-effect="non-scaling-stroke" '
            f'stroke-linejoin="round" stroke-linecap="round"/></svg>')


def kpi(icon, label, value, spark=""):
    return (f'<div class="kpi"><div class="ico">{icon}</div><div style="flex:1;min-width:0"><div class="v">{value}</div>'
            f'<div class="l">{label}</div></div>{spark}</div>')


def to_excel(sheets: dict) -> bytes:
    """dict {имя листа: DataFrame} -> xlsx (шапка в цвет дашборда, автоширина, фильтр)."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter", datetime_format="dd.mm.yyyy hh:mm") as w:
        hdr = w.book.add_format({"bold": True, "bg_color": "#8B3DFF", "font_color": "#FFFFFF",
                                 "border": 1, "text_wrap": True, "valign": "vcenter"})
        for name, d in sheets.items():
            name = re.sub(r"[\[\]:*?/\\]", " ", name)[:31]
            d = d.copy()
            d.to_excel(w, sheet_name=name, index=False)
            ws = w.sheets[name]
            for i, c in enumerate(d.columns):
                ws.write(0, i, str(c), hdr)
                width = max([len(str(c))] + [len(str(v)) for v in d[c].head(300)]) + 2
                ws.set_column(i, i, min(max(width, 10), 55))
            ws.freeze_panes(1, 0)
            if len(d.columns):
                ws.autofilter(0, 0, max(len(d), 1), len(d.columns) - 1)
    return buf.getvalue()


def dl(label, sheets, filename, key):
    st.download_button(label, to_excel(sheets), file_name=filename, key=key,
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def _cell(col, v, plain, zero_dash):
    """-> (текст html, это число?)"""
    if v is None or (not isinstance(v, (list, tuple)) and pd.isna(v)):
        return "", False
    if isinstance(v, pd.Timestamp):
        return v.strftime("%d.%m.%Y %H:%M"), False
    if isinstance(v, str):
        if str(col).startswith("Ссылка") and v.startswith("http"):
            return f'<a href="{html.escape(v, quote=True)}" target="_blank">PDF</a>', False
        return html.escape(v), False
    if isinstance(v, numbers.Real) and not isinstance(v, bool):
        if col in plain:
            return str(int(v)), False
        if zero_dash and v == 0:
            return "–", True
        if float(v).is_integer():
            return fmt(v), True
        s = f"{v:,.2f}".replace(",", "\u00a0").replace(".", ",").rstrip("0").rstrip(",")
        return s, True
    return html.escape(str(v)), False


def html_table(df, total_row=False, total_col=False, zero_dash=False, stick=False, plain=(C_ORDER,)):
    cols = list(df.columns)
    rows = []
    for _, r in df.head(MAX_HTML_ROWS).iterrows():
        is_tot = total_row and str(r.iloc[0]) == "Итого"
        tds = []
        for j, c in enumerate(cols):
            txt, is_num = _cell(c, r[c], plain, zero_dash)
            cls = ["num"] if is_num else []
            if j == 0:
                cls.append("first")
            if total_col and j == len(cols) - 1:
                cls.append("tc")
            tds.append(f'<td class="{" ".join(cls)}">{txt}</td>')
        rows.append(f'<tr class="{"total" if is_tot else ""}">{"".join(tds)}</tr>')
    head = "".join(f"<th>{html.escape(str(c))}</th>" for c in cols)
    out = (f'<div class="tbl-wrap"><table class="tbl{" stick" if stick else ""}"><thead><tr>{head}</tr></thead>'
           f'<tbody>{"".join(rows)}</tbody></table></div>')
    if len(df) > MAX_HTML_ROWS:
        out += f'<div class="tbl-note">Показаны первые {MAX_HTML_ROWS} из {len(df)} строк — в Excel выгружаются все.</div>'
    st.markdown(out, unsafe_allow_html=True)


def style_fig(fig, height=360):
    fig.update_layout(template="plotly_white", paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                      font=dict(family="Inter", color=P["ink"], size=12), legend=dict(font=dict(color=P["ink"])), height=height, colorway=COLORWAY,
                      margin=dict(l=0, r=0, t=10, b=0))
    fig.update_layout(hoverlabel=dict(bgcolor="#FFFFFF", bordercolor=P["line"], font=dict(family="Inter", color=P["ink"])))
    fig.update_xaxes(gridcolor=P["line"], zerolinecolor=P["line"], linecolor=P["line"])
    fig.update_yaxes(gridcolor=P["line"], zerolinecolor=P["line"], linecolor=P["line"])
    return fig


# ═════════════════════════ ЗАГРУЗКА ДАННЫХ ═════════════════════════
def sheet_export_url(url):
    m = re.search(r"/d/([\w-]+)", url)
    if not m:
        raise ValueError("Это не похоже на ссылку Google Таблицы")
    g = re.search(r"gid=(\d+)", url)
    return f"https://docs.google.com/spreadsheets/d/{m.group(1)}/export?format=xlsx&gid={g.group(1) if g else 0}"


def fetch_sheet(url):
    r = requests.get(sheet_export_url(url), timeout=90)
    r.raise_for_status()
    if not r.content.startswith(b"PK"):
        raise ValueError("Google вернул не Excel. Откройте доступ «Все, у кого есть ссылка — читатель».")
    df = pd.read_excel(io.BytesIO(r.content))
    df.columns = [str(c).strip() for c in df.columns]
    miss = [c for c in REQUIRED if c not in df.columns]
    if miss:
        raise ValueError(f"в таблице нет колонок: {', '.join(miss)}")
    return df


def valid_rows(df):
    return int(df[C_ORDER].notna().sum()) if df is not None and C_ORDER in df.columns else 0


@st.cache_resource
def data_state():
    """Общее для всех сессий хранилище: последние ПОЛНЫЕ данные (+ копия на диске на случай перезапуска)."""
    s = {"df": None, "loaded_at": None, "checked": 0.0, "pending_since": None, "note": ""}
    try:
        with open(SNAP_FILE, "rb") as f:
            snap = pickle.load(f)
        s["df"], s["loaded_at"] = snap["df"], snap["loaded_at"]
    except Exception:  # noqa
        pass
    return s


def get_data(force=False):
    """Возвращает (df, время данных, предупреждение).
    Если таблица пустая / не загрузилась / заполнена не полностью (идёт её перезапись) — берём последние полные данные."""
    s = data_state()
    with _LOCK:
        if (not force and s["df"] is not None and time.time() - s["checked"] < CACHE_SECONDS):
            return s["df"], s["loaded_at"], s["note"]
        old, old_n = s["df"], valid_rows(s["df"])
        try:
            new = fetch_sheet(SHEET_URL)
            n, err = valid_rows(new), None
        except Exception as e:  # noqa
            new, n, err = None, 0, str(e)
        ok = new is not None and n > 0 and (old is None or n >= old_n * MIN_ROWS_RATIO)
        if not ok and new is not None and n > 0 and old is not None:
            # данных заметно меньше, чем было: ждём; если так держится долго — считаем это новой реальностью
            s["pending_since"] = s["pending_since"] or time.time()
            ok = time.time() - s["pending_since"] > ACCEPT_AFTER_MIN * 60
        if ok:
            s.update(df=new, loaded_at=datetime.now(TZ).strftime("%d.%m.%Y %H:%M"), pending_since=None, note="")
            try:
                with open(SNAP_FILE, "wb") as f:
                    pickle.dump({"df": new, "loaded_at": s["loaded_at"]}, f)
            except Exception:  # noqa
                pass
        else:
            if old is None:
                raise RuntimeError(err or "таблица пока пустая, а сохранённых данных ещё нет")
            why = ("не удалось её загрузить" if err else "она пустая" if n == 0
                   else f"в ней пока {fmt(n)} строк из {fmt(old_n)}")
            s["note"] = (f"Google Таблица сейчас обновляется ({why}). "
                         f"Показаны последние полные данные от {s['loaded_at']}.")
        s["checked"] = time.time()
        return s["df"], s["loaded_at"], s["note"]


def prepare(df):
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    miss = [c for c in REQUIRED if c not in df.columns]
    if miss:
        st.error(f"В таблице нет колонок: {', '.join(miss)}")
        st.stop()
    df[C_CREATED] = pd.to_datetime(df[C_CREATED], errors="coerce")
    for c in (C_QTY, C_SUM):
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
    for c in df.columns:                      # смешанные типы (напр. трек-код) -> строки
        if df[c].dtype == object:
            df[c] = df[c].map(lambda v: v if pd.isna(v) else str(v))
    df[C_SELLER] = df[C_SELLER].fillna("— не указан —").astype(str).str.strip()
    up = df[C_SELLER].str.upper()
    hide = up.apply(lambda s: any(h.upper() in s for h in HIDE_SELLERS))
    return df[~hide].reset_index(drop=True)


# ═════════════════════════ СВОДНЫЕ ═════════════════════════
def stage_key(s):
    m = re.match(r"\s*(\d+)", str(s))
    return (int(m.group(1)) if m else 999, str(s))


def period_start(s, gran):
    s = pd.to_datetime(s)
    if gran == "День":
        return s.dt.normalize()
    if gran == "Неделя":                      # неделя пн–вс
        return s.dt.to_period("W-SUN").dt.start_time
    return s.dt.to_period("M").dt.start_time


def period_label(ts, gran):
    if gran == "День":
        return ts.strftime("%d.%m.%Y")
    if gran == "Неделя":
        return f"{ts:%d.%m}–{ts + pd.Timedelta(days=6):%d.%m.%y}"
    return f"{MONTHS[ts.month - 1]} {ts.year}"


def build_pivot(df, gran, metric):
    col, how = METRICS[metric]
    d = df.dropna(subset=[C_CREATED]).copy()
    if d.empty:
        return pd.DataFrame(), pd.DataFrame(), []
    d["_p"] = period_start(d[C_CREATED], gran)
    long = d.groupby([C_SELLER, "_p"])[col].agg(how).reset_index(name="v")
    order_ts = sorted(long["_p"].unique())
    long["Период"] = long["_p"].apply(lambda t: period_label(pd.Timestamp(t), gran))
    order = [period_label(pd.Timestamp(t), gran) for t in order_ts]
    pv = long.pivot(index=C_SELLER, columns="Период", values="v").reindex(columns=order).fillna(0)
    pv["Итого"] = pv.sum(axis=1)
    pv = pv.sort_values("Итого", ascending=False)
    pv.loc["Итого"] = pv.sum()
    pv.index.name = C_SELLER
    return pv, long, order


def seller_summary(df):
    g = df.groupby(C_SELLER).agg(**{
        "Заказов": (C_ORDER, "nunique"),
        "Штук": (C_QTY, "sum"),
        "Сумма, сум": (C_SUM, "sum"),
        "Первый заказ": (C_CREATED, "min"),
        "Последний заказ": (C_CREATED, "max"),
    }).reset_index()
    tot = g["Сумма, сум"].sum() or 1
    g["Доля суммы, %"] = (g["Сумма, сум"] / tot * 100).round(1)
    g["Средний чек, сум"] = (g["Сумма, сум"].astype(float) / g["Заказов"].astype(float).where(g["Заказов"] != 0)).round(0)
    return g.sort_values("Сумма, сум", ascending=False).reset_index(drop=True)


def stage_pivot(df):
    p = df.pivot_table(index=C_SELLER, columns=C_STAGE, values=C_ORDER, aggfunc="nunique", fill_value=0)
    p = p[sorted(p.columns, key=stage_key)]
    p["Итого"] = p.sum(axis=1)
    p = p.sort_values("Итого", ascending=False)
    p.loc["Итого"] = p.sum()
    p.index.name = C_SELLER
    return p


# ═════════════════════════ ПАРСИНГ PDF ═════════════════════════
INT = r"\d{1,3}(?: \d{3})*"
BKO_RE = r"(\d{5}/\d{2}\.\d{2}\.\d{4}/\d+)"


def num(s):
    if s is None:
        return None
    return float(s.replace("\xa0", " ").replace(" ", "").replace(",", "."))


def _g(pattern, text, grp=1, flags=re.M):
    m = re.search(pattern, text, flags)
    return m.group(grp).strip() if m else None


def pdf_text(data):
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        return "\n".join((p.extract_text() or "") for p in pdf.pages).replace("\xa0", " ")


PAY_RE = re.compile(rf"^(\d{{2,3}}) ({INT},\d{{2}}) (\d+(?:,\d+)?) ?% ({INT},\d{{2}})(?:\s+\S+)?\s*$", re.M)
UZS_RATE_RE = re.compile(r"(\d[\d ]*,\d+)\s*UZS")
NAME_END = r"(?=\s+\d[\d ]*,\d{2}\b|\s+1\s*(?:UZS|USD)\b|\s*$)"      # где кончается имя в строке с соседними полями


def _lines(t):
    return [l.strip() for l in t.split("\n")]


def _course(t, uzs, usd):
    """Курс USD. Формат 1: «1 USD … 12 186,46 UZS». Формат 2: курс в графе 6 рядом с «1,00 UZS»."""
    cands = [num(x) for x in UZS_RATE_RE.findall(t)]
    cands = [c for c in cands if c and c > 1.5]                       # «1,00 UZS» — это курс сума к суму
    if uzs and usd:
        ratio = uzs / usd
        for c in cands:
            if abs(c / ratio - 1) < 0.02:
                return c
        return round(ratio, 2)
    return cands[0] if cands else None


def parse_tpo(t):
    """Общий таможенный приходный ордер (БКО / ТПО) — понимает старый и новый формат бланка."""
    r = {}
    ls = _lines(t)
    r["БКО №"] = _g(BKO_RE, t)
    r["Дата БКО"] = _g(r"/(\d{2}\.\d{2}\.\d{4})/", r["БКО №"] or "")
    r["Плательщик"] = _g(rf"^Тўловчи (?!СТИР)(.+?){NAME_END}", t)
    r["СТИР плательщика"] = _g(r"Тўловчи СТИР/ЖШШИР\s+(\d+)", t)
    r["Счёт плательщика"] = _g(r"(?<!\d)(\d{20})(?!\d)", t)
    r["МФО"] = _g(r"^МФО (\d+)", t)
    r["Банк"] = _g(rf"^Банк номи (.+?){NAME_END}", t)

    m = re.search(rf"({INT},\d{{2}})\s+({INT},\d{{2}})\s*USD", t)       # графа 5: сумма в сумах + в USD
    uzs, usd_total = (num(m.group(1)), num(m.group(2))) if m else (None, None)
    r["Курс, UZS за 1 USD"] = _course(t, uzs, usd_total)
    r["Таможенная стоимость, сум"] = uzs
    pair = re.search(rf"({INT},\d{{2}}) USD\s+({INT},\d{{2}}) USD", t)  # графа 13: две суммы подряд
    if pair:
        r["Стоимость, USD (знач. 1)"], r["Стоимость, USD (знач. 2)"] = num(pair.group(1)), num(pair.group(2))
    else:
        usd = re.findall(rf"({INT},\d{{2}}) USD", t)
        r["Стоимость, USD (знач. 1)"] = num(usd[0]) if len(usd) > 0 else None
        r["Стоимость, USD (знач. 2)"] = num(usd[1]) if len(usd) > 1 else None

    r["Код ТН ВЭД"] = _g(r"(?<!\d)(\d{10})(?!\d)", t)
    r["Брутто, кг"] = num(_g(r"(?<!\d)\d{10}(?!\d) (\d+,\d+)", t))
    q = re.search(r"(\d+(?:,\d+)?) ([^\W\d_]+\.?) (\d+,\d+)\s*$", t, re.M)
    r["Количество"] = num(q.group(1)) if q else None
    r["Ед. изм."] = q.group(2) if q else None
    r["Нетто, кг"] = num(q.group(3)) if q else None

    # товар: либо в одной строке с «14.», либо отдельной строкой между «11.» и «Товар хусусияти»
    prod = _g(r"\n([^\n]+?) 14\. ", t)
    if not prod or "USD" in prod:
        prod = None
        i0 = next((i for i, l in enumerate(ls) if re.search(r"(?:^|\s)11\.\s", l)), None)
        i1 = next((i for i, l in enumerate(ls) if l.startswith("Товар хусусияти")), None)
        if i0 is not None and i1 is not None and i1 > i0:
            for l in ls[i0 + 1:i1]:
                if (not l or "USD" in l or re.search(r"(?:^|\s)\d{1,2}\.\s", l) or re.fullmatch(r"[\d\s,.]+", l)):
                    continue
                prod = l
                break
    r["Товар"] = prod

    # страна отправления: строка «Название 203» после «14.»
    c = re.search(r"14\. [^\n]*\n(.+?) (\d{3})\s*$", t, re.M)
    if c:
        r["Страна отправления"], r["Код страны отправления"] = c.group(1).strip(), c.group(2)
    else:
        j = next((i for i, l in enumerate(ls) if re.search(r"(?:^|\s)14\.\s", l)), None)
        found = None
        if j is not None:
            for l in ls[j + 1:j + 5]:
                if re.search(r"(?:^|\s)15\.\s", l) or l.startswith("Товар хусусияти"):
                    break
                mm = re.fullmatch(r"(.+?) (\d{3})", l)
                if mm and not re.search(r"USD|UZS", l):
                    found = mm                                        # берём последнюю подходящую (страна идёт после товара)
        r["Страна отправления"] = found.group(1).strip() if found else None
        r["Код страны отправления"] = found.group(2) if found else None

    s = re.search(r"Товар хусусияти (.+?\)) (.+?) (\d{3})\s*$", t, re.M)
    r["Состояние товара"] = s.group(1).strip() if s else None
    r["Страна происхождения"] = s.group(2).strip() if s else None
    r["Код страны происхождения"] = s.group(3) if s else None

    pays = []
    for m in PAY_RE.finditer(t):                                      # «10 440 000,00 25 % 110 000,00 [БН]»
        code = m.group(1)
        r[f"Платёж {code}: база, сум"] = num(m.group(2))
        r[f"Платёж {code}: ставка, %"] = num(m.group(3))
        r[f"Платёж {code}: сумма, сум"] = num(m.group(4))
        pays.append(num(m.group(4)))
    total = num(_g(rf"тафсилоти:?\s*({INT},\d{{2}})", t))
    r["Итого платежей, сум"] = total if total is not None else (round(sum(pays), 2) if pays else None)
    r["Оформлено автоматически"] = "Да" if "Автоматик" in t else "Нет"
    if not r["БКО №"]:
        r["Ошибка"] = "Не удалось распознать ТПО"
    return r


def parse_invoice(t):
    """Счёт на оплату таможенных платежей."""
    r = {}
    r["БКО №"] = _g(BKO_RE, t)
    r["Плательщик"] = _g(r"^Тўловчи номи (.+)$", t)
    r["СТИР плательщика"] = _g(r"Тўловчи СТИР/ЖШШИР\s+(\d+)", t)
    r["Получатель"] = _g(r"^Қабул қилувчи (.+)$", t)
    r["Адрес получателя"] = _g(r"^Манзили (.+)$", t)
    r["Телефон получателя"] = _g(r"^Телефон рақами (.+)$", t)
    r["Счёт получателя"] = _g(r"^Хисоб рақами (\d+)", t)
    r["Банк получателя"] = _g(r"^Банк номи (.+)$", t)
    r["МФО получателя"] = _g(r"^МФО (\d+)", t)
    r["СТИР получателя"] = _g(r"^СТИР (\d+)", t)
    r["ИФУТ (OKED)"] = _g(r"^ИФУТ\(OKED\) (\d+)", t)
    r["Код назначения платежа"] = _g(r"^Тўлов мақсади (\S+~\S+)", t)
    m = re.search(rf"{BKO_RE} - (.+?) ({INT},\d{{2}})\s*$", t, re.M)
    r["Назначение платежа"] = f"{m.group(1)} - {m.group(2)}" if m else None
    r["Сумма к оплате, сум"] = num(m.group(3)) if m else None
    if not r["БКО №"]:
        r["Ошибка"] = "Не удалось распознать счёт"
    return r


def fetch_and_parse(kind, url):
    last = None
    for _ in range(3):
        try:
            resp = requests.get(url, timeout=40)
            resp.raise_for_status()
            if not resp.content.startswith(b"%PDF"):
                raise ValueError("по ссылке не PDF")
            text = pdf_text(resp.content)
            return parse_tpo(text) if kind == "tpo" else parse_invoice(text)
        except Exception as e:  # noqa
            last = e
            time.sleep(1)
    return {"Ошибка": str(last)[:200]}


PARSER_VER = 3                                    # при смене парсера старый кэш сбрасывается сам


@st.cache_resource
def _pdf_store(ver):
    """Общий кэш разобранных PDF — не качаем повторно."""
    return {}


def pdf_store():
    return _pdf_store(PARSER_VER)


def has_link(s):
    return s.astype(str).str.startswith("http")


def order_cols(cols):
    cols = list(cols)
    pay = [c for c in cols if re.match(r"Платёж \d+:", c)]
    rest = [c for c in cols if c not in pay]
    sub = {"база": 0, "ставка": 1, "сумма": 2}
    pay.sort(key=lambda c: (int(re.search(r"\d+", c).group()), sub.get(re.search(r": (\w+)", c).group(1), 9)))
    anchor = next((a for a in ("Итого платежей, сум", "Оформлено автоматически") if a in rest), None)
    i = rest.index(anchor) if anchor else len(rest)
    return rest[:i] + pay + rest[i:]


def build_pdf_df(df, kind, col, store):
    """Номер заказа + Трек-код + Продавец + все данные из PDF + ссылка."""
    rows = []
    sub = df[has_link(df[col])]
    tracks = sub[C_TRACK] if C_TRACK in sub.columns else [None] * len(sub)
    for o, tr, sel, u in zip(sub[C_ORDER], tracks, sub[C_SELLER], sub[col]):
        data = store.get((kind, u))
        if data is not None:
            rows.append({C_ORDER: o, C_TRACK: tr, C_SELLER: sel, **data, "Ссылка": u})
    out = pd.DataFrame(rows, columns=None if rows else [C_ORDER, C_TRACK, C_SELLER, "Ссылка"])
    out = out[order_cols(out.columns)]
    if "Ошибка" in out.columns:                       # «Ошибка» — в конец
        out = out[[c for c in out.columns if c != "Ошибка"] + ["Ошибка"]]
    return out


# ═════════════════════════ СТРАНИЦЫ ═════════════════════════
WEEKDAYS = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]
PURPLE_SCALE = [[0, "#F3EEFF"], [0.35, "#C9A8FF"], [1, "#7000FF"]]


def chart_title(text, sub=""):
    st.markdown(f'<div class="ct">{text}<small>{sub}</small></div>', unsafe_allow_html=True)


def daily_series(f):
    d = f.dropna(subset=[C_CREATED]).copy()
    if d.empty:
        return None
    d["_d"] = d[C_CREATED].dt.normalize()
    g = d.groupby("_d")
    idx = pd.date_range(d["_d"].min(), d["_d"].max())
    s = {"orders": g[C_ORDER].nunique(), "qty": g[C_QTY].sum(), "sum": g[C_SUM].sum(), "sellers": g[C_SELLER].nunique()}
    s = {k: v.reindex(idx, fill_value=0) for k, v in s.items()}
    o = s["orders"].astype(float)
    s["avg"] = (s["sum"].astype(float) / o.where(o != 0)).fillna(0.0)
    return s


def overview_charts(df):
    d = df.dropna(subset=[C_CREATED]).copy()
    if d.empty:
        return
    st.markdown('<div class="sec">Обзор</div>', unsafe_allow_html=True)
    ss = seller_summary(df)
    c1, c2 = st.columns([5, 3])
    with c1:
        m = st.radio("Показатель", list(METRICS), horizontal=True, key="ov_metric", label_visibility="collapsed")
        col, how = METRICS[m]
        d["_d"] = d[C_CREATED].dt.normalize()
        s = d.groupby("_d")[col].agg(how)
        s = s.reindex(pd.date_range(s.index.min(), s.index.max()), fill_value=0)
        fig = go.Figure()
        fig.add_trace(go.Scatter(x=s.index, y=s.values, name=m, mode="lines+markers", fill="tozeroy",
                                 line=dict(color=P["g1"], width=3, shape="spline", smoothing=0.7),
                                 marker=dict(size=6, color="#FFFFFF", line=dict(color=P["g1"], width=2)),
                                 fillcolor="rgba(112,0,255,.13)", hovertemplate="%{x|%d.%m.%Y}<br><b>%{y:,.0f}</b><extra></extra>"))
        if len(s) >= 7:
            fig.add_trace(go.Scatter(x=s.index, y=s.rolling(7, min_periods=1).mean().values, name="Среднее за 7 дн.",
                                     mode="lines", line=dict(color="#FF3D9A", width=2.2, dash="dot", shape="spline"),
                                     hovertemplate="%{y:,.0f}<extra>среднее 7 дн.</extra>"))
        fig.update_layout(showlegend=len(s) >= 7, legend=dict(orientation="h", y=1.12, x=0), xaxis_title=None, yaxis_title=None,
                          hovermode="x unified")
        chart_title("Динамика по дням", m)
        st.plotly_chart(style_fig(fig, 340), width="stretch")
    with c2:
        top = ss.head(7)
        labels, vals = list(top[C_SELLER]), list(top["Сумма, сум"])
        if len(ss) > 7:
            labels.append("Остальные")
            vals.append(ss["Сумма, сум"].iloc[7:].sum())
        fig = go.Figure(go.Pie(labels=labels, values=vals, hole=0.68, sort=False, direction="clockwise",
                               marker=dict(colors=COLORWAY, line=dict(color="#FFFFFF", width=3)),
                               textinfo="percent", textfont=dict(color="#FFFFFF", size=12),
                               hovertemplate="%{label}<br><b>%{value:,.0f}</b> сум · %{percent}<extra></extra>"))
        fig.add_annotation(text=f"<b>{fmt(sum(vals))}</b><br><span style='font-size:11px;color:{P['mute']}'>сум всего</span>",
                           showarrow=False, font=dict(size=17, color=P["ink"]))
        fig.update_layout(legend=dict(orientation="h", y=-0.08, font=dict(size=11)))
        chart_title("Доля продавцов", "по сумме")
        st.plotly_chart(style_fig(fig, 380), width="stretch")

    c3, c4 = st.columns(2)
    with c3:
        stg = df.groupby(C_STAGE)[C_ORDER].nunique()
        stg = stg.reindex(sorted(stg.index, key=stage_key))
        total = max(int(stg.sum()), 1)
        share = stg / total * 100
        mx = max(float(stg.max()), 1.0)
        cols = [f"rgba(112,0,255,{0.35 + 0.65 * v / mx:.2f})" for v in stg.values]
        fig = go.Figure(go.Bar(
            y=[str(x) for x in stg.index], x=stg.values, orientation="h",
            marker=dict(color=cols, cornerradius=8),
            text=[f"{fmt(v)} · {s:.1f}%" for v, s in zip(stg.values, share.values)],
            textposition="outside", cliponaxis=False,
            hovertemplate="%{y}<br><b>%{x:,.0f}</b> заказов<extra></extra>"))
        fig.update_yaxes(autorange="reversed", title=None)
        fig.update_xaxes(title=None, range=[0, mx * 1.28])
        chart_title("Заказы по этапам", "доля от всех заказов")
        st.plotly_chart(style_fig(fig, 340), width="stretch")
    with c4:
        d["_wd"] = d[C_CREATED].dt.dayofweek
        hrs = d[C_CREATED].dt.hour
        if hrs.nunique() > 1:
            z = (d.assign(_h=hrs).pivot_table(index="_wd", columns="_h", values=C_ORDER, aggfunc="nunique", fill_value=0)
                 .reindex(index=range(7), columns=range(24), fill_value=0))
            xl, sub = [f"{h:02d}" for h in range(24)], "день недели × час"
        else:
            wk = period_start(d[C_CREATED], "Неделя")
            z = d.assign(_w=wk).pivot_table(index="_wd", columns="_w", values=C_ORDER, aggfunc="nunique", fill_value=0)
            z = z.reindex(index=range(7), fill_value=0)
            xl, sub = [period_label(pd.Timestamp(x), "Неделя") for x in z.columns], "день недели × неделя"
        fig = go.Figure(go.Heatmap(z=z.values, x=xl, y=WEEKDAYS, colorscale=PURPLE_SCALE, xgap=3, ygap=3, showscale=False,
                                   hovertemplate="%{y} · %{x}<br><b>%{z}</b> заказов<extra></extra>"))
        fig.update_yaxes(autorange="reversed")
        fig.update_xaxes(type="category")
        chart_title("Когда создают заказы", sub)
        st.plotly_chart(style_fig(fig, 340), width="stretch")


def page_summary(df):
    overview_charts(df)
    ss = seller_summary(df)
    tot = pd.DataFrame([{
        C_SELLER: "Итого", "Заказов": ss["Заказов"].sum(), "Штук": ss["Штук"].sum(),
        "Сумма, сум": ss["Сумма, сум"].sum(), "Первый заказ": ss["Первый заказ"].min(),
        "Последний заказ": ss["Последний заказ"].max(), "Доля суммы, %": 100.0,
        "Средний чек, сум": round(ss["Сумма, сум"].sum() / max(ss["Заказов"].sum(), 1)),
    }])
    ss_full = pd.concat([ss, tot], ignore_index=True)

    st.markdown('<div class="sec">Итого по продавцам</div>', unsafe_allow_html=True)
    c1, c2 = st.columns([3, 2])
    with c1:
        html_table(ss_full, total_row=True)
    with c2:
        fig = px.bar(ss.sort_values("Сумма, сум"), x="Сумма, сум", y=C_SELLER, orientation="h",
                     color="Сумма, сум", color_continuous_scale=[[0, "#CDB0FF"], [1, "#7000FF"]], text="Заказов")
        fig.update_traces(texttemplate="%{text} зак.", textposition="outside", marker_cornerradius=8)
        fig.update_coloraxes(showscale=False)
        fig.update_layout(yaxis_title=None, xaxis_title="Сумма, сум")
        st.plotly_chart(style_fig(fig, 330), width="stretch")

    st.markdown('<div class="sec">Динамика по продавцам</div>', unsafe_allow_html=True)
    metric = st.radio("Показатель", list(METRICS), horizontal=True, key="metric")
    tabs = st.tabs([f"📅 {GRANS[g]}" for g in GRANS])
    for tb, gran in zip(tabs, GRANS):
        with tb:
            pv, long, order = build_pivot(df, gran, metric)
            if pv.empty:
                st.info("Нет данных.")
                continue
            fig = px.bar(long, x="Период", y="v", color=C_SELLER, barmode="stack",
                         category_orders={"Период": order}, color_discrete_sequence=COLORWAY, labels={"v": metric})
            fig.update_layout(legend=dict(orientation="h", y=-0.25, title=None), xaxis_title=None)
            st.plotly_chart(style_fig(fig, 380), width="stretch")
            html_table(pv.reset_index(), total_row=True, total_col=True, zero_dash=True, stick=True)
            st.write("")
            dl(f"⬇️ Excel: {GRANS[gran]} · {metric}", {f"{GRANS[gran]} · {metric}": pv.reset_index()},
               f"svodnaya_{gran.lower()}_{metric.split(',')[0].lower()}.xlsx", key=f"dl_{gran}_{metric}")

    sp = stage_pivot(df)
    st.markdown('<div class="sec">Этапы по продавцам (кол-во заказов)</div>', unsafe_allow_html=True)
    html_table(sp.reset_index(), total_row=True, total_col=True, zero_dash=True, stick=True)

    all_sheets = {"Итого по продавцам": ss_full}
    for gran in GRANS:
        for mt in METRICS:
            p, _, _ = build_pivot(df, gran, mt)
            if not p.empty:
                all_sheets[f"{GRANS[gran]} · {mt}"] = p.reset_index()
    all_sheets["Этапы по продавцам"] = sp.reset_index()
    st.write("")
    dl("⬇️ Все сводные — один Excel (по дням / неделям / месяцам × заказы / штуки / сумма)",
       all_sheets, "svodnye_po_prodavcam.xlsx", key="dl_all_pivots")


def page_pdf(df):
    store = pdf_store()
    targets = []
    for kind, col in (("tpo", C_TPO), ("inv", C_INV)):
        if col in df.columns:
            targets += [(kind, u) for u in df[has_link(df[col])][col]]
    uniq = list(dict.fromkeys(targets))
    todo = [x for x in uniq if x not in store]
    n_tpo = sum(1 for k, _ in uniq if k == "tpo")
    n_inv = sum(1 for k, _ in uniq if k == "inv")

    c = st.columns(4)
    c[0].markdown(kpi("🧾", "ТПО со ссылкой", fmt(n_tpo)), unsafe_allow_html=True)
    c[1].markdown(kpi("💳", "Счетов со ссылкой", fmt(n_inv)), unsafe_allow_html=True)
    c[2].markdown(kpi("✅", "Уже извлечено", fmt(len(uniq) - len(todo))), unsafe_allow_html=True)
    c[3].markdown(kpi("⏳", "Осталось извлечь", fmt(len(todo))), unsafe_allow_html=True)
    st.write("")

    if todo and st.button(f"📥 Извлечь данные из PDF ({len(todo)} шт.)", key="parse_pdf"):
        bar = st.progress(0.0, text="Скачиваю и разбираю PDF…")
        done = 0
        with ThreadPoolExecutor(PDF_WORKERS) as ex:
            futs = {ex.submit(fetch_and_parse, k, u): (k, u) for k, u in todo}
            for f in as_completed(futs):
                store[futs[f]] = f.result()
                done += 1
                bar.progress(done / len(todo), text=f"Обработано {done} из {len(todo)}")
        bar.empty()
        st.rerun()
    elif not todo and uniq:
        st.success("Все PDF по выбранным заказам уже извлечены.")

    tpo = build_pdf_df(df, "tpo", C_TPO, store) if C_TPO in df.columns else pd.DataFrame()
    inv = build_pdf_df(df, "inv", C_INV, store) if C_INV in df.columns else pd.DataFrame()
    if tpo.empty and inv.empty:
        st.info("Нажмите «Извлечь данные из PDF» — данные появятся здесь.")
        return

    # одна Excel-выгрузка, две вкладки
    dl("⬇️ Excel: ТПО + Счета на оплату (одна книга, две вкладки)",
       {"ТПО": tpo, "Счета на оплату": inv}, "tpo_i_scheta.xlsx", key="dl_pdf_all")
    t1, t2 = st.tabs(["🧾 ТПО (БКО)", "💳 Счета на оплату"])
    with t1:
        if tpo.empty:
            st.info("Данных по ТПО пока нет.")
        else:
            html_table(tpo)
    with t2:
        if inv.empty:
            st.info("Данных по счетам пока нет.")
        else:
            html_table(inv)


def page_orders(df):
    st.markdown('<div class="sec">Все заказы по фильтрам</div>', unsafe_allow_html=True)
    html_table(df)
    st.write("")
    dl("⬇️ Excel: заказы", {"Заказы": df}, "zakazy.xlsx", key="dl_orders")


# ═════════════════════════ ПРИЛОЖЕНИЕ ═════════════════════════
def main():
    st.markdown(CSS, unsafe_allow_html=True)
    st.session_state.setdefault("page", PAGES[0])

    try:
        raw, loaded_at, note = get_data()
    except Exception as e:  # noqa
        st.error(f"Не удалось загрузить Google Таблицу: {e}")
        st.stop()
    df = prepare(raw)

    # ── боковая панель: меню, статус, фильтры
    with st.sidebar:
        for p_ in PAGES:
            if st.button(f"{NAV_ICONS[p_]}  {p_}", key=f"nav_{p_}", width="stretch",
                         type="primary" if st.session_state.page == p_ else "secondary"):
                st.session_state.page = p_
                st.rerun()
        st.markdown(f'<div class="sidecard{" warn" if note else ""}"><b><i></i>'
                    f'{"Таблица обновляется" if note else "Данные актуальные"}</b>данные от {loaded_at}</div>',
                    unsafe_allow_html=True)
        if st.button("🔄  Обновить данные", key="refresh", width="stretch"):
            get_data(force=True)
            st.rerun()

        st.markdown('<div class="side-h">Фильтры</div>', unsafe_allow_html=True)
        d = df[C_CREATED].dropna().dt.date
        mn, mx = d.min(), d.max()
        rng = st.date_input("Период (дата создания)", (mn, mx), min_value=mn, max_value=mx)
        rng = tuple(rng) if isinstance(rng, (tuple, list)) else (rng,)
        d1, d2 = rng[0], rng[-1]
        sellers = sorted(df[C_SELLER].unique())
        sel = st.multiselect("Продавцы", sellers, default=sellers)
        stages = sorted(df[C_STAGE].dropna().unique(), key=stage_key)
        stg = st.multiselect("Этапы", stages, default=stages)

    m = df[C_CREATED].dt.date.between(d1, d2) & df[C_SELLER].isin(sel) & df[C_STAGE].isin(stg)
    f = df[m].reset_index(drop=True)

    page = st.session_state.page
    st.markdown(f'<div class="top"><div class="crumb">Бонд · Uzum</div><h1><span>{page}</span></h1>'
                f'<div class="upd">Данные от {loaded_at} · заказов в выборке: {fmt(len(f))}</div></div>',
                unsafe_allow_html=True)
    if note:
        st.markdown(f'<div class="warnbar">⚠️ {html.escape(note)}</div>', unsafe_allow_html=True)
    if f.empty:
        st.warning("По выбранным фильтрам данных нет.")
        st.stop()

    n_ord = f[C_ORDER].nunique()
    ds = daily_series(f)

    def sp(key):
        return spark_svg(ds[key].values, key) if ds else ""

    k = st.columns(5)
    k[0].markdown(kpi("📦", "Заказов", fmt(n_ord), sp("orders")), unsafe_allow_html=True)
    k[1].markdown(kpi("🔢", "Штук", fmt(f[C_QTY].sum()), sp("qty")), unsafe_allow_html=True)
    k[2].markdown(kpi("💰", "Сумма, сум", fmt(f[C_SUM].sum()), sp("sum")), unsafe_allow_html=True)
    k[3].markdown(kpi("🏷️", "Продавцов", fmt(f[C_SELLER].nunique()), sp("sellers")), unsafe_allow_html=True)
    k[4].markdown(kpi("🧮", "Средний чек, сум", fmt(f[C_SUM].sum() / max(n_ord, 1)), sp("avg")), unsafe_allow_html=True)
    st.write("")

    if page == PAGES[0]:
        page_summary(f)
    elif page == PAGES[1]:
        page_pdf(f)
    else:
        page_orders(f)


if __name__ == "__main__":
    main()
