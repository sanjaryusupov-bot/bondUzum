# -*- coding: utf-8 -*-
"""
Дашборд: заказы бондового склада (Uzum) — Streamlit
Запуск:       streamlit run app.py
Зависимости:  pip install -U "streamlit>=1.50" pandas openpyxl xlsxwriter pdfplumber requests plotly
"""
import io
import re
import time
from concurrent.futures import ThreadPoolExecutor, as_completed

import pandas as pd
import pdfplumber
import plotly.express as px
import requests
import streamlit as st

# ═════════════════════════ НАСТРОЙКИ ═════════════════════════
DEFAULT_SHEET_URL = "https://docs.google.com/spreadsheets/d/1GfRdpsd-9bUkSGcHE_pEQZ_Z0fHmUEBsH9Wuzhz7a8U/edit?gid=0#gid=0"
HIDE_SELLERS = ["UZUM TEST SELLER"]          # тестовые данные — нигде не показываем
RED = "#E30613"
PALETTE = [RED, "#1F1F1F", "#8E8E93", "#FF7A85", "#9E000C", "#C7C7CC", "#5A5A5F", "#FFB3B9"]
PDF_WORKERS = 8

C_STAGE, C_ORDER, C_CREATED, C_SHIP = "Этап", "Номер заказа", "Создан", "Дата отгрузки"
C_SELLER, C_QTY, C_SUM = "Продавец", "Штук", "Стоимость продажи, сум"
C_INV, C_TPO = "Ссылка на счёт на оплату", "Ссылка на ТПО"
REQUIRED = [C_STAGE, C_ORDER, C_CREATED, C_SELLER, C_QTY, C_SUM]

METRICS = {                                   # название -> (колонка, агрегат)
    "Заказы": (C_ORDER, "nunique"),
    "Штук": (C_QTY, "sum"),
    "Сумма, сум": (C_SUM, "sum"),
}
GRANS = {"День": "Дни", "Неделя": "Недели", "Месяц": "Месяцы"}
MONTHS = ["янв", "фев", "мар", "апр", "май", "июн", "июл", "авг", "сен", "окт", "ноя", "дек"]

st.set_page_config(page_title="Бонд · Uzum — заказы", page_icon="📦", layout="wide")

CSS = f"""
<style>
.stApp {{ background:#F5F5F7; }}
header[data-testid="stHeader"] {{ background:transparent; }}
.block-container {{ padding-top:1.2rem; max-width:1550px; }}
section[data-testid="stSidebar"] {{ background:#fff; border-right:1px solid #ececec; }}
.mg-hero {{ background:linear-gradient(135deg,{RED} 0%,#B8000F 100%); color:#fff; border-radius:22px;
  padding:22px 30px; margin-bottom:18px; box-shadow:0 10px 28px rgba(227,6,19,.28); }}
.mg-hero h1 {{ margin:0; font-size:1.8rem; font-weight:800; color:#fff; padding:0; }}
.mg-hero p  {{ margin:4px 0 0; opacity:.9; font-size:.95rem; }}
.mg-kpi {{ background:#fff; border-radius:18px; padding:16px 18px; border-left:6px solid {RED};
  box-shadow:0 2px 12px rgba(0,0,0,.06); height:100%; }}
.mg-kpi .l {{ color:#7a7a80; font-size:.74rem; text-transform:uppercase; letter-spacing:.05em; font-weight:600; }}
.mg-kpi .v {{ color:#1c1c1e; font-size:1.65rem; font-weight:800; line-height:1.25; }}
.mg-card-title {{ font-size:1.15rem; font-weight:800; color:#1c1c1e; margin:18px 0 6px; }}
.stTabs [data-baseweb="tab-list"] {{ gap:8px; }}
.stTabs [data-baseweb="tab"] {{ background:#fff; border-radius:999px; padding:8px 20px; font-weight:700;
  box-shadow:0 1px 4px rgba(0,0,0,.06); height:auto; }}
.stTabs [aria-selected="true"] {{ background:{RED}; }}
.stTabs [aria-selected="true"] p {{ color:#fff !important; }}
.stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"] {{ display:none; }}
.stButton > button, .stDownloadButton > button {{ border-radius:999px; background:{RED}; color:#fff; border:0;
  font-weight:700; padding:.5rem 1.3rem; }}
.stButton > button:hover, .stDownloadButton > button:hover {{ background:#B8000F; color:#fff; border:0; }}
div[data-testid="stDataFrame"] {{ border-radius:14px; overflow:hidden; box-shadow:0 2px 10px rgba(0,0,0,.05); }}
span[data-baseweb="tag"] {{ background:{RED} !important; }}
</style>
"""


# ═════════════════════════ УТИЛИТЫ ═════════════════════════
def fmt(x):
    if pd.isna(x):
        return ""
    return f"{x:,.0f}".replace(",", " ")


def kpi(label, value):
    return f'<div class="mg-kpi"><div class="l">{label}</div><div class="v">{value}</div></div>'


def to_excel(sheets: dict) -> bytes:
    """dict {имя листа: DataFrame} -> xlsx (красная шапка, автоширина, фильтр)."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter", datetime_format="dd.mm.yyyy hh:mm") as w:
        hdr = w.book.add_format({"bold": True, "bg_color": RED, "font_color": "#FFFFFF",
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


# ═════════════════════════ ЗАГРУЗКА ДАННЫХ ═════════════════════════
def sheet_export_url(url):
    m = re.search(r"/d/([\w-]+)", url)
    if not m:
        raise ValueError("Это не похоже на ссылку Google Таблицы")
    g = re.search(r"gid=(\d+)", url)
    return f"https://docs.google.com/spreadsheets/d/{m.group(1)}/export?format=xlsx&gid={g.group(1) if g else 0}"


@st.cache_data(ttl=300, show_spinner="Загружаю таблицу из Google…")
def load_google(url):
    r = requests.get(sheet_export_url(url), timeout=90)
    r.raise_for_status()
    if not r.content.startswith(b"PK"):
        raise ValueError("Google вернул не Excel. Откройте доступ «Все, у кого есть ссылка — читатель» "
                         "или загрузите файл вручную.")
    return pd.read_excel(io.BytesIO(r.content))


def prepare(df):
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    miss = [c for c in REQUIRED if c not in df.columns]
    if miss:
        st.error(f"В таблице нет колонок: {', '.join(miss)}")
        st.stop()
    for c in (C_CREATED, C_SHIP):
        if c in df.columns:
            df[c] = pd.to_datetime(df[c], errors="coerce")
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


def build_pivot(df, date_col, gran, metric):
    col, how = METRICS[metric]
    d = df.dropna(subset=[date_col]).copy()
    if d.empty:
        return pd.DataFrame(), pd.DataFrame(), []
    d["_p"] = period_start(d[date_col], gran)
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
    g["Средний чек, сум"] = (g["Сумма, сум"] / g["Заказов"].replace(0, pd.NA)).astype(float).round(0)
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
        return "\n".join((p.extract_text() or "") for p in pdf.pages)


def parse_tpo(t):
    """Общий таможенный приходный ордер (БКО / ТПО)."""
    r = {}
    r["БКО №"] = _g(BKO_RE, t)
    r["Дата БКО"] = _g(r"/(\d{2}\.\d{2}\.\d{4})/", r["БКО №"] or "")
    r["Плательщик"] = _g(r"^Тўловчи (?!СТИР)(.+?)(?: 1 USD.*)?$", t)
    r["СТИР плательщика"] = _g(r"Тўловчи СТИР/ЖШШИР\s+(\d+)", t)
    r["Счёт плательщика"] = _g(r"(?<!\d)(\d{20})(?!\d)", t)
    r["МФО"] = _g(r"^МФО (\d+)", t)
    r["Банк"] = _g(r"^Банк номи (.+?)(?: \d+(?:,\d+)? \S+ \d+,\d+)?$", t)
    r["Курс, UZS за 1 USD"] = num(_g(r"(\d[\d ]*,\d+) UZS", t))
    usd = re.findall(rf"({INT},\d{{2}}) USD", t)
    r["Стоимость, USD (знач. 1)"] = num(usd[0]) if len(usd) > 0 else None
    r["Стоимость, USD (знач. 2)"] = num(usd[1]) if len(usd) > 1 else None
    r["Код ТН ВЭД"] = _g(r"(?<!\d)(\d{10})(?!\d)", t)
    r["Брутто, кг"] = num(_g(r"(?<!\d)\d{10}(?!\d) (\d+,\d+)", t))
    q = re.search(r"(\d+(?:,\d+)?) ([^\W\d_]+\.?) (\d+,\d+)\s*$", t, re.M)
    r["Количество"] = num(q.group(1)) if q else None
    r["Ед. изм."] = q.group(2) if q else None
    r["Нетто, кг"] = num(q.group(3)) if q else None
    r["Товар"] = _g(r"\n([^\n]+?) 14\. ", t)
    c = re.search(r"14\. [^\n]*\n(.+?) (\d{3})\s*$", t, re.M)
    r["Страна отправления"] = c.group(1).strip() if c else None
    r["Код страны отправления"] = c.group(2) if c else None
    s = re.search(r"Товар хусусияти (.+?\)) (.+?) (\d{3})\s*$", t, re.M)
    r["Состояние товара"] = s.group(1).strip() if s else None
    r["Страна происхождения"] = s.group(2).strip() if s else None
    r["Код страны происхождения"] = s.group(3) if s else None
    for m in re.finditer(rf"^(\d{{2}}) ({INT},\d{{2}}) (\d+(?:,\d+)?) ?% ({INT},\d{{2}})$", t, re.M):
        code = m.group(1)
        r[f"Платёж {code}: база, сум"] = num(m.group(2))
        r[f"Платёж {code}: ставка, %"] = num(m.group(3))
        r[f"Платёж {code}: сумма, сум"] = num(m.group(4))
    r["Итого платежей, сум"] = num(_g(rf"тафсилоти:\s*({INT},\d{{2}})", t))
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


@st.cache_resource
def pdf_store():
    """Общий кэш разобранных PDF — не качаем повторно."""
    return {}


def has_link(s):
    return s.astype(str).str.startswith("http")


def build_pdf_df(df, kind, col, store):
    rows = []
    sub = df[has_link(df[col])]
    for o, sel, u in zip(sub[C_ORDER], sub[C_SELLER], sub[col]):
        data = store.get((kind, u))
        if data is not None:
            rows.append({C_ORDER: o, C_SELLER: sel, **data, "Ссылка": u})
    out = pd.DataFrame(rows)
    if "Ошибка" in out.columns:                       # «Ошибка» — в конец
        out = out[[c for c in out.columns if c != "Ошибка"] + ["Ошибка"]]
    return out


# ═════════════════════════ ВКЛАДКИ ═════════════════════════
def tab_summary(df, date_col):
    st.markdown('<div class="mg-card-title">Итого по продавцам</div>', unsafe_allow_html=True)
    ss = seller_summary(df)
    tot = pd.DataFrame([{
        C_SELLER: "Итого", "Заказов": ss["Заказов"].sum(), "Штук": ss["Штук"].sum(),
        "Сумма, сум": ss["Сумма, сум"].sum(), "Первый заказ": ss["Первый заказ"].min(),
        "Последний заказ": ss["Последний заказ"].max(), "Доля суммы, %": 100.0,
        "Средний чек, сум": round(ss["Сумма, сум"].sum() / max(ss["Заказов"].sum(), 1)),
    }])
    ss_full = pd.concat([ss, tot], ignore_index=True)
    c1, c2 = st.columns([3, 2])
    with c1:
        st.dataframe(ss_full, width="stretch", hide_index=True, column_config={
            "Заказов": st.column_config.NumberColumn(format="%d"),
            "Штук": st.column_config.NumberColumn(format="%d"),
            "Сумма, сум": st.column_config.NumberColumn(format="%d"),
            "Средний чек, сум": st.column_config.NumberColumn(format="%d"),
            "Первый заказ": st.column_config.DatetimeColumn(format="DD.MM.YYYY HH:mm"),
            "Последний заказ": st.column_config.DatetimeColumn(format="DD.MM.YYYY HH:mm"),
        })
    with c2:
        fig = px.bar(ss.sort_values("Сумма, сум"), x="Сумма, сум", y=C_SELLER, orientation="h",
                     color_discrete_sequence=[RED], text="Заказов")
        fig.update_traces(texttemplate="%{text} зак.", textposition="outside")
        fig.update_layout(template="plotly_white", height=340, margin=dict(l=0, r=10, t=10, b=0),
                          yaxis_title=None, xaxis_title="Сумма, сум")
        st.plotly_chart(fig, width="stretch")

    st.markdown('<div class="mg-card-title">Динамика по продавцам</div>', unsafe_allow_html=True)
    metric = st.radio("Показатель", list(METRICS), horizontal=True, key="metric")
    tabs = st.tabs([f"📅 {GRANS[g]}" for g in GRANS])
    all_sheets = {"Итого по продавцам": ss_full}
    for tb, gran in zip(tabs, GRANS):
        with tb:
            pv, long, order = build_pivot(df, date_col, gran, metric)
            if pv.empty:
                st.info("Нет данных для выбранной даты.")
                continue
            fig = px.bar(long, x="Период", y="v", color=C_SELLER, barmode="stack",
                         category_orders={"Период": order}, color_discrete_sequence=PALETTE,
                         labels={"v": metric})
            fig.update_layout(template="plotly_white", height=380, margin=dict(l=0, r=0, t=10, b=0),
                              legend=dict(orientation="h", y=-0.25, title=None), xaxis_title=None)
            st.plotly_chart(fig, width="stretch")
            st.dataframe(pv.style.format(lambda x: fmt(x) if x else "–"), width="stretch")
            dl(f"⬇️ Excel: {GRANS[gran]} · {metric}", {f"{GRANS[gran]} · {metric}": pv.reset_index()},
               f"svodnaya_{gran.lower()}_{metric.split(',')[0].lower()}.xlsx", key=f"dl_{gran}_{metric}")
    # все 9 сводных (3 периода × 3 показателя) в одном файле
    for gran in GRANS:
        for mt in METRICS:
            p, _, _ = build_pivot(df, date_col, gran, mt)
            if not p.empty:
                all_sheets[f"{GRANS[gran]} · {mt}"] = p.reset_index()
    sp = stage_pivot(df)
    all_sheets["Этапы по продавцам"] = sp.reset_index()

    st.markdown('<div class="mg-card-title">Этапы по продавцам (кол-во заказов)</div>', unsafe_allow_html=True)
    st.dataframe(sp, width="stretch")
    st.divider()
    dl("⬇️ Все сводные — один Excel (по дням / неделям / месяцам × заказы / штуки / сумма)",
       all_sheets, "svodnye_po_prodavcam.xlsx", key="dl_all_pivots")


def tab_pdf(df):
    store = pdf_store()
    targets = []
    for kind, col in (("tpo", C_TPO), ("inv", C_INV)):
        if col in df.columns:
            sub = df[has_link(df[col])]
            targets += [(kind, u) for u in sub[col]]
    uniq = list(dict.fromkeys(targets))
    todo = [x for x in uniq if x not in store]
    n_tpo = sum(1 for k, _ in uniq if k == "tpo")
    n_inv = sum(1 for k, _ in uniq if k == "inv")

    c = st.columns(4)
    c[0].markdown(kpi("ТПО со ссылкой", fmt(n_tpo)), unsafe_allow_html=True)
    c[1].markdown(kpi("Счетов со ссылкой", fmt(n_inv)), unsafe_allow_html=True)
    c[2].markdown(kpi("Уже извлечено", fmt(len(uniq) - len(todo))), unsafe_allow_html=True)
    c[3].markdown(kpi("Осталось извлечь", fmt(len(todo))), unsafe_allow_html=True)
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

    sheets = {}
    t1, t2 = st.tabs(["🧾 ТПО (БКО)", "💳 Счета на оплату"])
    with t1:
        if tpo.empty:
            st.info("Данных по ТПО пока нет.")
        else:
            st.dataframe(tpo, width="stretch", hide_index=True)
            dl("⬇️ Excel: ТПО", {"ТПО": tpo}, "tpo.xlsx", key="dl_tpo")
            sheets["ТПО"] = tpo
    with t2:
        if inv.empty:
            st.info("Данных по счетам пока нет.")
        else:
            st.dataframe(inv, width="stretch", hide_index=True)
            dl("⬇️ Excel: счета на оплату", {"Счета на оплату": inv}, "scheta.xlsx", key="dl_inv")
            sheets["Счета на оплату"] = inv
    if not tpo.empty and not inv.empty:
        sheets["ТПО + счёт"] = tpo.merge(inv, on=[C_ORDER, C_SELLER], how="outer", suffixes=(" (ТПО)", " (счёт)"))
    st.divider()
    dl("⬇️ Общая выгрузка: ТПО + счета (один Excel, листы: ТПО / Счета / ТПО + счёт)",
       sheets, "tpo_i_scheta.xlsx", key="dl_pdf_all")


def tab_orders(df):
    st.markdown('<div class="mg-card-title">Все заказы по фильтрам</div>', unsafe_allow_html=True)
    cfg = {}
    for col in (C_TPO, C_INV):
        if col in df.columns:
            cfg[col] = st.column_config.LinkColumn(col, display_text="PDF")
    cfg[C_SUM] = st.column_config.NumberColumn(format="%d")
    cfg[C_ORDER] = st.column_config.NumberColumn(format="%d")
    st.dataframe(df, width="stretch", hide_index=True, column_config=cfg)
    dl("⬇️ Excel: заказы", {"Заказы": df}, "zakazy.xlsx", key="dl_orders")


# ═════════════════════════ ПРИЛОЖЕНИЕ ═════════════════════════
def main():
    st.markdown(CSS, unsafe_allow_html=True)
    st.markdown('<div class="mg-hero"><h1>📦 Заказы бондового склада · Uzum</h1>'
                '<p>Сводная по продавцам · динамика по дням, неделям и месяцам · данные из ТПО и счетов</p></div>',
                unsafe_allow_html=True)

    # ── источник данных
    with st.sidebar:
        st.markdown("### Источник данных")
        src = st.radio("Откуда брать", ["Google Таблица", "Файл Excel"], label_visibility="collapsed")
        raw = None
        if src == "Google Таблица":
            url = st.text_input("Ссылка на таблицу", DEFAULT_SHEET_URL)
            if st.button("🔄 Обновить данные"):
                load_google.clear()
            try:
                raw = load_google(url)
            except Exception as e:  # noqa
                st.error(f"Не удалось загрузить: {e}")
                st.info("Переключитесь на «Файл Excel» и загрузите выгрузку вручную.")
        else:
            up = st.file_uploader("Файл .xlsx", type=["xlsx"])
            if up:
                raw = pd.read_excel(up)
    if raw is None:
        st.stop()
    df = prepare(raw)

    # ── фильтры
    with st.sidebar:
        st.markdown("### Фильтры")
        d = df[C_CREATED].dropna().dt.date
        mn, mx = d.min(), d.max()
        rng = st.date_input("Период (дата создания)", (mn, mx), min_value=mn, max_value=mx)
        rng = tuple(rng) if isinstance(rng, (tuple, list)) else (rng,)
        d1, d2 = (rng[0], rng[-1])
        sellers = sorted(df[C_SELLER].unique())
        sel = st.multiselect("Продавцы", sellers, default=sellers)
        stages = sorted(df[C_STAGE].dropna().unique(), key=stage_key)
        stg = st.multiselect("Этапы", stages, default=stages)
        date_opts = [c for c in (C_CREATED, C_SHIP) if c in df.columns]
        date_col = st.radio("Группировать периоды по дате", date_opts, horizontal=False)

    m = (df[C_CREATED].dt.date.between(d1, d2)) & df[C_SELLER].isin(sel) & df[C_STAGE].isin(stg)
    f = df[m].reset_index(drop=True)
    if f.empty:
        st.warning("По выбранным фильтрам данных нет.")
        st.stop()

    # ── KPI
    k = st.columns(5)
    n_ord = f[C_ORDER].nunique()
    k[0].markdown(kpi("Заказов", fmt(n_ord)), unsafe_allow_html=True)
    k[1].markdown(kpi("Штук", fmt(f[C_QTY].sum())), unsafe_allow_html=True)
    k[2].markdown(kpi("Сумма, сум", fmt(f[C_SUM].sum())), unsafe_allow_html=True)
    k[3].markdown(kpi("Продавцов", fmt(f[C_SELLER].nunique())), unsafe_allow_html=True)
    k[4].markdown(kpi("Средний чек, сум", fmt(f[C_SUM].sum() / max(n_ord, 1))), unsafe_allow_html=True)
    st.write("")

    t1, t2, t3 = st.tabs(["📊 Сводная по продавцам", "🧾 ТПО и счета (PDF)", "📦 Заказы"])
    with t1:
        tab_summary(f, date_col)
    with t2:
        tab_pdf(f)
    with t3:
        tab_orders(f)


if __name__ == "__main__":
    main()