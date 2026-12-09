import io
import os
import math
import time
import base64
import sqlite3
from datetime import date
import pandas as pd
import numpy as np
import plotly.graph_objects as go
import plotly.express as px
import streamlit as st
import streamlit.components.v1 as components
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.naive_bayes import MultinomialNB
from sklearn.ensemble import IsolationForest
from google import genai
from google.genai import types

st.set_page_config(
    page_title="СметаПульс — Смета доходов и расходов",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# --- СТИЛИ: OPEN SANS ДЛЯ ТЕКСТА, FUTURA ДЛЯ ЗАГОЛОВКОВ, ЗАЩИТА ОТ ПЕРЕПОЛНЕНИЯ ---
st.markdown("""
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Open+Sans:ital,wght@0,400;0,500;0,600;0,700;0,800;1,400;1,600&display=swap" rel="stylesheet">

<style>
:root {
    --font-body: 'Open Sans', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
    --font-heading: 'Futura', 'Century Gothic', 'Tw Cen MT', 'Open Sans', sans-serif;
}

[data-testid="stAppViewContainer"],
.stApp {
    background-color: #94A3B8 !important;
    font-family: var(--font-body) !important;
    font-size: 18px !important;
}

[data-testid="stMain"] {
    background: transparent !important;
}

.block-container {
    background-color: #FFFFFF !important;
    padding-top: 1.6rem;
    padding-bottom: 3.2rem;
    padding-left: 2.5rem;
    padding-right: 2.5rem;
    max-width: 1680px !important;
    overflow-x: clip !important;
}

div[data-testid="stVerticalBlockBorderWrapper"] {
    background-color: #FFFFFF !important;
    border: 1px solid #CBD5E1 !important;
    border-radius: 14px !important;
    box-shadow: 0 4px 14px rgba(15, 23, 42, 0.06) !important;
    padding: 0.45rem !important;
    overflow: hidden !important;
}

html, body, p, span, div, label, li, input, textarea, select, button, [class*="css"] {
    font-family: var(--font-body);
    overflow-wrap: break-word;
    word-break: normal;
}

html, body, [class*="css"] {
    font-size: 18px;
    line-height: 1.5;
}

h1, h2, h3, h4, h5, h6,
[data-testid="stMarkdownContainer"] h1,
[data-testid="stMarkdownContainer"] h2,
[data-testid="stMarkdownContainer"] h3,
[data-testid="stMarkdownContainer"] h4,
[data-testid="stMarkdownContainer"] h5,
[data-testid="stMarkdownContainer"] h6 {
    font-family: var(--font-heading) !important;
    letter-spacing: 0.01em;
    line-height: 1.25 !important;
    overflow-wrap: break-word !important;
    word-break: normal !important;
    margin-top: 0.25rem !important;
    margin-bottom: 0.5rem !important;
}

[data-testid="stMarkdownContainer"] p,
[data-testid="stMarkdownContainer"] li,
[data-testid="stCaptionContainer"],
[data-testid="stAlert"] p,
[data-testid="stAlert"] li,
[data-testid="stAlert"] div {
    font-family: var(--font-body) !important;
    font-size: 18px !important;
    line-height: 1.55 !important;
    overflow-wrap: break-word !important;
    word-break: normal !important;
}

[data-testid="stCaptionContainer"] {
    font-size: 16px !important;
}

label,
[data-testid="stWidgetLabel"] p {
    font-family: var(--font-body) !important;
    font-size: 16px !important;
    font-weight: 600 !important;
    line-height: 1.35 !important;
}

input, textarea, [data-baseweb="input"] input, [data-baseweb="select"] span {
    font-family: var(--font-body) !important;
    font-size: 17px !important;
    line-height: 1.4 !important;
}

.stButton > button,
.stDownloadButton > button,
button[kind="primary"],
button[kind="secondary"] {
    font-family: var(--font-body) !important;
    font-size: 17px !important;
    font-weight: 600 !important;
    min-height: 46px !important;
    height: auto !important;
    padding: 10px 18px !important;
    line-height: 1.3 !important;
    white-space: normal !important;
    overflow-wrap: break-word !important;
    word-break: normal !important;
}

[data-baseweb="tab-list"] {
    flex-wrap: wrap !important;
    gap: 6px !important;
}

button[data-baseweb="tab"] {
    font-family: var(--font-heading) !important;
    font-size: 18px !important;
    font-weight: 700 !important;
    min-height: 48px !important;
    max-width: 340px !important;
    height: auto !important;
    padding: 10px 22px !important;
    line-height: 1.3 !important;
    white-space: nowrap !important;
    overflow: hidden !important;
    text-overflow: ellipsis !important;
}

[data-testid="stRadio"] label,
[data-testid="stCheckbox"] label,
[data-testid="stToggle"] label {
    font-family: var(--font-body) !important;
    font-size: 17px !important;
    line-height: 1.35 !important;
}

[data-testid="stChatMessage"] [data-testid="stMarkdownContainer"] p,
[data-testid="stChatMessage"] [data-testid="stMarkdownContainer"] li {
    font-size: 18px !important;
    line-height: 1.55 !important;
}

header[data-testid="stHeader"],
[data-testid="stToolbar"],
[data-testid="stDecoration"],
.stAppDeployButton,
#MainMenu,
footer {
    display: none !important;
}

@keyframes bottomPopupLife {
    0% {
        opacity: 0;
        transform: translate(-50%, 20px);
    }
    12% {
        opacity: 1;
        transform: translate(-50%, 0);
    }
    78% {
        opacity: 1;
        transform: translate(-50%, 0);
    }
    100% {
        opacity: 0;
        transform: translate(-50%, 12px);
    }
}

.bottom-done-popup {
    position: fixed;
    left: 50%;
    bottom: 24px;
    transform: translateX(-50%);
    z-index: 999999;
    background: #ECFDF5;
    color: #065F46;
    border: 2px solid #10B981;
    border-radius: 16px;
    padding: 18px 38px;
    font-family: var(--font-heading);
    font-size: 24px;
    font-weight: 800;
    max-width: 90vw;
    text-align: center;
    line-height: 1.25;
    pointer-events: none;
    box-shadow: 0 14px 36px rgba(15, 23, 42, 0.25);
    animation: bottomPopupLife 2.4s ease forwards;
}

@media (max-width: 768px) {
    .block-container {
        padding-left: 0.9rem;
        padding-right: 0.9rem;
        padding-top: 1.1rem;
    }
    html, body, [class*="css"] {
        font-size: 17px;
    }
    [data-testid="stMarkdownContainer"] p,
    [data-testid="stMarkdownContainer"] li,
    [data-testid="stAlert"] p,
    [data-testid="stAlert"] li {
        font-size: 17px !important;
    }
    .bottom-done-popup {
        left: 50%;
        bottom: 18px;
        padding: 15px 24px;
        font-size: 20px;
    }
}
</style>
""", unsafe_allow_html=True)

# --- БАЗА ДАННЫХ ---
conn = sqlite3.connect("smetapuls_v5.db", check_same_thread=False)
conn.execute("""
CREATE TABLE IF NOT EXISTS runs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    project_name TEXT,
    initial_cash REAL,
    min_cash REAL,
    gap_weeks TEXT
)
""")
conn.commit()

# --- ПЕРЕВОД СУММЫ ПРОПИСЬЮ (ТЕНГЕ И ТИЫН) ---
def amount_to_words_kzt(amount):
    units = [
        ("", "", ""),
        ("Один", "Одна", "Одни"),
        ("Два", "Две", "Два"),
        ("Три", "Три", "Три"),
        ("Четыре", "Четыре", "Четыре"),
        ("Пять", "Пять", "Пять"),
        ("Шесть", "Шесть", "Шесть"),
        ("Семь", "Семь", "Семь"),
        ("Восемь", "Восемь", "Восемь"),
        ("Девять", "Девять", "Девять"),
    ]
    teens = [
        "Десять", "Одиннадцать", "Двенадцать", "Тринадцать", "Четырнадцать",
        "Пятнадцать", "Шестнадцать", "Семнадцать", "Восемнадцать", "Девятнадцать"
    ]
    tens = [
        "", "", "Двадцать", "Тридцать", "Сорок",
        "Пятьдесят", "Шестьдесят", "Семьдесят", "Восемьдесят", "Девяносто"
    ]
    hundreds = [
        "", "Сто", "Двести", "Триста", "Четыреста",
        "Пятьсот", "Шестьсот", "Семьсот", "Восемьсот", "Девятьсот"
    ]
    orders = [
        (("Тенге", "Тенге", "Тенге"), 0),
        (("Тысяча", "Тысячи", "Тысяч"), 1),
        (("Миллион", "Миллиона", "Миллионов"), 0),
        (("Миллиард", "Миллиарда", "Миллиардов"), 0),
    ]

    def plural(n, forms):
        if n % 10 == 1 and n % 100 != 11:
            return forms[0]
        elif 2 <= n % 10 <= 4 and not (12 <= n % 100 <= 14):
            return forms[1]
        return forms[2]

    is_neg = amount < 0
    val = abs(round(float(amount), 2))
    whole = int(val)
    tiyn = int(round((val - whole) * 100))

    if whole == 0:
        res = "Ноль Тенге"
    else:
        parts = []
        idx = 0
        while whole > 0:
            triplet = whole % 1000
            whole //= 1000
            forms, gender = orders[idx]
            if triplet > 0 or idx == 0:
                words = []
                h = triplet // 100
                t = (triplet % 100) // 10
                u = triplet % 10
                if h > 0:
                    words.append(hundreds[h])
                if t == 1:
                    words.append(teens[u])
                else:
                    if t > 1:
                        words.append(tens[t])
                    if u > 0:
                        words.append(units[u][gender])
                if triplet > 0:
                    words.append(plural(triplet, forms))
                elif idx == 0:
                    words.append("Тенге")
                parts = words + parts
            idx += 1
        res = " ".join(parts)

    prefix = "Минус " if is_neg else ""
    return f"{prefix}{res} {tiyn:02d} тиын"

# --- ДЕМОНСТРАЦИОННЫЙ ПРИМЕР ---
def get_example_data():
    smeta_data = [
        [1, "Зарплата", "ФОТ и Заработная плата разработчиков", "чел/мес", 3.0, 1500000.0, 4500000.0],
        [1, "Налоги", "Налоги и социальные отчисления (ФОТ)", "компл", 1.0, 900000.0, 920000.0],
        [2, "Инфраструктура", "Серверная инфраструктура и облачный хостинг", "мес", 12.0, 180000.0, 2810000.0],
        [2, "Лицензии", "Лицензии ПО и сторонние API интеграции", "услуга", 1.0, 1200000.0, 1650000.0],
        [3, "Подрядчики", "Внешний аудит безопасности и нагрузочное тестирование", "этап", 1.0, 850000.0, 0.0],
        [4, "Маркетинг", "Запуск и техническая поддержка на старте", "мес", 2.0, 450000.0, 0.0],
    ]
    df_s = pd.DataFrame(smeta_data, columns=["Неделя", "Раздел", "Наименование", "Ед. изм.", "Кол-во", "Цена", "Факт"])
    df_s["План"] = df_s["Кол-во"] * df_s["Цена"]

    income_data = [
        [1, 6000000.0, "Аванс 40% по договору"],
        [2, 0.0, "Оплата не запланирована (ожидание акта)"],
        [3, 4500000.0, "Промежуточный платёж за этап 1"],
        [4, 4500000.0, "Финальный расчёт после сдачи портала"],
    ]
    df_i = pd.DataFrame(income_data, columns=["Неделя", "Сумма", "Основание платежа"])

    meta = {
        "doc_num": "1-СМ",
        "project": "Разработка и внедрение веб-портала коммерческих услуг",
        "customer": "ТОО «Азия Пром Сервис»",
        "executor": "ТОО «KazTrade Import»",
        "budget": 15000000.0,
        "cash": 1200000.0
    }
    return df_s, df_i, meta

# --- ЧИСТЫЙ СТАРТОВЫЙ БЛАНК ---
def get_empty_data():
    df_s = pd.DataFrame(
        [[1, "Материалы", "", "шт", 1.0, 0.0, 0.0]],
        columns=["Неделя", "Раздел", "Наименование", "Ед. изм.", "Кол-во", "Цена", "Факт"]
    )
    df_s["План"] = 0.0
    df_i = pd.DataFrame([[1, 0.0, "Поступление по договору"]], columns=["Неделя", "Сумма", "Основание платежа"])
    meta = {
        "doc_num": "",
        "project": "",
        "customer": "",
        "executor": "",
        "budget": 0.0,
        "cash": 0.0
    }
    return df_s, df_i, meta

def create_excel_template(df_s, df_i):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_s[["Неделя", "Наименование", "Ед. изм.", "Кол-во", "Цена", "План", "Факт"]].to_excel(
            writer, sheet_name="Смета", index=False
        )
        df_i[["Неделя", "Сумма", "Основание платежа"]].to_excel(
            writer, sheet_name="Поступления", index=False
        )
        wb = writer.book
        hdr_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
        hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        thin = Side(border_style="thin", color="CBD5E1")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        for sheet, widths in [("Смета", [10, 48, 12, 12, 16, 16, 16]), ("Поступления", [12, 20, 48])]:
            ws = wb[sheet]
            ws.row_dimensions[1].height = 24
            for c in range(1, len(widths) + 1):
                cell = ws.cell(row=1, column=c)
                cell.fill = hdr_fill
                cell.font = hdr_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = border
                ws.column_dimensions[get_column_letter(c)].width = widths[c - 1]
    return output.getvalue()

def classify_expenses(df):
    train_texts = [
        "бетон цемент кирпич арматура смеси окна утеплитель трубы кабель кровля",
        "зарплата фот аванс премия рабочие бригада прораб разработчиков",
        "аренда автокран экскаватор погрузчик хостинг серверная техника",
        "субподряд электромонтаж сантехника лицензии налоги аудит маркетинг"
    ]
    train_labels = ["Материалы", "Зарплата", "Техника", "Подрядчики"]
    vec = TfidfVectorizer()
    X_train = vec.fit_transform(train_texts)
    clf = MultinomialNB().fit(X_train, train_labels)
    df["Раздел"] = clf.predict(vec.transform(df["Наименование"].astype(str)))
    return df

def get_gemini_api_key():
    key = os.environ.get("GEMINI_API_KEY")
    if key and key.strip():
        return key.strip()
    try:
        if "GEMINI_API_KEY" in st.secrets:
            val = str(st.secrets["GEMINI_API_KEY"]).strip()
            if val:
                return val
    except Exception:
        pass
    return None

# --- ГЕНЕРАЦИЯ HTML ОФИЦИАЛЬНОГО БЛАНКА (ДОХОДЫ + РАСХОДЫ) ---
def build_printable_html(doc_num, project, doc_date, customer, executor, df_items, df_inc, total_income):
    inc_rows_html = ""
    if df_inc is not None and not df_inc.empty:
        valid_inc = df_inc[
            (df_inc["Сумма"].fillna(0).astype(float) != 0) |
            (df_inc["Основание платежа"].astype(str).str.strip() != "")
        ].reset_index(drop=True)
        for idx, i_row in valid_inc.iterrows():
            w_val = int(i_row["Неделя"]) if "Неделя" in i_row and pd.notna(i_row["Неделя"]) else "-"
            basis = str(i_row["Основание платежа"]).strip() if "Основание платежа" in i_row and pd.notna(i_row["Основание платежа"]) else ""
            if not basis:
                basis = "Поступление по проекту"
            inc_amt = float(i_row["Сумма"])
            inc_amt_str = f"{inc_amt:,.2f}".replace(",", " ")
            inc_rows_html += (
                f'<tr>'
                f'<td style="border:1px solid #000; padding:8px 10px; text-align:center; word-break:normal;">{idx + 1}</td>'
                f'<td style="border:1px solid #000; padding:8px 12px; text-align:left; word-break:normal; overflow-wrap:break-word;">{basis}</td>'
                f'<td style="border:1px solid #000; padding:8px 10px; text-align:center; white-space:nowrap;">Нед. {w_val}</td>'
                f'<td style="border:1px solid #000; padding:8px 12px; text-align:right; font-weight:700; white-space:nowrap;">{inc_amt_str}</td>'
                f'</tr>'
            )

    if not inc_rows_html:
        inc_rows_html = (
            f'<tr>'
            f'<td style="border:1px solid #000; padding:8px 10px; text-align:center;">1</td>'
            f'<td style="border:1px solid #000; padding:8px 12px; text-align:left; word-break:normal; overflow-wrap:break-word;">Общий бюджет / планируемые доходы по проекту</td>'
            f'<td style="border:1px solid #000; padding:8px 10px; text-align:center;">—</td>'
            f'<td style="border:1px solid #000; padding:8px 12px; text-align:right; font-weight:700; white-space:nowrap;">{f"{float(total_income):,.2f}".replace(",", " ")}</td>'
            f'</tr>'
        )

    rows_html = ""
    total_expenses = 0.0
    valid_items = df_items[df_items["Наименование"].astype(str).str.strip() != ""].reset_index(drop=True)

    if valid_items.empty:
        rows_html = (
            '<tr>'
            '<td colspan="6" style="border:1px solid #000; padding:18px; text-align:center; color:#64748b; font-size:16px;">'
            'Добавьте статьи затрат во вкладке «Редактор статей затрат», загрузите Excel или включите «Использовать пример»'
            '</td>'
            '</tr>'
        )
    else:
        for idx, row in valid_items.iterrows():
            qty = float(row["Кол-во"])
            price = float(row["Цена"])
            row_sum = round(qty * price, 2)
            total_expenses += row_sum
            qty_str = f"{int(qty)}" if qty.is_integer() else f"{qty:.2f}"
            price_str = f"{price:,.2f}".replace(",", " ")
            sum_str = f"{row_sum:,.2f}".replace(",", " ")
            rows_html += (
                f'<tr>'
                f'<td style="border:1px solid #000; padding:8px 8px; text-align:center; word-break:normal;">{idx + 1}</td>'
                f'<td style="border:1px solid #000; padding:8px 12px; text-align:left; word-break:normal; overflow-wrap:break-word;">{row["Наименование"]}</td>'
                f'<td style="border:1px solid #000; padding:8px 8px; text-align:center; word-break:normal; overflow-wrap:break-word;">{row["Ед. изм."]}</td>'
                f'<td style="border:1px solid #000; padding:8px 8px; text-align:center; white-space:nowrap;">{qty_str}</td>'
                f'<td style="border:1px solid #000; padding:8px 10px; text-align:right; white-space:nowrap;">{price_str}</td>'
                f'<td style="border:1px solid #000; padding:8px 12px; text-align:right; font-weight:700; white-space:nowrap;">{sum_str}</td>'
                f'</tr>'
            )

    profit = round(float(total_income) - total_expenses, 2)
    margin = round((profit / float(total_income) * 100), 1) if float(total_income) > 0 else 0.0
    profit_color = "#047857" if profit >= 0 else "#dc2626"
    profit_words = amount_to_words_kzt(profit)

    inc_str = f"{float(total_income):,.2f}".replace(",", " ")
    exp_str = f"{total_expenses:,.2f}".replace(",", " ")
    prof_str = f"{profit:,.2f}".replace(",", " ")

    disp_doc_num = doc_num.strip() if doc_num and doc_num.strip() else "____"
    disp_project = project if project.strip() else "_____________________________________________"
    disp_customer = customer if customer.strip() else "_______________________________"
    disp_executor = executor if executor.strip() else "_______________________________"

    inner_body = (
        f'<div class="doc-title" style="text-align:center; font-family:\'Futura\', \'Century Gothic\', \'Open Sans\', sans-serif; font-size:25px; font-weight:700; line-height:1.25; margin-bottom:8px; word-break:break-word; overflow-wrap:break-word;">'
        f'СМЕТА ДОХОДОВ И РАСХОДОВ № <u>{disp_doc_num}</u>'
        f'</div>'
        f'<div class="doc-subtitle" style="text-align:center; font-size:17px; line-height:1.45; margin-bottom:20px; word-break:normal; overflow-wrap:break-word;">'
        f'по проекту: «<u><b>{disp_project}</b></u>» от «<u>{doc_date}</u>» г.'
        f'</div>'
        f'<div style="margin-bottom:6px; word-break:normal; overflow-wrap:break-word;"><b>Заказчик:</b> <u>{disp_customer}</u></div>'
        f'<div style="margin-bottom:18px; word-break:normal; overflow-wrap:break-word;"><b>Исполнитель:</b> <u>{disp_executor}</u></div>'
        f'<div class="sec-title" style="font-family:\'Futura\', \'Century Gothic\', \'Open Sans\', sans-serif; font-weight:700; font-size:19px; line-height:1.3; margin-bottom:8px;">I. Доходы и поступления</div>'
        f'<table style="width:100%; border-collapse:collapse; margin-bottom:20px; font-size:16px; table-layout:fixed;">'
        f'<colgroup>'
        f'<col style="width:6%;">'
        f'<col style="width:52%;">'
        f'<col style="width:16%;">'
        f'<col style="width:26%;">'
        f'</colgroup>'
        f'<thead>'
        f'<tr style="background:#f1f5f9;">'
        f'<th style="border:1px solid #000; padding:8px; text-align:center; word-break:normal;">№</th>'
        f'<th style="border:1px solid #000; padding:8px; text-align:center; word-break:normal;">Источник / основание поступления</th>'
        f'<th style="border:1px solid #000; padding:8px; text-align:center; word-break:normal;">Срок</th>'
        f'<th style="border:1px solid #000; padding:8px; text-align:center; word-break:normal;">Сумма, ₸</th>'
        f'</tr>'
        f'</thead>'
        f'<tbody>'
        f'{inc_rows_html}'
        f'<tr>'
        f'<td colspan="3" style="border:1px solid #000; padding:8px 12px; text-align:right; font-weight:700;">ИТОГО ДОХОДЫ:</td>'
        f'<td style="border:1px solid #000; padding:8px 12px; text-align:right; font-weight:700; white-space:nowrap;">{inc_str}</td>'
        f'</tr>'
        f'</tbody>'
        f'</table>'
        f'<div class="sec-title" style="font-family:\'Futura\', \'Century Gothic\', \'Open Sans\', sans-serif; font-weight:700; font-size:19px; line-height:1.3; margin-bottom:8px;">II. Расходы по смете</div>'
        f'<table style="width:100%; border-collapse:collapse; margin-bottom:20px; font-size:16px; table-layout:fixed;">'
        f'<colgroup>'
        f'<col style="width:6%;">'
        f'<col style="width:38%;">'
        f'<col style="width:10%;">'
        f'<col style="width:10%;">'
        f'<col style="width:17%;">'
        f'<col style="width:19%;">'
        f'</colgroup>'
        f'<thead>'
        f'<tr style="background:#f1f5f9;">'
        f'<th style="border:1px solid #000; padding:8px 6px; text-align:center; word-break:normal;">№</th>'
        f'<th style="border:1px solid #000; padding:8px 8px; text-align:center; word-break:normal;">Наименование статьи затрат</th>'
        f'<th style="border:1px solid #000; padding:8px 6px; text-align:center; word-break:normal;">Ед. изм.</th>'
        f'<th style="border:1px solid #000; padding:8px 6px; text-align:center; word-break:normal;">Кол-во</th>'
        f'<th style="border:1px solid #000; padding:8px 8px; text-align:center; word-break:normal;">Цена, ₸</th>'
        f'<th style="border:1px solid #000; padding:8px 8px; text-align:center; word-break:normal;">Сумма, ₸</th>'
        f'</tr>'
        f'</thead>'
        f'<tbody>'
        f'{rows_html}'
        f'<tr>'
        f'<td colspan="5" style="border:1px solid #000; padding:8px 12px; text-align:right; font-weight:700;">ИТОГО РАСХОДЫ:</td>'
        f'<td style="border:1px solid #000; padding:8px 12px; text-align:right; font-weight:700; white-space:nowrap;">{exp_str}</td>'
        f'</tr>'
        f'</tbody>'
        f'</table>'
        f'<div class="summary-box" style="border:1px solid #000; padding:16px 20px; margin-bottom:24px; font-size:16.5px; line-height:1.5; background:#fafafa; word-break:normal; overflow-wrap:break-word;">'
        f'<div style="margin-bottom:8px;"><b>Общий бюджет / Доходы:</b> {inc_str} ₸</div>'
        f'<div style="margin-bottom:8px;"><b>Итого затраты:</b> {exp_str} ₸</div>'
        f'<div style="margin-bottom:8px; color:{profit_color}; font-weight:700; font-size:17.5px;">'
        f'Планируемая чистая прибыль (Маржа {margin}%): {prof_str} ₸'
        f'</div>'
        f'<div><b>Прибыль прописью:</b> <i>{profit_words}</i></div>'
        f'</div>'
        f'<table style="width:100%; border-collapse:collapse; font-size:16px; line-height:1.45; margin-top:10px; table-layout:fixed;">'
        f'<tr>'
        f'<td style="width:50%; vertical-align:top; padding-right:16px; word-break:normal; overflow-wrap:break-word;">'
        f'Смету составил (Исполнитель): ______________ / <u>{disp_executor}</u>'
        f'</td>'
        f'<td style="width:50%; vertical-align:top; padding-left:16px; word-break:normal; overflow-wrap:break-word;">'
        f'Смету утвердил (Заказчик): ______________ / <u>{disp_customer}</u><br><br>'
        f'<b>М.П.</b>'
        f'</td>'
        f'</tr>'
        f'</table>'
    )

    card_html = (
        f'<div id="printable-smeta-doc" style="background:#ffffff; border:1px solid #cbd5e1; border-radius:14px; '
        f'box-shadow:0 8px 24px rgba(15,23,42,0.08); padding:32px 38px; color:#000000; '
        f'font-family:\'Open Sans\', Arial, Helvetica, sans-serif; font-size:17px; line-height:1.5; word-break:normal; overflow-wrap:break-word;">'
        f'{inner_body}'
        f'</div>'
    )

    standalone_html = (
        '<!DOCTYPE html><html lang="ru"><head><meta charset="utf-8">'
        '<link href="https://fonts.googleapis.com/css2?family=Open+Sans:ital,wght@0,400;0,600;0,700;1,400&display=swap" rel="stylesheet">'
        f'<title>Смета доходов и расходов № {disp_doc_num}</title>'
        '<style>'
        'body { margin: 16px; background: #fff; color: #000; font-family: \'Open Sans\', Arial, Helvetica, sans-serif; font-size: 16px; line-height: 1.45; word-break: normal; overflow-wrap: break-word; }'
        '@media print { body { margin: 8mm; } }'
        '</style>'
        '</head><body>'
        f'{inner_body}'
        '<script>window.onload = function() { setTimeout(function() { window.print(); }, 150); };</script>'
        '</body></html>'
    )
    return card_html, standalone_html, total_expenses, profit, margin

if "ai_mode" not in st.session_state:
    st.session_state["ai_mode"] = None
if "popup_seq" not in st.session_state:
    st.session_state["popup_seq"] = 0
if "popup_until" not in st.session_state:
    st.session_state["popup_until"] = 0.0
if "chat_messages" not in st.session_state:
    st.session_state["chat_messages"] = []
if "print_open_seq" not in st.session_state:
    st.session_state["print_open_seq"] = 0
if "print_now" not in st.session_state:
    st.session_state["print_now"] = False
if "cf_print_open_seq" not in st.session_state:
    st.session_state["cf_print_open_seq"] = 0
if "cf_print_now" not in st.session_state:
    st.session_state["cf_print_now"] = False

def trigger_done_popup():
    st.session_state["popup_seq"] += 1
    st.session_state["popup_until"] = time.time() + 2.4

def set_ai_mode(mode_name):
    st.session_state["ai_mode"] = mode_name
    trigger_done_popup()

def clear_chat_action():
    st.session_state["chat_messages"] = []
    trigger_done_popup()

def open_print_page_action():
    st.session_state["print_open_seq"] += 1
    st.session_state["print_now"] = True
    trigger_done_popup()

# =========================================================
# 1. ВЕРХНЯЯ ПАНЕЛЬ НА БЕЛОЙ ПЛАШКЕ
# =========================================================
with st.container(border=True):
    top_l, top_toggle = st.columns([3.5, 1.5], vertical_alignment="center")
    with top_l:
        st.markdown("## СметаПульс")
        st.caption("Смета доходов и расходов, контроль цен и прогноз кассовых разрывов")

    with top_toggle:
        use_example = st.toggle("Использовать пример", value=False, on_change=trigger_done_popup)

ex_s, ex_i, ex_meta = get_example_data()
base_s, base_i, base_meta = (ex_s, ex_i, ex_meta) if use_example else get_empty_data()

if "income_source_sig" not in st.session_state:
    st.session_state["income_source_sig"] = None
if "income_editor_df" not in st.session_state:
    st.session_state["income_editor_df"] = base_i.copy()

# =========================================================
# 2. РЕКВИЗИТЫ ДОКУМЕНТА И ПАНЕЛЬ AI-ПРОВЕРКИ
# =========================================================
col_doc_meta, col_ai = st.columns([1.35, 1])

with col_doc_meta:
    with st.container(border=True):
        st.markdown("#### Реквизиты документа")
        m1, m2, m3 = st.columns([0.85, 2.15, 1])
        doc_num = m1.text_input("Номер №", value=base_meta["doc_num"])
        project_name = m2.text_input("Наименование проекта", value=base_meta["project"], placeholder="Введите название проекта...")
        doc_date = m3.text_input("Дата", value=date.today().strftime("%d.%m.%Y"))

        m4, m5, m6 = st.columns([1.25, 1.25, 1.2])
        customer_name = m4.text_input("Заказчик", value=base_meta["customer"], placeholder="ТОО «Заказчик»")
        executor_name = m5.text_input("Исполнитель", value=base_meta["executor"], placeholder="ТОО «Исполнитель»")
        budget_slot = m6.empty()

with col_ai:
    with st.container(border=True):
        ai_head_l, ai_head_r = st.columns([2.0, 1.4], vertical_alignment="center")
        ai_head_l.markdown("#### Файл сметы и AI-проверка")
        ai_head_r.download_button(
            label="Шаблон Excel",
            data=create_excel_template(ex_s, ex_i),
            file_name="Shablon_Smeta.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            on_click=trigger_done_popup,
            use_container_width=True
        )

        st.info(
            "**Подсказка по формату Excel:** в файле предусмотрены **две отдельные колонки — под доходы и под расходы** "
            "(на листе **«Поступления»** — суммы доходов, на листе **«Смета»** — расходы). Заполняйте их раздельно."
        )
        uploaded_file = st.file_uploader(
            "Загрузить смету (.xlsx)",
            type=["xlsx"],
            label_visibility="collapsed",
            on_change=trigger_done_popup
        )
        current_cash = st.number_input("Начальный баланс счёта (₸)", value=float(base_meta["cash"]), step=100000.0)

        b1, b2, b3 = st.columns(3)
        b1.button("Разрывы", on_click=set_ai_mode, args=("gap",), use_container_width=True)
        b2.button("Проверить цены", on_click=set_ai_mode, args=("prices",), use_container_width=True)
        b3.button("AI-советник", on_click=set_ai_mode, args=("plan",), use_container_width=True)

# --- ЧТЕНИЕ ДАННЫХ (СО ВСЕХ ЛИСТОВ СО СМЕТОЙ) ---
if uploaded_file is not None:
    try:
        excel_dict = pd.read_excel(uploaded_file, sheet_name=None)
        if "Поступления" not in excel_dict:
            raise ValueError("В файле отсутствует лист «Поступления».")
        raw_income = excel_dict["Поступления"].dropna(subset=["Неделя"]).copy()

        expense_sheets = []
        for sheet_name, sheet_df in excel_dict.items():
            if sheet_name != "Поступления" and "Наименование" in sheet_df.columns:
                cleaned_sheet = sheet_df.dropna(subset=["Наименование"]).copy()
                if not cleaned_sheet.empty:
                    expense_sheets.append(cleaned_sheet)

        if not expense_sheets:
            raise ValueError("Не найдено ни одного заполненного листа со статьями затрат («Наименование»).")

        raw_smeta = pd.concat(expense_sheets, ignore_index=True)

        if "Неделя" not in raw_smeta.columns:
            raw_smeta["Неделя"] = 1
        raw_smeta["Неделя"] = raw_smeta["Неделя"].fillna(1).astype(int)
        raw_income["Неделя"] = raw_income["Неделя"].fillna(1).astype(int)
        if "Сумма" not in raw_income.columns:
            raw_income["Сумма"] = 0.0
        raw_income["Сумма"] = raw_income["Сумма"].fillna(0.0).astype(float)
        if "Основание платежа" not in raw_income.columns:
            raw_income["Основание платежа"] = "Поступление по договору"
        raw_income["Основание платежа"] = raw_income["Основание платежа"].fillna("Поступление по договору").astype(str)

        raw_smeta = classify_expenses(raw_smeta)
        if "Ед. изм." not in raw_smeta.columns:
            raw_smeta["Ед. изм."] = "компл."
        if "Кол-во" not in raw_smeta.columns:
            raw_smeta["Кол-во"] = 1.0
        if "Цена" not in raw_smeta.columns:
            raw_smeta["Цена"] = np.where(raw_smeta["Кол-во"] != 0, raw_smeta["План"] / raw_smeta["Кол-во"], 0.0)
        raw_smeta["План"] = raw_smeta["Кол-во"] * raw_smeta["Цена"]
        if "Факт" not in raw_smeta.columns:
            raw_smeta["Факт"] = raw_smeta["План"]
        df_smeta = raw_smeta
        df_income = raw_income[["Неделя", "Сумма", "Основание платежа"]].copy()
        source_sig = f"file:{uploaded_file.name}:{uploaded_file.size}"
    except Exception as e:
        st.error(f"Ошибка чтения Excel-файла: {e}")
        st.stop()
else:
    df_smeta, df_income = base_s, base_i
    source_sig = "example" if use_example else "empty"

if st.session_state["income_source_sig"] != source_sig:
    st.session_state["income_source_sig"] = source_sig
    st.session_state["income_editor_df"] = df_income[["Неделя", "Сумма", "Основание платежа"]].copy()

# --- СИНХРОНИЗАЦИЯ ПОЛЯ «БЮДЖЕТ / ДОХОДЫ» С ТАБЛИЦЕЙ ДОХОДОВ ---
current_income_sum = float(st.session_state["income_editor_df"]["Сумма"].fillna(0.0).sum())
auto_sync_income = use_example or (uploaded_file is not None) or (current_income_sum > 0)

if auto_sync_income:
    total_budget_income = budget_slot.number_input(
        "Бюджет / Доходы (₸)",
        value=current_income_sum,
        step=100000.0,
        key=f"budget_auto_{current_income_sum}"
    )
else:
    total_budget_income = budget_slot.number_input(
        "Бюджет / Доходы (₸)",
        value=float(base_meta["budget"]),
        step=100000.0,
        key="budget_manual"
    )

# =========================================================
# МЕСТО ДЛЯ РЕЗУЛЬТАТА AI-ПРОВЕРКИ (СРАЗУ ПОД КНОПКАМИ)
# =========================================================
ai_slot = st.container()

# =========================================================
# 3. ВКЛАДКИ: БЛАНК / РЕДАКТОР ЗАТРАТ И ДОХОДОВ / ПЛАТЁЖНЫЙ КАЛЕНДАРЬ
# =========================================================
clean_doc_num = " ".join(str(doc_num or "").split())
short_doc_num = (clean_doc_num[:20].rstrip() + "…") if len(clean_doc_num) > 20 else clean_doc_num
blank_tab_title = f"Бланк сметы № {short_doc_num}" if short_doc_num else "Бланк сметы"
tab_blank, tab_edit, tab_cf = st.tabs([
    blank_tab_title,
    "Редактор статей затрат",
    "Платёжный календарь"
])

with tab_edit:
    with st.container(border=True):
        st.markdown("#### Расходы по смете")
        st.caption("Меняйте количество, плановую цену и фактические оплаты прямо в таблице — бланк и прогнозы пересчитаются сразу.")
        edited_df = st.data_editor(
            df_smeta[["Неделя", "Раздел", "Наименование", "Ед. изм.", "Кол-во", "Цена", "Факт"]],
            use_container_width=True,
            hide_index=True,
            num_rows="dynamic",
            column_config={
                "Неделя": st.column_config.NumberColumn("Нед.", min_value=1, max_value=52, step=1, width="small"),
                "Раздел": st.column_config.SelectboxColumn("Раздел", options=["Материалы", "Зарплата", "Техника", "Подрядчики", "Налоги", "Инфраструктура", "Лицензии", "Маркетинг"], width="medium"),
                "Наименование": st.column_config.TextColumn("Наименование статьи затрат", width="large"),
                "Ед. изм.": st.column_config.TextColumn("Ед. изм.", width="small"),
                "Кол-во": st.column_config.NumberColumn("Кол-во", format="%.1f", step=1.0, width="small"),
                "Цена": st.column_config.NumberColumn("Цена по смете, ₸", format="%.2f", step=10000.0),
                "Факт": st.column_config.NumberColumn("Факт оплат, ₸", format="%.2f", step=10000.0),
            }
        )

    with st.container(border=True):
        st.markdown("#### Доходы и поступления")
        st.caption("Добавляйте и редактируйте поступления по неделям — сумма автоматически подтянется в «Бюджет / Доходы (₸)», бланк сметы и платёжный календарь.")
        edited_income_df = st.data_editor(
            st.session_state["income_editor_df"],
            use_container_width=True,
            hide_index=True,
            num_rows="dynamic",
            key="income_table_editor",
            column_config={
                "Неделя": st.column_config.NumberColumn("Нед.", min_value=1, max_value=52, step=1, width="small"),
                "Сумма": st.column_config.NumberColumn("Сумма поступления, ₸", format="%.2f", step=100000.0),
                "Основание платежа": st.column_config.TextColumn("Основание платежа / источник", width="large"),
            }
        )
        st.session_state["income_editor_df"] = edited_income_df.copy()

# --- ПРИВЕДЕНИЕ ДОХОДОВ И РАСЧЁТ ИТОГОВЫХ ДОХОДОВ ---
active_income = st.session_state["income_editor_df"].copy()
if active_income.empty:
    active_income = pd.DataFrame([[1, 0.0, "Поступление по договору"]], columns=["Неделя", "Сумма", "Основание платежа"])
active_income["Неделя"] = active_income["Неделя"].fillna(1).astype(int)
active_income["Сумма"] = active_income["Сумма"].fillna(0.0).astype(float)
active_income["Основание платежа"] = active_income["Основание платежа"].fillna("Поступление по договору").astype(str)

income_sum_from_table = float(active_income["Сумма"].sum())
if use_example or uploaded_file is not None or income_sum_from_table > 0:
    effective_income = income_sum_from_table
else:
    effective_income = float(total_budget_income)

# --- РАСЧЁТЫ ПО АКТУАЛЬНОЙ ТАБЛИЦЕ ---
active_smeta = edited_df.dropna(subset=["Наименование"]).copy()
active_smeta["Неделя"] = active_smeta["Неделя"].fillna(1).astype(int)
active_smeta["Ед. изм."] = active_smeta["Ед. изм."].fillna("компл.")
active_smeta["Кол-во"] = active_smeta["Кол-во"].fillna(1.0)
active_smeta["Цена"] = active_smeta["Цена"].fillna(0.0)
active_smeta["План"] = active_smeta["Кол-во"] * active_smeta["Цена"]
active_smeta["Факт"] = active_smeta["Факт"].fillna(0.0)
active_smeta["Отклонение_тг"] = np.where(active_smeta["Факт"] > 0, active_smeta["Факт"] - active_smeta["План"], 0)
active_smeta["Отклонение_%"] = np.where(
    (active_smeta["Факт"] > 0) & (active_smeta["План"] > 0),
    (active_smeta["Отклонение_тг"] / active_smeta["План"] * 100).round(1),
    0
)
active_smeta["Расход_прогноз"] = np.where(active_smeta["Факт"] > 0, active_smeta["Факт"], active_smeta["План"])

weekly_exp = active_smeta.groupby("Неделя")["Расход_прогноз"].sum().reset_index()
weekly_inc = active_income.groupby("Неделя")["Сумма"].sum().reset_index()

if use_example or uploaded_file is not None or income_sum_from_table > 0:
    cf = pd.merge(weekly_inc, weekly_exp, on="Неделя", how="outer").fillna(0).sort_values("Неделя")
else:
    cf = weekly_exp.copy()
    cf["Сумма"] = 0.0
    if not cf.empty:
        cf.loc[cf.index[0], "Сумма"] = float(effective_income)

balances = []
bal = current_cash
for _, row in cf.iterrows():
    bal = bal + row["Сумма"] - row["Расход_прогноз"]
    balances.append(bal)
cf["Остаток"] = balances if balances else [current_cash]

gap_rows = cf[cf["Остаток"] < 0] if "Неделя" in cf.columns else pd.DataFrame()
gap_weeks_str = ", ".join(gap_rows["Неделя"].astype(int).astype(str)) if not gap_rows.empty else "Нет"
min_balance = cf["Остаток"].min() if len(cf) > 0 else current_cash

fact_only = active_smeta[(active_smeta["Факт"] > 0) & (active_smeta["Наименование"].astype(str).str.strip() != "")].copy()
if len(fact_only) >= 3:
    iso = IsolationForest(contamination=0.35, random_state=42)
    fact_only["Аномалия_код"] = iso.fit_predict(fact_only[["Отклонение_%"]])
    anomalies = fact_only[(fact_only["Аномалия_код"] == -1) & (fact_only["Отклонение_%"] > 10)]
else:
    anomalies = fact_only[fact_only["Отклонение_%"] > 15]

total_exp_val = float(active_smeta["План"].sum())
net_profit_val = round(float(effective_income) - total_exp_val, 2)
margin_pct_val = round((net_profit_val / float(effective_income) * 100), 1) if float(effective_income) > 0 else 0.0

def fmt(num):
    return f"{num:,.0f} ₸".replace(",", " ")

def build_smeta_snapshot():
    lines = [
        f"Проект: {project_name or 'не указан'} | Смета №{doc_num}",
        f"Стартовый остаток: {fmt(current_cash)} | Доходы: {fmt(effective_income)} | Расходы (план): {fmt(total_exp_val)} | Прогноз расходов: {fmt(active_smeta['Расход_прогноз'].sum())}",
        f"Чистая прибыль (план): {fmt(net_profit_val)} ({margin_pct_val}%) | Мин. остаток: {fmt(min_balance)} | Недели кассового разрыва: {gap_weeks_str}"
    ]
    valid_s = active_smeta[active_smeta["Наименование"].astype(str).str.strip() != ""]
    if not valid_s.empty:
        lines.append("Статьи расходов:")
        for _, r in valid_s.iterrows():
            lines.append(
                f"- Нед.{int(r['Неделя'])} | {r['Раздел']} | {r['Наименование']}: "
                f"кол-во {r['Кол-во']} {r['Ед. изм.']}, цена {fmt(r['Цена'])}, план {fmt(r['План'])}, факт {fmt(r['Факт'])}"
            )
    valid_i = active_income[(active_income["Сумма"] != 0) | (active_income["Основание платежа"].str.strip() != "")]
    if not valid_i.empty:
        lines.append("Поступления:")
        for _, r in valid_i.iterrows():
            lines.append(f"- Нед.{int(r['Неделя'])}: {fmt(r['Сумма'])} ({r['Основание платежа']})")
    return "\n".join(lines)

def generate_ai_reply(user_question):
    api_key = get_gemini_api_key()
    snapshot = build_smeta_snapshot()

    if api_key:
        try:
            client = genai.Client(api_key=api_key)
            history_txt = "\n".join(
                [f"{'Пользователь' if m['role'] == 'user' else 'Ассистент'}: {m['content']}" for m in st.session_state["chat_messages"][-8:]]
            )
            prompt = (
                f"АКТУАЛЬНЫЕ ДАННЫЕ СМЕТЫ:\n{snapshot}\n\n"
                f"ИСТОРИЯ ДИАЛОГА:\n{history_txt}\n\n"
                f"СООБЩЕНИЕ ПОЛЬЗОВАТЕЛЯ: {user_question}"
            )
            resp = client.models.generate_content(
                model="gemini-3.5-flash-lite",
                contents=prompt,
                config=types.GenerateContentConfig(
                    system_instruction=(
                        "Ты AI-советник в приложении «СметаПульс». "
                        "Отвечай на русском языке, по делу и естественно: на общие или разговорные вопросы отвечай нормально, "
                        "а на вопросы по смете, кассовым разрывам, ценам и сценариям «что если» — давай точные расчёты в ₸ "
                        "и при необходимости задавай 1 короткий уточняющий вопрос."
                    ),
                    temperature=0.45
                )
            )
            if resp.text and resp.text.strip():
                return resp.text.strip()
        except Exception as e:
            return f"⚠️ Ошибка обращения к Gemini API: `{type(e).__name__}: {e}`. Проверьте `GEMINI_API_KEY` в настройках Secrets."

    q_low = user_question.lower().strip()
    if any(w in q_low for w in ["как дела", "привет", "здравствуй", "кто ты"]):
        return (
            "Привет! Ключ `GEMINI_API_KEY` пока не найден, поэтому работаю в локальном расчётном режиме. "
            "Задайте вопрос по смете или сценариям «что если»."
        )
    if "бюджет" in q_low and ("0" in q_low or "ноль" in q_low):
        zero_profit = round(0.0 - total_exp_val, 2)
        zero_min_bal = float(current_cash) - float(active_smeta["Расход_прогноз"].sum())
        return (
            f"Если доходы / бюджет равны **0 ₸**, а расходы по плану остаются **{fmt(total_exp_val)}**:\n"
            f"• Итоговый финансовый результат составит **{fmt(zero_profit)}**.\n"
            f"• При стартовом остатке **{fmt(current_cash)}** и расходах **{fmt(active_smeta['Расход_прогноз'].sum())}** остаток составит **{fmt(zero_min_bal)}**."
        )
    return (
        f"Локальный режим без Gemini API. По смете № **{doc_num}**: доходы **{fmt(effective_income)}**, "
        f"расходы **{fmt(total_exp_val)}**, прибыль **{fmt(net_profit_val)}** ({margin_pct_val}%)."
    )

# =========================================================
# ВЫВОД РЕЗУЛЬТАТА AI-ПРОВЕРКИ (СРАЗУ ПОД КНОПКАМИ)
# =========================================================
if st.session_state["ai_mode"] is not None:
    mode = st.session_state["ai_mode"]
    with ai_slot:
        with st.container(border=True):
            h_left, h_right = st.columns([4.5, 1.3], vertical_alignment="center")
            if mode == "gap":
                h_left.markdown("#### Проверка кассовых разрывов и ликвидности")
            elif mode == "prices":
                h_left.markdown("#### Аудит сметных цен и перерасходов")
            else:
                h_left.markdown("#### AI-советник")

            h_right.button("Закрыть", on_click=set_ai_mode, args=(None,), use_container_width=True)

            with st.spinner("Выполняется проверка расчётов и анализ ИИ..."):
                has_items = active_smeta["Наименование"].astype(str).str.strip().ne("").any()
                if not has_items and effective_income == 0:
                    st.info("Смета пока пустая. Заполните статьи затрат и доходов во вкладке «Редактор статей затрат», загрузите файл Excel или включите переключатель «Использовать пример» вверху.")
                else:
                    if mode == "gap":
                        if not gap_rows.empty:
                            st.error(f"**Обнаружен кассовый разрыв** на неделях: **{gap_weeks_str}**. Максимальная нехватка средств составит **{fmt(abs(min_balance))}**.")
                        else:
                            st.success(f"**Кассовых разрывов не обнаружено.** Минимальный остаток на счёте составит **{fmt(min_balance)}**.")
                        st.write(f"• Стартовый остаток: **{fmt(current_cash)}** | Поступления: **{fmt(cf['Сумма'].sum() if 'Сумма' in cf.columns else effective_income)}** | Прогноз расходов: **{fmt(active_smeta['Расход_прогноз'].sum())}**.")

                    elif mode == "prices":
                        if not anomalies.empty:
                            st.warning(f"**Найдено {len(anomalies)} поз. с превышением сметных цен** на сумму перерасхода **{fmt(anomalies['Отклонение_тг'].sum())}**.")
                            for _, a_row in anomalies.iterrows():
                                st.write(f"• **Неделя {int(a_row['Неделя'])} — {a_row['Наименование']}**: план {fmt(a_row['План'])} → факт {fmt(a_row['Факт'])} (**+{a_row['Отклонение_%']}%**).")
                        else:
                            st.success("**Завышений цен не выявлено.** Все фактические оплаты в пределах сметы.")
                        st.write(f"• Плановая маржа проекта: **{margin_pct_val}%** (чистая прибыль **{fmt(net_profit_val)}**).")

                    elif mode == "plan":
                        st.info(
                            f"**1. Риск кассового разрыва:** {'Нехватка средств на неделях ' + gap_weeks_str + ' (дефицит ' + fmt(abs(min_balance)) + ').' if not gap_rows.empty else 'Дефицита средств нет, мин. остаток ' + fmt(min_balance) + '.'}\n\n"
                            f"**2. Экономика проекта:** Доходы **{fmt(effective_income)}**, расходы по смете **{fmt(total_exp_val)}**, прибыль **{fmt(net_profit_val)} ({margin_pct_val}%)**.\n\n"
                            f"**3. Что сделать в первую очередь:**\n"
                            f"- Проверить счета подрядчиков по статьям с перерасходом ({len(anomalies)} поз. выше сметы).\n"
                            f"- Согласовать с заказчиком график авансирования под пиковые недели затрат.\n"
                            f"- Утвердить лимиты затрат в бланке № {doc_num}."
                        )

                        api_key = get_gemini_api_key()
                        if api_key:
                            try:
                                client = genai.Client(api_key=api_key)
                                prompt = (
                                    f"Кратко (3-4 предложения) прокомментируй как финансовый директор смету №{doc_num}: "
                                    f"доходы {effective_income} тг, расходы {total_exp_val} тг, прибыль {net_profit_val} тг (маржа {margin_pct_val}%), "
                                    f"кассовый разрыв: {gap_weeks_str}, мин. остаток {min_balance} тг."
                                )
                                resp = client.models.generate_content(
                                    model="gemini-3.5-flash-lite",
                                    contents=prompt,
                                    config=types.GenerateContentConfig(temperature=0.2)
                                )
                                st.markdown(
                                    f'<div style="font-family:\'Open Sans\', sans-serif; font-size:17.5px; line-height:1.55; color:#334155; margin-top:8px; overflow-wrap:break-word; word-break:normal;">'
                                    f'<b>Комментарий AI-аналитика:</b> {resp.text}'
                                    f'</div>',
                                    unsafe_allow_html=True
                                )
                            except Exception as e:
                                st.caption(f"Комментарий AI-аналитика недоступен: {e}")

                        # --- СТАТИЧНЫЙ ПРОКРУЧИВАЕМЫЙ ЧАТ С AI-СОВЕТНИКОМ ---
                        st.markdown("---")
                        ch_top_l, ch_top_r = st.columns([3.8, 1.4], vertical_alignment="center")
                        ch_top_l.markdown("##### Чат с AI-советником")
                        ch_top_r.button("Очистить чат", key="clear_plan_chat", on_click=clear_chat_action, use_container_width=True)

                        chat_scroll_box = st.container(height=300, border=True)
                        with chat_scroll_box:
                            if not st.session_state["chat_messages"]:
                                st.caption("Задайте вопрос AI-советнику по смете или сценарию «что если» — переписка листается внутри этого окна.")
                            for msg in st.session_state["chat_messages"]:
                                with st.chat_message(msg["role"]):
                                    st.markdown(msg["content"])

                        with st.form("plan_ai_chat_form", clear_on_submit=True):
                            in_col, btn_col = st.columns([4.6, 1.4], vertical_alignment="bottom")
                            plan_q = in_col.text_input(
                                "Вопрос AI-советнику",
                                placeholder="Напишите вопрос по смете или сценарий «что если»...",
                                label_visibility="collapsed"
                            )
                            send_q = btn_col.form_submit_button("Спросить", use_container_width=True)

                        if send_q and plan_q and plan_q.strip():
                            q_clean = plan_q.strip()
                            st.session_state["chat_messages"].append({"role": "user", "content": q_clean})
                            reply_txt = generate_ai_reply(q_clean)
                            st.session_state["chat_messages"].append({"role": "assistant", "content": reply_txt})
                            trigger_done_popup()
                            st.rerun()

# --- ВКЛАДКА 1: БЛАНК СМЕТЫ ---
with tab_blank:
    blank_html, full_standalone_html, total_exp, net_profit, margin_pct = build_printable_html(
        doc_num=doc_num,
        project=project_name,
        doc_date=doc_date,
        customer=customer_name,
        executor=executor_name,
        df_items=active_smeta,
        df_inc=active_income,
        total_income=effective_income
    )

    _, dl_col, pr_col = st.columns([3.0, 1.4, 1.0], vertical_alignment="center")
    dl_col.download_button(
        label="Скачать бланк (.html)",
        data=full_standalone_html.encode("utf-8"),
        file_name=f"Smeta_{doc_num}.html",
        mime="text/html",
        on_click=trigger_done_popup,
        use_container_width=True
    )
    pr_col.button(
        "Печать",
        key="btn_print_smeta",
        on_click=open_print_page_action,
        use_container_width=True
    )

    st.markdown(blank_html, unsafe_allow_html=True)

    if st.session_state["print_now"]:
        st.session_state["print_now"] = False
        p_seq = st.session_state["print_open_seq"]
        b64_html = base64.b64encode(full_standalone_html.encode("utf-8")).decode("ascii")
        components.html(
            f"""
            <!-- open-{p_seq} -->
            <script>
                (function() {{
                    var b64 = "{b64_html}";
                    var binary = atob(b64);
                    var bytes = new Uint8Array(binary.length);
                    for (var i = 0; i < binary.length; i++) {{
                        bytes[i] = binary.charCodeAt(i);
                    }}
                    var blob = new Blob([bytes], {{ type: "text/html;charset=utf-8" }});
                    var url = URL.createObjectURL(blob);
                    var win = window.open(url, "_blank");
                    if (!win) {{
                        var a = document.createElement("a");
                        a.href = url;
                        a.target = "_blank";
                        document.body.appendChild(a);
                        a.click();
                        a.remove();
                    }}
                }})();
            </script>
            """,
            height=0,
            width=0
        )

# --- ВКЛАДКА 3: ПЛАТЁЖНЫЙ КАЛЕНДАРЬ С ВЫБОРОМ ПОДХОДЯЩЕГО ТИПА ГРАФИКА ---
with tab_cf:
    if not gap_rows.empty:
        st.error(f"Прогнозируется кассовый разрыв на неделях: {gap_weeks_str}. Нехватка средств составит {fmt(abs(min_balance))}.")
    else:
        st.success("Денежный поток сбалансирован: кассовых разрывов не ожидается.")

    if "Неделя" in cf.columns and not cf.empty:
        g_col1, g_col2 = st.columns([1.65, 1])

        with g_col1:
            with st.container(border=True):
                chart_type = st.radio(
                    "Тип финансового графика",
                    [
                        "Комбинированный (Потоки + Остаток)",
                        "Столбчатый (Остаток по неделям)",
                        "Линейный с заливкой (Динамика баланса)",
                        "Водопад (Cash Flow Waterfall)"
                    ],
                    horizontal=True,
                    on_change=trigger_done_popup
                )

                weeks_labels = [f"Неделя {int(w)}" for w in cf["Неделя"]]
                fig_cf = go.Figure()

                if chart_type == "Комбинированный (Потоки + Остаток)":
                    fig_cf.add_trace(go.Bar(
                        name="Поступления (₸)",
                        x=weeks_labels,
                        y=cf["Сумма"],
                        marker_color="#10B981",
                        opacity=0.85,
                        cliponaxis=False
                    ))
                    fig_cf.add_trace(go.Bar(
                        name="Расходы (₸)",
                        x=weeks_labels,
                        y=cf["Расход_прогноз"],
                        marker_color="#F59E0B",
                        opacity=0.85,
                        cliponaxis=False
                    ))
                    line_colors = ["#DC2626" if v < 0 else "#1D4ED8" for v in cf["Остаток"]]
                    fig_cf.add_trace(go.Scatter(
                        name="Остаток на счёте (₸)",
                        x=weeks_labels,
                        y=cf["Остаток"],
                        mode="lines+markers+text",
                        line=dict(color="#1E3A8A", width=3.5),
                        marker=dict(size=12, color=line_colors, line=dict(width=2, color="#FFFFFF")),
                        text=[f"{v:,.0f}".replace(",", " ") for v in cf["Остаток"]],
                        textposition="top center",
                        textfont=dict(size=14, family="Open Sans, sans-serif", color="#0F172A"),
                        cliponaxis=False
                    ))
                    fig_cf.update_layout(barmode="group")

                elif chart_type == "Столбчатый (Остаток по неделям)":
                    bar_colors = ["#DC2626" if v < 0 else "#0F766E" for v in cf["Остаток"]]
                    fig_cf.add_trace(go.Bar(
                        name="Остаток на счёте (₸)",
                        x=weeks_labels,
                        y=cf["Остаток"],
                        marker_color=bar_colors,
                        text=[f"{v:,.0f}".replace(",", " ") for v in cf["Остаток"]],
                        textposition="outside",
                        textfont=dict(size=14, family="Open Sans, sans-serif"),
                        width=0.45,
                        cliponaxis=False
                    ))

                elif chart_type == "Линейный с заливкой (Динамика баланса)":
                    point_colors = ["#DC2626" if v < 0 else "#0284C7" for v in cf["Остаток"]]
                    fig_cf.add_trace(go.Scatter(
                        name="Остаток на счёте (₸)",
                        x=weeks_labels,
                        y=cf["Остаток"],
                        mode="lines+markers+text",
                        fill="tozeroy",
                        fillcolor="rgba(14, 165, 233, 0.16)",
                        line=dict(color="#0284C7", width=3.5, shape="spline"),
                        marker=dict(size=12, color=point_colors, line=dict(width=2, color="#FFFFFF")),
                        text=[f"{v:,.0f}".replace(",", " ") for v in cf["Остаток"]],
                        textposition="top center",
                        textfont=dict(size=14, family="Open Sans, sans-serif"),
                        cliponaxis=False
                    ))

                elif chart_type == "Водопад (Cash Flow Waterfall)":
                    wf_x = ["Стартовый остаток"]
                    wf_y = [float(current_cash)]
                    wf_measure = ["absolute"]
                    for _, r in cf.iterrows():
                        w_num = int(r["Неделя"])
                        if r["Сумма"] > 0:
                            wf_x.append(f"Нед.{w_num}: Приход")
                            wf_y.append(float(r["Сумма"]))
                            wf_measure.append("relative")
                        if r["Расход_прогноз"] > 0:
                            wf_x.append(f"Нед.{w_num}: Расход")
                            wf_y.append(-float(r["Расход_прогноз"]))
                            wf_measure.append("relative")
                    wf_x.append("Итоговый остаток")
                    wf_y.append(float(cf["Остаток"].iloc[-1]))
                    wf_measure.append("total")

                    fig_cf.add_trace(go.Waterfall(
                        x=wf_x,
                        y=wf_y,
                        measure=wf_measure,
                        increasing=dict(marker=dict(color="#10B981")),
                        decreasing=dict(marker=dict(color="#EF4444")),
                        totals=dict(marker=dict(color="#1E3A8A")),
                        text=[f"{v:+,.0f}".replace(",", " ") if m == "relative" else f"{v:,.0f}".replace(",", " ") for v, m in zip(wf_y, wf_measure)],
                        textposition="outside",
                        textfont=dict(size=13, family="Open Sans, sans-serif"),
                        cliponaxis=False
                    ))

                min_y = min(0, cf["Остаток"].min())
                if min_y < 0 and chart_type != "Водопад (Cash Flow Waterfall)":
                    fig_cf.add_hrect(
                        y0=min_y * 1.25,
                        y1=0,
                        fillcolor="#FEE2E2",
                        opacity=0.45,
                        layer="below",
                        line_width=0,
                        annotation_text="Зона кассового разрыва",
                        annotation_position="bottom left",
                        annotation_font=dict(color="#B91C1C", size=14, family="Open Sans, sans-serif")
                    )

                fig_cf.add_hline(y=0, line_dash="dash", line_color="#64748B", line_width=1.5)
                fig_cf.update_layout(
                    height=460,
                    plot_bgcolor="#FFFFFF",
                    paper_bgcolor="#FFFFFF",
                    font=dict(size=15, family="Open Sans, sans-serif"),
                    legend=dict(orientation="h", yanchor="bottom", y=1.03, xanchor="right", x=1, font=dict(size=14)),
                    margin=dict(t=65, b=40, l=25, r=25)
                )
                st.plotly_chart(fig_cf, use_container_width=True, config={"displayModeBar": False})

        with g_col2:
            with st.container(border=True):
                cat_chart_type = st.radio(
                    "Вид структуры затрат",
                    ["Кольцевая диаграмма", "Горизонтальные столбцы"],
                    horizontal=True,
                    on_change=trigger_done_popup
                )
                valid_cat = active_smeta[active_smeta["План"] > 0].groupby("Раздел")["План"].sum().reset_index().sort_values("План", ascending=False)
                if not valid_cat.empty:
                    if cat_chart_type == "Кольцевая диаграмма":
                        fig_cat = px.pie(
                            valid_cat,
                            names="Раздел",
                            values="План",
                            hole=0.52,
                            color_discrete_sequence=["#0F766E", "#2563EB", "#D97706", "#7C3AED", "#DB2777", "#059669"]
                        )
                        fig_cat.update_traces(
                            textposition="inside",
                            textinfo="percent+label",
                            textfont=dict(size=14, family="Open Sans, sans-serif"),
                            marker=dict(line=dict(color="#FFFFFF", width=2))
                        )
                        fig_cat.update_layout(showlegend=False)
                    else:
                        fig_cat = go.Figure(go.Bar(
                            x=valid_cat["План"],
                            y=valid_cat["Раздел"],
                            orientation="h",
                            marker_color="#0F766E",
                            text=[f"{v:,.0f} ₸".replace(",", " ") for v in valid_cat["План"]],
                            textposition="auto",
                            textfont=dict(size=14, family="Open Sans, sans-serif"),
                            cliponaxis=False
                        ))
                        fig_cat.update_layout(yaxis=dict(autorange="reversed"))

                    fig_cat.update_layout(
                        height=460,
                        plot_bgcolor="#FFFFFF",
                        paper_bgcolor="#FFFFFF",
                        font=dict(size=15, family="Open Sans, sans-serif"),
                        margin=dict(t=55, b=30, l=20, r=25)
                    )
                    st.plotly_chart(fig_cat, use_container_width=True, config={"displayModeBar": False})
                else:
                    st.info("Заполните статьи затрат, чтобы увидеть структуру расходов по разделам.")

        with st.container(border=True):
            cf_disp = cf[["Неделя", "Сумма", "Расход_прогноз", "Остаток"]].copy()
            cf_disp.columns = ["Неделя", "Поступления (₸)", "Расходы с учётом факта (₸)", "Остаток на счёте (₸)"]
            st.dataframe(cf_disp, use_container_width=True, hide_index=True)

        # --- ГЕНЕРАЦИЯ ВЕКТОРНЫХ SVG-ДИАГРАММ С УЧЁТОМ ВЫБРАННОГО ТИПА ГРАФИКА ---
        def build_cf_flow_svg(cf_df, selected_type, start_cash):
            if cf_df is None or cf_df.empty:
                return ""

            svg_w, svg_h = 860, 300
            pad_l, pad_r, pad_t, pad_b = 76, 24, 38, 52
            plot_w = svg_w - pad_l - pad_r
            plot_h = svg_h - pad_t - pad_b

            parts = [
                f'<svg viewBox="0 0 {svg_w} {svg_h}" width="100%" style="display:block; max-height:310px; font-family:\'Open Sans\', Arial, sans-serif; break-inside:avoid;">',
                f'<rect x="0" y="0" width="{svg_w}" height="{svg_h}" fill="#ffffff" stroke="#cbd5e1" stroke-width="1" rx="6"/>',
                f'<text x="16" y="21" font-size="13" font-weight="700" fill="#0f172a">{selected_type}</text>'
            ]

            if selected_type == "Водопад (Cash Flow Waterfall)":
                wf_items = [("Старт", float(start_cash), "start")]
                running = float(start_cash)
                for _, r in cf_df.iterrows():
                    w_num = int(r["Неделя"])
                    inc_v = float(r["Сумма"])
                    exp_v = float(r["Расход_прогноз"])
                    if inc_v > 0:
                        wf_items.append((f"Н{w_num} +", inc_v, "inc"))
                        running += inc_v
                    if exp_v > 0:
                        wf_items.append((f"Н{w_num} -", -exp_v, "exp"))
                        running -= exp_v
                wf_items.append(("Итог", float(cf_df["Остаток"].iloc[-1]), "total"))

                cum_vals = [0.0]
                cur_acc = 0.0
                for lbl, val, kind in wf_items:
                    if kind in ("start", "total"):
                        cum_vals.extend([0.0, val])
                        cur_acc = val
                    else:
                        cum_vals.extend([cur_acc, cur_acc + val])
                        cur_acc += val

                y_min = min(cum_vals + [0.0])
                y_max = max(cum_vals + [0.0])
                if y_min == y_max:
                    y_min -= 1.0
                    y_max += 1.0
                span = y_max - y_min
                y_min -= span * 0.14
                y_max += span * 0.16

                def y_pos_wf(v):
                    return pad_t + (y_max - v) / (y_max - y_min) * plot_h

                zero_y = y_pos_wf(0.0)
                for g_idx in range(5):
                    gv = y_min + (y_max - y_min) * g_idx / 4.0
                    gy = y_pos_wf(gv)
                    g_lbl = f"{gv:,.0f}".replace(",", " ")
                    parts.append(f'<line x1="{pad_l}" y1="{gy:.1f}" x2="{svg_w - pad_r}" y2="{gy:.1f}" stroke="#e2e8f0" stroke-width="1"/>')
                    parts.append(f'<text x="{pad_l - 8}" y="{gy + 4:.1f}" text-anchor="end" font-size="10.5" fill="#475569">{g_lbl}</text>')

                parts.append(f'<line x1="{pad_l}" y1="{zero_y:.1f}" x2="{svg_w - pad_r}" y2="{zero_y:.1f}" stroke="#64748b" stroke-width="1.2" stroke-dasharray="4,3"/>')

                n_items = len(wf_items)
                step_x = plot_w / max(n_items, 1)
                bar_w = min(44.0, step_x * 0.56)
                acc = 0.0
                for idx, (lbl, val, kind) in enumerate(wf_items):
                    cx = pad_l + idx * step_x + step_x / 2.0
                    if kind == "start":
                        b_start, b_end = 0.0, val
                        acc = val
                        col = "#1e3a8a"
                        t_str = f"{val:,.0f}".replace(",", " ")
                    elif kind == "total":
                        b_start, b_end = 0.0, val
                        col = "#1e3a8a"
                        t_str = f"{val:,.0f}".replace(",", " ")
                    elif val >= 0:
                        b_start, b_end = acc, acc + val
                        acc = b_end
                        col = "#10b981"
                        t_str = f"+{val:,.0f}".replace(",", " ")
                    else:
                        b_start, b_end = acc, acc + val
                        acc = b_end
                        col = "#ef4444"
                        t_str = f"{val:,.0f}".replace(",", " ")

                    y1 = y_pos_wf(b_start)
                    y2 = y_pos_wf(b_end)
                    top_b = min(y1, y2)
                    h_b = max(abs(y2 - y1), 2.0)
                    parts.append(f'<rect x="{cx - bar_w / 2:.1f}" y="{top_b:.1f}" width="{bar_w:.1f}" height="{h_b:.1f}" fill="{col}" rx="2"/>')
                    lbl_y = top_b - 6 if b_end >= b_start else top_b + h_b + 12
                    parts.append(f'<text x="{cx:.1f}" y="{lbl_y:.1f}" text-anchor="middle" font-size="10.5" font-weight="700" fill="{col}">{t_str}</text>')
                    parts.append(f'<text x="{cx:.1f}" y="{svg_h - 16}" text-anchor="middle" font-size="11" font-weight="600" fill="#0f172a">{lbl}</text>')

                parts.append('</svg>')
                return "".join(parts)

            w_cnt = len(cf_df)
            if selected_type == "Комбинированный (Потоки + Остаток)":
                vals = list(cf_df["Сумма"].astype(float)) + list(cf_df["Расход_прогноз"].astype(float)) + list(cf_df["Остаток"].astype(float)) + [0.0]
            else:
                vals = list(cf_df["Остаток"].astype(float)) + [0.0]

            y_min = min(vals)
            y_max = max(vals)
            if y_min == y_max:
                y_min -= 1.0
                y_max += 1.0
            span = y_max - y_min
            y_min -= span * 0.14
            y_max += span * 0.16

            def y_pos(v):
                return pad_t + (y_max - v) / (y_max - y_min) * plot_h

            step_x = plot_w / w_cnt
            zero_y = y_pos(0.0)

            for g_idx in range(5):
                gv = y_min + (y_max - y_min) * g_idx / 4.0
                gy = y_pos(gv)
                g_lbl = f"{gv:,.0f}".replace(",", " ")
                parts.append(f'<line x1="{pad_l}" y1="{gy:.1f}" x2="{svg_w - pad_r}" y2="{gy:.1f}" stroke="#e2e8f0" stroke-width="1"/>')
                parts.append(f'<text x="{pad_l - 8}" y="{gy + 4:.1f}" text-anchor="end" font-size="10.5" fill="#475569">{g_lbl}</text>')

            parts.append(f'<line x1="{pad_l}" y1="{zero_y:.1f}" x2="{svg_w - pad_r}" y2="{zero_y:.1f}" stroke="#64748b" stroke-width="1.2" stroke-dasharray="4,3"/>')

            line_pts = []
            for idx, (_, row) in enumerate(cf_df.iterrows()):
                cx = pad_l + idx * step_x + step_x / 2.0
                rem_v = float(row["Остаток"])
                w_num = int(row["Неделя"])
                rv_txt = f"{rem_v:,.0f}".replace(",", " ")

                if selected_type == "Комбинированный (Потоки + Остаток)":
                    bar_w = min(26.0, step_x * 0.28)
                    inc_v = float(row["Сумма"])
                    exp_v = float(row["Расход_прогноз"])

                    y_inc = y_pos(inc_v)
                    parts.append(
                        f'<rect x="{cx - bar_w - 2:.1f}" y="{min(zero_y, y_inc):.1f}" '
                        f'width="{bar_w:.1f}" height="{max(abs(zero_y - y_inc), 1):.1f}" fill="#10b981" opacity="0.85"/>'
                    )
                    y_exp = y_pos(exp_v)
                    parts.append(
                        f'<rect x="{cx + 2:.1f}" y="{min(zero_y, y_exp):.1f}" '
                        f'width="{bar_w:.1f}" height="{max(abs(zero_y - y_exp), 1):.1f}" fill="#f59e0b" opacity="0.85"/>'
                    )
                    line_pts.append((cx, y_pos(rem_v), rem_v, w_num, rv_txt))

                elif selected_type == "Столбчатый (Остаток по неделям)":
                    bar_w = min(48.0, step_x * 0.45)
                    y_rem = y_pos(rem_v)
                    bar_col = "#dc2626" if rem_v < 0 else "#0f766e"
                    parts.append(
                        f'<rect x="{cx - bar_w / 2:.1f}" y="{min(zero_y, y_rem):.1f}" '
                        f'width="{bar_w:.1f}" height="{max(abs(zero_y - y_rem), 2):.1f}" fill="{bar_col}" rx="3"/>'
                    )
                    lbl_y = y_rem - 8 if rem_v >= 0 else y_rem + 15
                    parts.append(f'<text x="{cx:.1f}" y="{lbl_y:.1f}" text-anchor="middle" font-size="11" font-weight="700" fill="{bar_col}">{rv_txt}</text>')

                elif selected_type == "Линейный с заливкой (Динамика баланса)":
                    line_pts.append((cx, y_pos(rem_v), rem_v, w_num, rv_txt))

                parts.append(f'<text x="{cx:.1f}" y="{svg_h - 16}" text-anchor="middle" font-size="12" font-weight="600" fill="#0f172a">Неделя {w_num}</text>')

            if selected_type == "Линейный с заливкой (Динамика баланса)" and line_pts:
                area_pts = [f"{pad_l + step_x / 2.0:.1f},{zero_y:.1f}"] + [f"{pt[0]:.1f},{pt[1]:.1f}" for pt in line_pts] + [f"{line_pts[-1][0]:.1f},{zero_y:.1f}"]
                parts.append(f'<polygon points="{" ".join(area_pts)}" fill="rgba(14, 165, 233, 0.16)"/>')
                poly_str = " ".join(f"{pt[0]:.1f},{pt[1]:.1f}" for pt in line_pts)
                parts.append(f'<polyline points="{poly_str}" fill="none" stroke="#0284c7" stroke-width="3"/>')
                for cx, ry, rv, _, rv_txt in line_pts:
                    dot_col = "#dc2626" if rv < 0 else "#0284c7"
                    parts.append(f'<circle cx="{cx:.1f}" cy="{ry:.1f}" r="5" fill="{dot_col}" stroke="#ffffff" stroke-width="1.5"/>')
                    parts.append(f'<text x="{cx:.1f}" y="{ry - 9:.1f}" text-anchor="middle" font-size="11" font-weight="700" fill="{dot_col}">{rv_txt}</text>')

            elif selected_type == "Комбинированный (Потоки + Остаток)" and line_pts:
                if len(line_pts) > 1:
                    poly_str = " ".join(f"{pt[0]:.1f},{pt[1]:.1f}" for pt in line_pts)
                    parts.append(f'<polyline points="{poly_str}" fill="none" stroke="#1e3a8a" stroke-width="2.5"/>')
                for cx, ry, rv, _, rv_txt in line_pts:
                    dot_col = "#dc2626" if rv < 0 else "#1d4ed8"
                    parts.append(f'<circle cx="{cx:.1f}" cy="{ry:.1f}" r="5" fill="{dot_col}" stroke="#ffffff" stroke-width="1.5"/>')
                    parts.append(f'<text x="{cx:.1f}" y="{ry - 9:.1f}" text-anchor="middle" font-size="11" font-weight="700" fill="{dot_col}">{rv_txt}</text>')

            parts.append('</svg>')
            return "".join(parts)

        def build_cat_svg(smeta_df, selected_cat_type):
            cat_df = smeta_df[smeta_df["План"] > 0].groupby("Раздел")["План"].sum().reset_index().sort_values("План", ascending=False)
            if cat_df.empty:
                return ""
            total_c = float(cat_df["План"].sum())
            colors = ["#0f766e", "#2563eb", "#d97706", "#7c3aed", "#db2777", "#059669", "#4f46e5", "#0284c7"]

            if selected_cat_type == "Кольцевая диаграмма":
                svg_w, svg_h = 860, 290
                cx, cy, r_out, r_in = 165, 155, 102, 52
                parts = [
                    f'<svg viewBox="0 0 {svg_w} {svg_h}" width="100%" style="display:block; max-height:300px; font-family:\'Open Sans\', Arial, sans-serif; break-inside:avoid;">',
                    f'<rect x="0" y="0" width="{svg_w}" height="{svg_h}" fill="#ffffff" stroke="#cbd5e1" stroke-width="1" rx="6"/>',
                    f'<text x="16" y="22" font-size="13" font-weight="700" fill="#0f172a">Структура плановых расходов — Кольцевая диаграмма</text>'
                ]
                start_ang = -90.0
                leg_x = 320
                leg_y_start = 52
                for idx, (_, r) in enumerate(cat_df.iterrows()):
                    val_c = float(r["План"])
                    pct_c = (val_c / total_c * 100.0) if total_c > 0 else 0.0
                    sweep = (val_c / total_c * 360.0) if total_c > 0 else 0.0
                    end_ang = start_ang + sweep
                    col_c = colors[idx % len(colors)]

                    if sweep >= 359.99:
                        parts.append(f'<circle cx="{cx}" cy="{cy}" r="{r_out}" fill="{col_c}" stroke="#ffffff" stroke-width="2"/>')
                    elif sweep > 0:
                        a1 = math.radians(start_ang)
                        a2 = math.radians(end_ang)
                        large_arc = 1 if sweep > 180.0 else 0
                        x1_o, y1_o = cx + r_out * math.cos(a1), cy + r_out * math.sin(a1)
                        x2_o, y2_o = cx + r_out * math.cos(a2), cy + r_out * math.sin(a2)
                        x2_i, y2_i = cx + r_in * math.cos(a2), cy + r_in * math.sin(a2)
                        x1_i, y1_i = cx + r_in * math.cos(a1), cy + r_in * math.sin(a1)
                        d_path = (
                            f"M {x1_o:.2f} {y1_o:.2f} "
                            f"A {r_out} {r_out} 0 {large_arc} 1 {x2_o:.2f} {y2_o:.2f} "
                            f"L {x2_i:.2f} {y2_i:.2f} "
                            f"A {r_in} {r_in} 0 {large_arc} 0 {x1_i:.2f} {y1_i:.2f} Z"
                        )
                        parts.append(f'<path d="{d_path}" fill="{col_c}" stroke="#ffffff" stroke-width="2"/>')

                    ly = leg_y_start + idx * 28
                    val_str = f"{val_c:,.0f} ₸".replace(",", " ")
                    parts.append(f'<rect x="{leg_x}" y="{ly - 10}" width="14" height="14" rx="2" fill="{col_c}"/>')
                    parts.append(f'<text x="{leg_x + 22}" y="{ly + 2}" font-size="12.5" font-weight="700" fill="#0f172a">{r["Раздел"]}: {val_str} ({pct_c:.1f}%)</text>')
                    start_ang = end_ang

                parts.append(f'<circle cx="{cx}" cy="{cy}" r="{r_in - 1}" fill="#ffffff"/>')
                parts.append(f'<text x="{cx}" y="{cy - 2}" text-anchor="middle" font-size="11" fill="#475569">Всего</text>')
                parts.append(f'<text x="{cx}" y="{cy + 14}" text-anchor="middle" font-size="11.5" font-weight="700" fill="#0f172a">{total_c:,.0f} ₸</text>'.replace(",", " "))
                parts.append('</svg>')
                return "".join(parts)

            max_c = float(cat_df["План"].max())
            row_h = 34
            svg_w = 860
            svg_h = max(140, len(cat_df) * row_h + 44)
            bar_start_x = 170
            bar_max_w = 470

            parts = [
                f'<svg viewBox="0 0 {svg_w} {svg_h}" width="100%" style="display:block; max-height:320px; font-family:\'Open Sans\', Arial, sans-serif; break-inside:avoid;">',
                f'<rect x="0" y="0" width="{svg_w}" height="{svg_h}" fill="#ffffff" stroke="#cbd5e1" stroke-width="1" rx="6"/>',
                f'<text x="16" y="24" font-size="13" font-weight="700" fill="#0f172a">Структура плановых расходов — Горизонтальные столбцы</text>'
            ]

            for idx, (_, r) in enumerate(cat_df.iterrows()):
                y_top = 38 + idx * row_h
                val_c = float(r["План"])
                pct_c = (val_c / total_c * 100.0) if total_c > 0 else 0.0
                bw = max(4.0, (val_c / max_c) * bar_max_w) if max_c > 0 else 4.0
                col_c = colors[idx % len(colors)]
                val_str = f"{val_c:,.0f} ₸".replace(",", " ")
                parts.append(f'<text x="16" y="{y_top + 16}" font-size="12.5" font-weight="600" fill="#0f172a">{r["Раздел"]}</text>')
                parts.append(f'<rect x="{bar_start_x}" y="{y_top + 3}" width="{bw:.1f}" height="20" rx="3" fill="{col_c}"/>')
                parts.append(f'<text x="{bar_start_x + bw + 10:.1f}" y="{y_top + 17}" font-size="12.5" font-weight="700" fill="#0f172a">{val_str} ({pct_c:.1f}%)</text>')

            parts.append('</svg>')
            return "".join(parts)

        cf_flow_svg_html = build_cf_flow_svg(cf, chart_type, current_cash)
        cf_cat_svg_html = build_cat_svg(active_smeta, cat_chart_type)

        cf_charts_section_html = ""
        if cf_flow_svg_html or cf_cat_svg_html:
            cf_charts_section_html = (
                f'<div style="font-family:\'Futura\', \'Century Gothic\', \'Open Sans\', sans-serif; font-weight:700; font-size:19px; margin:18px 0 10px 0;">Диаграммы денежного потока и расходов</div>'
                f'<div style="margin-bottom:14px;">{cf_flow_svg_html}</div>'
                f'<div>{cf_cat_svg_html}</div>'
            )

        cf_table_rows_html = ""
        for _, r in cf_disp.iterrows():
            w_num = int(r["Неделя"])
            inc_v = float(r["Поступления (₸)"])
            exp_v = float(r["Расходы с учётом факта (₸)"])
            rem_v = float(r["Остаток на счёте (₸)"])
            rem_color = "#dc2626" if rem_v < 0 else "#047857"
            cf_table_rows_html += (
                f'<tr>'
                f'<td style="border:1px solid #000; padding:8px 10px; text-align:center;">Неделя {w_num}</td>'
                f'<td style="border:1px solid #000; padding:8px 12px; text-align:right; white-space:nowrap;">{inc_v:,.2f}'.replace(",", " ") + f'</td>'
                f'<td style="border:1px solid #000; padding:8px 12px; text-align:right; white-space:nowrap;">{exp_v:,.2f}'.replace(",", " ") + f'</td>'
                f'<td style="border:1px solid #000; padding:8px 12px; text-align:right; font-weight:700; color:{rem_color}; white-space:nowrap;">{rem_v:,.2f}'.replace(",", " ") + f'</td>'
                f'</tr>'
            )

        disp_cf_doc_num = doc_num.strip() if doc_num and doc_num.strip() else "____"
        cf_inner_body = (
            f'<div style="text-align:center; font-family:\'Futura\', \'Century Gothic\', \'Open Sans\', sans-serif; font-size:24px; font-weight:700; line-height:1.25; margin-bottom:8px;">'
            f'ПЛАТЁЖНЫЙ КАЛЕНДАРЬ — СМЕТА № <u>{disp_cf_doc_num}</u>'
            f'</div>'
            f'<div style="text-align:center; font-size:17px; line-height:1.45; margin-bottom:20px;">'
            f'Проект: «<u><b>{project_name or "Не указан"}</b></u>» от «<u>{doc_date}</u>» г.'
            f'</div>'
            f'<div style="margin-bottom:8px;"><b>Стартовый остаток:</b> {fmt(current_cash)} | <b>Минимальный остаток:</b> {fmt(min_balance)} | <b>Кассовый разрыв:</b> {gap_weeks_str}</div>'
            f'<div style="margin-bottom:18px;"><b>Итого поступления:</b> {fmt(cf["Сумма"].sum())} | <b>Итого прогноз расходов:</b> {fmt(cf["Расход_прогноз"].sum())}</div>'
            f'<table style="width:100%; border-collapse:collapse; margin-bottom:20px; font-size:16px; table-layout:fixed;">'
            f'<thead>'
            f'<tr style="background:#f1f5f9;">'
            f'<th style="border:1px solid #000; padding:8px; text-align:center;">Неделя</th>'
            f'<th style="border:1px solid #000; padding:8px; text-align:center;">Поступления, ₸</th>'
            f'<th style="border:1px solid #000; padding:8px; text-align:center;">Расходы с учётом факта, ₸</th>'
            f'<th style="border:1px solid #000; padding:8px; text-align:center;">Остаток на счёте, ₸</th>'
            f'</tr>'
            f'</thead>'
            f'<tbody>{cf_table_rows_html}</tbody>'
            f'</table>'
            f'{cf_charts_section_html}'
        )

        cf_standalone_html = (
            '<!DOCTYPE html><html lang="ru"><head><meta charset="utf-8">'
            '<link href="https://fonts.googleapis.com/css2?family=Open+Sans:ital,wght@0,400;0,600;0,700;1,400&display=swap" rel="stylesheet">'
            f'<title>Платёжный календарь № {disp_cf_doc_num}</title>'
            '<style>'
            'body { margin: 16px; background: #fff; color: #000; font-family: \'Open Sans\', Arial, Helvetica, sans-serif; font-size: 16px; line-height: 1.45; word-break: normal; overflow-wrap: break-word; }'
            '@media print { body { margin: 8mm; } }'
            '</style>'
            '</head><body>'
            f'{cf_inner_body}'
            '<script>window.onload = function() { setTimeout(function() { window.print(); }, 150); };</script>'
            '</body></html>'
        )

        _, cf_dl_col, cf_pr_col = st.columns([3.0, 1.4, 1.0], vertical_alignment="center")
        cf_dl_col.download_button(
            label="Скачать календарь (.html)",
            data=cf_standalone_html.encode("utf-8"),
            file_name=f"Calendar_{disp_cf_doc_num}.html",
            mime="text/html",
            on_click=trigger_done_popup,
            use_container_width=True
        )
        if cf_pr_col.button("Печать", key="btn_print_cf", use_container_width=True):
            st.session_state["cf_print_open_seq"] += 1
            st.session_state["cf_print_now"] = True
            trigger_done_popup()

        if st.session_state["cf_print_now"]:
            st.session_state["cf_print_now"] = False
            cf_seq = st.session_state["cf_print_open_seq"]
            cf_b64 = base64.b64encode(cf_standalone_html.encode("utf-8")).decode("ascii")
            components.html(
                f"""
                <!-- cf-open-{cf_seq} -->
                <script>
                    (function() {{
                        var b64 = "{cf_b64}";
                        var binary = atob(b64);
                        var bytes = new Uint8Array(binary.length);
                        for (var i = 0; i < binary.length; i++) {{
                            bytes[i] = binary.charCodeAt(i);
                        }}
                        var blob = new Blob([bytes], {{ type: "text/html;charset=utf-8" }});
                        var url = URL.createObjectURL(blob);
                        var win = window.open(url, "_blank");
                        if (!win) {{
                            var a = document.createElement("a");
                            a.href = url;
                            a.target = "_blank";
                            document.body.appendChild(a);
                            a.click();
                            a.remove();
                        }}
                    }})();
                </script>
                """,
                height=0,
                width=0
            )

# --- ОДНОРАЗОВЫЙ ПОПАП «ВЫПОЛНЕНО» ---
if time.time() <= st.session_state.get("popup_until", 0.0):
    seq = st.session_state["popup_seq"]
    st.markdown(
        f'<div key="done-{seq}" data-seq="{seq}" class="bottom-done-popup">✅ Выполнено</div>',
        unsafe_allow_html=True
    )

conn.execute(
    "INSERT INTO runs (project_name, initial_cash, min_cash, gap_weeks) VALUES (?, ?, ?, ?)",
    (project_name, float(current_cash), float(min_balance), gap_weeks_str)
)
conn.commit()
