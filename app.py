import io
import os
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

if "print_target" not in st.session_state:
    st.session_state["print_target"] = "smeta"

active_print_id = "printable-cf-doc" if st.session_state["print_target"] == "cf" else "printable-smeta-doc"

# --- ПОДКЛЮЧЕНИЕ ШРИФТОВ OPEN SANS И FUTURA + УВЕЛИЧЕННЫЕ РАЗМЕРЫ ---
st.markdown(f"""
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Futura:wght@500;600;700&family=Open+Sans:ital,wght@0,400;0,500;0,600;0,700;0,800;1,400&display=swap" rel="stylesheet">
<style>
:root {{
    --font-heading: "Futura", "Century Gothic", "Trebuchet MS", Arial, sans-serif;
    --font-body: "Open Sans", Arial, Helvetica, sans-serif;
}}
[data-testid="stAppViewContainer"],
.stApp {{
    background-color: #94A3B8 !important;
    font-family: var(--font-body) !important;
}}
[data-testid="stMain"] {{
    background: transparent !important;
}}
.block-container {{
    background-color: #FFFFFF !important;
    padding-top: 1.5rem;
    padding-bottom: 3rem;
    padding-left: 2.5rem;
    padding-right: 2.5rem;
    max-width: 1680px !important;
}}
div[data-testid="stVerticalBlockBorderWrapper"] {{
    background-color: #FFFFFF !important;
    border: 1px solid #CBD5E1 !important;
    border-radius: 14px !important;
    box-shadow: 0 4px 14px rgba(15, 23, 42, 0.06) !important;
    padding: 0.45rem !important;
}}
html, body, p, span, div, label, li, td, th, input, textarea, select, button,
[class*="css"], [data-testid="stMarkdownContainer"], [data-testid="stCaptionContainer"] {{
    font-family: var(--font-body) !important;
}}
html, body, [class*="css"] {{
    font-size: 18px !important;
}}
p, li, label, [data-testid="stMarkdownContainer"] p, [data-testid="stMarkdownContainer"] li {{
    font-size: 18px !important;
    line-height: 1.5 !important;
}}
[data-testid="stCaptionContainer"], [data-testid="stCaptionContainer"] * {{
    font-size: 16px !important;
    line-height: 1.4 !important;
}}
h1, h2, h3, h4, h5, h6,
[data-testid="stHeading"] h1,
[data-testid="stHeading"] h2,
[data-testid="stHeading"] h3,
[data-testid="stHeading"] h4,
[data-testid="stHeading"] h5,
[data-testid="stHeading"] h6 {{
    font-family: var(--font-heading) !important;
    letter-spacing: 0.01em;
}}
h2, [data-testid="stHeading"] h2 {{
    font-size: 36px !important;
    font-weight: 700 !important;
}}
h4, [data-testid="stHeading"] h4 {{
    font-size: 24px !important;
    font-weight: 700 !important;
}}
h5, [data-testid="stHeading"] h5 {{
    font-size: 21px !important;
    font-weight: 700 !important;
}}
/* Кнопки вне загрузчика файлов — текст влезает полностью */
button:not([data-testid="stFileUploader"] *),
[data-testid="baseButton-secondary"]:not([data-testid="stFileUploader"] *),
[data-testid="baseButton-primary"]:not([data-testid="stFileUploader"] *),
[data-testid="stDownloadButton"] button,
[data-testid="stFormSubmitButton"] button {{
    font-family: var(--font-body) !important;
    font-size: 15px !important;
    font-weight: 600 !important;
    padding: 0.4rem 0.5rem !important;
    line-height: 1.2 !important;
    white-space: nowrap !important;
}}
button:not([data-testid="stFileUploader"] *) p,
[data-testid="baseButton-secondary"]:not([data-testid="stFileUploader"] *) p,
[data-testid="baseButton-primary"]:not([data-testid="stFileUploader"] *) p,
[data-testid="stDownloadButton"] button p,
[data-testid="stFormSubmitButton"] button p {{
    font-size: 15px !important;
    line-height: 1.2 !important;
    white-space: nowrap !important;
    overflow: visible !important;
    text-overflow: clip !important;
}}
/* Загрузчик файлов: защита от наложения текста на кнопку */
[data-testid="stFileUploader"] [data-testid="stFileUploaderDropzone"] {{
    display: flex !important;
    flex-wrap: wrap !important;
    align-items: center !important;
    gap: 12px !important;
    padding: 12px 16px !important;
}}
[data-testid="stFileUploader"] [data-testid="stFileUploaderDropzone"] > div,
[data-testid="stFileUploader"] [data-testid="stFileUploaderDropzone"] > button,
[data-testid="stFileUploader"] [data-testid="stFileUploaderDropzone"] section {{
    position: relative !important;
    left: auto !important;
    right: auto !important;
    top: auto !important;
    transform: none !important;
    margin: 0 !important;
    max-width: 100% !important;
}}
[data-testid="stFileUploader"] button {{
    position: relative !important;
    flex: 0 0 auto !important;
    width: auto !important;
    min-width: fit-content !important;
    white-space: nowrap !important;
}}
input, textarea, [data-baseweb="input"] input, [data-baseweb="select"] * {{
    font-family: var(--font-body) !important;
    font-size: 17px !important;
}}
button[data-baseweb="tab"] {{
    font-family: var(--font-heading) !important;
    font-size: 19px !important;
    font-weight: 600 !important;
    padding: 12px 22px !important;
}}
[data-testid="stDataFrame"] * {{
    font-family: var(--font-body) !important;
    font-size: 16.5px !important;
}}
header[data-testid="stHeader"],
[data-testid="stToolbar"],
[data-testid="stDecoration"],
.stAppDeployButton,
#MainMenu,
footer {{
    display: none !important;
}}
@keyframes bottomPopupLife {{
    0% {{
        opacity: 0;
        transform: translate(-50%, 20px);
    }}
    12% {{
        opacity: 1;
        transform: translate(-50%, 0);
    }}
    82% {{
        opacity: 1;
        transform: translate(-50%, 0);
    }}
    100% {{
        opacity: 0;
        transform: translate(-50%, 12px);
        visibility: hidden;
    }}
}}
.bottom-done-popup {{
    position: fixed;
    left: 50%;
    bottom: 24px;
    transform: translateX(-50%);
    z-index: 999999;
    background: #ECFDF5;
    color: #065F46;
    border: 2px solid #10B981;
    border-radius: 16px;
    padding: 22px 48px;
    font-family: var(--font-heading) !important;
    font-size: 26px !important;
    font-weight: 800;
    white-space: nowrap;
    box-shadow: 0 14px 36px rgba(15, 23, 42, 0.25);
    animation: bottomPopupLife 3.2s ease forwards;
}}
@media (max-width: 768px) {{
    .block-container {{
        padding-left: 0.85rem;
        padding-right: 0.85rem;
        padding-top: 1rem;
    }}
    .bottom-done-popup {{
        left: 50%;
        bottom: 18px;
        padding: 16px 28px;
        font-size: 22px !important;
    }}
}}
@page {{
    size: A4 portrait;
    margin: 10mm;
}}
@media print {{
    html, body,
    [data-testid="stAppViewContainer"],
    [data-testid="stMain"],
    .stApp {{
        background: #FFFFFF !important;
        margin: 0 !important;
        padding: 0 !important;
        overflow: visible !important;
    }}
    .block-container {{
        padding: 0 !important;
        margin: 0 !important;
        max-width: 100% !important;
    }}
    .block-container *:not(:has(#{active_print_id})):not(#{active_print_id}):not(#{active_print_id} *) {{
        display: none !important;
    }}
    div:has(#{active_print_id}),
    section:has(#{active_print_id}) {{
        margin: 0 !important;
        padding: 0 !important;
        border: none !important;
        box-shadow: none !important;
        transform: none !important;
        position: static !important;
        width: 100% !important;
        max-width: 100% !important;
        gap: 0 !important;
    }}
    #{active_print_id} {{
        display: block !important;
        position: static !important;
        width: 100% !important;
        margin: 0 !important;
        padding: 0 !important;
        border: none !important;
        border-radius: 0 !important;
        box-shadow: none !important;
    }}
    .bottom-done-popup {{
        display: none !important;
    }}
}}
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
        "doc_num": "1-СМ",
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

@st.cache_resource
def get_cached_gemini_client(api_key: str):
    return genai.Client(api_key=api_key)

def call_gemini_fast(api_key: str, prompt: str, system_instruction: str = "", max_tokens: int = 450):
    client = get_cached_gemini_client(api_key)
    models_to_try = ["gemini-3.5-flash-lite", "gemini-3.5-flash"]
    last_err = None
    for model_name in models_to_try:
        try:
            cfg = types.GenerateContentConfig(
                temperature=0.35,
                max_output_tokens=max_tokens,
            )
            if system_instruction:
                cfg.system_instruction = system_instruction
            resp = client.models.generate_content(
                model=model_name,
                contents=prompt,
                config=cfg
            )
            if resp and resp.text and resp.text.strip():
                return resp.text.strip(), None
        except Exception as e:
            last_err = f"{type(e).__name__}: {e}"
            continue
    return None, last_err or "Пустой ответ от модели"

@st.cache_data(ttl=600, show_spinner=False)
def get_cached_cfo_comment(api_key: str, doc_num: str, effective_income: float, total_exp_val: float, net_profit_val: float, margin_pct_val: float, gap_weeks_str: str, min_balance: float):
    prompt = (
        f"Кратко (2-3 предложения) прокомментируй как финансовый директор смету №{doc_num}: "
        f"доходы {effective_income} тг, расходы {total_exp_val} тг, прибыль {net_profit_val} тг (маржа {margin_pct_val}%), "
        f"кассовый разрыв: {gap_weeks_str}, мин. остаток {min_balance} тг."
    )
    txt, err = call_gemini_fast(api_key, prompt, max_tokens=220)
    return txt, err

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
                f'<td style="border:1px solid #000; padding:9px 11px; text-align:center;">{idx + 1}</td>'
                f'<td style="border:1px solid #000; padding:9px 13px; text-align:left;">{basis}</td>'
                f'<td style="border:1px solid #000; padding:9px 11px; text-align:center;">Нед. {w_val}</td>'
                f'<td style="border:1px solid #000; padding:9px 13px; text-align:right; font-weight:700;">{inc_amt_str}</td>'
                f'</tr>'
            )

    if not inc_rows_html:
        inc_rows_html = (
            f'<tr>'
            f'<td style="border:1px solid #000; padding:9px 11px; text-align:center;">1</td>'
            f'<td style="border:1px solid #000; padding:9px 13px; text-align:left;">Общий бюджет / планируемые доходы по проекту</td>'
            f'<td style="border:1px solid #000; padding:9px 11px; text-align:center;">—</td>'
            f'<td style="border:1px solid #000; padding:9px 13px; text-align:right; font-weight:700;">{f"{float(total_income):,.2f}".replace(",", " ")}</td>'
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
                f'<td style="border:1px solid #000; padding:10px 11px; text-align:center;">{idx + 1}</td>'
                f'<td style="border:1px solid #000; padding:10px 13px; text-align:left;">{row["Наименование"]}</td>'
                f'<td style="border:1px solid #000; padding:10px 11px; text-align:center;">{row["Ед. изм."]}</td>'
                f'<td style="border:1px solid #000; padding:10px 11px; text-align:center;">{qty_str}</td>'
                f'<td style="border:1px solid #000; padding:10px 13px; text-align:right;">{price_str}</td>'
                f'<td style="border:1px solid #000; padding:10px 13px; text-align:right; font-weight:700;">{sum_str}</td>'
                f'</tr>'
            )

    profit = round(float(total_income) - total_expenses, 2)
    margin = round((profit / float(total_income) * 100), 1) if float(total_income) > 0 else 0.0
    profit_color = "#047857" if profit >= 0 else "#dc2626"
    profit_words = amount_to_words_kzt(profit)

    inc_str = f"{float(total_income):,.2f}".replace(",", " ")
    exp_str = f"{total_expenses:,.2f}".replace(",", " ")
    prof_str = f"{profit:,.2f}".replace(",", " ")

    disp_project = project if project.strip() else "_____________________________________________"
    disp_customer = customer if customer.strip() else "_______________________________"
    disp_executor = executor if executor.strip() else "_______________________________"

    h_font = "Futura, 'Century Gothic', 'Trebuchet MS', Arial, sans-serif"
    b_font = "'Open Sans', Arial, Helvetica, sans-serif"

    html = (
        f'<div id="printable-smeta-doc" style="background:#ffffff; border:1px solid #cbd5e1; border-radius:14px; '
        f'box-shadow:0 8px 24px rgba(15,23,42,0.08); padding:44px 52px; color:#000000; '
        f'font-family:{b_font}; font-size:17px; line-height:1.55;">'
        f'<div style="text-align:center; font-family:{h_font}; font-size:25px; font-weight:700; margin-bottom:8px;">'
        f'СМЕТА ДОХОДОВ И РАСХОДОВ № <u>{doc_num}</u>'
        f'</div>'
        f'<div style="text-align:center; font-size:17px; margin-bottom:26px;">'
        f'по проекту: «<u><b>{disp_project}</b></u>» от «<u>{doc_date}</u>» г.'
        f'</div>'
        f'<div style="margin-bottom:8px;"><b>Заказчик:</b> <u>{disp_customer}</u></div>'
        f'<div style="margin-bottom:22px;"><b>Исполнитель:</b> <u>{disp_executor}</u></div>'
        f'<div style="font-family:{h_font}; font-weight:700; font-size:19px; margin-bottom:8px;">I. Доходы и поступления</div>'
        f'<table style="width:100%; border-collapse:collapse; margin-bottom:22px; font-size:16.5px;">'
        f'<thead>'
        f'<tr style="background:#f1f5f9;">'
        f'<th style="border:1px solid #000; padding:10px; width:55px; text-align:center;">№</th>'
        f'<th style="border:1px solid #000; padding:10px; text-align:center;">Источник / основание поступления</th>'
        f'<th style="border:1px solid #000; padding:10px; width:120px; text-align:center;">Срок</th>'
        f'<th style="border:1px solid #000; padding:10px; width:180px; text-align:center;">Сумма, ₸</th>'
        f'</tr>'
        f'</thead>'
        f'<tbody>'
        f'{inc_rows_html}'
        f'<tr>'
        f'<td colspan="3" style="border:1px solid #000; padding:10px 14px; text-align:right; font-weight:700;">ИТОГО ДОХОДЫ:</td>'
        f'<td style="border:1px solid #000; padding:10px 13px; text-align:right; font-weight:700;">{inc_str}</td>'
        f'</tr>'
        f'</tbody>'
        f'</table>'
        f'<div style="font-family:{h_font}; font-weight:700; font-size:19px; margin-bottom:8px;">II. Расходы по смете</div>'
        f'<table style="width:100%; border-collapse:collapse; margin-bottom:22px; font-size:16.5px;">'
        f'<thead>'
        f'<tr style="background:#f1f5f9;">'
        f'<th style="border:1px solid #000; padding:10px; width:55px; text-align:center;">№</th>'
        f'<th style="border:1px solid #000; padding:10px; text-align:center;">Наименование статьи затрат</th>'
        f'<th style="border:1px solid #000; padding:10px; width:105px; text-align:center;">Ед. изм.</th>'
        f'<th style="border:1px solid #000; padding:10px; width:95px; text-align:center;">Кол-во</th>'
        f'<th style="border:1px solid #000; padding:10px; width:160px; text-align:center;">Цена, ₸</th>'
        f'<th style="border:1px solid #000; padding:10px; width:180px; text-align:center;">Сумма, ₸</th>'
        f'</tr>'
        f'</thead>'
        f'<tbody>'
        f'{rows_html}'
        f'<tr>'
        f'<td colspan="5" style="border:1px solid #000; padding:10px 14px; text-align:right; font-weight:700;">ИТОГО РАСХОДЫ:</td>'
        f'<td style="border:1px solid #000; padding:10px 13px; text-align:right; font-weight:700;">{exp_str}</td>'
        f'</tr>'
        f'</tbody>'
        f'</table>'
        f'<div style="border:1px solid #000; padding:20px 24px; margin-bottom:36px; font-size:17px; background:#fafafa; break-inside:avoid;">'
        f'<div style="margin-bottom:10px;"><b>Общий бюджет / Доходы:</b> {inc_str} ₸</div>'
        f'<div style="margin-bottom:10px;"><b>Итого затраты:</b> {exp_str} ₸</div>'
        f'<div style="margin-bottom:10px; color:{profit_color}; font-weight:700; font-size:18.5px;">'
        f'Планируемая чистая прибыль (Маржа {margin}%): {prof_str} ₸'
        f'</div>'
        f'<div><b>Прибыль прописью:</b> <i>{profit_words}</i></div>'
        f'</div>'
        f'<table style="width:100%; border-collapse:collapse; font-size:17px; margin-top:12px; break-inside:avoid;">'
        f'<tr>'
        f'<td style="width:50%; vertical-align:top; padding-right:20px;">'
        f'Смету составил (Исполнитель): ______________ / <u>{disp_executor}</u>'
        f'</td>'
        f'<td style="width:50%; vertical-align:top; padding-left:20px;">'
        f'Смету утвердил (Заказчик): ______________ / <u>{disp_customer}</u><br><br>'
        f'<b>М.П.</b>'
        f'</td>'
        f'</tr>'
        f'</table>'
        f'</div>'
    )
    return html, total_expenses, profit, margin

if "ai_mode" not in st.session_state:
    st.session_state["ai_mode"] = None
if "popup_counter" not in st.session_state:
    st.session_state["popup_counter"] = 0
if "chat_messages" not in st.session_state:
    st.session_state["chat_messages"] = []

def set_ai_mode(mode_name):
    st.session_state["ai_mode"] = mode_name
    st.session_state["popup_counter"] += 1

# =========================================================
# 1. ВЕРХНЯЯ ПАНЕЛЬ НА БЕЛОЙ ПЛАШКЕ
# =========================================================
with st.container(border=True):
    top_l, top_toggle = st.columns([3.8, 1.2], vertical_alignment="center")
    with top_l:
        st.markdown("## СметаПульс")
        st.caption("Смета доходов и расходов, контроль цен и прогноз кассовых разрывов")

    with top_toggle:
        use_example = st.toggle("Использовать пример", value=False)

ex_s, ex_i, ex_meta = get_example_data()
base_s, base_i, base_meta = (ex_s, ex_i, ex_meta) if use_example else get_empty_data()

if st.session_state.get("do_print"):
    st.session_state["do_print"] = False
    components.html("<script>setTimeout(function(){ window.parent.print(); }, 300);</script>", height=0, width=0)

if "income_source_sig" not in st.session_state:
    st.session_state["income_source_sig"] = None
if "income_editor_df" not in st.session_state:
    st.session_state["income_editor_df"] = base_i.copy()

# =========================================================
# 2. РЕКВИЗИТЫ ДОКУМЕНТА И ПАНЕЛЬ AI-ПРОВЕРКИ
# =========================================================
col_doc_meta, col_ai = st.columns([1.22, 1.13])

with col_doc_meta:
    with st.container(border=True):
        st.markdown("#### Реквизиты документа")
        m1, m2, m3 = st.columns([0.8, 2.2, 1])
        doc_num = m1.text_input("Номер №", value=base_meta["doc_num"])
        project_name = m2.text_input("Наименование проекта", value=base_meta["project"], placeholder="Введите название проекта...")
        doc_date = m3.text_input("Дата", value=date.today().strftime("%d.%m.%Y"))

        m4, m5, m6 = st.columns([1.3, 1.3, 1.1])
        customer_name = m4.text_input("Заказчик", value=base_meta["customer"], placeholder="ТОО «Заказчик»")
        executor_name = m5.text_input("Исполнитель", value=base_meta["executor"], placeholder="ТОО «Исполнитель»")
        budget_slot = m6.empty()

with col_ai:
    with st.container(border=True):
        ai_head_l, ai_head_r = st.columns([2.1, 1.2], vertical_alignment="center")
        ai_head_l.markdown("#### Файл сметы и AI-проверка")
        ai_head_r.download_button(
            label="Шаблон Excel",
            data=create_excel_template(ex_s, ex_i),
            file_name="Shablon_Smeta.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )

        st.info(
            "**Подсказка по формату Excel:** в файле предусмотрены **две отдельные колонки — под доходы и под расходы** "
            "(на листе **«Поступления»** — суммы доходов, на листе **«Смета»** — расходы). Заполняйте их раздельно."
        )
        uploaded_file = st.file_uploader(
            "Загрузить смету (.xlsx)",
            type=["xlsx"],
            label_visibility="collapsed"
        )
        current_cash = st.number_input("Начальный баланс счёта (₸)", value=float(base_meta["cash"]), step=100000.0)

        b1, b2, b3 = st.columns([1.05, 0.95, 1.25])
        b1.button("Проверить разрыв", on_click=set_ai_mode, args=("gap",), use_container_width=True)
        b2.button("Проверить цены", on_click=set_ai_mode, args=("prices",), use_container_width=True)
        b3.button("План действий (ИИ)", on_click=set_ai_mode, args=("plan",), use_container_width=True)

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
tab_blank, tab_edit, tab_cf = st.tabs([
    "Бланк сметы № 1-СМ",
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
        history_txt = "\n".join(
            [f"{'Пользователь' if m['role'] == 'user' else 'Ассистент'}: {m['content']}" for m in st.session_state["chat_messages"][-4:]]
        )
        prompt = (
            f"АКТУАЛЬНЫЕ ДАННЫЕ СМЕТЫ:\n{snapshot}\n\n"
            f"ИСТОРИЯ ДИАЛОГА:\n{history_txt}\n\n"
            f"СООБЩЕНИЕ ПОЛЬЗОВАТЕЛЯ: {user_question}"
        )
        txt, err = call_gemini_fast(
            api_key=api_key,
            prompt=prompt,
            system_instruction=(
                "Ты живой финансовый ассистент в приложении «СметаПульс». "
                "Отвечай на русском языке, кратко, по делу и естественно: на общие вопросы отвечай нормально, "
                "а на вопросы по плану действий, смете, кассовым разрывам, ценам и сценариям «что если» — давай точные расчёты в ₸."
            ),
            max_tokens=450
        )
        if txt:
            return txt
        return f"⚠️ Ошибка обращения к Gemini API: `{err}`. Проверьте `GEMINI_API_KEY` в настройках Secrets."

    q_low = user_question.lower().strip()
    if any(w in q_low for w in ["как дела", "привет", "здравствуй", "кто ты"]):
        return (
            "Привет! Ключ `GEMINI_API_KEY` пока не найден, поэтому работаю в локальном расчётном режиме. "
            "Задайте вопрос по плану действий или сценариям «что если»."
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
            h_left, h_right = st.columns([5, 1])
            if mode == "gap":
                h_left.markdown("#### Проверка кассовых разрывов и ликвидности")
            elif mode == "prices":
                h_left.markdown("#### Аудит сметных цен и перерасходов")
            else:
                h_left.markdown("#### План действий (ИИ)")

            h_right.button("Закрыть", on_click=set_ai_mode, args=(None,), use_container_width=True)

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
                        cfo_txt, cfo_err = get_cached_cfo_comment(
                            api_key, doc_num, float(effective_income), float(total_exp_val),
                            float(net_profit_val), float(margin_pct_val), gap_weeks_str, float(min_balance)
                        )
                        if cfo_txt:
                            st.caption(f"Комментарий AI-аналитика: {cfo_txt}")
                        elif cfo_err:
                            st.caption(f"Комментарий AI-аналитика недоступен: {cfo_err}")

                    # --- СТАТИЧНЫЙ ПРОКРУЧИВАЕМЫЙ ЧАТ С ИИ ВНУТРИ ПЛАНА ДЕЙСТВИЙ ---
                    st.markdown("---")
                    ch_top_l, ch_top_r = st.columns([4, 1.2], vertical_alignment="center")
                    ch_top_l.markdown("##### Чат с ИИ по плану действий")
                    if ch_top_r.button("Очистить чат", key="clear_plan_chat", use_container_width=True):
                        st.session_state["chat_messages"] = []
                        st.rerun()

                    chat_scroll_box = st.container(height=280, border=True)
                    with chat_scroll_box:
                        if not st.session_state["chat_messages"]:
                            st.caption("Задайте вопрос по плану действий или сценарию «что если» — переписка листается внутри этого окна.")
                        for msg in st.session_state["chat_messages"]:
                            with st.chat_message(msg["role"]):
                                st.markdown(msg["content"])

                    with st.form("plan_ai_chat_form", clear_on_submit=True):
                        in_col, btn_col = st.columns([4.8, 1.3], vertical_alignment="bottom")
                        plan_q = in_col.text_input(
                            "Вопрос по плану действий",
                            placeholder="Напишите вопрос по плану или сценарий «что если»...",
                            label_visibility="collapsed"
                        )
                        send_q = btn_col.form_submit_button("Спросить", use_container_width=True)

                    if send_q and plan_q and plan_q.strip():
                        q_clean = plan_q.strip()
                        st.session_state["chat_messages"].append({"role": "user", "content": q_clean})
                        with st.spinner("ИИ рассчитывает ответ..."):
                            reply_txt = generate_ai_reply(q_clean)
                        st.session_state["chat_messages"].append({"role": "assistant", "content": reply_txt})
                        st.session_state["popup_counter"] += 1
                        st.rerun()

    st.markdown(
        f'<div class="bottom-done-popup" data-run="{st.session_state["popup_counter"]}">✅ Выполнено</div>',
        unsafe_allow_html=True
    )

# --- ВКЛАДКА 1: БЛАНК СМЕТЫ ---
with tab_blank:
    blank_html, total_exp, net_profit, margin_pct = build_printable_html(
        doc_num=doc_num,
        project=project_name,
        doc_date=doc_date,
        customer=customer_name,
        executor=executor_name,
        df_items=active_smeta,
        df_inc=active_income,
        total_income=effective_income
    )

    full_standalone_html = (
        '<!DOCTYPE html><html lang="ru"><head><meta charset="utf-8">'
        '<link rel="preconnect" href="https://fonts.googleapis.com">'
        '<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>'
        '<link href="https://fonts.googleapis.com/css2?family=Futura:wght@500;600;700&family=Open+Sans:ital,wght@0,400;0,500;0,600;0,700;0,800;1,400&display=swap" rel="stylesheet">'
        '<title>Смета доходов и расходов</title></head>'
        '<body style="margin:24px; background:#fff; font-family:\'Open Sans\', Arial, sans-serif;">'
        f'{blank_html}'
        '<script>window.onload = function(){ window.print(); };</script>'
        '</body></html>'
    )
    _, dl_col, pr_col = st.columns([3.3, 1.3, 0.9])
    dl_col.download_button(
        label="Скачать бланк (.html)",
        data=full_standalone_html.encode("utf-8"),
        file_name=f"Smeta_{doc_num}.html",
        mime="text/html",
        use_container_width=True
    )
    if pr_col.button("Печать", type="primary", use_container_width=True):
        st.session_state["print_target"] = "smeta"
        st.session_state["do_print"] = True
        st.rerun()

    st.markdown(blank_html, unsafe_allow_html=True)

# --- ВКЛАДКА 3: ПЛАТЁЖНЫЙ КАЛЕНДАРЬ С ВЫБОРОМ ПОДХОДЯЩЕГО ТИПА ГРАФИКА ---
with tab_cf:
    cf_top_l, cf_top_r = st.columns([4.1, 1.3], vertical_alignment="center")
    with cf_top_l:
        if not gap_rows.empty:
            st.error(f"Прогнозируется кассовый разрыв на неделях: {gap_weeks_str}. Нехватка средств составит {fmt(abs(min_balance))}.")
        else:
            st.success("Денежный поток сбалансирован: кассовых разрывов не ожидается.")
    with cf_top_r:
        if st.button("Печать календаря", key="print_cf_btn", type="primary", use_container_width=True):
            st.session_state["print_target"] = "cf"
            st.session_state["do_print"] = True
            st.rerun()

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
                    horizontal=True
                )

                weeks_labels = [f"Неделя {int(w)}" for w in cf["Неделя"]]
                fig_cf = go.Figure()

                if chart_type == "Комбинированный (Потоки + Остаток)":
                    fig_cf.add_trace(go.Bar(
                        name="Поступления (₸)",
                        x=weeks_labels,
                        y=cf["Сумма"],
                        marker_color="#10B981",
                        opacity=0.85
                    ))
                    fig_cf.add_trace(go.Bar(
                        name="Расходы (₸)",
                        x=weeks_labels,
                        y=cf["Расход_прогноз"],
                        marker_color="#F59E0B",
                        opacity=0.85
                    ))
                    line_colors = ["#DC2626" if v < 0 else "#1D4ED8" for v in cf["Остаток"]]
                    fig_cf.add_trace(go.Scatter(
                        name="Остаток на счёте (₸)",
                        x=weeks_labels,
                        y=cf["Остаток"],
                        mode="lines+markers+text",
                        line=dict(color="#1E3A8A", width=3.5),
                        marker=dict(size=11, color=line_colors, line=dict(width=2, color="#FFFFFF")),
                        text=[f"{v:,.0f}".replace(",", " ") for v in cf["Остаток"]],
                        textposition="top center",
                        textfont=dict(size=14, color="#0F172A")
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
                        textfont=dict(size=14),
                        width=0.45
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
                        marker=dict(size=11, color=point_colors, line=dict(width=2, color="#FFFFFF")),
                        text=[f"{v:,.0f}".replace(",", " ") for v in cf["Остаток"]],
                        textposition="top center",
                        textfont=dict(size=14)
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
                        textfont=dict(size=14)
                    ))

                min_y = min(0, cf["Остаток"].min())
                if min_y < 0 and chart_type != "Водопад (Cash Flow Waterfall)":
                    fig_cf.add_hrect(
                        y0=min_y * 1.18,
                        y1=0,
                        fillcolor="#FEE2E2",
                        opacity=0.45,
                        layer="below",
                        line_width=0,
                        annotation_text="Зона кассового разрыва",
                        annotation_position="bottom left",
                        annotation_font=dict(color="#B91C1C", size=14)
                    )

                fig_cf.add_hline(y=0, line_dash="dash", line_color="#64748B", line_width=1.5)
                fig_cf.update_layout(
                    height=440,
                    plot_bgcolor="#FFFFFF",
                    paper_bgcolor="#FFFFFF",
                    font=dict(family="Open Sans, Arial, sans-serif", size=15),
                    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1, font=dict(size=15)),
                    margin=dict(t=45, b=20, l=20, r=20)
                )
                st.plotly_chart(fig_cf, use_container_width=True, config={"displayModeBar": False})

        with g_col2:
            with st.container(border=True):
                cat_chart_type = st.radio(
                    "Вид структуры затрат",
                    ["Кольцевая диаграмма", "Горизонтальные столбцы"],
                    horizontal=True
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
                            textfont=dict(size=15),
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
                            textfont=dict(size=14)
                        ))
                        fig_cat.update_layout(yaxis=dict(autorange="reversed"))

                    fig_cat.update_layout(
                        height=440,
                        plot_bgcolor="#FFFFFF",
                        paper_bgcolor="#FFFFFF",
                        font=dict(family="Open Sans, Arial, sans-serif", size=15),
                        margin=dict(t=45, b=20, l=15, r=15)
                    )
                    st.plotly_chart(fig_cat, use_container_width=True, config={"displayModeBar": False})
                else:
                    st.info("Заполните статьи затрат, чтобы увидеть структуру расходов по разделам.")

        with st.container(border=True):
            cf_disp = cf[["Неделя", "Сумма", "Расход_прогноз", "Остаток"]].copy()
            cf_disp.columns = ["Неделя", "Поступления (₸)", "Расходы с учётом факта (₸)", "Остаток на счёте (₸)"]
            st.dataframe(cf_disp, use_container_width=True, hide_index=True)

        # --- ПЕЧАТНАЯ ФОРМА ПЛАТЁЖНОГО КАЛЕНДАРЯ ---
        cf_rows_html = ""
        for _, r in cf.iterrows():
            w_num = int(r["Неделя"])
            inc_v = f"{float(r['Сумма']):,.2f}".replace(",", " ")
            exp_v = f"{float(r['Расход_прогноз']):,.2f}".replace(",", " ")
            rem_v = f"{float(r['Остаток']):,.2f}".replace(",", " ")
            rem_col = "#DC2626" if float(r["Остаток"]) < 0 else "#000000"
            cf_rows_html += (
                f'<tr>'
                f'<td style="border:1px solid #000; padding:8px; text-align:center;">Неделя {w_num}</td>'
                f'<td style="border:1px solid #000; padding:8px; text-align:right;">{inc_v}</td>'
                f'<td style="border:1px solid #000; padding:8px; text-align:right;">{exp_v}</td>'
                f'<td style="border:1px solid #000; padding:8px; text-align:right; font-weight:700; color:{rem_col};">{rem_v}</td>'
                f'</tr>'
            )

        cat_rows_html = ""
        if not valid_cat.empty:
            tot_cat = float(valid_cat["План"].sum())
            for _, cr in valid_cat.iterrows():
                c_sum = f"{float(cr['План']):,.2f}".replace(",", " ")
                c_pct = round(float(cr["План"]) / tot_cat * 100, 1) if tot_cat > 0 else 0.0
                cat_rows_html += (
                    f'<tr>'
                    f'<td style="border:1px solid #000; padding:8px;">{cr["Раздел"]}</td>'
                    f'<td style="border:1px solid #000; padding:8px; text-align:right;">{c_sum}</td>'
                    f'<td style="border:1px solid #000; padding:8px; text-align:center;">{c_pct}%</td>'
                    f'</tr>'
                )

        cf_print_html = (
            f'<div id="printable-cf-doc" style="display:none; background:#fff; color:#000; font-family:\'Open Sans\', Arial, sans-serif; padding:24px;">'
            f'<div style="text-align:center; font-family:Futura, Arial, sans-serif; font-size:22px; font-weight:700; margin-bottom:6px;">'
            f'ПЛАТЁЖНЫЙ КАЛЕНДАРЬ ПО СМЕТЕ № <u>{doc_num}</u>'
            f'</div>'
            f'<div style="text-align:center; font-size:15px; margin-bottom:18px;">'
            f'Проект: «<b>{project_name or "—"}</b>» от {doc_date} г. | Начальный остаток: <b>{fmt(current_cash)}</b> | Мин. остаток: <b>{fmt(min_balance)}</b>'
            f'</div>'
            f'<div style="font-weight:700; font-size:17px; margin-bottom:6px;">I. Движение денежных средств по неделям</div>'
            f'<table style="width:100%; border-collapse:collapse; margin-bottom:20px; font-size:15px;">'
            f'<thead><tr style="background:#f1f5f9;">'
            f'<th style="border:1px solid #000; padding:8px;">Неделя</th>'
            f'<th style="border:1px solid #000; padding:8px;">Поступления, ₸</th>'
            f'<th style="border:1px solid #000; padding:8px;">Расходы с учётом факта, ₸</th>'
            f'<th style="border:1px solid #000; padding:8px;">Остаток на счёте, ₸</th>'
            f'</tr></thead><tbody>{cf_rows_html}</tbody></table>'
            f'<div style="font-weight:700; font-size:17px; margin-bottom:6px;">II. Структура плановых затрат по разделам</div>'
            f'<table style="width:100%; border-collapse:collapse; font-size:15px;">'
            f'<thead><tr style="background:#f1f5f9;">'
            f'<th style="border:1px solid #000; padding:8px; text-align:left;">Раздел затрат</th>'
            f'<th style="border:1px solid #000; padding:8px;">Сумма, ₸</th>'
            f'<th style="border:1px solid #000; padding:8px;">Доля, %</th>'
            f'</tr></thead><tbody>{cat_rows_html}</tbody></table>'
            f'</div>'
        )
        st.markdown(cf_print_html, unsafe_allow_html=True)

conn.execute(
    "INSERT INTO runs (project_name, initial_cash, min_cash, gap_weeks) VALUES (?, ?, ?, ?)",
    (project_name, float(current_cash), float(min_balance), gap_weeks_str)
)
conn.commit()
