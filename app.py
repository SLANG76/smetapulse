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
import statsmodels.api as sm
from google import genai
from google.genai import types

st.set_page_config(
    page_title="СметаПульс — Смета доходов и расходов",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# --- СТИЛИ ИНТЕРФЕЙСА И ПЕЧАТИ ЛИСТА А4 ---
st.markdown("""
<style>
.block-container {
    padding-top: 1.5rem;
    padding-bottom: 3rem;
    padding-left: 2rem;
    padding-right: 2rem;
    max-width: 1280px;
}
header[data-testid="stHeader"],
[data-testid="stToolbar"],
[data-testid="stDecoration"],
.stAppDeployButton,
#MainMenu,
footer {
    display: none !important;
}
@media (max-width: 768px) {
    .block-container {
        padding-left: 0.85rem;
        padding-right: 0.85rem;
        padding-top: 1rem;
    }
}
@media print {
    body * {
        visibility: hidden;
    }
    #printable-smeta-doc, #printable-smeta-doc * {
        visibility: visible;
    }
    #printable-smeta-doc {
        position: absolute;
        left: 0;
        top: 0;
        width: 100%;
        border: none !important;
        box-shadow: none !important;
        padding: 0 !important;
    }
}
</style>
""", unsafe_allow_html=True)

# --- БАЗА ДАННЫХ ---
conn = sqlite3.connect("smetapuls_v4.db", check_same_thread=False)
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
        "Пятнадцать", "Шестьнадцать", "Семнадцать", "Восемнадцать", "Девятнадцать"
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

# --- ШАБЛОННЫЕ ПРОЕКТЫ ---
def get_preset_data(preset_type):
    if preset_type == "Строительный объект (ЖК «Северный»)":
        smeta_data = [
            [1, "Материалы", "Бетон М300 для фундамента", "м³", 25.0, 48000, 1250000],
            [1, "Зарплата", "Зарплата бригады монолитчиков", "смена", 12.0, 50000, 600000],
            [2, "Материалы", "Арматура А500С 12мм", "т", 2.5, 380000, 1480000],
            [2, "Техника", "Аренда автокрана 25т", "маш.-час", 15.0, 20000, 310000],
            [3, "Материалы", "Кирпич облицовочный", "тыс. шт.", 11.0, 100000, 1100000],
            [3, "Субподряд", "Электромонтажные работы", "компл.", 1.0, 750000, 750000],
            [4, "Материалы", "Кровельные материалы и утеплитель", "м²", 200.0, 8000, 2350000],
            [4, "Зарплата", "Зарплата прораба и рабочих", "смена", 13.0, 50000, 650000],
        ]
        income_data = [
            [1, 3500000, "Аванс по договору подряда"],
            [2, 0, "Ожидание акта КС-2"],
            [3, 2500000, "Промежуточный платёж"],
            [4, 4500000, "Оплата этапа 2"],
        ]
        meta = {
            "doc_num": "1-СМ",
            "project": "Строительство жилого корпуса ЖК «Северный»",
            "customer": "ТОО «Азия Пром Сервис»",
            "executor": "ТОО «KazTrade Import»",
            "budget": 10500000.0,
            "cash": 1500000.0
        }
    else:
        smeta_data = [
            [1, "Зарплата", "ФОТ и Заработная плата разработчиков", "чел/мес", 3.0, 1500000, 4500000],
            [1, "Налоги", "Налоги и социальные отчисления (ФОТ)", "компл", 1.0, 900000, 900000],
            [2, "Инфраструктура", "Серверная инфраструктура и облачный хостинг", "мес", 12.0, 180000, 2160000],
            [2, "Лицензии", "Лицензии ПО и сторонние API интеграции", "услуга", 1.0, 1200000, 1200000],
        ]
        income_data = [
            [1, 7500000, "Аванс 50% по договору"],
            [2, 7500000, "Финальный платёж после сдачи"],
        ]
        meta = {
            "doc_num": "1-СМ",
            "project": "Разработка и внедрение веб-портала коммерческих услуг",
            "customer": "ТОО «Азия Пром Сервис»",
            "executor": "ТОО «KazTrade Import»",
            "budget": 15000000.0,
            "cash": 2000000.0
        }

    df_s = pd.DataFrame(smeta_data, columns=["Неделя", "Раздел", "Наименование", "Ед. изм.", "Кол-во", "Цена", "Факт"])
    df_s["План"] = df_s["Кол-во"] * df_s["Цена"]
    df_i = pd.DataFrame(income_data, columns=["Неделя", "Сумма", "Основание платежа"])
    return df_s, df_i, meta

def create_excel_bytes(df_s, df_i):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_s[["Неделя", "Наименование", "Ед. изм.", "Кол-во", "Цена", "План", "Факт"]].to_excel(writer, sheet_name="Смета", index=False)
        df_i[["Неделя", "Сумма", "Основание платежа"]].to_excel(writer, sheet_name="Поступления", index=False)

        wb = writer.book
        hdr_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
        hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        thin = Side(border_style="thin", color="CBD5E1")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        for sheet, widths in [("Смета", [10, 42, 12, 12, 16, 16, 16]), ("Поступления", [12, 20, 44])]:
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
        "субподряд электромонтаж сантехника лицензии налоги интеграции"
    ]
    train_labels = ["Материалы", "Зарплата", "Техника", "Субподряд"]
    vec = TfidfVectorizer()
    X_train = vec.fit_transform(train_texts)
    clf = MultinomialNB().fit(X_train, train_labels)
    df["Раздел"] = clf.predict(vec.transform(df["Наименование"].astype(str)))
    return df

# --- ГЕНЕРАЦИЯ HTML ОФИЦИАЛЬНОГО БЛАНКА ---
def build_printable_html(doc_num, project, doc_date, customer, executor, df_items, total_income):
    rows_html = ""
    total_expenses = 0.0
    for idx, row in df_items.reset_index(drop=True).iterrows():
        qty = float(row["Кол-во"])
        price = float(row["Цена"])
        row_sum = round(qty * price, 2)
        total_expenses += row_sum
        qty_str = f"{int(qty)}" if qty.is_integer() else f"{qty:.2f}"
        price_str = f"{price:,.2f}".replace(",", " ")
        sum_str = f"{row_sum:,.2f}".replace(",", " ")
        rows_html += (
            f'<tr>'
            f'<td style="border:1px solid #000; padding:7px 8px; text-align:center;">{idx + 1}</td>'
            f'<td style="border:1px solid #000; padding:7px 10px; text-align:left;">{row["Наименование"]}</td>'
            f'<td style="border:1px solid #000; padding:7px 8px; text-align:center;">{row["Ед. изм."]}</td>'
            f'<td style="border:1px solid #000; padding:7px 8px; text-align:center;">{qty_str}</td>'
            f'<td style="border:1px solid #000; padding:7px 10px; text-align:right;">{price_str}</td>'
            f'<td style="border:1px solid #000; padding:7px 10px; text-align:right; font-weight:700;">{sum_str}</td>'
            f'</tr>'
        )

    profit = round(float(total_income) - total_expenses, 2)
    margin = round((profit / float(total_income) * 100), 1) if float(total_income) > 0 else 0.0
    profit_color = "#047857" if profit >= 0 else "#dc2626"
    profit_words = amount_to_words_kzt(profit)

    inc_str = f"{float(total_income):,.2f}".replace(",", " ")
    exp_str = f"{total_expenses:,.2f}".replace(",", " ")
    prof_str = f"{profit:,.2f}".replace(",", " ")

    html = (
        f'<div id="printable-smeta-doc" style="background:#ffffff; border:1px solid #e2e8f0; border-radius:12px; '
        f'padding:36px 40px; color:#000000; font-family:Arial, Helvetica, sans-serif; font-size:13.5px; line-height:1.45;">'
        f'<div style="text-align:center; font-size:18px; font-weight:700; margin-bottom:6px;">'
        f'СМЕТА ДОХОДОВ И РАСХОДОВ № <u>{doc_num}</u>'
        f'</div>'
        f'<div style="text-align:center; font-size:13.5px; margin-bottom:22px;">'
        f'по проекту: «<u><b>{project}</b></u>» от «<u>{doc_date}</u>» г.'
        f'</div>'
        f'<div style="margin-bottom:6px;"><b>Заказчик:</b> <u>{customer}</u></div>'
        f'<div style="margin-bottom:18px;"><b>Исполнитель:</b> <u>{executor}</u></div>'
        f'<table style="width:100%; border-collapse:collapse; margin-bottom:18px; font-size:13px;">'
        f'<thead>'
        f'<tr style="background:#f8fafc;">'
        f'<th style="border:1px solid #000; padding:8px; width:44px; text-align:center;">№</th>'
        f'<th style="border:1px solid #000; padding:8px; text-align:center;">Наименование статьи затрат</th>'
        f'<th style="border:1px solid #000; padding:8px; width:85px; text-align:center;">Ед. изм.</th>'
        f'<th style="border:1px solid #000; padding:8px; width:75px; text-align:center;">Кол-во</th>'
        f'<th style="border:1px solid #000; padding:8px; width:130px; text-align:center;">Цена, ₸</th>'
        f'<th style="border:1px solid #000; padding:8px; width:145px; text-align:center;">Сумма, ₸</th>'
        f'</tr>'
        f'</thead>'
        f'<tbody>'
        f'{rows_html}'
        f'<tr>'
        f'<td colspan="5" style="border:1px solid #000; padding:8px 12px; text-align:right; font-weight:700;">ИТОГО РАСХОДЫ:</td>'
        f'<td style="border:1px solid #000; padding:8px 10px; text-align:right; font-weight:700;">{exp_str}</td>'
        f'</tr>'
        f'</tbody>'
        f'</table>'
        f'<div style="border:1px solid #000; padding:16px 20px; margin-bottom:32px; font-size:13.5px;">'
        f'<div style="margin-bottom:8px;"><b>Общий бюджет / Доходы:</b> {inc_str} ₸</div>'
        f'<div style="margin-bottom:8px;"><b>Итого затраты:</b> {exp_str} ₸</div>'
        f'<div style="margin-bottom:8px; color:{profit_color}; font-weight:700;">'
        f'Планируемая чистая прибыль (Маржа {margin}%): {prof_str} ₸'
        f'</div>'
        f'<div><b>Прибыль прописью:</b> <i>{profit_words}</i></div>'
        f'</div>'
        f'<table style="width:100%; border-collapse:collapse; font-size:13.5px; margin-top:10px;">'
        f'<tr>'
        f'<td style="width:50%; vertical-align:top; padding-right:16px;">'
        f'Смету составил (Исполнитель): ______________ / <u>{executor}</u>'
        f'</td>'
        f'<td style="width:50%; vertical-align:top; padding-left:16px;">'
        f'Смету утвердил (Заказчик): ______________ / <u>{customer}</u><br><br>'
        f'<b>М.П.</b>'
        f'</td>'
        f'</tr>'
        f'</table>'
        f'</div>'
    )
    return html, total_expenses, profit, margin

# --- ИНИЦИАЛИЗАЦИЯ СОСТОЯНИЯ КНОПОК ---
if "ai_mode" not in st.session_state:
    st.session_state["ai_mode"] = None

def set_ai_mode(mode_name):
    st.session_state["ai_mode"] = mode_name

# =========================================================
# 1. ВЕРХНЯЯ ПАНЕЛЬ ПРОДУКТА
# =========================================================
top_l, top_preset, top_dl, top_print = st.columns([2.1, 1.5, 0.9, 0.9])
with top_l:
    st.markdown("### СметаПульс")
    st.caption("Калькулятор сметы доходов и расходов, прогноз кассовых разрывов и печать формы № 1-СМ")

with top_preset:
    preset_choice = st.selectbox(
        "Пример заполнения",
        ["Коммерческий проект (Форма 1-СМ)", "Строительный объект (ЖК «Северный»)"],
        label_visibility="collapsed"
    )

default_s, default_i, default_meta = get_preset_data(preset_choice)

with top_dl:
    st.download_button(
        label="Скачать Excel",
        data=create_excel_bytes(default_s, default_i),
        file_name="Smeta_1_SM.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )

with top_print:
    if st.button("Печать сметы", type="primary", use_container_width=True):
        st.session_state["do_print"] = True

if st.session_state.get("do_print"):
    st.session_state["do_print"] = False
    components.html("<script>setTimeout(function(){ window.parent.print(); }, 300);</script>", height=0, width=0)

st.divider()

# =========================================================
# 2. РЕКВИЗИТЫ ДОКУМЕНТА И ПАНЕЛЬ AI-ПРОВЕРКИ
# =========================================================
col_doc_meta, col_ai = st.columns([1.35, 1])

with col_doc_meta:
    with st.container(border=True):
        st.markdown("**Реквизиты сметы (подставляются в печатный бланк)**")
        m1, m2, m3 = st.columns([0.8, 2.2, 1])
        doc_num = m1.text_input("Номер №", value=default_meta["doc_num"])
        project_name = m2.text_input("Наименование проекта", value=default_meta["project"])
        doc_date = m3.text_input("Дата", value=date.today().strftime("%d.%m.%Y"))

        m4, m5, m6 = st.columns([1.3, 1.3, 1.1])
        customer_name = m4.text_input("Заказчик", value=default_meta["customer"])
        executor_name = m5.text_input("Исполнитель", value=default_meta["executor"])
        total_budget_income = m6.number_input("Общий бюджет / Доходы (₸)", value=float(default_meta["budget"]), step=100000.0)

with col_ai:
    with st.container(border=True):
        st.markdown("**Загрузка Excel и AI-проверка**")
        uploaded_file = st.file_uploader(
            "Загрузить смету (.xlsx)",
            type=["xlsx"],
            label_visibility="collapsed"
        )
        current_cash = st.number_input("Текущий остаток денег на счёте (₸)", value=float(default_meta["cash"]), step=100000.0)

        b1, b2, b3 = st.columns(3)
        b1.button("Проверить разрыв", on_click=set_ai_mode, args=("gap",), use_container_width=True)
        b2.button("Проверить цены в смете", on_click=set_ai_mode, args=("prices",), use_container_width=True)
        b3.button("Сформировать план мер", on_click=set_ai_mode, args=("plan",), use_container_width=True)

# --- ЧТЕНИЕ ДАННЫХ ---
if uploaded_file is not None:
    try:
        raw_smeta = pd.read_excel(uploaded_file, sheet_name="Смета").dropna(subset=["Наименование"]).copy()
        raw_income = pd.read_excel(uploaded_file, sheet_name="Поступления").dropna(subset=["Неделя"]).copy()
        if "Неделя" not in raw_smeta.columns:
            raw_smeta["Неделя"] = 1
        raw_smeta["Неделя"] = raw_smeta["Неделя"].astype(int)
        raw_income["Неделя"] = raw_income["Неделя"].astype(int)
        raw_smeta = classify_expenses(raw_smeta)
        if "Ед. изм." not in raw_smeta.columns:
            raw_smeta["Ед. изм."] = "компл."
        if "Кол-во" not in raw_smeta.columns:
            raw_smeta["Кол-во"] = 1.0
        if "Цена" not in raw_smeta.columns:
            raw_smeta["Цена"] = raw_smeta["План"] / raw_smeta["Кол-во"]
        raw_smeta["План"] = raw_smeta["Кол-во"] * raw_smeta["Цена"]
        if "Факт" not in raw_smeta.columns:
            raw_smeta["Факт"] = raw_smeta["План"]
        df_smeta = raw_smeta
        df_income = raw_income
        total_budget_income = float(df_income["Сумма"].sum())
    except Exception as e:
        st.error(f"Ошибка чтения Excel-файла: {e}")
        st.stop()
else:
    df_smeta, df_income = default_s, default_i

# --- ПРЕДВАРИТЕЛЬНЫЕ РАСЧЁТЫ ДЛЯ AI И ТАБЛИЦ ---
active_smeta = df_smeta.copy()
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
cf = pd.merge(df_income[["Неделя", "Сумма"]], weekly_exp, on="Неделя", how="outer").fillna(0).sort_values("Неделя")

balances = []
bal = current_cash
for _, row in cf.iterrows():
    bal = bal + row["Сумма"] - row["Расход_прогноз"]
    balances.append(bal)
cf["Остаток"] = balances

gap_rows = cf[cf["Остаток"] < 0]
gap_weeks_str = ", ".join(gap_rows["Неделя"].astype(int).astype(str)) if not gap_rows.empty else "Нет"
min_balance = cf["Остаток"].min()

fact_only = active_smeta[active_smeta["Факт"] > 0].copy()
if len(fact_only) >= 3:
    iso = IsolationForest(contamination=0.25, random_state=42)
    fact_only["Аномалия_код"] = iso.fit_predict(fact_only[["Отклонение_%"]])
    anomalies = fact_only[(fact_only["Аномалия_код"] == -1) & (fact_only["Отклонение_%"] > 10)]
else:
    anomalies = fact_only[fact_only["Отклонение_%"] > 15]

total_exp_val = float(active_smeta["План"].sum())
net_profit_val = round(float(total_budget_income) - total_exp_val, 2)
margin_pct_val = round((net_profit_val / float(total_budget_income) * 100), 1) if float(total_budget_income) > 0 else 0.0

# =========================================================
# 3. МГНОВЕННЫЙ РЕЗУЛЬТАТ НАЖАТИЯ КНОПОК AI (ПРЯМО ПОД КНОПКАМИ)
# =========================================================
def fmt(num):
    return f"{num:,.0f} ₸".replace(",", " ")

if st.session_state["ai_mode"] is not None:
    mode = st.session_state["ai_mode"]
    with st.container(border=True):
        h_left, h_right = st.columns([5, 1])
        if mode == "gap":
            h_left.markdown("#### Проверка кассовых разрывов и ликвидности")
        elif mode == "prices":
            h_left.markdown("#### Аудит сметных цен и перерасходов")
        else:
            h_left.markdown("#### Управленческий план мер по объекту")

        h_right.button("Закрыть", on_click=set_ai_mode, args=(None,), use_container_width=True)

        # Точный расчётный вывод (работает мгновенно и без сбоев)
        if mode == "gap":
            if not gap_rows.empty:
                st.error(f"**Обнаружен кассовый разрыв** на неделях: **{gap_weeks_str}**. Максимальная нехватка средств составит **{fmt(abs(min_balance))}**.")
            else:
                st.success(f"**Кассовых разрывов не обнаружено.** Минимальный остаток на счёте составит **{fmt(min_balance)}** — средств достаточно для закрытия всех выплат.")
            st.write(f"• Стартовый остаток: **{fmt(current_cash)}** | Плановые поступления: **{fmt(df_income['Сумма'].sum())}** | Прогноз расходов: **{fmt(active_smeta['Расход_прогноз'].sum())}**.")

        elif mode == "prices":
            if not anomalies.empty:
                st.warning(f"**Найдено {len(anomalies)} поз. с превышением сметных цен** на общую сумму перерасхода **{fmt(anomalies['Отклонение_тг'].sum())}**.")
                for _, a_row in anomalies.iterrows():
                    st.write(f"• **Неделя {int(a_row['Неделя'])} — {a_row['Наименование']}**: смета {fmt(a_row['План'])} → факт {fmt(a_row['Факт'])} (**+{a_row['Отклонение_%']}%**).")
            else:
                st.success("**Завышений цен не выявлено.** Все фактические затраты укладываются в утверждённые сметные расценки.")
            st.write(f"• Общая рентабельность проекта (маржа): **{margin_pct_val}%** (чистая прибыль **{fmt(net_profit_val)}**).")

        elif mode == "plan":
            st.info(
                f"**1. Риск ликвидности:** {'Кассовый разрыв на неделях ' + gap_weeks_str + ' (дефицит ' + fmt(abs(min_balance)) + ').' if not gap_rows.empty else 'Дефицита денежных средств нет, мин. остаток ' + fmt(min_balance) + '.'}\n\n"
                f"**2. Маржинальность сметы:** Доходы **{fmt(total_budget_income)}**, расходы **{fmt(total_exp_val)}**, чистая прибыль **{fmt(net_profit_val)} ({margin_pct_val}%)**.\n\n"
                f"**3. Приоритетные действия:**\n"
                f"- Проверить закупочные цены по позициям с отклонением выше сметы ({len(anomalies)} поз.).\n"
                f"- Синхронизировать авансовые платежи от заказчика с пиковыми неделями закупок материалов.\n"
                f"- Зафиксировать лимиты выплат в печатной ведомости № {doc_num}."
            )

        # Дополнительно подтягиваем живой комментарий Gemini API, если ключ задан
        api_key = st.secrets.get("GEMINI_API_KEY") or os.environ.get("GEMINI_API_KEY")
        if api_key:
            try:
                client = genai.Client(api_key=api_key)
                prompt = (
                    f"Кратко (3-4 предложения) прокомментируй как финансовый директор смету №{doc_num}: "
                    f"доходы {total_budget_income} тг, расходы {total_exp_val} тг, прибыль {net_profit_val} тг (маржа {margin_pct_val}%), "
                    f"кассовый разрыв: {gap_weeks_str}, мин. остаток {min_balance} тг."
                )
                resp = client.models.generate_content(
                    model="gemini-2.5-flash",
                    contents=prompt,
                    config=types.GenerateContentConfig(temperature=0.2)
                )
                st.caption(f"Комментарий AI-аналитика: {resp.text}")
            except Exception:
                pass

# =========================================================
# 4. 3 ВКЛАДКИ: БЛАНК ДЛЯ ПЕЧАТИ / РЕДАКТОР СМЕТЫ / ПЛАТЁЖНЫЙ КАЛЕНДАРЬ
# =========================================================
tab_blank, tab_edit, tab_cf = st.tabs([
    "Бланк сметы № 1-СМ (Печать)",
    "Редактор статей затрат",
    "Платёжный календарь (Прогноз)"
])

with tab_edit:
    st.caption("Редактируйте количество, цену за единицу и фактические оплаты прямо в таблице — бланк № 1-СМ и прибыль обновятся автоматически.")
    edited_df = st.data_editor(
        df_smeta[["Неделя", "Раздел", "Наименование", "Ед. изм.", "Кол-во", "Цена", "Факт"]],
        use_container_width=True,
        hide_index=True,
        num_rows="dynamic",
        column_config={
            "Неделя": st.column_config.NumberColumn("Нед.", min_value=1, max_value=52, step=1, width="small"),
            "Раздел": st.column_config.SelectboxColumn("Раздел", options=["Материалы", "Зарплата", "Техника", "Субподряд", "Налоги", "Инфраструктура", "Лицензии"], width="medium"),
            "Наименование": st.column_config.TextColumn("Наименование статьи затрат", width="large"),
            "Ед. изм.": st.column_config.TextColumn("Ед. изм.", width="small"),
            "Кол-во": st.column_config.NumberColumn("Кол-во", format="%.1f", step=1.0, width="small"),
            "Цена": st.column_config.NumberColumn("Цена, ₸", format="%.2f", step=10000.0),
            "Факт": st.column_config.NumberColumn("Факт оплат, ₸", format="%.2f", step=10000.0),
        }
    )

edited_clean = edited_df.dropna(subset=["Наименование"]).copy()
edited_clean["Ед. изм."] = edited_clean["Ед. изм."].fillna("компл.")
edited_clean["Кол-во"] = edited_clean["Кол-во"].fillna(1.0)
edited_clean["Цена"] = edited_clean["Цена"].fillna(0.0)

with tab_blank:
    blank_html, total_exp, net_profit, margin_pct = build_printable_html(
        doc_num=doc_num,
        project=project_name,
        doc_date=doc_date,
        customer=customer_name,
        executor=executor_name,
        df_items=edited_clean,
        total_income=total_budget_income
    )

    c_b1, c_b2, _ = st.columns([1.1, 1.4, 3])
    if c_b1.button("Распечатать бланк", use_container_width=True):
        components.html("<script>setTimeout(function(){ window.parent.print(); }, 250);</script>", height=0, width=0)

    full_standalone_html = (
        '<!DOCTYPE html><html lang="ru"><head><meta charset="utf-8">'
        '<title>Смета доходов и расходов</title></head>'
        '<body style="margin:24px; background:#fff;">'
        f'{blank_html}'
        '<script>window.onload = function(){ window.print(); };</script>'
        '</body></html>'
    )
    c_b2.download_button(
        label="Скачать бланк для печати (.html)",
        data=full_standalone_html.encode("utf-8"),
        file_name=f"Smeta_{doc_num}.html",
        mime="text/html",
        use_container_width=True
    )

    st.markdown(blank_html, unsafe_allow_html=True)

with tab_cf:
    if not gap_rows.empty:
        st.error(f"Прогнозируется кассовый разрыв на неделях {gap_weeks_str}. Максимальная нехватка составит {fmt(abs(min_balance))}.")
    else:
        st.success("Денежный поток сбалансирован: кассовых разрывов не ожидается.")

    colors = ["#DC2626" if val < 0 else "#047857" for val in cf["Остаток"]]
    fig_cf = go.Figure()
    fig_cf.add_trace(go.Bar(
        x=[f"Нед. {int(w)}" for w in cf["Неделя"]],
        y=cf["Остаток"],
        marker_color=colors,
        text=[f"{val:,.0f}".replace(",", " ") for val in cf["Остаток"]],
        textposition="outside",
        width=0.45
    ))
    fig_cf.add_hline(y=0, line_dash="dash", line_color="#94A3B8")
    fig_cf.update_layout(
        title="Прогноз остатка денежных средств по неделям (₸)",
        yaxis_title="",
        height=350,
        margin=dict(t=45, b=15, l=15, r=15)
    )
    st.plotly_chart(fig_cf, use_container_width=True, config={"displayModeBar": False})

conn.execute(
    "INSERT INTO runs (project_name, initial_cash, min_cash, gap_weeks) VALUES (?, ?, ?, ?)",
    (project_name, float(current_cash), float(min_balance), gap_weeks_str)
)
conn.commit()
