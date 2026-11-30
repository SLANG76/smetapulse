import io
import os
import sqlite3
import pandas as pd
import numpy as np
import plotly.graph_objects as go
import plotly.express as px
import streamlit as st
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.naive_bayes import MultinomialNB
from sklearn.ensemble import IsolationForest
import statsmodels.api as sm
from google import genai
from google.genai import types

# --- НАСТРОЙКА СТРАНИЦЫ (НА ВСЮ ШИРИНУ ЭКРАНА) ---
st.set_page_config(
    page_title="СметаПульс — Финансы строительного объекта",
    layout="wide",
    initial_sidebar_state="expanded"
)

# --- ЧИСТЫЙ АДАПТИВНЫЙ CSS С БОКОВЫМИ ОТСТУПАМИ И КОНТРАСТНЫМ ТЕКСТОМ ---
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

:root {
    color-scheme: light !important;
}

html, body, .stApp, [data-testid="stAppViewContainer"] {
    background-color: #f8fafc !important;
    color: #0f172a !important;
    font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif !important;
}

/* Боковая панель */
[data-testid="stSidebar"] {
    background-color: #ffffff !important;
    border-right: 1px solid #e2e8f0 !important;
}

/* Контрастный тёмный текст везде (защита от тёмной темы браузера) */
.stApp p, .stApp span, .stApp label, .stApp div,
[data-testid="stSidebar"] p,
[data-testid="stSidebar"] span,
[data-testid="stSidebar"] label,
[data-testid="stWidgetLabel"] p {
    color: #0f172a !important;
}

/* Комфортные боковые отступы на ПК */
.block-container {
    padding-top: 2rem !important;
    padding-bottom: 3rem !important;
    padding-left: 3rem !important;
    padding-right: 3rem !important;
    max-width: 100% !important;
}

/* Карточки метрик */
[data-testid="stMetric"] {
    background-color: #ffffff !important;
    border: 1px solid #e2e8f0 !important;
    border-radius: 12px !important;
    padding: 16px 20px !important;
    box-shadow: 0 1px 3px rgba(15, 23, 42, 0.03) !important;
}
[data-testid="stMetricLabel"] p {
    font-size: 0.84rem !important;
    color: #64748b !important;
    font-weight: 500 !important;
}
[data-testid="stMetricValue"] div {
    font-size: 1.5rem !important;
    color: #0f172a !important;
    font-weight: 700 !important;
}

/* Поля ввода */
[data-testid="stFileUploader"] section {
    background-color: #f8fafc !important;
    border: 1px dashed #cbd5e1 !important;
    border-radius: 10px !important;
}
[data-testid="stNumberInput"] input {
    background-color: #ffffff !important;
    color: #0f172a !important;
    border: 1px solid #cbd5e1 !important;
}

/* Кнопки */
.stButton > button[kind="primary"] {
    background-color: #0f172a !important;
    color: #ffffff !important;
    border: none !important;
    border-radius: 8px !important;
    padding: 0.55rem 1.3rem !important;
    font-weight: 600 !important;
}
.stButton > button[kind="primary"] p,
.stButton > button[kind="primary"] span {
    color: #ffffff !important;
}
.stButton > button[kind="primary"]:hover {
    background-color: #1e293b !important;
}
.stDownloadButton > button {
    background-color: #ffffff !important;
    color: #0f172a !important;
    border: 1px solid #cbd5e1 !important;
    border-radius: 8px !important;
    font-weight: 500 !important;
}

/* Адаптивность для планшетов и телефонов */
@media (max-width: 992px) {
    .block-container {
        padding-left: 1.5rem !important;
        padding-right: 1.5rem !important;
    }
}
@media (max-width: 600px) {
    .block-container {
        padding-top: 1.2rem !important;
        padding-left: 0.9rem !important;
        padding-right: 0.9rem !important;
    }
    [data-testid="stMetricValue"] div {
        font-size: 1.25rem !important;
    }
}
</style>
""", unsafe_allow_html=True)

# --- БАЗА ДАННЫХ SQLITE ---
conn = sqlite3.connect("smetapuls.db", check_same_thread=False)
conn.execute("""
CREATE TABLE IF NOT EXISTS runs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    initial_cash REAL,
    min_cash REAL,
    gap_weeks TEXT
)
""")
conn.commit()

# --- СОЗДАНИЕ ОФОРМЛЕННОГО ШАБЛОНА EXCEL ---
def create_demo_excel():
    smeta_data = [
        [1, "Бетон М300 для фундамента", 1200000, 1250000],
        [1, "Зарплата бригады монолитчиков", 600000, 600000],
        [2, "Арматура А500С 12мм", 950000, 1480000],
        [2, "Аренда автокрана 25т", 300000, 310000],
        [3, "Кирпич облицовочный", 1100000, 1100000],
        [3, "Субподряд: электромонтаж", 750000, 750000],
        [4, "Кровельные материалы и утеплитель", 1600000, 2350000],
        [4, "Зарплата прораба и рабочих", 650000, 650000],
        [5, "Окна ПВХ и витражи", 1400000, 0],
        [5, "Аренда экскаватора-погрузчика", 280000, 0],
        [6, "Субподряд: сантехника и отопление", 900000, 0],
        [6, "Сухие строительные смеси", 550000, 0],
        [7, "Зарплата отделочников", 700000, 0],
        [8, "Благоустройство и вывоз мусора", 400000, 0],
    ]
    df_smeta = pd.DataFrame(smeta_data, columns=["Неделя", "Наименование", "План", "Факт"])

    income_data = [
        [1, 2500000, "Аванс от заказчика по договору подряда (30%)"],
        [2, 0, "Оплата не запланирована"],
        [3, 1500000, "Промежуточный платёж за нулевой цикл и фундамент"],
        [4, 0, "Ожидание подписания актов КС-2 / КС-3"],
        [5, 0, "Ожидание подписания актов КС-2 / КС-3"],
        [6, 3200000, "Оплата по закрытому акту выполненных работ (этап 2)"],
        [7, 0, "Оплата не запланирована"],
        [8, 2500000, "Финальный расчёт при сдаче объекта"],
    ]
    df_income = pd.DataFrame(income_data, columns=["Неделя", "Сумма", "Основание платежа"])

    df_guide = pd.DataFrame([
        ["Лист 1: Смета", "Неделя, Наименование, План, Факт", "Укажите неделю (1–8), название работы или материала, плановую и фактическую суммы в тенге. Если неделя ещё в будущем, ставьте 0."],
        ["Лист 2: Поступления", "Неделя, Сумма", "Укажите неделю (1–8) и ожидаемый платёж от заказчика в тенге. Если оплаты нет, ставьте 0."],
        ["Правило", "Не переименовывайте листы и шапки", "ИИ автоматически определяет категорию расходов (материалы, зарплата, техника, субподряд) по тексту в колонке «Наименование»."]
    ], columns=["Раздел", "Обязательные поля", "Инструкция по заполнению"])

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_smeta.to_excel(writer, sheet_name="Смета", index=False)
        df_income.to_excel(writer, sheet_name="Поступления", index=False)
        df_guide.to_excel(writer, sheet_name="Инструкция", index=False)

        wb = writer.book
        navy_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
        zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
        total_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        total_font = Font(name="Calibri", size=11, bold=True, color="0F172A")
        thin = Side(border_style="thin", color="CBD5E1")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        ws1 = wb["Смета"]
        ws1.row_dimensions[1].height = 26
        for c in range(1, 5):
            cell = ws1.cell(row=1, column=c)
            cell.fill = navy_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border
        for r in range(2, len(df_smeta) + 2):
            ws1.row_dimensions[r].height = 20
            for c in range(1, 5):
                cell = ws1.cell(row=r, column=c)
                cell.border = border
                if r % 2 == 1:
                    cell.fill = zebra_fill
                if c == 1:
                    cell.alignment = Alignment(horizontal="center")
                elif c in (3, 4):
                    cell.number_format = '#,##0 "₸"'
        tot1 = len(df_smeta) + 2
        ws1.cell(row=tot1, column=2, value="ИТОГО ПО СМЕТЕ")
        ws1.cell(row=tot1, column=3, value=f"=SUM(C2:C{tot1-1})")
        ws1.cell(row=tot1, column=4, value=f"=SUM(D2:D{tot1-1})")
        for c in range(1, 5):
            cell = ws1.cell(row=tot1, column=c)
            cell.fill = total_fill
            cell.font = total_font
            cell.border = border
            if c in (3, 4):
                cell.number_format = '#,##0 "₸"'
        for i, w in enumerate([12, 42, 18, 18], start=1):
            ws1.column_dimensions[get_column_letter(i)].width = w

        ws2 = wb["Поступления"]
        ws2.row_dimensions[1].height = 26
        for c in range(1, 4):
            cell = ws2.cell(row=1, column=c)
            cell.fill = navy_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border
        for r in range(2, len(df_income) + 2):
            ws2.row_dimensions[r].height = 20
            for c in range(1, 4):
                cell = ws2.cell(row=r, column=c)
                cell.border = border
                if r % 2 == 1:
                    cell.fill = zebra_fill
                if c == 1:
                    cell.alignment = Alignment(horizontal="center")
                elif c == 2:
                    cell.number_format = '#,##0 "₸"'
        tot2 = len(df_income) + 2
        ws2.cell(row=tot2, column=3, value="ИТОГО ПОСТУПЛЕНИЙ")
        ws2.cell(row=tot2, column=2, value=f"=SUM(B2:B{tot2-1})")
        for c in range(1, 4):
            cell = ws2.cell(row=tot2, column=c)
            cell.fill = total_fill
            cell.font = total_font
            cell.border = border
            if c == 2:
                cell.number_format = '#,##0 "₸"'
        for i, w in enumerate([12, 20, 48], start=1):
            ws2.column_dimensions[get_column_letter(i)].width = w

        ws3 = wb["Инструкция"]
        ws3.row_dimensions[1].height = 26
        for c in range(1, 4):
            cell = ws3.cell(row=1, column=c)
            cell.fill = navy_fill
            cell.font = header_font
            cell.border = border
        for r in range(2, 5):
            ws3.row_dimensions[r].height = 48
            for c in range(1, 4):
                cell = ws3.cell(row=r, column=c)
                cell.border = border
                cell.alignment = Alignment(wrap_text=True, vertical="center")
        for i, w in enumerate([22, 32, 65], start=1):
            ws3.column_dimensions[get_column_letter(i)].width = w

    return output.getvalue()

# --- ИИ-КЛАССИФИКАЦИЯ ---
def classify_expenses(df):
    train_texts = [
        "бетон цемент кирпич арматура смеси окна утеплитель трубы кабель кровля",
        "зарплата аванс премия рабочие бригада прораб отделочники",
        "аренда автокран экскаватор погрузчик самосвал техника",
        "субподряд электромонтаж сантехника вентиляция монтаж подрядчик"
    ]
    train_labels = ["Материалы", "Зарплата", "Техника", "Субподряд"]
    vec = TfidfVectorizer()
    X_train = vec.fit_transform(train_texts)
    clf = MultinomialNB().fit(X_train, train_labels)
    df["Категория"] = clf.predict(vec.transform(df["Наименование"].astype(str)))
    return df

# =========================================================
# БОКОВАЯ ПАНЕЛЬ УПРАВЛЕНИЯ (УДОБНАЯ НА ПК И СВОРАЧИВАЕМАЯ НА ТЕЛЕФОНЕ)
# =========================================================
with st.sidebar:
    st.subheader("СметаПульс")
    st.write("Контроль денежного потока строительного объекта")
    st.divider()

    st.markdown("**1. Файл сметы (.xlsx)**")
    use_demo = st.checkbox("Использовать демо-смету", value=True)
    uploaded_file = st.file_uploader("Загрузить свой файл", type=["xlsx"])
    st.download_button(
        label="Скачать шаблон Excel",
        data=create_demo_excel(),
        file_name="SmetaPuls_Shablon.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )

    st.divider()
    st.markdown("**2. Денежные средства**")
    current_cash = st.number_input(
        "Остаток на счёте сегодня (₸)",
        value=1500000,
        step=100000
    )

    st.divider()
    st.write("Команда 4EVER • РПЗС 25-2")

# =========================================================
# ОСНОВНАЯ РАБОЧАЯ ОБЛАСТЬ (НА ВСЮ ШИРИНУ С БОКОВЫМИ ОТСТУПАМИ)
# =========================================================
st.title("Финансовый контроль объекта")
st.write("Прогноз кассовых разрывов на 8 недель, структура затрат и проверка завышения цен")

excel_source = uploaded_file if uploaded_file is not None else (io.BytesIO(create_demo_excel()) if use_demo else None)

if excel_source is None:
    st.info("Загрузите Excel-файл в меню слева или включите галочку «Использовать демо-смету».")
    st.stop()

# --- РАСЧЁТЫ ---
df_smeta = pd.read_excel(excel_source, sheet_name="Смета").dropna(subset=["Неделя"]).copy()
df_income = pd.read_excel(excel_source, sheet_name="Поступления").dropna(subset=["Неделя"]).copy()
df_smeta["Неделя"] = df_smeta["Неделя"].astype(int)
df_income["Неделя"] = df_income["Неделя"].astype(int)

df_smeta = classify_expenses(df_smeta)
df_smeta["Отклонение_тг"] = np.where(df_smeta["Факт"] > 0, df_smeta["Факт"] - df_smeta["План"], 0)
df_smeta["Отклонение_%"] = np.where(df_smeta["Факт"] > 0, (df_smeta["Отклонение_тг"] / df_smeta["План"] * 100).round(1), 0)

df_smeta["Расход_прогноз"] = np.where(df_smeta["Факт"] > 0, df_smeta["Факт"], df_smeta["План"])
weekly_exp = df_smeta.groupby("Неделя")["Расход_прогноз"].sum().reset_index()
cf = pd.merge(df_income[["Неделя", "Сумма"]], weekly_exp, on="Неделя", how="outer").fillna(0).sort_values("Неделя")

X_reg = sm.add_constant(cf["Неделя"])
cf["Тренд_расходов"] = sm.OLS(cf["Расход_прогноз"], X_reg).fit().predict(X_reg).round(0)

balances = []
bal = current_cash
for _, row in cf.iterrows():
    bal = bal + row["Сумма"] - row["Расход_прогноз"]
    balances.append(bal)
cf["Остаток"] = balances

gap_rows = cf[cf["Остаток"] < 0]
gap_weeks_str = ", ".join(gap_rows["Неделя"].astype(int).astype(str)) if not gap_rows.empty else "Нет"
min_balance = cf["Остаток"].min()
total_plan = df_smeta["План"].sum()

fact_only = df_smeta[df_smeta["Факт"] > 0].copy()
if len(fact_only) >= 3:
    iso = IsolationForest(contamination=0.25, random_state=42)
    fact_only["Аномалия_код"] = iso.fit_predict(fact_only[["Отклонение_%"]])
    anomalies = fact_only[(fact_only["Аномалия_код"] == -1) & (fact_only["Отклонение_%"] > 10)]
else:
    anomalies = fact_only[fact_only["Отклонение_%"] > 15]

conn.execute("INSERT INTO runs (initial_cash, min_cash, gap_weeks) VALUES (?, ?, ?)",
             (float(current_cash), float(min_balance), gap_weeks_str))
conn.commit()

# --- ВЕРХНЯЯ СТРОКА KPI ---
def fmt(num):
    return f"{num:,.0f} ₸".replace(",", " ")

m1, m2, m3, m4 = st.columns(4)
m1.metric("Бюджет сметы", fmt(total_plan))
m2.metric(
    "Мин. остаток (прогноз)",
    fmt(min_balance),
    delta=f"Разрыв: {gap_weeks_str} нед." if min_balance < 0 else "Без дефицита",
    delta_color="inverse" if min_balance < 0 else "normal"
)
m3.metric("Перерасход по факту", fmt(anomalies["Отклонение_тг"].sum() if not anomalies.empty else 0))
m4.metric("На счёте сегодня", fmt(current_cash))

st.write("")

# --- 3 ВКЛАДКИ ---
tab1, tab2, tab3 = st.tabs([
    "Платёжный календарь (Прогноз)",
    "Смета и поиск перерасхода",
    "Рекомендации ИИ-аналитика"
])

# ВКЛАДКА 1
with tab1:
    if not gap_rows.empty:
        st.error(f"Внимание: на неделях {gap_weeks_str} прогнозируется кассовый разрыв. Нехватка средств составит до {fmt(abs(min_balance))}.")
    else:
        st.success("Кассовых разрывов на ближайшие 8 недель не ожидается.")

    colors = ["#dc2626" if val < 0 else "#1e3a8a" for val in cf["Остаток"]]
    fig_cf = go.Figure()
    fig_cf.add_trace(go.Bar(
        x=[f"Неделя {int(w)}" for w in cf["Неделя"]],
        y=cf["Остаток"],
        marker_color=colors,
        text=[f"{val:,.0f}".replace(",", " ") for val in cf["Остаток"]],
        textposition="outside"
    ))
    fig_cf.add_hline(y=0, line_dash="dash", line_color="#64748b")
    fig_cf.update_layout(
        title="Прогноз остатка денег на счёте по неделям (₸)",
        yaxis_title="Сумма (₸)",
        plot_bgcolor="#ffffff",
        paper_bgcolor="#ffffff",
        font=dict(color="#0f172a"),
        height=400,
        margin=dict(t=50, b=20, l=20, r=20)
    )
    st.plotly_chart(fig_cf, use_container_width=True, config={"displayModeBar": False})

    st.subheader("Детализация движения денег по неделям")
    cf_display = cf[["Неделя", "Сумма", "Расход_прогноз", "Остаток"]].copy()
    cf_display.columns = ["Неделя", "Поступления от заказчика (₸)", "Расходы по объекту (₸)", "Остаток на конец недели (₸)"]
    st.dataframe(cf_display, use_container_width=True, hide_index=True)

# ВКЛАДКА 2
with tab2:
    col_l, col_r = st.columns([1.15, 1])

    with col_l:
        st.subheader("Найденные завышения цен (Isolation Forest)")
        if not anomalies.empty:
            anom_disp = anomalies[["Неделя", "Категория", "Наименование", "План", "Факт", "Отклонение_%"]].copy()
            anom_disp.columns = ["Нед.", "Статья", "Наименование", "План (₸)", "Факт (₸)", "Превышение (%)"]
            st.dataframe(anom_disp, use_container_width=True, hide_index=True)
        else:
            st.success("Подозрительных отклонений от сметных цен не выявлено.")

    with col_r:
        st.subheader("Структура затрат по категориям")
        cat_summary = df_smeta.groupby("Категория")[["План", "Факт"]].sum().reset_index()
        fig_cat = px.bar(
            cat_summary,
            x="Категория",
            y=["План", "Факт"],
            barmode="group",
            color_discrete_sequence=["#94a3b8", "#1e3a8a"]
        )
        fig_cat.update_layout(
            plot_bgcolor="#ffffff",
            paper_bgcolor="#ffffff",
            font=dict(color="#0f172a"),
            yaxis_title="Сумма (₸)",
            xaxis_title="",
            height=300,
            margin=dict(t=20, b=20, l=10, r=10),
            legend_title=""
        )
        st.plotly_chart(fig_cat, use_container_width=True, config={"displayModeBar": False})

    st.divider()
    st.subheader("Полная таблица сметы")
    smeta_disp = df_smeta[["Неделя", "Категория", "Наименование", "План", "Факт", "Отклонение_тг", "Отклонение_%"]].copy()
    smeta_disp.columns = ["Нед.", "Категория", "Наименование", "План (₸)", "Факт (₸)", "Отклонение (₸)", "Отклонение (%)"]
    st.dataframe(smeta_disp, use_container_width=True, hide_index=True)

# ВКЛАДКА 3
with tab3:
    st.subheader("Управленческие рекомендации ИИ-аналитика")
    st.write("Модель Gemini Flash анализирует расчёты и формирует конкретные шаги по устранению кассового разрыва.")

    if st.button("Сформировать план действий", type="primary"):
        api_key = st.secrets.get("GEMINI_API_KEY") or os.environ.get("GEMINI_API_KEY")
        if not api_key:
            st.error("API-ключ не найден. Добавьте GEMINI_API_KEY в настройки Secrets в Streamlit Cloud.")
        else:
            summary_text = f"""
Текущий остаток: {current_cash} тг.
Прогноз по неделям:\n{cf[['Неделя', 'Сумма', 'Расход_прогноз', 'Остаток']].to_string(index=False)}
Расходы по категориям:\n{cat_summary.to_string(index=False)}
Найденные аномалии:\n{anomalies[['Неделя', 'Наименование', 'План', 'Факт', 'Отклонение_%']].to_string(index=False) if not anomalies.empty else 'Нет'}
"""
            prompt = f"""Роль: ты финансовый аналитик строительной подрядной организации. Читатель — руководитель проекта или финдиректор, не специалист по ИИ.
Данные: результаты расчётов системы в виде таблицы:
{summary_text}

Задача:
1) скажи, есть ли риск кассового разрыва, в какие недели и на какую сумму;
2) назови 1–3 главные причины;
3) предложи до 5 действий по приоритету (например, перенести закупку, договориться с поставщиком об отсрочке, ускорить подписание акта), для каждого укажи неделю и сумму;
4) перечисли аномалии, которые стоит проверить.

Правила: используй только цифры из данных, ничего не придумывай и не пересчитывай; если данных не хватает, так и напиши; если разрывов нет, скажи об этом и назови неделю с минимальным остатком; пиши простыми словами, до 200 слов; формат ответа: «Риск», «Причины», «Что делать», «Проверить». Перед ответом сверь каждую цифру с данными."""

            with st.spinner("Анализируем смету и график платежей..."):
                client = genai.Client(api_key=api_key)
                response = client.models.generate_content(
                    model="gemini-2.5-flash",
                    contents=prompt,
                    config=types.GenerateContentConfig(temperature=0.2)
                )
                st.info(response.text)
