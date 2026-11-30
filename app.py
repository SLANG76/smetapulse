import io
import os
import sqlite3
import pandas as pd
import numpy as np
import plotly.graph_objects as go
import plotly.express as px
import streamlit as st
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.naive_bayes import MultinomialNB
from sklearn.ensemble import IsolationForest
import statsmodels.api as sm
from google import genai
from google.genai import types

# --- НАСТРОЙКА СТРАНИЦЫ ---
st.set_page_config(
    page_title="СметаПульс | Контроль финансов стройки",
    layout="wide",
    initial_sidebar_state="expanded"
)

# --- СТИЛИ В СТИЛЕ СТРОИТЕЛЬНОГО ФИНТЕХА ---
st.markdown("""
<style>
    .block-container { padding-top: 1.5rem; padding-bottom: 2rem; }
    [data-testid="stMetric"] {
        background-color: #f8fafc;
        border: 1px solid #e2e8f0;
        padding: 14px 18px;
        border-radius: 10px;
    }
    [data-testid="stMetricLabel"] { font-size: 0.85rem; color: #475569; font-weight: 600; }
    [data-testid="stMetricValue"] { font-size: 1.45rem; color: #0f172a; font-weight: 700; }
    .alert-box-danger {
        background-color: #fef2f2;
        border-left: 4px solid #dc2626;
        padding: 14px 18px;
        border-radius: 6px;
        color: #7f1d1d;
        margin-bottom: 1rem;
    }
    .alert-box-success {
        background-color: #f0fdf4;
        border-left: 4px solid #16a34a;
        padding: 14px 18px;
        border-radius: 6px;
        color: #14532d;
        margin-bottom: 1rem;
    }
    .ai-card {
        background-color: #f8fafc;
        border: 1px solid #cbd5e1;
        border-radius: 10px;
        padding: 20px;
        line-height: 1.6;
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

# --- ДЕМО-ШАБЛОН EXCEL ---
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
        [1, 2500000],
        [2, 0],
        [3, 1500000],
        [4, 0],
        [5, 0],
        [6, 3200000],
        [7, 0],
        [8, 2500000],
    ]
    df_income = pd.DataFrame(income_data, columns=["Неделя", "Сумма"])

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_smeta.to_excel(writer, sheet_name="Смета", index=False)
        df_income.to_excel(writer, sheet_name="Поступления", index=False)
    return output.getvalue()

# --- ИИ-КЛАССИФИКАТОР СТАТЕЙ ---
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

# --- БОКОВАЯ ПАНЕЛЬ ---
with st.sidebar:
    st.markdown("### СметаПульс")
    st.caption("Финансовый контроль объектов")
    st.divider()

    st.markdown("**Шаг 1. Файл объекта**")
    use_demo = st.toggle("Использовать демо-смету", value=True)
    uploaded_file = st.file_uploader("Загрузить свой Excel (.xlsx)", type=["xlsx"])
    st.download_button(
        label="Скачать шаблон Excel",
        data=create_demo_excel(),
        file_name="shablon_smeta.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )

    st.divider()
    st.markdown("**Шаг 2. Остаток денег**")
    current_cash = st.number_input(
        "На счёте сегодня (₸)",
        value=1500000,
        step=100000,
        help="Укажите свободные деньги по объекту на начало 1-й недели"
    )

    st.divider()
    st.caption("Команда 4EVER • РПЗС 25-2")

# --- ЗАГОЛОВОК ---
st.markdown("## Контроль денежного потока объекта")
st.caption("Автоматический прогноз кассовых разрывов и поиск перерасхода по смете")

excel_source = None
if uploaded_file is not None:
    excel_source = uploaded_file
elif use_demo:
    excel_source = io.BytesIO(create_demo_excel())

if excel_source is None:
    st.info("Загрузите Excel-файл в меню слева или включите переключатель «Использовать демо-смету».")
    st.stop()

# --- РАСЧЁТЫ ---
df_smeta = pd.read_excel(excel_source, sheet_name="Смета")
df_income = pd.read_excel(excel_source, sheet_name="Поступления")

df_smeta = classify_expenses(df_smeta)
df_smeta["Отклонение_тг"] = np.where(df_smeta["Факт"] > 0, df_smeta["Факт"] - df_smeta["План"], 0)
df_smeta["Отклонение_%"] = np.where(df_smeta["Факт"] > 0, (df_smeta["Отклонение_тг"] / df_smeta["План"] * 100).round(1), 0)

# Прогноз денежного потока
df_smeta["Расход_прогноз"] = np.where(df_smeta["Факт"] > 0, df_smeta["Факт"], df_smeta["План"])
weekly_exp = df_smeta.groupby("Неделя")["Расход_прогноз"].sum().reset_index()
cf = pd.merge(df_income, weekly_exp, on="Неделя", how="outer").fillna(0).sort_values("Неделя")

X_reg = sm.add_constant(cf["Неделя"])
model_ols = sm.OLS(cf["Расход_прогноз"], X_reg).fit()
cf["Тренд_расходов"] = model_ols.predict(X_reg).round(0)

balances = []
bal = current_cash
for _, row in cf.iterrows():
    bal = bal + row["Сумма"] - row["Расход_прогноз"]
    balances.append(bal)
cf["Остаток"] = balances

gap_rows = cf[cf["Остаток"] < 0]
gap_weeks_str = ", ".join(gap_rows["Неделя"].astype(int).astype(str)) if not gap_rows.empty else "Нет"
min_balance = cf["Остаток"].min()

# Поиск аномалий
fact_only = df_smeta[df_smeta["Факт"] > 0].copy()
if len(fact_only) >= 3:
    iso = IsolationForest(contamination=0.25, random_state=42)
    fact_only["Аномалия_код"] = iso.fit_predict(fact_only[["Отклонение_%"]])
    anomalies = fact_only[(fact_only["Аномалия_код"] == -1) & (fact_only["Отклонение_%"] > 10)]
else:
    anomalies = fact_only[fact_only["Отклонение_%"] > 15]

# Сохранение в SQLite
conn.execute(
    "INSERT INTO runs (initial_cash, min_cash, gap_weeks) VALUES (?, ?, ?)",
    (float(current_cash), float(min_balance), gap_weeks_str)
)
conn.commit()

# --- ВЕРХНЯЯ ПАНЕЛЬ МЕТРИК (KPI) ---
m1, m2, m3, m4 = st.columns(4)
m1.metric("Текущий остаток", f"{current_cash:,.0f} ₸".replace(",", " "))
m2.metric(
    "Минимальный остаток",
    f"{min_balance:,.0f} ₸".replace(",", " "),
    delta="Кассовый разрыв" if min_balance < 0 else "Без дефицита",
    delta_color="inverse" if min_balance < 0 else "normal"
)
m3.metric("Недели нехватки денег", gap_weeks_str if gap_weeks_str != "Нет" else "Не ожидаются")
m4.metric("Завышения цен (аномалии)", f"{len(anomalies)} поз.")

st.write("")

# --- ВКЛАДКИ ---
tab1, tab2, tab3 = st.tabs([
    "1. Платёжный календарь (Прогноз)",
    "2. Смета и поиск аномалий",
    "3. Советы ИИ-аналитика"
])

# === ВКЛАДКА 1: ДЕНЕЖНЫЙ ПОТОК ===
with tab1:
    if not gap_rows.empty:
        st.markdown(
            f'<div class="alert-box-danger"><b>Риск кассового разрыва:</b> на неделях <b>{gap_weeks_str}</b> не хватит средств для оплаты счетов. Максимальная нехватка составит <b>{abs(min_balance):,.0f} ₸</b>.</div>'.replace(",", " "),
            unsafe_allow_html=True
        )
    else:
        st.markdown(
            '<div class="alert-box-success"><b>Денежный поток стабилен:</b> на ближайшие 8 недель средств достаточно для покрытия всех плановых расходов.</div>',
            unsafe_allow_html=True
        )

    colors = ["#dc2626" if val < 0 else "#1e3a8a" for val in cf["Остаток"]]
    fig_cf = go.Figure()
    fig_cf.add_trace(go.Bar(
        x=[f"Неделя {int(w)}" for w in cf["Неделя"]],
        y=cf["Остаток"],
        marker_color=colors,
        text=[f"{val:,.0f}".replace(",", " ") for val in cf["Остаток"]],
        textposition="outside",
        name="Остаток на конец недели"
    ))
    fig_cf.add_hline(y=0, line_dash="dash", line_color="#64748b")
    fig_cf.update_layout(
        title="Прогноз остатка денег на счёте по неделям (₸)",
        yaxis_title="Сумма (₸)",
        plot_bgcolor="white",
        height=400,
        margin=dict(t=50, b=20)
    )
    st.plotly_chart(fig_cf, use_container_width=True)

    st.markdown("**Детализация по неделям**")
    cf_display = cf[["Неделя", "Сумма", "Расход_прогноз", "Остаток"]].copy()
    cf_display.columns = ["Неделя", "Поступления от заказчика (₸)", "Расходы по объекту (₸)", "Остаток на конец недели (₸)"]
    st.dataframe(cf_display, use_container_width=True, hide_index=True)

# === ВКЛАДКА 2: СМЕТА И АНОМАЛИИ ===
with tab2:
    col_left, col_right = st.columns([1.1, 1])

    with col_left:
        st.markdown("**Завышенные цены и перерасход (ИИ-поиск аномалий)**")
        if not anomalies.empty:
            anom_disp = anomalies[["Неделя", "Категория", "Наименование", "План", "Факт", "Отклонение_%"]].copy()
            anom_disp.columns = ["Нед.", "Статья", "Позиция", "План (₸)", "Факт (₸)", "Перерасход (%)"]
            st.dataframe(anom_disp, use_container_width=True, hide_index=True)
        else:
            st.success("Подозрительных отклонений от сметных цен не обнаружено.")

    with col_right:
        st.markdown("**Структура затрат по строительным статьям**")
        cat_summary = df_smeta.groupby("Категория")[["План", "Факт"]].sum().reset_index()
        fig_cat = px.bar(
            cat_summary,
            x="Категория",
            y=["План", "Факт"],
            barmode="group",
            color_discrete_sequence=["#94a3b8", "#1e3a8a"]
        )
        fig_cat.update_layout(
            plot_bgcolor="white",
            yaxis_title="Сумма (₸)",
            xaxis_title="",
            height=300,
            margin=dict(t=20, b=20),
            legend_title=""
        )
        st.plotly_chart(fig_cat, use_container_width=True)

    st.divider()
    st.markdown("**Полная таблица сметы с автоматической классификацией**")
    smeta_disp = df_smeta[["Неделя", "Категория", "Наименование", "План", "Факт", "Отклонение_тг", "Отклонение_%"]].copy()
    smeta_disp.columns = ["Нед.", "Статья расходов", "Наименование", "План (₸)", "Факт (₸)", "Отклонение (₸)", "Отклонение (%)"]
    st.dataframe(smeta_disp, use_container_width=True, hide_index=True)

# === ВКЛАДКА 3: СОВЕТЫ ИИ ===
with tab3:
    st.markdown("**Управленческие рекомендации на основе расчётов**")
    st.caption("Языковая модель Gemini Flash анализирует прогноз и аномалии, чтобы подсказать конкретные шаги.")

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

            with st.spinner("Анализируем цифры и готовим рекомендации..."):
                client = genai.Client(api_key=api_key)
                response = client.models.generate_content(
                    model="gemini-2.5-flash",
                    contents=prompt,
                    config=types.GenerateContentConfig(temperature=0.2)
                )
                st.markdown(f'<div class="ai-card">{response.text}</div>', unsafe_allow_html=True)
