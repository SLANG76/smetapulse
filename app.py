import io
import os
import sqlite3
import pandas as pd
import numpy as np
import plotly.express as px
import streamlit as st
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.naive_bayes import MultinomialNB
from sklearn.ensemble import IsolationForest
import statsmodels.api as sm
from google import genai
from google.genai import types

st.set_page_config(page_title="СметаПульс", layout="wide")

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

# --- СОЗДАНИЕ ДЕМО-EXCEL ---
def create_demo_excel():
    smeta_data = [
        [1, "Бетон М300 для фундамента", 1200000, 1250000],
        [1, "Зарплата бригады монолитчиков", 600000, 600000],
        [2, "Арматура А500С 12мм", 950000, 1480000],  # Аномалия (завышена цена)
        [2, "Аренда автокрана 25т", 300000, 310000],
        [3, "Кирпич облицовочный", 1100000, 1100000],
        [3, "Субподряд: электромонтаж", 750000, 750000],
        [4, "Кровельные материалы и утеплитель", 1600000, 2350000],  # Аномалия + кассовый разрыв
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
        "бетон цемент кирпич арматура смеси окна утеплитель трубы кабель",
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

# --- ИНТЕРФЕЙС ---
st.title("🏗️ СметаПульс — ИИ-контроль денежного потока")
st.caption("Команда 4EVER | Группа РПЗС 25-2")

with st.sidebar:
    st.header("1. Вводные данные")
    st.download_button(
        label="📥 Скачать шаблон Excel",
        data=create_demo_excel(),
        file_name="demo_smeta.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    use_demo = st.checkbox("Загрузить демо-смету автоматически", value=True)
    uploaded_file = st.file_uploader("Или загрузите свой Excel (.xlsx)", type=["xlsx"])
    current_cash = st.number_input("Текущий остаток на счёте (₸)", value=1500000, step=100000)

excel_source = None
if uploaded_file is not None:
    excel_source = uploaded_file
elif use_demo:
    excel_source = io.BytesIO(create_demo_excel())

if excel_source is not None:
    df_smeta = pd.read_excel(excel_source, sheet_name="Смета")
    df_income = pd.read_excel(excel_source, sheet_name="Поступления")

    st.success(f"Файл прочитан: загружено {len(df_smeta)} строк сметы и {len(df_income)} недель поступлений.")

    # Классификация
    df_smeta = classify_expenses(df_smeta)
    df_smeta["Отклонение_тг"] = np.where(df_smeta["Факт"] > 0, df_smeta["Факт"] - df_smeta["План"], 0)
    df_smeta["Отклонение_%"] = np.where(df_smeta["Факт"] > 0, (df_smeta["Отклонение_тг"] / df_smeta["План"] * 100).round(1), 0)

    tab1, tab2, tab3, tab4 = st.tabs(["📊 План-Факт и Категории", "📉 Денежный поток (Прогноз)", "🚨 Аномалии цен", "🤖 Советы ИИ"])

    # ВКЛАДКА 1
    with tab1:
        st.subheader("Распределение расходов по строительным статьям (ИИ-классификация)")
        cat_summary = df_smeta.groupby("Категория")[["План", "Факт"]].sum().reset_index()
        col1, col2 = st.columns([1, 1])
        with col1:
            st.dataframe(cat_summary, use_container_width=True)
        with col2:
            fig_cat = px.bar(cat_summary, x="Категория", y=["План", "Факт"], barmode="group", title="План vs Факт по категориям (₸)")
            st.plotly_chart(fig_cat, use_container_width=True)
        st.dataframe(df_smeta, use_container_width=True)

    # ВКЛАДКА 2 (ПРОГНОЗ И КАССОВЫЙ РАЗРЫВ)
    with tab2:
        st.subheader("Прогноз остатка денег на 8 недель вперёд")
        df_smeta["Расход_прогноз"] = np.where(df_smeta["Факт"] > 0, df_smeta["Факт"], df_smeta["План"])
        weekly_exp = df_smeta.groupby("Неделя")["Расход_прогноз"].sum().reset_index()
        cf = pd.merge(df_income, weekly_exp, on="Неделя", how="outer").fillna(0).sort_values("Неделя")

        # Регрессия statsmodels для оценки тренда расходов
        X_reg = sm.add_constant(cf["Неделя"])
        model_ols = sm.OLS(cf["Расход_прогноз"], X_reg).fit()
        cf["Тренд_расходов"] = model_ols.predict(X_reg).round(0)

        balances = []
        bal = current_cash
        for _, row in cf.iterrows():
            bal = bal + row["Сумма"] - row["Расход_прогноз"]
            balances.append(bal)
        cf["Остаток_на_конец_недели"] = balances
        cf["Статус"] = np.where(cf["Остаток_на_конец_недели"] < 0, "Кассовый разрыв", "Норма")

        gap_rows = cf[cf["Остаток_на_конец_недели"] < 0]
        gap_weeks_str = ", ".join(gap_rows["Неделя"].astype(int).astype(str)) if not gap_rows.empty else "Нет"

        conn.execute("INSERT INTO runs (initial_cash, min_cash, gap_weeks) VALUES (?, ?, ?)",
                     (float(current_cash), float(cf["Остаток_на_конец_недели"].min()), gap_weeks_str))
        conn.commit()

        if not gap_rows.empty:
            st.error(f"⚠️ Внимание! Прогнозируется кассовый разрыв на неделях: {gap_weeks_str}. Минимальный остаток: {cf['Остаток_на_конец_недели'].min():,.0f} ₸")
        else:
            st.success("✅ Кассовых разрывов на горизонте 8 недель не обнаружено.")

        fig_cf = px.bar(
            cf, x="Неделя", y="Остаток_на_конец_недели", color="Статус",
            color_discrete_map={"Кассовый разрыв": "#EF553B", "Норма": "#00CC96"},
            title="Прогноз остатка денежных средств по неделям (₸)"
        )
        st.plotly_chart(fig_cf, use_container_width=True)
        st.dataframe(cf, use_container_width=True)

    # ВКЛАДКА 3 (АНОМАЛИИ)
    with tab3:
        st.subheader("Поиск аномалий и завышенных цен (Isolation Forest)")
        fact_only = df_smeta[df_smeta["Факт"] > 0].copy()
        if len(fact_only) >= 3:
            iso = IsolationForest(contamination=0.25, random_state=42)
            fact_only["Аномалия_код"] = iso.fit_predict(fact_only[["Отклонение_%"]])
            anomalies = fact_only[(fact_only["Аномалия_код"] == -1) & (fact_only["Отклонение_%"] > 10)]
        else:
            anomalies = fact_only[fact_only["Отклонение_%"] > 15]

        if not anomalies.empty:
            st.warning(f"Найдено подозрительных позиций: {len(anomalies)}")
            st.dataframe(anomalies[["Неделя", "Категория", "Наименование", "План", "Факт", "Отклонение_%"]], use_container_width=True)
        else:
            st.info("Существенных аномалий по ценам не выявлено.")

    # ВКЛАДКА 4 (СОВЕТЫ GEMINI)
    with tab4:
        st.subheader("Рекомендации финансового ИИ-аналитика")
        if st.button("✨ Сформировать советы (Gemini Flash)"):
            api_key = st.secrets.get("GEMINI_API_KEY") or os.environ.get("GEMINI_API_KEY")
            if not api_key:
                st.error("Не задан GEMINI_API_KEY в настройках Secrets!")
            else:
                summary_text = f"""
Текущий остаток: {current_cash} тг.
Прогноз по неделям:\n{cf[['Неделя', 'Сумма', 'Расход_прогноз', 'Остаток_на_конец_недели']].to_string(index=False)}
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

                with st.spinner("ИИ анализирует расчёты..."):
                    client = genai.Client(api_key=api_key)
                    response = client.models.generate_content(
                        model="gemini-2.5-flash",
                        contents=prompt,
                        config=types.GenerateContentConfig(temperature=0.2)
                    )
                    st.markdown(response.text)
