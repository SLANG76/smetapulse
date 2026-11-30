import io
import os
import sqlite3
from datetime import date
import pandas as pd
import numpy as np
import plotly.graph_objects as go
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
    page_title="СметаПульс — Калькулятор сметы и денежного потока",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# --- СТИЛИ ДЛЯ ПЕЧАТИ И АККУРАТНЫХ ОТСТУПОВ (БЕЗ ПЕРЕКРАСКИ СИСТЕМНЫХ ЦВЕТОВ) ---
st.markdown("""
<style>
.block-container {
    padding-top: 1.5rem;
    padding-bottom: 3rem;
    padding-left: 2rem;
    padding-right: 2rem;
    max-width: 1320px;
}
#MainMenu, footer, [data-testid="stDecoration"] {
    display: none;
}
@media (max-width: 768px) {
    .block-container {
        padding-left: 0.85rem;
        padding-right: 0.85rem;
        padding-top: 1rem;
    }
}
@media print {
    [data-testid="stSidebar"],
    .stButton,
    .stDownloadButton,
    [data-testid="stFileUploader"],
    [data-testid="stToolbar"],
    header {
        display: none !important;
    }
    .block-container {
        padding: 0 !important;
        max-width: 100% !important;
    }
}
</style>
""", unsafe_allow_html=True)

# --- БАЗА ДАННЫХ SQLITE ---
conn = sqlite3.connect("smetapuls.db", check_same_thread=False)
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

# --- СТАРТОВЫЕ ДАННЫЕ ---
def get_default_data():
    smeta_data = [
        [1, "Материалы", "Бетон М300 для фундамента", "м³", 25.0, 48000, 1200000, 1250000],
        [1, "Зарплата", "Зарплата бригады монолитчиков", "смена", 12.0, 50000, 600000, 600000],
        [2, "Материалы", "Арматура А500С 12мм", "т", 2.5, 380000, 950000, 1480000],
        [2, "Техника", "Аренда автокрана 25т", "маш.-час", 15.0, 20000, 300000, 310000],
        [3, "Материалы", "Кирпич облицовочный", "тыс. шт.", 11.0, 100000, 1100000, 1100000],
        [3, "Субподряд", "Электромонтажные работы (1 этап)", "компл.", 1.0, 750000, 750000, 750000],
        [4, "Материалы", "Кровельные материалы и утеплитель", "м²", 200.0, 8000, 1600000, 2350000],
        [4, "Зарплата", "Зарплата прораба и рабочих", "смена", 13.0, 50000, 650000, 650000],
        [5, "Материалы", "Окна ПВХ и витражи", "м²", 35.0, 40000, 1400000, 0],
        [5, "Техника", "Аренда экскаватора-погрузчика", "маш.-час", 14.0, 20000, 280000, 0],
        [6, "Субподряд", "Сантехника и отопление", "компл.", 1.0, 900000, 900000, 0],
        [6, "Материалы", "Сухие строительные смеси", "мешок", 220.0, 2500, 550000, 0],
        [7, "Зарплата", "Зарплата отделочников", "смена", 14.0, 50000, 700000, 0],
        [8, "Техника", "Благоустройство и вывоз мусора", "рейс", 10.0, 40000, 400000, 0],
    ]
    df_s = pd.DataFrame(
        smeta_data,
        columns=["Неделя", "Раздел", "Наименование", "Ед. изм.", "Кол-во", "Цена (₸)", "План", "Факт"]
    )
    income_data = [
        [1, 2500000, "Аванс от заказчика по договору (30%)"],
        [2, 0, "Оплата не запланирована"],
        [3, 1500000, "Промежуточный платёж за фундамент"],
        [4, 0, "Ожидание подписания КС-2 / КС-3"],
        [5, 0, "Ожидание подписания КС-2 / КС-3"],
        [6, 3200000, "Оплата по закрытому акту (этап 2)"],
        [7, 0, "Оплата не запланирована"],
        [8, 2500000, "Финальный расчёт при сдаче объекта"],
    ]
    df_i = pd.DataFrame(income_data, columns=["Неделя", "Сумма", "Основание платежа"])
    return df_s, df_i

def create_excel_bytes(df_s, df_i):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_s[["Неделя", "Наименование", "План", "Факт"]].to_excel(writer, sheet_name="Смета", index=False)
        df_i[["Неделя", "Сумма", "Основание платежа"]].to_excel(writer, sheet_name="Поступления", index=False)

        wb = writer.book
        hdr_fill = PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid")
        hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        thin = Side(border_style="thin", color="CBD5E1")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        for sheet, widths in [("Смета", [12, 42, 18, 18]), ("Поступления", [12, 20, 44])]:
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
        "зарплата аванс премия рабочие бригада прораб отделочники",
        "аренда автокран экскаватор погрузчик самосвал техника вывоз",
        "субподряд электромонтаж сантехника вентиляция монтаж подрядчик"
    ]
    train_labels = ["Материалы", "Зарплата", "Техника", "Субподряд"]
    vec = TfidfVectorizer()
    X_train = vec.fit_transform(train_texts)
    clf = MultinomialNB().fit(X_train, train_labels)
    df["Раздел"] = clf.predict(vec.transform(df["Наименование"].astype(str)))
    return df

# =========================================================
# 1. ВЕРХНЯЯ ПАНЕЛЬ ПРОДУКТА (КАК В SMETROOM)
# =========================================================
top_l, top_r1, top_r2, top_r3 = st.columns([2.6, 1, 1, 0.8])
with top_l:
    st.markdown("### СметаПульс")
    st.caption("Калькулятор сметы доходов и расходов с AI-контролем кассовых разрывов")

default_s, default_i = get_default_data()

with top_r1:
    st.write("")
    st.download_button(
        label="Скачать Excel",
        data=create_excel_bytes(default_s, default_i),
        file_name="SmetaPuls_Smeta.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )

with top_r2:
    st.write("")
    if st.button("Сбросить данные", use_container_width=True):
        st.session_state.pop("uploaded_cache", None)
        st.rerun()

with top_r3:
    st.write("")
    if st.button("Печать", use_container_width=True):
        components.html("<script>window.parent.print();</script>", height=0, width=0)

st.divider()

# =========================================================
# 2. БЛОК AI-СМЕТЧИКА И ЗАГРУЗКИ ФАЙЛА (КАК В SMETROOM)
# =========================================================
col_ai, col_obj = st.columns([1.4, 1])

with col_ai:
    with st.container(border=True):
        st.markdown("**AI-аналитик сметы** · `Готов к работе`")
        st.caption("Загрузите ведомость (.xlsx) или используйте загруженный объект. AI классифицирует затраты, проверит цены и предупредит о нехватке денег.")

        uploaded_file = st.file_uploader(
            "Загрузить файл Excel (.xlsx)",
            type=["xlsx"],
            label_visibility="collapsed"
        )

        q1, q2, q3 = st.columns(3)
        ai_trigger = None
        if q1.button("Проверить кассовый разрыв", type="primary", use_container_width=True):
            ai_trigger = "gap"
        if q2.button("Проверить цены в смете", use_container_width=True):
            ai_trigger = "prices"
        if q3.button("Сформировать план мер", use_container_width=True):
            ai_trigger = "plan"

with col_obj:
    with st.container(border=True):
        st.markdown("**Реквизиты объекта и баланс**")
        r1, r2 = st.columns(2)
        project_name = r1.text_input("Объект", value="ЖК «Северный» (Корпус 2)")
        contractor_name = r2.text_input("Подрядчик", value="ТОО «СтройИнвест»")

        r3, r4 = st.columns(2)
        current_cash = r3.number_input("Остаток на счёте (₸)", value=1500000, step=100000)
        report_date = r4.text_input("Отчётная дата", value=date.today().strftime("%d.%m.%Y"))

# --- ЧТЕНИЕ ДАННЫХ ---
if uploaded_file is not None:
    raw_smeta = pd.read_excel(uploaded_file, sheet_name="Смета").dropna(subset=["Неделя"]).copy()
    raw_income = pd.read_excel(uploaded_file, sheet_name="Поступления").dropna(subset=["Неделя"]).copy()
    raw_smeta["Неделя"] = raw_smeta["Неделя"].astype(int)
    raw_income["Неделя"] = raw_income["Неделя"].astype(int)
    raw_smeta = classify_expenses(raw_smeta)
    if "Ед. изм." not in raw_smeta.columns:
        raw_smeta["Ед. изм."] = "компл."
    if "Кол-во" not in raw_smeta.columns:
        raw_smeta["Кол-во"] = 1.0
    if "Цена (₸)" not in raw_smeta.columns:
        raw_smeta["Цена (₸)"] = raw_smeta["План"]
    df_smeta = raw_smeta
    df_income = raw_income
else:
    df_smeta, df_income = default_s, default_i

# =========================================================
# 3. 4 КАРТОЧКИ ИТОГОВ ПО СМЕТЕ
# =========================================================
def fmt(num):
    return f"{num:,.0f} ₸".replace(",", " ")

total_plan = df_smeta["План"].sum()
total_fact = df_smeta["Факт"].sum()
fact_pct = round((total_fact / total_plan * 100), 1) if total_plan > 0 else 0

# Предварительный расчёт остатков
temp_exp = np.where(df_smeta["Факт"] > 0, df_smeta["Факт"], df_smeta["План"])
df_smeta["Расход_прогноз"] = temp_exp
w_exp = df_smeta.groupby("Неделя")["Расход_прогноз"].sum().reset_index()
cf_pre = pd.merge(df_income[["Неделя", "Сумма"]], w_exp, on="Неделя", how="outer").fillna(0).sort_values("Неделя")

bals = []
b = current_cash
for _, r in cf_pre.iterrows():
    b = b + r["Сумма"] - r["Расход_прогноз"]
    bals.append(b)
cf_pre["Остаток"] = bals
min_bal = cf_pre["Остаток"].min()
gap_w = cf_pre[cf_pre["Остаток"] < 0]["Неделя"].astype(int).tolist()
gap_str = ", ".join(map(str, gap_w)) if gap_w else "Нет"

k1, k2, k3, k4 = st.columns(4)
with k1:
    with st.container(border=True):
        st.metric("Стоимость по смете", fmt(total_plan), delta="100% бюджета", delta_color="off")
with k2:
    with st.container(border=True):
        st.metric("Оплачено по факту", fmt(total_fact), delta=f"{fact_pct}% от сметы", delta_color="off")
with k3:
    with st.container(border=True):
        st.metric(
            "Мин. остаток (прогноз)",
            fmt(min_bal),
            delta=f"Разрыв: {gap_str} нед." if min_bal < 0 else "Без дефицита",
            delta_color="inverse" if min_bal < 0 else "normal"
        )
with k4:
    with st.container(border=True):
        st.metric("Свободные средства", fmt(current_cash), delta="На счёте сегодня", delta_color="off")

# =========================================================
# 4. РАБОЧИЕ ВКЛАДКИ (СМЕТА / ПЛАТЁЖНЫЙ КАЛЕНДАРЬ / ДОКУМЕНТ НА ПЕЧАТЬ)
# =========================================================
tab_smeta, tab_cf, tab_doc = st.tabs([
    f"Смета ({len(df_smeta)})",
    "Платёжный календарь (Прогноз)",
    "Ведомость для печати"
])

# --- ВКЛАДКА 1: РЕДАКТИРУЕМАЯ СМЕТА С ФИЛЬТРОМ РАЗДЕЛОВ ---
with tab_smeta:
    sections = ["Все разделы", "Материалы", "Зарплата", "Техника", "Субподряд"]
    selected_sec = st.radio("Раздел сметы", sections, horizontal=True, label_visibility="collapsed")

    if selected_sec != "Все разделы":
        view_df = df_smeta[df_smeta["Раздел"] == selected_sec].copy()
    else:
        view_df = df_smeta.copy()

    st.caption("Значения в колонках «План» и «Факт» можно редактировать прямо в таблице — прогноз пересчитается автоматически.")

    edited_df = st.data_editor(
        view_df[["Неделя", "Раздел", "Наименование", "Ед. изм.", "Кол-во", "План", "Факт"]],
        use_container_width=True,
        hide_index=True,
        num_rows="dynamic",
        column_config={
            "Неделя": st.column_config.NumberColumn("Нед.", min_value=1, max_value=52, step=1, width="small"),
            "Раздел": st.column_config.SelectboxColumn("Раздел", options=["Материалы", "Зарплата", "Техника", "Субподряд"], width="medium"),
            "Наименование": st.column_config.TextColumn("Наименование работ и затрат", width="large"),
            "Ед. изм.": st.column_config.TextColumn("Ед.", width="small"),
            "Кол-во": st.column_config.NumberColumn("Кол-во", format="%.1f", width="small"),
            "План": st.column_config.NumberColumn("План (₸)", format="%d ₸", step=10000),
            "Факт": st.column_config.NumberColumn("Факт (₸)", format="%d ₸", step=10000),
        }
    )

    # Пересчёт после редактирования таблицы
    if selected_sec == "Все разделы":
        active_smeta = edited_df.copy()
    else:
        other_rows = df_smeta[df_smeta["Раздел"] != selected_sec][["Неделя", "Раздел", "Наименование", "Ед. изм.", "Кол-во", "План", "Факт"]]
        active_smeta = pd.concat([other_rows, edited_df], ignore_index=True)

    active_smeta["Отклонение_тг"] = np.where(active_smeta["Факт"] > 0, active_smeta["Факт"] - active_smeta["План"], 0)
    active_smeta["Отклонение_%"] = np.where(active_smeta["Факт"] > 0, (active_smeta["Отклонение_тг"] / active_smeta["План"] * 100).round(1), 0)

    # Поиск аномалий
    fact_only = active_smeta[active_smeta["Факт"] > 0].copy()
    if len(fact_only) >= 3:
        iso = IsolationForest(contamination=0.25, random_state=42)
        fact_only["Аномалия_код"] = iso.fit_predict(fact_only[["Отклонение_%"]])
        anomalies = fact_only[(fact_only["Аномалия_код"] == -1) & (fact_only["Отклонение_%"] > 10)]
    else:
        anomalies = fact_only[fact_only["Отклонение_%"] > 15]

    if not anomalies.empty:
        st.warning(f"AI-проверка цен: обнаружено {len(anomalies)} позиций с существенным превышением сметной стоимости.")
        anom_show = anomalies[["Неделя", "Раздел", "Наименование", "План", "Факт", "Отклонение_%"]].copy()
        anom_show.columns = ["Нед.", "Раздел", "Наименование", "План (₸)", "Факт (₸)", "Перерасход (%)"]
        st.dataframe(anom_show, use_container_width=True, hide_index=True)
    else:
        st.success("AI-проверка цен: замечаний нет, фактические цены в пределах сметы.")

# --- ПЕРЕСЧЁТ ДЕНЕЖНОГО ПОТОКА ПО АКТУАЛЬНОЙ ТАБЛИЦЕ ---
active_smeta["Расход_прогноз"] = np.where(active_smeta["Факт"] > 0, active_smeta["Факт"], active_smeta["План"])
weekly_exp = active_smeta.groupby("Неделя")["Расход_прогноз"].sum().reset_index()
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
cat_summary = active_smeta.groupby("Раздел")[["План", "Факт"]].sum().reset_index()

conn.execute(
    "INSERT INTO runs (project_name, initial_cash, min_cash, gap_weeks) VALUES (?, ?, ?, ?)",
    (project_name, float(current_cash), float(min_balance), gap_weeks_str)
)
conn.commit()

# --- БЛОК ОТВЕТА AI-СМЕТЧИКА (ЕСЛИ НАЖАТА ОДНА ИЗ КНОПОК СВЕРХУ) ---
if ai_trigger is not None:
    api_key = st.secrets.get("GEMINI_API_KEY") or os.environ.get("GEMINI_API_KEY")
    if not api_key:
        st.error("API-ключ не настроен. Добавьте GEMINI_API_KEY в настройки Secrets.")
    else:
        summary_text = f"""
Объект: {project_name}. Подрядчик: {contractor_name}. Дата: {report_date}.
Текущий остаток: {current_cash} тг.
Прогноз по неделям:\n{cf[['Неделя', 'Сумма', 'Расход_прогноз', 'Остаток']].to_string(index=False)}
Расходы по разделам:\n{cat_summary.to_string(index=False)}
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

        with st.spinner("AI-аналитик проверяет смету и график платежей..."):
            client = genai.Client(api_key=api_key)
            response = client.models.generate_content(
                model="gemini-2.5-flash",
                contents=prompt,
                config=types.GenerateContentConfig(temperature=0.2)
            )
            with st.container(border=True):
                st.markdown("**Заключение AI-аналитика**")
                st.write(response.text)

# --- ВКЛАДКА 2: ПЛАТЁЖНЫЙ КАЛЕНДАРЬ ---
with tab_cf:
    if not gap_rows.empty:
        st.error(f"Внимание: прогнозируется кассовый разрыв на неделях {gap_weeks_str}. Максимальная нехватка составит {fmt(abs(min_balance))}.")
    else:
        st.success("Кассовых разрывов на горизонте 8 недель не ожидается.")

    col_g1, col_g2 = st.columns([1.6, 1])
    with col_g1:
        with st.container(border=True):
            colors = ["#DC2626" if val < 0 else "#0F766E" for val in cf["Остаток"]]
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
                height=360,
                margin=dict(t=45, b=15, l=15, r=15)
            )
            st.plotly_chart(fig_cf, use_container_width=True, config={"displayModeBar": False})

    with col_g2:
        with st.container(border=True):
            fig_cat = px.bar(
                cat_summary,
                x="Раздел",
                y=["План", "Факт"],
                barmode="group",
                title="Бюджет по разделам сметы (₸)",
                color_discrete_sequence=["#94A3B8", "#0F766E"]
            )
            fig_cat.update_layout(
                yaxis_title="",
                xaxis_title="",
                height=360,
                margin=dict(t=45, b=15, l=15, r=15),
                legend_title=""
            )
            st.plotly_chart(fig_cat, use_container_width=True, config={"displayModeBar": False})

    st.subheader("График поступлений и выплат по неделям")
    cf_disp = cf[["Неделя", "Сумма", "Расход_прогноз", "Остаток"]].copy()
    cf_disp.columns = ["Неделя", "Поступления от заказчика (₸)", "Расходы по объекту (₸)", "Остаток на конец недели (₸)"]
    st.dataframe(cf_disp, use_container_width=True, hide_index=True)

# --- ВКЛАДКА 3: ПЕЧАТНАЯ ФОРМА ВЕДОМОСТИ (КАК КС-2 В SMETROOM) ---
with tab_doc:
    with st.container(border=True):
        st.markdown(f"### СВОДНАЯ ВЕДОМОСТЬ ДОХОДОВ И РАСХОДОВ ПО ОБЪЕКТУ")
        st.write(f"**Объект строительства:** {project_name} | **Подрядчик:** {contractor_name} | **Дата:** {report_date}")
        st.divider()

        doc_df = active_smeta[["Неделя", "Раздел", "Наименование", "Ед. изм.", "Кол-во", "План", "Факт", "Отклонение_тг"]].copy()
        doc_df.columns = ["Нед.", "Раздел", "Наименование работ и затрат", "Ед. изм.", "Кол-во", "План (₸)", "Факт (₸)", "Отклонение (₸)"]
        st.table(doc_df)

        st.markdown(f"**Итого по смете (План):** {fmt(active_smeta['План'].sum())}  |  **Оплачено (Факт):** {fmt(active_smeta['Факт'].sum())}  |  **Прогноз мин. остатка:** {fmt(min_balance)}")
        st.write("")
        s1, s2 = st.columns(2)
        s1.write("Руководитель проекта: ___________________ / Подпись /")
        s2.write("Финансовый контролёр: ___________________ / Подпись /")
