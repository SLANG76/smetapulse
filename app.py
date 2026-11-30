import io
import os
import sqlite3
import pandas as pd
import numpy as np
import plotly.graph_objects as go
import streamlit as st
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.naive_bayes import MultinomialNB
from sklearn.ensemble import IsolationForest
import statsmodels.api as sm
from google import genai
from google.genai import types

# --- НАСТРОЙКА СТРАНИЦЫ ---
st.set_page_config(
    page_title="СметаПульс — Онлайн-контроль сметы и бюджета",
    layout="centered",
    initial_sidebar_state="collapsed"
)

# --- СТИЛИ В СТИЛЕ SMETRIX (СВЕТЛЫЙ МИНИМАЛИЗМ, МНОГО ВОЗДУХА) ---
st.markdown("""
<style>
    /* Общий фон страницы */
    .stApp {
        background-color: #f4f6f9;
        color: #1e293b;
    }
    .block-container {
        max-width: 980px;
        padding-top: 2.2rem;
        padding-bottom: 4rem;
    }
    /* Прячем лишние системные элементы Streamlit */
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    header {background-color: transparent !important;}

    /* Белые карточки для контента */
    .smetrix-card {
        background-color: #ffffff;
        border-radius: 14px;
        padding: 24px 28px;
        box-shadow: 0 2px 12px rgba(15, 23, 42, 0.04);
        border: 1px solid #e9eef5;
        margin-bottom: 20px;
    }
    .card-title {
        font-size: 1.05rem;
        font-weight: 700;
        color: #0f172a;
        margin-bottom: 4px;
    }
    .card-subtitle {
        font-size: 0.85rem;
        color: #64748b;
        margin-bottom: 16px;
    }

    /* Карточки метрик */
    [data-testid="stMetric"] {
        background-color: #ffffff;
        border: 1px solid #e9eef5;
        box-shadow: 0 2px 10px rgba(15, 23, 42, 0.03);
        padding: 18px 20px;
        border-radius: 14px;
    }
    [data-testid="stMetricLabel"] {
        font-size: 0.82rem;
        color: #64748b;
        font-weight: 500;
    }
    [data-testid="stMetricValue"] {
        font-size: 1.4rem;
        color: #0f172a;
        font-weight: 700;
    }

    /* Кнопки в фирменном изумрудном цвете */
    .stButton > button[kind="primary"] {
        background-color: #0d9488;
        border: none;
        border-radius: 10px;
        padding: 0.55rem 1.4rem;
        font-weight: 600;
        color: white;
        transition: all 0.2s;
    }
    .stButton > button[kind="primary"]:hover {
        background-color: #0f766e;
    }
    .stDownloadButton > button {
        border-radius: 10px;
        border: 1px solid #cbd5e1;
        background-color: #ffffff;
        color: #334155;
        font-weight: 500;
    }

    /* Плашки статуса */
    .status-banner-warn {
        background-color: #fff1f2;
        border: 1px solid #fecdd3;
        color: #9f1239;
        padding: 14px 18px;
        border-radius: 10px;
        font-size: 0.92rem;
        margin-bottom: 16px;
    }
    .status-banner-ok {
        background-color: #ecfdf5;
        border: 1px solid #a7f3d0;
        color: #065f46;
        padding: 14px 18px;
        border-radius: 10px;
        font-size: 0.92rem;
        margin-bottom: 16px;
    }
    .ai-response-box {
        background-color: #f8fafc;
        border-left: 4px solid #0d9488;
        padding: 18px 22px;
        border-radius: 8px;
        margin-top: 14px;
        font-size: 0.94rem;
        line-height: 1.65;
        color: #1e293b;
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
        ["Правило", "Не переименовывайте листы и шапки", "ИИ автоматически определяет категорию расходов по тексту в колонке «Наименование»."]
    ], columns=["Раздел", "Обязательные поля", "Инструкция по заполнению"])

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_smeta.to_excel(writer, sheet_name="Смета", index=False)
        df_income.to_excel(writer, sheet_name="Поступления", index=False)
        df_guide.to_excel(writer, sheet_name="Инструкция", index=False)

        wb = writer.book
        navy_fill = PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid")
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

# =========================================================
# 1. ШАПКА СЕРВИСА (В СТИЛЕ SMETRIX)
# =========================================================
col_logo, col_dl = st.columns([2.2, 1])
with col_logo:
    st.markdown("<h2 style='margin:0; color:#0f172a; font-weight:800;'>СметаПульс</h2>", unsafe_allow_html=True)
    st.markdown("<p style='margin:0; color:#64748b; font-size:0.92rem;'>Онлайн-сервис проверки сметы и прогноза денежного потока строительного объекта</p>", unsafe_allow_html=True)
with col_dl:
    st.write("")
    st.download_button(
        label="Скачать шаблон Excel",
        data=create_demo_excel(),
        file_name="SmetaPuls_Shablon.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )

st.write("")

# =========================================================
# 2. БЛОК ЗАГРУЗКИ И ПАРАМЕТРОВ (ОДНА ЧИСТАЯ КАРТОЧКА)
# =========================================================
with st.container():
    st.markdown('<div class="smetrix-card"><div class="card-title">1. Исходные данные по объекту</div><div class="card-subtitle">Загрузите таблицу со сметой или проверьте работу сервиса на готовом примере</div>', unsafe_allow_html=True)

    c1, c2 = st.columns([1.4, 1])
    with c1:
        uploaded_file = st.file_uploader("Файл сметы (.xlsx)", type=["xlsx"], label_visibility="collapsed")
        use_demo = st.checkbox("Использовать демо-смету (пример объекта на 8 недель)", value=True)
    with c2:
        current_cash = st.number_input(
            "Деньги на счёте сейчас (₸)",
            value=1500000,
            step=100000
        )
    st.markdown('</div>', unsafe_allow_html=True)

excel_source = None
if uploaded_file is not None:
    excel_source = uploaded_file
elif use_demo:
    excel_source = io.BytesIO(create_demo_excel())

if excel_source is None:
    st.info("Загрузите Excel-файл выше или отметьте галочку «Использовать демо-смету».")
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

fact_only = df_smeta[df_smeta["Факт"] > 0].copy()
if len(fact_only) >= 3:
    iso = IsolationForest(contamination=0.25, random_state=42)
    fact_only["Аномалия_код"] = iso.fit_predict(fact_only[["Отклонение_%"]])
    anomalies = fact_only[(fact_only["Аномалия_код"] == -1) & (fact_only["Отклонение_%"] > 10)]
else:
    anomalies = fact_only[fact_only["Отклонение_%"] > 15]

conn.execute(
    "INSERT INTO runs (initial_cash, min_cash, gap_weeks) VALUES (?, ?, ?)",
    (float(current_cash), float(min_balance), gap_weeks_str)
)
conn.commit()

# =========================================================
# 3. 4 КЛЮЧЕВЫХ ПОКАЗАТЕЛЯ (БЕЗ ЛИШНИХ ЦИФР)
# =========================================================
m1, m2, m3, m4 = st.columns(4)
m1.metric("На счёте сейчас", f"{current_cash:,.0f} ₸".replace(",", " "))
m2.metric("Мин. остаток (прогноз)", f"{min_balance:,.0f} ₸".replace(",", " "))
m3.metric("Недели дефицита", f"{gap_weeks_str} нед." if gap_weeks_str != "Нет" else "Нет")
m4.metric("Перерасход по смете", f"{len(anomalies)} поз.")

st.write("")

# =========================================================
# 4. ГРАФИК ДЕНЕЖНОГО ПОТОКА
# =========================================================
st.markdown('<div class="smetrix-card"><div class="card-title">2. Прогноз остатка денег по неделям</div><div class="card-subtitle">Красные столбцы показывают недели, когда денег на оплату работ и материалов не хватит</div>', unsafe_allow_html=True)

if not gap_rows.empty:
    st.markdown(
        f'<div class="status-banner-warn"><b>Обнаружен кассовый разрыв:</b> на неделях <b>{gap_weeks_str}</b> не хватит средств. Максимальный дефицит составит <b>{abs(min_balance):,.0f} ₸</b>.</div>'.replace(",", " "),
        unsafe_allow_html=True
    )
else:
    st.markdown(
        '<div class="status-banner-ok"><b>Дефицита не ожидается:</b> средств на счёте и плановых поступлений хватает на все 8 недель.</div>',
        unsafe_allow_html=True
    )

colors = ["#e11d48" if val < 0 else "#0d9488" for val in cf["Остаток"]]
fig_cf = go.Figure()
fig_cf.add_trace(go.Bar(
    x=[f"{int(w)} нед." for w in cf["Неделя"]],
    y=cf["Остаток"],
    marker_color=colors,
    marker_line_width=0,
    text=[f"{val/1000:,.0f} тыс.".replace(",", " ") for val in cf["Остаток"]],
    textposition="outside",
    width=0.48
))
fig_cf.add_hline(y=0, line_width=1, line_color="#94a3b8")
fig_cf.update_layout(
    plot_bgcolor="#ffffff",
    paper_bgcolor="#ffffff",
    yaxis=dict(showgrid=True, gridcolor="#f1f5f9", zeroline=False, title=""),
    xaxis=dict(showgrid=False, title=""),
    height=330,
    margin=dict(t=25, b=10, l=10, r=10),
    showlegend=False
)
st.plotly_chart(fig_cf, use_container_width=True)

with st.expander("Посмотреть таблицу расчёта по неделям"):
    cf_display = cf[["Неделя", "Сумма", "Расход_прогноз", "Остаток"]].copy()
    cf_display.columns = ["Неделя", "Оплата от заказчика (₸)", "Расходы (₸)", "Остаток на конец недели (₸)"]
    st.dataframe(cf_display, use_container_width=True, hide_index=True)

st.markdown('</div>', unsafe_allow_html=True)

# =========================================================
# 5. ПРОВЕРКА СМЕТЫ И АНОМАЛИЙ
# =========================================================
st.markdown('<div class="smetrix-card"><div class="card-title">3. Проверка сметы на завышенные цены (ИИ-анализ)</div><div class="card-subtitle">Автоматическая классификация статей и поиск позиций, где факт превысил смету</div>', unsafe_allow_html=True)

if not anomalies.empty:
    anom_disp = anomalies[["Неделя", "Категория", "Наименование", "План", "Факт", "Отклонение_%"]].copy()
    anom_disp.columns = ["Нед.", "Статья", "Наименование", "План (₸)", "Факт (₸)", "Превышение (%)"]
    st.dataframe(anom_disp, use_container_width=True, hide_index=True)
else:
    st.success("Подозрительных завышений цен по закрытым позициям не найдено.")

cat_summary = df_smeta.groupby("Категория")[["План", "Факт"]].sum().reset_index()
with st.expander("Открыть всю смету и сводку по категориям"):
    st.markdown("**Сводка по статьям расходов**")
    st.dataframe(cat_summary, use_container_width=True, hide_index=True)
    st.markdown("**Все позиции сметы**")
    smeta_disp = df_smeta[["Неделя", "Категория", "Наименование", "План", "Факт", "Отклонение_%"]].copy()
    smeta_disp.columns = ["Нед.", "Категория", "Наименование", "План (₸)", "Факт (₸)", "Отклонение (%)"]
    st.dataframe(smeta_disp, use_container_width=True, hide_index=True)

st.markdown('</div>', unsafe_allow_html=True)

# =========================================================
# 6. РЕКОМЕНДАЦИИ ИИ-АНАЛИТИКА
# =========================================================
st.markdown('<div class="smetrix-card"><div class="card-title">4. Рекомендации ИИ-аналитика</div><div class="card-subtitle">Конкретные действия, чтобы закрыть кассовый разрыв и снизить перерасход</div>', unsafe_allow_html=True)

if st.button("Сформировать рекомендации", type="primary"):
    api_key = st.secrets.get("GEMINI_API_KEY") or os.environ.get("GEMINI_API_KEY")
    if not api_key:
        st.error("API-ключ не найден. Добавьте GEMINI_API_KEY в настройки Secrets.")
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

        with st.spinner("ИИ анализирует смету и график платежей..."):
            client = genai.Client(api_key=api_key)
            response = client.models.generate_content(
                model="gemini-2.5-flash",
                contents=prompt,
                config=types.GenerateContentConfig(temperature=0.2)
            )
            st.markdown(f'<div class="ai-response-box">{response.text}</div>', unsafe_allow_html=True)

st.markdown('</div>', unsafe_allow_html=True)
