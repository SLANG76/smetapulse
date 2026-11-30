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

st.set_page_config(
    page_title="СметаПульс — Финансы строительного объекта",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# --- АДАПТИВНЫЙ CSS С ЖЁСТКОЙ ФИКСАЦИЕЙ КОНТРАСТНОСТИ (ЧТОБЫ НИЧЕГО НЕ ПРОПАДАЛО В ТЁМНОЙ ТЕМЕ) ---
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

:root {
    color-scheme: light !important;
}

html, body, .stApp, [data-testid="stAppViewContainer"], [data-testid="stHeader"] {
    background-color: #f4f6f9 !important;
    color: #0f172a !important;
    font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif !important;
}

/* Жёсткий тёмный цвет для всех стандартных текстов Streamlit (лечит невидимый белый текст) */
.stApp p, .stApp span, .stApp label, .stApp div,
[data-testid="stWidgetLabel"] p,
[data-testid="stMarkdownContainer"] p,
[data-testid="stCheckbox"] label span,
[data-testid="stFileUploader"] label,
[data-testid="stFileUploader"] section,
[data-testid="stFileUploader"] small {
    color: #0f172a !important;
}

.block-container {
    max-width: 1180px;
    padding: 1.5rem 1.25rem 3rem 1.25rem !important;
}

#MainMenu, footer, [data-testid="stToolbar"], [data-testid="stDecoration"] {
    display: none !important;
}

/* Шапка */
.sp-header {
    background: #ffffff;
    border: 1px solid #e2e8f0;
    border-radius: 14px;
    padding: 18px 22px;
    display: flex;
    align-items: center;
    gap: 16px;
    margin-bottom: 16px;
    box-shadow: 0 1px 4px rgba(15, 23, 42, 0.03);
}
.sp-logo-box {
    width: 46px;
    height: 46px;
    min-width: 46px;
    border-radius: 12px;
    background: #ecfdf5;
    border: 1px solid #a7f3d0;
    display: flex;
    align-items: center;
    justify-content: center;
}
.sp-title-row {
    display: flex;
    align-items: center;
    flex-wrap: wrap;
    gap: 8px;
}
.sp-title {
    font-size: 1.22rem;
    font-weight: 700;
    color: #0f172a !important;
    margin: 0;
}
.sp-badge {
    font-size: 0.75rem;
    font-weight: 600;
    color: #047857 !important;
    background: #d1fae5;
    padding: 3px 10px;
    border-radius: 999px;
}
.sp-subtitle {
    font-size: 0.85rem;
    color: #475569 !important;
    margin-top: 4px;
}

/* Поля ввода */
[data-testid="stFileUploader"] section {
    background-color: #ffffff !important;
    border: 1px dashed #cbd5e1 !important;
    border-radius: 10px !important;
}
[data-testid="stNumberInput"] input {
    background-color: #ffffff !important;
    color: #0f172a !important;
    border: 1px solid #cbd5e1 !important;
    border-radius: 8px !important;
}

/* KPI-карточки */
.kpi-box {
    background: #ffffff;
    border: 1px solid #e2e8f0;
    border-radius: 12px;
    padding: 16px 18px;
    margin-bottom: 10px;
    box-shadow: 0 1px 3px rgba(15, 23, 42, 0.02);
}
.kpi-head {
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-bottom: 6px;
}
.kpi-lbl {
    font-size: 0.8rem;
    font-weight: 500;
    color: #64748b !important;
}
.kpi-val {
    font-size: 1.38rem;
    font-weight: 700;
    color: #0f172a !important;
    font-variant-numeric: tabular-nums;
}
.kpi-note {
    font-size: 0.78rem;
    margin-top: 4px;
    font-weight: 500;
}
.note-red { color: #dc2626 !important; }
.note-green { color: #059669 !important; }
.note-gray { color: #64748b !important; }

/* Белые панели */
.white-card {
    background: #ffffff;
    border: 1px solid #e2e8f0;
    border-radius: 12px;
    padding: 18px 20px;
    margin-bottom: 16px;
    box-shadow: 0 1px 4px rgba(15, 23, 42, 0.03);
}
.card-hdr {
    display: flex;
    justify-content: space-between;
    align-items: center;
    flex-wrap: wrap;
    gap: 6px;
    margin-bottom: 12px;
}
.card-ttl {
    font-size: 0.96rem;
    font-weight: 600;
    color: #0f172a !important;
}
.card-tag {
    font-size: 0.75rem;
    color: #475569 !important;
    background: #f1f5f9;
    padding: 2px 8px;
    border-radius: 6px;
}

/* Карточки перерасхода */
.alert-row {
    background: #fef2f2;
    border: 1px solid #fecaca;
    border-radius: 8px;
    padding: 10px 14px;
    margin-bottom: 8px;
}
.alert-row-top {
    display: flex;
    justify-content: space-between;
    gap: 8px;
    font-size: 0.85rem;
    font-weight: 600;
    color: #991b1b !important;
}
.alert-row-sub {
    font-size: 0.77rem;
    color: #7f1d1d !important;
    margin-top: 3px;
}

/* Кнопки */
.stButton > button[kind="primary"] {
    background-color: #059669 !important;
    color: #ffffff !important;
    border: none !important;
    border-radius: 8px !important;
    font-weight: 600 !important;
    padding: 0.55rem 1.2rem !important;
}
.stButton > button[kind="primary"] p,
.stButton > button[kind="primary"] span {
    color: #ffffff !important;
}
.stButton > button[kind="primary"]:hover {
    background-color: #047857 !important;
}
.stDownloadButton > button {
    background-color: #ffffff !important;
    color: #0f172a !important;
    border: 1px solid #cbd5e1 !important;
    border-radius: 8px !important;
    font-weight: 500 !important;
}

/* Ответ ИИ */
.ai-box {
    background: #f8fafc;
    border: 1px solid #e2e8f0;
    border-left: 4px solid #059669;
    border-radius: 8px;
    padding: 16px;
    margin-top: 12px;
    font-size: 0.88rem;
    line-height: 1.6;
    color: #0f172a !important;
}

/* АДАПТИВНОСТЬ ДЛЯ ПЛАНШЕТОВ И ТЕЛЕФОНОВ */
@media (max-width: 768px) {
    .block-container {
        padding: 1rem 0.75rem 2rem 0.75rem !important;
    }
    .sp-header {
        padding: 14px 16px;
        gap: 12px;
    }
    .sp-title {
        font-size: 1.08rem;
    }
    .kpi-val {
        font-size: 1.2rem;
    }
    .white-card {
        padding: 14px 14px;
    }
}
@media (max-width: 480px) {
    .sp-logo-box {
        width: 38px;
        height: 38px;
        min-width: 38px;
    }
    .kpi-box {
        padding: 12px 14px;
    }
}
</style>
""", unsafe_allow_html=True)

# --- SQLITE ---
conn = sqlite3.connect("smetapuls.db", check_same_thread=False)
conn.execute("CREATE TABLE IF NOT EXISTS runs (id INTEGER PRIMARY KEY AUTOINCREMENT, initial_cash REAL, min_cash REAL, gap_weeks TEXT)")
conn.commit()

# --- ГЕНЕРАЦИЯ ШАБЛОНА EXCEL ---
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
        [1, 2500000, "Аванс от заказчика по договору (30%)"],
        [2, 0, "Оплата не запланирована"],
        [3, 1500000, "Промежуточный платёж за фундамент"],
        [4, 0, "Ожидание подписания акта КС-2"],
        [5, 0, "Ожидание подписания акта КС-2"],
        [6, 3200000, "Оплата по закрытому акту (этап 2)"],
        [7, 0, "Оплата не запланирована"],
        [8, 2500000, "Финальный расчёт при сдаче объекта"],
    ]
    df_income = pd.DataFrame(income_data, columns=["Неделя", "Сумма", "Основание платежа"])

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_smeta.to_excel(writer, sheet_name="Смета", index=False)
        df_income.to_excel(writer, sheet_name="Поступления", index=False)
        wb = writer.book
        hdr_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
        hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        thin = Side(border_style="thin", color="E2E8F0")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        for name, widths in [("Смета", [12, 42, 18, 18]), ("Поступления", [12, 20, 44])]:
            ws = wb[name]
            ws.row_dimensions[1].height = 24
            for c in range(1, len(widths) + 1):
                cell = ws.cell(row=1, column=c)
                cell.fill = hdr_fill
                cell.font = hdr_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = border
                ws.column_dimensions[get_column_letter(c)].width = widths[c - 1]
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
# ШАПКА (БЕЗ ОТСТУПОВ В HTML, ЧТОБЫ НЕ ПОКАЗЫВАЛСЯ КОД)
# =========================================================
h1, h2 = st.columns([3.2, 1])
with h1:
    header_html = (
        '<div class="sp-header">'
        '<div class="sp-logo-box">'
        '<svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="#059669" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">'
        '<path d="M3 21h18"/><path d="M5 21V7l7-4 7 4v14"/><path d="M9 21v-6h6v6"/>'
        '</svg>'
        '</div>'
        '<div>'
        '<div class="sp-title-row">'
        '<span class="sp-title">СметаПульс</span>'
        '<span class="sp-badge">Объект: ЖК «Северный»</span>'
        '</div>'
        '<div class="sp-subtitle">Контроль денежного потока, прогноз кассовых разрывов и аудит сметы</div>'
        '</div>'
        '</div>'
    )
    st.markdown(header_html, unsafe_allow_html=True)

with h2:
    st.download_button(
        label="Скачать шаблон .xlsx",
        data=create_demo_excel(),
        file_name="SmetaPuls_Shablon.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )

# =========================================================
# УПРАВЛЕНИЕ ДАННЫМИ (АДАПТИВНАЯ СЕТКА)
# =========================================================
c_file, c_cash, c_demo = st.columns([1.6, 1, 1])
with c_file:
    uploaded_file = st.file_uploader("Загрузить смету (.xlsx)", type=["xlsx"])
with c_cash:
    current_cash = st.number_input("Остаток на счёте (₸)", value=1500000, step=100000)
with c_demo:
    st.write("")
    use_demo = st.checkbox("Демо-данные (8 недель)", value=True)

excel_source = uploaded_file if uploaded_file is not None else (io.BytesIO(create_demo_excel()) if use_demo else None)

if excel_source is None:
    st.info("Загрузите Excel-файл по шаблону или включите галочку «Демо-данные».")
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

# =========================================================
# 4 KPI-КАРТОЧКИ (НА ТЕЛЕФОНЕ ВСТАЮТ В 2 РЯДА ПО 2 КАРТОЧКИ)
# =========================================================
def fmt(num):
    return f"{num:,.0f} ₸".replace(",", " ")

k1, k2 = st.columns(2)
k3, k4 = st.columns(2)

with k1:
    st.markdown(
        f'<div class="kpi-box"><div class="kpi-head"><span class="kpi-lbl">Бюджет сметы</span></div>'
        f'<div class="kpi-val">{fmt(total_plan)}</div>'
        f'<div class="kpi-note note-gray">План на 8 недель</div></div>',
        unsafe_allow_html=True
    )

with k2:
    is_gap = min_balance < 0
    note_cls = "note-red" if is_gap else "note-green"
    note_txt = f"Кассовый разрыв: {gap_weeks_str} нед." if is_gap else "Дефицита средств нет"
    st.markdown(
        f'<div class="kpi-box"><div class="kpi-head"><span class="kpi-lbl">Мин. остаток (прогноз)</span></div>'
        f'<div class="kpi-val">{fmt(min_balance)}</div>'
        f'<div class="kpi-note {note_cls}">{note_txt}</div></div>',
        unsafe_allow_html=True
    )

with k3:
    over_sum = anomalies["Отклонение_тг"].sum() if not anomalies.empty else 0
    st.markdown(
        f'<div class="kpi-box"><div class="kpi-head"><span class="kpi-lbl">Перерасход по факту</span></div>'
        f'<div class="kpi-val">{fmt(over_sum)}</div>'
        f'<div class="kpi-note {"note-red" if over_sum > 0 else "note-gray"}">{len(anomalies)} поз. выше сметы</div></div>',
        unsafe_allow_html=True
    )

with k4:
    st.markdown(
        f'<div class="kpi-box"><div class="kpi-head"><span class="kpi-lbl">Свободные средства</span></div>'
        f'<div class="kpi-val">{fmt(current_cash)}</div>'
        f'<div class="kpi-note note-gray">На счёте сегодня</div></div>',
        unsafe_allow_html=True
    )

# =========================================================
# ОСНОВНОЙ ДАШБОРД (АДАПТИВНЫЕ КОЛОНКИ)
# =========================================================
col_main, col_side = st.columns([1.8, 1])

with col_main:
    st.markdown(
        '<div class="white-card"><div class="card-hdr">'
        '<span class="card-ttl">Платёжный календарь и остаток средств</span>'
        '<span class="card-tag">Прогноз на 8 недель</span>'
        '</div>',
        unsafe_allow_html=True
    )

    colors = ["#ef4444" if val < 0 else "#10b981" for val in cf["Остаток"]]
    fig = go.Figure()
    fig.add_trace(go.Bar(
        x=[f"Нед. {int(w)}" for w in cf["Неделя"]],
        y=cf["Остаток"],
        marker_color=colors,
        marker_line_width=0,
        text=[f"{val/1000:,.0f}k".replace(",", " ") for val in cf["Остаток"]],
        textposition="outside",
        textfont=dict(size=11, color="#0f172a"),
        width=0.45
    ))
    fig.add_hline(y=0, line_width=1, line_color="#94a3b8")
    fig.update_layout(
        plot_bgcolor="#ffffff",
        paper_bgcolor="#ffffff",
        yaxis=dict(showgrid=True, gridcolor="#f1f5f9", zeroline=False, showticklabels=False),
        xaxis=dict(showgrid=False, tickfont=dict(size=12, color="#334155")),
        height=300,
        margin=dict(t=24, b=10, l=5, r=5),
        showlegend=False
    )
    st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})
    st.markdown('</div>', unsafe_allow_html=True)

    t_smeta, t_cf = st.tabs(["Позиции сметы", "Движение по неделям"])
    with t_smeta:
        smeta_disp = df_smeta[["Неделя", "Категория", "Наименование", "План", "Факт", "Отклонение_%"]].copy()
        smeta_disp.columns = ["Нед.", "Категория", "Наименование", "План (₸)", "Факт (₸)", "Откл. (%)"]
        st.dataframe(smeta_disp, use_container_width=True, hide_index=True, height=260)
    with t_cf:
        cf_disp = cf[["Неделя", "Сумма", "Расход_прогноз", "Остаток"]].copy()
        cf_disp.columns = ["Неделя", "Поступления (₸)", "Расходы (₸)", "Остаток (₸)"]
        st.dataframe(cf_disp, use_container_width=True, hide_index=True, height=260)

with col_side:
    # Контроль цен
    st.markdown(
        '<div class="white-card"><div class="card-hdr">'
        '<span class="card-ttl">Контроль цен</span>'
        '<span class="card-tag">Isolation Forest</span>'
        '</div>',
        unsafe_allow_html=True
    )
    if not anomalies.empty:
        for _, r in anomalies.iterrows():
            st.markdown(
                f'<div class="alert-row">'
                f'<div class="alert-row-top"><span>{r["Наименование"]}</span><span>+{r["Отклонение_%"]}%</span></div>'
                f'<div class="alert-row-sub">Неделя {int(r["Неделя"])} • {fmt(r["План"])} → {fmt(r["Факт"])}</div>'
                f'</div>',
                unsafe_allow_html=True
            )
    else:
        st.write("Завышений цен не обнаружено.")
    st.markdown('</div>', unsafe_allow_html=True)

    # Структура затрат
    cat_summary = df_smeta.groupby("Категория")[["План", "Факт"]].sum().reset_index()
    st.markdown(
        '<div class="white-card"><div class="card-hdr">'
        '<span class="card-ttl">Структура затрат</span>'
        '<span class="card-tag">ИИ-классификация</span>'
        '</div>',
        unsafe_allow_html=True
    )
    fig_donut = go.Figure(data=[go.Pie(
        labels=cat_summary["Категория"],
        values=cat_summary["План"],
        hole=0.6,
        marker=dict(colors=["#059669", "#0284c7", "#f59e0b", "#6366f1"]),
        textinfo="label+percent",
        textfont=dict(size=11, color="#0f172a")
    )])
    fig_donut.update_layout(
        showlegend=False,
        height=180,
        margin=dict(t=5, b=5, l=5, r=5),
        paper_bgcolor="#ffffff"
    )
    st.plotly_chart(fig_donut, use_container_width=True, config={"displayModeBar": False})
    st.markdown('</div>', unsafe_allow_html=True)

    # ИИ-аналитик
    st.markdown(
        '<div class="white-card"><div class="card-hdr">'
        '<span class="card-ttl">Рекомендации ИИ</span>'
        '<span class="card-tag">Gemini Flash</span>'
        '</div>'
        '<div style="font-size:0.82rem; color:#475569; margin-bottom:12px;">'
        'Управленческие действия по закрытию кассового разрыва и снижению перерасхода.'
        '</div>',
        unsafe_allow_html=True
    )

    if st.button("Рассчитать план действий", type="primary", use_container_width=True):
        api_key = st.secrets.get("GEMINI_API_KEY") or os.environ.get("GEMINI_API_KEY")
        if not api_key:
            st.error("Не задан GEMINI_API_KEY в Secrets.")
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

            with st.spinner("Анализ данных..."):
                client = genai.Client(api_key=api_key)
                response = client.models.generate_content(
                    model="gemini-2.5-flash",
                    contents=prompt,
                    config=types.GenerateContentConfig(temperature=0.2)
                )
                st.markdown(f'<div class="ai-box">{response.text}</div>', unsafe_allow_html=True)

    st.markdown('</div>', unsafe_allow_html=True)
