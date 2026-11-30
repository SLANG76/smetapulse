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

# --- ПРОДУКТОВЫЙ CSS ---
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

    html, body, [class*="css"] {
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
        color: #111827;
    }
    .stApp {
        background-color: #f8fafc;
    }
    .block-container {
        max-width: 1180px;
        padding-top: 1.4rem;
        padding-bottom: 3rem;
    }

    #MainMenu, footer, header { visibility: hidden; }
    div[data-testid="stToolbar"] { display: none; }

    /* Шапка с лёгкой векторной иллюстрацией объекта */
    .hero-banner {
        background: linear-gradient(135deg, #ffffff 0%, #f1f5f9 100%);
        border: 1px solid #e2e8f0;
        border-radius: 14px;
        padding: 18px 24px;
        display: flex;
        align-items: center;
        justify-content: space-between;
        margin-bottom: 18px;
    }
    .hero-left {
        display: flex;
        align-items: center;
        gap: 18px;
    }
    .brand-title {
        font-size: 1.25rem;
        font-weight: 700;
        letter-spacing: -0.02em;
        color: #0f172a;
        display: flex;
        align-items: center;
        gap: 10px;
    }
    .brand-badge {
        font-size: 0.75rem;
        color: #047857;
        background: #d1fae5;
        padding: 2px 10px;
        border-radius: 999px;
        font-weight: 600;
    }
    .brand-desc {
        font-size: 0.85rem;
        color: #64748b;
        margin-top: 3px;
    }

    /* Карточки метрик с иконками */
    .kpi-card {
        background: #ffffff;
        border: 1px solid #e5e7eb;
        border-radius: 12px;
        padding: 16px 18px;
        height: 100%;
    }
    .kpi-top {
        display: flex;
        align-items: center;
        justify-content: space-between;
        margin-bottom: 8px;
    }
    .kpi-label {
        font-size: 0.8rem;
        font-weight: 500;
        color: #6b7280;
    }
    .kpi-icon {
        width: 30px;
        height: 30px;
        border-radius: 8px;
        display: flex;
        align-items: center;
        justify-content: center;
    }
    .icon-slate { background: #f1f5f9; color: #475569; }
    .icon-red { background: #fee2e2; color: #dc2626; }
    .icon-green { background: #d1fae5; color: #059669; }
    .icon-amber { background: #fef3c7; color: #d97706; }

    .kpi-value {
        font-size: 1.42rem;
        font-weight: 700;
        color: #111827;
        font-variant-numeric: tabular-nums;
        letter-spacing: -0.02em;
    }
    .kpi-sub {
        font-size: 0.77rem;
        margin-top: 5px;
        font-weight: 500;
    }
    .sub-danger { color: #dc2626; }
    .sub-ok { color: #059669; }
    .sub-muted { color: #6b7280; }

    /* Панели контента */
    .panel {
        background: #ffffff;
        border: 1px solid #e5e7eb;
        border-radius: 12px;
        padding: 20px 22px;
        margin-bottom: 16px;
    }
    .panel-head {
        display: flex;
        justify-content: space-between;
        align-items: center;
        margin-bottom: 12px;
    }
    .panel-title {
        font-size: 0.96rem;
        font-weight: 600;
        color: #111827;
        display: flex;
        align-items: center;
        gap: 8px;
    }
    .panel-hint {
        font-size: 0.78rem;
        color: #6b7280;
        background: #f3f4f6;
        padding: 2px 8px;
        border-radius: 6px;
    }

    /* Карточка аномалии */
    .anom-item {
        padding: 11px 14px;
        border-radius: 8px;
        background: #fff5f5;
        border: 1px solid #fed7d7;
        margin-bottom: 9px;
    }
    .anom-top {
        display: flex;
        justify-content: space-between;
        font-size: 0.85rem;
        font-weight: 600;
        color: #9b2c2c;
    }
    .anom-meta {
        font-size: 0.77rem;
        color: #742a2a;
        margin-top: 3px;
        font-variant-numeric: tabular-nums;
    }

    /* Кнопки */
    .stButton > button[kind="primary"] {
        background-color: #0f172a;
        color: #ffffff;
        border: none;
        border-radius: 8px;
        font-weight: 500;
        font-size: 0.86rem;
        padding: 0.5rem 1.2rem;
    }
    .stButton > button[kind="primary"]:hover {
        background-color: #1e293b;
    }
    .stDownloadButton > button {
        background-color: #ffffff;
        color: #334155;
        border: 1px solid #cbd5e1;
        border-radius: 8px;
        font-size: 0.84rem;
        font-weight: 500;
    }

    /* Ответ ИИ */
    .ai-output {
        background: #f8fafc;
        border: 1px solid #e2e8f0;
        border-left: 3px solid #059669;
        border-radius: 8px;
        padding: 16px 18px;
        margin-top: 12px;
        font-size: 0.88rem;
        line-height: 1.6;
        color: #1e293b;
    }
</style>
""", unsafe_allow_html=True)

# --- SQLITE ---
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
        thin = Side(border_style="thin", color="E5E7EB")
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
# ШАПКА С МИНИМАЛИСТИЧНОЙ ИЛЛЮСТРАЦИЕЙ СТРОИТЕЛЬНОГО ОБЪЕКТА
# =========================================================
building_svg = """
<svg width="54" height="54" viewBox="0 0 64 64" fill="none" xmlns="http://www.w3.org/2000/svg">
  <rect x="6" y="6" width="52" height="52" rx="12" fill="#ECFDF5"/>
  <path d="M18 48V24L32 16L46 24V48H18Z" fill="#10B981" fill-opacity="0.18" stroke="#059669" stroke-width="2" stroke-linejoin="round"/>
  <path d="M26 48V36H38V48" stroke="#059669" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>
  <rect x="24" y="25" width="4" height="4" rx="1" fill="#059669"/>
  <rect x="36" y="25" width="4" height="4" rx="1" fill="#059669"/>
  <path d="M14 48H50" stroke="#047857" stroke-width="2" stroke-linecap="round"/>
</svg>
"""

h_left, h_right = st.columns([3.4, 1])
with h_left:
    st.markdown(f"""
    <div class="hero-banner">
        <div class="hero-left">
            {building_svg}
            <div>
                <div class="brand-title">
                    СметаПульс
                    <span class="brand-badge">Объект: ЖК «Северный»</span>
                </div>
                <div class="brand-desc">Финансовый контроль сметы, прогноз кассовых разрывов и аудит цен</div>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)

with h_right:
    st.write("")
    st.download_button(
        label="Скачать шаблон .xlsx",
        data=create_demo_excel(),
        file_name="SmetaPuls_Shablon.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )

# =========================================================
# КОМПАКТНАЯ СТРОКА ПАРАМЕТРОВ
# =========================================================
ctrl1, ctrl2, ctrl3 = st.columns([1.6, 1, 1.1])
with ctrl1:
    uploaded_file = st.file_uploader("Загрузить смету (.xlsx)", type=["xlsx"])
with ctrl2:
    current_cash = st.number_input("Остаток на счёте (₸)", value=1500000, step=100000)
with ctrl3:
    st.write("")
    st.write("")
    use_demo = st.checkbox("Демо-данные объекта", value=True)

excel_source = uploaded_file if uploaded_file is not None else (io.BytesIO(create_demo_excel()) if use_demo else None)

if excel_source is None:
    st.info("Загрузите файл сметы в формате .xlsx или включите демо-данные.")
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
# 4 KPI-КАРТОЧКИ С ТОНКИМИ ВЕКТОРНЫМИ ИКОНКАМИ
# =========================================================
def fmt(num):
    return f"{num:,.0f} ₸".replace(",", " ")

svg_doc = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg>'
svg_trend = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="23 18 13.5 8.5 8.5 13.5 1 6"/><polyline points="17 18 23 18 23 12"/></svg>'
svg_alert = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/></svg>'
svg_wallet = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="2" y="5" width="20" height="14" rx="2"/><line x1="2" y1="10" x2="22" y2="10"/></svg>'

k1, k2, k3, k4 = st.columns(4)
with k1:
    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-top">
            <span class="kpi-label">Бюджет сметы</span>
            <span class="kpi-icon icon-slate">{svg_doc}</span>
        </div>
        <div class="kpi-value">{fmt(total_plan)}</div>
        <div class="kpi-sub sub-muted">Горизонт: 8 недель</div>
    </div>""", unsafe_allow_html=True)

with k2:
    is_gap = min_balance < 0
    sub_cls = "sub-danger" if is_gap else "sub-ok"
    icon_cls = "icon-red" if is_gap else "icon-green"
    sub_txt = f"Разрыв на {gap_weeks_str} нед." if is_gap else "Дефицита нет"
    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-top">
            <span class="kpi-label">Мин. остаток (прогноз)</span>
            <span class="kpi-icon {icon_cls}">{svg_trend}</span>
        </div>
        <div class="kpi-value">{fmt(min_balance)}</div>
        <div class="kpi-sub {sub_cls}">{sub_txt}</div>
    </div>""", unsafe_allow_html=True)

with k3:
    over_sum = anomalies["Отклонение_тг"].sum() if not anomalies.empty else 0
    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-top">
            <span class="kpi-label">Перерасход по факту</span>
            <span class="kpi-icon {'icon-amber' if over_sum > 0 else 'icon-slate'}">{svg_alert}</span>
        </div>
        <div class="kpi-value">{fmt(over_sum)}</div>
        <div class="kpi-sub {'sub-danger' if over_sum > 0 else 'sub-muted'}">{len(anomalies)} поз. выше сметы</div>
    </div>""", unsafe_allow_html=True)

with k4:
    st.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-top">
            <span class="kpi-label">Свободные средства</span>
            <span class="kpi-icon icon-green">{svg_wallet}</span>
        </div>
        <div class="kpi-value">{fmt(current_cash)}</div>
        <div class="kpi-sub sub-muted">На счёте сегодня</div>
    </div>""", unsafe_allow_html=True)

st.write("")

# =========================================================
# ОСНОВНАЯ РАБОЧАЯ СЕТКА: СЛЕВА ГРАФИК И ТАБЛИЦЫ, СПРАВА СТРУКТУРА И ИИ
# =========================================================
col_main, col_side = st.columns([1.85, 1])

with col_main:
    st.markdown("""
    <div class="panel">
        <div class="panel-head">
            <span class="panel-title">Платёжный календарь и остаток средств</span>
            <span class="panel-hint">Прогноз на 8 недель</span>
        </div>
    """, unsafe_allow_html=True)

    colors = ["#ef4444" if val < 0 else "#10b981" for val in cf["Остаток"]]
    fig = go.Figure()
    fig.add_trace(go.Bar(
        x=[f"Нед. {int(w)}" for w in cf["Неделя"]],
        y=cf["Остаток"],
        marker_color=colors,
        marker_line_width=0,
        text=[f"{val/1000:,.0f}k".replace(",", " ") for val in cf["Остаток"]],
        textposition="outside",
        textfont=dict(size=11, color="#374151"),
        width=0.45
    ))
    fig.add_hline(y=0, line_width=1, line_color="#9ca3af")
    fig.update_layout(
        plot_bgcolor="#ffffff",
        paper_bgcolor="#ffffff",
        yaxis=dict(showgrid=True, gridcolor="#f3f4f6", zeroline=False, showticklabels=False),
        xaxis=dict(showgrid=False, tickfont=dict(size=12, color="#4b5563")),
        height=300,
        margin=dict(t=22, b=10, l=5, r=5),
        showlegend=False
    )
    st.plotly_chart(fig, use_container_width=True)
    st.markdown("</div>", unsafe_allow_html=True)

    # Вкладки таблиц под графиком
    t_smeta, t_cf = st.tabs(["Позиции сметы (План / Факт)", "Движение денег по неделям"])
    with t_smeta:
        smeta_disp = df_smeta[["Неделя", "Категория", "Наименование", "План", "Факт", "Отклонение_%"]].copy()
        smeta_disp.columns = ["Нед.", "Категория", "Наименование", "План (₸)", "Факт (₸)", "Откл. (%)"]
        st.dataframe(smeta_disp, use_container_width=True, hide_index=True, height=270)
    with t_cf:
        cf_disp = cf[["Неделя", "Сумма", "Расход_прогноз", "Остаток"]].copy()
        cf_disp.columns = ["Неделя", "Поступления (₸)", "Расходы (₸)", "Остаток (₸)"]
        st.dataframe(cf_disp, use_container_width=True, hide_index=True, height=270)

with col_side:
    # 1. Контроль цен
    st.markdown("""
    <div class="panel">
        <div class="panel-head">
            <span class="panel-title">Контроль цен</span>
            <span class="panel-hint">Isolation Forest</span>
        </div>
    """, unsafe_allow_html=True)

    if not anomalies.empty:
        for _, r in anomalies.iterrows():
            st.markdown(f"""
            <div class="anom-item">
                <div class="anom-top">
                    <span>{r['Наименование']}</span>
                    <span>+{r['Отклонение_%']}%</span>
                </div>
                <div class="anom-meta">Неделя {int(r['Неделя'])} • {fmt(r['План'])} → {fmt(r['Факт'])}</div>
            </div>
            """, unsafe_allow_html=True)
    else:
        st.caption("Отклонений выше сметной стоимости не найдено.")
    st.markdown("</div>", unsafe_allow_html=True)

    # 2. Кольцевая диаграмма структуры бюджета
    cat_summary = df_smeta.groupby("Категория")[["План", "Факт"]].sum().reset_index()
    st.markdown("""
    <div class="panel">
        <div class="panel-head">
            <span class="panel-title">Структура затрат</span>
            <span class="panel-hint">ИИ-классификация</span>
        </div>
    """, unsafe_allow_html=True)

    fig_donut = go.Figure(data=[go.Pie(
        labels=cat_summary["Категория"],
        values=cat_summary["План"],
        hole=0.62,
        marker=dict(colors=["#059669", "#0284c7", "#f59e0b", "#6366f1"]),
        textinfo="label+percent",
        textfont=dict(size=11)
    )])
    fig_donut.update_layout(
        showlegend=False,
        height=180,
        margin=dict(t=5, b=5, l=5, r=5),
        paper_bgcolor="#ffffff"
    )
    st.plotly_chart(fig_donut, use_container_width=True)
    st.markdown("</div>", unsafe_allow_html=True)

    # 3. Встроенный ИИ-аналитик
    st.markdown("""
    <div class="panel">
        <div class="panel-head">
            <span class="panel-title">ИИ-рекомендации</span>
            <span class="panel-hint">Gemini Flash</span>
        </div>
        <p style="font-size:0.81rem; color:#6b7280; margin-bottom:12px;">
            Управленческие меры по закрытию кассового разрыва и работе с поставщиками.
        </p>
    """, unsafe_allow_html=True)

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
                st.markdown(f'<div class="ai-output">{response.text}</div>', unsafe_allow_html=True)

    st.markdown("</div>", unsafe_allow_html=True)
