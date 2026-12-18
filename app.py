import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
from io import BytesIO

st.set_page_config(
    page_title="Excel Помощник",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ======================
# ГРАФИЧЕСКАЯ ТЕМА — ОТТЕНКИ СЕРОГО + АНИМАЦИИ
# ======================
st.markdown("""
<style>
    @keyframes fadeIn {
        from { opacity: 0; transform: translateY(10px); }
        to   { opacity: 1; transform: translateY(0); }
    }
    @keyframes popIn {
        0%   { opacity: 0; transform: scale(0.96); }
        100% { opacity: 1; transform: scale(1); }
    }
    @keyframes slideInLeft {
        from { opacity: 0; transform: translateX(-16px); }
        to   { opacity: 1; transform: translateX(0); }
    }

    * { font-family: 'Segoe UI', 'Inter', sans-serif; }

    .stApp { background: #F5F5F5; }

    h1, h2, h3, h4, h5, h6 { color: #1A1A1A !important; }
    .stMarkdown, p, span, label, div { color: #2A2A2A; }

    .main-header {
        font-size: 2.3rem; font-weight: 700; color: #1A1A1A;
        text-align: center; margin-bottom: 0.2rem;
        animation: fadeIn 0.6s ease-out;
    }
    .sub-header {
        font-size: 1rem; color: #757575;
        text-align: center; margin-bottom: 1.5rem;
        animation: fadeIn 0.9s ease-out;
    }

    section[data-testid="stSidebar"] {
        background: #EAEAEA;
        border-right: 1px solid #D4D4D4;
        transition: all 0.3s ease;
    }
    section[data-testid="stSidebar"] * { color: #2A2A2A !important; }

    .stButton > button, .stDownloadButton > button {
        background: #4A4A4A;
        color: #FFFFFF !important;
        border: none;
        border-radius: 10px;
        padding: 0.55rem 1.4rem;
        font-weight: 500;
        width: 100%;
        transition: all 0.25s ease;
    }
    .stButton > button:hover, .stDownloadButton > button:hover {
        background: #6B6B6B;
        transform: translateY(-2px);
        box-shadow: 0 6px 16px rgba(0, 0, 0, 0.15);
    }
    .stButton > button:active { transform: translateY(0); }

    [data-testid="stMetric"] {
        background: #FFFFFF;
        border: 1px solid #D4D4D4;
        border-radius: 12px;
        padding: 0.9rem;
        animation: popIn 0.4s ease-out;
        transition: all 0.25s ease;
    }
    [data-testid="stMetric"]:hover {
        transform: translateY(-2px);
        box-shadow: 0 6px 16px rgba(0, 0, 0, 0.08);
    }
    [data-testid="stMetricValue"] {
        color: #1A1A1A !important;
        font-size: 1.5rem; font-weight: 700;
    }
    [data-testid="stMetricLabel"] { color: #757575 !important; }

    .stTabs [data-baseweb="tab-list"] {
        gap: 4px;
        background: #EAEAEA;
        padding: 4px;
        border-radius: 10px;
    }
    .stTabs [data-baseweb="tab"] {
        background: transparent;
        border-radius: 8px;
        color: #757575;
        font-weight: 500;
        padding: 0.5rem 1rem;
        transition: all 0.2s ease;
    }
    .stTabs [data-baseweb="tab"]:hover { background: #D4D4D4; }
    .stTabs [aria-selected="true"] {
        background: #FFFFFF !important;
        color: #1A1A1A !important;
        font-weight: 700;
        box-shadow: 0 2px 6px rgba(0, 0, 0, 0.08);
    }

    .streamlit-expanderHeader {
        background: #FFFFFF;
        border-radius: 8px;
        transition: all 0.2s ease;
    }
    .streamlit-expanderHeader:hover { background: #F0F0F0; }

    .result-card {
        text-align: center;
        padding: 2rem 1rem;
        background: linear-gradient(135deg, #FFFFFF 0%, #F0F0F0 100%);
        border-radius: 16px;
        border: 1px solid #D4D4D4;
        box-shadow: 0 6px 24px rgba(0, 0, 0, 0.08);
        animation: popIn 0.45s ease-out;
        margin: 0.5rem 0 1rem 0;
    }
    .result-label { color: #757575; font-size: 0.95rem; margin-bottom: 0.4rem; }
    .result-value { color: #1A1A1A; font-size: 3rem; font-weight: 700; line-height: 1.1; }
    .result-note  { color: #757575; font-size: 0.85rem; margin-top: 0.6rem; }

    .stSelectbox > div > div,
    .stTextInput > div > div > input,
    .stMultiSelect > div > div {
        background: #FFFFFF !important;
        border: 1px solid #D4D4D4 !important;
        border-radius: 8px !important;
        transition: border-color 0.2s ease;
    }
    .stSelectbox > div > div:hover,
    .stTextInput > div > div > input:hover {
        border-color: #757575 !important;
    }

    .stAlert {
        border-radius: 10px;
        border: 1px solid #D4D4D4;
        background: #FFFFFF;
        color: #2A2A2A;
        animation: slideInLeft 0.35s ease-out;
    }
</style>
""", unsafe_allow_html=True)


# ======================
# ФУНКЦИИ
# ======================
@st.cache_data
def load_file(file):
    try:
        name = getattr(file, "name", "").lower()
        if name.endswith(".csv"):
            return pd.read_csv(file)
        return pd.read_excel(file, engine="openpyxl")
    except Exception as e:
        st.error(f"Ошибка при чтении файла: {e}")
        return None


@st.cache_data
def make_demo_data():
    rng = np.random.default_rng(42)
    n = 200
    return pd.DataFrame({
        "Дата": pd.date_range("2024-01-01", periods=n, freq="D"),
        "Регион": rng.choice(["Москва", "СПб", "Казань", "Новосибирск", "Екатеринбург"], n),
        "Категория": rng.choice(["Электроника", "Одежда", "Продукты", "Книги"], n),
        "Продажи": rng.integers(1000, 50000, n),
        "Количество": rng.integers(1, 50, n),
        "Прибыль": rng.integers(-5000, 15000, n),
    })


def get_numeric_like_cols(df):
    """Столбцы, которые можно считать как числа (включая числа, хранящиеся как текст)."""
    result = []
    for col in df.columns:
        if pd.api.types.is_numeric_dtype(df[col]):
            result.append(col)
        else:
            converted = pd.to_numeric(df[col], errors="coerce")
            non_null = df[col].notna().sum()
            if non_null > 0 and converted.notna().sum() / non_null >= 0.8:
                result.append(col)
    return result


def get_categorical_cols(df):
    return df.select_dtypes(include=["object", "category", "bool"]).columns.tolist()


def to_excel_download(df):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        df.to_excel(writer, index=False, sheet_name="Данные")
    return output.getvalue()


# ======================
# БОКОВАЯ ПАНЕЛЬ
# ======================
with st.sidebar:
    st.markdown("### 📊 Excel Помощник")
    st.markdown("---")
    uploaded_file = st.file_uploader("Загрузите файл", type=["xlsx", "xls", "csv"])
    use_demo = st.button("▶️ Демо-данные", use_container_width=True)

    st.markdown("---")
    st.markdown("#### Как пользоваться")
    st.markdown("""
    1. **Загрузите** файл или демо-данные
    2. **Обзор** — таблица как в Excel
    3. **Расчёты** — выберите столбец и получите среднее/сумму
    4. **Графики** — сравнения по категориям
    5. **Данные** — поиск, фильтр, выгрузка
    """)


# ======================
# ЗАГОЛОВОК
# ======================
st.markdown('<p class="main-header">📊 Excel Помощник</p>', unsafe_allow_html=True)
st.markdown('<p class="sub-header">Быстрый анализ таблиц для офисной работы</p>', unsafe_allow_html=True)


# ======================
# ЗАГРУЗКА ДАННЫХ
# ======================
if "demo_loaded" not in st.session_state:
    st.session_state.demo_loaded = False
if use_demo:
    st.session_state.demo_loaded = True

df = None
if uploaded_file is not None:
    df = load_file(uploaded_file)
elif st.session_state.demo_loaded:
    df = make_demo_data()
    st.info("📌 Показаны демонстрационные данные. Загрузите свой файл в боковой панели.")

if df is None:
    st.markdown("""
    <div style='text-align:center; padding:3rem; animation: fadeIn 0.6s ease-out;'>
        <h3>👋 Добро пожаловать!</h3>
        <p style='color:#757575;'>Загрузите Excel или CSV-файл в боковой панели слева,<br>
        или нажмите <b>«Демо-данные»</b>, чтобы посмотреть, как всё работает.</p>
    </div>
    """, unsafe_allow_html=True)
    st.stop()

if df.empty:
    st.error("Файл пустой.")
    st.stop()

numeric_like = get_numeric_like_cols(df)
categorical_cols = get_categorical_cols(df)
datetime_cols = df.select_dtypes(include=["datetime64", "datetimetz"]).columns.tolist()


# ======================
# ВКЛАДКИ
# ======================
tab_overview, tab_calc, tab_charts, tab_data = st.tabs(
    ["📋 Обзор", "🧮 Расчёты", "📈 Графики", "🔍 Данные"]
)


# ========== ОБЗОР — только таблица ==========
with tab_overview:
    st.dataframe(df, use_container_width=True, height=680)


# ========== РАСЧЁТЫ ==========
with tab_calc:
    st.markdown("### Быстрые расчёты")

    if not numeric_like:
        st.warning("Числовых столбцов не найдено.")
    else:
        c1, c2 = st.columns(2)
        with c1:
            calc_col = st.selectbox("Столбец", numeric_like, key="calc_col")
        with c2:
            calc_op = st.selectbox(
                "Действие",
                ["Среднее", "Сумма", "Минимум", "Максимум", "Медиана", "Количество"],
                key="calc_op",
            )

        filter_col = st.selectbox(
            "Фильтр по столбцу (необязательно)",
            ["— без фильтра —"] + categorical_cols,
            key="calc_filter_col",
        )

        work_df = df
        filter_desc = "по всем строкам"
        if filter_col != "— без фильтра —":
            vals = sorted(df[filter_col].dropna().astype(str).unique().tolist())
            selected = st.multiselect(
                "Оставить значения", options=vals, default=vals, key="calc_filter_vals"
            )
            if selected:
                work_df = df[df[filter_col].astype(str).isin(selected)]
                filter_desc = f"{filter_col}: {', '.join(selected[:3])}"
                if len(selected) > 3:
                    filter_desc += f" +{len(selected) - 3}"

        # Принудительно числовой тип — защищает от строк с числами
        series = pd.to_numeric(work_df[calc_col], errors="coerce").dropna()

        if len(series) == 0:
            st.warning("Нет данных после фильтра.")
        else:
            stats = {
                "Среднее":    float(series.mean()),
                "Сумма":      float(series.sum()),
                "Минимум":    float(series.min()),
                "Максимум":   float(series.max()),
                "Медиана":    float(series.median()),
                "Количество": float(len(series)),
            }
            result = stats[calc_op]
            unique_n = int(series.nunique())

            warn_note = " · ⚠️ только 1 уникальное значение" if unique_n == 1 else ""

            st.markdown(f"""
            <div class="result-card">
                <div class="result-label">{calc_op} по столбцу <b>{calc_col}</b> ({filter_desc})</div>
                <div class="result-value">{result:,.2f}</div>
                <div class="result-note">
                    {len(series):,} строк · {unique_n:,} уникальных значений{warn_note}
                </div>
            </div>
            """, unsafe_allow_html=True)

            st.markdown("##### Вся статистика")
            cols = st.columns(6)
            for i, (name, val) in enumerate(stats.items()):
                with cols[i]:
                    st.metric(name, f"{val:,.2f}")


# ========== ГРАФИКИ ==========
with tab_charts:
    st.markdown("### Графики")

    if not numeric_like or not categorical_cols:
        st.warning("Нужны и числовые, и категориальные столбцы.")
    else:
        chart_type = st.selectbox(
            "Тип графика",
            ["Столбчатый (топ-N)", "Круговой (топ-N)", "Линейный"],
            key="chart_type",
        )

        c1, c2 = st.columns(2)
        with c1:
            x_options = (datetime_cols + categorical_cols) if chart_type == "Линейный" else categorical_cols
            x_col = st.selectbox("Категория (X)", x_options, key="x_col")
        with c2:
            y_col = st.selectbox("Число (Y)", numeric_like, key="y_col")

        agg_func = st.selectbox("Агрегация", ["Сумма", "Среднее"], key="chart_agg")
        top_n = st.slider("Показать топ-N категорий", 3, 30, 10, key="top_n")

        try:
            temp = df[[x_col, y_col]].copy()
            temp[y_col] = pd.to_numeric(temp[y_col], errors="coerce")
            temp = temp.dropna(subset=[y_col])

            agg_map = {"Сумма": "sum", "Среднее": "mean"}
            grouped = (
                temp.groupby(x_col)[y_col]
                .agg(agg_map[agg_func]).reset_index()
                .sort_values(y_col, ascending=False)
                .head(top_n)
            )

            if chart_type == "Столбчатый (топ-N)":
                fig = px.bar(
                    grouped, x=x_col, y=y_col,
                    title=f"{agg_func} {y_col} по {x_col}",
                    color=y_col, color_continuous_scale="Greys", text_auto=".2s",
                )
            elif chart_type == "Круговой (топ-N)":
                fig = px.pie(
                    grouped, names=x_col, values=y_col,
                    title=f"{agg_func} {y_col} по {x_col}",
                    color_discrete_sequence=px.colors.sequential.Greys_r,
                )
            else:
                grouped = grouped.sort_values(x_col)
                fig = px.line(
                    grouped, x=x_col, y=y_col,
                    title=f"{agg_func} {y_col} по {x_col}", markers=True,
                )

            fig.update_layout(
                height=500, plot_bgcolor="#FFFFFF",
                paper_bgcolor="#FFFFFF",
                font=dict(color="#2A2A2A"),
                title_font=dict(color="#1A1A1A", size=18),
            )
            fig.update_xaxes(tickangle=-45)
            st.plotly_chart(fig, use_container_width=True)

        except Exception as e:
            st.error(f"Не удалось построить график: {e}")


# ========== ДАННЫЕ ==========
with tab_data:
    st.markdown("### Поиск, фильтр и выгрузка")
    filtered_df = df.copy()

    search = st.text_input("🔍 Поиск по всем столбцам", placeholder="Введите текст или число...")
    if search:
        mask = filtered_df.astype(str).apply(
            lambda row: row.str.contains(search, case=False, na=False).any(), axis=1
        )
        filtered_df = filtered_df[mask]

    if categorical_cols:
        with st.expander("Фильтры по категориям", expanded=False):
            for col in categorical_cols[:6]:
                vals = sorted(df[col].dropna().astype(str).unique().tolist())
                sel = st.multiselect(col, options=vals, default=vals, key=f"f_{col}")
                if sel:
                    filtered_df = filtered_df[filtered_df[col].astype(str).isin(sel)]

    if numeric_like:
        with st.expander("Фильтры по числам", expanded=False):
            for col in numeric_like[:4]:
                s = pd.to_numeric(df[col], errors="coerce").dropna()
                if len(s) > 0:
                    mn, mx = float(s.min()), float(s.max())
                    if mn != mx:
                        r = st.slider(col, mn, mx, (mn, mx), key=f"n_{col}")
                        s_filt = pd.to_numeric(filtered_df[col], errors="coerce")
                        filtered_df = filtered_df[
                            (s_filt >= r[0]) & (s_filt <= r[1])
                        ]

    st.markdown("---")
    st.markdown(f"#### Найдено: **{len(filtered_df):,}** из {len(df):,} строк")
    st.dataframe(filtered_df, use_container_width=True, height=400)

    st.markdown("---")
    st.download_button(
        "💾 Скачать отфильтрованные данные",
        data=to_excel_download(filtered_df),
        file_name="filtered_data.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )


st.markdown("---")
st.markdown(
    "<div style='text-align:center; color:#757575; font-size:0.85rem;'>"
    "Excel Помощник · быстрый анализ таблиц</div>",
    unsafe_allow_html=True,
)
