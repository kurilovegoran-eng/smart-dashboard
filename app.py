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
# СТИЛИ — единый цвет шрифтов, центрирование
# ======================
st.markdown("""
<style>
    html, body, [class*="css"], .stMarkdown {
        color: #1E3A5F;
        font-family: 'Segoe UI', 'Inter', sans-serif;
    }
    h1, h2, h3, h4, h5, h6 { color: #1E3A5F !important; font-weight: 600; }

    .main-header {
        font-size: 2.3rem; font-weight: 700; color: #1E3A5F;
        text-align: center; margin-bottom: 0.3rem;
        letter-spacing: -0.5px;
    }
    .sub-header {
        font-size: 1.05rem; color: #5A6A7A;
        text-align: center; margin-bottom: 2rem;
    }

    .stButton, .stDownloadButton { text-align: center; }
    .stButton > button, .stDownloadButton > button {
        display: inline-flex; margin: 0 auto;
        background-color: #1E3A5F; color: white;
        border: none; border-radius: 8px;
        padding: 0.5rem 1.5rem; font-weight: 500;
        transition: all 0.2s;
    }
    .stButton > button:hover, .stDownloadButton > button:hover {
        background-color: #2C5282; transform: translateY(-1px);
    }

    [data-testid="stMetricValue"] { color: #1E3A5F !important; font-size: 2rem; font-weight: 700; }
    [data-testid="stMetricLabel"] { color: #5A6A7A !important; }

    .stTabs [data-baseweb="tab"] { color: #5A6A7A; font-weight: 500; }
    .stTabs [aria-selected="true"] { color: #1E3A5F !important; font-weight: 700; }

    section[data-testid="stSidebar"] { background-color: #F0F4F8; }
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


def get_column_types(df):
    numeric_cols = df.select_dtypes(include="number").columns.tolist()
    categorical_cols = df.select_dtypes(include=["object", "category", "bool"]).columns.tolist()
    datetime_cols = df.select_dtypes(include=["datetime64", "datetimetz"]).columns.tolist()
    return numeric_cols, categorical_cols, datetime_cols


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
    st.markdown("#### 💡 Как работать")
    st.markdown("""
    1. **Загрузите** файл или демо
    2. **Обзор** — что в таблице
    3. **Расчёты** — выберите столбец и получите среднее/сумму
    4. **Графики** — сравнения по категориям
    5. **Данные** — поиск, фильтр и выгрузка
    """)


# ======================
# ЗАГОЛОВОК
# ======================
st.markdown('<p class="main-header">📊 Excel Помощник</p>', unsafe_allow_html=True)
st.markdown('<p class="sub-header">Быстрый анализ таблиц для офисной работы</p>', unsafe_allow_html=True)


# ======================
# ЗАГРУЗКА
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
    st.markdown("---")
    st.markdown("""
    <div style='text-align: center; padding: 2rem;'>
        <h3>👋 Добро пожаловать!</h3>
        <p>Загрузите Excel или CSV-файл в боковой панели слева<br>
        или нажмите <b>«Демо-данные»</b>, чтобы посмотреть, как всё работает.</p>
    </div>
    """, unsafe_allow_html=True)
    st.stop()

if df.empty:
    st.error("Файл пустой.")
    st.stop()

numeric_cols, categorical_cols, datetime_cols = get_column_types(df)


# ======================
# ВКЛАДКИ
# ======================
tab_overview, tab_calc, tab_charts, tab_data = st.tabs(
    ["📋 Обзор", "🧮 Расчёты", "📈 Графики", "🔍 Данные"]
)


# ========== ОБЗОР ==========
with tab_overview:
    st.markdown("### Основная информация")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Строк", f"{df.shape[0]:,}")
    c2.metric("Столбцов", df.shape[1])
    c3.metric("Числовых", len(numeric_cols))
    c4.metric("Пропусков", f"{int(df.isnull().sum().sum()):,}")

    st.markdown("---")
    col_left, col_right = st.columns(2)
    with col_left:
        st.markdown("#### Столбцы")
        info = pd.DataFrame({
            "Столбец": df.columns,
            "Тип": df.dtypes.astype(str),
            "Пропуски": df.isnull().sum().values,
        })
        st.dataframe(info, use_container_width=True, hide_index=True)
    with col_right:
        st.markdown("#### Числовая статистика")
        if numeric_cols:
            st.dataframe(df[numeric_cols].describe().round(2), use_container_width=True)
        else:
            st.info("Числовых столбцов не найдено")

    st.markdown("---")
    st.markdown("#### Первые строки")
    st.dataframe(df.head(20), use_container_width=True)


# ========== РАСЧЁТЫ ==========
with tab_calc:
    st.markdown("### Быстрые расчёты")
    st.markdown("Выберите столбец и действие — получите результат мгновенно.")

    if not numeric_cols:
        st.warning("В таблице нет числовых столбцов для расчётов.")
    else:
        col1, col2 = st.columns(2)
        with col1:
            calc_col = st.selectbox("Столбец для расчёта", numeric_cols, key="calc_col")
        with col2:
            calc_op = st.selectbox(
                "Что посчитать",
                ["Среднее", "Сумма", "Минимум", "Максимум", "Медиана", "Количество"],
                key="calc_op",
            )

        st.markdown("---")
        st.markdown("##### 🎯 Уточнить (необязательно)")
        filter_col = st.selectbox(
            "Ограничить по столбцу",
            ["— без фильтра —"] + categorical_cols,
            key="calc_filter_col",
        )

        work_df = df
        filter_desc = "по всем строкам"
        if filter_col != "— без фильтра —":
            unique_vals = sorted(df[filter_col].dropna().astype(str).unique().tolist())
            selected_vals = st.multiselect(
                "Оставить значения", options=unique_vals, default=unique_vals,
                key="calc_filter_vals",
            )
            if selected_vals:
                work_df = df[df[filter_col].astype(str).isin(selected_vals)]
                filter_desc = f"по {filter_col}: {', '.join(selected_vals[:3])}"
                if len(selected_vals) > 3:
                    filter_desc += f" +{len(selected_vals)-3}"

        series = work_df[calc_col].dropna()
        st.markdown("---")

        if len(series) == 0:
            st.warning("Нет данных после фильтра.")
        else:
            op_map = {
                "Среднее": series.mean(), "Сумма": series.sum(),
                "Минимум": series.min(), "Максимум": series.max(),
                "Медиана": series.median(), "Количество": len(series),
            }
            result = op_map[calc_op]
            st.markdown(f"""
            <div style="text-align: center; padding: 2rem;
                background: linear-gradient(135deg, #F0F4F8, #E2E8F0);
                border-radius: 16px; margin: 1rem 0;">
                <div style="color: #5A6A7A; font-size: 1rem; margin-bottom: 0.5rem;">
                    {calc_op} по столбцу <b>{calc_col}</b> ({filter_desc})
                </div>
                <div style="color: #1E3A5F; font-size: 3rem; font-weight: 700;">
                    {result:,.2f}
                </div>
                <div style="color: #5A6A7A; font-size: 0.9rem; margin-top: 0.5rem;">
                    на основе {len(series):,} строк
                </div>
            </div>
            """, unsafe_allow_html=True)

        st.markdown("---")
        st.markdown("##### 📊 Разбивка по категориям")
        if categorical_cols:
            group_col = st.selectbox("Сгруппировать по", categorical_cols, key="group_col")
            agg_func = st.selectbox("Агрегация", ["Сумма", "Среднее", "Количество"], key="agg_func")
            agg_map = {"Сумма": "sum", "Среднее": "mean", "Количество": "count"}
            grouped = (
                work_df.groupby(group_col)[calc_col]
                .agg(agg_map[agg_func]).reset_index()
                .sort_values(calc_col, ascending=False)
            )
            st.dataframe(grouped, use_container_width=True, hide_index=True)
        else:
            st.info("Нет категориальных столбцов для группировки.")


# ========== ГРАФИКИ ==========
with tab_charts:
    st.markdown("### Графики")
    st.markdown("Только корректные комбинации: категория + числовое значение.")

    if not numeric_cols or not categorical_cols:
        st.warning("Нужны и числовые, и категориальные столбцы.")
    else:
        chart_type = st.selectbox(
            "Тип графика",
            ["Столбчатый (топ-N)", "Круговой (топ-N)", "Линейный"],
            key="chart_type",
        )

        col1, col2 = st.columns(2)
        with col1:
            x_options = (datetime_cols + categorical_cols) if chart_type == "Линейный" else categorical_cols
            x_col = st.selectbox("Категория (X)", x_options, key="x_col")
        with col2:
            y_col = st.selectbox("Число (Y)", numeric_cols, key="y_col")

        agg_func = st.selectbox("Агрегация", ["Сумма", "Среднее"], key="chart_agg")
        agg_map = {"Сумма": "sum", "Среднее": "mean"}
        top_n = st.slider("Показать топ-N категорий", 3, 30, 10, key="top_n")

        st.markdown("---")
        try:
            grouped = (
                df.groupby(x_col)[y_col].agg(agg_map[agg_func]).reset_index()
                .sort_values(y_col, ascending=False).head(top_n)
            )

            if chart_type == "Столбчатый (топ-N)":
                fig = px.bar(
                    grouped, x=x_col, y=y_col,
                    title=f"{agg_func} {y_col} по {x_col} (топ-{top_n})",
                    color=y_col, color_continuous_scale="Blues", text_auto=".2s",
                )
            elif chart_type == "Круговой (топ-N)":
                fig = px.pie(
                    grouped, names=x_col, values=y_col,
                    title=f"{agg_func} {y_col} по {x_col} (топ-{top_n})",
                    color_discrete_sequence=px.colors.sequential.Blues_r,
                )
            else:
                grouped = grouped.sort_values(x_col)
                fig = px.line(
                    grouped, x=x_col, y=y_col,
                    title=f"{agg_func} {y_col} по {x_col}", markers=True,
                )

            fig.update_layout(
                height=500, plot_bgcolor="white",
                font=dict(color="#1E3A5F"),
                title_font=dict(color="#1E3A5F", size=18),
            )
            fig.update_xaxes(tickangle=-45)
            st.plotly_chart(fig, use_container_width=True)
        except Exception as e:
            st.error(f"Не удалось построить график: {e}")


# ========== ДАННЫЕ ==========
with tab_data:
    st.markdown("### Поиск, фильтр и выгрузка")
    filtered_df = df.copy()

    search = st.text_input(
        "🔍 Поиск по всем столбцам", placeholder="Введите текст или число...", key="search",
    )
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

    if numeric_cols:
        with st.expander("Фильтры по числам", expanded=False):
            for col in numeric_cols[:4]:
                mn, mx = df[col].min(), df[col].max()
                if pd.notna(mn) and pd.notna(mx) and mn != mx:
                    r = st.slider(col, float(mn), float(mx),
                                  (float(mn), float(mx)), key=f"n_{col}")
                    filtered_df = filtered_df[
                        (filtered_df[col] >= r[0]) & (filtered_df[col] <= r[1])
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
    "<div style='text-align: center; color: #5A6A7A; font-size: 0.85rem;'>"
    "Excel Помощник • быстрый анализ таблиц</div>",
    unsafe_allow_html=True,
)
