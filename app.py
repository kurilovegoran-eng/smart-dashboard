import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
from io import BytesIO

st.set_page_config(
    page_title="Excel Помощник",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ======================
# СТИЛИ — тёмно-серый фон, белый текст
# ======================
st.markdown("""
<style>
    @keyframes fadeIn { from { opacity: 0; } to { opacity: 1; } }
    @keyframes popIn { from { opacity: 0; transform: scale(0.97); } to { opacity: 1; transform: scale(1); } }

    * { font-family: 'Segoe UI', 'Inter', sans-serif; }

    .stApp { background: #2A2A2A; }
    .stApp * { color: #FFFFFF; }

    h1, h2, h3, h4, h5, h6 { color: #FFFFFF !important; }

    .main-header {
        font-size: 2rem; font-weight: 700; color: #FFFFFF;
        text-align: center; margin-bottom: 0.3rem;
        animation: fadeIn 0.5s ease-out;
    }
    .sub-header {
        font-size: 1rem; color: #B0B0B0;
        text-align: center; margin-bottom: 1.5rem;
        animation: fadeIn 0.8s ease-out;
    }

    section[data-testid="stSidebar"] {
        background: #1E1E1E;
        border-right: 1px solid #3D3D3D;
    }
    section[data-testid="stSidebar"] * { color: #FFFFFF !important; }

    .stButton > button, .stDownloadButton > button {
        background: #4A4A4A;
        color: #FFFFFF !important;
        border: 1px solid #5A5A5A;
        border-radius: 10px;
        padding: 0.55rem 1.4rem;
        font-weight: 500;
        width: 100%;
        transition: all 0.25s ease;
    }
    .stButton > button:hover, .stDownloadButton > button:hover {
        background: #5A5A5A;
        transform: translateY(-2px);
        box-shadow: 0 6px 16px rgba(0, 0, 0, 0.5);
    }

    [data-testid="stMetric"] {
        background: #3A3A3A;
        border: 1px solid #4A4A4A;
        border-radius: 12px;
        padding: 0.9rem;
        animation: popIn 0.4s ease-out;
        transition: all 0.25s ease;
    }
    [data-testid="stMetric"]:hover {
        transform: translateY(-2px);
        box-shadow: 0 6px 16px rgba(0, 0, 0, 0.5);
    }
    [data-testid="stMetricValue"] { color: #FFFFFF !important; font-size: 1.4rem; font-weight: 700; }
    [data-testid="stMetricLabel"] { color: #B0B0B0 !important; }

    .result-card {
        text-align: center;
        padding: 2rem 1rem;
        background: #3A3A3A;
        border-radius: 16px;
        border: 1px solid #4A4A4A;
        box-shadow: 0 6px 24px rgba(0, 0, 0, 0.4);
        animation: popIn 0.45s ease-out;
        margin: 0.5rem 0 1rem 0;
    }
    .result-label { color: #B0B0B0; font-size: 0.95rem; margin-bottom: 0.4rem; }
    .result-value { color: #FFFFFF; font-size: 2.6rem; font-weight: 700; line-height: 1.1; }
    .result-note  { color: #B0B0B0; font-size: 0.85rem; margin-top: 0.6rem; }

    /* Радио-меню в сайдбаре — как кликабельные карточки */
    section[data-testid="stSidebar"] div[role="radiogroup"] > label {
        background: #2A2A2A;
        border: 1px solid transparent;
        border-radius: 8px;
        padding: 0.55rem 0.9rem;
        margin-bottom: 0.35rem;
        transition: all 0.2s ease;
        cursor: pointer;
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] > label:hover {
        background: #3A3A3A;
        border-color: #5A5A5A;
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] > label:has(input:checked) {
        background: #4A4A4A;
        border-color: #6B6B6B;
    }

    /* Поля ввода */
    .stTextInput > div > div > input,
    .stTextArea > div > textarea {
        background: #3A3A3A !important;
        border: 1px solid #4A4A4A !important;
        color: #FFFFFF !important;
        border-radius: 8px !important;
    }

    .stAlert {
        background: #3A3A3A;
        border: 1px solid #4A4A4A;
        color: #FFFFFF;
        border-radius: 10px;
    }

    .stExpander {
        background: #3A3A3A;
        border: 1px solid #4A4A4A;
        border-radius: 10px;
    }

    hr { border-color: #3D3D3D; }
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


# ======================
# СОСТОЯНИЕ
# ======================
if "df" not in st.session_state:
    st.session_state.df = None
if "original_df" not in st.session_state:
    st.session_state.original_df = None
if "editor_key" not in st.session_state:
    st.session_state.editor_key = 0
if "last_file_id" not in st.session_state:
    st.session_state.last_file_id = None


# ======================
# САЙДБАР
# ======================
with st.sidebar:
    st.markdown("### Excel Помощник")
    st.markdown("---")

    uploaded_file = st.file_uploader("Загрузите файл", type=["xlsx", "xls", "csv"])

    if uploaded_file is not None:
        file_id = getattr(uploaded_file, "file_id", uploaded_file.name)
        if st.session_state.last_file_id != file_id:
            loaded = load_file(uploaded_file)
            if loaded is not None:
                st.session_state.df = loaded.copy()
                st.session_state.original_df = loaded.copy()
                st.session_state.last_file_id = file_id
                st.session_state.editor_key += 1

    if st.button("Демо-данные", use_container_width=True):
        demo = make_demo_data()
        st.session_state.df = demo.copy()
        st.session_state.original_df = demo.copy()
        st.session_state.editor_key += 1
        st.session_state.last_file_id = None

    st.markdown("---")
    st.markdown("### Разделы")

    section = st.radio(
        "Раздел",
        ["Обзор", "Расчёты", "Графики", "Редактирование"],
        label_visibility="collapsed",
        key="section_radio",
    )


# ======================
# ЗАГОЛОВОК
# ======================
st.markdown('<p class="main-header">Excel Помощник</p>', unsafe_allow_html=True)
st.markdown('<p class="sub-header">Быстрый анализ таблиц</p>', unsafe_allow_html=True)


# ======================
# ПРОВЕРКА ДАННЫХ
# ======================
df = st.session_state.df

if df is None:
    st.markdown("""
    <div style='text-align:center; padding:3rem;'>
        <h3>Добро пожаловать</h3>
        <p style='color:#B0B0B0;'>Загрузите Excel или CSV-файл в боковой панели,<br>
        или нажмите «Демо-данные».</p>
    </div>
    """, unsafe_allow_html=True)
    st.stop()

if df.empty:
    st.warning("Таблица пустая.")
    st.stop()

numeric_like = get_numeric_like_cols(df)
categorical_cols = get_categorical_cols(df)
datetime_cols = df.select_dtypes(include=["datetime64", "datetimetz"]).columns.tolist()


# ======================
# РАЗДЕЛЫ
# ======================

# ---------- ОБЗОР ----------
if section == "Обзор":
    st.dataframe(df, use_container_width=True, height=700)


# ---------- РАСЧЁТЫ ----------
elif section == "Расчёты":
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
            warn_note = " · только 1 уникальное значение" if unique_n == 1 else ""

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


# ---------- ГРАФИКИ ----------
elif section == "Графики":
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
                    text_auto=".2s",
                )
                fig.update_traces(marker_color="#8B8B8B")
            elif chart_type == "Круговой (топ-N)":
                gray_palette = ["#FFFFFF", "#E0E0E0", "#C0C0C0",
                                "#A0A0A0", "#808080", "#606060"]
                n = max(len(grouped), 1)
                colors = [gray_palette[i % len(gray_palette)] for i in range(n)]
                fig = px.pie(
                    grouped, names=x_col, values=y_col,
                    title=f"{agg_func} {y_col} по {x_col}",
                    color_discrete_sequence=colors,
                )
            else:
                grouped = grouped.sort_values(x_col)
                fig = px.line(
                    grouped, x=x_col, y=y_col,
                    title=f"{agg_func} {y_col} по {x_col}", markers=True,
                )
                fig.update_traces(
                    line=dict(color="#CCCCCC", width=3),
                    marker=dict(size=9, color="#FFFFFF", line=dict(color="#CCCCCC", width=1)),
                )

            fig.update_layout(
                height=520,
                plot_bgcolor="#3A3A3A",
                paper_bgcolor="#2A2A2A",
                font=dict(color="#FFFFFF"),
                title_font=dict(color="#FFFFFF", size=18),
            )
            fig.update_xaxes(tickangle=-45, color="#FFFFFF", gridcolor="#4A4A4A")
            fig.update_yaxes(color="#FFFFFF", gridcolor="#4A4A4A")
            st.plotly_chart(fig, use_container_width=True)

        except Exception as e:
            st.error(f"Не удалось построить график: {e}")


# ---------- РЕДАКТИРОВАНИЕ ----------
elif section == "Редактирование":
    st.markdown("### Редактирование таблицы")
    st.markdown("Меняйте ячейки, добавляйте и удаляйте строки. Изменения применятся во всех разделах.")

    edited_df = st.data_editor(
        df,
        use_container_width=True,
        num_rows="dynamic",
        key=f"editor_{st.session_state.editor_key}",
        height=600,
    )

    if edited_df is not None and not edited_df.equals(df):
        st.session_state.df = edited_df

    st.markdown("---")
    c1, c2, c3 = st.columns(3)
    c1.metric("Строк", f"{len(st.session_state.df):,}")
    c2.metric("Столбцов", len(st.session_state.df.columns))
    c3.metric("Пропусков", f"{int(st.session_state.df.isnull().sum().sum()):,}")

    st.markdown("---")
    if st.button("Сбросить изменения"):
        if st.session_state.original_df is not None:
            st.session_state.df = st.session_state.original_df.copy()
            st.session_state.editor_key += 1
            st.rerun()
