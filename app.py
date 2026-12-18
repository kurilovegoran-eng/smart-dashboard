import streamlit as st
import pandas as pd
import plotly.express as px
from io import BytesIO

# ======================
# НАСТРОЙКИ СТРАНИЦЫ
# ======================
st.set_page_config(
    page_title="Smart Excel Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ======================
# СТИЛИ
# ======================
st.markdown("""
<style>
    .main-header {
        font-size: 2.2rem;
        font-weight: 700;
        color: #1E3A5F;
        margin-bottom: 0.3rem;
    }
    .sub-header {
        font-size: 1.1rem;
        color: #5A6A7A;
        margin-bottom: 1.5rem;
    }
</style>
""", unsafe_allow_html=True)


# ======================
# ФУНКЦИИ
# ======================
@st.cache_data
def load_excel(file):
    try:
        df = pd.read_excel(file, engine="openpyxl")
        return df
    except Exception as e:
        st.error(f"Ошибка при чтении файла: {e}")
        return None


def get_column_types(df):
    numeric_cols = df.select_dtypes(include=["int64", "float64"]).columns.tolist()
    categorical_cols = df.select_dtypes(include=["object", "category", "bool"]).columns.tolist()
    datetime_cols = df.select_dtypes(include=["datetime64"]).columns.tolist()
    
    for col in df.columns:
        if col not in datetime_cols and df[col].dtype == "object":
            try:
                pd.to_datetime(df[col], errors="raise")
                datetime_cols.append(col)
                if col in categorical_cols:
                    categorical_cols.remove(col)
            except:
                pass
    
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
    st.title("📊 Smart Dashboard")
    st.markdown("---")
    
    st.subheader("📁 Загрузка данных")
    uploaded_file = st.file_uploader(
        "Выберите Excel файл",
        type=["xlsx", "xls"],
        help="Поддерживаются файлы .xlsx и .xls"
    )
    
    st.markdown("---")
    st.markdown("### ℹ️ Как пользоваться")
    st.info("""
    1. Загрузите Excel-файл
    2. Изучите данные во вкладке «Обзор»
    3. Стройте графики во вкладке «Визуализация»
    4. Фильтруйте данные во вкладке «Фильтры»
    """)


# ======================
# ОСНОВНАЯ ЧАСТЬ
# ======================
st.markdown('<p class="main-header">📊 Smart Excel Dashboard</p>', unsafe_allow_html=True)
st.markdown('<p class="sub-header">Интерактивный дашборд для анализа бизнес-отчётов</p>', unsafe_allow_html=True)


if uploaded_file is None:
    st.markdown("---")
    st.markdown("""
    ### 👋 Добро пожаловать!
    
    Загрузите Excel-файл в боковой панели слева, чтобы начать работу.
    
    **Что умеет этот дашборд:**
    - Загрузка любых Excel-таблиц
    - Просмотр и анализ данных
    - Построение интерактивных графиков
    - Фильтрация по столбцам
    - Скачивание обработанных данных
    """)

else:
    df = load_excel(uploaded_file)
    
    if df is not None and not df.empty:
        numeric_cols, categorical_cols, datetime_cols = get_column_types(df)
        
        tab1, tab2, tab3 = st.tabs(["📋 Обзор данных", "📊 Визуализация", "🔍 Фильтры и таблица"])
        
        # ========== ВКЛАДКА 1: ОБЗОР ==========
        with tab1:
            st.subheader("Основная информация о данных")
            
            col1, col2, col3, col4, col5 = st.columns(5)
            col1.metric("Строк", f"{df.shape[0]:,}")
            col2.metric("Столбцов", df.shape[1])
            col3.metric("Числовые", len(numeric_cols))
            col4.metric("Категориальные", len(categorical_cols))
            col5.metric("Пропуски", f"{df.isnull().sum().sum():,}")
            
            st.markdown("---")
            
            col_left, col_right = st.columns(2)
            
            with col_left:
                st.markdown("#### Типы столбцов")
                type_info = pd.DataFrame({
                    "Столбец": df.columns,
                    "Тип данных": df.dtypes.astype(str),
                    "Пропуски": df.isnull().sum().values,
                    "Уникальных": [df[col].nunique() for col in df.columns]
                })
                st.dataframe(type_info, use_container_width=True, hide_index=True)
            
            with col_right:
                st.markdown("#### Числовые столбцы (статистика)")
                if numeric_cols:
                    st.dataframe(df[numeric_cols].describe().round(2), use_container_width=True)
                else:
                    st.info("Числовых столбцов не найдено")
            
            st.markdown("---")
            st.markdown("#### Предпросмотр данных")
            st.dataframe(df.head(50), use_container_width=True)
        
        # ========== ВКЛАДКА 2: ВИЗУАЛИЗАЦИЯ ==========
        with tab2:
            st.subheader("Построение графиков")
            
            if not numeric_cols and not categorical_cols:
                st.warning("Недостаточно данных для построения графиков")
            else:
                col1, col2 = st.columns(2)
                
                with col1:
                    chart_type = st.selectbox(
                        "Тип графика",
                        ["Столбчатый", "Линейный", "Круговой", "Точечный (Scatter)", "Гистограмма", "Box Plot"]
                    )
                
                with col2:
                    if chart_type in ["Столбчатый", "Линейный", "Точечный (Scatter)"]:
                        x_axis = st.selectbox("Ось X", df.columns.tolist())
                        y_axis = st.selectbox("Ось Y", numeric_cols if numeric_cols else df.columns.tolist())
                    elif chart_type == "Круговой":
                        x_axis = st.selectbox("Категория", categorical_cols if categorical_cols else df.columns.tolist())
                        y_axis = st.selectbox("Значение", numeric_cols if numeric_cols else df.columns.tolist())
                    elif chart_type in ["Гистограмма", "Box Plot"]:
                        x_axis = st.selectbox("Столбец", numeric_cols if numeric_cols else df.columns.tolist())
                        y_axis = None
                
                color_col = None
                if categorical_cols and chart_type not in ["Круговой", "Гистограмма"]:
                    use_color = st.checkbox("Раскрасить по категории")
                    if use_color:
                        color_col = st.selectbox("Столбец для цвета", categorical_cols)
                
                st.markdown("---")
                
                try:
                    if chart_type == "Столбчатый":
                        fig = px.bar(df, x=x_axis, y=y_axis, color=color_col, title=f"{y_axis} по {x_axis}")
                    elif chart_type == "Линейный":
                        fig = px.line(df, x=x_axis, y=y_axis, color=color_col, title=f"{y_axis} по {x_axis}")
                    elif chart_type == "Круговой":
                        pie_data = df.groupby(x_axis)[y_axis].sum().reset_index()
                        fig = px.pie(pie_data, names=x_axis, values=y_axis, title=f"{y_axis} по {x_axis}")
                    elif chart_type == "Точечный (Scatter)":
                        fig = px.scatter(df, x=x_axis, y=y_axis, color=color_col, title=f"{y_axis} vs {x_axis}")
                    elif chart_type == "Гистограмма":
                        fig = px.histogram(df, x=x_axis, nbins=30, title=f"Распределение {x_axis}")
                    elif chart_type == "Box Plot":
                        fig = px.box(df, y=x_axis, color=color_col, title=f"Box Plot: {x_axis}")
                    
                    fig.update_layout(height=500)
                    st.plotly_chart(fig, use_container_width=True)
                    
                except Exception as e:
                    st.error(f"Не удалось построить график: {e}")
                    st.info("Попробуйте выбрать другие столбцы")
        
        # ========== ВКЛАДКА 3: ФИЛЬТРЫ ==========
        with tab3:
            st.subheader("Фильтрация данных")
            
            filtered_df = df.copy()
            
            if categorical_cols:
                st.markdown("#### Фильтры по категориям")
                filter_cols = st.columns(min(3, len(categorical_cols)))
                
                for idx, col in enumerate(categorical_cols[:6]):
                    with filter_cols[idx % 3]:
                        unique_vals = sorted(df[col].dropna().unique().tolist())
                        selected = st.multiselect(
                            f"{col}",
                            options=unique_vals,
                            default=unique_vals,
                            key=f"filter_{col}"
                        )
                        if selected:
                            filtered_df = filtered_df[filtered_df[col].isin(selected)]
            
            if numeric_cols:
                st.markdown("#### Фильтры по числовым значениям")
                num_filter_cols = st.columns(min(3, len(numeric_cols)))
                
                for idx, col in enumerate(numeric_cols[:6]):
                    with num_filter_cols[idx % 3]:
                        min_val = float(df[col].min())
                        max_val = float(df[col].max())
                        if min_val != max_val:
                            range_val = st.slider(
                                f"{col}",
                                min_value=min_val,
                                max_value=max_val,
                                value=(min_val, max_val),
                                key=f"num_filter_{col}"
                            )
                            filtered_df = filtered_df[
                                (filtered_df[col] >= range_val[0]) & 
                                (filtered_df[col] <= range_val[1])
                            ]
            
            st.markdown("---")
            st.markdown(f"#### Результат: **{len(filtered_df):,}** строк из {len(df):,}")
            
            st.dataframe(filtered_df, use_container_width=True, height=400)
            
            st.download_button(
                label="💾 Скачать отфильтрованные данные (Excel)",
                data=to_excel_download(filtered_df),
                file_name="filtered_data.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
    
    else:
        st.error("Не удалось загрузить данные. Проверьте файл.")


st.markdown("---")
st.caption("Smart Excel Dashboard • Школьный проект")