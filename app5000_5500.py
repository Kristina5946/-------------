import streamlit as st
import pandas as pd
import numpy as np
import io # Добавлен для работы с буфером Excel

# --- 1. Основная логика подбора цены ---
def find_best_price(S):
    """
    Находит целую цену C (от 5 до 5500), при которой разница
    между S и C * ROUND(S/C, 3) меньше 1.
    """
    min_diff = 1 # Условие: разница должна быть < 1
    best_C = None
    
    # Перебираем все возможные целые цены от 5000 до 5500
    for C in range(5000, 5501):
        # 1. Вычисляем вес W и округляем до 3 знаков
        # np.round() используется для точного округления
        W_rounded = np.round(S / C, 3) 
        
        # 2. Вычисляем проверочную сумму
        S_check = C * W_rounded
        
        # 3. Вычисляем разницу (S_check - S для "минусового формата" или просто разницы)
        difference = S_check - S
        
        # 4. Проверяем условие: абсолютная разница должна быть меньше 1
        if abs(difference) < min_diff:
            # Найдена первая подходящая цена, возвращаем ее и останавливаем перебор
            best_C = C
            best_W = W_rounded
            best_Diff = difference 
            return best_C, best_W, best_Diff
            
    # Если ни одна цена не подошла (крайне маловероятно)
    return None, None, None

# --- 2. Интерфейс Streamlit ---
st.set_page_config(page_title="Подбор Цены для Бухгалтерии", layout="wide")
st.title("🛒 Автоматический Подбор Цены и Веса")
st.markdown("Загрузите файл с данными, и приложение подберет **целую цену** (от 5000 до 5500) для каждой суммы так, чтобы итоговая разница была **меньше 1**. Результат будет выгружен в Excel-файле.")

uploaded_file = st.file_uploader("Загрузить файл Excel (.xlsx) или CSV (с колонкой 'Сумма')", type=["csv", "xlsx"])

if uploaded_file is not None:
    # Загрузка данных
    try:
        if uploaded_file.name.endswith('.csv'):
            # Предполагаем, что разделитель — запятая, но может потребоваться 'sep=';'
            df = pd.read_csv(uploaded_file, sep=',') 
        else: # .xlsx
            df = pd.read_excel(uploaded_file)
            
        # Очистка имен колонок от пробелов и поиск 'Сумма'
        df.columns = df.columns.str.strip()
        
        if 'Сумма' not in df.columns:
            st.error("⚠️ Ошибка: В файле не найдена колонка с названием **'Сумма'**. Проверьте название.")
            st.stop()
        
        # Преобразование данных и очистка
        df['Сумма'] = pd.to_numeric(df['Сумма'], errors='coerce')
        df.dropna(subset=['Сумма'], inplace=True)
        
        st.subheader("Исходные данные")
        st.dataframe(df.head())
        
        # Инициализация новых колонок
        df['Цена'] = None
        df['Вес'] = None
        df['Разница'] = None
        
        with st.spinner('🤖 Идет подбор цен для всех строк...'):
            # Применение функции подбора к каждой строке
            results = df['Сумма'].apply(lambda S: find_best_price(S))
            
            # Заполнение новых колонок результатами
            df[['Цена', 'Вес', 'Разница']] = pd.DataFrame(results.tolist(), index=df.index)
        
        st.success("✅ Подбор завершен! Проверьте результат.")
        
        # Форматирование для вывода
        df_output = df.copy()
        df_output['Сумма'] = df_output['Сумма'].round(2)
        df_output['Вес'] = df_output['Вес'].round(3)
        df_output['Разница'] = df_output['Разница'].round(5) 
        
        st.subheader("Результат")
        st.dataframe(df_output)

        # --- 3. Возможность скачивания в XLSX ---
        # Кэширование данных для повышения производительности
        @st.cache_data
        def convert_df_to_excel(df):
            # Используем буфер для создания файла в памяти
            output = io.BytesIO()
            # Записываем DataFrame в буфер как Excel-файл
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, sheet_name='Результат')
            # Возвращаем байт-содержимое
            return output.getvalue() 

        excel_data = convert_df_to_excel(df_output)

        st.download_button(
            label="📥 Скачать результат в Excel (.xlsx) файле",
            data=excel_data,
            file_name='result_prices.xlsx',
            mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        )
        
    except Exception as e:
        st.error(f"Произошла ошибка при обработке файла. Убедитесь, что формат файла корректен и колонка 'Сумма' существует. Ошибка: {e}")