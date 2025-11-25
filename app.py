import streamlit as st
import pandas as pd
from pathlib import Path
from openpyxl import load_workbook
import io
from datetime import datetime
import re

# Настройка страницы
st.set_page_config(
    page_title="Анализ платежных документов",
    page_icon="💰",
    layout="wide"
)

# Стили
st.markdown("""
<style>
    .main-header {
        font-size: 2.5rem;
        font-weight: bold;
        color: #1f77b4;
        margin-bottom: 1rem;
    }
    .step-header {
        font-size: 1.5rem;
        font-weight: bold;
        color: #2ca02c;
        margin-top: 2rem;
        margin-bottom: 1rem;
    }
    .info-box {
        background-color: #d1ecf1;
        color: #0c5460;
        padding: 1rem;
        border-radius: 0.5rem;
        border-left: 4px solid #17a2b8;
    }
    .success-box {
        background-color: #d4edda;
        color: #155724;
        padding: 1rem;
        border-radius: 0.5rem;
        border-left: 4px solid #28a745;
    }
    .error-box {
        background-color: #f8d7da;
        color: #721c24;
        padding: 1rem;
        border-radius: 0.5rem;
        border-left: 4px solid #dc3545;
    }
</style>
""", unsafe_allow_html=True)

# Инициализация session state
if 'payment_files' not in st.session_state:
    st.session_state.payment_files = []
if 'rpv_files' not in st.session_state:
    st.session_state.rpv_files = []
if 'payment_preview' not in st.session_state:
    st.session_state.payment_preview = None
if 'rpv_preview' not in st.session_state:
    st.session_state.rpv_preview = None
if 'processing_results' not in st.session_state:
    st.session_state.processing_results = None

# Функции обработки
def generate_column_options():
    """Генерирует список букв столбцов от A до ZZ"""
    columns = ['']
    # Одиночные буквы A-Z
    for i in range(26):
        columns.append(chr(65 + i))
    # Двойные буквы AA-ZZ
    for i in range(26):
        for j in range(26):
            columns.append(chr(65 + i) + chr(65 + j))
    return columns

def column_letter_to_index(col_letter):
    """Преобразует букву столбца (A, B, AA, AB и т.д.) в числовой индекс (1, 2, 27, 28 и т.д.)"""
    if not col_letter:
        return None
    
    index = 0
    for char in col_letter:
        index = index * 26 + (ord(char.upper()) - ord('A') + 1)
    return index

def get_column_names(file_bytes, max_rows=20):
    """Получить названия столбцов из первых строк файла"""
    wb = load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb.active
    
    columns = {}
    for row_idx in range(1, min(max_rows + 1, ws.max_row + 1)):
        for col_idx in range(1, min(30, ws.max_column + 1 if ws.max_column else 30)):
            cell_value = ws.cell(row=row_idx, column=col_idx).value
            if cell_value and isinstance(cell_value, str):
                col_letter = ws.cell(row=row_idx, column=col_idx).column_letter
                if col_letter not in columns:
                    columns[col_letter] = []
                columns[col_letter].append(str(cell_value)[:50])
    
    wb.close()
    return columns

def preview_file_data(file_bytes, max_rows=20):
    """Предпросмотр данных из файла, начиная с найденного заголовка"""
    wb = load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb.active
    
    # Находим строку с заголовками
    header_row = find_header_row(ws)
    start_row = header_row if header_row > 0 else 1
    
    # Определяем количество столбцов для отображения
    # Проверяем все столбцы, которые есть в файле
    max_col = ws.max_column if ws.max_column else 50
    last_filled_col = 0
    
    # Проверяем все столбцы до максимального в листе
    for col_idx in range(1, max_col + 1):
        has_data = False
        # Проверяем больше строк (до 100) чтобы точно найти данные
        check_rows = min(100, ws.max_row + 1)
        for row_idx in range(start_row, min(start_row + check_rows, ws.max_row + 1)):
            value = ws.cell(row=row_idx, column=col_idx).value
            if value is not None and str(value).strip() and str(value).strip() != 'None':
                has_data = True
                break
        
        if has_data:
            last_filled_col = col_idx
    
    # Используем все заполненные столбцы, минимум 10
    columns_to_show = max(last_filled_col, 10)
    
    data = []
    # Читаем от заголовка + еще max_rows строк
    for row_idx in range(start_row, min(start_row + max_rows, ws.max_row + 1)):
        row = []
        for col_idx in range(1, columns_to_show + 1):
            value = ws.cell(row=row_idx, column=col_idx).value
            # Конвертируем все в строки для совместимости с Arrow
            row.append(str(value) if value is not None else "")
        data.append(row)
    
    wb.close()
    
    # Создаем DataFrame
    if data:
        df = pd.DataFrame(data)
        df.columns = [f"Столбец {chr(65+i) if i < 26 else chr(65+(i//26-1))+chr(65+(i%26))}" for i in range(len(df.columns))]
        # Явно указываем тип string для всех колонок
        for col in df.columns:
            df[col] = df[col].astype(str)
        return df
    return None

def validate_iin(value):
    """Проверка валидности ИИН"""
    if value is None:
        return False
    
    iin_str = str(value).strip().replace(' ', '').replace('.0', '')
    
    if not iin_str.isdigit():
        return False
    
    return len(iin_str) == 12

def validate_suma(value):
    """Проверка валидности суммы"""
    if value is None:
        return False
    
    try:
        float_val = float(value)
        return float_val > 0
    except (ValueError, TypeError):
        return False

def find_header_row(ws, keywords=['ИИН', 'иин', 'ФИО', 'фио', 'Сумма', 'сумма', 'Период', 'период', 'Всего', 'всего']):
    """Находит строку с заголовками по ключевым словам и проверяет наличие данных ниже"""
    # Проверяем первые 100 строк для больших файлов (19000-50000 строк)
    for row_idx in range(1, min(100, ws.max_row + 1)):
        keyword_count = 0
        keyword_positions = []
        
        # Считаем сколько ключевых слов в строке
        for col_idx in range(1, min(30, ws.max_column + 1 if ws.max_column else 30)):
            cell_value = ws.cell(row=row_idx, column=col_idx).value
            if cell_value and isinstance(cell_value, str):
                cell_lower = cell_value.lower().strip()
                # Проверяем наличие ключевых слов
                for keyword in keywords:
                    if keyword.lower() == cell_lower or (len(cell_lower) < 20 and keyword.lower() in cell_lower):
                        keyword_count += 1
                        keyword_positions.append(col_idx)
                        break
        
        # Заголовок должен содержать минимум 2 ключевых слова (например, ИИН и Сумма)
        if keyword_count >= 2:
            # Проверяем, есть ли данные в следующих 5 строках
            has_valid_data = False
            for check_row in range(row_idx + 1, min(row_idx + 6, ws.max_row + 1)):
                valid_cells = 0
                
                for col_idx in range(1, min(10, ws.max_column + 1 if ws.max_column else 10)):
                    cell_value = ws.cell(row=check_row, column=col_idx).value
                    if cell_value:
                        value_str = str(cell_value).strip()
                        # Проверяем, что это не пустая строка и не ключевые слова
                        if value_str and len(value_str) > 0:
                            # Пропускаем если это снова ключевые слова
                            is_keyword = False
                            value_lower = value_str.lower()
                            for kw in keywords:
                                if kw.lower() in value_lower:
                                    is_keyword = True
                                    break
                            
                            if not is_keyword:
                                # Проверяем наличие цифр или букв (реальные данные)
                                if any(c.isdigit() for c in value_str) or any(c.isalpha() for c in value_str):
                                    valid_cells += 1
                
                # Если в строке есть хотя бы 2 заполненные ячейки - считаем что есть данные
                if valid_cells >= 2:
                    has_valid_data = True
                    break
            
            # Если под заголовком есть данные - это правильный заголовок
            if has_valid_data:
                return row_idx
    
    return 0  # Если не нашли заголовки, начинаем с первой строки

def parse_payment_with_config(file_bytes, config, year=None):
    """Парсинг платежного файла с пользовательской конфигурацией"""
    wb = load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb.active
    
    result = {}
    
    # Получаем индексы столбцов
    iin_col = None
    fio_col = None
    suma_col = None
    period_col = None
    
    if config['iin_column']:
        iin_col = column_letter_to_index(config['iin_column'])
    if config['fio_column']:
        fio_col = column_letter_to_index(config['fio_column'])
    if config['suma_column']:
        suma_col = column_letter_to_index(config['suma_column'])
    if config.get('period_column'):
        period_col = column_letter_to_index(config['period_column'])
    
    # Динамически находим строку с заголовками
    header_row = find_header_row(ws)
    start_row = header_row + 1 if header_row > 0 else 1
    
    # Переменная для хранения текущего периода (последняя найденная дата выше)
    current_period = None
    
    # Функция для проверки, является ли строка датой/периодом (а не ФИО)
    def is_period_text(text):
        """Проверяет, содержит ли текст признаки даты/периода"""
        if not text:
            return False
        text_str = str(text).strip()
        if not text_str:
            return False
        
        # Проверяем наличие года (20XX)
        import re
        has_year = bool(re.search(r'20\d{2}', text_str))
        
        # Проверяем наличие чисел (даты содержат числа)
        has_numbers = bool(re.search(r'\d', text_str))
        
        # Проверяем отсутствие типичных признаков ФИО
        # ФИО обычно не содержат символы № или "от"
        has_date_markers = ('№' in text_str or 'от' in text_str or 
                           'платеж' in text_str.lower() or 
                           'зарплат' in text_str.lower())
        
        # Это период, если есть год ИЛИ есть маркеры даты
        return has_year or has_date_markers
    
    for row_idx in range(start_row, ws.max_row + 1):
        iin = None
        fio = None
        suma = None
        period = None
        
        # Если указан столбец периода, проверяем есть ли там значение
        if period_col:
            period = ws.cell(row=row_idx, column=period_col).value
            # Если нашли новый период/дату - обновляем текущий период
            # НО проверяем, что это действительно дата, а не ФИО
            if period and str(period).strip() and is_period_text(period):
                current_period = str(period).strip()
        
        if iin_col:
            iin = ws.cell(row=row_idx, column=iin_col).value
        if fio_col:
            fio = ws.cell(row=row_idx, column=fio_col).value
        if suma_col:
            suma = ws.cell(row=row_idx, column=suma_col).value
        
        # Валидация
        if not validate_iin(iin) or not validate_suma(suma):
            continue
        
        # Проверяем соответствие года ПЕРЕД обработкой записи
        if year and current_period:
            import re
            year_match = re.search(r'20\d{2}', current_period)
            if year_match:
                period_year = year_match.group()
                if period_year != str(year):
                    # Дата не соответствует выбранному году - пропускаем эту запись
                    continue
        
        iin_str = str(iin).strip().replace(' ', '').replace('.0', '')
        
        if iin_str not in result:
            # Парсим ФИО
            fio_parts = str(fio).split() if fio else []
            result[iin_str] = {
                'Фамилия': fio_parts[0].upper() if len(fio_parts) > 0 else "",
                'Имя': fio_parts[1].upper() if len(fio_parts) > 1 else "",
                'Отчество': fio_parts[2].title() if len(fio_parts) > 2 else "",
                'ИИН': iin_str,
                'Общая сумма за год': 0.0,
                'Количество платежей': 0,
                'Периоды': [],
                'Суммы по годам': {}  # Новое: разбивка по годам
            }
        
        suma_val = float(suma)
        result[iin_str]['Общая сумма за год'] += suma_val
        result[iin_str]['Количество платежей'] += 1
        
        # Добавляем текущий период (ближайшую дату выше) для этого ИИН
        if current_period:
            # Извлекаем год из периода (предполагаем формат содержит год)
            # Пытаемся найти 4 цифры подряд (год)
            import re
            year_match = re.search(r'20\d{2}', current_period)
            
            # Сохраняем сам найденный период
            if current_period not in result[iin_str]['Периоды']:
                result[iin_str]['Периоды'].append(current_period)
            
            if year_match:
                extracted_year = year_match.group()
                if extracted_year not in result[iin_str]['Суммы по годам']:
                    result[iin_str]['Суммы по годам'][extracted_year] = 0.0
                result[iin_str]['Суммы по годам'][extracted_year] += suma_val
    
    wb.close()
    return result

def parse_rpv_with_config(file_bytes, config):
    """Парсинг РПВ с пользовательской конфигурацией"""
    wb = load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb.active
    
    result = {}
    
    # Получаем индексы столбцов
    iin_col = None
    fio_col = None
    suma_col = None
    
    if config.get('iin_column'):
        iin_col = column_letter_to_index(config['iin_column'])
    if config.get('fio_column'):
        fio_col = column_letter_to_index(config['fio_column'])
    if config['suma_column']:
        suma_col = column_letter_to_index(config['suma_column'])
    
    # Динамически находим строку с заголовками
    header_row = find_header_row(ws)
    start_row = header_row + 1 if header_row > 0 else 1
    
    for row_idx in range(start_row, ws.max_row + 1):
        iin = None
        fio = None
        suma = None
        
        if iin_col:
            iin = ws.cell(row=row_idx, column=iin_col).value
        if fio_col:
            fio = ws.cell(row=row_idx, column=fio_col).value
        if suma_col:
            suma = ws.cell(row=row_idx, column=suma_col).value
        
        # Валидация суммы обязательна
        if not validate_suma(suma):
            continue
        
        # Если есть ИИН - используем его
        if validate_iin(iin):
            iin_str = str(iin).strip().replace(' ', '').replace('.0', '')
            # Сохраняем и сумму, и полное ФИО
            result[('iin', iin_str)] = {
                'suma': float(suma),
                'fio': str(fio) if fio else ""
            }
        # Если нет ИИН, но есть ФИО - используем ФИО
        elif fio:
            # Нормализуем ФИО: берем первые 2 слова и приводим к верхнему регистру
            fio_parts = str(fio).split()
            if len(fio_parts) >= 2:
                normalized_fio = f"{fio_parts[0].upper()} {fio_parts[1].upper()}"
                result[('fio', normalized_fio)] = {
                    'suma': float(suma),
                    'fio': str(fio)  # Сохраняем полное ФИО
                }
    
    wb.close()
    return result

# Заголовок
st.markdown('<div class="main-header">💰 Анализ платежных документов и РПВ</div>', unsafe_allow_html=True)

# Боковая панель - настройки организации
with st.sidebar:
    st.markdown("### ⚙️ Настройки")
    organization_name = st.text_input(
        "Название организации",
        value="Моя организация",
        help="Введите название организации для отчета"
    )
    
    year = st.selectbox(
        "Выберите год",
        options=[2025, 2024, 2023, 2022, 2021, 2020],
        index=0
    )
    
    st.markdown("---")
    st.markdown("### 📊 Статистика")
    if st.session_state.payment_files:
        st.metric("Файлов платежек", len(st.session_state.payment_files))
    if st.session_state.rpv_files:
        st.metric("Файлов РПВ", len(st.session_state.rpv_files))

# Основной интерфейс - вкладки
tab1, tab2, tab3, tab4 = st.tabs(["📄 Платежки", "📋 РПВ", "🔧 Обработка", "📊 Результаты"])

# ==================== ВКЛАДКА 1: ПЛАТЕЖКИ ====================
with tab1:
    st.markdown('<div class="step-header">Шаг 1: Загрузка платежных документов</div>', unsafe_allow_html=True)
    
    st.markdown('<div class="info-box">Загрузите один или несколько файлов Excel с платежными документами</div>', unsafe_allow_html=True)
    
    uploaded_payments = st.file_uploader(
        "Выберите файлы платежек",
        type=['xlsx', 'xls'],
        accept_multiple_files=True,
        key='payment_uploader'
    )
    
    if uploaded_payments:
        st.session_state.payment_files = uploaded_payments
        st.success(f"✅ Загружено файлов: {len(uploaded_payments)}")
        
        # Выбор файла для предпросмотра
        selected_payment_file = st.selectbox(
            "Выберите файл для настройки",
            options=range(len(uploaded_payments)),
            format_func=lambda x: uploaded_payments[x].name
        )
        
        if st.button("🔍 Предпросмотр файла", key='preview_payment'):
            file_bytes = uploaded_payments[selected_payment_file].read()
            st.session_state.payment_preview = preview_file_data(file_bytes)
            uploaded_payments[selected_payment_file].seek(0)  # Сброс позиции
        
        if st.session_state.payment_preview is not None:
            st.markdown("#### 👀 Предпросмотр данных")
            st.write(st.session_state.payment_preview)
            
            st.markdown("#### 🎯 Настройка столбцов")
            
            col1, col2, col3 = st.columns(3)
            
            with col1:
                payment_iin_col = st.selectbox(
                    "Столбец ИИН",
                    options=generate_column_options(),
                    index=0,
                    key='payment_iin_col'
                )
            
            with col2:
                payment_fio_col = st.selectbox(
                    "Столбец ФИО",
                    options=generate_column_options(),
                    index=0,
                    key='payment_fio_col'
                )
            
            with col3:
                payment_suma_col = st.selectbox(
                    "Столбец Сумма",
                    options=generate_column_options(),
                    index=0,
                    key='payment_suma_col'
                )
            
            # Дополнительный столбец для периода
            col5, col6 = st.columns(2)
            with col5:
                payment_period_col = st.selectbox(
                    "Столбец Период (необязательно)",
                    options=generate_column_options(),
                    index=0,
                    key='payment_period_col',
                    help="Если в платежке указан месяц/период"
                )
            
            if payment_iin_col and payment_suma_col:
                st.session_state.payment_config = {
                    'iin_column': payment_iin_col,
                    'fio_column': payment_fio_col,
                    'suma_column': payment_suma_col,
                    'period_column': payment_period_col if payment_period_col else None
                }
                st.markdown('<div class="success-box">✅ Конфигурация платежек сохранена</div>', unsafe_allow_html=True)

# ==================== ВКЛАДКА 2: РПВ ====================
with tab2:
    st.markdown('<div class="step-header">Шаг 2: Загрузка РПВ</div>', unsafe_allow_html=True)
    
    st.markdown('<div class="info-box">Загрузите один или несколько файлов РПВ для сопоставления</div>', unsafe_allow_html=True)
    
    uploaded_rpv = st.file_uploader(
        "Выберите файлы РПВ",
        type=['xlsx', 'xls'],
        accept_multiple_files=True,
        key='rpv_uploader'
    )
    
    if uploaded_rpv:
        st.session_state.rpv_files = uploaded_rpv
        st.success(f"✅ Загружено файлов: {len(uploaded_rpv)}")
        
        # Выбор файла для предпросмотра
        selected_rpv_file = st.selectbox(
            "Выберите файл для настройки",
            options=range(len(uploaded_rpv)),
            format_func=lambda x: uploaded_rpv[x].name
        )
        
        if st.button("🔍 Предпросмотр файла", key='preview_rpv'):
            file_bytes = uploaded_rpv[selected_rpv_file].read()
            st.session_state.rpv_preview = preview_file_data(file_bytes)
            uploaded_rpv[selected_rpv_file].seek(0)
        
        if st.session_state.rpv_preview is not None:
            st.markdown("#### 👀 Предпросмотр данных")
            st.write(st.session_state.rpv_preview)
            
            st.markdown("#### 🎯 Настройка столбцов")
            
            col1, col2 = st.columns(2)
            
            with col1:
                rpv_iin_col = st.selectbox(
                    "Столбец ИИН (необязательно)",
                    options=generate_column_options(),
                    index=0,
                    key='rpv_iin_col',
                    help="Оставьте пустым, если сопоставление по ФИО"
                )
            
            with col2:
                rpv_suma_col = st.selectbox(
                    "Столбец Сумма",
                    options=generate_column_options(),
                    index=0,
                    key='rpv_suma_col'
                )
            
            # Дополнительный столбец для ФИО
            col4, col5 = st.columns(2)
            with col4:
                rpv_fio_col = st.selectbox(
                    "Столбец ФИО (если нет ИИН)",
                    options=generate_column_options(),
                    index=0,
                    key='rpv_fio_col',
                    help="Используется если нет столбца ИИН"
                )
            
            if (rpv_iin_col or rpv_fio_col) and rpv_suma_col:
                st.session_state.rpv_config = {
                    'iin_column': rpv_iin_col if rpv_iin_col else None,
                    'fio_column': rpv_fio_col if rpv_fio_col else None,
                    'suma_column': rpv_suma_col
                }
                st.markdown('<div class="success-box">✅ Конфигурация РПВ сохранена</div>', unsafe_allow_html=True)

# ==================== ВКЛАДКА 3: ОБРАБОТКА ====================
with tab3:
    st.markdown('<div class="step-header">Шаг 3: Обработка данных</div>', unsafe_allow_html=True)
    
    # Проверка готовности
    ready_to_process = (
        st.session_state.payment_files and 
        st.session_state.rpv_files and 
        hasattr(st.session_state, 'payment_config') and 
        hasattr(st.session_state, 'rpv_config')
    )
    
    if not ready_to_process:
        st.markdown('<div class="error-box">⚠️ Необходимо загрузить файлы и настроить столбцы на предыдущих вкладках</div>', unsafe_allow_html=True)
    else:
        st.markdown('<div class="success-box">✅ Все готово к обработке!</div>', unsafe_allow_html=True)
        
        col1, col2 = st.columns([2, 1])
        with col1:
            st.markdown(f"""
            **Параметры обработки:**
            - Организация: {organization_name}
            - Год: {year}
            - Файлов платежек: {len(st.session_state.payment_files)}
            - Файлов РПВ: {len(st.session_state.rpv_files)}
            """)
        
        if st.button("🚀 Запустить обработку", type="primary", use_container_width=True):
            progress_bar = st.progress(0)
            status_text = st.empty()
            
            try:
                # Обработка платежек
                status_text.text("Обработка платежных документов...")
                all_payments = {}
                
                for idx, payment_file in enumerate(st.session_state.payment_files):
                    file_bytes = payment_file.read()
                    file_data = parse_payment_with_config(file_bytes, st.session_state.payment_config, year=year)
                    payment_file.seek(0)
                    
                    # Объединяем данные
                    for iin, data in file_data.items():
                        if iin not in all_payments:
                            all_payments[iin] = data
                        else:
                            all_payments[iin]['Общая сумма за год'] += data['Общая сумма за год']
                            all_payments[iin]['Количество платежей'] += data['Количество платежей']
                            # Объединяем периоды
                            for period in data.get('Периоды', []):
                                if period not in all_payments[iin]['Периоды']:
                                    all_payments[iin]['Периоды'].append(period)
                            # Объединяем суммы по годам
                            for year, suma in data.get('Суммы по годам', {}).items():
                                if year not in all_payments[iin]['Суммы по годам']:
                                    all_payments[iin]['Суммы по годам'][year] = 0.0
                                all_payments[iin]['Суммы по годам'][year] += suma
                    
                    progress_bar.progress((idx + 1) / (len(st.session_state.payment_files) + len(st.session_state.rpv_files)))
                
                # Обработка РПВ
                status_text.text("Обработка РПВ...")
                all_rpv = {}
                
                for idx, rpv_file in enumerate(st.session_state.rpv_files):
                    file_bytes = rpv_file.read()
                    file_data = parse_rpv_with_config(file_bytes, st.session_state.rpv_config)
                    rpv_file.seek(0)
                    
                    all_rpv.update(file_data)
                    
                    progress = (len(st.session_state.payment_files) + idx + 1) / (len(st.session_state.payment_files) + len(st.session_state.rpv_files))
                    progress_bar.progress(progress)
                
                # Создание итогового DataFrame
                status_text.text("Формирование отчета...")
                
                result_data = []
                processed_rpv_keys = set()
                
                # Шаг 1: Обрабатываем все записи из платежек
                for iin, payment_data in all_payments.items():
                    # Пытаемся найти совпадение в РПВ
                    # Сначала по ИИН
                    rpv_data = all_rpv.get(('iin', iin), None)
                    rpv_key = ('iin', iin) if rpv_data is not None else None
                    
                    # Если не нашли по ИИН, пробуем по ФИО (первые 2 слова)
                    if rpv_data is None:
                        fio_key = f"{payment_data['Фамилия']} {payment_data['Имя']}"
                        rpv_data = all_rpv.get(('fio', fio_key), None)
                        if rpv_data is not None:
                            rpv_key = ('fio', fio_key)
                    
                    # Отмечаем, что эту запись РПВ уже обработали
                    if rpv_key:
                        processed_rpv_keys.add(rpv_key)
                    
                    rpv_suma = rpv_data['suma'] if rpv_data else None
                    discrepancy = None
                    discrepancy_pct = None
                    status = "Нет в РПВ"
                    
                    if rpv_suma is not None:
                        discrepancy = rpv_suma - payment_data['Общая сумма за год']
                        discrepancy_pct = (discrepancy / rpv_suma * 100) if rpv_suma > 0 else 0
                        status = "Совпадает" if abs(discrepancy) < 1 else "Расхождение"
                    
                    # Форматируем периоды
                    periods_str = ", ".join(payment_data.get('Периоды', [])) if payment_data.get('Периоды') else ""
                    
                    # Форматируем суммы по годам
                    years_breakdown = payment_data.get('Суммы по годам', {})
                    years_str = ", ".join([f"{year}: {suma:,.2f} тг" for year, suma in sorted(years_breakdown.items())])
                    
                    result_data.append({
                        'Фамилия': payment_data['Фамилия'],
                        'Имя': payment_data['Имя'],
                        'Отчество': payment_data['Отчество'],
                        'ИИН': iin,
                        'Общая сумма за год': payment_data['Общая сумма за год'],
                        'Количество платежей': payment_data['Количество платежей'],
                        'Периоды': periods_str,
                        'Разбивка по годам': years_str,
                        'РПВ: Всего выплачено': rpv_suma,
                        'Расхождение (тг)': discrepancy,
                        'Расхождение (%)': discrepancy_pct,
                        'Статус': status
                    })
                
                # Шаг 2: Добавляем записи, которые есть только в РПВ (не найдены в платежках)
                for rpv_key, rpv_data in all_rpv.items():
                    if rpv_key not in processed_rpv_keys:
                        key_type, key_value = rpv_key
                        rpv_suma = rpv_data['suma']
                        full_fio = rpv_data.get('fio', '')
                        
                        if key_type == 'iin':
                            iin = key_value
                            # Парсим ФИО из РПВ
                            if full_fio:
                                fio_parts = full_fio.split()
                                fio_parts = (fio_parts + ["", "", ""])[:3]
                            else:
                                fio_parts = ["", "", ""]
                        else:  # key_type == 'fio'
                            # Парсим полное ФИО из РПВ
                            if full_fio:
                                fio_parts = full_fio.split()
                                fio_parts = (fio_parts + ["", "", ""])[:3]
                            else:
                                fio_parts = key_value.split()
                                if len(fio_parts) >= 2:
                                    fio_parts = [fio_parts[0], fio_parts[1], ""]
                                else:
                                    fio_parts = fio_parts + ["", ""]
                            iin = ""  # Неизвестный ИИН
                        
                        result_data.append({
                            'Фамилия': fio_parts[0],
                            'Имя': fio_parts[1],
                            'Отчество': fio_parts[2],
                            'ИИН': iin,
                            'Общая сумма за год': 0,
                            'Количество платежей': 0,
                            'Периоды': "",
                            'Разбивка по годам': "",
                            'РПВ: Всего выплачено': rpv_suma,
                            'Расхождение (тг)': rpv_suma,  # Вся сумма РПВ - это расхождение
                            'Расхождение (%)': 100.0,
                            'Статус': "Нет в платежках"
                        })
                
                result_df = pd.DataFrame(result_data)
                result_df = result_df.sort_values('Фамилия')
                
                st.session_state.processing_results = result_df
                
                progress_bar.progress(1.0)
                status_text.text("✅ Обработка завершена!")
                
                st.balloons()
                
            except Exception as e:
                st.error(f"❌ Ошибка при обработке: {str(e)}")
                status_text.text("")
                progress_bar.empty()

# ==================== ВКЛАДКА 4: РЕЗУЛЬТАТЫ ====================
with tab4:
    st.markdown('<div class="step-header">Шаг 4: Результаты и экспорт</div>', unsafe_allow_html=True)
    
    if st.session_state.processing_results is None:
        st.markdown('<div class="info-box">ℹ️ Результаты появятся после обработки данных на вкладке "Обработка"</div>', unsafe_allow_html=True)
    else:
        df = st.session_state.processing_results
        
        # Статистика
        col1, col2, col3, col4 = st.columns(4)
        
        with col1:
            st.metric("Всего сотрудников", len(df))
        with col2:
            total_payments = df['Общая сумма за год'].sum()
            st.metric("Сумма платежек", f"{total_payments:,.0f} тг")
        with col3:
            total_rpv = df['РПВ: Всего выплачено'].sum()
            st.metric("Сумма РПВ", f"{total_rpv:,.0f} тг")
        with col4:
            discrepancies = len(df[df['Статус'] == 'Расхождение'])
            st.metric("Расхождений", discrepancies)
        
        # Фильтры
        st.markdown("#### 🔍 Фильтры")
        col1, col2 = st.columns(2)
        
        with col1:
            filter_status = st.multiselect(
                "Фильтр по статусу",
                options=df['Статус'].unique(),
                default=df['Статус'].unique()
            )
        
        with col2:
            search_name = st.text_input("Поиск по ФИО или ИИН")
        
        # Применение фильтров
        filtered_df = df[df['Статус'].isin(filter_status)]
        
        if search_name:
            mask = (
                filtered_df['Фамилия'].str.contains(search_name, case=False, na=False) |
                filtered_df['Имя'].str.contains(search_name, case=False, na=False) |
                filtered_df['Отчество'].str.contains(search_name, case=False, na=False) |
                filtered_df['ИИН'].str.contains(search_name, case=False, na=False)
            )
            filtered_df = filtered_df[mask]
        
        # Отображение таблицы
        st.markdown("#### 📋 Результаты")
        
        # Заполняем None значения нулями для корректного форматирования
        display_df = filtered_df.copy()
        numeric_cols = ['Общая сумма за год', 'РПВ: Всего выплачено', 'Расхождение (тг)', 'Расхождение (%)']
        for col in numeric_cols:
            if col in display_df.columns:
                display_df[col] = display_df[col].fillna(0)
        
        st.write(
            display_df.style.format({
                'Общая сумма за год': '{:,.2f}',
                'РПВ: Всего выплачено': '{:,.2f}',
                'Расхождение (тг)': '{:,.2f}',
                'Расхождение (%)': '{:.2f}%'
            })
        )
        
        # Экспорт
        st.markdown("#### 💾 Экспорт результатов")
        
        col1, col2 = st.columns(2)
        
        with col1:
            # Excel экспорт
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                filtered_df.to_excel(writer, index=False, sheet_name=str(year))
            
            excel_data = output.getvalue()
            
            st.download_button(
                label="📥 Скачать Excel",
                data=excel_data,
                file_name=f"{organization_name}_{year}_consolidated.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        
        with col2:
            # CSV экспорт
            csv_data = filtered_df.to_csv(index=False).encode('utf-8-sig')
            
            st.download_button(
                label="📥 Скачать CSV",
                data=csv_data,
                file_name=f"{organization_name}_{year}_consolidated.csv",
                mime="text/csv"
            )

# Подвал
st.markdown("---")
st.markdown("""
<div style='text-align: center; color: #666; padding: 1rem;'>
    💰 Анализ платежных документов v1.0 | Создано с помощью Streamlit
</div>
""", unsafe_allow_html=True)
