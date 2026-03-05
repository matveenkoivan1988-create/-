import io
import openpyxl
import streamlit as st
from collections import defaultdict

# ================== ЧАСТЬ 1: ОСНОВНАЯ ОБРАБОТКА ==================
def basic_processing(wb):
    """Основная обработка файла (первые 7 шагов)"""
    ws = wb.active

    # Шаг 1: Вставить два столбца между A и B
    ws.insert_cols(2, 2)

    # Шаг 2: Заполнить столбец B
    ws['B1'] = "номер депеши "
    for row in range(2, ws.max_row + 1):
        cell_a = ws[f'A{row}'].value
        if cell_a and len(str(cell_a)) == 29:
            code = str(cell_a)
            ws[f'B{row}'] = code[16:20]

    # Шаг 3: Заполнить столбец C
    ws['C1'] = "вес "
    for row in range(2, ws.max_row + 1):
        cell_a = ws[f'A{row}'].value
        if cell_a and len(str(cell_a)) == 29:
            code = str(cell_a)
            try:
                weight = int(code[-4:]) / 10
                ws[f'C{row}'] = weight
            except:
                pass

    # Шаг 4: Заполнить столбец E
    ws['E1'] = "номер депеши "
    for row in range(2, ws.max_row + 1):
        cell_d = ws[f'D{row}'].value
        if cell_d and len(str(cell_d)) == 29:
            code = str(cell_d)
            ws[f'E{row}'] = code[16:20]

    # Шаг 5: Заполнить столбец F
    ws['F1'] = "вес "
    for row in range(2, ws.max_row + 1):
        cell_d = ws[f'D{row}'].value
        if cell_d and len(str(cell_d)) == 29:
            code = str(cell_d)
            try:
                weight = int(code[-4:]) / 10
                ws[f'F{row}'] = weight
            except:
                pass

    # Найти последнюю строку с кодом
    last_row = 1
    for row in range(2, ws.max_row + 1):
        cell_a = ws[f'A{row}'].value
        cell_d = ws[f'D{row}'].value
        if (cell_a and len(str(cell_a)) == 29) or (cell_d and len(str(cell_d)) == 29):
            last_row = row

    # Шаг 6: Общий вес
    start_row = last_row + 4
    ws[f'A{start_row}'] = "общий вес "
    total_weight = 0
    for row in range(2, ws.max_row + 1):
        weight_c = ws[f'C{row}'].value
        weight_f = ws[f'F{row}'].value
        if isinstance(weight_c, (int, float)):
            total_weight += weight_c
        if isinstance(weight_f, (int, float)):
            total_weight += weight_f
    ws[f'B{start_row}'] = total_weight

    # Шаг 7: Общее количество
    ws[f'A{start_row + 1}'] = "общее количество "
    total_count = 0
    for row in range(2, ws.max_row + 1):
        cell_a = ws[f'A{row}'].value
        cell_d = ws[f'D{row}'].value
        if cell_a and len(str(cell_a)) == 29:
            total_count += 1
        if cell_d and len(str(cell_d)) == 29:
            total_count += 1
    ws[f'B{start_row + 1}'] = total_count

    return wb, start_row

# ================== ЧАСТЬ 2: ТАБЛИЦА СТАТИСТИКИ ==================
def add_statistics_table(wb, summary_row):
    """Добавляет таблицу статистики"""
    ws = wb.active
    
    # Шаг 1: Создаем таблицу через 1 строку
    table_start_row = summary_row + 2

    # Заголовки таблицы
    headers = [
        "номер депеши ",
        "кол-во всего ",
        "кол-во посылки ", 
        "кол-во мешки ",
        "вес всего ",
        "вес посылки ",
        "вес мешки "
    ]

    for col_idx, header in enumerate(headers, start=1):
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        ws[f'{col_letter}{table_start_row}'] = header

    # Собираем уникальные номера депеш и данные
    depesh_codes = set()
    data_by_depesh = defaultdict(lambda: {'pos_count': 0, 'mesh_count': 0, 'pos_weight': 0.0, 'mesh_weight': 0.0})

    # Анализируем данные Посылок (столбцы A-C)
    for row in range(2, ws.max_row + 1):
        code = ws[f'A{row}'].value
        depesh = ws[f'B{row}'].value
        weight = ws[f'C{row}'].value
        
        if code and depesh and weight is not None:
            if isinstance(depesh, str) and len(depesh) == 4 and depesh.isdigit():
                depesh_codes.add(depesh)
                data_by_depesh[depesh]['pos_count'] += 1
                data_by_depesh[depesh]['pos_weight'] += float(weight)

    # Анализируем данные Мешков (столбцы D-F)
    for row in range(2, ws.max_row + 1):
        code = ws[f'D{row}'].value
        depesh = ws[f'E{row}'].value
        weight = ws[f'F{row}'].value
        
        if code and depesh and weight is not None:
            if isinstance(depesh, str) and len(depesh) == 4 and depesh.isdigit():
                depesh_codes.add(depesh)
                data_by_depesh[depesh]['mesh_count'] += 1
                data_by_depesh[depesh]['mesh_weight'] += float(weight)

    # Сортируем номера депеш
    sorted_depesh_codes = sorted(depesh_codes)

    # Заполняем таблицу
    for idx, depesh in enumerate(sorted_depesh_codes, start=1):
        table_row = table_start_row + idx
        data = data_by_depesh[depesh]
        
        # Шаг 2: Номер депеши
        ws[f'A{table_row}'] = depesh
        
        # Вычисляем итоговые значения
        total_count = data['pos_count'] + data['mesh_count']
        total_weight = data['pos_weight'] + data['mesh_weight']
        
        # Шаг 3-8: Заполнение ячеек
        ws[f'B{table_row}'] = total_count
        ws[f'C{table_row}'] = data['pos_count']
        ws[f'D{table_row}'] = data['mesh_count']
        ws[f'E{table_row}'] = total_weight
        ws[f'F{table_row}'] = data['pos_weight']
        ws[f'G{table_row}'] = data['mesh_weight']

    return wb

# ================== ИНТЕРФЕЙС STREAMLIT ==================
def main():
    st.set_page_config(page_title="Обработка Excel", page_icon="📊", layout="centered")
    
    st.title("📊 Обработка депеш Excel")
    st.markdown("Загрузите файл `.xlsx`, чтобы автоматически рассчитать веса и статистику.")
    
    uploaded_file = st.file_uploader("Выберите Excel файл", type=["xlsx"])
    
    if uploaded_file is not None:
        try:
            with st.spinner('Обработка файла...'):
                # Читаем файл в память
                wb = openpyxl.load_workbook(uploaded_file)
                
                # Этап 1
                wb, summary_row = basic_processing(wb)
                
                # Этап 2
                wb = add_statistics_table(wb, summary_row)
                
                # Сохраняем в буфер памяти
                output = io.BytesIO()
                wb.save(output)
                output.seek(0)
                
                st.success("✅ Файл успешно обработан!")
                
                # Кнопка скачивания
                st.download_button(
                    label="📥 Скачать обработанный файл",
                    data=output.getvalue(),
                    file_name="processed_final.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
                
        except Exception as e:
            st.error(f"❌ Ошибка при обработке: {e}")
            st.info("Убедитесь, что формат файла соответствует требованиям скрипта.")

if __name__ == "__main__":
    main()