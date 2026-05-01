from openpyxl import load_workbook

def append_data_to_excel(file_path, data, start_cell='A1', sheet_name=None):
    """
    Добавляет данные в существующий Excel‑файл.

    Параметры:
    - file_path: путь к файлу;
    - data: список списков (матрица данных) или список значений;
    - start_cell: начальная ячейка для записи (например, 'A1');
    - sheet_name: название листа (если None — активный лист).
    """
    # Открываем файл для редактирования
    wb = load_workbook(file_path)

    # Выбираем лист
    if sheet_name:
        ws = wb[sheet_name]
    else:
        ws = wb.active

    # Парсим начальную ячейку
    col_letter = ''.join(filter(str.isalpha, start_cell))
    row_number = int(''.join(filter(str.isdigit, start_cell)))

    # Конвертируем букву столбца в числовой индекс
    col_index = 0
    for c in col_letter:
        col_index = col_index * 26 + (ord(c.upper()) - ord('A') + 1)
    col_index -= 1  # Корректировка для 0‑индексации

    # Записываем данные
    if isinstance(data[0], list):  # Если данные — матрица
        for i, row in enumerate(data):
            for j, value in enumerate(row):
                ws.cell(row=row_number + i, column=col_index + j + 1, value=value)
    else:  # Если данные — одномерный список
        for i, value in enumerate(data):
            ws.cell(row=row_number + i, column=col_index + 1, value=value)

    # Сохраняем изменения
    wb.save(file_path)
    print(f"Данные записаны в файл {file_path}, начиная с ячейки {start_cell}")

# Пример использования
if __name__ == "__main__":
    new_data = [
        ['Продукт', 'Цена', 'Количество'],
        ['Яблоко', 50, 10],
        ['Банан', 30, 15],
        ['Апельсин', 40, 8]
    ]
    append_data_to_excel('example.xlsx', new_data, start_cell='B5', sheet_name='Лист1')