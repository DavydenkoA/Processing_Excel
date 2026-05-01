from openpyxl import load_workbook
import re
from destination.final_processing import locale_float_convert as local


__all__ = ['get_comission']


# Функция для проверки что поступающие данные соответствуют шаблону
def is_comiss_regex(com):
    # Любое целое или дробное число, положительное или отрицательное
    pattern = r"^-?\d+(\.\d+)?$"
    return bool(re.match(pattern, com))


def get_comission(source):
    # Загружаем исходный Excel файл 'source.xlsx' в память
    # wb_source - это объект рабочей книги (workbook)
    wb_source = load_workbook(source)

    # Выбираем активный (первый/текущий) лист из исходной книги
    # ws_source - это объект рабочего листа (worksheet)
    ws_source = wb_source.active

    # Определяем столбец для копирования из исходного файла
    # 'A' означает первый столбец (как в Excel: A, B, C, ...)
    source_column = 'M'  # Столбец для копирования из source

    # Указываем начальную строку для копирования
    # start_row = 2 означает, что пропускаем строку 1 (обычно там заголовки)
    start_row = 4  # Начальная строка (обычно 2, если 1 - заголовок)

    # Указываем максимальное количество строк для копирования
    # Будет скопировано 99 строк (со 2 по 100 включительно)
    max_row = 590  # Максимальное количество строк

    comiss_list = []
    # Начинаем цикл по строкам от start_row до max_row включительно
    # range(start_row, max_row + 1) создает последовательность чисел: 2, 3, 4, ..., 100
    for row in range(start_row, max_row + 1):
        # Формируем адрес ячейки в исходном файле
        # Например, для row=2: source_cell = 'A2'
        # для row=3: source_cell = 'A3' и т.д.
        source_cell = f'{source_column}{row}'

        if ws_source[source_cell].value and is_comiss_regex(ws_source[source_cell].value):
            # Преобразуем строку в число с учётом локали и добавление в список с заменной '.' на ','
            comiss_list.append(local(ws_source[source_cell].value.replace('.', ',')))

    return comiss_list
