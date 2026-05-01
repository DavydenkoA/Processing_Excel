from openpyxl import load_workbook
import re
from destination.final_processing import localized_time_format as frmtd_time


__all__ = ['get_date', 'get_open_time', 'get_close_time']


# Функция для проверки что поступающие данные являются датой
def is_date_regex(date_string):
    # Шаблон для YYYY.MM.DD
    pattern = r"^\d{4}.\d{2}.\d{2}$"
    return bool(re.match(pattern, date_string))


# Функция для проверки что поступающие данные являются временем
def is_time_regex(time_string):
    # Шаблон для HH.MM.SS
    pattern = r"^\d{2}.\d{2}.\d{2}$"
    return bool(re.match(pattern, time_string))


def get_date(source):
    # Загружаем исходный Excel файл 'source.xlsx' в память
    # wb_source - это объект рабочей книги (workbook)
    wb_source = load_workbook(source)

    # Выбираем активный (первый/текущий) лист из исходной книги
    # ws_source - это объект рабочего листа (worksheet)
    ws_source = wb_source.active

    # Определяем столбец для копирования из исходного файла
    # 'A' означает первый столбец (как в Excel: A, B, C, ...)
    source_column = 'B'  # Столбец для копирования из source

    # Указываем начальную строку для копирования
    # start_row = 2 означает, что пропускаем строку 1 (обычно там заголовки)
    start_row = 4        # Начальная строка (обычно 2, если 1 - заголовок)

    # Указываем максимальное количество строк для копирования
    # Будет скопировано 99 строк (со 2 по 100 включительно)
    max_row = 590  # Максимальное количество строк

    date_list = []
    # Начинаем цикл по строкам от start_row до max_row включительно
    # range(start_row, max_row + 1) создает последовательность чисел: 2, 3, 4, ..., 100
    for row in range(start_row, max_row + 1):
        # Формируем адрес ячейки в исходном файле
        # Например, для row=2: source_cell = 'A2'
        # для row=3: source_cell = 'A3' и т.д.
        source_cell = f'{source_column}{row}'

        if ws_source[source_cell].value and is_date_regex(ws_source[source_cell].value[0:10]):
            date_list.append(ws_source[source_cell].value[0:10])

    return date_list


def get_open_time(source):
    # Загружаем исходный Excel файл 'source.xlsx' в память
    # wb_source - это объект рабочей книги (workbook)
    wb_source = load_workbook(source)

    # Выбираем активный (первый/текущий) лист из исходной книги
    # ws_source - это объект рабочего листа (worksheet)
    ws_source = wb_source.active

    # Определяем столбец для копирования из исходного файла
    # 'A' означает первый столбец (как в Excel: A, B, C, ...)
    source_column = 'B'  # Столбец для копирования из source

    # Указываем начальную строку для копирования
    # start_row = 2 означает, что пропускаем строку 1 (обычно там заголовки)
    start_row = 4        # Начальная строка (обычно 2, если 1 - заголовок)

    # Указываем максимальное количество строк для копирования
    # Будет скопировано 99 строк (со 2 по 100 включительно)
    max_row = 590  # Максимальное количество строк

    op_time_list = []
    # Начинаем цикл по строкам от start_row до max_row включительно
    # range(start_row, max_row + 1) создает последовательность чисел: 2, 3, 4, ..., 100
    for row in range(start_row, max_row + 1):
        # Формируем адрес ячейки в исходном файле
        # Например, для row=2: source_cell = 'A2'
        # для row=3: source_cell = 'A3' и т.д.
        source_cell = f'{source_column}{row}'

        if ws_source[source_cell].value and is_time_regex(ws_source[source_cell].value[11:]):
            op_time_list.append(frmtd_time(ws_source[source_cell].value[11:]))

    return op_time_list


def get_close_time(source):
    # Загружаем исходный Excel файл 'source.xlsx' в память
    # wb_source - это объект рабочей книги (workbook)
    wb_source = load_workbook(source)

    # Выбираем активный (первый/текущий) лист из исходной книги
    # ws_source - это объект рабочего листа (worksheet)
    ws_source = wb_source.active

    # Определяем столбец для копирования из исходного файла
    # 'A' означает первый столбец (как в Excel: A, B, C, ...)
    source_column = 'K'  # Столбец для копирования из source

    # Указываем начальную строку для копирования
    # start_row = 2 означает, что пропускаем строку 1 (обычно там заголовки)
    start_row = 4  # Начальная строка (обычно 2, если 1 - заголовок)

    # Указываем максимальное количество строк для копирования
    # Будет скопировано 99 строк (со 2 по 100 включительно)
    max_row = 590  # Максимальное количество строк

    clsd_time_list = []
    # Начинаем цикл по строкам от start_row до max_row включительно
    # range(start_row, max_row + 1) создает последовательность чисел: 2, 3, 4, ..., 100
    for row in range(start_row, max_row + 1):
        # Формируем адрес ячейки в исходном файле
        # Например, для row=2: source_cell = 'A2'
        # для row=3: source_cell = 'A3' и т.д.
        source_cell = f'{source_column}{row}'

        if ws_source[source_cell].value and is_time_regex(ws_source[source_cell].value[11:]):
            clsd_time_list.append(frmtd_time(ws_source[source_cell].value[11:]))

    return clsd_time_list
