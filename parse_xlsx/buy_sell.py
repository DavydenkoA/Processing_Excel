from openpyxl import load_workbook


__all__ = ['get_buysell']


def get_buysell(source):
    # Загружаем исходный Excel файл 'source.xlsx' в память
    # wb_source - это объект рабочей книги (workbook)
    wb_source = load_workbook(source)

    # Выбираем активный (первый/текущий) лист из исходной книги
    # ws_source - это объект рабочего листа (worksheet)
    ws_source = wb_source.active

    # Определяем столбец для копирования из исходного файла
    # 'A' означает первый столбец (как в Excel: A, B, C, ...)
    source_column = 'E'  # Столбец для копирования из source

    # Указываем начальную строку для копирования
    # start_row = 2 означает, что пропускаем строку 1 (обычно там заголовки)
    start_row = 4  # Начальная строка (обычно 2, если 1 - заголовок)

    # Указываем максимальное количество строк для копирования
    # Будет скопировано 99 строк (со 2 по 100 включительно)
    max_row = 590  # Максимальное количество строк

    bs_list = []
    # Начинаем цикл по строкам от start_row до max_row включительно
    # range(start_row, max_row + 1) создает последовательность чисел: 2, 3, 4, ..., 100
    for row in range(start_row, max_row + 1):
        # Формируем адрес ячейки в исходном файле
        # Например, для row=2: source_cell = 'A2'
        # для row=3: source_cell = 'A3' и т.д.
        source_cell = f'{source_column}{row}'

        if ws_source[source_cell].value == 'buy' or ws_source[source_cell].value == 'sell':
            bs_list.append(ws_source[source_cell].value)

    return bs_list
