from openpyxl import load_workbook
import locale
from datetime import datetime


def localized_time_format(time_string, input_format='%H:%M:%S', locale_str='ru_RU.UTF-8'):
    # Пытаемся преобразовать строку времени в объект datetime
    try:
        dt = datetime.strptime(time_string, input_format)
        # Устанавливаем локаль для корректного отображения времени
        locale.setlocale(locale.LC_TIME, locale_str)
        # Возвращаем объект time, а не строку
        return dt.time()
    except (ValueError, locale.Error) as e:
        # Обрабатываем ошибки преобразования или установки локали
        print(f"Ошибка: {e}")
        return None


def locale_float_convert(value, locale_str='ru_RU.UTF-8'):
    """
        Использует локаль для корректного преобразования чисел.
        Внимание: может не работать в некоторых окружениях.
        """

    # Устанавливаем локаль (для русской локали)
    locale.setlocale(locale.LC_ALL, locale_str)
    # Преобразуем строку в число с учётом локали
    return locale.atof(value)


def writing_to_file(dest, data, col):

    # Загружаем целевой Excel файл 'destination.xlsx' в память
    # В этот файл будут копироваться данные
    wb_dest = load_workbook(dest, read_only=False, keep_vba=False)

    # Выбираем активный лист из целевой книги
    # На этот лист будут вставляться данные
    # ws_dest = wb_dest.active
    ws_dest = wb_dest['2025']  # или указываем явное название листа

    # Определяем столбец для вставки в целевой файл
    # 'C' означает третий столбец, данные будут помещены сюда
    dest_column = col  # Столбец для вставки в destination
    print(f'Обработка столбца: \033[96m{col}\033[0m')

    # Указываем начальную строку для вставки
    # start_row = 2 означает, что пропускаем строку 1 (обычно там заголовки)
    start_row = 2  # Начальная строка (обычно 2, если 1 - заголовок)

    # Начинаем цикл по строкам от start_row до max_row включительно
    # range(start_row, max_row + 1) создает последовательность чисел: 2, 3, 4, ..., 100
    for row in range(start_row, len(data) + 1):
        # Формируем адрес ячейки в целевом файле
        # Например, для row=2: dest_cell = 'C2'
        # для row=3: dest_cell = 'C3' и т.д.
        dest_cell = f'{dest_column}{row}'
        # Получаем значение из списка для текущей строки
        # Индекс в списке: row - start_row (для row=4 индекс=0, row=5 индекс=1 и т.д.)
        list_index = row - start_row

        if list_index < len(data):
            value_to_write = data[list_index]
        else:
            value_to_write = ""  # или None, или любое значение по умолчанию
            print(f"Предупреждение: индекс {list_index} выходит за пределы списка (длина {len(data)})")

        # Записываем значение в ячейку
        ws_dest[dest_cell].value = value_to_write

    # Сохраняем изменения в целевом файле
    # Важно: оригинальный файл будет перезаписан
    wb_dest.save(dest)
