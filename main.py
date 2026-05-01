"""
Пояснения к ключевым моментам
Кэширование prices_data. Вызов prices.get_prices(src_file) выполняется один раз. Это важно, если функция читает
большой файл или выполняет сложные вычисления. Повторные вызовы снизили бы производительность.

Соответствие list_parsers и list_dest_columns. Порядок элементов в обоих списках строго согласован: первый элемент
list_parsers записывается в столбец из первого элемента list_dest_columns. Нарушение порядка приведёт к ошибкам в
данных.

Назначение writer(). Функция writer(dst_file, data, column) берёт на себя всю работу с файлом: открывает dst_file,
записывает data в указанный column, сохраняет изменения.

Именование. Переменные названы так, чтобы сразу было понятно их назначение: src_file, dst_file, list_dest_columns,
list_parsers.
"""
from parse_xlsx import prices
from parse_xlsx import comission
from parse_xlsx import result
from parse_xlsx import date_time
from parse_xlsx import buy_sell
from parse_xlsx import volume
from parse_xlsx import ticker
from destination.final_processing import writing_to_file as writer


src_file = 'Source.xlsx'  # файл источник
dst_file = 'Destination.xlsx'  # целевой файл

# Если prices.get_prices(src_file) возвращает тяжёлый для вычисления результат, не стоит вызывать его 4 раза:
prices_data = prices.get_prices(src_file)

# Список целевых столбцов
list_dest_columns = ['A', 'C', 'D', 'E', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N']

# Список сборщиков данных
list_parsers = [date_time.get_date(src_file), date_time.get_open_time(src_file),
                date_time.get_close_time(src_file), ticker.get_ticker(src_file),
                buy_sell.get_buysell(src_file), volume.get_volume(src_file), prices_data['H_column'],
                prices_data['I_column'], prices_data['J_column'], prices_data['L_column'],
                comission.get_comission(src_file), result.get_result(src_file)]


def main():
    for index, parser in enumerate(list_parsers):
        writer(dst_file, parser, list_dest_columns[index])


main()
