import pandas as pd

def writing_to_file(dest, data, target_columns, start_row=2):
    """
    Записывает данные в указанные столбцы Excel-файла, начиная с заданной строки.

    Параметры:
    - dest: путь к Excel-файлу;
    - data: список данных для записи (должен быть одинаковой длины для всех столбцов);
    - target_columns: список названий столбцов для записи;
    - start_row: номер строки для начала записи (по умолчанию 2 — пропускаем заголовок).
    """
    # Читаем файл
    df = pd.read_excel(dest)

    # Корректируем start_row для индексации pandas (начинается с 0)
    start_idx = start_row - 1

    # Проверяем, что все целевые столбцы существуют в файле
    # missing_cols = [col for col in target_columns if col not in df.columns]
    # if missing_cols:
    #     raise ValueError(f"Столбцы не найдены в файле: {missing_cols}")


    # Записываем данные в каждый указанный столбец
    for col in target_columns:
        # Определяем диапазон строк для записи
        end_idx = start_idx + len(data)

        # Если нужно, расширяем DataFrame
        if end_idx > len(df):
            additional_rows = end_idx - len(df)
            empty_data = {c: [''] * additional_rows for c in df.columns}
            df_empty = pd.DataFrame(empty_data)
            df = pd.concat([df, df_empty], ignore_index=True)

        # Записываем данные
        df.loc[start_idx:end_idx-1, col] = data

    # Сохраняем изменения
    df.to_excel(dest, index=False)
    print(f"Данные успешно записаны в столбцы {target_columns} файла {dest}")