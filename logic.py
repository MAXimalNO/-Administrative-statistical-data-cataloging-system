import os
import pandas as pd
import re
import zipfile
import time
import shutil
import openpyxl
from copy import copy

def sanitize_filename(name):
    """Очищает имя файла или листа от недопустимых символов, заменяя их на подчеркивания."""
    return re.sub(r'[<>:"/\\|?*]', '_', str(name))

def load_product_list():
    """
    Загружает словарь номенклатуры и единиц измерения из файла product_list.txt.
    Возвращает словарь, где ключ — номенклатура, значение — единица измерения.
    Обрабатывает ошибки чтения файла и возвращает пустой словарь при ошибке.
    """
    product_list_path = os.path.join(os.path.dirname(__file__), "product_list.txt")
    product_dict = {}
    try:
        with open(product_list_path, 'r', encoding='utf-8') as f:
            for line in f:
                parts = line.strip().split(';')
                if len(parts) >= 3:
                    nomenclature = parts[1].strip().replace(';', ',')
                    product_dict[nomenclature] = parts[2].strip()
    except Exception as e:
        print(f"Ошибка при чтении product_list.txt: {e}")
    return product_dict

def extract_and_save_info(excel_filepath, folder, base_name):
    """
    Извлекает информацию (год, номенклатуру, единицу измерения) из ячеек B1, B2 или A1 Excel-файла.
    Сохраняет извлеченные данные в сопутствующий txt-файл с именем {base_name}_info.txt.
    Возвращает кортеж: (успех, год, номенклатура, единица измерения).
    """
    try:
        df = pd.read_excel(excel_filepath, sheet_name=0, header=None)
        year_cell = df.iloc[0, 1] if df.shape[0] > 0 and df.shape[1] > 1 else None
        nomen_cell = df.iloc[1, 1] if df.shape[0] > 1 and df.shape[1] > 1 else None

        if pd.isna(year_cell) and pd.isna(nomen_cell):
            product_dict = load_product_list()
            a1_cell = df.iloc[0, 0] if df.shape[0] > 0 and df.shape[1] > 0 else "Неизвестно"
            if pd.isna(a1_cell) or str(a1_cell).strip() == "":
                year = "Неизвестно"
                nomenclature = "Неизвестно"
                measure = "Неизвестно"
            else:
                a1_text = str(a1_cell).strip()
                year_match = re.search(r'\d{4}', a1_text)
                year = year_match.group() if year_match else "Неизвестно"
                nomenclature_match = re.search(r'по продукции\s+(.+)', a1_text)
                nomenclature = nomenclature_match.group(1).strip() if nomenclature_match else a1_text
                original_nomenclature = nomenclature
                nomenclature_for_search = nomenclature.replace(';', ',')
                measure = product_dict.get(nomenclature_for_search, "Неизвестно")
                nomenclature = original_nomenclature
        else:
            year_match = re.search(r'\d{4}', str(year_cell))
            year = year_match.group() if year_match else "Неизвестно"
            nomen_parts = str(nomen_cell).rsplit(', ', 1)
            nomenclature = nomen_parts[0].strip() if nomen_parts else "Неизвестно"
            measure = nomen_parts[1].strip() if len(nomen_parts) > 1 else "Неизвестно"

        info_filename = f"{base_name}_info.txt"
        info_filepath = os.path.join(folder, info_filename)

        # Перезаписываем txt файл с актуальными данными
        with open(info_filepath, 'w', encoding='utf-8') as info_file:
            info_file.write(f"Год: {year}\n")
            info_file.write(f"Номенклатура: {nomenclature}\n")
            info_file.write(f"Мера исчисления: {measure}\n")

        return True, year, nomenclature, measure
    except Exception as e:
        print(f"Ошибка при извлечении информации для {base_name}: {e}")
        return False, "Неизвестно", "Неизвестно", "Неизвестно"

def process_excel_files(folder):
    """
    Обрабатывает все Excel-файлы в указанной папке:
    1. Разделяет многостраничные Excel-файлы на отдельные файлы для каждого листа.
    2. Создает или обновляет сопутствующие txt-файлы с информацией.
    Удаляет исходные многостраничные файлы после успешного разделения.
    """
    os.makedirs(folder, exist_ok=True)

    # Шаг 1: Разделение многостраничных Excel-файлов
    for filename in os.listdir(folder):
        if filename.endswith(('.xlsx', '.xls')):
            filepath = os.path.join(folder, filename)
            base_name = os.path.splitext(filename)[0]
            # Проверяем, не является ли файл уже разделённым
            if not any(f.startswith(base_name + "_Sheet") for f in os.listdir(folder)):
                try:
                    excel_file = pd.ExcelFile(filepath)
                    if len(excel_file.sheet_names) > 1:
                        success = True
                        temp_files = []
                        wb = openpyxl.load_workbook(filepath)
                        for i, sheet_name in enumerate(excel_file.sheet_names, 1):
                            try:
                                source_sheet = wb[sheet_name]
                                new_wb = openpyxl.Workbook()
                                new_sheet = new_wb.active
                                new_sheet.title = sheet_name
                                for row in source_sheet.iter_rows():
                                    for cell in row:
                                        new_cell = new_sheet.cell(row=cell.row, column=cell.column, value=cell.value)
                                        if cell.has_style:
                                            new_cell.font = copy(cell.font)
                                            new_cell.border = copy(cell.border)
                                            new_cell.fill = copy(cell.fill)
                                            new_cell.number_format = copy(cell.number_format)
                                            new_cell.protection = copy(cell.protection)
                                            new_cell.alignment = copy(cell.alignment)
                                for key, dimension in source_sheet.row_dimensions.items():
                                    new_sheet.row_dimensions[key] = copy(dimension)
                                for key, dimension in source_sheet.column_dimensions.items():
                                    new_sheet.column_dimensions[key] = copy(dimension)
                                new_sheet.merged_cells.ranges = []
                                for merged_range in source_sheet.merged_cells.ranges:
                                    new_sheet.merged_cells.add(str(merged_range))
                                new_sheet.sheet_format = copy(source_sheet.sheet_format)
                                new_sheet.sheet_properties = copy(source_sheet.sheet_properties)
                                new_sheet.views = source_sheet.views
                                new_sheet.protection = copy(source_sheet.protection)
                                sanitized_sheet_name = sanitize_filename(sheet_name)
                                new_filename = f"{base_name}_Sheet{i}_{sanitized_sheet_name}.xlsx"
                                new_filepath = os.path.join(folder, new_filename)
                                new_wb.save(new_filepath)
                                new_wb.close()
                                temp_files.append(new_filepath)
                            except Exception as e:
                                print(f"Ошибка при разделении листа {sheet_name} в файле {filename}: {e}")
                                success = False
                                break
                        wb.close()
                        excel_file.close()
                        if not success:
                            for temp_file in temp_files:
                                if os.path.exists(temp_file):
                                    try:
                                        os.remove(temp_file)
                                    except PermissionError:
                                        print(f"Не удалось удалить временный файл {temp_file}: Файл занят.")
                            continue
                        try:
                            os.remove(filepath)
                        except PermissionError as e:
                            print(f"PermissionError при удалении {filepath}: {e}. Пропускаем.")
                            continue
                    excel_file.close()
                except Exception as e:
                    print(f"Ошибка при обработке файла {filename}: {e}")
                    continue

    # Шаг 2: Обновление txt файлов для всех Excel-файлов
    for filename in os.listdir(folder):
        if filename.endswith(('.xlsx', '.xls')):
            excel_filepath = os.path.join(folder, filename)
            base_name = os.path.splitext(filename)[0]
            extract_and_save_info(excel_filepath, folder, base_name)

def process_uploaded_file_core(file_path, folder, overwrite=False, new_base_name=None):
    """
    Обрабатывает загруженный Excel-файл:
    - Проверяет формат файла.
    - Разделяет многостраничные файлы на отдельные листы.
    - Сохраняет каждый лист как отдельный файл и создает txt-файл с информацией.
    - Если файл одностраничный, копирует его и создает txt-файл.
    Возвращает кортеж: (успех, сообщение, [имя_файла]).
    """
    if not file_path.endswith(('.xlsx', '.xls')):
        return False, "Неподдерживаемый формат файла.", None

    try:
        base_name = os.path.splitext(os.path.basename(file_path))[0] if new_base_name is None else new_base_name
        dest_path = os.path.join(folder, f"{base_name}{os.path.splitext(file_path)[1]}")

        if os.path.exists(dest_path) and not overwrite:
            return False, "Файл существует", base_name

        excel_file = pd.ExcelFile(file_path)
        if len(excel_file.sheet_names) > 1:
            success = True
            temp_files = []
            wb = openpyxl.load_workbook(file_path)
            for i, sheet_name in enumerate(excel_file.sheet_names, 1):
                try:
                    source_sheet = wb[sheet_name]
                    new_wb = openpyxl.Workbook()
                    new_sheet = new_wb.active
                    new_sheet.title = sheet_name
                    for row in source_sheet.iter_rows():
                        for cell in row:
                            new_cell = new_sheet.cell(row=cell.row, column=cell.column, value=cell.value)
                            if cell.has_style:
                                new_cell.font = copy(cell.font)
                                new_cell.border = copy(cell.border)
                                new_cell.fill = copy(cell.fill)
                                new_cell.number_format = copy(cell.number_format)
                                new_cell.protection = copy(cell.protection)
                                new_cell.alignment = copy(cell.alignment)
                    for key, dimension in source_sheet.row_dimensions.items():
                        new_sheet.row_dimensions[key] = copy(dimension)
                    for key, dimension in source_sheet.column_dimensions.items():
                        new_sheet.column_dimensions[key] = copy(dimension)
                    new_sheet.merged_cells.ranges = []
                    for merged_range in source_sheet.merged_cells.ranges:
                        new_sheet.merged_cells.add(str(merged_range))
                    new_sheet.sheet_format = copy(source_sheet.sheet_format)
                    new_sheet.sheet_properties = copy(source_sheet.sheet_properties)
                    new_sheet.views = source_sheet.views
                    new_sheet.protection = copy(source_sheet.protection)
                    sanitized_sheet_name = sanitize_filename(sheet_name)
                    new_filename = f"{base_name}_Sheet{i}_{sanitized_sheet_name}.xlsx"
                    new_filepath = os.path.join(folder, new_filename)
                    new_wb.save(new_filepath)
                    new_wb.close()
                    temp_files.append(new_filepath)
                except Exception as e:
                    print(f"Ошибка при разделении листа {sheet_name} в файле {os.path.basename(file_path)}: {e}")
                    success = False
                    break
            wb.close()
            excel_file.close()
            if not success:
                for temp_file in temp_files:
                    if os.path.exists(temp_file):
                        try:
                            os.remove(temp_file)
                        except PermissionError:
                            print(f"Не удалось удалить временный файл {temp_file}: Файл занят.")
                return False, f"Файл {os.path.basename(file_path)} не был обработан из-за ошибки разделения.", None
            for temp_file in temp_files:
                temp_base_name = os.path.splitext(os.path.basename(temp_file))[0]
                extract_and_save_info(temp_file, folder, temp_base_name)
            return True, "Файл загружен и обработан.", base_name
        else:
            shutil.copy(file_path, dest_path)
            extract_and_save_info(dest_path, folder, base_name)
            excel_file.close()
            return True, "Файл загружен и обработан.", base_name
    except Exception as e:
        return False, f"Не удалось обработать файл: {e}", None

def process_and_move_subfolders(root_folder):
    """
    Обрабатывает файлы в подпапках:
    - Вызывает process_excel_files для каждой подпапки.
    - Перемещает обработанные файлы в корневую папку, переименовывая при конфликте имен.
    - Удаляет пустые подпапки.
    """
    subdirs = [os.path.join(root_folder, d) for d in os.listdir(root_folder)
               if os.path.isdir(os.path.join(root_folder, d))]
    for subdir in subdirs:
        process_excel_files(subdir)
        for filename in os.listdir(subdir):
            if filename.endswith(('.xlsx', '.xls', '.txt')):
                src_path = os.path.join(subdir, filename)
                dest_path = os.path.join(root_folder, filename)
                if os.path.exists(dest_path):
                    base, ext = os.path.splitext(filename)
                    counter = 1
                    while os.path.exists(os.path.join(root_folder, f"{base}_{counter}{ext}")):
                        counter += 1
                    dest_path = os.path.join(root_folder, f"{base}_{counter}{ext}")
                for attempt in range(3):
                    try:
                        time.sleep(0.0001)
                        shutil.move(src_path, dest_path)
                        break
                    except PermissionError as e:
                        print(f"PermissionError при перемещении {src_path} -> {dest_path}: {e}. Попытка {attempt + 1}/3")
                        if attempt == 2:
                            print(f"Не удалось переместить {src_path}. Пропускаем.")
        if not os.listdir(subdir):
            try:
                os.rmdir(subdir)
            except OSError as e:
                print(f"Не удалось удалить подпапку {subdir}: {e}")