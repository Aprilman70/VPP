from __future__ import annotations
import re
from pathlib import Path
from lxml import etree
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter


# ==============================================================================
# ФУНКЦИЯ 1: Чтение и очистка исходного Excel-файла
# ==============================================================================
def load_source_excel(excel_path: str | Path) -> pd.DataFrame:
    """
    Читает исходный Excel, находит строку заголовка по ключевому столбцу,
    фильтрует пустые и служебные строки, возвращает нужные колонки с их именами.
    """
    #df_raw = pd.read_excel(excel_path, header=None)
    path_obj = Path(excel_path)
    ext = path_obj.suffix.lower()
    try:
        if ext == ".xls":
            df_raw = pd.read_excel(path_obj, header=None, engine="xlrd")
        else:
            df_raw = pd.read_excel(path_obj, header=None, engine="openpyxl")
    except Exception:
        df_raw = pd.read_excel(path_obj, header=None, engine="openpyxl")

    target_col_name = "Номер и дата платежного документа"

    found_row, found_col = None, None
    for r_idx, row in df_raw.iterrows():
        for c_idx, val in enumerate(row):
            if pd.notna(val):
                clean_val = re.sub(r'\s+', ' ', str(val)).strip()
                if target_col_name.lower() in clean_val.lower():
                    found_row = r_idx
                    found_col = c_idx
                    break
        if found_row is not None:
            break

    if found_col is None:
        raise ValueError(f"В файле Excel не найден столбец '{target_col_name}'")

    # Берем данные ниже строки заголовка
    df_data = df_raw.iloc[found_row + 1:].copy()

    # Фильтруем строки (не пусто и не '2')
    col_str = df_data[found_col].astype(str).str.strip()
    mask = (
        df_data[found_col].notna() &
        (col_str != '') &
        (col_str != '2')
    )
    df_filtered = df_data[mask].copy()

    # Формируем понятные названия колонок из строки заголовка (found_row)
    header_series = df_raw.iloc[found_row]
    col_names = {}
    for c_idx in df_filtered.columns:
        raw_name = header_series[c_idx]
        if pd.notna(raw_name) and str(raw_name).strip():
            col_names[c_idx] = re.sub(r'\s+', ' ', str(raw_name)).strip()
        else:
            col_names[c_idx] = f"Колонка_{c_idx + 1}"

    # Оставляем только нужные индексы столбцов (проверяем, что они есть в таблице)
    target_indices = [0, 2, 3, 4, 10, 13, 15, 16, 17, 18, 19, 20, 21, 22, 23]
    valid_indices = [idx for idx in target_indices if idx in df_filtered.columns]

    result_df = df_filtered[valid_indices].rename(columns=col_names).reset_index(drop=True)
    return result_df


# ==============================================================================
# ВСПОМОГАТЕЛЬНЫЙ ОБЩИЙ ПАРСЕР XML (используется внутри функций 2 и 3)
# ==============================================================================
def _parse_xml_by_mask(
    xml_folder: str | Path,
    file_mask: str,
    header_tags: list[str],
    target_tags: list[str]
) -> pd.DataFrame:
    folder_path = Path(xml_folder)
    possible_root_tags = ["ФайлСФР", "ФайлПФР", "ПачкаИсходящихДокументов", "ОТЧЕТ_О_ВОЗВРАТЕ_СУММ"]
    record_tag = "ОтчетПоПолучателю"
    records = []

    for file_path in folder_path.glob(file_mask):
        raw_bytes = file_path.read_bytes()
        clean_bytes = raw_bytes

        # Отсекаем отсоединенную электронную подпись
        for r_tag in possible_root_tags:
            tag_utf8 = f"</{r_tag}>".encode("utf-8")
            tag_win = f"</{r_tag}>".encode("windows-1251")

            if tag_utf8 in raw_bytes:
                idx = raw_bytes.index(tag_utf8) + len(tag_utf8)
                clean_bytes = raw_bytes[:idx]
                break
            elif tag_win in raw_bytes:
                idx = raw_bytes.index(tag_win) + len(tag_win)
                clean_bytes = raw_bytes[:idx]
                break

        try:
            root = etree.fromstring(clean_bytes)
        except etree.XMLSyntaxError as e:
            print(f"Внимание! Файл {file_path.name} поврежден ({e}). Применяю автовосстановление...")
            parser = etree.XMLParser(recover=True)
            root = etree.fromstring(clean_bytes, parser=parser)
            if root is None:
                print(f"Критическая ошибка: не удалось извлечь данные из {file_path.name}")
                continue

        common_data = {"file_name": file_path.name}
        for h_tag in header_tags:
            values = [el.text.strip() for el in root.findall(f".//{h_tag}") if el.text and el.text.strip()]
            common_data[h_tag] = values[0] if values else None

        blocks = root.findall(f".//{record_tag}")
        for block in blocks:
            row = common_data.copy()
            for tag in target_tags:
                element = block.find(f".//{tag}")
                row[tag] = element.text.strip() if (element is not None and element.text) else None
            records.append(row)

    columns_order = ["file_name"] + header_tags + target_tags
    if not records:
        return pd.DataFrame(columns=columns_order)

    df = pd.DataFrame(records)
    return df[columns_order]


# ==============================================================================
# ФУНКЦИЯ 2: Формирование DataFrame из файлов OVZR
# ==============================================================================
def load_ovzr_data(xml_folder: str | Path) -> pd.DataFrame:
    header_tags = [
        "НомерБанка",
        "НаименованиеОрганизации",
        "НомерПлатежногоПоручения",
        "ДатаПлатежногоПоручения"
    ]
    target_tags = [
        "ПризнакВыплаты",
        "ВидВыплатыПоПЗ",
        "СтраховойНомер",
        "Фамилия",
        "Имя",
        "Отчество",
        "ОтзываемаяСумма",
        "СуммаВозвращена",
        "КодВозврата",
        "ДатаНачалаПериода",
        "ДатаКонцаПериода"
    ]
    return _parse_xml_by_mask(xml_folder, "*OVZR*.[xX][mM][lL]", header_tags, target_tags)


# ==============================================================================
# ФУНКЦИЯ 3: Формирование DataFrame из файлов OZAC
# ==============================================================================
def load_ozac_data(xml_folder: str | Path) -> pd.DataFrame:
    header_tags = [
        "НомерБанка",
        "НаименованиеОрганизации",
        "НомерПлатежногоПоручения",
        "ДатаПлатежногоПоручения",
        "КодЗачисления"
    ]
    target_tags = [
        "ПризнакВыплаты",
        "ВидВыплатыПоПЗ",
        "СтраховойНомер",
        "Фамилия",
        "Имя",
        "Отчество"
    ]
    return _parse_xml_by_mask(xml_folder, "*OZAC*.[xX][mM][lL]", header_tags, target_tags)


# ==============================================================================
# ФУНКЦИЯ 4: Формирование итогового Excel-файла и возврат полного пути к нему
# ==============================================================================
def create_result_excel(
    source_excel_path: str | Path,
    df_excel: pd.DataFrame,
    df_ovzr: pd.DataFrame,
    df_ozac: pd.DataFrame
) -> str:
    def normalize_number(val):
        if pd.isna(val):
            return ""
        s = str(val).strip().lstrip("0")
        return s if s else "0"

    def extract_key_from_excel(text):
        if pd.isna(text):
            return ("", "")
        s = str(text)
        date_match = re.search(r"(\d{2}\.\d{2}\.\d{4}|\d{4}-\d{2}-\d{2})", s)
        norm_date = ""
        if date_match:
            dt = pd.to_datetime(date_match.group(1), dayfirst=True, errors="coerce")
            if pd.notna(dt):
                norm_date = dt.strftime("%Y-%m-%d")

        num_part = re.split(r"\bот\b", s, flags=re.IGNORECASE)[0]
        num_match = re.search(r"([a-zA-Zа-яА-ЯёЁ0-9/-]+)", num_part.replace("№", ""))
        norm_num = normalize_number(num_match.group(1)) if num_match else ""
        return (norm_num, norm_date)

    def make_key_from_xml(num_series, date_series):
        norm_nums = num_series.apply(normalize_number)
        norm_dates = pd.to_datetime(date_series, dayfirst=True, errors="coerce").dt.strftime("%Y-%m-%d").fillna("")
        return list(zip(norm_nums, norm_dates))

    excel_cols = list(df_excel.columns)
    first_col_name = excel_cols[0]

    # Находим точное имя столбца с номером и датой платежки (на случай небольших отличий в пробелах)
    key_col_excel = next(
        (c for c in excel_cols if "номер и дата платежного документа" in c.lower()),
        None
    )
    if key_col_excel is None:
        raise ValueError("В таблице Excel не найден столбец 'Номер и дата платежного документа'")

    df_main = df_excel.copy()
    df_main["_join_key"] = df_main[key_col_excel].apply(extract_key_from_excel)
    df_main["_sort_order"] = range(len(df_main))
    df_main["_is_header"] = True

    xml_parts = []
    for source_name, df_part in [("OVZR", df_ovzr), ("OZAC", df_ozac)]:
        if df_part is not None and not df_part.empty:
            temp = df_part.copy()
            temp["_join_key"] = make_key_from_xml(
                temp["НомерПлатежногоПоручения"],
                temp["ДатаПлатежногоПоручения"]
            )
            cols_to_join = [c for c in df_part.columns if c != "file_name"]

            def row_to_str(row):
                vals = [str(row[c]).strip() for c in cols_to_join if pd.notna(row[c]) and str(row[c]).strip() != ""]
                return f"[{source_name}] " + ", ".join(vals)

            temp[first_col_name] = temp.apply(row_to_str, axis=1)
            xml_parts.append(temp[["_join_key", first_col_name]])

    if xml_parts:
        df_xml_lines = pd.concat(xml_parts, ignore_index=True)
        excel_map = df_main[["_join_key", "_sort_order"]].drop_duplicates(subset=["_join_key"])
        df_xml_lines = df_xml_lines.merge(excel_map, on="_join_key", how="inner")

        df_xml_lines["_sub_order"] = df_xml_lines.groupby("_sort_order").cumcount() + 1
        df_xml_lines["_sort_order"] = df_xml_lines["_sort_order"] + df_xml_lines["_sub_order"] * 0.00001
        df_xml_lines["_is_header"] = False

        df_combined = pd.concat([df_main, df_xml_lines], ignore_index=True)
        df_combined = df_combined.sort_values(by="_sort_order").reset_index(drop=True)
    else:
        df_combined = df_main

    header_row_indices = df_combined.index[df_combined["_is_header"]].tolist()
    df_final = df_combined[excel_cols]

    # Формируем путь итогового файла в том же каталоге, что и исходный Excel
    src_path = Path(source_excel_path)
    output_path = src_path.with_name(f"{src_path.stem}_результат.xlsx")

    df_final.to_excel(output_path, index=False)

    # Оформление через openpyxl
    wb = load_workbook(output_path)
    ws = wb.active

    header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    bold_font = Font(bold=True)
    num_cols = len(excel_cols)

    for df_idx in range(len(df_final)):
        excel_row_num = df_idx + 2
        if df_idx in header_row_indices:
            for col_idx in range(1, num_cols + 1):
                cell = ws.cell(row=excel_row_num, column=col_idx)
                cell.fill = header_fill
                cell.font = bold_font
        else:
            if num_cols > 1:
                ws.merge_cells(
                    start_row=excel_row_num, start_column=1,
                    end_row=excel_row_num, end_column=num_cols
                )

    # Автоподбор ширины столбцов (исключая объединенные строки расшифровок)
    merged_rows = {rng.min_row for rng in ws.merged_cells.ranges}
    for col_idx in range(1, num_cols + 1):
        col_letter = get_column_letter(col_idx)
        max_length = 0
        for row_idx in range(1, ws.max_row + 1):
            if row_idx in merged_rows:
                continue
            cell_val = ws.cell(row=row_idx, column=col_idx).value
            if cell_val is not None:
                lines = str(cell_val).split("\n")
                longest_line = max(len(line) for line in lines)
                if longest_line > max_length:
                    max_length = longest_line

        adjusted_width = min(max_length + 4, 60)
        ws.column_dimensions[col_letter].width = max(adjusted_width, 12)

    wb.save(output_path)
    return str(output_path)
