import re
import openpyxl
from openpyxl.formula.translate import Translator
from openpyxl.utils import range_boundaries, get_column_letter
import pandas as pd

# ==============================================================================
# 1. НАСТРОЙКИ ПУТЕЙ И ЦЕЛЕВЫХ ЯЧЕЕК
# ==============================================================================
INPUT_FILE = r"C:\01.temp\LOM_KGOK_23.11.2026_KK_ver33.xlsx"
OUTPUT_REPORT = r"C:\00.Python\00.АудитФЭМ\Аудит_ФЭМ_Отчет_2.xlsx"

# Целевые ячейки, от которых строим дерево зависимостей (Лист, Ячейка)
TARGET_CELLS = [
    ("Valuation", "L63"),  # eNPV
    ("Valuation", "I98"),  # LCOP
]

IGNORE_SHEETS = ["Обложка", "Инструкция", "Справочники"]
SKIP_HIDDEN_SHEETS = False  # Ставим False, так как скрытые листы часто участвуют в расчете eNPV!


# ==============================================================================
# 2. ФУНКЦИИ ДЛЯ ПОСТРОЕНИЯ ГРАФА ЗАВИСИМОСТЕЙ (PRECEDENTS)
# ==============================================================================
def expand_range(sheet_name, range_str):
    """Разворачивает диапазон (например, 'A1:B3') во множество кортежей ('Лист', 'A1')."""
    cells = set()
    clean_range = range_str.replace("$", "")
    try:
        min_col, min_row, max_col, max_row = range_boundaries(clean_range)
        # Ограничение на слишком огромные диапазоны (например, целые столбцы A:A), чтобы не повесить память
        if (max_row - min_row) > 5000 or (max_col - min_col) > 200:
            return cells
        for row in range(min_row, max_row + 1):
            for col in range(min_col, max_col + 1):
                cells.add((sheet_name, f"{get_column_letter(col)}{row}"))
    except Exception:
        pass
    return cells


def extract_references(formula, current_sheet, all_sheets):
    """Извлекает все ссылки на ячейки и диапазоны из текста формулы."""
    refs = set()
    if not isinstance(formula, str) or not formula.startswith("="):
        return refs

    # Удаляем текстовые литералы в двойных кавычках, чтобы не парсить текст как ссылки
    clean_f = re.sub(r'"[^"]*"', "", formula)

    # Паттерн для поиска ссылок с указанием листа ('Имя листа'!A1:B2 или Лист!A1) и без него (A1:B2 или A1)
    pattern = r"(?:(?:'([^']+)'|([A-Za-zА-Яа-я0-9_.\-&]+))!)?(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)"

    for match in re.finditer(pattern, clean_f):
        sh_quoted, sh_unquoted, cell_or_range = match.groups()
        target_sheet = sh_quoted or sh_unquoted or current_sheet

        # Проверяем, существует ли такой лист (исключаем ложные срабатывания на имена функций типа LOG10)
        if target_sheet not in all_sheets:
            continue

        if ":" in cell_or_range:
            refs.update(expand_range(target_sheet, cell_or_range))
        else:
            refs.add((target_sheet, cell_or_range.replace("$", "")))

    return refs


def get_all_precedents(wb_formulas, start_nodes):
    """Рекурсивно собирает все ячейки, от которых зависят start_nodes."""
    visited = set()
    queue = list(start_nodes)
    all_sheets = set(wb_formulas.sheetnames)

    while queue:
        curr_sheet, curr_coord = queue.pop()
        if (curr_sheet, curr_coord) in visited:
            continue
        visited.add((curr_sheet, curr_coord))

        if curr_sheet not in all_sheets:
            continue

        try:
            cell_val = wb_formulas[curr_sheet][curr_coord].value
            if isinstance(cell_val, str) and cell_val.startswith("="):
                parents = extract_references(cell_val, curr_sheet, all_sheets)
                for p in parents:
                    if p not in visited:
                        queue.append(p)
        except Exception:
            continue

    return visited


def get_formula_pattern(formula, cell_coord):
    """Приводит формулу к единому шаблону относительно A1."""
    try:
        return Translator(formula, origin=cell_coord).translate_formula("A1")
    except Exception:
        return formula


def escape_formulas(df):
    """Добавляет пробел перед '=', чтобы Excel открывал отчет как текст без ошибок."""
    if df.empty:
        return df
    for col in df.columns:
        df[col] = df[col].apply(
            lambda x: f" {x}" if isinstance(x, str) and x.startswith("=") else x
        )
    return df


# ==============================================================================
# 3. ОСНОВНОЙ СКРИПТ АУДИТА
# ==============================================================================
def run_focused_audit(input_path, output_path):
    print("1/4 Загрузка модели (может занять до 30 секунд)...")
    wb_formulas = openpyxl.load_workbook(input_path, data_only=False)
    wb_values = openpyxl.load_workbook(input_path, data_only=True)

    print("2/4 Построение дерева зависимостей от eNPV и LCOP...")
    active_cells = get_all_precedents(wb_formulas, TARGET_CELLS)
    print(f"    Найдено ячеек, влияющих на eNPV/LCOP: {len(active_cells)}")

    # Списки для критичных находок (влияют на расчет)
    crit_errors, crit_inc, crit_hc = [], [], []
    # Списки для "мусора" (не влияют на eNPV/LCOP)
    trash_errors, trash_inc, trash_hc = [], [], []

    excel_errors = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!")
    allowed_numbers = {"0", "1", "2", "10", "12", "24", "100", "365", "366", "1000"}

    print("3/4 Проверка формул и разделение на критичные и неиспользуемые...")
    for sheet_name in wb_formulas.sheetnames:
        ws_f = wb_formulas[sheet_name]
        ws_v = wb_values[sheet_name]

        if sheet_name in IGNORE_SHEETS:
            continue
        if SKIP_HIDDEN_SHEETS and ws_f.sheet_state != "visible":
            continue

        for row in ws_f.iter_rows():
            row_patterns = {}

            for cell in row:
                coord = cell.coordinate
                is_active = (sheet_name, coord) in active_cells

                val_f = cell.value
                val_v = ws_v[coord].value

                str_f = str(val_f) if val_f is not None else ""
                str_v = str(val_v) if val_v is not None else ""

                # --- ПРОВЕРКА 1: Ошибки вычислений ---
                if any(err in str_v for err in excel_errors):
                    record = {
                        "Лист": sheet_name,
                        "Ячейка": coord,
                        "Ошибка": str_v,
                        "Формула": str_f,
                    }
                    (crit_errors if is_active else trash_errors).append(record)

                if str_f.startswith("="):
                    # --- ПРОВЕРКА 2: Хардкод ---
                    cleaned_f = re.sub(r"'[^']+'!", "", str_f)
                    cleaned_f = re.sub(r"[A-Za-zА-Яа-я0-9_.\-&]+!", "", cleaned_f)
                    cleaned_f = re.sub(r"\$?[A-Z]{1,3}\$?\d+", "", cleaned_f)

                    found_nums = re.findall(r"\b\d+(?:\.\d+)?\b", cleaned_f)
                    suspicious = [n for n in found_nums if n not in allowed_numbers]

                    if suspicious:
                        record = {
                            "Лист": sheet_name,
                            "Ячейка": coord,
                            "Числа в формуле": ", ".join(suspicious),
                            "Формула": str_f,
                            "Значение": str_v,
                        }
                        (crit_hc if is_active else trash_hc).append(record)

                    # --- ПРОВЕРКА 3: Протяжки ---
                    pattern = get_formula_pattern(str_f, coord)
                    row_patterns[coord] = (pattern, str_f, is_active)

            # Анализ протяжек по строке
            if len(row_patterns) >= 3:
                patterns_only = [p[0] for p in row_patterns.values()]
                unique_patterns = set(patterns_only)

                if len(unique_patterns) > 1:
                    most_common = max(unique_patterns, key=patterns_only.count)
                    for coord, (pat, orig_f, is_active) in row_patterns.items():
                        if pat != most_common:
                            record = {
                                "Лист": sheet_name,
                                "Строка": row[0].row,
                                "Ячейка": coord,
                                "Формула": orig_f,
                            }
                            (crit_inc if is_active else trash_inc).append(record)

    # ==============================================================================
    # 4. СОХРАНЕНИЕ В EXCEL НА 6 ЛИСТОВ
    # ==============================================================================
    print("4/4 Сохранение отчета...")
    sheets_data = [
        ("1_Ошибки_Excel", crit_errors, "Критичных ошибок не найдено"),
        ("2_Сбои_протяжек", crit_inc, "Критичных сбоев протяжек не найдено"),
        ("3_Хардкод_в_формулах", crit_hc, "Критичного хардкода не найдено"),
        ("Мусор_1_Ошибки_Excel", trash_errors, "Неиспользуемых ошибок не найдено"),
        ("Мусор_2_Сбои_протяжек", trash_inc, "Неиспользуемых сбоев протяжек не найдено"),
        ("Мусор_3_Хардкод_в_формулах", trash_hc, "Неиспользуемого хардкода не найдено"),
    ]

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for sheet_title, data_list, empty_msg in sheets_data:
            df = escape_formulas(pd.DataFrame(data_list))
            if df.empty:
                df = pd.DataFrame([{"Статус": empty_msg}])
            df.to_excel(writer, sheet_name=sheet_title, index=False)

    print(f"\nГотово! Отчет сохранен: {output_path}")
    print(f"ВЛИЯЮТ НА eNPV/LCOP -> Ошибок: {len(crit_errors)} | Протяжек: {len(crit_inc)} | Хардкода: {len(crit_hc)}")
    print(f"МУСОР (не влияют)   -> Ошибок: {len(trash_errors)} | Протяжек: {len(trash_inc)} | Хардкода: {len(trash_hc)}")


if __name__ == "__main__":
    run_focused_audit(INPUT_FILE, OUTPUT_REPORT)
