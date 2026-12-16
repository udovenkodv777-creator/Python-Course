import re
import openpyxl
from openpyxl.formula.translate import Translator
import pandas as pd

# ==============================================================================
# 1. НАСТРОЙКИ ПУТЕЙ И ЛИСТОВ
# ==============================================================================
# Укажите путь к вашей модели (используйте r перед кавычками для Windows)
INPUT_FILE = r"C:\01.temp\LOM_KGOK_23.11.2026_KK_ver33.xlsx"

# Куда сохранить отчет (если указать только имя, сохранится рядом со скриптом)
OUTPUT_REPORT = r"C:\00.Python\00.АудитФЭМ\Аудит_ФЭМ_Отчет_1.xlsx"

# Какие листы ИГНОРИРОВАТЬ при проверке (оставьте пустым [], если проверять все)
IGNORE_SHEETS = ["Dashboard", "General", "Links", "Inputs>>>", "Дашборды (WIP)", "TFR_Strategy12.26", "Timing", "Calculations>>>"]

# Пропускать ли скрытые листы? (True - пропускать, False - проверять тоже)
SKIP_HIDDEN_SHEETS = True


# ==============================================================================
# 2. ВСПОМОГАТЕЛЬНАЯ ФУНКЦИЯ ДЛЯ ПРОВЕРКИ ПРОТЯЖЕК (R1C1-ЛОГИКА)
# ==============================================================================
def get_formula_pattern(formula, cell_coord):
    """Приводит формулу к единому шаблону относительно ячейки A1.

    Позволяет понять, одинаковая ли логика у формул в одной строке.
    """
    try:
        # Транслируем формулу так, как если бы она была скопирована в A1
        return Translator(formula, origin=cell_coord).translate_formula("A1")
    except Exception:
        # Если формула слишком сложная для транслятора, возвращаем исходный текст
        return formula


# ==============================================================================
# 3. ОСНОВНОЙ СКРИПТ АУДИТА
# ==============================================================================
def audit_excel_model(input_path, output_path):
    print("Загрузка модели (может занять 10-30 секунд для больших ФЭМ)...")
    wb_formulas = openpyxl.load_workbook(input_path, data_only=False)
    wb_values = openpyxl.load_workbook(input_path, data_only=True)

    errors_list = []
    hardcode_list = []
    inconsistency_list = []

    excel_errors = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!")
    # Числа-исключения, которые обычно не являются ошибкой хардкода (0, 1, месяцы, проценты)
    allowed_numbers = {"0", "1", "2", "10", "12", "24", "100", "365", "366", "1000"}

    for sheet_name in wb_formulas.sheetnames:
        ws_f = wb_formulas[sheet_name]
        ws_v = wb_values[sheet_name]

        # Фильтрация листов
        if sheet_name in IGNORE_SHEETS:
            continue
        if SKIP_HIDDEN_SHEETS and ws_f.sheet_state != "visible":
            continue

        print(f"Проверка листа: {sheet_name}...")

        for row in ws_f.iter_rows():
            row_patterns = {}  # Словарь для отслеживания шаблонов формул в текущей строке

            for cell in row:
                val_f = cell.value
                val_v = ws_v[cell.coordinate].value

                str_f = str(val_f) if val_f is not None else ""
                str_v = str(val_v) if val_v is not None else ""

                # --- ПРОВЕРКА 1: Ошибки вычислений (#REF!, #DIV/0! и т.д.) ---
                if any(err in str_v for err in excel_errors):
                    errors_list.append({
                        "Лист": sheet_name,
                        "Ячейка": cell.coordinate,
                        "Ошибка": str_v,
                        "Формула": str_f,
                    })

                # Дальнейшие проверки только для ячеек с формулами
                if str_f.startswith("="):

                    # --- ПРОВЕРКА 2: Поиск хардкода (вшитых чисел) внутри формул ---
                    # Убираем из текста формулы ссылки на ячейки (например, $B$12, AA45) и имена листов
                    cleaned_formula = re.sub(r"'[^']+'!", "", str_f)
                    cleaned_formula = re.sub(r"[A-Za-z0-9_]+!", "", cleaned_formula)
                    cleaned_formula = re.sub(r"\$?[A-Z]{1,3}\$?\d+", "", cleaned_formula)

                    # Ищем оставшиеся числа (целые и дробные)
                    found_nums = re.findall(r"\b\d+(?:\.\d+)?\b", cleaned_formula)
                    suspicious_nums = [n for n in found_nums if n not in allowed_numbers]

                    if suspicious_nums:
                        hardcode_list.append({
                            "Лист": sheet_name,
                            "Ячейка": cell.coordinate,
                            "Подозрительные числа": ", ".join(suspicious_nums),
                            "Формула": str_f,
                            "Текущее значение": str_v,
                        })

                    # --- ПРОВЕРКА 3: Нарушение протяжки формул в строке ---
                    pattern = get_formula_pattern(str_f, cell.coordinate)
                    row_patterns[cell.coordinate] = (pattern, str_f)

            # Анализируем собранные шаблоны по всей строке
            # Если в строке больше 3 ячеек с формулами и встречается больше 1 уникального шаблона
            if len(row_patterns) >= 3:
                patterns_only = [p[0] for p in row_patterns.values()]
                unique_patterns = set(patterns_only)

                if len(unique_patterns) > 1:
                    # Находим самый частый (основной) шаблон в строке
                    most_common_pattern = max(unique_patterns, key=patterns_only.count)

                    for coord, (pat, orig_formula) in row_patterns.items():
                        if pat != most_common_pattern:
                            inconsistency_list.append({
                                "Лист": sheet_name,
                                "Строка": row[0].row,
                                "Ячейка-аномалия": coord,
                                "Формула в ячейке": orig_formula,
                                "Комментарий": "Формула отличается от большинства ячеек в этой строке",
                            })

    # ==============================================================================
    # 4. СОХРАНЕНИЕ РЕЗУЛЬТАТОВ В EXCEL (БЕЗ ПОЛОМКИ ФОРМУЛ)
    # ==============================================================================
    print("Формирование итогового отчета...")

    def escape_formulas(df):
        """Добавляет пробел перед '=', чтобы Excel читал формулу как текст."""
        for col in df.columns:
            df[col] = df[col].apply(
                lambda x: f" {x}" if isinstance(x, str) and x.startswith("=") else x
            )
        return df

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df_err = escape_formulas(pd.DataFrame(errors_list))
        if df_err.empty:
            df_err = pd.DataFrame([{"Статус": "Ошибок вычислений не найдено"}])
        df_err.to_excel(writer, sheet_name="1_Ошибки_Excel", index=False)

        df_inc = escape_formulas(pd.DataFrame(inconsistency_list))
        if df_inc.empty:
            df_inc = pd.DataFrame([{"Статус": "Нарушений протяжек не найдено"}])
        df_inc.to_excel(writer, sheet_name="2_Сбои_протяжек", index=False)

        df_hc = escape_formulas(pd.DataFrame(hardcode_list))
        if df_hc.empty:
            df_hc = pd.DataFrame([{"Статус": "Подозрительного хардкода не найдено"}])
        df_hc.to_excel(writer, sheet_name="3_Хардкод_в_формулах", index=False)

    print(f"Готово! Отчет успешно сохранен: {output_path}")
    print(f"Найдено: Ошибок={len(errors_list)}, Сбоев протяжек={len(inconsistency_list)}, Хардкода={len(hardcode_list)}")


if __name__ == "__main__":
    audit_excel_model(INPUT_FILE, OUTPUT_REPORT)