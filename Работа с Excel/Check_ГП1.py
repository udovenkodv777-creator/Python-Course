import re
import openpyxl
import pandas as pd
import xlwings as xw

# ==============================================================================
# 1. НАСТРОЙКИ
# ==============================================================================
INPUT_FILE = r"C:\01.temp\LOM_KGOK_23.11.2026_KK_ver33.xlsx"
OUTPUT_REPORT = r"C:\00.Python\00.АудитФЭМ\Аудит_Сценариев_ФЭМ_1.xlsx"

# Диапазон индексов сценариев в ячейке Контрольная_панель!C10
# Внимание: диапазон $G$23:$G$31 содержит 9 строк (индексы 1..9)
SCENARIOS = list(range(1, 10))


# ==============================================================================
# 2. СТАТИЧЕСКИЙ АУДИТ ФОРМУЛ ВЫБОРА (OPENPYXL)
# ==============================================================================
def static_scenario_audit(file_path):
    wb = openpyxl.load_workbook(file_path, data_only=False)
    issues = []

    target_sheets = ["Контрольная_панель", "Mining Schedule", "Рудопоток"]
    available_sheets = [s for s in target_sheets if s in wb.sheetnames]

    # Паттерны функций выбора сценария
    lookup_funcs = ("INDEX", "CHOOSE", "SUMIFS", "VLOOKUP", "XLOOKUP", "OFFSET", "IF")

    for sh_name in available_sheets:
        ws = wb[sh_name]
        for row in ws.iter_rows():
            for cell in row:
                val = str(cell.value or "")
                if not val.startswith("="):
                    continue

                # 1. Проверка, использует ли формула функции выбора, но НЕ ссылается на C10 или C12
                has_lookup = any(fn in val.upper() for fn in lookup_funcs)
                refs_c10 = "C10" in val.replace("$", "")
                refs_c12 = "C12" in val.replace("$", "")

                # Ищем INDEX/CHOOSE на листах Mining Schedule и Рудопоток, где индекс вбит числом, а не ссылкой
                if sh_name in ("Mining Schedule", "Рудопоток") and ("INDEX(" in val.upper() or "CHOOSE(" in val.upper()):
                    if not refs_c10 and not refs_c12:
                        issues.append({
                            "Лист": sh_name,
                            "Ячейка": cell.coordinate,
                            "Тип риска": "Выбор без ссылки на C10/C12",
                            "Формула": f" {val}",
                            "Комментарий": "Используется INDEX/CHOOSE, но нет прямой ссылки на ячейку сценария C10 или флаг ОФ2 (C12)"
                        })

                # 2. Поиск упоминаний листа 'ГП' без привязки к C10 (риск статичной ссылки на 1-й сценарий)
                if "ГП!" in val or "'ГП'!" in val:
                    if not has_lookup and not refs_c10:
                        issues.append({
                            "Лист": sh_name,
                            "Ячейка": cell.coordinate,
                            "Тип риска": "Прямая ссылка на ГП без функции выбора",
                            "Формула": f" {val}",
                            "Комментарий": "Ячейка тянет данные с ГП напрямую без INDEX/SUMIFS/IF — при смене сценария значение не изменится"
                        })

    return pd.DataFrame(issues)


# ==============================================================================
# 3. ДИНАМИЧЕСКИЙ ПРОГОН ВСЕХ СЦЕНАРИЕВ В EXCEL (XLWINGS)
# ==============================================================================
def dynamic_scenario_run(file_path, scenarios):
    print("Запуск фонового Excel для прогона сценариев...")
    app = xw.App(visible=False)
    app.display_alerts = False
    app.screen_updating = False

    results = []
    try:
        wb = app.books.open(file_path)
        ws_cp = wb.sheets["Контрольная_панель"]

        # Сохраняем исходное значение C10, чтобы вернуть его в конце
        original_c10 = ws_cp.range("C10").value

        for scen in scenarios:
            print(f"  Расчет сценария №{scen}...")
            ws_cp.range("C10").value = scen
            app.calculate()

            # Считываем параметры управления с Контрольной панели
            flag_of2 = ws_cp.range("C12").value
            # Считаем сводные показатели из таблицы параметров сценариев (строки 23..31)
            row_idx = 22 + scen  # 1 -> 23, 9 -> 31
            scen_name = ws_cp.range(f"B{row_idx}").value
            cap_of1 = ws_cp.range(f"C{row_idx}").value  # проверьте столбцы таблицы 23:31 под вашу структуру

            # Считываем целевые метрики Valuation
            enpv = wb.sheets["Valuation"].range("L63").value
            lcop = wb.sheets["Valuation"].range("I98").value

            # Автоматически ищем строки с упоминанием ОФ2 или СМС на листах Mining Schedule и Рудопоток
            ms_of2_sum = sum_rows_by_keyword(wb.sheets["Mining Schedule"], ["ОФ2", "ОФ-2", "отвал"])
            rp_of2_sum = sum_rows_by_keyword(wb.sheets["Рудопоток"], ["ОФ2", "ОФ-2", "отвал"])
            rp_sms_sum = sum_rows_by_keyword(wb.sheets["Рудопоток"], ["СМС", "сепарац"])

            # Логическая проверка: если флаг ОФ2 == 0, на ОФ2 не должно быть объемов
            logic_warning = []
            if flag_of2 == 0:
                if ms_of2_sum and abs(ms_of2_sum) > 1e-3:
                    logic_warning.append(f"ОФ2 выключена (C12=0), но в Mining Schedule есть объемы по ОФ2/отвалам ({ms_of2_sum:,.1f})")
                if rp_of2_sum and abs(rp_of2_sum) > 1e-3:
                    logic_warning.append(f"ОФ2 выключена (C12=0), но в Рудопотоке есть объемы по ОФ2/отвалам ({rp_of2_sum:,.1f})")
            elif flag_of2 == 1:
                if (not rp_of2_sum or abs(rp_of2_sum) < 1e-3):
                    logic_warning.append("ОФ2 включена (C12=1), но в Рудопотоке нулевые объемы по ОФ2")
                if (not rp_sms_sum or abs(rp_sms_sum) < 1e-3):
                    logic_warning.append("ОФ2 включена (C12=1), но в Рудопотоке нет переработки СМС (нарушено обязательное условие)")

            results.append({
                "Сценарий (C10)": scen,
                "Название / Описание": scen_name,
                "Флаг ОФ2 (C12)": flag_of2,
                "eNPV (Valuation!L63)": enpv,
                "LCOP (Valuation!I98)": lcop,
                "Сумма строк ОФ2/отвалы (Mining Schedule)": ms_of2_sum,
                "Сумма строк ОФ2/отвалы (Рудопоток)": rp_of2_sum,
                "Сумма строк СМС (Рудопоток)": rp_sms_sum,
                "Логические аномалии": "; ".join(logic_warning) if logic_warning else "ОК"
            })

        # Возвращаем исходный сценарий, не перезаписывая исходную модель
        ws_cp.range("C10").value = original_c10
        wb.close()
    finally:
        app.quit()

    return pd.DataFrame(results)


def sum_rows_by_keyword(sheet, keywords):
    """Находит строки, где в первых 5 столбцах встречаются ключевые слова, и суммирует числовые значения."""
    total = 0.0
    used_range = sheet.used_range.value
    if not used_range:
        return 0.0

    for row in used_range:
        row_header = " ".join(str(c) for c in row[:5] if c is not None).lower()
        if any(kw.lower() in row_header for kw in keywords):
            for val in row[5:]:
                if isinstance(val, (int, float)):
                    total += val
    return total


# ==============================================================================
# 4. ЗАПУСК И СОХРАНЕНИЕ ОТЧЕТА
# ==============================================================================
if __name__ == "__main__":
    print("Этап 1: Статический анализ формул на листах...")
    df_static = static_scenario_audit(INPUT_FILE)

    print("Этап 2: Сквозной прогон сценариев 1..9...")
    df_dynamic = dynamic_scenario_run(INPUT_FILE, SCENARIOS)

    with pd.ExcelWriter(OUTPUT_REPORT, engine="openpyxl") as writer:
        df_dynamic.to_excel(writer, sheet_name="1_Прогон_сценариев", index=False)
        if df_static.empty:
            df_static = pd.DataFrame([{"Статус": "Подозрительных жестких ссылок не найдено"}])
        df_static.to_excel(writer, sheet_name="2_Проверка_формул_отбора", index=False)

    print(f"\nГотово! Отчет сохранен: {OUTPUT_REPORT}")
