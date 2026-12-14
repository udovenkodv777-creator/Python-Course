import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.formatting.rule import ColorScaleRule, FormulaRule


def create_dynamic_mining_fem(filename="Dynamic_SMS_Mining_CAPEX_FEM_v2.xlsx"):
    wb = openpyxl.Workbook()

    ws_in = wb.active
    ws_in.title = "Inputs"
    ws_geo = wb.create_sheet(title="Geology_Schedule")
    ws_sc2 = wb.create_sheet(title="Sc2_Direct_OF")
    ws_sc3 = wb.create_sheet(title="Sc3_SMS_OF")
    ws_capex = wb.create_sheet(title="Mining_CAPEX_Schedule")
    ws_sum = wb.create_sheet(title="Executive_Summary")
    ws_ch = wb.create_sheet(title="Charts_Dashboard")
    ws_sens = wb.create_sheet(title="Sensitivity_Analysis")

    HORIZON = 15

    # =========================================================================
    # СТИЛИ ПО СТАНДАРТАМ BIG4 / MCKINSEY
    # =========================================================================
    font_family = "Calibri"

    f_title = Font(name=font_family, size=14, bold=True, color="1F4E78")
    f_sec_hdr = Font(name=font_family, size=11, bold=True, color="FFFFFF")
    f_tbl_hdr = Font(name=font_family, size=10, bold=True, color="1F4E78")
    f_input = Font(name=font_family, size=10, bold=False, color="0000FF")
    f_formula = Font(name=font_family, size=10, bold=False, color="000000")
    f_link = Font(name=font_family, size=10, bold=False, color="008000")
    f_sub_link = Font(name=font_family, size=9, italic=True, color="008000")
    f_sub_lbl = Font(name=font_family, size=9, italic=True, color="595959")
    f_total = Font(name=font_family, size=10, bold=True, color="000000")
    f_note = Font(name=font_family, size=9, italic=True, color="595959")

    fill_sec_hdr = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_tbl_hdr = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_input = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    fill_total = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    fill_sub = PatternFill(start_color="FAFAFA", end_color="FAFAFA", fill_type="solid")
    fill_accent = PatternFill(start_color="C6E0B4", end_color="C6E0B4", fill_type="solid")

    thin_side = Side(border_style="thin", color="BFBFBF")
    double_side = Side(border_style="double", color="000000")
    top_thin = Side(border_style="thin", color="000000")

    border_data = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_total = Border(top=top_thin, bottom=double_side, left=thin_side, right=thin_side)

    fmt_int = "#,##0"
    fmt_dec2 = "#,##0.00"
    fmt_dec4 = "#,##0.0000"
    fmt_pct = "0.00%"
    fmt_rub = '#,##0.00" ₽"'
    fmt_mrub = '#,##0.0" млн ₽"'
    fmt_usd = '$#,##0.00'

    # =========================================================================
    # ЛИСТ 1: INPUTS (ПАРАМЕТРЫ + ЛЕГЕНДА + ПОГОДОВЫЕ МАКРОПАРАМЕТРЫ)
    # =========================================================================
    for sv in ws_in.views.sheetView:
        sv.showGridLines = True

    ws_in["B2"] = "ДИНАМИЧЕСКАЯ ФЭМ: СРАВНЕНИЕ ПРЯМОЙ ОФ И ДСК-СМС (С УЧЕТОМ CAPEX И НАЛОГОВ)"
    ws_in["B2"].font = f_title

    ws_in["G2"] = "ЛЕГЕНДА ФОРМАТИРОВАНИЯ (СТАНДАРТ BIG4 / McKinsey)"
    ws_in["G2"].font = f_tbl_hdr

    legend_items = (
        ("G3", "Ручной ввод (Inputs)", f_input, fill_input, "Изменяемые исходные параметры и допущения"),
        ("G4", "Формула на текущем листе", f_formula, PatternFill(fill_type=None), "Внутренние расчеты текущего листа"),
        ("G5", "Ссылка на другой лист", f_link, PatternFill(fill_type=None), "Импорт данных из Inputs / Geology_Schedule"),
        ("G6", "Итоговые / ключевые строки", f_total, fill_total, "Результирующие показатели и итоги"),
    )
    for cell_ref, text, font_style, fill_style, desc in legend_items:
        ws_in[cell_ref] = text
        ws_in[cell_ref].font = font_style
        if fill_style.fill_type:
            ws_in[cell_ref].fill = fill_style
        ws_in[cell_ref].border = border_data

        desc_cell = ws_in[f"H{cell_ref[1:]}"]
        desc_cell.value = desc
        desc_cell.font = f_note

    inputs_static = (
        ("1. ОБЩИЕ ПАРАМЕТРЫ ПЕРЕРАБОТКИ, НАЛОГОВ И КАЧЕСТВА КОНЦЕНТРАТОВ", None, None, None, None, None),
        ("Проектная мощность ОФ по сырой руде (Mill-Constrained)", 12.00, "млн т/год", fmt_dec2, "В Сц.3 добыча из карьера = Мощность ОФ / Выход СМС", "OF_CAP_WET"),
        ("Содержание влаги в исходной руде", 0.035, "%", fmt_pct, "Пересчет сырой массы в сухую", "MOISTURE"),
        ("Коэффициент пересчета FeO в Fe", 1.000, "доля", fmt_dec2, "1.00 если в Geology_Schedule задано Fe; 0.777 если FeO", "FEO_CONV"),
        ("Разубоживание при выемке в карьере", 0.000, "%", fmt_pct, "Базово 0% (данные геологии уже с учетом потерь/разубож.)", "DILUTION"),
        ("Ставка налога на прибыль организаций", 0.250, "%", fmt_pct, "Базовая ставка налога на прибыль (25%)", "TAX_RATE"),
        ("Содержание Fe в товарном ЖРК", 0.655, "%", fmt_pct, "Базисное качество железорудного концентрата", "GRADE_FE_CONC"),
        ("Содержание P2O5 в товарном АПК", 0.390, "%", fmt_pct, "Базисное качество апатитового концентрата", "GRADE_P_CONC"),
        ("Содержание ZrO2 в товарном БК", 0.985, "%", fmt_pct, "Базисное качество бадделеитового концентрата (98.5%)", "GRADE_ZR_CONC"),

        ("2. УРАВНЕНИЯ ИЗВЛЕЧЕНИЯ НА ОФ И ПОКАЗАТЕЛИ ДСК-СМС", None, None, None, None, None),
        ("ЖРК: Асимптота 'a' извлечения на ОФ", 105.5884, "коэф.", fmt_dec4, "(105.5884 - 432.9662/(Fe%*100))/100", "OF_FE_A"),
        ("ЖРК: Коэффициент кривизны 'b' извлечения на ОФ", 432.9662, "коэф.", fmt_dec4, "Делится на (Fe% * 100) в питании ОФ", "OF_FE_B"),
        ("Максимальный потолок извлечения Fe на ОФ", 0.950, "%", fmt_pct, "Технологический предел извлечения ЖРК", "MAX_REC_FE"),
        ("АПК: Асимптота 'a' извлечения на ОФ", 91.5199, "коэф.", fmt_dec4, "(91.5199 - 155.7349/(P2O5%*100))/100", "OF_P_A"),
        ("АПК: Коэффициент кривизны 'b' извлечения на ОФ", 155.7349, "коэф.", fmt_dec4, "Делится на (P2O5% * 100) в питании ОФ", "OF_P_B"),
        ("Максимальный потолок извлечения P2O5 на ОФ", 0.920, "%", fmt_pct, "Технологический предел извлечения АПК", "MAX_REC_P"),
        ("БК: Асимптота 'a' извлечения на ОФ", 26.1905, "коэф.", fmt_dec4, "(26.1905 - 1.0972/(ZrO2%*100))/100", "OF_ZR_A"),
        ("БК: Коэффициент кривизны 'b' извлечения на ОФ", 1.0972, "коэф.", fmt_dec4, "Делится на (ZrO2% * 100) в питании ОФ", "OF_ZR_B"),
        ("Максимальный потолок извлечения ZrO2 на ОФ", 0.650, "%", fmt_pct, "Технологический предел извлечения БК", "MAX_REC_ZR"),
        ("СМС: Выход магн. продукта коэф. 'a'", 3.0134, "коэф.", fmt_dec4, "(3.0134*Fe%*100 - 12.079)/100", "SMS_YM_A"),
        ("СМС: Выход магн. продукта коэф. 'b'", 12.0790, "коэф.", fmt_dec4, "Вычитается в формуле выхода магн. продукта", "SMS_YM_B"),
        ("СМС: Выход объед. предконцентрата коэф. 'b'", 14.0790, "коэф.", fmt_dec4, "В формуле выхода объединенного предконцентрата", "SMS_YC_B"),
        ("СМС: Доля класса -20+0мм в немагн. продукте", 0.6432, "доля", fmt_dec4, "64.32% немагнитного продукта идет в предконцентрат", "SMS_SUB_SHARE"),
        ("СМС: Максимальный потолок выхода предконцентрата", 0.920, "%", fmt_pct, "Минимум 8% крупной породы отсекается в отвал", "MAX_SMS_YIELD"),
        ("СМС: Извлечение Fe в магн. продукт коэф. 'a'", 3.6999, "коэф.", fmt_dec4, "(3.6999*Fe%*100 - 3.9471)/100", "SMS_RFE_M_A"),
        ("СМС: Извлечение Fe в магн. продукт коэф. 'b'", 3.9471, "коэф.", fmt_dec4, "Вычитается в формуле извлечения Fe в магн. продукт", "SMS_RFE_M_B"),
        ("СМС: Потолок извлечения Fe в магн. продукт", 0.780, "%", fmt_pct, "Предел магнитной сепарации (78%)", "MAX_SMS_RFE_M"),
        ("СМС: Доля извлечения Fe из немагн. в предконц.", 0.7161, "%", fmt_pct, "71.61% от Fe в немагнитном продукте уходит на ОФ", "SMS_RFE_NM_SHARE"),
        ("СМС: Извлечение P2O5 коэф. 'a'", 1.1843, "коэф.", fmt_dec4, "(1.1843*P2O5%*100 + 18.814 + 58.94)/100", "SMS_RP_A"),
        ("СМС: Извлечение P2O5 слагаемое 'b1'", 18.8140, "коэф.", fmt_dec4, "Первая константа извлечения P2O5", "SMS_RP_B1"),
        ("СМС: Извлечение P2O5 слагаемое 'b2'", 58.9400, "коэф.", fmt_dec4, "Вторая константа извлечения P2O5", "SMS_RP_B2"),
        ("СМС: Извлечение ZrO2 в предконцентрат", 0.850, "%", fmt_pct, "Доля бадделеита, уходящая на ОФ", "SMS_REC_ZR"),
        ("Опция хвостов СМС (+20мм) (1=отвал; 2=щебень)", 1, "код", fmt_int, "1 - вывоз в отвал; 2 - штабель дорожного щебня", "SMS_TAIL_OPT"),
        ("Экономия на покупке щебня из хвостов СМС", 350.00, "руб./т", fmt_rub, "Альтернативная стоимость щебня (базовый год)", "GRAVEL_VAL"),

        ("3. ЛОГИСТИКА (ПЛЕЧИ) И БАЗОВЫЕ УДЕЛЬНЫЕ OPEX (В ЦЕНАХ ГОДА 1)", None, None, None, None, None),
        ("Плечо: Карьер -> ОФ напрямую (Сценарий 2)", 6.50, "км", fmt_dec2, "Прямая доставка руды на ОФ", "DIST_OF"),
        ("Плечо: Карьер -> ДСК-СМС (Сценарий 3)", 2.10, "км", fmt_dec2, "Доставка всей добытой руды на корпус СМС", "DIST_TO_SMS"),
        ("Плечо: ДСК-СМС -> ОФ (предконцентрат)", 4.80, "км", fmt_dec2, "Доставка предконцентрата на ОФ", "DIST_SMS_OF"),
        ("Плечо: ДСК-СМС -> Отвал хвостов (+20мм)", 1.80, "км", fmt_dec2, "Вывоз хвостов СМС в отвал (опция 1)", "DIST_SMS_WASTE"),
        ("Плечо: ДСК-СМС -> Штабель щебня (+20мм)", 0.90, "км", fmt_dec2, "Вывоз хвостов на склад щебня (опция 2)", "DIST_SMS_GRAVEL"),
        ("УДР НДПИ (на весь объем добытой руды)", 120.00, "руб./т", fmt_rub, "Начисляется на всю добытую сырую руду", "OPEX_NDPI"),
        ("УДР БВР (буровзрывные работы в карьере)", 85.00, "руб./т", fmt_rub, "Начисляется на всю добытую горную массу", "OPEX_BVR"),
        ("УДР Экскавации (погрузка в карьере)", 105.00, "руб./т", fmt_rub, "Начисляется на всю добытую горную массу", "OPEX_EXC"),
        ("УДР Транспортировки карьерным автотранспортом", 28.50, "руб./т*км", fmt_rub, "Зависит от грузооборота (т*км)", "OPEX_TR"),
        ("УДР Дробления на ОФ (Сценарий 2)", 110.00, "руб./т сух.", fmt_rub, "На 1 т сухой руды в прямой схеме", "OPEX_CRUSH_OF"),
        ("УДР Передела ДСК-СМС (Сценарий 3)", 145.00, "руб./т сух.", fmt_rub, "На 1 т сухой руды, поступившей на СМС", "OPEX_SMS"),
        ("УДР Обогащения на ОФ (ЖРК + АПК + БК суммарно)", 795.00, "руб./т сух.", fmt_rub, "420 (ЖРК) + 290 (АПК) + 85 (БК) на 1 т питания ОФ", "OPEX_OF_TOT"),

        ("4. ПАРАМЕТРЫ ГОРНОЙ ТЕХНИКИ, CAPEX И СРОКОВ АМОРТИЗАЦИИ", None, None, None, None, None),
        ("CAPEX строительства комплекса ДСК-СМС (Год 1)", 14500.0, "млн руб.", fmt_mrub, "Единовременные инвестиции в корпус рудоразборки Сц.3", "CAPEX_SMS_PLANT"),
        ("Срок полезного использования комплекса ДСК-СМС", 15, "лет", fmt_int, "Срок амортизации зданий и оборудования комплекса СМС", "LIFE_SMS_PLANT"),
        ("ЭКГ-12м3: Годовая производительность экскаватора", 4.20, "млн т/год", fmt_dec2, "Типовая выработка карьерного экскаватора ЭКГ-12", "PROD_EKG"),
        ("ЭКГ-12м3: Стоимость 1 единицы техники (в ценах Года 1)", 480.0, "млн руб.", fmt_mrub, "Капитальные затраты на приобретение 1 экскаватора", "COST_EKG"),
        ("ЭКГ-12м3: Срок полезного использования (до списания)", 12, "лет", fmt_int, "После истечения СПИ техника списывается и заменяется", "LIFE_EKG"),
        ("Самосвал 220т: Годовой грузооборот 1 машины", 14.50, "млн т*км/год", fmt_dec2, "Средний годовой объем транспортной работы 220т самосвала", "PROD_TRUCK"),
        ("Самосвал 220т: Стоимость 1 единицы (в ценах Года 1)", 360.0, "млн руб.", fmt_mrub, "Капитальные затраты на приобретение 1 самосвала 220т", "COST_TRUCK"),
        ("Самосвал 220т: Срок полезного использования (до списания)", 8, "лет", fmt_int, "Списание и реинвестиции на замену каждые 8 лет", "LIFE_TRUCK"),
        ("Бульдозер тяжелый: Норматив на 1 экскаватор ЭКГ-12", 0.35, "ед./экск.", fmt_dec2, "Работа на отвалах, забойных дорогах и перегрузах", "RATIO_DOZER"),
        ("Бульдозер тяжелый: Стоимость 1 единицы (в ценах Года 1)", 115.0, "млн руб.", fmt_mrub, "Тяжелый гусеничный бульдозер класса 35-50 т", "COST_DOZER"),
        ("Бульдозер тяжелый: Срок полезного использования (до списания)", 7, "лет", fmt_int, "Списание и реинвестиции на замену каждые 7 лет", "LIFE_DOZER"),
    )

    row_idx = 8
    cell_map = {}

    headers = ("Параметр / Статья", "Значение", "Ед. изм.", "Методическое примечание")
    for col_offset, h_text in enumerate(headers):
        c = ws_in.cell(row=row_idx, column=2 + col_offset, value=h_text)
        c.font = f_tbl_hdr
        c.fill = fill_tbl_hdr
        c.border = border_data
        c.alignment = Alignment(horizontal="center" if col_offset in (1, 2) else "left", vertical="center")
    row_idx += 1

    for param, val, unit, num_fmt, note, code in inputs_static:
        if val is None:
            ws_in.merge_cells(start_row=row_idx, start_column=2, end_row=row_idx, end_column=5)
            c = ws_in.cell(row=row_idx, column=2, value=param)
            c.font = f_sec_hdr
            c.fill = fill_sec_hdr
            ws_in.row_dimensions[row_idx].height = 22
        else:
            c_param = ws_in.cell(row=row_idx, column=2, value=param)
            c_param.font = f_formula
            c_param.border = border_data

            c_val = ws_in.cell(row=row_idx, column=3, value=val)
            c_val.font = f_input
            c_val.fill = fill_input
            c_val.border = border_data
            c_val.number_format = num_fmt
            c_val.alignment = Alignment(horizontal="right")

            c_unit = ws_in.cell(row=row_idx, column=4, value=unit)
            c_unit.font = f_note
            c_unit.border = border_data
            c_unit.alignment = Alignment(horizontal="center")

            c_note = ws_in.cell(row=row_idx, column=5, value=note)
            c_note.font = f_note
            c_note.border = border_data

            cell_map[code] = f"Inputs!$C${row_idx}"
        row_idx += 1

    row_idx += 1
    ws_in.merge_cells(start_row=row_idx, start_column=2, end_row=row_idx, end_column=3 + HORIZON)
    c_mac = ws_in.cell(row=row_idx, column=2, value="5. ПОГОДОВОЙ ПРОГНОЗ МАКРОПАРАМЕТРОВ, ЦЕН И ИНДЕКСОВ ИНФЛЯЦИИ")
    c_mac.font = f_sec_hdr
    c_mac.fill = fill_sec_hdr
    ws_in.row_dimensions[row_idx].height = 22
    row_idx += 1

    ws_in.cell(row=row_idx, column=2, value="Макроэкономический показатель").font = f_tbl_hdr
    ws_in.cell(row=row_idx, column=2).fill = fill_tbl_hdr
    ws_in.cell(row=row_idx, column=2).border = border_data

    ws_in.cell(row=row_idx, column=3, value="Ед. изм.").font = f_tbl_hdr
    ws_in.cell(row=row_idx, column=3).fill = fill_tbl_hdr
    ws_in.cell(row=row_idx, column=3).border = border_data
    ws_in.cell(row=row_idx, column=3).alignment = Alignment(horizontal="center")

    for y in range(1, HORIZON + 1):
        c_y = ws_in.cell(row=row_idx, column=3 + y, value=f"Год {y}")
        c_y.font = f_tbl_hdr
        c_y.fill = fill_tbl_hdr
        c_y.border = border_data
        c_y.alignment = Alignment(horizontal="center")
    row_idx += 1

    wacc_vals = (0.165, 0.160, 0.155, 0.150, 0.145, 0.140, 0.140, 0.140, 0.140, 0.140, 0.140, 0.140, 0.140, 0.140, 0.140)
    fx_vals = (92.5, 95.0, 97.5, 100.0, 102.5, 105.0, 107.5, 110.0, 112.5, 115.0, 117.5, 120.0, 122.5, 125.0, 127.5)
    pfe_vals = (115.0, 114.0, 112.0, 110.0, 110.0, 112.0, 112.0, 112.0, 112.0, 112.0, 112.0, 112.0, 112.0, 112.0, 112.0)
    pp_vals = (165.0, 168.0, 170.0, 172.0, 175.0, 178.0, 178.0, 178.0, 178.0, 178.0, 178.0, 178.0, 178.0, 178.0, 178.0)
    pzr_vals = (3200.0, 3250.0, 3300.0, 3350.0, 3400.0, 3450.0, 3450.0, 3450.0, 3450.0, 3450.0, 3450.0, 3450.0, 3450.0, 3450.0, 3450.0)
    idx_opex_vals = tuple(round(1.055 ** (y - 1), 4) for y in range(1, HORIZON + 1))
    idx_capex_vals = tuple(round(1.050 ** (y - 1), 4) for y in range(1, HORIZON + 1))

    macro_series = (
        ("Ставка дисконтирования (WACC, номинальная посленалоговая)", "%", fmt_pct, "WACC", wacc_vals),
        ("Прогнозный курс доллара США (USD/RUB)", "руб./$", fmt_dec2, "FX", fx_vals),
        ("Цена ЖРК (железорудный концентрат, FCA/FOB)", "$/т", fmt_usd, "P_FE", pfe_vals),
        ("Цена АПК (апатитовый концентрат, FCA/FOB)", "$/т", fmt_usd, "P_P", pp_vals),
        ("Цена БК (бадделеитовый концентрат, FCA/FOB)", "$/т", fmt_usd, "P_ZR", pzr_vals),
        ("Индекс цен на OPEX (накопленный к Году 1)", "коэф.", fmt_dec4, "IDX_OPEX", idx_opex_vals),
        ("Индекс цен на горную технику и CAPEX (к Году 1)", "коэф.", fmt_dec4, "IDX_CAPEX", idx_capex_vals),
    )

    macro_rows = {}
    for m_name, m_unit, m_fmt, m_code, m_vals in macro_series:
        c_n = ws_in.cell(row=row_idx, column=2, value=m_name)
        c_n.font = f_formula
        c_n.border = border_data

        c_u = ws_in.cell(row=row_idx, column=3, value=m_unit)
        c_u.font = f_note
        c_u.border = border_data
        c_u.alignment = Alignment(horizontal="center")

        for y in range(1, HORIZON + 1):
            c_v = ws_in.cell(row=row_idx, column=3 + y, value=m_vals[y - 1])
            c_v.font = f_input
            c_v.fill = fill_input
            c_v.border = border_data
            c_v.number_format = m_fmt
            c_v.alignment = Alignment(horizontal="right")

        macro_rows[m_code] = row_idx
        row_idx += 1

    ws_in.column_dimensions["A"].width = 3
    ws_in.column_dimensions["B"].width = 58
    ws_in.column_dimensions["C"].width = 16
    ws_in.column_dimensions["D"].width = 14
    ws_in.column_dimensions["E"].width = 55
    for y in range(1, HORIZON + 1):
        col_let = get_column_letter(3 + y)
        if col_let == "G":
            ws_in.column_dimensions[col_let].width = 32
        elif col_let == "H":
            ws_in.column_dimensions[col_let].width = 45
        else:
            ws_in.column_dimensions[col_let].width = 13.5

    # ЛИСТ 2: GEOLOGY_SCHEDULE
    for sv in ws_geo.views.sheetView:
        sv.showGridLines = True

    ws_geo["B2"] = "GEOLOGY_SCHEDULE: КАЛЕНДАРНЫЙ ГРАФИК КАЧЕСТВА ДОБЫВАЕМОЙ РУДЫ ПО ГОДАМ"
    ws_geo["B2"].font = f_title
    ws_geo["B3"] = "Отражает постепенное вовлечение в отработку более бедных горизонтов с течением времени."
    ws_geo["B3"].font = f_note

    r_g = 5
    ws_geo.merge_cells(start_row=r_g, start_column=2, end_row=r_g, end_column=3 + HORIZON)
    c_gh = ws_geo.cell(row=r_g, column=2, value="ГЕОЛОГИЧЕСКИЙ ПРОГНОЗ СОДЕРЖАНИЯ ПОЛЕЗНЫХ КОМПОНЕНТОВ В РУДЕ")
    c_gh.font = f_sec_hdr
    c_gh.fill = fill_sec_hdr
    ws_geo.row_dimensions[r_g].height = 22
    r_g += 1

    ws_geo.cell(row=r_g, column=2, value="Показатель").font = f_tbl_hdr
    ws_geo.cell(row=r_g, column=2).fill = fill_tbl_hdr
    ws_geo.cell(row=r_g, column=2).border = border_data
    ws_geo.cell(row=r_g, column=3, value="Ед. изм.").font = f_tbl_hdr
    ws_geo.cell(row=r_g, column=3).fill = fill_tbl_hdr
    ws_geo.cell(row=r_g, column=3).border = border_data
    ws_geo.cell(row=r_g, column=3).alignment = Alignment(horizontal="center")

    for y in range(1, HORIZON + 1):
        c_y = ws_geo.cell(row=r_g, column=3 + y, value=f"Год {y}")
        c_y.font = f_tbl_hdr
        c_y.fill = fill_tbl_hdr
        c_y.border = border_data
        c_y.alignment = Alignment(horizontal="center")
    r_g += 1

    fe_sched = (0.165, 0.160, 0.155, 0.150, 0.145, 0.138, 0.132, 0.125, 0.120, 0.115, 0.110, 0.105, 0.100, 0.095, 0.090)
    p_sched = (0.052, 0.050, 0.048, 0.046, 0.044, 0.042, 0.040, 0.038, 0.036, 0.034, 0.032, 0.030, 0.028, 0.026, 0.025)
    zr_sched = (0.0007, 0.0007, 0.0006, 0.0006, 0.0006, 0.0005, 0.0005, 0.0005, 0.0005, 0.0005, 0.0004, 0.0004, 0.0004, 0.0004, 0.0004)

    geo_rows = {}
    for g_name, g_code, g_vals in (
        ("Содержание Fe в добываемой руде", "GEO_FE", fe_sched),
        ("Содержание P2O5 в добываемой руде", "GEO_P", p_sched),
        ("Содержание ZrO2 в добываемой руде", "GEO_ZR", zr_sched),
    ):
        ws_geo.cell(row=r_g, column=2, value=g_name).font = f_formula
        ws_geo.cell(row=r_g, column=2).border = border_data
        ws_geo.cell(row=r_g, column=3, value="%").font = f_note
        ws_geo.cell(row=r_g, column=3).border = border_data
        ws_geo.cell(row=r_g, column=3).alignment = Alignment(horizontal="center")

        for y in range(1, HORIZON + 1):
            c_v = ws_geo.cell(row=r_g, column=3 + y, value=g_vals[y - 1])
            c_v.font = f_input
            c_v.fill = fill_input
            c_v.border = border_data
            c_v.number_format = fmt_pct
        geo_rows[g_code] = r_g
        r_g += 1

    ws_geo.column_dimensions["A"].width = 3
    ws_geo.column_dimensions["B"].width = 45
    ws_geo.column_dimensions["C"].width = 12
    for y in range(1, HORIZON + 1):
        ws_geo.column_dimensions[get_column_letter(3 + y)].width = 12

    def setup_calc_sheet(ws, title_text, subtitle_text):
        for sv in ws.views.sheetView:
            sv.showGridLines = True
        ws.sheet_properties.outlinePr.summaryBelow = False

        ws["B2"] = title_text
        ws["B2"].font = f_title
        ws["B3"] = subtitle_text
        ws["B3"].font = f_note

        ws.cell(row=5, column=2, value="Статья / Показатель").font = f_tbl_hdr
        ws.cell(row=5, column=2).fill = fill_tbl_hdr
        ws.cell(row=5, column=2).border = border_data

        ws.cell(row=5, column=3, value="Ед. изм.").font = f_tbl_hdr
        ws.cell(row=5, column=3).fill = fill_tbl_hdr
        ws.cell(row=5, column=3).border = border_data
        ws.cell(row=5, column=3).alignment = Alignment(horizontal="center")

        for y in range(1, HORIZON + 1):
            c = ws.cell(row=5, column=3 + y, value=f"Год {y}")
            c.font = f_tbl_hdr
            c.fill = fill_tbl_hdr
            c.border = border_data
            c.alignment = Alignment(horizontal="center")

        ws.column_dimensions["A"].width = 3
        ws.column_dimensions["B"].width = 56
        ws.column_dimensions["C"].width = 14
        for y in range(1, HORIZON + 1):
            ws.column_dimensions[get_column_letter(3 + y)].width = 13.5

    def add_ts_section(ws, r, title):
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3 + HORIZON)
        c = ws.cell(row=r, column=2, value=title)
        c.font = f_sec_hdr
        c.fill = fill_sec_hdr
        ws.row_dimensions[r].height = 20
        return r + 1

    def add_ts_row(ws, r, name, unit, formula_fn, num_fmt, row_type="NORMAL"):
        if row_type == "TOTAL":
            r_font, r_fill, r_border = f_total, fill_total, border_total
        elif row_type == "LINK_GRP":
            r_font, r_fill, r_border = f_sub_lbl, fill_sub, border_data
            ws.row_dimensions[r].outline_level = 1
            ws.row_dimensions[r].hidden = True
        elif row_type == "LINK":
            r_font, r_fill, r_border = f_link, PatternFill(fill_type=None), border_data
        else:
            r_font, r_fill, r_border = f_formula, PatternFill(fill_type=None), border_data

        c_n = ws.cell(row=r, column=2, value=name)
        c_n.font = r_font
        if r_fill.fill_type:
            c_n.fill = r_fill
        c_n.border = r_border

        c_u = ws.cell(row=r, column=3, value=unit)
        c_u.font = f_note
        if r_fill.fill_type:
            c_u.fill = r_fill
        c_u.border = r_border
        c_u.alignment = Alignment(horizontal="center")

        for y in range(1, HORIZON + 1):
            col_let = get_column_letter(3 + y)
            val = formula_fn(y, col_let)
            c_v = ws.cell(row=r, column=3 + y, value=val)
            if row_type == "LINK_GRP":
                c_v.font = f_sub_link
            else:
                c_v.font = r_font
            if r_fill.fill_type:
                c_v.fill = r_fill
            c_v.border = r_border
            c_v.number_format = num_fmt

        return r + 1

    # ЛИСТ 3: SC2_DIRECT_OF
    setup_calc_sheet(
        ws_sc2,
        "СЦЕНАРИЙ 2: ПРЯМАЯ ПОДАЧА РУДЫ НА ОФ (БЕЗ РУДОРАЗБОРКИ СМС)",
        "Вверху листа сгруппированы ссылки (+) на Inputs и Geology_Schedule для прозрачного аудита формул."
    )
    r2 = 6
    r2 = add_ts_section(ws_sc2, r2, "0. БЛОК ССЫЛОК НА ИСХОДНЫЕ ДАННЫЕ (РАЗВЕРНУТЬ ПО '+')")
    r2_l_cap = r2; r2 = add_ts_row(ws_sc2, r2, "   Мощность ОФ по сырой руде (Inputs)", "млн т", lambda y, c: f"={cell_map['OF_CAP_WET']}", fmt_dec2, "LINK_GRP")
    r2_l_mst = r2; r2 = add_ts_row(ws_sc2, r2, "   Влажность руды (Inputs)", "%", lambda y, c: f"={cell_map['MOISTURE']}", fmt_pct, "LINK_GRP")
    r2_l_fe = r2; r2 = add_ts_row(ws_sc2, r2, "   Содержание Fe в руде (Geology_Schedule)", "%", lambda y, c: f"=Geology_Schedule!{c}{geo_rows['GEO_FE']}*{cell_map['FEO_CONV']}*(1-{cell_map['DILUTION']})", fmt_pct, "LINK_GRP")
    r2_l_p = r2; r2 = add_ts_row(ws_sc2, r2, "   Содержание P2O5 в руде (Geology_Schedule)", "%", lambda y, c: f"=Geology_Schedule!{c}{geo_rows['GEO_P']}*(1-{cell_map['DILUTION']})", fmt_pct, "LINK_GRP")
    r2_l_zr = r2; r2 = add_ts_row(ws_sc2, r2, "   Содержание ZrO2 в руде (Geology_Schedule)", "%", lambda y, c: f"=Geology_Schedule!{c}{geo_rows['GEO_ZR']}*(1-{cell_map['DILUTION']})", fmt_pct, "LINK_GRP")
    r2_l_fx = r2; r2 = add_ts_row(ws_sc2, r2, "   Курс USD/RUB (Inputs)", "руб./$", lambda y, c: f"=Inputs!{c}{macro_rows['FX']}", fmt_dec2, "LINK_GRP")
    r2_l_pfe = r2; r2 = add_ts_row(ws_sc2, r2, "   Цена ЖРК (Inputs)", "$/т", lambda y, c: f"=Inputs!{c}{macro_rows['P_FE']}", fmt_usd, "LINK_GRP")
    r2_l_pp = r2; r2 = add_ts_row(ws_sc2, r2, "   Цена АПК (Inputs)", "$/т", lambda y, c: f"=Inputs!{c}{macro_rows['P_P']}", fmt_usd, "LINK_GRP")
    r2_l_pzr = r2; r2 = add_ts_row(ws_sc2, r2, "   Цена БК (Inputs)", "$/т", lambda y, c: f"=Inputs!{c}{macro_rows['P_ZR']}", fmt_usd, "LINK_GRP")
    r2_l_idx = r2; r2 = add_ts_row(ws_sc2, r2, "   Индекс цен OPEX (Inputs)", "коэф.", lambda y, c: f"=Inputs!{c}{macro_rows['IDX_OPEX']}", fmt_dec4, "LINK_GRP")

    r2 = add_ts_section(ws_sc2, r2, "1. ПРОИЗВОДСТВЕННАЯ ПРОГРАММА И ВЫПУСК КОНЦЕНТРАТОВ")
    r2_wet_m = r2; r2 = add_ts_row(ws_sc2, r2, "Добыча сырой руды из карьера (= питание ОФ)", "млн т", lambda y, c: f"={c}{r2_l_cap}", fmt_dec2)
    r2_dry_of = r2; r2 = add_ts_row(ws_sc2, r2, "Переработка сухой руды на ОФ", "млн т", lambda y, c: f"={c}{r2_wet_m}*(1-{c}{r2_l_mst})", fmt_dec2)
    r2_rec_fe = r2; r2 = add_ts_row(ws_sc2, r2, "Извлечение Fe в ЖРК на ОФ", "%", lambda y, c: f"=MAX(0,MIN({cell_map['MAX_REC_FE']},({cell_map['OF_FE_A']}-{cell_map['OF_FE_B']}/({c}{r2_l_fe}*100))/100))", fmt_pct)
    r2_rec_p = r2; r2 = add_ts_row(ws_sc2, r2, "Извлечение P2O5 в АПК на ОФ", "%", lambda y, c: f"=MAX(0,MIN({cell_map['MAX_REC_P']},({cell_map['OF_P_A']}-{cell_map['OF_P_B']}/({c}{r2_l_p}*100))/100))", fmt_pct)
    r2_rec_zr = r2; r2 = add_ts_row(ws_sc2, r2, "Извлечение ZrO2 в БК на ОФ", "%", lambda y, c: f"=MAX(0,MIN({cell_map['MAX_REC_ZR']},({cell_map['OF_ZR_A']}-{cell_map['OF_ZR_B']}/({c}{r2_l_zr}*100))/100))", fmt_pct)
    r2_q_fe = r2; r2 = add_ts_row(ws_sc2, r2, "Выпуск товарного ЖРК", "млн т", lambda y, c: f"=({c}{r2_dry_of}*{c}{r2_l_fe}*{c}{r2_rec_fe})/{cell_map['GRADE_FE_CONC']}", fmt_dec4)
    r2_q_p = r2; r2 = add_ts_row(ws_sc2, r2, "Выпуск товарного АПК", "млн т", lambda y, c: f"=({c}{r2_dry_of}*{c}{r2_l_p}*{c}{r2_rec_p})/{cell_map['GRADE_P_CONC']}", fmt_dec4)
    r2_q_zr = r2; r2 = add_ts_row(ws_sc2, r2, "Выпуск товарного БК (с учетом содерж. ZrO2 в БК)", "млн т", lambda y, c: f"=({c}{r2_dry_of}*{c}{r2_l_zr}*{c}{r2_rec_zr})/{cell_map['GRADE_ZR_CONC']}", fmt_dec4)

    r2 = add_ts_section(ws_sc2, r2, "2. ВЫРУЧКА, ОПЕРАЦИОННЫЕ ЗАТРАТЫ И EBITDA")
    r2_rev = r2; r2 = add_ts_row(ws_sc2, r2, "Выручка от реализации концентратов (ЖРК+АПК+БК)", "млн руб.", lambda y, c: f"=({c}{r2_q_fe}*{c}{r2_l_pfe}+{c}{r2_q_p}*{c}{r2_l_pp}+{c}{r2_q_zr}*{c}{r2_l_pzr})*{c}{r2_l_fx}", fmt_mrub, "TOTAL")
    r2_opx_mine = r2; r2 = add_ts_row(ws_sc2, r2, "OPEX: Добыча (НДПИ + БВР + Экскавация)", "млн руб.", lambda y, c: f"={c}{r2_wet_m}*({cell_map['OPEX_NDPI']}+{cell_map['OPEX_BVR']}+{cell_map['OPEX_EXC']})*{c}{r2_l_idx}", fmt_mrub)
    r2_opx_tr = r2; r2 = add_ts_row(ws_sc2, r2, "OPEX: Карьерный транспорт (Карьер -> ОФ)", "млн руб.", lambda y, c: f"={c}{r2_wet_m}*{cell_map['DIST_OF']}*{cell_map['OPEX_TR']}*{c}{r2_l_idx}", fmt_mrub)
    r2_opx_of = r2; r2 = add_ts_row(ws_sc2, r2, "OPEX: Дробление и обогащение на ОФ", "млн руб.", lambda y, c: f"={c}{r2_dry_of}*({cell_map['OPEX_CRUSH_OF']}+{cell_map['OPEX_OF_TOT']})*{c}{r2_l_idx}", fmt_mrub)
    r2_opx_tot = r2; r2 = add_ts_row(ws_sc2, r2, "ИТОГО OPEX (Сценарий 2)", "млн руб.", lambda y, c: f"=SUM({c}{r2_opx_mine}:{c}{r2_opx_of})", fmt_mrub, "TOTAL")
    r2_ebitda = r2; r2 = add_ts_row(ws_sc2, r2, "EBITDA (Сценарий 2: Прямая ОФ)", "млн руб.", lambda y, c: f"={c}{r2_rev}-{c}{r2_opx_tot}", fmt_mrub, "TOTAL")

    # ЛИСТ 4: SC3_SMS_OF
    setup_calc_sheet(
        ws_sc3,
        "СЦЕНАРИЙ 3: ПРЕДВАРИТЕЛЬНОЕ ОБОГАЩЕНИЕ НА ДСК-СМС -> ОФ",
        "При фиксированной мощности ОФ = 12 млн т/год объем добычи в карьере увеличивается пропорционально 1 / Выход предконцентрата СМС."
    )
    r3 = 6
    r3 = add_ts_section(ws_sc3, r3, "0. БЛОК ССЫЛОК НА ИСХОДНЫЕ ДАННЫЕ (РАЗВЕРНУТЬ ПО '+')")
    r3_l_cap = r3; r3 = add_ts_row(ws_sc3, r3, "   Мощность ОФ по сырой массе (Inputs)", "млн т", lambda y, c: f"={cell_map['OF_CAP_WET']}", fmt_dec2, "LINK_GRP")
    r3_l_mst = r3; r3 = add_ts_row(ws_sc3, r3, "   Влажность руды (Inputs)", "%", lambda y, c: f"={cell_map['MOISTURE']}", fmt_pct, "LINK_GRP")
    r3_l_fe = r3; r3 = add_ts_row(ws_sc3, r3, "   Содержание Fe в исходной руде (Geology_Schedule)", "%", lambda y, c: f"=Geology_Schedule!{c}{geo_rows['GEO_FE']}*{cell_map['FEO_CONV']}*(1-{cell_map['DILUTION']})", fmt_pct, "LINK_GRP")
    r3_l_p = r3; r3 = add_ts_row(ws_sc3, r3, "   Содержание P2O5 в исходной руде (Geology_Schedule)", "%", lambda y, c: f"=Geology_Schedule!{c}{geo_rows['GEO_P']}*(1-{cell_map['DILUTION']})", fmt_pct, "LINK_GRP")
    r3_l_zr = r3; r3 = add_ts_row(ws_sc3, r3, "   Содержание ZrO2 в исходной руде (Geology_Schedule)", "%", lambda y, c: f"=Geology_Schedule!{c}{geo_rows['GEO_ZR']}*(1-{cell_map['DILUTION']})", fmt_pct, "LINK_GRP")
    r3_l_fx = r3; r3 = add_ts_row(ws_sc3, r3, "   Курс USD/RUB (Inputs)", "руб./$", lambda y, c: f"=Inputs!{c}{macro_rows['FX']}", fmt_dec2, "LINK_GRP")
    r3_l_pfe = r3; r3 = add_ts_row(ws_sc3, r3, "   Цена ЖРК (Inputs)", "$/т", lambda y, c: f"=Inputs!{c}{macro_rows['P_FE']}", fmt_usd, "LINK_GRP")
    r3_l_pp = r3; r3 = add_ts_row(ws_sc3, r3, "   Цена АПК (Inputs)", "$/т", lambda y, c: f"=Inputs!{c}{macro_rows['P_P']}", fmt_usd, "LINK_GRP")
    r3_l_pzr = r3; r3 = add_ts_row(ws_sc3, r3, "   Цена БК (Inputs)", "$/т", lambda y, c: f"=Inputs!{c}{macro_rows['P_ZR']}", fmt_usd, "LINK_GRP")
    r3_l_idx = r3; r3 = add_ts_row(ws_sc3, r3, "   Индекс цен OPEX (Inputs)", "коэф.", lambda y, c: f"=Inputs!{c}{macro_rows['IDX_OPEX']}", fmt_dec4, "LINK_GRP")

    r3 = add_ts_section(ws_sc3, r3, "1. ТЕХНОЛОГИЧЕСКИЙ БАЛАНС ДСК-СМС И ДОПОЛНИТЕЛЬНАЯ ДОБЫЧА")
    r3_ym = r3; r3 = add_ts_row(ws_sc3, r3, "Выход магнитного продукта СМС", "%", lambda y, c: f"=MAX(0,MIN(1,({cell_map['SMS_YM_A']}*{c}{r3_l_fe}*100-{cell_map['SMS_YM_B']})/100))", fmt_pct)
    r3_yc = r3; r3 = add_ts_row(ws_sc3, r3, "Выход объединенного предконцентрата ДСК-СМС", "%", lambda y, c: f"=MAX(0.01,MIN({cell_map['MAX_SMS_YIELD']},({cell_map['SMS_YM_A']}*{c}{r3_l_fe}*100-{cell_map['SMS_YC_B']}+((1-{c}{r3_ym})*100*{cell_map['SMS_SUB_SHARE']}))/100))", fmt_pct)
    r3_wet_m = r3; r3 = add_ts_row(ws_sc3, r3, "Необходимый объем добычи сырой руды из карьера", "млн т", lambda y, c: f"={c}{r3_l_cap}/{c}{r3_yc}", fmt_dec2, "TOTAL")
    r3_wet_tail = r3; r3 = add_ts_row(ws_sc3, r3, "Отсеченные хвосты СМС (+20мм, сырая масса)", "млн т", lambda y, c: f"={c}{r3_wet_m}-{c}{r3_l_cap}", fmt_dec2)
    r3_dry_m = r3; r3 = add_ts_row(ws_sc3, r3, "Добытая сухая руда (питание ДСК-СМС)", "млн т", lambda y, c: f"={c}{r3_wet_m}*(1-{c}{r3_l_mst})", fmt_dec2)
    r3_dry_of = r3; r3 = add_ts_row(ws_sc3, r3, "Сухая масса предконцентрата на входе ОФ", "млн т", lambda y, c: f"={c}{r3_l_cap}*(1-{c}{r3_l_mst})", fmt_dec2)

    r3_rfe_m = r3; r3 = add_ts_row(ws_sc3, r3, "Извлечение Fe в магнитный продукт СМС", "%", lambda y, c: f"=MAX(0,MIN({cell_map['MAX_SMS_RFE_M']},({cell_map['SMS_RFE_M_A']}*{c}{r3_l_fe}*100-{cell_map['SMS_RFE_M_B']})/100))", fmt_pct)
    r3_rfe_sms = r3; r3 = add_ts_row(ws_sc3, r3, "Суммарное извлечение Fe в предконцентрат СМС", "%", lambda y, c: f"=MIN(1,{c}{r3_rfe_m}+(1-{c}{r3_rfe_m})*{cell_map['SMS_RFE_NM_SHARE']})", fmt_pct)
    r3_rp_sms = r3; r3 = add_ts_row(ws_sc3, r3, "Суммарное извлечение P2O5 в предконцентрат СМС", "%", lambda y, c: f"=MAX(0,MIN(1,({cell_map['SMS_RP_A']}*{c}{r3_l_p}*100+{cell_map['SMS_RP_B1']}+{cell_map['SMS_RP_B2']})/100))", fmt_pct)

    r3_fe_of = r3; r3 = add_ts_row(ws_sc3, r3, "Содержание Fe в питании ОФ (после СМС)", "%", lambda y, c: f"=({c}{r3_l_fe}*{c}{r3_rfe_sms})/{c}{r3_yc}", fmt_pct)
    r3_p_of = r3; r3 = add_ts_row(ws_sc3, r3, "Содержание P2O5 в питании ОФ (после СМС)", "%", lambda y, c: f"=({c}{r3_l_p}*{c}{r3_rp_sms})/{c}{r3_yc}", fmt_pct)
    r3_zr_of = r3; r3 = add_ts_row(ws_sc3, r3, "Содержание ZrO2 в питании ОФ (после СМС)", "%", lambda y, c: f"=({c}{r3_l_zr}*{cell_map['SMS_REC_ZR']})/{c}{r3_yc}", fmt_pct)

    r3 = add_ts_section(ws_sc3, r3, "2. ВЫПУСК КОНЦЕНТРАТОВ, ВЫРУЧКА, OPEX И EBITDA")
    r3_rec_fe = r3; r3 = add_ts_row(ws_sc3, r3, "Извлечение Fe в ЖРК на ОФ", "%", lambda y, c: f"=MAX(0,MIN({cell_map['MAX_REC_FE']},({cell_map['OF_FE_A']}-{cell_map['OF_FE_B']}/({c}{r3_fe_of}*100))/100))", fmt_pct)
    r3_rec_p = r3; r3 = add_ts_row(ws_sc3, r3, "Извлечение P2O5 в АПК на ОФ", "%", lambda y, c: f"=MAX(0,MIN({cell_map['MAX_REC_P']},({cell_map['OF_P_A']}-{cell_map['OF_P_B']}/({c}{r3_p_of}*100))/100))", fmt_pct)
    r3_rec_zr = r3; r3 = add_ts_row(ws_sc3, r3, "Извлечение ZrO2 в БК на ОФ", "%", lambda y, c: f"=MAX(0,MIN({cell_map['MAX_REC_ZR']},({cell_map['OF_ZR_A']}-{cell_map['OF_ZR_B']}/({c}{r3_zr_of}*100))/100))", fmt_pct)

    r3_q_fe = r3; r3 = add_ts_row(ws_sc3, r3, "Выпуск товарного ЖРК", "млн т", lambda y, c: f"=({c}{r3_dry_of}*{c}{r3_fe_of}*{c}{r3_rec_fe})/{cell_map['GRADE_FE_CONC']}", fmt_dec4)
    r3_q_p = r3; r3 = add_ts_row(ws_sc3, r3, "Выпуск товарного АПК", "млн т", lambda y, c: f"=({c}{r3_dry_of}*{c}{r3_p_of}*{c}{r3_rec_p})/{cell_map['GRADE_P_CONC']}", fmt_dec4)
    r3_q_zr = r3; r3 = add_ts_row(ws_sc3, r3, "Выпуск товарного БК (с учетом содерж. ZrO2 в БК)", "млн т", lambda y, c: f"=({c}{r3_dry_of}*{c}{r3_zr_of}*{c}{r3_rec_zr})/{cell_map['GRADE_ZR_CONC']}", fmt_dec4)

    r3_rev = r3; r3 = add_ts_row(ws_sc3, r3, "Выручка от реализации (концентраты + экономия щебня)", "млн руб.", lambda y, c: f"=({c}{r3_q_fe}*{c}{r3_l_pfe}+{c}{r3_q_p}*{c}{r3_l_pp}+{c}{r3_q_zr}*{c}{r3_l_pzr})*{c}{r3_l_fx}+IF({cell_map['SMS_TAIL_OPT']}=2,{c}{r3_wet_tail}*{cell_map['GRAVEL_VAL']}*{c}{r3_l_idx},0)", fmt_mrub, "TOTAL")
    r3_opx_mine = r3; r3 = add_ts_row(ws_sc3, r3, "OPEX: Добыча (НДПИ + БВР + Экскавация на весь объем)", "млн руб.", lambda y, c: f"={c}{r3_wet_m}*({cell_map['OPEX_NDPI']}+{cell_map['OPEX_BVR']}+{cell_map['OPEX_EXC']})*{c}{r3_l_idx}", fmt_mrub)
    r3_opx_tr = r3; r3 = add_ts_row(ws_sc3, r3, "OPEX: Карьерный транспорт (Карьер->СМС->ОФ/Отвал)", "млн руб.", lambda y, c: f"=({c}{r3_wet_m}*{cell_map['DIST_TO_SMS']}+{c}{r3_l_cap}*{cell_map['DIST_SMS_OF']}+{c}{r3_wet_tail}*IF({cell_map['SMS_TAIL_OPT']}=1,{cell_map['DIST_SMS_WASTE']},{cell_map['DIST_SMS_GRAVEL']}))*{cell_map['OPEX_TR']}*{c}{r3_l_idx}", fmt_mrub)
    r3_opx_of = r3; r3 = add_ts_row(ws_sc3, r3, "OPEX: Передел ДСК-СМС и обогащение на ОФ", "млн руб.", lambda y, c: f"=({c}{r3_dry_m}*{cell_map['OPEX_SMS']}+{c}{r3_dry_of}*{cell_map['OPEX_OF_TOT']})*{c}{r3_l_idx}", fmt_mrub)
    r3_opx_tot = r3; r3 = add_ts_row(ws_sc3, r3, "ИТОГО OPEX (Сценарий 3)", "млн руб.", lambda y, c: f"=SUM({c}{r3_opx_mine}:{c}{r3_opx_of})", fmt_mrub, "TOTAL")
    r3_ebitda = r3; r3 = add_ts_row(ws_sc3, r3, "EBITDA (Сценарий 3: ДСК-СМС -> ОФ)", "млн руб.", lambda y, c: f"={c}{r3_rev}-{c}{r3_opx_tot}", fmt_mrub, "TOTAL")
    # =========================================================================
    # ЛИСТ 5: MINING_CAPEX_SCHEDULE (ПАРК ТЕХНИКИ, CAPEX И АМОРТИЗАЦИЯ)
    # =========================================================================
    setup_calc_sheet(
        ws_capex,
        "РАСЧЕТ ПАРКА ТЕХНИКИ, CAPEX И АМОРТИЗАЦИИ (С УЧЕТОМ СПИСАНИЯ ПОСЛЕ СПИ)",
        "Учитывает доп. экскавацию и грузооборот в Сц.3, замену техники при списании и линейную амортизацию действующих активов."
    )
    rc = 6
    rc = add_ts_section(ws_capex, rc, "0. БЛОК ССЫЛОК НА НОРМАТИВЫ ТЕХНИКИ И ОБЪЕМЫ (РАЗВЕРНУТЬ ПО '+')")
    rc_l_idx = rc; rc = add_ts_row(ws_capex, rc, "   Индекс цен CAPEX (Inputs)", "коэф.", lambda y, c: f"=Inputs!{c}{macro_rows['IDX_CAPEX']}", fmt_dec4, "LINK_GRP")
    rc_l_pekg = rc; rc = add_ts_row(ws_capex, rc, "   Производительность ЭКГ-12м3 (Inputs)", "млн т/год", lambda y, c: f"={cell_map['PROD_EKG']}", fmt_dec2, "LINK_GRP")
    rc_l_cekg = rc; rc = add_ts_row(ws_capex, rc, "   Цена 1 ед. ЭКГ-12м3 (Inputs)", "млн руб.", lambda y, c: f"={cell_map['COST_EKG']}", fmt_mrub, "LINK_GRP")
    rc_l_lekg = rc; rc = add_ts_row(ws_capex, rc, "   Срок службы ЭКГ-12м3 (Inputs)", "лет", lambda y, c: f"={cell_map['LIFE_EKG']}", fmt_int, "LINK_GRP")
    rc_l_ptrk = rc; rc = add_ts_row(ws_capex, rc, "   Производительность самосвала 220т (Inputs)", "млн т*км/год", lambda y, c: f"={cell_map['PROD_TRUCK']}", fmt_dec2, "LINK_GRP")
    rc_l_ctrk = rc; rc = add_ts_row(ws_capex, rc, "   Цена 1 ед. самосвала 220т (Inputs)", "млн руб.", lambda y, c: f"={cell_map['COST_TRUCK']}", fmt_mrub, "LINK_GRP")
    rc_l_ltrk = rc; rc = add_ts_row(ws_capex, rc, "   Срок службы самосвала 220т (Inputs)", "лет", lambda y, c: f"={cell_map['LIFE_TRUCK']}", fmt_int, "LINK_GRP")
    rc_l_rdoz = rc; rc = add_ts_row(ws_capex, rc, "   Норматив бульдозеров на 1 ЭКГ-12м3 (Inputs)", "ед./экск.", lambda y, c: f"={cell_map['RATIO_DOZER']}", fmt_dec2, "LINK_GRP")
    rc_l_cdoz = rc; rc = add_ts_row(ws_capex, rc, "   Цена 1 ед. тяжелого бульдозера (Inputs)", "млн руб.", lambda y, c: f"={cell_map['COST_DOZER']}", fmt_mrub, "LINK_GRP")
    rc_l_ldoz = rc; rc = add_ts_row(ws_capex, rc, "   Срок службы тяжелого бульдозера (Inputs)", "лет", lambda y, c: f"={cell_map['LIFE_DOZER']}", fmt_int, "LINK_GRP")
    rc_l_lplnt = rc; rc = add_ts_row(ws_capex, rc, "   Срок полезного использования комплекса ДСК-СМС (Inputs)", "лет", lambda y, c: f"={cell_map['LIFE_SMS_PLANT']}", fmt_int, "LINK_GRP")

    def depr_formula(y, c, cap_row, life_row):
        return f"=SUM(OFFSET({c}{cap_row},0,-MIN(COLUMN()-3,{c}{life_row})+1,1,MIN(COLUMN()-3,{c}{life_row})))/{c}{life_row}"

    def build_fleet_block(ws, r_start, scen_title, exc_formula_fn, tkm_formula_fn, plant_capex_fn):
        r = add_ts_section(ws, r_start, scen_title)
        r_exc = r; r = add_ts_row(ws, r, "Объем экскавации горной массы", "млн т", exc_formula_fn, fmt_dec2, "LINK")
        r_tkm = r; r = add_ts_row(ws, r, "Грузооборот карьерного автотранспорта", "млн т*км", tkm_formula_fn, fmt_dec2, "LINK")

        # --- ЭКГ-12м3 ---
        r_ekg_req = r; r = add_ts_row(ws, r, "ЭКГ-12м3: Требуемый списочный парк (округл. вверх)", "ед.", lambda y, c: f"=ROUNDUP({c}{r_exc}/{c}{rc_l_pekg},0)", fmt_int)
        r_ekg_ret = r; r = add_ts_row(ws, r, "ЭКГ-12м3: Списание по истечении СПИ", "ед.", lambda y, c: f"=IF(COLUMN()-3>{c}{rc_l_lekg},OFFSET({c}{r+1},0,-{c}{rc_l_lekg}),0)", fmt_int)
        r_ekg_buy = r; r = add_ts_row(ws, r, "ЭКГ-12м3: Закупка новых единиц (расширение + замена)", "ед.", lambda y, c: f"=MAX(0,{c}{r_ekg_req}-{get_column_letter(2+y)}{r_ekg_req}+{c}{r_ekg_ret})" if y > 1 else f"={c}{r_ekg_req}", fmt_int)
        r_ekg_cap = r; r = add_ts_row(ws, r, "CAPEX: Приобретение экскаваторов ЭКГ-12м3", "млн руб.", lambda y, c: f"={c}{r_ekg_buy}*{c}{rc_l_cekg}*{c}{rc_l_idx}", fmt_mrub)
        r_ekg_dep = r; r = add_ts_row(ws, r, "Амортизация: Экскаваторы ЭКГ-12м3 (линейная)", "млн руб.", lambda y, c: depr_formula(y, c, r_ekg_cap, rc_l_lekg), fmt_mrub)

        # --- Самосвалы 220т ---
        r_trk_req = r; r = add_ts_row(ws, r, "Самосвалы 220т: Требуемый списочный парк", "ед.", lambda y, c: f"=ROUNDUP({c}{r_tkm}/{c}{rc_l_ptrk},0)", fmt_int)
        r_trk_ret = r; r = add_ts_row(ws, r, "Самосвалы 220т: Списание по истечении СПИ", "ед.", lambda y, c: f"=IF(COLUMN()-3>{c}{rc_l_ltrk},OFFSET({c}{r+1},0,-{c}{rc_l_ltrk}),0)", fmt_int)
        r_trk_buy = r; r = add_ts_row(ws, r, "Самосвалы 220т: Закупка новых единиц (расширение + замена)", "ед.", lambda y, c: f"=MAX(0,{c}{r_trk_req}-{get_column_letter(2+y)}{r_trk_req}+{c}{r_trk_ret})" if y > 1 else f"={c}{r_trk_req}", fmt_int)
        r_trk_cap = r; r = add_ts_row(ws, r, "CAPEX: Приобретение самосвалов 220т", "млн руб.", lambda y, c: f"={c}{r_trk_buy}*{c}{rc_l_ctrk}*{c}{rc_l_idx}", fmt_mrub)
        r_trk_dep = r; r = add_ts_row(ws, r, "Амортизация: Самосвалы 220т (линейная)", "млн руб.", lambda y, c: depr_formula(y, c, r_trk_cap, rc_l_ltrk), fmt_mrub)

        # --- Бульдозеры ---
        r_doz_req = r; r = add_ts_row(ws, r, "Бульдозеры тяжелые: Требуемый парк", "ед.", lambda y, c: f"=ROUNDUP({c}{r_ekg_req}*{c}{rc_l_rdoz},0)", fmt_int)
        r_doz_ret = r; r = add_ts_row(ws, r, "Бульдозеры тяжелые: Списание по истечении СПИ", "ед.", lambda y, c: f"=IF(COLUMN()-3>{c}{rc_l_ldoz},OFFSET({c}{r+1},0,-{c}{rc_l_ldoz}),0)", fmt_int)
        r_doz_buy = r; r = add_ts_row(ws, r, "Бульдозеры тяжелые: Закупка новых единиц", "ед.", lambda y, c: f"=MAX(0,{c}{r_doz_req}-{get_column_letter(2+y)}{r_doz_req}+{c}{r_doz_ret})" if y > 1 else f"={c}{r_doz_req}", fmt_int)
        r_doz_cap = r; r = add_ts_row(ws, r, "CAPEX: Приобретение тяжелых бульдозеров", "млн руб.", lambda y, c: f"={c}{r_doz_buy}*{c}{rc_l_cdoz}*{c}{rc_l_idx}", fmt_mrub)
        r_doz_dep = r; r = add_ts_row(ws, r, "Амортизация: Тяжелые бульдозеры (линейная)", "млн руб.", lambda y, c: depr_formula(y, c, r_doz_cap, rc_l_ldoz), fmt_mrub)

        # --- Итоги CAPEX и амортизации по сценарию ---
        r_mine_cap = r; r = add_ts_row(ws, r, "ИТОГО CAPEX на горную технику", "млн руб.", lambda y, c: f"={c}{r_ekg_cap}+{c}{r_trk_cap}+{c}{r_doz_cap}", fmt_mrub, "TOTAL")
        r_plnt_cap = r; r = add_ts_row(ws, r, "CAPEX строительства комплекса ДСК-СМС", "млн руб.", plant_capex_fn, fmt_mrub)
        r_plnt_dep = r; r = add_ts_row(ws, r, "Амортизация комплекса ДСК-СМС (линейная)", "млн руб.", lambda y, c: depr_formula(y, c, r_plnt_cap, rc_l_lplnt), fmt_mrub)

        r_tot_cap = r; r = add_ts_row(ws, r, "ВСЕГО CAPEX ПО СЦЕНАРИЮ", "млн руб.", lambda y, c: f"={c}{r_mine_cap}+{c}{r_plnt_cap}", fmt_mrub, "TOTAL")
        r_tot_dep = r; r = add_ts_row(ws, r, "ВСЕГО АМОРТИЗАЦИЯ ПО СЦЕНАРИЮ (ДЛЯ НАЛОГА НА ПРИБЫЛЬ)", "млн руб.", lambda y, c: f"={c}{r_ekg_dep}+{c}{r_trk_dep}+{c}{r_doz_dep}+{c}{r_plnt_dep}", fmt_mrub, "TOTAL")

        fleet_rows = {
            "ekg_req": r_ekg_req,
            "trk_req": r_trk_req,
            "doz_req": r_doz_req,
            "mine_cap": r_mine_cap,
            "tot_cap": r_tot_cap,
            "tot_dep": r_tot_dep,
        }
        return r, fleet_rows

    rc, sc2_fl = build_fleet_block(
        ws_capex, rc,
        "1. СЦЕНАРИЙ 2 (ПРЯМАЯ ОФ): ПОТРЕБНОСТЬ В ТЕХНИКЕ, CAPEX И АМОРТИЗАЦИЯ",
        lambda y, c: f"=Sc2_Direct_OF!{c}{r2_wet_m}",
        lambda y, c: f"=Sc2_Direct_OF!{c}{r2_wet_m}*{cell_map['DIST_OF']}",
        lambda y, c: 0.0
    )

    rc += 1
    rc, sc3_fl = build_fleet_block(
        ws_capex, rc,
        "2. СЦЕНАРИЙ 3 (ДСК-СМС -> ОФ): ДОП. ГОРНАЯ МАССА, ТЕХНИКА, CAPEX И АМОРТИЗАЦИЯ",
        lambda y, c: f"=Sc3_SMS_OF!{c}{r3_wet_m}",
        lambda y, c: f"=Sc3_SMS_OF!{c}{r3_wet_m}*{cell_map['DIST_TO_SMS']}+Sc3_SMS_OF!{c}{r3_l_cap}*{cell_map['DIST_SMS_OF']}+Sc3_SMS_OF!{c}{r3_wet_tail}*IF({cell_map['SMS_TAIL_OPT']}=1,{cell_map['DIST_SMS_WASTE']},{cell_map['DIST_SMS_GRAVEL']})",
        lambda y, c: f"={cell_map['CAPEX_SMS_PLANT']}*{c}{rc_l_idx}" if y == 1 else 0.0
    )

    rc += 1
    rc = add_ts_section(ws_capex, rc, "3. ПРИРОСТНЫЙ CAPEX И АМОРТИЗАЦИЯ СЦЕНАРИЯ 3 ОТНОСИТЕЛЬНО СЦЕНАРИЯ 2")
    r_cap_delta_mine = rc; rc = add_ts_row(ws_capex, rc, "Дополнительный CAPEX на горную технику (Сц.3 - Сц.2)", "млн руб.", lambda y, c: f"={c}{sc3_fl['mine_cap']}-{c}{sc2_fl['mine_cap']}", fmt_mrub, "TOTAL")
    r_cap_delta_tot = rc; rc = add_ts_row(ws_capex, rc, "Совокупный приростный CAPEX (Техника + ДСК-СМС)", "млн руб.", lambda y, c: f"={c}{sc3_fl['tot_cap']}-{c}{sc2_fl['tot_cap']}", fmt_mrub, "TOTAL")
    r_dep_delta_tot = rc; rc = add_ts_row(ws_capex, rc, "Приростная амортизация (Налоговый щит Сц.3 - Сц.2)", "млн руб.", lambda y, c: f"={c}{sc3_fl['tot_dep']}-{c}{sc2_fl['tot_dep']}", fmt_mrub, "TOTAL")

    # =========================================================================
    # ЛИСТ 6: EXECUTIVE_SUMMARY (НАЛОГИ, ПОСЛЕНАЛОГОВЫЙ FCF, NPV И IRR)
    # =========================================================================
    setup_calc_sheet(
        ws_sum,
        "EXECUTIVE SUMMARY: ПОСЛЕНАЛОГОВАЯ ОЦЕНКА ПРОЕКТА ДСК-СМС (СЦ.3 ПРОТИВ СЦ.2)",
        "Включает амортизацию техники и комплекса СМС, налог на прибыль (25%) и посленалоговый денежный поток (After-Tax FCF)."
    )
    rs = 6
    rs = add_ts_section(ws_sum, rs, "0. БЛОК ССЫЛОК НА СТАВКИ, ПОТОКИ И АМОРТИЗАЦИЮ (РАЗВЕРНУТЬ ПО '+')")
    rs_l_wacc = rs; rs = add_ts_row(ws_sum, rs, "   Ставка дисконтирования WACC (Inputs)", "%", lambda y, c: f"=Inputs!{c}{macro_rows['WACC']}", fmt_pct, "LINK_GRP")
    rs_l_tax = rs; rs = add_ts_row(ws_sum, rs, "   Ставка налога на прибыль (Inputs)", "%", lambda y, c: f"={cell_map['TAX_RATE']}", fmt_pct, "LINK_GRP")
    rs_eb2 = rs; rs = add_ts_row(ws_sum, rs, "   EBITDA Сценария 2: Прямая ОФ (Sc2_Direct_OF)", "млн руб.", lambda y, c: f"=Sc2_Direct_OF!{c}{r2_ebitda}", fmt_mrub, "LINK_GRP")
    rs_eb3 = rs; rs = add_ts_row(ws_sum, rs, "   EBITDA Сценария 3: ДСК-СМС (Sc3_SMS_OF)", "млн руб.", lambda y, c: f"=Sc3_SMS_OF!{c}{r3_ebitda}", fmt_mrub, "LINK_GRP")
    rs_dep2 = rs; rs = add_ts_row(ws_sum, rs, "   Амортизация Сценария 2 (Mining_CAPEX_Schedule)", "млн руб.", lambda y, c: f"=Mining_CAPEX_Schedule!{c}{sc2_fl['tot_dep']}", fmt_mrub, "LINK_GRP")
    rs_dep3 = rs; rs = add_ts_row(ws_sum, rs, "   Амортизация Сценария 3 (Mining_CAPEX_Schedule)", "млн руб.", lambda y, c: f"=Mining_CAPEX_Schedule!{c}{sc3_fl['tot_dep']}", fmt_mrub, "LINK_GRP")
    rs_cap2 = rs; rs = add_ts_row(ws_sum, rs, "   CAPEX Сценария 2 (Mining_CAPEX_Schedule)", "млн руб.", lambda y, c: f"=Mining_CAPEX_Schedule!{c}{sc2_fl['tot_cap']}", fmt_mrub, "LINK_GRP")
    rs_cap3 = rs; rs = add_ts_row(ws_sum, rs, "   CAPEX Сценария 3 (Mining_CAPEX_Schedule)", "млн руб.", lambda y, c: f"=Mining_CAPEX_Schedule!{c}{sc3_fl['tot_cap']}", fmt_mrub, "LINK_GRP")

    rs = add_ts_section(ws_sum, rs, "1. СВОДНЫЕ ДЕНЕЖНЫЕ ПОТОКИ ПО СЦЕНАРИЯМ (С УЧЕТОМ АМОРТИЗАЦИИ И НАЛОГОВ)")
    rs_ebit2 = rs; rs = add_ts_row(ws_sum, rs, "Прибыль до налогообложения (EBIT) — Сценарий 2", "млн руб.", lambda y, c: f"={c}{rs_eb2}-{c}{rs_dep2}", fmt_mrub)
    rs_tax2 = rs; rs = add_ts_row(ws_sum, rs, "Налог на прибыль — Сценарий 2", "млн руб.", lambda y, c: f"=MAX(0,{c}{rs_ebit2}*{c}{rs_l_tax})", fmt_mrub)
    rs_fcf2 = rs; rs = add_ts_row(ws_sum, rs, "Посленалоговый FCF — Сценарий 2: Прямая ОФ", "млн руб.", lambda y, c: f"={c}{rs_eb2}-{c}{rs_tax2}-{c}{rs_cap2}", fmt_mrub, "TOTAL")

    rs_ebit3 = rs; rs = add_ts_row(ws_sum, rs, "Прибыль до налогообложения (EBIT) — Сценарий 3", "млн руб.", lambda y, c: f"={c}{rs_eb3}-{c}{rs_dep3}", fmt_mrub)
    rs_tax3 = rs; rs = add_ts_row(ws_sum, rs, "Налог на прибыль — Сценарий 3", "млн руб.", lambda y, c: f"=MAX(0,{c}{rs_ebit3}*{c}{rs_l_tax})", fmt_mrub)
    rs_fcf3 = rs; rs = add_ts_row(ws_sum, rs, "Посленалоговый FCF — Сценарий 3: ДСК-СМС -> ОФ", "млн руб.", lambda y, c: f"={c}{rs_eb3}-{c}{rs_tax3}-{c}{rs_cap3}", fmt_mrub, "TOTAL")

    rs = add_ts_section(ws_sum, rs, "2. ПРИРОСТНЫЙ ЭФФЕКТ ОТ ВНЕДРЕНИЯ ДСК-СМС (СЦЕНАРИЙ 3 МИНУС СЦЕНАРИЙ 2)")
    rs_deb = rs; rs = add_ts_row(ws_sum, rs, "Прирост EBITDA (ΔEBITDA = Сц.3 - Сц.2)", "млн руб.", lambda y, c: f"={c}{rs_eb3}-{c}{rs_eb2}", fmt_mrub)
    rs_ddep = rs; rs = add_ts_row(ws_sum, rs, "Прирост амортизации (ΔАмортизация = Сц.3 - Сц.2)", "млн руб.", lambda y, c: f"={c}{rs_dep3}-{c}{rs_dep2}", fmt_mrub)
    rs_dtax = rs; rs = add_ts_row(ws_sum, rs, "Прирост налога на прибыль (ΔНалог = Сц.3 - Сц.2)", "млн руб.", lambda y, c: f"={c}{rs_tax3}-{c}{rs_tax2}", fmt_mrub)
    rs_dcap = rs; rs = add_ts_row(ws_sum, rs, "Прирост CAPEX (ΔCAPEX = Техника + Комплекс СМС)", "млн руб.", lambda y, c: f"={c}{rs_cap3}-{c}{rs_cap2}", fmt_mrub)
    rs_dfcf = rs; rs = add_ts_row(ws_sum, rs, "Чистый посленалоговый приростный поток (After-Tax Incremental FCF)", "млн руб.", lambda y, c: f"={c}{rs_fcf3}-{c}{rs_fcf2}", fmt_mrub, "TOTAL")

    rs_df = rs; rs = add_ts_row(
        ws_sum, rs,
        "Коэффициент дисконтирования (переменная WACC по годам)",
        "коэф.",
        lambda y, c: f"=1/(1+{c}{rs_l_wacc})" if y == 1 else f"={get_column_letter(2+y)}{rs_df}/(1+{c}{rs_l_wacc})",
        fmt_dec4
    )
    rs_pv = rs; rs = add_ts_row(ws_sum, rs, "Дисконтированный приростный поток (PV Incremental FCF)", "млн руб.", lambda y, c: f"={c}{rs_dfcf}*{c}{rs_df}", fmt_mrub)
    rs_cum_pv = rs; rs = add_ts_row(
        ws_sum, rs,
        "Накопленный дисконтированный поток (Cumulative NPV)",
        "млн руб.",
        lambda y, c: f"={c}{rs_pv}" if y == 1 else f"={get_column_letter(2+y)}{rs_cum_pv}+{c}{rs_pv}",
        fmt_mrub, "TOTAL"
    )

    rs += 1
    first_y_col = get_column_letter(4)
    last_y_col = get_column_letter(3 + HORIZON)

    ws_sum.merge_cells(start_row=rs, start_column=2, end_row=rs, end_column=4)
    k_hdr = ws_sum.cell(row=rs, column=2, value="ИНТЕГРАЛЬНЫЕ ПОКАЗАТЕЛИ ЭФФЕКТИВНОСТИ ПРОЕКТА ДСК-СМС (AFTER-TAX)")
    k_hdr.font = f_sec_hdr
    k_hdr.fill = fill_sec_hdr
    ws_sum.row_dimensions[rs].height = 22
    rs += 1

    kpi_rows = (
        ("Чистый дисконтированный доход проекта СМС (NPV, 15 лет)", f"=SUM({first_y_col}{rs_pv}:{last_y_col}{rs_pv})", fmt_mrub),
        ("Внутренняя норма доходности проекта СМС (IRR)", f'=IFERROR(IRR({first_y_col}{rs_dfcf}:{last_y_col}{rs_dfcf}),"Н/Д")', fmt_pct),
        ("Суммарный доп. CAPEX на горную технику за 15 лет", f"=SUM(Mining_CAPEX_Schedule!{first_y_col}{r_cap_delta_mine}:{last_y_col}{r_cap_delta_mine})", fmt_mrub),
        ("Суммарный прирост EBITDA за 15 лет", f"=SUM({first_y_col}{rs_deb}:{last_y_col}{rs_deb})", fmt_mrub),
        ("Суммарный налоговый щит от амортизации Сц.3 (25% * ΔАморт.)", f"=SUM({first_y_col}{rs_ddep}:{last_y_col}{rs_ddep})*{cell_map['TAX_RATE']}", fmt_mrub),
    )

    for k_name, k_form, k_fmt in kpi_rows:
        ws_sum.merge_cells(start_row=rs, start_column=2, end_row=rs, end_column=3)
        c_kn = ws_sum.cell(row=rs, column=2, value=k_name)
        c_kn.font = f_total
        c_kn.border = border_data

        c_kv = ws_sum.cell(row=rs, column=4, value=k_form)
        c_kv.font = f_total
        c_kv.fill = fill_accent
        c_kv.border = border_total
        c_kv.number_format = k_fmt
        c_kv.alignment = Alignment(horizontal="right")
        rs += 1
    # =========================================================================
    # ЛИСТ 7: CHARTS_DASHBOARD (ВИЗУАЛИЗАЦИЯ ДИНАМИКИ ПАРКА, CAPEX, EBITDA И NPV)
    # =========================================================================
    for sv in ws_ch.views.sheetView:
        sv.showGridLines = True

    ws_ch["B2"] = "CHARTS_DASHBOARD: ВИЗУАЛИЗАЦИЯ ЭКОНОМИКИ И ПОТРЕБНОСТИ В ГОРНОЙ ТЕХНИКЕ"
    ws_ch["B2"].font = f_title
    ws_ch["B3"] = "Графики автоматически обновляются при изменении геологии, цен или нормативов техники в Inputs."
    ws_ch["B3"].font = f_note

    ch_headers = ["Показатель для графиков", "Ед. изм."] + [f"Год {y}" for y in range(1, HORIZON + 1)]
    for idx_h, h_val in enumerate(ch_headers):
        c = ws_ch.cell(row=5, column=2 + idx_h, value=h_val)
        c.font = f_tbl_hdr
        c.fill = fill_tbl_hdr
        c.border = border_data
        c.alignment = Alignment(horizontal="center" if idx_h > 0 else "left")

    chart_series = (
        ("EBITDA — Сценарий 2 (Прямая ОФ)", "млн руб.", lambda c: f"=Sc2_Direct_OF!{c}{r2_ebitda}", fmt_mrub),
        ("EBITDA — Сценарий 3 (ДСК-СМС -> ОФ)", "млн руб.", lambda c: f"=Sc3_SMS_OF!{c}{r3_ebitda}", fmt_mrub),
        ("Сц.3: Парк экскаваторов ЭКГ-12м3", "ед.", lambda c: f"=Mining_CAPEX_Schedule!{c}{sc3_fl['ekg_req']}", fmt_int),
        ("Сц.3: Парк самосвалов 220т", "ед.", lambda c: f"=Mining_CAPEX_Schedule!{c}{sc3_fl['trk_req']}", fmt_int),
        ("Сц.3: Парк тяжелых бульдозеров", "ед.", lambda c: f"=Mining_CAPEX_Schedule!{c}{sc3_fl['doz_req']}", fmt_int),
        ("Доп. CAPEX на горную технику (Сц.3 - Сц.2)", "млн руб.", lambda c: f"=Mining_CAPEX_Schedule!{c}{r_cap_delta_mine}", fmt_mrub),
        ("Совокупный приростный CAPEX (Техника + ДСК-СМС)", "млн руб.", lambda c: f"=Mining_CAPEX_Schedule!{c}{r_cap_delta_tot}", fmt_mrub),
        ("Накопленный дисконтированный поток (Cumulative NPV)", "млн руб.", lambda c: f"=Executive_Summary!{c}{rs_cum_pv}", fmt_mrub),
    )

    for idx_s, (s_name, s_unit, s_fn, s_fmt) in enumerate(chart_series):
        r_now = 6 + idx_s
        c_n = ws_ch.cell(row=r_now, column=2, value=s_name)
        c_n.font = f_formula
        c_n.border = border_data

        c_u = ws_ch.cell(row=r_now, column=3, value=s_unit)
        c_u.font = f_note
        c_u.border = border_data
        c_u.alignment = Alignment(horizontal="center")

        for y in range(1, HORIZON + 1):
            col_let = get_column_letter(3 + y)
            c_v = ws_ch.cell(row=r_now, column=3 + y, value=s_fn(col_let))
            c_v.font = f_link
            c_v.border = border_data
            c_v.number_format = s_fmt

    cats_ref = Reference(ws_ch, min_col=4, min_row=5, max_col=3 + HORIZON)

    ch1 = LineChart()
    ch1.title = "Динамика годовой EBITDA: Сценарий 2 (Прямая ОФ) против Сценария 3 (ДСК-СМС)"
    ch1.style = 10
    ch1.y_axis.title = "млн руб."
    ch1.width = 21
    ch1.height = 11
    ch1.add_data(Reference(ws_ch, min_col=2, min_row=6, max_col=3 + HORIZON, max_row=7), from_rows=True, titles_from_data=True)
    ch1.set_categories(cats_ref)
    ws_ch.add_chart(ch1, "B16")

    ch2 = BarChart()
    ch2.title = "Списочный парк горной техники в Сценарии 3 (с учетом доп. добычи для СМС)"
    ch2.style = 11
    ch2.y_axis.title = "Количество, ед."
    ch2.width = 21
    ch2.height = 11
    ch2.add_data(Reference(ws_ch, min_col=2, min_row=8, max_col=3 + HORIZON, max_row=10), from_rows=True, titles_from_data=True)
    ch2.set_categories(cats_ref)
    ws_ch.add_chart(ch2, "K16")

    ch3 = BarChart()
    ch3.title = "График приростного CAPEX (пики первоначальных закупок и замены при списании)"
    ch3.style = 12
    ch3.y_axis.title = "млн руб."
    ch3.width = 21
    ch3.height = 11
    ch3.add_data(Reference(ws_ch, min_col=2, min_row=11, max_col=3 + HORIZON, max_row=12), from_rows=True, titles_from_data=True)
    ch3.set_categories(cats_ref)
    ws_ch.add_chart(ch3, "B38")

    ch4 = LineChart()
    ch4.title = "Профиль окупаемости проекта ДСК-СМС (Накопленный дисконтированный поток, NPV)"
    ch4.style = 10
    ch4.y_axis.title = "млн руб."
    ch4.width = 21
    ch4.height = 11
    ch4.add_data(Reference(ws_ch, min_col=2, min_row=13, max_col=3 + HORIZON, max_row=13), from_rows=True, titles_from_data=True)
    ch4.set_categories(cats_ref)
    ws_ch.add_chart(ch4, "K38")

    ws_ch.column_dimensions["A"].width = 3
    ws_ch.column_dimensions["B"].width = 48
    ws_ch.column_dimensions["C"].width = 12
    for y in range(1, HORIZON + 1):
        ws_ch.column_dimensions[get_column_letter(3 + y)].width = 13
    # =========================================================================
    # ЛИСТ 8: SENSITIVITY_ANALYSIS (ДВУХФАКТОРНЫЙ АНАЛИЗ ЧУВСТВИТЕЛЬНОСТИ NPV)
    # =========================================================================
    for sv in ws_sens.views.sheetView:
        sv.showGridLines = True

    ws_sens["B2"] = "SENSITIVITY_ANALYSIS: АНАЛИЗ ЧУВСТВИТЕЛЬНОСТИ ПОСЛЕНАЛОГОВОГО NPV (МЛН РУБ.)"
    ws_sens["B2"].font = f_title
    ws_sens["B3"] = "Оценка устойчивости проекта ДСК-СМС (Сц.3 - Сц.2) к колебаниям цен на концентраты и CAPEX (с учетом налогового щита)."
    ws_sens["B3"].font = f_note

    # Базовые компоненты NPV на листе Executive_Summary для факторной декомпозиции:
    # PV_Rev_Delta = PV(ΔВыручки * (1 - Tax))
    # PV_Opex_Delta = PV(ΔOPEX * (1 - Tax))
    # PV_TaxShield = PV(ΔАмортизации * Tax) -> пропорционален CAPEX
    # PV_Capex_Delta = PV(ΔCAPEX) -> пропорционален CAPEX
    r_s = 5
    ws_sens.merge_cells(start_row=r_s, start_column=2, end_row=r_s, end_column=4)
    h_dec = ws_sens.cell(row=r_s, column=2, value="БАЗОВАЯ ДЕКОМПОЗИЦИЯ ПРИВЕДЕННЫХ ПОТОКОВ (PV, МЛН РУБ.)")
    h_dec.font = f_sec_hdr
    h_dec.fill = fill_sec_hdr
    ws_sens.row_dimensions[r_s].height = 20

    decomp_items = (
        ("PV прироста выручки (после налога 25%)",
         f"=SUMPRODUCT((Sc3_SMS_OF!{first_y_col}{r3_rev}:{last_y_col}{r3_rev}-Sc2_Direct_OF!{first_y_col}{r2_rev}:{last_y_col}{r2_rev})*(1-{cell_map['TAX_RATE']}),Executive_Summary!{first_y_col}{rs_df}:{last_y_col}{rs_df})"),
        ("PV прироста OPEX (после налога 25%)",
         f"=SUMPRODUCT((Sc3_SMS_OF!{first_y_col}{r3_opx_tot}:{last_y_col}{r3_opx_tot}-Sc2_Direct_OF!{first_y_col}{r2_opx_tot}:{last_y_col}{r2_opx_tot})*(1-{cell_map['TAX_RATE']}),Executive_Summary!{first_y_col}{rs_df}:{last_y_col}{rs_df})"),
        ("PV налогового щита от ΔАмортизации (25%)",
         f"=SUMPRODUCT(Executive_Summary!{first_y_col}{rs_ddep}:{last_y_col}{rs_ddep}*{cell_map['TAX_RATE']},Executive_Summary!{first_y_col}{rs_df}:{last_y_col}{rs_df})"),
        ("PV совокупного приростного CAPEX (Сц.3 - Сц.2)",
         f"=SUMPRODUCT(Executive_Summary!{first_y_col}{rs_dcap}:{last_y_col}{rs_dcap},Executive_Summary!{first_y_col}{rs_df}:{last_y_col}{rs_df})"),
        ("Контроль: Базовый After-Tax NPV (0% / 0%)",
         "=D6-D7+D8-D9"),
    )

    for idx_d, (d_lbl, d_form) in enumerate(decomp_items):
        row_d = 6 + idx_d
        ws_sens.merge_cells(start_row=row_d, start_column=2, end_row=row_d, end_column=3)
        c_l = ws_sens.cell(row=row_d, column=2, value=d_lbl)
        c_l.font = f_total if idx_d == 4 else f_formula
        c_l.border = border_total if idx_d == 4 else border_data

        c_v = ws_sens.cell(row=row_d, column=4, value=d_form)
        c_v.font = f_total if idx_d == 4 else f_link
        if idx_d == 4:
            c_v.fill = fill_total
        c_v.border = border_total if idx_d == 4 else border_data
        c_v.number_format = fmt_mrub

    # Построение матрицы 7 x 7 (Цена концентратов vs CAPEX)
    price_shocks = (-0.20, -0.15, -0.10, -0.05, 0.00, 0.05, 0.10, 0.15, 0.20)
    capex_shocks = (-0.20, -0.10, 0.00, 0.10, 0.20, 0.30, 0.40)

    r_mat = 13
    ws_sens.merge_cells(start_row=r_mat, start_column=2, end_row=r_mat, end_column=2 + len(capex_shocks))
    m_hdr = ws_sens.cell(row=r_mat, column=2, value="МАТРИЦА ЧУВСТВИТЕЛЬНОСТИ NPV: ОТКЛОНЕНИЕ ЦЕН КОНЦЕНТРАТОВ (СТРОКИ) VS ОТКЛОНЕНИЕ CAPEX (СТОЛБЦЫ)")
    m_hdr.font = f_sec_hdr
    m_hdr.fill = fill_sec_hdr
    ws_sens.row_dimensions[r_mat].height = 22

    r_hdr_x = r_mat + 1
    c_corner = ws_sens.cell(row=r_hdr_x, column=2, value="Цена \\ CAPEX")
    c_corner.font = f_tbl_hdr
    c_corner.fill = fill_tbl_hdr
    c_corner.border = border_data
    c_corner.alignment = Alignment(horizontal="center")

    for j, cx_s in enumerate(capex_shocks):
        c_x = ws_sens.cell(row=r_hdr_x, column=3 + j, value=cx_s)
        c_x.font = f_input
        c_x.fill = fill_tbl_hdr
        c_x.border = border_data
        c_x.number_format = "+0%;-0%;0%"
        c_x.alignment = Alignment(horizontal="center")

    for i, pr_s in enumerate(price_shocks):
        curr_r = r_hdr_x + 1 + i
        c_y = ws_sens.cell(row=curr_r, column=2, value=pr_s)
        c_y.font = f_input
        c_y.fill = fill_tbl_hdr
        c_y.border = border_data
        c_y.number_format = "+0%;-0%;0%"
        c_y.alignment = Alignment(horizontal="center")

        for j in range(len(capex_shocks)):
            col_let = get_column_letter(3 + j)
            # NPV(dP, dCAPEX) = PV_Rev*(1+dP) - PV_Opex + (PV_TaxShield - PV_Capex)*(1+dCAPEX)
            f_npv = f"=$D$6*(1+$B{curr_r}) - $D$7 + ($D$8-$D$9)*(1+{col_let}${r_hdr_x})"
            cell_m = ws_sens.cell(row=curr_r, column=3 + j, value=f_npv)
            cell_m.font = f_total if (pr_s == 0 and capex_shocks[j] == 0) else f_formula
            cell_m.border = border_data
            cell_m.number_format = fmt_mrub

    rng_sens = f"C{r_hdr_x + 1}:{get_column_letter(2 + len(capex_shocks))}{r_hdr_x + len(price_shocks)}"
    ws_sens.conditional_formatting.add(rng_sens, ColorScaleRule(
        start_type="min", start_color="F8696B",
        mid_type="num", mid_value=0, mid_color="FFEB84",
        end_type="max", end_color="63BE7B"
    ))

    ws_sens.column_dimensions["A"].width = 3
    ws_sens.column_dimensions["B"].width = 24
    for j in range(len(capex_shocks)):
        ws_sens.column_dimensions[get_column_letter(3 + j)].width = 18

    wb.save(filename)
    print(f"Финансово-экономическая модель v2 успешно сгенерирована: {filename}")

if __name__ == "__main__":
    create_dynamic_mining_fem()