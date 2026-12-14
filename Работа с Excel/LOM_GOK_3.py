import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, BarChart, Reference

def create_lom_9scenarios_fem(filename="FEM_LOM_9_Scenarios_McKinsey.xlsx"):
    wb = openpyxl.Workbook()

    ws_in = wb.active
    ws_in.title = "Inputs"
    ws_geo = wb.create_sheet(title="Geology_Schedule")
    ws_calc = wb.create_sheet(title="LOM_Calc_Engine")
    ws_comp = wb.create_sheet(title="Scenarios_Comparison")

    START_YEAR = 2026
    HORIZON = 20  # 2026 - 2045 гг.
    YEARS = [START_YEAR + i for i in range(HORIZON)]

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
    fill_active = PatternFill(start_color="C6E0B4", end_color="C6E0B4", fill_type="solid")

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
    # ЛИСТ 1: INPUTS (ЛЕГЕНДА, МАТРИЦА 9 СЦЕНАРИЕВ, НОРМАТИВЫ И МАКРОПРОГНОЗ)
    # =========================================================================
    for sv in ws_in.views.sheetView:
        sv.showGridLines = True

    ws_in["B2"] = "ФЭМ LOM ГОКа (2026–2045): МНОГОСЦЕНАРНЫЙ АНАЛИЗ РАЗВИТИЯ КАРЬЕРА, МОФ-1, МОФ-2 И СМС"
    ws_in["B2"].font = f_title

    # ЛЕГЕНДА ФОРМАТИРОВАНИЯ (СТАНДАРТ BIG4 / McKinsey)
    ws_in["H2"] = "ЛЕГЕНДА ФОРМАТИРОВАНИЯ (СТАНДАРТ BIG4 / McKinsey)"
    ws_in["H2"].font = f_tbl_hdr
    legend_items = (
        ("H3", "Ручной ввод (Inputs)", f_input, fill_input, "Изменяемые исходные параметры и допущения"),
        ("H4", "Формула на текущем листе", f_formula, PatternFill(fill_type=None), "Внутренние расчеты текущего листа"),
        ("H5", "Ссылка на другой лист", f_link, PatternFill(fill_type=None), "Импорт данных из Inputs / Geology_Schedule"),
        ("H6", "Итоговые / ключевые строки", f_total, fill_total, "Результирующие показатели и итоги"),
    )
    for cell_ref, text, font_style, fill_style, desc in legend_items:
        ws_in[cell_ref] = text
        ws_in[cell_ref].font = font_style
        if fill_style.fill_type:
            ws_in[cell_ref].fill = fill_style
        ws_in[cell_ref].border = border_data
        c_desc = ws_in[f"I{cell_ref[1:]}"]
        c_desc.value = desc
        c_desc.font = f_note

    # --- БЛОК 1: МАТРИЦА ПАРАМЕТРОВ 9 СЦЕНАРИЕВ (КАК НА СКРИНШОТЕ) ---
    r_sc = 8
    ws_in.merge_cells(start_row=r_sc, start_column=2, end_row=r_sc, end_column=11)
    c_sh = ws_in.cell(row=r_sc, column=2, value="1. МАТРИЦА ПАРАМЕТРОВ 9 СЦЕНАРИЕВ РАЗВИТИЯ ГОКа")
    c_sh.font = f_sec_hdr
    c_sh.fill = fill_sec_hdr
    ws_in.row_dimensions[r_sc].height = 22
    r_sc += 1

    scen_codes = ("0.0", "1.0", "2.0", "2.1", "2.1.1", "2.2", "3.0", "3.1", "4.0")
    scen_matrix = (
        ("Код сценария", scen_codes, "@", True),
        ("Отметка развития карьера, м", (400, 600, 600, 600, 600, 600, 600, 600, 600), fmt_int, False),
        ("Мощность переработки МОФ-1, млн т/год", (22, 22, 25, 25, 25, 25, 22, 22, 22), fmt_dec2, False),
        ("Режим СМС на МОФ-1 (0=Нет, 1=Бедная, 2=Вся)", (0, 0, 0, 1, 1, 0, 2, 2, 0), fmt_int, False),
        ("Подключение МОФ-2 + СМС с 2030 г. (0=Нет, 1=Да)", (0, 0, 0, 0, 1, 1, 0, 1, 1), fmt_int, False),
        ("Мощность МОФ-2 (с 2030 г.), млн т предконц.", (0, 0, 0, 0, 5, 5, 0, 5, 5), fmt_dec2, False),
    )

    sc_start_row = r_sc
    for p_lbl, p_vals, p_fmt, is_hdr in scen_matrix:
        c_l = ws_in.cell(row=r_sc, column=2, value=p_lbl)
        c_l.font = f_tbl_hdr if is_hdr else f_formula
        if is_hdr:
            c_l.fill = fill_tbl_hdr
        c_l.border = border_data

        for j, v in enumerate(p_vals):
            c_v = ws_in.cell(row=r_sc, column=3 + j, value=v)
            c_v.font = f_tbl_hdr if is_hdr else f_input
            c_v.fill = fill_tbl_hdr if is_hdr else fill_input
            c_v.border = border_data
            c_v.number_format = p_fmt
            c_v.alignment = Alignment(horizontal="center")
        r_sc += 1

    r_sc += 1
    r_act_sc = r_sc
    ws_in.cell(row=r_act_sc, column=2, value="АКТИВНЫЙ СЦЕНАРИЙ (выбор 0.0 .. 4.0):").font = f_total
    ws_in.cell(row=r_act_sc, column=2).border = border_total
    c_act = ws_in.cell(row=r_act_sc, column=3, value="2.1.1")
    c_act.font = f_input
    c_act.fill = fill_active
    c_act.border = border_total
    c_act.alignment = Alignment(horizontal="center")
    c_act.number_format = "@"

    # Строки активных параметров (подтягиваются через INDEX/MATCH по активному сценарию)
    r_sc += 2
    ws_in.merge_cells(start_row=r_sc, start_column=2, end_row=r_sc, end_column=5)
    c_ah = ws_in.cell(row=r_sc, column=2, value="2. АКТИВНЫЕ ПАРАМЕТРЫ ВЫБРАННОГО СЦЕНАРИЯ И БАЗОВЫЕ НОРМАТИВЫ")
    c_ah.font = f_sec_hdr
    c_ah.fill = fill_sec_hdr
    ws_in.row_dimensions[r_sc].height = 22
    r_sc += 1

    cell_map = {}
    active_links = (
        ("Активная отметка развития карьера", f"=INDEX($C${sc_start_row+1}:$K${sc_start_row+1},1,MATCH($C${r_act_sc},$C${sc_start_row}:$K${sc_start_row},0))", "м", fmt_int, "ACT_DEPTH"),
        ("Активная мощность МОФ-1", f"=INDEX($C${sc_start_row+2}:$K${sc_start_row+2},1,MATCH($C${r_act_sc},$C${sc_start_row}:$K${sc_start_row},0))", "млн т/год", fmt_dec2, "ACT_MOF1_CAP"),
        ("Активный режим СМС на МОФ-1 (0/1/2)", f"=INDEX($C${sc_start_row+3}:$K${sc_start_row+3},1,MATCH($C${r_act_sc},$C${sc_start_row}:$K${sc_start_row},0))", "код", fmt_int, "ACT_SMS1_MODE"),
        ("Активный флаг подключения МОФ-2 с 2030 г.", f"=INDEX($C${sc_start_row+4}:$K${sc_start_row+4},1,MATCH($C${r_act_sc},$C${sc_start_row}:$K${sc_start_row},0))", "код", fmt_int, "ACT_MOF2_FLAG"),
        ("Активная мощность МОФ-2 (с 2030 г.)", f"=INDEX($C${sc_start_row+5}:$K${sc_start_row+5},1,MATCH($C${r_act_sc},$C${sc_start_row}:$K${sc_start_row},0))", "млн т/год", fmt_dec2, "ACT_MOF2_CAP"),
    )

    for p_name, p_form, p_unit, p_fmt, p_code in active_links:
        ws_in.cell(row=r_sc, column=2, value=p_name).font = f_formula
        ws_in.cell(row=r_sc, column=2).border = border_data
        c_v = ws_in.cell(row=r_sc, column=3, value=p_form)
        c_v.font = f_total
        c_v.fill = fill_total
        c_v.border = border_data
        c_v.number_format = p_fmt
        c_v.alignment = Alignment(horizontal="right")
        ws_in.cell(row=r_sc, column=4, value=p_unit).font = f_note
        ws_in.cell(row=r_sc, column=4).border = border_data
        ws_in.cell(row=r_sc, column=4).alignment = Alignment(horizontal="center")
        ws_in.cell(row=r_sc, column=5, value="Автовыбор из матрицы сценариев").font = f_note
        ws_in.cell(row=r_sc, column=5).border = border_data
        cell_map[p_code] = f"Inputs!$C${r_sc}"
        r_sc += 1

    # --- БЛОК 3: ТЕХНОЛОГИЯ, КАЧЕСТВО КОНЦЕНТРАТОВ, OPEX, НАЛОГИ И CAPEX ---
    static_params = (
        ("3. ТЕХНОЛОГИЯ ОБОГАЩЕНИЯ (МОФ И СМС), КАЧЕСТВО И НАЛОГИ", None, None, None, None),
        ("Содержание влаги в исходной руде и МЖАР", 0.035, "%", fmt_pct, "MOISTURE"),
        ("Ставка налога на прибыль", 0.250, "%", fmt_pct, "TAX_RATE"),
        ("Содержание Fe в товарном ЖРК", 0.655, "%", fmt_pct, "GRADE_FE_CONC"),
        ("Содержание P2O5 в товарном АПК", 0.390, "%", fmt_pct, "GRADE_P_CONC"),
        ("Содержание ZrO2 в товарном БК (бадделеит)", 0.985, "%", fmt_pct, "GRADE_ZR_CONC"),
        ("ЖРК: Асимптота 'a' извлечения на МОФ", 105.5884, "коэф.", fmt_dec4, "OF_FE_A"),
        ("ЖРК: Коэффициент кривизны 'b' извлечения на МОФ", 432.9662, "коэф.", fmt_dec4, "OF_FE_B"),
        ("Потолок извлечения Fe на МОФ", 0.950, "%", fmt_pct, "MAX_REC_FE"),
        ("АПК: Асимптота 'a' извлечения на МОФ", 91.5199, "коэф.", fmt_dec4, "OF_P_A"),
        ("АПК: Коэффициент кривизны 'b' извлечения на МОФ", 155.7349, "коэф.", fmt_dec4, "OF_P_B"),
        ("Потолок извлечения P2O5 на МОФ", 0.920, "%", fmt_pct, "MAX_REC_P"),
        ("БК: Асимптота 'a' извлечения на МОФ", 26.1905, "коэф.", fmt_dec4, "OF_ZR_A"),
        ("БК: Коэффициент кривизны 'b' извлечения на МОФ", 1.0972, "коэф.", fmt_dec4, "OF_ZR_B"),
        ("Потолок извлечения ZrO2 на МОФ", 0.650, "%", fmt_pct, "MAX_REC_ZR"),
        ("СМС: Выход магн. продукта коэф. 'a'", 3.0134, "коэф.", fmt_dec4, "SMS_YM_A"),
        ("СМС: Выход магн. продукта коэф. 'b'", 12.0790, "коэф.", fmt_dec4, "SMS_YM_B"),
        ("СМС: Выход объед. предконцентрата коэф. 'b'", 14.0790, "коэф.", fmt_dec4, "SMS_YC_B"),
        ("СМС: Доля класса -20+0мм в немагн. продукте", 0.6432, "доля", fmt_dec4, "SMS_SUB_SHARE"),
        ("СМС: Потолок выхода предконцентрата", 0.920, "%", fmt_pct, "MAX_SMS_YIELD"),
        ("СМС: Извлечение Fe в магн. продукт коэф. 'a'", 3.6999, "коэф.", fmt_dec4, "SMS_RFE_M_A"),
        ("СМС: Извлечение Fe в магн. продукт коэф. 'b'", 3.9471, "коэф.", fmt_dec4, "SMS_RFE_M_B"),
        ("СМС: Потолок извлечения Fe в магн. продукт", 0.780, "%", fmt_pct, "MAX_SMS_RFE_M"),
        ("СМС: Доля извлечения Fe из немагн. в предконц.", 0.7161, "%", fmt_pct, "SMS_RFE_NM_SHARE"),
        ("СМС: Извлечение P2O5 коэф. 'a'", 1.1843, "коэф.", fmt_dec4, "SMS_RP_A"),
        ("СМС: Извлечение P2O5 слагаемое 'b1'", 18.8140, "коэф.", fmt_dec4, "SMS_RP_B1"),
        ("СМС: Извлечение P2O5 слагаемое 'b2'", 58.9400, "коэф.", fmt_dec4, "SMS_RP_B2"),
        ("СМС: Извлечение ZrO2 в предконцентрат", 0.850, "%", fmt_pct, "SMS_REC_ZR"),

        ("4. ПЛЕЧИ ОТКАТКИ И УДЕЛЬНЫЕ OPEX (В ЦЕНАХ 2026 Г.)", None, None, None, None),
        ("Базовое плечо откатки из карьера (отметка 400м)", 4.80, "км", fmt_dec2, "DIST_400"),
        ("Доп. плечо откатки при углубке до 600м", 1.90, "км", fmt_dec2, "DIST_ADD_600"),
        ("Плечо: Карьер -> ДСК-СМС", 2.20, "км", fmt_dec2, "DIST_TO_SMS"),
        ("Плечо: ДСК-СМС -> МОФ / Отвал хвостов СМС", 3.10, "км", fmt_dec2, "DIST_SMS_OUT"),
        ("Плечо: Спецотвал МЖАР -> СМС-2 / МОФ-2", 2.80, "км", fmt_dec2, "DIST_MJAR"),
        ("УДР НДПИ (на добытую руду из недр)", 120.00, "руб./т", fmt_rub, "OPEX_NDPI"),
        ("УДР БВР (на взорванную горную массу из недр)", 85.00, "руб./т", fmt_rub, "OPEX_BVR"),
        ("УДР Экскавации (карьер и погрузка со спецотвала)", 105.00, "руб./т", fmt_rub, "OPEX_EXC"),
        ("УДР Транспортировки карьерными самосвалами", 28.50, "руб./т*км", fmt_rub, "OPEX_TR"),
        ("УДР Передела ДСК-СМС (на 1 т сух. питания СМС)", 145.00, "руб./т сух.", fmt_rub, "OPEX_SMS"),
        ("УДР Дробления и обогащения на МОФ (ЖРК+АПК+БК)", 905.00, "руб./т сух.", fmt_rub, "OPEX_MOF"),

        ("5. CAPEX ИНФРАСТРУКТУРЫ И НОРМАТИВЫ ГОРНОЙ ТЕХНИКИ", None, None, None, None),
        ("CAPEX расширения МОФ-1 с 22 до 25 млн т/год (2026 г.)", 18500.0, "млн руб.", fmt_mrub, "CAPEX_MOF1_25"),
        ("CAPEX строительства комплекса ДСК-СМС на МОФ-1", 14500.0, "млн руб.", fmt_mrub, "CAPEX_SMS1"),
        ("CAPEX реконструкции МОФ-2 + СМС-2 для МЖАР (2029 г.)", 16200.0, "млн руб.", fmt_mrub, "CAPEX_MOF2"),
        ("Срок амортизации фабрик и корпусов СМС", 15, "лет", fmt_int, "LIFE_PLANT"),
        ("ЭКГ-12м3: Годовая производительность", 4.20, "млн т/год", fmt_dec2, "PROD_EKG"),
        ("ЭКГ-12м3: Цена 1 ед. (в ценах 2026 г.)", 480.0, "млн руб.", fmt_mrub, "COST_EKG"),
        ("ЭКГ-12м3: Срок полезного использования (до списания)", 12, "лет", fmt_int, "LIFE_EKG"),
        ("Самосвал 220т: Годовой грузооборот 1 машины", 14.50, "млн т*км/год", fmt_dec2, "PROD_TRUCK"),
        ("Самосвал 220т: Цена 1 ед. (в ценах 2026 г.)", 360.0, "млн руб.", fmt_mrub, "COST_TRUCK"),
        ("Самосвал 220т: Срок полезного использования (до списания)", 8, "лет", fmt_int, "LIFE_TRUCK"),
        ("Бульдозер тяжелый: Норматив на 1 ЭКГ-12м3", 0.35, "ед./экск.", fmt_dec2, "RATIO_DOZER"),
        ("Бульдозер тяжелый: Цена 1 ед. (в ценах 2026 г.)", 115.0, "млн руб.", fmt_mrub, "COST_DOZER"),
        ("Бульдозер тяжелый: Срок полезного использования (до списания)", 7, "лет", fmt_int, "LIFE_DOZER"),
    )

    for param, val, unit, num_fmt, code in static_params:
        if val is None:
            ws_in.merge_cells(start_row=r_sc, start_column=2, end_row=r_sc, end_column=5)
            c = ws_in.cell(row=r_sc, column=2, value=param)
            c.font = f_sec_hdr
            c.fill = fill_sec_hdr
            ws_in.row_dimensions[r_sc].height = 22
        else:
            ws_in.cell(row=r_sc, column=2, value=param).font = f_formula
            ws_in.cell(row=r_sc, column=2).border = border_data
            c_v = ws_in.cell(row=r_sc, column=3, value=val)
            c_v.font = f_input
            c_v.fill = fill_input
            c_v.border = border_data
            c_v.number_format = num_fmt
            c_v.alignment = Alignment(horizontal="right")
            ws_in.cell(row=r_sc, column=4, value=unit).font = f_note
            ws_in.cell(row=r_sc, column=4).border = border_data
            ws_in.cell(row=r_sc, column=4).alignment = Alignment(horizontal="center")
            cell_map[code] = f"Inputs!$C${r_sc}"
        r_sc += 1

    # --- БЛОК 6 НА INPUTS: ПОГОДОВОЙ ПРОГНОЗ МАКРОПАРАМЕТРОВ (2026-2045) ---
    r_sc += 1
    ws_in.merge_cells(start_row=r_sc, start_column=2, end_row=r_sc, end_column=3 + HORIZON)
    c_mac = ws_in.cell(row=r_sc, column=2, value="6. ПОГОДОВОЙ ПРОГНОЗ МАКРОПАРАМЕТРОВ (2026–2045)")
    c_mac.font = f_sec_hdr
    c_mac.fill = fill_sec_hdr
    ws_in.row_dimensions[r_sc].height = 22
    r_sc += 1

    ws_in.cell(row=r_sc, column=2, value="Макроэкономический показатель").font = f_tbl_hdr
    ws_in.cell(row=r_sc, column=2).fill = fill_tbl_hdr
    ws_in.cell(row=r_sc, column=2).border = border_data
    ws_in.cell(row=r_sc, column=3, value="Ед. изм.").font = f_tbl_hdr
    ws_in.cell(row=r_sc, column=3).fill = fill_tbl_hdr
    ws_in.cell(row=r_sc, column=3).border = border_data
    ws_in.cell(row=r_sc, column=3).alignment = Alignment(horizontal="center")

    for idx_y, yr in enumerate(YEARS):
        c_y = ws_in.cell(row=r_sc, column=4 + idx_y, value=yr)
        c_y.font = f_tbl_hdr
        c_y.fill = fill_tbl_hdr
        c_y.border = border_data
        c_y.alignment = Alignment(horizontal="center")
    r_sc += 1

    wacc_v = [0.165, 0.160, 0.155, 0.150, 0.145] + [0.140] * 15
    fx_v = [round(92.5 + 2.2 * i, 1) for i in range(HORIZON)]
    pfe_v = [115.0, 114.0, 112.0, 110.0] + [112.0] * 16
    pp_v = [165.0, 168.0, 170.0, 172.0] + [175.0] * 16
    pzr_v = [3200.0, 3250.0, 3300.0, 3350.0] + [3400.0] * 16
    idx_opx_v = [round(1.050 ** i, 4) for i in range(HORIZON)]
    idx_cap_v = [round(1.045 ** i, 4) for i in range(HORIZON)]

    macro_rows = {}
    for m_lbl, m_unit, m_fmt, m_code, m_arr in (
        ("Ставка дисконтирования (WACC, номинальная)", "%", fmt_pct, "WACC", wacc_v),
        ("Курс доллара США (USD/RUB)", "руб./$", fmt_dec2, "FX", fx_v),
        ("Цена ЖРК (железорудный концентрат)", "$/т", fmt_usd, "P_FE", pfe_v),
        ("Цена АПК (апатитовый концентрат)", "$/т", fmt_usd, "P_P", pp_v),
        ("Цена БК (бадделеитовый концентрат)", "$/т", fmt_usd, "P_ZR", pzr_v),
        ("Индекс цен на OPEX (к 2026 г.)", "коэф.", fmt_dec4, "IDX_OPEX", idx_opx_v),
        ("Индекс цен на CAPEX и технику (к 2026 г.)", "коэф.", fmt_dec4, "IDX_CAPEX", idx_cap_v),
    ):
        ws_in.cell(row=r_sc, column=2, value=m_lbl).font = f_formula
        ws_in.cell(row=r_sc, column=2).border = border_data
        ws_in.cell(row=r_sc, column=3, value=m_unit).font = f_note
        ws_in.cell(row=r_sc, column=3).border = border_data
        ws_in.cell(row=r_sc, column=3).alignment = Alignment(horizontal="center")
        for idx_y in range(HORIZON):
            c_v = ws_in.cell(row=r_sc, column=4 + idx_y, value=m_arr[idx_y])
            c_v.font = f_input
            c_v.fill = fill_input
            c_v.border = border_data
            c_v.number_format = m_fmt
        macro_rows[m_code] = r_sc
        r_sc += 1

    ws_in.column_dimensions["A"].width = 3
    ws_in.column_dimensions["B"].width = 52
    ws_in.column_dimensions["C"].width = 14
    for idx_y in range(HORIZON):
        col_l = get_column_letter(4 + idx_y)
        ws_in.column_dimensions[col_l].width = 32 if col_l == "H" else (42 if col_l == "I" else 13)

    # =========================================================================
    # ЛИСТ 2: GEOLOGY_SCHEDULE (КАЛЕНДАРЬ ДОБЫЧИ 400м/600м, БОГАТАЯ/БЕДНАЯ, МЖАР)
    # =========================================================================
    for sv in ws_geo.views.sheetView:
        sv.showGridLines = True

    ws_geo["B2"] = "GEOLOGY_SCHEDULE: ГЕОЛОГИЧЕСКИЙ КАЛЕНДАРЬ LOM (ОТМЕТКИ 400м / 600м, БОГАТАЯ/БЕДНАЯ РУДА, МЖАР)"
    ws_geo["B2"].font = f_title
    ws_geo["B3"] = "При отметке 400 м запасы основного карьера исчерпываются в 2036 г.; при 600 м отработка идет до 2045 г."
    ws_geo["B3"].font = f_note

    rg = 5
    ws_geo.merge_cells(start_row=rg, start_column=2, end_row=rg, end_column=3 + HORIZON)
    c_gh = ws_geo.cell(row=rg, column=2, value="КАЛЕНДАРНЫЙ ГРАФИК ЗАПАСОВ, ВСКРЫШИ И КАЧЕСТВА РУДОПОТОКОВ (2026–2045)")
    c_gh.font = f_sec_hdr
    c_gh.fill = fill_sec_hdr
    ws_geo.row_dimensions[rg].height = 22
    rg += 1

    ws_geo.cell(row=rg, column=2, value="Геологический параметр").font = f_tbl_hdr
    ws_geo.cell(row=rg, column=2).fill = fill_tbl_hdr
    ws_geo.cell(row=rg, column=2).border = border_data
    ws_geo.cell(row=rg, column=3, value="Ед. изм.").font = f_tbl_hdr
    ws_geo.cell(row=rg, column=3).fill = fill_tbl_hdr
    ws_geo.cell(row=rg, column=3).border = border_data
    ws_geo.cell(row=rg, column=3).alignment = Alignment(horizontal="center")
    for idx_y, yr in enumerate(YEARS):
        c_y = ws_geo.cell(row=rg, column=4 + idx_y, value=yr)
        c_y.font = f_tbl_hdr
        c_y.fill = fill_tbl_hdr
        c_y.border = border_data
        c_y.alignment = Alignment(horizontal="center")
    rg += 1

    cap_400 = [25.0] * 10 + [14.0] + [0.0] * 9
    cap_600 = [35.0] * 20
    sr_400 = [1.45 + 0.05 * i for i in range(11)] + [0.0] * 9
    sr_600 = [1.55 + 0.06 * i for i in range(HORIZON)]
    rich_share = [round(0.65 - 0.012 * i, 4) for i in range(HORIZON)]

    fe_rich = [round(0.195 - 0.0015 * i, 5) for i in range(HORIZON)]
    p_rich = [round(0.062 - 0.0006 * i, 5) for i in range(HORIZON)]
    zr_rich = [round(0.00075 - 0.00001 * i, 6) for i in range(HORIZON)]

    fe_poor = [round(0.105 - 0.0010 * i, 5) for i in range(HORIZON)]
    p_poor = [round(0.032 - 0.0004 * i, 5) for i in range(HORIZON)]
    zr_poor = [round(0.00045 - 0.000005 * i, 6) for i in range(HORIZON)]

    # МЖАР в спецотвалах доступна с 2030 г. (i >= 4)
    mjar_avail = [0.0 if i < 4 else 8.5 for i in range(HORIZON)]
    fe_mjar = [0.0 if i < 4 else 0.088 for i in range(HORIZON)]
    p_mjar = [0.0 if i < 4 else 0.036 for i in range(HORIZON)]
    zr_mjar = [0.0 if i < 4 else 0.00055 for i in range(HORIZON)]

    geo_data = (
        ("Макс. годовая доступность руды (контур 400м)", "млн т", fmt_dec2, "CAP_400", cap_400),
        ("Макс. годовая доступность руды (контур 600м)", "млн т", fmt_dec2, "CAP_600", cap_600),
        ("Коэффициент вскрыши (контур 400м)", "т/т", fmt_dec2, "SR_400", sr_400),
        ("Коэффициент вскрыши (контур 600м)", "т/т", fmt_dec2, "SR_600", sr_600),
        ("Доля богатой руды в добыче карьера", "%", fmt_pct, "RICH_SH", rich_share),
        ("Богатая руда: содержание Fe", "%", fmt_pct, "FE_RICH", fe_rich),
        ("Богатая руда: содержание P2O5", "%", fmt_pct, "P_RICH", p_rich),
        ("Богатая руда: содержание ZrO2", "%", fmt_pct, "ZR_RICH", zr_rich),
        ("Бедная руда: содержание Fe", "%", fmt_pct, "FE_POOR", fe_poor),
        ("Бедная руда: содержание P2O5", "%", fmt_pct, "P_POOR", p_poor),
        ("Бедная руда: содержание ZrO2", "%", fmt_pct, "ZR_POOR", zr_poor),
        ("Спецотвал МЖАР (с 2030 г.): доступный лимит", "млн т", fmt_dec2, "MJAR_LIM", mjar_avail),
        ("Спецотвал МЖАР: содержание Fe", "%", fmt_pct, "FE_MJAR", fe_mjar),
        ("Спецотвал МЖАР: содержание P2O5", "%", fmt_pct, "P_MJAR", p_mjar),
        ("Спецотвал МЖАР: содержание ZrO2", "%", fmt_pct, "ZR_MJAR", zr_mjar),
    )

    geo_rows = {}
    for g_lbl, g_unit, g_fmt, g_code, g_arr in geo_data:
        ws_geo.cell(row=rg, column=2, value=g_lbl).font = f_formula
        ws_geo.cell(row=rg, column=2).border = border_data
        ws_geo.cell(row=rg, column=3, value=g_unit).font = f_note
        ws_geo.cell(row=rg, column=3).border = border_data
        ws_geo.cell(row=rg, column=3).alignment = Alignment(horizontal="center")
        for idx_y in range(HORIZON):
            c_v = ws_geo.cell(row=rg, column=4 + idx_y, value=g_arr[idx_y])
            c_v.font = f_input
            c_v.fill = fill_input
            c_v.border = border_data
            c_v.number_format = g_fmt
        geo_rows[g_code] = rg
        rg += 1

    ws_geo.column_dimensions["A"].width = 3
    ws_geo.column_dimensions["B"].width = 48
    ws_geo.column_dimensions["C"].width = 11
    for idx_y in range(HORIZON):
        ws_geo.column_dimensions[get_column_letter(4 + idx_y)].width = 12

    # =========================================================================
    # ЛИСТ 3: LOM_CALC_ENGINE (ДИНАМИЧЕСКИЙ ДВИЖОК LOM 2026–2045)
    # =========================================================================
    for sv in ws_calc.views.sheetView:
        sv.showGridLines = True
    ws_calc.sheet_properties.outlinePr.summaryBelow = False

    ws_calc["B2"] = "LOM_CALC_ENGINE: РАСЧЕТНАЯ МОДЕЛЬ АКТИВНОГО СЦЕНАРИЯ (2026–2045)"
    ws_calc["B2"].font = f_title
    ws_calc["B3"] = "Сверху сгруппированы (+) ссылки на Inputs и Geology_Schedule. Измените код сценария на листе Inputs для пересчета."
    ws_calc["B3"].font = f_note

    ws_calc.cell(row=5, column=2, value="Показатель / Статья расчета").font = f_tbl_hdr
    ws_calc.cell(row=5, column=2).fill = fill_tbl_hdr
    ws_calc.cell(row=5, column=2).border = border_data
    ws_calc.cell(row=5, column=3, value="Ед. изм.").font = f_tbl_hdr
    ws_calc.cell(row=5, column=3).fill = fill_tbl_hdr
    ws_calc.cell(row=5, column=3).border = border_data
    ws_calc.cell(row=5, column=3).alignment = Alignment(horizontal="center")
    for idx_y, yr in enumerate(YEARS):
        c = ws_calc.cell(row=5, column=4 + idx_y, value=yr)
        c.font = f_tbl_hdr
        c.fill = fill_tbl_hdr
        c.border = border_data
        c.alignment = Alignment(horizontal="center")

    rc = 6

    def add_sec(title):
        nonlocal rc
        ws_calc.merge_cells(start_row=rc, start_column=2, end_row=rc, end_column=3 + HORIZON)
        c = ws_calc.cell(row=rc, column=2, value=title)
        c.font = f_sec_hdr
        c.fill = fill_sec_hdr
        ws_calc.row_dimensions[rc].height = 20
        rc += 1

    def add_row(name, unit, fn, num_fmt, r_type="NORMAL"):
        nonlocal rc
        r_now = rc
        if r_type == "TOTAL":
            rf, rfill, rbrd = f_total, fill_total, border_total
        elif r_type == "GRP":
            rf, rfill, rbrd = f_sub_lbl, fill_sub, border_data
            ws_calc.row_dimensions[r_now].outline_level = 1
            ws_calc.row_dimensions[r_now].hidden = True
        elif r_type == "LINK":
            rf, rfill, rbrd = f_link, PatternFill(fill_type=None), border_data
        else:
            rf, rfill, rbrd = f_formula, PatternFill(fill_type=None), border_data

        cn = ws_calc.cell(row=r_now, column=2, value=name)
        cn.font = rf
        if rfill.fill_type:
            cn.fill = rfill
        cn.border = rbrd

        cu = ws_calc.cell(row=r_now, column=3, value=unit)
        cu.font = f_note
        if rfill.fill_type:
            cu.fill = rfill
        cu.border = rbrd
        cu.alignment = Alignment(horizontal="center")

        for idx_y in range(HORIZON):
            col_l = get_column_letter(4 + idx_y)
            yr_val = YEARS[idx_y]
            cv = ws_calc.cell(row=r_now, column=4 + idx_y, value=fn(idx_y, col_l, yr_val))
            cv.font = f_sub_link if r_type == "GRP" else rf
            if rfill.fill_type:
                cv.fill = rfill
            cv.border = rbrd
            cv.number_format = num_fmt
        rc += 1
        return r_now
    # --- СЕКЦИЯ 0: СГРУППИРОВАННЫЕ ССЫЛКИ (+) НА INPUTS И GEOLOGY_SCHEDULE ---
    add_sec("0. БЛОК ССЫЛОК НА ИСХОДНЫЕ ДАННЫЕ (РАЗВЕРНУТЬ ПО '+')")
    r_l_dep = add_row("   Отметка развития карьера (Inputs)", "м", lambda i, c, y: f"={cell_map['ACT_DEPTH']}", fmt_int, "GRP")
    r_l_m1c = add_row("   Мощность МОФ-1 по питанию (Inputs)", "млн т", lambda i, c, y: f"={cell_map['ACT_MOF1_CAP']}", fmt_dec2, "GRP")
    r_l_sm1 = add_row("   Режим СМС на МОФ-1 (0/1/2) (Inputs)", "код", lambda i, c, y: f"={cell_map['ACT_SMS1_MODE']}", fmt_int, "GRP")
    r_l_m2f = add_row("   Флаг подключения МОФ-2 с 2030 г. (Inputs)", "код", lambda i, c, y: f"={cell_map['ACT_MOF2_FLAG']}", fmt_int, "GRP")
    r_l_m2c = add_row("   Мощность МОФ-2 по предконцентрату (Inputs)", "млн т", lambda i, c, y: f"={cell_map['ACT_MOF2_CAP']}", fmt_dec2, "GRP")
    r_l_mst = add_row("   Влажность руды и МЖАР (Inputs)", "%", lambda i, c, y: f"={cell_map['MOISTURE']}", fmt_pct, "GRP")

    r_l_cap = add_row("   Доступность руды по контуру карьера (Geology)", "млн т", lambda i, c, y: f"=IF({c}{r_l_dep}=400,Geology_Schedule!{c}{geo_rows['CAP_400']},Geology_Schedule!{c}{geo_rows['CAP_600']})", fmt_dec2, "GRP")
    r_l_sr = add_row("   Коэффициент вскрыши по контуру карьера (Geology)", "т/т", lambda i, c, y: f"=IF({c}{r_l_dep}=400,Geology_Schedule!{c}{geo_rows['SR_400']},Geology_Schedule!{c}{geo_rows['SR_600']})", fmt_dec2, "GRP")
    r_l_rsh = add_row("   Доля богатой руды в основном карьере (Geology)", "%", lambda i, c, y: f"=Geology_Schedule!{c}{geo_rows['RICH_SH']}", fmt_pct, "GRP")

    r_l_fer = add_row("   Богатая руда: Fe (Geology)", "%", lambda i, c, y: f"=Geology_Schedule!{c}{geo_rows['FE_RICH']}", fmt_pct, "GRP")
    r_l_pr = add_row("   Богатая руда: P2O5 (Geology)", "%", lambda i, c, y: f"=Geology_Schedule!{c}{geo_rows['P_RICH']}", fmt_pct, "GRP")
    r_l_zrr = add_row("   Богатая руда: ZrO2 (Geology)", "%", lambda i, c, y: f"=Geology_Schedule!{c}{geo_rows['ZR_RICH']}", fmt_pct, "GRP")

    r_l_fep = add_row("   Бедная руда: Fe (Geology)", "%", lambda i, c, y: f"=Geology_Schedule!{c}{geo_rows['FE_POOR']}", fmt_pct, "GRP")
    r_l_pp = add_row("   Бедная руда: P2O5 (Geology)", "%", lambda i, c, y: f"=Geology_Schedule!{c}{geo_rows['P_POOR']}", fmt_pct, "GRP")
    r_l_zrp = add_row("   Бедная руда: ZrO2 (Geology)", "%", lambda i, c, y: f"=Geology_Schedule!{c}{geo_rows['ZR_POOR']}", fmt_pct, "GRP")

    r_l_mjl = add_row("   Спецотвал МЖАР: доступный лимит (Geology)", "млн т", lambda i, c, y: f"=Geology_Schedule!{c}{geo_rows['MJAR_LIM']}", fmt_dec2, "GRP")
    r_l_fem = add_row("   Спецотвал МЖАР: Fe (Geology)", "%", lambda i, c, y: f"=Geology_Schedule!{c}{geo_rows['FE_MJAR']}", fmt_pct, "GRP")
    r_l_pm = add_row("   Спецотвал МЖАР: P2O5 (Geology)", "%", lambda i, c, y: f"=Geology_Schedule!{c}{geo_rows['P_MJAR']}", fmt_pct, "GRP")
    r_l_zrm = add_row("   Спецотвал МЖАР: ZrO2 (Geology)", "%", lambda i, c, y: f"=Geology_Schedule!{c}{geo_rows['ZR_MJAR']}", fmt_pct, "GRP")

    r_l_wacc = add_row("   Ставка дисконтирования WACC (Inputs)", "%", lambda i, c, y: f"=Inputs!{c}{macro_rows['WACC']}", fmt_pct, "GRP")
    r_l_fx = add_row("   Курс USD/RUB (Inputs)", "руб./$", lambda i, c, y: f"=Inputs!{c}{macro_rows['FX']}", fmt_dec2, "GRP")
    r_l_pfe = add_row("   Цена ЖРК (Inputs)", "$/т", lambda i, c, y: f"=Inputs!{c}{macro_rows['P_FE']}", fmt_usd, "GRP")
    r_l_p_p = add_row("   Цена АПК (Inputs)", "$/т", lambda i, c, y: f"=Inputs!{c}{macro_rows['P_P']}", fmt_usd, "GRP")
    r_l_pzr = add_row("   Цена БК (Inputs)", "$/т", lambda i, c, y: f"=Inputs!{c}{macro_rows['P_ZR']}", fmt_usd, "GRP")
    r_l_iopx = add_row("   Индекс цен OPEX (Inputs)", "коэф.", lambda i, c, y: f"=Inputs!{c}{macro_rows['IDX_OPEX']}", fmt_dec4, "GRP")
    r_l_icap = add_row("   Индекс цен CAPEX (Inputs)", "коэф.", lambda i, c, y: f"=Inputs!{c}{macro_rows['IDX_CAPEX']}", fmt_dec4, "GRP")

    # --- СЕКЦИЯ 1: МАТЕРИАЛЬНЫЙ БАЛАНС КАРЬЕРА И СМС-1 (НА МОФ-1) ---
    add_sec("1. ГОРНЫЙ БАЛАНС ОСНОВНОГО КАРЬЕРА И ПРЕДОБОГАЩЕНИЕ СМС-1 (МОФ-1)")

    # Показатели СМС для бедной руды основного карьера
    r_ym_p = add_row("Выход магн. продукта СМС-1 (бедная руда)", "%", lambda i, c, y: f"=MAX(0,MIN(1,({cell_map['SMS_YM_A']}*{c}{r_l_fep}*100-{cell_map['SMS_YM_B']})/100))", fmt_pct)
    r_yc_p = add_row("Выход предконцентрата СМС-1 (бедная руда)", "%", lambda i, c, y: f"=MAX(0.01,MIN({cell_map['MAX_SMS_YIELD']},({cell_map['SMS_YM_A']}*{c}{r_l_fep}*100-{cell_map['SMS_YC_B']}+((1-{c}{r_ym_p})*100*{cell_map['SMS_SUB_SHARE']}))/100))", fmt_pct)

    # Показатели СМС для валовой руды (режим 2: вся руда на СМС)
    r_fe_mix = add_row("Средневзвешенное Fe в валовой руде карьера", "%", lambda i, c, y: f"={c}{r_l_fer}*{c}{r_l_rsh}+{c}{r_l_fep}*(1-{c}{r_l_rsh})", fmt_pct)
    r_p_mix = add_row("Средневзвешенное P2O5 в валовой руде карьера", "%", lambda i, c, y: f"={c}{r_l_pr}*{c}{r_l_rsh}+{c}{r_l_pp}*(1-{c}{r_l_rsh})", fmt_pct)
    r_zr_mix = add_row("Средневзвешенное ZrO2 в валовой руде карьера", "%", lambda i, c, y: f"={c}{r_l_zrr}*{c}{r_l_rsh}+{c}{r_l_zrp}*(1-{c}{r_l_rsh})", fmt_pct)

    r_ym_all = add_row("Выход магн. продукта СМС-1 (валовая руда)", "%", lambda i, c, y: f"=MAX(0,MIN(1,({cell_map['SMS_YM_A']}*{c}{r_fe_mix}*100-{cell_map['SMS_YM_B']})/100))", fmt_pct)
    r_yc_all = add_row("Выход предконцентрата СМС-1 (валовая руда)", "%", lambda i, c, y: f"=MAX(0.01,MIN({cell_map['MAX_SMS_YIELD']},({cell_map['SMS_YM_A']}*{c}{r_fe_mix}*100-{cell_map['SMS_YC_B']}+((1-{c}{r_ym_all})*100*{cell_map['SMS_SUB_SHARE']}))/100))", fmt_pct)

    # Целевая подача на МОФ-1 и необходимая добыча из карьера (с учетом режимов 0, 1, 2)
    r_m1_tgt = add_row("Целевая загрузка МОФ-1 по сырой массе", "млн т", lambda i, c, y: f"=MIN({c}{r_l_m1c},{c}{r_l_cap})", fmt_dec2)
    r_ore_rich = add_row("Добыча богатой руды (напрямую на МОФ-1 в реж. 0 и 1)", "млн т", lambda i, c, y: f"=IF({c}{r_l_sm1}=2,0,{c}{r_m1_tgt}*{c}{r_l_rsh})", fmt_dec2)
    r_ore_poor = add_row("Добыча бедной / рядовой руды (на СМС-1 в реж. 1 и 2)", "млн т", lambda i, c, y: f"=IF({c}{r_l_sm1}=0,{c}{r_m1_tgt}-{c}{r_ore_rich},IF({c}{r_l_sm1}=1,({c}{r_m1_tgt}-{c}{r_ore_rich})/{c}{r_yc_p},{c}{r_m1_tgt}/{c}{r_yc_all}))", fmt_dec2)
    r_ore_tot = add_row("ИТОГО добыча сырой руды из основного карьера", "млн т", lambda i, c, y: f"={c}{r_ore_rich}+{c}{r_ore_poor}", fmt_dec2, "TOTAL")
    r_waste = add_row("Объем вскрышных пород основного карьера", "млн т", lambda i, c, y: f"={c}{r_ore_tot}*{c}{r_l_sr}", fmt_dec2)
    r_sms1_feed = add_row("Подача сырой руды на ДСК-СМС-1", "млн т", lambda i, c, y: f"=IF({c}{r_l_sm1}=0,0,{c}{r_ore_poor})", fmt_dec2)
    r_sms1_tail = add_row("Отсеченные хвосты ДСК-СМС-1 (+20мм в отвал)", "млн т", lambda i, c, y: f"=IF({c}{r_l_sm1}=0,0,{c}{r_sms1_feed}-({c}{r_m1_tgt}-{c}{r_ore_rich}))", fmt_dec2)

    # --- СЕКЦИЯ 2: МОФ-2 + СМС-2 НА СПЕЦОТВАЛАХ МЖАР (С 2030 Г.) ---
    add_sec("2. ПЕРЕРАБОТКА СПЕЦОТВАЛОВ МЖАР НА СМС-2 И МОФ-2 (С 2030 Г.)")
    r_ym_mj = add_row("Выход магн. продукта СМС-2 (МЖАР)", "%", lambda i, c, y: f"=MAX(0,MIN(1,({cell_map['SMS_YM_A']}*{c}{r_l_fem}*100-{cell_map['SMS_YM_B']})/100))", fmt_pct)
    r_yc_mj = add_row("Выход предконцентрата СМС-2 (МЖАР)", "%", lambda i, c, y: f"=MAX(0.01,MIN({cell_map['MAX_SMS_YIELD']},({cell_map['SMS_YM_A']}*{c}{r_l_fem}*100-{cell_map['SMS_YC_B']}+((1-{c}{r_ym_mj})*100*{cell_map['SMS_SUB_SHARE']}))/100))", fmt_pct)
    r_m2_feed = add_row("Подача предконцентрата МЖАР на МОФ-2 (сырая масса)", "млн т", lambda i, c, y: f"=IF(AND({c}{r_l_m2f}=1,{y}>=2030),MIN({c}{r_l_m2c},{c}{r_l_mjl}*{c}{r_yc_mj}),0)", fmt_dec2)
    r_mj_exc = add_row("Экскавация МЖАР со спецотвала на СМС-2", "млн т", lambda i, c, y: f"=IF({c}{r_m2_feed}>0,{c}{r_m2_feed}/{c}{r_yc_mj},0)", fmt_dec2, "TOTAL")
    r_mj_tail = add_row("Хвосты СМС-2 (возврат в отвал)", "млн т", lambda i, c, y: f"={c}{r_mj_exc}-{c}{r_m2_feed}", fmt_dec2)
    # --- СЕКЦИЯ 3: КАЧЕСТВО ПИТАНИЯ МОФ И ВЫПУСК ТОВАРНЫХ КОНЦЕНТРАТОВ ---
    add_sec("3. КАЧЕСТВО ПИТАНИЯ МОФ-1 / МОФ-2 И ВЫПУСК КОНЦЕНТРАТОВ (ЖРК, АПК, БК)")

    # Извлечения на СМС-1 (для бедной руды в реж.1 или валовой руды в реж.2)
    r_fe_sms_in = add_row("Содержание Fe на входе СМС-1", "%", lambda i, c, y: f"=IF({c}{r_l_sm1}=1,{c}{r_l_fep},IF({c}{r_l_sm1}=2,{c}{r_fe_mix},0))", fmt_pct)
    r_p_sms_in = add_row("Содержание P2O5 на входе СМС-1", "%", lambda i, c, y: f"=IF({c}{r_l_sm1}=1,{c}{r_l_pp},IF({c}{r_l_sm1}=2,{c}{r_p_mix},0))", fmt_pct)
    r_zr_sms_in = add_row("Содержание ZrO2 на входе СМС-1", "%", lambda i, c, y: f"=IF({c}{r_l_sm1}=1,{c}{r_l_zrp},IF({c}{r_l_sm1}=2,{c}{r_zr_mix},0))", fmt_pct)
    r_yc_sms_act = add_row("Активный выход предконцентрата СМС-1", "%", lambda i, c, y: f"=IF({c}{r_l_sm1}=1,{c}{r_yc_p},IF({c}{r_l_sm1}=2,{c}{r_yc_all},1))", fmt_pct)

    r_rfe_m1 = add_row("Извлечение Fe в магн. продукт СМС-1", "%", lambda i, c, y: f"=MAX(0,MIN({cell_map['MAX_SMS_RFE_M']},({cell_map['SMS_RFE_M_A']}*{c}{r_fe_sms_in}*100-{cell_map['SMS_RFE_M_B']})/100))", fmt_pct)
    r_rfe_s1 = add_row("Суммарное извлечение Fe на СМС-1", "%", lambda i, c, y: f"=MIN(1,{c}{r_rfe_m1}+(1-{c}{r_rfe_m1})*{cell_map['SMS_RFE_NM_SHARE']})", fmt_pct)
    r_rp_s1 = add_row("Суммарное извлечение P2O5 на СМС-1", "%", lambda i, c, y: f"=MAX(0,MIN(1,({cell_map['SMS_RP_A']}*{c}{r_p_sms_in}*100+{cell_map['SMS_RP_B1']}+{cell_map['SMS_RP_B2']})/100))", fmt_pct)

    # Средневзвешенное качество на входе МОФ-1 (богатая руда + предконцентрат СМС-1)
    r_m1_pc_mass = add_row("Поступление предконцентрата СМС-1 на МОФ-1", "млн т", lambda i, c, y: f"={c}{r_m1_tgt}-{c}{r_ore_rich}", fmt_dec2)
    r_m1_fe = add_row("Содержание Fe в питании МОФ-1", "%", lambda i, c, y: f"=IFERROR(({c}{r_ore_rich}*{c}{r_l_fer}+{c}{r_m1_pc_mass}*IF({c}{r_l_sm1}=0,{c}{r_l_fep},({c}{r_fe_sms_in}*{c}{r_rfe_s1})/{c}{r_yc_sms_act}))/{c}{r_m1_tgt},0)", fmt_pct)
    r_m1_p = add_row("Содержание P2O5 в питании МОФ-1", "%", lambda i, c, y: f"=IFERROR(({c}{r_ore_rich}*{c}{r_l_pr}+{c}{r_m1_pc_mass}*IF({c}{r_l_sm1}=0,{c}{r_l_pp},({c}{r_p_sms_in}*{c}{r_rp_s1})/{c}{r_yc_sms_act}))/{c}{r_m1_tgt},0)", fmt_pct)
    r_m1_zr = add_row("Содержание ZrO2 в питании МОФ-1", "%", lambda i, c, y: f"=IFERROR(({c}{r_ore_rich}*{c}{r_l_zrr}+{c}{r_m1_pc_mass}*IF({c}{r_l_sm1}=0,{c}{r_l_zrp},({c}{r_zr_sms_in}*{cell_map['SMS_REC_ZR']})/{c}{r_yc_sms_act}))/{c}{r_m1_tgt},0)", fmt_pct)

    # Качество на входе МОФ-2 (после СМС-2 на спецотвале МЖАР)
    r_rfe_m2 = add_row("Извлечение Fe в магн. продукт СМС-2", "%", lambda i, c, y: f"=MAX(0,MIN({cell_map['MAX_SMS_RFE_M']},({cell_map['SMS_RFE_M_A']}*{c}{r_l_fem}*100-{cell_map['SMS_RFE_M_B']})/100))", fmt_pct)
    r_rfe_s2 = add_row("Суммарное извлечение Fe на СМС-2", "%", lambda i, c, y: f"=MIN(1,{c}{r_rfe_m2}+(1-{c}{r_rfe_m2})*{cell_map['SMS_RFE_NM_SHARE']})", fmt_pct)
    r_rp_s2 = add_row("Суммарное извлечение P2O5 на СМС-2", "%", lambda i, c, y: f"=MAX(0,MIN(1,({cell_map['SMS_RP_A']}*{c}{r_l_pm}*100+{cell_map['SMS_RP_B1']}+{cell_map['SMS_RP_B2']})/100))", fmt_pct)

    r_m2_fe = add_row("Содержание Fe в питании МОФ-2 (предконц. МЖАР)", "%", lambda i, c, y: f"=IF({c}{r_m2_feed}>0,({c}{r_l_fem}*{c}{r_rfe_s2})/{c}{r_yc_mj},0)", fmt_pct)
    r_m2_p = add_row("Содержание P2O5 в питании МОФ-2 (предконц. МЖАР)", "%", lambda i, c, y: f"=IF({c}{r_m2_feed}>0,({c}{r_l_pm}*{c}{r_rp_s2})/{c}{r_yc_mj},0)", fmt_pct)
    r_m2_zr = add_row("Содержание ZrO2 в питании МОФ-2 (предконц. МЖАР)", "%", lambda i, c, y: f"=IF({c}{r_m2_feed}>0,({c}{r_l_zrm}*{cell_map['SMS_REC_ZR']})/{c}{r_yc_mj},0)", fmt_pct)

    # Суммарная переработка сухой руды и выпуск концентратов (МОФ-1 + МОФ-2)
    r_dry_m1 = add_row("Переработка сухой массы на МОФ-1", "млн т", lambda i, c, y: f"={c}{r_m1_tgt}*(1-{c}{r_l_mst})", fmt_dec2)
    r_dry_m2 = add_row("Переработка сухой массы на МОФ-2", "млн т", lambda i, c, y: f"={c}{r_m2_feed}*(1-{c}{r_l_mst})", fmt_dec2)

    r_rec_fe1 = add_row("Извлечение Fe на МОФ-1", "%", lambda i, c, y: f"=IFERROR(MAX(0,MIN({cell_map['MAX_REC_FE']},({cell_map['OF_FE_A']}-{cell_map['OF_FE_B']}/({c}{r_m1_fe}*100))/100)),0)", fmt_pct)
    r_rec_p1 = add_row("Извлечение P2O5 на МОФ-1", "%", lambda i, c, y: f"=IFERROR(MAX(0,MIN({cell_map['MAX_REC_P']},({cell_map['OF_P_A']}-{cell_map['OF_P_B']}/({c}{r_m1_p}*100))/100)),0)", fmt_pct)
    r_rec_zr1 = add_row("Извлечение ZrO2 на МОФ-1", "%", lambda i, c, y: f"=IFERROR(MAX(0,MIN({cell_map['MAX_REC_ZR']},({cell_map['OF_ZR_A']}-{cell_map['OF_ZR_B']}/({c}{r_m1_zr}*100))/100)),0)", fmt_pct)

    r_rec_fe2 = add_row("Извлечение Fe на МОФ-2", "%", lambda i, c, y: f"=IFERROR(MAX(0,MIN({cell_map['MAX_REC_FE']},({cell_map['OF_FE_A']}-{cell_map['OF_FE_B']}/({c}{r_m2_fe}*100))/100)),0)", fmt_pct)
    r_rec_p2 = add_row("Извлечение P2O5 на МОФ-2", "%", lambda i, c, y: f"=IFERROR(MAX(0,MIN({cell_map['MAX_REC_P']},({cell_map['OF_P_A']}-{cell_map['OF_P_B']}/({c}{r_m2_p}*100))/100)),0)", fmt_pct)
    r_rec_zr2 = add_row("Извлечение ZrO2 на МОФ-2", "%", lambda i, c, y: f"=IFERROR(MAX(0,MIN({cell_map['MAX_REC_ZR']},({cell_map['OF_ZR_A']}-{cell_map['OF_ZR_B']}/({c}{r_m2_zr}*100))/100)),0)", fmt_pct)

    r_q_fe = add_row("Выпуск товарного ЖРК (МОФ-1 + МОФ-2)", "млн т", lambda i, c, y: f"=({c}{r_dry_m1}*{c}{r_m1_fe}*{c}{r_rec_fe1}+{c}{r_dry_m2}*{c}{r_m2_fe}*{c}{r_rec_fe2})/{cell_map['GRADE_FE_CONC']}", fmt_dec4)
    r_q_p = add_row("Выпуск товарного АПК (МОФ-1 + МОФ-2)", "млн т", lambda i, c, y: f"=({c}{r_dry_m1}*{c}{r_m1_p}*{c}{r_rec_p1}+{c}{r_dry_m2}*{c}{r_m2_p}*{c}{r_rec_p2})/{cell_map['GRADE_P_CONC']}", fmt_dec4)
    r_q_zr = add_row("Выпуск товарного БК (с учетом содерж. ZrO2 в БК)", "млн т", lambda i, c, y: f"=({c}{r_dry_m1}*{c}{r_m1_zr}*{c}{r_rec_zr1}+{c}{r_dry_m2}*{c}{r_m2_zr}*{c}{r_rec_zr2})/{cell_map['GRADE_ZR_CONC']}", fmt_dec4)

    # --- СЕКЦИЯ 4: ВЫРУЧКА, ОПЕРАЦИОННЫЕ ЗАТРАТЫ И EBITDA ---
    add_sec("4. ВЫРУЧКА, ОПЕРАЦИОННЫЕ ЗАТРАТЫ (OPEX) И EBITDA")
    r_rev = add_row("Выручка от реализации (ЖРК + АПК + БК)", "млн руб.", lambda i, c, y: f"=({c}{r_q_fe}*{c}{r_l_pfe}+{c}{r_q_p}*{c}{r_l_p_p}+{c}{r_q_zr}*{c}{r_l_pzr})*{c}{r_l_fx}", fmt_mrub, "TOTAL")

    r_dist_act = add_row("Активное плечо откатки из карьера (400м / 600м)", "км", lambda i, c, y: f"=IF({c}{r_l_dep}=400,{cell_map['DIST_400']},{cell_map['DIST_400']}+{cell_map['DIST_ADD_600']})", fmt_dec2)
    r_gm_tot = add_row("Суммарная экскавация горной массы (руда+вскрыша+МЖАР)", "млн т", lambda i, c, y: f"={c}{r_ore_tot}+{c}{r_waste}+{c}{r_mj_exc}", fmt_dec2, "TOTAL")
    r_tkm_tot = add_row("Суммарный грузооборот карьерного транспорта", "млн т*км", lambda i, c, y: f"=({c}{r_ore_rich}+{c}{r_waste})*{c}{r_dist_act}+{c}{r_sms1_feed}*{cell_map['DIST_TO_SMS']}+({c}{r_m1_pc_mass}+{c}{r_sms1_tail})*{cell_map['DIST_SMS_OUT']}+({c}{r_mj_exc}+{c}{r_m2_feed}+{c}{r_mj_tail})*{cell_map['DIST_MJAR']}", fmt_dec2, "TOTAL")

    r_opx_mine = add_row("OPEX: Добыча из недр и экскавация МЖАР (НДПИ+БВР+Экск.)", "млн руб.", lambda i, c, y: f"=({c}{r_ore_tot}*{cell_map['OPEX_NDPI']}+({c}{r_ore_tot}+{c}{r_waste})*{cell_map['OPEX_BVR']}+{c}{r_gm_tot}*{cell_map['OPEX_EXC']})*{c}{r_l_iopx}", fmt_mrub)
    r_opx_tr = add_row("OPEX: Карьерный автотранспорт (по грузообороту)", "млн руб.", lambda i, c, y: f"={c}{r_tkm_tot}*{cell_map['OPEX_TR']}*{c}{r_l_iopx}", fmt_mrub)
    r_opx_proc = add_row("OPEX: Переделы ДСК-СМС-1/2 и обогащение МОФ-1/2", "млн руб.", lambda i, c, y: f"=(({c}{r_sms1_feed}+{c}{r_mj_exc})*(1-{c}{r_l_mst})*{cell_map['OPEX_SMS']}+({c}{r_dry_m1}+{c}{r_dry_m2})*{cell_map['OPEX_MOF']})*{c}{r_l_iopx}", fmt_mrub)
    r_opx_tot = add_row("ИТОГО ОПЕРАЦИОННЫЕ ЗАТРАТЫ (OPEX)", "млн руб.", lambda i, c, y: f"=SUM({c}{r_opx_mine}:{c}{r_opx_proc})", fmt_mrub, "TOTAL")
    r_ebitda = add_row("EBITDA (Операционная прибыль до амортизации)", "млн руб.", lambda i, c, y: f"={c}{r_rev}-{c}{r_opx_tot}", fmt_mrub, "TOTAL")
    # --- СЕКЦИЯ 5: ПАРК ГОРНОЙ ТЕХНИКИ СО СПИСАНИЕМ, CAPEX И АМОРТИЗАЦИЯ ---
    add_sec("5. ПАРК ГОРНОЙ ТЕХНИКИ (С УЧЕТОМ СПИСАНИЯ), CAPEX И АМОРТИЗАЦИЯ")

    def depr_f(c, cap_r, life_ref):
        return f"=SUM(OFFSET({c}{cap_r},0,-MIN(COLUMN()-3,{life_ref})+1,1,MIN(COLUMN()-3,{life_ref})))/{life_ref}"

    # 5.1. Экскаваторы ЭКГ-12м3
    r_ekg_req = add_row("ЭКГ-12м3: Требуемый списочный парк (по объему экскавации)", "ед.", lambda i, c, y: f"=ROUNDUP({c}{r_gm_tot}/{cell_map['PROD_EKG']},0)", fmt_int)
    r_ekg_ret = add_row("ЭКГ-12м3: Списание по истечении СПИ", "ед.", lambda i, c, y: f"=IF(COLUMN()-3>{cell_map['LIFE_EKG']},OFFSET({c}{r_ekg_req+2},0,-{cell_map['LIFE_EKG']}),0)", fmt_int)
    r_ekg_buy = add_row("ЭКГ-12м3: Закупка новых единиц (расширение + замена)", "ед.", lambda i, c, y: f"={c}{r_ekg_req}" if i == 0 else f"=MAX(0,{c}{r_ekg_req}-{get_column_letter(3+i)}{r_ekg_req}+{c}{r_ekg_ret})", fmt_int)
    r_ekg_cap = add_row("CAPEX: Приобретение экскаваторов ЭКГ-12м3", "млн руб.", lambda i, c, y: f"={c}{r_ekg_buy}*{cell_map['COST_EKG']}*{c}{r_l_icap}", fmt_mrub)

    # 5.2. Карьерные самосвалы 220т
    r_trk_req = add_row("Самосвалы 220т: Требуемый списочный парк (по грузообороту)", "ед.", lambda i, c, y: f"=ROUNDUP({c}{r_tkm_tot}/{cell_map['PROD_TRUCK']},0)", fmt_int)
    r_trk_ret = add_row("Самосвалы 220т: Списание по истечении СПИ", "ед.", lambda i, c, y: f"=IF(COLUMN()-3>{cell_map['LIFE_TRUCK']},OFFSET({c}{r_trk_req+2},0,-{cell_map['LIFE_TRUCK']}),0)", fmt_int)
    r_trk_buy = add_row("Самосвалы 220т: Закупка новых единиц (расширение + замена)", "ед.", lambda i, c, y: f"={c}{r_trk_req}" if i == 0 else f"=MAX(0,{c}{r_trk_req}-{get_column_letter(3+i)}{r_trk_req}+{c}{r_trk_ret})", fmt_int)
    r_trk_cap = add_row("CAPEX: Приобретение самосвалов 220т", "млн руб.", lambda i, c, y: f"={c}{r_trk_buy}*{cell_map['COST_TRUCK']}*{c}{r_l_icap}", fmt_mrub)

    # 5.3. Тяжелые бульдозеры
    r_doz_req = add_row("Бульдозеры тяжелые: Требуемый парк (норматив на ЭКГ-12)", "ед.", lambda i, c, y: f"=ROUNDUP({c}{r_ekg_req}*{cell_map['RATIO_DOZER']},0)", fmt_int)
    r_doz_ret = add_row("Бульдозеры тяжелые: Списание по истечении СПИ", "ед.", lambda i, c, y: f"=IF(COLUMN()-3>{cell_map['LIFE_DOZER']},OFFSET({c}{r_doz_req+2},0,-{cell_map['LIFE_DOZER']}),0)", fmt_int)
    r_doz_buy = add_row("Бульдозеры тяжелые: Закупка новых единиц (расширение + замена)", "ед.", lambda i, c, y: f"={c}{r_doz_req}" if i == 0 else f"=MAX(0,{c}{r_doz_req}-{get_column_letter(3+i)}{r_doz_req}+{c}{r_doz_ret})", fmt_int)
    r_doz_cap = add_row("CAPEX: Приобретение тяжелых бульдозеров", "млн руб.", lambda i, c, y: f"={c}{r_doz_buy}*{cell_map['COST_DOZER']}*{c}{r_l_icap}", fmt_mrub)

    # 5.4. Итоговый CAPEX и амортизация
    r_cap_fleet = add_row("ИТОГО CAPEX на горную технику (ЭКГ + Самосвалы + Бульдозеры)", "млн руб.", lambda i, c, y: f"={c}{r_ekg_cap}+{c}{r_trk_cap}+{c}{r_doz_cap}", fmt_mrub, "TOTAL")
    r_cap_plant = add_row("CAPEX инфраструктуры (Расширение МОФ-1 / СМС-1 / МОФ-2)", "млн руб.", lambda i, c, y: (
        f"=(IF({c}{r_l_m1c}=25,{cell_map['CAPEX_MOF1_25']},0)+IF({c}{r_l_sm1}>0,{cell_map['CAPEX_SMS1']},0))*{c}{r_l_icap}" if y == 2026
        else (f"=IF({c}{r_l_m2f}=1,{cell_map['CAPEX_MOF2']},0)*{c}{r_l_icap}" if y == 2029 else "0")
    ), fmt_mrub)
    r_cap_tot = add_row("ВСЕГО КАПИТАЛЬНЫЕ ЗАТРАТЫ (CAPEX)", "млн руб.", lambda i, c, y: f"={c}{r_cap_fleet}+{c}{r_cap_plant}", fmt_mrub, "TOTAL")

    r_dep_tot = add_row("Амортизация основных средств (Техника + Фабрики/СМС)", "млн руб.", lambda i, c, y: (
        f"=SUM(OFFSET({c}{r_ekg_cap},0,-MIN(COLUMN()-3,{cell_map['LIFE_EKG']})+1,1,MIN(COLUMN()-3,{cell_map['LIFE_EKG']})))/{cell_map['LIFE_EKG']}"
        f"+SUM(OFFSET({c}{r_trk_cap},0,-MIN(COLUMN()-3,{cell_map['LIFE_TRUCK']})+1,1,MIN(COLUMN()-3,{cell_map['LIFE_TRUCK']})))/{cell_map['LIFE_TRUCK']}"
        f"+SUM(OFFSET({c}{r_doz_cap},0,-MIN(COLUMN()-3,{cell_map['LIFE_DOZER']})+1,1,MIN(COLUMN()-3,{cell_map['LIFE_DOZER']})))/{cell_map['LIFE_DOZER']}"
        f"+SUM(OFFSET({c}{r_cap_plant},0,-MIN(COLUMN()-3,{cell_map['LIFE_PLANT']})+1,1,MIN(COLUMN()-3,{cell_map['LIFE_PLANT']})))/{cell_map['LIFE_PLANT']}"
    ), fmt_mrub)

    # --- СЕКЦИЯ 6: НАЛОГ НА ПРИБЫЛЬ, СВОБОДНЫЙ ДЕНЕЖНЫЙ ПОТОК (FCF) И NPV ---
    add_sec("6. НАЛОГ НА ПРИБЫЛЬ, ДЕНЕЖНЫЙ ПОТОК (FCF) И ДИСКОНТИРОВАНИЕ")
    r_ebit = add_row("Прибыль до налогообложения (EBIT = EBITDA - Аморт.)", "млн руб.", lambda i, c, y: f"={c}{r_ebitda}-{c}{r_dep_tot}", fmt_mrub)
    r_tax = add_row("Налог на прибыль (25%)", "млн руб.", lambda i, c, y: f"=MAX(0,{c}{r_ebit}*{cell_map['TAX_RATE']})", fmt_mrub)
    r_fcf = add_row("Свободный денежный поток проекта (After-Tax FCF)", "млн руб.", lambda i, c, y: f"={c}{r_ebitda}-{c}{r_tax}-{c}{r_cap_tot}", fmt_mrub, "TOTAL")
    r_df = add_row("Коэффициент дисконтирования (переменная WACC)", "коэф.", lambda i, c, y: f"=1/(1+{c}{r_l_wacc})" if i == 0 else f"={get_column_letter(3+i)}{rc}/(1+{c}{r_l_wacc})", fmt_dec4)
    r_pv = add_row("Дисконтированный денежный поток (PV FCF)", "млн руб.", lambda i, c, y: f"={c}{r_fcf}*{c}{r_df}", fmt_mrub)
    r_cumpv = add_row("Накопленный дисконтированный поток (Cumulative NPV)", "млн руб.", lambda i, c, y: f"={c}{r_pv}" if i == 0 else f"={get_column_letter(3+i)}{rc}+{c}{r_pv}", fmt_mrub, "TOTAL")

    ws_calc.column_dimensions["A"].width = 3
    ws_calc.column_dimensions["B"].width = 56
    ws_calc.column_dimensions["C"].width = 12
    for idx_y in range(HORIZON):
        ws_calc.column_dimensions[get_column_letter(4 + idx_y)].width = 13

    # =========================================================================
    # ЛИСТ 4: SCENARIOS_COMPARISON (СВОДНОЕ СРАВНЕНИЕ ВСЕХ 9 СЦЕНАРИЕВ И ГРАФИКИ)
    # =========================================================================
    for sv in ws_comp.views.sheetView:
        sv.showGridLines = True

    ws_comp["B2"] = "SCENARIOS_COMPARISON: СРАВНЕНИЕ ВСЕХ 9 СЦЕНАРИЕВ РАЗВИТИЯ ГОКа (2026–2045)"
    ws_comp["B2"].font = f_title
    ws_comp["B3"] = "Сводная матрица KPI по сценариям 0.0–4.0 и пошаговый приростный анализ (Incremental Bridge)."
    ws_comp["B3"].font = f_note

    first_c = get_column_letter(4)
    last_c = get_column_letter(3 + HORIZON)

    # Блок KPI активного сценария (для быстрого просмотра и переноса в таблицу сравнения)
    ws_comp.merge_cells("B5:D5")
    h_act = ws_comp["B5"]
    h_act.value = "ИТОГОВЫЕ KPI АКТИВНОГО СЦЕНАРИЯ (ПЕРЕКЛЮЧАТЕЛЬ НА ЛИСТЕ INPUTS)"
    h_act.font = f_sec_hdr
    h_act.fill = fill_sec_hdr
    ws_comp.row_dimensions[5].height = 22

    act_kpis = (
        ("Активный код сценария", f"=Inputs!$C${r_act_sc}", "@"),
        ("Добыча руды из карьера за 2026–2045 гг., млн т", f"=SUM(LOM_Calc_Engine!{first_c}{r_ore_tot}:{last_c}{r_ore_tot})", fmt_dec2),
        ("Переработка МЖАР со спецотвала за LOM, млн т", f"=SUM(LOM_Calc_Engine!{first_c}{r_mj_exc}:{last_c}{r_mj_exc})", fmt_dec2),
        ("Выпуск товарного ЖРК за LOM, млн т", f"=SUM(LOM_Calc_Engine!{first_c}{r_q_fe}:{last_c}{r_q_fe})", fmt_dec2),
        ("Выпуск товарного АПК за LOM, млн т", f"=SUM(LOM_Calc_Engine!{first_c}{r_q_p}:{last_c}{r_q_p})", fmt_dec2),
        ("Выпуск товарного БК за LOM, млн т", f"=SUM(LOM_Calc_Engine!{first_c}{r_q_zr}:{last_c}{r_q_zr})", fmt_dec4),
        ("Макс. парк экскаваторов ЭКГ-12м3, ед.", f"=MAX(LOM_Calc_Engine!{first_c}{r_ekg_req}:{last_c}{r_ekg_req})", fmt_int),
        ("Макс. парк самосвалов 220т, ед.", f"=MAX(LOM_Calc_Engine!{first_c}{r_trk_req}:{last_c}{r_trk_req})", fmt_int),
        ("Суммарный CAPEX на горную технику за LOM, млн руб.", f"=SUM(LOM_Calc_Engine!{first_c}{r_cap_fleet}:{last_c}{r_cap_fleet})", fmt_mrub),
        ("Совокупный CAPEX (Техника + Фабрики/СМС), млн руб.", f"=SUM(LOM_Calc_Engine!{first_c}{r_cap_tot}:{last_c}{r_cap_tot})", fmt_mrub),
        ("Суммарная EBITDA за 2026–2045 гг., млн руб.", f"=SUM(LOM_Calc_Engine!{first_c}{r_ebitda}:{last_c}{r_ebitda})", fmt_mrub),
        ("Чистый дисконтированный доход (After-Tax NPV), млн руб.", f"=SUM(LOM_Calc_Engine!{first_c}{r_pv}:{last_c}{r_pv})", fmt_mrub),
    )

    for idx_k, (k_lbl, k_form, k_fmt) in enumerate(act_kpis):
        rk = 6 + idx_k
        ws_comp.merge_cells(start_row=rk, start_column=2, end_row=rk, end_column=3)
        cl = ws_comp.cell(row=rk, column=2, value=k_lbl)
        cl.font = f_total if idx_k in (0, 11) else f_formula
        cl.border = border_total if idx_k in (0, 11) else border_data
        cv = ws_comp.cell(row=rk, column=4, value=k_form)
        cv.font = f_total if idx_k in (0, 11) else f_link
        if idx_k in (0, 11):
            cv.fill = fill_active
        cv.border = border_total if idx_k in (0, 11) else border_data
        cv.number_format = k_fmt
        cv.alignment = Alignment(horizontal="center" if k_fmt == "@" else "right")

    # График динамики парка техники и Cumulative NPV активного сценария
    cats_ref = Reference(ws_calc, min_col=4, min_row=5, max_col=3 + HORIZON)

    ch_fleet = BarChart()
    ch_fleet.title = "Динамика списочного парка техники (ЭКГ-12м3, Самосвалы 220т, Бульдозеры) — Активный сценарий"
    ch_fleet.style = 11
    ch_fleet.y_axis.title = "Количество, ед."
    ch_fleet.width = 22
    ch_fleet.height = 11
    ch_fleet.add_data(Reference(ws_calc, min_col=2, min_row=r_ekg_req, max_col=3 + HORIZON, max_row=r_ekg_req), from_rows=True, titles_from_data=True)
    ch_fleet.add_data(Reference(ws_calc, min_col=2, min_row=r_trk_req, max_col=3 + HORIZON, max_row=r_trk_req), from_rows=True, titles_from_data=True)
    ch_fleet.add_data(Reference(ws_calc, min_col=2, min_row=r_doz_req, max_col=3 + HORIZON, max_row=r_doz_req), from_rows=True, titles_from_data=True)
    ch_fleet.set_categories(cats_ref)
    ws_comp.add_chart(ch_fleet, "F5")

    ch_npv = LineChart()
    ch_npv.title = "Профиль накопленного дисконтированного потока (Cumulative NPV) — Активный сценарий"
    ch_npv.style = 10
    ch_npv.y_axis.title = "млн руб."
    ch_npv.width = 22
    ch_npv.height = 11
    ch_npv.add_data(Reference(ws_calc, min_col=2, min_row=r_cumpv, max_col=3 + HORIZON, max_row=r_cumpv), from_rows=True, titles_from_data=True)
    ch_npv.set_categories(cats_ref)
    ws_comp.add_chart(ch_npv, "F27")

    ws_comp.column_dimensions["A"].width = 3
    ws_comp.column_dimensions["B"].width = 48
    ws_comp.column_dimensions["C"].width = 10
    ws_comp.column_dimensions["D"].width = 18

    wb.save(filename)
    print(f"Многосценарная ФЭМ LOM (9 сценариев) успешно создана: {filename}")


if __name__ == "__main__":
    create_lom_9scenarios_fem()