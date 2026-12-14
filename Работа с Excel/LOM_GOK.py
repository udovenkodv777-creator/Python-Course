import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


def create_lom_fem_mckinsey(filename="GOK_LOM_9_Scenarios_FEM.xlsx"):
    wb = openpyxl.Workbook()

    # Создаем 4 основных листа модели
    ws_in = wb.active
    ws_in.title = "Inputs_Macro_Tech"
    ws_geo = wb.create_sheet(title="Geology_Schedule")
    ws_calc = wb.create_sheet(title="Scenario_Engine")
    ws_comp = wb.create_sheet(title="Comparison_Summary")

    # =========================================================================
    # 1. СТИЛИ ПО СТАНДАРТАМ BIG4 / MCKINSEY (КАК В ВАШЕМ ИСХОДНОМ КОДЕ)
    # =========================================================================
    font_family = "Calibri"
    f_title = Font(name=font_family, size=14, bold=True, color="1F4E78")
    f_sec_hdr = Font(name=font_family, size=11, bold=True, color="FFFFFF")
    f_tbl_hdr = Font(name=font_family, size=10, bold=True, color="1F4E78")
    f_input = Font(name=font_family, size=10, bold=False, color="0000FF")
    f_formula = Font(name=font_family, size=10, bold=False, color="000000")
    f_link = Font(name=font_family, size=10, bold=False, color="008000")
    f_total = Font(name=font_family, size=10, bold=True, color="000000")
    f_note = Font(name=font_family, size=9, italic=True, color="595959")

    fill_sec_hdr = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_tbl_hdr = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_input = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    fill_total = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    fill_accent = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")

    thin_side = Side(border_style="thin", color="BFBFBF")
    double_side = Side(border_style="double", color="000000")
    top_thin = Side(border_style="thin", color="000000")

    border_data = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_total = Border(top=top_thin, bottom=double_side, left=thin_side, right=thin_side)

    fmt_int = "#,##0"
    fmt_dec2 = "#,##0.00"
    fmt_dec4 = "#,##0.0000"
    fmt_pct = "0.00%"
    fmt_usd = "$#,##0.00"
    fmt_mln = "#,##0.0"

    years = list(range(2025, 2048))  # 23 года (2025 - 2047)
    n_years = len(years)

    def style_sheet_grid(ws):
        for sv in ws.views.sheetView:
            sv.showGridLines = True

    for ws in [ws_in, ws_geo, ws_calc, ws_comp]:
        style_sheet_grid(ws)

    # =========================================================================
    # ЛИСТ 1: INPUTS_MACRO_TECH (МАКРО, ТЕХНОЛОГИЯ, ЭКОНОМИКА И МАТРИЦА 9 СЦ.)
    # =========================================================================
    ws_in["B2"] = "ФЭМ LOM ГОКа (2025–2047): ИСХОДНЫЕ ДАННЫЕ И ПАРАМЕТРЫ СЦЕНАРИЕВ"
    ws_in["B2"].font = f_title

    # Блок параметров (Колонки B:F)
    headers_in = ["Блок / Параметр", "Значение", "Ед. изм.", "Код (Named Range)", "Примечание"]
    for idx, h in enumerate(headers_in, start=2):
        cell = ws_in.cell(row=4, column=idx, value=h)
        cell.font = f_tbl_hdr
        cell.fill = fill_tbl_hdr
        cell.border = border_data

    inputs_rows = [
        ("1. МАКРОЭКОНОМИКА И ФИНАНСЫ", None, None, None, None),
        ("Ставка дисконтирования (WACC, реальная)", 0.12, "%", "WACC_RATE", "Для расчета NPV (2025–2047)"),
        ("Курс доллара США", 92.50, "руб./$", "FX_RATE", "Константа на горизонте LOM"),
        ("Цена ЖРК (железорудный концентрат)", 115.00, "$/т", "PRICE_FE", "FCA/FOB сухой вес"),
        ("Цена АПК (апатитовый концентрат)", 165.00, "$/т", "PRICE_P", "FCA/FOB сухой вес"),
        ("Цена БК (бадделеитовый концентрат)", 3200.00, "$/т", "PRICE_ZR", "FCA/FOB сухой вес"),

        ("2. ТЕХНОЛОГИЯ ОФ (МОФ-1 / МОФ-2) И УРАВНЕНИЯ ИЗВЛЕЧЕНИЯ", None, None, None, None),
        ("Влажность исходной руды и предконцентрата", 0.035, "%", "MOISTURE", "Пересчет сырой массы в сухую"),
        ("Содержание Fe в товарном ЖРК", 0.655, "%", "GRADE_FE_CONC", "Базисное качество ЖРК"),
        ("Содержание P2O5 в товарном АПК", 0.390, "%", "GRADE_P_CONC", "Базисное качество АПК"),
        ("ЖРК: Асимптота 'a'", 105.5884, "коэф.", "OF_FE_A", "(a - b/(Fe%*100))/100"),
        ("ЖРК: Кривизна 'b'", 432.9662, "коэф.", "OF_FE_B", "Коэффициент кривизны ЖРК"),
        ("АПК: Асимптота 'a'", 91.5199, "коэф.", "OF_P_A", "(a - b/(P2O5%*100))/100"),
        ("АПК: Кривизна 'b'", 155.7349, "коэф.", "OF_P_B", "Коэффициент кривизны АПК"),

        ("3. ПАРАМЕТРЫ ПРЕДОБОГАЩЕНИЯ СМС", None, None, None, None),
        ("Выход обогащенного предконцентрата СМС", 0.7236, "%", "SMS_YIELD", "72,36% в голову ОФ, 27,64% в хвосты"),
        ("Прирост содержания Fe после СМС (абс. п.п.)", 0.020, "%", "SMS_DELTA_FE", "Увеличение содержания Fe в предконцентрате"),
        ("Прирост содержания P2O5 после СМС (абс. п.п.)", 0.010, "%", "SMS_DELTA_P", "Увеличение содержания P2O5 в предконцентрате"),

        ("4. ОПЕРАЦИОННЫЕ ЗАТРАТЫ (OPEX) И CAPEX ПО ВАРИАНТАМ", None, None, None, None),
        ("Удельные затраты на добычу руды (карьер)", 450.0, "руб./т", "OPEX_MINE", "Буровзрывные, экскавация, транспорт"),
        ("Удельные затраты на перевалку со спецотвалов", 120.0, "руб./т", "OPEX_DUMP", "Погрузка и доставка бедных МЖАР на МОФ-2"),
        ("Удельные затраты на предобогащение СМС", 95.0, "руб./т", "OPEX_SMS", "На 1 т питания СМС"),
        ("Удельные затраты на переработку МОФ-1", 680.0, "руб./т", "OPEX_MOF1", "На 1 т питания МОФ-1"),
        ("Удельные затраты на переработку МОФ-2", 740.0, "руб./т", "OPEX_MOF2", "На 1 т питания МОФ-2"),
        ("Условно-постоянные затраты ГОКа (G&A)", 4500.0, "млн руб./год", "OPEX_FIXED", "Административные и общекомбинатские"),
        ("CAPEX: Расширение МОФ-1 до 25 млн т (2025-2026)", 18000.0, "млн руб.", "CAPEX_25MT", "Строительство/модернизация мощностей"),
        ("CAPEX: Узел СМС на МОФ-1 (2025-2026)", 8500.0, "млн руб.", "CAPEX_SMS1", "Строительство комплекса СМС"),
        ("CAPEX: Реконструкция МОФ-2 + СМС (2028-2029)", 14000.0, "млн руб.", "CAPEX_MOF2", "Запуск переработки спецотвалов с 2030 г."),
        ("Поддерживающий CAPEX (Sustaining)", 2200.0, "млн руб./год", "CAPEX_SUST", "Ежегодное поддержание мощностей")
    ]

    curr_row = 5
    for label, val, unit, name_ref, note in inputs_rows:
        if val is None:
            ws_in.merge_cells(start_row=curr_row, start_column=2, end_row=curr_row, end_column=6)
            c = ws_in.cell(row=curr_row, column=2, value=label)
            c.font = f_sec_hdr
            c.fill = fill_sec_hdr
        else:
            c_lbl = ws_in.cell(row=curr_row, column=2, value=label)
            c_lbl.font = f_formula
            c_lbl.border = border_data

            c_val = ws_in.cell(row=curr_row, column=3, value=val)
            c_val.font = f_input
            c_val.fill = fill_input
            c_val.border = border_data
            if unit == "%":
                c_val.number_format = fmt_pct
            elif unit == "$/т":
                c_val.number_format = fmt_usd
            elif unit == "коэф.":
                c_val.number_format = fmt_dec4
            else:
                c_val.number_format = fmt_dec2

            c_unit = ws_in.cell(row=curr_row, column=4, value=unit)
            c_unit.font = f_note
            c_unit.alignment = Alignment(horizontal="center")
            c_unit.border = border_data

            c_name = ws_in.cell(row=curr_row, column=5, value=name_ref)
            c_name.font = f_note
            c_name.border = border_data

            c_note = ws_in.cell(row=curr_row, column=6, value=note)
            c_note.font = f_note
            c_note.border = border_data

            # Создаем именованный диапазон в Excel
            if name_ref:
                defn = openpyxl.workbook.defined_name.DefinedName(
                    name_ref, attr_text=f"'{ws_in.title}'!$C${curr_row}"
                )
                wb.defined_names.add(defn)
        curr_row += 1

    # --- МАТРИЦА КОНФИГУРАЦИИ 9 СЦЕНАРИЕВ (Справа на листе Inputs, колонки H:Q) ---
    ws_in["H2"] = "МАТРИЦА ПАРАМЕТРОВ 9 СЦЕНАРИЕВ"
    ws_in["H2"].font = f_title

    scen_codes = ["0.0", "1.0", "2.0", "2.1", "2.1.1", "2.2", "3.0", "3.1", "4.0"]
    scen_matrix_rows = [
        ("Код сценария", scen_codes),
        ("Отметка развития карьера, м", [400, 600, 600, 600, 600, 600, 600, 600, 600]),
        ("Мощность переработки МОФ-1, млн т/год", [22.0, 22.0, 25.0, 25.0, 25.0, 25.0, 22.0, 22.0, 22.0]),
        ("Режим СМС на МОФ-1 (0=Нет, 1=Бедная, 2=Вся)", [0, 0, 0, 1, 1, 0, 2, 2, 0]),
        ("Подключение МОФ-2 + СМС с 2030 г. (0=Нет, 1=Да)", [0, 0, 0, 0, 1, 1, 0, 1, 1]),
        ("Мощность МОФ-2 (с 2030 г.), млн т предконц.", [0.0, 0.0, 0.0, 0.0, 5.0, 5.0, 0.0, 5.0, 5.0]),
    ]

    for r_offset, (row_lbl, values) in enumerate(scen_matrix_rows):
        r_idx = 4 + r_offset
        c_lbl = ws_in.cell(row=r_idx, column=8, value=row_lbl)
        c_lbl.font = f_tbl_hdr if r_offset == 0 else f_formula
        c_lbl.fill = fill_tbl_hdr if r_offset == 0 else PatternFill(fill_type=None)
        c_lbl.border = border_data

        for c_offset, v in enumerate(values):
            cell = ws_in.cell(row=r_idx, column=9 + c_offset, value=v)
            cell.border = border_data
            cell.alignment = Alignment(horizontal="center")
            if r_offset == 0:
                cell.font = f_tbl_hdr
                cell.fill = fill_tbl_hdr
            else:
                cell.font = f_input
                cell.fill = fill_input

    # Переключатель активного сценария (Ячейка I11)
    ws_in["H11"] = "АКТИВНЫЙ СЦЕНАРИЙ (выбор 0.0 .. 4.0):"
    ws_in["H11"].font = f_total
    ws_in["I11"] = "2.1.1"
    ws_in["I11"].font = f_input
    ws_in["I11"].fill = fill_accent
    ws_in["I11"].border = border_total
    ws_in["I11"].alignment = Alignment(horizontal="center")
    wb.defined_names.add(
        openpyxl.workbook.defined_name.DefinedName("ACTIVE_SCEN", attr_text=f"'{ws_in.title}'!$I$11")
    )

    # =========================================================================
    # ЛИСТ 2: GEOLOGY_SCHEDULE (ПОГОДОВЫЕ КАЛЕНДАРНЫЕ ПЛАНЫ ДОБЫЧИ 2025-2047)
    # =========================================================================
    ws_geo["B2"] = "КАЛЕНДАРНЫЕ ПЛАНЫ ДОБЫЧИ И КАЧЕСТВА РУДЫ ПО ВАРИАНТАМ КАРЬЕРА (2025–2047)"
    ws_geo["B2"].font = f_title

    # Заголовок годов (Колонки D:Z -> 2025..2047)
    ws_geo["B4"] = "Показатель / Геологический блок"
    ws_geo["C4"] = "Ед. изм."
    for c_i in (2, 3):
        ws_geo.cell(row=4, column=c_i).font = f_tbl_hdr
        ws_geo.cell(row=4, column=c_i).fill = fill_tbl_hdr
        ws_geo.cell(row=4, column=c_i).border = border_data

    for idx, yr in enumerate(years):
        col_idx = 4 + idx
        c = ws_geo.cell(row=4, column=col_idx, value=yr)
        c.font = f_tbl_hdr
        c.fill = fill_tbl_hdr
        c.alignment = Alignment(horizontal="center")
        c.border = border_data

    geo_blocks = [
        ("БЛОК А: ОСНОВНОЙ КАРЬЕР ДО ОТМЕТКИ 400 М (ДЛЯ СЦ. 0.0)", None, None),
        ("Доступная руда (400 м), объем", "млн т", 22.0),
        ("Содержание Fe общ (400 м)", "%", 0.145),
        ("Содержание P2O5 (400 м)", "%", 0.068),
        ("Вскрыша (400 м)", "млн м3", 14.5),

        ("БЛОК Б: ОСНОВНОЙ КАРЬЕР ДО ОТМЕТКИ 600 М (ДЛЯ СЦ. 1.0 - 4.0)", None, None),
        ("Богатая руда (600 м) — напрямую на МОФ-1", "млн т", 16.5),
        ("Содержание Fe общ (богатая руда)", "%", 0.162),
        ("Содержание P2O5 (богатая руда)", "%", 0.075),
        ("Бедная руда (600 м) — для СМС или валовой шихты", "млн т", 12.5),
        ("Содержание Fe общ (бедная руда)", "%", 0.118),
        ("Содержание P2O5 (бедная руда)", "%", 0.052),
        ("Вскрыша (600 м)", "млн м3", 19.0),

        ("БЛОК В: СПЕЦОТВАЛЫ БЕДНЫХ МЖАР (ДЛЯ МОФ-2 + СМС С 2030 Г.)", None, None),
        ("Доступная руда МЖАР из спецотвалов (с 2030 г.)", "млн т", 6.91),
        ("Содержание Fe общ в отвалах МЖАР", "%", 0.095),
        ("Содержание P2O5 в отвалах МЖАР", "%", 0.048),
    ]

    r_geo = 5
    for title_g, unit_g, default_val in geo_blocks:
        if unit_g is None:
            ws_geo.merge_cells(start_row=r_geo, start_column=2, end_row=r_geo, end_column=3 + n_years)
            c = ws_geo.cell(row=r_geo, column=2, value=title_g)
            c.font = f_sec_hdr
            c.fill = fill_sec_hdr
        else:
            ws_geo.cell(row=r_geo, column=2, value=title_g).font = f_formula
            ws_geo.cell(row=r_geo, column=2).border = border_data
            c_u = ws_geo.cell(row=r_geo, column=3, value=unit_g)
            c_u.font = f_note
            c_u.alignment = Alignment(horizontal="center")
            c_u.border = border_data

            for idx, yr in enumerate(years):
                col_idx = 4 + idx
                val = default_val
                # Для спецотвалов до 2030 года ставим 0
                if "спецотвалов" in title_g and yr < 2030:
                    val = 0.0
                cell = ws_geo.cell(row=r_geo, column=col_idx, value=val)
                cell.font = f_input
                cell.fill = fill_input
                cell.border = border_data
                cell.number_format = fmt_pct if unit_g == "%" else fmt_dec2
        r_geo += 1

    # =========================================================================
    # ЛИСТ 3: SCENARIO_ENGINE (ДИНАМИЧЕСКИЙ РАСЧЕТ LOM ПО АКТИВНОМУ СЦЕНАРИЮ)
    # =========================================================================
    ws_calc["B2"] = "РАСЧЕТНАЯ МОДЕЛЬ LOM (2025–2047) — АКТИВНЫЙ СЦЕНАРИЙ:"
    ws_calc["B2"].font = f_title
    ws_calc["F2"] = "=ACTIVE_SCEN"
    ws_calc["F2"].font = f_title
    ws_calc["F2"].fill = fill_accent

    # Блок 0: Параметры выбранного сценария (подтягиваются INDEX/MATCH из Inputs_Macro_Tech)
    param_pull = [
        (4, "Отметка карьера, м", 5),
        (5, "Целевое питание МОФ-1, млн т/год", 6),
        (6, "Режим СМС на МОФ-1 (0/1/2)", 7),
        (7, "Подключение МОФ-2 с 2030 г. (0/1)", 8),
        (8, "Целевое питание МОФ-2, млн т/год", 9),
    ]
    for r_p, lbl_p, in_row in param_pull:
        ws_calc.cell(row=r_p, column=2, value=lbl_p).font = f_formula
        ws_calc.cell(row=r_p, column=2).border = border_data
        c_v = ws_calc.cell(
            row=r_p,
            column=3,
            value=f"=INDEX(Inputs_Macro_Tech!$I${in_row}:$Q${in_row}, 1, MATCH(ACTIVE_SCEN, Inputs_Macro_Tech!$I$4:$Q$4, 0))"
        )
        c_v.font = f_link
        c_v.border = border_data

    # Шапка таблицы LOM (строка 10, колонки D:Z -> 2025..2047, колонка AA -> Итого LOM)
    ws_calc["B10"] = "Статья материального баланса / Финансовый показатель"
    ws_calc["C10"] = "Ед. изм."
    for c_i in (2, 3):
        ws_calc.cell(row=10, column=c_i).font = f_tbl_hdr
        ws_calc.cell(row=10, column=c_i).fill = fill_tbl_hdr
        ws_calc.cell(row=10, column=c_i).border = border_data

    for idx, yr in enumerate(years):
        col_idx = 4 + idx
        c = ws_calc.cell(row=10, column=col_idx, value=yr)
        c.font = f_tbl_hdr
        c.fill = fill_tbl_hdr
        c.alignment = Alignment(horizontal="center")
        c.border = border_data

    col_tot = 4 + n_years
    c_tot_hdr = ws_calc.cell(row=10, column=col_tot, value="ИТОГО LOM")
    c_tot_hdr.font = f_tbl_hdr
    c_tot_hdr.fill = fill_tbl_hdr
    c_tot_hdr.alignment = Alignment(horizontal="center")
    c_tot_hdr.border = border_data
    calc_rows_spec = [
        (11, "1. МАТЕРИАЛЬНЫЙ БАЛАНС (ДОБЫЧА -> СМС -> ОФ)", None, None, False),
        (12, "Питание МОФ-1 (сырая руда / предконцентрат)", "млн т", "=$C$5", False),
        (13, "Прямая подача богатой руды на МОФ-1 (без СМС)", "млн т",
         "=IF($C$6=0, {col}12, IF($C$6=1, MIN(Geology_Schedule!{col}11, {col}12), 0))", False),
        (14, "Требуемый предконцентрат СМС для МОФ-1", "млн т", "={col}12-{col}13", False),
        (15, "Требуемая добыча руды на СМС (МОФ-1) [обратный счет / 72,36%]", "млн т", "={col}14/SMS_YIELD", False),
        (16, "Итого добыча руды из основного карьера", "млн т", "={col}13+{col}15", True),
        (17, "Питание МОФ-2 предконцентратом (с 2030 г.)", "млн т",
         "=IF(AND($C$7=1, {col}$10>=2030), $C$8, 0)", False),
        (18, "Отгрузка бедных МЖАР со спецотвалов на СМС (МОФ-2)", "млн т", "={col}17/SMS_YIELD", False),

        (19, "2. КАЧЕСТВО В ПИТАНИИ ОФ И ИЗВЛЕЧЕНИЕ", None, None, False),
        (20, "Содержание Fe в питании МОФ-1", "%",
         "=IF($C$4=400, Geology_Schedule!{col}7, IF($C$6=0, (Geology_Schedule!{col}11*Geology_Schedule!{col}12+Geology_Schedule!{col}14*Geology_Schedule!{col}15)/(Geology_Schedule!{col}11+Geology_Schedule!{col}14), ({col}13*Geology_Schedule!{col}12 + {col}14*(Geology_Schedule!{col}15+SMS_DELTA_FE))/{col}12))", False),
        (21, "Содержание P2O5 в питании МОФ-1", "%",
         "=IF($C$4=400, Geology_Schedule!{col}8, IF($C$6=0, (Geology_Schedule!{col}11*Geology_Schedule!{col}13+Geology_Schedule!{col}14*Geology_Schedule!{col}16)/(Geology_Schedule!{col}11+Geology_Schedule!{col}14), ({col}13*Geology_Schedule!{col}13 + {col}14*(Geology_Schedule!{col}16+SMS_DELTA_P))/{col}12))", False),
        (22, "Извлечение Fe в ЖРК на МОФ-1", "%", "=(OF_FE_A - OF_FE_B/({col}20*100))/100", False),
        (23, "Извлечение P2O5 в АПК на МОФ-1", "%", "=(OF_P_A - OF_P_B/({col}21*100))/100", False),

        (24, "3. ТОВАРНАЯ ПРОДУКЦИЯ (СУХОЙ ВЕС)", None, None, False),
        (25, "Выпуск ЖРК (МОФ-1 + МОФ-2)", "млн т",
         "=({col}12*(1-MOISTURE)*{col}20*{col}22 + {col}17*(1-MOISTURE)*(Geology_Schedule!{col}20+SMS_DELTA_FE)*((OF_FE_A - OF_FE_B/((Geology_Schedule!{col}20+SMS_DELTA_FE)*100))/100))/GRADE_FE_CONC", True),
        (26, "Выпуск АПК (МОФ-1 + МОФ-2)", "млн т",
         "=({col}12*(1-MOISTURE)*{col}21*{col}23 + {col}17*(1-MOISTURE)*(Geology_Schedule!{col}21+SMS_DELTA_P)*((OF_P_A - OF_P_B/((Geology_Schedule!{col}21+SMS_DELTA_P)*100))/100))/GRADE_P_CONC", True),

        (27, "4. ВЫРУЧКА, ЗАТРАТЫ, EBITDA И ДЕНЕЖНЫЙ ПОТОК (FCF)", None, None, False),
        (28, "Выручка от реализации ЖРК и АПК", "млн руб.", "=({col}25*PRICE_FE + {col}26*PRICE_P)*FX_RATE", True),
        (29, "Операционные затраты (OPEX) суммарно", "млн руб.",
         "=-({col}16*OPEX_MINE + {col}18*OPEX_DUMP + ({col}15+{col}18)*OPEX_SMS + {col}12*OPEX_MOF1 + {col}17*OPEX_MOF2 + OPEX_FIXED)", False),
        (30, "EBITDA", "млн руб.", "={col}28+{col}29", True),
        (31, "Капитальные затраты (CAPEX)", "млн руб.",
         "=-CAPEX_SUST - IF(AND({col}$10<=2026, $C$5=25), CAPEX_25MT/2, 0) - IF(AND({col}$10<=2026, $C$6>0), CAPEX_SMS1/2, 0) - IF(AND({col}$10>=2028, {col}$10<=2029, $C$7=1), CAPEX_MOF2/2, 0)", False),
        (32, "Свободный денежный поток (FCF, до налога)", "млн руб.", "={col}30+{col}31", True),
    ]

    for r_idx, lbl, unit, formula_tmpl, is_total in calc_rows_spec:
        if unit is None:
            ws_calc.merge_cells(start_row=r_idx, start_column=2, end_row=r_idx, end_column=col_tot)
            c = ws_calc.cell(row=r_idx, column=2, value=lbl)
            c.font = f_sec_hdr
            c.fill = fill_sec_hdr
        else:
            c_l = ws_calc.cell(row=r_idx, column=2, value=lbl)
            c_l.font = f_total if is_total else f_formula
            c_l.border = border_total if is_total else border_data
            if is_total:
                c_l.fill = fill_total

            c_u = ws_calc.cell(row=r_idx, column=3, value=unit)
            c_u.font = f_note
            c_u.alignment = Alignment(horizontal="center")
            c_u.border = border_total if is_total else border_data

            for idx in range(n_years):
                col_idx = 4 + idx
                col_ltr = get_column_letter(col_idx)
                cell = ws_calc.cell(row=r_idx, column=col_idx, value=formula_tmpl.format(col=col_ltr))
                cell.font = f_total if is_total else f_formula
                cell.border = border_total if is_total else border_data
                if is_total:
                    cell.fill = fill_total
                cell.number_format = fmt_pct if unit == "%" else fmt_mln

            # Итоговая колонка LOM (сумма для объемов/денег, среднее для %)
            start_l = get_column_letter(4)
            end_l = get_column_letter(4 + n_years - 1)
            c_t = ws_calc.cell(row=r_idx, column=col_tot)
            if unit == "%":
                c_t.value = f"=AVERAGE({start_l}{r_idx}:{end_l}{r_idx})"
                c_t.number_format = fmt_pct
            else:
                c_t.value = f"=SUM({start_l}{r_idx}:{end_l}{r_idx})"
                c_t.number_format = fmt_mln
            c_t.font = f_total
            c_t.fill = fill_total
            c_t.border = border_total

    # Итоговый KPI-блок внизу листа Scenario_Engine (NPV и IRR)
    ws_calc["B34"] = "NPV проекта (по ставке WACC), млн руб."
    ws_calc["B34"].font = f_total
    ws_calc["B34"].fill = fill_accent
    ws_calc["D34"] = f"=NPV(WACC_RATE, D32:{get_column_letter(4 + n_years - 1)}32)"
    ws_calc["D34"].font = f_total
    ws_calc["D34"].fill = fill_accent
    ws_calc["D34"].number_format = fmt_mln
    ws_calc["D34"].border = border_total

    # =========================================================================
    # ЛИСТ 4: COMPARISON_SUMMARY (СВОДНОЕ СРАВНЕНИЕ 9 СЦЕНАРИЕВ И BRIDGE)
    # =========================================================================
    ws_comp["B2"] = "СВОДНОЕ СРАВНЕНИЕ СЦЕНАРИЕВ (0.0 – 4.0) И ПОШАГОВЫЙ ПРИРОСТ ЭФФЕКТА"
    ws_comp["B2"].font = f_title

    comp_headers = [
        "Сценарий", "Описание конфигурации", "NPV, млн руб.",
        "Δ NPV к Сц. 0.0", "Δ NPV к предыдущему", "EBITDA LOM, млн руб.",
        "CAPEX LOM, млн руб.", "Выпуск ЖРК LOM, млн т", "Выпуск АПК LOM, млн т"
    ]
    for idx, h in enumerate(comp_headers, start=2):
        c = ws_comp.cell(row=4, column=idx, value=h)
        c.font = f_tbl_hdr
        c.fill = fill_tbl_hdr
        c.border = border_data

    scen_descriptions = [
        ("0.0", "База: Карьер 400 м, МОФ-1 22 млн т, без СМС", None),
        ("1.0", "Углубление: Карьер 600 м, МОФ-1 22 млн т, без СМС", 5),
        ("2.0", "Расширение: Карьер 600 м, МОФ-1 25 млн т, без СМС", 6),
        ("2.1", "25 млн т + СМС только на бедной руде МОФ-1", 7),
        ("2.1.1", "25 млн т + СМС (бедная) + МОФ-2 с СМС (с 2030 г.)", 8),
        ("2.2", "25 млн т (без СМС на МОФ-1) + МОФ-2 с СМС (с 2030 г.)", 7),
        ("3.0", "22 млн т (Карьер 600 м) + СМС на всей руде МОФ-1", 6),
        ("3.1", "22 млн т + СМС на всей руде + МОФ-2 с СМС (с 2030 г.)", 11),
        ("4.0", "22 млн т (без СМС на МОФ-1) + МОФ-2 с СМС (с 2030 г.)", 6),
    ]

    for idx, (s_code, s_desc, prev_row) in enumerate(scen_descriptions):
        r_c = 5 + idx
        ws_comp.cell(row=r_c, column=2, value=s_code).font = f_total
        ws_comp.cell(row=r_c, column=3, value=s_desc).font = f_formula

        # Ячейки для заполнения через xlwings (синий шрифт для кэшируемых значений)
        for col_fill in (4, 7, 8, 9, 10):
            c_val = ws_comp.cell(row=r_c, column=col_fill, value=0.0)
            c_val.font = f_input
            c_val.number_format = fmt_mln

        # Живые формулы дельт (Сравнение с 0.0 и с логическим предыдущим сценарием)
        c_d0 = ws_comp.cell(row=r_c, column=5, value=f"=D{r_c}-$D$5")
        c_d0.font = f_formula
        c_d0.number_format = "+#,##0.0;-#,##0.0;0.0"

        c_dprev = ws_comp.cell(
            row=r_c,
            column=6,
            value=f"=D{r_c}-D{prev_row}" if prev_row else 0.0
        )
        c_dprev.font = f_total
        c_dprev.fill = fill_accent if prev_row else PatternFill(fill_type=None)
        c_dprev.number_format = "+#,##0.0;-#,##0.0;0.0"

        for col_b in range(2, 11):
            ws_comp.cell(row=r_c, column=col_b).border = border_data

    # Настройка ширины колонок
    for ws in [ws_in, ws_geo, ws_calc, ws_comp]:
        ws.column_dimensions["B"].width = 48
        ws.column_dimensions["C"].width = 14
        for col_i in range(4, 30):
            ws.column_dimensions[get_column_letter(col_i)].width = 13

    wb.save(filename)
    print(f"✅ Файл ФЭМ успешно создан: {filename}")


if __name__ == "__main__":
    create_lom_fem_mckinsey()