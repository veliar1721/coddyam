"""
Экспорт отчёта по технике в Excel (openpyxl).
"""
from datetime import datetime
from decimal import Decimal
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill, numbers
from openpyxl.utils import get_column_letter
from django.db.models import Sum

from repairs.models import (
    EquipmentNew, EquipmentColumn, EquipmentSubcategory,
    Organization, ReportEntry, EquipmentDayExtra, DailyReport,
)

MONTHS_RU = {
    1: 'января', 2: 'февраля', 3: 'марта', 4: 'апреля',
    5: 'мая', 6: 'июня', 7: 'июля', 8: 'августа',
    9: 'сентября', 10: 'октября', 11: 'ноября', 12: 'декабря',
}

THIN_BORDER = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin'),
)

HEADER_FONT = Font(name='Arial', size=8, bold=True)
DATA_FONT = Font(name='Arial', size=8)
TOTAL_FONT = Font(name='Arial', size=8, bold=True)
TOTAL_FILL = PatternFill(start_color='D9D9D9', end_color='D9D9D9', fill_type='solid')

# Цвета для колонок техники (полный столбец)
EQ_COLORS = {
    'П/М': PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid'),
    'Керхер': PatternFill(start_color='DCE6F1', end_color='DCE6F1', fill_type='solid'),
    'Илосос': PatternFill(start_color='FCE4D6', end_color='FCE4D6', fill_type='solid'),
    'Скандия': PatternFill(start_color='E4DFEC', end_color='E4DFEC', fill_type='solid'),
    'ВПМ': PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid'),
    'Л/п+ПУМА': PatternFill(start_color='D5E8D4', end_color='D5E8D4', fill_type='solid'),
    'МТЗ': PatternFill(start_color='F8CECC', end_color='F8CECC', fill_type='solid'),
    'Погр.': PatternFill(start_color='DAE8FC', end_color='DAE8FC', fill_type='solid'),
    'Грейдер': PatternFill(start_color='E6D0DE', end_color='E6D0DE', fill_type='solid'),
    'КДМ': PatternFill(start_color='D5A6BD', end_color='D5A6BD', fill_type='solid'),
    'С/С': PatternFill(start_color='B6D7A8', end_color='B6D7A8', fill_type='solid'),
}

# Запасные цвета для новой/добавленной техники
FALLBACK_COLORS = [
    PatternFill(start_color='FDE9D9', end_color='FDE9D9', fill_type='solid'),
    PatternFill(start_color='E8E8E8', end_color='E8E8E8', fill_type='solid'),
    PatternFill(start_color='DDEBF7', end_color='DDEBF7', fill_type='solid'),
    PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid'),
    PatternFill(start_color='FCE4EC', end_color='FCE4EC', fill_type='solid'),
    PatternFill(start_color='FFF9C4', end_color='FFF9C4', fill_type='solid'),
    PatternFill(start_color='D7CCC8', end_color='D7CCC8', fill_type='solid'),
    PatternFill(start_color='C8E6C9', end_color='C8E6C9', fill_type='solid'),
]


def _get_eq_fill(eq_name, fallback_index=0):
    """Получить цвет для техники: точное совпадение или частичное, иначе запасной."""
    if eq_name in EQ_COLORS:
        return EQ_COLORS[eq_name]
    # Частичное совпадение (например, "ВПМ" → "ВПМ, МКМ, ВКМ, СВИППЕР")
    for key, fill in EQ_COLORS.items():
        if key in eq_name:
            return fill
    return FALLBACK_COLORS[fallback_index % len(FALLBACK_COLORS)]

CENTER_ALIGN = Alignment(horizontal='center', vertical='center', wrap_text=True)
LEFT_ALIGN = Alignment(horizontal='left', vertical='center')


def _apply_border_and_font(ws, row, col, font=DATA_FONT, align=CENTER_ALIGN, fill=None):
    cell = ws.cell(row=row, column=col)
    cell.border = THIN_BORDER
    cell.font = font
    cell.alignment = align
    if fill:
        cell.fill = fill
    return cell


def _format_date_ru(date_obj):
    return f"{date_obj.day} {MONTHS_RU[date_obj.month]} {date_obj.year} г."


def _get_entry(report, org, sub_row, equipment, equipment_column=None, subcategory=None, shift=None):
    """Получить значение ReportEntry."""
    entry = ReportEntry.objects.filter(
        report=report,
        organization=org,
        sub_row=sub_row,
        equipment=equipment,
        equipment_column=equipment_column,
        subcategory=subcategory,
        shift=shift,
    ).first()
    if entry and entry.value is not None:
        return entry.value
    return None


def _calc_accumulated(report, field_daily, field_accumulated):
    """Накопительно = ближайший предыдущий accumulated + сегодняшний daily."""
    prev_accum = 0
    for prev_rpt in DailyReport.objects.filter(date__lt=report.date).order_by('-date'):
        prev_ex = getattr(prev_rpt, 'extra', None)
        if prev_ex:
            prev_accum = getattr(prev_ex, field_accumulated, 0) or 0
            if prev_accum != 0:
                break
    today_val = getattr(report.extra, field_daily, 0) if hasattr(report, 'extra') and report.extra else 0
    return (prev_accum or 0) + (today_val or 0)


def build_report_xlsx(daily_report):
    """Построить workbook для отчёта по технике."""
    wb = Workbook()
    ws = wb.active
    ws.title = 'Отчёт по технике'

    # ==================== Собираем структуру колонок ====================
    # Только техника, у которой есть записи в отчёте
    eq_ids = ReportEntry.objects.filter(report=daily_report).values_list('equipment_id', flat=True).distinct()
    equipments = EquipmentNew.objects.filter(is_active=True, id__in=eq_ids).order_by('order')
    col = 3  # начинаем с колонки C
    equipment_layout = []

    for eq in equipments:
        if eq.equipment_type in ('standard', 'custom'):
            columns = list(eq.columns.order_by('order'))
            col_count = len(columns)
            equipment_layout.append({
                'equipment': eq,
                'type': eq.equipment_type,
                'col_start': col,
                'col_count': col_count,
                'columns': columns,
            })
            col += col_count
        else:  # sc_type
            subcats = list(eq.subcategories.order_by('order'))
            n = len(subcats)
            col_count = n * 2
            equipment_layout.append({
                'equipment': eq,
                'type': 'sc_type',
                'col_start': col,
                'col_count': col_count,
                'subcategories': subcats,
            })
            col += col_count

    # 2 колонки Итого
    итого_col1 = col
    итого_col2 = col + 1
    total_cols = итого_col2

    # ==================== Строка 1: заголовок ====================
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    title_cell = ws.cell(row=1, column=1, value=f'Отчёт по технике за {_format_date_ru(daily_report.date)}')
    title_cell.font = Font(name='Arial', size=12, bold=True)
    title_cell.alignment = Alignment(horizontal='center', vertical='center')

    # ==================== Строки 2–4: шапка техники ====================

    # A2:B4 — "Учр."
    ws.merge_cells('A2:B4')
    uch_cell = ws.cell(row=2, column=1, value='Учр.')
    uch_cell.font = HEADER_FONT
    uch_cell.alignment = CENTER_ALIGN
    uch_cell.border = THIN_BORDER

    eq_fallback_idx = 0
    eq_fallback_map = {}
    for layout in equipment_layout:
        eq = layout['equipment']
        cs = layout['col_start']
        cc = layout['col_count']

        # Цвет для колонок этой техники
        eq_color = _get_eq_fill(eq.name, fallback_index=eq_fallback_idx)
        eq_fallback_map[eq.id] = eq_fallback_idx

        if layout['type'] in ('standard', 'custom'):
            # Строки 2–3: название merged
            ws.merge_cells(start_row=2, start_column=cs, end_row=3, end_column=cs + cc - 1)
            name_cell = ws.cell(row=2, column=cs, value=eq.name)
            name_cell.font = HEADER_FONT
            name_cell.alignment = CENTER_ALIGN
            name_cell.border = THIN_BORDER
            if eq_color:
                name_cell.fill = eq_color

            # Строка 4: метки колонок
            for i, col_obj in enumerate(layout['columns']):
                cell = _apply_border_and_font(ws, 4, cs + i, font=HEADER_FONT, fill=eq_color)
                cell.value = col_obj.label

        else:  # sc_type
            subcats = layout['subcategories']
            n = len(subcats)

            # Строка 2: название merged на все 2N колонок
            ws.merge_cells(start_row=2, start_column=cs, end_row=2, end_column=cs + cc - 1)
            name_cell = ws.cell(row=2, column=cs, value=eq.name)
            name_cell.font = HEADER_FONT
            name_cell.alignment = CENTER_ALIGN
            name_cell.border = THIN_BORDER
            if eq_color:
                name_cell.fill = eq_color

            # Строка 3: подкатегории для смены 1, затем для смены 2
            for i, sub in enumerate(subcats):
                _apply_border_and_font(ws, 3, cs + i, font=HEADER_FONT, fill=eq_color).value = sub.name
                _apply_border_and_font(ws, 3, cs + n + i, font=HEADER_FONT, fill=eq_color).value = sub.name

            # Строка 4: '1 см.' merged на N, '2 см.' merged на N
            ws.merge_cells(start_row=4, start_column=cs, end_row=4, end_column=cs + n - 1)
            sm1 = ws.cell(row=4, column=cs, value='1 см.')
            sm1.font = HEADER_FONT
            sm1.alignment = CENTER_ALIGN
            sm1.border = THIN_BORDER
            if eq_color:
                sm1.fill = eq_color

            ws.merge_cells(start_row=4, start_column=cs + n, end_row=4, end_column=cs + cc - 1)
            sm2 = ws.cell(row=4, column=cs + n, value='2 см.')
            sm2.font = HEADER_FONT
            sm2.alignment = CENTER_ALIGN
            sm2.border = THIN_BORDER
            if eq_color:
                sm2.fill = eq_color

        eq_fallback_idx += 1

    # Колонки Итого
    ws.merge_cells(start_row=2, start_column=итого_col1, end_row=2, end_column=итого_col2)
    it_cell = ws.cell(row=2, column=итого_col1, value='Итого')
    it_cell.font = HEADER_FONT
    it_cell.alignment = CENTER_ALIGN
    it_cell.border = THIN_BORDER

    for c in [итого_col1, итого_col2]:
        _apply_border_and_font(ws, 3, c, font=HEADER_FONT)
    ws.cell(row=3, column=итого_col1, value='кол.')
    ws.cell(row=3, column=итого_col2, value='кол.')

    ws.cell(row=4, column=итого_col1, value='1 см.')
    ws.cell(row=4, column=итого_col2, value='2 см.')
    for c in [итого_col1, итого_col2]:
        cell = ws.cell(row=4, column=c)
        cell.font = HEADER_FONT
        cell.alignment = CENTER_ALIGN
        cell.border = THIN_BORDER

    # ==================== Определяем какие колонки считаются в Итого ====================
    # Только колонки со сменой 1 или 2, и только с count_in_total=True
    итого_shift1_cols = []
    итого_shift2_cols = []

    for layout in equipment_layout:
        if layout['type'] in ('standard', 'custom'):
            for i, col_obj in enumerate(layout['columns']):
                if col_obj.shift == 1 and getattr(col_obj, 'count_in_total', True):
                    итого_shift1_cols.append(layout['col_start'] + i)
                elif col_obj.shift == 2 and getattr(col_obj, 'count_in_total', True):
                    итого_shift2_cols.append(layout['col_start'] + i)
        else:
            subcats = layout['subcategories']
            n = len(subcats)
            for i, sub in enumerate(subcats):
                if getattr(sub, 'count_in_total', True):
                    итого_shift1_cols.append(layout['col_start'] + i)
                    итого_shift2_cols.append(layout['col_start'] + n + i)

    # ==================== Строки данных ====================
    # Только организации, у которых есть записи в отчёте (как в предпросмотре)
    org_ids = ReportEntry.objects.filter(report=daily_report).values_list('organization_id', flat=True).distinct()
    orgs = Organization.objects.filter(id__in=org_ids).order_by('row_num')

    data_row = 5
    first_data_row = 5

    for org in orgs:
        org_first_row = data_row
        if org.has_sub_rows:
            # Merge A across 3 rows
            ws.merge_cells(start_row=data_row, start_column=1, end_row=data_row + 2, end_column=1)
            org_cell = ws.cell(row=data_row, column=1, value=org.name)
            org_cell.font = DATA_FONT
            org_cell.alignment = LEFT_ALIGN
            org_cell.border = THIN_BORDER

            sub_rows = ['Ц', 'Ж', 'З']
            for i, sr in enumerate(sub_rows):
                r = data_row + i
                # Column B: sub_row label
                _apply_border_and_font(ws, r, 2, font=DATA_FONT).value = sr

                # Data columns
                _fill_org_row(ws, r, org, sr, equipment_layout, daily_report, итого_col1, итого_col2, итого_shift1_cols, итого_shift2_cols, eq_fallback_map)

            # Строка "Всего:" — сумма Ц+Ж+З для этой организации
            total_r = data_row + 3
            всего_fill = PatternFill(start_color='E2F018', end_color='E2F018', fill_type='solid')
            ws.merge_cells(start_row=total_r, start_column=1, end_row=total_r, end_column=2)
            v_cell = ws.cell(row=total_r, column=1, value='Всего:')
            v_cell.font = TOTAL_FONT
            v_cell.alignment = LEFT_ALIGN
            v_cell.border = THIN_BORDER
            v_cell.fill = всего_fill

            # SUM formulas for data columns (только Ц+Ж+З, не включая другие "Всего")
            for col_idx in range(3, итого_col2 + 1):
                col_letter = get_column_letter(col_idx)
                formula = f"=SUM({col_letter}{data_row}:{col_letter}{data_row + 2})"
                _apply_border_and_font(ws, total_r, col_idx, font=TOTAL_FONT, fill=всего_fill).value = formula

            data_row += 4
        else:
            # Merge A:B
            ws.merge_cells(start_row=data_row, start_column=1, end_row=data_row, end_column=2)
            org_cell = ws.cell(row=data_row, column=1, value=org.name)
            org_cell.font = DATA_FONT
            org_cell.alignment = LEFT_ALIGN
            org_cell.border = THIN_BORDER

            _fill_org_row(ws, data_row, org, '', equipment_layout, daily_report, итого_col1, итого_col2, итого_shift1_cols, итого_shift2_cols, eq_fallback_map)

            data_row += 1

    # ==================== Строка "Итого за день" ====================
    # Суммируем ТОЛЬКО строки организаций (не "Всего:" строки)
    # Это строки с first_data_row до data_row-1, пропуская "Всего:" строки
    # Проще: суммируем все строки org, а "Всего:" — это подытоги внутри org

    last_data_row = data_row - 1

    # Собираем номера строк "Всего:" чтобы исключить их
    всего_rows = set()
    for org in orgs:
        if org.has_sub_rows:
            # Всего row = org_first_row + 3
            pass  # handled by formula below

    ws.merge_cells(start_row=data_row, start_column=1, end_row=data_row, end_column=2)
    grand_cell = ws.cell(row=data_row, column=1, value='Итого за день')
    grand_cell.font = TOTAL_FONT
    grand_cell.fill = TOTAL_FILL
    grand_cell.alignment = LEFT_ALIGN
    grand_cell.border = THIN_BORDER

    # Итого за день: SUM всех данных, НО "Всего:" строки уже содержат SUM Ц+Ж+З,
    # поэтому если мы SUM от first_data до last_data, мы получим дублирование.
    # Решение: для org с has_sub_rows — суммируем только Ц,Ж,З строки (не "Всего:")
    # Для org без has_sub_rows — суммируем саму строку

    # Строим список строк для суммирования (только данные, не подытоги)
    sum_rows = []
    row_num = first_data_row
    for org in orgs:
        if org.has_sub_rows:
            sum_rows.extend([row_num, row_num + 1, row_num + 2])  # Ц, Ж, З
            row_num += 4  # +3 subrows + 1 Всего
        else:
            sum_rows.append(row_num)
            row_num += 1

    for col_idx in range(3, итого_col2 + 1):
        col_letter = get_column_letter(col_idx)
        # Формула: SUM только строк с данными (не "Всего:")
        parts = [f"{col_letter}{r}" for r in sum_rows]
        formula = f"=SUM({','.join(parts)})"
        _apply_border_and_font(ws, data_row, col_idx, font=TOTAL_FONT, fill=TOTAL_FILL).value = formula

    # ==================== Доп. данные ====================
    extra = getattr(daily_report, 'extra', None)

    extra_labels = [
        ('УРД', 'urd'),
        ('деж', 'dezh'),
        ('бул.', 'bul'),
        ('привл.тех.', 'privl_teh'),
        ('с/п', 'sp'),
        ('П/Р', 'pr'),
    ]

    # ==================== Строка "Всего техники" ====================
    всего_row = data_row + 1
    ws.merge_cells(start_row=всего_row, start_column=1, end_row=всего_row, end_column=2)
    vtech_cell = ws.cell(row=всего_row, column=1, value='Всего техники')
    vtech_cell.font = Font(name='Arial', size=8, bold=True)
    vtech_cell.alignment = LEFT_ALIGN
    vtech_cell.border = THIN_BORDER
    vtech_cell.fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')

    # Всего техники = Итого за день (1 см. + 2 см.) + доп. данные (УРД, деж и т.д.) + custom_cells
    am_letter = get_column_letter(итого_col1)
    an_letter = get_column_letter(итого_col2)

    # Суммируем УРД/деж/бул/привл.тех/с/п/П/Р + custom_cells
    extra_sum = 0
    if extra:
        for _, field in extra_labels:
            extra_sum += float(getattr(extra, field, 0) or 0)
        custom_cells_list = extra.custom_cells if extra.custom_cells else []
        for cell_data in custom_cells_list:
            if isinstance(cell_data, dict):
                extra_sum += float(cell_data.get('value', 0) or 0)

    total_cell = _apply_border_and_font(ws, всего_row, 3, font=Font(name='Arial', size=8, bold=True), fill=PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid'))
    total_cell.value = f"={am_letter}{data_row}+{an_letter}{data_row}+{extra_sum}"
    # Остальные колонки пустые
    for col_idx in range(4, итого_col2 + 1):
        _apply_border_and_font(ws, всего_row, col_idx, fill=PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid'))

    # ==================== Настройки листа ====================
    ws.freeze_panes = 'C5'

    # Ширина колонок
    ws.column_dimensions['A'].width = 22
    ws.column_dimensions['B'].width = 6
    for i in range(3, total_cols + 1):
        ws.column_dimensions[get_column_letter(i)].width = 10

    # ==================== Доп. данные ====================
    extra = getattr(daily_report, 'extra', None)
    extra_row = всего_row + 2  # one blank row after Всего техники

    if extra:
        for i, (label, field) in enumerate(extra_labels):
            r = extra_row + i
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
            lbl_cell = ws.cell(row=r, column=1, value=label)
            lbl_cell.font = Font(name='Arial', size=8, bold=True)
            lbl_cell.alignment = LEFT_ALIGN
            lbl_cell.border = THIN_BORDER
            val = getattr(extra, field, 0) or 0
            val_cell = _apply_border_and_font(ws, r, 3, font=DATA_FONT)
            val_cell.value = float(val)
            val_cell.number_format = '#,##0.00'

        # Дополнительная техника (custom_cells)
        custom_cells = extra.custom_cells if extra.custom_cells else []
        custom_start_row = extra_row + len(extra_labels)
        for i, cell_data in enumerate(custom_cells):
            if not isinstance(cell_data, dict):
                continue
            name = cell_data.get('name', '')
            value = cell_data.get('value', 0) or 0
            r = custom_start_row + i
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
            lbl_cell = ws.cell(row=r, column=1, value=name)
            lbl_cell.font = Font(name='Arial', size=8, bold=True)
            lbl_cell.alignment = LEFT_ALIGN
            lbl_cell.border = THIN_BORDER
            val_cell = _apply_border_and_font(ws, r, 3, font=DATA_FONT)
            val_cell.value = float(value)
            val_cell.number_format = '#,##0.00'

        # ==================== Накопительно (таблица) ====================
        accum_start = custom_start_row + len(custom_cells) + 2
        ws.merge_cells(start_row=accum_start, start_column=1, end_row=accum_start, end_column=4)
        accum_header = ws.cell(row=accum_start, column=1, value='Накопительно:')
        accum_header.font = Font(name='Arial', size=10, bold=True)

        headers = ['Показатель', 'За день', 'Ед.', 'Накопительно']
        for ci, h in enumerate(headers):
            _apply_border_and_font(ws, accum_start + 1, ci + 1, font=HEADER_FONT).value = h

        # Считаем накопительно
        musor_accum = _calc_accumulated(daily_report, 'musor_m3_daily', 'musor_m3_accumulated')
        remont_accum = _calc_accumulated(daily_report, 'remont_m2_daily', 'remont_m2_accumulated')
        reagent_accum = _calc_accumulated(daily_report, 'reagent_tn_daily', 'reagent_tn_accumulated')
        pgm_accum = _calc_accumulated(daily_report, 'pgm_tn_daily', 'pgm_tn_accumulated')
        sneg_accum = _calc_accumulated(daily_report, 'sneg_m3_daily', 'sneg_m3_accumulated')
        gruz_accum = _calc_accumulated(daily_report, 'gruz_tn_daily', 'gruz_tn_accumulated')

        accum_items = [
            ('Вывоз мусора', 'musor_m3_daily', musor_accum, 'м³'),
            ('Текущий ремонт', 'remont_m2_daily', remont_accum, 'м²'),
            ('Высыпано реагента', 'reagent_tn_daily', reagent_accum, 'тн'),
            ('Высыпано ПГМ', 'pgm_tn_daily', pgm_accum, 'тн'),
            ('Вывезено снега', 'sneg_m3_daily', sneg_accum, 'м³'),
            ('Вывезено грязи', 'gruz_tn_daily', gruz_accum, 'тн'),
        ]

        for i, (label, daily_field, accum_val, unit) in enumerate(accum_items):
            r = accum_start + 2 + i
            c1 = _apply_border_and_font(ws, r, 1, font=DATA_FONT)
            c1.value = label
            c1.alignment = LEFT_ALIGN
            c2 = _apply_border_and_font(ws, r, 2, font=DATA_FONT)
            c2.value = float(getattr(extra, daily_field, 0) or 0)
            c2.number_format = '#,##0.00'
            c3 = _apply_border_and_font(ws, r, 3, font=DATA_FONT)
            c3.value = unit
            c3.alignment = CENTER_ALIGN
            c4 = _apply_border_and_font(ws, r, 4, font=Font(name='Arial', size=8, bold=True))
            c4.value = float(accum_val)
            c4.number_format = '#,##0.00'

    return wb


def _fill_org_row(ws, row, org, sub_row, equipment_layout, report, итого_col1, итого_col2, итого_shift1_cols, итого_shift2_cols, eq_fallback_map=None):
    """Заполнить строку данными для организации."""
    if eq_fallback_map is None:
        eq_fallback_map = {}
    for layout in equipment_layout:
        eq = layout['equipment']
        cs = layout['col_start']
        eq_color = _get_eq_fill(eq.name, fallback_index=eq_fallback_map.get(eq.id, 0))

        if layout['type'] in ('standard', 'custom'):
            for i, col_obj in enumerate(layout['columns']):
                cell = _apply_border_and_font(ws, row, cs + i, fill=eq_color)
                val = _get_entry(report, org, sub_row, eq, equipment_column=col_obj, shift=col_obj.shift)
                if val is not None:
                    cell.value = float(val)
                    cell.number_format = '#,##0.00'
        else:  # sc_type
            subcats = layout['subcategories']
            n = len(subcats)
            for i, sub in enumerate(subcats):
                # Смена 1
                cell1 = _apply_border_and_font(ws, row, cs + i, fill=eq_color)
                val1 = _get_entry(report, org, sub_row, eq, subcategory=sub, shift=1)
                if val1 is not None:
                    cell1.value = float(val1)
                    cell1.number_format = '#,##0.00'

                # Смена 2
                cell2 = _apply_border_and_font(ws, row, cs + n + i, fill=eq_color)
                val2 = _get_entry(report, org, sub_row, eq, subcategory=sub, shift=2)
                if val2 is not None:
                    cell2.value = float(val2)
                    cell2.number_format = '#,##0.00'

    # Итого 1 см. — SUM of all shift=1 cells in this row
    if итого_shift1_cols:
        parts = [f"{get_column_letter(c)}{row}" for c in итого_shift1_cols]
        cell1 = _apply_border_and_font(ws, row, итого_col1, font=TOTAL_FONT)
        cell1.value = f"=SUM({','.join(parts)})"

    # Итого 2 см. — SUM of all shift=2 cells in this row
    if итого_shift2_cols:
        parts = [f"{get_column_letter(c)}{row}" for c in итого_shift2_cols]
        cell2 = _apply_border_and_font(ws, row, итого_col2, font=TOTAL_FONT)
        cell2.value = f"=SUM({','.join(parts)})"
