"""
Генерация отчёта за сезон.
"""
from datetime import datetime
from decimal import Decimal
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill, numbers
from openpyxl.utils import get_column_letter
from django.db.models import Sum

from repairs.models import (
    DailyData, DayTotal, WorkType, Organization,
    TechData, TechDayExtra,
    DailyReport, ReportEntry, EquipmentDayExtra,
    EquipmentNew, EquipmentColumn, EquipmentSubcategory,
)

MONTHS_RU = {
    1: 'января', 2: 'февраля', 3: 'марта', 4: 'апреля',
    5: 'мая', 6: 'июня', 7: 'июля', 8: 'августа',
    9: 'сентября', 10: 'октября', 11: 'ноября', 12: 'декабря',
}

THIN_BORDER = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin'),
)

HEADER_FONT = Font(name='Arial', size=10, bold=True)
SECTION_FONT = Font(name='Arial', size=11, bold=True, color='FFFFFF')
DATA_FONT = Font(name='Arial', size=10)
TOTAL_FONT = Font(name='Arial', size=10, bold=True)

HEADER_FILL = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
SECTION_FILL = PatternFill(start_color='2E75B6', end_color='2E75B6', fill_type='solid')
TOTAL_FILL = PatternFill(start_color='D9E2F3', end_color='D9E2F3', fill_type='solid')
GREEN_FILL = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
YELLOW_FILL = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')
ALT_ROW_FILL = PatternFill(start_color='D5EEF5', end_color='D5EEF5', fill_type='solid')


def _format_date_ru(date_obj):
    return f"{date_obj.day} {MONTHS_RU[date_obj.month]} {date_obj.year} г."


def _style_cell(ws, row, col, font=DATA_FONT, align=None, fill=None, alt=False):
    cell = ws.cell(row=row, column=col)
    cell.border = THIN_BORDER
    cell.font = font
    if align:
        cell.alignment = align
    if fill:
        cell.fill = fill
    elif alt:
        cell.fill = ALT_ROW_FILL
    return cell


CENTER_ALIGN = Alignment(horizontal='center', vertical='center', wrap_text=True)
LEFT_ALIGN = Alignment(horizontal='left', vertical='center')
RIGHT_ALIGN = Alignment(horizontal='right', vertical='center')


def generate_season_report_data(season):
    """Собрать все данные за сезон в структурированный dict."""
    data = {
        'season': season,
        'road_repair': {},
        'equipment': {},
    }

    # === Ямочный ремонт ===
    daily_data = DailyData.objects.filter(
        date__gte=season.start_date, date__lte=season.end_date
    )

    # Общие итоги
    totals = daily_data.aggregate(
        total_kv_m=Sum('kv_m'), total_tons=Sum('tons')
    )
    data['road_repair']['total_kv_m'] = totals['total_kv_m'] or 0
    data['road_repair']['total_tons'] = totals['total_tons'] or 0

    # По видам работ
    work_type_totals = []
    for wt in WorkType.objects.all().order_by('row_num'):
        wt_data = daily_data.filter(work_type=wt).aggregate(
            kv_m=Sum('kv_m'), tons=Sum('tons')
        )
        work_type_totals.append({
            'name': wt.name,
            'kv_m': wt_data['kv_m'] or 0,
            'tons': wt_data['tons'] or 0,
            'unit': 'кв.м' if wt.unit_type == 'kvm' else 'п.м',
        })
    data['road_repair']['work_types'] = work_type_totals

    # По организациям
    org_totals = []
    for org in Organization.objects.filter(
        id__in=daily_data.values_list('organization_id', flat=True).distinct()
    ).order_by('row_num'):
        org_data = daily_data.filter(organization=org).aggregate(
            kv_m=Sum('kv_m'), tons=Sum('tons')
        )
        org_totals.append({
            'name': org.name,
            'short_name': org.short_name,
            'kv_m': org_data['kv_m'] or 0,
            'tons': org_data['tons'] or 0,
        })
    data['road_repair']['organizations'] = org_totals

    # Количество дней с данными
    days_with_data = daily_data.values('date').distinct().count()
    data['road_repair']['days_count'] = days_with_data

    # Подрядчик
    try:
        day_totals = DayTotal.objects.filter(
            date__gte=season.start_date, date__lte=season.end_date
        )
        contractor_names = day_totals.exclude(contractor_name='').values_list(
            'contractor_name', flat=True
        ).distinct()
        data['road_repair']['contractors'] = list(contractor_names)
    except Exception:
        data['road_repair']['contractors'] = []

    # === Техника (старая система) ===
    tech_data = TechData.objects.filter(
        date__gte=season.start_date, date__lte=season.end_date
    )
    tech_extra = TechDayExtra.objects.filter(
        date__gte=season.start_date, date__lte=season.end_date
    )

    equipment_totals = []
    # Суммируем основные поля техники
    tech_fields = [
        'pm_1sm', 'pm_2sm', 'kerher_1sm', 'kerher_2sm',
        'ilosos_1sm', 'ilosos_2sm', 'skandia_1sm', 'skandia_2sm',
        'vpm_mkm_vkm_svipper_1sm', 'vpm_mkm_vkm_svipper_2sm',
        'lp_puma_1sm', 'lp_puma_2sm',
        'mtz_1sm', 'mtz_2sm', 'pogruz_1sm', 'pogruz_2sm',
        'greider_1sm', 'greider_2sm', 'kdm_1sm', 'kdm_2sm',
    ]
    tech_sums = {}
    for field in tech_fields:
        tech_sums[field] = tech_data.aggregate(s=Sum(field))['s'] or 0

    data['equipment']['tech_fields'] = tech_sums

    # Доп. поля
    extra_sums = {}
    for field in ['urd', 'dezh', 'bul', 'privl_teh', 'sp', 'pr']:
        extra_sums[field] = tech_extra.aggregate(s=Sum(field))['s'] or 0
    # Накопительно — берём последнее значение
    last_extra = tech_extra.order_by('-date').first()
    if last_extra:
        for field in ['musor_m3_accumulated', 'remont_m2_accumulated',
                       'reagent_tn_accumulated', 'pgm_tn_accumulated',
                       'sneg_m3_accumulated', 'gruz_tn_accumulated']:
            extra_sums[field] = getattr(last_extra, field, 0) or 0
    else:
        for field in ['musor_m3_accumulated', 'remont_m2_accumulated',
                       'reagent_tn_accumulated', 'pgm_tn_accumulated',
                       'sneg_m3_accumulated', 'gruz_tn_accumulated']:
            extra_sums[field] = 0

    data['equipment']['extra'] = extra_sums

    # === Техника (новая система) ===
    reports = DailyReport.objects.filter(
        date__gte=season.start_date, date__lte=season.end_date
    )
    report_ids = list(reports.values_list('id', flat=True))

    if report_ids:
        entries = ReportEntry.objects.filter(report_id__in=report_ids)
        new_equip_totals = []
        for eq_item in EquipmentNew.objects.filter(is_active=True).order_by('order'):
            eq_entries = entries.filter(equipment=eq_item)

            # Собираем информацию о колонках
            columns_info = []
            shift_total = 0
            for col in eq_item.columns.all().order_by('order'):
                col_val = eq_entries.filter(equipment_column=col).aggregate(s=Sum('value'))['s'] or 0
                col_val = float(col_val)
                if col.shift in (1, 2):
                    shift_total += col_val
                columns_info.append({
                    'label': col.label,
                    'shift': col.shift,
                    'value': col_val,
                })

            new_equip_totals.append({
                'name': eq_item.name,
                'type': eq_item.equipment_type,
                'total': shift_total,
                'columns': columns_info,
            })
        data['equipment']['new_equipment'] = new_equip_totals

        # Доп. поля новой системы
        new_extra = EquipmentDayExtra.objects.filter(report_id__in=report_ids)
        new_extra_sums = {}
        for field in ['urd', 'dezh', 'bul', 'privl_teh', 'sp', 'pr',
                       'musor_m3_daily', 'sneg_m3_daily', 'gruz_tn_daily',
                       'remont_m2_daily', 'reagent_tn_daily', 'pgm_tn_daily']:
            new_extra_sums[field] = new_extra.aggregate(s=Sum(field))['s'] or 0
        # Накопительно — последнее
        last_new_extra = new_extra.order_by('-report__date').first()
        if last_new_extra:
            for field in ['musor_m3_accumulated', 'remont_m2_accumulated',
                           'reagent_tn_accumulated', 'pgm_tn_accumulated',
                           'sneg_m3_accumulated', 'gruz_tn_accumulated']:
                new_extra_sums[field] = getattr(last_new_extra, field, 0) or 0
        else:
            for field in ['musor_m3_accumulated', 'remont_m2_accumulated',
                           'reagent_tn_accumulated', 'pgm_tn_accumulated',
                           'sneg_m3_accumulated', 'gruz_tn_accumulated']:
                new_extra_sums[field] = 0
        data['equipment']['new_extra'] = new_extra_sums
    else:
        data['equipment']['new_equipment'] = []
        data['equipment']['new_extra'] = {}

    return data


def export_season_report_xlsx(season):
    """Создать Excel-отчёт за сезон."""
    report_data = generate_season_report_data(season)
    wb = Workbook()

    # ==================== Лист 1: Ямочный ремонт ====================
    ws = wb.active
    ws.title = 'Ямочный ремонт'

    row = 1
    # Заголовок
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    title_cell = ws.cell(row=row, column=1, value=f'Отчёт за сезон: {season.name}')
    title_cell.font = Font(name='Arial', size=14, bold=True)
    title_cell.alignment = Alignment(horizontal='center')

    row = 2
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    date_cell = ws.cell(row=row, column=1,
                        value=f'Период: {_format_date_ru(season.start_date)} — {_format_date_ru(season.end_date)}')
    date_cell.font = Font(name='Arial', size=11)
    date_cell.alignment = Alignment(horizontal='center')

    if season.is_closed and season.closed_at:
        row = 3
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
        closed_cell = ws.cell(row=row, column=1,
                              value=f'Сезон закрыт: {season.closed_at.strftime("%d.%m.%Y %H:%M")}')
        closed_cell.font = Font(name='Arial', size=10, italic=True, color='808080')
        closed_cell.alignment = Alignment(horizontal='center')

    row += 2

    # Сводка
    rr = report_data['road_repair']
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    sec_cell = ws.cell(row=row, column=1, value='Сводка')
    sec_cell.font = SECTION_FONT
    sec_cell.alignment = CENTER_ALIGN
    sec_cell.fill = SECTION_FILL
    for c in range(2, 6):
        _style_cell(ws, row, c, fill=SECTION_FILL)

    row += 1
    summary_items = [
        ('Всего кв.м', rr['total_kv_m']),
        ('Всего тонн', rr['total_tons']),
        ('Дней с данными', rr['days_count']),
    ]
    for label, val in summary_items:
        _style_cell(ws, row, 1, font=TOTAL_FONT, align=LEFT_ALIGN, fill=TOTAL_FILL).value = label
        _style_cell(ws, row, 2, font=TOTAL_FONT, align=RIGHT_ALIGN, fill=TOTAL_FILL).value = float(val) if val else 0
        ws.cell(row=row, column=2).number_format = '#,##0.00'
        row += 1

    row += 1

    # По видам работ
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    sec_cell = ws.cell(row=row, column=1, value='По видам работ')
    sec_cell.font = SECTION_FONT
    sec_cell.alignment = CENTER_ALIGN
    sec_cell.fill = SECTION_FILL
    for c in range(2, 5):
        _style_cell(ws, row, c, fill=SECTION_FILL)

    row += 1
    for ci, h in enumerate(['Вид работ', 'Площадь/длина', 'Тонны', 'Ед.']):
        _style_cell(ws, row, ci + 1, font=HEADER_FONT, align=CENTER_ALIGN, fill=HEADER_FILL).value = h

    row += 1
    data_row = 0
    for wt in rr['work_types']:
        alt = data_row % 2 == 1
        _style_cell(ws, row, 1, align=LEFT_ALIGN, alt=alt).value = wt['name']
        _style_cell(ws, row, 2, align=RIGHT_ALIGN, alt=alt).value = float(wt['kv_m']) if wt['kv_m'] else 0
        ws.cell(row=row, column=2).number_format = '#,##0.00'
        _style_cell(ws, row, 3, align=RIGHT_ALIGN, alt=alt).value = float(wt['tons']) if wt['tons'] else 0
        ws.cell(row=row, column=3).number_format = '#,##0.00'
        _style_cell(ws, row, 4, align=CENTER_ALIGN, alt=alt).value = wt['unit']
        row += 1
        data_row += 1

    row += 1

    # По организациям
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    sec_cell = ws.cell(row=row, column=1, value='По организациям')
    sec_cell.font = SECTION_FONT
    sec_cell.alignment = CENTER_ALIGN
    sec_cell.fill = SECTION_FILL
    for c in range(2, 5):
        _style_cell(ws, row, c, fill=SECTION_FILL)

    row += 1
    data_row = 0
    for ci, h in enumerate(['Организация', 'Площадь/длина', 'Тонны']):
        _style_cell(ws, row, ci + 1, font=HEADER_FONT, align=CENTER_ALIGN, fill=HEADER_FILL).value = h

    row += 1
    for org in rr['organizations']:
        alt = data_row % 2 == 1
        _style_cell(ws, row, 1, align=LEFT_ALIGN, alt=alt).value = org['name']
        _style_cell(ws, row, 2, align=RIGHT_ALIGN, alt=alt).value = float(org['kv_m']) if org['kv_m'] else 0
        ws.cell(row=row, column=2).number_format = '#,##0.00'
        _style_cell(ws, row, 3, align=RIGHT_ALIGN, alt=alt).value = float(org['tons']) if org['tons'] else 0
        ws.cell(row=row, column=3).number_format = '#,##0.00'
        row += 1
        data_row += 1

    # Подрядчики
    if rr.get('contractors'):
        row += 1
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
        _style_cell(ws, row, 1, font=SECTION_FONT, align=CENTER_ALIGN, fill=SECTION_FILL).value = 'Подрядчик'
        for c in range(2, 5):
            _style_cell(ws, row, c, fill=SECTION_FILL)
        row += 1
        for cn in rr['contractors']:
            _style_cell(ws, row, 1, align=LEFT_ALIGN).value = cn
            row += 1

    # ==================== Лист 2: Техника ====================
    ws2 = wb.create_sheet('Техника')

    row = 1
    ws2.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    title_cell = ws2.cell(row=row, column=1, value=f'Техника за сезон: {season.name}')
    title_cell.font = Font(name='Arial', size=14, bold=True)
    title_cell.alignment = Alignment(horizontal='center')

    row = 2
    ws2.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    date_cell = ws2.cell(row=row, column=1,
                         value=f'Период: {_format_date_ru(season.start_date)} — {_format_date_ru(season.end_date)}')
    date_cell.font = Font(name='Arial', size=11)
    date_cell.alignment = Alignment(horizontal='center')

    row += 2
    eq = report_data['equipment']

    # === Техника ===
    ws2.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    sec_cell = ws2.cell(row=row, column=1, value='Техника')
    sec_cell.font = SECTION_FONT
    sec_cell.alignment = CENTER_ALIGN
    sec_cell.fill = SECTION_FILL
    for c in range(2, 6):
        _style_cell(ws2, row, c, fill=SECTION_FILL)

    row += 1
    for ci, h in enumerate(['Техника', '1 смена', '2 смена', 'Итого']):
        _style_cell(ws2, row, ci + 1, font=HEADER_FONT, align=CENTER_ALIGN, fill=HEADER_FILL).value = h

    row += 1

    # Счётчик строк для чередования цветов
    data_row = 0

    # Вся техника из единой системы
    new_eq = eq.get('new_equipment', [])
    for item in new_eq:
        alt = data_row % 2 == 1
        # Суммируем по сменам из колонок
        sm1 = sum(c['value'] for c in item['columns'] if c['shift'] == 1)
        sm2 = sum(c['value'] for c in item['columns'] if c['shift'] == 2)
        _style_cell(ws2, row, 1, align=LEFT_ALIGN, alt=alt).value = item['name']
        _style_cell(ws2, row, 2, align=RIGHT_ALIGN, alt=alt).value = sm1
        ws2.cell(row=row, column=2).number_format = '#,##0.00'
        _style_cell(ws2, row, 3, align=RIGHT_ALIGN, alt=alt).value = sm2
        ws2.cell(row=row, column=3).number_format = '#,##0.00'
        _style_cell(ws2, row, 4, align=RIGHT_ALIGN, font=TOTAL_FONT, alt=alt).value = item['total']
        ws2.cell(row=row, column=4).number_format = '#,##0.00'
        row += 1
        data_row += 1

    row += 1

    # Дополнительные данные
    extra = eq.get('extra', {})
    new_extra = eq.get('new_extra', {})
    extra_labels = [
        ('УРД', 'urd'), ('Дежурные', 'dezh'), ('Бульдозер', 'bul'),
        ('Привл. техника', 'privl_teh'), ('С/П', 'sp'), ('П/Р', 'pr'),
    ]
    accum_items = [
        ('Вывоз мусора', 'musor_m3_accumulated', 'м³'),
        ('Текущий ремонт', 'remont_m2_accumulated', 'м²'),
        ('Высыпано реагента', 'reagent_tn_accumulated', 'тн'),
        ('Высыпано ПГМ', 'pgm_tn_accumulated', 'тн'),
        ('Вывезено снега', 'sneg_m3_accumulated', 'м³'),
        ('Вывезено грязи', 'gruz_tn_accumulated', 'тн'),
    ]
    daily_items = [
        ('Вывоз мусора (день)', 'musor_m3_daily', 'м³'),
        ('Текущий ремонт (день)', 'remont_m2_daily', 'м²'),
        ('Реагент (день)', 'reagent_tn_daily', 'тн'),
        ('ПГМ (день)', 'pgm_tn_daily', 'тн'),
        ('Снег (день)', 'sneg_m3_daily', 'м³'),
        ('Грязь (день)', 'gruz_tn_daily', 'тн'),
    ]

    # Объединяем доп. данные из обеих систем
    has_extra = any(extra.get(f, 0) for _, f in extra_labels) or any(new_extra.get(f, 0) for _, f in extra_labels)
    has_accum = any(extra.get(f, 0) for _, f, _ in accum_items)
    has_daily = any(new_extra.get(f, 0) for _, f, _ in daily_items)

    if has_extra:
        ws2.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
        sec_cell = ws2.cell(row=row, column=1, value='Дополнительные данные')
        sec_cell.font = SECTION_FONT
        sec_cell.alignment = CENTER_ALIGN
        sec_cell.fill = SECTION_FILL
        for c in range(2, 5):
            _style_cell(ws2, row, c, fill=SECTION_FILL)

        row += 1
        for ci, h in enumerate(['Показатель', 'Значение']):
            _style_cell(ws2, row, ci + 1, font=HEADER_FONT, align=CENTER_ALIGN, fill=HEADER_FILL).value = h

        row += 1
        for label, field in extra_labels:
            val = (extra.get(field, 0) or 0) + (new_extra.get(field, 0) or 0)
            if val:
                alt = data_row % 2 == 1
                _style_cell(ws2, row, 1, align=LEFT_ALIGN, alt=alt).value = label
                _style_cell(ws2, row, 2, align=RIGHT_ALIGN, alt=alt).value = float(val)
                ws2.cell(row=row, column=2).number_format = '#,##0.00'
                row += 1
                data_row += 1

    if has_daily:
        row += 1
        ws2.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
        sec_cell = ws2.cell(row=row, column=1, value='Среднесуточные')
        sec_cell.font = SECTION_FONT
        sec_cell.alignment = CENTER_ALIGN
        sec_cell.fill = SECTION_FILL
        for c in range(2, 5):
            _style_cell(ws2, row, c, fill=SECTION_FILL)

        row += 1
        for ci, h in enumerate(['Показатель', 'За сезон', 'Ед.']):
            _style_cell(ws2, row, ci + 1, font=HEADER_FONT, align=CENTER_ALIGN, fill=HEADER_FILL).value = h

        row += 1
        for label, field, unit in daily_items:
            val = new_extra.get(field, 0) or 0
            if val:
                alt = data_row % 2 == 1
                _style_cell(ws2, row, 1, align=LEFT_ALIGN, alt=alt).value = label
                _style_cell(ws2, row, 2, align=RIGHT_ALIGN, alt=alt).value = float(val)
                ws2.cell(row=row, column=2).number_format = '#,##0.00'
                _style_cell(ws2, row, 3, align=CENTER_ALIGN, alt=alt).value = unit
                row += 1
                data_row += 1

    if has_accum:
        row += 1
        ws2.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
        sec_cell = ws2.cell(row=row, column=1, value='Накопительно (конец сезона)')
        sec_cell.font = SECTION_FONT
        sec_cell.alignment = CENTER_ALIGN
        sec_cell.fill = SECTION_FILL
        for c in range(2, 5):
            _style_cell(ws2, row, c, fill=SECTION_FILL)

        row += 1
        for ci, h in enumerate(['Показатель', 'Значение', 'Ед.']):
            _style_cell(ws2, row, ci + 1, font=HEADER_FONT, align=CENTER_ALIGN, fill=HEADER_FILL).value = h

        row += 1
        for label, field, unit in accum_items:
            val = extra.get(field, 0) or 0
            alt = data_row % 2 == 1
            _style_cell(ws2, row, 1, align=LEFT_ALIGN, alt=alt).value = label
            _style_cell(ws2, row, 2, align=RIGHT_ALIGN, alt=alt).value = float(val)
            ws2.cell(row=row, column=2).number_format = '#,##0.00'
            _style_cell(ws2, row, 3, align=CENTER_ALIGN, alt=alt).value = unit
            row += 1

    # Настройки ширины колонок
    ws.column_dimensions['A'].width = 35
    ws.column_dimensions['B'].width = 22
    ws.column_dimensions['C'].width = 16
    ws.column_dimensions['D'].width = 12
    ws.column_dimensions['E'].width = 15

    ws2.column_dimensions['A'].width = 35
    ws2.column_dimensions['B'].width = 18
    ws2.column_dimensions['C'].width = 18
    ws2.column_dimensions['D'].width = 18
    ws2.column_dimensions['E'].width = 12

    return wb
