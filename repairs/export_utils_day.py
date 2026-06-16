"""
Экспорт ямочного ремонта в Excel — генерация с нуля, без шаблона.
"""
import openpyxl
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill, numbers
from openpyxl.utils import get_column_letter


# ==================== Стили ====================

THIN_BORDER = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin'),
)

HEADER_FONT = Font(name='Arial', size=10, bold=True)
TITLE_FONT = Font(name='Arial', size=14, bold=True)
BLOCK_FONT = Font(name='Arial', size=11, bold=True)
DATA_FONT = Font(name='Arial', size=10)
TOTAL_FONT = Font(name='Arial', size=10, bold=True)

HEADER_FILL = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
HEADER_FONT_WHITE = Font(name='Arial', size=10, bold=True, color='FFFFFF')

BLOCK_FILLS = {
    'cast_asphalt': PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid'),
    'recycler': PatternFill(start_color='FCE4D6', end_color='FCE4D6', fill_type='solid'),
    'hot_asphalt_contractor': PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid'),
    'cold_asphalt': PatternFill(start_color='DCE6F1', end_color='DCE6F1', fill_type='solid'),
    'hot_asphalt': PatternFill(start_color='E4DFEC', end_color='E4DFEC', fill_type='solid'),
    'bcm': PatternFill(start_color='D5E8D4', end_color='D5E8D4', fill_type='solid'),
    'seam_sealing': PatternFill(start_color='F8CECC', end_color='F8CECC', fill_type='solid'),
}

TOTAL_FILL = PatternFill(start_color='D9D9D9', end_color='D9D9D9', fill_type='solid')
GRAND_TOTAL_FILL = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')

CENTER_ALIGN = Alignment(horizontal='center', vertical='center', wrap_text=True)
LEFT_ALIGN = Alignment(horizontal='left', vertical='center', wrap_text=True)
RIGHT_ALIGN = Alignment(horizontal='right', vertical='center')


def _cell(ws, row, col, value=None, font=DATA_FONT, align=CENTER_ALIGN, border=THIN_BORDER, fill=None, number_format=None):
    c = ws.cell(row=row, column=col, value=value)
    c.font = font
    c.alignment = align
    c.border = border
    if fill:
        c.fill = fill
    if number_format:
        c.number_format = number_format
    return c


def export_day_to_excel_dynamic(date, data, day_total, template_path=None):
    """
    Генерирует красивыйый Excel-файл для ямочного ремонта с нуля.
    Шаблон игнорируется — всё строится динамически.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = date.strftime('%d.%m.%Y')

    # ==================== Заголовок ====================
    date_str = date.strftime('%d.%m.%Y')
    ws.merge_cells('A1:E1')
    _cell(ws, 1, 1, f'Ямочный ремонт — {date_str}', font=TITLE_FONT, align=Alignment(horizontal='center', vertical='center'), border=None)

    ws.merge_cells('A2:E2')
    contractor = day_total.contractor_name or 'подрядчик'
    _cell(ws, 2, 1, f'Выполнение текущего ремонта дорог в г. Новосибирске за {date_str}г.',
          font=Font(name='Arial', size=10, italic=True), align=Alignment(horizontal='center', vertical='center'), border=None)

    # ==================== Блоки работ ====================
    block_configs = [
        {'work_type': 'cast_asphalt', 'name': 'Литой асфальт', 'icon': '1'},
        {'work_type': 'recycler', 'name': 'Рециклер', 'icon': '2'},
        {'work_type': 'hot_asphalt_contractor', 'name': f'Горячий асфальт ({contractor})', 'icon': '3'},
        {'work_type': 'cold_asphalt', 'name': 'Холодный асфальт', 'icon': '4'},
        {'work_type': 'hot_asphalt', 'name': 'Горячий асфальт', 'icon': '5'},
        {'work_type': 'bcm', 'name': 'БЦМ', 'icon': '6'},
        {'work_type': 'seam_sealing', 'name': 'Заливка швов', 'icon': '7'},
    ]

    row = 4  # начинаем с 4-й строки

    grand_total_kv_m = 0
    grand_total_tons = 0

    for config in block_configs:
        wt_id = config['work_type']
        block_fill = BLOCK_FILLS.get(wt_id)

        # Собираем организации с данными для этого типа работ
        orgs_with_data = []
        for org_data in data:
            org = org_data['organization']
            for work in org_data['works']:
                if work['work_type'].id == wt_id:
                    d = work['data']
                    if d.kv_m or d.tons or d.streets:
                        orgs_with_data.append({
                            'name': org.name,
                            'kv_m': d.kv_m or 0,
                            'tons': d.tons or 0,
                            'streets': d.streets or '',
                            'has_tons': work['work_type'].has_tons,
                        })
                    break

        # Пропускаем пустые блоки
        if not orgs_with_data:
            continue

        block_total_kv = sum(o['kv_m'] for o in orgs_with_data)
        block_total_tons = sum(o['tons'] for o in orgs_with_data)
        if wt_id != 'seam_sealing':
            grand_total_kv_m += block_total_kv
        grand_total_tons += block_total_tons

        # Заголовок блока
        _cell(ws, row, 1, f"{config['icon']}. {config['name']}",
              font=BLOCK_FONT, align=LEFT_ALIGN, border=None, fill=block_fill)
        row += 1

        # Шапка таблицы
        if wt_id == 'seam_sealing':
            headers = ['Организация', 'п. м.', '', 'Объекты работ (улицы)']
        else:
            headers = ['Организация', 'кв. м.', 'тн.', 'Объекты работ (улицы)']
        for ci, h in enumerate(headers):
            _cell(ws, row, ci + 1, h, font=HEADER_FONT_WHITE, align=CENTER_ALIGN, fill=HEADER_FILL)
        row += 1

        # Данные организаций
        for org in orgs_with_data:
            _cell(ws, row, 1, org['name'], font=DATA_FONT, align=LEFT_ALIGN)
            _cell(ws, row, 2, float(org['kv_m']), font=DATA_FONT, align=RIGHT_ALIGN,
                  number_format='#,##0.00')
            if wt_id == 'seam_sealing':
                _cell(ws, row, 3, '—', font=DATA_FONT, align=CENTER_ALIGN)
            elif org['has_tons']:
                _cell(ws, row, 3, float(org['tons']), font=DATA_FONT, align=RIGHT_ALIGN,
                      number_format='#,##0.00')
            else:
                _cell(ws, row, 3, '—', font=DATA_FONT, align=CENTER_ALIGN)
            _cell(ws, row, 4, org['streets'], font=DATA_FONT, align=LEFT_ALIGN)
            row += 1

        # Итого по блоку
        _cell(ws, row, 1, 'ИТОГО:', font=TOTAL_FONT, align=LEFT_ALIGN, fill=TOTAL_FILL)
        _cell(ws, row, 2, float(block_total_kv), font=TOTAL_FONT, align=RIGHT_ALIGN,
              fill=TOTAL_FILL, number_format='#,##0.00')
        if wt_id == 'seam_sealing':
            _cell(ws, row, 3, '—', font=DATA_FONT, align=CENTER_ALIGN, fill=TOTAL_FILL)
        else:
            _cell(ws, row, 3, float(block_total_tons), font=TOTAL_FONT, align=RIGHT_ALIGN,
                  fill=TOTAL_FILL, number_format='#,##0.00')
        _cell(ws, row, 4, '', fill=TOTAL_FILL)
        row += 1  # пустая строка между блоками

    # ==================== Общие итоги ====================
    row += 1
    _cell(ws, row, 1, 'ОБЩИЕ ИТОГИ ЗА ДЕНЬ', font=Font(name='Arial', size=12, bold=True),
          align=Alignment(horizontal='center', vertical='center'), border=None, fill=GRAND_TOTAL_FILL)
    row += 1

    totals_items = [
        ('Всего кв. м.', f'{grand_total_kv_m:,.2f}'),
        ('Всего тонн', f'{grand_total_tons:,.2f}'),
        ('П.м. швов (за день)', f'{day_total.seam_pm_daily or 0:,.2f}'),
        ('Кв. м. накопительно', f'{day_total.grand_total_kv_m_accumulated or 0:,.2f}'),
        ('П.м. швов накопительно', f'{day_total.grand_total_pm_accumulated or 0:,.2f}'),
        ('Тонн накопительно', f'{day_total.grand_total_tons_accumulated or 0:,.2f}'),
    ]

    for label, val in totals_items:
        _cell(ws, row, 1, label, font=TOTAL_FONT, align=LEFT_ALIGN, border=None)
        _cell(ws, row, 2, val, font=TOTAL_FONT, align=RIGHT_ALIGN, border=None)
        row += 1

    # ==================== Накопительно по видам работ ====================
    row += 1
    _cell(ws, row, 1, 'Накопительно по видам работ', font=Font(name='Arial', size=12, bold=True),
          align=Alignment(horizontal='center', vertical='center'), border=None, fill=GRAND_TOTAL_FILL)
    row += 1

    _cell(ws, row, 1, 'Вид работ', font=HEADER_FONT_WHITE, align=CENTER_ALIGN, fill=HEADER_FILL)
    _cell(ws, row, 2, 'кв. м. (день)', font=HEADER_FONT_WHITE, align=CENTER_ALIGN, fill=HEADER_FILL)
    _cell(ws, row, 3, 'п.м. (день)', font=HEADER_FONT_WHITE, align=CENTER_ALIGN, fill=HEADER_FILL)
    _cell(ws, row, 4, 'тн. (день)', font=HEADER_FONT_WHITE, align=CENTER_ALIGN, fill=HEADER_FILL)
    _cell(ws, row, 5, 'кв. м. (накоп.)', font=HEADER_FONT_WHITE, align=CENTER_ALIGN, fill=HEADER_FILL)
    _cell(ws, row, 6, 'п.м. (накоп.)', font=HEADER_FONT_WHITE, align=CENTER_ALIGN, fill=HEADER_FILL)
    _cell(ws, row, 7, 'тн. (накоп.)', font=HEADER_FONT_WHITE, align=CENTER_ALIGN, fill=HEADER_FILL)
    row += 1

    accum_items = [
        ('Литой асфальт', day_total.cast_kv_m_daily, None, day_total.cast_tons_daily,
         day_total.cast_kv_m_accumulated, None, day_total.cast_tons_accumulated),
        ('Рециклер', day_total.recycler_kv_m_daily, None, day_total.recycler_tons_daily,
         day_total.recycler_kv_m_accumulated, None, day_total.recycler_tons_accumulated),
        ('Горячий асфальт (подрядчик)', day_total.hot_contractor_kv_m_daily, None, day_total.hot_contractor_tons_daily,
         day_total.hot_contractor_kv_m_accumulated, None, day_total.hot_contractor_tons_accumulated),
        ('Холодный асфальт', day_total.cold_kv_m_daily, None, day_total.cold_tons_daily,
         day_total.cold_kv_m_accumulated, None, day_total.cold_tons_accumulated),
        ('Горячий асфальт', day_total.hot_kv_m_daily, None, day_total.hot_tons_daily,
         day_total.hot_kv_m_accumulated, None, day_total.hot_tons_accumulated),
        ('БЦМ', day_total.bcm_kv_m_daily, None, day_total.bcm_tons_daily,
         day_total.bcm_kv_m_accumulated, None, day_total.bcm_tons_accumulated),
        ('Заливка швов', None, day_total.seam_pm_daily, None,
         None, day_total.seam_pm_accumulated, None),
    ]

    for name, daily_kv, daily_pm, daily_t, accum_kv, accum_pm, accum_t in accum_items:
        _cell(ws, row, 1, name, font=DATA_FONT, align=LEFT_ALIGN)
        if daily_kv is not None:
            _cell(ws, row, 2, float(daily_kv or 0), font=DATA_FONT, align=RIGHT_ALIGN, number_format='#,##0.00')
        else:
            _cell(ws, row, 2, '—', font=DATA_FONT, align=CENTER_ALIGN)
        if daily_pm is not None:
            _cell(ws, row, 3, float(daily_pm or 0), font=DATA_FONT, align=RIGHT_ALIGN, number_format='#,##0.00')
        else:
            _cell(ws, row, 3, '—', font=DATA_FONT, align=CENTER_ALIGN)
        if daily_t is not None:
            _cell(ws, row, 4, float(daily_t or 0), font=DATA_FONT, align=RIGHT_ALIGN, number_format='#,##0.00')
        else:
            _cell(ws, row, 4, '—', font=DATA_FONT, align=CENTER_ALIGN)
        if accum_kv is not None:
            _cell(ws, row, 5, float(accum_kv or 0), font=TOTAL_FONT, align=RIGHT_ALIGN, number_format='#,##0.00')
        else:
            _cell(ws, row, 5, '—', font=DATA_FONT, align=CENTER_ALIGN)
        if accum_pm is not None:
            _cell(ws, row, 6, float(accum_pm or 0), font=TOTAL_FONT, align=RIGHT_ALIGN, number_format='#,##0.00')
        else:
            _cell(ws, row, 6, '—', font=DATA_FONT, align=CENTER_ALIGN)
        if accum_t is not None:
            _cell(ws, row, 7, float(accum_t or 0), font=TOTAL_FONT, align=RIGHT_ALIGN, number_format='#,##0.00')
        else:
            _cell(ws, row, 7, '—', font=DATA_FONT, align=CENTER_ALIGN)
        row += 1

    # ==================== Настройки листа ====================
    ws.column_dimensions['A'].width = 35
    ws.column_dimensions['B'].width = 16
    ws.column_dimensions['C'].width = 14
    ws.column_dimensions['D'].width = 50
    ws.column_dimensions['E'].width = 18

    ws.freeze_panes = 'A3'

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output
