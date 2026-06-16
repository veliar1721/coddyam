"""
Утилиты для экспорта данных в Excel.
"""
import openpyxl
from io import BytesIO
import os
from openpyxl.cell.cell import TYPE_NUMERIC


def get_template_path(filename):
    """Получить путь к шаблону xlsx"""
    base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    template_path = os.path.join(base_dir, '..', filename)
    if os.path.exists(template_path):
        return template_path
    return None


def copy_cell_style(src_cell, dst_cell):
    """Копировать стиль ячейки"""
    if src_cell.has_style:
        dst_cell.font = src_cell.font.copy()
        dst_cell.border = src_cell.border.copy()
        dst_cell.fill = src_cell.fill.copy()
        dst_cell.number_format = src_cell.number_format
        dst_cell.protection = src_cell.protection.copy()
        dst_cell.alignment = src_cell.alignment.copy()


def export_tech_to_excel(date, tech_data, totals, extra, accumulated):
    """Экспорт отчёта по технике в Excel с использованием шаблона"""
    template_path = get_template_path('Техника.xlsx')
    
    if template_path and os.path.exists(template_path):
        wb = openpyxl.load_workbook(template_path)
    else:
        wb = openpyxl.Workbook()
    
    ws = wb.active
    ws.title = "тех."
    
    # Дата в заголовке
    date_str = date.strftime('%d %B %Y г.')
    ws['A1'] = date_str
    
    # Маппинг полей на колонки
    field_columns = {
        'pm_1sm': 3, 'pm_2sm': 4,
        'kerher_1sm': 5, 'kerher_2sm': 6,
        'ilosos_1sm': 7, 'ilosos_2sm': 8,
        'skandia_1sm': 9, 'skandia_tn_1': 10, 'skandia_2sm': 11, 'skandia_tn_2': 12,
        'vpm_1sm': 13, 'vpm_tn': 14, 'vpm_2sm': 15, 'vpm_tn_2': 16,
        'lp_puma_1sm': 17, 'lp_puma_tn_1': 18, 'lp_puma_2sm': 19, 'lp_puma_tn_2': 20,
        'mtz_1sm': 21, 'mtz_2sm': 22,
        'pogruz_1sm': 23, 'pogruz_2sm': 24,
        'greider_1sm': 25, 'greider_2sm': 26,
        'kdm_1sm': 27, 'kdm_2sm': 28,
        'ss1_kol': 29, 'ss1_priv': 30, 'ss1_m3': 31, 'ss1_m3_sneg': 32, 'ss1_tn': 33,
        'ss2_kol': 34, 'ss2_priv': 35, 'ss2_m3': 36, 'ss2_m3_sneg': 37, 'ss2_tn': 38,
    }
    
    # Поля для суммирования значений по сменам (все поля _1sm и _2sm)
    sum_fields_1sm = ['pm_1sm', 'kerher_1sm', 'ilosos_1sm', 'skandia_1sm', 
                      'vpm_1sm', 'lp_puma_1sm', 'mtz_1sm', 'pogruz_1sm', 
                      'greider_1sm', 'kdm_1sm', 'ss1_kol']
    sum_fields_2sm = ['pm_2sm', 'kerher_2sm', 'ilosos_2sm', 'skandia_2sm', 
                      'vpm_2sm', 'lp_puma_2sm', 'mtz_2sm', 'pogruz_2sm', 
                      'greider_2sm', 'kdm_2sm', 'ss2_kol']
    
    # Суммы по колонкам для итогов
    col_sums = {col: 0 for col in field_columns.values()}
    
    # Суммы значений по сменам для колонок ИТОГО (AM и AN)
    total_sum_1sm = 0
    total_sum_2sm = 0
    
    # Заполняем данные организаций
    for org in tech_data.get('orgs', []):
        org_id = org.get('org_id', '')
        
        if org.get('has_districts'):
            # ДЭУ №1 - разбивка по районам (строки 5-7)
            district_rows = {'Ц': 5, 'Ж': 6, 'З': 7}
            for district, row in district_rows.items():
                d = org['districts'].get(district, {})
                ws.cell(row=row, column=2, value=district)
                
                # Суммы по сменам для этого района
                sum_1sm = 0
                sum_2sm = 0
                
                for field, col in field_columns.items():
                    val = d.get(field, 0) or 0
                    if val:
                        ws.cell(row=row, column=col, value=float(val))
                        col_sums[col] += float(val)
                        # Суммируем значения по сменам
                        if field in sum_fields_1sm:
                            sum_1sm += float(val)
                        elif field in sum_fields_2sm:
                            sum_2sm += float(val)
                    else:
                        ws.cell(row=row, column=col, value=None)
                
                # Записываем суммы в колонки AM (39) и AN (40)
                if sum_1sm > 0:
                    ws.cell(row=row, column=39, value=sum_1sm)
                    total_sum_1sm += sum_1sm
                if sum_2sm > 0:
                    ws.cell(row=row, column=40, value=sum_2sm)
                    total_sum_2sm += sum_2sm
        else:
            # Остальные организации
            row_mapping = {
                'deu3': 9, 'deu4': 10, 'deu5': 11, 'deu6': 12,
                'dzerzhinka': 13, 'oktyabrskoe': 14, 'deu_sovet': 15,
                'gormost': 16, 'platnye': 17
            }
            row = row_mapping.get(org_id)
            if row:
                d = org.get('data', {})
                
                # Суммы по сменам для этой организации
                sum_1sm = 0
                sum_2sm = 0
                
                for field, col in field_columns.items():
                    val = d.get(field, 0) or 0
                    if val:
                        ws.cell(row=row, column=col, value=float(val))
                        col_sums[col] += float(val)
                        # Суммируем значения по сменам
                        if field in sum_fields_1sm:
                            sum_1sm += float(val)
                        elif field in sum_fields_2sm:
                            sum_2sm += float(val)
                    else:
                        ws.cell(row=row, column=col, value=None)
                
                # Записываем суммы в колонки AM (39) и AN (40)
                if sum_1sm > 0:
                    ws.cell(row=row, column=39, value=sum_1sm)
                    total_sum_1sm += sum_1sm
                if sum_2sm > 0:
                    ws.cell(row=row, column=40, value=sum_2sm)
                    total_sum_2sm += sum_2sm
    
    # Записываем итоги в строку 18 (ВСЕГО)
    total_row = 18
    for col, sum_val in col_sums.items():
        cell = ws.cell(row=total_row, column=col)
        if sum_val:
            cell.value = float(sum_val)
            cell.data_type = TYPE_NUMERIC
        else:
            cell.value = None
    
    # Записываем итоговые суммы по сменам в колонки AM (39) и AN (40)
    if total_sum_1sm > 0:
        cell_1sm = ws.cell(row=total_row, column=39, value=float(total_sum_1sm))
        cell_1sm.data_type = TYPE_NUMERIC
    if total_sum_2sm > 0:
        cell_2sm = ws.cell(row=total_row, column=40, value=float(total_sum_2sm))
        cell_2sm.data_type = TYPE_NUMERIC
    
    # Дополнительные данные (строки 19-24)
    extra_rows = {'urd': 19, 'dezh': 20, 'bul': 21, 'privl_teh': 22, 'sp': 23, 'pr': 24}
    extra_values = {}
    
    if extra:
        for field, row in extra_rows.items():
            val = getattr(extra, field, 0) or 0
            extra_values[field] = val
            if val:
                ws.cell(row=row, column=3, value=float(val))
            else:
                ws.cell(row=row, column=3, value=None)
    
    # Расчет ВСЕГО техники
    total_1sm = totals.get('total_1sm', 0) or 0
    total_2sm = totals.get('total_2sm', 0) or 0
    total_all = total_1sm + total_2sm + sum(extra_values.values())
    
    # Записываем в строку 26 (ВСЕГО:)
    ws.cell(row=26, column=1, value='ВСЕГО:')
    ws.cell(row=26, column=3, value=total_all)
    
    # Блок "За день" и "Накопительно"
    ws.cell(row=26, column=35, value=float(accumulated.get('musor_m3_daily', 0) or 0))
    ws.cell(row=27, column=35, value=float(getattr(extra, 'remont_m2_daily', 0) or 0))
    ws.cell(row=28, column=35, value=float(getattr(extra, 'reagent_tn_daily', 0) or 0))
    ws.cell(row=29, column=35, value=float(getattr(extra, 'pgm_tn_daily', 0) or 0))
    ws.cell(row=30, column=35, value=float(accumulated.get('sneg_m3_daily', 0) or 0))
    ws.cell(row=31, column=35, value=float(accumulated.get('gruz_tn_daily', 0) or 0))
    
    # Накопительно (AK=37)
    ws.cell(row=26, column=37, value=float(accumulated.get('musor_m3_accumulated', 0) or 0))
    ws.cell(row=27, column=37, value=float(accumulated.get('remont_m2_accumulated', 0) or 0))
    ws.cell(row=28, column=37, value=float(accumulated.get('reagent_tn_accumulated', 0) or 0))
    ws.cell(row=29, column=37, value=float(accumulated.get('pgm_tn_accumulated', 0) or 0))
    ws.cell(row=30, column=37, value=float(accumulated.get('sneg_m3_accumulated', 0) or 0))
    ws.cell(row=31, column=37, value=float(accumulated.get('gruz_tn_accumulated', 0) or 0))
    
    # Сохранение
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output



def export_day_to_excel(date, data, day_total):
    """Экспорт отчёта по ямочному ремонту с полностью динамическим формированием блоков"""
    from .export_utils_day import export_day_to_excel_dynamic
    template_path = get_template_path('Ямочный ремонт2.0.xlsx')
    return export_day_to_excel_dynamic(date, data, day_total, template_path)
