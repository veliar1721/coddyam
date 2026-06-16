"""
Утилиты для экспорта данных в Excel.
"""
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from io import BytesIO
import os


def get_template_path(filename):
    """Получить путь к шаблону xlsx"""
    base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    template_path = os.path.join(base_dir, '..', filename)
    if os.path.exists(template_path):
        return template_path
    return None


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
    
    # Маппинг организаций на строки
    org_mapping = {
        'deu1': {'type': 'districts', 'rows': {'Ц': 5, 'Ж': 6, 'З': 7}},
        'deu3': {'type': 'single', 'row': 9},
        'deu4': {'type': 'single', 'row': 10},
        'deu5': {'type': 'single', 'row': 11},
        'deu6': {'type': 'single', 'row': 12},
        'dzerzhinka': {'type': 'single', 'row': 13},
        'oktyabrskoe': {'type': 'single', 'row': 14},
        'deu_sovet': {'type': 'single', 'row': 15},
        'gormost': {'type': 'single', 'row': 16},
        'platnye': {'type': 'single', 'row': 17},
    }
    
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
    
    # Заполняем данные
    for org in tech_data.get('orgs', []):
        org_id = org.get('org_id', '')
        
        if org_id not in org_mapping:
            continue
        
        mapping = org_mapping[org_id]
        
        if mapping['type'] == 'districts':
            for district, row in mapping['rows'].items():
                d = org['districts'].get(district, {})
                try:
                    ws.cell(row=row, column=2, value=district)
                except:
                    pass
                
                for field, col in field_columns.items():
                    val = d.get(field, 0)
                    try:
                        if val and val != 0:
                            ws.cell(row=row, column=col, value=float(val))
                        else:
                            ws.cell(row=row, column=col, value=None)
                    except:
                        pass
        else:
            row = mapping['row']
            d = org.get('data', {})
            
            for field, col in field_columns.items():
                val = d.get(field, 0)
                try:
                    if val and val != 0:
                        ws.cell(row=row, column=col, value=float(val))
                    else:
                        ws.cell(row=row, column=col, value=None)
                except:
                    pass
    
    # Дополнительные данные
    extra_rows = {'urd': 19, 'dezh': 20, 'bul': 21, 'privl_teh': 22, 'sp': 23, 'pr': 24}
    
    if extra:
        for field, row in extra_rows.items():
            val = getattr(extra, field, 0)
            try:
                if val and val != 0:
                    ws.cell(row=row, column=3, value=float(val))
                else:
                    ws.cell(row=row, column=3, value=None)
            except:
                pass
    
    # Сохранение
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output


def export_day_to_excel(date, data, day_total):
    """Экспорт отчёта по ямочному ремонту в Excel с использованием шаблона"""
    template_path = get_template_path('Ямочный ремонт.xlsx')
    
    if template_path and os.path.exists(template_path):
        wb = openpyxl.load_workbook(template_path)
    else:
        wb = openpyxl.Workbook()
    
    ws = wb.active
    ws.title = date.strftime('%d.%m.%Y')
    
    date_str = date.strftime('%d.%m.%Y')
    contractor_name = day_total.contractor_name or 'подрядчик'
    
    # Заголовок
    ws['A2'] = f'Выполнение текущего ремонта дорог в городе Новосибирске за {date_str}г'
    
    # Обновляем название подрядчика
    try:
        ws.cell(row=23, column=1, value=f'Горячий асфальт ({contractor_name})')
    except:
        pass
    
    # Собираем данные по организациям (используем org.id как ключ)
    org_work_data = {}
    org_names = {}
    for org_data in data:
        org_id = org_data['organization'].id
        org_name = org_data['organization'].name
        org_names[org_id] = org_name
        org_work_data[org_id] = {}
        for work in org_data['works']:
            work_id = work['work_type'].id
            d = work['data']
            org_work_data[org_id][work_id] = {
                'kv_m': d.kv_m,
                'tons': d.tons,
                'streets': d.streets,
                'has_tons': work['work_type'].has_tons
            }
    
    # Накопительные данные
    accumulated = {
        'cold_asphalt': {'kv_m': day_total.cold_kv_m_accumulated, 'tons': day_total.cold_tons_accumulated},
        'recycler': {'kv_m': day_total.recycler_kv_m_accumulated, 'tons': day_total.recycler_tons_accumulated},
        'cast_asphalt': {'kv_m': day_total.cast_kv_m_accumulated, 'tons': day_total.cast_tons_accumulated},
        'hot_asphalt_contractor': {'kv_m': day_total.hot_contractor_kv_m_accumulated, 'tons': day_total.hot_contractor_tons_accumulated},
        'hot_asphalt': {'kv_m': day_total.hot_kv_m_accumulated, 'tons': day_total.hot_tons_accumulated},
        'seam_sealing': {'kv_m': day_total.seam_pm_accumulated, 'tons': None},
        'bcm': {'kv_m': day_total.bcm_kv_m_accumulated, 'tons': day_total.bcm_tons_accumulated},
    }
    
    # Определение блоков (левая таблица)
    blocks = [
        {
            'name': 'Литой асфальт',
            'work_id': 'cast_asphalt',
            'start_row': 5,
            'total_row': 11,
            'org_rows': {'rusich': 6, 'deu1': 7, 'deu5': 8, 'deu_sovet': 9, 'oktyabrskoe': 10},
            'has_accumulated': True,
        },
        {
            'name': 'Рециклер',
            'work_id': 'recycler',
            'start_row': 13,
            'total_row': 21,
            'org_rows': {'deu1': 14, 'deu3': 15, 'deu4': 16, 'deu6': 17, 'deu5': 18, 'deu_sovet': 19, 'dzerzhinka': 20},
            'has_accumulated': True,
        },
        {
            'name': f'Горячий асфальт ({contractor_name})',
            'work_id': 'hot_asphalt_contractor',
            'start_row': 23,
            'total_row': 33,
            'org_rows': {'deu1': 25, 'deu3': 26, 'deu4': 27, 'deu5': 28, 'deu6': 29, 'deu_sovet': 30, 'dzerzhinka': 31, 'oktyabrskoe': 32},
            'has_accumulated': True,
        },
        {
            'name': 'Заливка швов',
            'work_id': 'seam_sealing',
            'start_row': 37,
            'total_row': 47,
            'org_rows': {'deu1': 39, 'deu3': 40, 'deu4': 41, 'deu5': 42, 'deu6': 43, 'deu_sovet': 44, 'dzerzhinka': 45, 'oktyabrskoe': 46},
            'has_accumulated': False,
        },
    ]
    
    # Правая таблица (I-M)
    # Холодный: строки 5-12 (орг), 13 (итого)
    # Горячий: строки 17-24 (орг), 25 (итого)
    # БЦМ: строки 29-37 (орг), 38 (итого)
    right_blocks = [
        {
            'name': 'Холодный асфальт',
            'work_id': 'cold_asphalt',
            'start_row': 3,
            'total_row': 13,
            'org_rows': {'deu1': 5, 'deu3': 6, 'deu4': 7, 'deu5': 8, 'deu6': 9, 'deu_sovet': 10, 'dzerzhinka': 11, 'oktyabrskoe': 12},
            'has_accumulated': True,
        },
        {
            'name': 'Горячий асфальт',
            'work_id': 'hot_asphalt',
            'start_row': 15,
            'total_row': 25,
            'org_rows': {'deu1': 17, 'deu3': 18, 'deu4': 19, 'deu5': 20, 'deu6': 21, 'deu_sovet': 22, 'dzerzhinka': 23, 'oktyabrskoe': 24},
            'has_accumulated': True,
        },
        {
            'name': 'БЦМ',
            'work_id': 'bcm',
            'start_row': 27,
            'total_row': 38,
            'org_rows': {'deu1': 29, 'deu3': 30, 'deu4': 31, 'deu5': 32, 'deu6': 33, 'deu_sovet': 35, 'dzerzhinka': 36, 'oktyabrskoe': 37},
            'has_accumulated': True,
        },
    ]
    
    # Функция для записи значения (None вместо 0 для отображения)
    def write_value(ws, row, col, value, is_float=True, allow_zero=True):
        try:
            if value is None or value == '':
                ws.cell(row=row, column=col, value=None)
            elif value == 0 and not allow_zero:
                ws.cell(row=row, column=col, value=None)
            elif is_float:
                ws.cell(row=row, column=col, value=float(value))
            else:
                ws.cell(row=row, column=col, value=str(value))
        except:
            pass
    
    # Глобальный offset для отслеживания вставок между блоками
    global_row_offset = 0
    
    # Заполняем левую таблицу
    for block in blocks:
        work_id = block['work_id']
        
        # Заполняем данные организаций
        for org_id, row in block['org_rows'].items():
            # Применяем глобальный offset
            row = row + global_row_offset
            if org_id in org_work_data and work_id in org_work_data[org_id]:
                d = org_work_data[org_id][work_id]
                
                # Колонка B: кв. м. за сутки
                write_value(ws, row, 2, d['kv_m'])
                
                # Колонка C: тн. за сутки
                if d['has_tons']:
                    write_value(ws, row, 3, d['tons'])
                else:
                    ws.cell(row=row, column=3, value='х')
                
                # Колонки D и E: накопительные показатели (кроме Заливки швов)
                if block['has_accumulated']:
                    write_value(ws, row, 4, d['kv_m'])
                    if d['has_tons']:
                        write_value(ws, row, 5, d['tons'])
                
                # Колонка F: улицы
                if d['streets']:
                    ws.cell(row=row, column=6, value=str(d['streets']))
                else:
                    ws.cell(row=row, column=6, value=None)
        
        # Проверяем, есть ли организации с данными которых нет в шаблоне
        existing_orgs = set(block['org_rows'].keys())
        for org_id in org_work_data:
            if org_id not in existing_orgs and work_id in org_work_data[org_id]:
                d = org_work_data[org_id][work_id]
                if d['kv_m'] or d['tons']:  # Есть данные
                    # Добавляем строку перед итоговой
                    total_row = block['total_row'] + global_row_offset
                    # Вставляем строку
                    ws.insert_rows(total_row)
                    # Заполняем данные
                    ws.cell(row=total_row, column=1, value=org_names.get(org_id, org_id))
                    write_value(ws, total_row, 2, d['kv_m'])
                    if d['has_tons']:
                        write_value(ws, total_row, 3, d['tons'])
                    if d['streets']:
                        ws.cell(row=total_row, column=6, value=str(d['streets']))
                    # Обновляем total_row и глобальный offset
                    block['total_row'] += 1
                    global_row_offset += 1
    
    # Заполняем правую таблицу
    for block in right_blocks:
        work_id = block['work_id']
        
        for org_id, row in block['org_rows'].items():
            if org_id in org_work_data and work_id in org_work_data[org_id]:
                d = org_work_data[org_id][work_id]
                
                # Колонка J: кв. м. за сутки
                write_value(ws, row, 10, d['kv_m'], allow_zero=True)
                
                # Колонка K: тн. за сутки
                if d['has_tons']:
                    write_value(ws, row, 11, d['tons'])
                
                # Колонки L и M: накопительные показатели
                if block['has_accumulated']:
                    # Записываем накопительные значения (текущие как накопительные для организации)
                    # L - накопительный кв.м
                    if d['kv_m'] is not None and d['kv_m'] != 0:
                        ws.cell(row=row, column=12, value=float(d['kv_m']))
                    # M - накопительный тн
                    if d['has_tons'] and d['tons'] is not None and d['tons'] != 0:
                        ws.cell(row=row, column=13, value=float(d['tons']))
        
        # Добавляем организации которых нет в шаблоне
        existing_orgs = set(block['org_rows'].keys())
        for org_id in org_work_data:
            if org_id not in existing_orgs and work_id in org_work_data[org_id]:
                d = org_work_data[org_id][work_id]
                if d['kv_m'] or d['tons']:
                    total_row = block['total_row'] + global_row_offset
                    ws.insert_rows(total_row)
                    ws.cell(row=total_row, column=9, value=org_names.get(org_id, org_id))
                    write_value(ws, total_row, 10, d['kv_m'], allow_zero=True)
                    if d['has_tons']:
                        write_value(ws, total_row, 11, d['tons'])
                    block['total_row'] += 1
                    global_row_offset += 1
        
        # Заполняем накопительные показатели в строку ИТОГО (колонки L и M)
        # Используем обновленный total_row после всех вставок
        if block['has_accumulated']:
            acc = accumulated.get(work_id, {})
            # Ищем строку с "ИТОГО" начиная с org_rows (не ранее) и до total_row
            start_search = min(block['org_rows'].values()) + global_row_offset
            end_search = block['total_row'] + global_row_offset + 2
            for r in range(start_search, end_search):
                cell_val = ws.cell(row=r, column=9).value
                if cell_val and 'итого' in str(cell_val).lower():
                    if acc.get('kv_m') is not None:
                        ws.cell(row=r, column=12, value=float(acc['kv_m']))
                    if acc.get('tons') is not None:
                        ws.cell(row=r, column=13, value=float(acc['tons']))
                    break
    
    # Сохранение
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output
