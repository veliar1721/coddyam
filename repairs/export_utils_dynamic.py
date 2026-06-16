"""
Динамический экспорт ямочного ремонта с поддержкой добавления/удаления организаций
"""
import openpyxl
from io import BytesIO
from openpyxl.cell.cell import TYPE_NUMERIC
from openpyxl.utils import column_index_from_string


def export_day_to_excel_dynamic(date, data, day_total, template_path):
    """Экспорт отчёта по ямочному ремонту с динамическим добавлением организаций"""
    
    if template_path and openpyxl.os.path.exists(template_path):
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
    for row in range(1, ws.max_row + 1):
        cell_val = ws.cell(row=row, column=1).value
        if cell_val and 'Горячий асфальт' in str(cell_val) and 'подрядчик' in str(cell_val):
            ws.cell(row=row, column=1, value=f'Горячий асфальт ({contractor_name})')
            break
    
    # Собираем данные по организациям
    org_work_data = {}
    org_names = {}
    org_ids_in_data = set()
    
    for org_data in data:
        org_id = org_data['organization'].id
        org_name = org_data['organization'].name
        org_ids_in_data.add(org_id)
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
    
    # Определяем блоки (начальные строки поиска)
    block_configs = [
        {'name': 'Литой асфальт', 'start_search': 4, 'work_type': 'cast_asphalt'},
        {'name': 'Рециклер', 'start_search': 13, 'work_type': 'recycler'},
        {'name': 'Горячий асфальт (подрядчик)', 'start_search': 23, 'work_type': 'hot_asphalt_contractor'},
        {'name': 'Холодный асфальт', 'start_search': 36, 'work_type': 'cold_asphalt'},
        {'name': 'Горячий асфальт', 'start_search': 48, 'work_type': 'hot_asphalt'},
        {'name': 'БЦМ', 'start_search': 60, 'work_type': 'bcm'},
        {'name': 'Заливка швов', 'start_search': 72, 'work_type': 'seam_sealing'},
    ]
    
    # Сначала находим все блоки и вычисляем изменения
    blocks_info = []
    for config in block_configs:
        info = find_block_info(ws, config['start_search'], config['name'], config['work_type'])
        if info:
            # Собираем организации для этого блока
            orgs = []
            for org_id in org_ids_in_data:
                if org_id in org_work_data and config['work_type'] in org_work_data[org_id]:
                    work_data = org_work_data[org_id][config['work_type']]
                    orgs.append({
                        'id': org_id,
                        'name': org_names[org_id],
                        'data': work_data
                    })
            if orgs:
                orgs.sort(key=lambda x: x['name'])
                info['orgs'] = orgs
                info['work_type_id'] = config['work_type']
                blocks_info.append(info)
    
    # Обрабатываем блоки снизу вверх (по убыванию строки итога)
    blocks_info.sort(key=lambda x: x['total_row'], reverse=True)
    
    for block in blocks_info:
        process_block(ws, block, accumulated.get(block['work_type_id'], {}))
    
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output


def find_block_info(ws, start_row, block_name, work_type_id):
    """Найти информацию о блоке"""
    header_row = None
    data_start_row = None
    total_row = None
    
    for row in range(start_row, ws.max_row + 1):
        cell_val = ws.cell(row=row, column=1).value
        
        if cell_val == "Организация":
            header_row = row
            data_start_row = row + 1
        elif cell_val and "ИТОГО за сутки:" in str(cell_val):
            total_row = row
            break
    
    if all([header_row, data_start_row, total_row]):
        return {
            'name': block_name,
            'header_row': header_row,
            'data_start_row': data_start_row,
            'total_row': total_row,
            'current_data_rows': total_row - data_start_row,
            'work_type_id': work_type_id
        }
    return None


def process_block(ws, block_info, accumulated):
    """Обработать один блок"""
    orgs = block_info['orgs']
    data_start_row = block_info['data_start_row']
    total_row = block_info['total_row']
    current_data_rows = block_info['current_data_rows']
    needed_rows = len(orgs)
    row_diff = needed_rows - current_data_rows
    
    # Вставляем или удаляем строки
    if row_diff > 0:
        ws.insert_rows(total_row, row_diff)
        total_row += row_diff
    elif row_diff < 0:
        ws.delete_rows(data_start_row, abs(row_diff))
        total_row -= abs(row_diff)
    
    # Записываем данные организаций
    for idx, org in enumerate(orgs):
        row = data_start_row + idx
        d = org['data']
        
        ws.cell(row=row, column=1, value=org['name'])
        
        if d['kv_m'] and d['kv_m'] != 0:
            cell = ws.cell(row=row, column=2, value=float(d['kv_m']))
            cell.data_type = TYPE_NUMERIC
        else:
            ws.cell(row=row, column=2, value=None)
        
        if d['has_tons']:
            if d['tons'] and d['tons'] != 0:
                cell = ws.cell(row=row, column=3, value=float(d['tons']))
                cell.data_type = TYPE_NUMERIC
            else:
                ws.cell(row=row, column=3, value=None)
        else:
            ws.cell(row=row, column=3, value='х')
        
        if d['streets']:
            ws.cell(row=row, column=6, value=str(d['streets']))
        else:
            ws.cell(row=row, column=6, value=None)
    
    # Обновляем формулы и накопительные итоги
    work_type_id = block_info['work_type_id']
    
    # Очищаем и обновляем формулы
    ws.cell(row=total_row, column=2, value=None)
    ws.cell(row=total_row, column=3, value=None)
    
    if work_type_id != 'seam_sealing':
        end_row = total_row - 1
        if end_row >= data_start_row:
            ws.cell(row=total_row, column=2, value=f'=SUM(B{data_start_row}:B{end_row})')
            ws.cell(row=total_row, column=3, value=f'=SUM(C{data_start_row}:C{end_row})')
    
    # Записываем накопительные итоги
    kv_m_val = accumulated.get('kv_m') or 0
    tons_val = accumulated.get('tons')
    
    if work_type_id == 'seam_sealing':
        cell = ws.cell(row=total_row, column=2)
        cell.value = float(kv_m_val) if kv_m_val else None
        if kv_m_val:
            cell.data_type = TYPE_NUMERIC
    else:
        cell_d = ws.cell(row=total_row, column=4)
        cell_d.value = float(kv_m_val) if kv_m_val else None
        if kv_m_val:
            cell_d.data_type = TYPE_NUMERIC
        
        cell_e = ws.cell(row=total_row, column=5)
        if tons_val is not None:
            cell_e.value = float(tons_val) if tons_val else None
            if tons_val:
                cell_e.data_type = TYPE_NUMERIC
        else:
            cell_e.value = None
