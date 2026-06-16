"""
API endpoints и утилиты для динамической техники.
"""
import json
from datetime import datetime
from django.http import JsonResponse
from django.views.decorators.http import require_http_methods
from .models_equipment import Equipment, DynamicTechData
from .models import Organization


def get_equipment_structure():
    """Возвращает структуру всей активной техники для рендеринга таблиц"""
    equipments = Equipment.objects.filter(is_active=True).order_by('order')
    
    result = []
    for eq in equipments:
        cols = []
        for i, col_config in enumerate(eq.columns_config):
            shift = col_config.get('shift', 1)
            unit = col_config.get('unit', '')
            if unit:
                label = f"{shift}см {unit}"
            else:
                label = f"{shift}см"
            
            cols.append({
                'label': label,
                'key': f'col{i}',
                'shift': shift,
                'unit': unit,
                'index': i
            })
        
        result.append({
            'id': eq.id,
            'name': eq.name,
            'short_name': eq.short_name,
            'col_count': len(cols),
            'columns': cols,
            'columns_by_shift': {
                1: [c for c in cols if c['shift'] == 1],
                2: [c for c in cols if c['shift'] == 2]
            }
        })
    
    return result


@require_http_methods(["GET"])
def api_equipment_structure(request):
    """API: структура динамического оборудования"""
    return JsonResponse({'equipments': get_equipment_structure()})


@require_http_methods(["GET"])
def api_equipment_data(request, date_str):
    """API: данные по оборудованию за дату"""
    try:
        date_obj = datetime.strptime(date_str, '%d.%m.%Y').date()
    except ValueError:
        try:
            date_obj = datetime.strptime(date_str, '%Y-%m-%d').date()
        except ValueError:
            return JsonResponse({'error': 'Неверный формат даты'}, status=400)
    
    data_entries = DynamicTechData.objects.filter(date=date_obj).select_related('organization', 'equipment')
    
    result = {}
    for entry in data_entries:
        if entry.district:
            key = f"{entry.organization.id}_{entry.district}_{entry.equipment.id}"
        else:
            key = f"{entry.organization.id}__{entry.equipment.id}"
        
        # values is a list
        values = [float(v) if v else 0 for v in entry.values]
        result[key] = values
    
    return JsonResponse({'date': date_str, 'data': result})


@require_http_methods(["POST"])
def api_equipment_save(request, date_str):
    """API: сохранить данные оборудования (AJAX)"""
    try:
        date_obj = datetime.strptime(date_str, '%d.%m.%Y').date()
    except ValueError:
        try:
            date_obj = datetime.strptime(date_str, '%Y-%m-%d').date()
        except ValueError:
            return JsonResponse({'error': 'Неверный формат даты'}, status=400)
    
    try:
        data = json.loads(request.body)
    except json.JSONDecodeError:
        return JsonResponse({'error': 'Неверный JSON'}, status=400)
    
    saved_count = 0
    
    for key, values in data.items():
        parts = key.split('_')
        
        if len(parts) >= 3:
            org_id = parts[0]
            district = parts[1] if parts[1] else ''
            eq_id = '_'.join(parts[2:])
        else:
            org_id = parts[0]
            district = ''
            eq_id = parts[1] if len(parts) > 1 else ''
        
        try:
            organization = Organization.objects.get(id=org_id)
            equipment = Equipment.objects.get(id=eq_id)
            
            DynamicTechData.objects.update_or_create(
                date=date_obj,
                organization=organization,
                equipment=equipment,
                district=district,
                defaults={'values': values}
            )
            saved_count += 1
        except (Organization.DoesNotExist, Equipment.DoesNotExist):
            continue
    
    return JsonResponse({'saved': saved_count, 'date': date_str})


def parse_dynamic_form_data(request):
    """
    Парсит данные динамической техники из формы POST.
    Формат поля: org_id__district__eq_id__col_idx
    """
    result = {}
    
    for key, value in request.POST.items():
        if '__' not in key:
            continue
        
        parts = key.split('__')
        if len(parts) != 4:
            continue
        
        org_id, district, eq_id, col_idx = parts
        district = district or ''
        
        try:
            col_idx = int(col_idx)
            val = float(value.replace(',', '.')) if value else 0
        except ValueError:
            continue
        
        dict_key = (org_id, district, eq_id)
        if dict_key not in result:
            result[dict_key] = {}
        
        result[dict_key][col_idx] = val
    
    # Преобразуем в списки значений
    final_result = {}
    for key, values_dict in result.items():
        max_idx = max(values_dict.keys()) if values_dict else -1
        values_list = [values_dict.get(i, 0) for i in range(max_idx + 1)]
        final_result[key] = values_list
    
    return final_result


def save_dynamic_form_data(date_obj, form_data):
    """Сохраняет распарсенные данные формы в БД"""
    saved_count = 0
    
    for (org_id, district, eq_id), values in form_data.items():
        try:
            organization = Organization.objects.get(id=org_id)
            equipment = Equipment.objects.get(id=eq_id)
            
            DynamicTechData.objects.update_or_create(
                date=date_obj,
                organization=organization,
                equipment=equipment,
                district=district,
                defaults={'values': values}
            )
            saved_count += 1
        except (Organization.DoesNotExist, Equipment.DoesNotExist):
            continue
    
    return saved_count


def get_dynamic_data_for_edit(date_obj, organizations=None):
    """
    Получает данные динамической техники для шаблона редактирования.
    Возвращает: {org_id: {district: {eq_id: [values]}}}
    """
    if organizations is None:
        organizations = Organization.objects.filter(is_active=True)
    
    org_ids = [o.id for o in organizations]
    data_entries = DynamicTechData.objects.filter(
        date=date_obj,
        organization_id__in=org_ids
    ).select_related('organization', 'equipment')
    
    result = {}
    
    for entry in data_entries:
        org_id = entry.organization.id
        district = entry.district or ''
        eq_id = entry.equipment.id
        
        if org_id not in result:
            result[org_id] = {}
        if district not in result[org_id]:
            result[org_id][district] = {}
        
        values = [float(v) if v else 0 for v in entry.values]
        result[org_id][district][eq_id] = values
    
    return result
