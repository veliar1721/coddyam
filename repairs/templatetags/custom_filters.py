"""
Кастомные фильтры для шаблонов.
"""

from django import template

register = template.Library()


def _format_input_number(value):
    if value is None:
        return ''
    try:
        num = float(value)
        if num == 0:
            return ''
        if num == int(num):
            return str(int(num))
        return f"{num:.4f}".rstrip('0').rstrip('.')
    except (ValueError, TypeError):
        return value


@register.filter
def format_number(value):
    """Форматирует число: убирает .00, заменяет точку на запятую, скрывает нули"""
    if value is None:
        return ''
    try:
        num = float(value)
        # Скрываем нули
        if num == 0:
            return ''
        # Если целое число - показываем без десятичных
        if num == int(num):
            return str(int(num))
        # Иначе форматируем до 2 знаков, убирая лишние нули
        return f"{num:.2f}".rstrip('0').rstrip('.').replace('.', ',')
    except (ValueError, TypeError):
        return value


@register.filter
def input_value(value):
    """Возвращает значение для поля ввода без лишних нулей"""
    return _format_input_number(value)


@register.filter
def div(value, arg):
    """Деление"""
    try:
        return float(value) / float(arg)
    except (ValueError, TypeError, ZeroDivisionError):
        return 0


@register.filter
def mul(value, arg):
    """Умножение"""
    try:
        return float(value) * float(arg)
    except (ValueError, TypeError):
        return 0


@register.filter
def edit_value(value):
    """Для полей редактирования: показывает значение если оно не 0 и не None"""
    if value is None:
        return ''
    try:
        num = float(value)
        if num == 0:
            return ''
        # Если целое число - показываем без десятичных
        if num == int(num):
            return str(int(num))
        return str(num)
    except (ValueError, TypeError):
        return value


@register.filter
def org_has_data(org_data):
    """Проверяет, есть ли данные у организации"""
    works = getattr(org_data, 'works', []) if hasattr(org_data, 'works') else org_data.get('works', [])
    
    for work in works:
        # work может быть словарем или объектом
        if hasattr(work, 'get'):
            data = work.get('data')
        else:
            data = getattr(work, 'data', None)
        
        if not data:
            continue
            
        kv_m = getattr(data, 'kv_m', 0) or 0
        tons = getattr(data, 'tons', 0) or 0
        streets = getattr(data, 'streets', '') or ''
        
        if float(kv_m) if kv_m else 0 or float(tons) if tons else 0 or streets.strip():
            return True
    return False


@register.filter
def work_has_data(work_data):
    """Проверяет, есть ли данные по виду работ"""
    # work_data может быть словарем или объектом DailyData
    if hasattr(work_data, 'get'):
        # Это словарь (как в редактировании)
        data = work_data.get('data')
    else:
        # Это объект DailyData напрямую (как в просмотре)
        data = work_data
    
    if not data:
        return False
    
    kv_m = getattr(data, 'kv_m', 0) or 0
    tons = getattr(data, 'tons', 0) or 0
    streets = getattr(data, 'streets', '') or ''
    
    return bool(float(kv_m) if kv_m else 0) or bool(float(tons) if tons else 0) or bool(streets.strip())


@register.filter
def get_item(dictionary, key):
    """Получает значение из словаря по ключу"""
    if dictionary is None:
        return None
    try:
        return dictionary.get(key)
    except (AttributeError, TypeError):
        try:
            return dictionary[key]
        except (KeyError, IndexError, TypeError):
            return None


@register.filter
def attr(obj, attr_name):
    """Получить атрибут объекта по имени"""
    return getattr(obj, attr_name, None)


@register.filter
def attr_s1(obj, col_key):
    """Получить значение поля col_key + '_1' у объекта"""
    return getattr(obj, f'{col_key}_1', None)


@register.filter
def attr_s2(obj, col_key):
    """Получить значение поля col_key + '_2' у объекта"""
    return getattr(obj, f'{col_key}_2', None)


@register.filter
def attr_s1_sum(obj, keys):
    """Сумма значений полей key_1 для нескольких ключей через запятую"""
    total = 0
    for key in keys.split(','):
        val = getattr(obj, f'{key.strip()}_1', None)
        if val is not None:
            total += float(val)
    return total if total else None


@register.filter
def attr_s2_sum(obj, keys):
    """Сумма значений полей key_2 для нескольких ключей через запятую"""
    total = 0
    for key in keys.split(','):
        val = getattr(obj, f'{key.strip()}_2', None)
        if val is not None:
            total += float(val)
    return total if total else None
