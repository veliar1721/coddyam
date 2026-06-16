"""
Views для приложения учёта ямочного ремонта.
"""

from datetime import datetime, timedelta
from decimal import Decimal
from io import BytesIO
from django.shortcuts import render, redirect, get_object_or_404
from django.http import JsonResponse
from django.views.decorators.http import require_POST, require_http_methods
from django.contrib import messages
from django.db import transaction
from django.db.models import Sum, Q, Max
from django.utils.dateparse import parse_date

from .models import (
    Organization, WorkType, DailyData, DayTotal,
    TechData, TechDayExtra, Season, Equipment, DynamicTechData,
    EquipmentNew, EquipmentColumn, EquipmentSubcategory,
    DailyReport, ReportEntry, EquipmentDayExtra, DayExcludedOrganization,
    GarbageReport, GarbageEntry,
)
from .dynamic_equipment_api import (
    get_equipment_structure, parse_dynamic_form_data, 
    save_dynamic_form_data, get_dynamic_data_for_edit
)
from .forms import DailyDataForm, TechDataForm, TechDayExtraForm, DateForm
from .export_utils import export_tech_to_excel, export_day_to_excel
from .permissions import (
    can_edit, can_delete_reports, can_create_reports, require_edit_permission,
    require_delete_permission, require_create_permission, is_moderator, is_admin
)
from django.http import HttpResponse
from django.contrib.auth.decorators import login_required, user_passes_test


def parse_date_str(date_str):
    """Парсит строку даты в формате ДД.ММ.ГГГГ"""
    try:
        return datetime.strptime(date_str, '%d.%m.%Y').date()
    except ValueError:
        return None


def format_date(date_obj):
    """Форматирует дату в строку ДД.ММ.ГГГГ"""
    return date_obj.strftime('%d.%m.%Y')


EXTRA_TECH_FIELDS = ['urd', 'dezh', 'bul', 'privl_teh', 'sp', 'pr']
EXTRA_DAILY_FIELDS = [
    'remont_m2_daily', 'reagent_tn_daily', 'pgm_tn_daily',
    'musor_m3_daily', 'sneg_m3_daily', 'gruz_tn_daily',
    'kosh_ha_daily', 'razmetka_mp_daily', 'razmetka_plastik_m2_daily', 'rotor_tn_daily',
]
EXTRA_ACCUMULATED_FIELDS = [
    'musor_m3_accumulated', 'remont_m2_accumulated', 'reagent_tn_accumulated',
    'pgm_tn_accumulated', 'sneg_m3_accumulated', 'gruz_tn_accumulated',
    'kosh_ha_accumulated', 'razmetka_mp_accumulated', 'razmetka_plastik_m2_accumulated', 'rotor_tn_accumulated',
]


def _parse_non_negative_float(raw_value):
    """Преобразовать число и запретить отрицательные значения."""
    if raw_value is None:
        return None
    value = str(raw_value).strip().replace(',', '.')
    if value == '':
        return None
    parsed = float(value)
    if parsed < 0:
        raise ValueError('negative')
    return parsed


def _normalize_custom_cells(custom_cells):
    """Привести кастомные ячейки к удобному для шаблона виду."""
    normalized = []
    if not isinstance(custom_cells, (list, tuple)):
        return normalized

    for cell in custom_cells:
        if not isinstance(cell, dict):
            continue
        name = str(cell.get('name', '')).strip()
        if not name:
            continue
        try:
            value = _parse_non_negative_float(cell.get('value', 0))
        except (ValueError, TypeError):
            continue
        normalized.append({'name': name, 'value': value or 0})
    return normalized


def _build_equipment_extra_context(extra):
    """Собрать данные доп. блока для шаблонов."""
    context = {}
    for field in EXTRA_TECH_FIELDS + EXTRA_DAILY_FIELDS + EXTRA_ACCUMULATED_FIELDS:
        value = getattr(extra, field, 0) if extra else 0
        context[field] = value or 0

    custom_cells = _normalize_custom_cells(getattr(extra, 'custom_cells', [])) if extra else []
    context['custom_cells'] = custom_cells
    context['custom_cells_total'] = sum(cell['value'] or 0 for cell in custom_cells)
    context['tech_total'] = sum(context[field] or 0 for field in EXTRA_TECH_FIELDS) + context['custom_cells_total']
    return context


def _parse_custom_cells_from_post(post):
    """Собрать дополнительные ячейки из POST-данных."""
    names = post.getlist('custom_cell_name')
    values = post.getlist('custom_cell_value')
    custom_cells = []
    for name, raw_value in zip(names, values):
        name = str(name).strip()
        if not name:
            continue
        parsed = _parse_non_negative_float(raw_value)
        custom_cells.append({'name': name, 'value': parsed or 0})
    return custom_cells


# ==================== ФУНКЦИИ ДЛЯ РАБОТЫ С СЕЗОНАМИ ====================

def get_current_season(date=None):
    """Получить сезон, покрывающий указанную дату (или сегодня). Приоритет: активный > закрытый."""
    from django.utils import timezone
    if date is None:
        today = timezone.now().date()
    else:
        today = date
    try:
        season = Season.objects.filter(is_active=True, start_date__lte=today, end_date__gte=today).first()
        if season:
            return season
        return Season.objects.filter(start_date__lte=today, end_date__gte=today).first()
    except:
        return None


def get_season_totals(season=None):
    """Получить итоги за сезон для ямочного ремонта"""
    if season is None:
        season = get_current_season()
    
    if season is None:
        return None
    
    from django.db.models import Sum
    
    totals = DailyData.objects.filter(
        date__gte=season.start_date,
        date__lte=season.end_date
    ).aggregate(
        total_kv_m=Sum('kv_m'),
        total_tons=Sum('tons')
    )
    
    # Итоги по типам работ
    work_types_totals = DailyData.objects.filter(
        date__gte=season.start_date,
        date__lte=season.end_date
    ).values('work_type__name').annotate(
        total_kv_m=Sum('kv_m'),
        total_tons=Sum('tons')
    )
    
    return {
        'season': season,
        'total_kv_m': totals['total_kv_m'] or 0,
        'total_tons': totals['total_tons'] or 0,
        'work_types': list(work_types_totals)
    }


def get_season_tech_totals(season=None):
    """Получить итоги за сезон для техники"""
    if season is None:
        season = get_current_season()
    
    if season is None:
        return None
    
    from django.db.models import Sum
    
    # Все поля техники для суммирования
    fields = [
        'pm_1sm', 'pm_2sm',
        'kerher_1sm', 'kerher_2sm',
        'ilosos_1sm', 'ilosos_2sm',
        'skandia_1sm', 'skandia_tn_1', 'skandia_2sm', 'skandia_tn_2',
        'vpm_mkm_vkm_svipper_1sm', 'vpm_mkm_vkm_svipper_tn',
        'vpm_mkm_vkm_svipper_2sm', 'vpm_mkm_vkm_svipper_tn_2',
        'lp_puma_1sm', 'lp_puma_tn_1', 'lp_puma_2sm', 'lp_puma_tn_2',
        'mtz_1sm', 'mtz_2sm',
        'pogruz_1sm', 'pogruz_2sm',
        'greider_1sm', 'greider_2sm',
        'kdm_1sm', 'kdm_2sm',
        'ss1_kol', 'ss1_priv', 'ss1_m3', 'ss1_m3_sneg', 'ss1_tn',
        'ss2_kol', 'ss2_priv', 'ss2_m3', 'ss2_m3_sneg', 'ss2_tn',
    ]
    
    totals = TechData.objects.filter(
        date__gte=season.start_date,
        date__lte=season.end_date
    ).aggregate(**{f: Sum(f) for f in fields})
    
    # Дополнительные данные
    extra_totals = TechDayExtra.objects.filter(
        date__gte=season.start_date,
        date__lte=season.end_date
    ).aggregate(
        total_urd=Sum('urd'),
        total_dezh=Sum('dezh'),
        total_bul=Sum('bul'),
        total_privl_teh=Sum('privl_teh'),
        total_sp=Sum('sp'),
        total_pr=Sum('pr'),
        total_musor=Sum('musor_m3_accumulated'),
        total_sneg=Sum('sneg_m3_accumulated'),
        total_gruz=Sum('gruz_tn_accumulated'),
        total_reagent=Sum('reagent_tn_accumulated'),
        total_pgm=Sum('pgm_tn_accumulated'),
        total_remont=Sum('remont_m2_accumulated'),
    )
    
    # Расчет промежуточных итогов
    pm_total = (totals.get('pm_1sm', 0) or 0) + (totals.get('pm_2sm', 0) or 0)
    kerher_total = (totals.get('kerher_1sm', 0) or 0) + (totals.get('kerher_2sm', 0) or 0)
    ilosos_total = (totals.get('ilosos_1sm', 0) or 0) + (totals.get('ilosos_2sm', 0) or 0)
    skandia_total = (totals.get('skandia_1sm', 0) or 0) + (totals.get('skandia_2sm', 0) or 0)
    vpm_total = (totals.get('vpm_mkm_vkm_svipper_1sm', 0) or 0) + (totals.get('vpm_mkm_vkm_svipper_2sm', 0) or 0)
    lp_puma_total = (totals.get('lp_puma_1sm', 0) or 0) + (totals.get('lp_puma_2sm', 0) or 0)
    mtz_total = (totals.get('mtz_1sm', 0) or 0) + (totals.get('mtz_2sm', 0) or 0)
    pogruz_total = (totals.get('pogruz_1sm', 0) or 0) + (totals.get('pogruz_2sm', 0) or 0)
    greider_total = (totals.get('greider_1sm', 0) or 0) + (totals.get('greider_2sm', 0) or 0)
    kdm_total = (totals.get('kdm_1sm', 0) or 0) + (totals.get('kdm_2sm', 0) or 0)
    
    # С/С
    ss1_total = totals.get('ss1_kol', 0) or 0
    ss2_total = totals.get('ss2_kol', 0) or 0
    ss_total = ss1_total + ss2_total
    
    # Итого по колонкам (1 см и 2 см) - сумма всех количественных показателей
    total_1sm = (
        (totals.get('pm_1sm', 0) or 0) + (totals.get('kerher_1sm', 0) or 0) + 
        (totals.get('ilosos_1sm', 0) or 0) + (totals.get('skandia_1sm', 0) or 0) + 
        (totals.get('vpm_mkm_vkm_svipper_1sm', 0) or 0) + 
        (totals.get('lp_puma_1sm', 0) or 0) + (totals.get('mtz_1sm', 0) or 0) + 
        (totals.get('pogruz_1sm', 0) or 0) + (totals.get('greider_1sm', 0) or 0) + 
        (totals.get('kdm_1sm', 0) or 0) + ss1_total
    )
    total_2sm = (
        (totals.get('pm_2sm', 0) or 0) + (totals.get('kerher_2sm', 0) or 0) + 
        (totals.get('ilosos_2sm', 0) or 0) + (totals.get('skandia_2sm', 0) or 0) + 
        (totals.get('vpm_mkm_vkm_svipper_2sm', 0) or 0) + 
        (totals.get('lp_puma_2sm', 0) or 0) + (totals.get('mtz_2sm', 0) or 0) + 
        (totals.get('pogruz_2sm', 0) or 0) + (totals.get('greider_2sm', 0) or 0) + 
        (totals.get('kdm_2sm', 0) or 0) + ss2_total
    )
    
    # ВСЕГО техники: total_1sm + total_2sm + УРД + деж + бул + привл.тех. + с/п + П/Р
    total_tech = total_1sm + total_2sm + (extra_totals.get('total_urd', 0) or 0) + (extra_totals.get('total_dezh', 0) or 0) + (extra_totals.get('total_bul', 0) or 0) + (extra_totals.get('total_privl_teh', 0) or 0) + (extra_totals.get('total_sp', 0) or 0) + (extra_totals.get('total_pr', 0) or 0)
    
    return {
        'season': season,
        'totals': totals,
        'extra': extra_totals,
        'total_tech': total_tech,
        'total_1sm': total_1sm,
        'total_2sm': total_2sm,
        # Промежуточные итоги по категориям
        'pm_total': pm_total,
        'kerher_total': kerher_total,
        'ilosos_total': ilosos_total,
        'skandia_total': skandia_total,
        'vpm_total': vpm_total,
        'lp_puma_total': lp_puma_total,
        'mtz_total': mtz_total,
        'pogruz_total': pogruz_total,
        'greider_total': greider_total,
        'kdm_total': kdm_total,
        'ss_total': ss_total,
        'ss1_total': ss1_total,
        'ss2_total': ss2_total,
    }


# ==================== ГЛАВНАЯ СТРАНИЦА ====================

@login_required
def index(request, date_str=None):
    """Главная страница - дашборд с выбором даты"""
    from django.db.models import Sum, Count
    from datetime import datetime, timedelta

    if date_str:
        current_date = parse_date_str(date_str)
        if not current_date:
            current_date = datetime.now().date()
    else:
        current_date = datetime.now().date()

    today = current_date
    today_str = format_date(today)

    # Даты для навигации
    prev_date = today - timedelta(days=1)
    next_date = today + timedelta(days=1)

    # === Статистика за сегодня ===
    today_stats = DailyData.objects.filter(date=today).aggregate(
        total_kv_m=Sum('kv_m'),
        total_tons=Sum('tons')
    )
    today_kv_m = today_stats['total_kv_m'] or 0
    today_tons = today_stats['total_tons'] or 0

    # Организации, работавшие сегодня
    today_org_ids = set(DailyData.objects.filter(date=today).values_list('organization_id', flat=True))
    today_org_count = len(today_org_ids)
    total_org_count = Organization.objects.filter(is_active=True).count()

    # Техника сегодня (новая система)
    today_report = DailyReport.objects.filter(date=today).first()
    today_equip_count = 0
    if today_report:
        today_equip_count = ReportEntry.objects.filter(report=today_report).values_list('equipment_id', flat=True).distinct().count()

    # Техника сегодня (старая система)
    today_tech_data = get_tech_data(today)
    today_tech_totals = calculate_tech_totals(today_tech_data)
    today_tech_count = (today_tech_totals.get('total_1sm', 0) or 0) + (today_tech_totals.get('total_2sm', 0) or 0)

    # === Последние даты с данными ===
    road_dates = set(DailyData.objects.values_list('date', flat=True).order_by('-date')[:6])
    equip_dates = set(DailyReport.objects.values_list('date', flat=True).order_by('-date')[:6])
    garbage_dates = set(GarbageReport.objects.filter(
        id__in=GarbageEntry.objects.values('report_id')
    ).values_list('date', flat=True).order_by('-date')[:6])
    all_recent_dates = sorted(road_dates | equip_dates | garbage_dates, reverse=True)[:6]

    # Один запрос на все даты вместо цикла
    recent_aggregated = {
        item['date']: item
        for item in DailyData.objects.filter(date__in=all_recent_dates).values('date').annotate(
            total_kv_m=Sum('kv_m'), total_tons=Sum('tons')
        )
    }
    recent_dates = []
    for d in all_recent_dates:
        agg = recent_aggregated.get(d, {})
        recent_dates.append({
            'date_str': format_date(d),
            'total_kv_m': agg.get('total_kv_m') or 0,
            'total_tons': agg.get('total_tons') or 0,
            'has_road': d in road_dates,
            'has_equip': d in equip_dates,
            'has_garbage': d in garbage_dates,
        })

    # === Топ организаций за сегодня по кв.м (с select_related через values + join) ===
    top_orgs = []
    if today_org_ids:
        org_totals = DailyData.objects.filter(date=today).values(
            'organization__id', 'organization__name'
        ).annotate(total_kv=Sum('kv_m')).order_by('-total_kv')[:5]
        for ot in org_totals:
            top_orgs.append({'name': ot['organization__name'], 'kv_m': ot['total_kv'] or 0})

    # === Топ видов работ за сегодня ===
    top_works = []
    work_totals = DailyData.objects.filter(date=today).values(
        'work_type__id', 'work_type__name'
    ).annotate(total_kv=Sum('kv_m')).order_by('-total_kv')
    for wt in work_totals:
        if wt['total_kv']:
            top_works.append({'name': wt['work_type__name'], 'kv_m': wt['total_kv']})

    # === Данные для графика (последние 14 дней) ===
    road_chart = set(DailyData.objects.values_list('date', flat=True).order_by('-date')[:14])
    equip_chart = set(DailyReport.objects.values_list('date', flat=True).order_by('-date')[:14])
    chart_dates = sorted(road_chart | equip_chart, reverse=True)[:14]
    chart_data_query = DailyData.objects.filter(date__in=chart_dates).values('date').annotate(
        total_kv_m=Sum('kv_m'),
        total_tons=Sum('tons')
    ).order_by('date')

    chart_kv_map = {item['date']: item['total_kv_m'] for item in chart_data_query}
    chart_tons_map = {item['date']: item['total_tons'] for item in chart_data_query}
    chart_labels = []
    chart_kv_data = []
    chart_tons_data = []
    for d in sorted(chart_dates):
        chart_labels.append(f"{d.day}.{d.month}")
        chart_kv_data.append(float(chart_kv_map.get(d, 0) or 0))
        chart_tons_data.append(float(chart_tons_map.get(d, 0) or 0))

    # === Статистика за неделю (последние 7 календарных дней) — один запрос ===
    week_dates_list = [today - timedelta(days=i) for i in range(6, -1, -1)]
    week_agg = DailyData.objects.filter(date__in=week_dates_list).aggregate(
        week_kv=Sum('kv_m'), week_tons=Sum('tons')
    )
    week_kv = float(week_agg['week_kv'] or 0)
    week_tons = float(week_agg['week_tons'] or 0)
    # Дни с любыми данными: ямочный ремонт, техника (новая), техника (старая), мусор
    week_road_dates = set(DailyData.objects.filter(date__in=week_dates_list).exclude(kv_m=0, tons=0).values_list('date', flat=True).distinct())
    week_equip_dates = set(DailyReport.objects.filter(date__in=week_dates_list, id__in=ReportEntry.objects.values('report_id')).values_list('date', flat=True).distinct())
    week_tech_dates = set(TechData.objects.filter(date__in=week_dates_list).values_list('date', flat=True).distinct())
    week_garbage_dates = set(GarbageReport.objects.filter(
        date__in=week_dates_list, id__in=GarbageEntry.objects.values('report_id')
    ).values_list('date', flat=True).distinct())
    week_days_count = len(week_road_dates | week_equip_dates | week_tech_dates | week_garbage_dates)

    # === Сезоны ===
    active_season = Season.objects.filter(is_active=True).first()
    closed_seasons_count = Season.objects.filter(is_closed=True).count()

    # === Итоги за сезон (кв.м и тонны) ===
    season_kv = 0
    season_tons = 0
    season_days_count = 0
    if active_season:
        season_agg = DailyData.objects.filter(
            date__gte=active_season.start_date,
            date__lte=active_season.end_date
        ).aggregate(s_kv=Sum('kv_m'), s_tons=Sum('tons'))
        season_kv = float(season_agg['s_kv'] or 0)
        season_tons = float(season_agg['s_tons'] or 0)
        season_days_count = DailyData.objects.filter(
            date__gte=active_season.start_date,
            date__lte=active_season.end_date
        ).values('date').distinct().count()

    # === Средние за день (по сезону) ===
    avg_kv = round(season_kv / season_days_count, 1) if season_days_count else 0
    avg_tons = round(season_tons / season_days_count, 1) if season_days_count else 0

    # === Итоги за месяц ===
    import calendar
    month_start = today.replace(day=1)
    month_end = today.replace(day=calendar.monthrange(today.year, today.month)[1])
    month_agg = DailyData.objects.filter(date__gte=month_start, date__lte=month_end).aggregate(
        m_kv=Sum('kv_m'), m_tons=Sum('tons')
    )
    month_kv = float(month_agg['m_kv'] or 0)
    month_tons = float(month_agg['m_tons'] or 0)
    # Дни с любыми данными за месяц: ямочный ремонт, техника (новая), техника (старая), мусор
    month_road_dates = set(DailyData.objects.filter(date__gte=month_start, date__lte=month_end).exclude(kv_m=0, tons=0).values_list('date', flat=True).distinct())
    month_equip_dates = set(DailyReport.objects.filter(date__gte=month_start, date__lte=month_end, id__in=ReportEntry.objects.values('report_id')).values_list('date', flat=True).distinct())
    month_tech_dates = set(TechData.objects.filter(date__gte=month_start, date__lte=month_end).values_list('date', flat=True).distinct())
    month_garbage_dates = set(GarbageReport.objects.filter(
        date__gte=month_start, date__lte=month_end, id__in=GarbageEntry.objects.values('report_id')
    ).values_list('date', flat=True).distinct())
    month_days_count = len(month_road_dates | month_equip_dates | month_tech_dates | month_garbage_dates)

    # === Garbage stats for dashboard ===
    garbage_today = GarbageEntry.objects.filter(report__date=today)
    garbage_today_agg = garbage_today.aggregate(
        workers=Sum('workers_1'), workers2=Sum('workers_2'),
        a_dorog=Sum('a_dorog_1'), a_dorog2=Sum('a_dorog_2'),
        trot=Sum('trot_1'), trot2=Sum('trot_2'),
        podmest=Sum('podmest_1'), podmest2=Sum('podmest_2'),
    )
    garbage_workers_today = float(garbage_today_agg['workers'] or 0) + float(garbage_today_agg['workers2'] or 0)
    garbage_dorog_today = float(garbage_today_agg['a_dorog'] or 0) + float(garbage_today_agg['a_dorog2'] or 0)
    garbage_trot_today = float(garbage_today_agg['trot'] or 0) + float(garbage_today_agg['trot2'] or 0)
    garbage_podmest_today = float(garbage_today_agg['podmest'] or 0) + float(garbage_today_agg['podmest2'] or 0)

    # === Доп. данные новой системы за сегодня ===
    today_extra = {}
    if today_report and hasattr(today_report, 'extra'):
        ex = today_report.extra
        for f in ['urd', 'dezh', 'bul', 'privl_teh', 'sp', 'pr']:
            today_extra[f] = getattr(ex, f, 0) or 0

    return render(request, 'repairs/index.html', {
        'recent_dates': recent_dates,
        'today_date': today_str,
        'today_total_kv_m': today_kv_m,
        'today_total_tons': today_tons,
        'today_tech_count': today_tech_count,
        'today_equip_count': today_equip_count,
        'today_org_count': today_org_count,
        'total_org_count': total_org_count,
        'top_orgs': top_orgs,
        'top_works': top_works,
        'chart_labels': chart_labels,
        'chart_kv_data': chart_kv_data,
        'chart_tons_data': chart_tons_data,
        'week_kv': week_kv,
        'week_tons': week_tons,
        'week_days_count': week_days_count,
        'active_season': active_season,
        'closed_seasons_count': closed_seasons_count,
        'today_extra': today_extra,
        'prev_date': format_date(prev_date),
        'next_date': format_date(next_date),
        'current_date': today,
        'can_create': can_create_reports(request.user),
        # New dashboard data
        'season_kv': season_kv,
        'season_tons': season_tons,
        'season_days_count': season_days_count,
        'avg_kv': avg_kv,
        'avg_tons': avg_tons,
        'month_kv': month_kv,
        'month_tons': month_tons,
        'month_days_count': month_days_count,
        'garbage_workers_today': garbage_workers_today,
        'garbage_dorog_today': garbage_dorog_today,
        'garbage_trot_today': garbage_trot_today,
        'garbage_podmest_today': garbage_podmest_today,
    })


# ==================== ОТЧЁТ ПО РАБОТАМ ====================

def day_view(request, date_str):
    """Просмотр данных за день по работам"""
    date = parse_date_str(date_str)
    if not date:
        messages.error(request, 'Неверный формат даты')
        return redirect('index')

    # Пересчитываем итоги дня, но не создаём пустые записи при просмотре
    calculate_day_totals(date)
    day_total = DayTotal.objects.filter(date=date).first()
    if day_total is None:
        day_total = DayTotal(date=date)

    # Получаем данные по всем организациям (кроме Гормоста и Платных парковок для ямочного ремонта)
    # Исключаем организации, которые были удалены из этого отчёта
    from .models import DayExcludedOrganization
    excluded_org_ids = set(
        DayExcludedOrganization.objects.filter(date=date).values_list('organization_id', flat=True)
    )
    
    data = []
    organizations = Organization.objects.filter(
        is_active=True
    ).exclude(
        id__in=['gormost', 'platnye']
    ).exclude(
        id__in=excluded_org_ids
    ).order_by('row_num')
    work_types = list(WorkType.objects.all().order_by('row_num'))

    # Загружаем все данные за день одним запросом
    existing_data = {
        (dd.organization_id, dd.work_type_id): dd
        for dd in DailyData.objects.filter(date=date).select_related('organization', 'work_type')
    }

    for org in organizations:
        org_data = {
            'organization': org,
            'works': []
        }
        for work_type in work_types:
            key = (org.id, work_type.id)
            if key in existing_data:
                work_data = existing_data[key]
            else:
                # Не сохраняем пустые записи при просмотре
                work_data = DailyData(
                    date=date,
                    organization=org,
                    work_type=work_type,
                    kv_m=0, tons=0, streets=''
                )
            org_data['works'].append({
                'work_type': work_type,
                'data': work_data
            })
        data.append(org_data)

    prev_date = date - timedelta(days=1)
    next_date = date + timedelta(days=1)

    # Получаем общие итоги (круглогодично)
    from django.db.models import Sum
    all_time_totals = DailyData.objects.aggregate(
        total_kv_m=Sum('kv_m'),
        total_tons=Sum('tons')
    )

    # Итоги по типам работ (круглогодично)
    work_types_totals = DailyData.objects.values('work_type__name').annotate(
        total_kv_m=Sum('kv_m'),
        total_tons=Sum('tons')
    )

    overall_totals = {
        'total_kv_m': all_time_totals['total_kv_m'] or 0,
        'total_tons': all_time_totals['total_tons'] or 0,
        'work_types': list(work_types_totals)
    }
    
    # Итог за сезон
    current_season = get_current_season(date)
    season_totals = None
    if current_season:
        season_daily = DailyData.objects.filter(
            date__gte=current_season.start_date, date__lte=current_season.end_date
        )
        season_work_types = []
        for wt in WorkType.objects.all().order_by('row_num'):
            wt_data = season_daily.filter(work_type=wt).aggregate(
                kvm=Sum('kv_m', filter=Q(work_type__unit_type='kvm')),
                pm=Sum('kv_m', filter=Q(work_type__unit_type='pm')),
                tons=Sum('tons')
            )
            season_work_types.append({
                'name': wt.name,
                'kvm': wt_data['kvm'] or 0,
                'pm': wt_data['pm'] or 0,
                'tons': wt_data['tons'] or 0,
            })
        season_totals_all = season_daily.aggregate(
            total_kv_m=Sum('kv_m', filter=Q(work_type__unit_type='kvm')),
            total_pm=Sum('kv_m', filter=Q(work_type__unit_type='pm')),
            total_tons=Sum('tons')
        )
        season_totals = {
            'total_kv_m': season_totals_all['total_kv_m'] or 0,
            'total_pm': season_totals_all['total_pm'] or 0,
            'total_tons': season_totals_all['total_tons'] or 0,
            'work_types': season_work_types,
        }

    # Итоги за месяц по видам работ
    import calendar as _cal
    month_start = date.replace(day=1)
    month_end = date.replace(day=_cal.monthrange(date.year, date.month)[1])
    month_daily = DailyData.objects.filter(date__gte=month_start, date__lte=month_end)
    month_work_types = []
    for wt in WorkType.objects.all().order_by('row_num'):
        wt_data = month_daily.filter(work_type=wt).aggregate(
            kvm=Sum('kv_m', filter=Q(work_type__unit_type='kvm')),
            pm=Sum('kv_m', filter=Q(work_type__unit_type='pm')),
            tons=Sum('tons')
        )
        month_work_types.append({
            'name': wt.name,
            'kvm': wt_data['kvm'] or 0,
            'pm': wt_data['pm'] or 0,
            'tons': wt_data['tons'] or 0,
        })
    month_totals_all = month_daily.aggregate(
        total_kv_m=Sum('kv_m', filter=Q(work_type__unit_type='kvm')),
        total_pm=Sum('kv_m', filter=Q(work_type__unit_type='pm')),
        total_tons=Sum('tons')
    )
    month_totals = {
        'total_kv_m': month_totals_all['total_kv_m'] or 0,
        'total_pm': month_totals_all['total_pm'] or 0,
        'total_tons': month_totals_all['total_tons'] or 0,
        'work_types': month_work_types,
        'days_count': month_daily.values('date').distinct().count(),
    }

    # Итоги за год по видам работ
    year_start = date.replace(month=1, day=1)
    year_end = date.replace(month=12, day=31)
    year_daily = DailyData.objects.filter(date__gte=year_start, date__lte=year_end)
    year_work_types = []
    for wt in WorkType.objects.all().order_by('row_num'):
        wt_data = year_daily.filter(work_type=wt).aggregate(
            kvm=Sum('kv_m', filter=Q(work_type__unit_type='kvm')),
            pm=Sum('kv_m', filter=Q(work_type__unit_type='pm')),
            tons=Sum('tons')
        )
        year_work_types.append({
            'name': wt.name,
            'kvm': wt_data['kvm'] or 0,
            'pm': wt_data['pm'] or 0,
            'tons': wt_data['tons'] or 0,
        })
    year_totals_all = year_daily.aggregate(
        total_kv_m=Sum('kv_m', filter=Q(work_type__unit_type='kvm')),
        total_pm=Sum('kv_m', filter=Q(work_type__unit_type='pm')),
        total_tons=Sum('tons')
    )
    year_totals = {
        'total_kv_m': year_totals_all['total_kv_m'] or 0,
        'total_pm': year_totals_all['total_pm'] or 0,
        'total_tons': year_totals_all['total_tons'] or 0,
        'work_types': year_work_types,
        'days_count': year_daily.values('date').distinct().count(),
    }

    return render(request, 'repairs/day_view.html', {
        'date': date,
        'date_str': date_str,
        'data': data,
        'day_total': day_total,
        'prev_date': format_date(prev_date),
        'next_date': format_date(next_date),
        'overall_totals': overall_totals,
        'can_edit': can_create_reports(request.user),
        'current_season': current_season,
        'season_totals': season_totals,
        'month_totals': month_totals,
        'year_totals': year_totals,
        'year_label': str(date.year),
    })


@require_create_permission
def day_edit(request, date_str):
    """Редактирование данных за день (для админов, модераторов и операторов)"""
    date = parse_date_str(date_str)
    if not date:
        messages.error(request, 'Неверный формат даты')
        return redirect('index')
    
    if request.method == 'POST':
        # Обработка выбора шаблона
        action = request.POST.get('action')
        if action == 'apply_template':
            tpl_id = request.POST.get('template_id')
            if tpl_id == 'empty':
                request.session['day_template_id'] = 'empty'
                # Исключаем все организации
                all_active = Organization.objects.filter(is_active=True).exclude(id__in=['gormost', 'platnye'])
                for org in all_active:
                    DayExcludedOrganization.objects.get_or_create(date=date, organization=org)
            elif tpl_id:
                try:
                    tpl = DayTemplate.objects.get(pk=tpl_id, is_active=True)
                    request.session['day_template_id'] = tpl_id
                    # Исключаем организации не из шаблона
                    tpl_org_ids = set(DayTemplateOrg.objects.filter(template=tpl).values_list('organization_id', flat=True))
                    all_active = set(Organization.objects.filter(is_active=True).exclude(id__in=['gormost', 'platnye']).values_list('id', flat=True))
                    to_exclude = all_active - tpl_org_ids
                    for oid in to_exclude:
                        DayExcludedOrganization.objects.get_or_create(date=date, organization_id=oid)
                    # Убираем из исключённых те, что есть в шаблоне
                    DayExcludedOrganization.objects.filter(date=date, organization_id__in=tpl_org_ids).delete()
                except DayTemplate.DoesNotExist:
                    pass
            else:
                # Убираем шаблон — возвращаем все организации
                request.session.pop('day_template_id', None)
                DayExcludedOrganization.objects.filter(date=date).delete()
            messages.success(request, 'Шаблон применён')
            return redirect('day_edit', date_str=date_str)

        # Отладка - проверяем что приходит в POST
        import logging
        logger = logging.getLogger(__name__)
        logger.error(f"POST data keys: {list(request.POST.keys())[:10]}...")
        logger.error(f"POST data items count: {len(list(request.POST.items()))}")
        
        # Обработка сохранения данных
        saved_count = 0
        for key, value in request.POST.items():
            # Парсим ключи вида: kv_m_orgId_workTypeId, tons_orgId_workTypeId, streets_orgId_workTypeId
            field = None
            rest = None
            
            if key.startswith('kv_m_'):
                field = 'kv_m'
                rest = key[5:]  # после 'kv_m_'
            elif key.startswith('tons_'):
                field = 'tons'
                rest = key[5:]  # после 'tons_'
            elif key.startswith('streets_'):
                field = 'streets'
                rest = key[8:]  # после 'streets_'
            elif key.startswith('contractor_'):
                field = 'contractor'
                rest = key[11:]  # после 'contractor_'
            
            if field and rest:
                # rest содержит orgId_workTypeId
                parts = rest.split('_', 1)  # разделяем только на 2 части
                if len(parts) == 2:
                    org_id = parts[0]
                    work_type_id = parts[1]
                    
                    # Проверяем существование организации и типа работ
                    try:
                        org = Organization.objects.get(id=org_id)
                        work_type = WorkType.objects.get(id=work_type_id)
                    except (Organization.DoesNotExist, WorkType.DoesNotExist):
                        logger.error(f"Org or WorkType not found: {org_id}, {work_type_id}")
                        continue
                    
                    daily_data, created = DailyData.objects.get_or_create(
                        date=date,
                        organization=org,
                        work_type=work_type,
                        defaults={'kv_m': 0, 'tons': 0, 'streets': '', 'contractor_name': ''}
                    )
                    if field == 'kv_m':
                        # Заменяем запятую на точку для корректного преобразования
                        value_clean = value.replace(',', '.') if value else ''
                        daily_data.kv_m = float(value_clean) if value_clean else 0
                    elif field == 'tons':
                        value_clean = value.replace(',', '.') if value else ''
                        daily_data.tons = float(value_clean) if value_clean else 0
                    elif field == 'streets':
                        daily_data.streets = value
                    elif field == 'contractor':
                        daily_data.contractor_name = value
                    daily_data.save()
                    saved_count += 1
                    logger.error(f"Saved {field} for {org_id}/{work_type_id} = {value}")
        
        logger.error(f"Saved {saved_count} records")
        
        # Сохраняем наименование подрядчика
        day_total, _ = DayTotal.objects.get_or_create(date=date)
        contractor_name = request.POST.get('contractor_name', '').strip()
        if contractor_name:
            day_total.contractor_name = contractor_name
            day_total.save()
        
        # Пересчитываем итоги
        calculate_day_totals(date)
        
        messages.success(request, 'Данные сохранены')
        return redirect('day_view', date_str=date_str)
    
    # GET запрос - отображение формы (кроме Гормоста и Платных парковок)
    # Исключаем организации, которые были удалены из этого отчёта
    from .models import DayExcludedOrganization, DayTemplate, DayTemplateOrg
    excluded_org_ids = set(
        DayExcludedOrganization.objects.filter(date=date).values_list('organization_id', flat=True)
    )

    # Применяем шаблон из сессии если есть
    session_day_tpl = request.session.get('day_template_id')
    if session_day_tpl and session_day_tpl != 'empty':
        try:
            tpl = DayTemplate.objects.get(pk=session_day_tpl, is_active=True)
            tpl_org_ids = set(DayTemplateOrg.objects.filter(template=tpl).values_list('organization_id', flat=True))
            all_active = set(Organization.objects.filter(is_active=True).exclude(id__in=['gormost', 'platnye']).values_list('id', flat=True))
            to_exclude = all_active - tpl_org_ids
            for oid in to_exclude:
                DayExcludedOrganization.objects.get_or_create(date=date, organization_id=oid)
        except DayTemplate.DoesNotExist:
            pass
    elif session_day_tpl == 'empty':
        all_active = Organization.objects.filter(is_active=True).exclude(id__in=['gormost', 'platnye'])
        for org in all_active:
            DayExcludedOrganization.objects.get_or_create(date=date, organization=org)

    organizations = Organization.objects.filter(
        is_active=True
    ).exclude(
        id__in=['gormost', 'platnye']
    ).exclude(
        id__in=excluded_org_ids
    ).order_by('row_num')

    work_types = list(WorkType.objects.all().order_by('row_num'))

    # Загружаем все данные за день одним запросом
    existing_edit_data = {
        (dd.organization_id, dd.work_type_id): dd
        for dd in DailyData.objects.filter(date=date).select_related('organization', 'work_type')
    }

    data = []
    for org in organizations:
        org_data = {
            'organization': org,
            'works': []
        }
        for work_type in work_types:
            key = (org.id, work_type.id)
            if key in existing_edit_data:
                work_data = existing_edit_data[key]
            else:
                work_data, _ = DailyData.objects.get_or_create(
                    date=date,
                    organization=org,
                    work_type=work_type,
                    defaults={'kv_m': 0, 'tons': 0, 'streets': ''}
                )
            org_data['works'].append({
                'work_type': work_type,
                'data': work_data
            })
        data.append(org_data)
    
    # Получаем или создаём итоги дня
    day_total, _ = DayTotal.objects.get_or_create(date=date)
    
    day_templates = DayTemplate.objects.filter(is_active=True).order_by('-is_default', 'name')
    current_day_template_id = request.session.get('day_template_id')

    return render(request, 'repairs/day_edit.html', {
        'date': date,
        'date_str': date_str,
        'data': data,
        'day_total': day_total,
        'day_templates': day_templates,
        'current_day_template_id': current_day_template_id,
    })


def calculate_day_totals(date):
    """Рассчитывает итоги за дня. Создаёт запись только если есть данные."""
    if DayTotal.objects.filter(date=date).exists():
        day_total = DayTotal.objects.get(date=date)
    elif DailyData.objects.filter(date=date).exists():
        day_total = DayTotal.objects.create(date=date)
    else:
        return

    # Получаем данные за предыдущий день
    prev_date = date - timedelta(days=1)
    try:
        prev_total = DayTotal.objects.get(date=prev_date)
    except DayTotal.DoesNotExist:
        prev_total = None
    
    # Рассчитываем дневные значения
    daily_data = DailyData.objects.filter(date=date)
    
    # Холодный асфальт
    cold_data = daily_data.filter(work_type_id='cold_asphalt').aggregate(
        kv_m_sum=Sum('kv_m'), tons_sum=Sum('tons')
    )
    day_total.cold_kv_m_daily = cold_data['kv_m_sum'] or 0
    day_total.cold_tons_daily = cold_data['tons_sum'] or 0
    
    # Рециклер
    recycler_data = daily_data.filter(work_type_id='recycler').aggregate(
        kv_m_sum=Sum('kv_m'), tons_sum=Sum('tons')
    )
    day_total.recycler_kv_m_daily = recycler_data['kv_m_sum'] or 0
    day_total.recycler_tons_daily = recycler_data['tons_sum'] or 0
    
    # Литой асфальт
    cast_data = daily_data.filter(work_type_id='cast_asphalt').aggregate(
        kv_m_sum=Sum('kv_m'), tons_sum=Sum('tons')
    )
    day_total.cast_kv_m_daily = cast_data['kv_m_sum'] or 0
    day_total.cast_tons_daily = cast_data['tons_sum'] or 0
    
    # Горячий асфальт (подрядчик)
    hot_contractor_data = daily_data.filter(work_type_id='hot_asphalt_contractor').aggregate(
        kv_m_sum=Sum('kv_m'), tons_sum=Sum('tons')
    )
    day_total.hot_contractor_kv_m_daily = hot_contractor_data['kv_m_sum'] or 0
    day_total.hot_contractor_tons_daily = hot_contractor_data['tons_sum'] or 0
    
    # Горячий асфальт
    hot_data = daily_data.filter(work_type_id='hot_asphalt').aggregate(
        kv_m_sum=Sum('kv_m'), tons_sum=Sum('tons')
    )
    day_total.hot_kv_m_daily = hot_data['kv_m_sum'] or 0
    day_total.hot_tons_daily = hot_data['tons_sum'] or 0
    
    # Заливка швов
    seam_data = daily_data.filter(work_type_id='seam_sealing').aggregate(
        pm_sum=Sum('kv_m')
    )
    day_total.seam_pm_daily = seam_data['pm_sum'] or 0
    
    # БЦМ
    bcm_data = daily_data.filter(work_type_id='bcm').aggregate(
        kv_m_sum=Sum('kv_m'), tons_sum=Sum('tons')
    )
    day_total.bcm_kv_m_daily = bcm_data['kv_m_sum'] or 0
    day_total.bcm_tons_daily = bcm_data['tons_sum'] or 0
    
    # Рассчитываем накопительные итоги
    if prev_total:
        day_total.cold_kv_m_accumulated = prev_total.cold_kv_m_accumulated + day_total.cold_kv_m_daily
        day_total.cold_tons_accumulated = prev_total.cold_tons_accumulated + day_total.cold_tons_daily
        day_total.recycler_kv_m_accumulated = prev_total.recycler_kv_m_accumulated + day_total.recycler_kv_m_daily
        day_total.recycler_tons_accumulated = prev_total.recycler_tons_accumulated + day_total.recycler_tons_daily
        day_total.cast_kv_m_accumulated = prev_total.cast_kv_m_accumulated + day_total.cast_kv_m_daily
        day_total.cast_tons_accumulated = prev_total.cast_tons_accumulated + day_total.cast_tons_daily
        day_total.hot_contractor_kv_m_accumulated = prev_total.hot_contractor_kv_m_accumulated + day_total.hot_contractor_kv_m_daily
        day_total.hot_contractor_tons_accumulated = prev_total.hot_contractor_tons_accumulated + day_total.hot_contractor_tons_daily
        day_total.hot_kv_m_accumulated = prev_total.hot_kv_m_accumulated + day_total.hot_kv_m_daily
        day_total.hot_tons_accumulated = prev_total.hot_tons_accumulated + day_total.hot_tons_daily
        day_total.seam_pm_accumulated = prev_total.seam_pm_accumulated + day_total.seam_pm_daily
        day_total.bcm_kv_m_accumulated = prev_total.bcm_kv_m_accumulated + day_total.bcm_kv_m_daily
        day_total.bcm_tons_accumulated = prev_total.bcm_tons_accumulated + day_total.bcm_tons_daily
    else:
        day_total.cold_kv_m_accumulated = day_total.cold_kv_m_daily
        day_total.cold_tons_accumulated = day_total.cold_tons_daily
        day_total.recycler_kv_m_accumulated = day_total.recycler_kv_m_daily
        day_total.recycler_tons_accumulated = day_total.recycler_tons_daily
        day_total.cast_kv_m_accumulated = day_total.cast_kv_m_daily
        day_total.cast_tons_accumulated = day_total.cast_tons_daily
        day_total.hot_contractor_kv_m_accumulated = day_total.hot_contractor_kv_m_daily
        day_total.hot_contractor_tons_accumulated = day_total.hot_contractor_tons_daily
        day_total.hot_kv_m_accumulated = day_total.hot_kv_m_daily
        day_total.hot_tons_accumulated = day_total.hot_tons_daily
        day_total.seam_pm_accumulated = day_total.seam_pm_daily
        day_total.bcm_kv_m_accumulated = day_total.bcm_kv_m_daily
        day_total.bcm_tons_accumulated = day_total.bcm_tons_daily
    
    # Общие итоги
    day_total.grand_total_kv_m = (
        day_total.cold_kv_m_daily + day_total.recycler_kv_m_daily + 
        day_total.cast_kv_m_daily + day_total.hot_contractor_kv_m_daily + 
        day_total.hot_kv_m_daily + day_total.bcm_kv_m_daily
    )
    day_total.grand_total_pm = day_total.seam_pm_daily
    day_total.grand_total_tons = (
        day_total.cold_tons_daily + day_total.recycler_tons_daily + 
        day_total.cast_tons_daily + day_total.hot_contractor_tons_daily + 
        day_total.hot_tons_daily + day_total.bcm_tons_daily
    )
    
    # Накопительный итог по кв.м, тоннам и п.м
    if prev_total:
        day_total.grand_total_kv_m_accumulated = prev_total.grand_total_kv_m_accumulated + day_total.grand_total_kv_m
        day_total.grand_total_tons_accumulated = prev_total.grand_total_tons_accumulated + day_total.grand_total_tons
        day_total.grand_total_pm_accumulated = prev_total.grand_total_pm_accumulated + day_total.grand_total_pm
    else:
        day_total.grand_total_kv_m_accumulated = day_total.grand_total_kv_m
        day_total.grand_total_tons_accumulated = day_total.grand_total_tons
        day_total.grand_total_pm_accumulated = day_total.grand_total_pm

    day_total.save()


# ==================== ОТЧЁТ ПО ТЕХНИКЕ ====================

def tech_view(request, date_str):
    """Просмотр отчёта по технике"""
    date = parse_date_str(date_str)
    if not date:
        messages.error(request, 'Неверный формат даты')
        return redirect('index')
    
    # Получаем данные по технике
    tech_data = get_tech_data(date)
    
    # Вычисляем итоги
    totals = calculate_tech_totals(tech_data)
    
    # Получаем дополнительные данные
    extra, _ = TechDayExtra.objects.get_or_create(date=date)
    
    # Рассчитываем накопительные данные
    accumulated = calculate_tech_accumulated(date, totals, extra)
    
    prev_date = date - timedelta(days=1)
    next_date = date + timedelta(days=1)
    
    # Получаем текущий сезон и итоги за сезон
    current_season = get_current_season(date)
    season_totals = get_season_tech_totals(current_season)
    
    # Расчет ВСЕГО техники: total_1sm + total_2sm + УРД + деж + бул + привл.тех. + с/п + П/Р
    total_1sm = totals.get('total_1sm', 0) or 0
    total_2sm = totals.get('total_2sm', 0) or 0
    total_urd = extra.urd or 0
    total_dezh = extra.dezh or 0
    total_bul = extra.bul or 0
    total_privl = extra.privl_teh or 0
    total_sp = extra.sp or 0
    total_pr = extra.pr or 0
    total_tech = total_1sm + total_2sm + total_urd + total_dezh + total_bul + total_privl + total_sp + total_pr
    
    # Загружаем динамическую технику
    dynamic_equipment = Equipment.objects.filter(is_active=True).order_by('order')
    
    # Подготавливаем display_config для каждого оборудования
    for equip in dynamic_equipment:
        equip.display_config = []
        for i, col_config in enumerate(equip.columns_config):
            shift = col_config.get('shift', 1)
            unit = col_config.get('unit', '')
            if unit:
                label = f"{shift}см {unit}"
            else:
                label = f"{shift}см"
            equip.display_config.append({
                'label': label,
                'idx': i
            })
    
    # Загружаем данные динамической техники
    org_ids = [org['org_id'] for org in tech_data['orgs']]
    dyn_data = DynamicTechData.objects.filter(
        date=date,
        organization_id__in=org_ids
    ).select_related('organization', 'equipment')
    
    # Создаем словарь данных по организациям
    dynamic_data_map = {}
    for entry in dyn_data:
        org_id = entry.organization.id
        eq_id = entry.equipment.id
        district = entry.district or ''
        
        if org_id not in dynamic_data_map:
            dynamic_data_map[org_id] = {}
        if eq_id not in dynamic_data_map[org_id]:
            dynamic_data_map[org_id][eq_id] = {}
        
        dynamic_data_map[org_id][eq_id][district] = [float(v) if v else 0 for v in entry.values]
    
    # Добавляем dynamic_data к каждой организации в tech_data
    for org in tech_data['orgs']:
        org['dynamic_data'] = dynamic_data_map.get(org['org_id'], {})
    
    return render(request, 'repairs/tech_view_dynamic.html', {
        'date': date,
        'date_str': date_str,
        'tech_data': tech_data,
        'totals': totals,
        'extra': extra,
        'accumulated': accumulated,
        'prev_date': format_date(prev_date),
        'next_date': format_date(next_date),
        'current_season': current_season,
        'season_totals': season_totals,
        'total_tech': total_tech,
        'can_edit': can_create_reports(request.user),
        'can_delete': can_delete_reports(request.user),
        'dynamic_equipment': dynamic_equipment,
    })


@require_create_permission
def tech_edit(request, date_str):
    """Редактирование отчёта по технике (для админов, модераторов и операторов)"""
    date = parse_date_str(date_str)
    if not date:
        messages.error(request, 'Неверный формат даты')
        return redirect('index')
    
    if request.method == 'POST':
        # Обработка сохранения данных по технике
        # Маппинг полей формы на поля модели
        field_mapping = {
            'pm_1sm': 'pm_1sm',
            'pm_2sm': 'pm_2sm',
            'kerher_1sm': 'kerher_1sm',
            'kerher_2sm': 'kerher_2sm',
            'ilosos_1sm': 'ilosos_1sm',
            'ilosos_2sm': 'ilosos_2sm',
            'skandia_1sm': 'skandia_1sm',
            'skandia_tn_1': 'skandia_tn_1',
            'skandia_2sm': 'skandia_2sm',
            'skandia_tn_2': 'skandia_tn_2',
            'vpm_mkm_vkm_svipper_1sm': 'vpm_mkm_vkm_svipper_1sm',
            'vpm_mkm_vkm_svipper_tn': 'vpm_mkm_vkm_svipper_tn',
            'vpm_mkm_vkm_svipper_2sm': 'vpm_mkm_vkm_svipper_2sm',
            'vpm_mkm_vkm_svipper_tn_2': 'vpm_mkm_vkm_svipper_tn_2',
            'lp_puma_1sm': 'lp_puma_1sm',
            'lp_puma_tn_1': 'lp_puma_tn_1',
            'lp_puma_2sm': 'lp_puma_2sm',
            'lp_puma_tn_2': 'lp_puma_tn_2',
            'mtz_1sm': 'mtz_1sm',
            'mtz_2sm': 'mtz_2sm',
            'pogruz_1sm': 'pogruz_1sm',
            'pogruz_2sm': 'pogruz_2sm',
            'greider_1sm': 'greider_1sm',
            'greider_2sm': 'greider_2sm',
            'kdm_1sm': 'kdm_1sm',
            'kdm_2sm': 'kdm_2sm',
            'ss1_kol': 'ss1_kol',
            'ss1_priv': 'ss1_priv',
            'ss1_m3': 'ss1_m3',
            'ss1_m3_sneg': 'ss1_m3_sneg',
            'ss1_tn': 'ss1_tn',
            'ss2_kol': 'ss2_kol',
            'ss2_priv': 'ss2_priv',
            'ss2_m3': 'ss2_m3',
            'ss2_m3_sneg': 'ss2_m3_sneg',
            'ss2_tn': 'ss2_tn',
        }
        
        for key, value in request.POST.items():
            if '__' in key and key != 'csrfmiddlewaretoken':
                # Формат: org_id__district__field или org_id____field
                parts = key.split('__')
                if len(parts) >= 3:
                    org_id = parts[0]
                    district = parts[1] if parts[1] else ''
                    field = parts[2]
                    
                    # Пропускаем checkbox поля
                    if field.startswith('checkbox_'):
                        continue
                    
                    # Получаем реальное имя поля модели
                    model_field = field_mapping.get(field, field)
                    
                    # Проверяем существование организации
                    try:
                        org = Organization.objects.get(id=org_id)
                    except Organization.DoesNotExist:
                        continue
                    
                    tech_data, created = TechData.objects.get_or_create(
                        date=date,
                        organization=org,
                        district=district,
                        defaults={
                            'pm_1sm': 0, 'pm_2sm': 0,
                            'kerher_1sm': 0, 'kerher_2sm': 0,
                            'ilosos_1sm': 0, 'ilosos_2sm': 0,
                            'skandia_1sm': 0, 'skandia_tn_1': 0, 'skandia_2sm': 0, 'skandia_tn_2': 0,
                            'vpm_mkm_vkm_svipper_1sm': 0, 'vpm_mkm_vkm_svipper_tn': 0,
                            'vpm_mkm_vkm_svipper_2sm': 0, 'vpm_mkm_vkm_svipper_tn_2': 0,
                            'lp_puma_1sm': 0, 'lp_puma_tn_1': 0, 'lp_puma_2sm': 0, 'lp_puma_tn_2': 0,
                            'mtz_1sm': 0, 'mtz_2sm': 0,
                            'pogruz_1sm': 0, 'pogruz_2sm': 0,
                            'greider_1sm': 0, 'greider_2sm': 0,
                            'kdm_1sm': 0, 'kdm_2sm': 0,
                            'ss1_kol': 0, 'ss1_priv': 0, 'ss1_m3': 0, 'ss1_m3_sneg': 0, 'ss1_tn': 0,
                            'ss2_kol': 0, 'ss2_priv': 0, 'ss2_m3': 0, 'ss2_m3_sneg': 0, 'ss2_tn': 0,
                        }
                    )
                    
                    try:
                        val = float(value) if value else 0
                        setattr(tech_data, model_field, val)
                        tech_data.save()
                    except Exception as e:
                        pass
        
        # Сохраняем дополнительные данные
        extra, _ = TechDayExtra.objects.get_or_create(date=date)
        extra.urd = float(request.POST.get('urd', 0) or 0)
        extra.dezh = float(request.POST.get('dezh', 0) or 0)
        extra.bul = float(request.POST.get('bul', 0) or 0)
        extra.privl_teh = float(request.POST.get('privl_teh', 0) or 0)
        extra.sp = float(request.POST.get('sp', 0) or 0)
        extra.pr = float(request.POST.get('pr', 0) or 0)
        extra.remont_m2_daily = float(request.POST.get('remont_m2_daily', 0) or 0)
        extra.reagent_tn_daily = float(request.POST.get('reagent_tn_daily', 0) or 0)
        extra.pgm_tn_daily = float(request.POST.get('pgm_tn_daily', 0) or 0)
        
        # Пересчитываем накопительные данные
        tech_data = get_tech_data(date)
        totals = calculate_tech_totals(tech_data)
        accumulated = calculate_tech_accumulated(date, totals, extra)
        
        extra.musor_m3_accumulated = accumulated['musor_m3_accumulated']
        extra.remont_m2_accumulated = accumulated['remont_m2_accumulated']
        extra.reagent_tn_accumulated = accumulated['reagent_tn_accumulated']
        extra.pgm_tn_accumulated = accumulated['pgm_tn_accumulated']
        extra.sneg_m3_accumulated = accumulated['sneg_m3_accumulated']
        extra.gruz_tn_accumulated = accumulated['gruz_tn_accumulated']
        extra.save()
        
        # Сохраняем данные динамической техники
        dynamic_form_data = parse_dynamic_form_data(request)
        save_dynamic_form_data(date, dynamic_form_data)
        
        messages.success(request, 'Данные по технике сохранены')
        return redirect('equipment_report_view', date_str=date_str)
    
    # GET запрос
    tech_data = get_tech_data(date)
    extra, _ = TechDayExtra.objects.get_or_create(date=date)
    
    # Получаем список организаций, которых ещё нет в отчёте
    existing_org_ids = set()
    for org in tech_data['orgs']:
        existing_org_ids.add(org['org_id'])
    
    all_organizations = Organization.objects.filter(
        is_active=True
    ).exclude(
        id__in=existing_org_ids
    ).order_by('name')
    
    # Загружаем динамическую технику
    dynamic_equipments = Equipment.objects.filter(is_active=True).order_by('order')
    
    # Подготавливаем данные для шаблона
    for eq in dynamic_equipments:
        eq.display_config = []
        for i, col_config in enumerate(eq.columns_config):
            shift = col_config.get('shift', 1)
            unit = col_config.get('unit', '')
            if unit:
                label = f"{shift}см {unit}"
            else:
                label = f"{shift}см"
            eq.display_config.append({
                'label': label,
                'idx': i
            })
    
    # Загружаем существующие данные динамической техники
    dynamic_data = get_dynamic_data_for_edit(date)
    totals = calculate_tech_totals(tech_data)
    total_tech = (
        (totals.get('total_1sm', 0) or 0)
        + (totals.get('total_2sm', 0) or 0)
        + (extra.urd or 0)
        + (extra.dezh or 0)
        + (extra.bul or 0)
        + (extra.privl_teh or 0)
        + (extra.sp or 0)
        + (extra.pr or 0)
    )
    current_season = get_current_season(date)
    prev_date = date - timedelta(days=1)
    next_date = date + timedelta(days=1)

    return render(request, 'repairs/tech_edit_dynamic.html', {
        'date': date,
        'date_str': date_str,
        'tech_data': tech_data,
        'extra': extra,
        'all_organizations': all_organizations,
        'dynamic_equipments': dynamic_equipments,
        'dynamic_data': dynamic_data,
        'totals': totals,
        'total_tech': total_tech,
        'current_season': current_season,
        'prev_date': format_date(prev_date),
        'next_date': format_date(next_date),
    })


def get_tech_data(date):
    """Получить данные по технике за день (только существующие записи)."""
    organizations = Organization.objects.filter(
        in_tech_report=True, is_active=True
    ).order_by('row_num')

    default_fields = {field: 0 for field in [
        'pm_1sm', 'pm_2sm', 'kerher_1sm', 'kerher_2sm',
        'ilosos_1sm', 'ilosos_2sm', 'skandia_1sm', 'skandia_tn_1',
        'skandia_2sm', 'skandia_tn_2', 'vpm_mkm_vkm_svipper_1sm',
        'vpm_mkm_vkm_svipper_tn', 'vpm_mkm_vkm_svipper_2sm',
        'vpm_mkm_vkm_svipper_tn_2', 'lp_puma_1sm', 'lp_puma_tn_1',
        'lp_puma_2sm', 'lp_puma_tn_2', 'mtz_1sm', 'mtz_2sm',
        'pogruz_1sm', 'pogruz_2sm', 'greider_1sm', 'greider_2sm',
        'kdm_1sm', 'kdm_2sm', 'ss1_kol', 'ss1_priv', 'ss1_m3',
        'ss1_m3_sneg', 'ss1_tn', 'ss2_kol', 'ss2_priv', 'ss2_m3',
        'ss2_m3_sneg', 'ss2_tn'
    ]}

    existing_records = {
        (r.organization_id, r.district): r
        for r in TechData.objects.filter(date=date)
    }

    result = {'date': date, 'orgs': []}
    for org in organizations:
        if org.id == 'deu1':
            # ДЭУ №1 имеет разбивку по районам
            districts_data = {}
            for district in ['Ц', 'Ж', 'З']:
                record = existing_records.get((org.id, district))
                if record is None:
                    record = TechData(
                        date=date, organization=org, district=district,
                        **default_fields
                    )
                districts_data[district] = _tech_record_to_dict(record)

            result['orgs'].append({
                'org_id': org.id,
                'org_name': org.name,
                'short_name': org.short_name,
                'has_districts': True,
                'districts': districts_data
            })
        else:
            # Остальные организации без разбивки по районам
            record = existing_records.get((org.id, ''))
            if record is None:
                record = TechData(
                    date=date, organization=org, district='',
                    **default_fields
                )

            result['orgs'].append({
                'org_id': org.id,
                'org_name': org.name,
                'short_name': org.short_name,
                'has_districts': False,
                'data': _tech_record_to_dict(record)
            })

    return result


def _tech_record_to_dict(record):
    """Преобразовать запись TechData в словарь"""
    data = {
        'pm_1sm': record.pm_1sm or 0,
        'pm_2sm': record.pm_2sm or 0,
        'kerher_1sm': record.kerher_1sm or 0,
        'kerher_2sm': record.kerher_2sm or 0,
        'ilosos_1sm': record.ilosos_1sm or 0,
        'ilosos_2sm': record.ilosos_2sm or 0,
        'skandia_1sm': record.skandia_1sm or 0,
        'skandia_tn_1': record.skandia_tn_1 or 0,
        'skandia_2sm': record.skandia_2sm or 0,
        'skandia_tn_2': record.skandia_tn_2 or 0,
        'vpm_1sm': record.vpm_mkm_vkm_svipper_1sm or 0,
        'vpm_tn': record.vpm_mkm_vkm_svipper_tn or 0,
        'vpm_2sm': record.vpm_mkm_vkm_svipper_2sm or 0,
        'vpm_tn_2': record.vpm_mkm_vkm_svipper_tn_2 or 0,
        'lp_puma_1sm': record.lp_puma_1sm or 0,
        'lp_puma_tn_1': record.lp_puma_tn_1 or 0,
        'lp_puma_2sm': record.lp_puma_2sm or 0,
        'lp_puma_tn_2': record.lp_puma_tn_2 or 0,
        'mtz_1sm': record.mtz_1sm or 0,
        'mtz_2sm': record.mtz_2sm or 0,
        'pogruz_1sm': record.pogruz_1sm or 0,
        'pogruz_2sm': record.pogruz_2sm or 0,
        'greider_1sm': record.greider_1sm or 0,
        'greider_2sm': record.greider_2sm or 0,
        'kdm_1sm': record.kdm_1sm or 0,
        'kdm_2sm': record.kdm_2sm or 0,
        'ss1_kol': record.ss1_kol or 0,
        'ss1_priv': record.ss1_priv or 0,
        'ss1_m3': record.ss1_m3 or 0,
        'ss1_m3_sneg': record.ss1_m3_sneg or 0,
        'ss1_tn': record.ss1_tn or 0,
        'ss2_kol': record.ss2_kol or 0,
        'ss2_priv': record.ss2_priv or 0,
        'ss2_m3': record.ss2_m3 or 0,
        'ss2_m3_sneg': record.ss2_m3_sneg or 0,
        'ss2_tn': record.ss2_tn or 0,
    }
    # Вычисляем итоги
    data['total_1sm'] = (
        data['pm_1sm'] + data['kerher_1sm'] + data['ilosos_1sm'] + 
        data['skandia_1sm'] + data['vpm_1sm'] + data['lp_puma_1sm'] + 
        data['mtz_1sm'] + data['pogruz_1sm'] + data['greider_1sm'] + 
        data['kdm_1sm'] + data['ss1_kol']
    )
    data['total_2sm'] = (
        data['pm_2sm'] + data['kerher_2sm'] + data['ilosos_2sm'] + 
        data['skandia_2sm'] + data['vpm_2sm'] + data['lp_puma_2sm'] + 
        data['mtz_2sm'] + data['pogruz_2sm'] + data['greider_2sm'] + 
        data['kdm_2sm'] + data['ss2_kol']
    )
    return data


def calculate_tech_totals(tech_data):
    """Вычислить итоги по технике"""
    totals = {key: 0 for key in [
        'pm_1sm', 'pm_2sm', 'kerher_1sm', 'kerher_2sm',
        'ilosos_1sm', 'ilosos_2sm', 'skandia_1sm', 'skandia_tn_1',
        'skandia_2sm', 'skandia_tn_2', 'vpm_1sm', 'vpm_tn',
        'vpm_2sm', 'vpm_tn_2', 'lp_puma_1sm', 'lp_puma_tn_1',
        'lp_puma_2sm', 'lp_puma_tn_2', 'mtz_1sm', 'mtz_2sm',
        'pogruz_1sm', 'pogruz_2sm', 'greider_1sm', 'greider_2sm',
        'kdm_1sm', 'kdm_2sm', 'ss1_kol', 'ss1_priv', 'ss1_m3',
        'ss1_m3_sneg', 'ss1_tn', 'ss2_kol', 'ss2_priv', 'ss2_m3',
        'ss2_m3_sneg', 'ss2_tn'
    ]}
    
    for org in tech_data['orgs']:
        if org.get('has_districts'):
            for district in ['Ц', 'Ж', 'З']:
                d = org['districts'][district]
                for key in totals:
                    totals[key] += d.get(key, 0) or 0
        else:
            d = org['data']
            for key in totals:
                totals[key] += d.get(key, 0) or 0
    
    # Итого по колонкам (1 см и 2 см) - сумма всех количественных показателей
    totals['total_1sm'] = (
        totals['pm_1sm'] + totals['kerher_1sm'] + totals['ilosos_1sm'] +
        totals['skandia_1sm'] + totals['vpm_1sm'] + totals['lp_puma_1sm'] +
        totals['mtz_1sm'] + totals['pogruz_1sm'] + totals['greider_1sm'] +
        totals['kdm_1sm'] + totals['ss1_kol']
    )
    totals['total_2sm'] = (
        totals['pm_2sm'] + totals['kerher_2sm'] + totals['ilosos_2sm'] +
        totals['skandia_2sm'] + totals['vpm_2sm'] + totals['lp_puma_2sm'] +
        totals['mtz_2sm'] + totals['pogruz_2sm'] + totals['greider_2sm'] +
        totals['kdm_2sm'] + totals['ss2_kol']
    )
    
    return totals


def calculate_tech_accumulated(date, totals, extra):
    """Рассчитать накопительные данные за день"""
    # Получаем данные предыдущего дня
    prev_date = date - timedelta(days=1)
    try:
        prev_extra = TechDayExtra.objects.get(date=prev_date)
    except TechDayExtra.DoesNotExist:
        prev_extra = None
    
    # Текущие значения за день
    musor_daily = totals.get('ss1_m3', 0) + totals.get('ss2_m3', 0)
    sneg_daily = totals.get('ss1_m3_sneg', 0) + totals.get('ss2_m3_sneg', 0)
    gruz_daily = (
        totals.get('skandia_tn_1', 0) + totals.get('skandia_tn_2', 0) +
        totals.get('vpm_tn', 0) + totals.get('vpm_tn_2', 0) +
        totals.get('lp_puma_tn_1', 0) + totals.get('lp_puma_tn_2', 0) +
        totals.get('ss1_tn', 0) + totals.get('ss2_tn', 0)
    )
    
    remont_daily = extra.remont_m2_daily if extra else 0
    reagent_daily = extra.reagent_tn_daily if extra else 0
    pgm_daily = extra.pgm_tn_daily if extra else 0
    
    # Накопительные итоги
    if prev_extra:
        musor_accumulated = prev_extra.musor_m3_accumulated + musor_daily
        remont_accumulated = prev_extra.remont_m2_accumulated + remont_daily
        reagent_accumulated = prev_extra.reagent_tn_accumulated + reagent_daily
        pgm_accumulated = prev_extra.pgm_tn_accumulated + pgm_daily
        sneg_accumulated = prev_extra.sneg_m3_accumulated + sneg_daily
        gruz_accumulated = prev_extra.gruz_tn_accumulated + gruz_daily
    else:
        musor_accumulated = musor_daily
        remont_accumulated = remont_daily
        reagent_accumulated = reagent_daily
        pgm_accumulated = pgm_daily
        sneg_accumulated = sneg_daily
        gruz_accumulated = gruz_daily
    
    return {
        'musor_m3_daily': musor_daily,
        'remont_m2_daily': remont_daily,
        'reagent_tn_daily': reagent_daily,
        'pgm_tn_daily': pgm_daily,
        'sneg_m3_daily': sneg_daily,
        'gruz_tn_daily': gruz_daily,
        'musor_m3_accumulated': musor_accumulated,
        'remont_m2_accumulated': remont_accumulated,
        'reagent_tn_accumulated': reagent_accumulated,
        'pgm_tn_accumulated': pgm_accumulated,
        'sneg_m3_accumulated': sneg_accumulated,
        'gruz_tn_accumulated': gruz_accumulated,
    }


# ==================== API ====================

def _delete_report_bundle(date):
    DailyData.objects.filter(date=date).delete()
    DayTotal.objects.filter(date=date).delete()
    TechData.objects.filter(date=date).delete()
    TechDayExtra.objects.filter(date=date).delete()
    DynamicTechData.objects.filter(date=date).delete()
    DailyReport.objects.filter(date=date).delete()
    DayExcludedOrganization.objects.filter(date=date).delete()
    GarbageEntry.objects.filter(report__date=date).delete()
    GarbageReport.objects.filter(date=date).delete()


def _delete_report_bundle_by_kind(date, kind):
    kind = (kind or '').strip()
    if kind == 'day':
        DailyData.objects.filter(date=date).delete()
        DayTotal.objects.filter(date=date).delete()
        DayExcludedOrganization.objects.filter(date=date).delete()
    elif kind in {'tech', 'tech_old', 'tech_new'}:
        TechData.objects.filter(date=date).delete()
        TechDayExtra.objects.filter(date=date).delete()
        DynamicTechData.objects.filter(date=date).delete()
        DailyReport.objects.filter(date=date).delete()
    elif kind == 'garbage':
        GarbageEntry.objects.filter(report__date=date).delete()
        GarbageReport.objects.filter(date=date).delete()
    else:
        _delete_report_bundle(date)


@require_delete_permission
@require_POST
def delete_tech_day(request, date_str):
    """Удалить данные по технике за день (только для админов и модераторов)"""
    date = parse_date_str(date_str)
    if not date:
        return JsonResponse({'success': False, 'message': 'Неверный формат даты'})

    TechData.objects.filter(date=date).delete()
    TechDayExtra.objects.filter(date=date).delete()

    return JsonResponse({
        'success': True,
        'message': f'Данные по технике за {date_str} удалены',
        'redirect': '/'
    })


@login_required
def tables_view(request):
    """Страница выбора таблицы для операторов"""
    return render(request, 'repairs/tables.html')


def reports_list(request):
    """Список отчётов (ямочный ремонт + техника)"""
    from django.db.models import Sum

    # Все даты с ямочным ремонтом (только с ненулевыми данными)
    road_dates = set(DailyData.objects.exclude(kv_m=0, tons=0).values_list('date', flat=True).distinct())
    # Все даты с техникой (только отчёты с заполненными ячейками)
    equip_dates = set(DailyReport.objects.filter(
        id__in=ReportEntry.objects.values('report_id')
    ).values_list('date', flat=True).distinct())

    # Только даты с ненулевыми данными по старой технике
    tech_numeric_fields = [
        'pm_1sm', 'pm_2sm', 'kerher_1sm', 'kerher_2sm',
        'ilosos_1sm', 'ilosos_2sm', 'skandia_1sm', 'skandia_tn_1',
        'skandia_2sm', 'skandia_tn_2', 'vpm_mkm_vkm_svipper_1sm',
        'vpm_mkm_vkm_svipper_tn', 'vpm_mkm_vkm_svipper_2sm',
        'vpm_mkm_vkm_svipper_tn_2', 'lp_puma_1sm', 'lp_puma_tn_1',
        'lp_puma_2sm', 'lp_puma_tn_2', 'mtz_1sm', 'mtz_2sm',
        'pogruz_1sm', 'pogruz_2sm', 'greider_1sm', 'greider_2sm',
        'kdm_1sm', 'kdm_2sm', 'ss1_kol', 'ss1_priv', 'ss1_m3',
        'ss1_m3_sneg', 'ss1_tn', 'ss2_kol', 'ss2_priv', 'ss2_m3',
        'ss2_m3_sneg', 'ss2_tn'
    ]
    tech_zero_kwargs = {field: 0 for field in tech_numeric_fields}
    tech_dates = set(TechData.objects.exclude(**tech_zero_kwargs).values_list('date', flat=True).distinct())

    garbage_dates_set = set(GarbageReport.objects.filter(
        id__in=GarbageEntry.objects.values('report_id')
    ).values_list('date', flat=True).distinct())
    all_dates_set = sorted(road_dates | equip_dates | tech_dates | garbage_dates_set, reverse=True)

    # Один запрос на все агрегаты вместо цикла
    agg_map = {
        item['date']: item
        for item in DailyData.objects.filter(date__in=all_dates_set).values('date').annotate(
            kv_m=Sum('kv_m'), tons=Sum('tons')
        )
    }
    tech_or_equip_dates = tech_dates | equip_dates

    result_dates = []
    for d in all_dates_set:
        agg = agg_map.get(d, {})
        result_dates.append({
            'date_str': format_date(d),
            'kv_m': agg.get('kv_m') or 0,
            'tons': agg.get('tons') or 0,
            'has_day': d in road_dates,
            'has_tech': d in tech_or_equip_dates,
            'has_garbage': d in garbage_dates_set,
        })

    return render(request, 'repairs/reports.html', {
        'all_dates': result_dates,
    })


@require_edit_permission
@require_edit_permission
def organizations_list(request):
    """Список организаций"""
    from django.db.models import Max
    
    if request.method == 'POST':
        action = request.POST.get('action')

        if action == 'activate' or action == 'deactivate':
            # Активация/деактивация организации
            org_id = request.POST.get('org_id')
            if org_id is not None:
                try:
                    org = Organization.objects.get(id=org_id)
                    org.is_active = (action == 'activate')
                    org.save()
                    status = 'активирована' if org.is_active else 'деактивирована'
                    messages.success(request, f'Организация "{org.short_name}" {status}')
                except Organization.DoesNotExist:
                    messages.error(request, 'Организация не найдена')
            return redirect('organizations')

        elif action == 'edit':
            org_id = request.POST.get('org_id')
            name = request.POST.get('name', '').strip()
            short_name = request.POST.get('short_name', '').strip()
            row_num = request.POST.get('row_num', '').strip()
            in_tech_report = request.POST.get('in_tech_report') == 'on'
            has_sub_rows = request.POST.get('has_sub_rows') == 'on'
            if org_id is not None and name and short_name and row_num:
                try:
                    org = Organization.objects.get(id=org_id)
                    org.name = name
                    org.short_name = short_name
                    org.row_num = int(row_num)
                    org.in_tech_report = in_tech_report
                    org.has_sub_rows = has_sub_rows
                    org.save()
                    messages.success(request, f'Организация "{org.short_name}" обновлена')
                except Organization.DoesNotExist:
                    messages.error(request, 'Организация не найдена')
            else:
                messages.error(request, 'Заполните все обязательные поля')
            return redirect('organizations')

        elif action == 'delete':
            org_id = request.POST.get('org_id')
            if org_id is not None:
                try:
                    org = Organization.objects.get(id=org_id)
                    org.delete()
                    messages.success(request, f'Организация "{org.short_name}" удалена')
                except Organization.DoesNotExist:
                    messages.error(request, 'Организация не найдена')
            return redirect('organizations')

        else:
            # Добавление новой организации
            name = request.POST.get('name', '').strip()
            short_name = request.POST.get('short_name', '').strip()
            org_id = request.POST.get('org_id', '').strip()
            row_num = request.POST.get('row_num', '').strip()
            in_tech_report = request.POST.get('in_tech_report') == 'on'
            has_sub_rows = request.POST.get('has_sub_rows') == 'on'

            if name and short_name and org_id and row_num:
                try:
                    Organization.objects.create(
                        id=org_id,
                        name=name,
                        short_name=short_name,
                        row_num=int(row_num),
                        in_tech_report=in_tech_report,
                        has_sub_rows=has_sub_rows,
                        is_active=True
                    )
                    messages.success(request, f'Организация "{name}" добавлена')
                except Exception as e:
                    messages.error(request, f'Ошибка добавления: {str(e)}')
            else:
                messages.error(request, 'Заполните все обязательные поля')
            return redirect('organizations')
    
    organizations = Organization.objects.all().order_by('row_num')
    
    # Получаем следующий порядковый номер
    max_row = Organization.objects.aggregate(Max('row_num'))['row_num__max']
    next_row_num = (max_row or 0) + 1
    
    return render(request, 'repairs/organizations.html', {
        'organizations': organizations,
        'next_row_num': next_row_num
    })


@require_edit_permission
def seasons_list(request):
    """Управление сезонами (только для админов и модераторов)"""
    from django.utils.dateparse import parse_date
    from django.utils import timezone

    # Автозакрытие просроченных сезонов
    today = timezone.now().date()
    overdue = Season.objects.filter(is_active=True, is_closed=False, end_date__lt=today)
    for season in overdue:
        season.is_closed = True
        season.is_active = False
        season.closed_at = timezone.now()
        season.save()
        messages.info(request, f'Сезон "{season.name}" автоматически закрыт')

    if request.method == 'POST':
        action = request.POST.get('action')

        if action == 'create':
            name = request.POST.get('name', '').strip()
            start_date_str = request.POST.get('start_date', '').strip()
            end_date_str = request.POST.get('end_date', '').strip()

            if name and start_date_str and end_date_str:
                try:
                    start_date = parse_date(start_date_str)
                    end_date = parse_date(end_date_str)
                    Season.objects.create(
                        name=name,
                        start_date=start_date,
                        end_date=end_date,
                        is_active=True
                    )
                    messages.success(request, f'Сезон "{name}" создан')
                except Exception as e:
                    messages.error(request, f'Ошибка создания сезона: {str(e)}')
            else:
                messages.error(request, 'Заполните все поля')

        elif action == 'activate':
            season_id = request.POST.get('season_id')
            try:
                season = Season.objects.get(id=season_id)
                if season.is_closed:
                    messages.error(request, 'Нельзя активировать закрытый сезон')
                else:
                    Season.objects.all().update(is_active=False)
                    season.is_active = True
                    season.save()
                    messages.success(request, f'Сезон "{season.name}" активирован')
            except Season.DoesNotExist:
                messages.error(request, 'Сезон не найден')

        elif action == 'edit':
            season_id = request.POST.get('season_id')
            name = request.POST.get('name', '').strip()
            start_date_str = request.POST.get('start_date', '').strip()
            end_date_str = request.POST.get('end_date', '').strip()
            try:
                season = Season.objects.get(id=season_id)
                if season.is_closed:
                    messages.error(request, 'Нельзя редактировать закрытый сезон')
                elif name and start_date_str and end_date_str:
                    start_date = parse_date(start_date_str)
                    end_date = parse_date(end_date_str)
                    season.name = name
                    season.start_date = start_date
                    season.end_date = end_date
                    season.save()
                    messages.success(request, f'Сезон "{name}" обновлён')
                else:
                    messages.error(request, 'Заполните все поля')
            except Season.DoesNotExist:
                messages.error(request, 'Сезон не найден')

        elif action == 'delete':
            season_id = request.POST.get('season_id')
            try:
                season = Season.objects.get(id=season_id)
                name = season.name
                season.delete()
                messages.success(request, f'Сезон "{name}" удалён')
            except Season.DoesNotExist:
                messages.error(request, 'Сезон не найден')

        elif action == 'close':
            season_id = request.POST.get('season_id')
            try:
                season = Season.objects.get(id=season_id)
                if season.is_closed:
                    messages.error(request, 'Сезон уже закрыт')
                else:
                    season.is_closed = True
                    season.is_active = False
                    season.closed_at = timezone.now()
                    season.save()
                    messages.success(request, f'Сезон "{season.name}" закрыт')
            except Season.DoesNotExist:
                messages.error(request, 'Сезон не найден')

        return redirect('seasons_list')

    seasons = Season.objects.all().order_by('-start_date')
    return render(request, 'repairs/seasons.html', {
        'seasons': seasons,
    })


@login_required
def season_report_download(request, season_id):
    """Скачать отчёт за сезон в Excel"""
    from .season_report import export_season_report_xlsx
    season = get_object_or_404(Season, pk=season_id)

    wb = export_season_report_xlsx(season)

    output = BytesIO()
    wb.save(output)
    output.seek(0)

    response = HttpResponse(
        output.read(),
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )
    response['Content-Disposition'] = f'attachment; filename="Отчёт_{season.name}.xlsx"'
    return response


# ==================== API для редактирования ямочного ремонта ====================

def api_available_orgs(request, date_str):
    """Получить список организаций, которых ещё нет в отчёте за день"""
    date = parse_date_str(date_str)
    if not date:
        return JsonResponse({'success': False, 'message': 'Неверный формат даты'})
    
    # Получаем организации, которые уже есть в отчёте за этот день
    existing_orgs = DailyData.objects.filter(
        date=date
    ).values_list('organization_id', flat=True).distinct()
    
    # Получаем организации, которых ещё нет (исключая Гормост и Платные)
    available = Organization.objects.filter(
        is_active=True
    ).exclude(
        id__in=list(existing_orgs)
    ).exclude(
        id__in=['gormost', 'platnye']
    ).order_by('row_num')
    
    orgs_list = [{'id': org.id, 'name': org.name} for org in available]
    return JsonResponse({'orgs': orgs_list})


@require_edit_permission
@require_POST
def api_add_org_to_day(request, date_str):
    """Добавить организацию в отчёт за день (только для админов и модераторов)"""
    from .models import DayExcludedOrganization
    
    date = parse_date_str(date_str)
    if not date:
        return JsonResponse({'success': False, 'message': 'Неверный формат даты'})
    
    org_id = request.POST.get('org_id')
    if not org_id:
        return JsonResponse({'success': False, 'message': 'Не указана организация'})
    
    try:
        org = Organization.objects.get(id=org_id)
        work_types = WorkType.objects.all()
        
        # Удаляем из списка исключённых (если была исключена)
        DayExcludedOrganization.objects.filter(date=date, organization=org).delete()
        
        # Создаём пустые записи для всех типов работ
        for work_type in work_types:
            DailyData.objects.get_or_create(
                date=date,
                organization=org,
                work_type=work_type,
                defaults={'kv_m': 0, 'tons': 0, 'streets': ''}
            )
        
        return JsonResponse({'success': True})
    except Organization.DoesNotExist:
        return JsonResponse({'success': False, 'message': 'Организация не найдена'})


@require_delete_permission
@require_POST
def api_delete_day_rows(request, date_str):
    """Удалить выбранные строки из отчёта за день (только для админов и модераторов)"""
    from .models import DayExcludedOrganization
    
    date = parse_date_str(date_str)
    if not date:
        return JsonResponse({'success': False, 'message': 'Неверный формат даты'})
    
    org_ids = request.POST.getlist('org_ids[]')
    
    if not org_ids:
        return JsonResponse({'success': False, 'message': 'Не выбраны организации'})
    
    # Удаляем данные за день для выбранных организаций
    DailyData.objects.filter(date=date, organization_id__in=org_ids).delete()
    
    # Добавляем организации в список исключённых для этого дня
    for org_id in org_ids:
        DayExcludedOrganization.objects.get_or_create(
            date=date,
            organization_id=org_id,
            defaults={'excluded_by': request.user}
        )
    
    return JsonResponse({'success': True, 'message': 'Строки удалены'})


@login_required
@require_POST
def api_create_organization(request, date_str):
    """Создать новую организацию и добавить в отчёт"""
    if not can_create_reports(request.user):
        return JsonResponse({'success': False, 'message': 'Нет прав'})
    
    date = parse_date_str(date_str)
    if not date:
        return JsonResponse({'success': False, 'message': 'Неверный формат даты'})
    
    org_id = request.POST.get('org_id', '').strip()
    org_name = request.POST.get('org_name', '').strip()
    org_short_name = request.POST.get('org_short_name', '').strip() or org_name
    
    if not org_id or not org_name:
        return JsonResponse({'success': False, 'message': 'ID и название обязательны'})
    
    # Проверяем нет ли уже такой организации
    if Organization.objects.filter(id=org_id).exists():
        return JsonResponse({'success': False, 'message': 'Организация с таким ID уже существует'})
    
    if Organization.objects.filter(name=org_name).exists():
        return JsonResponse({'success': False, 'message': 'Организация с таким названием уже существует'})
    
    try:
        # Получаем максимальный row_num
        from django.db.models import Max
        max_row_num = Organization.objects.aggregate(Max('row_num'))['row_num__max'] or 0
        
        # Создаем организацию
        org = Organization.objects.create(
            id=org_id,
            name=org_name,
            short_name=org_short_name,
            row_num=max_row_num + 1,
            is_active=True,
            in_tech_report=True
        )
        
        # Создаём пустые записи для всех типов работ
        work_types = WorkType.objects.all()
        for work_type in work_types:
            DailyData.objects.get_or_create(
                date=date,
                organization=org,
                work_type=work_type,
                defaults={'kv_m': 0, 'tons': 0, 'streets': ''}
            )
        
        return JsonResponse({'success': True, 'message': 'Организация создана'})
    except Exception as e:
        return JsonResponse({'success': False, 'message': str(e)})




@require_delete_permission
@require_POST
def api_delete_report(request, date_str):
    """Удалить отчёт за день полностью (ямочный ремонт + техника) - только для админов и модераторов"""
    date = parse_date_str(date_str)
    if not date:
        return JsonResponse({'success': False, 'message': 'Неверный формат даты'})

    with transaction.atomic():
        _delete_report_bundle(date)

    return JsonResponse({
        'success': True,
        'message': f'Отчёт за {date_str} полностью удалён'
    })


@require_delete_permission
@require_POST
def api_delete_report_part(request, date_str):
    """Удалить только часть отчёта за день."""
    date = parse_date_str(date_str)
    if not date:
        return JsonResponse({'success': False, 'message': 'Неверный формат даты'})

    kind = request.POST.get('kind', '')
    if kind not in {'day', 'tech', 'tech_old', 'tech_new', 'garbage'}:
        return JsonResponse({'success': False, 'message': 'Не указан тип удаления'})

    with transaction.atomic():
        _delete_report_bundle_by_kind(date, kind)

    messages = {
        'day': 'Ямочный отчёт удалён',
        'tech': 'Отчёт по технике удалён',
        'tech_old': 'Старая техника удалена',
        'tech_new': 'Отчёт по технике удалён',
        'garbage': 'Отчёт по мусору удалён',
    }

    return JsonResponse({
        'success': True,
        'message': messages[kind],
        'kind': kind,
    })


@require_delete_permission
@require_POST
def api_delete_reports(request):
    """Удалить несколько отчётов за разные даты"""
    date_strs = request.POST.getlist('date_strs[]') or request.POST.getlist('date_strs')
    if not date_strs:
        return JsonResponse({'success': False, 'message': 'Не выбраны отчёты'})

    seen = set()
    dates = []
    for date_str in date_strs:
        if date_str in seen:
            continue
        seen.add(date_str)
        date = parse_date_str(date_str)
        if not date:
            return JsonResponse({'success': False, 'message': f'Неверный формат даты: {date_str}'})
        dates.append((date_str, date))

    with transaction.atomic():
        for _, date in dates:
            _delete_report_bundle(date)

    return JsonResponse({
        'success': True,
        'message': f'Удалено отчётов: {len(dates)}',
        'deleted_count': len(dates),
    })


# ==================== ЭКСПОРТ В EXCEL ====================

def export_tech_excel(request, date_str):
    """Экспорт отчёта по технике в Excel (новая система)"""
    date = parse_date_str(date_str)
    if not date:
        messages.error(request, 'Неверный формат даты')
        return redirect('index')

    report = DailyReport.objects.filter(date=date).first()
    if not report:
        messages.error(request, f'Отчёт за {date_str} не найден')
        return redirect('index')

    from repairs.export_equipment_xlsx import build_report_xlsx
    wb = build_report_xlsx(report)

    response = HttpResponse(
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )
    response['Content-Disposition'] = f'attachment; filename="Техника_{date_str}.xlsx"'
    wb.save(response)
    return response


def export_day_excel(request, date_str):
    """Экспорт отчёта по ямочному ремонту в Excel"""
    date = parse_date_str(date_str)
    if not date:
        messages.error(request, 'Неверный формат даты')
        return redirect('index')
    
    # Получаем данные (как в day_view)
    day_total, _ = DayTotal.objects.get_or_create(date=date)
    
    data = []
    organizations = Organization.objects.filter(
        is_active=True
    ).exclude(
        id__in=['gormost', 'platnye']
    ).order_by('row_num')
    work_types = list(WorkType.objects.all().order_by('row_num'))

    existing_export_data = {
        (dd.organization_id, dd.work_type_id): dd
        for dd in DailyData.objects.filter(date=date).select_related('organization', 'work_type')
    }

    for org in organizations:
        org_data = {
            'organization': org,
            'works': []
        }
        for work_type in work_types:
            key = (org.id, work_type.id)
            if key in existing_export_data:
                work_data = existing_export_data[key]
            else:
                work_data, _ = DailyData.objects.get_or_create(
                    date=date,
                    organization=org,
                    work_type=work_type,
                    defaults={'kv_m': 0, 'tons': 0, 'streets': ''}
                )
            org_data['works'].append({
                'work_type': work_type,
                'data': work_data
            })
        data.append(org_data)
    
    output = export_day_to_excel(date, data, day_total)
    
    response = HttpResponse(
        output.read(),
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )
    response['Content-Disposition'] = f'attachment; filename="Ямочный_ремонт_{date_str}.xlsx"'
    return response


# ==================== API для техники (удаление/добавление) ====================

def api_available_tech_orgs(request, date_str):
    """Получить список организаций техники, которых ещё нет в отчёте за день"""
    date = parse_date_str(date_str)
    if not date:
        return JsonResponse({'success': False, 'message': 'Неверный формат даты'})
    
    # Получаем организации, которые уже есть в отчёте за этот день
    existing_orgs = TechData.objects.filter(
        date=date
    ).values_list('organization_id', flat=True).distinct()
    
    # Получаем организации, которых ещё нет
    available = Organization.objects.filter(
        in_tech_report=True,
        is_active=True
    ).exclude(
        id__in=list(existing_orgs)
    ).order_by('row_num')
    
    orgs_list = [{'id': org.id, 'name': org.name} for org in available]
    return JsonResponse({'orgs': orgs_list})


@login_required
@require_POST
def api_add_org_to_tech(request, date_str):
    """Добавить организацию в отчёт по технике"""
    if not can_create_reports(request.user):
        return JsonResponse({'success': False, 'message': 'Нет прав'})

    date = parse_date_str(date_str)
    if not date:
        return JsonResponse({'success': False, 'message': 'Неверный формат даты'})

    org_id = request.POST.get('org_id')
    if not org_id:
        return JsonResponse({'success': False, 'message': 'Не указана организация'})

    try:
        org = Organization.objects.get(id=org_id)

        # Для ДЭУ №1 создаём записи по районам
        if org.id == 'deu1':
            districts = ['Ц', 'Ж', 'З']
        else:
            districts = ['']

        defaults = {field: 0 for field in [
            'pm_1sm', 'pm_2sm', 'kerher_1sm', 'kerher_2sm',
            'ilosos_1sm', 'ilosos_2sm', 'skandia_1sm', 'skandia_tn_1',
            'skandia_2sm', 'skandia_tn_2', 'vpm_mkm_vkm_svipper_1sm',
            'vpm_mkm_vkm_svipper_tn', 'vpm_mkm_vkm_svipper_2sm',
            'vpm_mkm_vkm_svipper_tn_2', 'lp_puma_1sm', 'lp_puma_tn_1',
            'lp_puma_2sm', 'lp_puma_tn_2', 'mtz_1sm', 'mtz_2sm',
            'pogruz_1sm', 'pogruz_2sm', 'greider_1sm', 'greider_2sm',
            'kdm_1sm', 'kdm_2sm', 'ss1_kol', 'ss1_priv', 'ss1_m3',
            'ss1_m3_sneg', 'ss1_tn', 'ss2_kol', 'ss2_priv', 'ss2_m3',
            'ss2_m3_sneg', 'ss2_tn'
        ]}

        for district in districts:
            TechData.objects.get_or_create(
                date=date,
                organization=org,
                district=district,
                defaults=defaults,
            )

        return JsonResponse({'success': True})
    except Organization.DoesNotExist:
        return JsonResponse({'success': False, 'message': 'Организация не найдена'})


@login_required
@require_POST
def api_create_organization_tech(request, date_str):
    """Создать новую организацию и добавить в отчёт по технике"""
    if not can_create_reports(request.user):
        return JsonResponse({'success': False, 'message': 'Нет прав'})
    
    date = parse_date_str(date_str)
    if not date:
        return JsonResponse({'success': False, 'message': 'Неверный формат даты'})
    
    org_id = request.POST.get('org_id', '').strip()
    org_name = request.POST.get('org_name', '').strip()
    org_short_name = request.POST.get('org_short_name', '').strip() or org_name
    
    if not org_id or not org_name:
        return JsonResponse({'success': False, 'message': 'ID и название обязательны'})
    
    if not re.match(r'^[a-zA-Z0-9_]+$', org_id):
        return JsonResponse({'success': False, 'message': 'ID должен содержать только латинские буквы, цифры и подчеркивания'})
    
    # Проверяем нет ли уже такой организации
    if Organization.objects.filter(id=org_id).exists():
        return JsonResponse({'success': False, 'message': 'Организация с таким ID уже существует'})
    
    if Organization.objects.filter(name=org_name).exists():
        return JsonResponse({'success': False, 'message': 'Организация с таким названием уже существует'})
    
    try:
        # Получаем максимальный row_num
        from django.db.models import Max
        max_row_num = Organization.objects.aggregate(Max('row_num'))['row_num__max'] or 0
        
        # Создаем организацию
        org = Organization.objects.create(
            id=org_id,
            name=org_name,
            short_name=org_short_name,
            row_num=max_row_num + 1,
            is_active=True,
            in_tech_report=True
        )
        
        # Создаём пустые записи для отчёта по технике
        TechData.objects.get_or_create(
            date=date,
            organization=org,
            district='',
            defaults={field: 0 for field in [
                'pm_1sm', 'pm_2sm', 'kerher_1sm', 'kerher_2sm',
                'ilosos_1sm', 'ilosos_2sm', 'skandia_1sm', 'skandia_tn_1',
                'skandia_2sm', 'skandia_tn_2', 'vpm_mkm_vkm_svipper_1sm',
                'vpm_mkm_vkm_svipper_tn', 'vpm_mkm_vkm_svipper_2sm',
                'vpm_mkm_vkm_svipper_tn_2', 'lp_puma_1sm', 'lp_puma_tn_1',
                'lp_puma_2sm', 'lp_puma_tn_2', 'mtz_1sm', 'mtz_2sm',
                'pogruz_1sm', 'pogruz_2sm', 'greider_1sm', 'greider_2sm',
                'kdm_1sm', 'kdm_2sm', 'ss1_kol', 'ss1_priv', 'ss1_m3',
                'ss1_m3_sneg', 'ss1_tn', 'ss2_kol', 'ss2_priv', 'ss2_m3',
                'ss2_m3_sneg', 'ss2_tn'
            ]}
        )
        
        return JsonResponse({'success': True, 'message': 'Организация создана'})
    except Exception as e:
        return JsonResponse({'success': False, 'message': str(e)})


@require_delete_permission
@require_POST
def api_delete_tech_rows(request, date_str):
    """Удалить выбранные строки из отчёта по технике (только для админов и модераторов)"""
    date = parse_date_str(date_str)
    if not date:
        return JsonResponse({'success': False, 'message': 'Неверный формат даты'})
    
    org_ids = request.POST.getlist('org_ids[]')
    
    if not org_ids:
        return JsonResponse({'success': False, 'message': 'Не выбраны организации'})
    
    # Удаляем данные по технике для выбранных организаций
    TechData.objects.filter(date=date, organization_id__in=org_ids).delete()
    
    return JsonResponse({'success': True, 'message': 'Строки удалены'})


@login_required
@require_POST
def api_save_org_data(request, date_str):
    """Сохранить данные одной организации (для автосохранения)"""
    date = parse_date_str(date_str)
    if not date:
        return JsonResponse({'success': False, 'message': 'Неверный формат даты'})
    
    org_id = request.POST.get('org_id')
    if not org_id:
        return JsonResponse({'success': False, 'message': 'Не указана организация'})
    
    try:
        # Получаем все типы работ
        work_types = WorkType.objects.all()
        
        for work_type in work_types:
            # Получаем данные из POST
            kv_m_key = f'kv_m_{org_id}_{work_type.id}'
            tons_key = f'tons_{org_id}_{work_type.id}'
            streets_key = f'streets_{org_id}_{work_type.id}'
            
            kv_m = request.POST.get(kv_m_key, '').replace(',', '.')
            tons = request.POST.get(tons_key, '').replace(',', '.') if work_type.has_tons else None
            streets = request.POST.get(streets_key, '')
            
            # Обновляем или создаём запись
            defaults = {
                'kv_m': float(kv_m) if kv_m else 0,
                'streets': streets,
            }
            if work_type.has_tons and tons:
                defaults['tons'] = float(tons)
            else:
                defaults['tons'] = 0
            
            DailyData.objects.update_or_create(
                date=date,
                organization_id=org_id,
                work_type=work_type,
                defaults=defaults
            )
        
        # Обновляем итоги
        calculate_day_totals(date)
        
        return JsonResponse({'success': True, 'message': 'Данные сохранены'})
    except Exception as e:
        return JsonResponse({'success': False, 'message': str(e)})


@login_required
@require_POST
def api_save_contractor(request, date_str):
    """Сохранить название подрядчика"""
    date = parse_date_str(date_str)
    if not date:
        return JsonResponse({'success': False, 'message': 'Неверный формат даты'})
    
    contractor_name = request.POST.get('contractor_name', '').strip()
    
    try:
        day_total, _ = DayTotal.objects.get_or_create(date=date)
        day_total.contractor_name = contractor_name
        day_total.save()
        
        return JsonResponse({'success': True, 'message': 'Название подрядчика сохранено'})
    except Exception as e:
        return JsonResponse({'success': False, 'message': str(e)})


# ==================== API для динамической техники ====================

def api_equipment_structure(request):
    """API: структура динамического оборудования"""
    return JsonResponse({'equipments': get_equipment_structure()})


def api_equipment_data(request, date_str):
    """API: данные по оборудованию за дату"""
    date = parse_date_str(date_str)
    if not date:
        try:
            date = datetime.strptime(date_str, '%Y-%m-%d').date()
        except ValueError:
            return JsonResponse({'error': 'Неверный формат даты'}, status=400)
    
    data_entries = DynamicTechData.objects.filter(date=date).select_related('organization', 'equipment')
    
    result = {}
    for entry in data_entries:
        if entry.district:
            key = f"{entry.organization.id}_{entry.district}_{entry.equipment.id}"
        else:
            key = f"{entry.organization.id}__{entry.equipment.id}"
        
        values = [float(v) if v else 0 for v in entry.values]
        result[key] = values
    
    return JsonResponse({'date': date_str, 'data': result})


@require_POST
def api_equipment_save(request, date_str):
    """API: сохранить данные оборудования (AJAX)"""
    date = parse_date_str(date_str)
    if not date:
        try:
            date = datetime.strptime(date_str, '%Y-%m-%d').date()
        except ValueError:
            return JsonResponse({'error': 'Неверный формат даты'}, status=400)
    
    import json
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
                date=date,
                organization=organization,
                equipment=equipment,
                district=district,
                defaults={'values': values}
            )
            saved_count += 1
        except (Organization.DoesNotExist, Equipment.DoesNotExist):
            continue
    
    return JsonResponse({'saved': saved_count, 'date': date_str})


# ==================== НОВАЯ СИСТЕМА УЧЁТА ТЕХНИКИ ====================

def _add_org_to_report(report, org, equipments):
    """Создать пустые записи для организации во всей технике."""
    sub_rows = org.get_sub_rows()
    for eq in equipments:
        if eq.equipment_type in ('standard', 'custom'):
            for col in eq.columns.all():
                for sr in sub_rows:
                    ReportEntry.objects.get_or_create(
                        report=report, organization=org, sub_row=sr,
                        equipment=eq, equipment_column=col,
                        shift=col.shift,
                        defaults={'value': None}
                    )
        else:
            for subcat in eq.subcategories.all():
                for shift in [1, 2]:
                    for sr in sub_rows:
                        ReportEntry.objects.get_or_create(
                            report=report, organization=org, sub_row=sr,
                            equipment=eq, subcategory=subcat, shift=shift,
                            defaults={'value': None}
                        )


def _build_equipment_rows(report, orgs, equipments):
    """Построить строки таблицы для отчёта по технике."""
    # Загружаем ВСЕ записи за один запрос
    all_entries = ReportEntry.objects.filter(report=report).select_related(
        'organization', 'equipment', 'equipment_column', 'subcategory'
    )
    # Индексируем по ключу для быстрого доступа
    entry_map = {}
    for e in all_entries:
        key = (e.organization_id, e.sub_row, e.equipment_id,
               e.equipment_column_id, e.subcategory_id, e.shift)
        entry_map[key] = e

    rows = []
    for org in orgs:
        sub_rows = org.get_sub_rows()
        first_sr = sub_rows[0] if sub_rows else ''
        for sr in sub_rows:
            row = {'organization': org, 'sub_row': sr, 'cells': [], 'first_sub_row': first_sr}
            for eq in equipments:
                if eq.equipment_type in ('standard', 'custom'):
                    for col in eq.columns.all():
                        key = (org.id, sr, eq.id, col.id, None, col.shift)
                        entry = entry_map.get(key)
                        row['cells'].append({
                            'value': float(entry.value) if entry and entry.value is not None else '',
                            'eq_id': eq.id,
                            'col_id': col.id,
                            'subcat_id': None,
                            'shift': col.shift,
                            'count_in_total': getattr(col, 'count_in_total', True),
                        })
                else:
                    subcats = list(eq.subcategories.all())
                    for shift in [1, 2]:
                        for subcat in subcats:
                            key = (org.id, sr, eq.id, None, subcat.id, shift)
                            entry = entry_map.get(key)
                            row['cells'].append({
                                'value': float(entry.value) if entry and entry.value is not None else '',
                                'eq_id': eq.id,
                                'col_id': None,
                                'subcat_id': subcat.id,
                                'shift': shift,
                                'count_in_total': getattr(subcat, 'count_in_total', True),
                            })
            row['row_total_1'] = sum(c['value'] for c in row['cells'] if c['value'] not in ('', None) and c.get('shift') == 1 and c.get('count_in_total', True))
            row['row_total_2'] = sum(c['value'] for c in row['cells'] if c['value'] not in ('', None) and c.get('shift') == 2 and c.get('count_in_total', True))
            rows.append(row)
    return rows


@login_required
def equipment_report_view(request, date_str):
    """Просмотр отчёта по новой системе техники (EquipmentNew + ReportEntry)"""
    date = parse_date_str(date_str)
    if not date:
        messages.error(request, 'Неверный формат даты')
        return redirect('index')

    report, _ = DailyReport.objects.get_or_create(date=date)

    # В режиме просмотра не создаём пустые записи — показываем только существующие данные
    eq_ids = set(ReportEntry.objects.filter(report=report).values_list('equipment_id', flat=True))
    equipments = EquipmentNew.objects.filter(is_active=True, id__in=eq_ids).prefetch_related('columns', 'subcategories').order_by('order')
    org_ids = set(ReportEntry.objects.filter(report=report).values_list('organization_id', flat=True))
    orgs = Organization.objects.filter(id__in=org_ids).order_by('row_num')

    rows = _build_equipment_rows(report, orgs, equipments)
    extra = _build_equipment_extra_context(getattr(report, 'extra', None))

    # Накопительно: ищем ближайший предыдущий отчёт с extra
    extra_accumulated = {}
    prev_extra_obj = None
    prev_rpt = DailyReport.objects.filter(date__lt=date).select_related('extra').exclude(extra=None).order_by('-date').first()
    if prev_rpt:
        prev_extra_obj = getattr(prev_rpt, 'extra', None)
    for acc_field, daily_field in {
        'musor_m3': 'musor_m3_daily',
        'remont_m2': 'remont_m2_daily',
        'reagent_tn': 'reagent_tn_daily',
        'pgm_tn': 'pgm_tn_daily',
        'sneg_m3': 'sneg_m3_daily',
        'gruz_tn': 'gruz_tn_daily',
        'kosh_ha': 'kosh_ha_daily',
        'razmetka_mp': 'razmetka_mp_daily',
        'razmetka_plastik_m2': 'razmetka_plastik_m2_daily',
        'rotor_tn': 'rotor_tn_daily',
    }.items():
        daily_val = extra.get(daily_field, 0) or 0
        prev_acc = getattr(prev_extra_obj, f'{acc_field}_accumulated', 0) if prev_extra_obj else 0
        extra_accumulated[acc_field] = (prev_acc or 0) + daily_val

    # Подсчёт общего количества колонок для colspan заголовка
    total_cols = 2  # Учр. + район
    for eq in equipments:
        if eq.equipment_type in ('standard', 'custom'):
            total_cols += eq.columns.count()
        else:
            total_cols += eq.subcategories.count() * 2

    # Подсчёт итогов по колонкам (раздельно 1 см. и 2 см.)
    col_totals_1 = []
    col_totals_2 = []
    col_totals = []
    if rows:
        num_cells = len(rows[0]['cells'])
        for i in range(num_cells):
            c1 = sum(r['cells'][i]['value'] for r in rows if r['cells'][i]['value'] not in ('', None) and r['cells'][i].get('shift') == 1)
            c2 = sum(r['cells'][i]['value'] for r in rows if r['cells'][i]['value'] not in ('', None) and r['cells'][i].get('shift') == 2)
            col_totals_1.append(c1)
            col_totals_2.append(c2)
            shift = rows[0]['cells'][i].get('shift')
            if shift == 1:
                col_totals.append(c1)
            elif shift == 2:
                col_totals.append(c2)
            else:
                col_totals.append(0)
    grand_total_1 = sum(r['row_total_1'] for r in rows)
    grand_total_2 = sum(r['row_total_2'] for r in rows)
    total_tech = grand_total_1 + grand_total_2 + extra['tech_total']

    # Навигация: предыдущий/следующий отчёт
    prev_report = DailyReport.objects.filter(date__lt=date).order_by('-date').first()
    next_report = DailyReport.objects.filter(date__gt=date).order_by('date').first()
    next_day = (date + timedelta(days=1)).strftime('%d.%m.%Y')

    # Итог за месяц: все отчёты текущего месяца
    month_start = date.replace(day=1)
    if date.month == 12:
        month_end = date.replace(year=date.year + 1, month=1, day=1) - timedelta(days=1)
    else:
        month_end = date.replace(month=date.month + 1, day=1) - timedelta(days=1)
    month_reports = DailyReport.objects.filter(
        date__gte=month_start, date__lte=month_end
    ).order_by('date')

    month_total_1 = 0
    month_total_2 = 0
    month_extra = {
        'urd': 0, 'dezh': 0, 'bul': 0, 'privl_teh': 0, 'sp': 0, 'pr': 0,
        'musor_m3': 0, 'sneg_m3': 0, 'gruz_tn': 0, 'remont_m2': 0,
        'reagent_tn': 0, 'pgm_tn': 0,
        'kosh_ha': 0, 'razmetka_mp': 0, 'razmetka_plastik_m2': 0, 'rotor_tn': 0,
        'custom_cells_total': 0,
        'tech_total': 0,
    }
    # Поля которые суммируем за месяц
    sum_fields = {
        'urd': 'urd',
        'dezh': 'dezh',
        'bul': 'bul',
        'privl_teh': 'privl_teh',
        'sp': 'sp',
        'pr': 'pr',
    }
    # Накопительные поля — берём максимальное accumulated за месяц
    accumulated_fields = {
        'musor_m3': 'musor_m3_accumulated',
        'sneg_m3': 'sneg_m3_accumulated',
        'gruz_tn': 'gruz_tn_accumulated',
        'remont_m2': 'remont_m2_accumulated',
        'reagent_tn': 'reagent_tn_accumulated',
        'pgm_tn': 'pgm_tn_accumulated',
        'kosh_ha': 'kosh_ha_accumulated',
        'razmetka_mp': 'razmetka_mp_accumulated',
        'razmetka_plastik_m2': 'razmetka_plastik_m2_accumulated',
        'rotor_tn': 'rotor_tn_accumulated',
    }
    # Загружаем ВСЕ записи месяца одним запросом
    month_report_ids = list(month_reports.values_list('id', flat=True))
    if month_report_ids:
        month_entries = ReportEntry.objects.filter(
            report_id__in=month_report_ids
        ).select_related('equipment_column', 'subcategory', 'equipment')
        for entry in month_entries:
            if entry.value:
                if entry.equipment_column and entry.equipment_column.shift == 1 and entry.equipment_column.count_in_total:
                    month_total_1 += float(entry.value)
                elif entry.equipment_column and entry.equipment_column.shift == 2 and entry.equipment_column.count_in_total:
                    month_total_2 += float(entry.value)
                elif entry.subcategory:
                    eq = entry.equipment
                    if eq.equipment_type == 'sc_type':
                        sub = entry.subcategory
                        if sub.count_in_total:
                            if entry.shift == 1:
                                month_total_1 += float(entry.value)
                            elif entry.shift == 2:
                                month_total_2 += float(entry.value)

    # Extra: загружаем одним запросом с prefetch
    month_extras = EquipmentDayExtra.objects.filter(report_id__in=month_report_ids)
    for mr_extra in month_extras:
        for key, field_name in sum_fields.items():
            month_extra[key] += getattr(mr_extra, field_name, 0) or 0
        for key, field_name in accumulated_fields.items():
            val = getattr(mr_extra, field_name, 0) or 0
            if val > month_extra[key]:
                month_extra[key] = val
        custom_cells = _normalize_custom_cells(getattr(mr_extra, 'custom_cells', []))
        month_extra['custom_cells_total'] += sum(cell['value'] or 0 for cell in custom_cells)

    month_extra['tech_total'] = sum(month_extra[field] or 0 for field in EXTRA_TECH_FIELDS) + month_extra['custom_cells_total']

    # Передаём значения extra в удобном для шаблона виде
    extra_context = extra.copy()

    # Итог за сезон
    current_season = get_current_season(date)
    season_equipment_totals = None
    if current_season:
        season_reports = DailyReport.objects.filter(
            date__gte=current_season.start_date, date__lte=current_season.end_date
        )
        season_report_ids = list(season_reports.values_list('id', flat=True))
        if season_report_ids:
            season_entries = ReportEntry.objects.filter(report_id__in=season_report_ids)
            season_eq_totals = []
            for eq in EquipmentNew.objects.filter(is_active=True).order_by('order'):
                eq_entries = season_entries.filter(equipment=eq)
                total_val = eq_entries.aggregate(s=Sum('value'))['s'] or 0
                s1 = eq_entries.filter(shift=1).aggregate(s=Sum('value'))['s'] or 0
                s2 = eq_entries.filter(shift=2).aggregate(s=Sum('value'))['s'] or 0
                season_eq_totals.append({
                    'name': eq.name,
                    'type': eq.equipment_type,
                    'total': float(total_val),
                    'shift_1': float(s1),
                    'shift_2': float(s2),
                })
            season_extra_entries = EquipmentDayExtra.objects.filter(report_id__in=season_report_ids)
            season_extra_sums = {
                'urd': 0, 'dezh': 0, 'bul': 0, 'privl_teh': 0, 'sp': 0, 'pr': 0,
                'musor_m3_daily': 0, 'sneg_m3_daily': 0, 'gruz_tn_daily': 0,
                'remont_m2_daily': 0, 'reagent_tn_daily': 0, 'pgm_tn_daily': 0,
                'kosh_ha_daily': 0, 'razmetka_mp_daily': 0, 'razmetka_plastik_m2_daily': 0, 'rotor_tn_daily': 0,
                'custom_cells_total': 0,
            }
            for ex in season_extra_entries:
                for field in ['urd', 'dezh', 'bul', 'privl_teh', 'sp', 'pr',
                              'musor_m3_daily', 'sneg_m3_daily', 'gruz_tn_daily',
                              'remont_m2_daily', 'reagent_tn_daily', 'pgm_tn_daily']:
                    season_extra_sums[field] += getattr(ex, field, 0) or 0
                season_extra_sums['custom_cells_total'] += sum(
                    cell.get('value', 0) or 0 for cell in (getattr(ex, 'custom_cells', []) or []) if isinstance(cell, dict)
                )
            season_extra_sums['tech_total'] = sum(season_extra_sums[field] or 0 for field in EXTRA_TECH_FIELDS) + season_extra_sums['custom_cells_total']
            season_equipment_totals = {
                'equipment': season_eq_totals,
                'extra': season_extra_sums,
            }
            season_total_1 = sum(eq['shift_1'] for eq in season_eq_totals)
            season_total_2 = sum(eq['shift_2'] for eq in season_eq_totals)
            season_total_tech = season_total_1 + season_total_2 + season_extra_sums['tech_total']
        else:
            season_total_1 = 0
            season_total_2 = 0
            season_total_tech = 0
    else:
        season_total_1 = 0
        season_total_2 = 0
        season_total_tech = 0

    # Итог за год
    year_start = date.replace(month=1, day=1)
    year_end = date.replace(month=12, day=31)
    year_reports = DailyReport.objects.filter(date__gte=year_start, date__lte=year_end)
    year_report_ids = list(year_reports.values_list('id', flat=True))
    year_total_1 = 0
    year_total_2 = 0
    year_extra = {
        'urd': 0, 'dezh': 0, 'bul': 0, 'privl_teh': 0, 'sp': 0, 'pr': 0,
        'musor_m3': 0, 'sneg_m3': 0, 'gruz_tn': 0, 'remont_m2': 0,
        'reagent_tn': 0, 'pgm_tn': 0,
        'kosh_ha': 0, 'razmetka_mp': 0, 'razmetka_plastik_m2': 0, 'rotor_tn': 0,
        'custom_cells_total': 0, 'tech_total': 0,
    }
    if year_report_ids:
        year_entries = ReportEntry.objects.filter(report_id__in=year_report_ids).select_related(
            'equipment_column', 'subcategory', 'equipment'
        )
        for entry in year_entries:
            if entry.value:
                if entry.equipment_column and entry.equipment_column.shift == 1 and entry.equipment_column.count_in_total:
                    year_total_1 += float(entry.value)
                elif entry.equipment_column and entry.equipment_column.shift == 2 and entry.equipment_column.count_in_total:
                    year_total_2 += float(entry.value)
                elif entry.subcategory:
                    eq = entry.equipment
                    if eq.equipment_type == 'sc_type':
                        sub = entry.subcategory
                        if sub.count_in_total:
                            if entry.shift == 1:
                                year_total_1 += float(entry.value)
                            elif entry.shift == 2:
                                year_total_2 += float(entry.value)
        year_extras = EquipmentDayExtra.objects.filter(report_id__in=year_report_ids)
        for yr_extra in year_extras:
            for key in ['urd', 'dezh', 'bul', 'privl_teh', 'sp', 'pr']:
                year_extra[key] += getattr(yr_extra, key, 0) or 0
            for key, field_name in accumulated_fields.items():
                val = getattr(yr_extra, field_name, 0) or 0
                if val > year_extra[key]:
                    year_extra[key] = val
            custom_cells = _normalize_custom_cells(getattr(yr_extra, 'custom_cells', []))
            year_extra['custom_cells_total'] += sum(cell['value'] or 0 for cell in custom_cells)
        year_extra['tech_total'] = sum(year_extra[field] or 0 for field in EXTRA_TECH_FIELDS) + year_extra['custom_cells_total']
    year_total_tech = year_total_1 + year_total_2 + year_extra['tech_total']

    return render(request, 'repairs/equipment_report.html', {
        'date': date,
        'date_str': date_str,
        'report': report,
        'equipments': equipments,
        'rows': rows,
        'extra': extra_context,
        'extra_accumulated': extra_accumulated,
        'total_cols': total_cols,
        'col_totals_1': col_totals_1,
        'col_totals_2': col_totals_2,
        'col_totals': col_totals,
        'grand_total_1': grand_total_1,
        'grand_total_2': grand_total_2,
        'total_tech': total_tech,
        'prev_date': prev_report.date.strftime('%d.%m.%Y') if prev_report else None,
        'next_date': next_report.date.strftime('%d.%m.%Y') if next_report else None,
        'next_day': next_day,
        'month_total_1': month_total_1,
        'month_total_2': month_total_2,
        'month_total_tech': month_total_1 + month_total_2 + month_extra['tech_total'],
        'month_extra': month_extra,
        'month_reports_count': month_reports.count(),
        'current_season': current_season,
        'season_equipment_totals': season_equipment_totals,
        'season_total_1': season_total_1,
        'season_total_2': season_total_2,
        'season_total_tech': season_total_tech,
        'year_total_1': year_total_1,
        'year_total_2': year_total_2,
        'year_total_tech': year_total_tech,
        'year_extra': year_extra,
        'year_reports_count': len(year_report_ids),
        'year_label': str(date.year),
    })


def tech_redirect_view(request, date_str):
    """Редирект со старого /tech/ URL на /equipment/"""
    return redirect('equipment_report_view', date_str=date_str, permanent=True)


@require_http_methods(["POST"])
def api_save_remont_daily(request, date_str):
    """AJAX: сохранить 'Текущий ремонт за день' и пересчитать накопительно"""
    from django.http import JsonResponse
    import json

    date = parse_date_str(date_str)
    if not date:
        return JsonResponse({'error': 'Неверный формат даты'}, status=400)

    report, _ = DailyReport.objects.get_or_create(date=date)
    extra, _ = EquipmentDayExtra.objects.get_or_create(report=report)

    try:
        body = json.loads(request.body)
        remont_val = _parse_non_negative_float(body.get('remont_m2_daily', 0)) or 0
    except (ValueError, TypeError):
        return JsonResponse({'error': 'Неверное значение'}, status=400)

    extra.remont_m2_daily = remont_val
    extra.save()

    # Пересчёт накопительно: предыдущий накоп + сегодняшний день
    prev_report = DailyReport.objects.filter(date__lt=date).order_by('-date').first()
    prev_extra = getattr(prev_report, 'extra', None) if prev_report else None
    prev_acc = getattr(prev_extra, 'remont_m2_accumulated', 0) if prev_extra else 0
    accumulated = prev_acc + remont_val

    extra.remont_m2_accumulated = accumulated
    extra.save()

    return JsonResponse({
        'daily': remont_val,
        'accumulated': accumulated,
    })


def tech_redirect_edit(request, date_str):
    """Редирект со старого /tech/edit/ URL на /equipment/edit/"""
    return redirect('equipment_report_edit', date_str=date_str, permanent=True)


def _apply_default_template(report):
    """Применить шаблон по умолчанию. Если шаблона нет — отчёт остаётся пустым."""
    from .models import Template, TemplateOrg, TemplateEquipment
    tpl = Template.objects.filter(is_default=True, is_active=True).first()
    if not tpl:
        return
    org_ids = list(TemplateOrg.objects.filter(template=tpl).values_list('organization_id', flat=True))
    eq_ids = list(TemplateEquipment.objects.filter(template=tpl).values_list('equipment_id', flat=True))
    orgs = Organization.objects.filter(id__in=org_ids).order_by('row_num')
    eqs = EquipmentNew.objects.filter(id__in=eq_ids, is_active=True).order_by('order')
    for org in orgs:
        _add_org_to_report(report, org, eqs)


@login_required
@require_create_permission
def equipment_report_edit(request, date_str):
    """Редактирование отчёта по новой системе техники"""
    from .models import Template, TemplateOrg, TemplateEquipment
    date = parse_date_str(date_str)
    if not date:
        messages.error(request, 'Неверный формат даты')
        return redirect('index')

    report, _ = DailyReport.objects.get_or_create(date=date)
    extra, _ = EquipmentDayExtra.objects.get_or_create(report=report)
    current_season = get_current_season(date)

    # Обработка выбора шаблона
    if request.method == 'POST':
        action = request.POST.get('action')
        if action == 'apply_template':
            tpl_id = request.POST.get('template_id')
            if tpl_id == 'empty':
                # Очистить отчёт
                ReportEntry.objects.filter(report=report).delete()
                request.session['tech_template_id'] = 'empty'
                messages.success(request, 'Отчёт очищен')
            elif tpl_id:
                try:
                    tpl = Template.objects.get(pk=tpl_id, is_active=True)
                    # Очистить и заполнить по шаблону
                    ReportEntry.objects.filter(report=report).delete()
                    org_ids_tpl = list(TemplateOrg.objects.filter(template=tpl).select_related('organization').values_list('organization_id', flat=True))
                    eq_ids_tpl = list(TemplateEquipment.objects.filter(template=tpl).select_related('equipment').values_list('equipment_id', flat=True))
                    orgs_tpl = Organization.objects.filter(id__in=org_ids_tpl).order_by('row_num')
                    eqs_tpl = EquipmentNew.objects.filter(id__in=eq_ids_tpl, is_active=True).order_by('order')
                    for org in orgs_tpl:
                        _add_org_to_report(report, org, eqs_tpl)
                    request.session['tech_template_id'] = tpl_id
                    messages.success(request, f'Шаблон "{tpl.name}" применён')
                except Template.DoesNotExist:
                    messages.error(request, 'Шаблон не найден')
            return redirect('equipment_report_edit', date_str=date_str)

    # Определяем какой шаблон использовать
    session_tpl = request.session.get('tech_template_id')

    # Если в сессии нет шаблона, берём шаблон по умолчанию
    if not session_tpl:
        default_tpl = Template.objects.filter(is_default=True, is_active=True).first()
        if default_tpl:
            session_tpl = str(default_tpl.id)
            request.session['tech_template_id'] = session_tpl

    # Автозаполняем если отчёт пустой
    if not ReportEntry.objects.filter(report=report).exists():
        if session_tpl and session_tpl != 'empty':
            try:
                tpl = Template.objects.get(pk=session_tpl, is_active=True)
                org_ids_tpl = list(TemplateOrg.objects.filter(template=tpl).values_list('organization_id', flat=True))
                eq_ids_tpl = list(TemplateEquipment.objects.filter(template=tpl).values_list('equipment_id', flat=True))
                orgs_tpl = Organization.objects.filter(id__in=org_ids_tpl).order_by('row_num')
                eqs_tpl = EquipmentNew.objects.filter(id__in=eq_ids_tpl, is_active=True).order_by('order')
                for org in orgs_tpl:
                    _add_org_to_report(report, org, eqs_tpl)
            except Template.DoesNotExist:
                # Без шаблона отчёт остаётся пустым
                pass
        # Если 'empty' или нет шаблона — оставляем пустым

    # Показываем только технику и организации, у которых есть записи в отчёте
    eq_ids = ReportEntry.objects.filter(report=report).values_list('equipment_id', flat=True).distinct()
    equipments = EquipmentNew.objects.filter(is_active=True, id__in=eq_ids).prefetch_related('columns', 'subcategories').order_by('order')
    org_ids = set(ReportEntry.objects.filter(report=report).values_list('organization_id', flat=True))
    orgs = Organization.objects.filter(id__in=org_ids).order_by('row_num')

    if request.method == 'POST':
        action = request.POST.get('action')

        if action == 'save_values':
            for key, value in request.POST.items():
                if key.startswith('val_'):
                    parts = key[4:].split('||')
                    if len(parts) < 5:
                        continue
                    org_id = parts[0]
                    sub_row = parts[1]
                    equipment_id = int(parts[2])
                    ref_type = parts[3][0]
                    ref_id_str = parts[3][1:]
                    if ref_id_str == 'None':
                        continue
                    ref_id = int(ref_id_str)
                    shift = int(parts[4])

                    # Пустое поле записывает None (стирает данные)
                    parsed_value = None
                    if value and value.strip():
                        try:
                            parsed_value = float(value)
                        except ValueError:
                            continue

                    try:
                        org = Organization.objects.get(id=org_id)
                        equipment = EquipmentNew.objects.get(id=equipment_id)
                    except (Organization.DoesNotExist, EquipmentNew.DoesNotExist):
                        continue

                    if equipment.equipment_type in ('standard', 'custom') and ref_type == 'c':
                        try:
                            eq_col = EquipmentColumn.objects.get(id=ref_id)
                        except EquipmentColumn.DoesNotExist:
                            continue
                        ReportEntry.objects.update_or_create(
                            report=report, organization=org, sub_row=sub_row,
                            equipment=equipment, equipment_column=eq_col,
                            subcategory=None, shift=shift,
                            defaults={'value': parsed_value}
                        )
                    elif equipment.equipment_type == 'sc_type' and ref_type == 's':
                        try:
                            subcat = EquipmentSubcategory.objects.get(id=ref_id)
                        except EquipmentSubcategory.DoesNotExist:
                            continue
                        ReportEntry.objects.update_or_create(
                            report=report, organization=org, sub_row=sub_row,
                            equipment=equipment, equipment_column=None,
                            subcategory=subcat, shift=shift,
                            defaults={'value': parsed_value}
                        )

            # Автоподсчёт: м³ мусор/снег и тн → gruz_tn_daily (все виды техники с меткой тн)
            ss_equip = EquipmentNew.objects.filter(name='С/С', equipment_type='sc_type').first()
            musor_total = 0
            sneg_total = 0
            if ss_equip:
                for entry in ReportEntry.objects.filter(report=report, equipment=ss_equip):
                    if entry.value is not None and entry.subcategory:
                        sub_name = entry.subcategory.name.lower()
                        if 'м³' in sub_name and 'снег' not in sub_name:
                            musor_total += float(entry.value)
                        elif 'снег' in sub_name:
                            sneg_total += float(entry.value)
            extra.musor_m3_daily = musor_total
            extra.sneg_m3_daily = sneg_total

            # Суммируем тн у ЛЮБОЙ техники (sc_type по имени подкатегории, standard/custom по метке колонки)
            gruz_total = 0
            for entry in ReportEntry.objects.filter(report=report).select_related('subcategory', 'equipment_column'):
                if entry.value is None:
                    continue
                if entry.subcategory and 'тн' in entry.subcategory.name.lower():
                    gruz_total += float(entry.value)
                elif entry.equipment_column and 'тн' in entry.equipment_column.label.lower():
                    gruz_total += float(entry.value)
            extra.gruz_tn_daily = gruz_total

            # Сохраняем дополнительные данные (из той же формы)
            try:
                with transaction.atomic():
                    for field in EXTRA_TECH_FIELDS + EXTRA_DAILY_FIELDS:
                        parsed = _parse_non_negative_float(request.POST.get(field, ''))
                        if parsed is not None:
                            setattr(extra, field, parsed)

                    custom_cells = _parse_custom_cells_from_post(request.POST)
                    extra.custom_cells = custom_cells

                    # Пересчёт накопительно: ищем ближайший предыдущий отчёт с данными
                    accumulated_fields_map = {
                        'musor_m3': 'musor_m3_daily',
                        'remont_m2': 'remont_m2_daily',
                        'reagent_tn': 'reagent_tn_daily',
                        'pgm_tn': 'pgm_tn_daily',
                        'sneg_m3': 'sneg_m3_daily',
                        'gruz_tn': 'gruz_tn_daily',
                        'kosh_ha': 'kosh_ha_daily',
                        'razmetka_mp': 'razmetka_mp_daily',
                        'razmetka_plastik_m2': 'razmetka_plastik_m2_daily',
                        'rotor_tn': 'rotor_tn_daily',
                    }
                    prev_rpt_acc = DailyReport.objects.filter(date__lt=date).select_related('extra').exclude(extra=None).order_by('-date').first()
                    prev_ex_acc = getattr(prev_rpt_acc, 'extra', None) if prev_rpt_acc else None
                    for acc_field, daily_field in accumulated_fields_map.items():
                        daily_val = getattr(extra, daily_field, 0) or 0
                        prev_acc = getattr(prev_ex_acc, f'{acc_field}_accumulated', 0) if prev_ex_acc else 0
                        setattr(extra, f'{acc_field}_accumulated', (prev_acc or 0) + daily_val)

                    extra.save()
            except ValueError:
                messages.error(request, 'Числа не могут быть отрицательными')
                return redirect('equipment_report_edit', date_str=date_str)

            messages.success(request, 'Данные сохранены')
            return redirect('equipment_report_edit', date_str=date_str)

        elif action == 'add_org':
            org_ids = request.POST.getlist('org_ids')
            added = 0
            for oid in org_ids:
                if oid:
                    try:
                        org = Organization.objects.get(id=oid)
                        _add_org_to_report(report, org, equipments)
                        added += 1
                    except Organization.DoesNotExist:
                        pass
            if added:
                messages.success(request, f'Добавлено организаций: {added}')
            else:
                messages.error(request, 'Выберите хотя бы одну организацию')
            return redirect('equipment_report_edit', date_str=date_str)

        elif action == 'add_equipment':
            eq_ids = request.POST.getlist('eq_ids')
            added = 0
            for eid in eq_ids:
                if eid:
                    try:
                        eq = EquipmentNew.objects.get(id=eid)
                        # Добавляем записи для всех организаций
                        for org in orgs:
                            _add_org_to_report(report, org, EquipmentNew.objects.filter(id=eq.id))
                        added += 1
                    except EquipmentNew.DoesNotExist:
                        pass
            if added:
                messages.success(request, f'Добавлено техники: {added}')
            else:
                messages.error(request, 'Выберите хотя бы одну технику')
            return redirect('equipment_report_edit', date_str=date_str)

        elif action == 'create_org':
            name = request.POST.get('name', '').strip()
            order = request.POST.get('order', '').strip()
            sub_rows_raw = request.POST.get('sub_rows', '').strip()
            sub_rows = [s.strip() for s in sub_rows_raw.split(',') if s.strip()] if sub_rows_raw else []
            apply_future = request.POST.get('apply_to_future') == 'on'
            has_sub_rows = len(sub_rows) > 0
            if name and order:
                org_id = name.lower().replace(' ', '_').replace('.', '')[:50]
                # Если такой ID уже есть, добавляем суффикс
                base_id = org_id
                counter = 1
                while Organization.objects.filter(id=org_id).exists():
                    org_id = f'{base_id}_{counter}'
                    counter += 1
                org = Organization.objects.create(
                    id=org_id,
                    name=name,
                    row_num=int(order),
                    has_sub_rows=has_sub_rows,
                    sub_row_labels=','.join(sub_rows) if has_sub_rows else '',
                    is_active=True,
                    in_tech_report=True,
                )
                _add_org_to_report(report, org, equipments)
                messages.success(request, f'Организация "{org.name}" создана и добавлена')
            else:
                messages.error(request, 'Заполните название и порядок')
            return redirect('equipment_report_edit', date_str=date_str)

        elif action == 'remove_equipment':
            eq_id = request.POST.get('eq_id')
            if eq_id:
                try:
                    eq = EquipmentNew.objects.get(id=eq_id)
                    # Сохраняем данные для undo (преобразуем Decimal во float для сессии)
                    deleted_entries = []
                    for data in ReportEntry.objects.filter(report=report, equipment=eq).values():
                        clean = {}
                        for k, v in data.items():
                            if isinstance(v, Decimal):
                                clean[k] = float(v)
                            else:
                                clean[k] = v
                        deleted_entries.append(clean)
                    request.session['last_action'] = {
                        'type': 'remove_equipment',
                        'eq_id': eq.id,
                        'eq_name': eq.name,
                        'date_str': date_str,
                        'entries': deleted_entries,
                    }
                    ReportEntry.objects.filter(report=report, equipment=eq).delete()
                    messages.success(request, f'Техника «{eq.name}» удалена из отчёта')
                except EquipmentNew.DoesNotExist:
                    messages.error(request, 'Техника не найдена')
            return redirect('equipment_report_edit', date_str=date_str)

        elif action == 'remove_org':
            org_id = request.POST.get('org_id')
            if org_id is not None:
                try:
                    org = Organization.objects.get(id=org_id)
                    # Сохраняем данные для undo (преобразуем Decimal во float для сессии)
                    deleted_entries = []
                    for data in ReportEntry.objects.filter(report=report, organization=org).values():
                        clean = {}
                        for k, v in data.items():
                            if isinstance(v, Decimal):
                                clean[k] = float(v)
                            else:
                                clean[k] = v
                        deleted_entries.append(clean)
                    request.session['last_action'] = {
                        'type': 'remove_org',
                        'org_id': org.id,
                        'org_name': org.name,
                        'date_str': date_str,
                        'entries': deleted_entries,
                    }
                    ReportEntry.objects.filter(report=report, organization=org).delete()
                    messages.success(request, f'Организация "{org.name}" удалена из отчёта')
                except Organization.DoesNotExist:
                    messages.error(request, 'Организация не найдена')
            return redirect('equipment_report_edit', date_str=date_str)

        elif action == 'undo':
            last = request.session.get('last_action')
            if last and last.get('date_str') == date_str:
                if last['type'] == 'remove_equipment':
                    entries = last.get('entries', [])
                    for data in entries:
                        entry = ReportEntry(
                            report=report,
                            organization_id=data['organization_id'],
                            sub_row=data.get('sub_row', ''),
                            equipment_id=data['equipment_id'],
                            equipment_column_id=data.get('equipment_column_id'),
                            subcategory_id=data.get('subcategory_id'),
                            shift=data.get('shift'),
                            value=data.get('value', 0),
                        )
                        entry.save()
                    messages.success(request, f'Действие отменено, техника восстановлена')
                elif last['type'] == 'remove_org':
                    entries = last.get('entries', [])
                    for data in entries:
                        entry = ReportEntry(
                            report=report,
                            organization_id=data['organization_id'],
                            sub_row=data.get('sub_row', ''),
                            equipment_id=data['equipment_id'],
                            equipment_column_id=data.get('equipment_column_id'),
                            subcategory_id=data.get('subcategory_id'),
                            shift=data.get('shift'),
                            value=data.get('value', 0),
                        )
                        entry.save()
                    messages.success(request, f'Действие отменено, организация восстановлена')
                del request.session['last_action']
            else:
                messages.error(request, 'Нечего отменять')
            return redirect('equipment_report_edit', date_str=date_str)

        elif action == 'create_equipment':
            name = request.POST.get('eq_name', '').strip()
            eq_type = request.POST.get('eq_type', 'standard')
            apply_to_future = request.POST.get('apply_to_future') == 'on'
            if name:
                max_order = EquipmentNew.objects.aggregate(Max('order'))['order__max'] or 0
                eq = EquipmentNew.objects.create(
                    name=name,
                    order=max_order + 10,
                    equipment_type=eq_type,
                    is_active=True,
                    apply_to_future=apply_to_future,
                )
                # Создаём колонки/подкатегории по умолчанию
                if eq_type == 'standard':
                    eq.columns.create(order=0, label='1 см.', shift=1)
                    eq.columns.create(order=1, label='2 см.', shift=2)
                elif eq_type == 'custom':
                    col_defs = request.POST.get('eq_columns', '').strip()
                    if col_defs:
                        col_order = 0
                        current_shift = 1
                        for cd in col_defs.split(','):
                            cd = cd.strip()
                            if cd:
                                label_lower = cd.lower()
                                if '2 см' in label_lower or '2см' in label_lower:
                                    current_shift = 2
                                    eq.columns.create(order=col_order, label=cd, shift=current_shift)
                                elif '1 см' in label_lower or '1см' in label_lower:
                                    current_shift = 1
                                    eq.columns.create(order=col_order, label=cd, shift=current_shift)
                                else:
                                    # Колонка-метка (не смена) — shift=0, не считается в итогах
                                    eq.columns.create(order=col_order, label=cd, shift=0, count_in_total=False)
                                col_order += 1
                    else:
                        eq.columns.create(order=0, label='1 см.', shift=1)
                        eq.columns.create(order=1, label='2 см.', shift=2)
                else:
                    sub_names = request.POST.get('eq_subcategories', '').strip()
                    if sub_names:
                        for i, sn in enumerate(sub_names.split(',')):
                            sn = sn.strip()
                            if sn:
                                eq.subcategories.create(order=i, name=sn)
                    else:
                        eq.subcategories.create(order=0, name='кол')
                        eq.subcategories.create(order=1, name='прив')
                # Добавляем записи для всех организаций
                for org in orgs:
                    _add_org_to_report(report, org, EquipmentNew.objects.filter(id=eq.id))
                messages.success(request, f'Техника "{eq.name}" создана')
            else:
                messages.error(request, 'Введите название техники')
            return redirect('equipment_report_edit', date_str=date_str)

    rows = _build_equipment_rows(report, orgs, equipments)
    existing_org_ids = set(r['organization'].id for r in rows)
    available_orgs = Organization.objects.filter(is_active=True, in_tech_report=True).exclude(id__in=existing_org_ids).order_by('row_num')
    existing_eq_ids = set(ReportEntry.objects.filter(report=report).values_list('equipment_id', flat=True).distinct())
    available_equipments = EquipmentNew.objects.filter(is_active=True).exclude(id__in=existing_eq_ids).order_by('order')
    max_org_order = Organization.objects.aggregate(Max('row_num'))['row_num__max'] or 0

    # Подсчёт общего количества колонок для colspan заголовка
    total_cols = 2  # Учр. + район
    for eq in equipments:
        if eq.equipment_type in ('standard', 'custom'):
            total_cols += eq.columns.count()
        else:
            total_cols += eq.subcategories.count() * 2

    # Подсчёт итогов по колонкам (раздельно 1 см. и 2 см.)
    col_totals_1 = []
    col_totals_2 = []
    col_totals = []
    if rows:
        num_cells = len(rows[0]['cells'])
        for i in range(num_cells):
            c1 = sum(r['cells'][i]['value'] for r in rows if r['cells'][i]['value'] not in ('', None) and r['cells'][i].get('shift') == 1)
            c2 = sum(r['cells'][i]['value'] for r in rows if r['cells'][i]['value'] not in ('', None) and r['cells'][i].get('shift') == 2)
            col_totals_1.append(c1)
            col_totals_2.append(c2)
            # Для строки "Итого за день": показываем total по смене ячейки
            shift = rows[0]['cells'][i].get('shift')
            if shift == 1:
                col_totals.append(c1)
            elif shift == 2:
                col_totals.append(c2)
            else:
                col_totals.append(0)
    grand_total_1 = sum(r['row_total_1'] for r in rows)
    grand_total_2 = sum(r['row_total_2'] for r in rows)

    # Навигация: предыдущий/следующий отчёт
    prev_report = DailyReport.objects.filter(date__lt=date).order_by('-date').first()
    next_report = DailyReport.objects.filter(date__gt=date).order_by('date').first()
    next_day = (date + timedelta(days=1)).strftime('%d.%m.%Y')

    # Накопительно: ищем ближайший предыдущий отчёт с данными + сегодняшний день
    accumulated_fields_map = {
        'musor_m3': 'musor_m3_daily',
        'remont_m2': 'remont_m2_daily',
        'reagent_tn': 'reagent_tn_daily',
        'pgm_tn': 'pgm_tn_daily',
        'sneg_m3': 'sneg_m3_daily',
        'gruz_tn': 'gruz_tn_daily',
    }
    extra_accumulated = {}
    for acc_field, daily_field in accumulated_fields_map.items():
        daily_val = getattr(extra, daily_field, 0) or 0
        # Ищем ближайший предыдущий отчёт с накопительными данными
        prev_acc = 0
        for prev_rpt in DailyReport.objects.filter(date__lt=date).order_by('-date'):
            prev_ex = getattr(prev_rpt, 'extra', None)
            if prev_ex:
                prev_acc = getattr(prev_ex, f'{acc_field}_accumulated', 0) or 0
                if prev_acc != 0:
                    break
        extra_accumulated[acc_field] = prev_acc + daily_val

    # Передаём значения extra напрямую в контекст
    extra_context = {}
    for field in ['urd', 'dezh', 'bul', 'privl_teh', 'sp', 'pr',
                  'remont_m2_daily', 'reagent_tn_daily', 'pgm_tn_daily',
                  'musor_m3_daily', 'sneg_m3_daily', 'gruz_tn_daily',
                  'musor_m3_accumulated', 'remont_m2_accumulated', 'reagent_tn_accumulated',
                  'pgm_tn_accumulated', 'sneg_m3_accumulated', 'gruz_tn_accumulated',
                  'kosh_ha_daily', 'kosh_ha_accumulated',
                  'razmetka_mp_daily', 'razmetka_mp_accumulated',
                  'razmetka_plastik_m2_daily', 'razmetka_plastik_m2_accumulated',
                  'rotor_tn_daily', 'rotor_tn_accumulated']:
        extra_context[field] = getattr(extra, field, 0) or 0

    custom_cells_raw = _normalize_custom_cells(getattr(extra, 'custom_cells', []))
    custom_cells_total = sum(c.get('value', 0) or 0 for c in custom_cells_raw)
    extra_tech_total = sum(extra_context.get(f, 0) for f in EXTRA_TECH_FIELDS) + custom_cells_total
    total_tech = grand_total_1 + grand_total_2 + extra_tech_total

    custom_cells = custom_cells_raw

    return render(request, 'repairs/equipment_report_edit.html', {
        'date': date,
        'date_str': date_str,
        'report': report,
        'equipments': equipments,
        'rows': rows,
        'available_orgs': available_orgs,
        'available_equipments': available_equipments,
        'extra': extra_context,
        'extra_accumulated': extra_accumulated,
        'current_season': current_season,
        'max_org_order': max_org_order,
        'total_cols': total_cols,
        'col_totals_1': col_totals_1,
        'col_totals_2': col_totals_2,
        'col_totals': col_totals,
        'grand_total_1': grand_total_1,
        'grand_total_2': grand_total_2,
        'total_tech': total_tech,
        'prev_date': prev_report.date.strftime('%d.%m.%Y') if prev_report else None,
        'next_date': next_report.date.strftime('%d.%m.%Y') if next_report else None,
        'next_day': next_day,
        'has_undo': 'last_action' in request.session and request.session['last_action'].get('date_str') == date_str,
        'templates': Template.objects.filter(is_active=True).prefetch_related('orgs', 'equipments'),
        'current_template_id': session_tpl,
        'custom_cells': custom_cells,
    })


def export_report(request, report_id):
    """Экспорт сводки по технике в XLSX"""
    from repairs.export_equipment_xlsx import build_report_xlsx

    report = get_object_or_404(DailyReport, pk=report_id)
    wb = build_report_xlsx(report)

    response = HttpResponse(
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )
    response['Content-Disposition'] = f'attachment; filename="report_{report.date.strftime("%d%m%Y")}.xlsx"'
    wb.save(response)
    return response


# ==================== ТАБЛИЦА МУСОР (ПОГРУЗКА ГРЯЗИ) ====================

# Колонки данных (поля модели без суффикса _1/_2)
GARBAGE_COLS = [
    ('street',       'Ул.'),
    ('workers',      'Чел.'),
    ('a_dorog',      'а-дорог'),
    ('trot',         'тр-ров'),
    ('oot_wash',     'ООТ'),
    ('karmany',      'К'),  # Карманы
    ('parkovok',     'Парк'),  # Парковки
    ('ostr',         'О/б'),
    ('znak',         'ДЗ'),
    ('pesh_ogr',     'пеш/огр'),
    ('volna',        'волна'),
    ('jersey',       'Джерси'),
    ('podmest',      'подмет'),  # Подметание тротуаров
    ('dorog_och',    'дорог'),
    ('trot_och',     'тр-ров'),
    ('oot',          'ООТ'),
    ('parkings',     'Парк'),
    ('ostr_b',       'О/б'),
    ('pesh_ogr_och', 'пеш/огр'),
    ('pesh_per',     'п/п'),  # Пешеходные переходы
    ('vetki_m3',     'м3'),
]

# Группы колонок для шапки
GARBAGE_COL_GROUPS = [
    ('ПОГРУЗКА ГРЯЗИ', ['street']),
    ('Мойка', ['workers', 'a_dorog', 'trot', 'oot_wash', 'karmany', 'parkovok', 'ostr', 'znak', 'pesh_ogr', 'volna', 'jersey', 'podmest']),
    ('Очищено', ['dorog_och', 'trot_och', 'oot', 'parkings', 'ostr_b', 'pesh_ogr_och', 'pesh_per']),
    ('Ветки', ['vetki_m3']),
]

GARBAGE_COL_KEYS = [c[0] for c in GARBAGE_COLS]
GARBAGE_NUMERIC_KEYS = [c[0] for c in GARBAGE_COLS if c[0] != 'street']


def _build_garbage_rows(report, organizations):
    """Собрать данные для отображения таблицы мусора"""
    all_entries = (GarbageEntry.objects
                   .filter(report=report)
                   .select_related('organization')
                   .order_by('organization__row_num', 'district', 'row_index'))

    entry_map = {}
    for e in all_entries:
        entry_map.setdefault((e.organization_id, e.district), []).append(e)

    rows = []
    for org in organizations:
        sub_rows = org.get_sub_rows() if org.has_sub_rows else ['']
        org_rows = []
        for i, sr in enumerate(sub_rows):
            block_entries = entry_map.get((org.id, sr), [])
            if not block_entries:
                block_entries = []
            org_rows.append({
                'organization': org,
                'district': sr,
                'is_first_district': i == 0,
                'entries': block_entries,
            })
        # Подсчитать общий rowspan для ячейки с именем организации:
        # каждый район = max(1, entries) строк данных + 1 строка "добавить"
        org_rowspan = sum(max(1, len(r['entries'])) + 1 for r in org_rows)
        # Для view-страницы (без строк "добавить")
        view_org_rowspan = sum(max(1, len(r['entries'])) for r in org_rows)
        for r in org_rows:
            r['org_rowspan'] = org_rowspan
            r['view_org_rowspan'] = view_org_rowspan
        rows.extend(org_rows)
    return rows


@login_required
def garbage_view(request, date_str):
    """Просмотр отчёта «Погрузка грязи»"""
    date = parse_date_str(date_str)
    if not date:
        messages.error(request, 'Неверный формат даты')
        return redirect('index')

    report, _ = GarbageReport.objects.get_or_create(date=date)
    orgs = Organization.objects.filter(is_active=True).order_by('row_num')
    rows = _build_garbage_rows(report, orgs)

    # Итоги по числовым колонкам за обе смены
    col_totals = {k: {'s1': 0, 's2': 0} for k in GARBAGE_NUMERIC_KEYS}
    for row in rows:
        for entry in row['entries']:
            for k in GARBAGE_NUMERIC_KEYS:
                v1 = getattr(entry, f'{k}_1', None)
                v2 = getattr(entry, f'{k}_2', None)
                if v1:
                    col_totals[k]['s1'] += float(v1)
                if v2:
                    col_totals[k]['s2'] += float(v2)
    # Общий итог по обеим сменам
    for k in GARBAGE_NUMERIC_KEYS:
        col_totals[k]['total'] = col_totals[k]['s1'] + col_totals[k]['s2']

    # Объединяем мойку карманов и парковок
    for totals in (col_totals,):
        totals['karmany_parkovok'] = {
            's1': totals['karmany']['s1'] + totals['parkovok']['s1'],
            's2': totals['karmany']['s2'] + totals['parkovok']['s2'],
            'total': totals['karmany']['total'] + totals['parkovok']['total'],
        }

    prev_report = GarbageReport.objects.filter(date__lt=date).order_by('-date').first()
    next_report = GarbageReport.objects.filter(date__gt=date).order_by('date').first()
    next_day = (date + timedelta(days=1)).strftime('%d.%m.%Y')

    # --- Агрегация за месяц / сезон / год ---
    def _aggregate_garbage(date_from, date_to):
        """Суммировать числовые поля GarbageEntry за диапазон дат."""
        entries = GarbageEntry.objects.filter(
            report__date__gte=date_from, report__date__lte=date_to
        )
        agg_kwargs = {}
        for k in GARBAGE_NUMERIC_KEYS:
            agg_kwargs[f'{k}_s1'] = Sum(f'{k}_1')
            agg_kwargs[f'{k}_s2'] = Sum(f'{k}_2')
        result = entries.aggregate(**agg_kwargs)
        totals = {}
        for k in GARBAGE_NUMERIC_KEYS:
            s1 = float(result.get(f'{k}_s1') or 0)
            s2 = float(result.get(f'{k}_s2') or 0)
            totals[k] = {'s1': s1, 's2': s2, 'total': s1 + s2}
        # Объединяем мойку карманов и парковок
        totals['karmany_parkovok'] = {
            's1': totals['karmany']['s1'] + totals['parkovok']['s1'],
            's2': totals['karmany']['s2'] + totals['parkovok']['s2'],
            'total': totals['karmany']['total'] + totals['parkovok']['total'],
        }
        days_count = GarbageReport.objects.filter(
            date__gte=date_from, date__lte=date_to,
            entries__isnull=False,
        ).distinct().count()
        return totals, days_count

    # Месяц
    import calendar
    month_start = date.replace(day=1)
    month_end = date.replace(day=calendar.monthrange(date.year, date.month)[1])
    month_totals, month_days = _aggregate_garbage(month_start, month_end)

    # Сезон
    current_season = get_current_season(date)
    if current_season:
        season_totals, season_days = _aggregate_garbage(current_season.start_date, current_season.end_date)
    else:
        season_totals, season_days = {k: {'s1': 0, 's2': 0, 'total': 0} for k in GARBAGE_NUMERIC_KEYS}, 0

    # Год
    year_start = date.replace(month=1, day=1)
    year_end = date.replace(month=12, day=31)
    year_totals, year_days = _aggregate_garbage(year_start, year_end)

    return render(request, 'repairs/garbage_view.html', {
        'date': date,
        'date_str': date_str,
        'report': report,
        'rows': rows,
        'col_groups': GARBAGE_COL_GROUPS,
        'cols': GARBAGE_COLS,
        'col_totals': col_totals,
        'prev_date': prev_report.date.strftime('%d.%m.%Y') if prev_report else None,
        'next_date': next_report.date.strftime('%d.%m.%Y') if next_report else None,
        'next_day': next_day,
        'current_season': current_season,
        'month_totals': month_totals,
        'month_days': month_days,
        'month_label': f"{date.strftime('%B %Y')}",
        'season_totals': season_totals,
        'season_days': season_days,
        'year_totals': year_totals,
        'year_days': year_days,
        'year_label': str(date.year),
        'numeric_keys': GARBAGE_NUMERIC_KEYS,
    })


@login_required
@require_create_permission
def garbage_edit(request, date_str):
    """Редактирование отчёта «Погрузка грязи»"""
    date = parse_date_str(date_str)
    if not date:
        messages.error(request, 'Неверный формат даты')
        return redirect('index')

    report, _ = GarbageReport.objects.get_or_create(date=date)
    orgs = Organization.objects.filter(is_active=True).order_by('row_num')

    if request.method == 'POST':
        action = request.POST.get('action')

        if action == 'save':
            with transaction.atomic():
                # Удаляем все старые записи и пересоздаём
                GarbageEntry.objects.filter(report=report).delete()

                # Получаем все org+district блоки из POST
                # Ключи вида: row_{org_id}__{district}__{row_index}_{field}_{shift}
                # Например: row_deu1__Ц__0_workers_1
                row_data = {}
                for key, val in request.POST.items():
                    if not key.startswith('row_'):
                        continue
                    # key = row_{org_id}__{district}__{row_index}_{field}_{shift}
                    try:
                        rest = key[4:]  # strip 'row_'
                        # find separator __ (org_id may contain _)
                        # org_id__district__row_index__field__shift
                        parts = rest.split('__')
                        if len(parts) < 4:
                            continue
                        org_id = parts[0]
                        district = parts[1]
                        row_index = int(parts[2])
                        field_shift = parts[3]  # e.g. 'workers_1' or 'street_2'
                        block_key = (org_id, district, row_index)
                        row_data.setdefault(block_key, {})[field_shift] = val
                    except (ValueError, IndexError):
                        continue

                for (org_id, district, row_index), fields in row_data.items():
                    entry_kwargs = {
                        'report': report,
                        'organization_id': org_id,
                        'district': district,
                        'row_index': row_index,
                    }
                    for k in GARBAGE_COL_KEYS:
                        for shift in [1, 2]:
                            field_name = f'{k}_{shift}'
                            raw = fields.get(field_name, '').strip()
                            if k == 'street':
                                entry_kwargs[field_name] = raw
                            else:
                                try:
                                    v = _parse_non_negative_float(raw)
                                    entry_kwargs[field_name] = v
                                except (ValueError, TypeError):
                                    entry_kwargs[field_name] = None

                    # Парковки объединены с карманами: введённое значение хранится в karmany, parkovok всегда 0
                    for shift in [1, 2]:
                        entry_kwargs[f'parkovok_{shift}'] = 0

                    try:
                        Organization.objects.get(id=org_id)
                        GarbageEntry.objects.create(**entry_kwargs)
                    except Organization.DoesNotExist:
                        pass

            messages.success(request, 'Данные сохранены')
            return redirect('garbage_edit', date_str=date_str)

        elif action == 'add_row':
            org_id = request.POST.get('org_id', '')
            district = request.POST.get('district', '')
            if org_id:
                max_idx = GarbageEntry.objects.filter(
                    report=report, organization_id=org_id, district=district
                ).count()
                GarbageEntry.objects.create(
                    report=report,
                    organization_id=org_id,
                    district=district,
                    row_index=max_idx,
                )
                messages.success(request, 'Строка добавлена')
            return redirect('garbage_edit', date_str=date_str)

        elif action == 'add_org':
            org_id = request.POST.get('org_id', '')
            if org_id:
                try:
                    org = Organization.objects.get(id=org_id, is_active=True)
                    sub_rows = org.get_sub_rows() if org.has_sub_rows else ['']
                    for sr in sub_rows:
                        GarbageEntry.objects.get_or_create(
                            report=report, organization=org, district=sr, row_index=0,
                        )
                    messages.success(request, f'Организация «{org.name}» добавлена')
                except Organization.DoesNotExist:
                    pass
            return redirect('garbage_edit', date_str=date_str)

        elif action == 'delete_row':
            entry_id = request.POST.get('entry_id')
            if entry_id:
                GarbageEntry.objects.filter(id=entry_id, report=report).delete()
            return redirect('garbage_edit', date_str=date_str)

        elif action == 'remove_org':
            org_id = request.POST.get('org_id', '')
            if org_id:
                deleted = GarbageEntry.objects.filter(report=report, organization_id=org_id).delete()
                if deleted[0]:
                    messages.success(request, 'Организация удалена из отчёта')
            return redirect('garbage_edit', date_str=date_str)

        elif action == 'create_and_add_org':
            name = request.POST.get('name', '').strip()
            short_name = request.POST.get('short_name', '').strip()
            has_sub_rows = request.POST.get('has_sub_rows') == 'on'
            sub_row_labels = request.POST.get('sub_row_labels', '').strip() if has_sub_rows else ''
            include_in_future = request.POST.get('include_in_future_reports') == 'on'
            if name and short_name:
                # Auto-generate ID from name via transliteration
                import re
                _translit_map = {
                    'а': 'a', 'б': 'b', 'в': 'v', 'г': 'g', 'д': 'd', 'е': 'e',
                    'ж': 'zh', 'з': 'z', 'и': 'i', 'й': 'j', 'к': 'k', 'л': 'l',
                    'м': 'm', 'н': 'n', 'о': 'o', 'п': 'p', 'р': 'r', 'с': 's',
                    'т': 't', 'у': 'u', 'ф': 'f', 'х': 'h', 'ц': 'c', 'ч': 'ch',
                    'ш': 'sh', 'щ': 'shh', 'ъ': '', 'ы': 'y', 'ь': '', 'э': 'e',
                    'ю': 'yu', 'я': 'ya',
                }
                raw_id = ''.join(_translit_map.get(c, _translit_map.get(c.lower(), c)) for c in short_name)
                raw_id = re.sub(r'[^a-zA-Z0-9]', '_', raw_id).strip('_').lower()
                raw_id = re.sub(r'_+', '_', raw_id) or 'org'
                new_org_id = raw_id
                counter = 1
                while Organization.objects.filter(id=new_org_id).exists():
                    new_org_id = f'{raw_id}_{counter}'
                    counter += 1
                max_row = Organization.objects.aggregate(m=Max('row_num'))['m'] or 0
                try:
                    org = Organization.objects.create(
                        id=new_org_id, name=name, short_name=short_name,
                        row_num=max_row + 1, has_sub_rows=has_sub_rows,
                        sub_row_labels=sub_row_labels,
                        include_in_future_reports=include_in_future,
                        is_active=True,
                    )
                    sub_rows = org.get_sub_rows() if org.has_sub_rows else ['']
                    for sr in sub_rows:
                        GarbageEntry.objects.get_or_create(
                            report=report, organization=org, district=sr, row_index=0,
                        )
                    messages.success(request, f'Организация «{org.name}» создана и добавлена')
                except Exception as e:
                    messages.error(request, f'Ошибка: {e}')
            else:
                messages.error(request, 'Заполните все обязательные поля')
            return redirect('garbage_edit', date_str=date_str)

        elif action == 'apply_template':
            from .models import GarbageTemplate, GarbageTemplateOrg
            tpl_id = request.POST.get('template_id', '')
            with transaction.atomic():
                GarbageEntry.objects.filter(report=report).delete()
                if tpl_id and tpl_id != 'empty':
                    try:
                        tpl = GarbageTemplate.objects.get(id=tpl_id)
                        tpl_orgs = [to.organization for to in tpl.orgs.select_related('organization').all()]
                    except GarbageTemplate.DoesNotExist:
                        tpl_orgs = list(orgs)
                else:
                    tpl_orgs = []
                for org in tpl_orgs:
                    sub_rows = org.get_sub_rows() if org.has_sub_rows else ['']
                    for sr in sub_rows:
                        GarbageEntry.objects.create(report=report, organization=org, district=sr, row_index=0)
            messages.success(request, 'Шаблон применён')
            return redirect('garbage_edit', date_str=date_str)

    rows = _build_garbage_rows(report, orgs)

    # Для каждой активной организации и её района — если нет ни одной строки, создать одну
    changed = False
    for org in orgs:
        sub_rows = org.get_sub_rows() if org.has_sub_rows else ['']
        for sr in sub_rows:
            if not GarbageEntry.objects.filter(report=report, organization=org, district=sr).exists():
                GarbageEntry.objects.create(report=report, organization=org, district=sr, row_index=0)
                changed = True
    if changed:
        rows = _build_garbage_rows(report, orgs)

    prev_report = GarbageReport.objects.filter(date__lt=date).order_by('-date').first()
    next_report = GarbageReport.objects.filter(date__gt=date).order_by('date').first()
    next_day = (date + timedelta(days=1)).strftime('%d.%m.%Y')

    # Организации, которых ещё нет в отчёте
    existing_org_ids = set(GarbageEntry.objects.filter(report=report).values_list('organization_id', flat=True))
    available_orgs = Organization.objects.filter(is_active=True).exclude(id__in=existing_org_ids).order_by('row_num')

    # Шаблоны мусора
    from .models import GarbageTemplate
    garbage_templates = GarbageTemplate.objects.filter(is_active=True)

    return render(request, 'repairs/garbage_edit.html', {
        'date': date,
        'date_str': date_str,
        'report': report,
        'rows': rows,
        'col_groups': GARBAGE_COL_GROUPS,
        'cols': GARBAGE_COLS,
        'orgs': orgs,
        'available_orgs': available_orgs,
        'garbage_templates': garbage_templates,
        'prev_date': prev_report.date.strftime('%d.%m.%Y') if prev_report else None,
        'next_date': next_report.date.strftime('%d.%m.%Y') if next_report else None,
        'next_day': next_day,
        'current_season': get_current_season(date),
    })


@login_required
def api_garbage_streets(request):
    """API: список уникальных названий улиц из предыдущих отчётов для автодополнения"""
    q = request.GET.get('q', '').strip()
    if len(q) < 2:
        return JsonResponse([], safe=False)

    streets = set()
    for field in ('street_1', 'street_2'):
        qs = (GarbageEntry.objects
              .filter(**{f'{field}__icontains': q})
              .values_list(field, flat=True)
              .distinct()[:50])
        for s in qs:
            if s and s.strip():
                streets.add(s.strip())

    results = sorted(streets)[:20]
    return JsonResponse(results, safe=False)


@login_required
def export_garbage_excel(request, date_str):
    """Экспорт отчёта «Погрузка грязи» в xlsx"""
    date = parse_date_str(date_str)
    if not date:
        messages.error(request, 'Неверный формат даты')
        return redirect('index')

    report, _ = GarbageReport.objects.get_or_create(date=date)
    orgs = Organization.objects.filter(is_active=True).order_by('row_num')
    rows = _build_garbage_rows(report, orgs)

    from .export_garbage_xlsx import export_garbage_to_excel
    output = export_garbage_to_excel(report, rows)

    filename = f'Мусор_{date_str}.xlsx'
    response = HttpResponse(
        output.read(),
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )
    response['Content-Disposition'] = f'attachment; filename="{filename}"'
    return response


# ==================== ШАБЛОНЫ МУСОР ====================

@login_required
def garbage_template_list(request):
    """Список шаблонов мусора (только Moderator/Admin)"""
    from .models import GarbageTemplate
    if not is_moderator(request.user):
        raise PermissionDenied
    templates = GarbageTemplate.objects.filter(is_active=True).prefetch_related('orgs')
    can_manage = True
    all_orgs = Organization.objects.filter(is_active=True).order_by('row_num')

    template_org_ids = {}
    for t in templates:
        template_org_ids[t.id] = set(t.orgs.values_list('organization_id', flat=True))

    return render(request, 'repairs/garbage_template_list.html', {
        'templates': templates,
        'can_manage': can_manage,
        'all_orgs': all_orgs,
        'template_org_ids': template_org_ids,
    })


@login_required
@require_http_methods(["POST"])
def garbage_template_create(request):
    """Создать шаблон мусора"""
    from .models import GarbageTemplate, GarbageTemplateOrg
    if not is_moderator(request.user):
        raise PermissionDenied

    name = request.POST.get('name', '').strip()
    if not name:
        messages.error(request, 'Укажите название шаблона')
        return redirect('garbage_template_list')

    is_default = request.POST.get('is_default') == 'on'
    template = GarbageTemplate.objects.create(name=name, is_default=is_default)

    for org_id in request.POST.getlist('org_ids'):
        if org_id:
            try:
                org = Organization.objects.get(id=org_id)
                GarbageTemplateOrg.objects.create(template=template, organization=org)
            except Organization.DoesNotExist:
                pass

    messages.success(request, f'Шаблон «{name}» создан')
    return redirect('garbage_template_list')


@login_required
@require_http_methods(["POST"])
def garbage_template_update(request, template_id):
    """Обновить шаблон мусора"""
    from .models import GarbageTemplate, GarbageTemplateOrg
    if not is_moderator(request.user):
        raise PermissionDenied

    template = get_object_or_404(GarbageTemplate, pk=template_id)
    name = request.POST.get('name', '').strip()
    if not name:
        messages.error(request, 'Укажите название шаблона')
        return redirect('garbage_template_list')

    template.name = name
    template.is_default = request.POST.get('is_default') == 'on'
    template.save()

    GarbageTemplateOrg.objects.filter(template=template).delete()
    for org_id in request.POST.getlist('org_ids'):
        if org_id:
            try:
                org = Organization.objects.get(id=org_id)
                GarbageTemplateOrg.objects.create(template=template, organization=org)
            except Organization.DoesNotExist:
                pass

    messages.success(request, f'Шаблон «{name}» обновлён')
    return redirect('garbage_template_list')


@login_required
@require_http_methods(["POST"])
def garbage_template_delete(request, template_id):
    """Удалить шаблон мусора"""
    from .models import GarbageTemplate
    if not is_moderator(request.user):
        raise PermissionDenied

    template = get_object_or_404(GarbageTemplate, pk=template_id)
    template.is_active = False
    template.save()
    messages.success(request, f'Шаблон «{template.name}» удалён')
    return redirect('garbage_template_list')


@login_required
@require_http_methods(["POST"])
def garbage_template_set_default(request, template_id):
    """Сделать шаблон по умолчанию"""
    from .models import GarbageTemplate
    if not is_moderator(request.user):
        raise PermissionDenied

    template = get_object_or_404(GarbageTemplate, pk=template_id)
    template.is_default = True
    template.save()
    messages.success(request, f'Шаблон «{template.name}» назначен по умолчанию')
    return redirect('garbage_template_list')


@login_required
def template_list(request):
    """Список шаблонов техники (только Moderator/Admin)"""
    from .models import Template
    if not is_moderator(request.user):
        raise PermissionDenied
    templates = Template.objects.all().prefetch_related('orgs', 'equipments')
    can_manage = True

    # Для модалок редактирования
    all_orgs = Organization.objects.filter(is_active=True).order_by('row_num')
    all_equipments = EquipmentNew.objects.filter(is_active=True).order_by('order')

    # Маппинг: template_id -> set of org/eq ids
    template_org_ids = {}
    template_eq_ids = {}
    for t in templates:
        template_org_ids[t.id] = set(t.orgs.values_list('organization_id', flat=True))
        template_eq_ids[t.id] = set(t.equipments.values_list('equipment_id', flat=True))

    return render(request, 'repairs/template_list.html', {
        'templates': templates,
        'can_manage': can_manage,
        'all_orgs': all_orgs,
        'all_equipments': all_equipments,
        'template_org_ids': template_org_ids,
        'template_eq_ids': template_eq_ids,
    })


@login_required
@require_http_methods(["POST"])
def template_create(request):
    """Создать шаблон техники (только Moderator/Admin)"""
    from .models import Template, TemplateOrg, TemplateEquipment
    if not is_moderator(request.user):
        raise PermissionDenied

    name = request.POST.get('name', '').strip()
    if not name:
        messages.error(request, 'Укажите название шаблона')
        return redirect('template_list')

    is_default = request.POST.get('is_default') == 'on'
    template = Template.objects.create(name=name, is_default=is_default)

    # Организации
    for org_id in request.POST.getlist('org_ids'):
        if org_id:
            try:
                org = Organization.objects.get(id=org_id)
                TemplateOrg.objects.create(template=template, organization=org)
            except Organization.DoesNotExist:
                pass

    # Техника
    for eq_id in request.POST.getlist('eq_ids'):
        if eq_id:
            try:
                eq = EquipmentNew.objects.get(id=eq_id)
                TemplateEquipment.objects.create(template=template, equipment=eq)
            except EquipmentNew.DoesNotExist:
                pass

    messages.success(request, f'Шаблон "{name}" создан')
    return redirect('template_list')


@login_required
@require_http_methods(["POST"])
def template_update(request, template_id):
    """Обновить шаблон техники (только Moderator/Admin)"""
    from .models import Template, TemplateOrg, TemplateEquipment
    if not is_moderator(request.user):
        raise PermissionDenied

    template = get_object_or_404(Template, pk=template_id)
    name = request.POST.get('name', '').strip()
    if not name:
        messages.error(request, 'Укажите название шаблона')
        return redirect('template_list')

    template.name = name
    template.is_default = request.POST.get('is_default') == 'on'
    template.save()

    # Пересоздаём организации
    TemplateOrg.objects.filter(template=template).delete()
    for org_id in request.POST.getlist('org_ids'):
        if org_id:
            try:
                org = Organization.objects.get(id=org_id)
                TemplateOrg.objects.create(template=template, organization=org)
            except Organization.DoesNotExist:
                pass

    # Пересоздаём технику
    TemplateEquipment.objects.filter(template=template).delete()
    for eq_id in request.POST.getlist('eq_ids'):
        if eq_id:
            try:
                eq = EquipmentNew.objects.get(id=eq_id)
                TemplateEquipment.objects.create(template=template, equipment=eq)
            except EquipmentNew.DoesNotExist:
                pass

    messages.success(request, f'Шаблон "{name}" обновлён')
    return redirect('template_list')


@login_required
@require_http_methods(["POST"])
def template_delete(request, template_id):
    """Удалить шаблон техники (только Moderator/Admin)"""
    from .models import Template
    if not is_moderator(request.user):
        raise PermissionDenied

    template = get_object_or_404(Template, pk=template_id)
    name = template.name
    template.delete()
    messages.success(request, f'Шаблон "{name}" удалён')
    return redirect('template_list')


@login_required
@require_http_methods(["POST"])
def template_set_default(request, template_id):
    """Сделать шаблон по умолчанию (только Moderator/Admin)"""
    from .models import Template
    if not is_moderator(request.user):
        raise PermissionDenied

    tpl = get_object_or_404(Template, pk=template_id)
    tpl.is_default = True
    tpl.save()
    messages.success(request, 'Шаблон установлен по умолчанию')
    return redirect('template_list')


@login_required
@require_POST
def template_create_org(request):
    """Создать организацию из редактора шаблонов (только Moderator/Admin)"""
    if not is_moderator(request.user):
        return JsonResponse({'success': False, 'message': 'Нет прав'})

    org_name = request.POST.get('org_name', '').strip()
    org_short_name = request.POST.get('org_short_name', '').strip() or org_name

    if not org_name:
        return JsonResponse({'success': False, 'message': 'Название обязательно'})

    if Organization.objects.filter(name=org_name).exists():
        return JsonResponse({'success': False, 'message': 'Организация с таким названием уже существует'})

    # Auto-generate org_id from name
    _translit = {
        'а':'a','б':'b','в':'v','г':'g','д':'d','е':'e','ё':'yo','ж':'zh',
        'з':'z','и':'i','й':'y','к':'k','л':'l','м':'m','н':'n','о':'o',
        'п':'p','р':'r','с':'s','т':'t','у':'u','ф':'f','х':'kh','ц':'ts',
        'ч':'ch','ш':'sh','щ':'sch','ъ':'','ы':'y','ь':'','э':'e','ю':'yu','я':'ya',
    }
    org_id = ''.join(_translit.get(c, _translit.get(c.lower(), c)) for c in org_name)
    org_id = re.sub(r'[^a-zA-Z0-9]+', '_', org_id).strip('_').lower()
    if not org_id:
        org_id = f'org_{Organization.objects.count() + 1}'
    # Ensure uniqueness
    base_id = org_id[:50]
    org_id = base_id
    counter = 1
    while Organization.objects.filter(id=org_id).exists():
        org_id = f'{base_id}_{counter}'
        counter += 1

    from django.db.models import Max
    max_row_num = Organization.objects.aggregate(Max('row_num'))['row_num__max'] or 0

    org = Organization.objects.create(
        id=org_id,
        name=org_name,
        short_name=org_short_name,
        row_num=max_row_num + 1,
        is_active=True,
    )
    return JsonResponse({'success': True, 'message': f'Организация "{org.name}" создана'})


@login_required
@require_POST
def template_create_eq(request):
    """Создать технику из редактора шаблонов (только Moderator/Admin)"""
    if not is_moderator(request.user):
        return JsonResponse({'success': False, 'message': 'Нет прав'})

    name = request.POST.get('name', '').strip()
    equipment_type = request.POST.get('equipment_type', 'standard')
    subcategories = request.POST.get('subcategories', '').strip()
    columns = request.POST.get('columns', '').strip()

    if not name:
        return JsonResponse({'success': False, 'message': 'Укажите название техники'})

    if equipment_type not in ('standard', 'sc_type', 'custom'):
        return JsonResponse({'success': False, 'message': 'Неверный тип техники'})

    from django.db.models import Max
    max_order = EquipmentNew.objects.aggregate(Max('order'))['order__max'] or 0

    eq = EquipmentNew.objects.create(
        name=name,
        equipment_type=equipment_type,
        order=max_order + 1,
        is_active=True,
        apply_to_future=True,
    )

    # Создаём колонки/подкатегории по умолчанию или из ввода
    if equipment_type == 'standard':
        eq.columns.create(order=0, label='1 см.', shift=1)
        eq.columns.create(order=1, label='2 см.', shift=2)
    elif equipment_type == 'custom':
        if columns:
            col_order = 0
            current_shift = 1
            for cd in columns.split(','):
                cd = cd.strip()
                if cd:
                    label_lower = cd.lower()
                    if '2 см' in label_lower or '2см' in label_lower:
                        current_shift = 2
                    elif '1 см' in label_lower or '1см' in label_lower:
                        current_shift = 1
                    eq.columns.create(order=col_order, label=cd, shift=current_shift)
                    col_order += 1
        else:
            eq.columns.create(order=0, label='1 см.', shift=1)
            eq.columns.create(order=1, label='2 см.', shift=2)
    else:  # sc_type
        if subcategories:
            for i, sn in enumerate(subcategories.split(',')):
                sn = sn.strip()
                if sn:
                    eq.subcategories.create(order=i, name=sn)
        else:
            eq.subcategories.create(order=0, name='кол')
            eq.subcategories.create(order=1, name='прив')

    return JsonResponse({'success': True, 'message': f'Техника "{eq.name}" создана'})


# ==================== ШАБЛОНЫ ЯМОЧНОГО РЕМОНТА ====================

@login_required
def day_template_list(request):
    """Список шаблонов ямочного ремонта (только Moderator/Admin)"""
    from .models import DayTemplate
    if not is_moderator(request.user):
        raise PermissionDenied
    templates = DayTemplate.objects.all().prefetch_related('orgs')
    can_manage = True

    all_orgs = Organization.objects.filter(is_active=True).order_by('row_num')
    day_template_org_ids = {}
    for t in templates:
        day_template_org_ids[t.id] = set(t.orgs.values_list('organization_id', flat=True))

    return render(request, 'repairs/day_template_list.html', {
        'templates': templates,
        'can_manage': can_manage,
        'all_orgs': all_orgs,
        'day_template_org_ids': day_template_org_ids,
    })


@login_required
@require_http_methods(["POST"])
def day_template_create(request):
    """Создать шаблон ямочного ремонта (только Moderator/Admin)"""
    from .models import DayTemplate, DayTemplateOrg
    if not is_moderator(request.user):
        raise PermissionDenied

    name = request.POST.get('name', '').strip()
    if not name:
        messages.error(request, 'Укажите название шаблона')
        return redirect('day_template_list')

    is_default = request.POST.get('is_default') == 'on'
    template = DayTemplate.objects.create(name=name, is_default=is_default)

    for org_id in request.POST.getlist('org_ids'):
        if org_id:
            try:
                org = Organization.objects.get(id=org_id)
                DayTemplateOrg.objects.create(template=template, organization=org)
            except Organization.DoesNotExist:
                pass

    messages.success(request, f'Шаблон "{name}" создан')
    return redirect('day_template_list')


@login_required
@require_http_methods(["POST"])
def day_template_update(request, template_id):
    """Обновить шаблон ямочного ремонта (только Moderator/Admin)"""
    from .models import DayTemplate, DayTemplateOrg
    if not is_moderator(request.user):
        raise PermissionDenied

    template = get_object_or_404(DayTemplate, pk=template_id)
    name = request.POST.get('name', '').strip()
    if not name:
        messages.error(request, 'Укажите название шаблона')
        return redirect('day_template_list')

    template.name = name
    template.is_default = request.POST.get('is_default') == 'on'
    template.save()

    DayTemplateOrg.objects.filter(template=template).delete()
    for org_id in request.POST.getlist('org_ids'):
        if org_id:
            try:
                org = Organization.objects.get(id=org_id)
                DayTemplateOrg.objects.create(template=template, organization=org)
            except Organization.DoesNotExist:
                pass

    messages.success(request, f'Шаблон "{name}" обновлён')
    return redirect('day_template_list')


@login_required
@require_http_methods(["POST"])
def day_template_delete(request, template_id):
    """Удалить шаблон ямочного ремонта (только Moderator/Admin)"""
    from .models import DayTemplate
    if not is_moderator(request.user):
        raise PermissionDenied

    template = get_object_or_404(DayTemplate, pk=template_id)
    name = template.name
    template.delete()
    messages.success(request, f'Шаблон "{name}" удалён')
    return redirect('day_template_list')


@login_required
@require_http_methods(["POST"])
def day_template_set_default(request, template_id):
    """Сделать шаблон ямочного по умолчанию (только Moderator/Admin)"""
    from .models import DayTemplate
    if not is_moderator(request.user):
        raise PermissionDenied

    DayTemplate.objects.filter(pk=template_id).update(is_default=True)
    messages.success(request, 'Шаблон установлен по умолчанию')
    return redirect('day_template_list')


# ────────────────────────────────────────────────────────────
# Управление пользователями (только для администратора)
# ────────────────────────────────────────────────────────────

@login_required
def user_management(request):
    """Простое окно управления ролями пользователей (только Admin)"""
    if not is_admin(request.user):
        raise PermissionDenied

    from django.contrib.auth.models import User, Group

    if request.method == 'POST':
        user_id = request.POST.get('user_id')
        role = request.POST.get('role')
        if user_id and role:
            try:
                target_user = User.objects.get(pk=user_id)
                if target_user == request.user:
                    messages.warning(request, 'Нельзя изменить свою роль')
                    return redirect('user_management')

                # Убираем из всех групп
                target_user.groups.clear()
                target_user.is_superuser = False

                if role == 'admin':
                    target_user.is_superuser = True
                    target_user.is_staff = True
                elif role == 'moderator':
                    g, _ = Group.objects.get_or_create(name='Moderators')
                    target_user.groups.add(g)
                elif role == 'operator':
                    g, _ = Group.objects.get_or_create(name='Operators')
                    target_user.groups.add(g)
                elif role == 'user':
                    g, _ = Group.objects.get_or_create(name='Users')
                    target_user.groups.add(g)

                target_user.save()
                messages.success(request, f'Роль пользователя «{target_user.username}» изменена')
            except User.DoesNotExist:
                messages.error(request, 'Пользователь не найден')
        return redirect('user_management')

    users = User.objects.all().order_by('username')
    user_list = []
    for u in users:
        if u.is_superuser:
            role = 'admin'
            role_label = 'Администратор'
        elif u.groups.filter(name='Moderators').exists():
            role = 'moderator'
            role_label = 'Модератор'
        elif u.groups.filter(name='Operators').exists():
            role = 'operator'
            role_label = 'Оператор'
        elif u.groups.filter(name='Users').exists():
            role = 'user'
            role_label = 'Пользователь'
        else:
            role = 'user'
            role_label = 'Без роли'
        user_list.append({
            'id': u.id,
            'username': u.username,
            'role': role,
            'role_label': role_label,
            'is_self': u == request.user,
        })

    return render(request, 'repairs/user_management.html', {
        'user_list': user_list,
    })
