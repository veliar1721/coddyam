from django.contrib import admin
from .models import Organization, WorkType, DailyData, DayTotal, TechData, TechDayExtra, Template, TemplateOrg, TemplateEquipment, DayTemplate, DayTemplateOrg


@admin.register(Organization)
class OrganizationAdmin(admin.ModelAdmin):
    list_display = ['short_name', 'name', 'row_num', 'is_active', 'in_tech_report', 'has_sub_rows']
    list_editable = ['row_num', 'is_active', 'in_tech_report', 'has_sub_rows']
    list_filter = ['is_active', 'in_tech_report', 'has_sub_rows']
    search_fields = ['name', 'short_name']
    ordering = ['row_num']


@admin.register(WorkType)
class WorkTypeAdmin(admin.ModelAdmin):
    list_display = ['name', 'unit_type', 'has_tons', 'has_contractor', 'row_num']
    list_editable = ['row_num']
    ordering = ['row_num']


@admin.register(DailyData)
class DailyDataAdmin(admin.ModelAdmin):
    list_display = ['date', 'organization', 'work_type', 'kv_m', 'tons', 'streets_preview']
    list_filter = ['date', 'work_type', 'organization']
    search_fields = ['organization__name', 'streets']
    date_hierarchy = 'date'
    ordering = ['-date']
    
    def streets_preview(self, obj):
        return obj.streets[:50] + '...' if len(obj.streets) > 50 else obj.streets
    streets_preview.short_description = 'Улицы'


@admin.register(DayTotal)
class DayTotalAdmin(admin.ModelAdmin):
    list_display = ['date', 'cold_kv_m_daily', 'hot_kv_m_daily', 'grand_total_kv_m']
    date_hierarchy = 'date'
    ordering = ['-date']


@admin.register(TechData)
class TechDataAdmin(admin.ModelAdmin):
    list_display = ['date', 'organization', 'district', 'pm_1sm', 'pm_2sm']
    list_filter = ['date', 'organization']
    date_hierarchy = 'date'
    ordering = ['-date']


@admin.register(TechDayExtra)
class TechDayExtraAdmin(admin.ModelAdmin):
    list_display = ['date', 'urd', 'dezh', 'bul', 'musor_m3_accumulated', 'sneg_m3_accumulated']
    date_hierarchy = 'date'
    ordering = ['-date']


# Импорт админки для динамической техники
from .admin_equipment import *

# Админка для новой системы учёта техники
from .models import EquipmentNew, EquipmentColumn, EquipmentSubcategory, DailyReport, ReportEntry, EquipmentDayExtra


class EquipmentColumnInline(admin.TabularInline):
    model = EquipmentColumn
    extra = 2
    fields = ['order', 'label', 'shift']


class EquipmentSubcategoryInline(admin.TabularInline):
    model = EquipmentSubcategory
    extra = 2
    fields = ['order', 'name']


@admin.register(EquipmentNew)
class EquipmentNewAdmin(admin.ModelAdmin):
    list_display = ['name', 'equipment_type', 'order', 'is_active']
    list_editable = ['order', 'is_active']
    list_filter = ['equipment_type', 'is_active']
    search_fields = ['name']
    inlines = [EquipmentColumnInline, EquipmentSubcategoryInline]


@admin.register(DailyReport)
class DailyReportAdmin(admin.ModelAdmin):
    list_display = ['date', 'created_at', 'updated_at']
    date_hierarchy = 'date'
    ordering = ['-date']


@admin.register(ReportEntry)
class ReportEntryAdmin(admin.ModelAdmin):
    list_display = ['report', 'organization', 'sub_row', 'equipment', 'value']
    list_filter = ['report__date', 'equipment', 'organization']
    search_fields = ['organization__name', 'equipment__name']
    date_hierarchy = 'report__date'


@admin.register(EquipmentDayExtra)
class EquipmentDayExtraAdmin(admin.ModelAdmin):
    list_display = ['report', 'urd', 'dezh', 'bul', 'privl_teh', 'sp', 'pr']
    list_filter = ['report__date']
    date_hierarchy = 'report__date'


# ==================== ШАБЛОНЫ ====================


class TemplateOrgInline(admin.TabularInline):
    model = TemplateOrg
    extra = 1
    fields = ['organization']
    verbose_name = 'Организация'
    verbose_name_plural = 'Организации'


class TemplateEquipmentInline(admin.TabularInline):
    model = TemplateEquipment
    extra = 1
    fields = ['equipment']
    verbose_name = 'Техника'
    verbose_name_plural = 'Техника'


@admin.register(Template)
class TemplateAdmin(admin.ModelAdmin):
    list_display = ['name', 'is_default', 'is_active', 'orgs_count', 'equipments_count']
    list_editable = ['is_default', 'is_active']
    inlines = [TemplateOrgInline, TemplateEquipmentInline]

    def orgs_count(self, obj):
        return obj.orgs.count()
    orgs_count.short_description = 'Орг.'

    def equipments_count(self, obj):
        return obj.equipments.count()
    equipments_count.short_description = 'Тех.'


class DayTemplateOrgInline(admin.TabularInline):
    model = DayTemplateOrg
    extra = 1
    fields = ['organization']
    verbose_name = 'Организация'
    verbose_name_plural = 'Организации'


@admin.register(DayTemplate)
class DayTemplateAdmin(admin.ModelAdmin):
    list_display = ['name', 'is_default', 'is_active', 'orgs_count']
    list_editable = ['is_default', 'is_active']
    inlines = [DayTemplateOrgInline]

    def orgs_count(self, obj):
        return obj.orgs.count()
    orgs_count.short_description = 'Орг.'
