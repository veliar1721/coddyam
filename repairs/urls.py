"""
URL configuration for repairs app.
"""
from django.urls import path
from . import views

urlpatterns = [
    # Главная страница
    path('', views.index, name='index'),
    path('stats/<str:date_str>/', views.index, name='index_date'),
    
    # Страница выбора таблиц (для операторов)
    path('tables/', views.tables_view, name='tables'),
    
    # Отчёты по работам
    path('day/<str:date_str>/', views.day_view, name='day_view'),
    path('day/<str:date_str>/edit/', views.day_edit, name='day_edit'),
    
    # Старые /tech/ URL теперь перенаправляют на новую систему /equipment/
    path('tech/<str:date_str>/', views.tech_redirect_view, name='tech_view'),
    path('tech/<str:date_str>/edit/', views.tech_redirect_edit, name='tech_edit'),
    path('api/delete-tech-day/<str:date_str>/', views.delete_tech_day, name='delete_tech_day'),
    path('api/available-tech-orgs/<str:date_str>/', views.api_available_tech_orgs, name='api_available_tech_orgs'),
    path('api/add-org-to-tech/<str:date_str>/', views.api_add_org_to_tech, name='api_add_org_to_tech'),
    path('api/create-org-tech/<str:date_str>/', views.api_create_organization_tech, name='api_create_org_tech'),
    path('api/delete-tech-rows/<str:date_str>/', views.api_delete_tech_rows, name='api_delete_tech_rows'),
    
    # Экспорт в Excel
    path('export/tech/<str:date_str>/', views.export_tech_excel, name='export_tech_excel'),
    path('export/day/<str:date_str>/', views.export_day_excel, name='export_day_excel'),
    
    # API для ямочного ремонта (добавление/удаление организаций)
    path('api/available-orgs/<str:date_str>/', views.api_available_orgs, name='api_available_orgs'),
    path('api/add-org-to-day/<str:date_str>/', views.api_add_org_to_day, name='api_add_org_to_day'),
    path('api/create-org/<str:date_str>/', views.api_create_organization, name='api_create_org'),
    path('api/delete-day-rows/<str:date_str>/', views.api_delete_day_rows, name='api_delete_day_rows'),
    path('api/delete-report/<str:date_str>/', views.api_delete_report, name='api_delete_report'),
    path('api/delete-report-part/<str:date_str>/', views.api_delete_report_part, name='api_delete_report_part'),
    path('api/delete-reports/', views.api_delete_reports, name='api_delete_reports'),
    path('api/save-org-data/<str:date_str>/', views.api_save_org_data, name='api_save_org_data'),
    path('api/save-contractor/<str:date_str>/', views.api_save_contractor, name='api_save_contractor'),
    
    # Справочники
    path('organizations/', views.organizations_list, name='organizations'),
    path('reports/', views.reports_list, name='reports_list'),
    
    # Сезоны
    path('seasons/', views.seasons_list, name='seasons_list'),
    path('seasons/<int:season_id>/download/', views.season_report_download, name='season_report_download'),
    
    # API для динамической техники
    path('api/equipment/structure/', views.api_equipment_structure, name='api_equipment_structure'),
    path('api/equipment/data/<str:date_str>/', views.api_equipment_data, name='api_equipment_data'),
    path('api/equipment/save/<str:date_str>/', views.api_equipment_save, name='api_equipment_save'),

    # Новая система учёта техники (единая динамическая таблица)
    path('equipment/<str:date_str>/', views.equipment_report_view, name='equipment_report_view'),
    path('equipment/<str:date_str>/edit/', views.equipment_report_edit, name='equipment_report_edit'),
    path('api/save-remont-daily/<str:date_str>/', views.api_save_remont_daily, name='api_save_remont_daily'),
    path('report/<int:report_id>/export/', views.export_report, name='export_report'),

    # Шаблоны техники
    path('templates/', views.template_list, name='template_list'),
    path('templates/create/', views.template_create, name='template_create'),
    path('templates/<int:template_id>/update/', views.template_update, name='template_update'),
    path('templates/<int:template_id>/delete/', views.template_delete, name='template_delete'),
    path('templates/<int:template_id>/default/', views.template_set_default, name='template_set_default'),
    path('templates/api/create-org/', views.template_create_org, name='template_create_org'),
    path('templates/api/create-eq/', views.template_create_eq, name='template_create_eq'),

    # Шаблоны ямочного ремонта
    path('day-templates/', views.day_template_list, name='day_template_list'),
    path('day-templates/create/', views.day_template_create, name='day_template_create'),
    path('day-templates/<int:template_id>/update/', views.day_template_update, name='day_template_update'),
    path('day-templates/<int:template_id>/delete/', views.day_template_delete, name='day_template_delete'),
    path('day-templates/<int:template_id>/default/', views.day_template_set_default, name='day_template_set_default'),

    # Таблица Мусор (Погрузка грязи)
    path('garbage/<str:date_str>/', views.garbage_view, name='garbage_view'),
    path('garbage/<str:date_str>/edit/', views.garbage_edit, name='garbage_edit'),
    path('export/garbage/<str:date_str>/', views.export_garbage_excel, name='export_garbage_excel'),
    path('api/garbage/streets/', views.api_garbage_streets, name='api_garbage_streets'),

    # Шаблоны мусора
    path('garbage-templates/', views.garbage_template_list, name='garbage_template_list'),
    path('garbage-templates/create/', views.garbage_template_create, name='garbage_template_create'),
    path('garbage-templates/<int:template_id>/update/', views.garbage_template_update, name='garbage_template_update'),
    path('garbage-templates/<int:template_id>/delete/', views.garbage_template_delete, name='garbage_template_delete'),
    path('garbage-templates/<int:template_id>/default/', views.garbage_template_set_default, name='garbage_template_set_default'),

    # Управление пользователями (только Admin)
    path('users/', views.user_management, name='user_management'),
]
