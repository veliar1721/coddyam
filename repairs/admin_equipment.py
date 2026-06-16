"""
Админка для управления динамической техникой.
"""
from django import forms
from django.contrib import admin
from .models_equipment import Equipment, DynamicTechData


class EquipmentColumnForm(forms.Form):
    """Форма для одной колонки"""
    shift = forms.ChoiceField(
        choices=[(1, '1 смена'), (2, '2 смена')],
        label='Смена',
        widget=forms.Select(attrs={'class': 'form-select'})
    )
    unit = forms.ChoiceField(
        choices=Equipment.UNIT_CHOICES,
        label='Единица измерения',
        required=False,
        widget=forms.Select(attrs={'class': 'form-select'})
    )


class EquipmentAdminForm(forms.ModelForm):
    """Форма для Equipment с динамическими колонками"""
    
    # Дополнительные поля для упрощенного создания колонок
    column_pattern = forms.ChoiceField(
        choices=[
            ('simple', 'Простая (1см, 2см)'),
            ('with_unit', 'С единицей (1см, тн, 2см, тн)'),
            ('complex', 'Сложная (1см, м³, тн, 2см, м³, тн)'),
            ('custom', 'Произвольная (настроить вручную)'),
        ],
        label='Шаблон колонок',
        initial='simple',
        required=False,
        help_text='Выберите шаблон или "Произвольная" для ручной настройки'
    )
    
    unit_for_pattern = forms.ChoiceField(
        choices=[('тн', 'тн'), ('м³', 'м³'), ('м', 'м'), ('км', 'км'), ('час', 'час')],
        label='Единица измерения для шаблона',
        initial='тн',
        required=False,
    )
    
    class Meta:
        model = Equipment
        fields = ['id', 'name', 'short_name', 'order', 'is_active', 'columns_config', 'column_pattern', 'unit_for_pattern']
        widgets = {
            'columns_config': forms.Textarea(attrs={'rows': 4, 'class': 'vLargeTextField'}),
        }
        help_texts = {
            'columns_config': 'JSON формат: [{"shift": 1, "unit": ""}, {"shift": 1, "unit": "м³"}, {"shift": 2, "unit": ""}, {"shift": 2, "unit": "м³"}]',
        }
    
    def clean(self):
        cleaned_data = super().clean()
        pattern = cleaned_data.get('column_pattern')
        unit = cleaned_data.get('unit_for_pattern', 'тн')
        
        # Если выбран шаблон, генерируем columns_config
        if pattern and pattern != 'custom':
            if pattern == 'simple':
                cleaned_data['columns_config'] = [
                    {'shift': 1, 'unit': ''},
                    {'shift': 2, 'unit': ''}
                ]
            elif pattern == 'with_unit':
                cleaned_data['columns_config'] = [
                    {'shift': 1, 'unit': ''},
                    {'shift': 1, 'unit': unit},
                    {'shift': 2, 'unit': ''},
                    {'shift': 2, 'unit': unit}
                ]
            elif pattern == 'complex':
                cleaned_data['columns_config'] = [
                    {'shift': 1, 'unit': ''},
                    {'shift': 1, 'unit': unit},
                    {'shift': 1, 'unit': 'тн'},
                    {'shift': 2, 'unit': ''},
                    {'shift': 2, 'unit': unit},
                    {'shift': 2, 'unit': 'тн'}
                ]
        
        return cleaned_data
    
    def save(self, commit=True):
        instance = super().save(commit=False)
        
        # Применяем сгенерированную конфигурацию
        pattern = self.cleaned_data.get('column_pattern')
        if pattern and pattern != 'custom':
            instance.columns_config = self.cleaned_data.get('columns_config', [])
        
        if commit:
            instance.save()
        return instance


@admin.register(Equipment)
class EquipmentAdmin(admin.ModelAdmin):
    form = EquipmentAdminForm
    list_display = ['id', 'name', 'short_name', 'col_count', 'order', 'is_active']
    list_editable = ['order', 'is_active']
    list_filter = ['is_active']
    search_fields = ['name', 'short_name', 'id']
    
    fieldsets = (
        (None, {
            'fields': ('id', 'name', 'short_name', 'order', 'is_active')
        }),
        ('Конфигурация колонок', {
            'fields': ('column_pattern', 'unit_for_pattern'),
            'description': 'Выберите шаблон для быстрого создания колонок'
        }),
        ('Ручная настройка (для произвольной конфигурации)', {
            'fields': ('columns_config',),
            'classes': ('collapse',),
            'description': 'Используйте только если шаблоны не подходят. Формат: [{"shift": 1, "unit": ""}, ...]'
        }),
    )


@admin.register(DynamicTechData)
class DynamicTechDataAdmin(admin.ModelAdmin):
    list_display = ['date', 'organization', 'equipment', 'district', 'values']
    list_filter = ['date', 'equipment', 'organization']
    search_fields = ['organization__name', 'equipment__name']
    date_hierarchy = 'date'
