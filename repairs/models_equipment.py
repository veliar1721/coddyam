"""
Модели для динамической техники с гибкой системой единиц измерения.
"""
from django.db import models
from .models import Organization


class Equipment(models.Model):
    """
    Техника с настраиваемыми колонками и единицами измерения.
    
    Примеры конфигураций:
    - Простая (2 колонки): [{"shift": 1, "unit": ""}, {"shift": 2, "unit": ""}]
    - Усложненная (3 колонки): [{"shift": 1, "unit": ""}, {"shift": 1, "unit": "м³"}, {"shift": 2, "unit": ""}]
    - Сложная (4 колонки): [{"shift": 1, "unit": ""}, {"shift": 1, "unit": "м³"}, {"shift": 2, "unit": ""}, {"shift": 2, "unit": "м³"}]
    """
    UNIT_CHOICES = [
        ('', 'шт.'),
        ('м³', 'м³'),
        ('тн', 'тн'),
        ('м', 'м'),
        ('км', 'км'),
        ('час', 'час'),
    ]
    
    id = models.CharField('ID', max_length=50, primary_key=True)
    name = models.CharField('Название', max_length=100)
    short_name = models.CharField('Краткое название', max_length=20)
    order = models.IntegerField('Порядок', default=0)
    is_active = models.BooleanField('Активна', default=True)
    
    # Конфигурация колонок: список словарей {"shift": 1 или 2, "unit": "единица"}
    # shift - смена (1 или 2)
    # unit - единица измерения ("", "м³", "тн", etc.)
    columns_config = models.JSONField(
        'Конфигурация колонок',
        default=list,
        help_text='Пример: [{"shift": 1, "unit": ""}, {"shift": 1, "unit": "м³"}, {"shift": 2, "unit": ""}, {"shift": 2, "unit": "м³"}]'
    )
    
    class Meta:
        ordering = ['order', 'id']
        verbose_name = 'Техника'
        verbose_name_plural = 'Техника'
    
    def __str__(self):
        return self.name
    
    @property
    def col_count(self):
        return len(self.columns_config)
    
    def get_columns_display(self):
        """Возвращает список заголовков колонок для отображения"""
        result = []
        for col in self.columns_config:
            shift = col.get('shift', 1)
            unit = col.get('unit', '')
            if unit:
                result.append(f"{shift}см {unit}")
            else:
                result.append(f"{shift}см")
        return result
    
    def get_shift_columns(self, shift):
        """Возвращает колонки для указанной смены"""
        return [col for col in self.columns_config if col.get('shift') == shift]
    
    def get_colspan(self):
        """Возвращает общее количество колонок для rowspan"""
        return self.col_count


class DynamicTechData(models.Model):
    """
    Данные для динамической техники.
    Значения хранятся в виде списка чисел, соответствующего columns_config.
    """
    date = models.DateField('Дата')
    organization = models.ForeignKey(Organization, on_delete=models.CASCADE, verbose_name='Организация')
    district = models.CharField('Район', max_length=10, blank=True, default='')
    equipment = models.ForeignKey(Equipment, on_delete=models.CASCADE, verbose_name='Техника')
    
    # Значения колонок как список: [5.0, 10.5, 3.0, 7.5]
    # Индексы соответствуют columns_config в Equipment
    values = models.JSONField('Значения', default=list)
    
    class Meta:
        verbose_name = 'Данные динамической техники'
        verbose_name_plural = 'Данные динамической техники'
        unique_together = ['date', 'organization', 'district', 'equipment']
    
    def __str__(self):
        return f"{self.equipment.name} - {self.date} - {self.organization.short_name}"
    
    def get_value(self, index):
        """Получить значение по индексу колонки"""
        if 0 <= index < len(self.values):
            return self.values[index] or 0
        return 0
