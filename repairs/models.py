"""
Модели Django ORM для приложения учёта ямочного ремонта.
"""

from django.db import models
from django.utils import timezone


class Organization(models.Model):
    """Организации, выполняющие ремонт"""
    id = models.CharField('ID', max_length=50, primary_key=True)
    name = models.CharField('Название', max_length=200)
    short_name = models.CharField('Короткое название', max_length=50, blank=True, default='')
    row_num = models.IntegerField('Порядковый номер')
    is_active = models.BooleanField('Активна', default=True)
    in_tech_report = models.BooleanField('В отчёте по технике', default=False)
    has_sub_rows = models.BooleanField('Имеет подстроки', default=False)
    sub_row_labels = models.CharField('Метки подстрок', max_length=100, blank=True, default='')
    include_in_future_reports = models.BooleanField('Добавлять в последующие отчёты', default=True)

    class Meta:
        verbose_name = 'Организация'
        verbose_name_plural = 'Организации'
        ordering = ['row_num']

    def __str__(self):
        return self.name

    def get_sub_rows(self):
        """Вернуть список подстрок. Если labels заданы — распарсить, иначе Ц/Ж/З."""
        if self.has_sub_rows and self.sub_row_labels:
            return [s.strip() for s in self.sub_row_labels.split(',') if s.strip()]
        return ['Ц', 'Ж', 'З'] if self.has_sub_rows else ['']


class WorkType(models.Model):
    """Типы работ (секции)"""
    UNIT_TYPES = [
        ('kvm', 'кв.м.'),
        ('pm', 'погонных метров'),
    ]
    
    id = models.CharField('ID', max_length=50, primary_key=True)
    name = models.CharField('Название', max_length=200)
    unit_type = models.CharField('Единица измерения', max_length=20, choices=UNIT_TYPES, default='kvm')
    has_tons = models.BooleanField('Есть тонны', default=True)
    has_contractor = models.BooleanField('Можно менять подрядчика', default=False)
    row_num = models.IntegerField('Порядковый номер')
    
    class Meta:
        verbose_name = 'Тип работ'
        verbose_name_plural = 'Типы работ'
        ordering = ['row_num']
    
    def __str__(self):
        return self.name


class DailyData(models.Model):
    """Ежедневные данные по работам"""
    date = models.DateField('Дата', db_index=True)
    organization = models.ForeignKey(Organization, on_delete=models.CASCADE, verbose_name='Организация')
    work_type = models.ForeignKey(WorkType, on_delete=models.CASCADE, verbose_name='Тип работ')
    kv_m = models.FloatField('Кв. метры / Пог. метры', default=0.0)
    tons = models.FloatField('Тонны', default=0.0)
    streets = models.CharField('Улицы', max_length=500, blank=True, default='')
    contractor_name = models.CharField('Подрядчик', max_length=200, blank=True, default='')
    
    class Meta:
        verbose_name = 'Данные за день'
        verbose_name_plural = 'Данные за день'
        unique_together = ['date', 'organization', 'work_type']
        ordering = ['-date', 'organization__row_num', 'work_type__row_num']
        indexes = [
            models.Index(fields=['date', 'organization'], name='dd_date_org_idx'),
            models.Index(fields=['date', 'work_type'], name='dd_date_wt_idx'),
        ]
    
    def __str__(self):
        return f"{self.date.strftime('%d.%m.%Y')} - {self.organization.short_name} - {self.work_type.name}"


class DayTotal(models.Model):
    """Итоги за день"""
    date = models.DateField('Дата', unique=True, db_index=True)
    
    cold_kv_m_daily = models.FloatField('Холодный асфальт кв.м (день)', default=0.0)
    cold_tons_daily = models.FloatField('Холодный асфальт тонн (день)', default=0.0)
    cold_kv_m_accumulated = models.FloatField('Холодный асфальт кв.м (накоп)', default=0.0)
    cold_tons_accumulated = models.FloatField('Холодный асфальт тонн (накоп)', default=0.0)
    
    recycler_kv_m_daily = models.FloatField('Рециклер кв.м (день)', default=0.0)
    recycler_tons_daily = models.FloatField('Рециклер тонн (день)', default=0.0)
    recycler_kv_m_accumulated = models.FloatField('Рециклер кв.м (накоп)', default=0.0)
    recycler_tons_accumulated = models.FloatField('Рециклер тонн (накоп)', default=0.0)
    
    cast_kv_m_daily = models.FloatField('Литой асфальт кв.м (день)', default=0.0)
    cast_tons_daily = models.FloatField('Литой асфальт тонн (день)', default=0.0)
    cast_kv_m_accumulated = models.FloatField('Литой асфальт кв.м (накоп)', default=0.0)
    cast_tons_accumulated = models.FloatField('Литой асфальт тонн (накоп)', default=0.0)
    
    hot_contractor_kv_m_daily = models.FloatField('Гор. асфальт подрядчик кв.м (день)', default=0.0)
    hot_contractor_tons_daily = models.FloatField('Гор. асфальт подрядчик тонн (день)', default=0.0)
    hot_contractor_kv_m_accumulated = models.FloatField('Гор. асфальт подрядчик кв.м (накоп)', default=0.0)
    hot_contractor_tons_accumulated = models.FloatField('Гор. асфальт подрядчик тонн (накоп)', default=0.0)
    contractor_name = models.CharField('Наименование подрядчика', max_length=200, blank=True, default='Подрядчик')
    
    hot_kv_m_daily = models.FloatField('Горячий асфальт кв.м (день)', default=0.0)
    hot_tons_daily = models.FloatField('Горячий асфальт тонн (день)', default=0.0)
    hot_kv_m_accumulated = models.FloatField('Горячий асфальт кв.м (накоп)', default=0.0)
    hot_tons_accumulated = models.FloatField('Горячий асфальт тонн (накоп)', default=0.0)
    
    seam_pm_daily = models.FloatField('Герметизация швов п.м (день)', default=0.0)
    seam_pm_accumulated = models.FloatField('Герметизация швов п.м (накоп)', default=0.0)
    
    bcm_kv_m_daily = models.FloatField('БЦМ кв.м (день)', default=0.0)
    bcm_tons_daily = models.FloatField('БЦМ тонн (день)', default=0.0)
    bcm_kv_m_accumulated = models.FloatField('БЦМ кв.м (накоп)', default=0.0)
    bcm_tons_accumulated = models.FloatField('БЦМ тонн (накоп)', default=0.0)
    
    grand_total_kv_m = models.FloatField('Общий итог кв.м', default=0.0)
    grand_total_kv_m_accumulated = models.FloatField('Общий итог кв.м накоп', default=0.0)
    grand_total_pm = models.FloatField('Общий итог п.м', default=0.0)
    grand_total_pm_accumulated = models.FloatField('Общий итог п.м накоп', default=0.0)
    grand_total_tons = models.FloatField('Общий итог тонн', default=0.0)
    grand_total_tons_accumulated = models.FloatField('Общий итог тонн накоп', default=0.0)
    
    created_at = models.DateTimeField('Создано', auto_now_add=True)
    updated_at = models.DateTimeField('Обновлено', auto_now=True)
    
    class Meta:
        verbose_name = 'Итоги за день'
        verbose_name_plural = 'Итоги за день'
        ordering = ['-date']
    
    def __str__(self):
        return f"Итоги {self.date.strftime('%d.%m.%Y')}"


class TechData(models.Model):
    """Данные по технике за день по районам"""
    date = models.DateField('Дата', db_index=True)
    organization = models.ForeignKey(Organization, on_delete=models.CASCADE, verbose_name='Организация')
    district = models.CharField('Район', max_length=10, blank=True, default='')
    
    pm_1sm = models.FloatField('П/М 1 смена', default=0.0)
    pm_2sm = models.FloatField('П/М 2 смена', default=0.0)
    
    kerher_1sm = models.FloatField('Керхер 1 смена', default=0.0)
    kerher_2sm = models.FloatField('Керхер 2 смена', default=0.0)
    
    ilosos_1sm = models.FloatField('Илосос 1 смена', default=0.0)
    ilosos_2sm = models.FloatField('Илосос 2 смена', default=0.0)
    
    skandia_1sm = models.FloatField('Скандия 1 смена', default=0.0)
    skandia_tn_1 = models.FloatField('Скандия тонн 1', default=0.0)
    skandia_2sm = models.FloatField('Скандия 2 смена', default=0.0)
    skandia_tn_2 = models.FloatField('Скандия тонн 2', default=0.0)
    
    vpm_mkm_vkm_svipper_1sm = models.FloatField('ВПМ/МКМ/ВКМ/СВИППЕР 1 смена', default=0.0)
    vpm_mkm_vkm_svipper_tn = models.FloatField('ВПМ/МКМ/ВКМ/СВИППЕР тонн 1', default=0.0)
    vpm_mkm_vkm_svipper_2sm = models.FloatField('ВПМ/МКМ/ВКМ/СВИППЕР 2 смена', default=0.0)
    vpm_mkm_vkm_svipper_tn_2 = models.FloatField('ВПМ/МКМ/ВКМ/СВИППЕР тонн 2', default=0.0)
    
    lp_puma_1sm = models.FloatField('Л/п+ПУМА 1 смена', default=0.0)
    lp_puma_tn_1 = models.FloatField('Л/п+ПУМА тонн 1', default=0.0)
    lp_puma_2sm = models.FloatField('Л/п+ПУМА 2 смена', default=0.0)
    lp_puma_tn_2 = models.FloatField('Л/п+ПУМА тонн 2', default=0.0)
    
    mtz_1sm = models.FloatField('МТЗ 1 смена', default=0.0)
    mtz_2sm = models.FloatField('МТЗ 2 смена', default=0.0)
    
    pogruz_1sm = models.FloatField('Погрузчик 1 смена', default=0.0)
    pogruz_2sm = models.FloatField('Погрузчик 2 смена', default=0.0)
    
    greider_1sm = models.FloatField('Грейдер 1 смена', default=0.0)
    greider_2sm = models.FloatField('Грейдер 2 смена', default=0.0)
    
    kdm_1sm = models.FloatField('КДМ 1 смена', default=0.0)
    kdm_2sm = models.FloatField('КДМ 2 смена', default=0.0)
    
    ss1_kol = models.FloatField('С/С 1 смена количество', default=0.0)
    ss1_priv = models.FloatField('С/С 1 смена привлечённые', default=0.0)
    ss1_m3 = models.FloatField('С/С 1 смена м³', default=0.0)
    ss1_m3_sneg = models.FloatField('С/С 1 смена м³ снега', default=0.0)
    ss1_tn = models.FloatField('С/С 1 смена тонн', default=0.0)
    
    ss2_kol = models.FloatField('С/С 2 смена количество', default=0.0)
    ss2_priv = models.FloatField('С/С 2 смена привлечённые', default=0.0)
    ss2_m3 = models.FloatField('С/С 2 смена м³', default=0.0)
    ss2_m3_sneg = models.FloatField('С/С 2 смена м³ снега', default=0.0)
    ss2_tn = models.FloatField('С/С 2 смена тонн', default=0.0)
    
    created_at = models.DateTimeField('Создано', auto_now_add=True)
    updated_at = models.DateTimeField('Обновлено', auto_now=True)
    
    class Meta:
        verbose_name = 'Данные по технике'
        verbose_name_plural = 'Данные по технике'
        unique_together = ['date', 'organization', 'district']
        ordering = ['-date', 'organization__row_num']
    
    def __str__(self):
        return f"Техника {self.date.strftime('%d.%m.%Y')} - {self.organization.name} {self.district}"


class TechDayExtra(models.Model):
    """Дополнительные данные за день по технике (УРД, накопительные итоги)"""
    date = models.DateField('Дата', unique=True, db_index=True)
    
    urd = models.FloatField('УРД', default=0.0)
    dezh = models.FloatField('деж', default=0.0)
    bul = models.FloatField('бул.', default=0.0)
    privl_teh = models.FloatField('привл. тех.', default=0.0)
    sp = models.FloatField('с/п', default=0.0)
    pr = models.FloatField('П/Р', default=0.0)
    
    remont_m2_daily = models.FloatField('Текущий ремонт за день (м²)', default=0.0)
    reagent_tn_daily = models.FloatField('Высыпано реагента за день (тн)', default=0.0)
    pgm_tn_daily = models.FloatField('Высыпано ПГМ за день (тн)', default=0.0)
    
    musor_m3_daily = models.FloatField('Вывоз мусора за день (м³)', default=0.0)
    sneg_m3_daily = models.FloatField('Вывезено снега за день (м³)', default=0.0)
    gruz_tn_daily = models.FloatField('Вывезено грязи за день (тн)', default=0.0)
    
    musor_m3_accumulated = models.FloatField('Вывоз мусора м³ (накоп)', default=0.0)
    remont_m2_accumulated = models.FloatField('Текущий ремонт м² (накоп)', default=0.0)
    reagent_tn_accumulated = models.FloatField('Высыпано реагента тн (накоп)', default=0.0)
    pgm_tn_accumulated = models.FloatField('Высыпано ПГМ тн (накоп)', default=0.0)
    sneg_m3_accumulated = models.FloatField('Вывезено снега м³ (накоп)', default=0.0)
    gruz_tn_accumulated = models.FloatField('Вывезено грязи тн (накоп)', default=0.0)
    
    created_at = models.DateTimeField('Создано', auto_now_add=True)
    updated_at = models.DateTimeField('Обновлено', auto_now=True)
    
    class Meta:
        verbose_name = 'Доп. данные по технике'
        verbose_name_plural = 'Доп. данные по технике'
        ordering = ['-date']
    
    def __str__(self):
        return f"Доп. данные {self.date.strftime('%d.%m.%Y')}"


class Season(models.Model):
    """Сезон для группировки отчётов (например, 'Весна 2024', 'Лето 2024')"""
    name = models.CharField('Название сезона', max_length=100)
    start_date = models.DateField('Дата начала')
    end_date = models.DateField('Дата окончания')
    is_active = models.BooleanField('Активен', default=True)
    is_closed = models.BooleanField('Закрыт', default=False)
    closed_at = models.DateTimeField('Дата закрытия', null=True, blank=True)
    created_at = models.DateTimeField('Создано', auto_now_add=True)
    
    class Meta:
        verbose_name = 'Сезон'
        verbose_name_plural = 'Сезоны'
        ordering = ['-start_date']
    
    def __str__(self):
        return f"{self.name} ({self.start_date.strftime('%d.%m.%Y')} - {self.end_date.strftime('%d.%m.%Y')})"

# Добавляем недостающие поля к TechDayExtra через отдельную миграцию
# musor_m3_daily, sneg_m3_daily, gruz_tn_daily


class DayExcludedOrganization(models.Model):
    """Организации, исключённые из отчёта за конкретный день"""
    date = models.DateField('Дата', db_index=True)
    organization = models.ForeignKey(Organization, on_delete=models.CASCADE, verbose_name='Организация')
    excluded_at = models.DateTimeField('Исключена', auto_now_add=True)
    excluded_by = models.ForeignKey('auth.User', on_delete=models.SET_NULL, null=True, blank=True, verbose_name='Кем исключена')
    
    class Meta:
        verbose_name = 'Исключённая организация'
        verbose_name_plural = 'Исключённые организации'
        unique_together = ['date', 'organization']
        ordering = ['-date', 'organization__row_num']
    
    def __str__(self):
        return f"{self.date.strftime('%d.%m.%Y')} - {self.organization.short_name} (исключена)"


# Импорт динамических моделей техники
from .models_equipment import Equipment, DynamicTechData


# ==================== НОВАЯ СИСТЕМА УЧЁТА ТЕХНИКИ ====================


class EquipmentNew(models.Model):
    """Единица техники (новая система — единая динамическая таблица)"""
    TYPE_CHOICES = [
        ('standard', 'Стандартная'),
        ('sc_type', 'Сложная (С/С тип)'),
        ('custom', 'Произвольная (свои колонки)'),
    ]

    name = models.CharField('Название', max_length=200)
    order = models.PositiveIntegerField('Порядок', default=0)
    equipment_type = models.CharField('Тип', max_length=20, choices=TYPE_CHOICES, default='standard')
    is_active = models.BooleanField('Активна', default=True)
    apply_to_future = models.BooleanField('Применять ко всем будущим отчётам', default=True)

    class Meta:
        verbose_name = 'Единица техники (новая)'
        verbose_name_plural = 'Единицы техники (новая)'
        ordering = ['order']

    def __str__(self):
        return self.name


class EquipmentColumn(models.Model):
    """Колонка для standard-техники"""
    SHIFT_CHOICES = [
        (1, '1 смена'),
        (2, '2 смена'),
        (0, 'Метка (без данных)'),
    ]

    equipment = models.ForeignKey(EquipmentNew, on_delete=models.CASCADE, related_name='columns', verbose_name='Техника')
    order = models.PositiveIntegerField('Порядок', default=0)
    label = models.CharField('Метка', max_length=50)
    shift = models.SmallIntegerField('Смена', choices=SHIFT_CHOICES, default=0)
    count_in_total = models.BooleanField('Считать в Итого', default=True)

    class Meta:
        verbose_name = 'Колонка техники'
        verbose_name_plural = 'Колонки техники'
        ordering = ['order']

    def __str__(self):
        return f"{self.equipment.name} — {self.label}"


class EquipmentSubcategory(models.Model):
    """Подкатегория для sc_type техники"""
    equipment = models.ForeignKey(EquipmentNew, on_delete=models.CASCADE, related_name='subcategories', verbose_name='Техника')
    name = models.CharField('Название', max_length=100)
    order = models.PositiveIntegerField('Порядок', default=0)
    count_in_total = models.BooleanField('Считать в Итого', default=True)

    class Meta:
        verbose_name = 'Подкатегория техники'
        verbose_name_plural = 'Подкатегории техники'
        ordering = ['order']

    def __str__(self):
        return f"{self.equipment.name} — {self.name}"


class DailyReport(models.Model):
    """Сводка за день"""
    date = models.DateField('Дата', unique=True, db_index=True)
    created_at = models.DateTimeField('Создано', auto_now_add=True)
    updated_at = models.DateTimeField('Обновлено', auto_now=True)

    class Meta:
        verbose_name = 'Сводка за день'
        verbose_name_plural = 'Сводки за день'
        ordering = ['-date']

    def __str__(self):
        return self.date.strftime('%d.%m.%Y')


class EquipmentDayExtra(models.Model):
    """Дополнительные данные за день для новой системы техники"""
    report = models.OneToOneField(DailyReport, on_delete=models.CASCADE, related_name='extra', verbose_name='Сводка')

    urd = models.FloatField('УРД', default=0.0)
    dezh = models.FloatField('деж', default=0.0)
    bul = models.FloatField('бул.', default=0.0)
    privl_teh = models.FloatField('привл. тех.', default=0.0)
    sp = models.FloatField('с/п', default=0.0)
    pr = models.FloatField('П/Р', default=0.0)

    remont_m2_daily = models.FloatField('Текущий ремонт за день (м²)', default=0.0)
    reagent_tn_daily = models.FloatField('Высыпано реагента за день (тн)', default=0.0)
    pgm_tn_daily = models.FloatField('Высыпано ПГМ за день (тн)', default=0.0)

    musor_m3_daily = models.FloatField('Вывоз мусора за день (м³)', default=0.0)
    sneg_m3_daily = models.FloatField('Вывезено снега за день (м³)', default=0.0)
    gruz_tn_daily = models.FloatField('Вывезено грязи за день (тн)', default=0.0)

    musor_m3_accumulated = models.FloatField('Вывоз мусора м³ (накоп)', default=0.0)
    remont_m2_accumulated = models.FloatField('Текущий ремонт м² (накоп)', default=0.0)
    reagent_tn_accumulated = models.FloatField('Высыпано реагента тн (накоп)', default=0.0)
    pgm_tn_accumulated = models.FloatField('Высыпано ПГМ тн (накоп)', default=0.0)
    sneg_m3_accumulated = models.FloatField('Вывезено снега м³ (накоп)', default=0.0)
    gruz_tn_accumulated = models.FloatField('Вывезено грязи тн (накоп)', default=0.0)

    # Новые поля для накопительно
    kosh_ha_daily = models.FloatField('Кошение за день (га)', default=0.0)
    kosh_ha_accumulated = models.FloatField('Кошение га (накоп)', default=0.0)
    
    razmetka_mp_daily = models.FloatField('Разметка краска за день (м.п.)', default=0.0)
    razmetka_mp_accumulated = models.FloatField('Разметка краска м.п. (накоп)', default=0.0)
    
    razmetka_plastik_m2_daily = models.FloatField('Разметка пластик за день (м²)', default=0.0)
    razmetka_plastik_m2_accumulated = models.FloatField('Разметка пластик м² (накоп)', default=0.0)
    
    rotor_tn_daily = models.FloatField('Ротор за день (тн)', default=0.0)
    rotor_tn_accumulated = models.FloatField('Ротор тн (накоп)', default=0.0)

    custom_cells = models.JSONField('Доп. ячейки', default=list, blank=True)

    created_at = models.DateTimeField('Создано', auto_now_add=True)
    updated_at = models.DateTimeField('Обновлено', auto_now=True)

    class Meta:
        verbose_name = 'Доп. данные по технике (новая)'
        verbose_name_plural = 'Доп. данные по технике (новая)'
        ordering = ['-report__date']

    def __str__(self):
        return f"Доп. данные {self.report.date.strftime('%d.%m.%Y')}"


class ReportEntry(models.Model):
    """Одна ячейка данных отчёта"""
    report = models.ForeignKey(DailyReport, on_delete=models.CASCADE, related_name='entries', verbose_name='Сводка')
    organization = models.ForeignKey(Organization, on_delete=models.CASCADE, verbose_name='Организация')
    sub_row = models.CharField('Подстрока', max_length=1, blank=True, default='')
    equipment = models.ForeignKey(EquipmentNew, on_delete=models.CASCADE, verbose_name='Техника')
    equipment_column = models.ForeignKey(EquipmentColumn, on_delete=models.SET_NULL, null=True, blank=True, verbose_name='Колонка')
    subcategory = models.ForeignKey(EquipmentSubcategory, on_delete=models.SET_NULL, null=True, blank=True, verbose_name='Подкатегория')
    shift = models.PositiveSmallIntegerField('Смена', null=True, blank=True)
    value = models.DecimalField('Значение', max_digits=12, decimal_places=4, null=True, blank=True)

    class Meta:
        verbose_name = 'Запись отчёта'
        verbose_name_plural = 'Записи отчёта'
        unique_together = ['report', 'organization', 'sub_row', 'equipment', 'equipment_column', 'subcategory', 'shift']
        ordering = ['organization__row_num', 'sub_row', 'equipment__order']
        indexes = [
            models.Index(fields=['report', 'organization', 'equipment'], name='re_rpt_org_eq_idx'),
            models.Index(fields=['report', 'equipment'], name='re_rpt_eq_idx'),
        ]

    def __str__(self):
        parts = [str(self.organization), str(self.equipment)]
        if self.sub_row:
            parts.append(self.sub_row)
        if self.equipment_column:
            parts.append(str(self.equipment_column.label))
        if self.subcategory:
            parts.append(str(self.subcategory.name))
        if self.shift:
            parts.append(f'{self.shift}см')
        return ' — '.join(parts)


# ==================== ШАБЛОНЫ ЗАПОЛНЕНИЯ ====================


class Template(models.Model):
    """Шаблон заполнения отчёта (для техники)"""
    name = models.CharField('Название шаблона', max_length=200)
    is_default = models.BooleanField('По умолчанию', default=False)
    is_active = models.BooleanField('Активен', default=True)
    created_at = models.DateTimeField('Создано', auto_now_add=True)
    updated_at = models.DateTimeField('Обновлено', auto_now=True)

    class Meta:
        verbose_name = 'Шаблон (техника)'
        verbose_name_plural = 'Шаблоны (техника)'
        ordering = ['-is_default', 'name']

    def __str__(self):
        suffix = ' (по умолчанию)' if self.is_default else ''
        return f'{self.name}{suffix}'

    def save(self, *args, **kwargs):
        if self.is_default:
            Template.objects.filter(is_default=True).update(is_default=False)
        super().save(*args, **kwargs)


class TemplateOrg(models.Model):
    """Организация в шаблоне"""
    template = models.ForeignKey(Template, on_delete=models.CASCADE, related_name='orgs', verbose_name='Шаблон')
    organization = models.ForeignKey(Organization, on_delete=models.CASCADE, verbose_name='Организация')

    class Meta:
        verbose_name = 'Организация в шаблоне'
        verbose_name_plural = 'Организации в шаблоне'
        unique_together = ['template', 'organization']
        ordering = ['organization__row_num']

    def __str__(self):
        return f'{self.template.name} — {self.organization.name}'


class TemplateEquipment(models.Model):
    """Техника в шаблоне"""
    template = models.ForeignKey(Template, on_delete=models.CASCADE, related_name='equipments', verbose_name='Шаблон')
    equipment = models.ForeignKey(EquipmentNew, on_delete=models.CASCADE, verbose_name='Техника')

    class Meta:
        verbose_name = 'Техника в шаблоне'
        verbose_name_plural = 'Техника в шаблоне'
        unique_together = ['template', 'equipment']
        ordering = ['equipment__order']

    def __str__(self):
        return f'{self.template.name} — {self.equipment.name}'


class DayTemplate(models.Model):
    """Шаблон заполнения отчёта ямочного ремонта"""
    name = models.CharField('Название шаблона', max_length=200)
    is_default = models.BooleanField('По умолчанию', default=False)
    is_active = models.BooleanField('Активен', default=True)
    created_at = models.DateTimeField('Создано', auto_now_add=True)
    updated_at = models.DateTimeField('Обновлено', auto_now=True)

    class Meta:
        verbose_name = 'Шаблон (ямочный)'
        verbose_name_plural = 'Шаблоны (ямочный)'
        ordering = ['-is_default', 'name']

    def __str__(self):
        suffix = ' (по умолчанию)' if self.is_default else ''
        return f'{self.name}{suffix}'

    def save(self, *args, **kwargs):
        if self.is_default:
            DayTemplate.objects.filter(is_default=True).update(is_default=False)
        super().save(*args, **kwargs)


class DayTemplateOrg(models.Model):
    """Организация в шаблоне ямочного ремонта"""
    template = models.ForeignKey(DayTemplate, on_delete=models.CASCADE, related_name='orgs', verbose_name='Шаблон')
    organization = models.ForeignKey(Organization, on_delete=models.CASCADE, verbose_name='Организация')

    class Meta:
        verbose_name = 'Организация в шаблоне (ямочный)'
        verbose_name_plural = 'Организации в шаблоне (ямочный)'
        unique_together = ['template', 'organization']
        ordering = ['organization__row_num']

    def __str__(self):
        return f'{self.template.name} — {self.organization.name}'


# ==================== ШАБЛОНЫ МУСОР ====================


class GarbageTemplate(models.Model):
    """Шаблон заполнения отчёта погрузки грязи"""
    name = models.CharField('Название шаблона', max_length=200)
    is_default = models.BooleanField('По умолчанию', default=False)
    is_active = models.BooleanField('Активен', default=True)
    created_at = models.DateTimeField('Создано', auto_now_add=True)
    updated_at = models.DateTimeField('Обновлено', auto_now=True)

    class Meta:
        verbose_name = 'Шаблон (мусор)'
        verbose_name_plural = 'Шаблоны (мусор)'
        ordering = ['-is_default', 'name']

    def __str__(self):
        suffix = ' (по умолчанию)' if self.is_default else ''
        return f'{self.name}{suffix}'

    def save(self, *args, **kwargs):
        if self.is_default:
            GarbageTemplate.objects.filter(is_default=True).update(is_default=False)
        super().save(*args, **kwargs)


class GarbageTemplateOrg(models.Model):
    """Организация в шаблоне мусора"""
    template = models.ForeignKey(GarbageTemplate, on_delete=models.CASCADE, related_name='orgs', verbose_name='Шаблон')
    organization = models.ForeignKey(Organization, on_delete=models.CASCADE, verbose_name='Организация')

    class Meta:
        verbose_name = 'Организация в шаблоне (мусор)'
        verbose_name_plural = 'Организации в шаблоне (мусор)'
        unique_together = ['template', 'organization']
        ordering = ['organization__row_num']

    def __str__(self):
        return f'{self.template.name} — {self.organization.name}'


# ==================== ТАБЛИЦА МУСОР (ПОГРУЗКА ГРЯЗИ) ====================


class GarbageReport(models.Model):
    """Отчёт «Погрузка грязи» за день"""
    date = models.DateField('Дата', unique=True, db_index=True)
    created_at = models.DateTimeField('Создано', auto_now_add=True)
    updated_at = models.DateTimeField('Обновлено', auto_now=True)

    class Meta:
        verbose_name = 'Отчёт Мусор'
        verbose_name_plural = 'Отчёты Мусор'
        ordering = ['-date']

    def __str__(self):
        return f'Мусор {self.date.strftime("%d.%m.%Y")}'


class GarbageEntry(models.Model):
    """Строка отчёта «Погрузка грязи»"""
    report = models.ForeignKey(GarbageReport, on_delete=models.CASCADE, related_name='entries', verbose_name='Отчёт')
    organization = models.ForeignKey(Organization, on_delete=models.CASCADE, verbose_name='Организация')
    district = models.CharField('Район (Ц/Ж/З)', max_length=10, blank=True, default='')
    row_index = models.PositiveSmallIntegerField('Порядок строки', default=0)

    # 1 смена
    street_1 = models.CharField('Улица (1 см.)', max_length=300, blank=True, default='')
    workers_1 = models.FloatField('Чел. (1 см.)', null=True, blank=True)
    a_dorog_1 = models.FloatField('а/дорог (1 см.)', null=True, blank=True)
    trot_1 = models.FloatField('трот-в (1 см.)', null=True, blank=True)
    parkovok_1 = models.FloatField('парковок (1 см.)', null=True, blank=True)
    znak_1 = models.FloatField('дорож.знак-ов (1 см.)', null=True, blank=True)
    ostr_1 = models.FloatField('остр/б-ти (1 см.)', null=True, blank=True)
    pesh_ogr_1 = models.FloatField('пеш. Огр-й 2 гр. (1 см.)', null=True, blank=True)
    volna_1 = models.FloatField('волна (1 см.)', null=True, blank=True)
    jersey_1 = models.FloatField('джерси (1 см.)', null=True, blank=True)
    ostr_b_1 = models.FloatField('«Остр.б-ти» очищено (1 см.)', null=True, blank=True)
    oot_1 = models.FloatField('ООТ (1 см.)', null=True, blank=True)
    parkings_1 = models.FloatField('парковки очищено (1 см.)', null=True, blank=True)
    pesh_per_1 = models.FloatField('пеш. Перех. (1 см.)', null=True, blank=True)
    podmest_1 = models.FloatField('подмет.трот-в (1 см.)', null=True, blank=True)

    # 2 смена
    street_2 = models.CharField('Улица (2 см.)', max_length=300, blank=True, default='')
    workers_2 = models.FloatField('Чел. (2 см.)', null=True, blank=True)
    a_dorog_2 = models.FloatField('а/дорог (2 см.)', null=True, blank=True)
    trot_2 = models.FloatField('трот-в (2 см.)', null=True, blank=True)
    parkovok_2 = models.FloatField('парковок (2 см.)', null=True, blank=True)
    znak_2 = models.FloatField('дорож.знак-ов (2 см.)', null=True, blank=True)
    ostr_2 = models.FloatField('остр/б-ти (2 см.)', null=True, blank=True)
    pesh_ogr_2 = models.FloatField('пеш. Огр-й 2 гр. (2 см.)', null=True, blank=True)
    volna_2 = models.FloatField('волна (2 см.)', null=True, blank=True)
    jersey_2 = models.FloatField('джерси (2 см.)', null=True, blank=True)
    ostr_b_2 = models.FloatField('«Остр.б-ти» очищено (2 см.)', null=True, blank=True)
    oot_2 = models.FloatField('ООТ (2 см.)', null=True, blank=True)
    parkings_2 = models.FloatField('парковки очищено (2 см.)', null=True, blank=True)
    pesh_per_2 = models.FloatField('пеш. Перех. (2 см.)', null=True, blank=True)
    podmest_2 = models.FloatField('подмет.трот-в (2 см.)', null=True, blank=True)

    created_at = models.DateTimeField('Создано', auto_now_add=True)
    updated_at = models.DateTimeField('Обновлено', auto_now=True)

    # Дополнительные поля мойки
    oot_wash_1 = models.FloatField('ООТ мойка (1 см.)', null=True, blank=True)
    oot_wash_2 = models.FloatField('ООТ мойка (2 см.)', null=True, blank=True)

    # Дополнительные поля очищено
    dorog_och_1 = models.FloatField('дорог очищено (1 см.)', null=True, blank=True)
    dorog_och_2 = models.FloatField('дорог очищено (2 см.)', null=True, blank=True)
    trot_och_1 = models.FloatField('тр-ров очищено (1 см.)', null=True, blank=True)
    trot_och_2 = models.FloatField('тр-ров очищено (2 см.)', null=True, blank=True)
    karmany_1 = models.FloatField('карманы (1 см.)', null=True, blank=True)
    karmany_2 = models.FloatField('карманы (2 см.)', null=True, blank=True)
    pesh_ogr_och_1 = models.FloatField('пеш/огр очищено (1 см.)', null=True, blank=True)
    pesh_ogr_och_2 = models.FloatField('пеш/огр очищено (2 см.)', null=True, blank=True)

    # Ветки
    vetki_m3_1 = models.FloatField('ветки м3 (1 см.)', null=True, blank=True)
    vetki_m3_2 = models.FloatField('ветки м3 (2 см.)', null=True, blank=True)

    NUMERIC_FIELDS = [
        'workers', 'a_dorog', 'trot', 'oot_wash', 'parkovok', 'ostr', 'znak', 'pesh_ogr',
        'volna', 'jersey',
        'dorog_och', 'trot_och', 'oot', 'karmany', 'parkings', 'ostr_b', 'pesh_ogr_och',
        'pesh_per', 'podmest',
        'vetki_m3',
    ]

    class Meta:
        verbose_name = 'Строка отчёта Мусор'
        verbose_name_plural = 'Строки отчёта Мусор'
        ordering = ['organization__row_num', 'district', 'row_index']
        indexes = [
            models.Index(fields=['report', 'organization', 'district'], name='ge_rpt_org_dist_idx'),
        ]

    def __str__(self):
        return f'{self.report.date} {self.organization.short_name} {self.district} #{self.row_index}'
