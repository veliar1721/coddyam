"""
Формы Django для приложения учёта ямочного ремонта.
"""

from django import forms
from django.utils import timezone
from .models import DailyData, TechData, TechDayExtra


class DateForm(forms.Form):
    """Форма выбора даты"""
    date = forms.DateField(
        label='Дата',
        input_formats=['%d.%m.%Y'],
        widget=forms.DateInput(attrs={'class': 'form-control', 'placeholder': 'ДД.ММ.ГГГГ'})
    )


class DailyDataForm(forms.ModelForm):
    """Форма для данных за день"""
    class Meta:
        model = DailyData
        fields = ['kv_m', 'tons', 'streets', 'contractor_name']
        widgets = {
            'kv_m': forms.NumberInput(attrs={'class': 'form-control form-control-sm', 'step': '0.01'}),
            'tons': forms.NumberInput(attrs={'class': 'form-control form-control-sm', 'step': '0.01'}),
            'streets': forms.Textarea(attrs={'class': 'form-control form-control-sm', 'rows': 2}),
            'contractor_name': forms.TextInput(attrs={'class': 'form-control form-control-sm'}),
        }


class TechDataForm(forms.ModelForm):
    """Форма для данных по технике"""
    class Meta:
        model = TechData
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
        widgets = {
            field: forms.NumberInput(attrs={'class': 'form-control form-control-sm', 'step': '0.01'})
            for field in fields
        }


class TechDayExtraForm(forms.ModelForm):
    """Форма для дополнительных данных по технике"""
    class Meta:
        model = TechDayExtra
        fields = [
            'urd', 'dezh', 'bul', 'privl_teh', 'sp', 'pr',
            'remont_m2_daily', 'reagent_tn_daily', 'pgm_tn_daily',
        ]
        widgets = {
            'urd': forms.NumberInput(attrs={'class': 'form-control form-control-sm', 'step': '0.01'}),
            'dezh': forms.NumberInput(attrs={'class': 'form-control form-control-sm', 'step': '0.01'}),
            'bul': forms.NumberInput(attrs={'class': 'form-control form-control-sm', 'step': '0.01'}),
            'privl_teh': forms.NumberInput(attrs={'class': 'form-control form-control-sm', 'step': '0.01'}),
            'sp': forms.NumberInput(attrs={'class': 'form-control form-control-sm', 'step': '0.01'}),
            'pr': forms.NumberInput(attrs={'class': 'form-control form-control-sm', 'step': '0.01'}),
            'remont_m2_daily': forms.NumberInput(attrs={'class': 'form-control form-control-sm', 'step': '0.01'}),
            'reagent_tn_daily': forms.NumberInput(attrs={'class': 'form-control form-control-sm', 'step': '0.01'}),
            'pgm_tn_daily': forms.NumberInput(attrs={'class': 'form-control form-control-sm', 'step': '0.01'}),
        }


class BulkTechDataForm(forms.Form):
    """Форма для массового ввода данных по технике"""
    def __init__(self, *args, organizations=None, **kwargs):
        super().__init__(*args, **kwargs)
        
        if organizations:
            for org in organizations:
                if org.id == 'deu1':
                    # ДЭУ №1 имеет разбивку по районам
                    for district in ['Ц', 'Ж', 'З']:
                        self._add_district_fields(org, district)
                else:
                    self._add_org_fields(org)
    
    def _add_district_fields(self, org, district):
        """Добавить поля для района"""
        prefix = f"{org.id}_{district}"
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
        for field in fields:
            self.fields[f'{prefix}_{field}'] = forms.FloatField(
                required=False,
                initial=0,
                widget=forms.NumberInput(attrs={'class': 'form-control form-control-sm', 'step': '0.01'})
            )
    
    def _add_org_fields(self, org):
        """Добавить поля для организации без районов"""
        prefix = org.id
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
        for field in fields:
            self.fields[f'{prefix}_{field}'] = forms.FloatField(
                required=False,
                initial=0,
                widget=forms.NumberInput(attrs={'class': 'form-control form-control-sm', 'step': '0.01'})
            )
