"""
Management command to initialize default data.
"""
from django.core.management.base import BaseCommand
from repairs.models import Organization, WorkType


class Command(BaseCommand):
    help = 'Initialize default organizations and work types'

    def handle(self, *args, **options):
        # Create work types
        work_types = [
            WorkType(id='cold_asphalt', name='Холодный асфальт', unit_type='kvm', has_tons=True, has_contractor=False, row_num=1),
            WorkType(id='recycler', name='Рециклер', unit_type='kvm', has_tons=True, has_contractor=False, row_num=2),
            WorkType(id='hot_asphalt_contractor', name='Горячий асфальт (Подрядчик)', unit_type='kvm', has_tons=True, has_contractor=True, row_num=3),
            WorkType(id='hot_asphalt', name='Горячий асфальт', unit_type='kvm', has_tons=True, has_contractor=False, row_num=4),
            WorkType(id='seam_sealing', name='Заливка швов', unit_type='pm', has_tons=False, has_contractor=False, row_num=5),
            WorkType(id='bcm', name='БЦМ', unit_type='kvm', has_tons=True, has_contractor=False, row_num=6),
        ]
        
        for wt in work_types:
            WorkType.objects.get_or_create(id=wt.id, defaults={
                'name': wt.name,
                'unit_type': wt.unit_type,
                'has_tons': wt.has_tons,
                'has_contractor': wt.has_contractor,
                'row_num': wt.row_num
            })
        
        self.stdout.write(self.style.SUCCESS(f'Created {len(work_types)} work types'))
        
        # Create organizations
        organizations = [
            Organization(id='rusich', name='"Русич"', short_name='Русич', row_num=1, in_tech_report=False),
            Organization(id='deu1', name='МКУ ДЭУ №1', short_name='ДЭУ №1', row_num=2, in_tech_report=True),
            Organization(id='deu3', name='МКУ ДЭУ №3', short_name='ДЭУ №3', row_num=3, in_tech_report=True),
            Organization(id='deu4', name='МКУ ДЭУ №4', short_name='ДЭУ №4', row_num=4, in_tech_report=True),
            Organization(id='deu5', name='МКУ ДЭУ №5', short_name='ДЭУ №5', row_num=5, in_tech_report=True),
            Organization(id='deu6', name='МКУ ДЭУ №6', short_name='ДЭУ №6', row_num=6, in_tech_report=True),
            Organization(id='dzerzhinka', name='МКУ "Дзержинка"', short_name='Дзерж.', row_num=7, in_tech_report=True),
            Organization(id='oktyabrskoe', name='МКУ "Октябрьское"', short_name='Октябр.', row_num=8, in_tech_report=True),
            Organization(id='deu_sovet', name='МКУ ДЭУ "Советского района"', short_name='ДЭУ Сов.', row_num=9, in_tech_report=True),
            Organization(id='gormost', name='Гормост', short_name='Гормост', row_num=10, in_tech_report=True),
            Organization(id='platnye', name='Платные парковки', short_name='Платные парковки', row_num=11, in_tech_report=True),
        ]
        
        for org in organizations:
            Organization.objects.get_or_create(id=org.id, defaults={
                'name': org.name,
                'short_name': org.short_name,
                'row_num': org.row_num,
                'in_tech_report': org.in_tech_report
            })
        
        self.stdout.write(self.style.SUCCESS(f'Created {len(organizations)} organizations'))
        self.stdout.write(self.style.SUCCESS('Initialization complete!'))
