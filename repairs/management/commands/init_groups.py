"""
Команда для создания групп пользователей.
"""
from django.core.management.base import BaseCommand
from django.contrib.auth.models import Group, Permission


class Command(BaseCommand):
    help = 'Создаёт группы пользователей для системы учёта'

    def handle(self, *args, **options):
        # Создаём группы
        groups = {
            'Moderators': 'Модераторы - могут редактировать и удалять отчёты',
            'Operators': 'Операторы - могут создавать отчёты',
            'Users': 'Пользователи - только просмотр архива',
        }
        
        for group_name, description in groups.items():
            group, created = Group.objects.get_or_create(name=group_name)
            if created:
                self.stdout.write(self.style.SUCCESS(f'✓ Создана группа "{group_name}" - {description}'))
            else:
                self.stdout.write(self.style.WARNING(f'Группа "{group_name}" уже существует'))
        
        self.stdout.write(self.style.SUCCESS('\nГруппы созданы! Теперь назначьте пользователей в соответствующие группы через админку.'))
