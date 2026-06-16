"""
Контекстные процессоры для repairs app.
"""
from .permissions import (
    can_edit as can_edit_permission, 
    can_delete_reports,
    can_create_reports,
    is_admin,
    is_moderator,
    is_operator,
    is_regular_user
)


def permissions(request):
    """Добавляет права доступа в контекст шаблонов."""
    user = request.user
    return {
        'can_edit': can_edit_permission(user),
        'can_delete': can_delete_reports(user),
        'can_create': can_create_reports(user),
        'is_admin': is_admin(user),
        'is_moderator': is_moderator(user),
        'is_operator': is_operator(user),
        'is_regular_user': is_regular_user(user),
    }
