"""
Утилиты для проверки прав доступа.
"""
from django.contrib.auth.decorators import user_passes_test
from functools import wraps
from django.core.exceptions import PermissionDenied


def is_admin(user):
    """Проверить, является ли пользователь админом (superuser)"""
    if not user.is_authenticated:
        return False
    return user.is_superuser


def is_moderator(user):
    """Проверить, является ли пользователь модератором (включая админов)"""
    if not user.is_authenticated:
        return False
    return user.is_superuser or user.groups.filter(name='Moderators').exists()


def is_operator(user):
    """Проверить, является ли пользователь оператором (и не админ/модератор)"""
    if not user.is_authenticated:
        return False
    if user.is_superuser or user.groups.filter(name='Moderators').exists():
        return False
    return user.groups.filter(name='Operators').exists()


def is_regular_user(user):
    """Проверить, является ли пользователь обычным пользователем (только просмотр, не оператор/модератор/админ)"""
    if not user.is_authenticated:
        return False
    # Если пользователь в привилегированных группах - не regular_user
    if user.is_superuser or user.groups.filter(name__in=['Moderators', 'Operators']).exists():
        return False
    return user.groups.filter(name='Users').exists()


def is_admin_or_moderator(user):
    """Проверить, является ли пользователь админом или модератором"""
    if not user.is_authenticated:
        return False
    return user.is_superuser or user.groups.filter(name='Moderators').exists()


def can_edit(user):
    """Проверить, может ли пользователь редактировать данные (админы и модераторы)"""
    return is_admin_or_moderator(user)


def can_create_reports(user):
    """Проверить, может ли пользователь создавать отчеты (админы, модераторы, операторы)"""
    if not user.is_authenticated:
        return False
    return (user.is_superuser or 
            user.groups.filter(name='Moderators').exists() or 
            user.groups.filter(name='Operators').exists())


def can_delete_reports(user):
    """Проверить, может ли пользователь удалять отчеты (только админы и модераторы)"""
    return is_admin_or_moderator(user)


def can_view_archive(user):
    """Проверить, может ли пользователь просматривать архив (все авторизованные)"""
    return user.is_authenticated


def require_edit_permission(view_func):
    """Декоратор для проверки прав на редактирование"""
    @wraps(view_func)
    def _wrapped_view(request, *args, **kwargs):
        if not can_edit(request.user):
            raise PermissionDenied("У вас нет прав для редактирования данных")
        return view_func(request, *args, **kwargs)
    return _wrapped_view


def require_delete_permission(view_func):
    """Декоратор для проверки прав на удаление"""
    @wraps(view_func)
    def _wrapped_view(request, *args, **kwargs):
        if not can_delete_reports(request.user):
            raise PermissionDenied("У вас нет прав для удаления отчетов")
        return view_func(request, *args, **kwargs)
    return _wrapped_view


def require_create_permission(view_func):
    """Декоратор для проверки прав на создание отчетов"""
    @wraps(view_func)
    def _wrapped_view(request, *args, **kwargs):
        if not can_create_reports(request.user):
            raise PermissionDenied("У вас нет прав для создания отчетов")
        return view_func(request, *args, **kwargs)
    return _wrapped_view
