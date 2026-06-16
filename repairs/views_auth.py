"""
Авторизация с кастомным редиректом для разных ролей.
"""
from django.contrib.auth import views as auth_views
from django.shortcuts import redirect
from django.urls import reverse_lazy


class CustomLoginView(auth_views.LoginView):
    """Кастомный view для логина с редиректом по ролям"""
    template_name = 'registration/login.html'
    
    def get_success_url(self):
        """Определяем куда редиректить после логина"""
        user = self.request.user
        
        # Если пользователь в группе Operators - редирект на страницу выбора таблиц
        if user.groups.filter(name='Operators').exists():
            return reverse_lazy('tables')
        
        # Для всех остальных - на главную
        return reverse_lazy('index')


class CustomLogoutView(auth_views.LogoutView):
    """Кастомный view для выхода"""
    next_page = '/login/'
