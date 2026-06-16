"""
WSGI config for yamoch_remont project.
"""

import os

from django.core.wsgi import get_wsgi_application

os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'yamoch_remont.settings')

application = get_wsgi_application()
