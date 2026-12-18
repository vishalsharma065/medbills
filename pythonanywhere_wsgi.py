# PythonAnywhere WSGI Configuration Snippet
# Replace 'YOUR_USERNAME' with your PythonAnywhere username!

import os
import sys

path = '/home/YOUR_USERNAME/medic'
if path not in sys.path:
    sys.path.append(path)

os.environ['DJANGO_SETTINGS_MODULE'] = 'med_dist_system.settings'

from django.core.wsgi import get_wsgi_application
application = get_wsgi_application()
