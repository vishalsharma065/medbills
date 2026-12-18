import os
import sys
from django.core.management import execute_from_command_line

if __name__ == '__main__':
    os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'med_dist_system.settings')
    
    port = '8001'
    if len(sys.argv) > 1:
        port = sys.argv[1]

    try:
        execute_from_command_line(['manage.py', 'migrate', '--no-input'])
    except Exception as e:
        print("Migration check:", e)

    url = f"http://127.0.0.1:{port}/"
    print(f"Starting Medicine Stock Ledger App at {url} ...")
    
    execute_from_command_line(['manage.py', 'runserver', f'127.0.0.1:{port}', '--noreload'])
