import os
import django
from celery import Celery
import sys


# 关键步骤1：设置Django环境变量
os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'wordReporter.settings')

# 关键步骤2：初始化Django（必须在Celery之前）
django.setup()

# 关键步骤3：创建Celery实例
app = Celery('wordReporter')
app.config_from_object('django.conf:settings', namespace='CELERY')
app.autodiscover_tasks()

if __name__ == '__main__':
    # 启动Worker（带--purge参数）
    app.worker_main(argv=['worker', '--pool=solo', '-l', 'info', '--purge'])