import os
import sys
import subprocess
import time

# 全局变量记录进程状态
django_process = None
celery_process = None

def run_django():
    """启动 Django（仅一次）"""
    global django_process
    if django_process is None or django_process.poll() is not None:
        django_process = subprocess.Popen(
            [
                sys.executable,
                "manage.py",
                "runserver",
                "0.0.0.0:8000",
                "--noreload",
            ],
            creationflags=subprocess.CREATE_NEW_CONSOLE,
        )

def run_celery():
    """启动 Celery（仅一次）"""
    global celery_process
    if celery_process is None or celery_process.poll() is not None:
        celery_process = subprocess.Popen(
            [
                sys.executable,
                "-m", "celery",
                "-A", "wordReporter", "worker",
                "--pool=solo", "-l", "info",
            ],
            creationflags=subprocess.CREATE_NEW_CONSOLE,
        )

if __name__ == '__main__':
    # 启动 Django 和 Celery（仅一次）
    run_django()
    run_celery()

    # 主线程保持运行（防止退出）
    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        print("程序终止")