# yourapp/tasks.py
import os

import pythoncom
from celery import shared_task
from django.conf import settings
from django.contrib.auth.models import User

from .excel_do import ReportGenerator
from .excel_do3 import DeviceReportGenerator
from .models import Report
from .word_do import WordGenerator
from .word_do2 import DeviceWordGenerator


@shared_task
def generate_report_task(user_id, excel_path, word_path, base_path,report_folder,report_category):
    '''

    :param user_id: 用户id
    :param excel_path:  excel 上传路径
    :param word_path: word 上传路径
    :param base_path:  用户文件夹基础路径
    :param report_folder:  存储报告 路径
    :param report_category:  报告类型
    :return:
    '''
    pythoncom.CoInitialize()
    try:
        # 确保目录存在
        os.makedirs(base_path, exist_ok=True)

        if report_category == 'module':
            # 处理 Excel
            excel = ReportGenerator(word_path, excel_path, base_path)
            issues = excel.work()

            # 处理 Word
            doc = WordGenerator(word_path, excel_path, base_path,report_folder)
            report_path, word_name,report_log_path = doc.work()

        elif report_category == 'device':
            excel = DeviceReportGenerator(word_path, excel_path, base_path)
            issues = excel.work()
            # 处理 Word
            doc = DeviceWordGenerator(word_path, excel_path, base_path, report_folder)
            report_path, word_name, report_log_path = doc.work()
        # 保存报告
        user = User.objects.get(id=user_id)
        # 检查是否已经存在报告
        report, created = Report.objects.get_or_create(
            user=user,
            defaults={
                'report_file': report_path,
                'excel_file': excel_path,
                'word_file': word_path,
                'report_category': report_category,
            }
        )
        if not created:
            # 如果报告已经存在，更新字段
            report.report_file = report_path
            report.excel_file = excel_path
            report.word_file = word_path
            report.save()
        report_url = f"http://{settings.SERVER_IP}:8000{settings.MEDIA_URL}{os.path.relpath(report.report_file, settings.MEDIA_ROOT)}"
        report_log_url = f"http://{settings.SERVER_IP}:8000{settings.MEDIA_URL}{os.path.relpath(report_log_path, settings.MEDIA_ROOT)}"
        # 删除word 模板
        os.remove(word_path)
        return {
            'status': 'success',
            'file_url': report_url,
            'report_log_url': report_log_url,
            'report_id': report.id,
            'issues': issues,
        }
    except Exception as e:
        return {
            'status': 'error',
            'message': str(e),
            'traceback': str(e.__traceback__)
        }
    finally:
        pythoncom.CoUninitialize()