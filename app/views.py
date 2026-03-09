# myapp/views.py
import os

from celery import current_app
from django.conf import settings
from django.core.files.storage import FileSystemStorage
from django.http import FileResponse, JsonResponse, HttpResponse, Http404
from django.shortcuts import render, redirect, get_object_or_404
from django.contrib.auth import authenticate, login, logout
from django.contrib.auth.decorators import login_required
from django.utils.encoding import escape_uri_path

from app.utils import *
from app.excel_do import ReportGenerator
from app.models import Report, Template
from app.word_do import WordGenerator


def user_login(request):
    # 如果用户已经登录，直接跳转到主页
    if request.user.is_authenticated:
        return redirect('home')
    if request.method == 'POST':
        username = request.POST.get('username')
        password = request.POST.get('password')
        user = authenticate(request, username=username, password=password)
        if user is not None:
            login(request, user)
            return redirect('home')
        else:
            return render(request, 'login.html', {'error': '无效密码用户'})
    return render(request, 'login.html')

@login_required
def user_logout(request):
    logout(request)
    return redirect('user_login')


@login_required
def home(request):
    # 1. 动态获取所有报告分类
    # REPORT_CATEGORIES 结构: (('module', '模块报告'), ('device', '器件报告'))
    report_categories = Template.REPORT_CATEGORIES

    # 2. 构建分类-模板映射
    category_templates = {}

    # 遍历每一个分类定义
    for cat_value, cat_name in report_categories:
        # 获取该分类下的所有文件
        templates = Template.objects.filter(report_category=cat_value)

        category_templates[cat_value] = {
            'name': cat_name,
            # 分别筛选出三种类型的文件
            'excel_templates': templates.filter(file_type='excel'),
            'word_templates': templates.filter(file_type='word'),
            'shuming_templates': templates.filter(file_type='说明文档'),  # 对应模型中的 choices
        }

    # 获取 session 中的上传记录（保持你原有的逻辑）
    uploaded_excel_file = request.session.get('uploaded_excel_file')
    uploaded_word_file = request.session.get('uploaded_word_file')

    return render(request, 'home.html', {
        'category_templates': category_templates,
        'uploaded_excel_file': uploaded_excel_file,
        'uploaded_word_file': uploaded_word_file,
        'user': request.user
    })


@login_required
def download_template(request, template_id):
    # 获取模板对象，如果找不到返回404
    template = get_object_or_404(Template, id=template_id)

    if not template.file:
        raise Http404("文件不存在")

    file_path = template.file.path

    if os.path.exists(file_path):
        # 打开文件流
        response = FileResponse(open(file_path, 'rb'), as_attachment=True)

        # 获取文件后缀 (如 .xlsx, .docx)
        ext = os.path.splitext(file_path)[1]

        # 拼接下载时的文件名：分类-模板名.后缀
        # 例如：模块报告-测试模板.xlsx
        filename = f"{template.get_report_category_display()}-{template.name}{ext}"

        # 【关键】处理中文文件名，防止浏览器下载时乱码
        url_encoded_name = escape_uri_path(filename)
        response['Content-Disposition'] = f"attachment; filename*=UTF-8''{url_encoded_name}"

        return response
    else:
        raise Http404("服务器上找不到该文件")
# 检查是否含有ongoing not_start





# 上传文件
@login_required
def upload_data(request):
    if request.method == 'POST':
        # 1. 接收参数
        report_category = request.POST.get('report_category', 'module')
        excel_file = request.FILES.get('excel_file')
        word_file = request.FILES.get('word_file')

        response_data = {}
        if report_category == 'module':
            if excel_file:
                excel_path = excel_file.name
                # 暂时存放读取信息
                with open(excel_path, 'wb+') as destination:
                    for chunk in excel_file.chunks():
                        destination.write(chunk)
                # 对sheet列表信息进行校验
                excel_error = read_excel_info(excel_path)
                error_msg = "发现以下错误:\n" + excel_error + '\n' if excel_error else ''
                # 对差值范围检验
                Specification_Failure_Criteria_error = read_Specification_Failure_Criteria_info(excel_path)
                error_msg += Specification_Failure_Criteria_error + '\n' if Specification_Failure_Criteria_error else ''
                Text_Information_error = read_Text_Information_info(excel_path)
                error_msg += Text_Information_error + '\n' if Text_Information_error else ''
                #  校验Node
                error_msg += read_excel_Node_info(excel_path)
                # 获取当前用户的用户名
                user_folder_name = request.user.username

                word_name = save_and_get_info(excel_path)

                # 删除缓存文件
                os.remove(excel_path)
                # 定义保存文件的路径
                base_path = os.path.join(settings.MEDIA_ROOT,'data/', user_folder_name,report_category,word_name)
                os.makedirs(base_path, exist_ok=True)  # 如果文件夹不存在，则创建
                # 保存 Excel 文件到指定路径
                excel_filename = os.path.join(base_path, f'{word_name}.xlsx')

                with open(excel_filename, 'wb+') as destination:
                    for chunk in excel_file.chunks():
                        destination.write(chunk)
                relative_excel_path = os.path.relpath(excel_filename, settings.MEDIA_ROOT)
                request.session['uploaded_excel_file'] = relative_excel_path
                request.session['user_folder_name'] = os.path.join(user_folder_name,word_name)
                request.session['word_name'] = word_name
                response_data['uploaded_excel_file'] = relative_excel_path
                response_data['excel_error_msg'] = error_msg

            if word_file:
                user_folder_name = request.session.get('user_folder_name')
                # 定义保存文件的路径
                base_path = os.path.join(settings.MEDIA_ROOT,'data/', user_folder_name,report_category)
                os.makedirs(base_path, exist_ok=True)  # 如果文件夹不存在，则创建
                # 保存 Word 文件到指定路径
                word_filename = os.path.join(base_path, f'word模板.docx')
                with open(word_filename, 'wb+') as destination:
                    for chunk in word_file.chunks():
                        destination.write(chunk)
                relative_word_path = os.path.relpath(word_filename, settings.MEDIA_ROOT)
                request.session['uploaded_word_file'] = relative_word_path
                response_data['uploaded_word_file'] = relative_word_path
        elif report_category == 'device':
            if excel_file:
                excel_path = excel_file.name
                with open(excel_path, 'wb+') as destination:
                    for chunk in excel_file.chunks():
                        destination.write(chunk)

                # 1. Test Plan 基础格式校验 (使用新写的 device 专用函数)
                excel_error = read_device_excel_info(excel_path)
                error_msg = "发现以下错误:\n" + excel_error + '\n' if excel_error else ''

                # 2. Specification & Failure Criteria 校验 (替换为 device 专用)
                spec_error = read_device_Specification_Failure_Criteria_info(excel_path)
                error_msg += spec_error + '\n' if spec_error else ''

                # 3. Text Information 校验 (沿用通用的，如果格式兼容)
                # 注意：Text Information 的逻辑在新模板中似乎通用，如果报错可反馈微调
                text_info_error = read_Text_Information_info(excel_path)
                error_msg += text_info_error + '\n' if text_info_error else ''

                # 4. Node 校验 (替换为 device 专用)
                node_error = read_device_excel_Node_info(excel_path)
                error_msg += node_error + '\n' if node_error else ''

                # 5. 【新增】数据内容数值校验 (空行/非数字检查)
                content_error = validate_device_data_content(excel_path)
                error_msg += content_error + '\n' if content_error else ''

                # --- 后续保存逻辑保持不变 ---
                user_folder_name = request.user.username
                word_name = save_and_get_info(excel_path)  # 确保这个函数能兼容新模板提取File No

                os.remove(excel_path)

                base_path = os.path.join(settings.MEDIA_ROOT, 'data/', user_folder_name,report_category, word_name)
                os.makedirs(base_path, exist_ok=True)

                excel_filename = os.path.join(base_path, f'{word_name}.xlsx')
                with open(excel_filename, 'wb+') as destination:
                    for chunk in excel_file.chunks():
                        destination.write(chunk)

                relative_excel_path = os.path.relpath(excel_filename, settings.MEDIA_ROOT)
                request.session['uploaded_excel_file'] = relative_excel_path
                # 注意：这里路径加入了 report_category 可能会影响后续路径拼接，建议保持原有逻辑或统一
                request.session['user_folder_name'] = os.path.join(user_folder_name, word_name)
                request.session['word_name'] = word_name
                request.session['report_category'] = report_category  # 记录类型

                response_data['uploaded_excel_file'] = relative_excel_path
                response_data['excel_error_msg'] = error_msg

            if word_file:
                user_folder_name = request.session.get('user_folder_name')
                # 定义保存文件的路径
                base_path = os.path.join(settings.MEDIA_ROOT, 'data/', user_folder_name,report_category)
                os.makedirs(base_path, exist_ok=True)  # 如果文件夹不存在，则创建
                # 保存 Word 文件到指定路径
                word_filename = os.path.join(base_path, f'word模板.docx')
                with open(word_filename, 'wb+') as destination:
                    for chunk in word_file.chunks():
                        destination.write(chunk)
                relative_word_path = os.path.relpath(word_filename, settings.MEDIA_ROOT)
                request.session['uploaded_word_file'] = relative_word_path
                response_data['uploaded_word_file'] = relative_word_path

        return JsonResponse(response_data)
    return redirect('home')

@login_required
def upload_correct_data(request):
    if request.method == 'POST':
        # 1. 接收参数
        report_category = request.POST.get('report_category', 'module')
        excel_file = request.FILES.get('excel_file')
        word_file = request.FILES.get('word_file')
        response_data = {}

        user_folder_name = request.user.username
        base_user_path = os.path.join(settings.MEDIA_ROOT, 'data/', user_folder_name,report_category)

        if excel_file:
            # Get filename without extension
            excel_filename = os.path.splitext(excel_file.name)[0]

            # Check if project folder exists
            project_path = os.path.join(base_user_path, excel_filename)
            if not os.path.exists(project_path):
                return JsonResponse({'error': f'上传失败 项目文件夹 {excel_filename} 不存在'})

            expected_filepath = os.path.join(project_path, f'{excel_filename}.xlsx')
            if not os.path.exists(expected_filepath):
                return JsonResponse({'error': f'上传失败 文件夹中不存在同名文件 {excel_filename}.xlsx'})

            # Save Excel file to the project folder
            excel_filepath = os.path.join(project_path, f'{excel_filename}.xlsx')
            with open(excel_filepath, 'wb+') as destination:
                for chunk in excel_file.chunks():
                    destination.write(chunk)

            relative_excel_path = os.path.relpath(excel_filepath, settings.MEDIA_ROOT)
            request.session['uploaded_excel_file'] = relative_excel_path
            response_data['uploaded_excel_file'] = relative_excel_path

        if word_file:
            # Get filename without extension
            word_filename = os.path.splitext(word_file.name)[0]
            # word_filepath = word_filename.replace('Interim','').replace('  ', ' ').strip()

            # Check if project folder exists
            project_path = os.path.join(base_user_path, word_filename)
            if not os.path.exists(project_path):
                return JsonResponse({'error': f'上传失败 项目文件夹 {word_filename} 不存在'})

            expected_word_filepath = os.path.join(project_path, f'{word_filename}.docx')
            if not os.path.exists(expected_word_filepath):
                return JsonResponse({'error': f'上传失败 文件夹中不存在同名文件 {word_filename}.docx'})

            # Save Word file to the project folder
            word_filepath = os.path.join(project_path, f'{word_filename}.docx')
            with open(word_filepath, 'wb+') as destination:
                for chunk in word_file.chunks():
                    destination.write(chunk)

            # Also save to the standard word reports folder
            word_file_2 = os.path.join(settings.MEDIA_ROOT, report_category, f'{word_filename}.docx')
            os.makedirs(os.path.dirname(word_file_2), exist_ok=True)
            with open(word_file_2, 'wb+') as destination:
                for chunk in word_file.chunks():
                    destination.write(chunk)

            relative_word_path = os.path.relpath(word_filepath, settings.MEDIA_ROOT)
            request.session['uploaded_word_file'] = relative_word_path
            response_data['uploaded_word_file'] = relative_word_path

        return JsonResponse(response_data)
    return redirect('home')


def is_celery_working():
    """
    检查Celery是否正常运行
    返回: bool - True表示Celery可用，False表示不可用
    """
    try:
        # 尝试连接Celery broker
        insp = current_app.control.inspect()
        if insp.active() is None:
            # 无法连接到Celery worker
            return False
        return True
    except Exception as e:
        # 捕获任何异常，表示Celery不可用
        return False

# 生成报告
from .tasks import generate_report_task
@login_required
def generate_report(request):
    # 首先检查Celery是否正常运行
    if not is_celery_working():
        return JsonResponse({
            'status': 'error',
            'message': '后台服务当前不可用，无法生成报告。请开启celery后台。'
        }, status=503)
    if not all(k in request.session for k in ['uploaded_excel_file', 'uploaded_word_file', 'user_folder_name']):
        return JsonResponse({'status': 'error', 'message': '请先上传文件'}, status=400)
    try:
        report_category = request.POST.get('report_category')
        # 构建目标文件夹路径
        report_folder = os.path.join(settings.MEDIA_ROOT, report_category)
        # 检查文件夹是否存在，不存在则创建
        if not os.path.exists(report_folder):
            os.makedirs(report_folder)
        # 提交 Celery 任务
        task = generate_report_task.delay(
            user_id=request.user.id,
            excel_path=os.path.join(settings.MEDIA_ROOT,request.session['uploaded_excel_file']),
            word_path=os.path.join(settings.MEDIA_ROOT,request.session['uploaded_word_file']),
            base_path=os.path.join(settings.MEDIA_ROOT,'data', request.session['user_folder_name']),
            report_folder=report_folder,
            report_category=report_category,
        )

        # 存储 task_id 到 session
        request.session['report_task_id'] = task.id

        return JsonResponse({
            'status': 'queued',
            'task_id': task.id,
            'message': '报告生成任务已加入队列'
        })
    except Exception as e:
        print(e)
        return JsonResponse({},status=500)

@login_required
def check_report_status(request):
    task_id = request.session.get('report_task_id')
    if not task_id:
        return JsonResponse({'status': 'error', 'message': '没有进行中的任务'}, status=404)

    from celery.result import AsyncResult
    task = AsyncResult(task_id)
    request.session['uploaded_word_file'] = ''
    if task.ready():
        if task.successful():
            return JsonResponse({
                'status': 'completed',
                'file_url': task.result.get('file_url'),
                'report_id': task.result.get('report_id'),
                'report_log_url': task.result.get('report_log_url'),
                'issues': task.result.get('issues')
            })
        else:
            return JsonResponse({
                'status': 'failed',
                'message': task.result.get('message'),
                'traceback': task.result.get('traceback')
            }, status=500)
    else:
        return JsonResponse({
            'status': 'processing',
            'progress': task.info.get('progress', 0) if isinstance(task.info, dict) else 0
        })


@login_required
def delete_file(request):
    if request.method == 'POST':
        file_type = request.POST.get('fileType')
        if file_type == 'excel':
            file_path = request.session.get('uploaded_excel_file')
            if os.path.exists(os.path.join(settings.MEDIA_ROOT,file_path)):
                os.remove(os.path.join(settings.MEDIA_ROOT,file_path))
                request.session.pop('uploaded_excel_file')
                request.session.save()  # 确保会话数据被保存
                return JsonResponse({'status': 'success'})
        elif file_type == 'word':
            file_path = request.session.get('uploaded_word_file')
            if os.path.exists(os.path.join(settings.MEDIA_ROOT,file_path)):
                os.remove(os.path.join(settings.MEDIA_ROOT,file_path))
                request.session.pop('uploaded_word_file')
                request.session.save()  # 确保会话数据被保存
                return JsonResponse({'status': 'success'})

        return JsonResponse({'status': 'error', 'message': '文件删除失败'},status=500)