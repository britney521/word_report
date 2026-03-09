"""
URL configuration for wordReporter project.

The `urlpatterns` list routes URLs to views. For more information please see:
    https://docs.djangoproject.com/en/4.2/topics/http/urls/
Examples:
Function views
    1. Add an import:  from my_app import views
    2. Add a URL to urlpatterns:  path('', views.home, name='home')
Class-based views
    1. Add an import:  from other_app.views import Home
    2. Add a URL to urlpatterns:  path('', Home.as_view(), name='home')
Including another URLconf
    1. Import the include() function: from django.urls import include, path
    2. Add a URL to urlpatterns:  path('blog/', include('blog.urls'))
"""
from django.contrib import admin
from django.urls import path
from django.conf import settings
from django.conf.urls.static import static
from app import views

urlpatterns = [
    path('admin/', admin.site.urls),
    path('', views.user_login,name='user_login'),
    path('login/', views.user_login,name='user_login'),
    path('logout/', views.user_logout,name='logout'),
    path('home/', views.home,name='home'),
    path('download/<int:template_id>/', views.download_template, name='download_template'),
    path('upload/', views.upload_data, name='upload_data'),
    path('upload_correct_data/', views.upload_correct_data, name='upload_correct_data'),
    path('generate/', views.generate_report, name='generate_report'),
    path('delete/', views.delete_file, name='delete_file'),  # 添加删除文件的路由
    path('check_report_status/', views.check_report_status, name='check_report_status'),  # 添加删除文件的路由
]+ static(settings.MEDIA_URL, document_root=settings.MEDIA_ROOT)
