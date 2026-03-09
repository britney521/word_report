# myapp/admin.py
from django.contrib import admin
from .models import Template, Report

@admin.register(Template)
class TemplateAdmin(admin.ModelAdmin):
    list_display = ('name', 'file_type', 'report_category','file', 'description')
    list_filter = ('report_category',)
    search_fields = ('name', 'description')
    ordering = ('name',)


@admin.register(Report)
class ReportAdmin(admin.ModelAdmin):
    list_display = ('user', 'word_file','excel_file','report_file', 'created_at')
    list_filter = ('created_at',)
    search_fields = ('user__username',)
    ordering = ('-created_at',)
