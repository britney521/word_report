from django.db import models

# Create your models here.

class Template(models.Model):
    # 文件类型（固定：excel/word）
    FILE_TYPES = (
        ('excel', 'Excel文件'),
        ('word', 'Word文件'),
        ('说明文档', '说明文档'),
    )

    # 报告分类（可灵活扩展）
    REPORT_CATEGORIES = (
        ('module', '模块报告'),  # 原有模板都归这个分类
        ('device', '器件报告'),  # 新增
        # 未来新增只需在这里加选项即可：('new_category', '新分类名称'),
    )

    name = models.CharField(max_length=255, verbose_name='模板名称')
    file = models.FileField(upload_to='templates/', verbose_name='模板文件')
    description = models.TextField(blank=True, verbose_name='模板描述')
    file_type = models.CharField(max_length=10, choices=FILE_TYPES, verbose_name='文件类型')
    report_category = models.CharField(
        max_length=20,
        choices=REPORT_CATEGORIES,
        default='module',  # 原有数据默认归属模块报告
        verbose_name='报告分类'
    )

    class Meta:
        verbose_name = "模板文件"
        verbose_name_plural = "模板文件管理"
        # 联合索引：优化按分类+文件类型筛选的性能
        indexes = [
            models.Index(fields=['report_category', 'file_type']),
        ]

    def __str__(self):
        return f"{self.get_report_category_display()}-{self.name}"

class Report(models.Model):
    # 报告分类（可灵活扩展）
    REPORT_CATEGORIES = (
        ('module', '模块报告'),  # 原有模板都归这个分类
        ('device', '器件报告'),  # 新增
        # 未来新增只需在这里加选项即可：('new_category', '新分类名称'),
    )
    user = models.ForeignKey('auth.User', on_delete=models.CASCADE,verbose_name='上传用户')
    word_file = models.CharField(max_length=255,verbose_name='word文件路径')
    excel_file = models.CharField(max_length=255,verbose_name='excel文件路径')
    report_file = models.CharField(max_length=255,verbose_name='导出文件路径')
    created_at = models.DateTimeField(auto_now_add=True,verbose_name='创建时间')
    report_category = models.CharField(
        max_length=20,
        choices=REPORT_CATEGORIES,
        default='module',  # 原有数据默认归属模块报告
        verbose_name='报告分类'
    )


    class Meta:
        verbose_name = "导出报告"
        verbose_name_plural = "导出报告管理"

    def __str__(self):
        return self.user.username
