from django.apps import AppConfig




class AppConfig(AppConfig):
    default_auto_field = 'django.db.models.BigAutoField'
    name = 'app'
    verbose_name = '项目管理'

    def ready(self):
        import app.signals

