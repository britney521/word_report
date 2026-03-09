from django.contrib.auth.models import User
from django.db.models.signals import post_migrate
from django.dispatch import receiver

@receiver(post_migrate)
def create_users(sender, **kwargs):
    # 检查数据库中是否已经有用户数据
    if User.objects.filter(is_superuser=False).count()==9:
        print("用户已存在。跳过用户创建。")
        return

    print("正在创建初始用户...")
    for i in range(1,10):
        username = str(i)*5
        password = 'xbg123456'
        User.objects.create_user(username=username, password=password)
    print("用户创建完成。")