@echo off
chcp 65001 > nul  :: 设置终端为UTF-8
echo.
echo 正在设置Python虚拟环境...
echo.

:: 检查是否已存在虚拟环境
if exist venv\ (
    echo 虚拟环境已存在，跳过创建.
) else (
    echo 正在创建新的虚拟环境...
    python -m venv venv
    if errorlevel 1 (
        echo 创建虚拟环境失败！
        pause
        exit /b 1
    )
    echo 虚拟环境创建成功.
)

echo.
echo 正在激活虚拟环境并安装依赖包...
echo.

:: 激活虚拟环境并安装requirements.txt中的依赖
call venv\Scripts\activate
pip install -r requirements.txt

if errorlevel 1 (
    echo 依赖包安装失败！
    pause
    exit /b 1
)

echo.
echo 依赖包安装成功.
echo.

echo 正在启动Django开发服务器...
echo.

:: 启动Django开发服务器（0.0.0.0可外网访问）
start cmd /k python manage.py runserver 0.0.0.0:8000

echo.
echo 正在启动Celery Worker...
echo.

:: 启动Celery Worker（单线程模式）
start cmd /k celery -A wordReporter worker --pool=solo -l info --purge

echo.
echo 所有服务已成功启动.
echo.
pause