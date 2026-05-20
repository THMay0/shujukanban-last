@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo 正在启动快手数据看板...
echo 如果浏览器没有自动打开，请访问 http://127.0.0.1:8765/
start "" "http://127.0.0.1:8765/%E6%9A%97%E5%8C%BA%E7%AA%81%E5%9B%B4%E5%BF%AB%E6%89%8B%E7%9B%B4%E6%92%AD%E6%95%B0%E6%8D%AE%E7%9C%8B%E6%9D%BF.html"
python -m http.server 8765 --bind 127.0.0.1
echo.
echo 服务已停止。如果提示端口被占用，请关闭其他正在运行的看板窗口后重试。
pause
