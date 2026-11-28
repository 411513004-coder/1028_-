@echo off
chcp 65001 >nul
title 花蓮生活探索地圖 - 桌面軟體啟動器
echo ============================================================
echo   🗺️ 正在為您啟動《花蓮生活探索地圖》獨立桌面軟體...
echo ============================================================
echo.

where python >nul 2>nul
if %errorlevel% equ 0 (
    echo [1/2] 偵測到 Python 環境，使用原生視窗核心啟動...
    start "" python desktop_app.py
) else (
    echo [2/2] 未安裝 Python，使用 Windows 獨立 App 視窗模式秒開...
    set "APP_PATH=%~dp0index.html"
    start msedge.exe --app="file:///%APP_PATH:\=/%" --window-size=1280,820
)

echo.
echo ✅ 應用軟體已在背景啟動！您可以關閉本視窗。
timeout /t 3 >nul
exit
