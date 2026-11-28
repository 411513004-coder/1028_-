import os
import sys
import subprocess

def get_app_url():
    # 取得本機 index.html 路徑
    if getattr(sys, "frozen", False):
        base_dir = os.path.dirname(sys.executable)
    else:
        base_dir = os.path.dirname(os.path.abspath(__file__))

    local_index = os.path.join(base_dir, "index.html")
    if os.path.exists(local_index):
        return "file:///" + local_index.replace("\\", "/")
    
    # 若本機檔案不存在，智慧回退至 GitHub Pages 線上版
    return "https://411513004-coder.github.io/1028_-/"

def run_desktop_app():
    target_url = get_app_url()
    print(f"[啟動中] 目標網址：{target_url}")

    # 1. 嘗試透過 WebView2 (pywebview) 原生視窗啟動
    try:
        import webview
        window = webview.create_window(
            title="花蓮生活探索地圖 (Hualien Living Map)",
            url=target_url,
            width=1280,
            height=820,
            min_size=(960, 600),
            resizable=True
        )
        webview.start()
        return
    except Exception as e:
        print(f"[提示] webview 模組啟動異常 ({e})，改以 Windows 獨立 App 視窗秒開...")

    # 2. 回退至 Windows 內建 Edge 獨立視窗模式 (全螢幕乾淨視窗，無瀏覽器網址列)
    edge_paths = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"
    ]
    edge_exe = next((p for p in edge_paths if os.path.exists(p)), "msedge.exe")
    
    subprocess.Popen([edge_exe, f"--app={target_url}", "--window-size=1280,820"])

if __name__ == "__main__":
    run_desktop_app()
