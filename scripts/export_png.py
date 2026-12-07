"""
高畫質 A4 直式圖卡截圖自動化工具 (export_png.py)
專為初學者設計，無需額外安裝複雜套件，直接使用系統內建的 Google Chrome 或 Microsoft Edge 無頭模式。
自動支援 Retina 2x 高解析度導出。
"""

import os
import subprocess
import sys

def get_browser_path():
    """自動偵測電腦中的 Chrome 或 Edge 瀏覽器路徑"""
    candidates = [
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        os.path.expanduser(r"~\AppData\Local\Google\Chrome\Application\chrome.exe"),
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    ]
    for path in candidates:
        if os.path.exists(path):
            return path
    return None

def export_html_to_png(html_filepath, output_png_filepath, width=680, height=962, scale=2):
    """
    將指定的 HTML 圖卡以 A4 直式規格與 2x 高解析度截圖為 PNG
    預設尺寸：680 x 962 (搭配 scale=2 輸出為 1360 x 1924 超高解析度圖片)
    """
    browser_exe = get_browser_path()
    if not browser_exe:
        print("❌ 錯誤：找不到 Chrome 或 Edge 瀏覽器，請確認電腦中已安裝瀏覽器。")
        return False

    abs_html = os.path.abspath(html_filepath)
    abs_out = os.path.abspath(output_png_filepath)
    os.makedirs(os.path.dirname(abs_out), exist_ok=True)

    file_url = f"file:///{abs_html.replace(os.sep, '/')}"

    cmd = [
        browser_exe,
        "--headless",
        "--disable-gpu",
        "--no-sandbox",
        f"--window-size={width},{height}",
        f"--force-device-scale-factor={scale}",
        "--hide-scrollbars",
        f"--screenshot={abs_out}",
        file_url
    ]

    print(f"🚀 正在將 [{os.path.basename(html_filepath)}] 渲染為高畫質 A4 直式 PNG...")
    try:
        subprocess.run(cmd, check=True, capture_output=True, timeout=20)
        if os.path.exists(abs_out) and os.path.getsize(abs_out) > 0:
            print(f"✨ 成功導出！檔案已存至：{abs_out} (大小：{os.path.getsize(abs_out):,} bytes)")
            return True
        else:
            print("❌ 導出失敗：未生成有效圖片檔。")
            return False
    except Exception as e:
        print(f"❌ 執行截圖時發生錯誤: {e}")
        return False

if __name__ == "__main__":
    # 支援 --landscape 輸出 16:9 橫式 (1200x675 @ 2x = 2400x1350)，預設為 A4 直式 (680x962 @ 2x)
    args = [a for a in sys.argv[1:] if a != "--landscape"]
    is_landscape = "--landscape" in sys.argv

    if len(args) >= 2:
        input_file = args[0]
        output_file = args[1]
    else:
        input_file = r"html\flow-state-a4-v2-glow.html"
        output_file = r"png\flow-state-a4.png"

    if is_landscape:
        export_html_to_png(input_file, output_file, width=1200, height=675, scale=2)
    else:
        export_html_to_png(input_file, output_file)
