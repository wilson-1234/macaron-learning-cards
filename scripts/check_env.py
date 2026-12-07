import os, subprocess, sys

def find_browser():
    candidates = [
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        os.path.expanduser(r"~\AppData\Local\Google\Chrome\Application\chrome.exe"),
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    ]
    for p in candidates:
        if os.path.exists(p):
            return p
    return None

browser = find_browser()
print(f"Detected browser: {browser}")

# 測試用 playwright 或直接呼叫瀏覽器命令
try:
    import playwright
    print("Playwright is installed.")
except ImportError:
    print("Playwright is NOT installed.")
