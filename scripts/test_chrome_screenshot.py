import os, subprocess

chrome_path = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
html_path = os.path.abspath(r"html\flow-state-a4-v2-glow.html")
out_png = os.path.abspath(r"png\flow-state-a4.png")

# 使用 headless chrome 截圖
# A4 比例 1240 x 1754
cmd = [
    chrome_path,
    "--headless",
    "--disable-gpu",
    "--no-sandbox",
    "--window-size=680,962",
    "--force-device-scale-factor=2",
    f"--screenshot={out_png}",
    f"file:///{html_path.replace(os.sep, '/')}"
]

print("Running command:", " ".join(cmd))
res = subprocess.run(cmd, capture_output=True, text=True, timeout=15)
print("Return code:", res.returncode)
if os.path.exists(out_png):
    print("Success! Generated:", out_png, "Size:", os.path.getsize(out_png))
else:
    print("Failed to generate png.")
