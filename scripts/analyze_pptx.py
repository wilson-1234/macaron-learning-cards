import os, glob, re
from PIL import Image

print("--- Theme Colors ---")
theme_file = 'extracted_pptx/ppt/theme/theme1.xml'
if os.path.exists(theme_file):
    with open(theme_file, 'r', encoding='utf-8') as f:
        content = f.read()
    colors = re.findall(r'<a:srgbClr val="([0-9A-Fa-f]{6})"', content)
    print("Theme palette sRGB:", colors)

print("\n--- Image / Illustration Analysis ---")
media_files = sorted(glob.glob('extracted_pptx/ppt/media/*.*'), key=os.path.getsize, reverse=True)
for mf in media_files[:15]:
    try:
        im = Image.open(mf)
        print(f"{os.path.basename(mf)}: format={im.format}, size={im.size}, mode={im.mode}")
    except Exception as e:
        print(f"{os.path.basename(mf)}: {e}")
