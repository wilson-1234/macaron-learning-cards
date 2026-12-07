import glob, re
from collections import Counter
from PIL import Image

# 提取投影片中的背景填色、線條顏色
slide_colors = Counter()
for f in glob.glob('extracted_pptx/ppt/**/*.xml', recursive=True):
    with open(f, 'r', encoding='utf-8', errors='ignore') as fp:
        c = fp.read()
    for m in re.finditer(r'srgbClr val="([0-9A-Fa-f]{6})"', c):
        slide_colors[m.group(1).upper()] += 1

print("Top 15 Most frequent hex colors:")
for col, cnt in slide_colors.most_common(20):
    print(f"#{col}: {cnt} times")

# 檢查透明 PNG 的主要色調
png_files = glob.glob('extracted_pptx/ppt/media/*.png')[:10]
print("\nPNG files sample inspection:")
for p in png_files:
    im = Image.open(p)
    colors = im.getcolors(maxcolors=256*256)
    print(p, im.size, f"colors count: {len(colors) if colors else 'many'}")
