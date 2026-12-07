# 檢查投影片結構與各插圖用途
import xml.etree.ElementTree as ET
import glob, re

for slide in ['extracted_pptx/ppt/slides/slide1.xml', 'extracted_pptx/ppt/slides/slide2.xml']:
    with open(slide, 'r', encoding='utf-8') as f:
        c = f.read()
    # 找形狀名稱與文字
    shapes = re.findall(r'<p:cNvPr [^>]*name="([^"]+)"', c)
    texts = re.findall(r'<a:t>([^<]+)</a:t>', c)
    print(slide)
    print("  Shapes:", shapes[:10])
    print("  Texts:", texts[:5])
