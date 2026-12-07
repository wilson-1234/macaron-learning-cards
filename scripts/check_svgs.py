from PIL import Image
import glob

# 檢查 svg 內容
svgs = glob.glob('extracted_pptx/ppt/media/*.svg')[:5]
for s in svgs:
    with open(s, 'r', encoding='utf-8', errors='ignore') as fp:
        print(s, fp.read()[:200])
        print("="*40)
