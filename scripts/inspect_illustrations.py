import glob
from PIL import Image
import numpy as np

for f in ['extracted_pptx/ppt/media/image10.png', 'extracted_pptx/ppt/media/image11.png', 'extracted_pptx/ppt/media/image15.png', 'extracted_pptx/ppt/media/image16.png', 'extracted_pptx/ppt/media/image1.png']:
    im = Image.open(f).convert('RGBA')
    arr = np.array(im)
    # 統計非透明像素
    alpha = arr[:, :, 3]
    visible = arr[alpha > 50]
    if len(visible) > 0:
        mean_rgb = visible[:, :3].mean(axis=0).astype(int)
        print(f"{f}: visible pixels={len(visible)}, avg RGB={tuple(mean_rgb)} (#{mean_rgb[0]:02x}{mean_rgb[1]:02x}{mean_rgb[2]:02x})")
