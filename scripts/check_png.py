from PIL import Image

im = Image.open(r"png\flow-state-a4.png")
print(f"PNG Size: {im.size}, Mode: {im.mode}")
