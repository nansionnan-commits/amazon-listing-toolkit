# -*- coding: utf-8 -*-
"""生成应用图标 app.ico（橙底白字，亚马逊风格）。"""
from PIL import Image, ImageDraw, ImageFont

SIZE = 256
img = Image.new("RGBA", (SIZE, SIZE), (0, 0, 0, 0))
d = ImageDraw.Draw(img)
d.rounded_rectangle([8, 8, SIZE - 8, SIZE - 8], radius=46, fill=(255, 153, 0, 255))

text = "A+"
font = None
for path in (r"C:\Windows\Fonts\segoeuib.ttf", r"C:\Windows\Fonts\arialbd.ttf",
             r"C:\Windows\Fonts\msyhbd.ttc"):
    try:
        font = ImageFont.truetype(path, 150)
        break
    except Exception:  # noqa
        continue
if font is None:
    font = ImageFont.load_default()

box = d.textbbox((0, 0), text, font=font)
w, h = box[2] - box[0], box[3] - box[1]
d.text(((SIZE - w) / 2 - box[0], (SIZE - h) / 2 - box[1]), text, font=font, fill=(255, 255, 255, 255))

img.save("app.ico", sizes=[(256, 256), (128, 128), (64, 64), (48, 48), (32, 32), (16, 16)])
img.resize((64, 64)).save("icon_preview.png")
print("图标已生成")