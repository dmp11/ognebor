from PIL import Image, ImageDraw

size = 256
img = Image.new('RGBA', (size, size), (240, 244, 248, 255))
d = ImageDraw.Draw(img)
# shield
shield = [(128, 20), (220, 55), (220, 150), (128, 236), (36, 150), (36, 55)]
d.polygon(shield, fill=(255, 255, 255, 255), outline=(36, 41, 46, 255))
d.line(shield + [shield[0]], fill=(36, 41, 46, 255), width=6)
# door contour inside shield
dx, dy, dw, dh = 92, 70, 72, 110
d.rounded_rectangle([dx, dy, dx + dw, dy + dh], radius=6, outline=(36, 41, 46, 255), width=8, fill=(238, 241, 244, 255))
# panels
d.rectangle([dx + 12, dy + 14, dx + 32, dy + 44], outline=(36, 41, 46, 255), width=4)
d.rectangle([dx + 12, dy + 54, dx + 32, dy + 84], outline=(36, 41, 46, 255), width=4)
# handle
d.ellipse([dx + dw - 16, dy + dh // 2 - 4, dx + dw - 8, dy + dh // 2 + 4], fill=(36, 41, 46, 255))
# orange accent stripe
d.rectangle([196, 60, 206, 170], fill=(242, 92, 5, 255))

img.save(r'D:\OpenCode\Fireproof door cost calc\desktop\icon.ico', format='ICO', sizes=[(256, 256), (128, 128), (64, 64), (48, 48), (32, 32), (16, 16)])
print('icon saved')
