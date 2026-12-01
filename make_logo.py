"""Generates assets/logo.png and assets/logo.ico (run once: python make_logo.py).
Source: assets/icon_source.webp (blue icon). The white outer background is removed and the
icon is placed on a pale blue rounded square."""
from PIL import Image, ImageDraw

S = 512
PALE = (234, 242, 255, 255)
BORDER = (21, 101, 216, 255)

src = Image.open("assets/icon_source.webp").convert("RGB")
src = src.resize((416, 416), Image.LANCZOS).convert("RGBA")
# remove the outer white background only (flood fill from the four corners)
for xy in [(0, 0), (src.width - 1, 0), (0, src.height - 1), (src.width - 1, src.height - 1)]:
    ImageDraw.floodfill(src, xy, (0, 0, 0, 0), thresh=40)

img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
d = ImageDraw.Draw(img)
d.rounded_rectangle((8, 8, S - 8, S - 8), 110, fill=PALE, outline=BORDER, width=10)
icon = src.resize((340, 340), Image.LANCZOS)
img.alpha_composite(icon, ((S - 340) // 2, (S - 340) // 2))

img.save("assets/logo.png")
img.save("assets/logo.ico", sizes=[(256, 256), (64, 64), (32, 32), (16, 16)])
