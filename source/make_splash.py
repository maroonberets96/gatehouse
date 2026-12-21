"""Draws Gatehouse_splash.png, the picture shown while the app starts. Run it by hand if the logo changes.
The bar's position must match build_splash.py, which draws the moving bar and the words over this."""

import os

from PIL import Image, ImageDraw

HERE = os.path.dirname(os.path.abspath(__file__))
WIDTH, HEIGHT = 560, 260
BG, TRACK = "#121214", "#34343f"  # the dark theme's BG and BORDER
BAR = (60, 188, 500, 194)  # left, top, right, bottom

img = Image.new("RGB", (WIDTH, HEIGHT), BG)
draw = ImageDraw.Draw(img)
logo = Image.open(os.path.join(HERE, "brand_logo_white.png")).convert("RGBA")
logo = logo.resize((int(logo.width * 84 / logo.height), 84), Image.LANCZOS)
img.paste(logo, ((WIDTH - logo.width) // 2, 62), logo)
draw.rectangle(BAR, fill=TRACK)
img.save(os.path.join(HERE, "Gatehouse_splash.png"))
