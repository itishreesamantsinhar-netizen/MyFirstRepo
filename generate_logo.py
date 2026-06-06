from PIL import Image, ImageDraw, ImageFont
import math

# Canvas
W, H = 820, 220
bg = (18, 62, 110)          # deep navy background

img = Image.new("RGB", (W, H), bg)
draw = ImageDraw.Draw(img)

# 8 shades of blue — light → very dark
shades = [
    (130, 190, 230),   # 1 lightest sky
    (90,  160, 210),   # 2
    (60,  130, 190),   # 3
    (40,  105, 175),   # 4
    (25,  82,  155),   # 5
    (15,  60,  135),   # 6
    (8,   42,  112),   # 7
    (4,   25,  85),    # 8 darkest
]

# Bar geometry
bar_w   = 52
bar_h   = 140
bar_r   = 10          # corner radius
gap     = 12
total   = len(shades) * bar_w + (len(shades) - 1) * gap
start_x = 28          # left margin
top_y   = (H - bar_h) // 2

# Dot positions — deliberately haphazard (x_offset, y_offset from bar centre)
dot_offsets = [
    (-2,  28),    # bar 1 — lower centre
    ( 4, -18),    # bar 2 — upper right
    (-5,  8),     # bar 3 — mid left
    ( 3,  38),    # bar 4 — near bottom
    (-3, -32),    # bar 5 — near top
    ( 5,  18),    # bar 6 — mid right
    (-4, -8),     # bar 7 — slightly upper left
    ( 2,  45),    # bar 8 — low
]
dot_r = 9             # dot radius

for i, (shade, (dx, dy)) in enumerate(zip(shades, dot_offsets)):
    x0 = start_x + i * (bar_w + gap)
    y0 = top_y
    x1 = x0 + bar_w
    y1 = y0 + bar_h

    # Draw rounded rectangle bar
    draw.rounded_rectangle([x0, y0, x1, y1], radius=bar_r, fill=shade)

    # Dot centre
    cx = (x0 + x1) // 2 + dx
    cy = (y0 + y1) // 2 + dy

    # Dot colour: slightly lighter than bar for contrast
    dot_col = tuple(min(255, c + 45) for c in shade)
    draw.ellipse([cx - dot_r, cy - dot_r, cx + dot_r, cy + dot_r], fill=dot_col)

# ── Text ──
text_x = start_x + total + 24
try:
    font_bold   = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf", 34)
    font_light  = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", 34)
except:
    font_bold  = ImageFont.load_default()
    font_light = font_bold

# "SHADES OF" in white bold
draw.text((text_x, H // 2 - 40), "SHADES OF", font=font_bold, fill=(255, 255, 255))
# "BLUE" in light-blue
draw.text((text_x, H // 2 + 4),  "BLUE",      font=font_bold, fill=(100, 195, 240))

# Save
out = "/home/user/MyFirstRepo/shades_of_blue_logo.jpg"
img.save(out, "JPEG", quality=95)
print(f"Saved: {out}  ({W}×{H})")
