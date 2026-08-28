#!/usr/bin/env python3
import os
import sys
import math
from PIL import Image, ImageDraw, ImageFilter

SIZES = [16, 32, 64, 80, 128, 512]
ASSETS_DIR = os.path.join(os.path.dirname(__file__), '..', 'public', 'assets')

def create_kimi_powerpoint_icon(size=512):
    scale = 4
    canvas_size = size * scale
    img = Image.new('RGBA', (canvas_size, canvas_size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)

    pad = int(canvas_size * 0.05)
    r = int(canvas_size * 0.22)

    # Background rounded rectangle with sleek deep-navy to warm-coral gradient
    bg = Image.new('RGBA', (canvas_size, canvas_size), (0, 0, 0, 0))
    bg_draw = ImageDraw.Draw(bg)
    mask = Image.new('L', (canvas_size, canvas_size), 0)
    mask_draw = ImageDraw.Draw(mask)
    mask_draw.rounded_rectangle([pad, pad, canvas_size - pad, canvas_size - pad], radius=r, fill=255)

    for y in range(canvas_size):
        ratio = y / canvas_size
        # Gradient from deep dark blue (#0F172A) to dark slate coral (#331F28) to vibrant coral-rose (#E11D48 / #EA580C)
        if ratio < 0.6:
            sub_ratio = ratio / 0.6
            r_c = int(15 * (1 - sub_ratio) + 40 * sub_ratio)
            g_c = int(23 * (1 - sub_ratio) + 25 * sub_ratio)
            b_c = int(42 * (1 - sub_ratio) + 60 * sub_ratio)
        else:
            sub_ratio = (ratio - 0.6) / 0.4
            r_c = int(40 * (1 - sub_ratio) + 217 * sub_ratio)
            g_c = int(25 * (1 - sub_ratio) + 70 * sub_ratio)
            b_c = int(60 * (1 - sub_ratio) + 38 * sub_ratio)
        bg_draw.line([(0, y), (canvas_size, y)], fill=(r_c, g_c, b_c, 255))

    img.paste(bg, (0, 0), mask)
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle([pad, pad, canvas_size - pad, canvas_size - pad], radius=r, outline=(255, 255, 255, 50), width=int(scale * 3))

    cx, cy = canvas_size // 2, canvas_size // 2

    # Presentation Slide Badge (Geometric shape representing PPT slide frame)
    slide_w = int(canvas_size * 0.58)
    slide_h = int(canvas_size * 0.38)
    slide_left = int(cx - slide_w / 2)
    slide_top = int(cy - slide_h / 2 + canvas_size * 0.04)
    slide_r = int(canvas_size * 0.05)

    # Draw subtle frosted glass slide container
    slide_bg = Image.new('RGBA', (canvas_size, canvas_size), (0, 0, 0, 0))
    slide_draw = ImageDraw.Draw(slide_bg)
    slide_draw.rounded_rectangle(
        [slide_left, slide_top, slide_left + slide_w, slide_top + slide_h],
        radius=slide_r,
        fill=(255, 255, 255, 25),
        outline=(255, 255, 255, 80),
        width=int(scale * 2)
    )
    img.alpha_composite(slide_bg)
    draw = ImageDraw.Draw(img)

    # Main 8-point AI Star (Kimi signature spark)
    star_cx = int(cx + canvas_size * 0.08)
    star_cy = int(cy - canvas_size * 0.08)
    star_r = int(canvas_size * 0.26)
    star_inner = int(canvas_size * 0.065)
    points = []
    for i in range(8):
        angle = i * math.pi / 4
        rad = star_r if i % 2 == 0 else star_inner
        points.append((star_cx + rad * math.cos(angle - math.pi/2), star_cy + rad * math.sin(angle - math.pi/2)))

    # Secondary Spark (warm amber/coral)
    s2_cx = int(cx - canvas_size * 0.18)
    s2_cy = int(cy + canvas_size * 0.14)
    s2_r = int(canvas_size * 0.14)
    s2_inner = int(canvas_size * 0.035)
    s2_points = []
    for i in range(8):
        angle = i * math.pi / 4
        rad = s2_r if i % 2 == 0 else s2_inner
        s2_points.append((s2_cx + rad * math.cos(angle - math.pi/2), s2_cy + rad * math.sin(angle - math.pi/2)))

    # Tertiary Spark (glowing cyan/white)
    s3_cx = int(cx + canvas_size * 0.22)
    s3_cy = int(cy + canvas_size * 0.18)
    s3_r = int(canvas_size * 0.08)
    s3_inner = int(canvas_size * 0.02)
    s3_points = []
    for i in range(8):
        angle = i * math.pi / 4
        rad = s3_r if i % 2 == 0 else s3_inner
        s3_points.append((s3_cx + rad * math.cos(angle - math.pi/2), s3_cy + rad * math.sin(angle - math.pi/2)))

    draw.polygon(s2_points, fill=(251, 146, 60, 240)) # Warm orange-coral
    draw.polygon(s3_points, fill=(56, 189, 248, 220)) # Sky cyan
    draw.polygon(points, fill=(255, 255, 255, 255))   # Pure radiant white

    final_img = img.resize((size, size), Image.Resampling.LANCZOS)
    return final_img

def process_custom_image(src_path):
    src = Image.open(src_path).convert('RGBA')
    w, h = src.size
    side = max(w, h)
    square_img = Image.new('RGBA', (side, side), (0, 0, 0, 0))
    offset = ((side - w) // 2, (side - h) // 2)
    square_img.paste(src, offset)
    return square_img

def main():
    os.makedirs(ASSETS_DIR, exist_ok=True)
    custom_src = sys.argv[1] if len(sys.argv) > 1 else None

    if custom_src and os.path.exists(custom_src):
        print(f"Generating from custom source: {custom_src}")
        base_img = process_custom_image(custom_src)
        for sz in SIZES:
            resized = base_img.resize((sz, sz), Image.Resampling.LANCZOS)
            out_path = os.path.join(ASSETS_DIR, f'icon-{sz}.png')
            resized.save(out_path, format='PNG')
            print(f"  OK: {out_path} ({sz}x{sz})")
    else:
        print("Generating default Kimi in PowerPoint icon set...")
        for sz in SIZES:
            icon = create_kimi_powerpoint_icon(sz)
            out_path = os.path.join(ASSETS_DIR, f'icon-{sz}.png')
            icon.save(out_path, format='PNG')
            print(f"  OK: {out_path} ({sz}x{sz})")

    print("Finished generating icons.")

if __name__ == '__main__':
    main()
