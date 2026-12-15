import os
from PIL import Image, ImageDraw, ImageFilter

OUT_PATH = os.path.join(os.path.dirname(__file__), "tmerge.ico")


def make_vertical_gradient(w: int, h: int, top_rgb: tuple[int, int, int], bot_rgb: tuple[int, int, int]) -> Image.Image:
    grad = Image.new("RGBA", (w, h))
    pixels = grad.load()
    for y in range(h):
        t = y / max(1, h - 1)
        r = int(round(top_rgb[0] + (bot_rgb[0] - top_rgb[0]) * t))
        g = int(round(top_rgb[1] + (bot_rgb[1] - top_rgb[1]) * t))
        b = int(round(top_rgb[2] + (bot_rgb[2] - top_rgb[2]) * t))
        for x in range(w):
            pixels[x, y] = (r, g, b, 255)
    return grad


def make_icon() -> None:
    # Render at 1024x1024 supersampled for razor-sharp anti-aliasing at all ICO sizes
    S = 1024
    canvas = Image.new("RGBA", (S, S), (0, 0, 0, 0))

    # --- 1. Excel-style layered green workbook sheet on the right ---
    sheet_x0, sheet_y0, sheet_x1, sheet_y1 = 272, 108, 956, 916
    sheet_w = sheet_x1 - sheet_x0
    sheet_h = sheet_y1 - sheet_y0
    sheet_radius = 74

    # Subtle ambient drop shadow under the workbook card
    sheet_shadow = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    sd = ImageDraw.Draw(sheet_shadow)
    sd.rounded_rectangle(
        [sheet_x0 + 6, sheet_y0 + 18, sheet_x1 + 6, sheet_y1 + 18],
        radius=sheet_radius,
        fill=(0, 0, 0, 72),
    )
    sheet_shadow = sheet_shadow.filter(ImageFilter.GaussianBlur(radius=22))
    canvas.alpha_composite(sheet_shadow)

    # Color-blocked 2-column x 4-row Excel Fluent green tiles
    sheet_layer = Image.new("RGBA", (sheet_w, sheet_h), (0, 0, 0, 0))
    td = ImageDraw.Draw(sheet_layer)
    mid_x = int(sheet_w * 0.50)
    row_h = sheet_h // 4
    rows_y = [0, row_h, row_h * 2, row_h * 3, sheet_h]

    # Fluent Excel palette: top-right lightest, bottom-left darkest
    tile_colors = [
        ((33, 163, 102, 255), (51, 196, 129, 255)),  # Row 0: #21A366 | #33C481
        ((16, 124, 65, 255), (33, 163, 102, 255)),   # Row 1: #107C41 | #21A366
        ((24, 92, 55, 255), (16, 124, 65, 255)),     # Row 2: #185C37 | #107C41
        ((19, 71, 43, 255), (24, 92, 55, 255)),      # Row 3: #13472B | #185C37
    ]
    for idx, (left_col, right_col) in enumerate(tile_colors):
        y0, y1 = rows_y[idx], rows_y[idx + 1]
        td.rectangle([0, y0, mid_x, y1], fill=left_col)
        td.rectangle([mid_x, y0, sheet_w, y1], fill=right_col)

    # Subtle glossy top highlight on the workbook card
    td.rectangle([0, 0, sheet_w, 8], fill=(255, 255, 255, 28))

    sheet_mask = Image.new("L", (sheet_w, sheet_h), 0)
    ImageDraw.Draw(sheet_mask).rounded_rectangle(
        [0, 0, sheet_w - 1, sheet_h - 1],
        radius=sheet_radius,
        fill=255,
    )
    sheet_clipped = Image.new("RGBA", (sheet_w, sheet_h), (0, 0, 0, 0))
    sheet_clipped.paste(sheet_layer, (0, 0), sheet_mask)
    canvas.alpha_composite(sheet_clipped, (sheet_x0, sheet_y0))

    # --- 2. Overlapping deep-green front tile on the left with bold white "T" ---
    bx0, by0, bx1, by1 = 68, 272, 548, 752
    bw = bx1 - bx0
    bh = by1 - by0
    bradius = 68

    # Elevated shadow cast by the front tile onto the green grid
    badge_shadow = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    bsd = ImageDraw.Draw(badge_shadow)
    bsd.rounded_rectangle(
        [bx0 + 18, by0 + 22, bx1 + 18, by1 + 22],
        radius=bradius,
        fill=(0, 0, 0, 128),
    )
    badge_shadow = badge_shadow.filter(ImageFilter.GaussianBlur(radius=30))
    canvas.alpha_composite(badge_shadow)

    # Front tile gradient (#187946 -> #105A33)
    badge_grad = make_vertical_gradient(bw, bh, (24, 121, 70), (16, 86, 49))
    badge_mask = Image.new("L", (bw, bh), 0)
    ImageDraw.Draw(badge_mask).rounded_rectangle(
        [0, 0, bw - 1, bh - 1],
        radius=bradius,
        fill=255,
    )
    badge_clipped = Image.new("RGBA", (bw, bh), (0, 0, 0, 0))
    badge_clipped.paste(badge_grad, (0, 0), badge_mask)

    # Crisp subtle top rim highlight on badge
    rim = Image.new("RGBA", (bw, bh), (0, 0, 0, 0))
    ImageDraw.Draw(rim).rounded_rectangle(
        [2, 2, bw - 3, bh - 3],
        radius=bradius - 2,
        outline=(255, 255, 255, 34),
        width=4,
    )
    badge_clipped.alpha_composite(rim)
    canvas.alpha_composite(badge_clipped, (bx0, by0))

    # --- 3. Bold geometric white "T" (replacing Excel's "X") ---
    t_layer = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    tdraw = ImageDraw.Draw(t_layer)

    cx = (bx0 + bx1) // 2
    cy = (by0 + by1) // 2
    bar_w = 276
    bar_h = 64
    stem_w = 72
    total_h = 276
    t_top = cy - total_h // 2 + 4
    t_bot = t_top + total_h

    # Subtle shadow under the white T for crisp depth
    t_shadow = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    ts = ImageDraw.Draw(t_shadow)
    ts.rounded_rectangle(
        [cx - bar_w // 2, t_top + 8, cx + bar_w // 2, t_top + bar_h + 8],
        radius=16,
        fill=(0, 0, 0, 65),
    )
    ts.rounded_rectangle(
        [cx - stem_w // 2, t_top + 8, cx + stem_w // 2, t_bot + 8],
        radius=16,
        fill=(0, 0, 0, 65),
    )
    t_shadow = t_shadow.filter(ImageFilter.GaussianBlur(radius=10))
    canvas.alpha_composite(t_shadow)

    # Pure crisp white T
    tdraw.rounded_rectangle(
        [cx - bar_w // 2, t_top, cx + bar_w // 2, t_top + bar_h],
        radius=16,
        fill=(255, 255, 255, 255),
    )
    tdraw.rounded_rectangle(
        [cx - stem_w // 2, t_top, cx + stem_w // 2, t_bot],
        radius=16,
        fill=(255, 255, 255, 255),
    )
    canvas.alpha_composite(t_layer)

    sizes = [(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]
    canvas.save(OUT_PATH, format="ICO", sizes=sizes)
    print(f"Generated icon: {OUT_PATH}")


if __name__ == "__main__":
    make_icon()
