"""Tạo icon ứng dụng ``assets/app.ico`` (chạy một lần, cần Pillow)."""

from __future__ import annotations

from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parent.parent
OUTPUT = ROOT / "assets" / "app.ico"
SCALE = 4
SIZE = 256
CANVAS = SIZE * SCALE


def _font(size: int) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = [
        "/usr/share/fonts/TTF/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/dejavu/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "C:/Windows/Fonts/segoeuib.ttf",
        "C:/Windows/Fonts/arialbd.ttf",
    ]
    for path in candidates:
        if Path(path).exists():
            try:
                return ImageFont.truetype(path, size)
            except OSError:
                continue
    return ImageFont.load_default()


def build_icon() -> Image.Image:
    img = Image.new("RGBA", (CANVAS, CANVAS), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)

    # Nền xanh bo góc với gradient dọc đơn giản.
    top = (26, 111, 196)
    bottom = (11, 51, 91)
    box = (8 * SCALE, 8 * SCALE, (SIZE - 8) * SCALE, (SIZE - 8) * SCALE)
    radius = 46 * SCALE
    for y in range(box[1], box[3] + 1):
        t = (y - box[1]) / max(1, box[3] - box[1])
        color = tuple(int(top[i] * (1 - t) + bottom[i] * t) for i in range(3)) + (255,)
        draw.line([(box[0], y), (box[2], y)], fill=color)
    mask = Image.new("L", (CANVAS, CANVAS), 0)
    ImageDraw.Draw(mask).rounded_rectangle(box, radius=radius, fill=255)
    img.putalpha(mask)

    # Bóng đổ mềm cho tờ giấy.
    shadow = Image.new("RGBA", (CANVAS, CANVAS), (0, 0, 0, 0))
    sd = ImageDraw.Draw(shadow)
    sd.rounded_rectangle(
        (62 * SCALE, 30 * SCALE, 202 * SCALE, 224 * SCALE), radius=12 * SCALE,
        fill=(4, 24, 46, 110),
    )
    img = Image.alpha_composite(img, shadow)
    draw = ImageDraw.Draw(img)

    # Tờ tài liệu trắng, góc trên phải gập.
    fold = 34 * SCALE
    left, top_y, right, bottom_y = 54 * SCALE, 22 * SCALE, 186 * SCALE, 210 * SCALE
    fold_x, fold_y = right - fold, top_y + fold
    draw.rounded_rectangle(
        (left, top_y, right, bottom_y), radius=12 * SCALE, fill=(248, 250, 252, 255)
    )
    draw.polygon(
        [(fold_x, top_y), (right, fold_y), (fold_x, fold_y)],
        fill=(203, 213, 225, 255),
    )
    draw.line([(fold_x, top_y), (fold_x, fold_y), (right, fold_y)], fill=(148, 163, 184, 255), width=2 * SCALE)

    # Ký hiệu XML màu cam: < >
    orange = (234, 120, 24, 255)
    font = _font(44 * SCALE)
    _draw_centered(draw, (left + 30 * SCALE, top_y + 42 * SCALE), "<", font, orange)
    _draw_centered(draw, (right - 30 * SCALE, top_y + 42 * SCALE), ">", font, orange)

    # Bảng tính nhỏ màu xanh lá ở nửa dưới tờ giấy.
    green_dark = (21, 128, 61, 255)
    green = (34, 197, 94, 255)
    green_light = (220, 252, 231, 255)
    gx0, gy0, gx1, gy1 = left + 18 * SCALE, top_y + 88 * SCALE, right - 18 * SCALE, bottom_y - 20 * SCALE
    cols, rows = 3, 3
    gap = 6 * SCALE
    cw = (gx1 - gx0 - gap * (cols - 1)) // cols
    ch = (gy1 - gy0 - gap * (rows - 1)) // rows
    for r in range(rows):
        for c in range(cols):
            x0 = gx0 + c * (cw + gap)
            y0 = gy0 + r * (ch + gap)
            fill = green_dark if r == 0 else (green if (r + c) % 2 == 0 else green_light)
            draw.rounded_rectangle((x0, y0, x0 + cw, y0 + ch), radius=5 * SCALE, fill=fill)

    return img.resize((SIZE, SIZE), Image.LANCZOS)


def _draw_centered(draw: ImageDraw.ImageDraw, center: tuple[int, int], text: str, font, fill) -> None:
    bbox = draw.textbbox((0, 0), text, font=font)
    width = bbox[2] - bbox[0]
    height = bbox[3] - bbox[1]
    draw.text(
        (center[0] - width / 2 - bbox[0], center[1] - height / 2 - bbox[1]),
        text, font=font, fill=fill,
    )


def main() -> None:
    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    icon = build_icon()
    icon.save(OUTPUT, format="ICO", sizes=[(256, 256), (128, 128), (64, 64), (48, 48), (32, 32), (16, 16)])
    # Ảnh PNG xem trước (không bắt buộc khi build).
    icon.save(OUTPUT.with_suffix(".png"))
    print(f"Created {OUTPUT}")


if __name__ == "__main__":
    main()
