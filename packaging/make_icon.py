"""Generate the application icon (packaging/app_icon.ico) with Pillow."""
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

OUT = Path(__file__).resolve().parent / "app_icon.ico"
MAROON = (122, 22, 38, 255)
GOLD = (241, 190, 72, 255)
WHITE = (255, 255, 255, 255)


def _font(size: int):
    for name in ("segoeuib.ttf", "arialbd.ttf", "calibrib.ttf"):
        try:
            return ImageFont.truetype(name, size)
        except OSError:
            continue
    return ImageFont.load_default()


def build(size: int = 256) -> Image.Image:
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    r = size // 6
    d.rounded_rectangle((0, 0, size - 1, size - 1), radius=r, fill=MAROON)
    # Letter sheet
    m = size * 0.2
    d.rounded_rectangle((m, m * 0.8, size - m, size - m * 0.6), radius=size // 24, fill=WHITE)
    # Gold seal stripe
    d.rectangle((m, m * 0.8, size - m, m * 0.8 + size * 0.09), fill=GOLD)
    f = _font(int(size * 0.3))
    text = "IE"
    bbox = d.textbbox((0, 0), text, font=f)
    tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
    d.text(((size - tw) / 2 - bbox[0], size * 0.52 - th / 2 - bbox[1]), text, font=f, fill=MAROON)
    return img


if __name__ == "__main__":
    build().save(OUT, sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
    print(f"Wrote {OUT}")
