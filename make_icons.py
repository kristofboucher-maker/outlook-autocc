"""Draws the Auto CC icons (a rounded square with "CC") into docs/assets/."""
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

HERE = Path(__file__).resolve().parent
OUT = HERE / "docs" / "assets"
FONT = "C:/Windows/Fonts/arialbd.ttf"
COLOR = (31, 111, 139, 255)  # slate teal


def master(size=512):
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle([0, 0, size - 1, size - 1], radius=size // 5, fill=COLOR)
    font = ImageFont.truetype(FONT, int(size * 0.46))
    box = d.textbbox((0, 0), "CC", font=font)
    w, h = box[2] - box[0], box[3] - box[1]
    d.text(((size - w) / 2 - box[0], (size - h) / 2 - box[1]), "CC", font=font, fill="white")
    return img


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    big = master()
    for s in (16, 32, 64, 80, 128):
        big.resize((s, s), Image.LANCZOS).save(OUT / f"icon-{s}.png")
        print(f"icon-{s}.png")


if __name__ == "__main__":
    main()
