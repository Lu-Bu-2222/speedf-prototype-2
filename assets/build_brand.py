"""Build FriendlyFill logo, ICO, and 3-D file-type cubes."""

from __future__ import annotations

from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter, ImageFont

ASSETS = Path(__file__).resolve().parent


def _hex(color: str) -> tuple[int, int, int]:
    color = color.lstrip("#")
    return tuple(int(color[i : i + 2], 16) for i in (0, 2, 4))  # type: ignore[return-value]


def _shade(rgb: tuple[int, int, int], factor: float) -> tuple[int, int, int]:
    return tuple(max(0, min(255, int(c * factor))) for c in rgb)  # type: ignore[return-value]


def crop_logo() -> Image.Image:
    src = Image.open(ASSETS / "ff-logo.png").convert("RGBA")
    bbox = src.split()[-1].getbbox() or src.getbbox()
    mark = src.crop(bbox)
    # The source is near-black on transparent; keep it as a dark mark on white tile.
    tile = Image.new("RGBA", (256, 256), (0, 0, 0, 0))
    draw = ImageDraw.Draw(tile)
    draw.rounded_rectangle((8, 8, 248, 248), radius=36, fill=(255, 255, 255, 255))
    mark = mark.copy()
    mark.thumbnail((200, 200), Image.Resampling.LANCZOS)
    x = (256 - mark.width) // 2
    y = (256 - mark.height) // 2
    tile.alpha_composite(mark, (x, y))
    return tile


def write_ico(mark: Image.Image) -> None:
    sizes = [(16, 16), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]
    images = [mark.resize(size, Image.Resampling.LANCZOS) for size in sizes]
    images[0].save(ASSETS / "ff.ico", format="ICO", sizes=sizes, append_images=images[1:])
    mark.save(ASSETS / "ff-mark.png")


def cube(letter: str, color: str, dest: Path) -> None:
    rgb = _hex(color)
    top = _shade(rgb, 1.25)
    left = rgb
    right = _shade(rgb, 0.62)
    size = 96
    im = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    shadow = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    sd = ImageDraw.Draw(shadow)
    sd.ellipse((18, 70, 82, 90), fill=(0, 0, 0, 70))
    shadow = shadow.filter(ImageFilter.GaussianBlur(4))
    im.alpha_composite(shadow)

    d = ImageDraw.Draw(im)
    cx, cy = 48, 40
    # isometric cube
    top_pts = [(cx, cy - 18), (cx + 26, cy - 6), (cx, cy + 6), (cx - 26, cy - 6)]
    left_pts = [(cx - 26, cy - 6), (cx, cy + 6), (cx, cy + 30), (cx - 26, cy + 18)]
    right_pts = [(cx + 26, cy - 6), (cx, cy + 6), (cx, cy + 30), (cx + 26, cy + 18)]
    d.polygon(left_pts, fill=left)
    d.polygon(right_pts, fill=right)
    d.polygon(top_pts, fill=top)
    try:
        font = ImageFont.truetype(str(ASSETS / "fonts" / "Geist-Bold.ttf"), 22)
    except OSError:
        font = ImageFont.load_default()
    d.text((cx - 6, cy + 6), letter, fill=(255, 255, 255, 255), font=font)
    im.save(dest)


def main() -> None:
    mark = crop_logo()
    write_ico(mark)
    cube("X", "#217346", ASSETS / "cube-X.png")
    cube("W", "#2B579A", ASSETS / "cube-W.png")
    cube("P", "#B91C1C", ASSETS / "cube-P.png")
    print("wrote brand assets")


if __name__ == "__main__":
    main()
