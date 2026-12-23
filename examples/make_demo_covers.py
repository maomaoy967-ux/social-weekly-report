"""Generate synthetic placeholder cover JPGs for the demo JSONs (ASCII labels, no font needed)."""
import json
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

HERE = Path(__file__).resolve().parent


def make_covers(input_json: Path, base_dir: Path) -> int:
    data = json.loads(input_json.read_text(encoding="utf-8"))
    palette = [(30, 64, 175), (13, 148, 136), (234, 88, 12), (124, 58, 237), (15, 118, 110)]
    try:
        font = ImageFont.load_default(size=30)
        small = ImageFont.load_default(size=18)
    except TypeError:
        font = ImageFont.load_default()
        small = font
    n = 0
    for code, works in data.get("works", {}).items():
        for idx, w in enumerate(works):
            cover_rel = w.get("cover")
            if not cover_rel:
                continue
            dst = (base_dir / cover_rel).resolve()
            dst.parent.mkdir(parents=True, exist_ok=True)
            im = Image.new("RGB", (300, 400), palette[(idx + len(code)) % len(palette)])
            draw = ImageDraw.Draw(im)
            draw.rectangle((18, 18, 282, 382), outline=(255, 255, 255), width=3)
            label = code.upper()[:3]
            draw.text((40, 130), label, fill=(255, 255, 255), font=font)
            draw.text((40, 180), f"#{idx + 1:03d}", fill=(240, 240, 240), font=font)
            draw.text((40, 320), "SYNTHETIC DEMO", fill=(220, 235, 255), font=small)
            im.save(dst, "JPEG", quality=88)
            n += 1
    return n


if __name__ == "__main__":
    count = 0
    count += make_covers(HERE / "demo_input.json", HERE)
    count += make_covers(HERE / "demo_prev_input.json", HERE)
    print(f"Generated {count} synthetic cover JPGs under {HERE / 'covers'}")
