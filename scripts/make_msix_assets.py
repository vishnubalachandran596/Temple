"""Write the tile/logo PNGs MSIX needs into the given folder (simple saffron tile with a diya-like mark).
Replace with real artwork later by committing packaging/msix/Assets/*.png (copied over these)."""
import sys
from pathlib import Path
from PIL import Image, ImageDraw

out = Path(sys.argv[1]); out.mkdir(parents=True, exist_ok=True)
custom = Path(__file__).resolve().parent.parent / "packaging" / "msix" / "Assets"

def tile(size):
    im = Image.new("RGBA", (size, size), (138, 75, 18, 255))
    d = ImageDraw.Draw(im)
    s = size
    d.ellipse([s*.18, s*.5, s*.82, s*.84], fill=(255, 196, 77, 255))          # lamp bowl
    d.polygon([(s*.5, s*.14), (s*.62, s*.42), (s*.38, s*.42)], fill=(255, 240, 200, 255))  # flame
    return im

for name, size in {"StoreLogo.png": 50, "Square44x44Logo.png": 44, "Square150x150Logo.png": 150}.items():
    f = custom / name
    if f.exists():
        (out / name).write_bytes(f.read_bytes())
    else:
        tile(size).save(out / name)
