"""Build an UNSIGNED .msix for Microsoft Store upload (the Store signs it).
Usage: python scripts/make_msix.py <pyinstaller onedir folder> <out.msix>
Env: MSIX_IDENTITY_NAME, MSIX_PUBLISHER, MSIX_PUBLISHER_DISPLAY (from Partner Center > Product identity).
Without them, placeholders are used: the package builds but the Store will reject it."""
import glob, os, shutil, subprocess, sys, tempfile
from pathlib import Path

root = Path(__file__).resolve().parent.parent
src, out = Path(sys.argv[1]), Path(sys.argv[2])
sys.path.insert(0, str(root / "scripts"))
import version
ver = version.current()
parts = (ver.split(".") + ["0", "0", "0"])[:3]
msix_ver = ".".join(str(int(p)) if p.isdigit() else "0" for p in parts) + ".0"
vals = {
    "@IDENTITY_NAME@": os.environ.get("MSIX_IDENTITY_NAME") or "REPLACE.TempleAccounts",
    "@PUBLISHER@": os.environ.get("MSIX_PUBLISHER") or "CN=REPLACE",
    "@PUBLISHER_DISPLAY@": os.environ.get("MSIX_PUBLISHER_DISPLAY") or "Vishnu Balachandran",
    "@VERSION@": msix_ver,
}
stage = Path(tempfile.mkdtemp())
shutil.copytree(src, stage / "app")
pkg = stage / "app"
(pkg / "Assets").mkdir(exist_ok=True)
subprocess.check_call([sys.executable, str(root / "scripts" / "make_msix_assets.py"), str(pkg / "Assets")])
m = (root / "packaging" / "msix" / "AppxManifest.xml").read_text(encoding="utf-8")
for k, v in vals.items():
    m = m.replace(k, v.replace("&", "&amp;"))
(pkg / "AppxManifest.xml").write_text(m, encoding="utf-8")
tools = sorted(glob.glob(r"C:\Program Files (x86)\Windows Kits\10\bin\*\x64\makeappx.exe"))
if not tools:
    sys.exit("makeappx.exe not found (Windows SDK)")
out.parent.mkdir(parents=True, exist_ok=True)
subprocess.check_call([tools[-1], "pack", "/o", "/d", str(pkg), "/p", str(out)])
print("built", out, msix_ver)
