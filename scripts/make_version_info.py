"""Write a Windows version-info resource for the PyInstaller build (company, product, version).
A fully described exe is treated more kindly by Windows Defender and SmartScreen than an anonymous one.
Usage: python scripts/make_version_info.py OUT_FILE   (version from scripts/version.py stamp)"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import version

ver = version.current()
parts = (ver.split(".") + ["0", "0", "0"])[:4]
nums = ", ".join(str(int(p)) if p.isdigit() else "0" for p in parts)
Path(sys.argv[1]).write_text(f"""VSVersionInfo(
  ffi=FixedFileInfo(filevers=({nums}), prodvers=({nums}), mask=0x3f, flags=0x0, OS=0x40004, fileType=0x1, subtype=0x0, date=(0, 0)),
  kids=[
    StringFileInfo([StringTable('040904B0', [
      StringStruct('CompanyName', 'Vishnu Balachandran'),
      StringStruct('FileDescription', 'Temple Accounts'),
      StringStruct('FileVersion', '{ver}'),
      StringStruct('InternalName', 'TempleAccounts'),
      StringStruct('LegalCopyright', 'Vishnu Balachandran'),
      StringStruct('OriginalFilename', 'TempleAccounts.exe'),
      StringStruct('ProductName', 'Temple Accounts'),
      StringStruct('ProductVersion', '{ver}')])]),
    VarFileInfo([VarStruct('Translation', [1033, 1200])])
  ]
)
""", encoding="utf-8")
