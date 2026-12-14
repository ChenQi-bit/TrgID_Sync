"""Build a Windows x64 portable ZIP from a clean virtual environment."""

import hashlib
import importlib.metadata
import platform
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
HERE = ROOT / "windows"
DIST = ROOT / "dist"


def copy_licenses(dest):
    dest.mkdir()
    python = Path(sys.base_prefix)
    shutil.copyfile(python / "LICENSE.txt", dest / "Python.txt")
    shutil.copyfile(python / "tcl/tk8.6/license.terms", dest / "Tcl-Tk.txt")
    for package in ("openpyxl", "et_xmlfile", "pyinstaller"):
        dist = importlib.metadata.distribution(package)
        for item in dist.files:
            if item.name.lower().startswith(("licence", "license", "copying")):
                shutil.copyfile(dist.locate_file(item), dest / f"{package}-{item.name}")


def main():
    if sys.platform != "win32" or platform.machine() != "AMD64" or sys.maxsize <= 2**32:
        raise SystemExit("Use 64-bit CPython on Windows x64.")
    sys.path.insert(0, str(ROOT))
    from TrgID_Sync import APP_VERSION

    name = f"TrgID-Sync-v{APP_VERSION}-windows-x64"
    DIST.mkdir(exist_ok=True)
    with tempfile.TemporaryDirectory(dir=DIST) as tmp:
        work = Path(tmp)
        subprocess.run([
            sys.executable, "-m", "PyInstaller", "--clean", "--noconfirm",
            "--distpath", str(work), "--workpath", str(work / "build"),
            str(HERE / "TrgID_Sync.spec"),
        ], check=True, cwd=ROOT)
        app = work / name
        (work / "TrgID_Sync").rename(app)
        (app / "examples").mkdir()
        for filename in ("demo_a.xlsx", "demo_b.xlsx"):
            shutil.copyfile(ROOT / "examples" / filename, app / "examples" / filename)
        shutil.copy(ROOT / "LICENSE", app)
        shutil.copy(HERE / "使用说明.txt", app)
        copy_licenses(app / "licenses")
        archive = Path(shutil.make_archive(str(DIST / name), "zip", work, name))

    digest = hashlib.sha256(archive.read_bytes()).hexdigest()
    checksum = f"{digest}  {archive.name}\n"
    archive.with_suffix(".zip.sha256").write_text(checksum, encoding="ascii")
    print(checksum, end="")


if __name__ == "__main__":
    main()
