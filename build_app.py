#!/usr/bin/env python3
"""Builds ss_export for the kind of computer this runs on, checks that it starts, and zips it.

    py build_app.py                  on Windows: dist\\ss_export-windows.zip, the one PMs get
    python3 build_app.py             on a Mac:   dist/ss_export-mac.zip (or dist/ss_export-mac-intel.zip on an Intel Mac)
    python3 build_app.py --install   first install requirements.txt and PyInstaller into this Python, then build

PyInstaller can't make a Windows app on a Mac, or a Mac app on Windows. Releases are for Windows only: push a version
tag, and GitHub runs this file on Windows (see .github/workflows/build-apps.yml). A Mac app is for the Mac that built it.
macOS blocks downloaded copies, because the app isn't signed and notarized by Apple.

Each zip holds the app, everything in launchers/windows or launchers/mac, and the example settings file.
Needs Python 3.10 or later.
"""
from __future__ import annotations

import argparse
import importlib.metadata
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent
PYINSTALLER = "pyinstaller==6.22.3"
FOLDER = "SmartsheetExport"  # what PMs see when they extract the zip
EXAMPLE = "# Paste each value right after its = sign, then save.\nSMARTSHEET_TOKEN=\nSMARTSHEET_ASSET_ID=\n"  # used if the project has none
BROKEN = re.compile(r"ModuleNotFoundError|ImportError|No module named|DLL load failed|Library not loaded|cannot open shared object"
                    r"|Failed to load Python|Cannot open PyInstaller archive", re.IGNORECASE)


def target() -> tuple[str, str]:
    """(name for the zip, folder in launchers/) for the Python that runs this."""
    system, machine = platform.system(), platform.machine().lower()
    if system == "Darwin":
        return ("mac" if machine == "arm64" else "mac-intel"), "mac"
    if system == "Windows" and machine in ("amd64", "x86_64"):
        return "windows", "windows"
    sys.exit(f"This builds on a Mac, or on Windows with an Intel or AMD processor. This is {system} on {machine}.")


def read(path: Path) -> str:
    raw = path.read_bytes()
    return raw.decode("utf-16" if raw[:2] in (b"\xff\xfe", b"\xfe\xff") else "utf-8-sig").replace("\r\n", "\n")


def missing() -> list[str]:
    """Packages this Python still needs before it can build."""
    names = [m.group(1) for line in read(ROOT / "requirements.txt").splitlines()
             if ";" not in line and "://" not in line and (m := re.match(r"\s*([A-Za-z0-9][\w.-]*)", line))]
    out = []
    for name in [*names, "pyinstaller"]:
        try:
            importlib.metadata.version(name)
        except importlib.metadata.PackageNotFoundError:
            out.append(name)
    return out


def build(name: str) -> Path:
    """Runs PyInstaller and returns the finished app."""
    out, work, spec = ROOT / "dist" / name, ROOT / "build" / name, ROOT / "ss_export.spec"
    if spec.is_file() and re.search(r"""["'][^"'\n]*\.env["']""", read(spec)):
        sys.exit("ss_export.spec packs a .env file into the app, so every PM would get your token. Take that out first.")
    for folder in (ROOT / "dist", ROOT / "build"):
        folder.mkdir(exist_ok=True)
        (folder / ".gitignore").write_text("*\n", encoding="utf-8")  # built files never belong in git
    app = out / ("ss_export.exe" if name == "windows" else "ss_export")
    app.unlink(missing_ok=True)
    what = ["ss_export.spec"] if spec.is_file() else ["--onefile", "--name", "ss_export", "--specpath", str(work), str(ROOT / "ss_export.py")]
    done = subprocess.run([sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean", "--distpath", str(out), "--workpath", str(work), *what], cwd=ROOT)
    if done.returncode:
        sys.exit("PyInstaller stopped with an error (see above). No zip was made.")
    if not app.is_file():
        sys.exit(f"PyInstaller finished, but {app.relative_to(ROOT)} isn't there. Check the name in ss_export.spec, and that it makes one file.")
    return app


def check_it_starts(app: Path) -> None:
    """Starts a copy of the app in an empty folder. Without settings it has to stop before it contacts Smartsheet."""
    env = {k: v for k, v in os.environ.items() if not re.search(r"SMARTSHEET|TOKEN|SECRET|PASSW|SHEET_ID", k, re.IGNORECASE)}
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as empty:
        copy = shutil.copy2(app, empty)
        try:
            p = subprocess.run([copy], cwd=empty, env=env, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=300)
        except subprocess.TimeoutExpired:
            sys.exit("The app was built, but it kept running when it was started without settings. No zip was made.")
        except OSError as e:
            sys.exit(f"The app was built, but this computer didn't allow it to start: {e}\nSecurity software may have blocked it. No zip was made.")
    text = p.stdout.decode("utf-8", "replace")
    if BROKEN.search(text) or not 0 <= p.returncode <= 255:  # anything outside that range is a crash, not a normal stop
        sys.exit("The app was built, but it doesn't start. No zip was made. It said:\n" + "\n".join(text.strip().splitlines()[-15:]))


def example_settings() -> str:
    for name in (".env.example", "env.example"):
        if (ROOT / name).is_file():
            text = read(ROOT / name)
            for value in re.findall(r"^\s*\w*TOKEN\w*\s*=[ \t]*[\"']?([A-Za-z0-9]{20,})", text, re.MULTILINE | re.IGNORECASE):
                if re.search(r"\d", value) and re.search(r"[A-Za-z]", value) and not re.search(r"your|paste|example|token|x{4}", value, re.IGNORECASE):
                    sys.exit(f"{name} seems to hold a real token, and every PM would get it. Replace it with an empty value first.")
            return text
    return EXAMPLE


def make_zip(name: str, kind: str, app: Path, version: str) -> Path:
    path = ROOT / "dist" / f"ss_export-{name}.zip"
    files = [(app.name, app.read_bytes(), True), ("env.example", example_settings(), False)]
    files += [(f.name, read(f).replace("{version}", version), f.suffix == ".command")
              for f in sorted((ROOT / "launchers" / kind).iterdir()) if f.is_file() and not f.name.startswith(".")]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for file, content, runs in files:
            if isinstance(content, str):
                content = (content.replace("\n", "\r\n") if kind == "windows" else content).encode("utf-8")
            info = zipfile.ZipInfo(f"{FOLDER}/{file}", time.localtime()[:6])
            info.create_system = 3  # with Unix permissions, so that a Mac is allowed to run the app after extracting it
            info.external_attr = (0o100755 if runs else 0o100644) << 16
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, content)
    return path


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--install", action="store_true", help="install requirements.txt and PyInstaller first")
    args = parser.parse_args()
    name, kind = target()
    for needed in ("ss_export.py", "requirements.txt", f"launchers/{kind}"):
        if not (ROOT / needed).exists():
            sys.exit(f"{needed} is missing from {ROOT}.")
    install = [sys.executable, "-m", "pip", "install", "-r", "requirements.txt", PYINSTALLER]
    if args.install and subprocess.run(install, cwd=ROOT).returncode:
        sys.exit("The packages couldn't be installed (see above).")
    lacking = missing()
    if lacking:
        sys.exit(f"This Python doesn't have {', '.join(lacking)}. Run this file with the Python you use for ss_export, or install them:\n"
                 f'   "{install[0]}" {" ".join(install[1:])}')
    tag = os.environ.get("GITHUB_REF_NAME", "") if os.environ.get("GITHUB_REF_TYPE") == "tag" else ""
    app = build(name)
    check_it_starts(app)
    path = make_zip(name, kind, app, tag or f"test build of {time.strftime('%Y-%m-%d')}")
    print(f"\nBuilt {path.relative_to(ROOT)} ({path.stat().st_size / 1_048_576:.1f} MB). The app starts.")
    print("It is for this Mac only: macOS blocks downloaded copies, because the app isn't signed and notarized by Apple." if kind == "mac" else
          "Before PMs get it: extract the zip, run the export once with your own settings, and check the files it makes.")


if __name__ == "__main__":
    main()
