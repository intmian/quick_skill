"""Build a Windows x64 portable ZIP on macOS, Linux or Windows."""

import hashlib
import json
import os
import subprocess
import sys
import tempfile
from pathlib import Path
from urllib.request import urlopen
from zipfile import ZIP_DEFLATED, ZipFile

import pefile

ROOT = Path(__file__).resolve().parents[1]
BUILD = ROOT / "build"
SOURCES = ROOT / "packaging"
EMBED = "python-3.13.17-embed-amd64.zip"
HASHES = {
    EMBED: "9e35319bffedab8b36ad44d8f377cb4f1733bcec257a0b6d04d94f01486ddb38",
    "PySide6_Essentials-6.8.3-cp39-abi3-win_amd64.whl": "3c0fae5550aff69f2166f46476c36e0ef56ce73d84829eac4559770b0c034b07",
    "shiboken6-6.8.3-cp39-abi3-win_amd64.whl": "bca3a94513ce9242f7d4bbdca902072a1631888e0aa3a8711a52cc5dbe93588f",
}


def artifact(name):
    path = BUILD / "downloads" / name
    path.parent.mkdir(exist_ok=True, parents=True)
    if path.exists():
        data = path.read_bytes()
    else:
        if name == EMBED:
            url = "https://www.python.org/ftp/python/3.13.17/" + name
        else:
            project, version, *_ = name.split("-")
            with urlopen(f"https://pypi.org/pypi/{project}/{version}/json", timeout=40) as response:
                url = next(f["url"] for f in json.load(response)["urls"] if f["filename"] == name)
        print("Downloading", name, flush=True)
        with urlopen(url, timeout=180) as response:
            data = response.read()
    if hashlib.sha256(data).hexdigest() != HASHES[name]:
        raise ValueError(f"SHA-256 mismatch: {path}")
    if not path.exists():
        path.write_bytes(data)
    return path


def include(name):
    base = Path(name).name
    if name.startswith("shiboken6/"):
        return base.endswith((".py", ".pyd", ".dll"))
    if name.startswith("PySide6/"):
        if base.endswith(".py") and "/scripts/" not in name:
            return True
        if base.startswith(("msvcp140", "vcruntime140")):
            return True
        if base in {
            "pyside6.abi3.dll",
            "qwindows.dll",
            "qoffscreen.dll",
            "qsvg.dll",
            "qsvgicon.dll",
            "qschannelbackend.dll",
            "qtbase_zh_CN.qm",
        }:
            return True
        return any(
            base in (f"Qt{part}.pyd", f"Qt6{part}.dll")
            for part in ("Core", "Widgets", "Gui", "Svg", "Network")
        )
    return base == "METADATA"


def launcher(folder):
    def zig(*args):
        subprocess.run(
            [sys.executable, "-m", "ziglang", *args],
            check=True,
            cwd=SOURCES,
            env={
                **os.environ,
                "ZIG_GLOBAL_CACHE_DIR": str(BUILD / "zig"),
                "ZIG_LOCAL_CACHE_DIR": str(BUILD / "zig-cache"),
            },
        )

    exe = folder / "QuickSkill.exe"
    zig(
        "cc",
        "-target",
        "x86_64-windows-gnu",
        "-Os",
        "-s",
        "-Wl,--subsystem,windows",
        "launcher.c",
        "launcher.res",
        "-o",
        str(exe),
    )
    return exe


def verify(folder):
    runtime = folder / "runtime"
    for path in (
        "pythonw.exe",
        "python313.zip",
        "python313._pth",
        "_ctypes.pyd",
        "gui.py",
        "quickskill/logo.svg",
        "quickskill/chevron-up.svg",
        "quickskill/chevron-down.svg",
        "quickskill/check.svg",
        "quickskill/check-dark.svg",
        "PySide6/plugins/imageformats/qsvg.dll",
        "PySide6/plugins/iconengines/qsvgicon.dll",
        "PySide6/plugins/platforms/qwindows.dll",
        "PySide6/plugins/tls/qschannelbackend.dll",
    ):
        if not (runtime / path).is_file():
            raise ValueError(f"Missing {path}")
    binaries = [p for p in folder.rglob("*") if p.suffix in (".exe", ".pyd", ".dll")]
    available = {p.name.lower() for p in binaries}
    for path in binaries:
        with pefile.PE(str(path), fast_load=True) as pe:
            if pe.FILE_HEADER.Machine != 0x8664:
                raise ValueError(f"Expected x64: {path}")
            if path.name == "QuickSkill.exe":
                if pe.OPTIONAL_HEADER.Subsystem != 2 or not pe.OPTIONAL_HEADER.DATA_DIRECTORY[2].Size:
                    raise ValueError("Launcher must be a Windows GUI executable with resources")
            pe.parse_data_directories(directories=[1])
            for entry in getattr(pe, "DIRECTORY_ENTRY_IMPORT", ()):
                dep = entry.dll.decode().lower()
                if (
                    dep.startswith(
                        (
                            "qt6",
                            "python3",
                            "pyside",
                            "shiboken",
                            "msvcp140",
                            "vcruntime140",
                            "libcrypto",
                            "libffi",
                            "libssl",
                            "sqlite",
                        )
                    )
                    and dep not in available
                ):
                    raise ValueError(f"Missing {dep} needed by {path.name}")
    print(f"Verified x64 machine type and runtime imports for {len(binaries)} files")


def build():
    dist = ROOT / "dist"
    dist.mkdir(exist_ok=True)
    BUILD.mkdir(exist_ok=True)
    output = dist / "QuickSkill-Windows-x64.zip"
    with tempfile.TemporaryDirectory(dir=BUILD) as stage:
        folder = Path(stage) / "QuickSkill"
        runtime = folder / "runtime"
        runtime.mkdir(parents=True)
        launcher(folder)
        for name in HASHES:
            with ZipFile(artifact(name)) as archive:
                for path in archive.namelist():
                    if name == EMBED or include(path):
                        archive.extract(path, runtime)
        for name in ("gui.py", "quick_mgr.py"):
            (runtime / name).write_bytes((ROOT / name).read_bytes())
        (runtime / "quickskill").mkdir()
        for path in (ROOT / "quickskill").iterdir():
            if path.suffix in (".py", ".svg"):
                (runtime / "quickskill" / path.name).write_bytes(path.read_bytes())
        for name in (
            "LICENSE",
            "packaging/NOTICE.txt",
            "packaging/GPL-3.0.txt",
            "packaging/LGPL-3.0.txt",
            "packaging/使用说明.txt",
        ):
            (folder / Path(name).name).write_bytes((ROOT / name).read_bytes())
        verify(folder)
        temp = Path(stage) / output.name
        with ZipFile(temp, "w", ZIP_DEFLATED, compresslevel=6) as archive:
            for path in sorted(folder.rglob("*")):
                if path.is_file():
                    archive.write(path, path.relative_to(stage))
        with ZipFile(temp) as archive:
            if archive.testzip():
                raise ValueError("Archive failed CRC check")
        os.replace(temp, output)
    print(output, hashlib.sha256(output.read_bytes()).hexdigest())


if __name__ == "__main__":
    build()
