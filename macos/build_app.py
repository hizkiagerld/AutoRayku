"""Build a standalone Finder application with a relocatable Python runtime."""

import importlib.metadata
import platform
import plistlib
import shutil
import subprocess
import sys
import sysconfig
import tempfile
from pathlib import Path

PROJECT = Path(__file__).resolve().parents[1]
MINIMUM_MACOS = "14.0"
PACKAGES = (
    "pandas", "numpy", "python-dateutil", "pytz", "tzdata",
    "python-docx", "lxml", "typing-extensions", "XlsxWriter",
)


def copy_runtime(destination):
    version = f"python{sys.version_info.major}.{sys.version_info.minor}"
    prefix = Path(sys.base_prefix)
    executable = prefix / "bin" / version
    if not executable.is_file() or sysconfig.get_config_var("PYTHONFRAMEWORK"):
        raise SystemExit("Build with a relocatable, non-framework CPython runtime for macOS.")

    (destination / "bin").mkdir(parents=True)
    shutil.copy(executable, destination / "bin" / "python3")
    bundle_lib = destination / "lib"
    bundle_stdlib = bundle_lib / version
    shutil.copytree(
        sysconfig.get_path("stdlib"), bundle_stdlib, copy_function=shutil.copy,
        ignore=shutil.ignore_patterns(
            "site-packages", "__pycache__", "test", "ensurepip", "idlelib", "tkinter",
            "_tkinter.*",
        ),
    )
    for library in (prefix / "lib").glob(f"lib{version}*.dylib"):
        shutil.copy(library, bundle_lib)

    site_packages = bundle_stdlib / "site-packages"
    site_packages.mkdir()
    distributions = [importlib.metadata.distribution(name) for name in PACKAGES]
    try:
        distributions.append(importlib.metadata.distribution("six"))
    except importlib.metadata.PackageNotFoundError:
        pass
    for distribution in distributions:
        for path in distribution.files or ():
            if path.is_absolute() or ".." in path.parts or "__pycache__" in path.parts:
                continue
            source = path.locate()
            if source.is_file():
                target = site_packages / path
                target.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy(source, target)

    bundled_python = destination / "bin" / "python3"
    subprocess.run(
        [bundled_python, "-I", "-B", "-c",
         "import docx, pandas, xlsxwriter, pathlib, sys; "
         "assert pathlib.Path(docx.__file__).is_relative_to(sys.base_prefix)"],
        check=True,
    )


def build_icon(staging, resources):
    cropped = resources / "autorayku-mark.png"
    square = staging / "icon512.png"
    subprocess.run(
        ["sips", "-c", "440", "440", "--cropOffset", "320", "353",
         PROJECT / "assets" / "autorayku-logo.png", "--out", cropped],
        check=True, stdout=subprocess.DEVNULL,
    )
    subprocess.run(["sips", "-z", "512", "512", cropped, "--out", square],
                   check=True, stdout=subprocess.DEVNULL)
    subprocess.run(["sips", "-s", "format", "icns", square, "--out", resources / "AutoRayku.icns"],
                   check=True, stdout=subprocess.DEVNULL)


def build():
    if sys.platform != "darwin":
        raise SystemExit("This application must be built on macOS.")
    dist = PROJECT / "dist"
    dist.mkdir(exist_ok=True)
    app = dist / "AutoRayku.app"
    with tempfile.TemporaryDirectory(prefix=".build-", dir=dist) as staging:
        staged = Path(staging) / app.name
        contents = staged / "Contents"
        resources = contents / "Resources"
        macos = contents / "MacOS"
        resources.mkdir(parents=True)
        macos.mkdir()
        shutil.copy(PROJECT / "Monthly Compiler Ver 1.0.py", resources)
        shutil.copy(PROJECT / "LICENSE.txt", resources)
        copy_runtime(resources / "python")
        build_icon(Path(staging), resources)

        with (contents / "Info.plist").open("wb") as info:
            plistlib.dump(
                {
                    "CFBundleDevelopmentRegion": "en",
                    "CFBundleDisplayName": "AutoRayku",
                    "CFBundleExecutable": "AutoRayku",
                    "CFBundleIconFile": "AutoRayku.icns",
                    "CFBundleIdentifier": "com.hizkiagerald.autorayku",
                    "CFBundleLocalizations": ["en"],
                    "CFBundleName": "AutoRayku",
                    "CFBundlePackageType": "APPL",
                    "CFBundleShortVersionString": "1.1.0",
                    "CFBundleVersion": "5",
                    "LSMinimumSystemVersion": MINIMUM_MACOS,
                    "NSHumanReadableCopyright": "Copyright © 2025 Hizkia Gerald Garibaldi",
                },
                info,
            )
        subprocess.run(
            ["xcrun", "swiftc", "-O", "-target", f"{platform.machine()}-apple-macosx{MINIMUM_MACOS}",
             "-module-cache-path", str(Path(staging) / "SwiftCache"),
             str(PROJECT / "macos" / "AutoRayku.swift"), "-o", str(macos / "AutoRayku")],
            check=True,
        )
        subprocess.run(["codesign", "--force", "--sign", "-", "--deep", staged], check=True)
        subprocess.run(["codesign", "--verify", "--deep", "--strict", staged], check=True)

        previous = Path(staging) / "Previous.app"
        if app.exists():
            app.rename(previous)
        try:
            staged.rename(app)
        except OSError:
            if previous.exists():
                previous.rename(app)
            raise
    print(app)


if __name__ == "__main__":
    build()
