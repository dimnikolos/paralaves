#!/usr/bin/env python3
"""Build clean, store-ready ZIP packages for Chrome Web Store, Edge Add-ons, and Firefox AMO.

Usage:
    python package_stores.py
"""

from __future__ import annotations

import hashlib
import json
import shutil
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent
DIST_DIR = ROOT / "dist"

TARGETS = [
    ("chrome", ROOT / "extension"),
    ("firefox", ROOT / "extension-firefox"),
]

EXCLUDED_NAMES = {
    ".DS_Store",
    "Thumbs.db",
    "desktop.ini",
}


def should_include(path: Path) -> bool:
    if not path.is_file():
        return False
    if path.name in EXCLUDED_NAMES or path.name.startswith("."):
        return False
    if any(part.startswith(".") for part in path.parts):
        return False
    return True


def build_zip(source_dir: Path, out_zip: Path) -> tuple[int, str]:
    files = sorted(
        (p for p in source_dir.rglob("*") if should_include(p)),
        key=lambda p: p.relative_to(source_dir).as_posix(),
    )

    out_zip.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_zip, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9) as zf:
        for file_path in files:
            arcname = file_path.relative_to(source_dir).as_posix()
            zf.write(file_path, arcname=arcname)

    sha256 = hashlib.sha256(out_zip.read_bytes()).hexdigest()
    return len(files), sha256


def verify_zip(zip_path: Path, expected_target: str) -> None:
    with zipfile.ZipFile(zip_path, "r") as zf:
        bad_member = zf.testzip()
        if bad_member is not None:
            raise RuntimeError(f"Corrupt ZIP member in {zip_path.name}: {bad_member}")

        names = zf.namelist()
        if "manifest.json" not in names:
            raise RuntimeError(f"{zip_path.name}: manifest.json must be at archive root!")
        if any("\\" in n for n in names):
            raise RuntimeError(f"{zip_path.name}: contains backslash paths!")

        manifest = json.loads(zf.read("manifest.json").decode("utf-8"))
        if manifest.get("manifest_version") != 3:
            raise RuntimeError(f"{zip_path.name}: manifest_version must be 3")

        if expected_target == "chrome":
            if "service_worker" not in manifest.get("background", {}):
                raise RuntimeError(f"{zip_path.name}: missing background.service_worker")
        elif expected_target == "firefox":
            if "scripts" not in manifest.get("background", {}):
                raise RuntimeError(f"{zip_path.name}: missing background.scripts")
            gecko = manifest.get("browser_specific_settings", {}).get("gecko", {})
            if not gecko.get("id"):
                raise RuntimeError(f"{zip_path.name}: missing browser_specific_settings.gecko.id")
            if not gecko.get("data_collection_permissions"):
                raise RuntimeError(
                    f"{zip_path.name}: missing browser_specific_settings.gecko.data_collection_permissions"
                )


def main() -> int:
    DIST_DIR.mkdir(parents=True, exist_ok=True)

    # Remove old zip files for cleanliness
    for old_zip in DIST_DIR.glob("paralavi-b2g-*.zip"):
        old_zip.unlink()

    for target_name, src_dir in TARGETS:
        manifest_path = src_dir / "manifest.json"
        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        version = manifest["version"]
        out_zip = DIST_DIR / f"paralavi-b2g-{target_name}-v{version}.zip"

        count, sha256 = build_zip(src_dir, out_zip)
        verify_zip(out_zip, target_name)

        size_kb = out_zip.stat().st_size / 1024
        print(f"[OK] {out_zip.name} ({count} files, {size_kb:.1f} KB)")
        print(f"     SHA-256: {sha256}")

    # Copy 128x128 store listing icon
    icon_src = ROOT / "extension" / "assets" / "icon128.png"
    icon_dst = DIST_DIR / "store-icon-128.png"
    shutil.copy2(icon_src, icon_dst)
    print(f"[OK] {icon_dst.name} copied for store listing")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
