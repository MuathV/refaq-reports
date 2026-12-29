#!/usr/bin/env python3
"""Zip the skill folder into refaq-reports.skill (includes local fonts, if present)."""
import zipfile
from pathlib import Path

root = Path(__file__).resolve().parent
src, out = root / "refaq-reports", root / "refaq-reports.skill"
with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
    for f in sorted(src.rglob("*")):
        if f.is_file() and "__pycache__" not in f.parts and f.name != ".DS_Store":
            z.write(f, f.relative_to(root))
print(f"{out} ({out.stat().st_size / 1e6:.1f} MB)")
