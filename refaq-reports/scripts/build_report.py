#!/usr/bin/env python3
"""Build a Refaq-branded report from a JSON data file.

    python build_report.py data.json --out DIR [--layout a4|screen|both]
                           [--no-pdf] [--check] [--ack-sensitive]

Exit codes: 0 built, 1 the data needs fixing, 2 sensitive data found,
3 files built but the PDF could not be made.
"""
import argparse
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import common as c


def to_pdf(src):
    office = shutil.which("soffice") or shutil.which("libreoffice")
    if not office:
        return None
    with tempfile.TemporaryDirectory() as prof:
        subprocess.run([office, f"-env:UserInstallation={Path(prof).as_uri()}", "--headless", "--convert-to", "pdf",
                        "--outdir", str(src.parent), str(src)], env=c.font_env(), timeout=240,
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    pdf = src.with_suffix(".pdf")
    return pdf if pdf.is_file() else None


def main():
    for s in (sys.stdout, sys.stderr):
        s.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("data")
    ap.add_argument("--out", default=".")
    ap.add_argument("--layout", choices=["a4", "screen", "both"], default="a4")
    ap.add_argument("--no-pdf", action="store_true")
    ap.add_argument("--check", action="store_true", help="validate only")
    ap.add_argument("--ack-sensitive", action="store_true", help="build although sensitive data was found")
    a = ap.parse_args()

    try:
        data = c.load(a.data)
    except (c.DataError, OSError) as e:
        print(f"خطأ: {e}")
        return 1
    errors, hits = c.validate(data)
    if errors:
        print("البيانات تحتاج استكمالًا:")
        print("\n".join(f"- {e}" for e in errors))
        return 1
    if hits:
        print("تنبيه: بيانات حساسة:")
        print("\n".join(f"- {h}" for h in hits))
        if not a.ack_sensitive:
            print("احذفها، أو أعد التشغيل مع --ack-sensitive بعد موافقة صاحب التقرير.")
            return 2
    if a.check:
        print("البيانات مكتملة.")
        return 0
    if not c.has_fatimah():
        print("ملاحظة: خط فاطمة غير موجود في assets/fonts، واستُخدم Noto Naskh Arabic بديلًا.")

    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    stem = re.sub(r"[^\w .-]+", " ", f"{data['title']} - {data['period']}")
    stem = re.sub(r"\s+", " ", stem).strip()[:110]
    made, code = [], 0
    if a.layout in ("a4", "both"):
        import build_docx
        made.append(out / f"{stem} - A4.docx")
        build_docx.build(data, made[-1])
    if a.layout in ("screen", "both"):
        import build_pptx
        made.append(out / f"{stem} - عرض.pptx")
        build_pptx.build(data, made[-1])
    for f in list(made):
        print(f"تم: {f}")
        if not a.no_pdf:
            pdf = to_pdf(f)
            if pdf:
                print(f"تم: {pdf}")
            else:
                print("تعذر إنشاء PDF (يحتاج LibreOffice). افتح الملف واحفظه PDF من البرنامج.")
                code = 3
    return code


if __name__ == "__main__":
    sys.exit(main())
