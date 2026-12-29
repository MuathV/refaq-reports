"""Shared pieces: brand constants, data loading, validation, KPI maths, fonts."""
import json
import os
import re
import tempfile
from functools import lru_cache
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
BRAND = ROOT / "assets" / "brand"
FATIMAH = ROOT / "assets" / "fonts"
OPEN = ROOT / "assets" / "open-fonts"

# Brand guide 2026, third edition, p.12
PETROL, EMERALD, LIGHT = "064E4B", "1F9D7A", "E9F2EF"
WHITE = "FFFFFF"
PETROL_70 = "517F81"  # tint of petrol used for secondary text

REPORT_TYPES = {
    "monthly": {
        "label": "تقرير الإنجاز الشهري",
        "required": ["title", "period", "department", "prepared_by", "sections"],
    },
    "program": {
        "label": "تقرير برنامج",
        "required": ["title", "period", "department", "prepared_by", "summary", "sections"],
    },
    "performance": {
        "label": "تقرير أداء",
        "required": ["title", "period", "department", "summary", "sections"],
    },
    "general": {
        "label": "تقرير",
        "required": ["title", "period", "sections"],
    },
}
FIELD_NAMES = {
    "title": "عنوان التقرير", "period": "الفترة", "department": "القسم / الإدارة",
    "prepared_by": "اسم معدّ التقرير", "summary": "الملخص", "sections": "أقسام التقرير",
}
BLOCKS = {
    "paragraph": "text", "callout": "text", "bullets": "items", "tasks": "items",
    "table": "rows", "kpis": "items", "bars": "items", "images": "items",
}
SENSITIVE = {
    "رقم هوية أو إقامة": re.compile(r"(?<!\d)[12]\d{9}(?!\d)"),
    "رقم جوال": re.compile(r"(?<!\d)(?:\+?966|00966|0)5\d{8}(?!\d)"),
    "رقم آيبان": re.compile(r"SA\d{22}", re.I),
}
_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩٫", "0123456789.", "٬,%٪ ")


class DataError(Exception):
    pass


def num(value):
    """Read a number typed as 90, '90%', '1,200' or '٤٥'. None if there is none."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    try:
        return float(str(value).translate(_DIGITS))
    except ValueError:
        return None


def fmt(value):
    n = num(value)
    if n is None:
        return "لا توجد بيانات" if value in (None, "") else str(value)
    return f"{int(n):,}" if n == int(n) else f"{n:,.2f}".rstrip("0").rstrip(".")


def kpi_score(item):
    """Performance ratio (0..1), or None when the KPI is deferred.

    Same rules as the association's strategic performance form: polarity '+' means
    higher is better, '-' lower is better; the result is capped at 100%; a deferred
    KPI is left out; a missing actual counts as zero.
    """
    if item.get("status") == "مؤجل":
        return None
    target, actual = num(item.get("target")), num(item.get("actual"))
    if target is None:
        raise DataError(f"المؤشر «{item.get('name')}» بدون مستهدف رقمي")
    if actual is None:
        return 0.0
    if item.get("polarity", "+") in ("-", "−", "–"):
        ratio = 1.0 if actual <= target else target / actual
    else:
        ratio = 1.0 if actual >= target else actual / target
    return max(0.0, min(1.0, ratio))


def pct(ratio):
    return "مؤجل" if ratio is None else f"{ratio * 100:.1f}".rstrip("0").rstrip(".") + "%"


def _strings(node, path=""):
    if isinstance(node, str):
        yield path, node
    elif isinstance(node, (int, float)) and not isinstance(node, bool):
        yield path, str(node)
    elif isinstance(node, dict):
        for k, v in node.items():
            if k != "path":
                yield from _strings(v, f"{path}.{k}" if path else k)
    elif isinstance(node, list):
        for i, v in enumerate(node):
            yield from _strings(v, f"{path}[{i}]")


def load(path):
    path = Path(path)
    try:
        data = json.loads(path.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as e:
        raise DataError(f"ملف البيانات ليس JSON صحيحًا: السطر {e.lineno}: {e.msg}")
    data["_dir"] = str(path.resolve().parent)
    return data


def validate(data):
    """Return (errors, sensitive). Errors stop the build; sensitive hits need a decision."""
    errors = []
    kind = data.get("type")
    if kind not in REPORT_TYPES:
        return [f"نوع التقرير «{kind}» غير معروف. المتاح: {', '.join(REPORT_TYPES)}"], []
    for f in REPORT_TYPES[kind]["required"]:
        if not data.get(f):
            errors.append(f"حقل ناقص: {FIELD_NAMES[f]} ({f})")
    for h in data.get("highlights", []):
        if "value" not in h or "label" not in h:
            errors.append("كل رقم بارز (highlights) يحتاج value و label")
    for s, sec in enumerate(data.get("sections") or [], 1):
        if not sec.get("title"):
            errors.append(f"القسم رقم {s} بدون عنوان")
        for b, block in enumerate(sec.get("blocks") or [], 1):
            where = f"القسم «{sec.get('title', s)}»، العنصر {b}"
            t = block.get("type")
            if t not in BLOCKS:
                errors.append(f"{where}: نوع «{t}» غير معروف. المتاح: {', '.join(BLOCKS)}")
                continue
            if not block.get(BLOCKS[t]):
                errors.append(f"{where}: ({t}) يحتاج {BLOCKS[t]}")
                continue
            if t == "table":
                cols = block.get("columns") or []
                if not cols:
                    errors.append(f"{where}: الجدول بدون columns")
                for r, row in enumerate(block["rows"], 1):
                    if len(row) != len(cols):
                        errors.append(f"{where}: صف {r} فيه {len(row)} خانات والأعمدة {len(cols)}")
            elif t == "tasks" and any(not i.get("title") for i in block["items"]):
                errors.append(f"{where}: مهمة بدون title")
            elif t == "kpis":
                for i in block["items"]:
                    try:
                        kpi_score(i)
                    except DataError as e:
                        errors.append(f"{where}: {e}")
            elif t == "bars" and any(num(i.get("value")) is None or num(i["value"]) < 0 for i in block["items"]):
                errors.append(f"{where}: كل عمود يحتاج value رقمية موجبة")
            elif t == "images":
                for i in block["items"]:
                    if not resolve(data, i.get("path", "")).is_file():
                        errors.append(f"{where}: الصورة غير موجودة: {i.get('path')}")
        if not sec.get("blocks"):
            errors.append(f"القسم «{sec.get('title', s)}» بدون محتوى")
    clean = {k: v for k, v in data.items() if k != "_dir"}
    hits = [f"{name} في {where}" for where, text in _strings(clean)
            for name, rx in SENSITIVE.items() if rx.search(re.sub(r"(?<=\d)[ -](?=\d)", "", text.translate(
                str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789"))))]
    return errors, hits


def resolve(data, p):
    p = Path(p)
    return p if p.is_absolute() else Path(data["_dir"]) / p


def meta_rows(data):
    rows = [("الفترة", data.get("period")), ("القسم", data.get("department")),
            ("إعداد", data.get("prepared_by")), ("المدير المباشر", data.get("manager")),
            ("تاريخ التقرير", data.get("date"))]
    rows += [(m["label"], m["value"]) for m in data.get("meta", [])]
    return [(k, str(v)) for k, v in rows if v]


def type_label(data):
    return data.get("type_label") or REPORT_TYPES[data["type"]]["label"]


# ---------------------------------------------------------------- fonts
def has_fatimah():
    return (FATIMAH / "itfFatimahArabic-Regular.otf").is_file()


def fonts():
    """role -> (family, bold, file). Family names are the ones Word and PowerPoint list."""
    if has_fatimah():
        f = "itf Fatimah Arabic"
        return {
            "black": (f + " Black", False, FATIMAH / "itfFatimahArabic-Black.otf"),
            "medium": (f + " Med", False, FATIMAH / "itfFatimahArabic-Medium.otf"),
            "body": (f, False, FATIMAH / "itfFatimahArabic-Regular.otf"),
        }
    n = "Noto Naskh Arabic"
    return {
        "black": (n, True, OPEN / "NotoNaskhArabic-Bold.ttf"),
        "medium": (n, True, OPEN / "NotoNaskhArabic-Bold.ttf"),
        "body": (n, False, OPEN / "NotoNaskhArabic-Regular.ttf"),
    }


LATIN = "Montserrat"
_LATIN_RUN = re.compile(r"[•·°@]+|[A-Za-z][A-Za-z0-9@._/:+&'#-]*(?:[ ][A-Za-z][A-Za-z0-9@._/:+&'#-]*)*")


def split_script(text):
    """Split into (chunk, is_latin); the brand Arabic font has no Latin letters."""
    if has_fatimah():  # characters the brand font lacks
        text = text.translate({ord("«"): "“", ord("»"): "”", ord("…"): "...", ord("٫"): ".", ord("٬"): ","})
    out, pos = [], 0
    for m in _LATIN_RUN.finditer(text):
        if m.start() > pos:
            out.append((text[pos:m.start()], False))
        out.append((m.group(), True))
        pos = m.end()
    if pos < len(text):
        out.append((text[pos:], False))
    return out


@lru_cache(maxsize=64)
def _pil(path, size):
    from PIL import ImageFont
    return ImageFont.truetype(str(path), size)


def text_width(text, role, px):
    f = _pil(fonts()[role][2], 100)
    lat = _pil(OPEN / "Montserrat-Regular.ttf", 100)
    return sum((lat if is_lat else f).getlength(t) for t, is_lat in split_script(text)) * px / 100


def line_count(text, role, px, width):
    """Greedy word wrap, with 4% slack for renderer differences."""
    total = 0
    for para in str(text).split("\n"):
        lines, cur = 1, 0.0
        space = text_width(" ", role, px)
        for word in para.split():
            w = text_width(word, role, px) * 1.04
            if cur and cur + space + w > width:
                lines, cur = lines + 1, w
            else:
                cur += (space if cur else 0) + w
        total += lines
    return total


def font_env():
    """Environment that lets LibreOffice see the bundled fonts without installing them."""
    env = dict(os.environ)
    if os.name == "nt":
        return env
    d = Path(tempfile.mkdtemp(prefix="refaq-fonts-"))
    conf = d / "fonts.conf"
    dirs = "".join(f"<dir>{p}</dir>" for p in (FATIMAH, OPEN))
    conf.write_text(
        '<?xml version="1.0"?><!DOCTYPE fontconfig SYSTEM "fonts.dtd"><fontconfig>'
        f'<include ignore_missing="yes">/etc/fonts/fonts.conf</include>{dirs}'
        f"<cachedir>{d}/cache</cachedir></fontconfig>", encoding="utf-8")
    env["FONTCONFIG_FILE"] = str(conf)
    return env
