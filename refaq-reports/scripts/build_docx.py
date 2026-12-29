"""A4 report on the official letterhead (editable Word)."""
import io

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm, Pt
from PIL import Image, ImageDraw, ImageOps

import common as c

TEXT_W = 170  # mm


def _el(tag, **attrs):
    e = OxmlElement(tag)
    for k, v in attrs.items():
        e.set(qn("w:" + k), str(v))
    return e


def _set(parent, tag, **attrs):
    old = parent.find(qn(tag))
    if old is not None:
        parent.remove(old)
    e = _el(tag, **attrs)
    parent.append(e)
    return e


def style_run(run, role, size, color, latin):
    fam, bold, _ = c.fonts()[role]
    heavy = role != "body"
    rpr = run._r.get_or_add_rPr()
    rpr.append(_el("w:rFonts", ascii=c.LATIN, hAnsi=c.LATIN, cs=c.LATIN if latin else fam))
    if latin and heavy:
        rpr.append(_el("w:b"))
        rpr.append(_el("w:bCs"))
    elif bold:
        rpr.append(_el("w:bCs"))
    rpr.append(_el("w:color", val=color))
    # Montserrat looks larger than the Arabic face at the same size
    half = int(round(size * (0.86 if latin else 1) * 2))
    rpr.append(_el("w:sz", val=half))
    rpr.append(_el("w:szCs", val=half))
    if not latin:
        rpr.append(_el("w:rtl"))
        rpr.append(_el("w:lang", bidi="ar-SA"))


def write(p, text, role="body", size=12, color=c.PETROL):
    for i, line in enumerate(str(text).split("\n")):
        if i:
            p.add_run().add_break()
        for chunk, latin in c.split_script(line):
            style_run(p.add_run(chunk), role, size, color, latin)
    return p


def rtl(p, before=0, after=4, line=1.15, center=False, keep=False):
    ppr = p._p.get_or_add_pPr()
    pf = p.paragraph_format
    pf.space_before, pf.space_after, pf.line_spacing = Pt(before), Pt(after), line
    if keep:
        pf.keep_with_next = True
    if ppr.find(qn("w:bidi")) is None:
        b = _el("w:bidi")
        ppr.insert_element_before(b, "w:adjustRightInd", "w:snapToGrid", "w:spacing", "w:ind",
                                  "w:contextualSpacing", "w:jc", "w:rPr")
    if center:
        p.alignment = 1
    return p


def shade(cell, color):
    pr = cell._tc.get_or_add_tcPr()
    old = pr.find(qn("w:shd"))
    if old is not None:
        pr.remove(old)
    pr.insert_element_before(_el("w:shd", val="clear", color="auto", fill=color),
                             "w:noWrap", "w:tcMar", "w:textDirection", "w:tcFitText", "w:vAlign", "w:hideMark")


def tight(p):
    """Shrink the paragraph mark so a picture-only cell centres properly."""
    rpr = _el("w:rPr")
    rpr.append(_el("w:sz", val=2))
    rpr.append(_el("w:szCs", val=2))
    p._p.get_or_add_pPr().insert_element_before(rpr, "w:sectPr", "w:pPrChange")
    return p


def table(doc, rows, widths, borders=None):
    t = doc.add_table(rows=rows, cols=len(widths))
    t.autofit = False
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    pr = t._tbl.tblPr
    pr.insert_element_before(_el("w:bidiVisual"), "w:tblStyleRowBandSize", "w:tblStyleColBandSize",
                             "w:tblW", "w:jc", "w:tblBorders", "w:tblLayout", "w:tblCellMar", "w:tblLook")
    b = _el("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        on = borders and side in borders
        b.append(_el(f"w:{side}", val="single" if on else "nil", sz=4, space=0, color=borders[side] if on else "auto"))
    pr.insert_element_before(b, "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook")
    mar = _el("w:tblCellMar")
    for side, v in (("top", 70), ("left", 110), ("bottom", 70), ("right", 110)):
        mar.append(_el(f"w:{side}", w=v, type="dxa"))
    pr.insert_element_before(mar, "w:tblLook")
    for i, w in enumerate(widths):
        t.columns[i].width = Mm(w)
        for r in t.rows:
            r.cells[i].width = Mm(w)
            r.cells[i].vertical_alignment = 1
    for r in t.rows:
        r._tr.get_or_add_trPr().append(_el("w:cantSplit"))
    return t


def keep_rows(t):
    """Keep a short table on one page."""
    for r in t.rows[:-1]:
        for cell in r.cells:
            for p in cell.paragraphs:
                p.paragraph_format.keep_with_next = True


def gap(doc, pts=6):
    p = rtl(doc.add_paragraph(), 0, 0, 1)
    p.paragraph_format.line_spacing = Pt(pts)


def cell_text(cell, text, **kw):
    fmt = {k: kw.pop(k) for k in ("center", "after") if k in kw}
    p = rtl(cell.paragraphs[0], after=fmt.get("after", 0), line=1.05, center=fmt.get("center", False))
    write(p, text, **kw)
    return p


def bar_png(ratio, w=900, h=60):
    s = 2
    im = Image.new("RGB", (w * s, h * s), "white")
    d = ImageDraw.Draw(im)
    d.rounded_rectangle((0, 0, w * s - 1, h * s - 1), h * s // 2, fill="#CFE3DC")
    fill = int(w * s * max(0, min(1, ratio)))
    if fill > 0:
        fill = max(fill, h * s)  # RTL: grows from the right edge
        d.rounded_rectangle((w * s - fill, 0, w * s - 1, h * s - 1), h * s // 2, fill="#" + c.EMERALD)
    buf = io.BytesIO()
    im.resize((w, h), Image.LANCZOS).save(buf, "PNG")
    buf.seek(0)
    return buf


def alt(run, text):
    run._r.find(".//" + qn("wp:docPr")).set("descr", text)


def letterhead(section):
    hdr = section.header
    hdr.is_linked_to_previous = False
    run = hdr.paragraphs[0].add_run()
    run.add_picture(str(c.BRAND / "letterhead-a4.png"), width=Mm(210), height=Mm(297))
    inline = run._r.find(".//" + qn("wp:inline"))
    graphic = inline.find(qn("a:graphic"))
    anchor = parse_xml(
        f'<wp:anchor {nsdecls("wp", "a", "pic", "r")} distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        'relativeHeight="0" behindDoc="1" locked="1" layoutInCell="1" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>'
        '<wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{Mm(210)}" cy="{Mm(297)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>'
        '<wp:docPr id="900" name="Letterhead" descr="الورق الرسمي لجمعية رفاق"/><wp:cNvGraphicFramePr/></wp:anchor>')
    anchor.append(graphic)
    inline.getparent().replace(inline, anchor)


def page_number(section):
    section.footer.is_linked_to_previous = False
    p = rtl(section.footer.paragraphs[0], 0, 0, 1)
    p.alignment = 2  # logical end: the left side of a right-to-left page
    def field(code):
        for kind in ("begin", None, "end"):
            r = p.add_run()
            style_run(r, "body", 9, c.PETROL, False)
            if kind:
                r._r.append(_el("w:fldChar", fldCharType=kind))
            else:
                it = _el("w:instrText")
                it.text = f" {code} "
                r._r.append(it)
    write(p, "صفحة ", size=9)
    field("PAGE")
    write(p, " من ", size=9)
    field("NUMPAGES")


def heading(doc, text, level=1):
    p = doc.add_paragraph(style=f"Heading {level}")
    rtl(p, 14 if level == 1 else 8, 5, 1.05, keep=True)
    size = 17 if level == 1 else 13.5
    if level == 1:
        write(p, "• ", "black", size, c.EMERALD)
    write(p, text, "black" if level == 1 else "medium", size, c.PETROL if level == 1 else c.EMERALD)


# ------------------------------------------------------------ blocks
def b_paragraph(doc, b, data):
    write(rtl(doc.add_paragraph(), 0, 6, 1.3), b["text"])


def b_callout(doc, b, data):
    t = table(doc, 1, [TEXT_W])
    shade(t.cell(0, 0), c.LIGHT)
    cell_text(t.cell(0, 0), b["text"], role="medium", size=12.5)
    gap(doc, 8)


def b_bullets(doc, b, data):
    for item in b["items"]:
        p = rtl(doc.add_paragraph(style="List Bullet"), 0, 3, 1.25)
        p.paragraph_format.widow_control = True
        write(p, item)
    gap(doc, 4)


def grid(doc, columns, rows, widths, center=()):
    t = table(doc, len(rows) + 1, widths, {"bottom": "BFD8D0", "insideH": "BFD8D0"})
    for i, h in enumerate(columns):
        shade(t.cell(0, i), c.PETROL)
        cell_text(t.cell(0, i), h, role="medium", size=11.5, color=c.WHITE, center=i in center)
    t.rows[0]._tr.get_or_add_trPr().append(_el("w:tblHeader"))
    for r, row in enumerate(rows, 1):
        for i, v in enumerate(row):
            cell = t.cell(r, i)
            shade(cell, "F4F9F7" if r % 2 == 0 else c.WHITE)
            if callable(v):
                v(cell)
            else:
                cell_text(cell, "" if v is None else v, size=11, center=i in center)
    if len(rows) <= 8:
        keep_rows(t)
    gap(doc, 8)
    return t


def b_tasks(doc, b, data):
    items = b["items"]
    status = any(i.get("status") for i in items)
    details = any(i.get("details") for i in items)
    cols, widths = ["م", "المهمة"], [12, 0]
    if details:
        cols.append("التفاصيل"); widths.append(78 if status else 98)
    if status:
        cols.append("الحالة"); widths.append(28)
    widths[1] = TEXT_W - sum(widths)
    rows = []
    for n, i in enumerate(items, 1):
        row = [str(n), lambda cell, i=i: cell_text(cell, i["title"], role="medium", size=11)]
        if details:
            row.append(i.get("details", ""))
        if status:
            row.append(i.get("status", ""))
        rows.append(row)
    grid(doc, cols, rows, widths, center={0} | ({len(cols) - 1} if status else set()))


def col_weights(b):
    if b.get("widths"):
        w = b["widths"]
    else:
        n = len(b["columns"])
        w = [min(40, max(7, *(len(str(r[i] if r[i] is not None else "")) for r in b["rows"] + [b["columns"]])))
             for i in range(n)]
    return [x / sum(w) for x in w]


def numeric_cols(b):
    return {i for i in range(len(b["columns"]))
            if all(c.num(r[i]) is not None or r[i] in (None, "", "-") for r in b["rows"])}


def b_table(doc, b, data):
    grid(doc, b["columns"], b["rows"], [TEXT_W * w for w in col_weights(b)], center=numeric_cols(b))


def bar_cell(ratio, label):
    def draw(cell):
        run = tight(rtl(cell.paragraphs[0], 0, 0, 1, center=True)).add_run()
        run.add_picture(bar_png(ratio), width=Mm(40))
        alt(run, label)
    return draw


def b_kpis(doc, b, data):
    rows = []
    for i in b["items"]:
        s, unit = c.kpi_score(i), i.get("unit", "")
        val = lambda k: "—" if s is None and i.get(k) in (None, "") else c.fmt(i.get(k)) + (unit if c.num(i.get(k)) is not None else "")
        rows.append([lambda cell, i=i: cell_text(cell, i["name"], role="medium", size=11), val("target"), val("actual"),
                     c.pct(s), "" if s is None else bar_cell(s, f"{i['name']}: {c.pct(s)}")])
    grid(doc, ["المؤشر", "المستهدف", "المتحقق", "الأداء", ""], rows, [56, 24, 24, 20, 46], center={1, 2, 3})
    notes = [i for i in b["items"] if i.get("note")]
    for i in notes:
        p = rtl(doc.add_paragraph(), 0, 4, 1.25)
        write(p, i["name"] + ": ", "medium", 11, c.EMERALD)
        write(p, i["note"], size=11)
    if notes:
        gap(doc, 4)


def b_bars(doc, b, data):
    top = max(c.num(i["value"]) for i in b["items"]) or 1
    t = table(doc, len(b["items"]), [52, 92, 26])
    for r, i in enumerate(b["items"]):
        cell_text(t.cell(r, 0), i["label"], role="medium", size=11)
        run = tight(rtl(t.cell(r, 1).paragraphs[0], 0, 0, 1)).add_run()
        v = c.fmt(i["value"]) + b.get("unit", "")
        run.add_picture(bar_png(c.num(i["value"]) / top, 1800, 80), width=Mm(86))
        alt(run, f"{i['label']}: {v}")
        cell_text(t.cell(r, 2), v, role="black", size=12, color=c.EMERALD)
    keep_rows(t)
    gap(doc, 8)


def fitted(path, ratio):
    """Centre-crop to a common ratio so photo rows line up."""
    im = Image.open(path)
    im = ImageOps.exif_transpose(im).convert("RGB")
    w, h = im.size
    if w / h > ratio:
        nw = int(h * ratio); im = im.crop(((w - nw) // 2, 0, (w + nw) // 2, h))
    else:
        nh = int(w / ratio); im = im.crop((0, (h - nh) // 2, w, (h + nh) // 2))
    im.thumbnail((1600, 1600))
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=86)  # re-encoding also drops EXIF/GPS data
    buf.seek(0)
    return buf


def b_images(doc, b, data):
    items = b["items"]
    for k in range(0, len(items), 2):
        pair = items[k:k + 2]
        t = table(doc, 1, [TEXT_W / 2] * 2 if len(pair) == 2 else [TEXT_W])
        for i, it in enumerate(pair):
            cell = t.cell(0, i)
            run = rtl(cell.paragraphs[0], 0, 3, 1, center=True).add_run()
            run.add_picture(fitted(c.resolve(data, it["path"]), 1.5), width=Mm(80 if len(pair) == 2 else 110))
            alt(run, it.get("caption") or "صورة من التقرير")
            if it.get("caption"):
                write(rtl(cell.add_paragraph(), 0, 0, 1.1, center=True), it["caption"], size=10, color=c.PETROL_70)
    gap(doc, 6)


RENDER = {k[2:]: v for k, v in globals().items() if k.startswith("b_")}


def build(data, out):
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Mm(210), Mm(297)
    s.left_margin = s.right_margin = Mm(20)
    s.top_margin, s.bottom_margin = Mm(33), Mm(31)  # clear of the letterhead's logo and band
    s.header_distance, s.footer_distance = Mm(5), Mm(15.5)
    s._sectPr.insert_element_before(_el("w:bidi"), "w:rtlGutter", "w:docGrid", "w:printerSettings")
    letterhead(s)
    page_number(s)

    fam = c.fonts()["body"][0]
    for name in ("Normal", "Heading 1", "Heading 2", "Title", "List Bullet"):
        rpr = doc.styles[name].element.get_or_add_rPr()
        for tag in ("w:rFonts",):
            _set(rpr, tag, ascii=c.LATIN, hAnsi=c.LATIN, eastAsia=c.LATIN, cs=fam)
            rpr.insert(0, rpr.find(qn(tag)))
    # Emerald bullets
    num_part = doc.part.numbering_part.element
    num_id = doc.styles["List Bullet"].element.find(".//" + qn("w:numId")).get(qn("w:val"))
    abs_id = [n for n in num_part.findall(qn("w:num")) if n.get(qn("w:numId")) == num_id][0].find(qn("w:abstractNumId")).get(qn("w:val"))
    lvl = [a for a in num_part.findall(qn("w:abstractNum")) if a.get(qn("w:abstractNumId")) == abs_id][0].find(qn("w:lvl"))
    lr = lvl.find(qn("w:rPr"))
    if lr is None:
        lr = _el("w:rPr"); lvl.append(lr)
    lr.append(_el("w:color", val=c.EMERALD))

    if c.type_label(data) not in data["title"]:
        write(rtl(doc.add_paragraph(), 0, 2), c.type_label(data), "medium", 13, c.EMERALD)
    p = rtl(doc.add_paragraph(style="Title"), 0, 4, 1.0)
    ppr = p._p.pPr
    bdr = _el("w:pBdr")
    bdr.append(_el("w:bottom", val="nil"))
    ppr.insert_element_before(bdr, "w:shd", "w:tabs", "w:suppressAutoHyphens", "w:bidi", "w:spacing", "w:jc")
    write(p, data["title"], "black", 26)
    if data.get("subtitle"):
        write(rtl(doc.add_paragraph(), 0, 6), data["subtitle"], "medium", 14, c.EMERALD)

    rows = c.meta_rows(data)
    n = (len(rows) + 1) // 2
    t = table(doc, n, [26, 59, 26, 59], {"insideH": "FFFFFF"})
    for i in range(n * 2):
        r, off = i // 2, (i % 2) * 2
        shade(t.cell(r, off), c.LIGHT); shade(t.cell(r, off + 1), c.LIGHT)
        if i < len(rows):
            cell_text(t.cell(r, off), rows[i][0], size=11, color=c.EMERALD, role="medium")
            cell_text(t.cell(r, off + 1), rows[i][1], size=11)
    if len(rows) % 2:
        t.cell(n - 1, 1).merge(t.cell(n - 1, 3))
        for extra in t.cell(n - 1, 1).paragraphs[1:]:
            extra._p.getparent().remove(extra._p)
    gap(doc, 10)

    hl = data.get("highlights", [])
    for k in range(0, len(hl), 4):
        row = hl[k:k + 4]
        t = table(doc, 1, [TEXT_W / len(row)] * len(row), {"insideV": "FFFFFF"})
        for i, h in enumerate(row):
            cell = t.cell(0, i)
            shade(cell, c.PETROL if i == 0 and k == 0 else c.EMERALD)
            cell_text(cell, str(h["value"]), role="black", size=24, color=c.WHITE, center=True)
            write(rtl(cell.add_paragraph(), 0, 2, 1.05, center=True), h["label"], "medium", 11, c.WHITE)
        gap(doc, 6)

    if data.get("summary"):
        heading(doc, data.get("summary_title", "الملخص"))
        for para in str(data["summary"]).split("\n"):
            if para.strip():
                b_paragraph(doc, {"text": para.strip()}, data)
    for sec in data["sections"]:
        heading(doc, sec["title"])
        for b in sec["blocks"]:
            if b.get("title"):
                heading(doc, b["title"], 2)
            RENDER[b["type"]](doc, b, data)

    ap = data.get("approvals", [])
    if ap:
        gap(doc, 10)
        t = table(doc, 3, [TEXT_W / len(ap)] * len(ap))
        for i, a in enumerate(ap):
            cell_text(t.cell(0, i), a["role"], role="medium", size=11.5, color=c.EMERALD, center=True)
            cell_text(t.cell(1, i), a.get("name", ""), role="medium", size=12, center=True)
            cell_text(t.cell(2, i), "التوقيع: ....................", size=11, center=True)
        keep_rows(t)

    zoom = doc.settings.element.find(qn("w:zoom"))
    if zoom is not None:
        zoom.set(qn("w:percent"), "100")
    cp = doc.core_properties
    cp.title, cp.author, cp.language = data["title"], data.get("prepared_by") or "جمعية رفاق", "ar-SA"
    cp.subject, cp.comments = c.type_label(data), ""
    doc.save(out)
