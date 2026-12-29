"""16:9 (1920x1080) report on the approved cover (editable PowerPoint)."""
import re

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

import common as c
from build_docx import col_weights, fitted, numeric_cols

PX = 9525
L, R = 60, 1860          # content edges
TOP, BOTTOM = 190, 935   # content band
W = R - L


def px(v):
    return Emu(int(v * PX))


def rgb(h):
    return RGBColor.from_string(h)


class Deck:
    def __init__(self, data):
        self.data = data
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = px(1920), px(1080)
        self.layout = self.prs.slide_layouts[5]  # Title Only
        self.blank = self.prs.slide_layouts[6]
        self.y, self.title, self.slide, self.pages = 0, None, None, 0

    # -------------------------------------------------------- primitives
    def runs(self, p, text, role, size, color):
        """size in px."""
        fam, bold, _ = c.fonts()[role]
        for chunk, latin in c.split_script(str(text)):
            r = p.add_run()
            r.text = chunk
            f = r.font
            f.size = Pt(round(size * 0.75 * (0.86 if latin else 1), 1))
            f.color.rgb = rgb(color)
            f.bold = (role != "body") if latin else bold
            rpr = r._r.get_or_add_rPr()
            rpr.set("lang", "en-US" if latin else "ar-SA")
            for tag, face in (("a:latin", c.LATIN), ("a:cs", c.LATIN if latin else fam)):
                e = etree.SubElement(rpr, qn(tag))
                e.set("typeface", face)

    def fill_text(self, tf, text, role, size, color, align="r", line=1.0):
        for i, para in enumerate(str(text).split("\n")):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            ppr = p._p.get_or_add_pPr()
            ppr.set("rtl", "1")
            p.alignment = {"r": PP_ALIGN.RIGHT, "c": PP_ALIGN.CENTER, "l": PP_ALIGN.LEFT}[align]
            p.line_spacing = line
            self.runs(p, para, role, size, color)

    def text(self, x, y, w, h, text, role="body", size=30, color=c.PETROL, align="r", anchor="t", line=1.0, slide=None):
        tb = (slide or self.slide).shapes.add_textbox(px(x), px(y), px(w), px(h))
        self.frame(tb.text_frame, anchor)
        self.fill_text(tb.text_frame, text, role, size, color, align, line)
        return tb

    @staticmethod
    def frame(tf, anchor="t", pad=0):
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = px(pad)
        tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]

    def box(self, x, y, w, h, color, radius=0, slide=None):
        shape = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
        s = (slide or self.slide).shapes.add_shape(shape, px(x), px(y), px(w), px(h))
        if radius:
            s.adjustments[0] = min(0.5, radius / min(w, h))
        s.fill.solid()
        s.fill.fore_color.rgb = rgb(color)
        s.line.fill.background()
        s.shadow.inherit = False
        ref = s._element.find(".//" + qn("a:effectRef"))
        if ref is not None:
            ref.set("idx", "0")  # some viewers draw the theme shadow otherwise
        return s

    def pic(self, path, x, y, w, h, alt, slide=None):
        p = (slide or self.slide).shapes.add_picture(path, px(x), px(y), px(w), px(h))
        p._element.nvPicPr.cNvPr.set("descr", alt)
        return p

    def bar(self, x, y, w, h, ratio):
        self.box(x, y, w, h, "CFE3DC", h / 2)
        if ratio > 0:
            fw = max(h, w * ratio)
            self.box(x + w - fw, y, fw, h, c.EMERALD, h / 2)

    def height(self, text, role, size, width, line=1.0):
        return c.line_count(text, role, size, width) * size * 1.5 * line

    # -------------------------------------------------------- slides
    def set_title(self, slide, text, x, y, w, h, role, size, color, anchor):
        t = slide.shapes.title
        t.left, t.top, t.width, t.height = px(x), px(y), px(w), px(h)
        self.frame(t.text_frame, anchor)
        self.fill_text(t.text_frame, text, role, size, color)

    def new(self, title=None):
        self.title = title or self.title
        s = self.slide = self.prs.slides.add_slide(self.layout)
        self.pages += 1
        size = 46
        while c.text_width(self.title, "black", size) > 1500 and size > 28:
            size -= 2
        tw = min(1560, c.text_width(self.title, "black", size) * 1.06 + 10)
        self.box(R - 18, 82, 18, 18, c.EMERALD, 9)
        self.set_title(s, self.title, R - 42 - tw, 48, tw, 86, "black", size, c.PETROL, "m")
        self.box(L, 90, max(60, R - 42 - tw - 34 - L), 2, "8FB5AE")
        # Footer, as on the guide's own pages: page and period left, logo bottom right
        self.pic(str(c.BRAND / "logo-emerald.png"), R - 150, 962, 150, 95, "شعار جمعية رفاق")
        self.text(L, 1002, 900, 40, f"{self.pages + 1}  |  {self.data['period']}", "medium", 24, c.PETROL_70, "l", "m")
        self.y = TOP

    def need(self, h):
        if self.y + h > BOTTOM and self.y > TOP:
            self.new()

    def cover(self):
        d = self.data
        s = self.prs.slides.add_slide(self.layout)
        self.pic(str(c.BRAND / "cover-16x9.png"), 0, 0, 1920, 1080, "غلاف التقرير بهوية جمعية رفاق", s)
        s.shapes._spTree.remove(pic := s.shapes[-1]._element)
        s.shapes._spTree.insert(2, pic)
        size = 78
        while c.line_count(d["title"], "black", size, 860) > 2 and size > 44:
            size -= 4
        th = min(290, self.height(d["title"], "black", size, 860))
        self.set_title(s, d["title"], 904, 548 - th, 860, th, "black", size, c.WHITE, "b")
        if c.type_label(d) not in d["title"]:
            self.text(904, 548 - th - 54, 860, 50, c.type_label(d), "medium", 34, "BFE3D7", "r", "b", slide=s)
        bar = " | ".join(x for x in (d.get("department"), d["period"]) if x)
        size = 32
        while c.text_width(bar, "medium", size) > 560 and size > 20:
            size -= 2
        self.text(1192, 572, 572, 58, bar, "medium", size, c.WHITE, "r", "m", slide=s)

    def closing(self):
        s = self.prs.slides.add_slide(self.blank)
        bg = self.box(0, 0, 1920, 1080, c.PETROL, slide=s)
        bg.fill.gradient()
        bg.fill.gradient_angle = 0
        for stop, col in zip(bg.fill.gradient_stops, (c.EMERALD, c.PETROL)):
            stop.color.rgb = rgb(col)
        lin = bg._element.spPr.find(".//" + qn("a:lin"))
        lin.set("ang", str((360 - 35) * 60000))  # guide p.13: 35 degrees, light at lower left
        self.pic(str(c.BRAND / "logo-light.png"), 775, 405, 370, 235, "شعار جمعية رفاق", s)
        self.text(460, 950, 1000, 50, "الجمعية الخيرية لرعاية الأيتام بمنطقة حائل (رفاق)", "medium", 26, c.LIGHT, "c", "m", slide=s)

    def inline_title(self, text):
        self.y += 26
        self.box(R - 16, self.y + 26, 16, 16, c.EMERALD, 8)
        self.text(L, self.y, W - 38, 68, text, "black", 42, c.PETROL, anchor="m")
        self.y += 78

    def section(self, sec):
        for b in sec["blocks"]:
            if b.get("title"):
                self.need(180)
                self.subtitle(b["title"])
            getattr(self, "b_" + b["type"])(b)

    # -------------------------------------------------------- blocks
    def subtitle(self, text):
        self.text(L, self.y, W, 50, text, "medium", 34, c.EMERALD, anchor="m")
        self.y += 62

    def b_paragraph(self, b):
        for para in [p for p in str(b["text"]).split("\n") if p.strip()]:
            h = self.height(para, "body", 32, W, 1.1)
            self.need(h)
            self.text(L, self.y, W, h, para, size=32, line=1.1)
            self.y += h + 16

    def b_callout(self, b):
        h = self.height(b["text"], "medium", 32, W - 80, 1.1) + 48
        self.need(h)
        s = self.box(L, self.y, W, h, c.LIGHT, 18)
        self.frame(s.text_frame, "m", 0)
        s.text_frame.margin_left = s.text_frame.margin_right = px(40)
        self.fill_text(s.text_frame, b["text"], "medium", 32, c.PETROL, line=1.1)
        self.y += h + 26

    def b_bullets(self, b):
        for item in b["items"]:
            h = self.height(item, "body", 31, W - 44, 1.05)
            self.need(h)
            self.box(R - 14, self.y + 19, 12, 12, c.EMERALD, 6)
            self.text(L, self.y, W - 44, h, item, size=31, line=1.05)
            self.y += h + 12
        self.y += 12

    def b_tasks(self, b):
        items, gap = b["items"], 28
        cw = (W - gap) / 2
        inner = cw - 130
        def measure(i):
            tw = inner - (170 if i.get("status") else 0)
            return (self.height(i["title"], "medium", 31, tw),
                    self.height(i["details"], "body", 26, inner, 1.05) + 6 if i.get("details") else 0)
        for k in range(0, len(items), 2):
            pair = items[k:k + 2]
            ms = [measure(i) for i in pair]
            h = max(sum(m) for m in ms) + 44
            self.need(h)
            for j, (i, m) in enumerate(zip(pair, ms)):
                x = R - cw - j * (cw + gap)
                self.box(x, self.y, cw, h, c.LIGHT, 18)
                o = self.box(x + cw - 84, self.y + 22, 56, 56, c.PETROL, 28)
                self.frame(o.text_frame, "m")
                self.fill_text(o.text_frame, str(k + j + 1), "medium", 28, c.WHITE, "c")
                tw = inner - (170 if i.get("status") else 0)
                self.text(x + cw - 104 - tw, self.y + 24, tw, m[0], i["title"], "medium", 31)
                if i.get("status"):
                    p = self.box(x + 24, self.y + 26, 160, 44, c.EMERALD, 22)
                    self.frame(p.text_frame, "m")
                    self.fill_text(p.text_frame, i["status"], "medium", 23, c.WHITE, "c")
                if m[1]:
                    self.text(x + cw - 104 - inner, self.y + 24 + m[0], inner, m[1], i["details"], size=26, line=1.05)
            self.y += h + 22
        self.y += 6

    def b_table(self, b):
        cols, rows = b["columns"], [["" if v is None else str(v) for v in r] for r in b["rows"]]
        ws, center = [W * w for w in col_weights(b)], numeric_cols(b)
        # Columns are stored last-to-first: viewers disagree about the table rtl flag
        n = len(cols)
        cols, rows, ws, center = cols[::-1], [r[::-1] for r in rows], ws[::-1], {n - 1 - i for i in center}
        size, pad = 26, 16
        hh = max(self.height(h, "medium", size, w - 2 * pad) for h, w in zip(cols, ws)) + 24
        hs = [max(self.height(v, "body", size, w - 2 * pad) for v, w in zip(r, ws)) + 22 for r in rows]
        start = 0
        while start < len(rows):
            self.need(hh + hs[start])
            end, used = start, hh
            while end < len(rows) and self.y + used + hs[end] <= BOTTOM:
                used += hs[end]
                end += 1
            end = max(end, start + 1)
            chunk = rows[start:end]
            gf = self.slide.shapes.add_table(len(chunk) + 1, len(cols), px(L), px(self.y), px(W), px(used))
            t = gf.table
            pr = t._tbl.tblPr
            pr.set("bandRow", "0")
            sid = pr.find(qn("a:tableStyleId"))
            if sid is not None:
                sid.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # no style, no grid
            for i, w in enumerate(ws):
                t.columns[i].width = px(w)
            for r, vals in enumerate([cols] + chunk):
                t.rows[r].height = px(hh if r == 0 else hs[start + r - 1])
                for i, v in enumerate(vals):
                    cell = t.cell(r, i)
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = rgb(c.PETROL if r == 0 else (c.LIGHT if r % 2 == 0 else c.WHITE))
                    cell.margin_left = cell.margin_right = px(pad)
                    cell.margin_top = cell.margin_bottom = px(6)
                    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                    self.fill_text(cell.text_frame, v, "medium" if r == 0 else "body", size,
                                   c.WHITE if r == 0 else c.PETROL, "c" if i in center else "r")
            self.y += used + 26
            start = end
            if start < len(rows):
                self.new()

    def b_kpis(self, b):
        cx = {"name": (R - 24 - 690, 690), "target": (900, 200), "actual": (690, 200), "pct": (500, 170), "bar": (L + 24, 390)}
        def head():
            self.box(L, self.y, W, 58, c.PETROL, 14)
            for k, h in (("name", "المؤشر"), ("target", "المستهدف"), ("actual", "المتحقق"), ("pct", "الأداء")):
                self.text(cx[k][0], self.y, cx[k][1], 58, h, "medium", 26, c.WHITE, "r" if k == "name" else "c", "m")
            self.y += 66
        first = True
        for i in b["items"]:
            s, unit = c.kpi_score(i), i.get("unit", "")
            nh = self.height(i["name"], "medium", 28, 690)
            note = self.height(i["note"], "body", 24, W - 60, 1.05) if i.get("note") else 0
            h = nh + note + 26 + (6 if note else 0)
            before = self.pages
            self.need(h + (66 if first else 0))
            if first or self.pages != before:
                head()
                first = False
            self.box(L, self.y, W, h, c.LIGHT, 14)
            row = nh + 20
            self.text(*cx["name"][:1], self.y + 4, cx["name"][1], row, i["name"], "medium", 28, anchor="m")
            for k in ("target", "actual"):
                v = "—" if s is None and i.get(k) in (None, "") else c.fmt(i.get(k)) + (unit if c.num(i.get(k)) is not None else "")
                self.text(cx[k][0], self.y + 4, cx[k][1], row, v, "body", 28, align="c", anchor="m")
            self.text(cx["pct"][0], self.y + 4, cx["pct"][1], row, c.pct(s), "black", 30, c.EMERALD, "c", "m")
            if s is not None:
                self.bar(cx["bar"][0], self.y + 4 + row / 2 - 10, cx["bar"][1], 20, s)
            if note:
                self.text(L + 24, self.y + nh + 24, W - 48, note, i["note"], size=24, color=c.PETROL_70, line=1.05)
            self.y += h + 10
        self.y += 16

    def b_bars(self, b):
        top = max(c.num(i["value"]) for i in b["items"]) or 1
        for i in b["items"]:
            h = max(58, self.height(i["label"], "medium", 28, 480))
            self.need(h)
            self.text(R - 480, self.y, 480, h, i["label"], "medium", 28, anchor="m")
            self.bar(L + 230, self.y + h / 2 - 14, W - 480 - 30 - 230, 28, c.num(i["value"]) / top)
            self.text(L, self.y, 205, h, c.fmt(i["value"]) + b.get("unit", ""), "black", 32, c.EMERALD, "l", "m")
            self.y += h + 10
        self.y += 16

    def b_images(self, b):
        items = b["items"]
        n = 2 if len(items) in (1, 2, 4) else 3
        iw = (W - 30 * (n - 1)) / n
        for k in range(0, len(items), n):
            row = items[k:k + n]
            cap = max((self.height(i["caption"], "body", 24, iw) for i in row if i.get("caption")), default=0)
            ih = iw / 1.5
            if self.y + ih + cap + 20 > BOTTOM and self.y > TOP:
                self.new()
            ih = min(ih, BOTTOM - self.y - cap - 20)
            for j, i in enumerate(row):
                x = R - iw - j * (iw + 30)
                self.pic(fitted(c.resolve(self.data, i["path"]), iw / ih), x, self.y, iw, ih, i.get("caption") or "صورة من التقرير")
                if i.get("caption"):
                    self.text(x, self.y + ih + 10, iw, cap, i["caption"], size=24, color=c.PETROL_70, align="c")
            self.y += ih + cap + 34

    def highlights(self, hl):
        for k in range(0, len(hl), 4):
            row = hl[k:k + 4]
            w = (W - 24 * (len(row) - 1)) / len(row)
            lh = max(self.height(h["label"], "medium", 28, w - 40) for h in row)
            h = 118 + lh
            self.need(h)
            for j, it in enumerate(row):
                x = R - w - j * (w + 24)
                self.box(x, self.y, w, h, c.PETROL if k == 0 and j == 0 else c.EMERALD, 18)
                self.text(x + 20, self.y + 12, w - 40, 88, str(it["value"]), "black", 62, c.WHITE, "c", "m")
                self.text(x + 20, self.y + 102, w - 40, lh, it["label"], "medium", 28, c.WHITE, "c")
            self.y += h + 24

    def meta(self):
        rows = c.meta_rows(self.data)
        n = min(len(rows), 3)
        w = (W - 20 * (n - 1)) / n
        for k in range(0, len(rows), n):
            part = rows[k:k + n]
            vh = max(self.height(v, "medium", 28, w - 44) for _, v in part)
            h = 50 + vh + 14
            self.need(h)
            for j, (label, v) in enumerate(part):
                x = R - w - j * (w + 20)
                self.box(x, self.y, w, h, c.LIGHT, 16)
                self.text(x + 22, self.y + 10, w - 44, 38, label, "medium", 23, c.EMERALD)
                self.text(x + 22, self.y + 46, w - 44, vh, v, "medium", 28)
            self.y += h + 18
        self.y += 10

    def approvals(self, ap):
        if self.y + 100 + 230 <= BOTTOM:
            self.inline_title("الاعتماد")
        else:
            self.new("الاعتماد")
        w = (W - 24 * (len(ap) - 1)) / len(ap)
        for j, a in enumerate(ap):
            x = R - w - j * (w + 24)
            self.box(x, self.y, w, 230, c.LIGHT, 18)
            self.text(x + 20, self.y + 22, w - 40, 44, a["role"], "medium", 28, c.EMERALD, "c")
            self.text(x + 20, self.y + 72, w - 40, 50, a.get("name", ""), "medium", 32, c.PETROL, "c")
            self.text(x + 20, self.y + 152, w - 40, 44, "التوقيع: ....................", "body", 26, c.PETROL, "c")


def brand_theme(prs):
    """Put the brand colours and fonts in the theme so later edits stay on brand."""
    fam = c.fonts()
    for rel in prs.slide_master.part.rels.values():
        if rel.reltype.endswith("/theme"):
            x = rel.target_part.blob.decode("utf-8")
            for tag, col in {"dk2": c.PETROL, "lt2": c.LIGHT, "accent1": c.EMERALD, "accent2": c.PETROL, "accent3": "8FB5AE",
                             "accent4": c.PETROL_70, "accent5": "BFE3D7", "accent6": "CFE3DC", "hlink": c.EMERALD, "folHlink": c.PETROL}.items():
                x = re.sub(rf"<a:{tag}>.*?</a:{tag}>", f'<a:{tag}><a:srgbClr val="{col}"/></a:{tag}>', x, flags=re.S)
            for tag, role in (("majorFont", "black"), ("minorFont", "body")):
                x = re.sub(rf"(<a:{tag}>\s*)<a:latin [^>]*/>(.*?)<a:cs [^>]*/>",
                           rf'\1<a:latin typeface="{c.LATIN}"/>\2<a:cs typeface="{fam[role][0]}"/>', x, flags=re.S)
            rel.target_part._blob = x.encode("utf-8")


def build(data, out):
    d = Deck(data)
    brand_theme(d.prs)
    d.cover()
    d.new(data.get("summary_title", "ملخص التقرير"))
    d.meta()
    if data.get("highlights"):
        d.highlights(data["highlights"])
    if data.get("summary"):
        d.b_paragraph({"text": data["summary"]})
    d.title = None  # sections start on a fresh slide after the summary
    for sec in data["sections"]:
        probe = Deck(data)
        probe.new(sec["title"])
        probe.section(sec)
        short = probe.pages == 1 and d.title and d.y + 100 + (probe.y - TOP) <= BOTTOM
        if short:  # share the slide with the previous short section
            d.inline_title(sec["title"])
        else:
            d.new(sec["title"])
        d.section(sec)
    if data.get("approvals"):
        d.approvals(data["approvals"])
    d.closing()
    cp = d.prs.core_properties
    cp.title, cp.author, cp.language = data["title"], data.get("prepared_by") or "جمعية رفاق", "ar-SA"
    d.prs.save(out)
