"""Native, editable PowerPoint slides for a thesis proposal or defence. Canvas 1920 x 1080 px; 1 px = 0.5 pt, so size=28 means 14 pt.
Text, tables, diagrams (figure_kit) are native objects that can be edited and moved in PowerPoint or WPS; only data plots and photos are pictures."""
import math, os, re
from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE as M
from pptx.oxml.ns import qn
from theme import *
FONT_CN, FONT_EN = "微软雅黑", "Times New Roman"  # every run carries both
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
UNIT = [6350.0]  # EMU per px; edit_kit changes it for files with another slide size
E = lambda v: int(round(v * UNIT[0]))
TAG = dict(r=RED, n=MAIN, w=WHITE, o=ORANGE, g=GRAY, u=ACCENT)
def runs(s):
    """split inline tags: <b> <i> <sub> <sup> and colours <r>key red <n>main <u>accent <o>orange <g>gray <w>white"""
    o, st = [], []
    for t in re.split(r"(</?(?:b|i|r|n|w|o|g|u|sub|sup)>)", s):
        if re.fullmatch(r"<\w+>", t): st.append(t[1:-1])
        elif re.fullmatch(r"</\w+>", t): st.remove(t[2:-1])
        elif t: o.append((t, tuple(st)))
    return o
def width(t, size, bold=False):
    """estimated width in px of the longest line"""
    return max((1.06 if bold or "<b>" in l else 1) * sum(1.0 if ord(c) > 0x2E7F or c in "“”‘’…" else .7 if c.isupper() or c in "%—mw" else .27 if c in " .,:;il|'" else .5 for c in re.sub(r"<[^>]+>", "", l)) for l in t.split("\n")) * size
class Slide:
    """One slide = a list of drawing operations. Later operations sit on top, so draw a white card first and its figure after it."""
    def __init__(s, id=""): s.id, s.ops, s.notes = id, [], ""
    def _(s, k, **a): s.ops.append((k, a)); return s
    def box(s, x, y, w, h, t=None, size=28, fill=None, line=None, lw=2, color=INK, bold=False, al="left", va="center", pad=(10, 18), lh=1.38, gap=0, r=0, grad=None, bul=False, shadow=False, dash=False, tag="p", wrap=True):
        return s._("box", x=x, y=y, w=w, h=h, t=[t] if isinstance(t, str) else (t or []), size=size, fill=fill, line=line, lw=lw, color=color, bold=bold, al=al, va=va, pad=pad, lh=lh, gap=gap, r=r, grad=grad, bul=bul, shadow=shadow, dash=dash, tag=tag, wrap=wrap)
    def shp(s, kind, x, y, w, h, fill=MAIN, t="", size=30, color=WHITE, bold=True, lh=1.25):
        """kind: tag, chev, tri, lr, right, left, down, dot"""
        return s._("shp", kind=kind, x=x, y=y, w=w, h=h, fill=fill, t=t, size=size, color=color, bold=bold, lh=lh)
    def con(s, x1, y1, x2, y2, color=GRAY, w=4, head="end", dash=False): return s._("con", x1=x1, y1=y1, x2=x2, y2=y2, color=color, w=w, head=head, dash=dash)
    def img(s, x, y, w, h, name, alt, line=None, crop=False):
        """a picture is shrunk to fit the box and never cut. crop=True fills the box and cuts the edges: for photos only"""
        return s._("img", x=x, y=y, w=w, h=h, name=name, alt=alt, line=line, crop=crop)
    def lab(s, x, y, t, size=26, al="center", color=INK, bold=False, lh=1.25):
        """a free label whose centre (or left / right end) is at x, y"""
        w = math.ceil(width(t, size, bold) + 10); h = round((t.count("\n") + 1) * size * lh + 4)
        return s.box(round(x - (w / 2 if al == "center" else w if al == "right" else 0)), round(y - h / 2), w, h, t, size=size, al=al, color=color, bold=bold, pad=(0, 0), lh=lh, wrap=False)
    def tab(s, x, y, cols, rows, hs, size=27, al=None, hl=None, first=True, hsize=None):
        """cols: widths, hs: row heights, hl: index of the highlighted row (our method)"""
        assert len(rows) == len(hs) and all(len(r) == len(cols) for r in rows), "table: rows, hs and cols do not match"
        return s._("tab", x=x, y=y, cols=cols, rows=rows, hs=hs, size=size, al=al or ["center"] * len(cols), hl=hl, first=first, hsize=hsize or size + 1)
    # ---- page parts
    def head(s, no, title, en):
        s.box(58, 30, 46, 46, fill=MAIN).box(90, 58, 26, 26, fill="@mark").box(140, 14, 1080, 88, ("%s %s" % (no, title)).strip(), size=58, color=MAIN, bold=True, pad=(0, 0), tag="h2")
        return s.box(1220, 38, 642, 54, "<i>%s</i>" % en, size=30, color=GRAY, al="right", pad=(0, 0)).box(0, 110, 220, 7, fill=MAIN).box(238, 110, 1682, 7, fill=RULE)
    def band(s, tag, t, y=134): return s.box(58, y, 1804, 76, fill=LIGHT, line=LINE, grad=("@band0", "@band1")).shp("tag", 58, y, 240, 76, MAIN, tag, 36).box(318, y, 1530, 76, t, size=35, bold=True, pad=(0, 0))
    def card(s, x, y, w, h, c=None): s.box(x, y, w, h, fill=WHITE, line=LINE, shadow=True); return s.cap(x, y + h - 40, w, c) if c else s
    def cap(s, x, y, w, t):
        if width(t, 24) > w * .97: print("[图题] “%s…”一行放不下，缩短它，细节写到底部来源行" % t[:16])
        return s.box(x, y, w, 34, t, size=24, color=CAPTION, al="center", pad=(0, 0), lh=1.2)
    def foot(s, t, src=None):
        s.box(58, 954, 1804, 64, t, size=33, bold=True, color=MAIN, al="center", fill=LIGHT, grad=("@foot0", "@foot1"), pad=(0, 20))
        return s.box(58, 1026, 1690, 36, src, size=24, color=GRAY, pad=(0, 0), lh=1.2) if src else s
    def panel(s, x, y, w, h, title, hh=50, fill=WHITE, hf=MAIN, size=28): return s.box(x, y, w, h, fill=fill, line=LINE, shadow=True).box(x, y, w, hh, title, size=size, bold=True, color=WHITE, fill=hf, al="center", pad=(0, 12))
    def bullets(s, x, y, w, h, title, items, size=28, gap=14, hf=MAIN):
        """panel with a coloured header and 2-4 short bullets"""
        return s.panel(x, y, w, h, title, hf=hf).box(x, y + 52, w, h - 54, items, size=size, gap=gap, bul=True, pad=(6, 22), lh=1.36)
    def big(s, x, y, w, h, value, unit="", note="", color=MAIN, size=110):
        """one number that deserves the space: large value, unit under it, small note at the bottom. Use it in a card or panel instead of a chart with one bar"""
        n = h * .16 if note else 0; k = h * .2 if unit else 0; size = min(size, (h - n - k) / 1.15, w * .92 / max(width(value, 1), .5)); s.box(x, y, w, h - n - k, value, size=round(size), bold=True, color=color, al="center", pad=(0, 0), lh=1.1)
        if unit: s.box(x, y + h - n - k, w, k, unit, size=30, al="center", pad=(0, 6), lh=1.2)
        return s.box(x, y + h - n, w, n, note, size=25, color=GRAY, al="center", pad=(0, 8), lh=1.2) if note else s
KIND = {"tag": M.PENTAGON, "chev": M.CHEVRON, "tri": M.FLOWCHART_MERGE, "lr": M.LEFT_RIGHT_ARROW, "right": M.RIGHT_ARROW, "left": M.LEFT_ARROW, "down": M.DOWN_ARROW, "dot": M.OVAL}
def X(s): return etree.fromstring('<r xmlns:a="%s">%s</r>' % (A, s))[0]
def rgb(c): return '<a:srgbClr val="%s"/>' % hx(c)[1:]
class Pptx:
    """P = Pptx("img"); P.add(slide, page_number or 0); P.save("out.pptx"). For a deck that already exists use edit_kit."""
    def __init__(z, imgdir="img", deck=None):
        z.dir = imgdir
        if deck: z.p = deck; return
        z.p = Presentation(); z.p.slide_width, z.p.slide_height = E(1920), E(1080); z.lay = {}
        for l in list(z.p.slide_layouts):
            if l.name not in ("Title Only", "Blank"): z.p.slide_layouts.remove(l)
        for l in z.p.slide_layouts:
            for ph in list(l.placeholders):
                if ph.placeholder_format.type is None or ph.placeholder_format.idx in (10, 11, 12): ph._element.getparent().remove(ph._element)
            z.lay[l.name] = l
    def style(z):
        """theme fonts and colours, so that shapes added later by hand match; page background"""
        th = [r.target_part for r in z.p.slide_masters[0].part.rels.values() if r.reltype.endswith("/theme")][0]; b = th.blob.decode("utf8")
        b = re.sub(r'(<a:latin typeface=")[^"]*', r"\g<1>" + FONT_EN, b); b = re.sub(r'(<a:ea typeface=")[^"]*', r"\g<1>" + FONT_CN, b)
        for k, c in dict(dk2=MAIN, lt2=LIGHT, accent1=MAIN, accent2="@p2", accent3="@p3", accent4="@key", accent5=ACCENT, accent6=GRAY).items(): b = re.sub(r"<a:%s>.*?</a:%s>" % (k, k), "<a:%s>%s</a:%s>" % (k, rgb(c), k), b, flags=re.S)
        th._blob = b.encode("utf8"); gs = "".join('<a:gs pos="%d000">%s</a:gs>' % (p, rgb("@bg%d" % i)) for i, p in enumerate((0, 30, 52, 78, 100)))
        for l in z.p.slide_layouts:
            c = l._element.find(qn("p:cSld")); old = c.find(qn("p:bg"))
            if old is not None: c.remove(old)
            c.insert(0, etree.fromstring('<p:bg xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="%s"><p:bgPr><a:gradFill rotWithShape="1"><a:gsLst>%s</a:gsLst><a:lin ang="2400000" scaled="0"/></a:gradFill><a:effectLst/></p:bgPr></p:bg>' % (A, gs)))
    def save(z, path): z.style(); z.p.save(path); print("saved", path)
    # ---- low level
    def paint(z, sh, a):
        st = sh._element.find(qn("p:style"))
        if st is not None: sh._element.remove(st)
        pr = sh._element.spPr
        for t in ("a:solidFill", "a:gradFill", "a:noFill", "a:ln", "a:effectLst"):
            for e in pr.findall(qn(t)): pr.remove(e)
        g, f, l = a.get("grad"), a.get("fill"), a.get("line")
        pr.append(X('<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0">%s</a:gs><a:gs pos="100000">%s</a:gs></a:gsLst><a:lin ang="0" scaled="0"/></a:gradFill>' % (rgb(g[0]), rgb(g[1]))) if g else X("<a:solidFill>%s</a:solidFill>" % rgb(f)) if f else X("<a:noFill/>"))
        pr.append(X('<a:ln w="%d"><a:solidFill>%s</a:solidFill>%s<a:miter lim="800000"/>%s</a:ln>' % (E(a.get("lw", 2)), rgb(l), '<a:prstDash val="dash"/>' if a.get("dash") else "", '<a:tailEnd type="triangle" w="lg" len="lg"/>' if a.get("arrow") else "")) if l else X("<a:ln><a:noFill/></a:ln>"))
        if a.get("shadow"): pr.append(X('<a:effectLst><a:outerShdw blurRad="101600" dist="31750" dir="5400000" rotWithShape="0"><a:srgbClr val="%s"><a:alpha val="16000"/></a:srgbClr></a:outerShdw></a:effectLst>' % hx(MAIN)[1:]))
    def para(z, p, t, size, color, bold, al, lh, after=0, bul=False):
        pp = p._p.get_or_add_pPr(); pp.set("algn", dict(left="l", center="ctr", right="r")[al]); k = UNIT[0] / 6350
        if bul: pp.set("marL", str(E(34))); pp.set("indent", str(-E(34)))
        for tag, v in (("a:lnSpc", size * lh / 2), ("a:spcBef", 0), ("a:spcAft", after / 2)): e = etree.SubElement(pp, qn(tag)); etree.SubElement(e, qn("a:spcPts")).set("val", str(int(round(v * 100 * k))))
        if bul: [pp.append(X(q)) for q in ("<a:buClr>%s</a:buClr>" % rgb(MAIN), '<a:buSzPct val="70000"/>', '<a:buFont typeface="Arial"/>', '<a:buChar char="■"/>')]
        else: etree.SubElement(pp, qn("a:buNone"))
        for tx, st in runs(t):
            for i, q in enumerate(tx.split("\n")):
                if i: p.add_line_break()
                if not q: continue
                r = p.add_run(); r.text = q; R = r._r.get_or_add_rPr(); zh = any("\u3000" <= ch <= "\u9fff" or "\uff00" <= ch <= "\uffef" for ch in tx)
                R.set("lang", "zh-CN" if zh else "en-US"); R.set("altLang", "en-US" if zh else "zh-CN"); R.set("sz", str(int(round(size * 50 * k)))); R.set("b", "1" if bold or "b" in st else "0")
                if "i" in st: R.set("i", "1")
                if "sub" in st: R.set("baseline", "-25000")
                if "sup" in st: R.set("baseline", "30000")
                R.append(X("<a:solidFill>%s</a:solidFill>" % rgb(next((TAG[c] for c in reversed(st) if c in TAG), color))))
                for tg, n in (("a:latin", FONT_EN), ("a:ea", FONT_CN), ("a:cs", FONT_EN)): etree.SubElement(R, qn(tg)).set("typeface", n)
    def text(z, sh, a, T_):
        tf = sh.text_frame; tf.word_wrap = a.get("wrap", True); b = tf._txBody.find(qn("a:bodyPr")); py, px = a.get("pad", (0, 0))
        for k, v in (("lIns", px), ("rIns", px), ("tIns", py), ("bIns", py)): b.set(k, str(E(v)))
        b.set("anchor", dict(center="ctr", top="t", bottom="b")[a.get("va", "center")])
        for i, t in enumerate(T_): z.para(tf.paragraphs[0] if i == 0 else tf.add_paragraph(), t, a["size"], a["color"], a["bold"], a.get("al", "center"), a["lh"], a.get("gap", 0) if i < len(T_) - 1 or a.get("bul") else 0, a.get("bul", False))
    # ---- drawing
    def add(z, s, page=0):
        c = any(a.get("tag") == "h2" for k, a in s.ops if k == "box"); sl = z.p.slides.add_slide(z.lay["Title Only" if c else "Blank"]); z.draw(sl.shapes, s.ops)
        if page:
            tb = sl.shapes.add_textbox(E(1762), E(1026), E(100), E(36)); z.text(tb, dict(size=24, color=GRAY, bold=False, al="right", lh=1.2), ["#"]); r = tb.text_frame.paragraphs[0].runs[0]._r
            f = etree.Element(qn("a:fld")); f.set("id", "{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}"); f.set("type", "slidenum"); r.getparent().replace(r, f); [f.append(q) for q in list(r)]; f.find(qn("a:t")).text = str(page)
        if s.notes: sl.notes_slide.notes_text_frame.text = s.notes
        return sl
    def draw(z, S, ops):
        """S: slide.shapes or group.shapes"""
        for k, a in ops: getattr(z, "_" + k)(S, a)
    def _group(z, S, a): g = S.add_group_shape(); g.name = a["name"]; g._element.nvGrpSpPr.cNvPr.set("descr", a.get("alt") or a["name"]); z.draw(g.shapes, a["ops"])
    def _box(z, S, a):
        R = [E(a[q]) for q in "xywh"]; title = getattr(S, "title", None) if a["tag"] == "h2" else None
        if title is not None and not title.has_text_frame: title = None
        if title is not None and not title.text_frame.text: title.left, title.top, title.width, title.height = R; S._spTree.append(title._element); return z.text(title, a, a["t"])
        if not (a["fill"] or a["line"] or a["grad"]): sh = S.add_textbox(*R)
        else:
            sh = S.add_shape(M.ROUNDED_RECTANGLE if a["r"] else M.RECTANGLE, *R); z.paint(sh, a)
            if a["r"]: sh.adjustments[0] = min(.5, a["r"] / min(a["w"], a["h"]))
        if a["t"]: z.text(sh, a, a["t"])
    def _shp(z, S, a):
        sh = S.add_shape(KIND[a["kind"]], *(E(a[q]) for q in "xywh")); z.paint(sh, a)
        if a["kind"] in ("tag", "chev"): sh.adjustments[0] = (.14 if a["kind"] == "tag" else .08) * a["w"] / min(a["w"], a["h"])
        if a["t"]: z.text(sh, a, [a["t"]])
    def _con(z, S, a):
        l = S.add_connector(MSO_CONNECTOR.STRAIGHT, *(E(a[q]) for q in ("x1", "y1", "x2", "y2"))); st = l._element.find(qn("p:style"))
        if st is not None: l._element.remove(st)
        end = lambda n: '<a:%s type="triangle" w="%s" len="%s"/>' % ((n,) + (("lg",) * 2 if a["w"] < 3 else ("med",) * 2))
        l._element.spPr.append(X('<a:ln w="%d"><a:solidFill>%s</a:solidFill>%s%s%s</a:ln>' % (E(a["w"]), rgb(a["color"]), '<a:prstDash val="dash"/>' if a["dash"] else "", end("headEnd") if a["head"] == "both" else "", end("tailEnd") if a["head"] != "none" else "")))
    def _poly(z, S, a):
        P = [(E(x), E(y)) for x, y in a["P"]]; b = S.build_freeform(P[0][0], P[0][1], scale=1.0); b.add_line_segments(P[1:], close=a["close"]); sh = b.convert_to_shape(); z.paint(sh, a)
        if a.get("t"): z.text(sh, a, a["t"])
    def _img(z, S, a):
        from PIL import Image
        f = os.path.join(z.dir, a["name"])
        with Image.open(f) as im: ra = im.width / im.height
        x, y, w, h = (a[q] for q in "xywh"); rb = w / h; cut = 0
        if not a["crop"]:
            if ra > rb: y, h = y + (h - w / ra) / 2, w / ra
            else: x, w = x + (w - h * ra) / 2, h * ra
        pic = S.add_picture(f, E(x), E(y), E(w), E(h)); pic._element.nvPicPr.cNvPr.set("descr", a["alt"])
        if a["crop"]:
            cut = 1 - min(ra, rb) / max(ra, rb)
            if ra > rb: pic.crop_left = pic.crop_right = cut / 2
            else: pic.crop_top = pic.crop_bottom = cut / 2
            if cut > .35: print("[图片] %s 会被裁掉 %d%%，换个框的比例" % (a["name"], cut * 100))
        elif min(w / a["w"], h / a["h"]) < .85: print("[图片] %s 的比例和框差得多，只用了 %d%% 的面积" % (a["name"], w * h / a["w"] / a["h"] * 100))
        if a["line"]: pic._element.spPr.append(X('<a:ln w="%d"><a:solidFill>%s</a:solidFill></a:ln>' % (E(3), rgb(a["line"]))))
    def _tab(z, S, a):
        R = a["rows"]; g = S.add_table(len(R), len(a["cols"]), E(a["x"]), E(a["y"]), E(sum(a["cols"])), E(sum(a["hs"]))); t = g.table; tp = t._tbl.tblPr
        for q in list(tp): tp.remove(q)
        for q in list(tp.attrib): del tp.attrib[q]
        for j, w in enumerate(a["cols"]): t.columns[j].width = E(w)
        for i, r in enumerate(R):
            t.rows[i].height = E(a["hs"][i])
            for j, v in enumerate(r):
                ce = t.cell(i, j); h = i == 0; bg = MAIN if h else HL if i == a["hl"] else (LIGHT if j == 0 and a["first"] else WHITE if i % 2 else PALE)
                ce.text_frame.word_wrap = True; z.para(ce.text_frame.paragraphs[0], v, a["hsize"] if h else a["size"], WHITE if h else INK, h or (j == 0 and a["first"]) or i == a["hl"], "center" if h else a["al"][j], 1.3)
                tc = ce._tc.get_or_add_tcPr(); [tc.remove(q) for q in list(tc)]
                for q, n in (("marL", 14), ("marR", 14), ("marT", 4), ("marB", 4)): tc.set(q, str(E(n)))
                tc.set("anchor", "ctr"); [tc.append(X('<a:%s w="6350"><a:solidFill>%s</a:solidFill></a:%s>' % (q, rgb(LINE), q))) for q in ("lnL", "lnR", "lnT", "lnB")]; tc.append(X("<a:solidFill>%s</a:solidFill>" % rgb(bg)))
