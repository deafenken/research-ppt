"""Native, editable PowerPoint slides for a thesis proposal or defence. Canvas 1920 x 1080 px; 1 px = 6350 EMU, so size=28 means 14 pt.
Text, tables and the labels inside diagrams stay editable; diagram line work and data plots are pictures."""
import os, re, math, shutil, subprocess
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.enum.shapes import MSO_SHAPE as M, MSO_CONNECTOR
from pptx.oxml.ns import qn
from lxml import etree
NAVY, BLUE, MID, LIGHT, LINE, RED, ORANGE, OT, INK, GRAY, WHITE, PALE = "#0A1C9A", "#1F5FE0", "#5F93F2", "#DCE8FB", "#86A9E6", "#C00000", "#C65300", "#FCE8D6", "#14182B", "#4C566B", "#FFFFFF", "#F1F5FD"
COL = dict(r=RED, n=NAVY, w=WHITE, o=ORANGE, g=GRAY, u=BLUE); E = lambda v: int(round(v * 6350)); A = "http://schemas.openxmlformats.org/drawingml/2006/main"
FONT_CN, FONT_EN = "微软雅黑", "Times New Roman"  # every run carries both
def runs(s):
    """split inline tags: <b> <i> <sub> <sup> and colours <r>red <n>navy <u>blue <o>orange <g>gray <w>white"""
    o, st = [], []
    for t in re.split(r"(</?(?:b|i|r|n|w|o|g|u|sub|sup)>)", s):
        if re.fullmatch(r"<\w+>", t): st.append(t[1:-1])
        elif re.fullmatch(r"</\w+>", t): st.remove(t[2:-1])
        elif t: o.append((t, tuple(st)))
    return o
class Slide:
    """One slide = a list of drawing operations. Later operations sit on top, so draw a white card first and its figure after it."""
    def __init__(s, id, bg="light"): s.id, s.bg, s.ops, s.notes, s.title = id, bg, [], "", ""
    def _(s, k, **a): s.ops.append((k, a)); return s
    def box(s, x, y, w, h, t=None, size=28, fill=None, line=None, lw=2, color=INK, bold=False, al="left", va="center", pad=(10, 18), lh=1.38, gap=0, r=0, grad=None, bul=False, shadow=False, dash=False, tag="p"):
        return s._("box", x=x, y=y, w=w, h=h, t=[t] if isinstance(t, str) else (t or []), size=size, fill=fill, line=line, lw=lw, color=color, bold=bold, al=al, va=va, pad=pad, lh=lh, gap=gap, r=r, grad=grad, bul=bul, shadow=shadow, dash=dash, tag=tag)
    def shp(s, kind, x, y, w, h, fill=NAVY, t="", size=30, color=WHITE, bold=True, lh=1.25): return s._("shp", kind=kind, x=x, y=y, w=w, h=h, fill=fill, t=t, size=size, color=color, bold=bold, lh=lh)
    def con(s, x1, y1, x2, y2, color=GRAY, w=4, head="end", dash=False): return s._("con", x1=x1, y1=y1, x2=x2, y2=y2, color=color, w=w, head=head, dash=dash)
    def img(s, x, y, w, h, name, alt, line=None): return s._("img", x=x, y=y, w=w, h=h, name=name, alt=alt, line=line)
    def art(s, a, b=None): return s._("art", a=a, b=b)
    def lab(s, x, y, t, size=26, al="center", color=INK, bold=False, w=None, lh=1.3):
        L = [re.sub(r"<[^>]+>", "", q) for q in t.split("\n")]; n = max(sum(1.04 if ord(c) > 0x2E7F or c in "“”‘’…" else .74 if c.isupper() or c in "%—" else .53 for c in q) for q in L) * size * (1.06 if bold or "<b>" in t else 1); w = w or math.ceil(n + 14); h = round(len(L) * size * lh + 4)
        return s.box(round(x - (w / 2 if al == "center" else w if al == "right" else 0)), round(y - h / 2), w, h, t, size=size, al=al, color=color, bold=bold, pad=(0, 0), lh=lh)
    def tab(s, x, y, cols, rows, hs, size=26, al=None, hl=None, first=True, hsize=None): return s._("tab", x=x, y=y, cols=cols, rows=rows, hs=hs, size=size, al=al or ["center"] * len(cols), hl=hl, first=first, hsize=hsize or size + 2)
    # ---- composed parts, after the reference deck
    def head(s, no, title, en):
        s.title = f"{no} {title}".strip(); s.box(58, 30, 46, 46, fill=NAVY).box(90, 58, 26, 26, fill="#9DB8F2").box(140, 14, 1080, 88, f"{no} {title}".strip(), size=58, color=NAVY, bold=True, pad=(0, 0), tag="h2")
        return s.box(1220, 38, 642, 54, f"<i>{en}</i>", size=30, color=GRAY, al="right", pad=(0, 0)).box(0, 110, 220, 7, fill=NAVY).box(238, 110, 1682, 7, fill="#A7AFBD")
    def band(s, tag, t, y=134): return s.box(58, y, 1804, 76, fill=LIGHT, line=LINE, grad=("#CBD9FA", "#EEF4FE")).shp("tag", 58, y, 240, 76, NAVY, tag, 36).box(318, y, 1530, 76, t, size=35, bold=True, pad=(0, 0))
    def card(s, x, y, w, h, c=None):
        s.box(x, y, w, h, fill=WHITE, line=LINE, shadow=True); return s.cap(x, y + h - 40, w, c) if c else s
    def cap(s, x, y, w, t): return s.box(x, y, w, 34, t, size=23, color="#2B3448", al="center", pad=(0, 0), lh=1.2)
    def foot(s, t, src=None, n=0):
        s.box(58, 954, 1804, 64, t, size=33, bold=True, color=NAVY, al="center", fill=LIGHT, grad=("#C3D3F8", "#E9F1FE"), pad=(0, 20))
        if src: s.box(58, 1026, 1690, 36, src, size=24, color=GRAY, pad=(0, 0), lh=1.2)
        return s
    def panel(s, x, y, w, h, title, hh=50, fill=WHITE, hf=NAVY, size=28): return s.box(x, y, w, h, fill=fill, line=LINE, shadow=True).box(x, y, w, hh, title, size=size, bold=True, color=WHITE, fill=hf, al="center", pad=(0, 12))
    def bullets(s, x, y, w, h, title, items, size=28, gap=14, hf=NAVY):
        """panel with a coloured header and 2-4 short bullets"""
        return s.panel(x, y, w, h, title, hf=hf).box(x, y + 52, w, h - 54, items, size=size, gap=gap, bul=True, pad=(6, 22), lh=1.36)
DASH = '<a:prstDash val="dash"/>'
def svg2png(base, width):
    if shutil.which("rsvg-convert"): subprocess.run(["rsvg-convert", "-w", str(width), base + ".svg", "-o", base + ".png"], check=True)
    else:
        try: import cairosvg
        except ImportError: raise SystemExit("need rsvg-convert (librsvg) or the cairosvg package to turn diagrams into pictures")
        cairosvg.svg2png(url=base + ".svg", write_to=base + ".png", output_width=width)
class Pptx:
    """Pptx(image_folder, figure_folder); add(slide, page_number or 0); p.save(path)"""
    def __init__(z, imgdir, fig):
        z.fig = fig
        z.p = Presentation(); z.p.slide_width, z.p.slide_height = E(1920), E(1080); z.dir = imgdir; z.lay = {}
        th = [r.target_part for r in z.p.slide_masters[0].part.rels.values() if r.reltype.endswith("/theme")][0]; b = th.blob.decode("utf8")
        b = re.sub(r'(<a:latin typeface=")[^"]*', r"\g<1>" + FONT_EN, b); b = re.sub(r'(<a:ea typeface=")[^"]*', r"\g<1>" + FONT_CN, b); th._blob = b.encode("utf8")
        for l in list(z.p.slide_layouts):
            if l.name not in ("Title Only", "Blank"): z.p.slide_layouts.remove(l)
        for l in z.p.slide_layouts:
            for ph in list(l.placeholders):
                if ph.placeholder_format.type is None or ph.placeholder_format.idx in (10, 11, 12): ph._element.getparent().remove(ph._element)
            z.bg(l._element); z.lay[l.name] = l
    def bg(z, el):
        c = el.find(qn("p:cSld")); old = c.find(qn("p:bg"))
        if old is not None: c.remove(old)
        gs = "".join(f'<a:gs pos="{p}000"><a:srgbClr val="{h}"/></a:gs>' for p, h in ((0, "CFE0F8"), (30, "EAF4FD"), (52, "F7FBFF"), (78, "DEE8FB"), (100, "C9D9F6")))
        c.insert(0, etree.fromstring(f'<p:bg xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="{A}"><p:bgPr><a:gradFill rotWithShape="1"><a:gsLst>{gs}</a:gsLst><a:lin ang="2400000" scaled="0"/></a:gradFill><a:effectLst/></p:bgPr></p:bg>'))
    def paint(z, sh, a):
        st = sh._element.find(qn("p:style"))
        if st is not None: sh._element.remove(st)
        pr = sh._element.spPr
        for t in ("a:solidFill", "a:gradFill", "a:noFill", "a:ln", "a:effectLst"):
            for e in pr.findall(qn(t)): pr.remove(e)
        x = lambda s: etree.fromstring(f'<r xmlns:a="{A}">{s}</r>')[0]
        g, f, l = a.get("grad"), a.get("fill"), a.get("line")
        pr.append(x(f'<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="{g[0][1:]}"/></a:gs><a:gs pos="100000"><a:srgbClr val="{g[1][1:]}"/></a:gs></a:gsLst><a:lin ang="0" scaled="0"/></a:gradFill>') if g else x(f'<a:solidFill><a:srgbClr val="{f[1:]}"/></a:solidFill>') if f else x("<a:noFill/>"))
        pr.append(x(f'<a:ln w="{E(a.get("lw", 2))}"><a:solidFill><a:srgbClr val="{l[1:]}"/></a:solidFill>{DASH if a.get("dash") else ""}</a:ln>') if l else x("<a:ln><a:noFill/></a:ln>"))
        if a.get("shadow"): pr.append(x('<a:effectLst><a:outerShdw blurRad="101600" dist="31750" dir="5400000" rotWithShape="0"><a:srgbClr val="0A1C9A"><a:alpha val="16000"/></a:srgbClr></a:outerShdw></a:effectLst>'))
    def para(z, p, t, size, color, bold, al, lh, after=0, bul=False):
        pp = p._p.get_or_add_pPr(); pp.set("algn", dict(left="l", center="ctr", right="r")[al])
        if bul: pp.set("marL", str(E(34))); pp.set("indent", str(-E(34)))
        for tag, v in (("a:lnSpc", size * lh / 2), ("a:spcBef", 0), ("a:spcAft", after / 2)): e = etree.SubElement(pp, qn(tag)); etree.SubElement(e, qn("a:spcPts")).set("val", str(int(round(v * 100))))
        if bul:
            c = etree.SubElement(pp, qn("a:buClr")); etree.SubElement(c, qn("a:srgbClr")).set("val", NAVY[1:]); etree.SubElement(pp, qn("a:buSzPct")).set("val", "70000"); f = etree.SubElement(pp, qn("a:buFont")); f.set("typeface", "Arial"); etree.SubElement(pp, qn("a:buChar")).set("char", "■")
        else: etree.SubElement(pp, qn("a:buNone"))
        for tx, st in runs(t):
            for i, q in enumerate(tx.split("\n")):
                if i: p.add_line_break()
                if not q: continue
                r = p.add_run(); r.text = q; R = r._r.get_or_add_rPr(); zh = any("\u3000" <= ch <= "\u9fff" or "\uff00" <= ch <= "\uffef" for ch in tx); R.set("lang", "zh-CN" if zh else "en-US"); R.set("altLang", "en-US" if zh else "zh-CN"); R.set("sz", str(int(size * 50))); R.set("b", "1" if bold or "b" in st else "0")
                if "i" in st: R.set("i", "1")
                if "sub" in st: R.set("baseline", "-25000")
                if "sup" in st: R.set("baseline", "30000")
                c = next((COL[k] for k in reversed(st) if k in COL), color); f = etree.SubElement(R, qn("a:solidFill")); etree.SubElement(f, qn("a:srgbClr")).set("val", c[1:])
                for tg, n in (("a:latin", FONT_EN), ("a:ea", FONT_CN), ("a:cs", FONT_EN)): etree.SubElement(R, qn(tg)).set("typeface", n)
    def text(z, sh, a, T):
        tf = sh.text_frame; tf.word_wrap = True; b = tf._txBody.find(qn("a:bodyPr")); py, px = a.get("pad", (0, 0))
        for k, v in (("lIns", px), ("rIns", px), ("tIns", py), ("bIns", py)): b.set(k, str(E(v)))
        b.set("anchor", dict(center="ctr", top="t", bottom="b")[a.get("va", "center")])
        for i, t in enumerate(T): z.para(tf.paragraphs[0] if i == 0 else tf.add_paragraph(), t, a["size"], a["color"], a["bold"], a.get("al", "center"), a["lh"], a.get("gap", 0) if i < len(T) - 1 or a.get("bul") else 0, a.get("bul", False))
    def add(z, s, page):
        c = any(a.get("tag") == "h2" for k, a in s.ops if k == "box"); sl = z.p.slides.add_slide(z.lay["Title Only" if c else "Blank"]); S = sl.shapes
        for k, a in s.ops:
            if k == "box":
                if a["tag"] == "h2": sh = S.title; sh.left, sh.top, sh.width, sh.height = (E(a[q]) for q in "xywh"); S._spTree.append(sh._element); z.text(sh, a, a["t"]); continue
                if not (a["fill"] or a["line"] or a["grad"]): sh = S.add_textbox(*(E(a[q]) for q in "xywh"))
                else:
                    sh = S.add_shape(M.ROUNDED_RECTANGLE if a["r"] else M.RECTANGLE, *(E(a[q]) for q in "xywh")); z.paint(sh, a)
                    if a["r"]: sh.adjustments[0] = min(.5, a["r"] / min(a["w"], a["h"]))
                if a["t"]: z.text(sh, a, a["t"])
            elif k == "shp":
                kd = {"tag": M.PENTAGON, "chev": M.CHEVRON, "chev0": M.PENTAGON, "tri": M.FLOWCHART_MERGE, "lr": M.LEFT_RIGHT_ARROW, "right": M.RIGHT_ARROW, "left": M.LEFT_ARROW, "down": M.DOWN_ARROW, "dot": M.OVAL}[a["kind"]]
                sh = S.add_shape(kd, *(E(a[q]) for q in "xywh")); z.paint(sh, a)
                if a["kind"] in ("tag", "chev", "chev0"): sh.adjustments[0] = (.14 if a["kind"] == "tag" else .08) * a["w"] / min(a["w"], a["h"])
                if a["t"]: z.text(sh, a, [a["t"]])
            elif k == "con":
                l = S.add_connector(MSO_CONNECTOR.STRAIGHT, *(E(a[q]) for q in ("x1", "y1", "x2", "y2"))); st = l._element.find(qn("p:style"))
                if st is not None: l._element.remove(st)
                pr = l._element.spPr; ln = etree.SubElement(pr, qn("a:ln")); ln.set("w", str(E(a["w"]))); f = etree.SubElement(ln, qn("a:solidFill")); etree.SubElement(f, qn("a:srgbClr")).set("val", a["color"][1:])
                if a["dash"]: etree.SubElement(ln, qn("a:prstDash")).set("val", "dash")
                if a["head"] == "both": etree.SubElement(ln, qn("a:headEnd")).set("type", "triangle")
                if a["head"] != "none": etree.SubElement(ln, qn("a:tailEnd")).set("type", "triangle")
            elif k == "img":
                from PIL import Image
                f = os.path.join(z.dir, a["name"]); w, h = Image.open(f).size; pic = S.add_picture(f, *(E(a[q]) for q in "xywh")); ra, rb = w / h, a["w"] / a["h"]
                if ra > rb: pic.crop_left = pic.crop_right = (1 - rb / ra) / 2
                else: pic.crop_top = pic.crop_bottom = (1 - ra / rb) / 2
                pic._element.nvPicPr.cNvPr.set("descr", a["alt"])
                if a["line"]: pic.line.color.rgb = __import__("pptx.dml.color", fromlist=["x"]).RGBColor.from_string(a["line"][1:]); pic.line.width = E(3)
            elif k == "art":
                q = a["a"]; z.n = getattr(z, "n", 0) + 1; os.makedirs(z.fig, exist_ok=True); b = f"{z.fig}/{s.id}_{z.n}"; open(b + ".svg", "w").write(q.svg()); svg2png(b, int((a.get("b") or (0, 0, q.w))[2] * 2.4))
                pic = S.add_picture(b + ".png", *(E(v) for v in (a.get("b") or (q.x, q.y, q.w, q.h)))); pic._element.nvPicPr.cNvPr.set("descr", q.aria)
            elif k == "tab":
                R = a["rows"]; g = S.add_table(len(R), len(a["cols"]), E(a["x"]), E(a["y"]), E(sum(a["cols"])), E(sum(a["hs"]))); t = g.table; tp = t._tbl.tblPr
                for q in list(tp): tp.remove(q)
                for q in list(tp.attrib): del tp.attrib[q]
                for j, w in enumerate(a["cols"]): t.columns[j].width = E(w)
                for i, r in enumerate(R):
                    t.rows[i].height = E(a["hs"][i])
                    for j, v in enumerate(r):
                        ce = t.cell(i, j); h = i == 0; bg = NAVY if h else "#CFE0FD" if i == a["hl"] else (LIGHT if j == 0 and a["first"] else WHITE if i % 2 else PALE)
                        ce.text_frame.word_wrap = True; z.para(ce.text_frame.paragraphs[0], v, a["hsize"] if h else a["size"], WHITE if h else INK, h or (j == 0 and a["first"]) or i == a["hl"], "center" if h else a["al"][j], 1.36)
                        tc = ce._tc.get_or_add_tcPr(); [tc.remove(q) for q in list(tc)]
                        for q, n in (("marL", 14), ("marR", 14), ("marT", 6), ("marB", 6)): tc.set(q, str(E(n)))
                        tc.set("anchor", "ctr")
                        for q in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"): ln = etree.SubElement(tc, qn(q)); ln.set("w", "6350"); f = etree.SubElement(ln, qn("a:solidFill")); etree.SubElement(f, qn("a:srgbClr")).set("val", LINE[1:])
                        f = etree.SubElement(tc, qn("a:solidFill")); etree.SubElement(f, qn("a:srgbClr")).set("val", bg[1:])
        if page:
            tb = S.add_textbox(E(1762), E(1026), E(100), E(36)); z.text(tb, dict(size=24, color=GRAY, bold=False, al="right", lh=1.2, pad=(0, 0)), ["#"]); r = tb.text_frame.paragraphs[0].runs[0]._r; f = etree.Element(qn("a:fld")); f.set("id", "{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}"); f.set("type", "slidenum"); r.getparent().replace(r, f); f.append(r.find(qn("a:rPr"))); q = etree.SubElement(f, qn("a:t")); q.text = str(page)
        if s.notes: sl.notes_slide.notes_text_frame.text = s.notes
