"""python3 check_deck.py deck.pptx     -> per page: counts, and layout problems worth looking at
Finds: text larger than its box, tables that grow over what is below them, objects on top of text, overlapping boxes, objects off the page, cut plots, small text, last lines of one or two characters, open [placeholders], wrong fonts.
Sizes are estimates, so look at the preview before you change something; and a clean result does not replace looking at every page. Numbers and titles: check_consistency.py."""
import re, sys
from pptx import Presentation
from pptx.oxml.ns import qn
CN = re.compile(r"[\u4e00-\u9fff]"); PH = re.compile(r"\[[^\[\]\n]{1,24}\]")
def wide(t):
    """width in units of the font size; a small gap is added where Chinese meets Latin text"""
    return .18 * len(re.findall(r"[\u4e00-\u9fff](?=[A-Za-z0-9])|[A-Za-z0-9%](?=[\u4e00-\u9fff])", t)) + sum(1.0 if ord(c) > 0x2E7F or c in "“”…" else .68 if c.isupper() or c in "%mwMW" else .27 if c in " .,:;il|'·" else .47 for c in t)
def walk(shapes, m=(1, 0, 1, 0), g=""):
    """every single object with its position on the page, groups opened"""
    for sh in shapes:
        x, y, w, h = [v or 0 for v in (sh.left, sh.top, sh.width, sh.height)]; X = (m[0] * x + m[1], m[2] * y + m[3], m[0] * w, m[2] * h)
        if sh.shape_type == 6:
            c = sh._element.grpSpPr.find(qn("a:xfrm")); o, e = c.find(qn("a:chOff")), c.find(qn("a:chExt")); ow, oh = int(e.get("cx")) or 1, int(e.get("cy")) or 1; kx, ky = w / ow, h / oh
            for q in walk(sh.shapes, (m[0] * kx, m[1] + m[0] * (x - int(o.get("x")) * kx), m[2] * ky, m[3] + m[2] * (y - int(o.get("y")) * ky)), g or str(sh.shape_id)): yield q
        else: yield sh, X, g
def orphan(tf, W):
    """paragraph whose last line probably holds one or two characters only"""
    for p in tf.paragraphs:
        s = [r.font.size.pt for r in p.runs if r.font.size]; e = p._p.find(qn("a:pPr")); w = W - (int(e.get("marL", 0)) / 12700 if e is not None else 0)
        for l in p.text.replace("\x0b", "\n").split("\n") if s and w > 0 else ():
            n = wide(l) * max(s); k = int(n // w)
            if CN.search(l) and 1 <= k <= 3 and 0 < n - k * w * .985 < 2.3 * max(s): return l.strip()
def frame(tf, W, dflt=None):
    """(estimated width, height, known) of a text frame in pt; W: width for wrapping, None = no wrapping"""
    w = h = 0; known = True
    for p in tf.paragraphs:
        s = [r.font.size.pt for r in p.runs if r.font.size]; known &= bool(s) or not p.text.strip(); pt = max(s or [dflt or 14]); e = p._p.find(qn("a:pPr")); ls = e.find(qn("a:lnSpc")) if e is not None else None; sp = e.find(qn("a:spcAft")) if e is not None else None; k = pt * 1.2
        if ls is not None: v = int(ls[0].get("val")); k = v / 100 if ls[0].tag == qn("a:spcPts") else pt * 1.2 * v / 100000
        ind = int(e.get("marL", 0)) / 12700 if e is not None else 0
        for l in p.text.replace("\x0b", "\n").split("\n"): n = wide(l) * pt; w = max(w, min(n, W - ind) + ind if W else n); h += max(1, -(-n // max(W - ind, 1)) if W and n > (W - ind) * .99 else 1) * k
        if sp is not None and sp[0].tag == qn("a:spcPts"): h += int(sp[0].get("val")) / 100
    return w, h, known
def hit(a, b): return min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0]), min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
def inside(a, b, e=4): return a[0] >= b[0] - e and a[1] >= b[1] - e and a[0] + a[2] <= b[0] + b[2] + e and a[1] + a[3] <= b[1] + b[3] + e
def solid(sh):
    p = sh._element.find(qn("p:spPr"))
    if p is None: return False
    if p.find(qn("a:noFill")) is not None: return False
    if any(p.find(qn(t)) is not None for t in ("a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill")): return True
    s = sh._element.find(qn("p:style")); return s is not None and s.find(qn("a:fillRef")) is not None and s.find(qn("a:fillRef")).get("idx") != "0"
def check(path):
    prs = Presentation(path); u = prs.slide_width / 1920; H = prs.slide_height / u; total = []; fonts = {}; nbad = 0
    for i, s in enumerate(prs.slides, 1):
        T, It, msg, pic, tab, cha, small, tiny = "", [], [], 0, 0, 0, 0, 0
        for z, (sh, X, g) in enumerate(walk(s.shapes)):
            r = tuple(v / u for v in X); it = dict(r=r, z=z, g=g, t="", tr=None, solid=False, kind=""); F = []
            if sh.shape_type == 13 or sh._element.tag == qn("p:pic"):
                pic += 1; it["kind"] = "图片"; it["solid"] = True; cut = max(abs(sh.crop_left) + abs(sh.crop_right), abs(sh.crop_top) + abs(sh.crop_bottom))
                try: png = sh.image.ext == "png"
                except Exception: png = False
                if cut > (.02 if png else .4): msg.append("图片“%s”被裁掉 %d%%" % ((sh._element.nvPicPr.cNvPr.get("descr") or sh.name)[:14], cut * 100))
            elif getattr(sh, "has_chart", False) and sh.has_chart: cha += 1; it["kind"] = "图表"; it["solid"] = True
            elif getattr(sh, "has_table", False) and sh.has_table:
                tab += 1; it["kind"] = "表格"; it["solid"] = True; t = sh.table; cw = [c.width / 12700 for c in t.columns]; hh = 0
                for ro in t.rows:
                    n = ro.height / 12700
                    for j, c in enumerate(ro.cells):
                        if c.is_spanned: continue
                        F.append(c.text_frame); it["t"] += c.text + "\n"; k = c.span_width if c.is_merge_origin else 1
                        o = orphan(c.text_frame, sum(cw[j:j + k]) - (c.margin_left + c.margin_right) / 12700)
                        if o: msg.append("末行可能只剩一两个字：表格“…%s”" % o[-14:])
                        if c.text.strip() and not (c.is_merge_origin and c.span_height > 1): n = max(n, frame(c.text_frame, sum(cw[j:j + k]) - (c.margin_left + c.margin_right) / 12700)[1] + (c.margin_top + c.margin_bottom) / 12700)
                    hh += n
                hh *= 12700 / u; grow = hh - r[3]
                if grow > 6: it["grow"] = grow; r = it["r"] = (r[0], r[1], r[2], hh)
            elif sh.has_text_frame:
                it["solid"] = solid(sh); tf = sh.text_frame
                if tf.text.strip():
                    F = [tf]; it["t"] = tf.text; b = tf._txBody.find(qn("a:bodyPr")); L, R, U, D = [int(b.get(k, d)) / 12700 for k, d in (("lIns", 91440), ("rIns", 91440), ("tIns", 45720), ("bIns", 45720))]; W0 = X[2] / 12700 - L - R; free = b.get("wrap") == "none"; w, h, known = frame(tf, None if free else W0)
                    k = 12700 / u; w, h = w * k, h * k; al = [p._p.find(qn("a:pPr")).get("algn", "l") if p._p.find(qn("a:pPr")) is not None else "l" for p in tf.paragraphs][0]; an = b.get("anchor", "t"); x = r[0] + L * k if al not in ("ctr", "r") else r[0] + (r[2] - w) / 2 if al == "ctr" else r[0] + r[2] - R * k - w; y = r[1] + U * k if an == "t" else r[1] + (r[3] - h) / 2 if an == "ctr" else r[1] + r[3] - D * k - h
                    it["tr"] = (x, y, w, h); it["free"] = free or not (it["solid"]); fit = b.find(qn("a:spAutoFit")) is not None or b.find(qn("a:normAutofit")) is not None
                    o = None if free else orphan(tf, W0)
                    if o: msg.append("末行可能只剩一两个字：“…%s”" % o[-14:])
                    if known and not free and not fit and h > r[3] * 1.03 + 2: msg.append("文字超出方框“%s”（约高出 %d）" % (tf.text.strip()[:14].replace("\n", " "), h - r[3]))
            big = r[2] > 30 and r[3] > 30
            if (it["t"].strip() or it["solid"]) and big and (r[0] < -6 or r[1] < -6 or r[0] + r[2] > 1926 or r[1] + r[3] > H + 6): msg.append("超出页面：%s“%s”" % (it["kind"] or "方框", it["t"].strip()[:14].replace("\n", " ")))
            for tf in F:
                T += tf.text + "\n"
                for p in tf.paragraphs:
                    for q in p.runs:
                        rp = q._r.rPr
                        if q.font.size and q.text.strip() and (rp is None or rp.get("baseline") is None): pt = q.font.size.pt; tiny += pt < 10.5; it["pt"] = min(pt, it.get("pt", 99))
                        if CN.search(q.text): e = rp.find(qn("a:ea")) if rp is not None else None; n = e.get("typeface") if e is not None else "跟随主题"; fonts[n] = fonts.get(n, 0) + 1
            It.append(it)
        small = sum(10.5 <= a.get("pt", 99) < 12 and bool(a["g"] or any(b["kind"] == "图片" and a["tr"] and inside(a["tr"], b["r"]) for b in It)) for a in It)
        nm = lambda a: (a["kind"] or "") + "“%s”" % a["t"].strip()[:12].replace("\n", " ") if a["t"].strip() else a["kind"] or "方框"
        for a in It:
            if a.get("grow"):
                b = next((b for b in It if b is not a and not a["g"] and b["t"].strip() and hit(a["r"], b["r"])[0] > 8 and hit(a["r"], b["r"])[1] > 6 and b["r"][1] > a["r"][1]), None)
                if b or a["grow"] > 25: msg.append("表格文字放不下，会比设定高出约 %d" % a["grow"] + ("，压到%s" % nm(b) if b else ""))
            for b in It:
                if b["z"] <= a["z"]: continue
                w = None
                if a["tr"] and b["tr"]:
                    w, h = hit(a["tr"], b["tr"])
                    if w > 8 and h > 9: msg.append("文字相互重叠：%s 和 %s" % (nm(a), nm(b))); continue
                if a["tr"] and b["solid"]:
                    w, h = hit(a["tr"], b["r"])
                    if w > 10 and h > 9: msg.append("%s 盖住了文字 %s" % (nm(b), nm(a))); continue
                if a["solid"] and b["tr"] and not b["solid"] and not inside(b["tr"], a["r"], 8) and a["kind"] != "图片" and a["r"][2] > 60:
                    w, h = hit(a["r"], b["tr"])
                    if w > 14 and h > 12 and b["tr"][2] < a["r"][2] * 1.5: msg.append("文字 %s 伸出了所在的框" % nm(b)); continue
                if a["solid"] and b["solid"] and min(a["r"][2:] + b["r"][2:]) > 90 and not inside(a["r"], b["r"], 8) and not inside(b["r"], a["r"], 8):
                    w, h = hit(a["r"], b["r"])
                    if w > 12 and h > 12: msg.append("两个框交叠：%s 和 %s" % (nm(a), nm(b)))
        msg = list(dict.fromkeys(msg)); nbad += len(msg); n = len(CN.findall(T)); total.append(n); ph = [q for q in dict.fromkeys(PH.findall(T)) if CN.search(q) and "区间" not in q]
        print("p%02d  汉字 %4d  图 %d%s  表 %d" % (i, n, pic + len({a["g"] for a in It if a["g"]}), "+图表 %d" % cha if cha else "", tab) + ("  未填 " + " ".join(ph) if ph else "") + ("  字号<10.5磅 %d 处" % tiny if tiny else "") + ("  图中字号<12磅 %d 处" % small if small else "") + ("  字偏多" if n > 300 else ""))
        for q in msg[:8]: print("      ! " + q)
        if len(msg) > 8: print("      ! ……另有 %d 条" % (len(msg) - 8))
    c = total[1:-1] or total; print("共 %d 页，平均 %.0f 汉字/页；内容页 %.0f（%d–%d）；版面提示 %d 条" % (len(total), sum(total) / len(total), sum(c) / len(c), min(c), max(c), nbad)); print("中文字体：" + "，".join("%s %d 处" % q for q in sorted(fonts.items(), key=lambda q: -q[1])))
if __name__ == "__main__": check(sys.argv[1]) if len(sys.argv) > 1 else print(__doc__)
