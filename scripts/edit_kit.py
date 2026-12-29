"""Change a few things in a deck the user has already edited, and leave every other byte alone.
python3 edit_kit.py list deck.pptx 4          -> every object on page 4: id, position in px, font size, text
python3 edit_kit.py diff old.pptx new.pptx    -> which pages and objects differ; everything not listed is byte-identical
In a script:
    from edit_kit import *
    ed = Edit("用户的.pptx", imgdir="img")
    ed.text(11, "按12个月推进", "按6个月推进")   # keeps the formatting; the old text must occur exactly once on the page
    s = Slide(); a = Fig(s, 60, 230, 1800, 388, "图3 总体框架"); ...; a.done()
    ed.replace(4, [12, 13, 14], s)              # remove objects 12-14, put the drawing in their place
    ed.save("用户的_改第4页.pptx")               # writes only the changed pages and prints the comparison
Do not save such a deck with python-pptx itself: opening and saving rewrites most files inside, on pages nobody asked to change."""
import posixpath, re, sys, zipfile
import deck_kit
from deck_kit import *
from figure_kit import *
from pptx.util import Emu
def pages(prs): return [(i, s, str(s.part.partname)[1:]) for i, s in enumerate(prs.slides, 1)]
def relname(p): d, f = posixpath.split(p); return "%s/_rels/%s.rels" % (d, f)
def text_of(sh):
    if getattr(sh, "has_table", False) and sh.has_table: return " / ".join(" | ".join(c.text for c in r.cells) for r in sh.table.rows)
    if sh.shape_type == 6: return "[组合] " + " ".join(filter(None, (text_of(q) for q in sh.shapes)))
    return sh.text_frame.text if sh.has_text_frame else ""
def sizes(sh): return sorted({int(v) / 100 for v in sh._element.xpath(".//a:rPr/@sz")})
def listing(path, n):
    prs = Presentation(path); u = prs.slide_width / 1920; s = prs.slides[n - 1]
    for sh in s.shapes:
        z = sizes(sh); print("%4d  %-9s x%5.0f y%5.0f w%5.0f h%5.0f  %s  %s" % (sh.shape_id, str(sh.shape_type).split(" ")[0].split(".")[-1][:9], (sh.left or 0) / u, (sh.top or 0) / u, (sh.width or 0) / u, (sh.height or 0) / u, ("%g-%gpt" % (z[0], z[-1]) if len(z) > 1 else "%gpt" % z[0] if z else "").ljust(10), text_of(sh).replace("\n", " / ").replace("\x0b", " ")[:70]))
class Edit:
    def __init__(z, path, imgdir="img"):
        z.path, z.prs = path, Presentation(path); UNIT[0] = z.prs.slide_width / 1920; z.P = Pptx(imgdir, z.prs); z.pg = pages(z.prs); z.before = {n: (s.part.blob, s.part.rels.xml) for _, s, n in z.pg}
        if abs(UNIT[0] - 6350) > 1: print("页面尺寸不是 1920×1080 的比例单位，坐标和字号已按页宽换算")
    def page(z, n): return z.pg[n - 1][1]
    def text(z, n, old, new):
        T_ = [p for t in z.page(n)._element.iter(qn("p:txBody"), qn("a:txBody")) for p in t.iter(qn("a:p"))]; hit = [(p, "".join(r.text or "" for r in p.iter(qn("a:t")))) for p in T_]; hit = [(p, t) for p, t in hit if old in t]; k = sum(t.count(old) for _, t in hit)
        if k != 1: raise SystemExit("第%d页“%s”出现了 %d 次，要恰好 1 次：把前后文字写长一些" % (n, old, k))
        p, t = hit[0]; i = 0
        while i < min(len(old), len(new)) and old[i] == new[i]: i += 1
        j = 0
        while j < min(len(old), len(new)) - i and old[-1 - j] == new[-1 - j]: j += 1
        a = t.index(old) + i; b = t.index(old) + len(old) - j; ins = new[i:len(new) - j]; pos = 0; R = list(p.iter(qn("a:t"))); done = False
        for r in R:
            q = r.text or ""; s, e = pos, pos + len(q); pos = e; u, v = max(a, s) - s, min(b, e) - s
            if not done and (s <= a < e or (a == b and s < a <= e) or (a == s == e == pos and r is R[-1])): r.text = q[:u] + ins + (q[v:] if v >= u else q[u:]); done = True
            elif u < v and s < b and e > a: r.text = q[:u] + q[v:]
        assert "".join(r.text or "" for r in p.iter(qn("a:t"))) == t.replace(old, new), "replacement failed"
        return z
    def remove(z, n, ids):
        """returns the position in the drawing order of the lowest removed object"""
        s = z.page(n); tree = s.shapes._spTree; E_ = [sh._element for sh in s.shapes if sh.shape_id in set(ids)]
        if len(E_) != len(set(ids)): raise SystemExit("第%d页要删 %d 个对象，找到 %d 个：先用 list 核对编号" % (n, len(set(ids)), len(E_)))
        at = min(tree.index(e) for e in E_); rid = {v for e in E_ for q in e.iter() for k, v in q.attrib.items() if k.startswith("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}")}; [tree.remove(e) for e in E_]; x = etree.tostring(s._element).decode()
        for r in rid:
            if '"%s"' % r not in x and r in s.part.rels: s.part.rels.pop(r)
        tm = s._element.find(qn("p:timing"))
        if tm is not None and any(q.get("spid") in {str(i) for i in ids} for q in tm.iter()): s._element.remove(tm); print("第%d页：被删的对象带动画，已去掉这一页的动画，请重新设置" % n)
        return at
    def draw(z, n, s, at=None):
        S = z.page(n).shapes; tree = S._spTree; old = set(tree); z.P.draw(S, s.ops); new = [e for e in tree if e not in old]
        if at is not None: [tree.remove(e) for e in new]; [tree.insert(at + i, e) for i, e in enumerate(new)]
        return z
    def replace(z, n, ids, s): return z.draw(n, s, z.remove(n, ids))
    def save(z, out):
        import os; assert os.path.abspath(out) != os.path.abspath(z.path), "save under a new name and keep the user's file"
        put = {}
        for _, s, n in z.pg:
            if (s.part.blob, s.part.rels.xml) == z.before[n]: continue
            if s.part.blob != z.before[n][0]: put[n] = s.part.blob
            if s.part.rels.xml != z.before[n][1]: put[relname(n)] = s.part.rels.xml
        with zipfile.ZipFile(z.path) as a:
            have = set(a.namelist()); data = {}
            for _, s, n in z.pg:
                for r in s.part.rels.values():
                    q = None if r.is_external else r.target_part
                    if q is not None and str(q.partname)[1:] not in have: data[str(q.partname)[1:]] = q.blob
            ct = a.read("[Content_Types].xml").decode("utf8"); ext = {posixpath.splitext(n)[1][1:].lower() for n in data}
            for e in ext:
                if not re.search(r'Extension="%s"' % e, ct, re.I): ct = re.sub(r"(<Types[^>]*>)", r'\1<Default Extension="%s" ContentType="image/%s"/>' % (e, "jpeg" if e == "jpg" else e), ct, count=1); put["[Content_Types].xml"] = ct.encode("utf8")
            # media that only the changed pages used
            rels = {n: put.get(n, a.read(n)) for n in have if n.endswith(".rels")}; used = {posixpath.normpath(posixpath.join(posixpath.dirname(posixpath.dirname(n)), t.decode())) for n, x in rels.items() for t in re.findall(rb'Target="([^"]+)"', x)}; used |= {t.decode().lstrip("/") for x in rels.values() for t in re.findall(rb'Target="(/[^"]+)"', x)}
            gone = {n for n in have if n.startswith("ppt/media/") and not n.endswith("/") and n not in used}; was = {posixpath.normpath(posixpath.join(posixpath.dirname(posixpath.dirname(n)), t.decode())) for n in have if n.endswith(".rels") for t in re.findall(rb'Target="([^"]+)"', a.read(n))}
            with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as b:
                for i in a.infolist():
                    if i.filename in gone & was: continue
                    b.writestr(i, put.get(i.filename, a.read(i.filename)))
                for n, x in data.items(): b.writestr(n, x)
        print("saved", out); return diff(z.path, out)
def diff(old, new):
    """prints what differs; returns the list of changed page numbers"""
    a, b = zipfile.ZipFile(old), zipfile.ZipFile(new); A, B = [{n for n in q.namelist() if not n.endswith("/")} for q in (a, b)]; ch = sorted(n for n in A & B if a.read(n) != b.read(n)); P, Q = pages(Presentation(old)), pages(Presentation(new)); out = []
    print("内部文件 %d 个：相同 %d，改动 %d，新增 %d，删除 %d" % (len(A), len(A & B) - len(ch), len(ch), len(B - A), len(A - B)))
    if len(P) != len(Q): print("页数不同：%d → %d" % (len(P), len(Q)))
    for (i, s, n), (_, t, m) in zip(P, Q):
        if n == m and n not in ch and relname(n) not in ch: continue
        out.append(i); u, v = {}, {}
        for d, sl in ((u, s), (v, t)): [d.setdefault(q.shape_id, (text_of(q).replace("\n", " "), etree.tostring(q._element), str(q.shape_type))) for q in sl.shapes]
        same = [k for k in u if k in v and u[k][2] == v[k][2]]; name = lambda k, d: "%d“%s”" % (k, d[k][0][:16] or "无文字"); some = lambda L, d: "、".join(name(k, d) for k in L[:6]) + ("等 %d 个" % len(L) if len(L) > 6 else "")
        L = [("改", ["%d“%s”→“%s”" % (k, u[k][0][:24], v[k][0][:24]) if u[k][0] != v[k][0] else name(k, u) + "（位置或格式）" for k in same if u[k][1] != v[k][1]]), ("删", [some([k for k in u if k not in same], u)]), ("增", [some([k for k in v if k not in same], v)])]
        print("第%d页：" % i + "；".join(a + " " + "、".join(b) for a, b in L if b and b[0]))
    rest = [i for i, _, _ in P if i not in out]; other = [n for n in ch if not re.match(r"ppt/slides/", n)]
    print("一个字节都没变的页：" + ("、".join(map(str, rest)) or "无") + ("；其他改动的文件：" + "、".join(other) if other else "")); return out
if __name__ == "__main__":
    if len(sys.argv) == 4 and sys.argv[1] == "list": listing(sys.argv[2], int(sys.argv[3]))
    elif len(sys.argv) == 4 and sys.argv[1] == "diff": diff(sys.argv[2], sys.argv[3])
    else: print(__doc__)
