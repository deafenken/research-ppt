"""python3 check_deck.py deck.pptx [report.txt script.txt ...]
Per page: Chinese characters, pictures, tables, text that probably overflows its box, leftover [placeholders], runs without both fonts, text below 10 pt.
With companion files: is the cover title in each of them, and which percentages do they use that the deck does not (and so may be stale)?"""
import re, sys
from pptx import Presentation
from pptx.oxml.ns import qn
CN, FONT_CN, FONT_EN = re.compile(r"[\u4e00-\u9fff]"), "微软雅黑", "Times New Roman"
P = Presentation(sys.argv[1]); total, alltext, title = [], "", ("", 0)
def wide(t, pt): return sum(1.0 if ord(c) > 0x2E7F else .46 for c in t) * pt
def overflow(sh):
    b = sh.text_frame._txBody.find(qn("a:bodyPr")); m = [int(b.get(k, d)) / 12700 for k, d in (("lIns", 91440), ("rIns", 91440), ("tIns", 45720), ("bIns", 45720))]; W, H, need = sh.width / 12700 - m[0] - m[1], sh.height / 12700, 0
    for p in sh.text_frame.paragraphs:
        s = [r.font.size.pt for r in p.runs if r.font.size]; pt = max(s or [14]); e = p._p.find(qn("a:pPr")); q = e.findall(".//" + qn("a:spcPts")) if e is not None else []; ls = int(q[0].get("val")) / 100 if q else pt * 1.2; w = W - (int(e.get("marL", 0)) / 12700 if e is not None else 0)
        need += sum(max(1, -(-wide(t, pt) // max(w, 1))) for t in p.text.replace("\x0b", "\n").split("\n")) * ls + (int(q[-1].get("val")) / 100 if len(q) > 2 else 0)
    return need > H * 1.03 + 1 and H > 0  # estimate; the preview decides
for i, s in enumerate(P.slides, 1):
    text, bad, small, over, pics, tabs = "", 0, 0, [], 0, 0
    for sh in s.shapes:
        pics += sh.shape_type == 13; T = []
        if sh.has_text_frame and sh.text_frame.text.strip():
            T = [sh.text_frame]; over += [sh.text_frame.text[:16].replace("\n", " ")] if overflow(sh) else []
        if getattr(sh, "has_table", False) and sh.has_table: tabs += 1; T = [c.text_frame for r in sh.table.rows for c in r.cells]
        for tf in T:
            text += tf.text + "\n"
            for p in tf.paragraphs:
                for r in p.runs:
                    x = r._r.xml; bad += FONT_CN not in x or FONT_EN not in x; pt = r.font.size.pt if r.font.size else 14; small += pt < 10 and r._r.rPr.get("baseline") is None
                    if i == 1 and pt > title[1]: title = (tf.text.strip(), pt)
    n = len(CN.findall(text)); total.append(n); alltext += text; ph = [x for x in re.findall(r"\[[^\[\]\n]{1,14}\]", text) if CN.search(x) and "CI" not in x and "区间" not in x]
    print(f"p{i:02d}  汉字 {n:4d}  图 {pics}  表 {tabs}" + (f"  可能溢出 {over}" if over else "") + (f"  未填 {ph}" if ph else "") + (f"  缺字体 {bad}" if bad else "") + (f"  字号<10pt {small}" if small else "") + ("" if s.has_notes_slide and s.notes_slide.notes_text_frame.text.strip() else "  无备注"))
c = total[1:-1] or total; print(f"平均 {sum(total) / len(total):.0f} 汉字/页；内容页 {sum(c) / len(c):.0f}（{min(c)}–{max(c)}）")
num = lambda t: set(re.findall(r"\d+(?:\.\d+)?%", t))
for f in sys.argv[2:]:
    t = open(f, encoding="utf-8-sig").read(); flat = re.sub(r"\s", "", t); print(f"\n{f}\n  封面题目{'一致' if re.sub(r'\s', '', title[0]) in flat else '不一致，PPT 为：' + title[0]}"); d = sorted(num(t) - num(alltext)); print("  PPT 文字中没有的百分数（逐个核对，也可能只在图片里）：" + ("、".join(d) or "无"))
