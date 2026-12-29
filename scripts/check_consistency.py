"""python3 check_consistency.py deck.pptx [report.txt speech.txt ...] [--data results.csv ...] [--both]
1. cover title in every companion file   2. durations and month ranges side by side, also inside the deck
3. same wording, different number (between files, and between pages); sentences such as "61.8%, against 56.3%, 5.5 points higher" are subtracted again   4. numbers of a companion that are nowhere in the deck (--both: also the other way round)
5. --data: where each decimal on the slides comes from: a value of the table, or a difference of two values; numbers without a source are listed
It compares wording around numbers, not meaning. Contradictions in words ("scored once" / "compared again") and different names for one thing must be read by eye."""
import csv, os, re, sys
sys.dont_write_bytecode = True  # keep the skill folder clean
from pptx import Presentation
from check_deck import walk
from speech_time import HEAD
UNIT = r"%|％|‰|个?百分点|个点|个月|毫秒|秒|分钟|小时|ms\b|对|张|条|项|篇|年|月|日|天|倍|万|类|页|人|轮|次|组|种|GB\b|M\b"
NUM = re.compile(r"(?<![A-Za-z\d.\-_/])([+\-−]?)(\d[\d,]*(?:\.\d+)?)(?![\dA-Za-z]*[A-Za-z](?<!m)(?<!G)(?<!M))\s*(" + UNIT + r")?")
SAY = {"％": "%", "百分点": "点", "个百分点": "点", "个点": "点"}
DROP = re.compile(r"\[\d+(?:[\]\[,，\-–\d]*)\]|arXiv[:：]?\s*\d{4}\.\d{4,5}|\d{4}\.\d{4,5}|(?:图|表|式|第)\s*\d+(?:\.\d+)*|https?://\S+|10\.\d{4,}/\S+")
squash = lambda t: re.sub(r"[\s，。、；：:,;“”\"'（）()\[\]【】《》~～=＝]", "", t)
def nums(text, place):
    """[(value, unit, wording before, place, snippet)]"""
    o = []
    for l in text.replace("\x0b", " ").splitlines():
        if re.match(r"\s*\[\d+\]\s*\S", l): continue  # list of references
        l = re.sub(r"^\s*\d+(?:\.\d+)+(?=\s+\D)", "", l)  # section number
        l = re.sub(r"(?<=\d)\s*[-–—~～至到]\s*(?=\d)", " – ", DROP.sub(lambda m: "□" * len(m[0]), l))
        for m in NUM.finditer(l):
            v = float(m[2].replace(",", "")); un = SAY.get(m[3], m[3] or ""); o.append((v, un, "▦" if "▦" in l else squash(l[:m.start()])[-6:], place, l[max(0, m.start() - 14):m.end() + 6].strip().replace("□", "").replace("▦", "")))
    return o
def deck(path):
    """per page: (number, [text blocks], text with table cells joined to their row and column names)"""
    P = []
    for i, s in enumerate(Presentation(path).slides, 1):
        B = []; big = []
        for sh, r, g in walk(s.shapes):
            if getattr(sh, "has_table", False) and sh.has_table:
                R = [[c.text.replace("\n", " ") for c in x.cells] for x in sh.table.rows]; B += ["%s　%s：▦%s" % (x[0], R[0][j], c) if i0 and j else c for i0, x in enumerate(R) for j, c in enumerate(x)]  # ▦ marks a table cell
            elif sh.has_text_frame and sh.text_frame.text.strip():
                B += [p.text for p in sh.text_frame.paragraphs if p.text.strip()]; z = max([q.font.size.pt for p in sh.text_frame.paragraphs for q in p.runs if q.font.size] or [0])
                big.append((-z, len(big), sh.text_frame.text.strip()))
            B += ["[图] " + d for d in sh._element.xpath("./p:nvPicPr/p:cNvPr/@descr") if d]
        big = [q[2] for q in sorted(big)] or [""]; en = [q for q in big[1:] if len(re.findall("[A-Za-z]", q)) > 25 and not re.search(r"[\u4e00-\u9fff]", q)]; P.append((i, B, big[:1] + en[:1]))
    return P
def sums(text, place):
    """differences that do not fit the two values given in the same sentence"""
    o = []
    for l in re.split(r"[。；\n]", DROP.sub("", re.sub(r"\[\s*[\d.\-−]+\s*[,，–][^\]]*\]|95%\s*(?:CI|置信区间)|[\d.]+%?\s*[-–—~～至到]\s*[\d.]+\s*个?(?:百分)?点", "", text))):
        n = nums(l, place) if "▦" not in l else []; V = [q[0] for q in n if q[1] == "%" or (q[1] == "" and q[0] != int(q[0]))]
        for q in n:
            if q[1] == "点" and len(V) > 1 and not any(abs(abs(a - b) - q[0]) < .051 for i, a in enumerate(V) for b in V[i + 1:]): o.append("%s“%s”：句中的数是 %s，减不出 %g" % (place, l.strip()[-44:], "、".join("%g" % v for v in V), q[0]))
    return o
def spans(t): return sorted({"%s个月" % m for m in re.findall(r"(?<![\d.])(\d+)\s*个月", t)}) + sorted({"%s分钟" % m for m in re.findall(r"(?:时间|时长|限时|汇报|答辩|讲)[^\n。]{0,8}?(\d+)\s*分钟", t)}), sorted({"%s–%s月" % m for m in re.findall(r"(?<!\d)(\d{1,2})\s*月?\s*(?:[-–—~～至到])\s*(?:\d{4}\s*年)?\s*(\d{1,2})\s*月", t)}, key=lambda q: [int(v) for v in re.findall(r"\d+", q)])
def table(f):
    with open(f, encoding="utf-8-sig") as h: R = [r for r in csv.reader(h) if r]
    o = []
    for r in R[1:]:
        key = " ".join(c for c in r if not re.fullmatch(r"[+\-]?\d+\.\d+", c.strip())); row = []
        for j, c in enumerate(r):
            try: row.append((float(c), key, R[0][j] if j < len(R[0]) else ""))
            except ValueError: pass
        o.append(row)
    return os.path.basename(f), o
def source(v, dp, T, near):
    """(direct, text)"""
    e = .5 * 10 ** -dp + 1e-9; o = []
    for f, R in T:
        for r in R:
            for x, k, c in r:
                if abs(x - v) < e or abs(x * 100 - v) < e: return True, ""
        whole = {c for c in {q[2] for r in R for q in r} if all(q[0] == int(q[0]) for r in R for q in r if q[2] == c)}  # columns of counts, such as the number of samples
        L = [q for r in R for q in r if q[2] not in whole and not re.search("ci|low|high|std|区间|标准差", q[2], re.I)]
        for a in range(len(L)):
            for b in range(a + 1, len(L)):
                x, y = L[a], L[b]
                if (x[1] == y[1] or x[2] == y[2]) and abs(abs(x[0] - y[0]) - v) < e:
                    if x[0] < y[0]: x, y = y, x
                    o.append((sum(w in near for w in re.findall(r"[\u4e00-\u9fff]{2,}|[A-Za-z0-9]{2,}", " ".join(x[1:] + y[1:]))) + (x[1] == y[1]) * 1.5, "%g − %g（%s）" % (x[0], y[0], "%s：%s / %s" % (x[1], x[2], y[2]) if x[1] == y[1] else "%s / %s" % (x[1], y[1]))))
    o.sort(key=lambda q: -q[0]); return False, "；或 ".join(q[1] for q in o[:2])
def main(a):
    both = "--both" in a; a = [q for q in a if q != "--both"]; data = a[a.index("--data") + 1:] if "--data" in a else []; files = a[1:a.index("--data")] if data else a[1:]
    P = deck(a[0]); title = P[0][2]; N = [n for i, B, _ in P for b in B for n in nums(b, "PPT 第%d页" % i)]
    C = []
    for f in files:
        t = open(f, encoding="utf-8-sig").read(); C.append((os.path.basename(f), t, nums("\n".join("" if HEAD.match(l) and len(l) < 80 else re.sub(r"【[^】]*】", "", l) for l in t.splitlines()), os.path.basename(f))))
    print("1 题目")
    for q in title:
        print("    " + q.replace("\n", " ")); [print("        %s  %s" % ("一致" if squash(q).lower() in squash(t).lower() else "！没有找到" if q is not title[0] else "！不一致", f)) for f, t, _ in C]
    meta = Presentation(a[0]).core_properties.title or ""
    if meta and squash(meta) != squash(title[0]): print("    ！文件属性里的标题是“%s”，和封面不同" % meta)
    print("2 时长和月份")
    for i, B, _ in P:
        d, r = spans("\n".join(B)); m = sorted({int(q[:-1]) for q in map(squash, B) if re.fullmatch(r"\d{1,2}月", q)}); bad = len(m) > 2 and [q for q in d if q.endswith("月") and int(q[:-2]) >= 3 and int(q[:-2]) != len(m)]
        if d or r or len(m) > 2: print("    %sPPT 第%d页：%s" % ("！" if bad else "", i, "、".join(d + r + (["月份表头 %d–%d月，共 %d 个" % (m[0], m[-1], len(m))] if len(m) > 2 else [])) + ("  ← 文字和表头对不上" if bad else "")))
    for f, t, _ in C: d, r = spans(t); print("    %s：%s" % (f, "、".join(d + r) or "没有写"))
    print("3 说法相同、数字不同"); k = 0; seen = set()
    for src in [N] + [n for _, _, n in C]:
        for v, un, w, pl, sn in src:
            if len(re.sub(r"[\d.+\-−–□]", "", w)) < 4: continue
            S = [q for q in N if q[2][-5:] == w[-5:] and q[1] == un and (q[3] != pl)]
            if S and all(q[0] != v for q in S) and not any(q[0] == v and q[1] == un and q[2][-4:] == w[-4:] for q in N if q[3] != pl) and (key := tuple(sorted([(pl, v), (S[0][3], S[0][0])]))) not in seen: seen.add(key); k += 1; print("    ！%s“%s” ↔ %s“%s”%s" % (pl, sn, S[0][3], S[0][4], "（%g 在 PPT 别处出现过，看条件是否不同）" % v if any(abs(q[0]) == v for q in N) and pl != S[0][3] and not pl.startswith("PPT") else ""))
    for q in [q for i, B, _ in P for b in B for q in sums(b, "PPT 第%d页" % i)] + [q for f, t, _ in C for q in sums(re.sub(r"【[^】]*】", "", t), f)]: k += 1; print("    ！" + q)
    if not k: print("    没有发现")
    V = {abs(q[0]) for q in N}
    for f, t, n in C:
        L = {}
        for v, un, w, pl, sn in n:
            if v not in V and (v != int(v) or un in ("%", "点", "个月", "毫秒", "秒", "ms", "对", "张", "条", "倍", "万", "类", "天") and v > 3): L.setdefault(v, sn)
        print("4 %s 里有、PPT 文字里没有的数%s" % (f, "（可能只画在图里，逐个核对）：" if L else "：无")); [print("    %g　…%s…" % q) for q in sorted(L.items())]
        if both: W = {abs(q[0]) for q in n}; M = {}; [M.setdefault(q[0], q[3] + " " + q[4]) for q in N if abs(q[0]) not in W and q[0] != int(q[0])]; print("4b PPT 里有、%s 没有的小数：%s" % (f, "" if M else "无")); [print("    %g　%s" % q) for q in sorted(M.items())]
    if data:
        T = [table(f) for f in data]; W = {}; n0 = 0; print("5 小数的出处（直接等于表中数值的不列；差值请核对是不是列出的这一对）")
        for v, un, w, pl, sn in N + [q for _, _, n in C for q in n]:
            if v == int(v): continue
            ok, s = source(v, len(("%g" % v).split(".")[-1]), T, " ".join(q[4] for q in N if q[0] == v))
            if ok: n0 += 1
            else: W.setdefault((v, s), []).append((pl, sn))
        for (v, s), L in sorted(W.items(), key=lambda q: (q[0][1] != "", q[0][0])): print("    %s%g　%s　← %s" % ("" if s else "！", v, "、".join(dict.fromkeys(p for p, _ in L)), s or "没有出处：…%s…" % L[0][1]))
        print("    另有 %d 处直接等于表中数值" % n0)
if __name__ == "__main__": main(sys.argv[1:]) if len(sys.argv) > 1 else print(__doc__)
