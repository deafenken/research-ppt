"""python3 speech_time.py script.txt [--limit 10] [--speed 230]
Time per page: Chinese characters at --speed per minute plus 4 s for every 【stage direction】. A page starts with a line such as "第3页　标题（约1分15秒）"; also accepted: 第 3 页, 第三页, ## 第3页, P3, 幻灯片3."""
import re, sys
def num(s):
    if s.isdigit(): return int(s)
    d = {c: i for i, c in enumerate("零一二三四五六七八九")}; a, _, b = s.partition("十"); return (d.get(a, 1) * 10 if "十" in s else 0) + d.get(b if "十" in s else a, 0)
HEAD = re.compile(r"^[\s#*【\[]*(?:第\s*([0-9]+|[一二三四五六七八九十]+)\s*(?:页|张)|(?:P|p|Slide|slide|幻灯片)\s*([0-9]+)(?![\w.]))(.*)$")
def split(t):
    """[(page, title, text)]"""
    o = []
    for l in t.splitlines():
        m = HEAD.match(l)
        if m and len(l) < 80: o.append([num(m[1] or m[2]), m[3].strip(" 　:：】]*"), ""])
        elif o: o[-1][2] += l + "\n"
    return o
def main(a):
    opt = lambda k, d: float(a[a.index(k) + 1]) if k in a else d; v, lim = opt("--speed", 230), opt("--limit", 0); t = open(a[0], encoding="utf-8-sig").read(); P = split(t); tot = 0
    if not P: raise SystemExit("没有找到分页标题。每页开头单独一行，写成：第3页　标题（约1分15秒）")
    N = [p for p, _, _ in P]
    if N != list(range(N[0], N[0] + len(N))): print("！页码不连续或有重复：", N)
    for p, title, x in P:
        y = re.sub(r"【[^】]*】", "", x); k = len(re.findall("【", x)); n = len(re.findall(r"[\u4e00-\u9fff]", y)) + sum(len(w) * 1.5 if re.search(r"\d", w) else max(1, len(w) / 2.2) for w in re.findall(r"[A-Za-z0-9.%]+", y)); s = n / v * 60 + 4 * k; tot += s
        m = re.search(r"约?\s*(?:(\d+)\s*分(?:钟)?)?\s*(?:(\d+)\s*秒)?\s*[）)]", title); say = int(m[1] or 0) * 60 + int(m[2] or 0) if m else 0; print("第%2d页 %4.0f 字 %3d 处指图 %4.0f 秒%s  %s" % (p, n, k, s, "  ！标题写的是 %d 秒" % say if say and abs(say - s) > 15 else "", re.sub(r"[（(][^（(]*[）)]$", "", title)[:30]))
    print("合计约 %d 分 %d 秒（每分钟 %g 字，含指图停顿）" % (tot // 60, tot % 60, v) + ("，%s限时 %g 分钟" % ("超过" if tot > lim * 60 else "没有超过", lim) if lim else ""))
if __name__ == "__main__": main(sys.argv[1:]) if len(sys.argv) > 1 else print(__doc__)
