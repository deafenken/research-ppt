"""python3 speech_time.py script.txt [characters per minute, default 230]   -> time per page. Pages start with a line such as "第3页　标题"; text in 【】 is a stage direction and is not counted."""
import re, sys
t = open(sys.argv[1], encoding="utf-8-sig").read(); v = float(sys.argv[2]) if len(sys.argv) > 2 else 230; s = 0
for h, x in re.findall(r"(?:^|\n)(第\d+页[^\n]*)\n(.*?)(?=\n第\d+页|\Z)", t, re.S):
    y = re.sub(r"【[^】]*】", "", x); n = len(re.findall(r"[\u4e00-\u9fff]", y)) + sum(len(w) * 1.5 if re.search(r"\d", w) else max(1, len(w) / 2.2) for w in re.findall(r"[A-Za-z0-9.%]+", y)); s += n; print(f"{h[:24]:26s}{n:5.0f} 字  {n / v * 60:4.0f} 秒")
print(f"合计 {s:.0f} 字，约 {s / v:.1f} 分钟（不含指图停顿，每页另加 3–5 秒）")
