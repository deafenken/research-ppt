"""python3 example_deck.py out_folder [#0F4C3A]   -> example.pptx: four pages that show every part of the toolkit, in the main colour you give. All data and names are invented; replace everything."""
import os, sys, numpy as np; H = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, H); sys.dont_write_bytecode = True
from deck_kit import *; from figure_kit import *; import plot_style as ps
use(sys.argv[2]) if len(sys.argv) > 2 else None  # main colour: one call, before anything is drawn
OUT = os.path.abspath(sys.argv[1]); IMG = OUT + "/img"; os.makedirs(IMG, exist_ok=True); D = []; T = 228  # T: top of the content area; it ends at y = 936
def page(id, no, title, en, tag, say, notes): s = Slide(id); s.notes = notes; D.append(s); return s.head(no, title, en).band(tag, say)
# plots (demo numbers)
f, ax = ps.fig(860, 372); x = np.arange(3); a, b = [71.2, 80.4, 83.1], [75.0, 84.9, 88.6]; ca, cb = [2.1, 1.8, 1.6], [1.9, 1.5, 1.4]  # means and half widths of the 95% CI
for d, v, c, col, mk, n in ((-.1, a, ca, ps.K, "s", "Baseline"), (.1, b, cb, ps.B, "o", "Ours")): ax.errorbar(x + d, v, c, fmt=mk, color=col, ms=9, capsize=5, lw=2, label=n); [ax.text(i + d + (.05 if d > 0 else -.05), u, f"{u:.1f}", ha="left" if d > 0 else "right", va="center") for i, u in enumerate(v)]
ax.set(ylim=(65, 95), xlim=(-.5, 2.5), ylabel="Accuracy (%)"); ax.set_xticks(x, ["Set A", "Set B", "Set C"]); ax.legend(ncol=2, loc="upper left"); ps.clean(ax); ps.save(f, IMG + "/f_ci.png")
f, ax = ps.fig(690, 380); g = np.random.default_rng(0).gamma(4, 3, 400); ax.hist(g, bins=24, color=ps.B, **ps.EDGE); m = float(np.median(g)); ax.axvline(m, color=ps.R, ls="--", lw=1.8); ax.text(m + .6, ax.get_ylim()[1] * .92, f"median = {m:.1f} s", color=ps.R); ax.set(xlabel="Response time (s)", ylabel="Number of cases"); ps.clean(ax); ps.save(f, IMG + "/f_hist.png")
# 1 cover
s = Slide("cover"); D.append(s); s.notes = "各位老师好，我汇报的题目是……"
s.box(58, 250, 1804, 60, "学位论文开题报告　Thesis Proposal", size=42, color=ACCENT, al="center").box(58, 340, 1804, 120, "示例：论文题目写在这里", size=80, bold=True, color=MAIN, al="center", tag="h1").box(58, 480, 1804, 56, "English Title Goes Here", size=36, color=ACCENT, al="center")
s.box(260, 600, 1400, 72, "报告人：[姓名]　　指导教师：[导师姓名]　　学科专业：[专业名称]　　[年月]", size=32, al="center", fill=WHITE, line=LINE, r=36)
# 2 background: example, plot, bullets
s = page("bg", "1", "研究背景与意义", "Background and Significance", "问题定义", "用一句话说清<r>要解决什么</r>，关键词标红", "先讲左边的样例，再讲图1的统计，最后落到底部结论。")
s.panel(58, T, 520, 708, "真实样例").box(80, 294, 476, 300, "放一张真实照片或截图", size=28, color=GRAY, al="center", fill=PALE, line=LINE, dash=True).box(80, 620, 476, 296, "<n><b>术语</b></n>（English term）：一两句话给出定义。", size=29, fill=PALE, line=LINE, pad=(8, 18), lh=1.42)
s.card(598, T, 710, 452, "图1　响应时间分布（示例数据，n = 400）").img(608, T + 12, 690, 380, "f_hist.png", "响应时间直方图")
s.panel(1328, T, 534, 214, "一个关键数字").big(1328, T + 54, 534, 154, "10.9 s", note="响应时间的中位数", color=RED).bullets(1328, T + 234, 534, 218, "主要难点", ["<n><b>难点一</b></n>：一行说完", "<n><b>难点二</b></n>：带上<r>关键数字</r>"], 29, 18).bullets(598, 700, 622, 236, "依据", ["引用政策或文献原文，注明出处和时间"], 28).bullets(1240, 700, 622, 236, "研究意义", ["对谁有用，用在哪里", "学术上补上什么"], 28)
s.foot("底部一句话结论：听众只记住这一句", "数据来源和样本量写在这里")
# 3 framework: flat diagram and three panels
s = page("arch", "2", "研究内容与总体框架", "Research Framework", "总体目标", "用<r>可检验</r>的说法写目标", "按箭头方向从左往右讲。虚线是计划开展的部分。")
s.card(58, T, 1804, 430, "图2　总体框架（虚线框为拟开展部分）"); a = Fig(s, 70, 236, 1780, 380, "图2 总体框架")
a.bx(80, 262, 200, 100, "Input <i>x</i>", "b", 30).bx(80, 474, 200, 100, "Query <i>q</i>", "o", 30).trap(360, 246, 190, 132, "Encoder", "b", 30).vec(610, 246, 8, 30, 16.5, "b", 1).fr(340, 436, 470, 170, "Retrieval", size=28).bx(360, 494, 190, 90, "Search", "o", 30).bx(600, 494, 190, 90, "Evidence", "o", 30)
a.fr(890, 246, 320, 360, "① Signals", size=28); [a.bx(915, 304 + i * 98, 270, 80, t, "g", 30) for i, t in enumerate(("Signal A", "Signal B", "Signal C"))]; a.fr(1280, 306, 290, 240, "② Planned module", RD, 28, True).bx(1305, 380, 240, 130, "New step", "p", 30, True).bx(1640, 366, 200, 120, "Output <i>p</i>", "r", 30, bold=True)
a.el([(280, 312), (360, 312)], BD).el([(550, 312), (610, 312)], BD).el([(640, 312), (890, 312)], BD).el([(280, 524), (360, 524)], OD).el([(550, 539), (600, 539)], OD).el([(790, 539), (890, 539)], OD).el([(1210, 426), (1280, 426)]).el([(1570, 426), (1640, 426)]).done()
for i, t in enumerate(("研究内容一", "研究内容二", "研究内容三")): x = 58 + i * 610; s.panel(x, 676, 584, 260, t).box(x, 728, 584, 206, ["<r><b>问题</b></r>　一句话", "<n><b>方法</b></n>　一句话", "<u><b>检验</b></u>　怎样算成功"], size=29, gap=12, pad=(6, 22), lh=1.34)
s.foot("问题、方法、检验标准一一对应")
# 4 results: plot, caveats, table
s = page("res", "3", "前期成果", "Preliminary Results", "核心结果", "先报数字，再主动说明<r>比较条件</r>", "先讲图3，再讲右边的说明，最后看表1。")
s.card(58, T, 880, 424, "图3　三个数据集上的准确率（示例数据，误差线为95%置信区间）").img(68, T + 8, 860, 372, "f_ci.png", "两种方法在三个数据集上的准确率").bullets(958, T, 904, 424, "需要说明", ["比较条件是否相同：数据、模型规模、训练量", "去掉可能泄漏的信息后结果是多少", "哪一类样本最弱，后面怎么改"], 29, 22, RED)
s.cap(58, 662, 1804, "表1　训练条件和代价（示例数据）").tab(58, 700, [604, 400, 400, 400], [["Method", "Training images", "Parameters", "Time per image"], ["Baseline", "12,000", "25 M", "18 ms"], ["<b>Ours</b>", "12,000", "31 M", "<r>21 ms</r>"]], [56, 70, 70], 28, hl=2)
s.foot("结论与数字一致，不夸大", "示例数据；正式使用时写明数据集、样本量、是否为测试集")
P = Pptx(IMG); [P.add(s, 0 if s.id == "cover" else i) for i, s in enumerate(D, 1)]; P.p.core_properties.title = "示例"; P.save(OUT + "/example.pptx")
