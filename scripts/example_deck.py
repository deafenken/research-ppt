"""python3 example_deck.py out_folder   -> example.pptx: four pages that show every part of the toolkit. All data and names are invented; replace everything."""
import os, sys, numpy as np; H = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, H); sys.dont_write_bytecode = True
from deck_kit import *; from figure_kit import Fig, BD, OD, RD; import plot_style as ps
OUT = os.path.abspath(sys.argv[1]); IMG = OUT + "/img"; os.makedirs(IMG, exist_ok=True); D = []; T = 228  # T: top of the content area; it ends at y = 936
def page(id, no, title, en, tag, say, notes): s = Slide(id); s.notes = notes; D.append(s); return s.head(no, title, en).band(tag, say)
# plots (demo numbers)
f, ax = ps.fig(860, 372); x = np.arange(3); p = ax.bar(x - .17, [71.2, 80.4, 83.1], .34, color=ps.B, label="Baseline", **ps.EDGE); q = ax.bar(x + .17, [75.0, 84.9, 88.6], .34, color=ps.O, hatch="//", label="Ours", **ps.EDGE); ps.bar_labels(ax, p); ps.bar_labels(ax, q); ax.set(ylim=(0, 108), ylabel="Accuracy (%)"); ax.set_xticks(x, ["Set A", "Set B", "Set C"]); ax.legend(ncol=2, loc="upper center"); ps.clean(ax); ps.save(f, IMG + "/f_bar.png")
f, ax = ps.fig(690, 380); ax.hist(np.random.default_rng(0).gamma(4, 3, 400), bins=24, color=ps.B, **ps.EDGE); ax.set(xlabel="Response time (s)", ylabel="Number of cases"); ps.clean(ax); ps.save(f, IMG + "/f_hist.png")
# 1 cover
s = Slide("cover"); D.append(s); s.notes = "各位老师好，我汇报的题目是……"
s.box(58, 250, 1804, 60, "学位论文开题报告　Thesis Proposal", size=42, color=BLUE, al="center").box(58, 340, 1804, 120, "示例：论文题目写在这里", size=80, bold=True, color=NAVY, al="center", tag="h1").box(58, 480, 1804, 56, "English Title Goes Here", size=36, color=BLUE, al="center")
s.box(260, 600, 1400, 72, "报告人：[姓名]　　指导教师：[导师姓名]　　学科专业：[专业名称]　　[年月]", size=32, al="center", fill=WHITE, line=LINE, r=36)
# 2 background: example, plot, bullets
s = page("bg", "1", "研究背景与意义", "Background and Significance", "问题定义", "用一句话说清<r>要解决什么</r>，关键词标红", "先讲左边的样例，再讲图1的统计，最后落到底部结论。")
s.panel(58, T, 520, 708, "真实样例").box(80, 294, 476, 300, "放一张真实照片或截图", size=28, color=GRAY, al="center", fill=PALE, line=LINE, dash=True).box(80, 620, 476, 296, "<n><b>术语</b></n>（English term）：一两句话给出定义。", size=29, fill=PALE, line=LINE, pad=(8, 18), lh=1.42)
s.card(598, T, 710, 452, "图1　响应时间分布（示例数据，n = 400）").img(608, T + 12, 690, 380, "f_hist.png", "响应时间直方图")
s.bullets(1328, T, 534, 452, "主要难点", ["<n><b>难点一</b></n>：一行说完", "<n><b>难点二</b></n>：一行说完", "<n><b>难点三</b></n>：带上<r>关键数字</r>"], 29, 22).bullets(598, 700, 622, 236, "依据", ["引用政策或文献原文，注明出处和时间"], 28).bullets(1240, 700, 622, 236, "研究意义", ["对谁有用，用在哪里", "学术上补上什么"], 28)
s.foot("底部一句话结论：听众只记住这一句", "数据来源和样本量写在这里")
# 3 framework: flat diagram and three panels
s = page("arch", "2", "研究内容与总体框架", "Research Framework", "总体目标", "用<r>可检验</r>的说法写目标", "按箭头方向从左往右讲。虚线是计划开展的部分。")
s.card(58, T, 1804, 430, "图2　总体框架（虚线框为拟开展部分）"); a = Fig(s, 60, 230, 1800, 388, "总体框架：输入经编码器和检索模块，汇聚后输出概率")
a.bx(90, 300, 180, 76, "Input <i>x</i>", "y", 24).bx(90, 470, 180, 76, "Query <i>q</i>", "y", 24).trap(360, 285, 150, 106, "Encoder", "b", 24).vec(560, 290, 8, 24, 12, "b", 1).fr(350, 420, 420, 180, "Retrieval", size=24).bx(380, 480, 150, 76, "Search", "o", 24).bx(590, 480, 150, 76, "Evidence", "o", 24)
a.fr(850, 300, 300, 290, "① Signals", size=24); [a.bx(875, 345 + i * 78, 250, 58, t, "g", 24) for i, t in enumerate(("Signal A", "Signal B", "Signal C"))]; a.fr(1230, 340, 270, 200, "② Planned module", RD, 24, True).bx(1255, 410, 220, 90, "New step", "r", 24, True).bx(1590, 390, 230, 90, "Output <i>p</i>", "p", 26, bold=True)
a.el([(270, 338), (360, 338)], BD).el([(510, 338), (560, 338)], BD).el([(584, 338), (810, 338), (810, 400), (850, 400)], BD).el([(270, 508), (380, 508)], OD).el([(530, 518), (590, 518)], OD).el([(740, 518), (850, 518)], OD).el([(1150, 440), (1230, 440)]).el([(1500, 440), (1590, 440)]).done()
for i, t in enumerate(("研究内容一", "研究内容二", "研究内容三")): x = 58 + i * 610; s.panel(x, 676, 584, 260, t).box(x, 728, 584, 206, ["<r><b>问题</b></r>　一句话", "<n><b>方法</b></n>　一句话", "<u><b>检验</b></u>　怎样算成功"], size=29, gap=12, pad=(6, 22), lh=1.34)
s.foot("问题、方法、检验标准一一对应")
# 4 results: plot, caveats, table
s = page("res", "3", "前期成果", "Preliminary Results", "核心结果", "先报数字，再主动说明<r>比较条件</r>", "先讲图3，再讲右边的说明，最后看表1。")
s.card(58, T, 880, 424, "图3　三个数据集上的准确率（示例数据）").img(68, T + 8, 860, 372, "f_bar.png", "两种方法在三个数据集上的准确率").bullets(958, T, 904, 424, "需要说明", ["比较条件是否相同：数据、模型规模、训练量", "去掉可能泄漏的信息后结果是多少", "哪一类样本最弱，后面怎么改"], 29, 22, RED)
s.cap(58, 662, 1804, "表1　各数据集准确率（%，示例数据）").tab(58, 700, [604, 400, 400, 400], [["Method", "Set A", "Set B", "Set C"], ["Baseline", "71.2", "80.4", "83.1"], ["<b>Ours</b>", "<r>75.0</r>", "<r>84.9</r>", "<r>88.6</r>"]], [56, 70, 70], 28, hl=2)
s.foot("结论与数字一致，不夸大", "示例数据；正式使用时写明数据集、样本量、是否为测试集")
P = Pptx(IMG, OUT + "/figures"); [P.add(s, 0 if s.id == "cover" else i) for i, s in enumerate(D, 1)]; P.p.core_properties.title = "示例"; P.p.save(OUT + "/example.pptx"); print(OUT + "/example.pptx")
