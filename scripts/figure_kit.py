"""Flat block diagrams in the style of a paper: pale fills, thin outlines, right-angle arrows, no gradients, no icons.
Everything becomes one group of native shapes: in PowerPoint or WPS the user can edit the words, drag a box or an arrow, or move the whole figure.
Colour keys for boxes: b main input side / o second input side / g signals / p learned modules / r outputs / y inputs and tests / k neutral. With a main colour other than the standard blue they become two: main colour (own work: b g p r) and gray (o y k)."""
import math, random, re
from deck_kit import Slide, width
from theme import *
BD, OD, RD, GD = "@bd", "@od", "@rd", "@gd"  # line and text colours that go with the boxes
class Fig:
    """fig = Fig(slide, x, y, w, h, "图3 总体框架", alt="one sentence for screen readers"); draw with slide coordinates; finish with fig.done()"""
    def __init__(a, s, x, y, w, h, name, alt=None): a.s, a.x, a.y, a.w, a.h, a.name, a.alt = s, x, y, w, h, name, alt; a.o = Slide(); a.B, a.L, a.P, a.W, a.T = [], [], [], [], []  # boxes, sizes, points, arrows, labels
    def say(a, m): print("[图] %s：%s" % (a.name, m))
    def cut(a, t): return re.sub(r"<[^>]+>", "", t).replace("\n", " ")[:24]
    # simple shapes
    def poly(a, P, fill=None, st="@sk", w=1.6, t=None, size=26, dash=False): a.o._("poly", P=P, close=True, fill=fill, line=st, lw=w, dash=dash, t=[t] if t else None, size=size, color=INK, bold=False, al="center", lh=1.2, pad=(2, 4)); a.P += P; return a
    def line(a, P, color="@sk", w=2, dash=False):
        if len(P) == 2: a.o.con(*P[0], *P[1], color=color, w=w, head="none", dash=dash)
        else: a.o._("poly", P=P, close=False, fill=None, line=color, lw=w, dash=dash)
        a.P += P; return a
    def rect(a, x, y, w, h, fill, st=None, sw=1): a.o.box(x, y, w, h, fill=fill, line=st, lw=sw); a.P += [(x, y), (x + w, y + h)]; return a
    def dot(a, x, y, r, fill): a.o.shp("dot", x - r, y - r, 2 * r, 2 * r, fill=fill); return a
    # parts
    def t(a, x, y, t, size=26, al="center", color=INK, bold=False): a.o.lab(x, y, t, size=size, al=al, color=color, bold=bold); b = a.o.ops[-1][1]; a.T.append((b["x"] + 5, b["y"] + b["h"] * .14, b["w"] - 10, b["h"] * .72, t)); a.L.append(size); a.P.append((x, y)); return a
    def bx(a, x, y, w, h, t=None, c="b", size=26, dash=False, r=5, bold=False, color=INK, lw=1.8):
        """rounded box with its text inside"""
        a.o.box(x, y, w, h, t, size=size, fill="@f" + c, line="@s" + c, lw=lw, dash=dash, r=r, bold=bold, color=color, al="center", pad=(2, 6), lh=1.18); a.P += [(x, y), (x + w, y + h)]; a.B.append((x, y, w, h, t or "")); a.L.append(size)
        if t and width(t, size, bold) > w - 8: a.say("“%s”比方框宽，加宽方框或换行" % a.cut(t))
        return a
    def fr(a, x, y, w, h, t, color=None, size=26, dash=False):
        """module frame with a title. dash=True only for work that is planned and not done"""
        a.o.box(x, y, w, h, fill="@framebg", line=color or "@frame", lw=1.6, dash=dash); a.P += [(x, y), (x + w, y + h)]
        if width(t, size, True) > w - 12: a.say("外框标题“%s”和外框一样宽，缩短或加宽外框" % a.cut(t))
        return a.t(x + w / 2, y + size, t, size, color=color or BD, bold=True)
    def trap(a, x, y, w, h, t, c="b", size=26): a.B.append((x, y, w, h, t)); a.L.append(size); return a.poly([(x, y), (x + w, y + h * .16), (x + w, y + h * .84), (x, y + h)], "@f" + c, "@s" + c, 1.8, t, size)
    def vec(a, x, y, n, cw, ch, c="b", seed=0):
        R = random.Random(seed); g = Slide()
        for i in range(n): g.box(x, y + i * ch, cw, ch, fill=mix("#FFFFFF", hx("@s" + c), .12 + .6 * R.random()), line="@s" + c, lw=1.1)
        a.o._("group", ops=g.ops, name="feature vector"); a.P += [(x, y), (x + cw, y + n * ch)]; return a
    def el(a, P, color=INK, w=2.1, dash=False, head=True):
        """arrow through the points of P; use horizontal and vertical pieces"""
        if len(P) == 2: a.o.con(*P[0], *P[1], color=color, w=w, head="end" if head else "none", dash=dash)
        else: a.o._("poly", P=P, close=False, fill=None, line=color, lw=w, dash=dash, arrow=head)
        a.W += list(zip(P, P[1:])); a.P += P; return a
    def im(a, x, y, w, h, name, alt, c="@sw"): a.o.img(x, y, w, h, name, alt, crop=True).box(x, y, w, h, line=c, lw=2); a.P += [(x, y), (x + w, y + h)]; return a
    def mark(a, x, y, ok, r=11):
        if ok: return a.line([(x - r, y), (x - r * .3, y + r * .7), (x + r, y - r * .8)], GD, 4)
        k = r * .8; return a.line([(x - k, y - k), (x + k, y + k)], RD, 4).line([(x + k, y - k), (x - k, y + k)], RD, 4)
    def done(a):
        X, Y = zip(*a.P); u, v = (max(X) - min(X)) / a.w, (max(Y) - min(Y)) / a.h
        if u < .8 or v < .75: print("[图] %s：只占图框的 %d%% × %d%%，把图放大或缩小图框" % (a.name, u * 100, v * 100))
        if min(X) < a.x - 1 or min(Y) < a.y - 1 or max(X) > a.x + a.w + 1 or max(Y) > a.y + a.h + 1: print("[图] %s：有内容超出图框" % a.name)
        over = lambda q, B, e: min(q[0][0], q[1][0]) < B[0] + B[2] - e and max(q[0][0], q[1][0]) > B[0] + e and min(q[0][1], q[1][1]) < B[1] + B[3] - e and max(q[0][1], q[1][1]) > B[1] + e
        for B in a.B: any(over(q, B, 6) for q in a.W) and a.say("箭头穿过方框“%s”" % a.cut(B[4]))
        for B in a.T: any(over(q, B, 0) for q in a.W) and a.say("箭头压住文字“%s”，把字移到线的上方" % a.cut(B[4]))
        if a.L and min(a.L) < 24: print("[图] %s：最小字号 %g（%g 磅），投影时看不清，不要低于 24" % (a.name, min(a.L), min(a.L) / 2))
        a.s._("group", ops=a.o.ops, name=a.name, alt=a.alt); return a.s
