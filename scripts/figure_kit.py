"""Flat block diagrams in the style of a paper: pastel fills, thin outlines, right-angle arrows, no gradients, no icons.
Line work goes into one picture; every label is placed on top as live text, so it can be edited in PowerPoint.
Colour keys for boxes: b image side / o text side / g signals / p learned modules / r outputs / y inputs and tests / k neutral. Dashed = planned, not done yet."""
import math, random
GRY = "#5B6780"
def mix(a, b, t): p, q = [int(a[i:i+2], 16) for i in (1, 3, 5)], [int(b[i:i+2], 16) for i in (1, 3, 5)]; return "#" + "".join(f"{round(u + (v - u) * t):02X}" for u, v in zip(p, q))
f = lambda v: f"{v:.1f}".rstrip("0").rstrip(".")
INK = "#222B3A"; C = dict(b=("#DAE8FC", "#6C8EBF"), o=("#FFE6CC", "#D79B00"), g=("#D5E8D4", "#6FA35F"), r=("#F8CECC", "#B85450"), p=("#E1D5E7", "#9673A6"), y=("#FFF2CC", "#C9A93C"), k=("#F2F3F5", "#8A919C"), w=("#FFFFFF", "#5B6472")); BD, OD, RD, GD = "#2F5597", "#B45F06", "#B02A25", "#3B7A2F"
class Fig:
    """fig = Fig(slide, x, y, w, h, "alt text"); draw with slide coordinates; finish with fig.done()"""
    def __init__(a, s, x, y, w, h, aria): a.x, a.y, a.w, a.h, a.aria, a.e = x, y, w, h, aria, []; a.s, a.L, a.I = s, [], []
    # primitives
    def svg(s, inline=True):
        a = f'width="{s.w}" height="{s.h}" viewBox="{s.x} {s.y} {s.w} {s.h}"'
        return f'<svg xmlns="http://www.w3.org/2000/svg" {a}>{"".join(s.e)}</svg>'
    def a(s, t): s.e.append(t); return s
    def path(s, d, st="none", w=2, fill="none", o=1, dash=None, cap="round"): return s.a(f'<path d="{d}" fill="{fill}" stroke="{st}" stroke-width="{f(w)}" stroke-linecap="{cap}" stroke-linejoin="round"' + (f' opacity="{o}"' if o != 1 else "") + (f' stroke-dasharray="{dash}"' if dash else "") + "/>")
    def poly(s, P, fill, st="none", w=1, o=1): return s.path("M" + " L".join(f"{f(x)} {f(y)}" for x, y in P) + " Z", st, w, fill, o)
    def line(s, x1, y1, x2, y2, st=GRY, w=2, o=1, dash=None): return s.path(f"M{f(x1)} {f(y1)} L{f(x2)} {f(y2)}", st, w, "none", o, dash)
    def rect(s, x, y, w, h, fill, r=0, st="none", sw=1, o=1): return s.a(f'<rect x="{f(x)}" y="{f(y)}" width="{f(w)}" height="{f(h)}" rx="{f(r)}" fill="{fill}" stroke="{st}" stroke-width="{sw}"' + (f' opacity="{o}"' if o != 1 else "") + "/>")
    def dot(s, x, y, r, fill, st="none", sw=1, o=1): return s.a(f'<circle cx="{f(x)}" cy="{f(y)}" r="{f(r)}" fill="{fill}" stroke="{st}" stroke-width="{sw}"' + (f' opacity="{o}"' if o != 1 else "") + "/>")
    def ell(s, x, y, a, b, fill, st="none", sw=1, o=1, dash=None): return s.a(f'<ellipse cx="{f(x)}" cy="{f(y)}" rx="{f(a)}" ry="{f(b)}" fill="{fill}" stroke="{st}" stroke-width="{sw}" opacity="{o}"' + (f' stroke-dasharray="{dash}"' if dash else "") + "/>")
    def head(s, x, y, ang, c, k=12): return s.poly([(x, y), (x - k * math.cos(ang - .42), y - k * math.sin(ang - .42)), (x - k * .72 * math.cos(ang), y - k * .72 * math.sin(ang)), (x - k * math.cos(ang + .42), y - k * math.sin(ang + .42))], c)
    # parts: t label, bx box, fr module frame, trap encoder, vec feature vector, el right-angle arrow, im photo, mark tick or cross
    def t(a, x, y, t, size=23, al="center", color=INK, bold=False, **k): a.L.append((x, y, t, dict(size=size, al=al, color=color, bold=bold, **k))); return a
    def bx(a, x, y, w, h, t=None, c="b", size=23, dash=False, r=5, bold=False, color=INK, lw=1.8):
        F, S = C[c]; a.path(f"M{x + r} {y} h{w - 2 * r} a{r} {r} 0 0 1 {r} {r} v{h - 2 * r} a{r} {r} 0 0 1 -{r} {r} h{-(w - 2 * r)} a{r} {r} 0 0 1 -{r} -{r} v{-(h - 2 * r)} a{r} {r} 0 0 1 {r} -{r} Z", S, lw, F, 1, "7 5" if dash else None); return a.t(x + w / 2, y + h / 2, t, size, bold=bold, color=color) if t else a
    def fr(a, x, y, w, h, t, color="#8FA3C4", size=23, dash=False): a.path(f"M{x} {y} h{w} v{h} h{-w} Z", color, 1.6, "#F7F9FC", 1, "9 6" if dash else None); return a.t(x + w / 2, y + 24, t, size, color=color if dash else BD, bold=True)
    def trap(a, x, y, w, h, t, c="b", size=22): F, S = C[c]; a.poly([(x, y), (x + w, y + h * .16), (x + w, y + h * .84), (x, y + h)], F, S, 1.8); return a.t(x + w / 2, y + h / 2, t, size)
    def vec(a, x, y, n, cw, ch, c, seed=0):
        R = random.Random(seed); F, S = C[c]
        for i in range(n): a.rect(x, y + i * ch, cw, ch, mix("#FFFFFF", S, .12 + .6 * R.random()), 0, S, 1.1)
        return a
    def el(a, P, color=INK, w=2.1, dash=None, head=True):
        Q = list(P); (x1, y1), (x2, y2) = Q[-2:]; an = math.atan2(y2 - y1, x2 - x1)
        if head: Q[-1] = (x2 - 8 * math.cos(an), y2 - 8 * math.sin(an))
        a.path("M" + " L".join(f"{f(x)} {f(y)}" for x, y in Q), color, w, "none", 1, dash, "butt"); return a.head(x2, y2, an, color, 13) if head else a
    def im(a, x, y, w, h, name, alt, c="#5B6472"): a.rect(x - 1.5, y - 1.5, w + 3, h + 3, "#FFFFFF", 0, c, 2); a.I.append((x, y, w, h, name, alt)); return a
    def mark(a, x, y, ok, r=11):
        return a.path(f"M{x - r} {y} L{x - r * .3} {y + r * .7} L{x + r} {y - r * .8}", GD, 4) if ok else a.path(f"M{x - r * .8} {y - r * .8} L{x + r * .8} {y + r * .8} M{x + r * .8} {y - r * .8} L{x - r * .8} {y + r * .8}", RD, 4)
    def done(a): a.s.art(a); [a.s.img(*i) for i in a.I]; [a.s.lab(x, y, t, **k) for x, y, t, k in a.L]; return a.s
