"""Colours in one place. In your script, before drawing anything:
    from deck_kit import *
    use("#0F4C3A")                    # main colour of the school; every page part, diagram and plot follows
    use("#0F4C3A", figures="color")   # pale box colours of several hues instead of main colour + gray
Colours are kept as names ("@main") and turned into hex when the file is written, so one call is enough."""
import colorsys, re, sys
def mix(a, b, t):
    p, q = [[int(c[i:i + 2], 16) for i in (1, 3, 5)] for c in (a, b)]
    return "#" + "".join("%02X" % round(u + (v - u) * t) for u, v in zip(p, q))
def lum(c): v = [int(c[i:i + 2], 16) / 255 for i in (1, 3, 5)]; v = [x / 12.92 if x <= .04045 else ((x + .055) / 1.055) ** 2.4 for x in v]; return .2126 * v[0] + .7152 * v[1] + .0722 * v[2]
def hue(c): return colorsys.rgb_to_hls(*[int(c[i:i + 2], 16) / 255 for i in (1, 3, 5)])[0]
T = {}
def hx(c):
    """name -> "#RRGGBB"; stops at anything PowerPoint would not accept"""
    while c in T: c = T[c]
    if not re.fullmatch(r"#[0-9A-Fa-f]{6}", c): raise ValueError("颜色 %r 无效，请写成 #RRGGBB 或 theme.py 里的名字" % (c,))
    return c
MAIN, ACCENT, LINE, LIGHT, PALE, HL, RED = "@main", "@accent", "@line", "@light", "@pale", "@hl", "@key"  # RED: key words and warnings
INK, GRAY, RULE, CAPTION = "@ink", "@gray", "@rule", "@cap"  # neutral; without a blue tint when the main colour is not blue
ORANGE, WHITE = "#C65300", "#FFFFFF"
DEFAULT = "#0A1C9A"
def use(main=DEFAULT, accent=None, figures=None):
    """figures: "color" (default with the blue main colour) or "two" (default with any other main colour, so that the box colours do not clash with it)"""
    main = main.upper(); w = "#FFFFFF"; asked = main
    while 1.05 / (lum(main) + .05) < 5: main = mix(main, "#000000", .08)
    if main != asked: print("主色 %s 太浅，白字看不清，已加深为 %s" % (asked, main))
    blue = main == DEFAULT; figures = figures or ("color" if blue else "two"); h, l, s = colorsys.rgb_to_hls(*[int(main[i:i + 2], 16) / 255 for i in (1, 3, 5)]); vivid = "#" + "".join("%02X" % round(v * 255) for v in colorsys.hls_to_rgb(h, max(l, .32), s if s < .12 else max(.38, min(s, .52)))); m = lambda t: mix(vivid, w, t); red = min(hue(main), 1 - hue(main)) < .06 and lum(main) < .5 and main not in ("#000000",)
    T.update({"@main": main, "@accent": accent or ("#1F5FE0" if blue else m(.05)), "@line": "#86A9E6" if blue else m(.52), "@light": "#DCE8FB" if blue else m(.86), "@pale": "#F1F5FD" if blue else m(.945), "@hl": "#CFE0FD" if blue else m(.78),
        "@mark": "#9DB8F2" if blue else m(.6), "@key": ORANGE if red else "#C00000", "@band0": "#CBD9FA" if blue else m(.80), "@band1": "#EEF4FE" if blue else m(.94), "@foot0": "#C3D3F8" if blue else m(.77), "@foot1": "#E9F1FE" if blue else m(.92)})
    for i, (c, t) in enumerate(zip(("#CFE0F8", "#EAF4FD", "#F7FBFF", "#DEE8FB", "#C9D9F6"), (.86, .93, .985, .92, .85))): T["@bg%d" % i] = c if blue else m(t)
    T.update({"@ink": "#14182B", "@gray": "#4C566B", "@rule": "#A7AFBD", "@cap": "#2B3448"} if blue else {"@ink": "#1C1C1C", "@gray": "#555555", "@rule": "#ADADAD", "@cap": "#333333"})
    box = dict(b=("#DAE8FC", "#6C8EBF"), o=("#FFE6CC", "#D79B00"), g=("#D5E8D4", "#6FA35F"), r=("#F8CECC", "#B85450"), p=("#E1D5E7", "#9673A6"), y=("#FFF2CC", "#C9A93C"), k=("#F2F3F5", "#8A919C") if blue else ("#F2F2F2", "#8C8C8C"), w=("#FFFFFF", "#5B6472" if blue else "#5E5E5E"))
    own = (m(.80), m(.12)); two = figures == "two"
    if not blue: box["b"] = own
    if two: box.update({k: own for k in "bgpr"}); box.update({k: box["k"] for k in "oy"})
    for k, (f, s) in box.items(): T["@f" + k], T["@s" + k] = f, s
    T.update({"@frame": "#8FA3C4" if blue else m(.5), "@framebg": "#F7F9FC" if blue else m(.965), "@bd": "#2F5597" if blue else main, "@od": GRAY if two else "#B45F06", "@rd": "#B02A25", "@gd": main if two else "#3B7A2F"})
    T.update({"@p1": "#4C72B0" if blue else main, "@p2": "#8F8F8F" if two else "#DD8452", "@p3": m(.5) if two else "#55A868", "@p4": T["@key"], "@p5": "#8C8C8C", "@q1": "#4F4F4F" if two else "#DD8452", "@q2": "#8F8F8F" if two else "#55A868", "@q3": "#BDBDBD" if two else "#8C8C8C"})
    if "matplotlib.colors" in sys.modules:
        d = sys.modules["matplotlib.colors"].get_named_colors_mapping()
        for k in T: d[k] = hx(k)
use()
