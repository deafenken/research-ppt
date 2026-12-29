"""python3 preview.py deck.pptx out_folder [--pages 4,11] [--width 2800]
-> out_folder/p-01.jpg ... and sheet_1.jpg (six pages each). Use --pages with a larger --width to look at small text.
Works on a copy. Without 微软雅黑 the copy uses another Chinese font of similar width: line breaks are close, not identical. Needs LibreOffice, and poppler or the PyMuPDF package."""
import glob, os, re, shutil, subprocess, sys, tempfile, zipfile
from pathlib import Path
from PIL import Image
def fonts():
    """{family: [files]} for the fonts we can use, found by file name so that no extra tool is needed"""
    want = [("Microsoft YaHei", r"^(msyh|microsoft ?yahei|微软雅黑)"), ("Hiragino Sans GB", r"^hiragino sans gb"), ("Noto Sans CJK SC", r"^notosans(cjk|sc)"), ("Source Han Sans SC", r"^sourcehansans"), ("WenQuanYi Micro Hei", r"^wqy-microhei"), ("SimHei", r"^simhei"), ("Times New Roman", r"^(times( new roman.*)?|timesbd|timesi|timesbi)\.tt"), ("Liberation Serif", r"^liberationserif")]
    dirs = ["/System/Library/Fonts", "/Library/Fonts", "~/Library/Fonts", "/usr/share/fonts", "/usr/local/share/fonts", "~/.fonts", "~/.local/share/fonts", os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts"), os.path.join(os.environ.get("LOCALAPPDATA", "~"), "Microsoft/Windows/Fonts"), "/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts", "/Applications/Microsoft Word.app/Contents/Resources/DFonts"]; o = {}
    for d in map(os.path.expanduser, dirs):
        for r, _, F in os.walk(d) if os.path.isdir(d) else ():
            for f in F:
                for n, p in want:
                    if re.match(p, f.lower()) and f.lower().endswith((".ttf", ".ttc", ".otf")): o.setdefault(n, {}).setdefault(f, os.path.join(r, f))
    return {n: list(v.values()) for n, v in o.items()}
def office():
    for p in (shutil.which("soffice"), shutil.which("libreoffice"), "/Applications/LibreOffice.app/Contents/MacOS/soffice", r"C:\Program Files\LibreOffice\program\soffice.exe", r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if p and os.path.exists(p): return p
    raise SystemExit("没有找到 LibreOffice，无法预览。请安装后重试（libreoffice.org）")
def main(a):
    opt = lambda k, d: a[a.index(k) + 1] if k in a else d; src, out = a[:2]; W = int(opt("--width", 1400)); only = [int(v) for v in opt("--pages", "").split(",") if v]; os.makedirs(out, exist_ok=True); so = office(); tmp = tempfile.mkdtemp()
    try:
        F = fonts(); cn = next((n for n in ("Microsoft YaHei", "Hiragino Sans GB", "Noto Sans CJK SC", "Source Han Sans SC", "WenQuanYi Micro Hei", "SimHei") if n in F), None)
        if not cn: raise SystemExit("没有找到可用的中文字体，预览会全是方框。请安装微软雅黑或思源黑体")
        with zipfile.ZipFile(src) as x, zipfile.ZipFile(tmp + "/prev.pptx", "w", zipfile.ZIP_DEFLATED) as y:
            for i in x.infolist(): d = x.read(i.filename); y.writestr(i, d.replace("微软雅黑".encode(), cn.encode()) if cn != "Microsoft YaHei" and i.filename.endswith(".xml") else d)
        fd = tmp + "/lo/user/fonts"; os.makedirs(fd)  # a fresh LibreOffice profile may not see the system fonts, so give it copies
        for f in F[cn] + F.get("Times New Roman", F.get("Liberation Serif", [])): shutil.copy(f, fd)
        subprocess.run([so, "-env:UserInstallation=" + Path(tmp, "lo").as_uri(), "--headless", "--convert-to", "pdf", "--outdir", tmp, tmp + "/prev.pptx"], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300); pdf = tmp + "/prev.pdf"
        for f in glob.glob(glob.escape(out) + "/p-*.jpg") + glob.glob(glob.escape(out) + "/sheet_*.jpg"): os.remove(f)
        try: import fitz
        except ImportError: fitz = None
        if shutil.which("pdftoppm"):
            for n in only or [0]: subprocess.run(["pdftoppm", "-jpeg", "-scale-to-x", str(W), "-scale-to-y", "-1"] + (["-f", str(n), "-l", str(n)] if n else []) + [pdf, tmp + "/p"], check=True)
            for f in glob.glob(tmp + "/p-*.jpg"): shutil.move(f, "%s/p-%02d.jpg" % (out, int(re.findall(r"-(\d+)\.jpg", f)[0])))
            used = subprocess.run(["pdffonts", pdf], stdout=subprocess.PIPE).stdout.decode("utf8", "replace") if shutil.which("pdffonts") else ""
        elif fitz:
            doc = fitz.open(pdf); used = " ".join(f[3] for p in doc for f in p.get_fonts())
            for i, p in enumerate(doc, 1):
                if not only or i in only: q = p.get_pixmap(matrix=fitz.Matrix(W / p.rect.width, W / p.rect.width)); Image.frombytes("RGB", (q.width, q.height), q.samples).save("%s/p-%02d.jpg" % (out, i), quality=92)
        else: raise SystemExit("还需要 poppler（pdftoppm），或运行 pip install pymupdf")
        key = re.sub(r"\W", "", cn).lower()
        if used and key[:10] not in re.sub(r"\W", "", used).lower(): raise SystemExit("中文字体没有嵌入，图里会是方框。实际用到：" + used)
        P = sorted(glob.glob(glob.escape(out) + "/p-*.jpg"))
        for k in range(0, len(P), 6) if not only else ():
            I = [Image.open(f) for f in P[k:k + 6]]; h = round(970 * I[0].height / I[0].width); S = Image.new("RGB", (1955, (h + 16) * ((len(I) + 1) // 2) - 16), "#888888")
            for j, m in enumerate(I): S.paste(m.resize((970, h)), ((j % 2) * 985, (j // 2) * (h + 16)))
            S.save("%s/sheet_%d.jpg" % (out, k // 6 + 1), quality=92)
        print("%d 页，中文字体用的是 %s%s" % (len(P), cn, "" if cn == "Microsoft YaHei" else "（代替微软雅黑）"))
    finally: shutil.rmtree(tmp, ignore_errors=True)
if __name__ == "__main__": main(sys.argv[1:]) if len(sys.argv) > 2 else print(__doc__)
