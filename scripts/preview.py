"""python3 preview.py deck.pptx out_folder   -> out_folder/p-01.jpg ... and sheet_1.jpg (six pages each)
Works on a copy. If 微软雅黑 is not installed, the copy uses another Chinese font of similar width, so line breaks are close but not identical to PowerPoint."""
import glob, os, shutil, subprocess, sys, tempfile, zipfile
from PIL import Image
src, out = sys.argv[1:3]; os.makedirs(out, exist_ok=True); tmp = tempfile.mkdtemp(); fonts = subprocess.run(["fc-list", ":", "file", "family"], capture_output=True, text=True).stdout
sub = None if ("Microsoft YaHei" in fonts or "微软雅黑" in fonts) else next((n for n in ("Hiragino Sans GB", "Noto Sans CJK SC", "Source Han Sans SC", "WenQuanYi Micro Hei") if n in fonts), None)
with zipfile.ZipFile(src) as a, zipfile.ZipFile(tmp + "/prev.pptx", "w", zipfile.ZIP_DEFLATED) as b:
    for i in a.infolist(): d = a.read(i.filename); b.writestr(i, d.replace("微软雅黑".encode(), sub.encode()) if sub and i.filename.endswith(".xml") else d)
# a fresh LibreOffice profile on macOS does not see system fonts, so link the needed ones into it
os.makedirs(tmp + "/lo/user/fonts")
for l in fonts.splitlines():
    f = l.split(":")[0]
    if (sub or "Microsoft YaHei") in l or "Times New Roman" in l:
        if not os.path.exists(q := f"{tmp}/lo/user/fonts/{os.path.basename(f)}"): os.symlink(f, q)
soffice = shutil.which("soffice") or "/Applications/LibreOffice.app/Contents/MacOS/soffice"
subprocess.run([soffice, f"-env:UserInstallation=file://{tmp}/lo", "--headless", "--convert-to", "pdf", "--outdir", tmp, tmp + "/prev.pptx"], check=True, capture_output=True)
used = subprocess.run(["pdffonts", tmp + "/prev.pdf"], capture_output=True, text=True).stdout.replace("-", "").replace(" ", "")
if (sub or "Microsoft YaHei").replace(" ", "") not in used: sys.exit("Chinese font was not embedded, so the preview would show boxes. Fonts used:\n" + used)
[os.remove(f) for f in glob.glob(out + "/p-*.jpg") + glob.glob(out + "/sheet_*.jpg")]; subprocess.run(["pdftoppm", "-jpeg", "-scale-to-x", "1400", "-scale-to-y", "-1", tmp + "/prev.pdf", out + "/p"], check=True)
P = sorted(glob.glob(out + "/p-*.jpg"))
for k in range(0, len(P), 6):
    S = Image.new("RGB", (1955, 562 * ((len(P[k:k + 6]) + 1) // 2) - 16), "#888888")
    for j, f in enumerate(P[k:k + 6]): S.paste(Image.open(f).resize((970, 546)), ((j % 2) * 985, (j // 2) * 562))
    S.save(f"{out}/sheet_{k // 6 + 1}.jpg", quality=92)
shutil.rmtree(tmp); print(len(P), "pages; preview font:", sub or "微软雅黑")
