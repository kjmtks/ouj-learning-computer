"""見本のファイルと docs/js/samples.js を作る．

使い方: uv run --with pillow --with python-docx tools/build_samples.py
16 × 16 の 7 の模様は docs/js/common.js の T.SEVEN から読む（同じ物を 2 か所に書かない）．
"""
import base64
import datetime
import io
import json
import random
import re
import zipfile
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
import docx

ROOT = Path(__file__).resolve().parent.parent
DOCS = ROOT / "docs"
FILES = DOCS / "files"
FILES.mkdir(parents=True, exist_ok=True)


def seven_rows():
    src = (DOCS / "js" / "common.js").read_text(encoding="utf-8")
    m = re.search(r"T\.SEVEN = \[(.*?)\];", src, re.S)
    rows = re.findall(r"'([.#+]{16})'", m.group(1))
    assert len(rows) == 16, rows
    return rows


def seven_values():
    vals = []
    for r in seven_rows():
        for c in r:
            vals.append(0 if c == "#" else 128 if c == "+" else 255)
    return vals


def grid_csv(values, size=16):
    lines = [",".join(str(v) for v in values[y * size:(y + 1) * size]) for y in range(size)]
    return ("\r\n".join(lines) + "\r\n").encode("ascii")


# ---- テキストの見本 ----
seven_csv = grid_csv(seven_values())
assert b"7" not in seven_csv  # 第4回の深いオチ: 7 の字は 1 つもない
(FILES / "seven-sample.csv").write_bytes(seven_csv)

# ---- ページの印（ブラウザーのタブの小さな絵）: 同じ 7 の模様を 2 倍に ----
icon = Image.new("RGB", (32, 32), (255, 255, 255))
for i, v in enumerate(seven_values()):
    x, y = i % 16, i // 16
    for dy in range(2):
        for dx in range(2):
            icon.putpixel((2 * x + dx, 2 * y + dy), (v, v, v))
_buf = io.BytesIO()
icon.save(_buf, format="PNG", optimize=True)
(DOCS / "favicon.png").write_bytes(_buf.getvalue())

postcode = "郵便番号\r\n7600000\r\n"
(FILES / "postcode-utf8.csv").write_bytes(postcode.encode("utf-8"))
(FILES / "postcode-utf8-bom.csv").write_bytes(b"\xef\xbb\xbf" + postcode.encode("utf-8"))
(FILES / "postcode-sjis.csv").write_bytes(postcode.encode("cp932"))

doc_text = "郵便番号は 760-0000 です。\r\nこれは見本の文書です。\r\n"
(FILES / "document.txt").write_bytes(doc_text.encode("utf-8"))


# ---- はがきの絵（PNG と JPEG） ----
def font(size):
    for name in ["C:/Windows/Fonts/YuGothB.ttc", "C:/Windows/Fonts/meiryob.ttc", "C:/Windows/Fonts/msgothic.ttc"]:
        try:
            return ImageFont.truetype(name, size)
        except OSError:
            pass
    return ImageFont.load_default()


W, H = 720, 280
FRAME = (235, 85, 25)
INK = (25, 25, 25)
X0, BW, BH, BY, STEP = 59, 72, 104, 110, 82
boxes = [(X0 + i * STEP, BY) for i in range(3)] + [(X0 + 3 * STEP + 38 + i * STEP, BY) for i in range(4)]

img = Image.new("RGB", (W, H), (255, 255, 255))
d = ImageDraw.Draw(img)
d.text((X0, 34), "郵便はがき", fill=FRAME, font=font(32))
for (x, y) in boxes:
    d.rectangle([x, y, x + BW, y + BH], outline=FRAME, width=4)
hx = X0 + 2 * STEP + BW
d.line([(hx + 14, BY + BH // 2), (hx + 34, BY + BH // 2)], fill=FRAME, width=4)

DIGITS = {
    "7": [[(0.12, 0.14), (0.5, 0.11), (0.88, 0.12), (0.7, 0.42), (0.55, 0.68), (0.45, 0.92)]],
    "6": [[(0.72, 0.08), (0.5, 0.22), (0.32, 0.45), (0.22, 0.68), (0.3, 0.88), (0.52, 0.95), (0.74, 0.84), (0.78, 0.64), (0.6, 0.5), (0.4, 0.52), (0.25, 0.66)]],
}
import math
DIGITS["0"] = [[(0.5 + 0.34 * math.cos(-math.pi / 2 + 2 * math.pi * k / 16), 0.5 + 0.44 * math.sin(-math.pi / 2 + 2 * math.pi * k / 16)) for k in range(18)]]


def smooth(pts, steps=8):
    """中点を通る 2 次曲線（ブラウザの quadraticCurveTo と同じ形）を折れ線にする"""
    out = [pts[0]]
    cur = pts[0]
    for k in range(1, len(pts) - 1):
        ctrl = pts[k]
        end = ((pts[k][0] + pts[k + 1][0]) / 2, (pts[k][1] + pts[k + 1][1]) / 2)
        for s in range(1, steps + 1):
            t = s / steps
            x = (1 - t) ** 2 * cur[0] + 2 * (1 - t) * t * ctrl[0] + t * t * end[0]
            y = (1 - t) ** 2 * cur[1] + 2 * (1 - t) * t * ctrl[1] + t * t * end[1]
            out.append((x, y))
        cur = end
    out.append(pts[-1])
    return out


rnd = random.Random(7600000)
for n, ch in enumerate("7600000"):
    bx, by = boxes[n]
    sx = 0.92 + rnd.random() * 0.12
    ox = (rnd.random() - 0.5) * 0.08
    oy = (rnd.random() - 0.5) * 0.06
    for line in DIGITS[ch]:
        pts = []
        for (u, v) in line:
            uu = 0.5 + (u - 0.5) * sx + ox + (rnd.random() - 0.5) * 0.05
            vv = 0.5 + (v - 0.5) * sx + oy + (rnd.random() - 0.5) * 0.05
            pts.append((bx + 12 + uu * (BW - 24), by + 12 + vv * (BH - 24)))
        path = smooth(pts)
        d.line(path, fill=INK, width=7, joint="curve")
        for p in (path[0], path[-1]):
            d.ellipse([p[0] - 3.5, p[1] - 3.5, p[0] + 3.5, p[1] + 3.5], fill=INK)

png = io.BytesIO()
img.save(png, format="PNG", optimize=True)
(FILES / "photo.png").write_bytes(png.getvalue())
jpg = io.BytesIO()
img.save(jpg, format="JPEG", quality=85)
(FILES / "photo.jpg").write_bytes(jpg.getvalue())

# ---- Word の文書（作成者などの記録を空にする） ----
document = docx.Document()
document.add_paragraph("郵便番号は 760-0000 です。")
document.add_paragraph("これは見本の文書です。")
cp = document.core_properties
fixed = datetime.datetime(2026, 12, 15, 0, 0, 0)
cp.author = ""
cp.last_modified_by = ""
cp.title = ""
cp.subject = ""
cp.keywords = ""
cp.comments = ""
cp.category = ""
cp.created = fixed
cp.modified = fixed
cp.last_printed = fixed
cp.revision = 1
buf = io.BytesIO()
document.save(buf)
# zip の中の時刻をそろえ，作るたびに同じバイトになるようにする
src = zipfile.ZipFile(io.BytesIO(buf.getvalue()))
out = io.BytesIO()
with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
    for info in src.infolist():
        data = src.read(info.filename)
        zi = zipfile.ZipInfo(info.filename, date_time=(2026, 12, 15, 0, 0, 0))
        zi.compress_type = zipfile.ZIP_DEFLATED
        z.writestr(zi, data)
(FILES / "document.docx").write_bytes(out.getvalue())

# ---- samples.js（file:// でも開けるように，ページの中に置く） ----
SAMPLES = [
    ("えがいた数字の見本.csv", "seven-sample.csv"),
    ("郵便番号_UTF-8.csv", "postcode-utf8.csv"),
    ("郵便番号_UTF-8_BOM付き.csv", "postcode-utf8-bom.csv"),
    ("郵便番号_Shift_JIS.csv", "postcode-sjis.csv"),
    ("写真の見本.png", "photo.png"),
    ("写真の見本.jpg", "photo.jpg"),
    ("文書の見本.docx", "document.docx"),
    ("文書の見本.txt", "document.txt"),
]
items = []
for label, fname in SAMPLES:
    b64 = base64.b64encode((FILES / fname).read_bytes()).decode("ascii")
    items.append("  { name: %s, b64: '%s' }" % (json.dumps(label, ensure_ascii=False), b64))
js = "/* 見本のファイル（tools/build_samples.py が作る．手で直さない） */\nwindow.TAIKEN_SAMPLES = [\n" + ",\n".join(items) + "\n];\n"
(DOCS / "js" / "samples.js").write_text(js, encoding="utf-8", newline="\n")

for label, fname in SAMPLES:
    p = FILES / fname
    print(f"{fname:24s} {p.stat().st_size:7d} bytes  first: {list(p.read_bytes()[:8])}")
print("samples.js", (DOCS / "js" / "samples.js").stat().st_size, "bytes")
