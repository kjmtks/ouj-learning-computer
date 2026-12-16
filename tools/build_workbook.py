"""演習ブック（学習するコンピュータ_演習.xlsx）を作る．

使い方: uv run --with openpyxl tools/build_workbook.py [出力先]
既定の出力先は tools/out/workbook-raw.xlsx．この後 tools/finish_workbook.ps1 が Excel で計算して保存し，
作成者などの記録を消して docs/files/learning-computer-workbook.xlsx に置く．
決まり: Excel 2016 以降の Windows と Mac にある関数だけ（2013 年より後の関数は _xlfn. を付けて書く）．
入力するセルは薄い黄色で保護を外し，ほかはシートの保護（パスワードなし）で守る．
"""
import re
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import ColorScaleRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parent.parent
OUT = Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / "tools" / "out" / "workbook-raw.xlsx"
OUT.parent.mkdir(parents=True, exist_ok=True)

FONT = "游ゴシック"
YELLOW = PatternFill("solid", fgColor="FFF2CC")
HEAD = PatternFill("solid", fgColor="DDEBF7")
GRAY = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="999999")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def seven_values():
    src = (ROOT / "docs" / "js" / "common.js").read_text(encoding="utf-8")
    rows = re.findall(r"'([.#+]{16})'", re.search(r"T\.SEVEN = \[(.*?)\];", src, re.S).group(1))
    assert len(rows) == 16
    return [[0 if c == "#" else 128 if c == "+" else 255 for c in r] for r in rows]


def font(size=12, bold=False, color=None):
    return Font(name=FONT, size=size, bold=bold, color=color)


def put(ws, ref, value=None, size=12, bold=False, fill=None, align=None, border=False, wrap=False, color=None, numfmt=None):
    c = ws[ref]
    c.value = value
    c.font = font(size, bold, color)
    if fill is not None:
        c.fill = fill
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    if border:
        c.border = BORDER
    if numfmt:
        c.number_format = numfmt
    return c


def inp(ws, ref, value=None, size=12, align="center"):
    c = put(ws, ref, value, size=size, fill=YELLOW, align=align, border=True)
    c.protection = Protection(locked=False)
    return c


def merge_input(ws, rng):
    ws.merge_cells(rng)
    for row in ws[rng]:
        for c in row:
            c.protection = Protection(locked=False)


def title(ws, text, sub=None):
    put(ws, "A1", text, size=16, bold=True)
    ws.row_dimensions[1].height = 30
    if sub:
        put(ws, "A2", sub, size=12)


def widths(ws, spec):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w


def protect(ws, zoom):
    ws.protection.sheet = True
    ws.sheet_view.zoomScale = zoom


def gray_scale(ws, rng, top_left):
    ws.conditional_formatting.add(rng, ColorScaleRule(start_type="num", start_value=0, start_color="FF000000",
                                                      end_type="num", end_value=255, end_color="FFFFFFFF"))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f"AND(ISNUMBER({top_left}),{top_left}<128)"], font=Font(color="FFFFFFFF")))


wb = Workbook()

# ---------------- はじめに ----------------
ws = wb.active
ws.title = "はじめに"
title(ws, "学習するコンピュータの基礎　演習ブック", "放送大学 面接授業（2026 年度 第 2 学期，香川学習センター）の演習で使うファイルです．")
lines = [
    "使い方",
    "・薄い黄色のセルに打ち込みます．ほかのセルは，うっかり消さないように書き換えられなくしてあります．",
    "・上に黄色の帯（保護されたビュー）が出ていたら，帯の右の「編集を有効にする」を押してください．",
    "・式は = から打ちます．日本語入力をオフにしておくと，Enter を 1 回押すだけで決まります（Windows は「半角／全角」キー，Mac は「英数」キー）．",
    "・間違えたら，Ctrl キーを押しながら Z（Mac は command キーと Z）で元に戻せます．",
    "・下のタブでシートを切り替えます．",
]
for i, t in enumerate(lines):
    put(ws, f"A{4 + i}", t, size=12, bold=(i == 0))
r0 = 11
for j, h in enumerate(["シート", "回", "すること"]):
    put(ws, f"{'ABC'[j]}{r0}", h, bold=True, fill=HEAD, border=True)
sheets = [
    ("1-1 はじめの確かめ", "第1回", "式を打って，答えが出るか確かめる"),
    ("2-1 2進と10進", "第2回", "10 進の数を 2 進に，2 進の数を 10 進に"),
    ("2-2 0.1を足す", "第2回", "0.1 などを 1000 回足した値を見る"),
    ("2-3 足し算", "第2回", "2 進の足し算と繰り上がり"),
    ("3-1 文字の番号", "第3回", "字の番号を見る"),
    ("3-2 数で絵を描く", "第3回", "数を打ち換えて絵を描く"),
    ("3-3 画像の計算", "第3回", "3-2 の絵を反転，明るく，ぼかし"),
    ("4-1 CSVを開く", "第4回", "CSV のファイルを開いて，見えたものを書く"),
]
for i, (s, kai, what) in enumerate(sheets):
    put(ws, f"A{r0 + 1 + i}", s, border=True)
    put(ws, f"B{r0 + 1 + i}", kai, border=True, align="center")
    put(ws, f"C{r0 + 1 + i}", what, border=True)
put(ws, f"A{r0 + 10}", "保護を外すとき（ふつうは要りません）: 校閲 → シート保護の解除（パスワードはありません）．", size=11, color="555555")
widths(ws, {"A": 26, "B": 10, "C": 46})
protect(ws, 130)

# ---------------- 1-1 はじめの確かめ ----------------
ws = wb.create_sheet("1-1 はじめの確かめ")
title(ws, "1-1 はじめの確かめ（第1回）")
put(ws, "A3", "黄色のセルに =1+1 と打って，Enter キーを押してください．")
put(ws, "A5", "ここに打つ →", align="right")
inp(ws, "B5")
put(ws, "C5", '=IF(B5="","",IF(B5=2,"できました．2 になりました","2 になりませんでした．先頭に = を付けて打ったか確かめてください"))', bold=True)
put(ws, "A7", "もう 1 つ: =7*8 と打ってください（* は掛け算の記号）．")
put(ws, "A9", "ここに打つ →", align="right")
inp(ws, "B9")
put(ws, "C9", '=IF(B9="","",IF(B9=56,"できました．56 になりました","56 になりませんでした．先頭に = を付けて打ったか確かめてください"))', bold=True)
put(ws, "A11", "セルを選ぶと，上の数式バーに式が見えます．セルに見えているのは式の答えです．", size=11, color="555555")
widths(ws, {"A": 16, "B": 12, "C": 70})
for r in (5, 9):
    ws.row_dimensions[r].height = 30
protect(ws, 150)

# ---------------- 2-1 2進と10進 ----------------
ws = wb.create_sheet("2-1 2進と10進")
title(ws, "2-1 2 進と 10 進（第2回）")
put(ws, "A3", "① 10 進の数を 2 で割っていき，余りを下から並べると 2 進になります．", bold=True)
put(ws, "A5", "10 進の数（0 から 255）→", align="right")
inp(ws, "B5", 13)
dv = DataValidation(type="whole", operator="between", formula1="0", formula2="255", showErrorMessage=True,
                    errorTitle="入れられない数です", error="0 から 255 までの整数を入れてください．")
ws.add_data_validation(dv)
dv.add("B5")
for j, h in enumerate(["割る数", "2 で割った商", "余り"]):
    put(ws, f"{'BCD'[j]}7", h, bold=True, fill=HEAD, border=True, align="center")
put(ws, "A7", "", fill=HEAD, border=True)
for k in range(8):
    r = 8 + k
    put(ws, f"A{r}", f"{k + 1} 回目", border=True, align="center")
    put(ws, f"B{r}", "=B5" if k == 0 else f"=C{r - 1}", border=True, align="center")
    put(ws, f"C{r}", f"=INT(B{r}/2)", border=True, align="center")
    put(ws, f"D{r}", f"=MOD(B{r},2)", border=True, align="center", bold=True)
put(ws, "A17", "余りを下から並べると →", align="right")
put(ws, "B17", "=D15&D14&D13&D12&D11&D10&D9&D8", bold=True, size=14, align="center", fill=GRAY, border=True)
put(ws, "A18", "DEC2BIN で 2 進にすると →", align="right")
put(ws, "B18", "=DEC2BIN(B5,8)", bold=True, size=14, align="center", fill=GRAY, border=True)
put(ws, "C18", '=IF(B17=B18,"同じです","違います")')
put(ws, "A19", "DEC2HEX で 16 進にすると →", align="right")
put(ws, "B19", "=DEC2HEX(B5,2)", bold=True, size=14, align="center", fill=GRAY, border=True)

put(ws, "A21", "② 桁には限りがあります．", bold=True)
put(ws, "A22", "DEC2BIN で 2 進にする数 →", align="right")
inp(ws, "B22", 512)
put(ws, "C22", "=DEC2BIN(B22)", bold=True, size=14, align="center", fill=GRAY, border=True)
put(ws, "A23", "DEC2BIN で 2 進にできるのは 511 までと決まっています．#NUM! は「この数は扱えない」という印です．511 を入れるとどうなるでしょう．", size=11, color="555555")

put(ws, "A25", "③ 2 進の数を 10 進に: 各桁に重みを掛けて足します．", bold=True)
put(ws, "A26", "2 進の各桁（0 か 1）→", align="right")
bits = [0, 0, 0, 0, 1, 1, 0, 1]
dv01 = DataValidation(type="list", formula1='"0,1"', allow_blank=True, showErrorMessage=True,
                      errorTitle="入れられない数です", error="0 か 1 を入れてください．")
ws.add_data_validation(dv01)
for j in range(8):
    col = get_column_letter(2 + j)
    inp(ws, f"{col}26", bits[j], size=14)
    dv01.add(f"{col}26")
    put(ws, f"{col}27", 2 ** (7 - j), align="center", border=True)
    put(ws, f"{col}28", f"={col}26*{col}27", align="center", border=True)
put(ws, "A27", "重み →", align="right")
put(ws, "A28", "桁 × 重み →", align="right")
put(ws, "A29", "合計（10 進）→", align="right")
put(ws, "B29", "=SUMPRODUCT(B26:I26,B27:I27)", bold=True, size=14, align="center", fill=GRAY, border=True)
put(ws, "A30", "BIN2DEC で確かめると →", align="right")
put(ws, "B30", "=BIN2DEC(B26&C26&D26&E26&F26&G26&H26&I26)", bold=True, size=14, align="center", fill=GRAY, border=True)
widths(ws, {"A": 36, "B": 14, "C": 14, "D": 9, "E": 9, "F": 9, "G": 9, "H": 9, "I": 9})
ws.row_dimensions[23].height = 36
ws["A23"].alignment = Alignment(wrap_text=False, vertical="center")
protect(ws, 120)

# ---------------- 2-2 0.1を足す ----------------
ws = wb.create_sheet("2-2 0.1を足す")
title(ws, "2-2 0.1 を足していく（第2回）")
put(ws, "A3", "右の表は，0 から始めて 0.1 を 1000 回足していった値です．")
put(ws, "A5", "10 回足した値（画面の表示）", border=True)
put(ws, "B5", "=F13", bold=True, size=14, align="center", fill=GRAY, border=True)
put(ws, "A6", "10 回足した値は 1 と等しいか", border=True)
put(ws, "B6", '=IF(F13=1,"等しい","等しくない")', bold=True, size=14, align="center", fill=GRAY, border=True)
put(ws, "A8", "1000 回足した値（画面の表示）", border=True)
put(ws, "B8", "=F1003", bold=True, size=14, align="center", fill=GRAY, border=True)
put(ws, "A9", "1000 回足した値は 100 と等しいか", border=True)
put(ws, "B9", '=IF(F1003=100,"等しい","等しくない")', bold=True, size=14, align="center", fill=GRAY, border=True)
put(ws, "A10", "小数点以下 13 桁まで見ると", border=True)
put(ws, "B10", '=TEXT(F1003,"0.0000000000000")', bold=True, size=14, align="center", fill=GRAY, border=True)
put(ws, "A11", "100 との差", border=True)
put(ws, "B11", "=F1003-100", bold=True, size=14, align="center", fill=GRAY, border=True)
put(ws, "A13", "自分で =F1003=100 と打ってみる →", align="right")
inp(ws, "B13", size=14)
put(ws, "A14", "TRUE は「等しい」，FALSE は「等しくない」という意味です．", size=11, color="555555")
# 足す数を変えて 1000 回足す（第2回の #halfdo で 0.5 を打つ．空のうちは何も出さない）
put(ws, "A16", "足す数を変えて，1000 回足す", bold=True)
put(ws, "A17", "足す数 →", align="right")
inp(ws, "B17", size=14)
dvs = DataValidation(type="decimal", operator="between", formula1="-1000", formula2="1000", showErrorMessage=True,
                     errorTitle="入れられない数です", error="-1000 から 1000 までの数を入れてください．")
ws.add_data_validation(dvs)
dvs.add("B17")
put(ws, "A18", "1000 回足した値（画面の表示）", border=True)
put(ws, "B18", '=IF(B17="","",I1003)', bold=True, size=14, align="center", fill=GRAY, border=True)
put(ws, "A19", '=IF(B17="","足す数の 1000 倍と等しいか","1000 回足した値は "&B17*1000&" と等しいか")', border=True)
put(ws, "B19", '=IF(B17="","",IF(I1003=B17*1000,"等しい","等しくない"))', bold=True, size=14, align="center", fill=GRAY, border=True)
put(ws, "A20", "小数点以下 13 桁まで見ると", border=True)
put(ws, "B20", '=IF(B17="","",TEXT(I1003,"0.0000000000000"))', bold=True, size=14, align="center", fill=GRAY, border=True)
put(ws, "A21", '=IF(B17="","足す数の 1000 倍との差",B17*1000&" との差")', border=True)
put(ws, "B21", '=IF(B17="","",I1003-B17*1000)', bold=True, size=14, align="center", fill=GRAY, border=True)
put(ws, "A22", "右の表の I 列に，足す数を 1000 回足していった値が入ります．", size=11, color="555555")
for j, h in enumerate(["回数", "合計", "小数点以下 13 桁"]):
    put(ws, f"{'EFG'[j]}3", h, bold=True, fill=HEAD, border=True, align="center")
put(ws, "I3", "足す数を変えた合計", bold=True, fill=HEAD, border=True, align="center")
for k in range(1000):
    r = 4 + k
    put(ws, f"E{r}", k + 1, align="center")
    put(ws, f"F{r}", 0.1 if k == 0 else f"=F{r - 1}+0.1", align="right")
    put(ws, f"G{r}", f'=TEXT(F{r},"0.0000000000000")', align="right")
    put(ws, f"I{r}", '=IF($B$17="","",$B$17)' if k == 0 else f'=IF($B$17="","",I{r - 1}+$B$17)', align="right")
ws.freeze_panes = "A4"
widths(ws, {"A": 38, "B": 27, "C": 3, "D": 3, "E": 8, "F": 14, "G": 22, "H": 3, "I": 20})
protect(ws, 120)

# ---------------- 2-3 足し算 ----------------
ws = wb.create_sheet("2-3 足し算")
title(ws, "2-3 2 進の足し算（第2回）")
put(ws, "A3", "① 1 桁: A と B に 0 か 1 を入れます．", bold=True)
put(ws, "A5", "A →", align="right")
inp(ws, "B5", 1, size=14)
put(ws, "A6", "B →", align="right")
inp(ws, "B6", 1, size=14)
put(ws, "A7", "合計（A ＋ B）", border=True)
put(ws, "B7", "=B5+B6", align="center", border=True, size=14)
put(ws, "A8", "繰り上がり（合計が 2 以上なら 1）", border=True)
put(ws, "B8", "=IF(B7>=2,1,0)", align="center", border=True, size=14, bold=True)
put(ws, "A9", "その桁（合計が 2 以上なら 合計 − 2）", border=True)
put(ws, "B9", "=IF(B7>=2,B7-2,B7)", align="center", border=True, size=14, bold=True)
put(ws, "A10", "2 進の答え（繰り上がり，その桁）", border=True)
put(ws, "B10", "=B8&B9", align="center", border=True, size=14, bold=True, fill=GRAY)
put(ws, "A11", "B8 の式は =IF(B7>=2,1,0) です．セルを選ぶと，上の数式バーに見えます．", size=11, color="555555")

put(ws, "A13", "② 2 桁: 1 の位の繰り上がりを 2 の位へ送ります．", bold=True)
put(ws, "B14", "2 の位", bold=True, fill=HEAD, border=True, align="center")
put(ws, "C14", "1 の位", bold=True, fill=HEAD, border=True, align="center")
put(ws, "A15", "A →", align="right")
inp(ws, "B15", 1, size=14)
inp(ws, "C15", 1, size=14)
put(ws, "A16", "B →", align="right")
inp(ws, "B16", 0, size=14)
inp(ws, "C16", 1, size=14)
put(ws, "A17", "下の位からの繰り上がり", border=True)
put(ws, "B17", "=C19", align="center", border=True, size=14)
put(ws, "C17", 0, align="center", border=True, size=14)
put(ws, "A18", "合計", border=True)
put(ws, "B18", "=B15+B16+B17", align="center", border=True, size=14)
put(ws, "C18", "=C15+C16+C17", align="center", border=True, size=14)
put(ws, "A19", "上の位への繰り上がり", border=True)
put(ws, "B19", "=IF(B18>=2,1,0)", align="center", border=True, size=14, bold=True)
put(ws, "C19", "=IF(C18>=2,1,0)", align="center", border=True, size=14, bold=True)
put(ws, "A20", "その桁", border=True)
put(ws, "B20", "=IF(B18>=2,B18-2,B18)", align="center", border=True, size=14, bold=True)
put(ws, "C20", "=IF(C18>=2,C18-2,C18)", align="center", border=True, size=14, bold=True)
put(ws, "A21", "2 進の答え（3 桁）", border=True)
put(ws, "B21", "=B19&B20&C20", align="center", border=True, size=14, bold=True, fill=GRAY)
put(ws, "A23", "10 進で確かめる: A ＋ B", border=True)
put(ws, "B23", "=(B15*2+C15)+(B16*2+C16)", align="center", border=True, size=14)
put(ws, "A24", "答えを 10 進にすると", border=True)
put(ws, "B24", "=B19*4+B20*2+C20", align="center", border=True, size=14)
put(ws, "A25", "同じか", border=True)
put(ws, "B25", '=IF(B23=B24,"同じ","違う")', align="center", border=True, size=14, bold=True)
dv01 = DataValidation(type="list", formula1='"0,1"', allow_blank=True, showErrorMessage=True,
                      errorTitle="入れられない数です", error="0 か 1 を入れてください．")
ws.add_data_validation(dv01)
for ref in ("B5", "B6", "B15", "C15", "B16", "C16"):
    dv01.add(ref)
widths(ws, {"A": 40, "B": 14, "C": 14})
protect(ws, 130)

# ---------------- 3-1 文字の番号 ----------------
ws = wb.create_sheet("3-1 文字の番号")
title(ws, "3-1 文字の番号（第3回）")
put(ws, "A3", "黄色のセルに 1 字ずつ打つと，その字の番号（Unicode の番号）が出ます．")
for j, h in enumerate(["字", "番号（10 進）", "番号（16 進）"]):
    put(ws, f"{'ABC'[j]}5", h, bold=True, fill=HEAD, border=True, align="center")
start_chars = ["7", "あ", "A", "７"]
for k in range(10):
    r = 6 + k
    inp(ws, f"A{r}", start_chars[k] if k < len(start_chars) else None, size=16)
    put(ws, f"B{r}", f'=IF(A{r}="","",_xlfn.UNICODE(A{r}))', align="center", border=True, size=14)
    put(ws, f"C{r}", f'=IF(A{r}="","",DEC2HEX(_xlfn.UNICODE(A{r})))', align="center", border=True, size=14)
put(ws, "D6", "← 半角の 7", size=11, color="555555")
put(ws, "D9", "← 全角の ７（半角の 7 とは別の字）", size=11, color="555555")
put(ws, "D10", "← 空いている所に，自分の名前の字を 1 字ずつ打ってみましょう", size=11, color="555555")
put(ws, "A17", "番号から字に", bold=True)
put(ws, "A18", "番号", bold=True, fill=HEAD, border=True, align="center")
put(ws, "B18", "字", bold=True, fill=HEAD, border=True, align="center")
inp(ws, "A19", 12354, size=14)
put(ws, "B19", '=IF(A19="","",_xlfn.UNICHAR(A19))', align="center", border=True, size=16)
put(ws, "A21", "Excel の =UNICODE(\"あ\") で字の番号が，=UNICHAR(12354) で番号の字が出ます．", size=11, color="555555")
widths(ws, {"A": 14, "B": 18, "C": 18, "D": 50})
protect(ws, 140)

# ---------------- 3-2 数で絵を描く ----------------
ws = wb.create_sheet("3-2 数で絵を描く")
title(ws, "3-2 数で絵を描く（第3回）")
put(ws, "A2", "マスの数（0 から 255）を打ち換えると，色が変わります．0 は黒，128 は灰，255 は白．", size=12)
seven = seven_values()
for y in range(16):
    ws.row_dimensions[4 + y].height = 24
    for x in range(16):
        ref = f"{get_column_letter(3 + x)}{4 + y}"
        c = inp(ws, ref, seven[y][x], size=9)
        c.border = Border(left=Side(style="hair", color="BBBBBB"), right=Side(style="hair", color="BBBBBB"),
                          top=Side(style="hair", color="BBBBBB"), bottom=Side(style="hair", color="BBBBBB"))
dv = DataValidation(type="whole", operator="between", formula1="0", formula2="255", showErrorMessage=True,
                    errorTitle="入れられない数です", error="0 から 255 までの整数を入れてください．")
ws.add_data_validation(dv)
dv.add("C4:R19")
gray_scale(ws, "C4:R19", "C4")
put(ws, "T4", "マスの数の個数")
put(ws, "T5", "=COUNT(C4:R19)", bold=True, size=16, align="center", fill=GRAY, border=True)
put(ws, "T7", "このマスの絵は，3-3 のシートの計算に使われます．", size=11, color="555555")
widths(ws, {"A": 2, "B": 2, "S": 3, "T": 20})
for x in range(16):
    ws.column_dimensions[get_column_letter(3 + x)].width = 4.6
protect(ws, 100)

# ---------------- 3-3 画像の計算 ----------------
ws = wb.create_sheet("3-3 画像の計算")
title(ws, "3-3 画像の計算（第3回）")
put(ws, "A2", "3-2 のシートの絵に計算をします．黄色のセルの数を変えると，絵が変わります．", size=12)
SRC = "'3-2 数で絵を描く'"
CELL_W = 3.6
blocks = {
    "orig": (5, 2),      # 行 5〜20，列 B〜Q
    "invert": (5, 19),   # 列 S〜AH
    "bright": (26, 2),
    "blur": (26, 19),
    "bw": (47, 2),
}
PAD_ROW0, PAD_COL0 = 4, 53  # ぼかし用の白で縁取った 18 × 18（BA4:BR21，隠す）


def block_ref(name, dy, dx):
    r0, c0 = blocks[name]
    return f"{get_column_letter(c0 + dx)}{r0 + dy}"


def small(ws, ref, value):
    c = ws[ref]
    c.value = value
    c.font = font(8)
    c.alignment = Alignment(horizontal="center", vertical="center")


for dy in range(16):
    for dx in range(16):
        o = block_ref("orig", dy, dx)
        small(ws, o, f"={SRC}!{get_column_letter(3 + dx)}{4 + dy}")
        small(ws, block_ref("invert", dy, dx), f"=255-{o}")
        small(ws, block_ref("bright", dy, dx), f"=MAX(0,MIN(255,{o}+$F$24))")
        small(ws, block_ref("bw", dy, dx), f"=IF({o}>=$F$45,255,0)")
        # 縁取りの中の同じ位置（中身）
        ws[f"{get_column_letter(PAD_COL0 + 1 + dx)}{PAD_ROW0 + 1 + dy}"].value = f"={o}"
        tl = f"{get_column_letter(PAD_COL0 + dx)}{PAD_ROW0 + dy}"
        br = f"{get_column_letter(PAD_COL0 + 2 + dx)}{PAD_ROW0 + 2 + dy}"
        small(ws, block_ref("blur", dy, dx),
              f"=IF(SUM($AJ$27:$AL$29)=0,{o},MAX(0,MIN(255,ROUND(SUMPRODUCT({tl}:{br},$AJ$27:$AL$29)/SUM($AJ$27:$AL$29),0))))")
for k in range(18):
    for (r, c) in ((PAD_ROW0, PAD_COL0 + k), (PAD_ROW0 + 17, PAD_COL0 + k), (PAD_ROW0 + k, PAD_COL0), (PAD_ROW0 + k, PAD_COL0 + 17)):
        ws.cell(row=r, column=c).value = 255
for c in range(PAD_COL0, PAD_COL0 + 18):
    ws.column_dimensions[get_column_letter(c)].hidden = True

for name, (r0, c0) in blocks.items():
    rng = f"{get_column_letter(c0)}{r0}:{get_column_letter(c0 + 15)}{r0 + 15}"
    gray_scale(ws, rng, f"{get_column_letter(c0)}{r0}")
for r in list(range(5, 21)) + list(range(26, 42)) + list(range(47, 63)):
    ws.row_dimensions[r].height = 20
for c in range(2, 35):
    ws.column_dimensions[get_column_letter(c)].width = CELL_W
widths(ws, {"A": 2, "R": 2, "AI": 2, "AJ": 6, "AK": 6, "AL": 6, "AM": 20})

put(ws, "B4", "元の絵（3-2 のシートの絵）", bold=True)
put(ws, "S4", "反転: 255 − 明るさ", bold=True)
put(ws, "B23", "明るく: 明るさ ＋ 足す数（0 から 255 に収める）", bold=True)
put(ws, "B24", "足す数 →")
inp(ws, "F24", 80)
merge_input(ws, "F24:H24")
put(ws, "S23", "ぼかし: 周りの 9 マスに重みを掛けて足し，重みの合計で割る", bold=True)
put(ws, "S24", "（重みの表は右）", size=11, color="555555")
put(ws, "AJ25", "ぼかしの重み", bold=True)
put(ws, "AJ26", "（黄色の数を変えられます）", size=10, color="555555")
for rr in range(27, 30):
    for cc in ("AJ", "AK", "AL"):
        inp(ws, f"{cc}{rr}", 1)
put(ws, "AJ31", "重みの合計 →")
put(ws, "AM31", "=SUM(AJ27:AL29)", bold=True, align="center", fill=GRAY, border=True)
put(ws, "AJ33", "真ん中だけ 1，ほかを 0 にすると？", size=10, color="555555")
put(ws, "AJ34", "真ん中を 9，ほかを −1 にすると？", size=10, color="555555")
put(ws, "B44", "白と黒だけ: 境目以上は白 255，それより小さいと黒 0", bold=True)
put(ws, "B45", "境目 →")
inp(ws, "F45", 128)
merge_input(ws, "F45:H45")
dvw = DataValidation(type="whole", operator="between", formula1="-255", formula2="255", showErrorMessage=True,
                     errorTitle="入れられない数です", error="-255 から 255 までの整数を入れてください．")
ws.add_data_validation(dvw)
dvw.add("F24")
dvw.add("F45")
dvk = DataValidation(type="whole", operator="between", formula1="-9", formula2="9", showErrorMessage=True,
                     errorTitle="入れられない数です", error="-9 から 9 までの整数を入れてください．")
ws.add_data_validation(dvk)
dvk.add("AJ27:AL29")
protect(ws, 100)

# ---------------- 4-1 CSVを開く ----------------
ws = wb.create_sheet("4-1 CSVを開く")
title(ws, "4-1 CSV を開く（第4回）")
put(ws, "A3", "体験ページの「見本のファイル」から郵便番号の CSV を 3 つダウンロードし，1 つずつダブルクリックして Excel で開きます．")
put(ws, "A4", "見えたものを，下の黄色のセルに書いてください（見たまま書けば十分です）．")
for j, h in enumerate(["ファイル", "1 行目（見出し）はどう見えたか", "2 行目（番号）はどう見えたか"]):
    put(ws, f"{'ABC'[j]}6", h, bold=True, fill=HEAD, border=True, align="center", wrap=True)
for k, name in enumerate(["郵便番号_UTF-8.csv", "郵便番号_UTF-8_BOM付き.csv", "郵便番号_Shift_JIS.csv"]):
    r = 7 + k
    put(ws, f"A{r}", name, border=True)
    inp(ws, f"B{r}", align="left")
    inp(ws, f"C{r}", align="left")
    ws.row_dimensions[r].height = 30
put(ws, "A11", "自分で描いた 7 の CSV（えがいた数字.csv）を Excel で開くと，どう見えたか", wrap=True)
ws.merge_cells("B11:C11")
inp(ws, "B11", align="left")
ws.row_dimensions[11].height = 44
put(ws, "A13", "気づいたこと", wrap=True)
ws.merge_cells("B13:C13")
inp(ws, "B13", align="left")
ws["B13"].alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
ws.row_dimensions[13].height = 90
widths(ws, {"A": 34, "B": 36, "C": 36})
protect(ws, 120)

# 色分け（回ごと）と計算の設定
for wsx in wb.worksheets:
    n = wsx.title[:1]
    wsx.sheet_properties.tabColor = {"1": "5B9BD5", "2": "70AD47", "3": "ED7D31", "4": "7F6000"}.get(n, "A5A5A5")
wb.calculation.fullCalcOnLoad = True
wb.active = 0
wb.save(OUT)
print("saved", OUT)
