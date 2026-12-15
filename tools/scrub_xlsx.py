"""Excel で保存した xlsx から，作った人とパソコンの記録を消す．

使い方: uv run python tools/scrub_xlsx.py <Excel で保存した.xlsx> <出力.xlsx>
- docProps/core.xml の作成者と最終更新者を空に，日時を 2026-12-15 に
- xl/workbook.xml の保存した場所（x15ac:absPath）と，見えない Excel の窓の位置と大きさを消す
最後に，名前や場所の文字が残っていないかを調べ，残っていれば止まる．
"""
import getpass
import re
import sys
import zipfile
from pathlib import Path

src, dst = sys.argv[1], sys.argv[2]
zin = zipfile.ZipFile(src)
FIXED = "2026-12-15T00:00:00Z"


def scrub(name, data):
    if name == "docProps/core.xml":
        s = data.decode("utf-8")
        s = re.sub(r"<dc:creator>.*?</dc:creator>", "<dc:creator></dc:creator>", s, flags=re.S)
        s = re.sub(r"<cp:lastModifiedBy>.*?</cp:lastModifiedBy>", "<cp:lastModifiedBy></cp:lastModifiedBy>", s, flags=re.S)
        s = re.sub(r"(<dcterms:created[^>]*>).*?(</dcterms:created>)", r"\g<1>" + FIXED + r"\g<2>", s)
        s = re.sub(r"(<dcterms:modified[^>]*>).*?(</dcterms:modified>)", r"\g<1>" + FIXED + r"\g<2>", s)
        return s.encode("utf-8")
    if name == "xl/workbook.xml":
        s = data.decode("utf-8")
        s, n = re.subn(r'<mc:AlternateContent[^>]*><mc:Choice Requires="x15"><x15ac:absPath[^>]*/></mc:Choice></mc:AlternateContent>', "", s)
        assert n <= 1
        s = re.sub(r' (xWindow|yWindow|windowWidth|windowHeight)="-?\d+"', "", s)
        return s.encode("utf-8")
    if name == "docProps/app.xml":
        s = data.decode("utf-8")
        s = re.sub(r"<(Company|Manager)>.*?</\1>", "", s, flags=re.S)
        return s.encode("utf-8")
    return data


with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
    for info in zin.infolist():
        data = scrub(info.filename, zin.read(info.filename))
        zi = zipfile.ZipInfo(info.filename, date_time=(2026, 12, 15, 0, 0, 0))
        zi.compress_type = zipfile.ZIP_DEFLATED
        zout.writestr(zi, data)

# 残っていないかを調べる．調べる語は，このスクリプトに書かずに，その場で集める
# （元のファイルに入っていた作成者と最終更新者の名前，保存した場所のアカウント名，このパソコンのアカウント名）．
def personal_words():
    words = set()
    core = zin.read("docProps/core.xml").decode("utf-8")
    for tag in ("dc:creator", "cp:lastModifiedBy"):
        m = re.search(r"<%s>(.*?)</%s>" % (tag, tag), core, re.S)
        if m:
            words.update(w for w in re.split(r"[\s\u3000]+", m.group(1)) if len(w) >= 2)
    wb = zin.read("xl/workbook.xml").decode("utf-8")
    m = re.search(r'absPath url="([^"]*)"', wb)
    if m:
        parts = re.split(r"[\\/]+", m.group(1))
        for i, part in enumerate(parts[:-1]):
            if part.lower() == "users":
                words.add(parts[i + 1])
    words.add(getpass.getuser())
    words.add(Path.home().name)
    return sorted(w for w in words if len(w) >= 2)


generic = re.compile(r"\\Users\\|/Users/|Desktop|absPath", re.I)
words = personal_words()
problems = []
with zipfile.ZipFile(dst) as z:
    for n in z.namelist():
        s = z.read(n).decode("utf-8", errors="replace")
        for m in generic.finditer(s):
            problems.append(f"{n}: {s[max(0, m.start() - 40):m.end() + 40]}")
        low = s.lower()
        for w in words:
            if w.lower() in low:
                problems.append(f"{n}: a word of the author's name or account ({len(w)} characters)")
    print(z.read("docProps/core.xml").decode("utf-8"))
print("checked", len(words), "personal words and the generic patterns")
if problems:
    print("PROBLEMS:")
    print("\n".join(problems))
    sys.exit(1)
print("scrubbed:", dst)
