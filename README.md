# 学習するコンピュータの基礎 体験ページと演習ブック

放送大学の面接授業「学習するコンピュータの基礎」（2026 年度 第 2 学期，香川学習センター）の第 1〜4 回で使う，ブラウザーで動く体験ページと Excel の演習ブックです．
授業の講師が作ったもので，放送大学の公式のものではありません．

- ページ: https://kjmtks.github.io/ouj-learning-computer/
- 演習ブック: [docs/files/learning-computer-workbook.xlsx](docs/files/learning-computer-workbook.xlsx)（ページのトップからもダウンロードできます）

## ページ

| 回 | ページ | すること |
|---|---|---|
| 第1回 | 紙のコンピュータ（paper-computer.html） | 番地のついた箱の命令を 1 つずつ実行して，通帳の残高を計算する（26 を 46 にすると引き出しの計算） |
| 第2回 | 2 進そろばん（binary-abacus.html） | 0 と 1 の 8 本の桁で数を作る |
| 第2回 | スイッチで足し算（switch-adder.html） | 0 と 1 の足し算と繰り上がり |
| 第2回 | 0.1 を足していく（add-point-one.html） | 0.1 を何回も足した値を，丸めずに見る |
| 第3回・第4回 | 文字の番号（char-code.html） | 字の番号と，UTF-8 と Shift_JIS のバイトを見る |
| 第3回 | 数で絵を描く（draw-numbers.html） | 16 × 16 のマスに描いた絵を数の表にし，CSV で保存する |
| 第3回 | 色は 3 つの数（color.html） | 赤，緑，青の 3 つの数で色を作り，はがきの絵を色ごとに見る |
| 第3回 | 動画はパラパラ（flipbook.html） | 絵を何枚か続けて見せる |
| 第3回・第4回 | ファクスの送り方（fax.html） | 白と黒の並びを「白が何個，黒が何個」で送る |
| 第4回 | ファイルの中身を見る（file-viewer.html） | ファイルのバイトの並びを見て，文字として読み，字を探す |
| 第4回 | 文字化け（mojibake.html） | 同じバイトを別の文字の表で読む |
| 第4回 | 同じ 3 バイト（three-bytes.html） | 3 つの数を，数，文字，色として読む |

ページは HTML，CSS，JavaScript だけでできています．
外のサーバーには何も送らず，選んだファイルや描いた絵はブラウザーの中だけで扱います．
インターネットにつながらない所でも，`docs` フォルダーの `index.html` を開けば使えます．

## 作り直し方

- 見本のファイルと `docs/js/samples.js`，`docs/favicon.png`: `uv run --with pillow --with python-docx python tools/build_samples.py`
- 演習ブック（Windows と Excel が要ります）: `powershell -ExecutionPolicy Bypass -File tools/make_workbook.ps1`
  openpyxl で作り，Excel で計算し直して保存し，作成者や保存場所の記録を消してから `docs/files` に置き，最後に開き直して確かめます．
  途中のファイルは `tools/out` にでき，Excel が書き込んだ記録が残るので，リポジトリーには入れません．
- ページの試験（Microsoft Edge のヘッドレス）: `node tools/test_site.cjs`
