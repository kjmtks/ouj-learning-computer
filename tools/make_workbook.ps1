# 演習ブックを作り直す: openpyxl → Excel で計算して保存 → 記録を消す → 確かめる
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Set-Location $root
uv run --with openpyxl python tools/build_workbook.py
if ($LASTEXITCODE -ne 0) { throw 'build_workbook.py failed' }
& powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$root\tools\finish_workbook.ps1" "$root\tools\out\workbook-raw.xlsx" "$root\tools\out\workbook-excel.xlsx" "$root\tools\out\finish_log.txt" "$root\docs\files"
uv run python tools/scrub_xlsx.py "$root\tools\out\workbook-excel.xlsx" "$root\docs\files\learning-computer-workbook.xlsx"
if ($LASTEXITCODE -ne 0) { throw 'scrub_xlsx.py found personal information' }
& powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$root\tools\verify_workbook.ps1" "$root\docs\files\learning-computer-workbook.xlsx" "$root\tools\out\verify_log.txt"