# 演習ブックを Excel（見えない形）で開いて計算し，値を確かめて保存する．
# 使い方: powershell -ExecutionPolicy Bypass -File tools/finish_workbook.ps1 <raw.xlsx> <excel-saved.xlsx> <log.txt> <files-dir>
# 起動した EXCEL のプロセスだけを最後に止める．
param([string]$Raw, [string]$Saved, [string]$Log, [string]$FilesDir)
$ErrorActionPreference = 'Stop'
$out = New-Object System.Collections.Generic.List[string]
function Codes($s) { if ($null -eq $s) { return '' }; return (([string]$s).ToCharArray() | ForEach-Object { 'U+{0:X4}' -f [int]$_ }) -join ' ' }
function V($v) { if ($v -is [double]) { return $v.ToString('R') } elseif ($v -is [int]) { return 'ERR' + $v } else { return [string]$v } }

$before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$xl = New-Object -ComObject Excel.Application
$mine = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | ForEach-Object { $_.Id })
$out.Add('started EXCEL pid: ' + ($mine -join ','))
try {
  $xl.Visible = $false
  $xl.DisplayAlerts = $false
  $out.Add('Excel ' + $xl.Version + ' build ' + $xl.Build)
  $wb = $xl.Workbooks.Open($Raw)
  $xl.CalculateFull()

  # 1) どのシートにもエラーの値がないか（2-1 の C22 の #NUM! は狙ったもの）
  foreach ($ws in $wb.Worksheets) {
    $ur = $ws.UsedRange
    $vals = $ur.Value2
    $r0 = $ur.Row; $c0 = $ur.Column
    $errs = New-Object System.Collections.Generic.List[string]
    if ($vals -is [System.Array]) {
      $nr = $vals.GetLength(0); $nc = $vals.GetLength(1)
      for ($i = 1; $i -le $nr; $i++) { for ($j = 1; $j -le $nc; $j++) {
        $v = $vals[$i, $j]
        if ($v -is [int]) { $errs.Add($ws.Cells.Item($r0 + $i - 1, $c0 + $j - 1).Address($false, $false) + '=' + $ws.Cells.Item($r0 + $i - 1, $c0 + $j - 1).Text) }
      } }
    }
    $out.Add('sheet ' + $ws.Name + ' used=' + $ur.Address($false, $false) + ' errors: ' + ($errs -join ' '))
  }

  # 2) 決まった所の値
  $checks = @(
    @('1-1 はじめの確かめ', 'C5'), @('1-1 はじめの確かめ', 'C9'),
    @('2-1 2進と10進', 'B17'), @('2-1 2進と10進', 'B18'), @('2-1 2進と10進', 'C18'), @('2-1 2進と10進', 'B19'),
    @('2-1 2進と10進', 'C22'), @('2-1 2進と10進', 'B29'), @('2-1 2進と10進', 'B30'),
    @('2-2 0.1を足す', 'B5'), @('2-2 0.1を足す', 'B6'), @('2-2 0.1を足す', 'B8'), @('2-2 0.1を足す', 'B9'),
    @('2-2 0.1を足す', 'B10'), @('2-2 0.1を足す', 'B11'), @('2-2 0.1を足す', 'F13'), @('2-2 0.1を足す', 'G13'), @('2-2 0.1を足す', 'F1003'),
    @('2-3 足し算', 'B10'), @('2-3 足し算', 'B21'), @('2-3 足し算', 'B23'), @('2-3 足し算', 'B24'), @('2-3 足し算', 'B25'),
    @('3-1 文字の番号', 'B6'), @('3-1 文字の番号', 'B7'), @('3-1 文字の番号', 'C7'), @('3-1 文字の番号', 'B8'), @('3-1 文字の番号', 'B9'),
    @('3-1 文字の番号', 'B10'), @('3-1 文字の番号', 'B19'),
    @('3-2 数で絵を描く', 'T5'), @('3-3 画像の計算', 'AM31')
  )
  foreach ($c in $checks) {
    $cell = $wb.Worksheets.Item($c[0]).Range($c[1])
    $out.Add(('check {0}!{1} text=[{2}] value2=[{3}] formula=[{4}]' -f $c[0], $c[1], $cell.Text, (V $cell.Value2), $cell.Formula))
  }

  # 3) 3-3 の 5 つの絵の値（Python で計算した値と比べる）
  $ws = $wb.Worksheets.Item('3-3 画像の計算')
  $blocks = @(@('orig', 5, 2), @('invert', 5, 19), @('bright', 26, 2), @('blur', 26, 19), @('bw', 47, 2))
  foreach ($b in $blocks) {
    $rng = $ws.Range($ws.Cells.Item($b[1], $b[2]), $ws.Cells.Item($b[1] + 15, $b[2] + 15))
    $vals = $rng.Value2
    $rows = @()
    for ($i = 1; $i -le 16; $i++) { $row = @(); for ($j = 1; $j -le 16; $j++) { $row += (V $vals[$i, $j]) }; $rows += ($row -join ',') }
    $out.Add('block ' + $b[0] + ' ' + ($rows -join ';'))
  }

  # 4) 保護と表示の倍率
  foreach ($w in $wb.Worksheets) { $out.Add('protect ' + $w.Name + ' contents=' + $w.ProtectContents) }

  # 5) Excel で保存して，計算の結果を持たせる
  if (Test-Path $Saved) { Remove-Item $Saved -Force }
  $wb.Worksheets.Item(1).Activate()
  $wb.SaveAs($Saved, 51)
  $wb.Close($false)
  $out.Add('saved ' + $Saved)

  # 6) 全角で打った式（入力の代わりに Formula と Value2 に入れてみる．キー入力そのものではない）
  $t = $xl.Workbooks.Add()
  $s = $t.Worksheets.Item(1)
  $fw = [string]::new([char[]]@(0xFF1D, 0xFF11, 0xFF0B, 0xFF11))
  try { $s.Range('A1').Formula = $fw; $out.Add('fullwidth via Formula: hasFormula=' + $s.Range('A1').HasFormula + ' value=' + (V $s.Range('A1').Value2) + ' formula=' + $s.Range('A1').Formula) } catch { $out.Add('fullwidth via Formula: ERROR ' + $_.Exception.Message) }
  try { $s.Range('A2').FormulaLocal = $fw; $out.Add('fullwidth via FormulaLocal: hasFormula=' + $s.Range('A2').HasFormula + ' value=' + (V $s.Range('A2').Value2)) } catch { $out.Add('fullwidth via FormulaLocal: ERROR ' + $_.Exception.Message) }
  try { $s.Range('A3').Value2 = $fw; $out.Add('fullwidth via Value2: hasFormula=' + $s.Range('A3').HasFormula + ' value=' + (V $s.Range('A3').Value2)) } catch { $out.Add('fullwidth via Value2: ERROR ' + $_.Exception.Message) }
  $t.Close($false)

  # 7) 見本の CSV を Excel で開く（ダブルクリックと同じ開き方）
  foreach ($f in @('postcode-utf8.csv', 'postcode-utf8-bom.csv', 'postcode-sjis.csv', 'seven-sample.csv')) {
    $p = Join-Path $FilesDir $f
    $w2 = $xl.Workbooks.Open($p)
    $sh = $w2.Worksheets.Item(1)
    $a1 = $sh.Range('A1').Text
    $out.Add(('csv {0}: A1=[{1}] codes={2} | A2=[{3}] | used={4} | P1=[{5}] P16=[{6}]' -f $f, $a1, (Codes $a1), $sh.Range('A2').Text, $sh.UsedRange.Address($false, $false), $sh.Range('P1').Text, $sh.Range('P16').Text))
    $w2.Close($false)
  }
}
catch {
  $out.Add('ERROR: ' + $_.Exception.Message + ' at ' + $_.InvocationInfo.ScriptLineNumber)
}
finally {
  try { $xl.Quit() } catch {}
  [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
  Start-Sleep -Milliseconds 800
  foreach ($id in $mine) { $p = Get-Process -Id $id -ErrorAction SilentlyContinue; if ($p) { Stop-Process -Id $id -Force; $out.Add('stopped leftover EXCEL pid ' + $id) } }
  [System.IO.File]::WriteAllLines($Log, $out, (New-Object System.Text.UTF8Encoding($false)))
}
