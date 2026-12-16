param([string]$Path, [string]$Log)
$ErrorActionPreference = 'Stop'
$out = New-Object System.Collections.Generic.List[string]
$before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$xl = New-Object -ComObject Excel.Application
$mine = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | ForEach-Object { $_.Id })
function TryWrite($ws, $ref, $val) {
  try { $ws.Range($ref).Formula = $val; return 'ok' } catch { return 'LOCKED' }
}
try {
  $xl.Visible = $false
  $xl.DisplayAlerts = $false
  $wb = $xl.Workbooks.Open($Path, 0, $true)
  $out.Add('opened sheets=' + $wb.Worksheets.Count + ' active=' + $wb.ActiveSheet.Name)
  foreach ($c in @(@('2-1 2進と10進','B17'), @('2-2 0.1を足す','B10'), @('2-2 0.1を足す','B18'), @('2-2 0.1を足す','A19'), @('3-1 文字の番号','B7'), @('3-2 数で絵を描く','T5'), @('3-3 画像の計算','V28'))) {
    $out.Add('value ' + $c[0] + '!' + $c[1] + ' = ' + $wb.Worksheets.Item($c[0]).Range($c[1]).Text)
  }
  # 黄色のセルは書ける，式のセルは書けない
  $inputs = @(
    @('1-1 はじめの確かめ', @('B5','B9')),
    @('2-1 2進と10進', @('B5','B22','B26','I26')),
    @('2-2 0.1を足す', @('B13','B17')),
    @('2-3 足し算', @('B5','B6','B15','C15','B16','C16')),
    @('3-1 文字の番号', @('A6','A15','A19')),
    @('3-2 数で絵を描く', @('C4','R19')),
    @('3-3 画像の計算', @('F24','F45','AJ27','AL29')),
    @('4-1 CSVを開く', @('B7','C9','B11','B13'))
  )
  foreach ($s in $inputs) {
    $ws = $wb.Worksheets.Item($s[0])
    $res = @()
    foreach ($r in $s[1]) { $res += ($r + ':' + (TryWrite $ws $r '1')) }
    $out.Add('input ' + $s[0] + ' ' + ($res -join ' '))
  }
  foreach ($l in @(@('2-1 2進と10進','B17'), @('3-2 数で絵を描く','T5'), @('3-3 画像の計算','B5'), @('はじめに','A1'))) {
    $out.Add('locked ' + $l[0] + '!' + $l[1] + ' -> ' + (TryWrite ($wb.Worksheets.Item($l[0])) $l[1] '0'))
  }
  # 打った式の答え
  $ws = $wb.Worksheets.Item('1-1 はじめの確かめ')
  $ws.Range('B5').Formula = '=1+1'
  $out.Add('1-1 after =1+1: ' + $ws.Range('C5').Text)
  $ws.Range('B5').Formula = '1+1'
  $out.Add('1-1 after 1+1 (no =): B5=[' + $ws.Range('B5').Text + '] C5=' + $ws.Range('C5').Text)
  $ws = $wb.Worksheets.Item('2-2 0.1を足す')
  $ws.Range('B13').Formula = '=F1003=100'
  $out.Add('2-2 =F1003=100 -> ' + $ws.Range('B13').Text)
  # 足す数を変えて 1000 回足す（B17）
  foreach ($s in @(0.5, 0.1, 0.25)) {
    $ws.Range('B17').Value2 = $s
    $out.Add(('2-2 step {0} -> B18=[{1}] A19=[{2}] B19=[{3}] B20=[{4}] A21=[{5}] B21=[{6}] I1003=[{7}]' -f $s, $ws.Range('B18').Text, $ws.Range('A19').Text, $ws.Range('B19').Text, $ws.Range('B20').Text, $ws.Range('A21').Text, $ws.Range('B21').Text, $ws.Range('I1003').Value2))
  }
  $ws.Range('B17').ClearContents()
  $out.Add('2-2 step cleared -> B18=[' + $ws.Range('B18').Text + '] A19=[' + $ws.Range('A19').Text + '] I4=[' + $ws.Range('I4').Text + ']')
  $ws = $wb.Worksheets.Item('3-3 画像の計算')
  $ws.Range('F45').Value2 = 200
  $out.Add('3-3 F45=200 shows [' + $ws.Range('F45').Text + '] bw E9=' + $ws.Range('E49').Text)
  $wb.Close($false)
}
catch { $out.Add('ERROR: ' + $_.Exception.Message + ' line ' + $_.InvocationInfo.ScriptLineNumber) }
finally {
  try { $xl.Quit() } catch {}
  [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
  Start-Sleep -Milliseconds 800
  foreach ($id in $mine) { if (Get-Process -Id $id -ErrorAction SilentlyContinue) { Stop-Process -Id $id -Force; $out.Add('stopped leftover EXCEL pid ' + $id) } }
  [System.IO.File]::WriteAllLines($Log, $out, (New-Object System.Text.UTF8Encoding($false)))
}