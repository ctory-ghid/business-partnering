---
name: pipeline-consolidate
description: Pipeline スナップショット（EPG/Corporate/Channel）の3シートを1シートに統合する。ユーザーが「シートを一つにまとめて」「EPG/Corporate/Channelを統合して」「Consolidateして」「Allシートを作って」などと言ったときに使う。
---

# Pipeline Consolidate

`Snapshot_Claud gen\Pipeline_YYYYMMDD.xlsx` の EPG / Corporate / Channel シートを読み取り、
有効行（B列に値がある行）を書式ごと1シートに統合して `Pipeline_Consolidated_YYYYMMDD.xlsx` として保存する。

## 実行手順

### 1. スクリプトを実行する

固定スクリプトが `c:\Temp\pipeline_consolidate.ps1` に存在する。そのまま実行する。

```bash
powershell -ExecutionPolicy Bypass -File "c:\Temp\pipeline_consolidate.ps1" 2>&1
```

### 2. 出力を確認してユーザーに報告する

成功時の出力例:
```
Source: Pipeline_20260303.xlsx
EPG cols: 58
EPG: 207 valid rows
Corporate: 187 valid rows
Channel: 177 valid rows
Total: 571 rows
=== Complete ===
Output: ...Snapshot_Claud gen\Pipeline_Consolidated_20260304.xlsx
Rows: 571 / Cols: 59 (Team + 58 EPG cols)
```

ユーザーへの報告フォーマット:
```
統合ファイルを作成しました。
- ソース: Pipeline_{日付}.xlsx（EPG / Corporate / Channel）
- 有効行: EPG {N}件 / Corporate {N}件 / Channel {N}件（計 {N}件）
- 出力: Snapshot_Claud gen\Pipeline_Consolidated_{日付}.xlsx
- 構成: Team列（先頭）+ EPG列ヘッダー 58列（計59列）
- 書式: 元シートの書式を保持（Excel COM PasteSpecial 経由）
```

## スクリプトの仕様

- **ソース:** `Snapshot_Claud gen` の最新 `Pipeline_*.xlsx`（Consolidated を除く）
- **有効行フィルタ:** B列が空でない行のみ抽出（A列の採番ゆれに依存しない）
- **列構造:** EPGシートのヘッダーをベースに先頭に `Team` 列を追加
- **チーム列数の差異:** EPG=58列、Corporate=58列、Channel=64列 → EPG列数（58列）に統一
- **書式保持方式:** EPGヘッダー行＋各チームの有効行を `PasteSpecial(Values)` → `PasteSpecial(Formats)` でブロックコピー
- **出力形式:** xlsx（51 = xlOpenXMLWorkbook）

## スクリプトが存在しない場合

`c:\Temp\pipeline_consolidate.ps1` が見つからない場合は以下の内容で Write ツールにより作成し、
BOM付きUTF-8に変換してから実行する。

BOM変換用ヘルパースクリプト（`c:\Temp\fix_bom.ps1`）:
```powershell
$path = 'c:\Temp\pipeline_consolidate.ps1'
$content = [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8)
$enc = New-Object System.Text.UTF8Encoding $true
[System.IO.File]::WriteAllText($path, $content, $enc)
Write-Host "BOM conversion done."
```

BOM変換コマンド:
```bash
powershell -ExecutionPolicy Bypass -File "c:\Temp\fix_bom.ps1" 2>&1
```

スクリプト本体（以下を Write ツールで c:\Temp\pipeline_consolidate.ps1 に書き出す）:

```powershell
# pipeline_consolidate.ps1
# スナップショットの EPG/Corporate/Channel を書式ごと1シートに統合する

$srcFolder = 'C:\Users\chihiro.torii\OneDrive - AvePoint\Gen_Japan_RevOps_Internal - ドキュメント\RawData\Snapshot_Claud gen'

$latestFile = Get-ChildItem -Path $srcFolder -Filter 'Pipeline_*.xlsx' |
              Where-Object { $_.Name -notmatch 'Consolidated' } |
              Sort-Object LastWriteTime -Descending | Select-Object -First 1
if (-not $latestFile) { Write-Host "ERROR: snapshot not found"; exit 1 }
Write-Host ("Source: " + $latestFile.Name)

$excel = New-Object -ComObject Excel.Application
$excel.Visible        = $false
$excel.DisplayAlerts  = $false
$excel.ScreenUpdating = $false
$excel.EnableEvents   = $false

$srcWb = $excel.Workbooks.Open($latestFile.FullName, 0, $true)  # ReadOnly

$destWb = $excel.Workbooks.Add()
while ($destWb.Sheets.Count -gt 1) { $destWb.Sheets.Item($destWb.Sheets.Count).Delete() }

# EPG シートを取得して列数確認
$epgSrc = $null
foreach ($s in $srcWb.Sheets) { if ($s.Name -eq 'EPG') { $epgSrc = $s; break } }
if ($epgSrc -eq $null) { Write-Host "ERROR: EPG sheet not found"; exit 1 }
$epgCols = $epgSrc.UsedRange.Columns.Count
Write-Host ("EPG cols: " + $epgCols)

# ===== ヘルパー: srcSheet の有効行（B列非空）を destSheet の startRow 以降に書式付きコピー =====
# 戻り値: [int] 有効行数（Copy()の戻り値は Out-Null で捨てて数値のみ返す）
function Copy-ValidRows($srcSheet, $destSheet, $startRow, $colsLimit) {
    $srcRows = $srcSheet.UsedRange.Rows.Count
    $srcCols = $srcSheet.UsedRange.Columns.Count
    $colsToCopy = [Math]::Min($colsLimit, $srcCols)
    $dat = $srcSheet.UsedRange.Value2

    # 有効行番号を収集（B列が空でない行）
    $valid = [System.Collections.ArrayList]::new()
    for ($r = 2; $r -le $srcRows; $r++) {
        $v = ""
        if ($dat -is [System.Array]) { $v = [string]$dat[$r, 2] }
        elseif ($r -eq 2)           { $v = [string]$dat }
        if ($v -ne "" -and $v -ne "0") { $valid.Add($r) | Out-Null }
    }

    # 連続する有効行をブロック単位でコピー
    $destRow = $startRow
    $i = 0
    while ($i -lt $valid.Count) {
        $blockStart = $valid[$i]
        $blockEnd   = $blockStart
        while (($i + 1) -lt $valid.Count -and ($valid[$i + 1] -eq $valid[$i] + 1)) {
            $i++
            $blockEnd = $valid[$i]
        }
        $srcRange = $srcSheet.Range(
            $srcSheet.Cells.Item($blockStart, 1),
            $srcSheet.Cells.Item($blockEnd,   $colsToCopy)
        )
        $d = $destSheet.Cells.Item($destRow, 1)
        $srcRange.Copy() | Out-Null; $d.PasteSpecial(-4163) | Out-Null  # Values
        $srcRange.Copy() | Out-Null; $d.PasteSpecial(-4122) | Out-Null  # Formats
        $destRow += ($blockEnd - $blockStart + 1)
        $i++
    }
    return [int]$valid.Count
}

# ===== "All" シートを準備 =====
$destWb.Sheets.Item(1).Name = "All"
$allSheet = $destWb.Sheets.Item(1)

# EPG のヘッダー行（1行目）を書式付きでコピー
$epgHeaderRange = $epgSrc.Range(
    $epgSrc.Cells.Item(1, 1),
    $epgSrc.Cells.Item(1, $epgCols)
)
$dHeader = $allSheet.Cells.Item(1, 1)
$epgHeaderRange.Copy() | Out-Null; $dHeader.PasteSpecial(-4163) | Out-Null  # Values
$epgHeaderRange.Copy() | Out-Null; $dHeader.PasteSpecial(-4122) | Out-Null  # Formats

# ===== EPG / Corporate / Channel の有効行を書式付きで追記 =====
$currentDestRow = 2
$teamCounts = @{}
foreach ($teamName in @('EPG', 'Corporate', 'Channel')) {
    $teamSrc = $null
    foreach ($s in $srcWb.Sheets) { if ($s.Name -eq $teamName) { $teamSrc = $s; break } }
    if ($teamSrc -eq $null) { Write-Host ("WARNING: " + $teamName + " not found"); continue }

    $cnt = Copy-ValidRows $teamSrc $allSheet $currentDestRow $epgCols
    $teamCounts[$teamName] = $cnt
    $currentDestRow += $cnt
    Write-Host ($teamName + ": " + $cnt + " valid rows")
}

# ===== Team 列を A列に挿入 =====
$allSheet.Columns.Item(1).Insert(-4161) | Out-Null  # xlShiftToRight
$allSheet.Cells.Item(1, 1).Value2 = "Team"

$r = 2
foreach ($tn in @('EPG', 'Corporate', 'Channel')) {
    $cnt = if ($teamCounts.ContainsKey($tn)) { [int]$teamCounts[$tn] } else { 0 }
    if ($cnt -gt 0) {
        $allSheet.Range($allSheet.Cells.Item($r, 1), $allSheet.Cells.Item($r + $cnt - 1, 1)).Value2 = $tn
        $r += $cnt
    }
}

$totalRows = ([int]$teamCounts['EPG']) + ([int]$teamCounts['Corporate']) + ([int]$teamCounts['Channel'])
Write-Host ("Total: " + $totalRows + " rows")

# ===== 保存 =====
try { $srcWb.Close($false) } catch {}
$date     = Get-Date -Format 'yyyyMMdd'
$destPath = $srcFolder + "\Pipeline_Consolidated_" + $date + ".xlsx"
$destWb.SaveAs($destPath, 51)
try { $destWb.Close($false) } catch {}
$excel.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null

Write-Host ""
Write-Host ("=== Complete ===")
Write-Host ("Output: " + $destPath)
Write-Host ("Rows: " + $totalRows + " / Cols: " + ($epgCols + 1) + " (Team + " + $epgCols + " EPG cols)")
```

## 注意事項

- スナップショットが存在しない場合は先に `pipeline-snapshot` スキルを実行する
- Channel シートは EPG より列数が多い（64列）が、EPG の列構造（58列）に統一される
- 同日に複数回実行すると上書きされる（正常動作）
- `Copy-ValidRows` 内で `$srcRange.Copy() | Out-Null` が必須（`Out-Null` を忘れると戻り値が配列になりカウントが壊れる）
- `Range.Delete()` によるアドレス文字列一括削除は 255文字制限で失敗するため使わない
