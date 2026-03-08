---
name: pipeline-snapshot
description: Pipeline List の最新ファイルから EPG / Corporate / Channel シートだけを切り出してスナップショットを作る。ユーザーが「スナップショット作って」「Pipeline Listを切り出して」「最新のPipeline Listを軽くして」「Snapshotを更新して」などと言ったときに使う。
---

# Pipeline Snapshot

`RawData\Pipeline List (Excel)\` の最新ファイルから EPG / Corporate / Channel の3シートだけを抽出し、
`RawData\Snapshot_Claud gen\Pipeline_YYYYMMDD.xlsx` として保存する。

## 実行手順

### 1. スクリプトを実行する

固定スクリプトが `c:\Temp\pipeline_snapshot.ps1` に存在する。そのまま実行する。

```bash
powershell -ExecutionPolicy Bypass -File "c:\Temp\pipeline_snapshot.ps1" 2>&1
```

### 2. 出力を確認してユーザーに報告する

成功時の出力例:
```
対象ファイル: 20260302_FY26_Pipeline List.xlsx
コピー完了: EPG
コピー完了: Corporate
コピー完了: Channel
=== 完了 ===
出力先: ...RawData\Snapshot_Claud gen\Pipeline_20260303.xlsx
```

ユーザーへの報告フォーマット:
```
スナップショットを作成しました。
- ソース: {対象ファイル名}
- 出力: Snapshot_Claud gen\Pipeline_{日付}.xlsx（EPG / Corporate / Channel）
```

## スクリプトが存在しない場合

`c:\Temp\pipeline_snapshot.ps1` が見つからない場合は以下の内容で Write ツールにより作成し、
BOM付きUTF-8に変換してから実行する。

```powershell
# pipeline_snapshot.ps1
$srcFolder  = 'C:\Users\chihiro.torii\OneDrive - AvePoint\Gen_Japan_RevOps_Internal - ドキュメント\RawData\Pipeline List (Excel)'
$destFolder = 'C:\Users\chihiro.torii\OneDrive - AvePoint\Gen_Japan_RevOps_Internal - ドキュメント\RawData\Snapshot_Claud gen'

$latestFile = Get-ChildItem -Path $srcFolder -Filter '*.xlsx' |
              Sort-Object LastWriteTime -Descending |
              Select-Object -First 1

if (-not $latestFile) { Write-Host "ERROR: file not found"; exit 1 }
Write-Host ("Target: " + $latestFile.Name)

if (-not (Test-Path $destFolder)) { New-Item -ItemType Directory -Path $destFolder | Out-Null }

$date     = Get-Date -Format 'yyyyMMdd'
$destPath = Join-Path $destFolder "Pipeline_$date.xlsx"
if (Test-Path $destPath) { Write-Host "Overwriting existing snapshot." }

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

$srcWb  = $excel.Workbooks.Open($latestFile.FullName)
$destWb = $excel.Workbooks.Add()
while ($destWb.Sheets.Count -gt 1) { $destWb.Sheets.Item($destWb.Sheets.Count).Delete() }

$targetSheets = @('EPG', 'Corporate', 'Channel')
$isFirst = $true
foreach ($sheetName in $targetSheets) {
    $srcSheet = $null
    foreach ($s in $srcWb.Sheets) { if ($s.Name -eq $sheetName) { $srcSheet = $s; break } }
    if ($srcSheet -ne $null) {
        if ($isFirst) {
            $srcSheet.Copy($destWb.Sheets.Item(1))
            $destWb.Sheets.Item($destWb.Sheets.Count).Delete()
            $isFirst = $false
        } else {
            $srcSheet.Copy([System.Reflection.Missing]::Value, $destWb.Sheets.Item($destWb.Sheets.Count))
        }
        Write-Host ("Copied: " + $sheetName)
    } else { Write-Host ("WARNING: sheet not found -> " + $sheetName) }
}

$destWb.SaveAs($destPath, 51)
try { $destWb.Close($false) } catch {}
try { $srcWb.Close($false)  } catch {}
$excel.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
Write-Host ("Done: " + $destPath)
```

BOM変換コマンド:
```bash
powershell -Command "[System.IO.File]::WriteAllText('c:\\Temp\\pipeline_snapshot.ps1', [System.IO.File]::ReadAllText('c:\\Temp\\pipeline_snapshot.ps1', [System.Text.Encoding]::UTF8), (New-Object System.Text.UTF8Encoding \$true))"
```

## 注意事項

- 同日に複数回実行すると上書きされる（正常動作）
- シート名が変わっている場合は "WARNING: sheet not found" が出る。その場合はスクリプト内の `$targetSheets` を修正する
