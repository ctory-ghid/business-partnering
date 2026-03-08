---
name: pipeline-gen-analysis
description: Pipeline Generation（パイプライン創出）の進捗を分析してレポートを作成する。ユーザーが「Pipeline Genをまとめて」「パイプライン創出状況を見て」「年初からのPipeline増加を集計して」「Pipeline Listを比較して」「EPG/Corporate/Channelのパイプライン進捗を確認して」などと言ったとき、または2時点間のPipeline Listファイルの差分を分析したいときに使う。
---

# Pipeline Generation Analysis

Pipeline List (Excel) の2時点断面ファイルを比較し、新規創出パイプラインをチーム別（EPG / Corporate / Channel / BizDev）に集計してマークダウンレポートを作成する。

## 前提知識

- **ファイル格納先:** `RawData\Pipeline List (Excel)\`
- **ファイル命名:** `YYYYMMDD_FY26_Pipeline List.xlsx`（例：`20260105_...`, `20260224_...`）
- **比較方法:** 旧ファイル（年初など）と新ファイル（最新）の2ファイルを比較
- **新規案件の定義:** 新ファイルに存在し、旧ファイルには存在しない行（No列 = col1 で判定）
- **Lost案件の扱い:** ACV が 0 に手動修正されるため、集計時はLostを除外する

## 実行手順

### 1. ファイルを特定する

Glob ツールでフォルダ内のファイル一覧を確認する。

```
パターン: C:\Users\chihiro.torii\OneDrive - AvePoint\Gen_Japan_RevOps_Internal - ドキュメント\RawData\Pipeline List (Excel)\*.xlsx
```

- ファイル名のYYYYMMDD（先頭8桁）でソートし、**最も古いファイル=旧ファイル**、**最も新しいファイル=新ファイル**とする
- ユーザーが明示的に指定した場合はその指示に従う

### 2. シートインデックスを確認する

ファイルのバージョンによってシートの順番が変わることがある。以下は現在確認済みのインデックス（2026年版）。ファイルが変わった際は最初にシート一覧を取得してインデックスを再確認すること。

| チーム | 旧ファイルのIndex | 新ファイルのIndex |
|--------|:-----------------:|:-----------------:|
| EPG | 3 | 9 |
| Corporate | 4 | 10 |
| Channel | 5 | 11 |
| BizDev | 6 | 12 |

**確認方法（シート一覧取得）:**
```powershell
for ($i = 1; $i -le $wb.Sheets.Count; $i++) {
    Write-Output ($i.ToString() + ": " + $wb.Sheets.Item($i).Name)
}
```

### 3. 各チームシートの列マッピング

| 列 | Excelアルファベット | 内容 |
|----|:-----------------:|------|
| 1 | A | No（案件識別子：E0001, C0101 等） |
| 3 | C | Account Name |
| 16 | P | SalesType（New / Existing） |
| 17 | Q | ACV（Split ACV LC、単位：円） |
| 18 | R | Service（Split Services LC、単位：円） |
| 21 | U | Forecast（Won / Pipeline / BestCase / Committed / Lost） |
| 22 | V | Owner（担当者） |
| 25 | Y | Opp Number（CRM案件番号） |

### 4. PowerShell スクリプトを作成して実行する

**重要な実装ルール（過去の失敗から学んだこと）：**

1. **スクリプトは必ず Write ツールで作業ディレクトリに書き出す**（bash heredocは文字化けを起こす）
2. **スクリプト内の出力文字列はすべて英語**（日本語を含めるとエンコードエラーになる）
3. **Excel は ReadOnly + UpdateLinks=0 で開く**（数式再計算を抑制しないと10分以上かかる）
4. **データ読み取りは列ごとに Range.Value2 で一括取得**（セル単位ループは極めて遅い）

**スクリプトテンプレート:**

```powershell
# === pipeline_gen_tmp.ps1 ===
$doc = [char]0x30C9 + [char]0x30AD + [char]0x30E5 + [char]0x30E1 + [char]0x30F3 + [char]0x30C8
$base = "C:\Users\chihiro.torii\OneDrive - AvePoint\Gen_Japan_RevOps_Internal - " + $doc
$folder = $base + "\RawData\Pipeline List (Excel)"
$oldFile = $folder + "\YYYYMMDD_FY26_Pipeline List.xlsx"   # 旧ファイル名に置換
$newFile = $folder + "\YYYYMMDD_FY26_Pipeline List.xlsx"   # 新ファイル名に置換

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$excel.ScreenUpdating = $false
$excel.EnableEvents = $false

# ReadOnly=True, UpdateLinks=0 で開く（数式再計算を回避）
Write-Output "Opening OLD file..."
$wb1 = $excel.Workbooks.Open($oldFile, 0, $true)
Write-Output "Opening NEW file..."
$wb2 = $excel.Workbooks.Open($newFile, 0, $true)
Write-Output "Files open. Processing..."

# チーム設定: Name, OldSheetIndex, NewSheetIndex
$teamConfig = @(
    [PSCustomObject]@{ Name="EPG";       OldIdx=3;  NewIdx=9  },
    [PSCustomObject]@{ Name="Corporate"; OldIdx=4;  NewIdx=10 },
    [PSCustomObject]@{ Name="Channel";   OldIdx=5;  NewIdx=11 },
    [PSCustomObject]@{ Name="BizDev";    OldIdx=6;  NewIdx=12 }
)

function ParseNum($s) {
    if ($s -eq $null -or $s -eq "") { return 0 }
    $clean = [string]$s -replace ',', '' -replace '[^0-9.\-]', ''
    if ($clean -eq "" -or $clean -eq "-") { return 0 }
    try { return [double]$clean } catch { return 0 }
}

$allNewOpps = @()

foreach ($tc in $teamConfig) {
    $ws1 = $wb1.Sheets.Item($tc.OldIdx)
    $ws2 = $wb2.Sheets.Item($tc.NewIdx)
    $rows1 = $ws1.UsedRange.Rows.Count
    $rows2 = $ws2.UsedRange.Rows.Count
    Write-Output ($tc.Name + " OLD:" + $ws1.Name + "(" + $rows1 + ") NEW:" + $ws2.Name + "(" + $rows2 + ")")

    # 旧ファイルのNo列を収集
    $oldNos = @{}
    if ($rows1 -gt 1) {
        $d1 = $ws1.Range("A2:A" + $rows1).Value2
        if ($d1 -is [System.Array]) {
            for ($r = 1; $r -le ($rows1-1); $r++) {
                $no = [string]$d1[$r, 1]
                if ($no -ne "" -and $no -ne "0") { $oldNos[$no] = 1 }
            }
        } elseif ($d1 -ne $null) { $oldNos[[string]$d1] = 1 }
    }

    # 新ファイルの各列を一括読み取り
    if ($rows2 -le 1) { continue }
    $dA = $ws2.Range("A2:A" + $rows2).Value2   # No
    $dC = $ws2.Range("C2:C" + $rows2).Value2   # AccName
    $dP = $ws2.Range("P2:P" + $rows2).Value2   # SalesType
    $dQ = $ws2.Range("Q2:Q" + $rows2).Value2   # ACV
    $dR = $ws2.Range("R2:R" + $rows2).Value2   # Service
    $dU = $ws2.Range("U2:U" + $rows2).Value2   # Forecast
    $dV = $ws2.Range("V2:V" + $rows2).Value2   # Owner
    $dY = $ws2.Range("Y2:Y" + $rows2).Value2   # OppNum

    $getVal = {
        param($d, $r)
        if ($d -is [System.Array]) { [string]$d[$r, 1] }
        elseif ($r -eq 1 -and $d -ne $null) { [string]$d }
        else { "" }
    }

    for ($r = 1; $r -le ($rows2 - 1); $r++) {
        $no = & $getVal $dA $r
        if ($no -eq "" -or $no -eq "0") { continue }
        if ($oldNos.ContainsKey($no)) { continue }   # 旧ファイルにある = 新規でない

        $allNewOpps += [PSCustomObject]@{
            Team      = $tc.Name
            No        = $no
            AccName   = (& $getVal $dC $r)
            SalesType = (& $getVal $dP $r)
            ACV       = ParseNum (& $getVal $dQ $r)
            Service   = ParseNum (& $getVal $dR $r)
            Forecast  = (& $getVal $dU $r)
            Owner     = (& $getVal $dV $r)
            OppNum    = (& $getVal $dY $r)
        }
    }
    Write-Output ("  -> New rows: " + ($allNewOpps | Where-Object { $_.Team -eq $tc.Name } | Measure-Object).Count)
}

$wb1.Close($false)
$wb2.Close($false)
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null

# --- 集計出力 ---
Write-Output ("Total new rows: " + $allNewOpps.Count)

Write-Output ""
Write-Output "=== Forecast (All New) ==="
$allNewOpps | Group-Object Forecast | Sort-Object Count -Descending | ForEach-Object {
    $fACV = ($_.Group | Measure-Object -Property ACV -Sum).Sum
    Write-Output ($_.Name + ": " + $_.Count + " / ACV " + [Math]::Round($fACV/1000000,2) + "M")
}

$active = $allNewOpps | Where-Object { $_.Forecast -ne "Lost" }
Write-Output ""
Write-Output ("Active (excl. Lost): " + $active.Count)

Write-Output ""
Write-Output "=== Team Breakdown (Active) ==="
foreach ($t in @("EPG","Corporate","Channel","BizDev")) {
    $tOp  = $active | Where-Object { $_.Team -eq $t }
    $cnt  = ($tOp | Measure-Object).Count
    $aSum = ($tOp | Measure-Object -Property ACV -Sum).Sum
    $sSum = ($tOp | Measure-Object -Property Service -Sum).Sum
    Write-Output ("--- " + $t + " ---")
    Write-Output ("  Deals:" + $cnt + "  ACV:" + [Math]::Round($aSum/1000000,2) + "M  Svc:" + [Math]::Round($sSum/1000000,2) + "M")
    $tOp | Group-Object Forecast | Sort-Object Count -Descending | ForEach-Object {
        $fACV = ($_.Group | Measure-Object -Property ACV -Sum).Sum
        Write-Output ("    Forecast[" + $_.Name + "]: " + $_.Count + " / " + [Math]::Round($fACV/1000000,2) + "M")
    }
    $tOp | Group-Object SalesType | Sort-Object Count -Descending | ForEach-Object {
        $fACV = ($_.Group | Measure-Object -Property ACV -Sum).Sum
        Write-Output ("    Type[" + $_.Name + "]: " + $_.Count + " / " + [Math]::Round($fACV/1000000,2) + "M")
    }
}

Write-Output ""
Write-Output "=== Grand Total (Active) ==="
$tACV = ($active | Measure-Object -Property ACV -Sum).Sum
$tSvc = ($active | Measure-Object -Property Service -Sum).Sum
Write-Output ("Deals:" + ($active | Measure-Object).Count + "  ACV:" + [Math]::Round($tACV/1000000,2) + "M  Svc:" + [Math]::Round($tSvc/1000000,2) + "M")

Write-Output ""
Write-Output "=== Won ==="
$won = $allNewOpps | Where-Object { $_.Forecast -eq "Won" }
Write-Output ("Deals:" + ($won | Measure-Object).Count + "  ACV:" + [Math]::Round(($won | Measure-Object -Property ACV -Sum).Sum/1000000,2) + "M")
$won | Group-Object Team | ForEach-Object {
    Write-Output ("  " + $_.Name + ": " + $_.Count + " / " + [Math]::Round(($_.Group | Measure-Object -Property ACV -Sum).Sum/1000000,2) + "M")
}

Write-Output ""
Write-Output "=== High Conf (Won+BestCase+Committed+Commit) ==="
$high = $active | Where-Object { $_.Forecast -match "Won|BestCase|Best Case|Commit" }
Write-Output ("Deals:" + ($high | Measure-Object).Count + "  ACV:" + [Math]::Round(($high | Measure-Object -Property ACV -Sum).Sum/1000000,2) + "M")
$high | Group-Object Team | ForEach-Object {
    Write-Output ("  " + $_.Name + ": " + $_.Count + " / " + [Math]::Round(($_.Group | Measure-Object -Property ACV -Sum).Sum/1000000,2) + "M")
}
```

### 5. スクリプトの実行

スクリプトを作業ディレクトリに書き出した後、以下で実行する：

```bash
powershell.exe -ExecutionPolicy Bypass -File "C:\Users\chihiro.torii\OneDrive - AvePoint\デスクトップ\RevOps\Claude\pipeline_gen_tmp.ps1" 2>&1
```

- `run_in_background: true` + `timeout: 600000`（10分）で実行
- 両ファイルのオープンだけで1〜3分かかることがある（正常）

### 6. 結果をマークダウンレポートに変換する

PowerShell の出力を読み取り、以下のテンプレートでレポートを作成する。

```markdown
# Pipeline Generation レポート（チームシートベース）

**集計期間:** {旧ファイル日付} → {新ファイル日付}
**作成日:** {今日の日付}
**集計元シート:** EPG / Corporate / Channel / BizDev

---

## エグゼクティブサマリー

| 指標 | 値 |
|------|---:|
| 新規創出 件数 | **XX件** |
| ACV 合計 | **XXX.XM円** |
| Service 合計 | **XXX.XM円** |
| うち 成約済（Won） | XX.XM円（XX件） |
| うち 高確度 | XX.XM円（XX件） |

## チーム別 Pipeline Generation

### EPG
...

### Corporate
...

（以下 Channel / BizDev）

## 全体集計

### Forecast 別
...

## 所見・アクション示唆
...
```

### 7. レポートを格納する

- **格納先フォルダ:** `RevOps Automation\{年度}_{テーマ}\`（例：`2026_Q1_Pipeline_Generation\`）
- **ファイル名:** `Pipeline_Gen_Report_{YYYYMMDD}.md`
- フォルダが存在しない場合は Write ツールでファイルを書き出すと自動生成される

フォルダ作成用PowerShellスクリプト：
```powershell
$doc = [char]0x30C9 + [char]0x30AD + [char]0x30E5 + [char]0x30E1 + [char]0x30F3 + [char]0x30C8
$base = "C:\Users\chihiro.torii\OneDrive - AvePoint\Gen_Japan_RevOps_Internal - " + $doc
$folder = $base + "\RevOps Automation\2026_Q1_Pipeline_Generation"
New-Item -ItemType Directory -Force -Path $folder | Out-Null
```

---

## 既知の制限事項と対処法

### Channel / BizDev で新規件数が 0 になる場合

チームシートでは行の更新（既存行の上書き）で管理している場合、No列での差分抽出が機能しない。

**対処法:** Opp Data シートを使う
- 新ファイルの Opp Data シート（`★Opp Data` または `Opp Data`）を参照
- `Account Classification` 列（EPG/Corporate/Mid-Market/SMB）でチームを分類
- `Opp Number`（col2）で新旧比較

### Forecast の表記ゆれ

チームシートとOpp Dataシートで値の表記が異なる：

| 意味 | チームシート | Opp Dataシート |
|------|------------|--------------|
| 高確度 | `BestCase` | `Best Case` |
| 確約 | `Committed` | `Commit` |

高確度フィルタには `-match "Won|BestCase|Best Case|Commit"` を使うこと。

---

## パスの日本語文字コード（PowerShell用）

```powershell
$doc = [char]0x30C9 + [char]0x30AD + [char]0x30E5 + [char]0x30E1 + [char]0x30F3 + [char]0x30C8
# ドキュメント フォルダのパス
$base = "C:\Users\chihiro.torii\OneDrive - AvePoint\Gen_Japan_RevOps_Internal - " + $doc
```
