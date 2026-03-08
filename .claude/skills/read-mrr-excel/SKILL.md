---
name: read-mrr-excel
description: MRRデータのExcelファイルを読み取る。ユーザーが「MRRデータを読んで」「MRRの実績を確認して」「Revenue/MRRのExcelを開いて」「当月サマリーを見て」「MRR分析ファイルを読んで」と言ったときに使う。
---

# Read MRR Excel

SharePoint 同期済みフォルダ内の MRR RawData Excel ファイルから、当月および月次トレンドを集計して報告する。

## 対象ファイル

- **フォルダ:** `C:\Users\chihiro.torii\OneDrive - AvePoint\Gen_Japan_RevOps_Internal - ドキュメント\RawData\MRR\`
- **ファイルパターン:** `MRR YYYYMMDD時点（2023-）.xlsx`（最新の日付のものを使用）

## データ構造（Export シート）

| 列名 | 内容 |
|------|------|
| Customers/MSP | 販売区分。`Customer` = Direct/Partner 販売、`MSP` = Elements（Marketplace 経由販売） |
| AccountNumber | 顧客識別キー |
| AccountName | 顧客名 |
| Owner | 担当者 |
| OpportunityNumber | 案件番号（パイプラインデータとのJoinキー） |
| ExpandedProduct | 製品カテゴリ |
| ExpandedProductOfferingName | 製品名 |
| YYYY-MM | 対象年月（例: 2023-01） |
| Year | 年 |
| Month | 月 |
| MRR at End (Yen) | 月末MRR（円） |

## 実行手順

### 1. 対象ファイルを特定する

`$ARGUMENTS` にファイルパスが指定されていればそれを使う。なければ以下で最新ファイルを取得する。

```
# Glob ツールで確認する場合
# パターン: C:\Users\chihiro.torii\OneDrive - AvePoint\Gen_Japan_RevOps_Internal - ドキュメント\RawData\MRR\MRR*
```

### 2. PowerShell スクリプトを作業ディレクトリに書き出して実行する

以下の内容で一時スクリプト（`read_mrr_tmp.ps1`）を作業ディレクトリ（`C:\Users\chihiro.torii\OneDrive - AvePoint\デスクトップ\RevOps\Claude\`）に Write ツールで書き出し、PowerShell で実行する。

**重要:** 日本語パスや全角文字は必ず `[char]` Unicode コードポイントで記述すること（ファイルエンコーディング問題を回避するため）。

```powershell
# ===== read_mrr_tmp.ps1 =====

# パスの構築（日本語・全角文字を [char] で表現）
# ドキュメント = U+30C9 U+30AD U+30E5 U+30E1 U+30F3 U+30C8
$doc = [char]0x30C9 + [char]0x30AD + [char]0x30E5 + [char]0x30E1 + [char]0x30F3 + [char]0x30C8
# 時 = U+6642、点 = U+70B9
$ji = [char]0x6642
$ten = [char]0x70B9
# （ = U+FF08、） = U+FF09（半角ハイフン U+002D はそのまま "-" を使用）
$parL = [char]0xFF08
$parR = [char]0xFF09

$base = "C:\Users\chihiro.torii\OneDrive - AvePoint\Gen_Japan_RevOps_Internal - " + $doc
# ファイル名の日付部分（YYYYMMDD）は Glob で確認した実際のファイル名に合わせる
$filePath = $base + "\RawData\MRR\MRR 20260224" + $ji + $ten + $parL + "2023-" + $parR + ".xlsx"

# Excel を COM で開く
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$wb = $excel.Workbooks.Open($filePath)

$ws = $wb.Sheets.Item(1)
$used = $ws.UsedRange
$totalRows = $used.Rows.Count
Write-Output ("Total rows (incl. header): " + $totalRows)

# ヘッダー行を確認
$header = ""
for ($c = 1; $c -le 11; $c++) {
    $header += "[" + $ws.Cells.Item(1, $c).Text + "]"
}
Write-Output ("Header: " + $header)

# 全データを読み込んで集計
# キー: YYYY-MM, Customers/MSP → MRR合計
$mrrByMonthType = @{}
$allMonths = @{}

for ($r = 2; $r -le $totalRows; $r++) {
    $type = $ws.Cells.Item($r, 1).Text      # Customers/MSP
    $yyyymm = $ws.Cells.Item($r, 8).Text    # YYYY-MM
    $mrrText = $ws.Cells.Item($r, 11).Text  # MRR at End (Yen)
    $mrr = [double]($mrrText -replace ',', '' -replace '[^0-9.\-]', '')
    $key = $yyyymm + "|" + $type
    if ($mrrByMonthType.ContainsKey($key)) {
        $mrrByMonthType[$key] += $mrr
    } else {
        $mrrByMonthType[$key] = $mrr
    }
    $allMonths[$yyyymm] = 1
}

# 月リストをソート
$sortedMonths = $allMonths.Keys | Sort-Object

# 最新月を取得
$latestMonth = $sortedMonths | Select-Object -Last 1
Write-Output ("Latest month: " + $latestMonth)

# 当月サマリー出力
Write-Output ""
Write-Output ("=== 当月サマリー: " + $latestMonth + " ===")
$types = @("Customer", "MSP")
$totalMRR = 0
foreach ($t in $types) {
    $key = $latestMonth + "|" + $t
    $mrr = 0
    if ($mrrByMonthType.ContainsKey($key)) { $mrr = $mrrByMonthType[$key] }
    $arr = $mrr * 12
    $totalMRR += $mrr
    Write-Output ($t + " MRR:" + [Math]::Round($mrr/1000000, 2) + "M  ARR:" + [Math]::Round($arr/1000000, 2) + "M")
}
$totalARR = $totalMRR * 12
Write-Output ("Total MRR:" + [Math]::Round($totalMRR/1000000, 2) + "M  ARR:" + [Math]::Round($totalARR/1000000, 2) + "M")

# 直近12ヶ月のトレンド出力
Write-Output ""
Write-Output "=== 月次トレンド（直近12ヶ月）==="
$recentMonths = $sortedMonths | Select-Object -Last 12
Write-Output "YYYY-MM|Customer_MRR(M)|MSP_MRR(M)|Total_MRR(M)|Total_ARR(M)"
foreach ($m in $recentMonths) {
    $custMRR = 0
    $mspMRR = 0
    $ck = $m + "|Customer"
    $mk = $m + "|MSP"
    if ($mrrByMonthType.ContainsKey($ck)) { $custMRR = $mrrByMonthType[$ck] }
    if ($mrrByMonthType.ContainsKey($mk)) { $mspMRR = $mrrByMonthType[$mk] }
    $tot = $custMRR + $mspMRR
    $arr = $tot * 12
    Write-Output ($m + "|" + [Math]::Round($custMRR/1000000,2) + "|" + [Math]::Round($mspMRR/1000000,2) + "|" + [Math]::Round($tot/1000000,2) + "|" + [Math]::Round($arr/1000000,2))
}

$wb.Close($false)
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
```

### 3. 実行コマンド

```bash
powershell.exe -ExecutionPolicy Bypass -File "C:\Users\chihiro.torii\OneDrive - AvePoint\デスクトップ\RevOps\Claude\read_mrr_tmp.ps1" 2>&1
```

実行は `run_in_background: true` + `timeout: 120000` で行い、TaskOutput で結果を取得する。

### 4. データを解釈して報告する

出力されたデータを読み取り、以下の形式でサマリーをユーザーに提示する。

```
## MRR 当月サマリー（{最新月}実績）

| 区分 | MRR（百万円） | ARR（百万円） |
|------|-------------|-------------|
| Customer（Direct/Partner） | ... | ... |
| MSP（Elements/Marketplace） | ... | ... |
| **合計** | ... | ... |

## 月次トレンド（直近12ヶ月）

| 月 | Customer MRR | MSP MRR | 合計 MRR | ARR |
|----|-------------|---------|---------|-----|
| ... | ... | ... | ... | ... |
```

## 注意事項

### ファイル選択ルール（重要）
- フォルダ内に複数ファイルがある場合、**必ずファイル名の日付が最新のもの1ファイルだけ**を参照する
- 過去実績に遡及修正が入ることがあるため、最新DLファイルが「その時点での正解データ」となる
- ファイルは「2023年以降の全期間を一括DLした形式」のため、1ファイルで全期間をカバーしている

### データ仕様
- `Customers/MSP` 列の値: `Customer` = Direct/Partner 販売、`MSP` = Elements（Marketplace 経由）
- `OpportunityNumber` はパイプラインデータとのJoinキーとして利用可能
- データは約71,000行のトランザクション形式（集計は PowerShell スクリプト内で実施）
- 通貨単位は円、出力は百万円単位に変換

### 技術的注意
- ファイル名の日付部分（`20260224` 等）はDLのたびに変わる。Glob で最新ファイルを確認してから実行すること
- 出力の日本語が文字化けして見えるのは端末のエンコーディング問題。データ自体は正しく読み取れている
