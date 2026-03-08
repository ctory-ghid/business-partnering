# RevOps Claude プロジェクト

このプロジェクトは RevOps 業務を支援するための Claude Code 環境です。

## 利用可能なスキル

スキルは `.claude/skills/` に配置されています。

| スキル名 | 起動方法 | 概要 |
|----------|----------|------|
| `chat-to-markdown` | 「会話をマークダウンにして」「チャットログをmd形式で保存して」 | チャット会話ログを読みやすいマークダウン形式に変換して `.md` ファイルとして保存する |
| `read-mrr-excel` | 「MRRデータを読んで」「当月サマリーを見て」「MRRの実績を確認して」 | RawData/MRR フォルダの MRR RawData Excel（Export シート）を集計して報告する |
| `pipeline-snapshot` | 「スナップショット作って」「Pipeline Listを切り出して」「Snapshotを更新して」 | Pipeline List の最新ファイルから EPG/Corporate/Channel シートだけを切り出して `Snapshot_Claud gen` に保存する |
| `pipeline-consolidate` | 「シートを一つにまとめて」「EPG/Corporate/Channelを統合して」「Consolidateして」 | スナップショットの3シートをB列フィルタで有効行だけに絞り、Team列を先頭に追加して1シートに統合する |
| `pipeline-gen-analysis` | 「Pipeline Genをまとめて」「パイプライン創出状況を見て」「年初からのPipeline増加を集計して」 | Pipeline List の2時点断面ファイルを比較し、チーム別（EPG/Corporate/Channel/BizDev）の新規創出状況をレポートする |
| `report-to-notion` | 「Notionにレポートを格納して」「Notionにアップして」`/report-to-notion` | ローカルの `.md` レポートを Notion「Claude Report」ページ配下に格納する |
| `skill-creator` | 「スキルを作りたい」`/skill-creator` | 新しいスキルの作成・既存スキルの改善・テスト評価を行う（Anthropic公式） |

## プロジェクト構成

```
RevOps/Claude/
├── CLAUDE.md                    # このファイル（プロジェクト設定）
├── chat_conversation.txt        # チャット会話ログ（プレーンテキスト）
├── chat_conversation.md         # チャット会話ログ（マークダウン形式）
└── .claude/
    └── skills/
        ├── chat-to-markdown/    # 会話ログ→マークダウン変換スキル
        │   └── SKILL.md
        ├── read-mrr-excel/      # MRR Excel 読み取りスキル
        │   └── SKILL.md
        ├── pipeline-snapshot/      # Pipeline Listシート切り出しスキル
        │   └── SKILL.md
        ├── pipeline-consolidate/   # EPG/Corporate/Channel 統合スキル
        │   └── SKILL.md
        ├── pipeline-gen-analysis/  # Pipeline Generation 分析スキル
        │   └── SKILL.md
        ├── report-to-notion/    # Notion レポート格納スキル
        │   └── SKILL.md
        └── skill-creator/       # スキル作成・評価ツール（Anthropic公式）
            ├── SKILL.md
            ├── agents/
            ├── scripts/
            └── ...
```

## 参照先ディレクトリ（SharePoint 同期済み）

ベースパス: `C:\Users\chihiro.torii\OneDrive - AvePoint\Gen_Japan_RevOps_Internal - ドキュメント\`

| フォルダ名 | 用途 | 備考 |
|-----------|------|------|
| `RevOps Automation` | Claudeで作成したデータ・示唆・経営資料の格納先 | 作業ごとにサブフォルダを作成して整理 |
| `Revenue` | 手動集計したExcelファイルの置き場 | |
| `RawData` | Excelの集計元となるRawデータ | ない場合もある |
| `KPI` | KPIに関する集計・結果・進捗ファイル | |
| `Report` | 経営報告などのレポート | |

## Notion 連携

### ページ構成

| ページ名 | URL / ID | 用途 |
|----------|----------|------|
| Claude Report | `3162e16a5ed780029f42ea4d9dbae9cf` | レポート格納先（`report-to-notion` スキルが使用） |
| Skills | `31d2e16a5ed780359a4fd944193552f2` | スキル一覧・仕様書の格納先 |

### スキル同期ルール（重要）

スキルを**新規作成**または**更新**したときは、必ず Notion の「Skills」ページも同期すること。

#### 新規スキルを作成したとき
`notion-create-pages` で `parent.page_id = 31d2e16a5ed780359a4fd944193552f2` 配下に新規ページを作成する。

#### 既存スキルを更新したとき
以下の手順で対応する：
1. `notion-search` で `query = スキル名`（例: `read-mrr-excel`）を検索し、Skills ページ配下の既存ページを特定する
2. `notion-update-page` で該当ページの内容を更新する

#### Notion ページの内容
- **タイトル:** スキル名（SKILL.md の `name` フロントマター）
- **本文:** SKILL.md のフロントマターと H1 見出しを除いた本文（概要・起動方法・手順・注意事項）
- PowerShell スクリプト等の長いコードは要点のみ記載し、詳細は GitHub を参照と注記する

### MCP 接続方法

```bash
claude mcp add --transport http notion https://mcp.notion.com/mcp
```
