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

## メモ

- Notion との接続: `claude mcp add --transport http notion https://mcp.notion.com/mcp` で MCP サーバーを追加可能
