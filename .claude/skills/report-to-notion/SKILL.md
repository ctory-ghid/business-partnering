---
name: report-to-notion
description: マークダウンレポートを Notion の「Claude Report」ページに格納する。ユーザーが「Notionにレポートを格納して」「Notionにアップして」「Notionに保存して」「/report-to-notion」と明示的に指示したときだけ使う。自動発動しないこと。
---

# Report to Notion

ローカルのマークダウンレポートファイルを Notion の「Claude Report」ページ配下に新規ページとして作成する。

## 格納先

- **親ページ:** Claude Report
- **親ページ URL:** `https://www.notion.so/3162e16a5ed780029f42ea4d9dbae9cf`
- **親ページ ID:** `3162e16a5ed780029f42ea4d9dbae9cf`

## 実行手順

### 1. 対象ファイルを特定する

- `$ARGUMENTS` にファイルパスが指定されていればそれを使う
- 指定がなければ IDE で開いているファイル（`ide_opened_file`）を使う
- それもなければユーザーに確認する

### 2. ファイルを読み取る

Read ツールでマークダウンファイルを全文読み込む。

### 3. タイトルを決定する

以下の優先順位でページタイトルを決める：
1. マークダウン最初の `# 見出し` の内容
2. ファイル名（拡張子なし）

### 4. Notion ページを作成する

`notion-create-pages` ツールで以下のパラメータで作成する：

```json
{
  "parent": { "page_id": "3162e16a5ed780029f42ea4d9dbae9cf" },
  "pages": [
    {
      "properties": { "title": "<決定したタイトル>" },
      "content": "<マークダウン本文（H1タイトル行は除く）>"
    }
  ]
}
```

**content の注意点:**
- 先頭の `# タイトル` 行は `properties.title` に使うため content からは除く
- 残りのマークダウンをそのまま content に渡す（Notion Markdown 形式として送信）
- テーブル・見出し・箇条書き・太字はそのまま使える

### 5. 完了報告

作成された Notion ページの URL をユーザーに伝える。

```
Notion にアップロードしました。
ページ: <タイトル>
URL: <作成されたページの URL>
```

## 注意事項

- このスキルは **明示的に指示されたときのみ**実行する。自動発動しないこと
- ファイルが存在しない場合はユーザーに確認する
- 同名ページが既に存在しても Notion は別ページとして作成する（重複チェックは行わない）
- 大きなファイル（数百行以上）でも全文を content に渡してよい
