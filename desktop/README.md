# Docx Revision Analyzer (desktop app)

A desktop app for looking back on how a Word document (.docx) was written: open or drop a file and see the
revision chart, the edit flow, and the highlighted insertions. Everything is analyzed locally — the document and
its text are never sent anywhere (the app blocks all network access).

デスクトップ版です。.docx を開く (またはドロップする) だけで、編集履歴のチャート・編集フロー・ハイライトの一覧を表示します。
解析はすべてこのコンピュータの中で行い、文書や本文をどこにも送りません (アプリは外部への通信をすべて遮断します)。

## Features / 機能 (MVP)

- Open from a OneDrive / SharePoint URL ("Open from URL…"): paste the link from Share → Copy link; recently opened
  documents are listed for one-click reopening. Signs in to Microsoft in your browser the first time
  (setup: [DISTRIBUTION.md](DISTRIBUTION.md)). / OneDrive・SharePoint の URL から開く (最近開いた文書の一覧付き)
- Batch: drop a folder (SVGs next to every .docx), or paste a SharePoint folder link such as the Teams assignment
  submissions (choose an output folder; the folder hierarchy is recreated) — with `summary.csv` and `index.html`. /
  フォルダの一括処理 (ローカルのフォルダ、SharePoint のフォルダ)
- Open / drop a .docx. If Word removes tracked-change dates on save, the app offers to fix the setting (keeping a backup) —
  same as `--preserve-history`. / ファイルを開く・ドロップ。日時が削除される設定なら修正を案内 (バックアップを残す)
- Chart and Flow tabs; change the idle-gap threshold, period, bulk-insertion size, and time step. /
  チャートとフローのタブ。区間のしきい値・期間・一括挿入の文字数・時間の刻みを変更できる
- The branch timeline is shown by default in saved-version review starting with v0.4.1. Select a branch and interval to
  review changes and export them as HTML. [Usage](../docs/usage.md#saved-version-branch-timeline) /
  v0.4.1 以降の保存版比較画面には分岐図が既定で表示されます。枝と区間を選んで変更箇所を確認し、HTMLに書き出せます。
  [使い方](../docs/usage.ja.md#保存版の分岐タイムライン)
- Highlights tab: the classifiers' highlights with reasons and the inserted text; click to show where they are in
  the figures. / ハイライトの一覧 (理由・本文)。クリックで図の該当箇所を示す
- Settings: language, rules file (`--rules`), extensions ([EXTENSIONS.md](EXTENSIONS.md)). / 設定: 表示言語・ルールファイル・拡張機能
- Save the figure as SVG or PNG. / 図を SVG / PNG で保存
- Lock template: save a copy of the opened document with Track Changes locked (same as `--lock`). /
  テンプレートにロックを施す: 変更履歴をロックしたものを保存 (`--lock` と同じ)
- In a folder batch, figures with traces of tampering get a warning and a `-tampered` name. /
  フォルダの一括処理で、改ざんの痕跡がある図には警告を付け、名前に `-tampered` を付ける
- Saved pages: the flow's right pane can show the real pages (PDF) of the version saved at each column — converted by
  OneDrive or by your own LibreOffice (not bundled), with images reduced and, for horizontal-only documents, the
  embedded fonts replaced by the system's ([usage](../docs/usage.md#desktop-app-preview)). / 保存時のページ: フローの
  右の画面に、各列の時点で保存した版の実際のページ (PDF) を表示する (OneDrive か、ご自身で入れた LibreOffice で作る)

## 既定で有効な比較・保全の動作と切り戻し

保存版の比較と文書の保全に関する次の5項目は既定で有効です。設定に保存済みの選択は引き継がれます。

| 機能 | 以前の動作に戻す操作 |
|---|---|
| フォルダを1つドロップしたときに処理を選ぶ | 設定で同名の項目をオフにします。 |
| 確認と書き出しに確定した稿順を使う | 「比較する」で稿順を確定した後、同名の項目をオフにしてから「変更箇所の確認とコメント」を開きます。稿順を確定する前は日時順です。 |
| 表のセルを比較する | 保存版の比較画面で同名の項目をオフにします。 |
| 共有内容を調整する | HTMLの書き出し画面で同名の項目をオフにすると、従来の項目構成に戻ります。 |
| ローカル文書を保全のみで監視する | 監視を止め、「ローカル文書を保全のみで監視する（次回開始時）」をオフにしてから監視を開始します。既に開始している監視は、アプリの再起動後も開始時の方式で再開します。 |

既定値を変更する際は、新規設定と既存のオフ設定でフォルダのドロップ先と監視方式を確認します。保存版の比較では、確定稿順に沿った履歴とWordコメントの保存先、表のセル差分の表示と非表示、共有項目を外したHTMLの内容を確認します。監視では、保全のみで原本に返信が書き込まれないことと、オフにすると従来どおり返信できることを確認します。

## Development / 開発

```bash
npm install            # in the repository root (library dependencies, esbuild)
cd desktop
npm install            # Electron
npm start              # build and launch
npm run typecheck
npm test               # saved pages: font removal, LibreOffice options (and a real conversion if LibreOffice is installed)
npm run smoke          # launch hidden, open fixtures/flow-demo.docx, save screenshots of each tab to smoke-out/
                       # (DRA_SMOKE_SAVED=1 also shows a saved page; needs LibreOffice)
npm run smoke:watch    # watching: versions, comment records, replies (and saved pages if LibreOffice is installed)
```

If Electron's binary wasn't downloaded (install scripts disabled), run `node node_modules/electron/install.js`.

### Structure / 構成

- `src/main.ts` — main process: file I/O, dialogs, settings (`userData/settings.json`), rewriting the docx settings,
  blocking network access and navigation.
- `src/preload.ts` — exposes `window.app` (`src/shared.ts`) to the sandboxed renderer.
- `src/renderer/` — UI. Analysis and drawing use the library core (`../src/core.ts`, no file system).
- `src/pages/` — saved pages (issue #59): conversion (Graph / LibreOffice), font removal (pdf-lib), storage and
  scheduling; `src/pdf-host/` — the hidden window that draws PDF pages with pdf.js (`dra-pdf://`, no network). pdf.js
  (about 1.7 MB with one CMap) and pdf-lib are bundled; LibreOffice is not.

Packaging, signing, notarization, releases and auto-update: see [DISTRIBUTION.md](DISTRIBUTION.md).
