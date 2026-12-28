## 日本語

Docx Revision Analyzer デスクトップ版 v0.6.0 です。今回からデスクトップ版の配布系統を1つにしました。プレビュー版と通常配布版の区別はなくなり、公開したすべての版が自動更新で配信されます。

### 保存版の比較と文書の保全

次の5件が既定で有効になりました。設定に保存済みの選択は引き継ぎます。

- **フォルダの用途を選ぶ**: フォルダを1つドロップすると、どのタブでも「同じ原稿の保存版を比較」か「別々の文書を一括解析」かを選べます。
- **確定した稿順を使う**: 「比較する」で並べた稿順を、「変更箇所の確認とコメント」、そこからの履歴検索、Word コメントの書き込み先、HTML の書き出しでも使います。
- **表のセルを比較する**: 表のある保存版では、表番号・行・列ごとにセルの前後を並べて表示します。
- **共有内容を調整する**: HTML に入れる項目（見出しと前後の原文、Word コメント・返信・タグ、削除済みのスレッド、コメントの参照 URL）を選べます。
- **保全のみで監視する**: ローカル文書の監視は、既定で原本に返信を書き込みません。

### そのほかの改善

- 保存版の履歴検索: クラウドの過去版の順序と、索引で読めた範囲を分かりやすく表示します。再出現の候補を表示し、対象範囲を絞った検索の条件を保ちます。
- OneDrive・SharePoint から開くときの失敗を、サインイン・文書リンクの解決・現行版の読み取りのどの段階かで表示します。
- フローのミニマップを既定で右下に置き、最初の列を隠さないようにしました。

### 注意

- Mac 版はアドホック署名で、Apple の公証を受けていません。初回は「システム設定」→「プライバシーとセキュリティ」で「このまま開く」を選びます。Developer ID の署名が無いため、Mac 版では自動更新が働きません。新しい版はこのページから入手し直してください。
- クラウドの過去版の取得は Microsoft Graph のモックで検証しており、実際の OneDrive・SharePoint での確認は済んでいません。
- Windows 版 Word での Word コメントの書き込みは、実機での確認が済んでいません。

利用マニュアル: https://kubohiroya.github.io/docx-revision-analyzer/desktop-manual/

## English

Docx Revision Analyzer desktop app v0.6.0. Starting with this version, the desktop app has a single release channel. There are no separate preview and regular releases, and every published version is delivered by automatic update.

### Saved-version comparison and archiving

These five features are now on by default. Choices already saved in Settings are kept.

- **Choose what to do with a dropped folder**: Drop one folder on any tab and choose to compare versions of one document or analyze separate documents in batch.
- **Use the confirmed draft order**: The order you confirm with Compare is also used in Review changes and comments, in history searched from there, for the target of new Word comments, and in HTML export.
- **Compare table cells**: For saved versions that contain tables, the app shows the before and after values for each table, row, and column.
- **Customize shared content**: Choose what goes into the HTML report: headings and surrounding text, Word comments, replies, and tags, deleted comment threads, and comment reference URLs.
- **Archive-only monitoring**: Watching a local document no longer writes replies to the original by default.

### Other improvements

- Saved-history search shows the order of cloud versions and what the index could read more clearly. It shows reappearance candidates and keeps your filters for a scoped search.
- When opening from OneDrive or SharePoint fails, the app shows the stage: sign-in, resolving the document link, or reading the current version.
- The flow minimap now defaults to the bottom right so it does not cover the first column.

### Notes

- The Mac app is ad hoc signed and not notarized by Apple. On first launch, choose Open Anyway in System Settings → Privacy & Security. Because it has no Developer ID signature, automatic updates do not work on the Mac. Download new versions from this page.
- Cloud version retrieval has been tested only against a Microsoft Graph mock, not with live OneDrive or SharePoint.
- Writing Word comments with Word for Windows has not yet been verified on a real machine.

User manual: https://kubohiroya.github.io/docx-revision-analyzer/desktop-manual/en/
