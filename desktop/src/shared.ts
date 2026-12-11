/**
 * メインプロセスとレンダラの間でやり取りする型 (preload が window.app として公開する API)。
 *
 * 解析と描画はレンダラで、ライブラリのコア (docx-revision-analyzer/core。ファイルシステムを使わない) で行う。
 * メインプロセスは、ファイルの読み書き・ダイアログ・設定の保存・docx の設定の書き換えだけを受け持つ。
 * 文書や解析結果をネットワークへ送る経路は無い (main.ts で外部への通信を遮断している)。
 */

import type { CommentAnchor, CommentEvent, CommentPassage, CommentState, DocxComment } from "../../src/lib/docxComments";
import type { SavedParagraphRange, SavedTextVersion } from "../../src/lib/lineage";
import type {
  AnalysisResult,
  CategorySpec,
  ClassifierContext,
  DialogSpec,
  ExtensionManifest,
  FigureAnnotationSpec,
  FigureContext,
  FormSpec,
  HighlightSpec,
  LocalizedText,
  PanelSpec,
} from "./extension-api";

export type AppLang = "en" | "ja";

export interface AppSettings {
  /** 表示言語。undefined なら OS の言語 */
  lang?: AppLang;
  /** Ask how to handle a single folder dropped into the app. */
  askFolderDropPurpose?: boolean;
  /** 判定ルールのファイル。undefined なら --bulk-chars 相当の既定ルール */
  rulesPath?: string;
  /**
   * 起動時に GitHub Releases で新しいバージョンを確認するか (既定は確認する)。
   * 確認はメインプロセスだけが行い、文書や解析結果は送らない。署名した配布物でだけ動く
   */
  checkForUpdates?: boolean;
  /** 拡張の外部送信の前に毎回確認するか (id → 確認するか)。無ければ確認する */
  extensionConfirmSends?: Record<string, boolean>;
  /**
   * SVG を作ったあと既定のブラウザで開くか (既定は開く)。「SVG を保存」ではその SVG を、
   * フォルダの一括処理では一覧 (index.html) を開く
   */
  openSvgInBrowser?: boolean;
  /** 拡張モジュールの有効/無効 (id → 有効か)。拡張の仕組みは #15 */
  extensions: Record<string, boolean>;
  /** 解析の設定 (前回の値を覚えておく) */
  analysis: AnalysisSettings;
  /** OneDrive / SharePoint の設定 (クライアント ID は配布物に同梱した値より優先する) */
  microsoft?: { clientId?: string; authority?: string };
  /** 最近 URL から開いた文書 (新しい順) */
  recentUrls?: RecentUrl[];
  /** 監視している文書 (アプリを起動したら監視を再開する) */
  watchTarget?: WatchTarget;
  /** Start the next local watch without writing receipt replies. */
  watchArchiveOnly?: boolean;
  /** 監視の記録の保管先。undefined ならアプリのデータフォルダの watch/ */
  watchRecordsDir?: string;
  /** 保存時のページ (PDF) の設定 */
  pages?: PagesSettings;
  /** Show saved-version comparison in the desktop app. */
  lineagePreview?: boolean;
  revisionHistoryIndexPreview?: boolean;
  historicalSearchPreview?: boolean;
  historicalAnchorPreview?: boolean;
  cloudVersionHistoryPreview?: boolean;
  /** Enable path selection in the saved-version comparison preview. */
  branchTimelinePreview?: boolean;
  /** Enable the local review comment writer on the next launch. */
  reviewCommentWrite?: boolean;
  /** 図のプレビューの設定 (ミニマップの大きさと位置、flow の分割画面の左の幅) */
  viewer?: Partial<Record<"chart" | "flow", { minimap?: { width: number; corner: "tl" | "tr" | "bl" | "br" }; split?: number }>>;
}

export interface RecentUrl {
  url: string;
  name: string;
  /** フォルダ (一括処理) なら "folder" */
  kind?: "file" | "folder";
  /** 次に開くときは、URL を解決し直さずにこれを使う */
  driveId?: string;
  itemId?: string;
  /** 開いた日時 (ISO 8601) */
  openedAt: string;
}

export type CloudOpenStage = "sign-in" | "resolve-link" | "read-current";

export type CloudErrorCode =
  | "notConfigured"
  | "badUrl"
  | "notDocx"
  | "notFolder"
  | "folder"
  | "notFound"
  | "forbidden"
  | "tooLarge"
  | "signInCancelled"
  | "network";

/** 一括処理の対象のファイル */
export type BatchFileRef = { kind: "local"; path: string } | { kind: "cloud"; driveId: string; itemId: string };

/** 一括処理するフォルダ (ローカル、または SharePoint / OneDrive) */
export interface BatchFolder {
  name: string;
  /** ローカルのパス、または Web の URL */
  location: string;
  files: { path: string; name: string; size: number; mtime: string; ref: BatchFileRef; webUrl?: string }[];
  /** 上限に達して一覧を打ち切ったか */
  truncated: boolean;
}

export interface MicrosoftStatus {
  /** クライアント ID が設定されていて、URL から開ける */
  configured: boolean;
  /** サインインしているアカウント (表示名またはユーザー名) */
  account?: string;
}

export interface AnalysisSettings {
  /** 無編集期間がこれ (時間) を超えたら区間を分ける */
  gapThresholdHours: number;
  /** 一括挿入とみなす文字数 (ルールファイルが無いとき) */
  bulkChars: number;
  /** chart の時間の刻み ("auto" / "minute" / "hour" / "day" / 秒数) */
  bucket: string;
  /** chart を無編集期間で分けて描くか */
  chartSplit: boolean;
}

export const DEFAULT_SETTINGS: AppSettings = {
  extensions: {},
  analysis: { gapThresholdHours: 1, bulkChars: 150, bucket: "auto", chartSplit: true },
  askFolderDropPurpose: false,
  lineagePreview: true,
  revisionHistoryIndexPreview: true,
  historicalSearchPreview: true,
  historicalAnchorPreview: true,
  cloudVersionHistoryPreview: true,
  branchTimelinePreview: true,
  reviewCommentWrite: true,
  openSvgInBrowser: true,
  checkForUpdates: true,
  watchArchiveOnly: false,
};

export interface OpenedFile {
  /** ローカルのファイルのパス、または URL から開いた場合はその URL */
  path: string;
  /** URL (OneDrive / SharePoint) から開いた場合。driveId / itemId は監視の問い合わせに使う */
  source?: { kind: "url"; url: string; webUrl?: string; driveId?: string; itemId?: string };
  name: string;
  /** 最終更新日時 (ISO 8601) */
  mtime: string;
  bytes: Uint8Array;
}

export interface LockSaveResult {
  path: string;
  /** もともとロックされていたか (ロックとパスワードを置き換えた) */
  wasLocked: boolean;
  /** もともと「変更履歴の記録」がオンだったか */
  wasTracking: boolean;
  /** 保存時に作成者・日時を削除する設定を外したか */
  removedPersonalInfoSetting: boolean;
}

export interface LoadedRules {
  path: string;
  /** YAML / JSON を解析した値 (検証はレンダラで parseRuleSet により行う) */
  value: unknown;
}

export interface ExtensionListItem {
  id: string;
  manifest?: ExtensionManifest;
  state: "disabled" | "starting" | "active" | "error";
  error?: string;
  enabled: boolean;
}

export interface ExtensionRegistration {
  extId: string;
  name: LocalizedText;
  categories: CategorySpec[];
  classifiers: { id: string; version: string }[];
  annotators: { id: string; version: string }[];
}

/** 拡張が求めた UI の表示 */
export interface ExtensionUiRequest {
  reqId: number;
  kind: "dialog" | "panel" | "form" | "confirmSend" | "confirmOpen";
  ext: { id: string; name: LocalizedText };
  /** confirmSend では送信の宛先と本文 (JSON) */
  spec: DialogSpec | PanelSpec | FormSpec | { url: string; body: string };
}

export type { SendLogEntry } from "./sendLog";

export interface ExtensionsApi {
  list(): Promise<ExtensionListItem[]>;
  setEnabled(id: string, enabled: boolean): Promise<ExtensionListItem[]>;
  registrations(): Promise<ExtensionRegistration[]>;
  classify(
    extId: string,
    classifierId: string,
    ctx: Omit<ClassifierContext, "windowsFor">
  ): Promise<{ highlights: HighlightSpec[]; error?: string }>;
  analysisComplete(result: AnalysisResult): void;
  /** 拡張の図の注釈を求める */
  annotateFigure(
    extId: string,
    annotatorId: string,
    ctx: FigureContext
  ): Promise<{ annotations: FigureAnnotationSpec[]; error?: string }>;
  /** 図の注釈のリンクを開く (確認と送信履歴への記録はメインプロセスが行う)。開いたら true */
  openLink(extId: string, url: string): Promise<boolean>;
  /** 拡張の送信履歴 (古い順) */
  sendLog(id: string): Promise<import("./sendLog").SendLogEntry[]>;
  /** 送信履歴が変わったとき */
  onSendLogChanged(cb: (id: string) => void): void;
  /** 拡張の UI の表示を受け取る。dialog / form は結果を返す */
  onUiRequest(cb: (req: ExtensionUiRequest) => Promise<unknown>): void;
}

/** 保存時のページ (PDF) の画像の解像度: 低 (96 dpi) / 中 (150 dpi) / 高 (そのまま) */
export type ImageQuality = "low" | "medium" | "high";

export interface PagesSettings {
  /** 保存時のページを作るか (既定は作る。作る手段 (LibreOffice / OneDrive) が無ければ何もしない) */
  enabled?: boolean;
  /** LibreOffice の soffice のパス (既定の場所に無いとき) */
  libreOfficePath?: string;
  imageQuality?: ImageQuality;
  /** 埋め込みフォント: OS のフォントで代用する (取り除く。横書きだけの文書) / 埋め込んだまま */
  fonts?: "substitute" | "embed";
}

/** LibreOffice が見つからないときの、保存時のページの失敗の理由 (画面では案内に置き換える) */
export const NO_LIBREOFFICE = "LibreOffice was not found";
/** 監視していない文書が、開いた後に変わっていたときの失敗の理由 (画面では案内に置き換える) */
export const DOC_CHANGED = "The document has changed since it was opened";

export interface PagesStatus {
  enabled: boolean;
  /** 見つかった LibreOffice の soffice */
  libreOffice?: string;
  imageQuality: ImageQuality;
  fonts: "substitute" | "embed";
}

/** 保存時のページを作る文書: 開いている文書のパス (または URL)。OneDrive の文書は driveId / itemId も */
export interface PagesTarget {
  path: string;
  cloud?: { driveId: string; itemId: string };
  /** 開いている文書の内容の SHA-256 と更新日時 (監視していない文書の PDF を、文書を読み直さずに探す) */
  sha256?: string;
  mtime?: string;
}

/** 版 (監視している文書は保存ごとの版、そうでなければ今の文書 = 0) の保存時のページの状態 */
export interface SavedVersion {
  n: number;
  /** 保存した日時 (ファイルの更新日時、ISO 8601) */
  savedAt: string;
  state: "none" | "pending" | "done" | "failed";
  pageCount?: number;
  error?: string;
  source?: "libreoffice" | "graph";
  /** 埋め込みフォントを取り除いたか */
  fontsStripped?: boolean;
  bytes?: number;
}

export interface PagesApi {
  status(): Promise<PagesStatus>;
  list(target: PagesTarget): Promise<SavedVersion[]>;
  /** 版の保存時のページを作る (作成中・作成済みならそのまま) */
  request(target: PagesTarget, n: number): Promise<SavedVersion | undefined>;
  /** 版の保存時のページ (0 から) を、maxWidth × maxHeight (画素) に収まる画像にする */
  render(target: PagesTarget, n: number, page: number, maxWidth: number, maxHeight: number): Promise<{ dataUrl: string; pageCount: number }>;
  /** LibreOffice の場所を選ぶ (reset なら既定の場所を探す) */
  chooseLibreOffice(reset?: boolean): Promise<PagesStatus>;
  /** 保存時のページが作られた・失敗したとき (対象の文書のパス) */
  onChanged(cb: (path: string) => void): void;
}

/** 監視する文書: ローカルのファイル、または OneDrive / SharePoint の文書 (Graph に一定間隔で問い合わせる) */
export type WatchTarget =
  | { kind: "local"; path: string; archiveOnly?: boolean }
  | { kind: "cloud"; url: string; driveId: string; itemId: string; name: string; webUrl?: string };

/** 文書の監視の状態 */
export interface WatchStatus {
  /** 監視しているか */
  watching: boolean;
  /** 「保全済み」の返信を書き込めるか (OneDrive / SharePoint の文書には書き込まない) */
  canWrite: boolean;
  /** 監視している文書 (ファイルのパス、または URL) */
  path?: string;
  /** 記録の保管先 (この下に文書ごとのフォルダがある) */
  recordsRoot: string;
  /** この文書の記録のフォルダ */
  dir?: string;
  /** 保管した版の数 */
  versions: number;
  /** コメントの状態 (記録番号の順) */
  comments: CommentState[];
  /** 「保全済み」の返信の、書き込みを待っている数と書き込んだ数 */
  pendingReceipts: number;
  writtenReceipts: number;
  /** 監視していない間に文書が変わっていたことの数 */
  gaps: number;
}

/** 監視している文書が保存された (または監視を始めた) */
export interface WatchUpdateMessage {
  kind: "initial" | "saved" | "catchUp";
  file: OpenedFile;
  status: WatchStatus;
  events: CommentEvent[];
  /** 新しく保管した版の番号 */
  version?: number;
  /** 監視していない間に文書が変わっていた */
  gap: boolean;
}

/** 文書が閉じられたので「保全済み」の返信を書き込んだ */
export interface WatchReceiptsMessage {
  file: OpenedFile;
  status: WatchStatus;
  written: number;
  skipped: number;
}

export type CommentHistoryTarget = Pick<OpenedFile, "path" | "name">;

export interface CommentHistoryRow extends CommentState {
  members: string[];
  tags: string[];
  receiptPending: boolean;
}

export interface CommentObservation {
  type: "resolved" | "reopened" | "removed" | "reappeared";
  at: string;
  version?: number;
}

export interface CommentHistoryDetail {
  version?: { n: number; archivedAt: string };
  versionUnavailable: boolean;
  passage?: CommentPassage;
  locatedByContext?: boolean;
  recordedAnchor?: CommentAnchor;
  comments: DocxComment[];
  observations: CommentObservation[];
}

export interface SavedVersionThread {
  key: string;
  ranges: SavedParagraphRange[];
  detail: CommentHistoryDetail;
}

export interface VersionTextCounts {
  characters: number;
  words: number;
}

export type SavedLineageVersion = SavedTextVersion & {
  threads: SavedVersionThread[];
  commentsUnavailable?: boolean;
  fileCreatedAt?: string;
  fileSize?: number;
  revisionCount?: number;
  originalTextCounts?: Record<AppLang, VersionTextCounts>;
  /** Stable tie-breaker for files with the same name, timestamps, and bytes. */
  sourcePathHash?: string;
  openId?: string;
};

export type SavedVersionFigureSource = { ok: true; bytes: Uint8Array }
  | { ok: false; reason: "unavailable" | "changed" };

export type SavedVersionCommentRequest = import("../../src/lib/docxComments").NewWordComment;
export type SavedVersionCommentError = "disabled" | "unavailable" | "changed" | "locked" | "readOnly" | "unsupported" | "saveFailed";
export type SavedVersionCommentResult = { ok: true; version: SavedLineageVersion; backupPath: string }
  | { ok: false; reason: SavedVersionCommentError };

export interface WatchApi {
  /** 文書の監視を始める (ほかの文書の監視はやめる) */
  start(target: WatchTarget): Promise<WatchUpdateMessage>;
  stop(): Promise<WatchStatus>;
  status(): Promise<WatchStatus>;
  /** 記録の保管先を選ぶ (null なら既定に戻す)。キャンセルなら今の状態をそのまま返す */
  chooseRecordsDir(reset?: boolean): Promise<WatchStatus>;
  /** 記録のフォルダを開く */
  openRecordsDir(): Promise<void>;
  commentHistory(target: CommentHistoryTarget): Promise<CommentHistoryRow[]>;
  commentDetail(target: CommentHistoryTarget, key: string): Promise<CommentHistoryDetail | undefined>;
  savedVersionsForComparison(target: CommentHistoryTarget): Promise<SavedLineageVersion[]>;
  openCommentLink(url: string): Promise<void>;
  onUpdate(cb: (msg: WatchUpdateMessage) => void): void;
  onReceipts(cb: (msg: WatchReceiptsMessage) => void): void;
  onError(cb: (message: string) => void): void;
}

export interface AppApi {
  extensions: ExtensionsApi;
  watch: WatchApi;
  pages: PagesApi;
  /** ファイルを開くダイアログ。キャンセルなら null */
  openDocxDialog(): Promise<OpenedFile | null>;
  chooseSavedVersions(): Promise<SavedLineageVersion[] | null>;
  chooseSavedVersionFolders(): Promise<SavedLineageVersion[] | null>;
  loadSavedVersionPaths(paths: string[]): Promise<SavedLineageVersion[]>;
  openSavedVersion(id: string): Promise<void>;
  readSavedVersionFigureSource(id: string): Promise<SavedVersionFigureSource>;
  historyFeatures(): Promise<{ index: boolean; search: boolean; anchors: boolean; cloud: boolean }>;
  listCloudVersions(path: string): Promise<{ items: import("./cloudVersionGraph").CloudVersionItem[]; error?: string }>;
  importCloudVersions(path: string, ids: string[]): Promise<import("./cloudVersionImport").CloudVersionImportResult & { error?: string }>;
  cancelCloudVersions(path: string): Promise<void>;
  onCloudVersionProgress(callback: (update: { path: string; done: number; total: number }) => void): () => void;
  readSavedVersionRevisions(id: string): Promise<import("../../src/lib/revisionHistory").RevisionHistoryRead>;
  reviewCommentWriteEnabled(): Promise<boolean>;
  addSavedVersionComment(id: string, comment: SavedVersionCommentRequest): Promise<SavedVersionCommentResult>;
  /** パスのファイルを読む (ドロップされたファイルなど) */
  readDocx(path: string): Promise<OpenedFile>;
  /** OneDrive / SharePoint の URL (または最近開いた文書) を開く。必要ならブラウザでサインインする */
  openUrl(target: { url: string } | { recent: string }): Promise<{ file?: OpenedFile; error?: { code: CloudErrorCode; message: string; stage?: CloudOpenStage } }>;
  recentUrls(): Promise<RecentUrl[]>;
  removeRecentUrl(url: string): Promise<RecentUrl[]>;
  microsoftStatus(): Promise<MicrosoftStatus>;
  microsoftSignOut(): Promise<MicrosoftStatus>;
  /** メインプロセスから「この URL を開いて」と指示されたとき (スモークテスト) */
  onOpenUrl(cb: (url: string) => void): void;
  /** パスがフォルダかファイルか */
  inspectPath(p: string): Promise<"directory" | "file" | "missing" | "other">;
  /** ローカルのフォルダの下の .docx を一覧する (そのフォルダを書き込み先として許可する) */
  listLocalFolder(dir: string): Promise<BatchFolder>;
  /** SharePoint / OneDrive のフォルダの URL の下の .docx を一覧する */
  listCloudFolder(url: string): Promise<{ folder?: BatchFolder; error?: { code: CloudErrorCode; message: string } }>;
  readBatchFile(ref: BatchFileRef): Promise<Uint8Array>;
  /** 出力先のフォルダを選ぶ (新しいフォルダも作れる)。キャンセルなら null */
  chooseOutputDir(suggestedName: string): Promise<string | null>;
  /** 出力先のフォルダの中に書き込む (.svg / .csv / .html のみ)。書き込んだパスを返す */
  writeOutput(root: string, rel: string, content: string): Promise<string>;
  showFolder(dir: string): Promise<void>;
  /** 一括処理の出力先の一覧 (index.html) を既定のブラウザで開く */
  openSummaryInBrowser(dir: string): Promise<void>;
  /** 開いている (または一括処理した) OneDrive / SharePoint の文書の URL を既定のブラウザで開く */
  openSourceLink(url: string): Promise<boolean>;
  /** ドロップされた File のパス */
  pathForFile(file: File): string;
  /** 変更履歴の作成者・日時が保存されるよう文書の設定を書き換える (元のファイルはバックアップ)。バックアップのパスを返す */
  preserveHistory(path: string): Promise<{ backupPath?: string }>;
  /** ルールファイルを選ぶダイアログ。キャンセルなら null */
  chooseRulesDialog(): Promise<LoadedRules | null>;
  /** 保存してあるパスのルールファイルを読む */
  readRules(path: string): Promise<LoadedRules>;
  /**
   * 文書に変更履歴のロックをかけたものを作り、保存ダイアログで保存する。保存したパスと、書き換えた内容を返す
   * (キャンセルなら null)。password が空ならパスワード無しのロック
   */
  saveLockedDocx(bytes: Uint8Array, defaultName: string, password: string): Promise<LockSaveResult | null>;
  /** 保存ダイアログを出してバイト列を書き出す。保存したパス (キャンセルなら null) を返す */
  saveFile(defaultName: string, data: Uint8Array | string, kind: "svg" | "png" | "html"): Promise<string | null>;
  getSettings(): Promise<AppSettings>;
  setSettings(settings: AppSettings): Promise<void>;
  /** OS の言語 */
  systemLang(): Promise<AppLang>;
  /** メインプロセスから「このファイルを開いて」と指示されたとき (Finder からのドロップ・スモークテスト) */
  onOpenPath(cb: (path: string) => void): void;
  onOpenVersionPaths(cb: (paths: string[]) => void): void;
  /** アプリのバージョン */
  version(): Promise<string>;
  /** 自動更新が使えるか (配布物として起動している場合だけ true) */
  updatesAvailable(): Promise<boolean>;
}

declare global {
  interface Window {
    app: AppApi;
  }
}
