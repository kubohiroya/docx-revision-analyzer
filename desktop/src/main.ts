/**
 * デスクトップアプリのメインプロセス。
 *
 *  - ファイルの読み書き・ダイアログ・設定の保存・docx の設定の書き換えを受け持つ (IPC)。
 *  - 解析はすべてローカル (レンダラ) で行う。文書や本文をどこにも送らないよう、外部への通信を
 *    すべて遮断し、別ウィンドウの表示やページの移動も禁止する。
 *  - スモークテスト: 環境変数 DRA_SMOKE_FILE を指定すると、ウィンドウを表示せずにそのファイルを開き、
 *    各タブの画面を DRA_SMOKE_OUT (フォルダ) に PNG で保存して終了する。
 */

import { app, BrowserWindow, dialog, ipcMain, protocol, session, shell } from "electron";
import { autoUpdater } from "electron-updater";
import * as fs from "fs";
import * as path from "path";
import { parse as parseYaml } from "yaml";
import { enableHistoryPreservation } from "../../src/node/historyFile";
import { lockDocxBytes } from "../../src/node/lockFile";
import { macSystemLocale } from "../../src/node/locale";
import { langFromLocale } from "../../src/lib/i18n";
import { AppLang, AppSettings, DEFAULT_SETTINGS, ExtensionListItem, LoadedRules, LockSaveResult, MicrosoftStatus, OpenedFile, RecentUrl } from "./shared";
import { CloudVersionImport } from "./cloudVersionImport";
import { CloudVersionError } from "./cloudVersionGraph";
import { MicrosoftClient, MicrosoftConfig, MicrosoftError } from "./microsoft";
import { EXT_SCHEME, ExtensionManager } from "./extensions";
import { NetMediator } from "./sendLog";
import { isSourceLink, listVersionInputFiles, registerBatchIpc, rememberSource } from "./batchMain";
import { openFileInBrowser } from "./openInBrowser";
import { registerWatchIpc, stopWatching } from "./watchMain";
import { addSavedVersionComment, readSavedVersionFigureSource, readSavedVersionRevisions, readSelectedSavedVersions, savedVersionFile } from "./savedLineage";
import { disposePages, registerPagesIpc } from "./pages/pagesMain";
import { PDF_SCHEME } from "./pages/pdfHost";
import type { AnalysisResult, ClassifierContext, FigureContext } from "./extension-api";

// 拡張のページ (dra-ext://<id>/) を、ES モジュールを読み込める安全なオリジンとして扱う
// 保存時のページを描く pdf.js のページ (dra-pdf://) も同じ扱い (pages/pdfHost.ts)
protocol.registerSchemesAsPrivileged([
  { scheme: EXT_SCHEME, privileges: { standard: true, secure: true, supportFetchAPI: true } },
  { scheme: PDF_SCHEME, privileges: { standard: true, secure: true, supportFetchAPI: true } },
]);

const smokeFile = process.env.DRA_SMOKE_FILE ?? process.env.DRA_SMOKE_URL ?? process.env.DRA_SMOKE_START ?? process.env.DRA_SMOKE_BATCH;
// テスト用: 設定・拡張のデータの置き場所を変える (利用者のデータに触れないため)
if (process.env.DRA_USER_DATA) app.setPath("userData", path.resolve(process.env.DRA_USER_DATA));
const smokeOut = process.env.DRA_SMOKE_OUT;

let mainWindow: BrowserWindow | undefined;
let extensions: ExtensionManager | undefined;
let mediator: NetMediator | undefined;

/** 既定のブラウザで開く。スモークテストでは実際には開かず、記録だけにする */
export function openExternal(url: string): Promise<void> {
  if (isSmokeRun()) {
    console.log(`smoke: would open ${url}`);
    return Promise.resolve();
  }
  return shell.openExternal(url);
}

function isSmokeRun(): boolean {
  return !!(process.env.DRA_SMOKE_FILE || process.env.DRA_SMOKE_URL || process.env.DRA_SMOKE_START || process.env.DRA_SMOKE_BATCH);
}
let microsoft: MicrosoftClient | undefined;
const MAX_RECENT_URLS = 20;

/**
 * Microsoft のアプリ (クライアント) ID: 環境変数 DRA_MS_CLIENT_ID > 設定 > 配布物に同梱した microsoft.json の順。
 * 登録の手順は DISTRIBUTION.md
 */
function microsoftConfig(): MicrosoftConfig | undefined {
  const s = loadSettings().microsoft;
  let bundled: MicrosoftConfig | undefined;
  try {
    bundled = JSON.parse(fs.readFileSync(path.join(app.getAppPath(), "microsoft.json"), "utf-8"));
  } catch {
    bundled = undefined;
  }
  const clientId = process.env.DRA_MS_CLIENT_ID || s?.clientId || bundled?.clientId;
  if (!clientId) return undefined;
  return { clientId, authority: process.env.DRA_MS_AUTHORITY || s?.authority || bundled?.authority };
}

async function microsoftStatus(): Promise<MicrosoftStatus> {
  if (!microsoft?.configured()) return { configured: false };
  try {
    const a = await microsoft.account();
    return { configured: true, account: a ? a.name || a.username : undefined };
  } catch {
    return { configured: true };
  }
}

function rememberUrl(entry: RecentUrl): RecentUrl[] {
  const s = loadSettings();
  const list = [entry, ...(s.recentUrls ?? []).filter((r) => r.url !== entry.url)].slice(0, MAX_RECENT_URLS);
  s.recentUrls = list;
  saveSettings(s);
  return list;
}
/** スモークテストで有効にする拡張 (設定には保存しない) */
const smokeExtension = process.env.DRA_SMOKE_EXTENSION;
let nextUiRequest = 1;
/** 起動時の拡張の起動が終わったら解決する (ファイルを開くのはその後) */
let extensionsReady: Promise<void> = Promise.resolve();
const uiRequests = new Map<number, (value: unknown) => void>();
let rendererReady = false;
let versionInputSession = false;
const pendingOpenPaths: string[] = [];
let pendingAsVersions = false;
let openPathTimer: ReturnType<typeof setTimeout> | undefined;

function settingsPath(): string {
  return path.join(app.getPath("userData"), "settings.json");
}

function loadSettings(): AppSettings {
  try {
    const raw = JSON.parse(fs.readFileSync(settingsPath(), "utf-8"));
    return {
      ...DEFAULT_SETTINGS,
      ...raw,
      extensions: { ...DEFAULT_SETTINGS.extensions, ...(raw.extensions ?? {}) },
      analysis: { ...DEFAULT_SETTINGS.analysis, ...(raw.analysis ?? {}) },
    };
  } catch {
    return structuredClone(DEFAULT_SETTINGS);
  }
}

function saveSettings(s: AppSettings): void {
  fs.mkdirSync(path.dirname(settingsPath()), { recursive: true });
  fs.writeFileSync(settingsPath(), JSON.stringify(s, null, 2), "utf-8");
}

async function readDocx(p: string): Promise<OpenedFile> {
  const [bytes, stat] = await Promise.all([fs.promises.readFile(p), fs.promises.stat(p)]);
  return { path: p, name: path.basename(p), mtime: stat.mtime.toISOString(), bytes: new Uint8Array(bytes) };
}

async function readRules(p: string): Promise<LoadedRules> {
  return { path: p, value: parseYaml(await fs.promises.readFile(p, "utf-8")) };
}

function systemLang(): AppLang {
  return langFromLocale(macSystemLocale() ?? app.getLocale()) ?? "en";
}

/** 外部への通信・ページの移動・新しいウィンドウを禁止する */
function lockDown(): void {
  session.defaultSession.webRequest.onBeforeRequest((details, callback) => {
    const ok = details.url.startsWith("file:") || details.url.startsWith("devtools:") || details.url.startsWith("blob:") || details.url.startsWith("data:");
    callback({ cancel: !ok });
  });
  session.defaultSession.setPermissionRequestHandler((_wc, _perm, callback) => callback(false));
  app.on("web-contents-created", (_e, contents) => {
    contents.setWindowOpenHandler(({ url }) => {
      // README などのリンクは既定のブラウザで開く (アプリ内には読み込まない)
      if (/^https:\/\/github\.com\//.test(url)) void shell.openExternal(url);
      return { action: "deny" };
    });
    contents.on("will-navigate", (e) => e.preventDefault());
  });
}

function versionReviewEnabled(): boolean {
  return versionInputSession || loadSettings().lineagePreview === true;
}

async function loadVersionInputs(paths: readonly string[]) {
  return readSelectedSavedVersions(await listVersionInputFiles(paths), true);
}

function registerIpc(): void {
  const historyAtLaunch = loadSettings();
  const historyFeatures = () => {
    const active = versionReviewEnabled();
    const index = active && historyAtLaunch.revisionHistoryIndexPreview === true;
    return {
      index, search: index && historyAtLaunch.historicalSearchPreview === true,
      anchors: index && historyAtLaunch.historicalAnchorPreview === true,
      cloud: active && historyAtLaunch.cloudVersionHistoryPreview === true,
    };
  };
  let cloudHistory: { path: string; session: CloudVersionImport } | undefined;
  function historySession(event: Electron.IpcMainInvokeEvent, source: unknown): CloudVersionImport | undefined {
    if (event.sender !== mainWindow?.webContents || event.senderFrame !== event.sender.mainFrame ||
        !historyFeatures().cloud || typeof source !== "string" || cloudHistory?.path !== source) return undefined;
    return cloudHistory.session;
  }
  const versionError = (error: unknown) => error instanceof CloudVersionError ? error.reason : "network";
  ipcMain.handle("list-cloud-versions", async (event, source: unknown) => {
    const history = historySession(event, source);
    if (!history) return { items: [], error: "sign-in" };
    try {
      return await history.list();
    } catch (error) {
      return { items: [], error: versionError(error) };
    }
  });
  ipcMain.handle("import-cloud-versions", async (event, source: unknown, ids: unknown) => {
    const history = historySession(event, source);
    if (!history || !Array.isArray(ids) || !ids.length || !ids.every(id => typeof id === "string")) {
      return { versions: [], failures: [], error: "invalid" };
    }
    try {
      return await history.import(ids, (done, total) => {
        if (!event.sender.isDestroyed()) event.sender.send("cloud-version-progress", { path: source, done, total });
      });
    } catch (error) {
      return { versions: [], failures: [], error: versionError(error) };
    }
  });
  ipcMain.handle("cancel-cloud-versions", (event, source: unknown) => historySession(event, source)?.cancel());
  ipcMain.handle("history-features", () => historyFeatures());
  ipcMain.handle("read-saved-version-revisions", (event, id: unknown) => {
    if (event.sender !== mainWindow?.webContents || event.senderFrame !== event.sender.mainFrame) {
      return { status: "disabled", records: [] };
    }
    return readSavedVersionRevisions(id, historyFeatures().index);
  });
  const reviewCommentWriteAtLaunch = loadSettings().reviewCommentWrite === true;
  const reviewCommentWriteEnabled = () => reviewCommentWriteAtLaunch && versionReviewEnabled();
  ipcMain.handle("open-docx-dialog", async () => {
    const r = await dialog.showOpenDialog(mainWindow!, {
      properties: ["openFile"],
      filters: [{ name: "Word", extensions: ["docx"] }],
    });
    return r.canceled || r.filePaths.length === 0 ? null : readDocx(r.filePaths[0]);
  });
  ipcMain.handle("choose-saved-versions", async () => {
    if (!versionReviewEnabled()) return null;
    const r = await dialog.showOpenDialog(mainWindow!, {
      properties: ["openFile", "multiSelections"],
      filters: [{ name: "Word", extensions: ["docx"] }],
    });
    return r.canceled ? null : loadVersionInputs(r.filePaths);
  });
  ipcMain.handle("choose-saved-version-folders", async () => {
    if (!versionReviewEnabled()) return null;
    const r = await dialog.showOpenDialog(mainWindow!, { properties: ["openDirectory", "multiSelections"] });
    return r.canceled ? null : loadVersionInputs(r.filePaths);
  });
  ipcMain.handle("load-saved-version-paths", (event, paths: unknown) => {
    if (event.sender !== mainWindow?.webContents || event.senderFrame !== event.sender.mainFrame ||
        !Array.isArray(paths) || !paths.length || !paths.every((input): input is string => typeof input === "string" && input !== "")) return [];
    versionInputSession = true;
    return loadVersionInputs(paths);
  });
  ipcMain.handle("open-saved-version", async (_e, id: unknown) => {
    if (!versionReviewEnabled()) return;
    const failure = await shell.openPath(await savedVersionFile(id));
    if (failure) throw new Error(failure);
  });
  ipcMain.handle("read-saved-version-figure-source", (event, id: unknown) => {
    if (event.sender !== mainWindow?.webContents || event.senderFrame !== event.sender.mainFrame || !versionReviewEnabled()) {
      return { ok: false, reason: "unavailable" };
    }
    return readSavedVersionFigureSource(id);
  });
  ipcMain.handle("review-comment-write-enabled", () => reviewCommentWriteEnabled());
  ipcMain.handle("add-saved-version-comment", (event, id: unknown, comment: unknown) => {
    if (event.sender !== mainWindow?.webContents || event.senderFrame !== event.sender.mainFrame || !reviewCommentWriteEnabled()) {
      return { ok: false, reason: "disabled" };
    }
    return addSavedVersionComment(id, comment);
  });
  ipcMain.handle("read-docx", (_e, p: string) => readDocx(p));
  ipcMain.handle("open-url", async (_e, target: { url: string } | { recent: string }) => {
    if (!microsoft) return { error: { code: "notConfigured", message: "" } };
    const recent = "recent" in target ? (loadSettings().recentUrls ?? []).find((r) => r.url === target.recent) : undefined;
    const url = "url" in target ? target.url.trim() : target.recent;
    // 最近開いたフォルダは、一括処理として開き直す
    if (recent?.kind === "folder") return { error: { code: "folder", message: recent.name } };
    try {
      // 最近開いた文書は、前回の driveId / itemId で開く (共有リンクの解決を省く)。失敗したら URL から開き直す
      let f;
      try {
        f = recent?.driveId && recent.itemId ? await microsoft.open({ driveId: recent.driveId, itemId: recent.itemId }) : undefined;
      } catch {
        f = undefined;
      }
      f ??= await microsoft.open({ url });
      cloudHistory?.session.cancel();
      cloudHistory = undefined;
      if (historyAtLaunch.cloudVersionHistoryPreview) {
        if (f.accountId && f.driveId && f.itemId) cloudHistory = {
          path: url,
          session: new CloudVersionImport(path.join(app.getPath("userData"), "cloud-version-history"), {
            ...f, account: f.accountId,
          }, microsoft),
        };
      }
      rememberUrl({ url, name: f.name, driveId: f.driveId, itemId: f.itemId, openedAt: new Date().toISOString() });
      const webUrl = f.webUrl ?? url;
      rememberSource(webUrl);
      const file: OpenedFile = {
        path: url,
        name: f.name,
        mtime: f.mtime,
        bytes: f.bytes,
        source: { kind: "url", url, webUrl, driveId: f.driveId, itemId: f.itemId },
      };
      return { file };
    } catch (err) {
      const code = err instanceof MicrosoftError ? err.code : "network";
      const stage = err instanceof MicrosoftError ? err.stage : undefined;
      return { error: { code, stage, message: err instanceof Error ? err.message : String(err) } };
    }
  });
  ipcMain.handle("recent-urls", () => loadSettings().recentUrls ?? []);
  ipcMain.handle("remove-recent-url", (_e, url: string) => {
    const s = loadSettings();
    s.recentUrls = (s.recentUrls ?? []).filter((r) => r.url !== url);
    saveSettings(s);
    return s.recentUrls;
  });
  ipcMain.handle("ms-status", () => microsoftStatus());
  ipcMain.handle("ms-sign-out", async () => {
    cloudHistory?.session.cancel();
    cloudHistory = undefined;
    await microsoft?.signOut();
    return microsoftStatus();
  });
  ipcMain.handle("preserve-history", async (_e, p: string) => {
    const r = await enableHistoryPreservation(p);
    return { backupPath: r.backupPath };
  });
  ipcMain.handle("choose-rules-dialog", async () => {
    const r = await dialog.showOpenDialog(mainWindow!, {
      properties: ["openFile"],
      filters: [{ name: "Rules (YAML / JSON)", extensions: ["yml", "yaml", "json"] }],
    });
    return r.canceled || r.filePaths.length === 0 ? null : readRules(r.filePaths[0]);
  });
  ipcMain.handle("read-rules", (_e, p: string) => readRules(p));
  ipcMain.handle("save-file", async (_e, defaultName: string, data: Uint8Array | string, kind: "svg" | "png" | "html") => {
    if (kind === "html" && (typeof data !== "string" || !versionReviewEnabled())) return null;
    const r = await dialog.showSaveDialog(mainWindow!, {
      defaultPath: defaultName,
      filters: [{ name: kind.toUpperCase(), extensions: [kind] }],
    });
    if (r.canceled || !r.filePath) return null;
    if (kind === "html") {
      if (path.extname(r.filePath).toLowerCase() !== ".html") throw new Error("Choose a filename ending in .html.");
      // Replace the selected directory entry without following a symlink or overwriting a hard-linked original.
      const temporary = await fs.promises.mkdtemp(path.join(path.dirname(r.filePath), ".dra-report-"));
      try {
        const file = path.join(temporary, "report.html");
        await fs.promises.writeFile(file, data);
        await fs.promises.rename(file, r.filePath);
      } finally {
        await fs.promises.rm(temporary, { recursive: true, force: true });
      }
    } else {
      await fs.promises.writeFile(r.filePath, typeof data === "string" ? data : Buffer.from(data));
    }
    // 開けなくても保存はできているので、保存の結果は変えない
    if (kind === "svg" && loadSettings().openSvgInBrowser) void openFileInBrowser(r.filePath).catch((err) => console.error(err));
    return r.filePath;
  });
  ipcMain.handle("save-locked-docx", async (_e, bytes: Uint8Array, defaultName: string, password: string): Promise<LockSaveResult | null> => {
    // 先にロックをかけ、かけられない文書 (settings.xml が無いなど) なら保存ダイアログを出さずにエラーにする
    const r = await lockDocxBytes(bytes, password || undefined);
    const d = await dialog.showSaveDialog(mainWindow!, {
      defaultPath: defaultName,
      filters: [{ name: "Word", extensions: ["docx"] }],
    });
    if (d.canceled || !d.filePath) return null;
    await fs.promises.writeFile(d.filePath, r.output);
    return { path: d.filePath, wasLocked: r.wasLocked, wasTracking: r.wasTracking, removedPersonalInfoSetting: r.removedPersonalInfoSetting };
  });
  ipcMain.handle("get-settings", () => loadSettings());
  ipcMain.handle("set-settings", (_e, s: AppSettings) => {
    const previous = loadSettings();
    const turnedOn = s.checkForUpdates && !previous.checkForUpdates;
    // The watch IPC handlers own the active target and its mode.
    saveSettings({ ...s, watchTarget: previous.watchTarget });
    if (s.checkForUpdates !== true) autoUpdater.autoInstallOnAppQuit = false;
    else if (turnedOn) checkForUpdates();
  });
  ipcMain.handle("updates-available", () => app.isPackaged);

  // 拡張
  ipcMain.handle("ext:list", () => extensionList());
  ipcMain.handle("ext:set-enabled", async (_e, id: string, enabled: boolean) => {
    const s = loadSettings();
    s.extensions[id] = enabled;
    saveSettings(s);
    // 無効にした拡張の、まだ送っていない送信は破棄する
    if (!enabled) mediator?.discard(id);
    await syncExtensions();
    return extensionList();
  });
  ipcMain.handle("ext:send-log", (_e, id: string) => mediator?.log(id) ?? []);
  ipcMain.handle("ext:annotate-figure", (_e, extId: string, annotatorId: string, ctx: FigureContext) =>
    extensions ? extensions.annotateFigure(extId, annotatorId, ctx) : { annotations: [], error: "extensions are not available" }
  );
  ipcMain.handle("ext:open-link", async (_e, extId: string, url: string) => {
    const m = extensions?.manifest(extId);
    if (!m || !mediator) return false;
    // 元の文書 (OneDrive / SharePoint) へのリンクは、アプリが得た URL なので確認せずに開く (送信履歴には記録する)
    return mediator.openLink(m, url, extensions!.linkAllowed(extId, url) || isSourceLink(url), isSourceLink(url));
  });
  ipcMain.handle("ext:registrations", () => extensions?.registrations() ?? []);
  ipcMain.handle("ext:classify", (_e, extId: string, classifierId: string, ctx: Omit<ClassifierContext, "windowsFor">) =>
    extensions ? extensions.classify(extId, classifierId, ctx) : { highlights: [], error: "extensions are not available" }
  );
  ipcMain.on("ext:analysis-complete", (_e, result: AnalysisResult) => extensions?.analysisComplete(result));
  ipcMain.on("ext-ui-reply", (_e, msg: { reqId: number; value: unknown }) => {
    uiRequests.get(msg.reqId)?.(msg.value);
    uiRequests.delete(msg.reqId);
  });
  ipcMain.handle("system-lang", () => systemLang());
  ipcMain.handle("version", () => app.getVersion());
  ipcMain.on("renderer-ready", (event) => {
    if (event.sender !== mainWindow?.webContents) return;
    rendererReady = true;
    // スモークテスト: フォルダの一括処理 (DRA_SMOKE_BATCH にローカルのフォルダ、または SharePoint の URL)
    if (process.env.DRA_SMOKE_BATCH) {
      const b = process.env.DRA_SMOKE_BATCH;
      const target = /^https:/.test(b) ? { kind: "cloud", url: b } : { kind: "local", path: path.resolve(b) };
      void extensionsReady.then(() => mainWindow?.webContents.send("smoke-batch", target));
      return;
    }
    // スモークテスト: 起動画面 (ファイルを開く前) だけを撮る
    if (process.env.DRA_SMOKE_START) {
      setTimeout(() => void captureStart(), 800);
      return;
    }
    if (process.env.DRA_SMOKE_FILE) {
      const p = path.resolve(process.env.DRA_SMOKE_FILE);
      void extensionsReady.then(() => mainWindow?.webContents.send("open-path", p));
    } else if (process.env.DRA_SMOKE_URL) {
      void extensionsReady.then(() => mainWindow?.webContents.send("open-url", process.env.DRA_SMOKE_URL));
    } else {
      void extensionsReady.then(flushOpenPaths);
    }
  });
  ipcMain.on("smoke-batch-done", () => void captureStart("smoke-batch.png"));
  ipcMain.on("smoke-analyzed", (_e, summary: { ok: boolean; message: string }) => void runSmokeCapture(summary));
}

async function captureStart(name = "smoke-start.png"): Promise<void> {
  if (!mainWindow) return;
  const out = smokeOut ?? process.cwd();
  fs.mkdirSync(out, { recursive: true });
  const file = path.join(out, name);
  fs.writeFileSync(file, (await mainWindow.webContents.capturePage()).toPNG());
  console.log(`smoke: wrote ${file}`);
  app.exit(0);
}

/** スモークテスト: 図のプレビューの操作を合成したイベントで行い、結果 (検査の名前 → 合格か) を返す */
const SMOKE_INTERACTION_JS = `(async () => {
  const wait = (ms) => new Promise((r) => setTimeout(r, ms));
  const v = window.__viewer;
  const out = {};
  window.__showTab("flow");
  await wait(200);
  const vp = document.querySelector("#pane-flow .viewport");
  const box = vp.getBoundingClientRect();
  const cx = box.left + box.width / 2, cy = box.top + box.height / 2;
  v.zoom("flow", 2);
  const z0 = v.state("flow").zoom;
  vp.dispatchEvent(new WheelEvent("wheel", { deltaY: -200, ctrlKey: true, clientX: cx, clientY: cy, bubbles: true, cancelable: true }));
  out.wheelZoomIn = v.state("flow").zoom > z0;
  vp.dispatchEvent(new WheelEvent("wheel", { deltaY: 200, bubbles: true, cancelable: true }));
  out.plainWheelKeepsZoom = Math.abs(v.state("flow").zoom - z0 * Math.exp(0.3)) < 0.01;
  const s0 = v.state("flow");
  const p = (type, x, y) => new PointerEvent(type, { pointerId: 7, button: 0, buttons: 1, clientX: x, clientY: y, bubbles: true, cancelable: true });
  vp.dispatchEvent(p("pointerdown", cx, cy));
  vp.dispatchEvent(p("pointermove", cx - 60, cy - 40));
  vp.dispatchEvent(p("pointermove", cx - 120, cy - 80));
  vp.dispatchEvent(p("pointerup", cx - 120, cy - 80));
  const s1 = v.state("flow");
  out.dragPans = Math.abs(s1.left - s0.left - 120) <= 1 && Math.abs(s1.top - s0.top - 80) <= 1;
  v.zoom("flow", 0.5);
  await wait(50);
  const frame = vp.querySelector('[data-column="1"] > g[data-page="0"] rect.dra-page');
  frame.dispatchEvent(new MouseEvent("click", { bubbles: true, cancelable: true }));
  await wait(50);
  out.clickSelectsPage = JSON.stringify(v.state("flow").selected) === JSON.stringify({ column: 1, page: 0 }) && v.state("flow").split;
  out.detailShown = !!document.querySelector("#pane-flow .page-detail-body svg");
  document.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true }));
  out.arrowRightNextColumn = v.state("flow").selected?.column === 2;
  document.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true }));
  const down = v.state("flow").selected;
  out.arrowDownStaysInRange = down?.column === 2 && down.page >= 0;
  document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
  out.escapeClears = !v.state("flow").selected && !v.state("flow").split;
  const mm = document.querySelector("#pane-flow .minimap");
  mm.dispatchEvent(new MouseEvent("mouseenter"));
  document.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowUp", bubbles: true }));
  document.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true }));
  out.minimapCorner = v.state("flow").corner === "tr";
  document.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true }));
  mm.dispatchEvent(new MouseEvent("mouseleave"));
  out.minimapCornerBack = v.state("flow").corner === "br";
  v.zoom("flow", 3);
  const mr = mm.getBoundingClientRect();
  mm.dispatchEvent(p("pointerdown", mr.left + mr.width * 0.75, mr.top + mr.height * 0.5));
  mm.dispatchEvent(p("pointerup", mr.left + mr.width * 0.75, mr.top + mr.height * 0.5));
  const st = v.state("flow");
  out.minimapClickMoves = st.left > 0;
  mm.dispatchEvent(new MouseEvent("dblclick", { bubbles: true }));
  const fit = v.state("flow");
  out.minimapDoubleClickFits = fit.zoom < 3 && fit.left === 0 && fit.top === 0;
  // ミニマップの内側の辺 (右下にあるときは左の辺) をドラッグして大きくする
  const w0 = mm.getBoundingClientRect().width;
  const er = mm.getBoundingClientRect();
  mm.dispatchEvent(p("pointerdown", er.left + 2, er.top + er.height / 2));
  mm.dispatchEvent(p("pointermove", er.left - 58, er.top + er.height / 2));
  mm.dispatchEvent(p("pointerup", er.left - 58, er.top + er.height / 2));
  out.minimapResize = mm.getBoundingClientRect().width > w0 + 20;
  // スプリッターで左右の幅を変える
  v.selectFlowPage(1, 0);
  await wait(50);
  const left = document.querySelector("#pane-flow .figure-left");
  const sp = document.querySelector("#pane-flow .splitter");
  const l0 = left.getBoundingClientRect().width;
  const sr = sp.getBoundingClientRect();
  sp.dispatchEvent(p("pointerdown", sr.left + 4, sr.top + 100));
  sp.dispatchEvent(p("pointermove", sr.left - 196, sr.top + 100));
  sp.dispatchEvent(p("pointerup", sr.left - 196, sr.top + 100));
  out.splitterResize = left.getBoundingClientRect().width < l0 - 150;
  return out;
})()`;

/**
 * スモークテスト: 保存時のページ (DRA_SMOKE_SAVED)。最後の列の最初のページを「保存時のページ」で開き、
 * 変換 (LibreOffice) と pdf.js での描画を待つ。ページが2つ以上あれば ↓ で次のページに進むことも確かめる
 */
const SMOKE_SAVED_JS = `(async () => {
  const wait = (ms) => new Promise((r) => setTimeout(r, ms));
  const q = (s) => document.querySelector("#pane-flow " + s);
  const image = async (previous) => {
    for (let i = 0; i < 240; i++) {
      const img = q(".page-detail-image");
      if (img && img !== previous) {
        if (!img.complete) await new Promise((r) => img.addEventListener("load", r, { once: true }));
        return img;
      }
      await wait(250);
    }
    return undefined;
  };
  try {
  for (const d of document.querySelectorAll("dialog[open]")) d.close();
  window.__showTab("flow");
  window.__viewer.zoom("flow", 0.5);
  const last = document.querySelectorAll("#pane-flow .viewport [data-column]").length - 1;
  window.__viewer.selectFlowPage(last, 0);
  window.__viewer.detailMode("saved");
  const first = await image();
  const out = { image: !!first && first.naturalWidth > 0, title: q(".page-detail-title")?.textContent ?? "", message: q(".page-detail-message")?.textContent ?? "" };
  const count = Number(new RegExp("(?:of|/) ([0-9]+)(?: ページ)?$").exec(out.title)?.[1] ?? 1);
  if (first && count > 1) {
    document.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true }));
    const second = await image(first);
    out.nextPage = !!second && q(".page-detail-title")?.textContent !== out.title;
    out.title = q(".page-detail-title")?.textContent ?? "";
  }
  return out;
  } catch (err) {
    return { image: false, title: "", message: String(err && err.stack || err) };
  }
})()`;

/** スモークテスト: 各タブを表示して PNG に保存し、終了する */
async function runSmokeCapture(result: { ok: boolean; message: string }): Promise<void> {
  let summary = result;
  if (!smokeFile || !mainWindow) return;
  const out = smokeOut ?? process.cwd();
  fs.mkdirSync(out, { recursive: true });
  console.log(`smoke: ${summary.ok ? "ok" : "error"}: ${summary.message}`);
  // 拡張のパネルなど、解析の後から届く表示を待つ (DRA_SMOKE_WAIT_MS)
  await new Promise((r) => setTimeout(r, Number(process.env.DRA_SMOKE_WAIT_MS ?? 0)));
  // hover: フローの、注釈のある最初の部分にマウスを重ねる。click: それをクリックする (リンクを開く確認が出る)
  const hoverJs = (click: boolean) => `(() => {
    window.__showTab("flow");
    const el = document.querySelector("#pane-flow .dra-annotated");
    if (!el) return false;
    el.scrollIntoView({ block: "center", inline: "center" });
    const r = el.getBoundingClientRect();
    const o = { bubbles: true, clientX: r.x + r.width / 2, clientY: r.y + r.height / 2 };
    el.dispatchEvent(new MouseEvent("mouseenter", o));
    if (${click}) el.dispatchEvent(new MouseEvent("click", o));
    return true;
  })()`;
  // 監視: 監視を始め、文書を次の版で置き換えて (保存の代わり)、描き直しと返信の書き込みを待つ
  const next = process.env.DRA_SMOKE_WATCH_NEXT;
  if (next) {
    await mainWindow.webContents.executeJavaScript("window.__toggleWatch()");
    await new Promise((r) => setTimeout(r, 1000));
    // URL から開いた文書 (DRA_GRAPH_MOCK) なら、その代わりのファイルを置き換える
    fs.copyFileSync(next, path.resolve(process.env.DRA_SMOKE_URL ? process.env.DRA_GRAPH_MOCK! : smokeFile));
    await new Promise((r) => setTimeout(r, Number(process.env.DRA_SMOKE_WATCH_WAIT_MS ?? 8000)));
  }
  // プレビューの操作 (ドラッグ・ホイール・ページの指定・カーソルキー・ミニマップ) を合成したイベントで確かめる
  const interaction = await mainWindow.webContents.executeJavaScript(SMOKE_INTERACTION_JS);
  const failedChecks = Object.entries(interaction as Record<string, boolean>).filter(([, ok]) => !ok).map(([k]) => k);
  console.log(`smoke: interaction ${failedChecks.length ? `FAILED: ${failedChecks.join(", ")}` : "ok"}`);
  if (failedChecks.length) summary = { ok: false, message: `interaction: ${failedChecks.join(", ")}` };
  for (const tab of ["chart", "flow", "zoom", "highlights", "comments", "locate", "hover", "click", "split", "settings", "url"]) {
    // locate: ハイライトの一覧の最初の行の「フロー」を押し、図の中の位置が示されることを確かめる
    const js =
      tab === "locate"
        ? `window.__showTab("highlights"); document.querySelector('tr.item button[data-goto="flow"]')?.click()`
        : tab === "hover" || tab === "click"
          ? hoverJs(tab === "click")
        : tab === "url"
          ? `window.__showTab("chart"); window.__showUrlDialog()`
          : tab === "zoom"
            ? `window.__showTab("flow"); window.__viewer.zoom("flow", 2)`
            : tab === "split"
              ? `window.__showTab("flow"); window.__viewer.zoom("flow", 0.5); window.__viewer.selectFlowPage(1, 0)`
              : `window.__showTab(${JSON.stringify(tab)})`;
    await mainWindow.webContents.executeJavaScript(js);
    await new Promise((r) => setTimeout(r, 400));
    const img = await mainWindow.webContents.capturePage();
    const file = path.join(out, `smoke-${tab}.png`);
    fs.writeFileSync(file, img.toPNG());
    console.log(`smoke: wrote ${file}`);
  }
  if (process.env.DRA_SMOKE_SAVED) {
    const saved = (await mainWindow.webContents.executeJavaScript(SMOKE_SAVED_JS)) as { image: boolean; nextPage?: boolean; title: string; message: string };
    const ok = saved.image && saved.nextPage !== false;
    console.log(`smoke: saved pages ${ok ? "ok" : "FAILED"}: ${saved.title}${saved.message ? ` / ${saved.message}` : ""}`);
    if (!ok) summary = { ok: false, message: `saved pages: ${saved.message || "no image"}` };
    await new Promise((r) => setTimeout(r, 300));
    const file = path.join(out, "smoke-saved.png");
    fs.writeFileSync(file, (await mainWindow.webContents.capturePage()).toPNG());
    console.log(`smoke: wrote ${file}`);
    // 設定の「保存時のページ」の欄
    await mainWindow.webContents.executeJavaScript(`window.__showTab("settings"); document.getElementById("s-pages").scrollIntoView()`);
    await new Promise((r) => setTimeout(r, 300));
    const settingsFile = path.join(out, "smoke-settings-pages.png");
    fs.writeFileSync(settingsFile, (await mainWindow.webContents.capturePage()).toPNG());
    console.log(`smoke: wrote ${settingsFile}`);
  }
  await stopWatching();
  app.exit(summary.ok ? 0 : 1);
}

function extensionList(): ExtensionListItem[] {
  const enabled = loadSettings().extensions;
  return (extensions?.list() ?? []).map((x) => ({
    id: x.id,
    manifest: x.manifest,
    state: x.state,
    error: x.error,
    enabled: !!enabled[x.id] || x.id === smokeExtension,
  }));
}

async function syncExtensions(): Promise<void> {
  const enabled = { ...loadSettings().extensions };
  if (smokeExtension) enabled[smokeExtension] = true;
  await extensions?.sync(enabled);
}

/** 拡張の UI をアプリのウィンドウで表示し、結果を待つ */
function requestUi(kind: string, ext: { id: string; name: unknown }, spec: unknown): Promise<unknown> {
  if ((kind === "confirmSend" || kind === "confirmOpen") && process.env.DRA_SMOKE_CONFIRM) {
    // スモークテスト: 確認に自動で答える (accept / reject)
    return Promise.resolve(process.env.DRA_SMOKE_CONFIRM === "accept");
  }
  if (!mainWindow) return Promise.resolve(kind === "form" ? null : kind.startsWith("confirm") ? false : { buttonId: null });
  const reqId = nextUiRequest++;
  return new Promise((resolve) => {
    uiRequests.set(reqId, resolve);
    mainWindow!.webContents.send("ext-ui", { reqId, kind, ext, spec });
    if (kind === "panel") {
      uiRequests.delete(reqId);
      resolve(null);
    }
  });
}

/**
 * 設定が有効な場合は GitHub Releases で新しいバージョンを確認し、ダウンロードして終了時に入れ替える。
 * electron-updater はメインプロセスの専用セッションで通信し、更新情報 (latest.yml) の
 * SHA-512 と、macOS ではアプリの署名 (Squirrel.Mac)、Windows では発行者名 (publisherName) を検証する。
 * 文書や解析結果は送らない。開発中 (パッケージしていない起動) は何もしない。
 */
function checkForUpdates(): void {
  if (!app.isPackaged || smokeFile) return;
  autoUpdater.autoInstallOnAppQuit = true;
  autoUpdater.checkForUpdatesAndNotify().catch((err) => console.error(`update check failed: ${err}`));
}

function createWindow(): void {
  rendererReady = false;
  mainWindow = new BrowserWindow({
    width: 1280,
    height: 860,
    minWidth: 900,
    minHeight: 600,
    show: !smokeFile,
    title: "Docx Revision Analyzer",
    webPreferences: {
      preload: path.join(__dirname, "preload.js"),
      contextIsolation: true,
      sandbox: true,
      nodeIntegration: false,
      spellcheck: false,
    },
  });
  void mainWindow.loadFile(path.join(__dirname, "renderer", "index.html"));
  mainWindow.on("closed", () => (mainWindow = undefined));
}

function flushOpenPaths(): void {
  if (!rendererReady || !mainWindow || pendingOpenPaths.length === 0) return;
  const paths = [...new Set(pendingOpenPaths.splice(0))];
  const asVersions = pendingAsVersions || paths.length > 1;
  pendingAsVersions = false;
  if (asVersions) mainWindow.webContents.send("open-version-paths", paths);
  else mainWindow.webContents.send("open-path", paths[0]);
}

function queueOpenPaths(paths: string[], asVersions = false): void {
  if (!paths.length) return;
  pendingOpenPaths.push(...paths);
  pendingAsVersions ||= asVersions;
  if (openPathTimer) clearTimeout(openPathTimer);
  if (rendererReady) openPathTimer = setTimeout(flushOpenPaths, 75);
}

// Finder delivers a separate open-file event for each document.
app.on("open-file", (event, file) => {
  event.preventDefault();
  queueOpenPaths([file]);
});

function queueLaunchArguments(argv: string[], cwd: string): void {
  const args = argv.slice(app.isPackaged ? 1 : 2);
  const option = args.indexOf("--versions");
  if (option !== -1) {
    const candidates: string[] = [];
    for (const argument of args.slice(option + 1)) {
      if (argument.startsWith("--")) break;
      candidates.push(path.resolve(cwd, argument));
    }
    queueOpenPaths(candidates, true);
    return;
  }
  if (!app.isPackaged) return;
  const candidates = args.filter(argument => !argument.startsWith("-")).map(argument => path.resolve(cwd, argument))
    .filter(candidate => {
      try {
        const stat = fs.statSync(candidate);
        return stat.isDirectory() || (stat.isFile() && /\.docx$/i.test(candidate));
      } catch {
        return false;
      }
    });
  queueOpenPaths(candidates);
}

// Additional instances pass their files to the existing window.
if (!isSmokeRun()) {
  if (!app.requestSingleInstanceLock()) app.exit(0);
  app.on("second-instance", (_event, argv, cwd) => {
    queueLaunchArguments(argv, cwd);
    if (mainWindow?.isMinimized()) mainWindow.restore();
    mainWindow?.focus();
  });
}

app.whenReady().then(() => {
  lockDown();
  registerIpc();
  registerBatchIpc(
    () => mainWindow,
    () => microsoft,
    (e) => rememberUrl({ ...e, openedAt: new Date().toISOString() })
  );
  registerWatchIpc({
    window: () => mainWindow,
    microsoft: () => microsoft,
    loadSettings,
    saveSettings,
    lang: () => loadSettings().lang ?? systemLang(),
    versionReviewEnabled,
    openExternal,
  });
  registerPagesIpc({ window: () => mainWindow, loadSettings, saveSettings, microsoft: () => microsoft });
  queueLaunchArguments(process.argv, process.cwd());
  mediator = new NetMediator({
    dir: path.join(app.getPath("userData"), "extensions"),
    confirmByDefault: (id) => loadSettings().extensionConfirmSends?.[id] !== false,
    askUser: async (ext, url, body) => (await requestUi("confirmSend", { id: ext.id, name: ext.name }, { url, body })) === true,
    askOpen: async (ext, url) => (await requestUi("confirmOpen", { id: ext.id, name: ext.name }, { url, body: "" })) === true,
    openExternal: (url) => openExternal(url),
    onChange: (id) => mainWindow?.webContents.send("ext-send-log-changed", id),
  });
  microsoft = new MicrosoftClient(microsoftConfig, path.join(app.getPath("userData"), "msal-cache.bin"));
  extensions = new ExtensionManager(
    path.join(app.getAppPath(), "extensions"),
    path.join(__dirname, "ext-host"),
    path.join(__dirname, "ext-preload.js"),
    path.join(app.getPath("userData"), "extensions"),
    () => ({ version: app.getVersion(), locale: loadSettings().lang ?? systemLang() }),
    requestUi,
    (ext, url, body, opts) => mediator!.post(ext, url, body, opts)
  );
  extensions.onActivated = (id) => void mediator?.flush(id);
  extensions.discover();
  createWindow();
  extensionsReady = syncExtensions().catch((err) => console.error(`extensions: ${err}`));
  if (loadSettings().checkForUpdates) checkForUpdates();
  app.on("activate", () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on("before-quit", () => {
  extensions?.stopAll();
  void stopWatching().catch((err) => console.error("watch: failed to stop", err));
  disposePages();
});

app.on("window-all-closed", () => {
  if (process.platform !== "darwin" || smokeFile) app.quit();
});
