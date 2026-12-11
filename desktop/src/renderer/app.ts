/**
 * レンダラ: 文書を開き、ライブラリのコア (ファイルシステムを使わない部分) で解析・描画する。
 * ファイルの読み書き・ダイアログ・設定の保存は window.app (preload) を通してメインプロセスに頼む。
 */
import {
  applyClassification,
  buildBuckets,
  buildDefaultTitle,
  checkIntegrity,
  chartTargets,
  enrichTargets,
  FigureTarget,
  flowTargets,
  ResolvedAnnotation,
  sessionedChartTargets,
  IntegrityReport,
  buildFlow,
  BucketSpec,
  ClassificationResult,
  createAnalysisContext,
  defaultClassifiers,
  defaultRuleSet,
  describeHistorySettingsProblem,
  describeMissingRevisions,
  DocxRevisionData,
  extractComments,
  extractRevisionPositions,
  extractRevisions,
  DocxComment,
  flowParaKey,
  isReceipt,
  finalDocumentText,
  FlowResult,
  highlightCategoryMap,
  Highlight,
  needsHistoryFix,
  parseDocxLayout,
  parseRuleSet,
  PositionedRevisionEvent,
  renderFlowSvg,
  renderRevisionChart,
  renderSessionedRevisionChart,
  RuleSet,
  RuleSetError,
  runClassifiers,
  setLang,
  splitIntoSessions,
  t as libT,
} from "../../../src/core";
import {
  DOC_CHANGED,
  NO_LIBREOFFICE,
  type AppLang,
  type AppSettings,
  type CommentHistoryRow,
  type ExtensionListItem,
  type MicrosoftStatus,
  type OpenedFile,
  type PagesStatus,
  type PagesTarget,
  type RecentUrl,
  type SavedVersion,
  type WatchStatus,
  type WatchTarget,
  type WatchUpdateMessage,
} from "../shared";
import { STRINGS, Strings } from "./strings";
import { showCommentHistory } from "./commentHistory";
import { SavedVersionsPane, savedVersionsLabel } from "./savedVersions";
import { batchCloudFolder, batchLocalFolder, BatchContext } from "./batch";
import { FigureKind, FigureViewer, type SavedPageInfo } from "./viewer";

declare global {
  interface Window {
    /** スモークテスト用 (preload が公開する) */
    appSmoke?: {
      onBatch(cb: (target: { kind: "local"; path: string } | { kind: "cloud"; url: string }) => void): void;
      batchDone(): void;
    };
  }
}
import {
  annotationsForExport,
  AnnotationEntry,
  APP_COMMENTS,
  bindFigureAnnotations,
  collectFigureAnnotations,
  FigureAnnotations,
} from "./figures";
import {
  buildAnalysisResult,
  clearPanels,
  confirmPermissions,
  el,
  header,
  modal,
  extensionClassifiers,
  initExtensionUi,
  loc,
  permissionList,
  renderPanels,
  showSendLog,
} from "./extensions";

type Tab = "chart" | "flow" | "highlights" | "comments" | "lineage" | "settings";

interface Analysis {
  data: DocxRevisionData;
  integrity: IntegrityReport;
  positioned: PositionedRevisionEvent[];
  classification: ClassificationResult;
  flow?: FlowResult;
  chartSvg?: string;
  flowSvg?: string;
  /** 注釈を埋め込んで描き直す (書き出し用) */
  renderChart?: (annotations?: Map<string, ResolvedAnnotation>) => string;
  renderFlow?: (annotations?: Map<string, ResolvedAnnotation>) => string;
  chartTargets: FigureTarget[];
  flowTargets: FigureTarget[];
  /** 拡張の図の注釈 (図 → 部分のキー → 注釈) */
  figureAnnotations: FigureAnnotations;
  /** いまの文書のコメント (ツールが書いた返信を除く) */
  comments: DocxComment[];
}

interface Internal {
  ready(): void;
  smokeAnalyzed(summary: { ok: boolean; message: string }): void;
}

const appInternal = (window as unknown as { appInternal: Internal }).appInternal;

let settings: AppSettings;
let lang: AppLang = "en";
let S: Strings = STRINGS.en;
let file: OpenedFile | undefined;
let rules: RuleSet | undefined;
let rulesError: string | undefined;
let analysis: Analysis | undefined;
let tab: Tab = "chart";
let versionReviewFromInput = false;
let smokeReported = false;
let updatesAvailable = false;
let extList: ExtensionListItem[] = [];
/** 解析中に起きた拡張のエラー (案内に表示する) */
let extErrors: string[] = [];
/** 文書の監視の状態 */
let watchStatus: WatchStatus | undefined;
let savedVersionsPane: SavedVersionsPane;
let commentHistory: { path: string; rows: CommentHistoryRow[] } | undefined;
let commentHistoryRequest = 0;
let commentTag = "";
/** 図のプレビュー (移動・拡大縮小・ミニマップ・flow のページの強調) */
let chartViewer: FigureViewer;
let flowViewer: FigureViewer;
/** 最後に描いた文書 (同じ文書の描き直しなら、倍率・表示位置・強調したページを保つ) */
let renderedPath: string | undefined;
/** 保存時のページ (#59): 開いている文書 (内容の SHA-256 付き) と版ごとの状態、作る手段 (LibreOffice) */
let pagesTarget: { file: OpenedFile; target: PagesTarget } | undefined;
let savedVersions: SavedVersion[] = [];
let pagesStatus: PagesStatus | undefined;

const $ = <T extends HTMLElement = HTMLElement>(id: string) => document.getElementById(id) as T;

function setText(id: string, text: string): void {
  $(id).textContent = text;
}

// ---------------------------------------------------------------------------
// 表示言語
// ---------------------------------------------------------------------------

const historySettings = [
  ["revision-history-index", "revisionHistoryIndexPreview", "Index Word changes in saved versions", "保存版のWord変更履歴を索引化"],
  ["historical-search", "historicalSearchPreview", "Search saved history", "保存版の履歴を横断検索"],
  ["historical-anchor", "historicalAnchorPreview", "Locate historical changes and comments", "過去の変更履歴とコメントを対応箇所へつなぐ"],
  ["cloud-version-history", "cloudVersionHistoryPreview", "Import OneDrive / SharePoint version history", "OneDrive / SharePointの過去版を取得"],
] as const;

function applyLang(): void {
  S = STRINGS[lang];
  setLang(lang);
  document.documentElement.lang = lang;
  setText("open", S.open);
  setText("open-url", S.openUrl);
  setText("open-url2", S.openUrl);
  setText("tab-chart", S.tabChart);
  setText("tab-flow", S.tabFlow);
  setText("tab-highlights", S.tabHighlights);
  setText("tab-comments", S.tabComments);
  setText("tab-lineage", savedVersionsLabel(lang));
  setText("l-lineage-enabled", savedVersionsLabel(lang, true));
  setText("l-branch-timeline-enabled", S.branchTimelinePreview);
  for (const [id, , en, ja] of historySettings) setText(`l-${id}`, `${lang === "ja" ? ja : en} ${lang === "ja" ? "（次回起動時）" : "(after restart)"}`);
  setText("l-review-comment-write", S.reviewCommentWrite);
  setText("tab-settings", S.tabSettings);
  setText("l-gap", S.gap);
  setText("l-from", S.from);
  setText("l-to", S.to);
  setText("l-bucket", S.bucket);
  setText("o-auto", S.bucketAuto);
  setText("o-minute", S.bucketMinute);
  setText("o-hour", S.bucketHour);
  setText("o-day", S.bucketDay);
  setText("l-split", S.chartSplit);
  setText("save-svg", S.saveSvg);
  setText("l-open-svg-in-browser", S.openSvgInBrowser);
  setText("save-png", S.savePng);
  setText("lock-template", S.lockTemplate);
  setText("drop-here", S.dropHere);
  setText("open2", S.open);
  setText("drop-hint", S.dropHint);
  setText("purpose", S.purpose);
  setText("s-lang", S.settingsLang);
  setText("o-lang-system", S.langSystem);
  setText("s-open-files", S.settingsOpenFiles);
  setText("l-ask-folder-drop-purpose", S.askFolderDropPurpose);
  setText("s-rules", S.settingsRules);
  setText("rules-choose", S.chooseRules);
  setText("rules-clear", S.clearRules);
  setText("s-ext", S.settingsExtensions);
  setText("s-watch", S.settingsWatch);
  setText("watch-records-label", S.watchRecordsLabel);
  setText("watch-records-choose", S.watchRecordsChoose);
  setText("watch-records-default", S.watchRecordsDefault);
  setText("watch-records-open", S.openRecords);
  setText("watch-records-note", S.watchRecordsNote);
  setText("l-watch-archive-only", S.watchArchiveOnly);
  setText("s-pages", S.settingsPages);
  setText("l-pages-enabled", S.pagesEnable);
  setText("pages-lo-label", S.pagesLibreOfficeLabel);
  setText("pages-lo-choose", S.pagesLibreOfficeChoose);
  setText("pages-lo-default", S.pagesLibreOfficeDefault);
  setText("l-pages-quality", S.pagesQuality);
  setText("o-q-low", S.qualityLow);
  setText("o-q-medium", S.qualityMedium);
  setText("o-q-high", S.qualityHigh);
  setText("l-pages-fonts", S.pagesFonts);
  setText("o-f-substitute", S.fontsSubstitute);
  setText("o-f-embed", S.fontsEmbed);
  setText("pages-note", S.pagesNote);
  setText("s-updates", S.settingsUpdates);
  setText("l-updates", S.checkForUpdates);
  setText("s-about", S.settingsAbout);
  setText("about-text", S.aboutText);
  if (!file) setText("file-name", S.noFile);
  renderSettings();
  renderWatch();
  chartViewer?.applyStrings();
  flowViewer?.applyStrings();
}

// ---------------------------------------------------------------------------
// タブ
// ---------------------------------------------------------------------------

function versionReviewAvailable(): boolean {
  return versionReviewFromInput || settings.lineagePreview === true;
}

function showTab(next: Tab): void {
  if (next === "lineage" && !versionReviewAvailable()) next = "settings";
  tab = next;
  if (next === "settings") {
    void window.app.extensions.list().then((l) => {
      extList = l;
      renderExtensions();
    });
  }
  for (const b of document.querySelectorAll<HTMLButtonElement>(".tabs button")) {
    b.setAttribute("aria-selected", String(b.dataset.tab === next));
  }
  const hasFile = !!analysis;
  const independent = next === "settings" || next === "lineage";
  $("banner").classList.toggle("single-doc-banner-hidden", next === "lineage");
  $("welcome").hidden = hasFile || independent;
  for (const t of ["chart", "flow", "highlights", "comments", "lineage", "settings"] as Tab[]) {
    $(`pane-${t}`).hidden = t !== next || (!independent && !hasFile);
  }
  $("controls").hidden = !hasFile || independent;
  for (const el of document.querySelectorAll<HTMLElement>(".chart-only")) el.hidden = next !== "chart";
  for (const el of document.querySelectorAll<HTMLElement>(".flow-only")) el.hidden = next !== "flow";
  for (const el of document.querySelectorAll<HTMLElement>(".figure-only")) el.hidden = next !== "chart" && next !== "flow";
  if (next === "chart") chartViewer?.shown();
  if (next === "flow") flowViewer?.shown();
  if (next === "lineage") savedVersionsPane.render(lang, file ? {
    path: file.path, name: file.name, cloud: file.source?.kind === "url",
  } : undefined);
}

(window as unknown as { __showTab: (t: Tab) => void }).__showTab = showTab;

// ---------------------------------------------------------------------------
// 解析と描画
// ---------------------------------------------------------------------------

function status(msg: string): void {
  setText("status", msg);
}

function banner(text: string | undefined, action?: { label: string; run: () => void }): void {
  $("banner").hidden = !text;
  setText("banner-text", text ?? "");
  const btn = $<HTMLButtonElement>("banner-action");
  btn.hidden = !action;
  if (action) {
    btn.textContent = action.label;
    btn.onclick = action.run;
  }
}

function parseLocal(v: string): Date | undefined {
  if (!v) return undefined;
  const d = new Date(v);
  return Number.isNaN(d.getTime()) ? undefined : d;
}

function readControls(): void {
  const a = settings.analysis;
  const gap = parseFloat($<HTMLInputElement>("gap").value);
  if (Number.isFinite(gap) && gap > 0) a.gapThresholdHours = gap;
  const bulk = parseFloat($<HTMLInputElement>("bulk").value);
  if (Number.isFinite(bulk) && bulk > 0) a.bulkChars = bulk;
  a.bucket = $<HTMLSelectElement>("bucket").value;
  a.chartSplit = $<HTMLInputElement>("split").checked;
}

function writeControls(): void {
  const a = settings.analysis;
  $<HTMLInputElement>("gap").value = String(a.gapThresholdHours);
  $<HTMLInputElement>("bulk").value = String(a.bulkChars);
  $<HTMLInputElement>("bulk").disabled = !!rules;
  $<HTMLInputElement>("bulk").title = rules ? S.bulkCharsByRules : "";
  setText("l-bulk", rules ? `${S.bulkChars} — ${S.bulkCharsByRules}` : S.bulkChars);
  $<HTMLSelectElement>("bucket").value = a.bucket;
  $<HTMLInputElement>("split").checked = a.chartSplit;
  $<HTMLInputElement>("open-svg-in-browser").checked = !!settings.openSvgInBrowser;
}

async function analyze(): Promise<void> {
  if (!file) return;
  status(S.analyzing);
  const a = settings.analysis;
  const bytes = file.bytes;
  const data = await extractRevisions(bytes);
  const model = await parseDocxLayout(bytes);
  const positioned = extractRevisionPositions(model);
  const ruleSet = rules ?? defaultRuleSet(a.bulkChars);
  const ctx = createAnalysisContext(model, positioned, a.gapThresholdHours);
  extErrors = [];
  clearPanels();
  const classification = await runPipeline(ruleSet, ctx);
  applyClassification(data.events, classification);

  const result: Analysis = {
    data,
    positioned,
    classification,
    integrity: await checkIntegrity(bytes),
    chartTargets: [],
    flowTargets: [],
    figureAnnotations: { chart: new Map(), flow: new Map() },
    comments: (await extractComments(bytes)).filter((c) => !isReceipt(c)),
  };
  const mtime = new Date(file.mtime);
  const fileName = file.name;
  // OneDrive / SharePoint の文書なら、見出しのファイル名を元の文書へのリンクにする
  const webUrl = file.source?.webUrl;
  const titleLink = webUrl ? { text: fileName, href: webUrl } : undefined;
  const note = rules ? libT("rulesNote", rules.ruleSet) : undefined;
  if (data.events.length > 0) {
    const bucket: BucketSpec = /^\d+$/.test(a.bucket) ? parseInt(a.bucket, 10) : (a.bucket as BucketSpec);
    const title = buildDefaultTitle(libT("chartTitlePrefix"), file.name, mtime);
    const highlightIds = classification.categories.highlights().map((c) => c.id);
    if (a.chartSplit) {
      const sessions = splitIntoSessions(data.events, a.gapThresholdHours);
      result.renderChart = (annotations) =>
        renderSessionedRevisionChart(sessions, data.baselineCharCount, bucket, {
          title,
          height: 550,
          gapThresholdHours: a.gapThresholdHours,
          note,
          categories: classification.categories,
          annotate: !annotations,
          titleLink,
          annotations,
        });
      result.chartTargets = sessionedChartTargets(sessions, data.baselineCharCount, bucket, highlightIds);
    } else {
      const buckets = buildBuckets(data.events, data.baselineCharCount, bucket);
      result.renderChart = (annotations) =>
        renderRevisionChart(buckets, {
          eventRange: { start: data.events[0].date, end: data.events[data.events.length - 1].date },
          width: 1100,
          height: 550,
          title,
          note,
          categories: classification.categories,
          annotate: !annotations,
          titleLink,
          annotations,
        });
      result.chartTargets = chartTargets(buckets, highlightIds);
    }
    result.chartSvg = result.renderChart();
    const flow = buildFlow(model, {
      gapThresholdHours: a.gapThresholdHours,
      bulkChars: a.bulkChars,
      highlightOf: highlightCategoryMap(classification),
      from: parseLocal($<HTMLInputElement>("from").value),
      to: parseLocal($<HTMLInputElement>("to").value),
    });
    result.flow = flow;
    if (flow.sessions.length > 0) {
      result.renderFlow = (annotations) =>
        renderFlowSvg(flow, {
          title: buildDefaultTitle(libT("flowTitlePrefix"), fileName, mtime),
          note,
          categories: classification.categories,
          annotate: !annotations,
          titleLink,
          annotations,
        });
      result.flowSvg = result.renderFlow();
      result.flowTargets = enrichTargets(flowTargets(flow), model, flow, { webUrl });
    }
  }
  analysis = result;
  const analysisResult = buildAnalysisResult({
      file: { name: file.name, mtime: file.mtime },
      data,
      ctx,
      rules: ruleSet,
      classification,
      flow: result.flow,
      finalText: finalDocumentText(model),
      integrity: result.integrity,
    });
  window.app.extensions.analysisComplete(analysisResult);
  // chart の部分には、元の文書へのリンク (冒頭) だけを付ける
  result.chartTargets = enrichTargets(result.chartTargets, undefined, undefined, { webUrl });
  result.figureAnnotations = await collectFigureAnnotations(
    { chart: result.chartTargets, flow: result.flowTargets },
    analysisResult,
    (msg) => extErrors.push(msg)
  );
  addCommentMarks(result, model);

  // 文書の設定・変更履歴の有無の案内
  const missing = describeMissingRevisions(data);
  if (needsHistoryFix(data.settings)) {
    // OneDrive / SharePoint の文書はアプリから書き換えられないため、案内だけを出す
    if (file.source?.kind === "url") banner(`${describeHistorySettingsProblem(data.settings)} ${S.cloudFixHint}`);
    else banner(describeHistorySettingsProblem(data.settings), { label: S.fixHistory, run: () => void fixHistory() });
  } else if (missing) {
    banner(missing);
  } else if (rulesError) {
    banner(S.rulesError(rulesError));
  } else if (extErrors.length) {
    banner(extErrors.join(" / "));
  } else {
    banner(undefined);
  }

  const sameDocument = renderedPath === file.path;
  renderedPath = file.path;
  chartViewer.setContent(result.chartSvg, "", sameDocument);
  flowViewer.setContent(
    result.flowSvg,
    data.events.length > 0 ? `<p class="hint">${escapeHtml(libT("noRevisionsInRange"))}</p>` : "",
    sameDocument
  );
  bindFigureAnnotations(chartViewer.viewport, result.figureAnnotations.chart, result.chartTargets);
  bindFigureAnnotations(flowViewer.viewport, result.figureAnnotations.flow, result.flowTargets);
  void refreshSavedPages();
  renderHighlights();
  refreshComments();
  showTab(tab === "settings" ? "chart" : tab);
  status(
    `${file.name} — ${data.events.length} revisions, ${classification.highlights.length} highlights` +
      (classification.classifiers.length ? ` (${classification.classifiers.map((c) => `${c.id}@${c.version}`).join(", ")})` : "")
  );
  if (!smokeReported) {
    smokeReported = true;
    appInternal.smokeAnalyzed({ ok: true, message: `${data.events.length} events, ${classification.highlights.length} highlights` });
  }
}

/** 既定の分類器 (並べ替え・判定ルール) のパイプライン。拡張の分類器 (#15) はここに加える */
async function runPipeline(ruleSet: RuleSet, ctx: ReturnType<typeof createAnalysisContext>): Promise<ClassificationResult> {
  const fromExtensions = await extensionClassifiers((msg) => extErrors.push(msg));
  return runClassifiers([...defaultClassifiers(ruleSet), ...fromExtensions], ctx);
}

function escapeHtml(s: string): string {
  return s.replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]!);
}

function localized(v: Highlight["reason"]): string {
  if (typeof v === "string") return v;
  return v[lang] ?? v.en ?? v.ja ?? "";
}

function fmtTime(d: Date): string {
  const p = (n: number) => String(n).padStart(2, "0");
  return `${d.getFullYear()}/${p(d.getMonth() + 1)}/${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`;
}

/** ハイライトの挿入の本文 (最終文書での順。挿入の間は " … " でつなぐ)。すべて後で削除されていれば印を付ける */
function excerptOf(h: Highlight, a: Analysis): string {
  const max = 160;
  const ids = new Set(h.eventIds);
  const events = a.positioned
    .filter((e) => e.type === "ins" && ids.has(e.id))
    .sort((x, y) => x.final.start.docOffset - y.final.start.docOffset);
  const text = events.map((e) => e.text.trim()).filter(Boolean).join(" … ");
  const clipped = text.length > max ? `${text.slice(0, max)}…` : text;
  return events.every((e) => e.finalChars === 0) ? `${S.excerptDeleted} ${clipped}` : clipped;
}

function renderHighlights(): void {
  const pane = $("pane-highlights");
  const a = analysis;
  if (!a) {
    pane.innerHTML = "";
    return;
  }
  const items = [...a.classification.highlights].sort((x, y) => x.timeRange.start.getTime() - y.timeRange.start.getTime());
  if (items.length === 0) {
    pane.innerHTML = `<p class="hint">${escapeHtml(S.highlightsEmpty)}</p>`;
    renderPanels(pane);
    renderIntegrity(pane, a.integrity);
    return;
  }
  const reg = a.classification.categories;
  const rows = items.map((h, i) => {
    const cat = reg.get(h.categoryId);
    const color = cat ? cat.color : "#888888";
    const label = cat ? reg.label(cat) : h.categoryId;
    return `<tr class="item" data-index="${i}">
      <td>${escapeHtml(fmtTime(h.timeRange.start))}</td>
      <td><span class="swatch" style="background:${color}"></span>${escapeHtml(label)}</td>
      <td>${escapeHtml(localized(h.reason))}</td>
      <td class="excerpt">${escapeHtml(excerptOf(h, a))}</td>
      <td><div class="goto"><button data-goto="chart">${escapeHtml(S.showInChart)}</button><button data-goto="flow">${escapeHtml(S.showInFlow)}</button></div></td>
    </tr>`;
  });
  pane.innerHTML = `<p class="hint">${escapeHtml(S.highlightsIntro)}</p>
    <table class="highlights"><thead><tr><th>${escapeHtml(S.colWhen)}</th><th>${escapeHtml(S.colCategory)}</th><th>${escapeHtml(S.colReason)}</th><th>${escapeHtml(S.colExcerpt)}</th><th></th></tr></thead>
    <tbody>${rows.join("")}</tbody></table>`;
  for (const tr of pane.querySelectorAll<HTMLTableRowElement>("tr.item")) {
    const h = items[Number(tr.dataset.index)];
    tr.addEventListener("click", (e) => {
      const target = (e.target as HTMLElement).closest<HTMLButtonElement>("button[data-goto]");
      for (const r of pane.querySelectorAll("tr.selected")) r.classList.remove("selected");
      tr.classList.add("selected");
      if (target?.dataset.goto === "chart") locateInChart(h);
      else locateInFlow(h);
    });
  }
  renderPanels(pane);
  renderIntegrity(pane, a.integrity);
}

/** 整合性の簡易チェック (判定ではなく情報として表示する) */
function renderIntegrity(pane: HTMLElement, report: IntegrityReport): void {
  const box = document.createElement("section");
  box.className = "ext-panel integrity";
  const h = document.createElement("h3");
  h.textContent = S.integrityTitle;
  const note = document.createElement("p");
  note.className = "hint";
  note.textContent = localized(report.note);
  const ul = document.createElement("ul");
  for (const item of report.items) {
    const li = document.createElement("li");
    const tag = document.createElement("span");
    tag.className = "hint";
    tag.textContent = ` (${item.observed === null ? S.integrityNotAvailable : item.observed ? S.integrityObserved : S.integrityOk})`;
    li.append(document.createTextNode(localized(item.message)), tag);
    ul.append(li);
  }
  box.append(h, note, ul);
  pane.append(box);
}

function clearFocus(): void {
  for (const el of document.querySelectorAll(".dra-focus")) el.classList.remove("dra-focus");
}

/** チャートで、ハイライトの時刻を含む棒を示す */
function locateInChart(h: Highlight): void {
  showTab("chart");
  clearFocus();
  const t = h.timeRange.start.getTime();
  const bars = [...chartViewer.viewport.querySelectorAll<SVGElement>("[data-start]")].filter((el) => {
    const s = Date.parse(el.dataset.start!);
    const e = Date.parse(el.dataset.end!);
    return s <= t && t < e;
  });
  for (const b of bars) b.classList.add("dra-focus");
  bars[0]?.scrollIntoView({ block: "center", inline: "center", behavior: "smooth" });
}

/** フローで、ハイライトの区間の終了時点の列の、対象の段落を示す */
function locateInFlow(h: Highlight): void {
  showTab("flow");
  clearFocus();
  const a = analysis;
  if (!a?.flow) return;
  const t = h.timeRange.start.getTime();
  const k = a.flow.sessions.findIndex((s) => s.start.getTime() <= t && t <= s.end.getTime());
  if (k < 0) return;
  const ids = new Set(h.eventIds);
  const paras = new Set(a.positioned.filter((e) => e.type === "ins" && ids.has(e.id)).flatMap((e) => e.paraModelIndices));
  const column = flowViewer.viewport.querySelector(`[data-column="${k + 1}"]`);
  const els = [...(column?.querySelectorAll<SVGElement>("[data-para]") ?? [])].filter((el) => paras.has(Number(el.dataset.para)));
  for (const el of els) el.classList.add("dra-focus");
  // その段落のページを強調し、右の画面に大きく表示する
  if (els[0]) flowViewer.selectPageOf(els[0], false);
  els[0]?.scrollIntoView({ block: "center", inline: "center", behavior: "smooth" });
}

// ---------------------------------------------------------------------------
// コメント
// ---------------------------------------------------------------------------

/**
 * フローの最後の列 (いまの文書) で、コメントの付いた段落に印を付ける (マウスを重ねるとコメントを示す)。
 * OneDrive / SharePoint の文書なら、クリックで元の文書の該当箇所 (段落を含む見出し・ブックマーク) を Word for the web で開く
 */
function addCommentMarks(a: Analysis, model: Awaited<ReturnType<typeof parseDocxLayout>>): void {
  if (!a.flow || a.flow.sessions.length === 0) return;
  const column = a.flow.sessions.length;
  const docLinkOf = new Map(a.flowTargets.filter((t) => t.docLink).map((t) => [t.key, t.docLink!]));
  const byParaId = new Map(model.paras.filter((p) => p.paraId).map((p) => [p.paraId!, p.index]));
  // 段落の識別子 (w14:paraId) が無い文書では、範囲の文字列 (の1行目) を含む段落を探す
  const finalText = new Map(
    model.paras
      .filter((p) => p.segs.some((x) => !x.del) || !p.markDel)
      .map((p) => [p.index, p.segs.map((x) => (x.kind === "text" && !x.del ? x.text : "")).join("")])
  );
  const findByQuote = (quote: string): number | undefined => {
    const line = quote.split("\n").map((l) => l.trim()).find((l) => [...l].length >= 2);
    if (!line) return undefined;
    for (const [i, text] of finalText) if (text.includes(line)) return i;
    return undefined;
  };
  for (const c of a.comments) {
    const index = (c.anchor?.paraId ? byParaId.get(c.anchor.paraId) : undefined) ?? (c.anchor ? findByQuote(c.anchor.quote) : undefined);
    if (index === undefined) continue;
    const key = flowParaKey(column, index);
    const text = `${c.author ?? ""}: ${c.text}`;
    const entry: AnnotationEntry = {
      extId: APP_COMMENTS,
      extName: { en: S.fromComments, ja: S.fromComments },
      spec: { target: key, tooltip: text, href: docLinkOf.get(key) },
    };
    const list = a.figureAnnotations.flow.get(key) ?? [];
    list.push(entry);
    a.figureAnnotations.flow.set(key, list);
  }
}

function excerpt(s: string, max = 120): string {
  const chars = [...s.replace(/\s+/g, " ").trim()];
  return chars.length > max ? `${chars.slice(0, max).join("")}…` : chars.join("");
}

function commentDate(iso: string | undefined): string {
  const d = iso ? new Date(iso) : undefined;
  return d && !Number.isNaN(d.getTime()) ? fmtTime(d) : "";
}

function refreshComments(): void {
  const opened = file;
  const request = ++commentHistoryRequest;
  renderComments();
  if (!opened) return;
  const target = { path: opened.path, name: opened.name };
  void window.app.watch.commentHistory(target).then((rows) => {
    if (request !== commentHistoryRequest || opened !== file) return;
    commentHistory = { path: opened.path, rows };
    renderComments();
  }).catch((error: unknown) => {
    if (request !== commentHistoryRequest || opened !== file) return;
    commentHistory = undefined;
    renderComments();
    if (tab === "comments") status(S.error(String(error)));
  });
}

function renderComments(): void {
  const pane = $("pane-comments");
  const a = analysis;
  if (!a) {
    pane.innerHTML = "";
    return;
  }
  const watching = isWatchingCurrent();
  const canWriteReceipts = watching && watchStatus!.canWrite;
  const records = commentHistory?.path === file?.path ? commentHistory?.rows ?? [] : [];
  const recordedKeys = new Set(records.flatMap((row) => row.members));
  const currentComments = new Map(a.comments.map((c) => [c.key, c]));
  const tags = [...new Set(records.flatMap((row) => row.tags))].sort((a, b) => a.localeCompare(b, lang));
  if (!tags.includes(commentTag)) commentTag = "";
  const rows = records.filter((r) => !commentTag || r.tags.includes(commentTag)).map((r) => ({
    seq: String(r.seq),
    c: currentComments.get(r.key) ?? r.comment,
    present: watching ? r.present : currentComments.has(r.key),
    receipt: r.receiptAt ? S.receiptWritten : r.present && canWriteReceipts && r.receiptPending ? S.receiptPending : "",
  }));
  if (!commentTag) {
    for (const c of a.comments) {
      if (!recordedKeys.has(c.key)) rows.push({ seq: "", c, present: true, receipt: "" });
    }
  }
  const count = watching ? watchStatus!.comments.length : 0;
  const watchIntro = canWriteReceipts ? S.commentsIntro : file?.source ? S.commentsIntroCloud : S.commentsIntroArchiveOnly;
  const intro = watching
    ? `<p class="hint">${escapeHtml(watchIntro)}</p><p class="hint">${escapeHtml(
        canWriteReceipts
          ? S.commentsSummary(count, watchStatus!.versions, watchStatus!.pendingReceipts)
          : S.commentsSummaryArchiveOnly(count, watchStatus!.versions)
      )} <button id="comments-open-records" class="link">${escapeHtml(S.openRecords)}</button></p>`
    : `<p class="hint">${escapeHtml(records.length ? S.commentHistoryIntro : S.commentsNotWatching)}</p>`;
  if (rows.length === 0) {
    pane.innerHTML = `${intro}<p class="hint">${escapeHtml(commentTag ? S.commentHistoryNoTagMatches : S.commentsEmpty)}</p>`;
  } else {
    const body = rows.map((r, index) => {
      const state = !r.present ? S.commentHistoryAbsent : r.c.done ? S.commentResolved : S.commentPresent;
      const reply = r.c.parentKey ? "↳ " : "";
      const open = r.seq ? ` <button class="link" data-comment-row="${index}">${escapeHtml(S.commentHistoryOpen)}</button>` : "";
      return `<tr class="${r.present ? "" : "removed"}">
        <td>${escapeHtml(r.seq)}</td>
        <td class="state">${escapeHtml(state)}</td>
        <td>${escapeHtml(r.c.author ?? "")}</td>
        <td>${escapeHtml(commentDate(r.c.dateUtc ?? r.c.date))}</td>
        <td>${escapeHtml(reply + excerpt(r.c.text))}${open}</td>
        <td class="quote">${escapeHtml(r.c.anchor?.quote ? `「${excerpt(r.c.anchor.quote, 60)}」` : "")}</td>
        <td class="receipt">${escapeHtml(r.receipt)}</td>
      </tr>`;
    });
    pane.innerHTML = `${intro}<table class="highlights comments"><thead><tr><th>${escapeHtml(S.colRecord)}</th><th>${escapeHtml(S.colState)}</th><th>${escapeHtml(
      S.colAuthor
    )}</th><th>${escapeHtml(S.colWhen)}</th><th>${escapeHtml(S.colComment)}</th><th>${escapeHtml(S.colRange)}</th><th>${escapeHtml(
      S.colReceipt
    )}</th></tr></thead><tbody>${body.join("")}</tbody></table>`;
  }
  const btn = pane.querySelector<HTMLButtonElement>("#comments-open-records");
  if (btn) btn.onclick = () => void window.app.watch.openRecordsDir();
  if (tags.length) {
    const label = el("label", S.commentHistoryTag, "comment-tag-filter");
    const select = el("select");
    for (const tag of ["", ...tags]) {
      const option = el("option", tag ? `#${tag}` : S.commentHistoryAllTags);
      option.value = tag;
      select.append(option);
    }
    select.value = commentTag;
    select.onchange = () => {
      commentTag = select.value;
      renderComments();
      pane.querySelector("select")?.focus();
    };
    label.append(select);
    pane.firstElementChild?.after(label);
  }
  for (const button of pane.querySelectorAll<HTMLButtonElement>("[data-comment-row]")) {
    button.onclick = () => {
      const opened = file;
      if (!opened) return;
      const key = rows[Number(button.dataset.commentRow)].c.key;
      void runSafely(async () => {
        button.disabled = true;
        try {
          const detail = await window.app.watch.commentDetail({ path: opened.path, name: opened.name }, key);
          if (!detail || opened.path !== file?.path) return;
          await showCommentHistory(detail, S, commentDate, (url) => void runSafely(() => window.app.watch.openCommentLink(url)));
        } finally {
          button.disabled = false;
        }
      });
    };
  }
}

// ---------------------------------------------------------------------------
// 文書の監視
// ---------------------------------------------------------------------------

function isWatchingCurrent(): boolean {
  return !!watchStatus?.watching && !!file && watchStatus.path === file.path;
}

function fmtClock(d: Date): string {
  const p = (n: number) => String(n).padStart(2, "0");
  return `${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`;
}

/** 監視する文書 (URL から開いた文書は、Graph に問い合わせるための driveId / itemId があるときだけ) */
function watchTargetOf(f: OpenedFile | undefined): WatchTarget | undefined {
  if (!f) return undefined;
  if (!f.source) return { kind: "local", path: f.path, archiveOnly: settings?.watchArchiveOnly === true };
  const { driveId, itemId } = f.source;
  return driveId && itemId ? { kind: "cloud", url: f.source.url, driveId, itemId, name: f.name, webUrl: f.source.webUrl } : undefined;
}

/** 監視のボタンと状態の表示、設定の記録の保管先 */
function renderWatch(): void {
  const btn = $<HTMLButtonElement>("watch");
  const target = watchTargetOf(file);
  btn.hidden = !target;
  const on = isWatchingCurrent();
  const archiveOnly = target?.kind === "local" && (on ? !watchStatus!.canWrite : target.archiveOnly);
  btn.textContent = on ? S.watchStop : archiveOnly ? S.watchStartArchiveOnly : S.watchStart;
  btn.title = S.watchTitle(watchStatus?.dir ?? watchStatus?.recordsRoot ?? "");
  const state = $("watch-state");
  state.hidden = !on;
  state.textContent = archiveOnly ? S.watchOnArchiveOnly : S.watchOn;
  state.title = watchStatus?.dir ?? "";
  setText("watch-records", watchStatus?.recordsRoot ?? "");
  $<HTMLButtonElement>("watch-records-default").disabled = !settings?.watchRecordsDir;
}

function applyWatchMessage(msg: WatchUpdateMessage): void {
  watchStatus = msg.status;
  file = msg.file;
}

async function toggleWatch(): Promise<void> {
  const target = watchTargetOf(file);
  if (!target) return;
  await runSafely(async () => {
    if (isWatchingCurrent()) {
      watchStatus = await window.app.watch.stop();
      settings.watchTarget = undefined;
      renderWatch();
      refreshComments();
      return;
    }
    const msg = await window.app.watch.start(target);
    settings.watchTarget = target;
    applyWatchMessage(msg);
    await analyze();
    renderWatch();
    status(S.watchStarted(msg.status.dir ?? msg.status.recordsRoot));
    if (msg.gap) banner(S.watchGap);
  });
}

/**
 * 保存時のページを作る文書 (URL から開いた文書は、driveId / itemId があるときだけ OneDrive で PDF にできる)。
 * 内容の SHA-256 を添える (監視していない文書の PDF を、メインプロセスが文書を読み直さずに探せるように)
 */
async function pagesTargetOf(f: OpenedFile): Promise<PagesTarget> {
  if (pagesTarget?.file === f) return pagesTarget.target;
  const { driveId, itemId } = f.source ?? {};
  const digest = new Uint8Array(await crypto.subtle.digest("SHA-256", f.bytes as Uint8Array<ArrayBuffer>));
  const target: PagesTarget = {
    path: f.path,
    cloud: driveId && itemId ? { driveId, itemId } : undefined,
    sha256: [...digest].map((b) => b.toString(16).padStart(2, "0")).join(""),
    mtime: f.mtime,
  };
  pagesTarget = { file: f, target };
  return target;
}

/** いま表示している文書の、保存時のページを作る対象 (まだ調べていなければ undefined) */
function currentPagesTarget(): PagesTarget | undefined {
  return file && pagesTarget?.file === file ? pagesTarget.target : undefined;
}

/** 文書の変更の日時と、ファイルの保存の日時のずれを見込む幅 */
const SAVE_SLACK_MS = 2 * 60_000;

/**
 * flow の列の時点で保存した版 (#59)。列 0 は最初の区間の直前、列 k は区間 k の終わり。
 * その時点の前の最後の変更から次の変更までの間に保存した版のうち、最後のもの。
 * 後に変更が無い列 (ふつうは最後の列) は、最新の版 (監視していない文書は、いまの文書)
 */
function savedVersionOf(column: number): SavedVersion | undefined {
  const sessions = analysis?.flow?.sessions;
  if (!analysis || !sessions?.length || column < 0 || column > sessions.length || savedVersions.length === 0) return undefined;
  const at = column === 0 ? sessions[0].start.getTime() - 1 : sessions[column - 1].end.getTime();
  let before = -Infinity;
  let after = Infinity;
  for (const e of analysis.data.events) {
    const x = e.date.getTime();
    if (x <= at) before = Math.max(before, x);
    else after = Math.min(after, x);
  }
  if (after === Infinity) return savedVersions[savedVersions.length - 1];
  let found: SavedVersion | undefined;
  for (const v of savedVersions) {
    const x = Date.parse(v.savedAt);
    if (x >= before - SAVE_SLACK_MS && x < after) found = v;
  }
  return found;
}

function savedPageInfo(column: number): SavedPageInfo | undefined {
  const v = savedVersionOf(column);
  if (!v) return undefined;
  const time = new Date(v.savedAt).toLocaleString(lang === "ja" ? "ja-JP" : "en-US", { dateStyle: "short", timeStyle: "short" });
  const label = S.savedLabel(time, v.n || undefined);
  if (pagesStatus && !pagesStatus.enabled) return { label, state: "off" };
  const error = v.error === NO_LIBREOFFICE ? S.savedNoLibreOffice : v.error === DOC_CHANGED ? S.savedDocChanged : v.error;
  return { label, state: v.state, pageCount: v.pageCount, error };
}

/** 開いている文書の版ごとの保存時のページの状態を読み直し、右の画面に反映する */
async function refreshSavedPages(): Promise<void> {
  const f = file;
  const list = f ? await window.app.pages.list(await pagesTargetOf(f)) : [];
  if (f !== file) return;
  savedVersions = list;
  flowViewer.refreshSaved();
}

/** 図のプレビューを作る (設定のミニマップの大きさ・位置と分割画面の幅を使う) */
function initViewers(): void {
  const hooks = (kind: FigureKind) => ({
    strings: () => S,
    prefs: () => settings.viewer?.[kind] ?? {},
    savePrefs: (p: NonNullable<NonNullable<AppSettings["viewer"]>["chart"]>) => {
      settings.viewer = { ...(settings.viewer ?? {}), [kind]: p };
      void persist();
    },
    columnTitle: (k: number) => (k === 0 ? libT("flowColumnStart") : libT("flowColumnEnd", k)),
    // 右の画面のページ (図の複製) でも、注釈のポップアップを出す
    onDetail: (body: HTMLElement) => {
      if (analysis) bindFigureAnnotations(body, analysis.figureAnnotations.flow, analysis.flowTargets);
    },
    saved:
      kind === "flow"
        ? {
            info: savedPageInfo,
            request: (k: number) => {
              const v = savedVersionOf(k);
              const t = currentPagesTarget();
              if (v && t) void window.app.pages.request(t, v.n).catch((err) => status(S.error(String(err))));
            },
            render: (k: number, page: number, w: number, h: number) => {
              const v = savedVersionOf(k);
              const t = currentPagesTarget();
              return v && t ? window.app.pages.render(t, v.n, page, w, h) : Promise.reject(new Error(S.savedNone));
            },
          }
        : undefined,
  });
  chartViewer = new FigureViewer($("pane-chart"), "chart", hooks("chart"));
  flowViewer = new FigureViewer($("pane-flow"), "flow", hooks("flow"));
  (window as unknown as { __viewer: unknown }).__viewer = {
    zoom: (kind: FigureKind, z: number) => (kind === "chart" ? chartViewer : flowViewer).setZoom(z),
    selectFlowPage: (column: number, page: number) => flowViewer.selectPage(column, page),
    detailMode: (mode: "schematic" | "saved") => flowViewer.setDetailMode(mode),
    state: (kind: FigureKind) => (kind === "chart" ? chartViewer : flowViewer).state(),
  };
}

function initWatch(): void {
  $("watch").onclick = () => void toggleWatch();
  (window as unknown as { __toggleWatch: () => Promise<void> }).__toggleWatch = toggleWatch;
  window.app.watch.onUpdate((msg) => {
    if (!file || msg.file.path !== file.path) return;
    applyWatchMessage(msg);
    void runSafely(async () => {
      await analyze();
      renderWatch();
      status(S.watchUpdated(fmtClock(new Date()), msg.version));
    });
  });
  window.app.watch.onReceipts((msg) => {
    if (!file || msg.file.path !== file.path) return;
    watchStatus = msg.status;
    file = msg.file;
    void runSafely(async () => {
      await analyze();
      renderWatch();
      status(S.watchReceipts(msg.written));
    });
  });
  window.app.watch.onError((m) => status(S.watchError(m)));
  $("watch-records-choose").onclick = () =>
    void runSafely(async () => {
      watchStatus = await window.app.watch.chooseRecordsDir();
      settings = await window.app.getSettings();
      renderWatch();
      refreshComments();
    });
  $("watch-records-default").onclick = () =>
    void runSafely(async () => {
      watchStatus = await window.app.watch.chooseRecordsDir(true);
      settings = await window.app.getSettings();
      renderWatch();
      refreshComments();
    });
  $("watch-records-open").onclick = () => void window.app.watch.openRecordsDir();
  const archiveOnly = $<HTMLInputElement>("watch-archive-only");
  archiveOnly.onchange = () => void runSafely(async () => {
    settings.watchArchiveOnly = archiveOnly.checked;
    await persist();
    renderWatch();
  });
}

/** 前回監視していた文書があれば、開いて監視を再開する */
async function resumeWatch(): Promise<void> {
  watchStatus = await window.app.watch.status();
  renderWatch();
  if (watchStatus.watching || !settings.watchTarget || file) return;
  try {
    const msg = await window.app.watch.start(settings.watchTarget);
    if (file) return;
    applyWatchMessage(msg);
    await openFile(msg.file);
    if (msg.gap) banner(S.watchGap);
  } catch (err) {
    // 文書が見つからないなど: 監視をやめる
    watchStatus = await window.app.watch.stop();
    settings.watchTarget = undefined;
    status(S.watchError(err instanceof Error ? err.message : String(err)));
  }
}

// ---------------------------------------------------------------------------
// ファイル
// ---------------------------------------------------------------------------

async function openFile(opened: OpenedFile | null): Promise<void> {
  if (!opened) return;
  // 監視は開いている文書に結びつける: ほかの文書を開いたら監視をやめる
  if (watchStatus?.watching && watchStatus.path !== opened.path) {
    watchStatus = await window.app.watch.stop();
    settings.watchTarget = undefined;
    status(S.watchStoppedOther);
  }
  if (file?.path !== opened.path) commentTag = "";
  file = opened;
  savedVersions = [];
  setText("file-name", opened.path);
  // 解析できない文書 (変更履歴の無いテンプレートなど) でもロックはかけられるよう、解析の前に出す
  $("lock-template").hidden = false;
  document.title = `${opened.name} — ${S.appTitle}`;
  renderWatch();
  await runSafely(analyze);
}

async function fixHistory(): Promise<void> {
  if (!file) return;
  await runSafely(async () => {
    const r = await window.app.preserveHistory(file!.path);
    file = await window.app.readDocx(file!.path);
    await analyze();
    banner(S.fixed(r.backupPath ?? ""));
  });
}

/** パスワードを尋ねる。キャンセルなら undefined */
function askLockPassword(): Promise<string | undefined> {
  return modal<string | undefined>((root, close) => {
    header(root, S.lockTitle);
    root.append(el("p", S.lockIntro));
    const field = (label: string) => {
      const l = el("label", undefined, "field");
      const input = el("input");
      input.type = "password";
      input.autocomplete = "new-password";
      l.append(el("span", label), input);
      root.append(l);
      return input;
    };
    const pw = field(S.lockPassword);
    const again = field(S.lockPasswordAgain);
    root.append(el("p", S.lockPasswordHint, "hint"));
    const error = el("p", S.lockMismatch, "error");
    error.hidden = true;
    root.append(error);
    const buttons = el("div", undefined, "buttons");
    const no = el("button", S.cancel);
    no.onclick = () => close(undefined);
    const yes = el("button", S.lockSave, "primary");
    yes.onclick = () => {
      if (pw.value !== again.value) {
        error.hidden = false;
        again.focus();
        return;
      }
      close(pw.value);
    };
    buttons.append(no, yes);
    root.append(buttons);
    pw.focus();
  }, undefined);
}

/** 開いている文書にロックをかけたものを、保存ダイアログで保存する */
async function lockTemplate(): Promise<void> {
  if (!file) return;
  const opened = file;
  const password = await askLockPassword();
  if (password === undefined) return;
  await runSafely(async () => {
    const r = await window.app.saveLockedDocx(opened.bytes, `${opened.name.replace(/\.docx$/i, "")}-locked.docx`, password);
    if (!r) return;
    const notes = [
      S.lockSaved(r.path),
      ...(r.wasLocked ? [S.lockReplaced] : []),
      ...(r.wasTracking ? [] : [S.lockTrackingOn]),
      ...(r.removedPersonalInfoSetting ? [S.lockPersonalInfo] : []),
    ];
    status(S.lockSaved(r.path));
    banner(notes.join(" "));
  });
}

async function runSafely(fn: () => Promise<void>): Promise<void> {
  try {
    await fn();
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    status(S.error(msg));
    banner(S.error(msg));
    if (!smokeReported) {
      smokeReported = true;
      appInternal.smokeAnalyzed({ ok: false, message: msg });
    }
  }
}

/** ファイルなら開き、フォルダならその下の .docx の SVG を一括で作る */
async function openPath(p: string, isDirectory?: boolean): Promise<void> {
  if (isDirectory ?? ((await window.app.inspectPath(p)) === "directory")) await batchLocalFolder(p, batchCtx);
  else await openFile(await window.app.readDocx(p));
}

async function openDroppedFolder(path: string): Promise<void> {
  const purpose = await modal<"compare" | "batch" | undefined>((root, close) => {
    header(root, S.folderPurposeTitle, path);
    const buttons = el("div", undefined, "buttons");
    const cancel = el("button", S.cancel);
    cancel.autofocus = true;
    cancel.onclick = () => close(undefined);
    const compare = el("button", S.folderPurposeCompare);
    compare.onclick = () => close("compare");
    const batch = el("button", S.folderPurposeBatch);
    batch.onclick = () => close("batch");
    buttons.append(cancel, compare, batch);
    root.append(buttons);
  }, undefined);
  if (purpose === "compare") await openVersionPaths([path]);
  else if (purpose === "batch") await batchLocalFolder(path, batchCtx);
}

async function openVersionPaths(paths: string[]): Promise<void> {
  versionReviewFromInput = true;
  $("tab-lineage").hidden = false;
  showTab("lineage");
  await savedVersionsPane.loadPaths(paths);
}

const batchCtx: BatchContext = {
  lang: () => lang,
  strings: () => S,
  analysis: () => settings.analysis,
  rules: () => rules,
  status: (msg) => status(msg),
  openInBrowser: () => !!settings.openSvgInBrowser,
};

// ---------------------------------------------------------------------------
// OneDrive / SharePoint の URL から開く
// ---------------------------------------------------------------------------

let msStatus: MicrosoftStatus = { configured: false };
let recentUrls: RecentUrl[] = [];

function hostOf(url: string): string {
  try {
    return new URL(url).hostname;
  } catch {
    return url;
  }
}

function fmtDate(iso: string): string {
  return new Date(iso).toLocaleString(lang === "ja" ? "ja-JP" : "en-US", { dateStyle: "medium", timeStyle: "short" });
}

/** 最近開いた文書の一覧 (クリックで開く、× で一覧から削除) */
function recentList(onOpen: (r: RecentUrl) => void, limit = recentUrls.length): HTMLElement {
  const box = el("div");
  if (recentUrls.length === 0) {
    box.append(el("p", S.urlRecentEmpty, "hint"));
    return box;
  }
  for (const r of recentUrls.slice(0, limit)) {
    const row = el("div", undefined, "recent-item");
    const open = el("button", undefined, "open");
    open.title = r.url;
    open.append(el("span", r.kind === "folder" ? `📁 ${r.name}` : r.name), el("small", `${hostOf(r.url)} — ${fmtDate(r.openedAt)}`));
    open.onclick = () => onOpen(r);
    const remove = el("button", "×", "remove");
    remove.title = S.urlRemove;
    remove.setAttribute("aria-label", `${S.urlRemove}: ${r.name}`);
    remove.onclick = async (e) => {
      e.stopPropagation();
      recentUrls = await window.app.removeRecentUrl(r.url);
      row.remove();
      renderRecentWelcome();
    };
    row.append(open, remove);
    box.append(row);
  }
  return box;
}

/** 起動画面の「最近開いた文書」 */
function renderRecentWelcome(): void {
  const box = $("recent-welcome");
  box.replaceChildren();
  if (!msStatus.configured || recentUrls.length === 0) return;
  box.append(
    el("h3", S.urlRecent),
    recentList(
      (r) =>
        void runSafely(async () => {
          const res = await openFromUrl({ recent: r.url });
          if (res && typeof res !== "string") await batchCloudFolder(res.folder, batchCtx);
        }),
      5
    )
  );
}

async function refreshCloud(): Promise<void> {
  [msStatus, recentUrls] = await Promise.all([window.app.microsoftStatus(), window.app.recentUrls()]);
  renderRecentWelcome();
  renderMicrosoftSettings();
}

/** URL を開く。失敗したら理由を返す (ダイアログに表示するため) */
/**
 * URL を開く。失敗したら理由を返す (ダイアログに表示するため)。
 * フォルダの URL なら { folder } を返し、呼び出し側が (ダイアログを閉じてから) 一括処理を始める
 */
async function openFromUrl(target: { url: string } | { recent: string }): Promise<string | { folder: string } | undefined> {
  status(S.urlOpening);
  const r = await window.app.openUrl(target);
  await refreshCloud();
  if (r.error?.code === "folder") return { folder: "url" in target ? target.url : target.recent };
  if (r.error) {
    const reason = S.urlErrors[r.error.code] ?? r.error.message;
    const msg = r.error.stage ? `${S.urlStages[r.error.stage]}: ${reason}` : reason;
    status(S.error(msg));
    return r.error.message && r.error.code !== "badUrl" ? `${msg} (${r.error.message})` : msg;
  }
  await openFile(r.file ?? null);
  return undefined;
}

/** 「URL から開く」ダイアログ: URL の入力欄と最近開いた文書の一覧 */
async function showUrlDialog(): Promise<void> {
  await refreshCloud();
  await modal<void>((root, close) => {
    header(root, S.urlDialogTitle);
    if (!msStatus.configured) {
      root.append(el("p", S.urlNotConfigured, "error"));
    } else {
      root.append(el("p", S.urlDialogHelp, "hint"));
      const input = el("input");
      input.type = "url";
      input.className = "url-input mono";
      input.placeholder = S.urlPlaceholder;
      input.spellcheck = false;
      const error = el("p", "", "error");
      error.hidden = true;
      const go = el("button", S.urlOpen, "primary");
      const run = async (target: { url: string } | { recent: string }) => {
        go.disabled = true;
        error.hidden = true;
        const msg = await openFromUrl(target);
        go.disabled = false;
        if (typeof msg === "string") {
          error.textContent = msg;
          error.hidden = false;
        } else {
          close();
          // フォルダの URL: ダイアログを閉じてから一括処理を始める (モーダルは1つずつ表示するため)
          if (msg?.folder) setTimeout(() => void runSafely(async () => void (await batchCloudFolder(msg.folder, batchCtx))), 0);
        }
      };
      go.onclick = () => void (input.value.trim() && run({ url: input.value.trim() }));
      input.onkeydown = (e) => {
        if (e.key === "Enter") go.click();
      };
      const row = el("div", undefined, "row");
      row.append(input, go);
      root.append(row, error);
      const account = el("p", msStatus.account ? S.urlSignedInAs(msStatus.account) : S.urlNotSignedIn, "hint");
      if (msStatus.account) {
        const out = el("button", S.signOut, "link");
        out.onclick = async () => {
          msStatus = await window.app.microsoftSignOut();
          account.textContent = S.urlNotSignedIn;
          out.remove();
          renderMicrosoftSettings();
        };
        account.append(" ", out);
      }
      root.append(account, el("h3", S.urlRecent), recentList((r) => void run({ recent: r.url })));
      setTimeout(() => input.focus(), 0);
    }
    const buttons = el("div", undefined, "buttons");
    const cancel = el("button", S.close);
    cancel.onclick = () => close();
    buttons.append(cancel);
    root.append(buttons);
  }, undefined);
}

function renderMicrosoftSettings(): void {
  if (!settings) return;
  setText("s-ms", S.settingsMicrosoft);
  setText(
    "ms-status",
    !msStatus.configured ? S.msNotConfigured : msStatus.account ? S.urlSignedInAs(msStatus.account) : S.urlNotSignedIn
  );
  const out = $<HTMLButtonElement>("ms-signout");
  out.textContent = S.signOut;
  out.hidden = !msStatus.account;
  setText("ms-advanced", S.msAdvanced);
  setText("ms-client-help", S.msClientHelp);
  setText("ms-client-save", S.save);
  $<HTMLInputElement>("ms-client-id").value = settings.microsoft?.clientId ?? "";
  $<HTMLInputElement>("ms-client-id").placeholder = "00000000-0000-0000-0000-000000000000";
}

// ---------------------------------------------------------------------------
// 書き出し
// ---------------------------------------------------------------------------

/** 書き出す SVG: 拡張の注釈を <title> (説明) と <a href> (リンク) として埋め込む */
function currentSvg(): string | undefined {
  const a = analysis;
  if (!a) return undefined;
  if (tab === "chart" && a.renderChart) return a.renderChart(annotationsForExport(a.figureAnnotations.chart, lang));
  if (tab === "flow" && a.renderFlow) return a.renderFlow(annotationsForExport(a.figureAnnotations.flow, lang));
  return undefined;
}

function svgToPng(svg: string, scale = 2): Promise<Uint8Array> {
  return new Promise((resolve, reject) => {
    const url = URL.createObjectURL(new Blob([svg], { type: "image/svg+xml" }));
    const img = new Image();
    img.onload = () => {
      const canvas = document.createElement("canvas");
      canvas.width = Math.ceil(img.width * scale);
      canvas.height = Math.ceil(img.height * scale);
      const g = canvas.getContext("2d")!;
      g.fillStyle = "#ffffff";
      g.fillRect(0, 0, canvas.width, canvas.height);
      g.scale(scale, scale);
      g.drawImage(img, 0, 0);
      URL.revokeObjectURL(url);
      canvas.toBlob(async (blob) => {
        if (!blob) return reject(new Error("PNG conversion failed"));
        resolve(new Uint8Array(await blob.arrayBuffer()));
      }, "image/png");
    };
    img.onerror = () => reject(new Error("SVG could not be loaded"));
    img.src = url;
  });
}

async function save(kind: "svg" | "png"): Promise<void> {
  const svg = currentSvg();
  if (!svg || !file) return;
  const base = `${file.name.replace(/\.docx$/i, "")}-${tab}.${kind}`;
  await runSafely(async () => {
    const out = await window.app.saveFile(base, kind === "svg" ? svg : await svgToPng(svg), kind);
    if (out) status(S.saved(out));
  });
}

// ---------------------------------------------------------------------------
// 設定
// ---------------------------------------------------------------------------

async function persist(): Promise<void> {
  await window.app.setSettings(settings);
}

async function loadRules(): Promise<void> {
  rules = undefined;
  rulesError = undefined;
  if (!settings.rulesPath) return;
  try {
    rules = parseRuleSet((await window.app.readRules(settings.rulesPath)).value);
  } catch (err) {
    rulesError = err instanceof RuleSetError || err instanceof Error ? err.message : String(err);
  }
}

function renderSettings(): void {
  if (!settings) return;
  $<HTMLSelectElement>("lang").value = settings.lang ?? "";
  $<HTMLInputElement>("ask-folder-drop-purpose").checked = settings.askFolderDropPurpose === true;
  setText("batch-hint", settings.askFolderDropPurpose === true ? S.folderPurposeDropHint : S.batchDropHint);
  setText("rules-current", settings.rulesPath ?? S.rulesDefault(settings.analysis.bulkChars));
  $("rules-error").hidden = !rulesError;
  setText("rules-error", rulesError ? S.rulesError(rulesError) : "");
  $<HTMLButtonElement>("rules-clear").disabled = !settings.rulesPath;
  $<HTMLInputElement>("updates").checked = !!settings.checkForUpdates;
  $<HTMLInputElement>("watch-archive-only").checked = settings.watchArchiveOnly === true;
  $("tab-lineage").hidden = !versionReviewAvailable();
  for (const [id, key] of historySettings) {
    const control = $<HTMLInputElement>(id);
    control.checked = settings[key] === true;
    control.disabled = (key === "historicalSearchPreview" || key === "historicalAnchorPreview") && !settings.revisionHistoryIndexPreview;
  }
  $<HTMLInputElement>("lineage-enabled").checked = settings.lineagePreview === true;
  $<HTMLInputElement>("branch-timeline-enabled").checked = settings.branchTimelinePreview === true;
  $<HTMLInputElement>("branch-timeline-enabled").disabled = !versionReviewAvailable();
  $<HTMLInputElement>("review-comment-write").checked = settings.reviewCommentWrite === true;
  $<HTMLInputElement>("review-comment-write").disabled = !versionReviewAvailable();
  $<HTMLInputElement>("updates").disabled = !updatesAvailable;
  setText("updates-note", updatesAvailable ? S.updatesNote : `${S.updatesNote} ${S.updatesDevBuild}`);
  renderExtensions();
  renderMicrosoftSettings();
  renderPagesSettings();
  renderRecentWelcome();
}

/** 設定: 保存時のページ */
function renderPagesSettings(): void {
  const p = pagesStatus;
  $<HTMLInputElement>("pages-enabled").checked = p?.enabled ?? true;
  setText("pages-lo", p?.libreOffice ?? S.pagesLibreOfficeNotFound);
  $("pages-lo").classList.toggle("error", !p?.libreOffice);
  $<HTMLButtonElement>("pages-lo-default").disabled = !settings.pages?.libreOfficePath;
  $<HTMLSelectElement>("pages-quality").value = p?.imageQuality ?? "medium";
  $<HTMLSelectElement>("pages-fonts").value = p?.fonts ?? "substitute";
}

function initPages(): void {
  window.app.pages.onChanged((p) => {
    if (file && p === file.path) void refreshSavedPages();
  });
  const update = (change: NonNullable<AppSettings["pages"]>) =>
    void runSafely(async () => {
      settings.pages = { ...(settings.pages ?? {}), ...change };
      await persist();
      pagesStatus = await window.app.pages.status();
      renderPagesSettings();
      flowViewer.refreshSaved();
    });
  $("pages-enabled").onchange = () => update({ enabled: $<HTMLInputElement>("pages-enabled").checked });
  $("pages-quality").onchange = () => update({ imageQuality: $<HTMLSelectElement>("pages-quality").value as PagesStatus["imageQuality"] });
  $("pages-fonts").onchange = () => update({ fonts: $<HTMLSelectElement>("pages-fonts").value as PagesStatus["fonts"] });
  const choose = (reset: boolean) =>
    void runSafely(async () => {
      pagesStatus = await window.app.pages.chooseLibreOffice(reset);
      // メインプロセスが設定を書き換えたので読み直す (古い設定で上書きしない)
      settings = await window.app.getSettings();
      renderPagesSettings();
    });
  $("pages-lo-choose").onclick = () => choose(false);
  $("pages-lo-default").onclick = () => choose(true);
}

function renderExtensions(): void {
  const box = $("ext-list");
  box.replaceChildren();
  if (extList.length === 0) {
    box.innerHTML = `<p class="hint">${escapeHtml(S.extensionsNone)}</p>`;
    return;
  }
  const intro = document.createElement("p");
  intro.className = "hint";
  intro.textContent = S.extensionsIntro;
  box.append(intro);
  for (const item of extList) {
    const div = document.createElement("div");
    div.className = "ext-item";
    const head = document.createElement("div");
    head.className = "head";
    const title = document.createElement("strong");
    title.textContent = `${loc(item.manifest?.name ?? item.id, lang)} ${item.manifest ? `v${item.manifest.version}` : ""}`;
    const toggle = document.createElement("label");
    toggle.className = "check-row";
    const cb = document.createElement("input");
    cb.type = "checkbox";
    cb.checked = item.enabled;
    cb.disabled = !item.manifest;
    cb.onchange = () =>
      void runSafely(async () => {
        if (cb.checked && !(await confirmPermissions(item))) {
          cb.checked = false;
          return;
        }
        extList = await window.app.extensions.setEnabled(item.id, cb.checked);
        renderExtensions();
        if (file) await analyze();
      });
    toggle.append(cb, document.createTextNode(` ${S.extEnable}`));
    head.append(title, toggle);
    div.append(head);
    const desc = document.createElement("p");
    desc.className = "hint";
    desc.textContent = [
      loc(item.manifest?.description, lang),
      item.state === "active" ? S.extStateActive : item.state === "starting" ? S.extStateStarting : "",
      item.error ? S.extStateError(item.error) : "",
    ]
      .filter(Boolean)
      .join(" — ");
    div.append(desc);
    const permTitle = document.createElement("span");
    permTitle.className = "hint";
    permTitle.textContent = S.extPermissions;
    div.append(permTitle, permissionList(item));
    if (item.manifest?.permissions?.network?.length) {
      const row = document.createElement("div");
      row.className = "row";
      const confirm = document.createElement("label");
      confirm.className = "check-row";
      const ccb = document.createElement("input");
      ccb.type = "checkbox";
      ccb.checked = settings.extensionConfirmSends?.[item.id] !== false;
      ccb.onchange = () => {
        settings.extensionConfirmSends = { ...(settings.extensionConfirmSends ?? {}), [item.id]: ccb.checked };
        void persist();
      };
      confirm.append(ccb, document.createTextNode(` ${S.extConfirmSends}`));
      const logBtn = document.createElement("button");
      logBtn.textContent = S.extSendLog;
      logBtn.onclick = () => void showSendLog(item);
      row.append(confirm, logBtn);
      div.append(row);
    }
    box.append(div);
  }
}

// ---------------------------------------------------------------------------
// 起動
// ---------------------------------------------------------------------------

async function main(): Promise<void> {
  settings = await window.app.getSettings();
  savedVersionsPane = new SavedVersionsPane($("pane-lineage"), batchCtx, () => settings.branchTimelinePreview === true);
  initExtensionUi({ lang: () => lang, strings: () => S, onPanelsChanged: () => renderHighlights() });
  extList = await window.app.extensions.list();
  updatesAvailable = await window.app.updatesAvailable();
  pagesStatus = await window.app.pages.status();
  lang = settings.lang ?? (await window.app.systemLang());
  await loadRules();
  initViewers();
  applyLang();
  writeControls();
  setText("about-version", S.version(await window.app.version()));

  $("open").onclick = () => void runSafely(async () => openFile(await window.app.openDocxDialog()));
  $("open2").onclick = () => $("open").click();
  $("open-url").onclick = () => void showUrlDialog();
  $("open-url2").onclick = () => void showUrlDialog();
  $("ms-signout").onclick = () =>
    void runSafely(async () => {
      msStatus = await window.app.microsoftSignOut();
      renderMicrosoftSettings();
    });
  $("ms-client-save").onclick = () =>
    void runSafely(async () => {
      const id = $<HTMLInputElement>("ms-client-id").value.trim();
      settings.microsoft = { ...(settings.microsoft ?? {}), clientId: id || undefined };
      await persist();
      await refreshCloud();
    });
  window.app.onOpenUrl((url) => void openFromUrl({ url }));
  (window as unknown as { __showUrlDialog: () => void }).__showUrlDialog = () => void showUrlDialog();
  await refreshCloud();
  for (const b of document.querySelectorAll<HTMLButtonElement>(".tabs button")) {
    b.onclick = () => showTab(b.dataset.tab as Tab);
  }
  let timer: number | undefined;
  for (const id of ["gap", "from", "to", "bulk", "bucket", "split"]) {
    $(id).addEventListener("change", () => {
      readControls();
      void persist();
      window.clearTimeout(timer);
      timer = window.setTimeout(() => void runSafely(analyze), 150);
    });
  }
  // 図の中のリンク (見出しのファイル名 = 元の文書) は、アプリの中では開かず既定のブラウザで開く
  for (const id of ["pane-chart", "pane-flow"]) {
    $(id).addEventListener("click", (e) => {
      const a = (e.target as Element).closest("a");
      if (!a) return;
      e.preventDefault();
      const href = a.getAttribute("href");
      if (href) void window.app.openSourceLink(href);
    });
  }
  $("open-svg-in-browser").addEventListener("change", () => {
    settings.openSvgInBrowser = $<HTMLInputElement>("open-svg-in-browser").checked;
    void persist();
  });
  $("save-svg").onclick = () => void save("svg");
  $("save-png").onclick = () => void save("png");
  $("lock-template").onclick = () => void lockTemplate();

  $("lang").addEventListener("change", async () => {
    const v = $<HTMLSelectElement>("lang").value as AppLang | "";
    settings.lang = v || undefined;
    lang = settings.lang ?? (await window.app.systemLang());
    await persist();
    applyLang();
    writeControls();
    setText("about-version", S.version(await window.app.version()));
    if (file) await runSafely(analyze);
  });
  $("ask-folder-drop-purpose").addEventListener("change", () => {
    void runSafely(async () => {
      settings.askFolderDropPurpose = $<HTMLInputElement>("ask-folder-drop-purpose").checked;
      renderSettings();
      await persist();
    });
  });
  $("updates").addEventListener("change", () => {
    settings.checkForUpdates = $<HTMLInputElement>("updates").checked;
    void persist();
  });
  $("lineage-enabled").addEventListener("change", () => {
    void runSafely(async () => {
      settings.lineagePreview = $<HTMLInputElement>("lineage-enabled").checked;
      await persist();
      renderSettings();
    });
  });
  for (const [id, key] of historySettings) {
    $(id).addEventListener("change", () => {
      settings[key] = $<HTMLInputElement>(id).checked;
      void runSafely(async () => { await persist(); renderSettings(); });
    });
  }
  $("branch-timeline-enabled").addEventListener("change", () => {
    settings.branchTimelinePreview = $<HTMLInputElement>("branch-timeline-enabled").checked;
    void persist();
  });
  $("review-comment-write").addEventListener("change", () => {
    void runSafely(async () => {
      settings.reviewCommentWrite = $<HTMLInputElement>("review-comment-write").checked;
      await persist();
    });
  });
  $("rules-choose").onclick = () =>
    void runSafely(async () => {
      const r = await window.app.chooseRulesDialog();
      if (!r) return;
      settings.rulesPath = r.path;
      await persist();
      await loadRules();
      renderSettings();
      writeControls();
      if (file) await analyze();
    });
  $("rules-clear").onclick = () =>
    void runSafely(async () => {
      settings.rulesPath = undefined;
      await persist();
      await loadRules();
      renderSettings();
      writeControls();
      if (file) await analyze();
    });

  // ドラッグ&ドロップ
  document.addEventListener("dragover", (e) => {
    e.preventDefault();
    document.body.classList.add("dragover");
  });
  document.addEventListener("dragleave", () => document.body.classList.remove("dragover"));
  document.addEventListener("drop", (e) => {
    e.preventDefault();
    document.body.classList.remove("dragover");
    const paths = Array.from(e.dataTransfer?.files ?? [], file => window.app.pathForFile(file)).filter(Boolean);
    if (!paths.length) return;
    const compareVersions = paths.length > 1 || tab === "lineage";
    void runSafely(async () => {
      const isDirectory = paths.length === 1 && settings.askFolderDropPurpose === true
        ? (await window.app.inspectPath(paths[0])) === "directory"
        : undefined;
      if (isDirectory) await openDroppedFolder(paths[0]);
      else if (compareVersions) await openVersionPaths(paths);
      else await openPath(paths[0], isDirectory);
    });
  });
  window.app.onOpenPath((p) => void runSafely(async () => openPath(p)));
  window.app.onOpenVersionPaths((paths) => void runSafely(async () => openVersionPaths(paths)));
  window.appSmoke?.onBatch((target) =>
    void runSafely(async () => {
      if (target.kind === "local") await batchLocalFolder(target.path, batchCtx, true);
      else await batchCloudFolder(target.url, batchCtx, true);
      // 結果のダイアログが表示されてから撮る
      setTimeout(() => window.appSmoke?.batchDone(), 600);
    })
  );

  initWatch();
  initPages();
  showTab("chart");
  appInternal.ready();
  await resumeWatch();
}

void main();
