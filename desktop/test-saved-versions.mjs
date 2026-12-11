import assert from "node:assert/strict";
import { createRequire } from "node:module";
import * as fs from "node:fs/promises";
import * as os from "node:os";
import * as path from "node:path";
import { fileURLToPath } from "node:url";
import * as esbuild from "esbuild";
import JSZip from "jszip";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const here = path.dirname(fileURLToPath(import.meta.url));
const temp = await fs.mkdtemp(path.join(os.tmpdir(), "dra-saved-versions-"));
const require = createRequire(import.meta.url);

async function docx(paragraphs, tableXml = "") {
  const zip = new JSZip();
  const text = paragraphs.map((p) => typeof p === "string" ? { text: p } : p);
  const paragraphsXml = text.map(({ text, id }) => `<w:p${id ? ` w14:paraId="${id}"` : ""}><w:r><w:t>${text}</w:t></w:r></w:p>`).join("");
  zip.file("word/document.xml", `<w:document xmlns:w="${W}" xmlns:w14="${W14}"><w:body>${paragraphsXml}${tableXml}</w:body></w:document>`);
  return zip.generateAsync({ type: "nodebuffer" });
}

try {
  const file = path.join(temp, "implementation.cjs");
  await esbuild.build({
    stdin: { resolveDir: here, contents: `
      export { compareSavedVersions, lineageRangeText, traceLineage, readSavedTextVersion } from "../src/lib/lineage";
      export { compareSavedTableCells } from "../src/lib/savedTableCells";
      export { WatchArchive } from "../src/node/docWatcher";
      export { readSelectedSavedVersions, readSavedVersionArchive, readSavedVersionFigureSource } from "./src/savedLineage";
    ` },
    bundle: true, platform: "node", format: "cjs", outfile: file,
  });
  const { compareSavedVersions, lineageRangeText, traceLineage, readSavedTextVersion,
    compareSavedTableCells, WatchArchive, readSelectedSavedVersions, readSavedVersionArchive, readSavedVersionFigureSource } = require(file);
  const makeVersions = async (drafts) => Promise.all(drafts.map(async (paragraphs, index) =>
    readSavedTextVersion(await docx(paragraphs), { label: `draft-${index + 1}.docx`, source: "selected" })));
  const words = (value, ranges) => ranges.map((range) => lineageRangeText(value.versions, range));

  const initial = "制度によって欠席率が20％低下した。この結果は別の調査でも同じだった。";
  const revised = "制度の導入後、欠席率が20％低下した。この結果は別の調査でも同じだった。";
  const tracked = (text) => ({ text, id: "01020304" });
  const first = "The evaluation used three independent tests.";
  const second = "We archived the raw observations for future readers.";
  const anchor = "すべての調査票は📝別のフォルダに保管した。";
  const versions = await makeVersions([
    [tracked(initial), anchor, `${first} ${second}`],
    [anchor, tracked(revised), `${first} ${second}`],
    [anchor, tracked(revised), first, second],
    [anchor, tracked(revised), `${first} ${second}`],
  ]);
  assert(versions.every((v) => !v.trackedChanges && !v.archivedAt), "local ordering works without edit or save times");
  const result = compareSavedVersions(versions);
  const move = result.comparisons[0].paragraph.find((link) => link.kind === "rewritten");
  assert(move?.reordered, "a moved and rewritten paragraph keeps its relationship");
  assert(move.evidence.includes("paragraphId"));
  assert.deepEqual(words(result, move.from), [initial]);
  assert.deepEqual(words(result, move.to), [revised]);
  assert(move.unchanged.some(({ to }) => lineageRangeText(result.versions, to).includes("欠席率が20％低下した")));
  const sentence = result.comparisons[0].sentence.find((link) => link.kind === "rewritten" && link.reordered);
  assert.deepEqual(words(result, sentence.from), ["制度によって欠席率が20％低下した。"]);
  assert.deepEqual(words(result, sentence.to), ["制度の導入後、欠席率が20％低下した。"]);
  for (const comparison of result.comparisons) {
    for (const link of [...comparison.paragraph, ...comparison.sentence]) {
      for (const { from, to } of link.unchanged) {
        assert.equal(lineageRangeText(result.versions, from), lineageRangeText(result.versions, to));
      }
    }
  }
  const split = result.comparisons[1].paragraph.find((link) => link.kind === "split");
  assert.deepEqual(words(result, split.to), [first, second]);
  const merged = result.comparisons[2].paragraph.find((link) => link.kind === "merged");
  assert.deepEqual(words(result, merged.from), [first, second]);
  assert(traceLineage(result, "paragraph", split.to[1]).includes(merged));
  assert(traceLineage(result, "paragraph", move.to[0]).some((link) => link.to.some((range) => range.version === 3)));

  const withWords = compareSavedVersions(versions, { japaneseWordHints: true });
  const japaneseMove = withWords.comparisons[0].paragraph.find((link) => link.kind === "rewritten");
  assert.deepEqual(japaneseMove.to, move.to, "Japanese word segmentation preserves the character baseline on the labeled rewrite");
  assert(japaneseMove.evidence.includes("japaneseWords"));
  assert.deepEqual(japaneseMove.unchanged, move.unchanged);
  console.log("ok Japanese character and word-hint comparison, English split/merge, sentence and paragraph movement");

  const phrase = "A paragraph that was present before the review.";
  const left = "Left anchor for the original text.";
  const right = "Right anchor for the original text.";
  const history = compareSavedVersions(await makeVersions([
    [left, phrase, right], ["New first paragraph.", left, phrase, right],
    [left, phrase, right, phrase], [left, right], [left, right, phrase],
  ]));
  assert(history.comparisons[0].paragraph.every((link) => !link.reordered), "insertion shifts indices without moving existing text");
  const copy = history.comparisons[1].paragraph.find((link) => link.kind === "copied");
  assert.equal(copy.to[0].paragraph, 3);
  assert.equal(copy.from[0].paragraph, 2);
  assert(history.comparisons[2].paragraph.some((link) => link.kind === "removed"));
  const uncertain = history.comparisons[3].paragraph.find((link) => link.kind === "ambiguous");
  assert.equal(uncertain.from.length, 2, "two previous copies must remain separate candidates");
  assert.notEqual(uncertain.from[0].paragraph, uncertain.from[1].paragraph);
  const comesBack = compareSavedVersions(await makeVersions([[left, phrase], [left], [left, phrase]]));
  const returnLink = comesBack.comparisons[1].paragraph.find((link) => link.kind === "reappeared");
  assert.equal(returnLink.from[0].version, 0);
  assert(comesBack.comparisons[0].paragraph.some((link) => link.kind === "removed"));
  const duplicates = compareSavedVersions(await makeVersions([[phrase, phrase], [phrase, phrase]]));
  assert(duplicates.comparisons[0].paragraph.every((link) => link.kind === "ambiguous" && link.from.length === 2));
  assert.equal(traceLineage(duplicates, "paragraph", duplicates.comparisons[0].paragraph[0].to[0]).length, 1);
  const similar = compareSavedVersions(await makeVersions([
    ["The north district reported several incidents during the review period.",
      "The south district reported several incidents during the review period."],
    ["The coast district reported several incidents during the review period."],
  ]));
  assert(similar.comparisons[0].paragraph.some((link) => link.kind === "ambiguous" && link.from.length === 2));
  const multipleOrigins = compareSavedVersions(await makeVersions([
    [{ text: phrase, id: "01020304" }, { text: phrase, id: "02030405" }],
    [{ text: phrase, id: "01020304" }, { text: phrase, id: "02030405" }, phrase],
  ]));
  assert(multipleOrigins.comparisons[0].paragraph.some((link) => link.kind === "ambiguous" && link.from.length === 2));
  const boilerplate = compareSavedVersions(await makeVersions([Array(20).fill(phrase), [phrase]]));
  assert.equal(boilerplate.comparisons[0].paragraph[0].candidateCount, 20);
  console.log("ok copy without identity collapse, relative order, reappearance and repeated text ambiguity");

  const cell = (content, id, properties = "") => `<w:tc>${properties}<w:p${id ? ` w14:paraId="${id}"` : ""}>${content}</w:p></w:tc>`;
  const run = (text) => `<w:r><w:t>${text}</w:t></w:r>`;
  const table = (rows) => `<w:tbl>${rows.map((row) => `<w:tr>${row.join("")}</w:tr>`).join("")}</w:tbl>`;
  const labeledTable = (names, amount) => table([
    [cell(run("地区")), cell(run("参加者数"))],
    ...names.map((name) => [cell(run(name)), cell(run(amount))]),
  ]);
  const beforeTable = labeledTable(["北", "南"], "12");
  const afterTable = table([
    [cell(run("地区")), cell(run("参加者数"))],
    [cell(run("北")), cell('<w:del w:id="1"><w:r><w:delText>12</w:delText></w:r></w:del><w:ins w:id="2">' + run("18") + '</w:ins>')],
    [cell(run("南")), cell(run("12"))],
  ]);
  const tableFiles = [path.join(temp, "table-before.docx"), path.join(temp, "table-after.docx")];
  await Promise.all([beforeTable, afterTable].map(async (xml, index) => {
    await fs.writeFile(tableFiles[index], await docx(["参加者数は次のとおり。"], xml));
  }));
  const tableDrafts = await readSelectedSavedVersions(tableFiles);
  const [beforeCells, afterCells] = tableDrafts.map((draft) => draft.tables);
  assert.deepEqual(compareSavedTableCells(beforeCells, afterCells), {
    changes: [{ table: 1, row: 2, column: 2, before: "12", after: "18" }],
    matched: 1, unmatched: 0,
  });
  for (const draft of tableDrafts) assert.deepEqual(draft.paragraphs.map((paragraph) => paragraph.text), ["参加者数は次のとおり。"]);
  assert.equal(compareSavedVersions(tableDrafts).comparisons[0].paragraph[0].kind, "retained");
  const withTableCells = async (tableXml) => (await readSavedTextVersion(
    await docx([], tableXml), { source: "selected", label: "table.docx" }, undefined, undefined, { tableCells: true },
  )).tables;
  const bodyOnly = await readSavedTextVersion(await docx([], beforeTable), { source: "selected", label: "body-only.docx" });
  assert.equal(bodyOnly.tables, undefined, "other saved text readers do not include table snapshots");

  const sameNames = table([[cell(run("元の分類"), "000000A1"), cell(run("12"), "000000A2")]]);
  const changedNames = table([[cell(run("改訂後の分類"), "000000A1"), cell(run(""), "000000A2")]]);
  assert.deepEqual(compareSavedTableCells(await withTableCells(sameNames), await withTableCells(changedNames)).changes, [
    { table: 1, row: 1, column: 1, before: "元の分類", after: "改訂後の分類" },
    { table: 1, row: 1, column: 2, before: "12", after: "" },
  ]);

  const reorderSameLabels = (leftId, rightId, value) => table([
    [cell(run("地区")), cell(run("参加者数"))],
    [cell(run("北"), leftId), cell(run(value), rightId)],
  ]);
  const reorderedIds = compareSavedTableCells(
    await withTableCells(reorderSameLabels("000000B1", "000000B2", "12")),
    await withTableCells(reorderSameLabels("000000B2", "000000B1", "18")),
  );
  assert.equal(reorderedIds.unmatched, 1);
  assert.deepEqual(reorderedIds.changes, []);

  for (const changedStructure of [
    labeledTable(["南", "北"], "18"),
    labeledTable(["北", "東", "南"], "18"),
    beforeTable + labeledTable(["中央"], "18"),
    afterTable.replace('<w:tc><w:p>', '<w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p>'),
    afterTable.replace('<w:tc><w:p>', '<w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p>'),
    afterTable.replace('<w:tr>', '<w:tr><w:trPr><w:gridAfter w:val="1"/></w:trPr>'),
    afterTable.replace('<w:tc><w:p>', '<w:tc>' + labeledTable(["中央"], "18") + '<w:p>'),
    afterTable.replace('<w:tr>', '<w:tr><w:trPr><w:del w:id="20"/></w:trPr>'),
    `<w:ins w:id="51">${afterTable}</w:ins>`,
    `<w:moveToRangeStart w:id="52"/>${afterTable}<w:moveToRangeEnd w:id="52"/>`,
  ]) {
    const comparison = compareSavedTableCells(beforeCells, await withTableCells(changedStructure));
    assert.equal(comparison.matched, 0);
    assert(comparison.unmatched > 0);
    assert.deepEqual(comparison.changes, [], "uncertain grid or row order is not presented as edited cells");
  }
  const duplicate = compareSavedTableCells(
    await withTableCells(beforeTable + beforeTable),
    await withTableCells(beforeTable + afterTable),
  );
  assert.equal(duplicate.unmatched, 2, "repeated row and column labels do not identify a table");
  const reorderedTables = compareSavedTableCells(
    await withTableCells(beforeTable + labeledTable(["中央"], "20")),
    await withTableCells(labeledTable(["中央"], "21") + afterTable),
  );
  assert.equal(reorderedTables.unmatched, 2);
  assert.deepEqual(reorderedTables.changes, []);
  console.log("ok saved-table values, tracked text, stable identities and ambiguous table layouts");

  const original = path.join(temp, "original.docx");
  const drafts = [];
  const archive = WatchArchive.open(path.join(temp, "watch"), original);
  for (const [index, paragraphs] of [[left, phrase], [left, phrase, right], [left, right]].entries()) {
    const bytes = await docx(paragraphs);
    const name = path.join(temp, `file-${index + 1}.docx`);
    drafts.push(name);
    await fs.writeFile(name, bytes);
    const date = new Date(Date.UTC(2026, 0, 1 + index));
    await archive.addVersion(bytes, date, date);
  }
  const manifest = path.join(archive.dir, "snapshots.json");
  const savedManifest = await fs.readFile(manifest);
  const selected = await readSelectedSavedVersions([drafts[2], drafts[0], drafts[1]], true);
  assert.deepEqual(selected.map((v) => v.label), ["file-3.docx", "file-1.docx", "file-2.docx"]);
  const recorded = await readSavedVersionArchive(archive, true);
  assert.deepEqual(recorded.map((v) => v.number), [1, 2, 3]);
  assert.equal(recorded[0].sha256, selected[1].sha256);
  assert.equal(archive.versions()[0].archivedAt, recorded[0].archivedAt);
  for (const [index, v] of recorded.entries()) {
    assert.deepEqual(v.paragraphs, selected[(index + 1) % 3].paragraphs);
  }
  const originalBytes = await fs.readFile(drafts[0]);
  assert.deepEqual(await readSavedVersionFigureSource(selected[1].openId), { ok: true, bytes: originalBytes });
  assert.deepEqual(await readSavedVersionFigureSource(recorded[0].openId), { ok: true, bytes: originalBytes });
  await fs.writeFile(drafts[0], await docx([right]));
  assert.deepEqual(await readSavedVersionFigureSource(selected[1].openId), { ok: false, reason: "changed" });
  assert.deepEqual(await readSavedVersionFigureSource(recorded[0].openId), { ok: true, bytes: originalBytes });
  assert.deepEqual(await readSavedVersionFigureSource(drafts[0]), { ok: false, reason: "unavailable" });

  await fs.unlink(path.join(archive.dir, archive.versions()[1].file));
  assert.deepEqual(await readSavedVersionFigureSource(recorded[1].openId), { ok: false, reason: "unavailable" });
  const missing = await readSavedVersionArchive(archive);
  assert(missing[1].unavailable);
  assert(compareSavedVersions(missing).comparisons.every((p) => p.unavailable && p.paragraph.length === 0));
  assert.deepEqual(await fs.readFile(manifest), savedManifest);
  const gap = compareSavedVersions([comesBack.versions[0], comesBack.versions[1], { ...comesBack.versions[2], gapBefore: true }]);
  assert(gap.comparisons[1].recordingGap);
  assert(!gap.comparisons[1].paragraph.some((link) => link.kind === "reappeared"));
  console.log("ok explicit file order, verified archived order, missing saved version and recording gaps");
} finally {
  await fs.rm(temp, { recursive: true, force: true });
}
