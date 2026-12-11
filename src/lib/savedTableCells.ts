import type { DocxLayoutModel, Para } from "./docxLayout";

interface SavedTableCell {
  text: string;
  paragraphId?: string;
}

type SavedTable = SavedTableCell[][];
export type SavedTables = (SavedTable | null)[];

export interface SavedTableCellChange {
  table: number;
  row: number;
  column: number;
  before: string;
  after: string;
}

/** Keep the positions of unsupported tables without guessing their cell coordinates. */
export function readSavedTableCells(model: DocxLayoutModel, textOf: (paragraph: Para) => string): SavedTables {
  return model.body.flatMap<SavedTable | null>((block) => {
    if (block.kind !== "table") return [];
    const table = model.tables[block.table];
    const columnCount = table.rows[0]?.cells.length;
    if (table.hasStructuralMarkup || !columnCount || (table.grid.length && table.grid.length !== columnCount)) return [null];
    const cells: SavedTable = [];
    for (const row of table.rows) {
      if (row.ins || row.del || row.gridBefore || row.cells.length !== columnCount) return [null];
      const values: SavedTableCell[] = [];
      for (const cell of row.cells) {
        if (cell.gridSpan !== 1 || cell.vMerge || !cell.blocks.length) return [null];
        const paragraphs: Para[] = [];
        for (const block of cell.blocks) {
          if (block.kind === "table") return [null];
          const paragraph = model.paras[block.index];
          if (paragraph.markIns || paragraph.markDel) return [null];
          paragraphs.push(paragraph);
        }
        values.push({ text: paragraphs.map(textOf).join("\n"), paragraphId: paragraphs[0].paraId });
      }
      cells.push(values);
    }
    return [cells];
  });
}

function distinct(values: readonly (string | undefined)[]): boolean {
  return values.every(Boolean) && new Set(values).size === values.length;
}

function labelKey(table: SavedTable | null): string | undefined {
  if (!table || table.length < 2 || table[0].length < 2) return undefined;
  const label = (cell: SavedTableCell) => cell.text.normalize("NFC").trim().replace(/\s+/gu, " ");
  const columns = table[0].map(label);
  const rows = table.slice(1).map((row) => label(row[0]));
  return distinct(columns) && distinct(rows) ? JSON.stringify([columns, rows]) : undefined;
}

interface CellPosition {
  table: number;
  row: number;
  column: number;
}

function indexParagraphIds(tables: SavedTables): Map<string, CellPosition | null> {
  const ids = new Map<string, CellPosition | null>();
  tables.forEach((table, tableIndex) => table?.forEach((row, rowIndex) => row.forEach(({ paragraphId }, column) => {
    if (paragraphId) ids.set(paragraphId, ids.has(paragraphId) ? null : { table: tableIndex, row: rowIndex, column });
  })));
  return ids;
}

export function compareSavedTableCells(before: SavedTables, after: SavedTables): {
  changes: SavedTableCellChange[];
  matched: number;
  unmatched: number;
} {
  const result = { changes: [] as SavedTableCellChange[], matched: 0, unmatched: Math.max(before.length, after.length) };
  if (before.length !== after.length) return result;

  const beforeLabels = before.map(labelKey);
  const afterLabels = after.map(labelKey);
  const beforeIds = indexParagraphIds(before);
  const afterIds = indexParagraphIds(after);
  for (const [index, previous] of before.entries()) {
    const next = after[index];
    if (!previous || !next || previous.length !== next.length || previous[0].length !== next[0].length) continue;
    const key = beforeLabels[index];
    const matchingLabels = key !== undefined && key === afterLabels[index] &&
      beforeLabels.indexOf(key) === beforeLabels.lastIndexOf(key) &&
      afterLabels.indexOf(key) === afterLabels.lastIndexOf(key);
    let allIdsMatch = true;
    let conflictingId = false;
    previous.forEach((cells, row) => cells.forEach(({ paragraphId }, column) => {
      const nextId = next[row][column].paragraphId;
      if (!paragraphId || nextId !== paragraphId) allIdsMatch = false;
      const left = nextId && beforeIds.get(nextId);
      const right = paragraphId && afterIds.get(paragraphId);
      // A shared ID in another cell (or a duplicate ID) contradicts a positional match.
      for (const position of [left, right]) {
        if (position === null || (position && (position.table !== index || position.row !== row || position.column !== column))) {
          conflictingId = true;
        }
      }
    }));
    if (conflictingId || (!allIdsMatch && !matchingLabels)) continue;

    result.matched++;
    result.unmatched--;
    previous.forEach((cells, row) => cells.forEach(({ text }, column) => {
      const afterText = next[row][column].text;
      if (text !== afterText) result.changes.push({ table: index + 1, row: row + 1, column: column + 1, before: text, after: afterText });
    }));
  }
  return result;
}
