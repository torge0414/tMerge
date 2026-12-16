import * as XLSX from 'xlsx';
import type {
  CellChoice,
  CellDiff,
  CellRawValue,
  ColumnMeta,
  DiffResult,
  DiffRow,
  MergeDecisions,
  ParsedSheet,
  ParsedWorkbook,
  SheetDecision,
  SheetDiffEntry,
  SheetPresence,
  SvnBlameTarget,
  WorkbookDecisions,
  WorkbookDiffResult,
} from '../types';
import { readStyles, type ExportStyles, writeStyles } from './styles.ts';
import { remapFormula, type Coordinates } from './references.ts';

export function dict<T>(source?: Record<string, T>): Record<string, T> {
  return Object.assign(Object.create(null), source);
}

export function makeCellKey(rowId: string, colKey: string): string {
  return JSON.stringify([rowId, colKey]);
}

export function formatCellValue(value: CellRawValue | undefined): string {
  if (value === null || value === undefined || value === '') return '';
  if (value instanceof Date) {
    const y = value.getFullYear();
    const m = String(value.getMonth() + 1).padStart(2, '0');
    const d = String(value.getDate()).padStart(2, '0');
    const hh = value.getHours();
    const mm = value.getMinutes();
    const ss = value.getSeconds();
    if (hh === 0 && mm === 0 && ss === 0) {
      return `${y}-${m}-${d}`;
    }
    return `${y}-${m}-${d} ${String(hh).padStart(2, '0')}:${String(mm).padStart(2, '0')}:${String(ss).padStart(2, '0')}`;
  }
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  return String(value);
}

const ID_KEY = '\0id';
// Reserve a namespace for positional rows. The key never goes into a workbook.
const POSITION_KEY = '\0row:';
function rowKey(id: string, row: number) {
  if (!id) return POSITION_KEY + row;
  return id.startsWith('\0') ? '\0' + id : id;
}

function rowLabel(key: string) {
  if (key.startsWith(POSITION_KEY))
    return '空 ID · 第 ' + (Number(key.slice(POSITION_KEY.length)) + 1) + ' 行';
  return key.startsWith('\0') ? key.slice(1) : key;
}

const addr = (r: number, c: number) => XLSX.utils.encode_cell({ r, c });
const value = (cell?: XLSX.CellObject): CellRawValue =>
  cell?.v == null || (cell.t === 's' && cell.v === '') ? null : cell.v;
function comment(cell?: XLSX.CellObject) {
  return cell?.c?.map((item) => item.t?.replace(/\r\n/g, '\n') ?? '').join('\n') ?? '';
}

function describe(cell?: XLSX.CellObject, detailed = false) {
  if (!cell) return '';
  let text = formatCellValue(value(cell));
  if (cell.f) text = '=' + cell.f + (cell.v == null ? '' : ' → ' + (cell.w ?? text));
  else if (cell.t === 'e') text = cell.w ?? '#错误 ' + cell.v;
  else if (detailed && cell.t === 's') text = JSON.stringify(text) + '（文本）';
  else if (detailed && cell.t === 'd') text = (cell.v as Date).toISOString() + '（日期）';
  else if (detailed && cell.t === 'n') text += '（数值）';
  else if (detailed && cell.t === 'b') text += '（布尔）';
  if (cell.l?.Target) text += '\n链接：' + cell.l.Target;
  return text;
}

const kind = (cell?: XLSX.CellObject) =>
  cell?.f ? 'formula' : cell?.v == null || (cell.t === 's' && cell.v === '') ? 'empty' : cell.t;

function equalCellContent(a?: XLSX.CellObject, b?: XLSX.CellObject) {
  if (kind(a) !== kind(b) || a?.f !== b?.f || a?.l?.Target !== b?.l?.Target) return false;
  if (a?.f && (a.v == null || b?.v == null)) return true; // Cache may be absent.
  return value(a)?.valueOf() === value(b)?.valueOf();
}

function parseWorksheet(
  source: XLSX.WorkSheet,
  sheetName: string,
  issues: string[],
  lenient = false
): ParsedSheet {
  const range = XLSX.utils.decode_range(source['!ref'] || 'A1');
  const first = range.s.c;
  let last = first;
  // Read cells by numeric coordinates in all hot loops, including legacy sparse sheets.
  if (!source['!data']) {
    const matrix: XLSX.CellObject[][] = [];
    for (const key of Object.keys(source)) {
      if (key.startsWith('!')) continue;
      const { r, c } = XLSX.utils.decode_cell(key);
      (matrix[r] ??= [])[c] = source[key];
    }
    source['!data'] = matrix;
  }
  const data = source['!data'];
  const indices: number[] = [];
  data.forEach((cells, r) => {
    let used = false;
    cells.forEach((cell, c) => {
      if (!cell) return;
      // Convert all formula cells to their evaluated cached values on import.
      if (cell.f || cell.F) {
        delete cell.f;
        delete cell.F;
      }
      if (cell.v == null || (cell.t === 's' && cell.v === '')) {
        cell.t = 'z';
        delete cell.v;
        delete cell.w;
      }
      if (cell.v == null && !cell.c && !cell.l) return;
      used = true;
      last = Math.max(last, c);
    });
    if (used) indices.push(r);
  });
  const headerRow = indices.shift() ?? range.s.r;
  const headers: string[] = [],
    keys: string[] = [];
  const sourceColumns = new Map<string, number>();
  const sourceRows = new Map<string, number>();
  const headerComments = dict<string>();
  const counts = new Map<string, number>();
  for (let c = first; c <= last; c++) {
    const cell = data[headerRow]?.[c];
    const label = formatCellValue(value(cell));
    const index = counts.get(label) ?? 0;
    // ID has its own namespace. Match duplicate data headers by occurrence, never by a generated label.
    const key =
      c === first
        ? ID_KEY
        : index === 0 && label && !label.includes('\0')
          ? label
          : '\0' + JSON.stringify([label, index]);
    if (c !== first) counts.set(label, index + 1);
    headers.push(label);
    keys.push(key);
    sourceColumns.set(key, c);
    headerComments[key] = comment(cell);
  }

  const rowById = dict<Record<string, CellRawValue>>();
  const orderedIds: string[] = [];
  for (const r of indices) {
    const cells = data[r];
    const idCell = cells[first];
    const id = rowKey(formatCellValue(value(idCell)).trim(), r);
    const location = '「' + sheetName + '」第 ' + (r + 1) + ' 行';
    if (idCell?.t === 'e' && !idCell.f) {
      if (!lenient) issues.push(location + ' ID 无有效值');
      continue;
    }
    const previous = sourceRows.get(id);
    if (previous !== undefined) {
      if (!lenient) issues.push(location + ' 与第 ' + (previous + 1) + ' 行 ID 重复（' + id + '）');
      continue;
    }
    const row = dict<CellRawValue>();
    for (let i = 0; i < keys.length; i++) row[keys[i]] = value(cells[first + i]);
    sourceRows.set(id, r);
    orderedIds.push(id);
    rowById[id] = row;
  }
  return {
    sheetName,
    headers,
    keys,
    headerComments,
    source,
    sourceColumns,
    sourceRows,
    headerRow,
    orderedIds,
    rowById,
    rows: orderedIds.map((id) => rowById[id]),
  };
}

export async function parseExcelFile(file: File): Promise<ParsedWorkbook> {
  return parseExcelBuffer(await file.arrayBuffer(), file.name, file.size);
}

function decodeCsv(buffer: ArrayBuffer) {
  const b = new Uint8Array(buffer);
  const enc =
    b[0] === 255 && b[1] === 254 ? 'utf-16le' : b[0] === 254 && b[1] === 255 ? 'utf-16be' : 'utf-8';
  try {
    return new TextDecoder(enc, { fatal: true }).decode(b);
  } catch {
    return new TextDecoder('gb18030', { fatal: true }).decode(b);
  }
}

export function parseExcelBuffer(
  buffer: ArrayBuffer,
  fileName: string,
  fileSize?: number
): ParsedWorkbook {
  const wb = /\.csv$/i.test(fileName)
    ? XLSX.read(decodeCsv(buffer), { type: 'string', raw: true, dense: true })
    : XLSX.read(buffer, {
        type: 'array',
        dense: true,
        cellDates: true,
        cellNF: true,
        cellFormula: false,
        sheetStubs: true,
        cellHTML: false,
        xlfn: true,
        bookFiles: true,
      });
  const sheets = dict<ParsedSheet>();
  const issues: string[] = [];
  const sheetNames = wb.SheetNames;
  if (!sheetNames.length) throw new Error('文件中没有工作表');
  const styles = readStyles(wb);
  for (const name of sheetNames) {
    if (!wb.Sheets[name]) throw new Error('无法读取工作表「' + name + '」');
    const sheet = parseWorksheet(wb.Sheets[name], name, issues);
    sheet.definedNames = new Set(wb.Workbook?.Names?.map((n) => n.Name.toLowerCase()));
    sheet.styles = styles.get(name);
    sheets[name] = sheet;
  }
  if (issues.length) {
    throw new Error(
      fileName +
        ' 有 ' +
        issues.length +
        ' 处 ID 异常，请修正后重新导入。\n' +
        issues.slice(0, 15).join('\n') +
        (issues.length > 15 ? '\n…' : '')
    );
  }
  return {
    fileName,
    fileSize: fileSize ?? buffer.byteLength,
    sheetNames,
    sheets,
    activeSheetName: sheetNames[0],
  };
}

/**
 * Lightweight single-sheet parser for historical SVN snapshots.
 * Uses identical value/empty-string/formula/comment normalization as parseExcelBuffer,
 * skips styles and unrelated sheets for speed, and silently ignores duplicate IDs in old revisions.
 */
export function parseSheetSnapshot(
  buffer: ArrayBuffer,
  fileName: string,
  sheetName: string
): ParsedSheet | null {
  const isCsv = /\.csv$/i.test(fileName);
  const wb = isCsv
    ? XLSX.read(decodeCsv(buffer), { type: 'string', raw: true, dense: true })
    : XLSX.read(buffer, {
        type: 'array',
        dense: true,
        cellDates: true,
        cellNF: false,
        cellFormula: false,
        cellStyles: false,
        sheetStubs: true,
        cellHTML: false,
        xlfn: true,
        bookFiles: false,
        sheets: [sheetName],
      });
  const ws = isCsv ? wb.Sheets[wb.SheetNames[0]] : wb.Sheets[sheetName];
  if (!ws) return null;
  return parseWorksheet(ws, sheetName, [], true);
}

export type TargetSnapshotState =
  | { exists: false }
  | { exists: true; kind: 'cell'; cell?: XLSX.CellObject }
  | { exists: true; kind: 'text'; text: string };

function resolveHistoricalColKey(
  sheet: ParsedSheet,
  target: Extract<SvnBlameTarget, { colKey: string }>
): string | null {
  if (target.isIdCol) return ID_KEY;
  if (target.schemaRowId && target.schemaFieldId) {
    const schemaRow = sheet.rowById[target.schemaRowId];
    if (schemaRow) {
      let matched: string | null = null;
      let count = 0;
      for (let i = 1; i < sheet.keys.length; i++) {
        const k = sheet.keys[i];
        if (formatCellValue(schemaRow[k]).trim() === target.schemaFieldId) {
          matched = k;
          count++;
        }
      }
      if (count === 1 && matched) return matched;
    }
  }
  return sheet.sourceColumns.has(target.sourceColKey) ? target.sourceColKey : null;
}

export function readTargetSnapshot(
  sheet: ParsedSheet | null,
  target: SvnBlameTarget
): TargetSnapshotState {
  if (!sheet) return { exists: false };
  if (target.kind === 'sheet') {
    return { exists: true, kind: 'text', text: 'present' };
  }
  if (target.kind === 'row') {
    return sheet.sourceRows.has(target.rowId)
      ? { exists: true, kind: 'text', text: 'present' }
      : { exists: false };
  }
  const colKey = resolveHistoricalColKey(sheet, target);
  if (!colKey) return { exists: false };
  if (target.kind === 'column') {
    return { exists: true, kind: 'text', text: 'present' };
  }
  if (!('rowId' in target)) {
    if (target.kind === 'header-name') {
      const idx = sheet.sourceColumns.get(colKey)! - sheet.sourceColumns.get(ID_KEY)!;
      return { exists: true, kind: 'text', text: sheet.headers[idx] ?? '' };
    }
    return { exists: true, kind: 'text', text: sheet.headerComments[colKey] ?? '' };
  }
  if (!sheet.sourceRows.has(target.rowId)) return { exists: false };
  const cell = sourceCell(sheet, colKey, target.rowId);
  if (target.kind === 'cell-comment') {
    return { exists: true, kind: 'text', text: comment(cell) };
  }
  return { exists: true, kind: 'cell', cell };
}

export function equalTargetSnapshots(a: TargetSnapshotState, b: TargetSnapshotState): boolean {
  if (!a.exists || !b.exists) return a.exists === b.exists;
  if (a.kind !== b.kind) return false;
  if (a.kind === 'text' && b.kind === 'text') return a.text === b.text;
  if (a.kind === 'cell' && b.kind === 'cell') return equalCellContent(a.cell, b.cell);
  return false;
}

function sourceCell(
  sheet: ParsedSheet | null,
  key: string,
  id?: string
): XLSX.CellObject | undefined {
  if (!sheet) return;
  const r = id === undefined ? sheet.headerRow : sheet.sourceRows.get(id);
  const c = sheet.sourceColumns.get(key);
  if (r !== undefined && c !== undefined) return sheet.source['!data']?.[r]?.[c];
}

function union(a: string[] = [], b: string[] = []) {
  return [...new Set([...a, ...b])];
}

function colSourceKey(col: ColumnMeta, side: CellChoice): string {
  return (side === 'A' ? col.sourceKeyA : col.sourceKeyB) ?? col.key;
}

const SCHEMA_ID_COL_RE = /^(?:[a-z_][a-zA-Z_]*|ID|Id)$/;
const SCHEMA_FIELD_RE = /^(?:[a-z_][a-zA-Z0-9_]*|[A-Z][a-z0-9]+(?:[A-Z][a-z0-9]+)+)$/;

function collectSchemaFields(sheet: ParsedSheet, firstRowId: string) {
  const row = sheet.rowById[firstRowId];
  if (!row) return null;
  let nonEmpty = 0;
  let tildeCount = 0;
  const fieldCounts = new Map<string, number>();
  const keyToField = new Map<string, string>();
  let fieldCount = 0;

  for (let i = 1; i < sheet.keys.length; i++) {
    const key = sheet.keys[i];
    const token = formatCellValue(row[key]).trim();
    if (!token) continue;
    nonEmpty++;
    if (token.startsWith('~')) {
      tildeCount++;
      continue;
    }
    if (SCHEMA_FIELD_RE.test(token)) {
      fieldCount++;
      fieldCounts.set(token, (fieldCounts.get(token) ?? 0) + 1);
      keyToField.set(key, token);
    }
  }

  if (fieldCount === 0 || nonEmpty === 0) return null;
  if ((fieldCount + tildeCount) / nonEmpty < 0.7) return null;
  if (fieldCounts.size / fieldCount < 0.8) return null;

  const uniqueFieldToKey = new Map<string, string>();
  const uniqueKeyToField = new Map<string, string>();
  for (const [key, field] of keyToField) {
    if (fieldCounts.get(field) === 1) {
      uniqueFieldToKey.set(field, key);
      uniqueKeyToField.set(key, field);
    }
  }
  return { uniqueFieldToKey, uniqueKeyToField };
}

function detectSchemaRow(a: ParsedSheet | null, b: ParsedSheet | null) {
  if (!a || !b) return null;
  const firstRowId = a.orderedIds[0];
  if (!firstRowId || firstRowId !== b.orderedIds[0] || firstRowId.startsWith(POSITION_KEY)) {
    return null;
  }
  if (!SCHEMA_ID_COL_RE.test(rowLabel(firstRowId).trim())) return null;
  const fieldsA = collectSchemaFields(a, firstRowId);
  const fieldsB = collectSchemaFields(b, firstRowId);
  if (!fieldsA || !fieldsB) return null;
  return { firstRowId, fieldsA, fieldsB };
}

interface AlignedColumnPair {
  key: string;
  keyA?: string;
  keyB?: string;
  schemaFieldId?: string;
}

function alignColumns(
  a: ParsedSheet | null,
  b: ParsedSheet | null
): { pairs: AlignedColumnPair[]; schemaRowId?: string } {
  const schema = detectSchemaRow(a, b);
  if (!schema || !a || !b) {
    return {
      pairs: union(a?.keys, b?.keys).map((key) => ({
        key,
        keyA: a?.sourceColumns.has(key) ? key : undefined,
        keyB: b?.sourceColumns.has(key) ? key : undefined,
      })),
    };
  }

  const sharedFieldOfKeyA = new Map<string, string>();
  const sharedFieldOfKeyB = new Map<string, string>();
  for (const [field, keyA] of schema.fieldsA.uniqueFieldToKey) {
    const keyB = schema.fieldsB.uniqueFieldToKey.get(field);
    if (keyB !== undefined) {
      sharedFieldOfKeyA.set(keyA, field);
      sharedFieldOfKeyB.set(keyB, field);
    }
  }

  const matchedB = new Set<string>();
  const rawPairs: { keyA?: string; keyB?: string; schemaFieldId?: string }[] = [
    { keyA: ID_KEY, keyB: ID_KEY },
  ];

  for (const keyA of a.keys.slice(1)) {
    const sharedField = sharedFieldOfKeyA.get(keyA);
    if (sharedField !== undefined) {
      const keyB = schema.fieldsB.uniqueFieldToKey.get(sharedField)!;
      matchedB.add(keyB);
      rawPairs.push({ keyA, keyB, schemaFieldId: sharedField });
    } else if (b.sourceColumns.has(keyA) && !matchedB.has(keyA) && !sharedFieldOfKeyB.has(keyA)) {
      matchedB.add(keyA);
      rawPairs.push({ keyA, keyB: keyA });
    } else {
      rawPairs.push({ keyA, schemaFieldId: schema.fieldsA.uniqueKeyToField.get(keyA) });
    }
  }

  for (const keyB of b.keys.slice(1)) {
    if (!matchedB.has(keyB)) {
      rawPairs.push({ keyB, schemaFieldId: schema.fieldsB.uniqueKeyToField.get(keyB) });
    }
  }

  const usedKeys = new Set<string>([ID_KEY]);
  return {
    schemaRowId: schema.firstRowId,
    pairs: rawPairs.map((pair, i) => {
      if (i === 0) return { key: ID_KEY, keyA: ID_KEY, keyB: ID_KEY };
      const preferred = pair.keyA ?? pair.keyB!;
      let key = preferred;
      if (usedKeys.has(key)) {
        let n = 1;
        while (usedKeys.has(`\0col:${n}:${preferred}`)) n++;
        key = `\0col:${n}:${preferred}`;
      }
      usedKeys.add(key);
      return { key, keyA: pair.keyA, keyB: pair.keyB, schemaFieldId: pair.schemaFieldId };
    }),
  };
}

export function computeDiff(a: ParsedSheet | null, b: ParsedSheet | null): DiffResult {
  const both = !!(a && b);
  const { pairs, schemaRowId } = alignColumns(a, b);
  const stats: DiffResult['stats'] = {
    totalRows: 0,
    conflictRows: 0,
    conflictCells: 0,
    addedBRows: 0,
    onlyARows: 0,
    sameRows: 0,
    addedBCols: 0,
    onlyACols: 0,
    headerNameDiffs: 0,
    headerCommentDiffs: 0,
  };
  const columns = pairs.map<ColumnMeta>(({ key, keyA, keyB, schemaFieldId }, i) => {
    const inA = keyA !== undefined,
      inB = keyB !== undefined;
    const labelA = inA
      ? a!.headers[a!.sourceColumns.get(keyA)! - a!.sourceColumns.get(ID_KEY)!]
      : '';
    const labelB = inB
      ? b!.headers[b!.sourceColumns.get(keyB)! - b!.sourceColumns.get(ID_KEY)!]
      : '';
    const label = inA ? labelA : labelB;
    const headerNameDiff =
      i > 0 && inA && inB && labelA !== labelB ? { A: labelA, B: labelB } : undefined;
    const commentA = inA ? (a!.headerComments[keyA] ?? '') : '',
      commentB = inB ? (b!.headerComments[keyB] ?? '') : '';
    const isDifferent = inA && inB && commentA !== commentB;
    if (headerNameDiff) stats.headerNameDiffs++;
    if (isDifferent) stats.headerCommentDiffs++;
    if (both && !inA) stats.addedBCols++;
    if (both && !inB) stats.onlyACols++;
    return {
      key,
      label,
      isIdCol: i === 0,
      source: inA && inB ? 'both' : inA ? 'only-a' : 'only-b',
      sourceKeyA: keyA,
      sourceKeyB: keyB,
      schemaFieldId,
      headerNameDiff,
      conflictCount: 0,
      headerCommentDiff: { commentA, commentB, isDifferent },
    };
  });
  const data = columns.slice(1).map((col) => ({
    col,
    indexA: col.sourceKeyA !== undefined ? (a?.sourceColumns.get(col.sourceKeyA) ?? -1) : -1,
    indexB: col.sourceKeyB !== undefined ? (b?.sourceColumns.get(col.sourceKeyB) ?? -1) : -1,
    empty: {
      colKey: col.key,
      valueA: null,
      valueB: null,
      displayA: '',
      displayB: '',
      isDifferent: false,
      isContentDifferent: false,
    },
  }));
  const ids = union(a?.orderedIds, b?.orderedIds);
  // Interleave B-only notes with the original rows. Ordinary B-only IDs still append.
  if (a && b && b.orderedIds.some((id) => id.startsWith(POSITION_KEY) && !a.sourceRows.has(id))) {
    const position = (id: string) =>
      a.sourceRows.get(id) ??
      (id.startsWith(POSITION_KEY) ? b.sourceRows.get(id)! - 0.5 : Infinity);
    ids.sort((x, y) => position(x) - position(y));
  }
  const rows = ids.map<DiffRow>((id) => {
    const rowA = a?.rowById[id] ?? null,
      rowB = b?.rowById[id] ?? null;
    const cells = dict<CellDiff>();
    const diffColKeys: string[] = [];
    const commentDiffColKeys: string[] = [];
    const left = rowA ? a!.source['!data']![a!.sourceRows.get(id)!] : undefined;
    const right = rowB ? b!.source['!data']![b!.sourceRows.get(id)!] : undefined;
    for (const { col, indexA, indexB, empty } of data) {
      const key = col.key;
      const ca = left?.[indexA],
        cb = right?.[indexB];
      if (!ca && !cb) {
        cells[key] = empty;
        continue;
      }
      const isContentDifferent =
        !!rowA && !!rowB && col.source === 'both' && !equalCellContent(ca, cb);
      const commentA = comment(ca),
        commentB = comment(cb);
      const commentDiff =
        commentA || commentB
          ? {
              commentA,
              commentB,
              isDifferent:
                !!rowA && !!rowB && col.source === 'both' && commentA !== commentB,
            }
          : undefined;
      const isDifferent = isContentDifferent || !!commentDiff?.isDifferent;
      let displayA = describe(ca),
        displayB = describe(cb);
      if (
        isContentDifferent &&
        (kind(ca) !== kind(cb) ||
          displayA === displayB ||
          (ca?.t === 's' && String(ca.v).trim() !== ca.v) ||
          (cb?.t === 's' && String(cb.v).trim() !== cb.v))
      ) {
        displayA = describe(ca, true);
        displayB = describe(cb, true);
      }
      cells[key] = {
        colKey: key,
        valueA: value(ca),
        valueB: value(cb),
        displayA,
        displayB,
        isDifferent,
        isContentDifferent,
        commentDiff,
      };
      if (isContentDifferent) diffColKeys.push(key);
      if (commentDiff?.isDifferent) commentDiffColKeys.push(key);
      if (isDifferent) {
        col.conflictCount++;
        stats.conflictCells++;
      }
    }

    const idKey = columns[0].key;
    const idA = left?.[a?.sourceColumns.get(idKey) ?? -1],
      idB = right?.[b?.sourceColumns.get(idKey) ?? -1];
    const idCommentA = comment(idA),
      idCommentB = comment(idB);
    const idCommentDiff =
      idCommentA || idCommentB
        ? {
            commentA: idCommentA,
            commentB: idCommentB,
            isDifferent: !!rowA && !!rowB && idCommentA !== idCommentB,
          }
        : undefined;
    const isIdCommentDifferent = !!idCommentDiff?.isDifferent;
    cells[idKey] = {
      colKey: idKey,
      valueA: value(idA),
      valueB: value(idB),
      displayA: describe(idA),
      displayB: describe(idB),
      isDifferent: isIdCommentDifferent,
      isContentDifferent: false,
      commentDiff: idCommentDiff,
    };
    if (isIdCommentDifferent) {
      commentDiffColKeys.push(idKey);
      columns[0].conflictCount++;
      stats.conflictCells++;
    }

    const hasDiffs = diffColKeys.length > 0 || commentDiffColKeys.length > 0;
    const status = !rowA ? 'added-b' : !rowB ? 'only-a' : hasDiffs ? 'conflict' : 'same';
    if (!rowA) stats.addedBRows++;
    else if (!rowB) stats.onlyARows++;
    else if (hasDiffs) stats.conflictRows++;
    else stats.sameRows++;
    return {
      id,
      displayId: rowLabel(id),
      rowA,
      rowB,
      cells,
      status,
      diffColKeys,
      commentDiffColKeys,
    };
  });
  stats.totalRows = rows.length;
  const idHeaderDiff =
    a && b && a.headers[0] !== b.headers[0] ? { A: a.headers[0], B: b.headers[0] } : undefined;
  return {
    idColumnHeader: columns[0].label,
    idHeaderDiff,
    schemaRowId,
    columns,
    rows,
    stats,
    warnings: [],
  };
}

export function computeWorkbookDiff(wbA: ParsedWorkbook, wbB: ParsedWorkbook): WorkbookDiffResult {
  const orderedSheetNames: string[] = [...wbA.sheetNames];
  const setA = new Set(wbA.sheetNames);
  for (const name of wbB.sheetNames) {
    if (!setA.has(name)) {
      orderedSheetNames.push(name);
    }
  }

  const sheets: Record<string, SheetDiffEntry> = dict();
  let changedSheets = 0;
  let addedBSheets = 0;
  let onlyASheets = 0;
  let totalConflictCells = 0;
  let totalAddedBRows = 0;
  let totalOnlyARows = 0;

  for (const name of orderedSheetNames) {
    const sA = Object.prototype.hasOwnProperty.call(wbA.sheets, name) ? wbA.sheets[name] : null;
    const sB = Object.prototype.hasOwnProperty.call(wbB.sheets, name) ? wbB.sheets[name] : null;

    if (sA && sB) {
      const diff = computeDiff(sA, sB);
      const hasChanges =
        diff.stats.conflictCells > 0 ||
        diff.stats.addedBRows > 0 ||
        diff.stats.onlyARows > 0 ||
        diff.stats.addedBCols > 0 ||
        diff.stats.onlyACols > 0 ||
        diff.stats.headerNameDiffs > 0 ||
        diff.stats.headerCommentDiffs > 0 ||
        !!diff.idHeaderDiff;
      if (hasChanges) changedSheets += 1;
      totalConflictCells += diff.stats.conflictCells;
      totalAddedBRows += diff.stats.addedBRows;
      totalOnlyARows += diff.stats.onlyARows;

      sheets[name] = {
        sheetName: name,
        presence: 'both',
        sheetA: sA,
        sheetB: sB,
        diff,
        hasChanges,
      };
    } else if (sB && !sA) {
      const diff = computeDiff(null, sB);
      addedBSheets += 1;
      changedSheets += 1;
      totalAddedBRows += diff.stats.addedBRows;

      sheets[name] = {
        sheetName: name,
        presence: 'added-b',
        sheetA: null,
        sheetB: sB,
        diff,
        hasChanges: true,
      };
    } else if (sA && !sB) {
      const diff = computeDiff(sA, null);
      onlyASheets += 1;
      changedSheets += 1;
      totalOnlyARows += diff.stats.onlyARows;

      sheets[name] = {
        sheetName: name,
        presence: 'only-a',
        sheetA: sA,
        sheetB: null,
        diff,
        hasChanges: true,
      };
    }
  }

  return {
    sheetNames: orderedSheetNames,
    sheets,
    stats: {
      totalSheets: orderedSheetNames.length,
      changedSheets,
      addedBSheets,
      onlyASheets,
      totalConflictCells,
      totalAddedBRows,
      totalOnlyARows,
    },
  };
}

export function createInitialDecisions(
  diff: DiffResult,
  presence: SheetPresence = 'both'
): MergeDecisions {
  const cellChoices: Record<string, CellChoice> = dict();
  const cellCommentChoices: Record<string, CellChoice> = dict();
  const rowIncludes: Record<string, boolean> = dict();
  const columnIncludes: Record<string, boolean> = dict();
  const headerNameChoices: Record<string, CellChoice> = dict();
  const headerCommentChoices: Record<string, CellChoice> = dict();

  // On common ('both') sheets, exclusive rows (only-a / added-b) and exclusive columns
  // (only-a / only-b) symmetrically start undecided (undefined = pending).
  // On single-side sheets, decision is made at the sheet level so inner rows default to true.
  if (presence !== 'both') {
    for (const row of diff.rows) {
      if (row.status === 'added-b' || row.status === 'only-a') {
        rowIncludes[row.id] = true;
      }
    }
  }

  return {
    cellChoices,
    cellCommentChoices,
    rowIncludes,
    columnIncludes,
    headerNameChoices,
    headerCommentChoices,
  };
}

export function createInitialWorkbookDecisions(wbDiff: WorkbookDiffResult): WorkbookDecisions {
  const bySheet: Record<string, MergeDecisions> = dict();
  const sheetDecisions: Record<string, SheetDecision> = dict();

  for (const name of wbDiff.sheetNames) {
    const entry = wbDiff.sheets[name];
    bySheet[name] = createInitialDecisions(entry.diff, entry.presence);
    sheetDecisions[name] = entry.presence === 'both' ? 'include' : 'pending';
  }

  return { bySheet, sheetDecisions };
}

export function chooseVisibleCells(
  dec: MergeDecisions,
  rows: DiffRow[],
  choice: CellChoice,
  onlyUnresolved: boolean,
  column?: string
): MergeDecisions {
  const cellChoices = dict(dec.cellChoices);
  for (const row of rows) {
    for (const col of row.diffColKeys) {
      if (column !== undefined && col !== column) continue;
      const key = makeCellKey(row.id, col);
      if (!onlyUnresolved || !cellChoices[key]) cellChoices[key] = choice;
    }
  }
  return { ...dec, cellChoices };
}

export function hasColumnContext(row: DiffRow, columns: ColumnMeta[]) {
  return columns.some((col) => (col.source === 'only-a' ? !!row.rowA : !!row.rowB));
}

function estimateCharWidth(str: string): number {
  let width = 0;
  for (const ch of str) {
    width += ch.charCodeAt(0) > 255 ? 2 : 1;
  }
  return width;
}

function autoFitColumns(aoa: unknown[][]): XLSX.ColInfo[] {
  if (aoa.length === 0) return [];
  const colCount = aoa[0].length;
  const cols: XLSX.ColInfo[] = [];
  for (let c = 0; c < colCount; c++) {
    let maxW = 10;
    for (let r = 0; r < aoa.length; r++) {
      const text = formatCellValue(aoa[r]?.[c] as CellRawValue);
      maxW = Math.max(maxW, Math.min(48, estimateCharWidth(text) + 3));
    }
    cols.push({ wch: maxW });
  }
  return cols;
}

function makeUniqueSheetName(desired: string, used: Set<string>): string {
  const cleaned = (desired || 'Sheet').replace(/[\\/?*[\]:]/g, '_').slice(0, 31) || 'Sheet';
  if (!used.has(cleaned.toLowerCase())) {
    used.add(cleaned.toLowerCase());
    return cleaned;
  }
  let idx = 2;
  while (idx < 999) {
    const suffix = `_${idx}`;
    const candidate = cleaned.slice(0, 31 - suffix.length) + suffix;
    if (!used.has(candidate.toLowerCase())) {
      used.add(candidate.toLowerCase());
      return candidate;
    }
    idx += 1;
  }
  return cleaned;
}

interface ExportOptions {
  wbDiff: WorkbookDiffResult;
  decisions: WorkbookDecisions;
  includeChangeLogSheet: boolean;
}

function validate(entry: SheetDiffEntry, dec: MergeDecisions) {
  const valid = (v: unknown) => v === 'A' || v === 'B';
  const diff = entry.diff;
  const pending =
    !dec ||
    (diff.idHeaderDiff && !valid(dec.idHeaderChoice)) ||
    diff.columns.some(
      (c) =>
        (c.source !== 'both' && typeof dec.columnIncludes[c.key] !== 'boolean') ||
        (c.headerNameDiff && !valid(dec.headerNameChoices?.[c.key])) ||
        (c.headerCommentDiff.isDifferent && !valid(dec.headerCommentChoices[c.key]))
    ) ||
    diff.rows.some((r) =>
      r.status === 'only-a' || r.status === 'added-b'
        ? typeof dec.rowIncludes[r.id] !== 'boolean'
        : r.diffColKeys.some((k) => !valid(dec.cellChoices[makeCellKey(r.id, k)])) ||
          r.commentDiffColKeys.some((k) => !valid(dec.cellCommentChoices[makeCellKey(r.id, k)]))
    );
  if (pending) throw new Error('「' + entry.sheetName + '」仍有未选项，请先完成决断。');
}

function planExport({ wbDiff, decisions }: ExportOptions) {
  const plans = [];
  const used = new Set<string>();
  const coordinates = { A: new Map<string, Coordinates>(), B: new Map<string, Coordinates>() };
  for (const name of wbDiff.sheetNames) {
    const entry = wbDiff.sheets[name];
    const decision = decisions.sheetDecisions[name];
    if (entry.presence !== 'both' && decision === 'exclude') continue;
    if (decision !== 'include') throw new Error('请先决定是否保留页签「' + name + '」。');
    const dec = decisions.bySheet[name];
    const shared = entry.presence === 'both';
    if (shared) validate(entry, dec);
    const columns = entry.diff.columns.filter(
      (c) => !shared || c.source === 'both' || dec.columnIncludes[c.key]
    );
    // Preserve separator rows without expanding large gaps into fake records.
    // An omitted note leaves its slot blank, so a fixed data start row stays fixed.
    const layout = (entry.sheetA ?? entry.sheetB)!;
    let lastRow = 0;
    let removed = 0;
    const rows = entry.diff.rows.flatMap((row) => {
      const original = layout.sourceRows.get(row.id);
      const note = row.id.startsWith(POSITION_KEY);
      if ((!row.rowA || !row.rowB) && dec.rowIncludes[row.id] === false) {
        if (original !== undefined && !note) removed++;
        return [];
      }
      const slot = original ?? (note ? entry.sheetB?.sourceRows.get(row.id) : undefined);
      const target = slot === undefined ? 0 : slot - layout.headerRow - removed;
      lastRow = Math.max(lastRow + 1, target);
      return [{ row, outputRow: lastRow }];
    });
    if (lastRow >= 1048576) throw new Error('「' + name + '」合并后超出 Excel 行数上限。');
    const outputName = makeUniqueSheetName(name, used);
    const sources = { A: entry.sheetA, B: entry.sheetB };
    for (const side of ['A', 'B'] as const) {
      const sheet = sources[side];
      if (!sheet) continue;
      const rowMap = new Map<number, number>([[sheet.headerRow, 0]]);
      const colMap = new Map<number, number>();
      rows.forEach(({ row, outputRow }) => {
        const src = sheet.sourceRows.get(row.id);
        if (src !== undefined) rowMap.set(src, outputRow);
      });
      columns.forEach((col, i) => {
        const src = sheet.sourceColumns.get(colSourceKey(col, side));
        if (src !== undefined) colMap.set(src, i);
      });
      coordinates[side].set(name.toLowerCase(), { name: outputName, rows: rowMap, cols: colMap });
    }
    plans.push({ name, outputName, entry, dec, rows, columns, sources, shared });
  }
  if (!plans.length) throw new Error('请至少保留一个页签。');
  return { plans, coordinates, used };
}

export function buildMergedWorkbookMulti(
  options: ExportOptions,
  styles?: ExportStyles
): XLSX.WorkBook {
  const { plans, coordinates, used } = planExport(options);
  const wb = XLSX.utils.book_new();
  wb.Sheets = dict();
  const logs = [['页签', 'ID', '变更类型', '字段/列', '表 A', '表 B', '最终采用']];
  const log = (...items: string[]) => {
    if (options.includeChangeLogSheet) logs.push(items.map((s) => s.slice(0, 32767)));
  };
  for (const name of options.wbDiff.sheetNames) {
    if (options.wbDiff.sheets[name].presence !== 'both')
      log(
        name,
        '-',
        '独有页签',
        '-',
        '',
        '',
        options.decisions.sheetDecisions[name] === 'include' ? '保留' : '忽略'
      );
  }
  for (const { name, outputName, entry, dec, rows, columns, sources, shared } of plans) {
    const ws: XLSX.WorkSheet = dict();
    const styleIndex = wb.SheetNames.length;
    const diff = entry.diff;
    const defaultSide = sources.A ? 'A' : 'B';
    const primarySheet = sources[defaultSide]!;
    if (styles) {
      if (!styles.primaryDoc && primarySheet.styles?.doc) {
        styles.primaryDoc = primarySheet.styles.doc;
      }
      if (!styles.primaryThemeXml && primarySheet.styles?.themeXml) {
        styles.primaryThemeXml = primarySheet.styles.themeXml;
      }
      if (
        primarySheet.styles &&
        (primarySheet.styles.sheetViewsXml ||
          primarySheet.styles.sheetFormatPrXml ||
          primarySheet.styles.tabColorXml)
      ) {
        styles.sheetMeta.set(styleIndex, {
          sheetViewsXml: primarySheet.styles.sheetViewsXml,
          sheetFormatPrXml: primarySheet.styles.sheetFormatPrXml,
          tabColorXml: primarySheet.styles.tabColorXml,
        });
      }
      // Record header row height/style (output row 0)
      const headerRowStyle = primarySheet.styles?.rows.get(primarySheet.headerRow);
      if (headerRowStyle) {
        let sheetRows = styles.rows.get(styleIndex);
        if (!sheetRows) styles.rows.set(styleIndex, (sheetRows = new Map()));
        sheetRows.set(0, { doc: primarySheet.styles?.doc ?? null, entry: headerRowStyle });
      }
    }
    const widths = columns.map((c) => Math.max(10, estimateCharWidth(c.label) + 3));
    const put = (r: number, c: number, side: CellChoice, id?: string, commentSide = side) => {
      const sheet = sources[side]!;
      const col = columns[c];
      const key = colSourceKey(col, side);
      const commentKey = colSourceKey(col, commentSide);
      const original = sourceCell(sheet, key, id);
      const note = (
        commentSide === side ? original : sourceCell(sources[commentSide], commentKey, id)
      )?.c;
      if (!original && !note) return;
      const cell: XLSX.CellObject = original ? { ...original } : { t: 'z' };
      if (note) cell.c = note;
      else delete cell.c;
      const dest = addr(r, c);
      if (styles && sheet.styles?.doc) {
        const srcR = id === undefined ? sheet.headerRow : sheet.sourceRows.get(id);
        const srcC = sheet.sourceColumns.get(key);
        if (srcR !== undefined && srcC !== undefined) {
          const index = sheet.styles.indexes.get(
            srcR === r && srcC === c ? dest : addr(srcR, srcC)
          );
          if (index !== undefined && (index > 0 || sheet.styles.doc !== styles.primaryDoc)) {
            let chosen = styles.sheets.get(styleIndex);
            if (!chosen) styles.sheets.set(styleIndex, (chosen = new Map()));
            chosen.set(dest, { doc: sheet.styles.doc, index });
          }
        }
      }
      if (styles && note) {
        const commentSheet = sources[commentSide];
        if (commentSheet?.styles?.comments.size) {
          const cSrcR = id === undefined ? commentSheet.headerRow : commentSheet.sourceRows.get(id);
          const cSrcC = commentSheet.sourceColumns.get(commentKey);
          if (cSrcR !== undefined && cSrcC !== undefined) {
            const cStyle = commentSheet.styles.comments.get(addr(cSrcR, cSrcC).toUpperCase());
            if (cStyle) {
              let sheetComments = styles.comments.get(styleIndex);
              if (!sheetComments) styles.comments.set(styleIndex, (sheetComments = new Map()));
              sheetComments.set(dest.toUpperCase(), { entry: cStyle, destRow: r, destCol: c });
            }
          }
        }
      }
      if (cell.f || cell.F) {
        try {
          if (cell.f) {
            if (styles) styles.formulas = true;
            cell.f = remapFormula(cell.f, name, coordinates[side], sheet.definedNames);
            // The other inputs may have changed. Never present a stale cached result.
            cell.t = 'z';
            delete cell.v;
            delete cell.w;
          }
          if (cell.F) cell.F = remapFormula(cell.F, name, coordinates[side]);
        } catch (err) {
          throw new Error(
            '「' +
              name +
              '」' +
              addr(r, c) +
              ' 公式无法安全合并。' +
              (err instanceof Error ? err.message : String(err))
          );
        }
      }
      ws[dest] = cell;
      if (widths[c] < 48 && cell.v != null)
        widths[c] = Math.max(widths[c], estimateCharWidth(formatCellValue(cell.v)) + 3);
    };
    if (shared) {
      for (const col of diff.columns) {
        if (col.source !== 'both')
          log(
            name,
            '-',
            '独有列',
            col.label,
            col.source === 'only-a' ? '仅 A' : '',
            col.source === 'only-b' ? '仅 B' : '',
            dec.columnIncludes[col.key] ? '保留' : '忽略'
          );
      }
    }
    if (diff.idHeaderDiff)
      log(name, '-', 'ID 列名', '-', diff.idHeaderDiff.A, diff.idHeaderDiff.B, dec.idHeaderChoice!);
    columns.forEach((col, c) => {
      const side =
        col.isIdCol && diff.idHeaderDiff
          ? dec.idHeaderChoice!
          : col.headerNameDiff
            ? dec.headerNameChoices[col.key]
            : col.source === 'only-b'
              ? 'B'
              : defaultSide;
      const colLabel = col.headerNameDiff ? col.headerNameDiff[side] : col.label;
      if (col.headerNameDiff) {
        log(name, '-', '列名', colLabel, col.headerNameDiff.A, col.headerNameDiff.B, side);
      }
      const note = col.headerCommentDiff;
      const commentSide = note.isDifferent ? dec.headerCommentChoices[col.key] : side;
      if (note.isDifferent)
        log(name, '-', '批注', colLabel, note.commentA, note.commentB, commentSide);
      if (styles) {
        const colSheet = sources[col.source === 'only-b' ? 'B' : defaultSide];
        const colSrcC = colSheet?.sourceColumns.get(
          colSourceKey(col, col.source === 'only-b' ? 'B' : defaultSide)
        );
        const colStyle =
          colSrcC !== undefined ? colSheet?.styles?.cols.get(colSrcC) : undefined;
        if (colStyle) {
          let sheetCols = styles.cols.get(styleIndex);
          if (!sheetCols) styles.cols.set(styleIndex, (sheetCols = new Map()));
          sheetCols.set(c, { doc: colSheet?.styles?.doc ?? null, entry: colStyle });
        }
      }
      put(0, c, side, undefined, commentSide);
    });
    for (const row of diff.rows) {
      if (!row.rowA || !row.rowB)
        log(
          name,
          row.displayId,
          '独有行',
          '-',
          row.rowA ? '仅 A' : '',
          row.rowB ? '仅 B' : '',
          dec.rowIncludes[row.id] ? '保留' : '忽略'
        );
    }
    rows.forEach(({ row, outputRow }) => {
      if (styles) {
        const rowSheet = row.rowA ? sources.A : sources.B;
        const rowSrcR = rowSheet?.sourceRows.get(row.id);
        const rowStyle = rowSrcR !== undefined ? rowSheet?.styles?.rows.get(rowSrcR) : undefined;
        if (rowStyle) {
          let sheetRows = styles.rows.get(styleIndex);
          if (!sheetRows) styles.rows.set(styleIndex, (sheetRows = new Map()));
          sheetRows.set(outputRow, { doc: rowSheet?.styles?.doc ?? null, entry: rowStyle });
        }
      }
      columns.forEach((col, c) => {
        const cell = row.cells[col.key];
        const colLabel = col.headerNameDiff
          ? col.headerNameDiff[dec.headerNameChoices[col.key]]
          : col.label;
        let side: CellChoice = row.rowA && col.source !== 'only-b' ? 'A' : 'B';
        const key = makeCellKey(row.id, col.key);
        if (cell?.isContentDifferent) {
          side = dec.cellChoices[key];
          log(name, row.displayId, '单元格差异', colLabel, cell.displayA, cell.displayB, side);
        }
        const note = cell?.commentDiff;
        const commentSide = note?.isDifferent ? dec.cellCommentChoices[key] : side;
        if (note?.isDifferent) {
          log(name, row.displayId, '批注', colLabel, note.commentA, note.commentB, commentSide);
        }
        put(outputRow, c, side, row.id, commentSide);
      });
    });
    ws['!ref'] = 'A1:' + addr(rows.at(-1)?.outputRow ?? 0, columns.length - 1);
    ws['!cols'] = widths.map((w) => ({ wch: Math.min(48, w) }));
    const merges: XLSX.Range[] = [];
    for (const side of ['A', 'B'] as const) {
      const sheet = sources[side];
      if (!sheet) continue;
      const map = coordinates[side].get(name.toLowerCase())!;
      for (const range of sheet.source['!merges'] ?? []) {
        const r = map.rows.get(range.s.r),
          c = map.cols.get(range.s.c);
        if (r === undefined || c === undefined) continue;
        const endR = map.rows.get(range.e.r),
          endC = map.cols.get(range.e.c);
        if (
          endR === undefined ||
          endC === undefined ||
          endR - r !== range.e.r - range.s.r ||
          endC - c !== range.e.c - range.s.c
        )
          continue;
        if (merges.some((m) => m.s.r <= endR && m.e.r >= r && m.s.c <= endC && m.e.c >= c))
          continue;
        let safe = true;
        for (let y = r; y <= endR && safe; y++)
          for (let x: number = c; x <= endC; x++) {
            const v = ws[addr(y, x)];
            if ((y !== r || x !== c) && (v?.v != null || v?.f || v?.c)) {
              safe = false;
              break;
            }
          }
        if (safe) merges.push({ s: { r, c }, e: { r: endR, c: endC } });
      }
    }
    if (merges.length) ws['!merges'] = merges;
    XLSX.utils.book_append_sheet(wb, ws, outputName);
  }
  if (logs.length > 1) {
    logs.forEach((line, i) => line.unshift(i ? String(i) : '序号'));
    const logSheet = XLSX.utils.aoa_to_sheet(logs);
    logSheet['!cols'] = autoFitColumns(logs);
    XLSX.utils.book_append_sheet(wb, logSheet, makeUniqueSheetName('合并变更日志', used));
  }
  return wb;
}

export function buildMergedWorkbookBytesMulti(options: ExportOptions) {
  const styles: ExportStyles = {
    formulas: false,
    sheets: new Map(),
    comments: new Map(),
    cols: new Map(),
    rows: new Map(),
    sheetMeta: new Map(),
  };
  const wb = buildMergedWorkbookMulti(options, styles);
  const data: Uint8Array = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  return writeStyles(styles, data);
}

export function exportMergedWorkbookMulti(options: ExportOptions & { fileName: string }) {
  const bytes = buildMergedWorkbookBytesMulti(options);
  const url = URL.createObjectURL(
    new Blob([new Uint8Array(bytes)], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    })
  );
  const link = document.createElement('a');
  link.href = url;
  link.download = options.fileName;
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 10000);
}
