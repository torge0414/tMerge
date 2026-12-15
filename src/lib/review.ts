import { dict, makeCellKey } from './excelEngine.ts';
import type {
  DiffRow,
  MergeDecisions,
  SheetDecision,
  SheetDiffEntry,
  WorkbookDecisions,
  WorkbookDiffResult,
} from '../types';

export const ID_HEADER_TARGET = 'id-name';

export function makeCellTargetId(rowId: string, colKey: string): string {
  return `cell::${makeCellKey(rowId, colKey)}`;
}

export function makeCellCommentTargetId(rowId: string, colKey: string): string {
  return `comment::${makeCellKey(rowId, colKey)}`;
}

export function makeRowTargetId(rowId: string): string {
  return `row::${rowId}`;
}

export function makeColumnTargetId(colKey: string): string {
  return `col::${colKey}`;
}

export function makeHeaderNameTargetId(colKey: string): string {
  return `hname::${colKey}`;
}

export function makeHeaderCommentTargetId(colKey: string): string {
  return `hcomment::${colKey}`;
}

type Target = {
  id: string;
  sheetName: string;
  kind: 'header' | 'cell' | 'row' | 'sheet';
  domTargetId: string;
  rowId?: string;
  field: keyof MergeDecisions | 'sheet';
  key: string;
  addition?: 'A' | 'B';
};

// Index immutable differences once. Decisions only invalidate the sheet they belong to.
function indexSheet(entry: SheetDiffEntry) {
  const { sheetName, diff, presence } = entry;
  const targets: Target[] = [];
  function add(
    kind: Target['kind'],
    domTargetId: string,
    field: Target['field'],
    key: string,
    rowId?: string,
    addition?: 'A' | 'B'
  ) {
    targets.push({
      id: sheetName + '::' + domTargetId,
      sheetName,
      kind,
      domTargetId,
      field,
      key,
      addition,
      rowId,
    });
  }
  if (presence !== 'both') add('sheet', 'sheet', 'sheet', sheetName);
  else {
    if (diff.idHeaderDiff) add('header', ID_HEADER_TARGET, 'idHeaderChoice', '');
    for (const c of diff.columns) {
      if (c.headerNameDiff)
        add('header', makeHeaderNameTargetId(c.key), 'headerNameChoices', c.key);
      if (c.headerCommentDiff.isDifferent)
        add('header', makeHeaderCommentTargetId(c.key), 'headerCommentChoices', c.key);
      if (!c.isIdCol && c.source !== 'both')
        add(
          'header',
          makeColumnTargetId(c.key),
          'columnIncludes',
          c.key,
          undefined,
          c.source === 'only-a' ? 'A' : 'B'
        );
    }
    for (const row of diff.rows) {
      if (row.status === 'only-a' || row.status === 'added-b')
        add(
          'row',
          makeRowTargetId(row.id),
          'rowIncludes',
          row.id,
          row.id,
          row.status === 'only-a' ? 'A' : 'B'
        );
      for (const col of row.diffColKeys) {
        const key = makeCellKey(row.id, col);
        add('cell', makeCellTargetId(row.id, col), 'cellChoices', key, row.id);
      }
      for (const col of row.commentDiffColKeys) {
        const key = makeCellKey(row.id, col);
        add('cell', makeCellCommentTargetId(row.id, col), 'cellCommentChoices', key, row.id);
      }
    }
  }

  function summarize(dec: MergeDecisions | undefined, decision: SheetDecision) {
    let outputRows = diff.stats.conflictRows + diff.stats.sameRows;
    if (presence !== 'both') {
      outputRows = diff.rows.length;
      if (dec) for (const row of diff.rows) if (dec.rowIncludes[row.id] === false) outputRows--;
    }
    const pendingAdditions = { A: 0, B: 0 };
    const pending = targets.filter((t) => {
      if (t.field === 'sheet') return decision === 'pending';
      if (t.field === 'idHeaderChoice') return !dec?.idHeaderChoice;
      const choice = dec?.[t.field][t.key];
      if (t.field === 'rowIncludes' && choice === true) outputRows++;
      if (choice === undefined && t.addition) pendingAdditions[t.addition]++;
      return choice === undefined;
    });
    const item = {
      sheetName,
      decision,
      unresolvedCount: presence === 'both' ? pending.length : 0,
      pendingAdditions,
      presence,
      hasChanges: entry.hasChanges,
      outputRows,
    };
    return { pending, item, total: targets.length };
  }

  let last:
    | {
        dec: MergeDecisions | undefined;
        decision: SheetDecision;
        result: ReturnType<typeof summarize>;
      }
    | undefined;
  return (decisions: WorkbookDecisions) => {
    const dec = decisions.bySheet[sheetName];
    const decision =
      decisions.sheetDecisions[sheetName] ?? (presence === 'both' ? 'include' : 'pending');
    if (!last || last.dec !== dec || last.decision !== decision)
      last = { dec, decision, result: summarize(dec, decision) };
    return last.result;
  };
}

export function createReviewIndex(diff: WorkbookDiffResult | null) {
  const sheets = diff?.sheetNames.map((name) => indexSheet(diff.sheets[name])) ?? [];
  return (decisions: WorkbookDecisions) => {
    const snapshots = sheets.map((sheet) => sheet(decisions));
    const tabSummaries = dict<(typeof snapshots)[number]['item']>();
    let totalDecisionItems = 0,
      pendingCount = 0,
      includedSheetCount = 0,
      completedSheetCount = 0;
    for (const { item, pending, total } of snapshots) {
      tabSummaries[item.sheetName] = item;
      totalDecisionItems += total;
      pendingCount += pending.length;
      if (item.decision === 'include') includedSheetCount++;
      if (!pending.length) completedSheetCount++;
    }
    // Navigation is infrequent relative to decisions. Flatten only when requested.
    let navigation: Target[] | undefined;
    return {
      tabSummaries,
      exportItems: snapshots.map((s) => s.item),
      totalDecisionItems,
      totalResolvedItems: totalDecisionItems - pendingCount,
      includedSheetCount,
      completedSheetCount,
      pendingCount,
      targets: () => (navigation ??= snapshots.flatMap((s) => s.pending)),
    };
  };
}

// Search text belongs to the immutable row, so repeated keystrokes reuse it.
const searchText = new WeakMap<DiffRow, string[]>();
export function matchesSearch(row: DiffRow, query: string) {
  if (row.displayId.toLowerCase().includes(query)) return true;
  let values = searchText.get(row);
  if (!values) {
    values = [];
    for (const key in row.cells) {
      const { displayA, displayB, commentDiff } = row.cells[key];
      if (displayA) values.push(displayA.toLowerCase());
      if (displayB && displayA !== displayB) values.push(displayB.toLowerCase());
      if (commentDiff?.commentA) values.push(commentDiff.commentA.toLowerCase());
      if (commentDiff?.commentB && commentDiff.commentB !== commentDiff.commentA)
        values.push(commentDiff.commentB.toLowerCase());
    }
    searchText.set(row, values);
  }
  return values.some((text) => text.includes(query));
}
