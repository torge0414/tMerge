import assert from 'node:assert/strict';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import * as XLSX from 'xlsx';
import {
  buildMergedWorkbookBytesMulti,
  chooseVisibleCells,
  computeWorkbookDiff,
  createInitialWorkbookDecisions,
  hasColumnContext,
  makeCellKey,
  parseExcelBuffer,
} from '../src/lib/excelEngine.ts';
import { remapFormula } from '../src/lib/references.ts';
import { createReviewIndex, matchesSearch } from '../src/lib/review.ts';
import { createSvnBlameResolver, SVN_HISTORY_LIMIT } from '../src/lib/svnBlame.ts';

function book(rows: unknown[][], name = 'Data') {
  const wb = XLSX.utils.book_new();
  wb.Sheets = Object.create(null);
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), name);
  return parseExcelBuffer(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }), 'test.xlsx');
}
function compare(a: ReturnType<typeof book>, b: ReturnType<typeof book>) {
  const wbDiff = computeWorkbookDiff(a, b);
  const decisions = createInitialWorkbookDecisions(wbDiff);
  const diff = wbDiff.sheets[wbDiff.sheetNames[0]].diff;
  const dec = decisions.bySheet[wbDiff.sheetNames[0]];
  const output = () =>
    XLSX.read(buildMergedWorkbookBytesMulti({ wbDiff, decisions, includeChangeLogSheet: false }), {
      type: 'array',
      cellNF: true,
      sheetStubs: true,
    });
  return { wbDiff, diff, dec, decisions, output };
}

{
  const a = book([
    ['ID', 'Price', 'Value'],
    ['x', 11, 1],
    ['y', 12, 1],
  ]);
  const b = book([
    ['ID', 'Price', 'Value'],
    ['x', 21, 2],
    ['y', 22, 2],
  ]);
  const { diff, dec, decisions, output } = compare(a, b);
  assert.throws(output, /未选/);
  dec.cellChoices[makeCellKey('x', 'Price')] = 'A';
  let next = chooseVisibleCells(dec, [diff.rows[1]], 'B', false, 'Price');
  assert.equal(next.cellChoices[makeCellKey('x', 'Price')], 'A');
  next = chooseVisibleCells(next, diff.rows, 'B', true);
  assert.equal(next.cellChoices[makeCellKey('x', 'Price')], 'A');
  next = chooseVisibleCells(next, [diff.rows[0]], 'A', true);
  decisions.bySheet.Data = next;
  const ws = output().Sheets.Data;
  assert.deepEqual([ws.B2.v, ws.B3.v, ws.C2.v, ws.C3.v], [11, 22, 2, 2]);
}
{
  const { output, decisions } = compare(book([['ID']], 'Left'), book([['ID']], 'Right'));
  assert.throws(output, /页签/);
  decisions.sheetDecisions.Left = 'exclude';
  decisions.sheetDecisions.Right = 'exclude';
  assert.throws(output, /至少保留/);
}
{
  const h = ['ID', 'n', 'bool', 'space', 'error', 'sameFormula', 'diffFormula', 'noCache', 'blank'];
  const a = book([
    h,
    [
      1,
      1,
      true,
      'foo ',
      { t: 'e', v: 7 },
      { t: 'n', f: '1+1', v: 2 },
      { t: 'n', f: '1+1', v: 2 },
      { t: 'n', f: '2*3' },
      '',
    ],
  ]);
  const b = book([
    h,
    [
      1,
      '1',
      'TRUE',
      'foo',
      null,
      { t: 'n', f: '4/2', v: 2 },
      { t: 'n', f: '2+3', v: 5 },
      null,
      null,
    ],
  ]);
  const { diff, decisions, dec, output } = compare(a, b);
  // sameFormula (2 vs 2), noCache (empty vs empty), and blank ("" vs null) match
  assert.equal(diff.stats.conflictCells, 5);
  assert.notEqual(diff.rows[0].cells.n.displayA, diff.rows[0].cells.n.displayB);
  assert.equal(diff.rows[0].cells.sameFormula.isContentDifferent, false);
  assert.equal(diff.rows[0].cells.blank.isContentDifferent, false);
  assert.equal(diff.rows[0].cells.diffFormula.displayA, '2');
  assert.equal(diff.rows[0].cells.diffFormula.displayB, '5');
  const next = chooseVisibleCells(dec, diff.rows, 'A', false);
  next.cellChoices[makeCellKey('1', 'diffFormula')] = 'B';
  decisions.bySheet.Data = next;
  const ws = output().Sheets.Data;
  assert.equal(ws.F2.v, 2);
  assert.equal(ws.F2.f, undefined);
  assert.equal(ws.G2.v, 5);
  assert.equal(ws.G2.f, undefined);
  assert.equal(ws.H2?.v, undefined);
  assert.equal(ws.H2?.f, undefined);
  assert.equal(ws.I2?.v, undefined);
  assert.equal(ws.E2.t, 'e');
  assert.equal(ws.E2.v, 7);
  assert.equal(ws.D2.v, 'foo ');
}
{
  const rowsA = [
    ['ID', 'Drop', 'Val', 'Total'],
    ['a', 0, 1, 0],
    ['b', 0, 5, 0],
  ];
  const rowsB = [
    ['ID', 'Total', 'Val'],
    ['b', { t: 'n', f: '$C2+C$3', v: 6 }, 5],
    ['a', { t: 'n', f: 'SUM(C2:C3)', v: 6 }, 1],
  ];
  const { diff, decisions, dec, output } = compare(book(rowsA), book(rowsB));
  dec.columnIncludes.Drop = false;
  decisions.bySheet.Data = chooseVisibleCells(dec, diff.rows, 'B', false);
  const ws = output().Sheets.Data;
  assert.equal(ws.C3.v, 6);
  assert.equal(ws.C3.f, undefined);
  assert.equal(ws.C2.v, 6);
  assert.equal(ws.C2.f, undefined);
  const map = new Map([
    [
      'data',
      {
        name: 'Data',
        rows: new Map([
          [1, 2],
          [2, 1],
        ]),
        cols: new Map([[2, 1]]),
      },
    ],
  ]);
  assert.equal(
    remapFormula('IF("C2"="C2",Data!$C2,LOG10(C3))', 'Data', map),
    'IF("C2"="C2",\'Data\'!$B3,LOG10(B2))'
  );
  assert.throws(() => remapFormula('A2', 'Data', map), /未保留/);
}
{
  assert.throws(() => book([['ID', 'Item'], [1, 'a'], [], [1, 'b']]), /第 4 行.*第 2 行.*重复/);
  const a = book([['ID', 'Item'], [null, 'note A'], [null, 'same'], [], [1, 'data']]);
  const b = book([['ID', 'Item'], [null, 'note B'], [null, 'same'], [], [1, 'data']]);
  const { diff, dec, output } = compare(a, b);
  assert.equal(diff.stats.conflictCells, 1);
  assert.equal(diff.rows[0].displayId, '空 ID · 第 2 行');
  assert.throws(output, /未选/);
  dec.cellChoices[makeCellKey(diff.rows[0].id, 'Item')] = 'B';
  const merged = output().Sheets.Data;
  assert.equal(merged.A2?.v, undefined);
  assert.equal(merged.B2.v, 'note B');
  assert.equal(merged.B3.v, 'same');
  assert.equal(merged.A5.v, 1);
  const noNotes = book([['ID', 'Item'], [], [], [], [1, 'data']]);
  for (const [left, right] of [
    [a, noNotes],
    [noNotes, a],
  ]) {
    const check = compare(left, right);
    assert.throws(check.output, /未选/);
    check.dec.rowIncludes[check.diff.rows[0].id] = false;
    check.dec.rowIncludes[check.diff.rows[1].id] = true;
    const sheet = check.output().Sheets.Data;
    assert.equal(sheet.B2?.v, undefined);
    assert.equal(sheet.B3.v, 'same');
    assert.equal(sheet.A5.v, 1);
  }
  const csv = 'ID,名称\n001,苹果\n1,香蕉\n';
  for (const bom of ['', '\uFEFF']) {
    const s = parseExcelBuffer(new TextEncoder().encode(bom + csv).buffer, 'raw.csv').sheets.Sheet1;
    assert.deepEqual(s.orderedIds, ['001', '1']);
    assert.equal(s.rowById['001']['名称'], '苹果');
  }
}
{
  const a = book([
    ['ID', 'Price'],
    ['x', 10],
    ['y', 20],
  ]);
  const b = book([['编号'], ['x'], ['y']]);
  for (const [left, right] of [
    [a, b],
    [b, a],
  ]) {
    const { diff, dec, output } = compare(left, right);
    const context = diff.columns.filter((c) => c.source !== 'both');
    assert.equal(diff.rows.filter((row) => hasColumnContext(row, context)).length, 2);
    dec.columnIncludes.Price = true;
    assert.throws(output, /未选/);
    dec.idHeaderChoice = 'B';
    const ws = output().Sheets.Data;
    assert.equal(ws.A1.v, right.sheets.Data.headers[0]);
    assert.equal(ws.B3.v, 20);
  }
}
{
  const h = ['ID', 'X', 'X', 'X (2)', 'constructor', '__proto__', 'toString'];
  const a = book(
    [h, ['__proto__', 1, 2, 3, 4, 5, 6], ['constructor', 9, 8, 7, 6, 5, 4]],
    '__proto__'
  );
  const b = book([h, ['__proto__', 1, 9, 3, 4, 7, 6]], '__proto__');
  const { diff, dec, decisions, output } = compare(a, b);
  assert.equal(diff.stats.conflictCells, 2);
  assert.equal(dec.rowIncludes.constructor, undefined);
  dec.rowIncludes['constructor'] = true;
  decisions.bySheet['__proto__'] = chooseVisibleCells(dec, diff.rows, 'B', false);
  assert.deepEqual(XLSX.utils.sheet_to_json(output().Sheets['__proto__'], { header: 1 }), [
    h,
    ['__proto__', 1, 9, 3, 4, 7, 6],
    ['constructor', 9, 8, 7, 6, 5, 4],
  ]);
}
{
  const a = book([
    ['ID', 'Item', 'A'],
    ['1', 'left', 'X'],
    ['2', 'same', 'Y'],
    ['3', 'a', 'Z'],
  ]);
  const b = book([
    ['ID', 'Item', 'B'],
    ['1', 'right', 'Q'],
    ['2', 'same', 'R'],
    ['4', 'b', 'S'],
  ]);
  for (let mask = 0; mask < 32; mask++) {
    const round = (swap: boolean) => {
      const { dec, output } = swap ? compare(b, a) : compare(a, b);
      dec.cellChoices[makeCellKey('1', 'Item')] = Boolean(mask & 1) !== swap ? 'A' : 'B';
      dec.rowIncludes['3'] = Boolean(mask & 2);
      dec.rowIncludes['4'] = Boolean(mask & 4);
      dec.columnIncludes.A = Boolean(mask & 8);
      dec.columnIncludes.B = Boolean(mask & 16);
      const [headers, ...rows] = XLSX.utils.sheet_to_json<string[]>(output().Sheets.Data, {
        header: 1,
        defval: null,
      });
      return rows.map((row) => headers.map((h, i) => [h, row[i]]).sort()).sort();
    };
    assert.deepEqual(round(false), round(true));
  }
}
{
  const side = (name: string, value: string) => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['ID', 'Name', name],
        ['Shared', value, 1],
        [name, 'extra', 2],
      ]),
      'Data'
    );
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['ID'], [1]]), name);
    return parseExcelBuffer(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }), name + '.xlsx');
  };
  const diff = computeWorkbookDiff(side('Left', 'Alpha'), side('Right', 'Beta'));
  const review = createReviewIndex(diff);
  const decisions = createInitialWorkbookDecisions(diff);
  const initial = review(decisions);
  assert.equal(initial.totalDecisionItems, 7);
  assert.equal(initial.pendingCount, 7);
  assert.deepEqual(initial.tabSummaries.Data.pendingAdditions, { A: 2, B: 2 });
  assert.deepEqual(
    initial.targets().map((t) => t.kind),
    ['header', 'header', 'cell', 'row', 'row', 'sheet', 'sheet']
  );
  const [row] = diff.sheets.Data.diff.rows;
  for (const term of ['shared', 'alpha', 'beta']) assert.ok(matchesSearch(row, term));
  assert.equal(matchesSearch(row, 'alphabeta'), false);
  const original = decisions.bySheet.Data;
  decisions.bySheet.Data = {
    ...chooseVisibleCells(original, [row], 'B', false),
    rowIncludes: { Left: true, Right: false },
    columnIncludes: { Left: false, Right: true },
  };
  const partial = review(decisions);
  assert.equal(partial.tabSummaries.Data.outputRows, 2);
  assert.deepEqual(partial.tabSummaries.Data.pendingAdditions, { A: 0, B: 0 });
  assert.equal(partial.completedSheetCount, 1);
  assert.deepEqual(
    partial.targets().map((t) => t.sheetName),
    ['Left', 'Right']
  );
  decisions.sheetDecisions.Left = 'include';
  decisions.sheetDecisions.Right = 'exclude';
  const done = review(decisions);
  assert.equal(done.completedSheetCount, 3);
  assert.equal(done.includedSheetCount, 2);
  assert.equal(done.totalResolvedItems, 7);
  assert.equal(done.pendingCount, 0);
  decisions.bySheet.Data = original;
  assert.equal(review(decisions).pendingCount, 5);
  assert.deepEqual(review(decisions).tabSummaries.Data.pendingAdditions, { A: 2, B: 2 });
  assert.equal(done.targets().length, 0);
}
{
  const commented = (value: string, valueNote: string, plainNote: string, idNote: string) => {
    const ws = XLSX.utils.aoa_to_sheet([
      ['ID', 'Value', 'NoteOnly'],
      ['1', value, 'same'],
    ]);
    ws.A2.c = [{ a: 'Tester', t: idNote }];
    ws.B2.c = [{ a: 'Tester', t: valueNote }];
    ws.C2.c = [{ a: 'Tester', t: plainNote }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Data');
    return parseExcelBuffer(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }), 'comments.xlsx');
  };
  const { wbDiff, diff, dec, decisions, output } = compare(
    commented('A', 'value comment A', 'plain comment A', 'id comment A'),
    commented('B', 'value comment B', 'plain comment B', 'id comment B')
  );
  const idKey = diff.columns[0].key;
  assert.equal(diff.stats.conflictCells, 3);
  assert.deepEqual(diff.rows[0].diffColKeys, ['Value']);
  assert.deepEqual(diff.rows[0].commentDiffColKeys, ['Value', 'NoteOnly', idKey]);
  assert.equal(diff.rows[0].cells.Value.isContentDifferent, true);
  assert.equal(diff.rows[0].cells.NoteOnly.isContentDifferent, false);
  assert.equal(diff.rows[0].cells.NoteOnly.commentDiff?.isDifferent, true);
  assert.equal(diff.rows[0].cells[idKey].commentDiff?.isDifferent, true);
  for (const term of ['value comment', 'plain comment', 'id comment'])
    assert.ok(matchesSearch(diff.rows[0], term));

  const review = createReviewIndex(wbDiff);
  assert.equal(review(decisions).totalDecisionItems, 4);
  assert.equal(new Set(review(decisions).targets().map((target) => target.domTargetId)).size, 4);
  assert.throws(output, /未选/);
  dec.cellChoices[makeCellKey('1', 'Value')] = 'B';
  assert.throws(output, /未选/);
  dec.cellCommentChoices[makeCellKey('1', 'Value')] = 'A';
  assert.throws(output, /未选/);
  dec.cellCommentChoices[makeCellKey('1', 'NoteOnly')] = 'B';
  assert.throws(output, /未选/);
  dec.cellCommentChoices[makeCellKey('1', idKey)] = 'A';
  decisions.bySheet.Data = { ...dec };
  assert.equal(review(decisions).pendingCount, 0);
  const ws = output().Sheets.Data;
  assert.equal(ws.B2.v, 'B');
  assert.equal(ws.B2.c[0].t, 'value comment A');
  assert.equal(ws.C2.v, 'same');
  assert.equal(ws.C2.c[0].t, 'plain comment B');
  assert.equal(ws.A2.c[0].t, 'id comment A');
}
{
  // Config table with Row 2 field IDs: renaming Row 1 display header keeps it as one shared column.
  const a = book([
    ['枪支id', '名称', '射击声音强度', '星级'],
    ['id', 'name', 'shoot_sound_intensity', '~备注'],
    ['uint', 'string', 'uint', null],
    [1001, 'AK', 50, ''],
    [1002, 'M4', 60, null],
  ]);
  const b = book([
    ['枪支id', '名称', '攻击声音强度', '星级', '射击声音强度'],
    ['id', 'name', 'shoot_sound_intensity', '~备注', 'extra_sound'],
    ['uint', 'string', 'uint', null, 'uint'],
    [1001, 'AK', 80, null, 99],
    [1002, 'M4', 60, '', 88],
  ]);
  const { wbDiff, diff, dec, decisions, output } = compare(a, b);
  assert.equal(diff.stats.onlyACols, 0);
  assert.equal(diff.stats.addedBCols, 1);
  assert.equal(diff.stats.headerNameDiffs, 1);
  assert.equal(diff.stats.conflictCells, 1); // only 1001 shoot_sound_intensity (50 vs 80); "" vs null is equal
  const renamed = diff.columns.find((c) => c.headerNameDiff);
  assert.ok(renamed);
  assert.equal(renamed.source, 'both');
  assert.deepEqual(renamed.headerNameDiff, { A: '射击声音强度', B: '攻击声音强度' });
  const addedCol = diff.columns.find((c) => c.source === 'only-b');
  assert.ok(addedCol);
  assert.notEqual(addedCol.key, renamed.key); // reused old header name does not collide

  const review = createReviewIndex(wbDiff);
  assert.equal(review(decisions).totalDecisionItems, 3); // headerNameDiff + addedCol + 1 conflict cell
  assert.throws(output, /未选/);
  dec.headerNameChoices[renamed.key] = 'B';
  dec.columnIncludes[addedCol.key] = true;
  dec.cellChoices[makeCellKey('1001', renamed.key)] = 'B';
  decisions.bySheet.Data = { ...dec };
  assert.equal(review(decisions).pendingCount, 0);
  const ws = output().Sheets.Data;
  assert.equal(ws.C1.v, '攻击声音强度');
  assert.equal(ws.C4.v, 80);
  assert.equal(ws.D4?.v, undefined);
  assert.equal(ws.E1.v, '射击声音强度');
  assert.equal(ws.E4.v, 99);
}
{
  // Ordinary English table must NOT be mistaken for a schema-ID row.
  const a = book([
    ['Name', 'Role', 'Dept', 'Status'],
    ['Alice', 'Engineer', 'Core', 'Active'],
  ]);
  const b = book([
    ['Name', 'Role', 'Team', 'Status'],
    ['Alice', 'Engineer', 'Core', 'Active'],
  ]);
  const { diff } = compare(a, b);
  assert.equal(diff.stats.headerNameDiffs, 0);
  assert.equal(diff.stats.onlyACols, 1);
  assert.equal(diff.stats.addedBCols, 1);
}
{
  // SVN blame resolver: gallop + binary search up to 100 commits, header rename tracking, local uncommitted edits.
  const makeBuf = (rows: unknown[][], headerComment?: string) => {
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(rows);
    if (headerComment) ws.C1.c = [{ a: 'Torge', t: headerComment }];
    XLSX.utils.book_append_sheet(wb, ws, 'Data');
    return XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
  };

  // Build 100 committed revisions (r100 down to r1) + uncommitted local working copy
  const revisions = Array.from({ length: SVN_HISTORY_LIMIT }, (_, idx) => {
    const rev = 100 - idx;
    return {
      revision: rev,
      author: rev % 2 === 0 ? 'alice' : 'bob',
      date: `2026-12-01T10:00:00Z`,
      message: `commit r${rev}`,
    };
  });

  const bufForRev = (rev: number | 'BASE') => {
    const r = rev === 'BASE' ? 100 : rev;
    const headerC = r >= 70 ? '攻击声音强度' : '射击声音强度';
    const v1001 = r >= 98 ? 88 : 50; // changed at r98
    const v1002 = r >= 42 ? 200 : 100; // changed at r42
    const v1003 = 999; // unchanged across all 100 commits
    const v1004 = 10; // locally modified in working copy to 20
    const note = r >= 95 ? '新批注' : '旧批注';
    return makeBuf(
      [
        ['枪支id', '名称', headerC],
        ['id', 'name', 'shoot_sound_intensity'],
        [1001, 'AK', v1001],
        [1002, 'M4', v1002],
        [1003, 'MP5', v1003],
        [1004, 'AWP', v1004],
      ],
      note
    );
  };

  const wcBuf = makeBuf(
    [
      ['枪支id', '名称', '攻击声音强度'],
      ['id', 'name', 'shoot_sound_intensity'],
      [1001, 'AK', 88],
      [1002, 'M4', 200],
      [1003, 'MP5', 999],
      [1004, 'AWP', 20], // uncommitted edit!
    ],
    '新批注'
  );
  const wcWb = parseExcelBuffer(wcBuf, 'weapon.xlsx');
  let fetchCount = 0;
  const resolver = createSvnBlameResolver(
    {
      available: true,
      filePath: 'C:\\wc\\weapon.xlsx',
      baseRevision: 100,
      lastChangedRevision: 100,
      locallyModified: true,
      limit: SVN_HISTORY_LIMIT,
      revisions,
    },
    wcWb,
    async (rev) => {
      fetchCount++;
      return { ok: true, buffer: bufForRev(rev) };
    }
  );

  // Local uncommitted cell detected immediately against BASE
  const res1004 = await resolver.resolve({
    kind: 'cell',
    sheetName: 'Data',
    rowId: '1004',
    colKey: '攻击声音强度',
    sourceColKey: '攻击声音强度',
    schemaRowId: 'id',
    schemaFieldId: 'shoot_sound_intensity',
  });
  assert.equal(res1004.status, 'uncommitted');
  if (res1004.status === 'uncommitted') assert.equal(res1004.baseCommit?.revision, 100);

  // Recent committed cell (r98) found via gallop + binary search
  const res1001 = await resolver.resolve({
    kind: 'cell',
    sheetName: 'Data',
    rowId: '1001',
    colKey: '攻击声音强度',
    sourceColKey: '攻击声音强度',
    schemaRowId: 'id',
    schemaFieldId: 'shoot_sound_intensity',
  });
  assert.equal(res1001.status, 'found');
  if (res1001.status === 'found') assert.equal(res1001.commit.revision, 98);

  // Older cell (r42) traced across header rename (r70) via Row-2 schemaFieldId!
  const res1002 = await resolver.resolve({
    kind: 'cell',
    sheetName: 'Data',
    rowId: '1002',
    colKey: '攻击声音强度',
    sourceColKey: '攻击声音强度',
    schemaRowId: 'id',
    schemaFieldId: 'shoot_sound_intensity',
  });
  assert.equal(res1002.status, 'found');
  if (res1002.status === 'found') assert.equal(res1002.commit.revision, 42);

  // Header rename commit (r70) traced via schemaFieldId!
  const resHeader = await resolver.resolve({
    kind: 'header-name',
    sheetName: 'Data',
    colKey: '攻击声音强度',
    sourceColKey: '攻击声音强度',
    isIdCol: false,
    schemaRowId: 'id',
    schemaFieldId: 'shoot_sound_intensity',
  });
  assert.equal(resHeader.status, 'found');
  if (resHeader.status === 'found') assert.equal(resHeader.commit.revision, 70);

  // Header comment commit (r95)
  const resComment = await resolver.resolve({
    kind: 'header-comment',
    sheetName: 'Data',
    colKey: '攻击声音强度',
    sourceColKey: '攻击声音强度',
    isIdCol: false,
    schemaRowId: 'id',
    schemaFieldId: 'shoot_sound_intensity',
  });
  assert.equal(resComment.status, 'found');
  if (resComment.status === 'found') assert.equal(resComment.commit.revision, 95);

  // Unchanged across all 100 commits -> older-than-limit
  const res1003 = await resolver.resolve({
    kind: 'cell',
    sheetName: 'Data',
    rowId: '1003',
    colKey: '攻击声音强度',
    sourceColKey: '攻击声音强度',
    schemaRowId: 'id',
    schemaFieldId: 'shoot_sound_intensity',
  });
  assert.equal(res1003.status, 'older-than-limit');
  if (res1003.status === 'older-than-limit') {
    assert.equal(res1003.limit, 100);
    assert.equal(res1003.oldestChecked.revision, 1);
  }
  // Verify caching & binary search efficiency: far fewer than 100 fetches across all 6 queries!
  assert.ok(fetchCount < 25, `Expected <25 revision fetches, got ${fetchCount}`);

  // Blame for added row, added column, added sheet, and uncommitted new row
  const makeMultiBuf = (rev: number | 'BASE') => {
    const r = rev === 'BASE' ? 10 : rev;
    const wb = XLSX.utils.book_new();
    const header = r >= 6 ? ['枪支id', '名称', '新增列'] : ['枪支id', '名称'];
    const field = r >= 6 ? ['id', 'name', 'extra_col'] : ['id', 'name'];
    const rows: unknown[][] = [header, field, r >= 6 ? [1001, 'AK', 1] : [1001, 'AK']];
    if (r >= 8) rows.push(r >= 6 ? [1002, 'M4', 2] : [1002, 'M4']); // row 1002 added at r8
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), 'Main');
    if (r >= 9) {
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['ID', 'Val'], ['1', 'X']]), 'NewSheet');
    }
    return XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
  };
  const wcAddedWb = (() => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet([
        ['枪支id', '名称', '新增列'],
        ['id', 'name', 'extra_col'],
        [1001, 'AK', 1],
        [1002, 'M4', 99], // edited later, still added at r8!
        [1003, 'MP5', 3], // locally added uncommitted row!
      ]),
      'Main'
    );
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['ID', 'Val'], ['1', 'X']]), 'NewSheet');
    return parseExcelBuffer(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }), 'add.xlsx');
  })();
  const revs10 = Array.from({ length: 10 }, (_, idx) => ({
    revision: 10 - idx,
    author: 'dev',
    date: '2026-12-16T10:00:00Z',
    message: `r${10 - idx}`,
  }));
  const addResolver = createSvnBlameResolver(
    {
      available: true,
      filePath: 'C:\\wc\\add.xlsx',
      baseRevision: 10,
      lastChangedRevision: 10,
      locallyModified: true,
      limit: SVN_HISTORY_LIMIT,
      revisions: revs10,
    },
    wcAddedWb,
    async (rev) => ({ ok: true, buffer: makeMultiBuf(rev) })
  );

  const rRowAdded = await addResolver.resolve({ kind: 'row', sheetName: 'Main', rowId: '1002' });
  assert.equal(rRowAdded.status, 'found');
  if (rRowAdded.status === 'found') assert.equal(rRowAdded.commit.revision, 8);

  const rRowLocal = await addResolver.resolve({ kind: 'row', sheetName: 'Main', rowId: '1003' });
  assert.equal(rRowLocal.status, 'uncommitted');

  const rColAdded = await addResolver.resolve({
    kind: 'column',
    sheetName: 'Main',
    colKey: '新增列',
    sourceColKey: '新增列',
    isIdCol: false,
    schemaRowId: 'id',
    schemaFieldId: 'extra_col',
  });
  assert.equal(rColAdded.status, 'found');
  if (rColAdded.status === 'found') assert.equal(rColAdded.commit.revision, 6);

  const rSheetAdded = await addResolver.resolve({ kind: 'sheet', sheetName: 'NewSheet' });
  assert.equal(rSheetAdded.status, 'found');
  if (rSheetAdded.status === 'found') assert.equal(rSheetAdded.commit.revision, 9);
}
{
  // Export preserves original comment rich-text font/size and VML box color/size/anchor (no SheetJS green gradient).
  const makeStyledCommentBook = (val: string, widthPt: number, heightPt: number, extraLeadingRow = false) => {
    const rows = extraLeadingRow
      ? [
          ['ID', 'Name'],
          ['0', 'Pre'],
          ['1', val],
        ]
      : [
          ['ID', 'Name'],
          ['1', val],
        ];
    const ws = XLSX.utils.aoa_to_sheet(rows);
    const cellRef = extraLeadingRow ? 'B3' : 'B2';
    const rIdx = extraLeadingRow ? 2 : 1;
    ws[cellRef].c = [{ a: 'Torge', t: '9pt 宋体长批注\n第二行' }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Data');
    const raw = new Uint8Array(XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }));
    const z = unzipSync(raw);
    z['xl/comments1.xml'] = strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Torge</author></authors>` +
        `<commentList><comment ref="${cellRef}" authorId="0"><text>` +
        `<r><rPr><sz val="9"/><color rgb="FF000000"/><rFont val="宋体"/><charset val="134"/></rPr><t xml:space="preserve">9pt 宋体长批注\n第二行</t></r>` +
        `</text></comment></commentList></comments>`
    );
    z['xl/drawings/vmlDrawing1.vml'] = strToU8(
      `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">` +
        `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>` +
        `<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>` +
        `<v:shape id="_x0000_s1025" type="#_x0000_t202" style='position:absolute;margin-left:80pt;margin-top:5pt;width:${widthPt}pt;height:${heightPt}pt;z-index:1;visibility:hidden' fillcolor="infoBackground [80]" strokecolor="none [81]">` +
        `<v:fill color2="infoBackground [80]"/><v:textbox><div style='text-align:left'></div></v:textbox>` +
        `<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>2, 15, ${rIdx}, 2, 5, 40, ${rIdx + 12}, 10</x:Anchor><x:Row>${rIdx}</x:Row><x:Column>1</x:Column></x:ClientData>` +
        `</v:shape></xml>`
    );
    const patched = zipSync(z, { level: 3 });
    return parseExcelBuffer(
      patched.buffer.slice(patched.byteOffset, patched.byteOffset + patched.byteLength),
      'styled-comment.xlsx'
    );
  };

  // A has an extra leading row 0 -> row 1 moves from r=1 in B to r=2 in output; verify anchor shifts & size stays intact!
  const wbA = makeStyledCommentBook('old', 240, 320, true);
  const wbB = makeStyledCommentBook('new', 260, 340, false);
  const wbDiff = computeWorkbookDiff(wbA, wbB);
  const decisions = createInitialWorkbookDecisions(wbDiff);
  decisions.bySheet.Data.rowIncludes['0'] = true;
  decisions.bySheet.Data.cellChoices[makeCellKey('1', 'Name')] = 'B';
  const outBytes = buildMergedWorkbookBytesMulti({ wbDiff, decisions, includeChangeLogSheet: false });
  const outFiles = unzipSync(outBytes);
  const cmtXml = strFromU8(outFiles['xl/comments1.xml']);
  const vmlXml = strFromU8(outFiles['xl/drawings/vmlDrawing1.vml']);
  assert.ok(cmtXml.includes('<sz val="9"/>'));
  assert.ok(cmtXml.includes('<rFont val="宋体"/>'));
  assert.ok(!vmlXml.includes('#ECFAD4') && !vmlXml.includes('#BEFF82') && !vmlXml.includes('type="gradient"'));
  assert.ok(vmlXml.includes('fillcolor="infoBackground [80]"'));
  assert.ok(vmlXml.includes('width:260pt') && vmlXml.includes('height:340pt'));
  // Row shifted +1 (rIdx 1 -> 2), so anchor r1/r2 shift 1..13 -> 2..14 preserving 12-row height!
  assert.ok(vmlXml.includes('<x:Row>2</x:Row>'));
  assert.ok(vmlXml.includes('<x:Anchor>2, 15, 2, 2, 5, 40, 14, 10</x:Anchor>'));
}
{
  // Export preserves workbook theme, default font (fonts[0]), indexedColors, col widths/styles, row heights, and freeze panes.
  const makeRichWorkbook = (val: string) => {
    const ws = XLSX.utils.aoa_to_sheet([
      ['ID', 'Name'],
      ['1', val],
    ]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Data');
    const raw = new Uint8Array(XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }));
    const z = unzipSync(raw);
    z['xl/theme/theme1.xml'] = strToU8(
      strFromU8(z['xl/theme/theme1.xml']).replace('Office', 'CustomGameTheme')
    );
    z['xl/styles.xml'] = strToU8(
      strFromU8(z['xl/styles.xml'])
        .replace(
          /<font>[\s\S]*?<\/font>/,
          '<font><sz val="11"/><color rgb="FF000000"/><name val="等线"/><charset val="134"/></font>'
        )
        .replace(
          '</styleSheet>',
          '<colors><indexedColors><rgbColor rgb="00112233"/></indexedColors></colors></styleSheet>'
        )
    );
    z['xl/worksheets/sheet1.xml'] = strToU8(
      strFromU8(z['xl/worksheets/sheet1.xml'])
        .replace(
          '<sheetViews><sheetView workbookViewId="0"/></sheetViews>',
          '<sheetViews><sheetView zoomScale="85" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>'
        )
        .replace(
          '<sheetData>',
          '<cols><col min="1" max="1" width="18.5" customWidth="1"/><col min="2" max="2" width="32.25" customWidth="1"/></cols><sheetData>'
        )
        .replace('<row r="1">', '<row r="1" ht="24" customHeight="1">')
    );
    const patched = zipSync(z, { level: 3 });
    return parseExcelBuffer(
      patched.buffer.slice(patched.byteOffset, patched.byteOffset + patched.byteLength),
      'styled.xlsx'
    );
  };
  const wbA = makeRichWorkbook('A');
  const wbB = makeRichWorkbook('B');
  const wbDiff = computeWorkbookDiff(wbA, wbB);
  const decisions = createInitialWorkbookDecisions(wbDiff);
  decisions.bySheet.Data.cellChoices[makeCellKey('1', 'Name')] = 'B';
  const outBytes = buildMergedWorkbookBytesMulti({ wbDiff, decisions, includeChangeLogSheet: false });
  const outFiles = unzipSync(outBytes);
  assert.ok(strFromU8(outFiles['xl/theme/theme1.xml']).includes('CustomGameTheme'));
  const st = strFromU8(outFiles['xl/styles.xml']);
  assert.ok(!st.includes('<name val="Calibri"/>'));
  assert.ok(st.includes('<name val="等线"/>'));
  assert.ok(st.includes('<rgbColor rgb="00112233"/>'));
  const sh = strFromU8(outFiles['xl/worksheets/sheet1.xml']);
  assert.ok(sh.includes('state="frozen"') && sh.includes('zoomScale="85"'));
  assert.ok(sh.includes('defaultRowHeight="15"'));
  assert.ok(sh.includes('width="18.5"') && sh.includes('width="32.25"'));
  assert.ok(sh.includes('ht="24"') && sh.includes('customHeight="1"'));
}
console.log('Regression tests, review navigation, search, cell comments, full OOXML style preservation, SVN blame and 32 mirrored A/B exports passed.');
