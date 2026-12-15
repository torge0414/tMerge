import assert from 'node:assert/strict';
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
}
console.log('Regression tests, review navigation, search, cell comments, SVN blame and 32 mirrored A/B exports passed.');
