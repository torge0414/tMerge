import assert from 'node:assert/strict';
import * as XLSX from 'xlsx';
import {
  buildMergedWorkbookBytesMulti,
  computeWorkbookDiff,
  createInitialWorkbookDecisions,
  makeCellKey,
  parseExcelBuffer,
} from '../src/lib/excelEngine.ts';

function toWorkbookBuffer(
  sheets: Record<string, { aoa: unknown[][]; headerComments?: Record<number, string> }>
): ArrayBuffer {
  const wb = XLSX.utils.book_new();
  for (const [name, spec] of Object.entries(sheets)) {
    const ws = XLSX.utils.aoa_to_sheet(spec.aoa);
    if (spec.headerComments) {
      for (const [colIdxStr, comment] of Object.entries(spec.headerComments)) {
        const colIdx = Number(colIdxStr);
        const addr = XLSX.utils.encode_cell({ r: 0, c: colIdx });
        if (ws[addr]) {
          ws[addr].c = [{ a: 'Tester', t: comment }];
        }
      }
    }
    XLSX.utils.book_append_sheet(wb, ws, name);
  }
  return XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
}

const bufA = toWorkbookBuffer({
  花名册: {
    aoa: [
      ['ID', '姓名', '部门', '薪资', 'A独有列'],
      ['001', '张三', '研发部', 20000, 'A1'],
      ['002', '李四', '产品部', 18000, 'A2'],
      ['003', '王五', '设计部', 19000, 'A3'],
    ],
    headerComments: {
      0: '员工唯一编号',
      3: '税前月薪（元）',
      4: '仅A表批注',
    },
  },
  预算: {
    aoa: [
      ['编码', '预算'],
      ['D1', 100],
      ['D2', 200],
    ],
  },
  说明: {
    aoa: [
      ['条款', '内容'],
      ['R1', '保持一致'],
    ],
    headerComments: {
      1: '老批注',
    },
  },
  空新增列页: {
    aoa: [
      ['ID', '名称'],
      ['K1', '甲'],
    ],
  },
  旧页签: {
    aoa: [
      ['ID', '值'],
      ['OLD1', 'A独有'],
    ],
  },
});

const bufB = toWorkbookBuffer({
  花名册: {
    aoa: [
      ['ID', '姓名', '部门', '薪资', '绩效', '临时列'],
      ['001', '张三', '架构部', 25000, 'A', 'X1'],
      ['002', '李四', '产品部', 18000, 'B', 'X2'],
      ['004', '赵六', 'AI部', 30000, 'S', 'X3'],
    ],
    headerComments: {
      0: '员工唯一编号',
      3: '税前月薪（含补贴）',
      4: '年度考核等级',
    },
  },
  预算: {
    aoa: [
      ['编码', '预算'],
      ['D1', 150],
      ['D2', 200],
      ['D3', 300],
      ['D4', 400],
    ],
  },
  说明: {
    aoa: [
      ['条款', '内容'],
      ['R1', '保持一致'],
    ],
    headerComments: {
      1: '新批注：已更新说明',
    },
  },
  空新增列页: {
    aoa: [
      ['ID', '名称', '预留空列'],
      ['K1', '甲', null],
    ],
  },
  新页签: {
    aoa: [
      ['ID', '值'],
      ['NEW1', 'B新增'],
    ],
  },
});

const wbA = parseExcelBuffer(bufA, 'A.xlsx');
const wbB = parseExcelBuffer(bufB, 'B.xlsx');
const wbDiff = computeWorkbookDiff(wbA, wbB);

assert.deepEqual(wbDiff.sheetNames, ['花名册', '预算', '说明', '空新增列页', '旧页签', '新页签']);
assert.equal(wbDiff.sheets['花名册'].presence, 'both');
assert.equal(wbDiff.sheets['花名册'].diff.stats.onlyACols, 1); // A独有列
assert.equal(wbDiff.sheets['花名册'].diff.stats.addedBCols, 2); // 绩效, 临时列
assert.equal(wbDiff.sheets['花名册'].diff.stats.headerCommentDiffs, 1); // 薪资
// Exclusive columns (only-a / only-b) should NOT produce per-cell conflicts on common rows
assert.equal(wbDiff.sheets['花名册'].diff.stats.conflictCells, 2); // 001::部门, 001::薪资

// Sheet with ONLY a header comment diff must be flagged as changed!
assert.equal(wbDiff.sheets['说明'].hasChanges, true);
assert.equal(wbDiff.sheets['说明'].diff.stats.headerCommentDiffs, 1);

// Sheet with ONLY an all-empty added column must be flagged as changed!
assert.equal(wbDiff.sheets['空新增列页'].hasChanges, true);
assert.equal(wbDiff.sheets['空新增列页'].diff.stats.addedBCols, 1);

const decisions = createInitialWorkbookDecisions(wbDiff);
// Symmetric A/B: ALL exclusive sheets, rows, and columns (both A and B) start undecided (pending / undefined)
assert.equal(decisions.sheetDecisions['新页签'], 'pending');
assert.equal(decisions.sheetDecisions['旧页签'], 'pending');
assert.equal(decisions.bySheet['花名册'].rowIncludes['004'], undefined);
assert.equal(decisions.bySheet['花名册'].rowIncludes['003'], undefined);
assert.equal(decisions.bySheet['花名册'].columnIncludes['A独有列'], undefined);
assert.equal(decisions.bySheet['花名册'].columnIncludes['绩效'], undefined);
assert.equal(decisions.bySheet['花名册'].columnIncludes['临时列'], undefined);
assert.equal(decisions.bySheet['预算'].rowIncludes['D3'], undefined);
assert.equal(decisions.bySheet['预算'].rowIncludes['D4'], undefined);

// Sheet 1 decisions: resolve cells, header comment, keep A独有列 & 绩效, ignore 临时列, keep 004, ignore 003
decisions.bySheet['花名册'].cellChoices[makeCellKey('001', '部门')] = 'A';
decisions.bySheet['花名册'].cellChoices[makeCellKey('001', '薪资')] = 'B';
decisions.bySheet['花名册'].headerCommentChoices['薪资'] = 'B';
decisions.bySheet['花名册'].columnIncludes['A独有列'] = true;
decisions.bySheet['花名册'].columnIncludes['绩效'] = true;
decisions.bySheet['花名册'].columnIncludes['临时列'] = false;
decisions.bySheet['花名册'].rowIncludes['003'] = false;
decisions.bySheet['花名册'].rowIncludes['004'] = true;

// Sheet 2 decisions: keep D3 explicitly, first verify that leaving D4 undecided blocks export
decisions.bySheet['预算'].cellChoices[makeCellKey('D1', '预算')] = 'B';
decisions.bySheet['预算'].rowIncludes['D3'] = true;

// Sheet 3 decisions: choose B's header comment
decisions.bySheet['说明'].headerCommentChoices['内容'] = 'B';

// Sheet 4: leave 预留空列 pending to test validation.

// Exclude 旧页签, explicitly confirm adding 新页签
decisions.sheetDecisions['旧页签'] = 'exclude';
decisions.sheetDecisions['新页签'] = 'include';

const exportNow = () =>
  buildMergedWorkbookBytesMulti({ wbDiff, decisions, includeChangeLogSheet: false });
assert.throws(exportNow, /预算.*未选/);
decisions.bySheet['预算'].rowIncludes.D4 = false;
assert.throws(exportNow, /空新增列页.*未选/);
decisions.bySheet['空新增列页'].columnIncludes['预留空列'] = false;
const exportedBytes = buildMergedWorkbookBytesMulti({
  wbDiff,
  decisions,
  includeChangeLogSheet: true,
});

const reParsed = parseExcelBuffer(exportedBytes.buffer as ArrayBuffer, 'merged.xlsx');
assert.deepEqual(reParsed.sheetNames, [
  '花名册',
  '预算',
  '说明',
  '空新增列页',
  '新页签',
  '合并变更日志',
]);

// Verify Sheet 1 merged values, columns, AND header comments!
const mergedStaff = reParsed.sheets['花名册'];
assert.deepEqual(mergedStaff.headers, ['ID', '姓名', '部门', '薪资', 'A独有列', '绩效']); // 临时列 excluded!
assert.deepEqual(mergedStaff.orderedIds, ['001', '002', '004']);
assert.equal(mergedStaff.rowById['001']['部门'], '研发部');
assert.equal(mergedStaff.rowById['001']['薪资'], 25000);
assert.equal(mergedStaff.rowById['001']['A独有列'], 'A1');
assert.equal(mergedStaff.rowById['001']['绩效'], 'A');
assert.equal(mergedStaff.rowById['002']['绩效'], 'B');
assert.equal(mergedStaff.rowById['004']['绩效'], 'S');
assert.equal(mergedStaff.headerComments[mergedStaff.keys[0]], '员工唯一编号');
assert.equal(mergedStaff.headerComments['薪资'], '税前月薪（含补贴）');
assert.equal(mergedStaff.headerComments['A独有列'], '仅A表批注');
assert.equal(mergedStaff.headerComments['绩效'], '年度考核等级');

// Verify Sheet 2: D3 kept, D4 explicitly excluded
const mergedBudget = reParsed.sheets['预算'];
assert.deepEqual(mergedBudget.orderedIds, ['D1', 'D2', 'D3']);
assert.equal(mergedBudget.rowById['D1']['预算'], 150);

// Verify Sheet 3: chosen B header comment persisted
assert.equal(reParsed.sheets['说明'].headerComments['内容'], '新批注：已更新说明');

// Verify Sheet 4: ignored empty column is absent
assert.deepEqual(reParsed.sheets['空新增列页'].headers, ['ID', '名称']);

console.log('ALL MULTI-SHEET + ADDED-COL + HEADER-COMMENT + PENDING-ADDITION TESTS PASSED!');
