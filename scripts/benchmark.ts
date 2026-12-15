// npm run benchmark [-- example.xlsx]  (the optional workbook is compared to itself)
import { readFileSync } from 'node:fs';
import { basename } from 'node:path';
import assert from 'node:assert/strict';
import {
  buildMergedWorkbookBytesMulti,
  chooseVisibleCells,
  computeWorkbookDiff,
  createInitialWorkbookDecisions,
  parseExcelBuffer,
} from '../src/lib/excelEngine.ts';

function sample(side: string) {
  const columns = Array.from({ length: 19 }, (_, i) => 'Field' + i);
  const lines = [['ID', ...columns].join(',')];
  for (let r = 0; r < 5000; r++) {
    const values = Array.from({ length: 18 }, (_, i) => 'value' + r + '_' + i);
    lines.push(['id' + r, side + r, ...values].join(','));
  }
  return new TextEncoder().encode(lines.join('\n')).buffer;
}

function benchmark(name: string, left: ArrayBuffer, right: ArrayBuffer, expectedDiffs: number) {
  function run() {
    globalThis.gc?.();
    const start = performance.now();
    const a = parseExcelBuffer(left, name);
    const b = parseExcelBuffer(right, name);
    const parsed = performance.now();
    const wbDiff = computeWorkbookDiff(a, b);
    const decisions = createInitialWorkbookDecisions(wbDiff);
    for (const sheet of wbDiff.sheetNames) {
      decisions.bySheet[sheet] = chooseVisibleCells(
        decisions.bySheet[sheet],
        wbDiff.sheets[sheet].diff.rows,
        'B',
        false
      );
    }
    const compared = performance.now();
    const bytes = buildMergedWorkbookBytesMulti({
      wbDiff,
      decisions,
      includeChangeLogSheet: false,
    });
    const end = performance.now();
    assert.equal(wbDiff.stats.totalConflictCells, expectedDiffs);
    assert.ok(bytes.byteLength);
    return [parsed - start, compared - parsed, end - compared];
  }
  run(); // Warm up the parser and writer before measuring.
  const samples = Array.from({ length: 5 }, run);
  const medians = samples[0].map((_, i) =>
    samples
      .map((row) => row[i])
      .sort((a, b) => a - b)[2]
      .toFixed(1)
  );
  console.log(
    name,
    'median (ms) | parse both | compare and decide | export |',
    medians.join(' | ')
  );
}

const path = process.argv[2];
if (path) {
  const bytes = new Uint8Array(readFileSync(path)).buffer;
  benchmark(basename(path), bytes, bytes, 0);
}
benchmark('5000x20.csv', sample('A'), sample('B'), 5000);
