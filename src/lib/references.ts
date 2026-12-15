import * as XLSX from 'xlsx';

export interface Coordinates {
  name: string;
  rows: Map<number, number>;
  cols: Map<number, number>;
}

// A1 references are resolved in the chosen source sheet, including absolute ones.
// Consume quoted strings first so text such as "B2" never gets rewritten.
const token =
  /"(?:[^"]|"")*"|(?<![\p{L}\p{N}_.])(?:(?:'((?:[^']|'')+)'|([\p{L}\p{N}_.]+))!)?(\$?[A-Z]{1,3}\$?[1-9]\d*(?::\$?[A-Z]{1,3}\$?[1-9]\d*)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)(?![\p{L}\p{N}_.]|\s*\()|[\[\]]/giu;

function project(map: Map<number, number>, start: number, end: number, ref: string) {
  if (start === end) {
    const at = map.get(start);
    if (at === undefined) throw new Error('引用 ' + ref + ' 的行或列未保留。');
    return [at, at];
  }
  let min = Infinity,
    max = -1,
    count = 0;
  for (const [from, to] of map) {
    if (from < Math.min(start, end) || from > Math.max(start, end)) continue;
    min = Math.min(min, to);
    max = Math.max(max, to);
    count++;
  }
  if (!count || max - min + 1 !== count) {
    throw new Error('引用区域 ' + ref + ' 已被移除或不再连续。');
  }
  return start < end ? [min, max] : [max, min];
}

export function remapFormula(
  formula: string,
  sheetName: string,
  sheets: Map<string, Coordinates>,
  definedNames?: Set<string>
) {
  const code = formula.replace(/"(?:[^"]|"")*"/g, '');
  if (
    /\b(?:INDIRECT|OFFSET)\s*\(/i.test(code) ||
    /(?:'[^']+'|[\p{L}\p{N}_.]+):(?:'[^']+'|[\p{L}\p{N}_.]+)!/u.test(code)
  ) {
    throw new Error('动态引用或跨页区域需要先在源文件中改为普通引用。');
  }
  if (definedNames?.size) {
    for (const [word] of code.matchAll(/[\p{L}_\\][\p{L}\p{N}_.\\]*/gu)) {
      if (definedNames.has(word.toLowerCase()))
        throw new Error('请先将名称「' + word + '」替换为单元格引用。');
    }
  }
  return formula.replace(token, (ref, quoted, plain, range: string) => {
    if (ref.startsWith('"')) return ref;
    if (!range) throw new Error('暂不支持外部工作簿或结构化引用。');
    const sheet = quoted?.replace(/''/g, "'") ?? plain ?? sheetName;
    const dest = sheets.get(sheet.toLowerCase());
    if (!dest) throw new Error('找不到引用的页签「' + sheet + '」。');
    const prefix = quoted || plain ? "'" + dest.name.replace(/'/g, "''") + "'!" : '';
    const parts = range
      .toUpperCase()
      .split(':')
      .map((s) => /^(\$?)([A-Z]+)?(\$?)(\d+)?$/.exec(s)!);
    const a = parts[0],
      b = parts[1] ?? a;
    const cols =
      a[2] && project(dest.cols, XLSX.utils.decode_col(a[2]), XLSX.utils.decode_col(b[2]), ref);
    const rows = a[4] && project(dest.rows, Number(a[4]) - 1, Number(b[4]) - 1, ref);
    return (
      prefix +
      parts
        .map(
          (p, i) =>
            p[1] +
            (cols ? XLSX.utils.encode_col(cols[i]) : '') +
            p[3] +
            (rows ? String(rows[i] + 1) : '')
        )
        .join(':')
    );
  });
}
