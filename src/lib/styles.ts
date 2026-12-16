import { DOMParser, XMLSerializer, type Element } from '@xmldom/xmldom';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import * as XLSX from 'xlsx';

// SheetJS CE writes number formats but drops the original theme, default font,
// cell font/border/fill/alignment, column widths/styles, row heights/styles,
// freeze panes/views, comment rich-text formatting, and VML comment box geometry/colors.
// Track and faithfully restore all of these OOXML details on export.
type Xml = ReturnType<DOMParser['parseFromString']>;

export interface CommentStyleEntry {
  textXml?: string;
  vmlShape?: string;
  srcRow?: number;
  srcCol?: number;
}

export interface ColStyleEntry {
  width?: string;
  customWidth?: string;
  hidden?: string;
  bestFit?: string;
  styleIndex?: number;
}

export interface RowStyleEntry {
  ht?: string;
  customHeight?: string;
  hidden?: string;
  styleIndex?: number;
  customFormat?: string;
}

export interface StyleSource {
  doc: Xml | null;
  themeXml?: string;
  indexes: Map<string, number>;
  comments: Map<string, CommentStyleEntry>;
  cols: Map<number, ColStyleEntry>; // 0-based col index -> col style/width
  rows: Map<number, RowStyleEntry>; // 0-based row index -> row height/style
  sheetViewsXml?: string;
  sheetFormatPrXml?: string;
  tabColorXml?: string;
}

export interface ExportCommentStyle {
  entry: CommentStyleEntry;
  destRow: number;
  destCol: number;
}

export interface ExportColStyle {
  doc: Xml | null;
  entry: ColStyleEntry;
}

export interface ExportRowStyle {
  doc: Xml | null;
  entry: RowStyleEntry;
}

export interface ExportSheetMeta {
  sheetViewsXml?: string;
  sheetFormatPrXml?: string;
  tabColorXml?: string;
}

export interface ExportStyles {
  formulas: boolean;
  primaryDoc?: Xml | null;
  primaryThemeXml?: string;
  sheets: Map<number, Map<string, { doc: Xml; index: number }>>;
  comments: Map<number, Map<string, ExportCommentStyle>>;
  cols: Map<number, Map<number, ExportColStyle>>;
  rows: Map<number, Map<number, ExportRowStyle>>;
  sheetMeta: Map<number, ExportSheetMeta>;
}

const xml = (s: string) => new DOMParser().parseFromString(s, 'application/xml');
const attribute = {
  Id: /\sId=["']([^"']+)["']/,
  Target: /\sTarget=["']([^"']+)["']/,
  Type: /\sType=["']([^"']+)["']/,
  r: /\sr=["']([^"']+)["']/,
  s: /\ss=["'](\d+)["']/,
};
const attr = (tag: string, key: keyof typeof attribute) => attribute[key].exec(tag)?.[1];
const cells = /<(?:\w+:)?c\s[^>]*>/g;

function getAttr(tag: string, name: string): string | undefined {
  const m = new RegExp(`\\b${name}=["']([^"']+)["']`).exec(tag);
  return m?.[1];
}

function stripPrefixedAttrs(xmlText: string): string {
  // Remove attributes with namespace prefixes (e.g. x14ac:dyDescent, xr:uid)
  // that would fail XML validation when inserted into SheetJS's minimal <worksheet>.
  return xmlText.replace(/\s+[A-Za-z_][\w.-]*:[A-Za-z_][\w.-]*=["'][^"']*["']/g, '');
}

function resolveRelTarget(baseFilePath: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = baseFilePath.split('/');
  parts.pop();
  for (const seg of target.split('/')) {
    if (!seg || seg === '.') continue;
    if (seg === '..') parts.pop();
    else parts.push(seg);
  }
  return parts.join('/');
}

function sheetRelsPath(sheetPath: string): string {
  const idx = sheetPath.lastIndexOf('/');
  if (idx < 0) return `_rels/${sheetPath}.rels`;
  return `${sheetPath.slice(0, idx)}/_rels/${sheetPath.slice(idx + 1)}.rels`;
}

function parseSheetRels(relsXml: string, sheetPath: string): {
  commentsPath?: string;
  vmlPath?: string;
} {
  let commentsPath: string | undefined;
  let vmlPath: string | undefined;
  for (const tag of relsXml.match(/<Relationship\s[^>]*>/g) ?? []) {
    const type = attr(tag, 'Type') ?? '';
    const target = attr(tag, 'Target');
    if (!target) continue;
    if (type.endsWith('/comments')) {
      commentsPath = resolveRelTarget(sheetPath, target);
    } else if (type.endsWith('/vmlDrawing')) {
      vmlPath = resolveRelTarget(sheetPath, target);
    }
  }
  return { commentsPath, vmlPath };
}

function parseCommentTextMap(commentsXml: string): Map<string, string> {
  const map = new Map<string, string>();
  const commentRe = /<comment\b([^>]*)>([\s\S]*?)<\/comment>/g;
  for (const match of commentsXml.matchAll(commentRe)) {
    const attrs = match[1];
    const body = match[2];
    const refMatch = /\bref=["']([^"']+)["']/.exec(attrs);
    const textMatch = /<text\b[^>]*>[\s\S]*?<\/text>/.exec(body);
    if (refMatch && textMatch) {
      map.set(refMatch[1].toUpperCase(), textMatch[0]);
    }
  }
  return map;
}

function parseVmlShapeMap(
  vmlXml: string
): Map<string, { shape: string; srcRow: number; srcCol: number }> {
  const map = new Map<string, { shape: string; srcRow: number; srcCol: number }>();
  const shapeRe = /<v:shape\b[\s\S]*?<\/v:shape>/g;
  for (const match of vmlXml.matchAll(shapeRe)) {
    const shape = match[0];
    if (!/ObjectType=["']Note["']/i.test(shape)) continue;
    const rowMatch = /<x:Row>\s*(\d+)\s*<\/x:Row>/i.exec(shape);
    const colMatch = /<x:Column>\s*(\d+)\s*<\/x:Column>/i.exec(shape);
    if (!rowMatch || !colMatch) continue;
    const srcRow = Number(rowMatch[1]);
    const srcCol = Number(colMatch[1]);
    const ref = XLSX.utils.encode_cell({ r: srcRow, c: srcCol }).toUpperCase();
    map.set(ref, { shape, srcRow, srcCol });
  }
  return map;
}

function parseColsMap(sheetXml: string): Map<number, ColStyleEntry> {
  const map = new Map<number, ColStyleEntry>();
  const colsBlock = /<cols\b[^>]*>([\s\S]*?)<\/cols>/.exec(sheetXml)?.[1];
  if (!colsBlock) return map;
  for (const [tag] of colsBlock.matchAll(/<col\b[^>]*>/g)) {
    const min = Number(getAttr(tag, 'min'));
    const max = Number(getAttr(tag, 'max'));
    if (!Number.isFinite(min) || !Number.isFinite(max) || min < 1 || max < min) continue;
    const width = getAttr(tag, 'width');
    const customWidth = getAttr(tag, 'customWidth');
    const hidden = getAttr(tag, 'hidden');
    const bestFit = getAttr(tag, 'bestFit');
    const styleRaw = getAttr(tag, 'style');
    const styleIndex = styleRaw !== undefined ? Number(styleRaw) : undefined;
    // Cap absurd blanket ranges like max="16384" to columns we'll actually inspect
    const cappedMax = Math.min(max, 2048);
    for (let c = min; c <= cappedMax; c++) {
      map.set(c - 1, {
        width,
        customWidth,
        hidden,
        bestFit,
        styleIndex: Number.isFinite(styleIndex) ? styleIndex : undefined,
      });
    }
  }
  return map;
}

function parseRowsMap(sheetXml: string): Map<number, RowStyleEntry> {
  const map = new Map<number, RowStyleEntry>();
  for (const [tag] of sheetXml.matchAll(/<row\b[^>]*>/g)) {
    const r = Number(getAttr(tag, 'r'));
    if (!Number.isFinite(r) || r < 1) continue;
    const ht = getAttr(tag, 'ht');
    const customHeight = getAttr(tag, 'customHeight');
    const hidden = getAttr(tag, 'hidden');
    const sRaw = getAttr(tag, 's');
    const customFormat = getAttr(tag, 'customFormat');
    if (
      ht === undefined &&
      customHeight === undefined &&
      hidden === undefined &&
      sRaw === undefined &&
      customFormat === undefined
    ) {
      continue;
    }
    const styleIndex = sRaw !== undefined ? Number(sRaw) : undefined;
    map.set(r - 1, {
      ht,
      customHeight,
      hidden,
      styleIndex: Number.isFinite(styleIndex) ? styleIndex : undefined,
      customFormat,
    });
  }
  return map;
}

function remapVmlShape(
  originalShape: string,
  srcRow: number | undefined,
  srcCol: number | undefined,
  destRow: number,
  destCol: number,
  shapeIndex: number
): string {
  let out = originalShape;
  const shapeId = `_x0000_s${1025 + shapeIndex}`;
  out = out.replace(/\s+o:spid=["'][^"']*["']/g, '');
  if (/\bid=["'][^"']*["']/.test(out)) {
    out = out.replace(/\bid=["'][^"']*["']/, `id="${shapeId}"`);
  } else {
    out = out.replace(/^<v:shape\b/, `<v:shape id="${shapeId}"`);
  }
  out = out.replace(/\btype=["']#[^"']*["']/, 'type="#_x0000_t202"');
  out = out.replace(/z-index:\s*\d+/i, `z-index:${shapeIndex + 1}`);
  out = out.replace(/<x:Row>\s*\d+\s*<\/x:Row>/i, `<x:Row>${destRow}</x:Row>`);
  out = out.replace(/<x:Column>\s*\d+\s*<\/x:Column>/i, `<x:Column>${destCol}</x:Column>`);

  if (srcRow !== undefined && srcCol !== undefined) {
    const deltaRow = destRow - srcRow;
    const deltaCol = destCol - srcCol;
    if (deltaRow !== 0 || deltaCol !== 0) {
      out = out.replace(/<x:Anchor>([\s\S]*?)<\/x:Anchor>/i, (_full, inner: string) => {
        const nums = inner.split(',').map((s) => Number(s.trim()));
        if (nums.length !== 8 || nums.some((n) => !Number.isFinite(n))) {
          return `<x:Anchor>${inner}</x:Anchor>`;
        }
        const [c1, dx1, r1, dy1, c2, dx2, r2, dy2] = nums;
        const colSpan = Math.max(1, c2 - c1);
        const rowSpan = Math.max(1, r2 - r1);
        const nc1 = Math.max(0, c1 + deltaCol);
        const nr1 = Math.max(0, r1 + deltaRow);
        const nc2 = nc1 + colSpan;
        const nr2 = nr1 + rowSpan;
        return `<x:Anchor>${nc1}, ${dx1}, ${nr1}, ${dy1}, ${nc2}, ${dx2}, ${nr2}, ${dy2}</x:Anchor>`;
      });
    }
  }
  return out;
}

function cleanFallbackVmlShape(shape: string, shapeIndex: number): string {
  // Replace SheetJS CE's hardcoded green gradient fill with standard Excel note yellow
  let out = shape
    .replace(/\bfillcolor=["']#ECFAD4["']/i, 'fillcolor="infoBackground [80]"')
    .replace(/\bstrokecolor=["']#edeaa1["']/i, 'strokecolor="none [81]"')
    .replace(
      /<v:fill\b[^>]*color2=["']#BEFF82["'][\s\S]*?(?:<\/v:fill>|\/>)/i,
      '<v:fill color2="infoBackground [80]"/>'
    )
    .replace(/z-index:\s*\d+/i, `z-index:${shapeIndex + 1}`);
  if (!/visibility:\s*hidden/i.test(out)) {
    out = out.replace(/style=(["'])([^"']*)\1/, 'style=$1$2;visibility:hidden$1');
  }
  out = out.replace(/<x:Visible\s*\/>/gi, '');
  return out;
}

export function readStyles(wb: XLSX.WorkBook) {
  const out = new Map<string, StyleSource>();
  const files = (wb as XLSX.WorkBook & { files?: Record<string, { content?: Uint8Array }> }).files;
  if (!files) return out;
  function read(path: string) {
    const bytes = files?.[path]?.content;
    return bytes ? strFromU8(bytes) : '';
  }
  const styles = read('xl/styles.xml');
  const doc = styles ? xml(styles) : null;
  const rels = new Map<string, string>();
  let themePath: string | undefined;
  for (const tag of read('xl/_rels/workbook.xml.rels').match(/<Relationship\s[^>]*>/g) ?? []) {
    const id = attr(tag, 'Id'),
      target = attr(tag, 'Target'),
      type = attr(tag, 'Type') ?? '';
    if (target && id) {
      const resolved = target.startsWith('/') ? target.slice(1) : 'xl/' + target;
      rels.set(id, resolved);
      if (!themePath && type.endsWith('/theme')) themePath = resolved;
    }
  }
  const themeXml = read(themePath || 'xl/theme/theme1.xml') || undefined;

  wb.SheetNames.forEach((name, i) => {
    const id = (wb.Workbook?.Sheets?.[i] as { id?: string })?.id;
    const path = (id && rels.get(id)) || 'xl/worksheets/sheet' + (i + 1) + '.xml';
    const sheetXml = read(path);
    const indexes = new Map<string, number>();
    if (doc && sheetXml) {
      for (const [tag] of sheetXml.matchAll(cells)) {
        const sRaw = attr(tag, 's');
        if (sRaw === undefined) continue;
        const index = Number(sRaw);
        const ref = attr(tag, 'r');
        if (ref && Number.isFinite(index)) indexes.set(ref, index);
      }
    }

    const cols = sheetXml ? parseColsMap(sheetXml) : new Map<number, ColStyleEntry>();
    const rows = sheetXml ? parseRowsMap(sheetXml) : new Map<number, RowStyleEntry>();

    const rawViews = sheetXml ? /<sheetViews\b[^>]*>[\s\S]*?<\/sheetViews>/.exec(sheetXml)?.[0] : undefined;
    const sheetViewsXml = rawViews ? stripPrefixedAttrs(rawViews) : undefined;
    const rawFormatPr = sheetXml ? /<sheetFormatPr\b[^>]*\/>/.exec(sheetXml)?.[0] : undefined;
    const sheetFormatPrXml = rawFormatPr ? stripPrefixedAttrs(rawFormatPr) : undefined;
    const rawTabColor = sheetXml ? /<tabColor\b[^>]*\/>/.exec(sheetXml)?.[0] : undefined;
    const tabColorXml = rawTabColor ? stripPrefixedAttrs(rawTabColor) : undefined;

    const comments = new Map<string, CommentStyleEntry>();
    const sRels = read(sheetRelsPath(path));
    if (sRels) {
      const { commentsPath, vmlPath } = parseSheetRels(sRels, path);
      const textMap = commentsPath
        ? parseCommentTextMap(read(commentsPath))
        : new Map<string, string>();
      const vmlMap = vmlPath ? parseVmlShapeMap(read(vmlPath)) : new Map();
      const allRefs = new Set<string>([...textMap.keys(), ...vmlMap.keys()]);
      for (const ref of allRefs) {
        const vml = vmlMap.get(ref);
        comments.set(ref, {
          textXml: textMap.get(ref),
          vmlShape: vml?.shape,
          srcRow: vml?.srcRow,
          srcCol: vml?.srcCol,
        });
      }
    }

    if (
      doc ||
      themeXml ||
      indexes.size ||
      comments.size ||
      cols.size ||
      rows.size ||
      sheetViewsXml ||
      sheetFormatPrXml ||
      tabColorXml
    ) {
      out.set(name, {
        doc,
        themeXml,
        indexes,
        comments,
        cols,
        rows,
        sheetViewsXml,
        sheetFormatPrXml,
        tabColorXml,
      });
    }
  });
  return out;
}

function group(doc: Xml, name: string) {
  return doc.getElementsByTagNameNS('*', name).item(0);
}

function append(parent: Element, node: Element) {
  const index = parent.childNodes.length;
  parent.appendChild(node);
  parent.setAttribute('count', String(index + 1));
  return index;
}

function replaceFirstChild(parent: Element, newNode: Element) {
  const first = parent.firstChild;
  if (first) parent.replaceChild(newNode, first);
  else {
    parent.appendChild(newNode);
    parent.setAttribute('count', '1');
  }
}

export function writeStyles(
  { sheets, comments, cols, rows, sheetMeta, primaryDoc, primaryThemeXml, formulas }: ExportStyles,
  bytes: Uint8Array
) {
  const files = unzipSync(bytes);
  const hasAnyVmlOrComment = Object.keys(files).some((k) => /vmlDrawing|comments/i.test(k));
  const hasStyleWork =
    Boolean(primaryDoc) ||
    Boolean(primaryThemeXml) ||
    sheets.size > 0 ||
    cols.size > 0 ||
    rows.size > 0 ||
    sheetMeta.size > 0;
  if (!hasStyleWork && !comments.size && !formulas && !hasAnyVmlOrComment) return bytes;

  if (formulas) {
    const bookPath = 'xl/workbook.xml';
    const book = strFromU8(files[bookPath]).replace(/<calcPr\b[^>]*\/>/g, '');
    files[bookPath] = strToU8(
      book.replace('</workbook>', '<calcPr calcMode="auto" fullCalcOnLoad="1"/></workbook>')
    );
  }

  // 1. Preserve original Office theme palette so all theme="..." font & fill colors stay identical!
  if (primaryThemeXml && files['xl/theme/theme1.xml']) {
    files['xl/theme/theme1.xml'] = strToU8(primaryThemeXml);
  }

  // 2. Patch xl/styles.xml (default font, custom indexedColors, custom numFmts, and cell/row/col xfs)
  if (hasStyleWork && files['xl/styles.xml']) {
    const path = 'xl/styles.xml';
    const doc = xml(strFromU8(files[path]));
    const xfs = group(doc, 'cellXfs')!;
    const fontsGroup = group(doc, 'fonts')!;
    const imported = new Map<Xml, Map<string, number>>();

    // Preserve the primary workbook's default font (fonts[0]) so cells without explicit s="..."
    // keep the original font family & size (e.g. 等线 11pt instead of SheetJS Calibri 12pt).
    if (primaryDoc) {
      const srcFont0 = group(primaryDoc, 'fonts')?.getElementsByTagNameNS('*', 'font').item(0);
      if (srcFont0) {
        replaceFirstChild(fontsGroup, doc.importNode(srcFont0, true) as Element);
      }
      // Preserve custom <colors> (<indexedColors> / <mruColors>) so indexed="..." colors stay identical!
      const srcColors = group(primaryDoc, 'colors');
      const root = doc.documentElement;
      if (srcColors && root && !group(doc, 'colors')) {
        const extLst = group(doc, 'extLst');
        const importedColors = doc.importNode(srcColors, true) as Element;
        if (extLst) root.insertBefore(importedColors, extLst);
        else root.appendChild(importedColors);
      }
    }

    // Track existing custom numFmts so we can import custom numFmtId >= 164 cleanly
    let nextNumFmtId = 164;
    const numFmtsByCode = new Map<string, number>();
    const existingNumFmts = group(doc, 'numFmts');
    if (existingNumFmts) {
      const list = existingNumFmts.getElementsByTagNameNS('*', 'numFmt');
      for (let i = 0; i < list.length; i++) {
        const el = list.item(i);
        if (!el) continue;
        const id = Number(el.getAttribute('numFmtId') || 0);
        const code = el.getAttribute('formatCode') || '';
        if (id >= nextNumFmtId) nextNumFmtId = id + 1;
        if (code) numFmtsByCode.set(code, id);
      }
    }

    function ensureNumFmt(source: Xml, srcNumFmtId: string): string {
      const n = Number(srcNumFmtId);
      if (!Number.isFinite(n) || n < 164) return srcNumFmtId || '0';
      const srcNumFmts = group(source, 'numFmts');
      if (!srcNumFmts) return '0';
      const list = srcNumFmts.getElementsByTagNameNS('*', 'numFmt');
      let formatCode: string | null = null;
      for (let i = 0; i < list.length; i++) {
        const el = list.item(i);
        if (el?.getAttribute('numFmtId') === srcNumFmtId) {
          formatCode = el.getAttribute('formatCode');
          break;
        }
      }
      if (!formatCode) return '0';
      const existing = numFmtsByCode.get(formatCode);
      if (existing !== undefined) return String(existing);

      let targetGroup = group(doc, 'numFmts');
      const root = doc.documentElement;
      if (!root) return '0';
      if (!targetGroup) {
        targetGroup = doc.createElementNS(root.namespaceURI, 'numFmts');
        targetGroup.setAttribute('count', '0');
        root.insertBefore(targetGroup, fontsGroup);
      }
      const assigned = nextNumFmtId++;
      const el = doc.createElementNS(root.namespaceURI, 'numFmt');
      el.setAttribute('numFmtId', String(assigned));
      el.setAttribute('formatCode', formatCode);
      targetGroup.appendChild(el);
      targetGroup.setAttribute('count', String(targetGroup.childNodes.length));
      numFmtsByCode.set(formatCode, assigned);
      return String(assigned);
    }

    function importStyle(source: Xml, index: number, base: number) {
      let cache = imported.get(source);
      if (!cache) {
        cache = new Map();
        imported.set(source, cache);
      }
      const key = 'xf:' + index + ':' + base;
      if (cache.has(key)) return cache.get(key)!;
      const xf = group(source, 'cellXfs')?.getElementsByTagNameNS('*', 'xf').item(index);
      if (!xf) return base;
      const item = doc.importNode(xf, true) as Element;
      item.setAttribute('xfId', '0');
      const baseNumFmt =
        xfs.getElementsByTagName('xf').item(base)?.getAttribute('numFmtId') || '0';
      const srcNumFmt = xf.getAttribute('numFmtId') || '0';
      if (baseNumFmt !== '0') {
        item.setAttribute('numFmtId', baseNumFmt);
      } else if (srcNumFmt !== '0') {
        item.setAttribute('numFmtId', ensureNumFmt(source, srcNumFmt));
      } else {
        item.setAttribute('numFmtId', '0');
      }
      for (const part of ['font', 'fill', 'border']) {
        const id = Number(xf.getAttribute(part + 'Id') || 0);
        if (id === 0 && (part === 'fill' || part === 'border')) {
          item.setAttribute(part + 'Id', '0');
          continue;
        }
        const subKey = part + id;
        if (!cache.has(subKey)) {
          const origin = group(source, part + 's')
            ?.getElementsByTagNameNS('*', part)
            .item(id);
          if (!origin) {
            item.setAttribute(part + 'Id', '0');
            continue;
          }
          const targetPartGroup = group(doc, part + 's')!;
          cache.set(subKey, append(targetPartGroup, doc.importNode(origin, true) as Element));
        }
        item.setAttribute(part + 'Id', String(cache.get(subKey)));
      }
      const next = append(xfs, item);
      cache.set(key, next);
      return next;
    }

    const allSheetIndices = new Set<number>([
      ...sheets.keys(),
      ...cols.keys(),
      ...rows.keys(),
      ...sheetMeta.keys(),
    ]);

    for (const i of allSheetIndices) {
      const file = 'xl/worksheets/sheet' + (i + 1) + '.xml';
      if (!files[file]) continue;
      let content = strFromU8(files[file]);

      // 2a. Sheet metadata: tabColor, sheetViews (freeze panes/zoom), sheetFormatPr
      const meta = sheetMeta.get(i);
      if (meta) {
        if (meta.tabColorXml && !/<sheetPr\b/.test(content)) {
          content = content.replace(
            '<dimension ',
            `<sheetPr>${meta.tabColorXml}</sheetPr><dimension `
          );
        }
        if (meta.sheetViewsXml && /<sheetViews\b[^>]*>[\s\S]*?<\/sheetViews>/.test(content)) {
          let views = meta.sheetViewsXml;
          if (i > 0) {
            views = views.replace(/\s+tabSelected=["']1["']/g, '');
          }
          content = content.replace(/<sheetViews\b[^>]*>[\s\S]*?<\/sheetViews>/, () => views);
        }
        if (meta.sheetFormatPrXml && !/<sheetFormatPr\b/.test(content)) {
          content = content.replace('</sheetViews>', `</sheetViews>${meta.sheetFormatPrXml}`);
        }
      }

      // 2b. Preserve original column widths, hidden flags, and column-level default styles
      const sheetCols = cols.get(i);
      if (sheetCols?.size && /<cols\b[^>]*>[\s\S]*?<\/cols>/.test(content)) {
        content = content.replace(
          /<cols\b[^>]*>([\s\S]*?)<\/cols>/,
          (_full, inner: string) => {
            const patched = inner.replace(/<col\b[^>]*\/>/g, (colTag) => {
              const min = Number(getAttr(colTag, 'min'));
              const max = Number(getAttr(colTag, 'max'));
              if (!Number.isFinite(min) || min !== max) return colTag;
              const colInfo = sheetCols.get(min - 1);
              if (!colInfo) return colTag;
              const e = colInfo.entry;
              const attrs: string[] = [`min="${min}"`, `max="${max}"`];
              const width = e.width ?? getAttr(colTag, 'width');
              if (width !== undefined) attrs.push(`width="${width}"`);
              if (colInfo.doc && e.styleIndex !== undefined && e.styleIndex > 0) {
                const importedId = importStyle(colInfo.doc, e.styleIndex, 0);
                attrs.push(`style="${importedId}"`);
              }
              if (e.hidden === '1') attrs.push('hidden="1"');
              if (e.bestFit === '1') attrs.push('bestFit="1"');
              const customWidth = e.customWidth ?? getAttr(colTag, 'customWidth');
              if (customWidth !== undefined) attrs.push(`customWidth="${customWidth}"`);
              return `<col ${attrs.join(' ')}/>`;
            });
            return `<cols>${patched}</cols>`;
          }
        );
      }

      // 2c. Preserve original row heights, hidden flags, and row-level default styles
      const sheetRows = rows.get(i);
      if (sheetRows?.size) {
        content = content.replace(/<row\b([^>]*)>/g, (rowTag, rawAttrs: string) => {
          const rNum = Number(getAttr(rowTag, 'r'));
          if (!Number.isFinite(rNum)) return rowTag;
          const rowInfo = sheetRows.get(rNum - 1);
          if (!rowInfo) return rowTag;
          const e = rowInfo.entry;
          let attrs = rawAttrs
            .replace(/\s+ht=["'][^"']*["']/g, '')
            .replace(/\s+customHeight=["'][^"']*["']/g, '')
            .replace(/\s+hidden=["'][^"']*["']/g, '')
            .replace(/\s+s=["'][^"']*["']/g, '')
            .replace(/\s+customFormat=["'][^"']*["']/g, '');
          if (e.ht !== undefined) attrs += ` ht="${e.ht}"`;
          if (e.customHeight !== undefined) attrs += ` customHeight="${e.customHeight}"`;
          if (e.hidden === '1') attrs += ' hidden="1"';
          if (rowInfo.doc && e.styleIndex !== undefined && e.styleIndex > 0) {
            const importedId = importStyle(rowInfo.doc, e.styleIndex, 0);
            attrs += ` s="${importedId}" customFormat="1"`;
          }
          return `<row${attrs}>`;
        });
      }

      // 2d. Preserve per-cell styles
      const chosen = sheets.get(i);
      if (chosen?.size) {
        content = content.replace(cells, (tag) => {
          const ref = attr(tag, 'r');
          const info = ref ? chosen.get(ref) : null;
          if (!info) return tag;
          const id = importStyle(info.doc, info.index, Number(attr(tag, 's') || 0));
          return tag.replace(/\ss="\d+"/, '').replace(/^<c /, '<c s="' + id + '" ');
        });
      }

      files[file] = strToU8(content);
    }

    files[path] = strToU8(new XMLSerializer().serializeToString(doc));
  }

  // 3. Patch exported comment rich-text formatting & VML note shapes (color, size, anchor, visibility)
  if (hasAnyVmlOrComment) {
    const sheetPaths = Object.keys(files).filter((k) => /^xl\/worksheets\/sheet\d+\.xml$/.test(k));
    for (const sp of sheetPaths) {
      const m = /sheet(\d+)\.xml$/.exec(sp);
      if (!m) continue;
      const sheetIndex = Number(m[1]) - 1;
      const relBytes = files[sheetRelsPath(sp)];
      if (!relBytes) continue;
      const { commentsPath, vmlPath } = parseSheetRels(strFromU8(relBytes), sp);
      const chosenComments = comments.get(sheetIndex);

      if (commentsPath && files[commentsPath] && chosenComments?.size) {
        const patchedComments = strFromU8(files[commentsPath]).replace(
          /<comment\b([^>]*)>([\s\S]*?)<\/comment>/g,
          (full, attrs: string, body: string) => {
            const refMatch = /\bref=["']([^"']+)["']/.exec(attrs);
            if (!refMatch) return full;
            const info = chosenComments.get(refMatch[1].toUpperCase());
            if (!info?.entry.textXml) return full;
            const replacedBody = body.replace(
              /<text\b[^>]*>[\s\S]*?<\/text>/,
              () => info.entry.textXml!
            );
            return `<comment${attrs}>${replacedBody}</comment>`;
          }
        );
        files[commentsPath] = strToU8(patchedComments);
      }

      if (vmlPath && files[vmlPath]) {
        let shapeIdx = 0;
        const patchedVml = strFromU8(files[vmlPath]).replace(
          /<v:shape\b[\s\S]*?<\/v:shape>/g,
          (shape) => {
            const idx = shapeIdx++;
            if (!/ObjectType=["']Note["']/i.test(shape)) return shape;
            const rowMatch = /<x:Row>\s*(\d+)\s*<\/x:Row>/i.exec(shape);
            const colMatch = /<x:Column>\s*(\d+)\s*<\/x:Column>/i.exec(shape);
            if (rowMatch && colMatch && chosenComments?.size) {
              const destRow = Number(rowMatch[1]);
              const destCol = Number(colMatch[1]);
              const destRef = XLSX.utils.encode_cell({ r: destRow, c: destCol }).toUpperCase();
              const info = chosenComments.get(destRef);
              if (info?.entry.vmlShape) {
                return remapVmlShape(
                  info.entry.vmlShape,
                  info.entry.srcRow,
                  info.entry.srcCol,
                  destRow,
                  destCol,
                  idx
                );
              }
            }
            return cleanFallbackVmlShape(shape, idx);
          }
        );
        files[vmlPath] = strToU8(patchedVml);
      }
    }
  }

  return zipSync(files, { level: 3 });
}
