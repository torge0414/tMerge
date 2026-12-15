import { DOMParser, XMLSerializer, type Element } from '@xmldom/xmldom';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import type * as XLSX from 'xlsx';

// SheetJS CE writes number formats but drops the original font, border, fill
// and alignment. Track the source style of each selected OOXML cell.
type Xml = ReturnType<DOMParser['parseFromString']>;
export interface StyleSource {
  doc: Xml;
  indexes: Map<string, number>;
}
export interface ExportStyles {
  formulas: boolean;
  sheets: Map<number, Map<string, { doc: Xml; index: number }>>;
}
const xml = (s: string) => new DOMParser().parseFromString(s, 'application/xml');
const attribute = {
  Id: /\sId=["']([^"']+)["']/,
  Target: /\sTarget=["']([^"']+)["']/,
  r: /\sr=["']([^"']+)["']/,
  s: /\ss=["'](\d+)["']/,
};
const attr = (tag: string, key: keyof typeof attribute) => attribute[key].exec(tag)?.[1];
const cells = /<(?:\w+:)?c\s[^>]*>/g;

export function readStyles(wb: XLSX.WorkBook) {
  const out = new Map<string, StyleSource>();
  const files = (wb as XLSX.WorkBook & { files?: Record<string, { content?: Uint8Array }> }).files;
  function read(path: string) {
    const bytes = files?.[path]?.content;
    return bytes ? strFromU8(bytes) : '';
  }
  const styles = read('xl/styles.xml');
  if (!styles) return out;
  const doc = xml(styles);
  const rels = new Map<string, string>();
  for (const tag of read('xl/_rels/workbook.xml.rels').match(/<Relationship\s[^>]*>/g) ?? []) {
    const id = attr(tag, 'Id'),
      target = attr(tag, 'Target');
    if (target && id) rels.set(id, target.startsWith('/') ? target.slice(1) : 'xl/' + target);
  }
  wb.SheetNames.forEach((name, i) => {
    const id = (wb.Workbook?.Sheets?.[i] as { id?: string })?.id;
    const path = (id && rels.get(id)) || 'xl/worksheets/sheet' + (i + 1) + '.xml';
    const indexes = new Map<string, number>();
    for (const [tag] of read(path).matchAll(cells)) {
      const index = Number(attr(tag, 's'));
      if (!index) continue;
      const ref = attr(tag, 'r');
      if (ref) indexes.set(ref, index);
    }
    if (indexes.size) out.set(name, { doc, indexes });
  });
  return out;
}

function group(doc: Xml, name: string) {
  return doc.getElementsByTagNameNS('*', name).item(0)!;
}

function append(parent: Element, node: Element) {
  const index = parent.childNodes.length;
  parent.appendChild(node);
  parent.setAttribute('count', String(index + 1));
  return index;
}

export function writeStyles({ sheets, formulas }: ExportStyles, bytes: Uint8Array) {
  if (!sheets.size && !formulas) return bytes;
  const files = unzipSync(bytes);
  if (formulas) {
    const bookPath = 'xl/workbook.xml';
    const book = strFromU8(files[bookPath]).replace(/<calcPr\b[^>]*\/>/g, '');
    files[bookPath] = strToU8(
      book.replace('</workbook>', '<calcPr calcMode="auto" fullCalcOnLoad="1"/></workbook>')
    );
  }
  if (!sheets.size) return zipSync(files, { level: 3 });
  const path = 'xl/styles.xml';
  const doc = xml(strFromU8(files[path]));
  const xfs = group(doc, 'cellXfs');
  const imported = new Map<Xml, Map<string, number>>();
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
    item.setAttribute(
      'numFmtId',
      xfs.getElementsByTagName('xf').item(base)?.getAttribute('numFmtId') || '0'
    );
    for (const part of ['font', 'fill', 'border']) {
      const id = Number(xf.getAttribute(part + 'Id') || 0);
      const subKey = part + id;
      if (!cache.has(subKey)) {
        const origin = group(source, part + 's')
          ?.getElementsByTagNameNS('*', part)
          .item(id);
        if (!origin) {
          item.setAttribute(part + 'Id', '0');
          continue;
        }
        cache.set(subKey, append(group(doc, part + 's'), doc.importNode(origin, true) as Element));
      }
      item.setAttribute(part + 'Id', String(cache.get(subKey)));
    }
    const next = append(xfs, item);
    cache.set(key, next);
    return next;
  }
  sheets.forEach((chosen, i) => {
    const file = 'xl/worksheets/sheet' + (i + 1) + '.xml';
    files[file] = strToU8(
      strFromU8(files[file]).replace(cells, (tag) => {
        const ref = attr(tag, 'r');
        const info = ref ? chosen.get(ref) : null;
        if (!info) return tag;
        const id = importStyle(info.doc, info.index, Number(attr(tag, 's') || 0));
        return tag.replace(/\ss="\d+"/, '').replace(/^<c /, '<c s="' + id + '" ');
      })
    );
  });
  files[path] = strToU8(new XMLSerializer().serializeToString(doc));
  return zipSync(files, { level: 3 });
}
