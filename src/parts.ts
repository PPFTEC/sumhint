import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { box, numToCol, type Box } from './refs';

/** Small helpers for the XML parts inside an .xlsx file. */
export const escape = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
export const unescape = (s: string) =>
  s.replace(/&#x([0-9a-f]+);/gi, (_m, h: string) => String.fromCodePoint(parseInt(h, 16))).replace(/&#(\d+);/g, (_m, d: string) => String.fromCodePoint(+d))
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
/** Some programs write every element with a prefix, as in <x:c>. */
export const P = '(?:[\\w.-]+:)?';
/** The inside of a tag. A > between quotes is a letter like any other, as in name="Late > 30 days". */
const INSIDE = `[^>"']*(?:(?:"[^"]*"|'[^']*')[^>"']*)*`;
const element = (name: string) => new RegExp(`<${P}${name}\\b${INSIDE}>`, 'g');
const named = new Map<string, RegExp>();
/** An attribute of a tag, in double or single quotes. */
export const attr = (tag: string, name: string) => {
  let re = named.get(name);
  if (!re) named.set(name, re = new RegExp(`\\s${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`));
  const m = re.exec(tag);
  return m ? unescape(m[1] ?? m[2]!) : null;
};
export type Parts = Record<string, Uint8Array>;

/** Nearly every program writes UTF-8. The copy is always written that way. */
export function decode(data: Uint8Array): string {
  const wide = data[0] === 0xff && data[1] === 0xfe ? 'utf-16le' : data[0] === 0xfe && data[1] === 0xff ? 'utf-16be' : null;
  const said = wide ?? /^<\?xml[^>]*?encoding=["']([^"']*)/.exec(strFromU8(data.subarray(0, 200), true))?.[1] ?? 'utf-8';
  return /^(?:utf-?8|us-ascii)$/i.test(said) ? strFromU8(data) : new TextDecoder(said).decode(data).replace(/^(<\?xml[^>]*?encoding=)(["'])[^"']*\2/, '$1$2UTF-8$2');
}
/** Part names do not depend on capitals, and a few programs write \\ instead of /. */
const norm = (path: string) => path.replace(/\\/g, '/').replace(/^\//, '').toLowerCase();
const where = (zip: Parts, path: string) => (zip[path] ? path : Object.keys(zip).find(k => norm(k) === norm(path)) ?? path);
export function part(zip: Parts, path: string): string {
  const f = zip[path];
  if (!f) throw new Error(`This file has no ${path}.`);
  return decode(f);
}

/** `../tables/table1.xml` as seen from `xl/worksheets/sheet1.xml` is `xl/tables/table1.xml`. */
function resolve(from: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const at = from.split('/').slice(0, -1);
  for (const p of target.split('/')) p === '..' ? at.pop() : p !== '.' && at.push(p);
  return at.join('/');
}

/** The part that says which other parts belong to this one. */
export const relsOf = (zip: Parts, of: string) => { const p = of.replace(/\\/g, '/'), cut = p.lastIndexOf('/') + 1; return where(zip, `${p.slice(0, cut)}_rels/${p.slice(cut)}.rels`); };
export function relations(zip: Parts, of: string): { id: string; type: string; path: string }[] {
  const file = zip[relsOf(zip, of)];
  if (!file) return [];
  return [...decode(file).matchAll(element('Relationship'))].map(m => ({ id: attr(m[0], 'Id') ?? '', type: attr(m[0], 'Type') ?? '', path: where(zip, resolve(of.replace(/\\/g, '/'), attr(m[0], 'Target') ?? '')) }));
}

/** The workbook part, wherever the package says it is. */
export const bookPath = (zip: Parts) => relations(zip, '').find(r => r.type.endsWith('/officeDocument'))?.path ?? where(zip, 'xl/workbook.xml');

/** From the name on the tab to the part that holds the sheet. */
export function sheetPaths(zip: Parts): Map<string, string> {
  const at = bookPath(zip), to = new Map(relations(zip, at).map(r => [r.id, r.path]));
  return new Map([...part(zip, at).matchAll(element('sheet'))].map(m => [attr(m[0], 'name') ?? '', to.get(attr(m[0], '[\\w.-]+:id') ?? '') ?? '']));
}

/** The parts of the file that can hold formulas, unpacked. A small file can unpack to far more than a browser can hold, so the size is looked at first. */
export function open(data: Uint8Array, most = 700 * 1024 * 1024): Parts {
  let size = 0;
  unzipSync(data, { filter: f => { size += f.originalSize; return false; } });
  if (size > most) throw new Error('This file unpacks to more than a browser can hold.');
  const zip = unzipSync(data, { filter: f => /\.(?:xml|rels)$/i.test(f.name) && !/^[\\/]?(?:docProps|customXml|xl[\\/](?:media|drawings|charts|theme|pivotCache[\\/]pivotCacheRecords))/i.test(f.name) });
  // A part that ends in the middle would look like a sheet with fewer rows.
  for (const [path, d] of Object.entries(zip)) {
    if (d[0] === 0xff || d[0] === 0xfe) continue;
    const root = /^[^<]*(?:<[?!][^>]*>[^<]*)*<([\w.:-]+)(?:\s[^>]*)?>/.exec(strFromU8(d.subarray(0, 4000), true)), end = strFromU8(d.subarray(Math.max(0, d.length - 200)), true).replace(/[\s\0]+$/, '');
    if (root && !root[0].endsWith('/>') && !end.endsWith('-->') && !end.replace(/\s+>$/, '>').endsWith(`</${root[1]}>`)) throw new Error(`${path} is not complete.`);
  }
  return zip;
}
/**
 * The same parts as a plain package for the spreadsheet reader: nothing packed, no pictures, always UTF-8. So it never
 * unpacks more than was counted here, and it does not matter how the first package was made.
 */
export function forReader(zip: Parts): Uint8Array {
  const out: Parts = {}, book = bookPath(zip), home = book.slice(0, book.lastIndexOf('/') + 1), away = [...sheetPaths(zip).values()].filter(p => zip[p] && home && !p.toLowerCase().startsWith(home.toLowerCase()));
  for (const [p, d] of Object.entries(zip)) out[p.replace(/\\/g, '/').replace(/^\//, '')] = known(d) ? d : strToU8(decode(d));
  // The reader looks for sheets only below the workbook, but a package may keep them anywhere.
  away.forEach((p, i) => {
    const to = `worksheets/moved${i + 1}.xml`, rels = relsOf(zip, book), list = '[Content_Types].xml';
    out[home + to] = out[p]!; delete out[p]; delete out[relsOf(zip, p)];
    out[rels] = strToU8(strFromU8(out[rels]!).replace(element('Relationship'), t => (resolve(book, attr(t, 'Target') ?? '') === p ? t.replace(/(\sTarget\s*=\s*)(?:"[^"]*"|'[^']*')/, `$1"${to}"`) : t)));
    if (out[list]) out[list] = strToU8(strFromU8(out[list]!).replace(element('Override'), t => (norm(attr(t, 'PartName') ?? '') === norm(p) ? t.replace(/(\sPartName\s*=\s*)(?:"[^"]*"|'[^']*')/, `$1"/${home}${to}"`) : t)));
  });
  return zipSync(out, { level: 0 });
}
const known = (d: Uint8Array) => { const head = strFromU8(d.subarray(0, 200), true), said = /^<\?xml[^>]*?encoding=["']([^"']*)/.exec(head)?.[1]; return d[0] !== 0xff && d[0] !== 0xfe && (!said || /^(?:utf-?8|us-ascii)$/i.test(said)); };

export interface TableColumn { name: string; /** the formula the table itself keeps for the whole column */ formula?: string }
export interface Table { name: string; sheet: string; r1: number; c1: number; r2: number; c2: number; headers: number; totals: number; columns: TableColumn[] }

/** Tables, with the formula Excel stores for each calculated column. The spreadsheet reader does not return them. */
export function readTables(zip: Parts): Table[] {
  const out: Table[] = [];
  for (const [sheet, path] of sheetPaths(zip)) for (const r of relations(zip, path)) {
    if (!r.type.endsWith('/table') || !zip[r.path]) continue;
    const xml = part(zip, r.path), head = new RegExp(`<${P}table\\b${INSIDE}>`).exec(xml)?.[0] ?? '', ref = attr(head, 'ref');
    if (!ref) continue;
    const columns = [...xml.matchAll(new RegExp(`(<${P}tableColumn\\b${INSIDE}>)(?:(?<=/>)|([\\s\\S]*?)</${P}tableColumn>)`, 'g'))].map((m): TableColumn => {
      const f = new RegExp(`<${P}calculatedColumnFormula\\b[^>]*>([\\s\\S]*?)</${P}calculatedColumnFormula>`).exec(m[2] ?? '')?.[1];
      return { name: (attr(m[1]!, 'name') ?? '').replace(/_x([0-9a-f]{4})_/gi, (_x, h: string) => String.fromCharCode(parseInt(h, 16))), ...(f ? { formula: unescape(f) } : {}) };
    });
    out.push({ name: attr(head, 'displayName') ?? attr(head, 'name') ?? '', sheet, ...box(ref), headers: +(attr(head, 'headerRowCount') ?? 1), totals: +(attr(head, 'totalsRowCount') ?? 0), columns });
  }
  return out;
}

/**
 * Formulas that several cells share are written once in the file, for the first of them. They are moved to the other
 * cells here, because the spreadsheet reader also moves what only looks like a cell, such as "Q1" or a sheet called Q1.
 */
export function sharedFormulas(zip: Parts, move: (formula: string, from: string, to: string) => string | null): Map<string, string> {
  const out = new Map<string, string>();
  const cells = new RegExp(`<${P}c\\b([^>]*[^>/])>\\s*(<${P}f\\b[^>]*?)(?:/>|>([^<]*)</${P}f>)`, 'g');
  for (const [sheet, path] of sheetPaths(zip)) {
    if (!zip[path]) continue;
    const xml = part(zip, path);
    if (!/\st\s*=\s*["']shared["']/.test(xml)) continue;
    const first = new Map<string, { at: string; formula: string }>(), rest: [string, string][] = [];
    for (const m of xml.matchAll(cells)) {
      const id = attr(m[2]!, 'si'), at = attr(m[1]!, 'r');
      if (id === null || !at || attr(m[2]!, 't') !== 'shared') continue;
      if (m[3]) { first.set(id, { at, formula: unescape(m[3]) }); out.set(`${sheet}!${at}`, unescape(m[3])); } else rest.push([id, at]);
    }
    for (const [id, at] of rest) { const f = first.get(id), moved = f && move(f.formula, f.at, at); if (moved) out.set(`${sheet}!${at}`, moved); }
  }
  return out;
}

/** Areas filled by a what-if table: only the first cell says so, and the others look like typed numbers. The cells they depend on, as Excel shows it: {=TABLE(row input,column input)}. */
export interface WhatIf { sheet: string; area: Box; /** the formula in a cell of this area, with what it reads */ says(row: number, col: number): string }
export function whatIfs(zip: Parts): WhatIf[] {
  const out: WhatIf[] = [];
  for (const [sheet, path] of sheetPaths(zip)) {
    if (!zip[path]) continue;
    const xml = part(zip, path);
    if (!/\st\s*=\s*["']dataTable["']/.test(xml)) continue;
    for (const [tag] of xml.matchAll(element('f'))) {
      const ref = attr(tag, 't') === 'dataTable' && attr(tag, 'ref'), on = (name: string) => /^(?:1|true)$/.test(attr(tag, name) ?? '');
      if (!ref) continue;
      const area = box(ref), inputs = [attr(tag, 'r1'), attr(tag, 'r2')].filter(x => x && /^[A-Z]+\d+$/.test(x)), two = on('dt2D'), across = on('dtr');
      out.push({ sheet, area, says: (row, col) => {
        const first = `$${numToCol(area.c1 - 1)}`, above = `${numToCol(col)}$${area.r1 - 1}`, left = `${first}${row}`;
        // The formula stands above the column, to the left of the row, or in the corner; the values to try stand on the other sides.
        const reads = two ? [`${first}$${area.r1 - 1}`, above, left] : across ? [left, above] : [above, left];
        for (const x of inputs) { const b = box(x!); reads.push(`$${numToCol(b.c1)}$${b.r1}`); }
        return `TABLE(${reads.join(',')})`;
      } });
    }
  }
  return out;
}

/** The areas that pivot tables read. A pivot table shows old numbers until somebody refreshes it. */
export function pivotSources(zip: Parts): { sheet?: string; ref?: string; name?: string }[] {
  return Object.keys(zip).filter(p => /pivotCacheDefinition[^\\/]*\.xml$/i.test(p)).flatMap(p => [...part(zip, p).matchAll(element('worksheetSource'))].filter(([t]) => !attr(t, '[\\w.-]+:id')).map(([t]) => {
    const sheet = attr(t, 'sheet'), ref = attr(t, 'ref'), name = attr(t, 'name');
    return { ...(sheet ? { sheet } : {}), ...(ref ? { ref } : {}), ...(name ? { name } : {}) };
  }));
}

/** The other files this one reads, in the order of [1], [2] and so on. */
export function links(zip: Parts): string[] {
  const at = bookPath(zip), to = new Map(relations(zip, at).map(r => [r.id, r.path]));
  return [...part(zip, at).matchAll(element('externalReference'))].map(m => {
    const file = zip[relsOf(zip, to.get(attr(m[0], '[\\w.-]+:id') ?? '') ?? '')];
    return file ? decodeURIComponent((/\sTarget\s*=\s*(?:"([^"]*)"|'([^']*)')/.exec(decode(file))?.slice(1).find(Boolean) ?? '').replace(/%(?![0-9a-f]{2})/gi, '%25')) : '';
  });
}
