import { strToU8, unzipSync, zipSync, type Zippable } from 'fflate';
import type { Overwritten } from './find';
import { measure, withResults } from './impact';
import { attr, bookPath, escape, P, part, relations, relsOf, sheetPaths, type Parts } from './parts';
import { box, numToCol } from './refs';
import { isError, readWorkbook, type Value, type Workbook } from './workbook';

const COMMENT = '<!--[\\s\\S]*?-->';
/** An element with everything inside it. The first group is the prefix some programs write, as in <x:c>. */
const whole = (name: string) => new RegExp(`${COMMENT}|<(${P})${name}\\b[^>]*?(?:/>|>[\\s\\S]*?</\\1${name}>)`, 'g');
const ROWS = whole('row'), CELLS = whole('c'), RESULT = new RegExp(`<${P}v\\b[^>]*?(?:/>|>[\\s\\S]*?</${P}v>)`, 'g'), FORMULA = new RegExp(`<${P}f\\b[^>]*?(?:/>|>[\\s\\S]*?</${P}f>)`);
const opening = (element: string) => element.slice(0, element.indexOf('>') + 1);
const without = (tag: string, name: string) => tag.replace(new RegExp(`\\s${name}\\s*=\\s*(?:"[^"]*"|'[^']*')`), '');
const prefix = (tag: string) => /^<([\w.-]+:)?/.exec(tag)![1] ?? '';
/** Characters that XML cannot hold, such as the result of =CHAR(7), are written the way the file format asks for. */
const text = (s: string) => escape(s.replace(/_(?=x[0-9a-f]{4}_)/gi, '_x005F_')).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, c => `_x${c.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`);

/** The saved result of a cell: its type and its value, the way the file format writes them. */
function result(v: Value | undefined, p: string): { type: string; xml: string } {
  const xml = (x: string) => `<${p}v>${x}</${p}v>`;
  if (v === undefined || v === null) return { type: '', xml: '' };
  if (isError(v)) return { type: ' t="e"', xml: xml(text(v.error)) };
  if (typeof v === 'string') return { type: ' t="str"', xml: xml(text(v)) };
  return typeof v === 'boolean' ? { type: ' t="b"', xml: xml(String(+v)) } : { type: '', xml: xml(String(v)) };
}

export interface Changes {
  formulas: ReadonlyMap<string, string>;
  /** the results that go with them; null where the result is not known, so that no wrong one stays in the file */
  values?: ReadonlyMap<string, Value>;
  /** formulas that work on whole ranges, {=...} */
  arrays?: ReadonlySet<string>;
  /** a cell nearby with the look that an emptied cell should have */
  likes?: ReadonlyMap<string, string>;
}

/** One cell, rewritten. `old` is missing when somebody emptied the cell, because an empty cell is often not in the file at all. */
function rewrite(old: string | null, k: string, at: string, row: string, c: Changes, sheet: string): string {
  const tag = old ? opening(old) : '', p = prefix(old ?? row), formula = c.formulas.get(k), v = result(c.values?.get(k), p);
  if (formula !== undefined) {
    const like = old ? null : c.likes?.get(k), style = old ? attr(tag, 's') : like ? styleOf(sheet, like) : null;
    return `<${p}c r="${at}"${style ? ` s="${style}"` : ''}${v.type}><${p}f${c.arrays?.has(k) ? ` t="array" ref="${at}"` : ''}>${text(formula)}</${p}f>${v.xml}</${p}c>`;
  }
  if (!old) throw new Error(`Cell not found: ${k}.`);
  const start = without(tag, 't').replace(/\s*\/?>$/, `${v.type}>`), inner = tag.endsWith('/>') ? '' : old.slice(tag.length, old.lastIndexOf('</')).replace(RESULT, ''), f = FORMULA.exec(inner), cut = f ? f.index + f[0].length : 0;
  return `${start}${inner.slice(0, cut)}${v.xml}${inner.slice(cut)}</${p}c>`;
}
const styleOf = (sheet: string, at: string) => { const tag = new RegExp(`<${P}c\\b[^>]*\\sr\\s*=\\s*["']${at}["'][^>]*>`).exec(sheet)?.[0]; return tag ? attr(tag, 's') : null; };

/** Changes the wanted cells of one sheet. Everything else stays letter for letter the same. */
function change(xml: string, sheet: string, wanted: Map<number, Map<number, string>>, c: Changes): string {
  const m = new RegExp(`<(${P})sheetData\\b[^>]*?(?:/>|>)`).exec(xml), end = m && !m[0].endsWith('/>') ? xml.indexOf(`</${m[1] ?? ''}sheetData>`, m.index) : -1;
  if (!m || end < 0) throw new Error(`Cell not found: ${sheet} has no cells.`);
  const from = m.index + m[0].length, out: string[] = [xml.slice(0, from)], rows = [...wanted.keys()].sort((a, b) => a - b);
  let copied = from, number = 0;
  /** The cells of one row, in order; a missing cell is put where it belongs. */
  const fill = (row: string, r: number) => {
    const tag = opening(row), p = prefix(row), cells = wanted.get(r)!, left = [...cells.keys()].sort((a, b) => a - b), inner = tag.endsWith('/>') ? '' : row.slice(tag.length, row.lastIndexOf('</')), parts: string[] = [];
    let done = 0, col = 0, added = false;
    const add = (n: number) => { added = true; parts.push(rewrite(null, cells.get(n)!, `${numToCol(n)}${r}`, row, c, xml)); };
    for (const x of inner.matchAll(CELLS)) {
      if (x[0].startsWith('<!--')) continue;
      const at = attr(opening(x[0]), 'r'); col = at ? box(at).c1 : col + 1;
      parts.push(inner.slice(done, x.index));
      while (left.length && left[0]! < col) add(left.shift()!);
      parts.push(left[0] === col ? rewrite(x[0], cells.get(left.shift()!)!, `${numToCol(col)}${r}`, row, c, xml) : x[0]);
      done = x.index + x[0].length;
    }
    while (left.length) add(left.shift()!);
    return `${(added ? without(tag, 'spans') : tag).replace(/\s*\/?>$/, '>')}${parts.join('')}${inner.slice(done)}</${p}row>`;
  };
  for (const x of xml.slice(from, end).matchAll(ROWS)) {
    if (!rows.length) break;
    if (x[0].startsWith('<!--')) continue;
    const at = from + x.index, own = attr(opening(x[0]), 'r'); number = own ? +own : number + 1;
    while (rows.length && rows[0]! < number) { const r = rows.shift()!; out.push(xml.slice(copied, at), fill(`<${x[1] ?? ''}row r="${r}"></${x[1] ?? ''}row>`, r)); copied = at; }
    if (rows[0] === number) { rows.shift(); out.push(xml.slice(copied, at), fill(x[0], number)); copied = at + x[0].length; }
  }
  if (rows.length) { out.push(xml.slice(copied, end), ...rows.map(r => fill(`<${m[1] ?? ''}row r="${r}"></${m[1] ?? ''}row>`, r))); copied = end; }
  return out.join('') + xml.slice(copied);
}

/** Asks the spreadsheet program to calculate everything again when it opens the file. */
function calculateOnOpen(book: string): string {
  const known = new RegExp(`<(${P})calcPr\\b[^>]*?(?:/>|>[\\s\\S]*?</\\1calcPr>)`).exec(book);
  if (known) return book.replace(known[0], () => `${without(opening(known[0]), 'fullCalcOnLoad').replace(/\s*\/?>$/, '')} fullCalcOnLoad="1"/>`);
  for (const name of ['definedNames', 'externalReferences', 'functionGroups', 'sheets']) {
    const m = new RegExp(`<(${P})${name}\\b[^>]*?(?:/>|>[\\s\\S]*?</\\1${name}>)`).exec(book);
    if (m) return `${book.slice(0, m.index + m[0].length)}<${m[1] ?? ''}calcPr fullCalcOnLoad="1"/>${book.slice(m.index + m[0].length)}`;
  }
  return book;
}

/** Excel keeps the order of calculation in a part of its own and rebuilds it when it is missing; an old one would not know the formulas we put back. */
function dropChain(zip: Parts, book: string) {
  const chain = relations(zip, book).filter(r => r.type.endsWith('/calcChain'));
  if (!chain.length) return;
  const drop = (path: string, name: string, gone: (tag: string) => boolean) => {
    if (zip[path]) zip[path] = strToU8(part(zip, path).replace(new RegExp(`<(${P})${name}\\b[^>]*?(?:/>|>\\s*</\\1${name}>)`, 'g'), t => (gone(t) ? '' : t)));
  };
  drop(relsOf(zip, book), 'Relationship', t => !!attr(t, 'Type')?.endsWith('/calcChain'));
  drop('[Content_Types].xml', 'Override', t => !!attr(t, 'PartName')?.toLowerCase().endsWith('/calcchain.xml'));
  for (const r of chain) delete zip[r.path];
}

/**
 * Puts formulas back in a copy of the file. Only the chosen cells and the saved results that depend on them change:
 * styles, charts, notes and all other parts stay byte for byte the same. Previews that do not calculate show the new
 * results too, and the spreadsheet program is asked to recalculate when it opens the file.
 */
export function putBack(file: Uint8Array, c: Changes): Uint8Array {
  const zip = unzipSync(file), paths = sheetPaths(zip), wanted = new Map<string, Map<number, Map<number, string>>>();
  for (const cell of new Set([...c.formulas.keys(), ...(c.values?.keys() ?? [])])) {
    const cut = cell.lastIndexOf('!'), sheet = cell.slice(0, cut), { r1, c1 } = box(cell.slice(cut + 1));
    if (!paths.get(sheet)) throw new Error(`Sheet not found for ${cell}.`);
    let rows = wanted.get(sheet); if (!rows) wanted.set(sheet, rows = new Map());
    let cols = rows.get(r1); if (!cols) rows.set(r1, cols = new Map());
    cols.set(c1, cell);
  }
  for (const [sheet, rows] of wanted) zip[paths.get(sheet)!] = strToU8(change(part(zip, paths.get(sheet)!), sheet, rows, c));
  const book = bookPath(zip);
  zip[book] = strToU8(calculateOnOpen(part(zip, book)));
  dropChain(zip, book);
  // Pictures are packed already.
  return zipSync(Object.fromEntries(Object.entries(zip).map(([p, d]) => [p, /\.(?:png|jpe?g|gif|mp4)$/i.test(p) ? [d, { level: 0 }] : d])) as Zippable, { level: 6 });
}

/** The copy, and what a second reading of it confirmed. */
export interface Saved { file: Uint8Array; /** formulas put back */ formulas: number; /** saved results brought up to date */ results: number; /** old results taken out, because nobody could calculate the new ones here */ removed: number; /** cells compared with the original and found the same */ same: number; /** a pivot table reads a cell that changed */ refresh: boolean }

/** A copy of the file with these formulas back and every result that depends on them brought up to date. The copy is opened again and compared with the original, cell by cell. */
export function save(file: Uint8Array, wb: Workbook, items: Overwritten[], before?: Workbook | null): Saved {
  const values = new Map(items.length ? measure(wb, items, undefined, before).values : []), place = (k: string) => k.slice(k.lastIndexOf('!') + 1);
  // Where every saved result was 0, all of them are written, or the copy would show some right results between the zeros.
  if (wb.zeros) for (const [k, c] of withResults(wb).cells) if ((c.formula || c.spill) && !values.has(k)) values.set(k, c.value);
  const formulas = new Map(items.map(f => [f.cell, f.formula]));
  const likes = new Map(items.flatMap(f => (f.typed === null && f.like && f.like.slice(0, f.like.lastIndexOf('!')) === f.cell.slice(0, f.cell.lastIndexOf('!')) ? [[f.cell, place(f.like)] as const] : [])));
  const write = () => putBack(file, { formulas, values, arrays: new Set(items.filter(f => f.array).map(f => f.cell)), likes });
  let copy = write(), again = readWorkbook(copy);
  // A text that does not come back letter for letter is left out, and the spreadsheet program fills it in.
  const garbled = [...values].filter(([k, v]) => typeof v === 'string' && again.cells.get(k)?.value !== v).map(([k]) => k);
  if (garbled.length) { for (const k of garbled) values.set(k, null); copy = write(); again = readWorkbook(copy); }
  const same = compare(wb, again, formulas, values), old = (k: string) => (wb.zeros ? 0 : wb.cells.get(k)?.value ?? null), rest = [...values].filter(([k]) => !formulas.has(k)), kept = rest.filter(([k, v]) => near(old(k), v)).length, removed = rest.filter(([k, v]) => v === null && old(k) !== null).length;
  const at = (k: string) => wb.cells.get(k), refresh = !!wb.pivots && [...values.keys()].some(k => { const c = at(k); return !!c && wb.pivots!.some(p => p.sheet === c.sheet && c.row >= p.r1 && c.row <= p.r2 && c.col >= p.c1 && c.col <= p.c2); });
  return { file: copy, formulas: formulas.size, results: rest.length - kept - removed, removed, same: same + kept, refresh };
}
export const corrected = (file: Uint8Array, wb: Workbook, items: Overwritten[], before?: Workbook | null) => save(file, wb, items, before).file;

const near = (a: Value, b: Value) => equal(a, b) || (typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) <= 1e-12 * Math.abs(b));
const equal = (a: Value, b: Value) => a === b || (isError(a) && isError(b) && a.error === b.error);
/** Every cell of the copy next to the same cell of the original. A copy that differs anywhere else is not handed out. */
function compare(wb: Workbook, copy: Workbook, formulas: ReadonlyMap<string, string>, values: ReadonlyMap<string, Value>): number {
  const stop = (k: string) => { throw new Error(`The copy differs from the file in ${k}.`); };
  let same = 0;
  for (const k of new Set([...wb.cells.keys(), ...copy.cells.keys(), ...formulas.keys()])) {
    const a = wb.cells.get(k), b = copy.cells.get(k), put = formulas.get(k), v = values.has(k) ? values.get(k)! : (a?.value ?? null);
    if ((b?.formula ?? null) !== (put ?? a?.formula ?? null)) stop(k);
    // A reader may show an empty text where nothing was saved; both mean that there is no result.
    if (!near(b?.value ?? null, v)) stop(k);
    if (put === undefined && !values.has(k)) same++;
  }
  if (wb.sheets.map(s => s.name).join('\n') !== copy.sheets.map(s => s.name).join('\n')) stop('its list of sheets');
  return same;
}
