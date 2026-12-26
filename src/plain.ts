import type { Table } from './parts';
import { AREA, numToCol, quoted } from './refs';
import type { Cell, Workbook } from './workbook';

/** A formula this engine does not claim to understand. The value saved in the file is used instead, and the screen says so. */
export class Unsupported extends Error {
  /** true when the formula also reads cells of this file that we cannot see */
  constructor(message: string, readonly hides = false) { super(message); }
}

type Place = Pick<Cell, 'sheet' | 'row' | 'col'>;
const WORD = String.raw`[A-Za-z_\\\u0080-\uFFFF][\w.\\?\u0080-\uFFFF]*`;
const IDENT = new RegExp(WORD, 'y');
const NUMBER = /\d[\d.]*(?:[eE][+-]?\d+)?/y;
/** Jan:Dec! */
const SPAN = new RegExp(`(${WORD}):(${WORD})!`, 'y');
const REFERENCE = new RegExp(`(?:${AREA})(?![\\w(])`, 'y');
const RELATIVE = /(?<![\w$'.\]])[A-Z]{1,3}\$?\d+(?![\w(])|\$[A-Z]{1,3}\d/;
const read = (re: RegExp, s: string, i: number) => { re.lastIndex = i; return re.exec(s); };

/** The parser library knows 2:3 and B:C but not $2:$3 and $B:$C. */
const lines = (ref: string) => (/^\$?(?:\d+|[A-Z]+):/.test(ref) ? ref.replace(/\$/g, '') : ref);

/** Index just after the closing quote. A doubled quote stays inside. */
function skipQuoted(f: string, start: number): number {
  const q = f[start];
  let i = start + 1;
  while (i < f.length && (f[i] !== q || f[i + 1] === q)) i += f[i] === q ? 2 : 1;
  return i + 1;
}

/** Index just after the closing bracket. In table references ' marks the next character as ordinary. */
function skipBrackets(f: string, start: number): number {
  let depth = 0;
  for (let i = start; i < f.length; i++) {
    if (f[i] === "'") i++;
    else if (f[i] === '[') depth++;
    else if (f[i] === ']' && --depth === 0) return i + 1;
  }
  throw new Unsupported('an unfinished table reference');
}

/**
 * Rewrites what a formula says in words as ordinary cell references: table columns, defined names, and the same
 * cell on several sheets. The original formula is kept for the screen and for the corrected copy.
 */
/** Names inside names can grow without end. No program allows a formula of more than 8,192 letters. */
const LONGEST = 100_000;
export function plain(wb: Workbook, cell: Place, formula: string, depth = 0): string {
  if (depth > 8) throw new Unsupported('names that refer to each other', true);
  const f = formula.replace(/_xl(?:fn|ws)\./g, '');
  let out = '', i = 0;
  while (i < f.length) {
    if (out.length > LONGEST) throw new Unsupported('a name that grows too long', true);
    const c = f[i]!;
    if (c === '"') {
      const end = skipQuoted(f, i);
      out += f.slice(i, end); i = end; continue;
    }
    if (c === "'") {
      const end = skipQuoted(f, i);
      if (f[end] !== '!') throw new Unsupported('a quoted word that is not a sheet');
      qualified(f.slice(i + 1, end - 1).replace(/''/g, "'"), end + 1); continue;
    }
    if (c === '[') throw new Unsupported('another file');
    if (c === '#' && f.startsWith('#REF!', i)) throw new Unsupported('a lost reference');
    const span = read(SPAN, f, i);
    if (span) { qualified(`${span[1]}:${span[2]}`, i + span[0].length); continue; }
    const ref = read(REFERENCE, f, i);
    if (ref && f[i + ref[0].length] !== '!') { out += lines(ref[0]); i += ref[0].length; continue; }
    const word = read(IDENT, f, i)?.[0] ?? read(NUMBER, f, i)?.[0];
    if (!word) { out += c; i++; continue; }
    const end = i + word.length, next = f[end];
    if (next === '!') { qualified(word, end + 1); continue; }
    if (next === '(' || /^\d/.test(word)) { out += word; i = end; continue; }
    const table = wb.tables?.find(t => t.name.toLowerCase() === word.toLowerCase());
    if (next === '[') {
      if (!table) throw new Unsupported(`table ${word}`, true);
      const close = skipBrackets(f, end);
      out += structured(f.slice(end + 1, close - 1), table, cell); i = close; continue;
    }
    out += named(word, cell.sheet) ?? (table ? structured('', table, cell) : word);
    i = end;
  }
  return out;

  /** What follows `Sheet!`, `'Two words'!` or `Jan:Dec!`. */
  function qualified(sheet: string, start: number) {
    if (sheet.includes('[')) throw new Unsupported('another file');
    const ref = read(REFERENCE, f, start)?.[0];
    if (!ref) {
      const word = read(IDENT, f, start)?.[0], value = word && named(word, sheet);
      if (!value) throw new Unsupported('an unknown name', true);
      out += value; i = start + word.length; return;
    }
    const area = lines(ref), [first, last] = sheet.split(':');
    if (last === undefined) out += `${quoted(sheet)}!${area}`;
    else {
      const order = wb.sheets.map(s => s.name.toLowerCase()), a = order.indexOf(first!.toLowerCase()), b = order.indexOf(last.toLowerCase());
      if (a < 0 || b < a) throw new Unsupported('an unknown sheet');
      out += wb.sheets.slice(a, b + 1).map(s => `${quoted(s.name)}!${area}`).join(',');
    }
    i = start + ref.length;
  }

  function named(word: string, sheet: string): string | null {
    const same = (wb.names ?? []).filter(n => n.name.toLowerCase() === word.toLowerCase());
    const n = same.find(x => x.sheet?.toLowerCase() === sheet.toLowerCase()) ?? same.find(x => !x.sheet);
    if (!n) return null;
    // A name written without $ means a different cell in every place where it is used.
    if (RELATIVE.test(n.ref.replace(/"[^"]*"/g, ''))) throw new Unsupported('a name with a relative reference', true);
    const value = plain(wb, cell, n.ref, depth + 1);
    return /^(?:'(?:[^']|'')+'!)\$[A-Z$\d:]+$/.test(value) ? value : `(${value})`;
  }
}

/** `[#This Row],[Price]`, `Price`, `[Jan]:[Mar]`, `#Totals` and so on, as cells. */
function structured(inner: string, t: Table, cell: Place): string {
  const parts: string[] = [];
  let spans = false;
  if (inner.startsWith('@')) { parts.push('#This Row'); inner = inner.slice(1); }
  if (!inner.startsWith('[')) { if (inner) parts.push(inner); }
  else for (let i = 0; i < inner.length;) {
    if (inner[i] !== '[') { if (inner[i] === ':') spans = true; i++; continue; }
    const end = skipBrackets(inner, i);
    parts.push(inner.slice(i + 1, end - 1)); i = end;
  }
  const first = t.r1 + t.headers, last = t.r2 - t.totals, rows: [number, number][] = [], columns: number[] = [];
  for (const p of parts) {
    const area = p.toLowerCase();
    if (area === '#all') rows.push([t.r1, t.r2]);
    else if (area === '#data') rows.push([first, last]);
    else if (area === '#headers') rows.push([t.r1, t.r1]);
    else if (area === '#totals') rows.push([t.r2, t.r2]);
    else if (area === '#this row') {
      if (cell.row < first || cell.row > last) throw new Unsupported('a table row from outside the table');
      rows.push([cell.row, cell.row]);
    } else {
      const name = p.replace(/'(.)/g, '$1').toLowerCase(), c = t.columns.findIndex(x => x.name.toLowerCase() === name);
      if (c < 0) throw new Unsupported(`table column ${p}`, true);
      columns.push(t.c1 + c);
    }
  }
  if (!rows.length) rows.push([first, last]);
  const r1 = Math.min(...rows.map(r => r[0])), r2 = Math.max(...rows.map(r => r[1]));
  const c1 = columns.length ? Math.min(...columns) : t.c1, c2 = !columns.length ? t.c2 : spans ? Math.max(...columns) : columns[0]!;
  const corner = (r: number, c: number) => `$${numToCol(c)}$${r}`;
  return `${quoted(t.sheet)}!${corner(r1, c1)}${r1 === r2 && c1 === c2 ? '' : `:${corner(r2, c2)}`}`;
}
