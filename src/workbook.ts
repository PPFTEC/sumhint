import * as XLSX from 'xlsx';
import { forReader, links, open, part, pivotSources, readTables, sharedFormulas, sheetPaths, whatIfs, type Table } from './parts';
import { box, fromPattern, key, refsIn, toPattern, type Box, type Ref } from './refs';

/** An error a cell shows, such as #DIV/0!. It is a value of its own, never a number. */
export interface CellError { error: string }
export type Value = number | string | boolean | null | CellError;
export const isError = (v: Value | undefined): v is CellError => typeof v === 'object' && v !== null;

export interface Cell {
  sheet: string; row: number; col: number; value: Value; formula?: string;
  /** number format, when it is not the general one */
  format?: string;
  /** the formula works on whole ranges ({=...} in Excel) and fills this area */
  array?: Box;
  /** filled by the array formula in this other cell, so it is not typed */
  spill?: string;
  /** the comment somebody left on the cell */
  note?: string;
}
export interface Sheet { name: string; rows: number; cols: number; hidden?: true; merges?: Box[]; hiddenRows?: Set<number>; hiddenCols?: Set<number>; /** a filter is on, so hidden rows are filtered rows */ filtered?: true }
export interface Name { name: string; ref: string; /** set when the name belongs to one sheet only */ sheet?: string }
export interface Workbook { sheets: Sheet[]; cells: Map<string, Cell>; tables?: Table[]; names?: Name[]; date1904?: boolean; /** every formula was saved with the result 0, which means: not calculated */ zeros?: true; /** the areas that pivot tables read */ pivots?: Ref[]; /** the other files it reads, in the order of [1], [2] */ links?: string[] }

/** The cell at this address, or an empty one: an emptied cell is not in the file any more. */
export function cellAt(wb: Workbook, k: string): Cell {
  const c = wb.cells.get(k);
  if (c) return c;
  const cut = k.lastIndexOf('!'), b = box(k.slice(cut + 1));
  return { sheet: k.slice(0, cut), row: b.r1, col: b.c1, value: null };
}

const ERRORS: Record<number, string> = { 0x00: '#NULL!', 0x07: '#DIV/0!', 0x0f: '#VALUE!', 0x17: '#REF!', 0x1d: '#NAME?', 0x24: '#NUM!', 0x2a: '#N/A', 0x2b: '#GETTING_DATA' };

/** Some libraries write =a1*b1 where a spreadsheet program writes A1*B1. */
const tidy = (f: string) => !/^=|[a-z]/.test(f) ? f : f.replace(/^=/, '').split(/("(?:[^"]|"")*"|'(?:[^']|'')*'|\[[^\]]*\])/)
  .map((p, i) => (i % 2 ? p : p.replace(/(?<![\w.$])\$?[a-z]{1,3}\$?\d+(?![\w(.!])|(?<![\w.$:])\$?[a-z]{1,3}:\$?[a-z]{1,3}(?![\w(!:])/gi, x => x.toUpperCase()))).join('');
/** The shared formula of one cell, as it reads in another. */
const move = (formula: string, from: string, to: string) => { const a = box(from), b = box(to); return fromPattern(toPattern(formula, a.r1, a.c1), b.r1, b.c1); };
/** The program puts "Name:" on the first line of a comment by itself. */
const comment = (list: { a?: string; t?: string }[] | undefined) => (list ?? []).map(c => (c.t ?? '').replace(c.a ? new RegExp(`^\\s*${c.a.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}:\\s*`) : /^$/, '').replace(/\s+/g, ' ').trim()).filter(Boolean).join(' / ');

/** Reads an .xlsx file in memory. Nothing is sent anywhere. */
export function readWorkbook(data: Uint8Array): Workbook {
  // The reader would accept any text as a one-column sheet, and an empty answer would then look like a clean file.
  if (data[0] !== 0x50 || data[1] !== 0x4b) throw new Error('Not an .xlsx file.');
  const zip = open(data), shared = sharedFormulas(zip, move);
  const wb = XLSX.read(forReader(zip), { type: 'array', dense: true, cellFormula: true, sheetStubs: true, cellHTML: false, cellText: false, cellNF: true, cellStyles: true, xlfn: true });
  const about = wb.Workbook ?? {}, out: Workbook = { sheets: [], cells: new Map(), tables: readTables(zip), names: [], ...(about.WBProps?.date1904 ? { date1904: true } : {}) };
  wb.SheetNames.forEach((name, at) => {
    const ws = wb.Sheets[name] ?? {}, sheet: Sheet = { name, rows: 0, cols: 0 };
    // A sheet that holds only a chart has no cells. One that has them but was not read must not look empty.
    const path = wb.Sheets[name] ? '' : sheetPaths(zip).get(name) ?? '';
    if (zip[path] && /<(?:[\w.-]+:)?sheetData\b/.test(part(zip, path))) throw new Error(`${name} was not read.`);
    // Only cells that exist are visited: one formatted cell in the last row of a sheet must not cost a million steps.
    ((ws as any)['!data'] as (XLSX.CellObject | undefined)[][] | undefined)?.forEach((row, r) => row?.forEach((cell, c) => {
      const empty = cell?.v === undefined || cell.t === 'z'; // the reader writes 0 where a formula was saved without its result
      if (!cell || (empty && !cell.f)) return;
      const value: Value = empty ? null : cell.t === 'e' ? { error: ERRORS[cell.v as number] ?? '#VALUE!' } : cell.v instanceof Date ? null : ((cell.v ?? null) as Value);
      sheet.rows = Math.max(sheet.rows, r + 1); sheet.cols = Math.max(sheet.cols, c + 1);
      const area = cell.F ? box(cell.F) : null, k = key(name, r + 1, c + 1), note = comment(cell.c);
      out.cells.set(k, {
        sheet: name, row: r + 1, col: c + 1, value, ...(note ? { note } : {}),
        ...(cell.f ? { formula: tidy(shared.get(k) ?? cell.f), ...(area ? { array: area } : {}) } : area ? { spill: key(name, area.r1, area.c1) } : {}), ...(cell.z && cell.z !== 'General' ? { format: String(cell.z) } : {}),
      });
    }));
    if (about.Sheets?.[at]?.Hidden) sheet.hidden = true;
    if (ws['!merges']?.length) sheet.merges = ws['!merges'].map(m => ({ r1: m.s.r + 1, c1: m.s.c + 1, r2: m.e.r + 1, c2: m.e.c + 1 }));
    const gone = (list: ({ hidden?: boolean } | undefined)[] | undefined) => new Set((list ?? []).flatMap((x, i) => (x?.hidden ? [i + 1] : [])));
    const rows = gone(ws['!rows']), cols = gone(ws['!cols']);
    if (rows.size) sheet.hiddenRows = rows;
    if (ws['!autofilter'] || out.tables!.some(t => t.sheet === name)) sheet.filtered = true;
    if (cols.size) sheet.hiddenCols = cols;
    out.sheets.push(sheet);
  });
  for (const t of whatIfs(zip)) for (let r = t.area.r1; r <= t.area.r2; r++) for (let c = t.area.c1; c <= t.area.c2; c++) { const x = out.cells.get(key(t.sheet, r, c)); if (x && !x.formula) x.formula = t.says(r, c); }
  const other = links(zip);
  if (other.length) out.links = other;
  // Some libraries write 0 as the result of every formula. That is not a result.
  const worked = [...out.cells.values()].filter(c => c.formula || c.spill);
  if (worked.length > 2 && worked.every(c => c.value === 0)) { out.zeros = true; for (const c of worked) c.value = null; }
  for (const n of about.Names ?? []) if (!n.Name.startsWith('_xlnm')) out.names!.push({ name: n.Name, ref: n.Ref, ...(n.Sheet != null ? { sheet: wb.SheetNames[n.Sheet]! } : {}) });
  const pivots = pivotSources(zip).flatMap(({ sheet, ref, name }): Ref[] => {
    if (ref) return [{ sheet: sheet ?? wb.SheetNames[0]!, ...box(ref) }];
    const same = (x: { name: string }) => x.name.toLowerCase() === name?.toLowerCase(), t = out.tables!.find(same), n = out.names!.find(same);
    return t ? [{ sheet: t.sheet, r1: t.r1, c1: t.c1, r2: t.r2, c2: t.c2 }] : n ? refsIn(n.ref, wb.SheetNames[0]!) : [];
  });
  if (pivots.length) out.pivots = pivots;
  return out;
}
