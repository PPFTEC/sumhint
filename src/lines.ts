import { fromPattern, key, toPattern } from './refs';
import { isError, type Cell, type Workbook } from './workbook';

/** One place of a column or a row: a formula, or a number somebody typed. */
export interface Place {
  cell: Cell;
  /** the formula, written so that it is the same in every row it was copied to; null for a typed number */
  pattern: string | null;
  /** nothing stands right before it */
  opens?: true;
}
export type Way = 'column' | 'row';

type Lists = Map<string, Cell[]>;
const kept = new WeakMap<Workbook, Partial<Record<Way | 'sheet', Lists>>>();
/** All cells, sheet by sheet, column by column (`Sheet!3`) or row by row (`Sheet!12`), each list in order. */
export function linesOf(wb: Workbook, by: Way | 'sheet'): Lists {
  let all = kept.get(wb);
  if (!all) kept.set(wb, all = {});
  if (all[by]) return all[by];
  const out: Lists = all[by] = new Map();
  for (const c of wb.cells.values()) {
    const name = by === 'sheet' ? c.sheet : `${c.sheet}!${by === 'column' ? c.col : c.row}`, list = out.get(name);
    if (list) list.push(c); else out.set(name, [c]);
  }
  if (by !== 'sheet') for (const list of out.values()) list.sort((a, b) => (by === 'column' ? a.row - b.row : a.col - b.col));
  return out;
}

const patterns = new WeakMap<Cell, string>();
export function patternOf(c: Cell): string | null {
  if (!c.formula) return null;
  let p = patterns.get(c);
  if (p === undefined) patterns.set(c, p = toPattern(c.formula, c.row, c.col));
  return p;
}
/** The same, but $B$7 in row 7 counts as "this row": some people fix every address. */
export const looseOf = (c: Cell) => patternOf(c)!.replace(/⟦R(\d+)/g, (m, r: string) => (+r === c.row ? '⟦r0' : m)).replace(/C(\d+)⟧/g, (m, k: string) => (+k === c.col ? 'c0⟧' : m));
export const formulaAt = (pattern: string, c: Cell) => fromPattern(pattern, c.row, c.col);

const under = new WeakMap<Workbook, Map<string, Set<string>>>();
/** Cells hidden under a merged block. They are empty, but they do not end a list. */
export function covered(wb: Workbook, sheet: string): Set<string> {
  let all = under.get(wb);
  if (!all) under.set(wb, all = new Map());
  let out = all.get(sheet);
  if (!out) {
    all.set(sheet, out = new Set());
    for (const m of wb.sheets.find(s => s.name === sheet)?.merges ?? []) if ((m.r2 - m.r1 + 1) * (m.c2 - m.c1 + 1) <= 5000)
      for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) if (r > m.r1 || c > m.c1) out.add(key(sheet, r, c));
  }
  return out;
}

/** Unbroken stretches of numbers and formulas. A text or an empty cell ends a stretch. */
export function runs(wb: Workbook, line: Cell[], way: Way): Place[][] {
  const out: Place[][] = [], hidden = covered(wb, line[0]!.sheet), at = (c: Cell) => (way === 'column' ? c.row : c.col);
  let run: Place[] = [], last = 0;
  const close = () => { if (run.length) out.push(run); run = []; };
  for (const c of line) {
    let next = last + 1;
    while (next < at(c) && hidden.has(way === 'column' ? key(c.sheet, next, c.col) : key(c.sheet, c.row, next))) next++;
    if (next < at(c)) close();
    last = at(c);
    if (c.formula || (typeof c.value === 'number' && !c.spill)) run.push({ cell: c, pattern: patternOf(c), ...(run.length ? {} : { opens: true as const }) });
    else if (!c.spill && !isError(c.value) && !hidden.has(key(c.sheet, c.row, c.col))) close();
  }
  close();
  return out;
}

/** The formula that most of these places hold, and how many do. */
export function most(run: Place[]): { pattern: string; count: number } | null {
  const count = new Map<string, number>();
  let top: { pattern: string; count: number } | null = null;
  for (const { pattern } of run) if (pattern) count.set(pattern, (count.get(pattern) ?? 0) + 1);
  for (const [pattern, n] of count) if (!top || n > top.count) top = { pattern, count: n };
  return top;
}
