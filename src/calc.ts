import FormulaParser from 'fast-formula-parser';
import { COMPARED } from './compared';
import { dateFormat, FormulaError, functions, LISTS, OF_ONE, overLists, overRanges, subtotal, whenRange } from './functions';
import { firstRows, Growing } from './growing';
import { install, toNumber } from './operators';
import { plain, Unsupported } from './plain';
import { key, refsIn, type Ref } from './refs';
import { cellAt, isError, type Cell, type Sheet, type Value, type Workbook } from './workbook';

/** Answers that change by themselves, or that read cells the formula does not name. The saved value is kept for these. */
const VOLATILE = /\b(NOW|TODAY|RAND|RANDBETWEEN|RANDARRAY|OFFSET|INDIRECT|CELL|INFO)\s*\(/i;
/** What these read cannot be seen from the formula, so an effect that passes through them can be missed. */
const BLIND = /\b(?:OFFSET|INDIRECT)\s*\(|:\s*[A-Z][A-Z.]*\(|\)\s*:/i;
/** These work on whole ranges even in an ordinary formula. */
const ON_RANGES = /\b(?:SUMPRODUCT|LOOKUP|MMULT|AGGREGATE)\s*\(/i;
const code = (formula: string) => formula.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'/g, '""');

export const same = (a: Value, b: Value): boolean =>
  typeof a === 'number' && typeof b === 'number' ? Math.abs(a - b) <= 1e-7 * Math.max(1, Math.abs(a), Math.abs(b))
    : isError(a) || isError(b) ? isError(a) && isError(b) && a.error === b.error
    : (a ?? '') === (b ?? '');

export interface Calc {
  value(k: string): Value;
  /** cells this engine could not calculate; for these it used the value saved in the file */
  usedSaved: Set<string>;
}
export interface Options {
  /** calculate only these cells and trust the saved value of all others */
  only?: ReadonlySet<string>;
  /** calculate each cell from the values saved in the file, never from another new value */
  alone?: true;
  /** called after each calculated formula */
  tick?: () => void;
  /** changed cells that get an array formula */
  arrays?: ReadonlySet<string>;
}

const LEGIT = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NUM!', '#N/A']);
const toEngine = (v: Value | undefined) => (isError(v) ? new FormulaError(v.error) : v ?? null);

interface Hooks { cell(r: any): any; range(r: any): any; onRange(): void; visible(...a: any[]): any; aggregated(...a: any[]): any }
let current: Hooks, shared: any;
/** Building the parser costs more than calculating a small file, so there is one, and it asks whoever is calculating now. */
function parser(): any {
  if (shared) return shared;
  shared = new (FormulaParser as any)({
    functions: { ...functions, SUBTOTAL: (...a: any[]) => current.visible(...a), AGGREGATE: (...a: any[]) => current.aggregated(...a) },
    onCell: (r: any) => current.cell(r), onRange: (r: any) => current.range(r),
  });
  shared.funsPreserveRef.push('SUBTOTAL', 'AGGREGATE');
  install(shared, () => current.onRange());
  whenRange(() => current.onRange());
  const text = shared.functions.TEXT;
  shared.functions.TEXT = (v: any, f: any) => {
    const how = typeof f?.value === 'string' ? dateFormat(f.value) : f?.value;
    // A word stays a word, whatever the format says about numbers.
    if (typeof v?.value === 'string' && !/[@;]/.test(String(how))) try { toNumber(v.value); } catch (e) { if (e instanceof FormulaError) return v.value; throw e; }
    if (typeof how === 'string' && /[yd]|mmm/i.test(how.replace(/"[^"]*"|\\.|\[[^\]]*\]/g, '')) && (typeof v?.value === 'number' || v?.value == null) && (v?.value ?? 0) < 61) throw new Error('a day before March 1900');
    return text(v, { ...f, value: how });
  };
  for (const name of OF_ONE) shared.functions[name] = overRanges(shared.functions[name]);
  for (const name of Object.keys(shared.functions)) if (!COMPARED.has(name)) delete shared.functions[name];
  for (const [name, may] of Object.entries(LISTS)) shared.functions[name] = overLists(shared.functions[name], may);
  return shared;
}

/** Functions in a formula that this engine has no answer for, such as XIRR, LET or OFFSET, by the name a person knows. */
export function functionsNotKnown(formula: string): string[] {
  const names = [...code(formula.replace(/_xl(?:fn|ws)\.(?:_xlws\.)?/g, '')).matchAll(/([A-Za-z][\w.]*)\s*\(/g)].map(m => m[1]!.toUpperCase());
  return [...new Set(names.filter(n => !COMPARED.has(n) || VOLATILE.test(`${n}(`)))];
}

const grids = new WeakMap<Workbook, Map<string, any[][]>>();
/** The saved values by sheet, column and row. Looking every cell up by its address would take most of the time in a large file. */
function savedValues(wb: Workbook): Map<string, any[][]> {
  let all = grids.get(wb);
  if (!all) {
    grids.set(wb, all = new Map());
    for (const c of wb.cells.values()) { let s = all.get(c.sheet); if (!s) all.set(c.sheet, s = []); (s[c.col] ??= [])[c.row] = toEngine(c.value); }
  }
  return all;
}

interface Meaning { formula: string; /** null when the formula says something this engine does not know */ text: string | null; reads: Ref[]; /** it reads cells that cannot be seen from the formula, also when only a name it uses does so */ blind: boolean }
const meanings = new WeakMap<Cell, Meaning>();
const spelled = new WeakMap<Workbook, Map<string, Sheet>>();
/** Sheet names are the same in capitals and small letters. */
function sheetNamed(wb: Workbook, name: string): Sheet | undefined {
  let all = spelled.get(wb);
  if (!all) spelled.set(wb, all = new Map(wb.sheets.map(s => [s.name.toLowerCase(), s])));
  return all.get(name) ?? all.get(name.toLowerCase());
}

/** A formula in plain cell references, and the part of the sheets it reads that can hold something. Kept, because every typed number asks again. */
function meaning(wb: Workbook, c: Cell, formula: string): Meaning {
  const old = meanings.get(c);
  if (old?.formula === formula) return old;
  let text: string | null = null, hides = false;
  try { text = plain(wb, c, formula); } catch (e) { if (!(e instanceof Unsupported)) throw e; hides = e.hides; }
  const reads: Ref[] = [];
  for (const r of refsIn(text ?? formula, c.sheet)) {
    const s = sheetNamed(wb, r.sheet);
    if (s) reads.push({ sheet: s.name, r1: r.r1, c1: r.c1, r2: Math.min(r.r2, Math.max(s.rows, r.r1)), c2: Math.min(r.c2, Math.max(s.cols, r.c1)) });
  }
  const m = { formula, text, reads, blind: hides || BLIND.test(code(text ?? formula)) };
  if (formula === c.formula) meanings.set(c, m);
  return m;
}

/** The formulas of one column that still have to be calculated, from top to bottom. `next` skips the finished ones in one step. */
interface Queue { rows: number[]; keys: string[]; next: number[] }
function skip(q: Queue, from: number): number {
  let to = from;
  while (to < q.rows.length && q.next[to] !== to) to = q.next[to]!;
  for (let i = from; i < to;) { const n = q.next[i]!; q.next[i] = to; i = n; }
  return to;
}
function firstFrom(rows: number[], row: number): number {
  let a = 0, b = rows.length;
  while (a < b) { const m = (a + b) >> 1; if (rows[m]! < row) a = m + 1; else b = m; }
  return a;
}

/** Calculates cells on demand. `changes` puts a formula where something else stands now. */
export function calculate(wb: Workbook, changes: ReadonlyMap<string, string> = new Map(), { only, alone, tick, arrays }: Options = {}): Calc {
  const memo = new Map<string, Value>(), busy = new Set<string>(), usedSaved = new Set<string>();
  const saved = savedValues(wb), fresh = new Map<string, any[][]>(), queues = new Map<string, (Queue | undefined)[]>();
  const formulaOf = (k: string) => changes.get(k) ?? wb.cells.get(k)?.formula;
  const deepest = Math.max(1, ...wb.sheets.map(s => s.rows)), widest = Math.max(1, ...wb.sheets.map(s => s.cols));
  /** True when the saved value is not enough and the formula has to be calculated. */
  const open = (k: string, c: Cell) => !!alone || !only || only.has(k) || c.value === null;
  if (!alone) queue();

  function queue() {
    const lists = new Map<string, [number, string][][]>();
    const add = (k: string, c: Cell) => {
      if (!formulaOf(k) || !open(k, c)) return;
      let s = lists.get(c.sheet); if (!s) lists.set(c.sheet, s = []);
      const a = (!changes.has(k) && c.array) || { r1: c.row, r2: c.row, c1: c.col, c2: c.col };
      for (let j = a.c1; j <= a.c2; j++) for (let i = a.r1; i <= a.r2; i++) (s[j] ??= []).push([i, k]);
    };
    if (only && hasAllResults(wb)) for (const k of only) add(k, cellAt(wb, k));
    else { for (const [k, c] of wb.cells) add(k, c); for (const k of changes.keys()) if (!wb.cells.has(k)) add(k, cellAt(wb, k)); }
    for (const [sheet, cols] of lists) queues.set(sheet, cols.map(l => { l.sort((a, b) => a[0] - b[0]); return { rows: l.map(x => x[0]), keys: l.map(x => x[1]), next: l.map((_, i) => i) }; }));
  }
  /** Cells that have to be calculated before a formula that reads these places. */
  function waitsFor(reads: Ref[]): string[] {
    const out: string[] = [];
    for (const r of reads) {
      const cols = queues.get(r.sheet);
      if (cols) for (let j = r.c1; j <= r.c2; j++) {
        const q = cols[j];
        if (q) for (let i = skip(q, firstFrom(q.rows, r.r1)); i < q.rows.length && q.rows[i]! <= r.r2; i = skip(q, i + 1)) if (memo.has(q.keys[i]!)) q.next[i] = i + 1; else out.push(q.keys[i]!);
      }
    }
    return out;
  }
  function settle(k: string, sheet: string, row: number, col: number, v: Value) {
    memo.set(k, v);
    if (alone || v === wb.cells.get(k)?.value) return;
    let s = fresh.get(sheet); if (!s) fresh.set(sheet, s = []);
    (s[col] ??= [])[row] = toEngine(v);
  }

  // Outside an array formula a range next to an operator means "the cell in my row". That is refused, not guessed.
  let onRanges = false;
  /** Every cell of a range is ready before a formula reads it, so a range that is read again gives the same list, and its index can be kept. */
  const asked = new Set<string>(), kept = new Map<string, any[][]>(), started = new Map<string, { rows: number; more?: Growing }>();
  const hooks: Hooks = {
    cell: r => {
      const s = sheetNamed(wb, r.sheet);
      if (!s) return new FormulaError('#REF!');
      const n = fresh.get(s.name)?.[r.col]?.[r.row];
      return n !== undefined ? n : saved.get(s.name)?.[r.col]?.[r.row] ?? null;
    },
    range: r => {
      const s = sheetNamed(wb, r.sheet);
      if (!s) return new FormulaError('#REF!');
      // Empty cells at the end count for COUNTBLANK and keep two ranges the same size. Whole columns stop where the longest sheet stops.
      const { row: r1, col: c1 } = r.from, small = (r.to.row - r1 + 1) * (r.to.col - c1 + 1) <= 20000, r2 = small ? r.to.row : Math.max(r1, Math.min(r.to.row, deepest)), c2 = small ? r.to.col : Math.max(c1, Math.min(r.to.col, widest));
      const id = `${s.name}!${r1}:${c1}:${r2}:${c2}`, old = kept.get(id);
      if (old) return old;
      const was = saved.get(s.name), now = fresh.get(s.name), rows = r2 - r1 + 1, from = `${s.name}!${r1}:${c1}:${c2}`, start = started.get(from);
      const row = (i: number) => { const l: any[] = []; for (let j = c1; j <= c2; j++) { const n = now?.[j]?.[i]; l.push(n !== undefined ? n : was?.[j]?.[i] ?? null); } return l; };
      let out: any[][] = [];
      if (start && start.rows !== rows) {
        const g = start.more ??= new Growing(c2 - c1 + 1);
        while (g.rows.length < rows) g.add(row(r1 + g.rows.length));
        out = firstRows(g, rows);
      } else for (let i = r1; i <= r2; i++) out.push(row(i));
      if (!start) started.set(from, { rows });
      if (asked.has(id)) kept.set(id, out); else asked.add(id);
      return out;
    },
    onRange: () => { if (!onRanges) throw new Error('a calculation on a whole range'); },
    visible, aggregated,
  };

  /** Leaves out other subtotals, hidden rows, and errors, as asked. */
  function shown(ranges: any[], rows: (s: Sheet) => ReadonlySet<number> | null | undefined, nested: boolean, errors = false) {
    return ranges.map(a => {
      const from = a.ref?.from ?? a.ref, s = from && sheetNamed(wb, a.ref.sheet ?? from.sheet ?? '');
      if (!s) return a;
      const values: any[][] = Array.isArray(a.value) ? a.value : [[a.value]], hidden = rows(s);
      return { value: values.map((row, i) => row.map((v, j) => hidden?.has(from.row + i) || (nested && /\b(?:SUBTOTAL|AGGREGATE)\(/i.test(formulaOf(key(s.name, from.row + i, from.col + j)) ?? '')) || (errors && v instanceof FormulaError) ? null : v)) };
    });
  }
  /** Rows hidden by a filter are always left out; rows hidden by hand only with codes above 100. */
  function visible(which: any, ...ranges: any[]) { return subtotal(which.value, shown(ranges, s => (which.value > 100 || s.filtered ? s.hiddenRows : null), true)); }
  function aggregated(which: any, option: any, ...ranges: any[]) {
    const o = option.value ?? 0;
    if (which.value > 11) throw new Error('AGGREGATE with a position');
    return subtotal(which.value, shown(ranges, s => ([1, 3, 5, 7].includes(o) ? s.hiddenRows : null), o < 4, [2, 3, 6, 7].includes(o)));
  }

  /** What a formula gives: one value, or one for every cell an array formula fills. Null when this engine has no answer. */
  function evaluate(k: string, c: Cell, text: string, said: string): Value[][] | null {
    const area = c.array && !changes.has(k) ? c.array : null, high = area ? area.r2 - area.r1 + 1 : 1, wide = area ? area.c2 - area.c1 + 1 : 1, many = high > 1 || wide > 1;
    onRanges = !!area || !!arrays?.has(k) || ON_RANGES.test(said); current = hooks;
    let r: any;
    try { r = parser().parse(text, { row: c.row, col: c.col, sheet: c.sheet }, many); } catch { return null; }
    const rows: any[][] = many && Array.isArray(r) ? r : [[r]], out: Value[][] = [];
    for (let i = 0; i < high; i++) {
      const row = rows[rows.length === 1 ? 0 : i], line: Value[] = [];
      for (let j = 0; j < wide; j++) {
        const x = row ? (row.length === 1 ? row[0] : j < row.length ? row[j] : FormulaError.NA) : FormulaError.NA;
        if (x instanceof FormulaError ? !LEGIT.has(x.error) : x !== null && typeof x === 'object') return null;
        line.push(x instanceof FormulaError ? { error: x.error } : x ?? 0);
      }
      out.push(line);
    }
    return out;
  }

  /**
   * The parser cannot be called again while it is working, so every cell a formula reads is calculated first.
   * A list instead of recursion keeps long running balances from overflowing the stack.
   */
  function value(cell: string): Value {
    const todo = [wb.cells.get(cell)?.spill ?? cell];
    while (todo.length) {
      const k = todo[todo.length - 1]!;
      if (memo.has(k)) { todo.pop(); continue; }
      const c = cellAt(wb, k), formula = formulaOf(k);
      if (!formula || !open(k, c)) { memo.set(k, c.value); todo.pop(); continue; }
      const m = meaning(wb, c, formula);
      if (!busy.has(k)) {
        busy.add(k);
        let ready = true;
        if (m.text !== null && !alone) for (const d of waitsFor(m.reads)) {
          if (busy.has(d)) { const x = cellAt(wb, d); usedSaved.add(d); settle(d, x.sheet, x.row, x.col, x.value); } // a circle
          else { todo.push(d); ready = false; }
        }
        if (!ready) continue;
      }
      const said = code(m.text ?? formula), got = m.text === null || usedSaved.has(k) || m.blind || VOLATILE.test(said) ? null : evaluate(k, c, m.text, said);
      if (!got) { usedSaved.add(k); settle(k, c.sheet, c.row, c.col, c.value); }
      else got.forEach((line, i) => line.forEach((v, j) => settle(i || j ? key(c.sheet, c.row + i, c.col + j) : k, c.sheet, c.row + i, c.col + j, v)));
      busy.delete(k); todo.pop(); tick?.();
    }
    return memo.get(cell) ?? wb.cells.get(cell)?.value ?? null;
  }
  return { value, usedSaved };
}

const complete = new WeakMap<Workbook, boolean>();
/** Some programs save formulas without their results. Then nothing can be taken from the file as already known. */
export function hasAllResults(wb: Workbook): boolean {
  let all = complete.get(wb);
  if (all === undefined) {
    all = true;
    for (const c of wb.cells.values()) if (c.formula && c.value === null) { all = false; break; }
    complete.set(wb, all);
  }
  return all;
}

export interface Readers { /** formulas that read this cell directly */ of(k: string): string[]; /** formulas whose sources cannot be seen */ blind: string[] }
const known = new WeakMap<Workbook, Readers>();
const SMALL = 64;

/** Which cells read which. Long ranges are kept as ranges, so a column of running totals does not fill the memory. */
export function readers(wb: Workbook): Readers {
  const old = known.get(wb);
  if (old) return old;
  const direct = new Map<string, string[]>(), wide = new Map<string, { r1: number; r2: number; k: string }[]>(), blind: string[] = [];
  const add = <T>(to: Map<string, T[]>, at: string, x: T) => { const l = to.get(at); if (l) l.push(x); else to.set(at, [x]); };
  for (const [k, c] of wb.cells) {
    if (!c.formula) continue;
    if (c.array) for (let i = c.array.r1; i <= c.array.r2; i++) for (let j = c.array.c1; j <= c.array.c2; j++) if (i !== c.row || j !== c.col) add(direct, k, key(c.sheet, i, j));
    const m = meaning(wb, c, c.formula);
    if (m.blind) blind.push(k);
    for (const r of m.reads) {
      if ((r.r2 - r.r1 + 1) * (r.c2 - r.c1 + 1) <= SMALL) { for (let i = r.r1; i <= r.r2; i++) for (let j = r.c1; j <= r.c2; j++) add(direct, key(r.sheet, i, j), k); }
      else for (let j = r.c1; j <= r.c2; j++) add(wide, `${r.sheet}!${j}`, { r1: r.r1, r2: r.r2, k });
    }
  }
  const out: Readers = {
    blind,
    of(k) {
      const c = wb.cells.get(k), far = c && wide.get(`${c.sheet}!${c.col}`), near = direct.get(k) ?? [];
      return far ? [...near, ...far.filter(r => c.row >= r.r1 && c.row <= r.r2).map(r => r.k)] : near;
    },
  };
  known.set(wb, out);
  return out;
}
