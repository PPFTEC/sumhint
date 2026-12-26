import { calculate, hasAllResults, readers, same, type Calc } from './calc';
import type { Overwritten } from './find';
import { linesOf, patternOf } from './lines';
import { key, toPattern } from './refs';
import { cellAt, isError, type Value, type Workbook } from './workbook';

export interface Effect { cell: string; now: Value; restored: Value; /** null when one of the two is text or an error */ difference: number | null; /** it only says something about an amount, such as a share, a check or "Within the limit" */ about?: true }
/** A final result this engine cannot vouch for, and the first cell on the way where it lost the thread. */
export interface Lost { cell: string; because: string }
export interface Impact {
  restored: Value; changed: number;
  /** final results that change, the biggest change first. Every formula on the way gives here what the file shows. */
  results: Effect[];
  /** final results that may change, but on the way there is a formula that cannot be calculated here or gives something else than the file shows */
  lost: Lost[];
  reliable: boolean;
  /** every cell that changes, with its new value; null where the new value is not known */
  values: Map<string, Value>;
  /** every cell that depends on these, and the cell from which it was reached first */
  from: Map<string, string | null>;
}
/** The way from the typed number to this cell. A running balance of 20,000 days has 20,000 of them, so no path is written out before somebody asks. */
export function pathTo(i: Pick<Impact, 'from'>, cell: string): string[] {
  const path: string[] = [];
  for (let c: string | null | undefined = cell; c; c = i.from.get(c)) path.push(c);
  return path.reverse();
}

/** Every cell that depends on these, nearest first, and where each one was reached from. */
export function downstream(wb: Workbook, start: string[]): Map<string, string | null> {
  const next = readers(wb), from = new Map<string, string | null>(start.map(k => [k, null])), queue = [...from.keys()];
  for (let q = 0; q < queue.length; q++) for (const n of next.of(queue[q]!)) if (!from.has(n)) { from.set(n, queue[q]!); queue.push(n); }
  return from;
}

const filled = new WeakMap<Workbook, Workbook>();
/** Some programs save formulas without their results. Then the results are calculated here first, so that there is something to compare with. */
export function withResults(wb: Workbook): Workbook {
  if (hasAllResults(wb)) return wb;
  let out = filled.get(wb);
  if (!out) {
    const calc = calculate(wb, new Map(), { only: new Set() }), cells = new Map(wb.cells), open = [...wb.cells].filter(([, c]) => (c.formula || c.spill) && c.value === null);
    for (const [k, c] of open) cells.set(k, { ...c, value: calc.value(k) });
    const dark = downstream(wb, open.filter(([k, c]) => calc.usedSaved.has(c.spill ?? k)).map(([k]) => k));
    for (const k of dark.keys()) cells.set(k, { ...wb.cells.get(k)! });
    filled.set(wb, out = { ...wb, cells });
  }
  return out;
}

const proofs = new WeakMap<Workbook, { calc: Calc; known: Map<string, boolean> }>();
/** True when this engine gets for this cell what the file shows, starting from the other values saved in the file. */
export function vouch(wb: Workbook, k: string, tick?: () => void): boolean {
  let p = proofs.get(wb);
  if (!p) proofs.set(wb, p = { calc: calculate(wb, new Map(), { alone: true }), known: new Map() });
  let ok = p.known.get(k);
  if (ok === undefined) {
    const c = wb.cells.get(k);
    ok = !c || !(c.formula || c.spill) || (c.value !== null && same(p.calc.value(k), c.value) && !p.calc.usedSaved.has(c.spill ?? k));
    p.known.set(k, ok); tick?.();
  }
  return ok;
}

/** The nearest cells that hold the formula we put back, up to ten on each side of its column and of its row. */
function kin(wb: Workbook, i: Overwritten): Set<string> {
  const c = cellAt(wb, i.cell), p = toPattern(i.formula, c.row, c.col), out = new Set<string>(i.like ? [i.like] : []);
  for (const way of ['column', 'row'] as const) {
    const at = way === 'column' ? c.row : c.col, line = linesOf(wb, way).get(`${c.sheet}!${way === 'column' ? c.col : c.row}`) ?? [], start = line.findIndex(x => (way === 'column' ? x.row : x.col) >= at);
    for (const step of [-1, 1]) for (let j = start < 0 ? line.length - 1 : step < 0 ? start - 1 : start, found = 0, looked = 0; line[j] && found < 10 && looked < 60; j += step, looked++) if (patternOf(line[j]!) === p) { out.add(key(line[j]!.sheet, line[j]!.row, line[j]!.col)); found++; }
  }
  return out;
}

const outer = /^\s*(ROUND|ROUNDUP|ROUNDDOWN|IFERROR|IF)\((.*)\)\s*$/is;
/** The parts of a formula between its outermost commas. */
function pieces(f: string): string[] {
  const out = ['']; let depth = 0;
  for (const m of f.matchAll(/"(?:[^"]|"")*"|'(?:[^']|'')*'|[\s\S]/g)) { const t = m[0]; if (t === '(' || t === '{') depth++; if (t === ')' || t === '}') depth--; if ((t === ',' || t === ';') && !depth) out.push(''); else out[out.length - 1] += t; }
  return out;
}
/** A share, an average per month, a rank or a count: a number that says something about an amount and is not that amount moved on. */
function onlyDescribes(f: string): boolean {
  const m = outer.exec(f), name = m?.[1]!.toUpperCase();
  if (m && !/\)[^()]*\(/.test(f.replace(/\([^()]*\)/g, '').replace(outer, ''))) {
    const parts = pieces(m[2]!);
    if (parts.length > 1) {
      if (name !== 'IF') return onlyDescribes(parts[0]!);
      const ways = parts.slice(1).map(p => (/^\s*(?:-?[\d.]+%?|"[^"]*")?\s*$/.test(p) ? null : onlyDescribes(p)));
      return ways.includes(true) && !ways.includes(false);
    }
  }
  if (/^\s*(?:_xlfn\.)?(?:RANK(?:\.EQ|\.AVG)?|PERCENTRANK(?:\.INC|\.EXC)?|MATCH|COUNTIFS?|COUNT)\((?:[^()]|\([^()]*\))*\)\s*$/i.test(f)) return true;
  let depth = 0, ratio = false;
  for (const t of f.match(/"(?:[^"]|"")*"|'(?:[^']|'')*'|[\s\S]/g) ?? []) { if (t === '(') depth++; else if (t === ')') depth--; else if (!depth && t === '/') ratio = true; else if (!depth && /[+&<>=-]/.test(t)) return false; }
  return ratio;
}
const SIDE = String.raw`(?:(?:SUM|SUMIFS?|SUBTOTAL)\([^()]*\)|[^()+*/&<>=]+)`, LESS = new RegExp(`^${SIDE}-${SIDE}$`, 'i');
/** A cell that must show 0, such as =Total-Ledger!B9 or =ROUND(Total-SUM(Ledger!B2:B8),2). */
const mustBeZero = (f: string, now: Value, after: Value) => {
  const plain = f.replace(/'(?:[^']|'')*'!/g, ''), inner = /^\s*ROUND\((.*),\s*\d+\s*\)\s*$/is.exec(plain)?.[1] ?? plain;
  return LESS.test(inner) && [now, after].some(v => typeof v === 'number' && Math.abs(v) < 1e-6);
};

/** Puts the formula back, recalculates what depends on it, and follows the change to the final results. `before` is an earlier version of the file. */
export function measure(file: Workbook, items: Overwritten[], tick?: () => void, before?: Workbook | null): Impact {
  const wb = withResults(file), changes = new Map(items.map(i => [i.cell, i.formula])), from = downstream(wb, [...changes.keys()]), next = readers(wb);
  const after = calculate(wb, changes, { only: new Set(from.keys()), arrays: new Set(items.filter(i => i.array).map(i => i.cell)), ...(tick ? { tick } : {}) });
  for (const k of from.keys()) after.value(k);
  const bad = [...from.keys()].filter(k => after.usedSaved.has(wb.cells.get(k)?.spill ?? k) || (!changes.has(k) && !vouch(wb, k, tick)));
  // The formula we put back has no saved result to compare with, but the same formula in the cells next to it has one, and so has the earlier version.
  for (const i of items) if ([...kin(wb, i)].some(k => !vouch(wb, k)) || (i.basis === 'earlier version' && before && !vouch(before, i.cell))) bad.push(i.cell);
  const dark = downstream(wb, bad), results: Effect[] = [], lost: Lost[] = [], values = new Map<string, Value>(), known = new Map<string, boolean>();
  /** Does the change go on from here as an amount? A text, a share, an average or an unchanged check only says something about it, and then the amount itself is the result. */
  const goesOn = (k: string): boolean => {
    let out = known.get(k);
    if (out === undefined) { known.set(k, false); known.set(k, out = next.of(k).some(r => !dark.has(r) && !says(r))); }
    return out;
  };
  const says = (r: string): boolean => {
    const c = cellAt(wb, r), v = after.value(r);
    if (changes.has(r) || same(c.value, v)) return true;
    if (isError(v) || isError(c.value)) return false;
    if (typeof v !== 'number' || typeof c.value !== 'number') return true;
    return !!c.formula && (onlyDescribes(c.formula) || mustBeZero(c.formula, c.value, v)) && !goesOn(r);
  };
  const first = new Map<string, string>(); // where the thread was lost
  for (const [k, p] of dark) first.set(k, p === null ? k : first.get(p)!);
  let changed = 0;
  for (const k of from.keys()) {
    const now = cellAt(wb, k).value, restored = after.value(k);
    if (dark.has(k)) {
      values.set(k, null);
      if (!next.of(k).length) lost.push({ cell: k, because: first.get(k)! });
      continue;
    }
    const equal = same(now, restored);
    if (changes.has(k) || !equal) values.set(k, restored); // also when the typed number happens to be right: the copy needs a saved result
    if (equal) continue;
    changed++;
    if (goesOn(k)) continue;
    results.push({ cell: k, now, restored, difference: typeof restored === 'number' && (typeof now === 'number' || now === null) ? restored - (now ?? 0) : null, ...(!changes.has(k) && says(k) ? { about: true as const } : {}) });
  }
  // An error that appears or disappears matters more than any amount; what only says something about an amount comes after all amounts, a text last.
  // Of two equal changes the farther one is the result: the end of the year, not the running total of the month.
  const kind = (e: Effect) => (isError(e.now) || isError(e.restored) ? 3 : e.difference === null ? 0 : e.about ? 1 : 2), size = (e: Effect) => Math.abs(e.difference ?? 0), order = new Map(results.map((e, i) => [e, i]));
  results.sort((x, y) => { const a = size(x), b = size(y); return kind(y) - kind(x) || (Math.abs(a - b) <= 1e-9 * Math.max(a, b) ? order.get(y)! - order.get(x)! : b - a); });
  return { restored: dark.has(items[0]!.cell) ? null : after.value(items[0]!.cell), changed, results, lost, reliable: !dark.size, values, from };
}
