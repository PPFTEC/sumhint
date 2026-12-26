import FormulaParser from 'fast-formula-parser';
const FormulaError = (FormulaParser as any).FormulaError;

const DIGITS = /^\s*[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?\s*$/i;
/** Equal values have the same name here: capitals do not matter, and a number counts with the 15 digits a spreadsheet keeps. */
export const nameOf = (v: any) => (typeof v === 'number' ? `n${v.toPrecision(15)}` : typeof v === 'string' ? `s${v.toLowerCase()}` : `b${v}`);
/** For a condition, "4010" kept as text is still account 4010. For a lookup it is not. */
const looseName = (v: any) => nameOf(typeof v === 'string' && DIGITS.test(v) ? Number(v) : v);
export const isNumberText = (t: string) => DIGITS.test(t);

export type Way = 'exact' | 'loose';
/** Where each value of a list stands. It can be made longer without starting again. */
export class Places {
  private at = new Map<string, number[]>(); private done = 0;
  constructor(private way: Way) {}
  learn(values: any[]) {
    const name = this.way === 'exact' ? nameOf : looseName;
    for (; this.done < values.length; this.done++) { const v = values[this.done]; if (v == null || v instanceof FormulaError) continue; const n = name(v), l = this.at.get(n); if (l) l.push(this.done); else this.at.set(n, [this.done]); }
  }
  /** Positions of this value among the first `size` values. */
  of(name: string, size: number): number[] {
    const l = this.at.get(name) ?? [];
    if (!l.length || l[l.length - 1]! < size) return l;
    let a = 0, b = l.length;
    while (a < b) { const m = (a + b) >> 1; if (l[m]! < size) a = m + 1; else b = m; }
    return l.slice(0, a);
  }
}

/** A range that gets longer from one formula to the next, as in SUM(D$2:D3), SUM(D$2:D4). What was read once is not read and added up again. */
export class Growing {
  readonly rows: any[][] = []; readonly values: any[] = []; readonly index: Partial<Record<Way, Places>> = {}; uses = 0;
  /** after each row, everything from the first row on */
  private sum = [0]; private count = [0]; private most = [-Infinity]; private least = [Infinity];
  private error: any = null; private errorRow = Infinity;
  constructor(readonly wide: number) {}
  add(row: any[]) {
    let s = this.sum.at(-1)!, n = this.count.at(-1)!, hi = this.most.at(-1)!, lo = this.least.at(-1)!;
    for (const v of row) {
      if (typeof v === 'number') { s += v; n++; if (v > hi) hi = v; if (v < lo) lo = v; }
      else if (v instanceof FormulaError && !this.error) { this.error = v; this.errorRow = this.rows.length; }
      this.values.push(v);
    }
    this.rows.push(row); this.sum.push(s); this.count.push(n); this.most.push(hi); this.least.push(lo);
  }
  /** What the numbers in the first rows come to. An error among them is the answer. */
  first(rows: number): { sum: number; count: number; most: number; least: number } {
    if (this.errorRow < rows) throw this.error;
    return { sum: this.sum[rows]!, count: this.count[rows]!, most: this.most[rows]!, least: this.least[rows]! };
  }
}
/** The first rows of a growing range. */
export interface Part { of: Growing; rows: number }
const parts = new WeakMap<any[], Part>();
export const partOf = (grid: any): Part | undefined => (Array.isArray(grid) ? parts.get(grid) : undefined);
export function firstRows(g: Growing, rows: number): any[][] { const out = g.rows.slice(0, rows); parts.set(out, { of: g, rows }); return out; }
export const markPart = (list: any[], p: Part) => { parts.set(list, p); return list; };
