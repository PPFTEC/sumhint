import FormulaParser from 'fast-formula-parser';

/** + - * / ^ & and comparisons, the way a spreadsheet program does them, also on whole ranges. */
const FormulaError = (FormulaParser as any).FormulaError;

/** Two numbers that differ only in the last digits a computer keeps are the same number. */
export const close = (a: number, b: number) => a === b || Math.abs(a - b) < Math.abs(a) * 3.6e-15;

const NUMERIC = /^\s*[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?\s*%?\s*$/i;
/** "1,250", "$40", "3/4/2026" and "1 March" are numbers too, but which number depends on the language of the computer. That is refused, not guessed. */
const LOCAL = /^[\s$€£¥(+-]*\d[\d\s.,:/-]*[)\s%$€£¥]*(?:[ap]m)?$|\d.*\b(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)|\b(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec).*\d/i;
export function toNumber(v: any): number {
  if (v instanceof FormulaError) throw v;
  if (typeof v === 'number') return v;
  if (v == null) return 0;
  if (typeof v === 'boolean') return +v;
  if (typeof v === 'string' && !NUMERIC.test(v) && LOCAL.test(v)) throw new Error('a number written the way of one country');
  if (typeof v !== 'string' || !NUMERIC.test(v)) throw FormulaError.VALUE;
  return v.includes('%') ? parseFloat(v) / 100 : parseFloat(v);
}
export const toText = (v: any) => (v == null ? '' : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : typeof v === 'number' ? String(Number(v.toPrecision(15))).replace('e', 'E') : String(v));
const kind = (v: any) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);

/** "North" and "NORTH" are the same word, "a" and "á" are not. */
export const sameText = (a: string, b: string) => a === b || (a.length === b.length && a.toLowerCase() === b.toLowerCase());
const ORDER = new Intl.Collator('en', { sensitivity: 'accent' });

/** Below zero, zero or above zero. Numbers come before text, text before TRUE and FALSE; capitals do not matter. */
export function compare(a: any, b: any): number {
  if (a == null && b == null) return 0;
  if (a == null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
  if (b == null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  if (kind(a) !== kind(b)) return kind(a) - kind(b);
  if (typeof a === 'string') return sameText(a, b) ? 0 : ORDER.compare(a, b) || (a < b ? -1 : 1);
  if (typeof a === 'number' && close(a, b)) return 0;
  return a < b ? -1 : a > b ? 1 : 0;
}

function single(a: any, op: string, b: any): any {
  if (a instanceof FormulaError) return a;
  if (b instanceof FormulaError) return b;
  if (op === '&') return toText(a) + toText(b);
  if ('<>='.includes(op[0]!)) { const c = compare(a, b); return op === '=' ? c === 0 : op === '<>' ? c !== 0 : op === '<' ? c < 0 : op === '>' ? c > 0 : op === '<=' ? c <= 0 : c >= 0; }
  let x: number, y: number;
  try { x = toNumber(a); y = toNumber(b); } catch (e) { if (e instanceof FormulaError) return e; throw e; }
  // 0.3-0.2-0.1 has to be 0, or a control cell that compares two totals would show a difference that is not there.
  if (op === '+' || op === '-') { const z = op === '+' ? -y : y; return close(x, z) ? 0 : x - z; }
  if (op === '*') return x * y;
  if (op === '/') return y === 0 ? FormulaError.DIV0 : x / y;
  if (op !== '^') throw new Error(`operator ${op}`);
  const p = x ** y;
  return Number.isFinite(p) ? p : x === 0 ? FormulaError.DIV0 : FormulaError.NUM;
}

const grid = (v: any): any[][] => (Array.isArray(v) ? v : [[v]]);
/** Applies a calculation to every pair of cells; one row, one column or one value is repeated to fit. */
export function each(values: any[], fn: (...v: any[]) => any): any {
  if (!values.some(Array.isArray)) return fn(...values);
  const all = values.map(grid), rows = Math.max(...all.map(g => g.length)), cols = Math.max(...all.map(g => g[0]!.length));
  return Array.from({ length: rows }, (_, i) => Array.from({ length: cols }, (_x, j) => fn(...all.map(g => { const r = g[g.length === 1 ? 0 : i], c = r?.[r.length === 1 ? 0 : j]; return c === undefined ? FormulaError.NA : c; }))));
}

/** Replaces the operators of the parser library, which use only the first cell of a range and tell "a" from "A". */
export function install(parser: any, onRange: () => void) {
  const run = (values: any[], fn: (...v: any[]) => any) => { if (values.some(Array.isArray)) onRange(); return each(values, fn); };
  const number = (v: any, f: (n: number) => number) => { if (v instanceof FormulaError) return v; try { return f(toNumber(v)); } catch (e) { if (e instanceof FormulaError) return e; throw e; } };
  parser.utils._applyInfix = (a: any, op: string, b: any) => run([a.val, b.val], (x, y) => single(x, op, y));
  parser.utils._applyPrefix = (signs: string[], v: any) => { const minus = signs.filter(s => s === '-').length; return minus ? run([v], x => number(x, n => (minus % 2 ? -n : n))) : v; };
  parser.utils._applyPostfix = (v: any) => run([v], x => number(x, n => n / 100));
}
