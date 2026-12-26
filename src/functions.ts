import FormulaParser from 'fast-formula-parser';
import { isNumberText, markPart, nameOf, partOf, Places, type Part, type Way } from './growing';
import { compare, each, sameText, toNumber, toText } from './operators';
import { firstPlace, form } from './wildcards';

/** Functions that budgets use and the parser library leaves out or answers differently from a spreadsheet program. */
export const FormulaError = (FormulaParser as any).FormulaError;
/** The library hands an empty cell on as an object, and LEN then counts the letters of "[object Object]". */
const { FormulaHelpers: H, Types } = FormulaParser as any, accept = H.accept.bind(H);
H.accept = (p: any, type: any = null, ...rest: any[]) => {
  const t = Array.isArray(type) ? type[0] : type;
  return p !== null && typeof p === 'object' && 'value' in p && p.value == null && !p.omitted ? (t === Types.STRING ? '' : t === Types.NUMBER ? 0 : t === Types.BOOLEAN ? false : null) : accept(p, type, ...rest);
};
type Arg = { value: any; isArray?: boolean; isRangeRef?: boolean; isCellRef?: boolean; omitted?: boolean } | undefined;

/** What was already worked out about a range. A range that many formulas read is the same list every time. */
interface Known { all?: any[]; uses: number; index: Partial<Record<Way, Places>> }
const known = new WeakMap<any[], Known>();
const about = (grid: any[]): Known => { let k = known.get(grid); if (!k) known.set(grid, k = { uses: 0, index: {} }); return k; };
const list = (grid: any[]): any[] => { const k = about(grid), p = partOf(grid); return (k.all ??= p ? markPart(p.of.values.slice(0, p.rows * p.of.wide), p) : grid.flat(Infinity)); };
/** Where the values with this name stand in a list. Known when the list is read for the third time; before that, reading it once is cheaper. */
function placesIn(values: any[], way: Way): ((name: string) => number[]) | null {
  const p = partOf(values), k = p ? p.of : about(values), all = p ? p.of.values : values;
  if (!k.index[way] && ++k.uses > 2) k.index[way] = new Places(way);
  const index = k.index[way];
  if (!index) return null;
  index.learn(all);
  return name => index.of(name, values.length);
}
let onRange = () => {};
/** What to do when a formula works on a whole range. The calculator says no when the formula is an ordinary one. */
export const whenRange = (f: () => void) => { onRange = f; };

/** (A1:A3,C1) is several areas at once. */
const areas = (v: any): any[] | null => (v !== null && typeof v === 'object' && !(v instanceof FormulaError) && Array.isArray(v.data) ? v.data : null);
const flat = (a: Arg): any[] => (a == null || a.omitted ? [] : Array.isArray(a.value) ? list(a.value) : areas(a.value)?.flat(Infinity) ?? [a.value]);
const refuse = (why: string): never => { throw new Error(why); };
const one = (a: Arg, otherwise?: any) => { const l = flat(a), v = l[0]; if (l.length > 1) refuse('a list where one value belongs'); if (v instanceof FormulaError) throw v; return v ?? otherwise; };
const num = (a: Arg, otherwise = 0): number => toNumber(one(a, otherwise));
/** Written in the formula itself or calculated there, not read from a cell. */
const direct = (a: Arg) => !!a && !a.omitted && !a.isRangeRef && !a.isCellRef && !Array.isArray(a.value) && !areas(a.value);
/** Numbers in the arguments. An error anywhere becomes the answer, as in a spreadsheet. TRUE and "5" count only when written in the formula. */
const nums = (args: Arg[]): number[] => {
  const all = args.flatMap(a => (direct(a) ? [toNumber(a!.value)] : flat(a))), bad = all.find(v => v instanceof FormulaError);
  if (bad) throw bad;
  return all.filter((v): v is number => typeof v === 'number');
};
/** The only argument is a range that gets longer from one formula to the next. */
const growing = (a: Arg[]): Part | undefined => (a.length === 1 && a[0] && !a[0].omitted ? partOf(a[0].value) : undefined);
const sum = (a: number[]) => a.reduce((x, y) => x + y, 0);
const mean = (a: number[]) => { if (!a.length) throw FormulaError.DIV0; return sum(a) / a.length; };
const spread = (a: number[], less: number) => { if (a.length <= less) throw FormulaError.DIV0; const m = mean(a); return sum(a.map(x => (x - m) ** 2)) / (a.length - less); };
const sorted = (args: Arg[]) => nums(args).sort((x, y) => x - y);
const nth = (a: number[], k: number) => { const v = a[Math.ceil(k) - 1]; if (v === undefined) throw FormulaError.NUM; return v; };

/** The number a condition such as "10%" or "2026-03-01" stands for. */
function meant(raw: string): number {
  const t = raw.trim(), day = /^(\d{4})-(\d\d?)-(\d\d?)$/.exec(t);
  if (day) return Date.UTC(+day[1]!, +day[2]! - 1, +day[3]!) / 86400000 + 25569;
  if (/^\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}$/.test(t)) refuse('a date that depends on the country');
  return /^[-+]?[\d.]+%$/.test(t) ? parseFloat(t) / 100 : isNumberText(t) ? Number(t) : NaN;
}
const same15 = (a: number, b: number) => a === b || (Math.abs(a - b) <= Math.abs(a) * 1e-14 && a.toPrecision(15) === b.toPrecision(15));
/** A condition such as ">=10", "North*" or 5: a test for one value, and the name of the value when only one fits. */
function condition(crit: any): { fits: (v: any) => boolean; name?: string } {
  if (crit == null) crit = 0; // an empty condition cell counts as 0
  const m = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(String(crit))!, op = m[1] ?? '=', raw = m[2]!, n = meant(raw), not = op === '<>', small = raw.toLowerCase();
  if (raw === '' && m[1]) return { fits: v => (not ? v != null && !(v instanceof FormulaError) : op === '=' && v == null) };
  const order = op === '<' ? (c: number) => c < 0 : op === '>' ? (c: number) => c > 0 : op === '<=' ? (c: number) => c <= 0 : op === '>=' ? (c: number) => c >= 0 : null;
  const good = (test: (v: any) => boolean) => (v: any) => !(v instanceof FormulaError) && test(v);
  if (!Number.isNaN(n)) return {
    fits: good(v => {
      if (order) return typeof v === 'number' && order(v < n ? -1 : v > n ? 1 : 0);
      const x = typeof v === 'number' ? v : typeof v === 'string' && isNumberText(v) ? Number(v) : NaN;
      return same15(x, n) !== not;
    }),
    ...(op === '=' ? { name: nameOf(n) } : {}),
  };
  const special = /[*?~]/.test(raw), whole = special ? form(raw) : null, word = (t: string) => (whole ? whole(t) : sameText(t, raw));
  return {
    fits: good(v => {
      if (typeof v === 'boolean') return (String(v) === small) === (op === '=');
      if (typeof v !== 'string' && raw !== '') return not; // a word or a * fits only text
      if (order) return typeof v === 'string' && order(sameText(v, raw) ? 0 : ORDER.compare(v, raw));
      return word(String(v ?? '')) !== not;
    }),
    ...(op === '=' && !special && raw !== '' && small !== 'true' && small !== 'false' ? { name: nameOf(raw) } : {}),
  };
}
const ORDER = new Intl.Collator('en', { sensitivity: 'base' });
/** Positions where every pair of range and condition fits. */
function where(pairs: Arg[]): number[] {
  const tests: { values: any[]; fits: (v: any) => boolean; hits: number[] | null }[] = [];
  for (let i = 0; i + 1 < pairs.length; i += 2) {
    const values = flat(pairs[i]), by = flat(pairs[i + 1]), c = condition(by.length > 1 ? refuse('a list where one value belongs') : by[0]), index = c.name === undefined ? null : placesIn(values, 'loose');
    tests.push({ values, fits: c.fits, hits: index ? index(c.name!) : null });
  }
  if (!tests.length) return [];
  const fewest = tests.reduce((a, b) => (b.hits && (!a.hits || b.hits.length < a.hits.length) ? b : a)), rest = tests.filter(t => t !== fewest || !t.hits), out: number[] = [];
  const check = (i: number) => { for (const t of rest) if (!t.fits(t.values[i])) return; out.push(i); };
  if (fewest.hits) fewest.hits.forEach(check); else for (let i = 0; i < tests[0]!.values.length; i++) check(i);
  return out;
}
const chosen = (a: Arg, at: number[]) => { const f = flat(a); return nums([{ value: [at.map(i => f[i])] }]); };

const equal = (a: any, b: any) => a != null && !(a instanceof FormulaError) && typeof a === typeof b && (typeof a === 'string' ? sameText(a, b) : compare(a, b) === 0);
/** Position of a value: exact (0), or the last one not above it (1) or not below it (-1). `literal`: a * is a star, not a pattern. */
function position(v: any, values: any[], type: number, literal = false): number {
  if (type === 0) {
    if (!literal && typeof v === 'string' && /[*?~]/.test(v)) { const { fits } = condition(`=${v}`); return values.findIndex(x => typeof x === 'string' && fits(x)); }
    const index = v == null || v instanceof FormulaError ? null : placesIn(values, 'exact');
    return index ? index(nameOf(v))[0] ?? -1 : values.findIndex(x => equal(x, v));
  }
  // A spreadsheet program looks in the middle, then in the middle of one half, and so on. In a list without order the answer depends on those steps.
  let best = -1, over = false;
  for (let i = 0; i < values.length; i++) {
    const x = values[i];
    if (x == null || x === '' || typeof x !== typeof v) continue;
    if (compare(x, v) * type > 0) over = true; else if (over) refuse('a list that is not in order'); else best = i;
  }
  return best;
}
/** The first column of a table, the same list every time it is asked for. */
const firsts = new WeakMap<any[][], any[]>();
const firstColumn = (rows: any[][]) => { let l = firsts.get(rows); if (!l) firsts.set(rows, l = rows.map(r => r[0])); return l; };
const found = (i: number) => { if (i < 0) throw FormulaError.NA; return i; };

/** Value today of regular payments and one sum at the end. */
const present = (rate: number, n: number, pay: number, end: number, start: number) =>
  rate === 0 ? -(end + pay * n) : -(end + pay * (1 + rate * start) * (((1 + rate) ** n - 1) / rate)) / (1 + rate) ** n;

const future = (rate: number, n: number, pay: number, pv: number, start: number) => (rate === 0 ? -(pv + pay * n) : -(pv * (1 + rate) ** n + pay * (1 + rate * start) * (((1 + rate) ** n - 1) / rate)));
const payment = (rate: number, n: number, pv: number, end: number, start: number) => { const f = (1 + rate) ** n; return rate === 0 ? -(pv + end) / n : (-(pv * f + end) * rate) / ((1 + rate * start) * (f - 1)); };
/** Interest inside payment number `k`. */
const interest = (rate: number, k: number, n: number, pv: number, end: number, start: number) => {
  if (k < 1 || k > n) throw FormulaError.NUM;
  return start && k === 1 ? 0 : (future(rate, k - 1, payment(rate, n, pv, end, start), pv, start) * rate) / (start ? 1 + rate : 1);
};
/** The rate at which `f` becomes zero. */
function solve(f: (rate: number) => number): number {
  let a = -0.99, b = 10;
  if (!(f(a) * f(b) <= 0)) throw new Error('no single rate found');
  for (let i = 0; i < 200; i++) { const m = (a + b) / 2; if (f(a) * f(m) <= 0) b = m; else a = m; }
  return (a + b) / 2;
}
const dated = (values: Arg, days: Arg) => { const v = nums([values]), d = nums([days]); if (v.length !== d.length || !v.length) throw FormulaError.NUM; return (rate: number) => sum(v.map((x, i) => x / (1 + rate) ** ((d[i]! - d[0]!) / 365))); };
const share = (list: Arg, k: number) => { const a = sorted([list]), at = k * (a.length - 1), low = Math.floor(at); if (!a.length || k < 0 || k > 1) throw FormulaError.NUM; return a[low]! + (at - low) * ((a[low + 1] ?? a[low]!) - a[low]!); };
/** TRUE and FALSE in the arguments; text and empty cells in a range do not count. */
const truths = (args: Arg[]): boolean[] => {
  const all = args.flatMap(a => (direct(a) ? [toNumber(a!.value)] : flat(a).filter(v => typeof v === 'number' || typeof v === 'boolean' || v instanceof FormulaError))), bad = all.find(v => v instanceof FormulaError);
  if (bad || !all.length) throw bad ?? FormulaError.VALUE;
  return all.map(Boolean);
};

const aggregate: Record<number, (a: Arg[]) => number> = {
  1: a => mean(nums(a)), 2: a => nums(a).length, 3: a => a.flatMap(flat).filter(v => v != null && v !== '').length,
  4: a => (nums(a).length ? Math.max(...nums(a)) : 0), 5: a => (nums(a).length ? Math.min(...nums(a)) : 0), 6: a => (nums(a).length ? nums(a).reduce((x, y) => x * y, 1) : 0),
  7: a => Math.sqrt(spread(nums(a), 1)), 8: a => Math.sqrt(spread(nums(a), 0)), 9: a => sum(nums(a)), 10: a => spread(nums(a), 1), 11: a => spread(nums(a), 0),
};
const biggest = (a: number[], sign: 1 | -1) => { let best = 0; a.forEach((v, i) => { if (!i || (v - best) * sign > 0) best = v; }); return best; };

const stdev = (...a: Arg[]) => Math.sqrt(spread(nums(a), 1)), stdevp = (...a: Arg[]) => Math.sqrt(spread(nums(a), 0));
const order = (v: Arg, list: Arg, up: Arg) => { const x = num(v), a = nums([list]); if (!a.includes(x)) throw FormulaError.NA; return a.filter(y => (num(up) ? y < x : y > x)).length + 1; };

/** Rounds the decimal number a person sees: 1.005 becomes 1.01, although a computer keeps slightly less than 1.005. */
const rounded = (how: (n: number) => number) => (v: Arg, digits?: Arg) => {
  const x = num(v), d = Math.trunc(num(digits)), size = Number(Number(`${Math.abs(x).toPrecision(15)}`).toExponential().replace(/e(.*)$/, (_m, e: string) => `e${+e + d}`));
  return Math.sign(x) * Number(`${how(Number(size.toPrecision(15)))}e${-d}`) || 0;
};

/** These get their arguments as references, because the parser library does not look the cells up for them. */
type Context = { utils: { extractRefValue(v: any): { val: any } } };
const looked = (c: Context, v: any): Arg => { if (v == null) return { value: null, omitted: true }; const value = c.utils.extractRefValue(v).val; return { value, isRangeRef: !!v.ref?.from, isCellRef: !!v.ref && !v.ref.from }; };
const shape = (a: Arg) => (Array.isArray(a!.value) ? [a!.value.length, a!.value[0].length] : [1, 1]).join();
const conditional = (add: (r: Arg, at: number[]) => number) => (c: any, range: any, crit: any, values?: any) => {
  const r = looked(c, range), v = values === undefined || values === null ? r : looked(c, values);
  if (shape(r) !== shape(v)) refuse('a sum range of another size'); // Excel stretches it; refused here, not guessed
  const k = looked(c, crit);
  if (!Array.isArray(k!.value)) return add(v, where([r, k]));
  if (k!.isRangeRef) onRange();
  return each([k!.value], x => add(v, where([r, { value: x }])));
};
/** ROW and COLUMN: one number for a cell, a list for a range, as in SUMPRODUCT((MOD(ROW(A2:A9),2)=0)*A2:A9). */
function lineOf(c: any, a: any, way: 'row' | 'col'): any {
  if (a == null) return c.position[way];
  const from = a.ref?.from, to = a.ref?.to;
  if (!from) return a.ref?.[way] ?? refuse('the row of something that is not a cell');
  const n = to[way] - from[way] + 1;
  if (n === 1) return from[way];
  onRange();
  if (n > 20000) refuse('the numbers of a whole column');
  const all = Array.from({ length: n }, (_, i) => from[way] + i);
  return way === 'row' ? all.map(x => [x]) : [all];
}
const withReferences: Record<string, (...a: any[]) => any> = {
  SUMIF: conditional((v, at) => sum(chosen(v, at))),
  AVERAGEIF: conditional((v, at) => mean(chosen(v, at))),
  INDEX: (c: Context, area: any, row: any, col: any, which: any) => {
    if (which != null) throw new Error('INDEX with several areas');
    const a = looked(c, area), all: any[][] = Array.isArray(a!.value) ? a!.value : [[a!.value]];
    let r = Math.trunc(num(looked(c, row))), k = Math.trunc(num(looked(c, col)));
    if (all[0] instanceof FormulaError) throw all[0];
    if (col === undefined && all.length === 1) { k = r; r = 1; } // one row: the only number is the column
    else if (col === undefined && all[0]!.length === 1) k = 1;
    if (r < 0 || k < 0 || r > all.length || k > all[0]!.length) throw FormulaError.REF;
    if (r && k) return all[r - 1]![k - 1] ?? 0;
    return (r ? [all[r - 1]!] : all).map(x => (k ? [x[k - 1]] : x)); // 0 means the whole row or column
  },
  ROW: (c: any, a: any) => lineOf(c, a, 'row'), COLUMN: (c: any, a: any) => lineOf(c, a, 'col'),
  IF: (c: Context, test: any, yes: any, no: any) => {
    const v = (x: any, missing: any) => (x === undefined ? missing : x === null ? 0 : c.utils.extractRefValue(x).val);
    return each([v(test, false), v(yes, true), v(no, false)], (t, a, b) => { if (t instanceof FormulaError) return t; const r = (typeof t === 'string' && /^(true|false)$/i.test(t) ? t.toLowerCase() === 'true' : toNumber(t)) ? a : b; return r ?? 0; });
  },
};

const text = (all: any[]) => all.map(v => { if (v instanceof FormulaError) throw v; return toText(v); }).join('');
const often = (...a: Arg[]) => { const all = nums(a), n = new Map<number, number>(); for (const v of all) n.set(v, (n.get(v) ?? 0) + 1); const most = Math.max(0, ...n.values()); if (most < 2) throw FormulaError.NA; return all.find(v => n.get(v) === most); };
const DAY = 86400000, START = Date.UTC(1899, 11, 30);
/** Excel counts a day in February 1900 that never was; nobody budgets there. */
const dayOf = (a: Arg) => { const n = Math.floor(num(a)); if (n < 61) refuse('a day before March 1900'); return new Date(START + n * DAY); };
const serial = (y: number, m: number, d: number) => (Date.UTC(y, m, d) - START) / DAY;
const daysIn = (y: number, m: number) => new Date(Date.UTC(y, m + 1, 0)).getUTCDate(), leap = (y: number) => daysIn(y, 1) === 29;
const parts = (d: Date) => ({ y: d.getUTCFullYear(), m: d.getUTCMonth(), d: d.getUTCDate() });
/** Days between two dates when every month has 30 days, the American or the European way. */
function days360(from: Date, to: Date, european: boolean): number {
  const a = parts(from), b = parts(to);
  if (a.d === 31 || (!european && a.m === 1 && a.d === daysIn(a.y, 1))) a.d = 30;
  if (b.d === 31 && (european || a.d === 30)) b.d = 30;
  return (b.y - a.y) * 360 + (b.m - a.m) * 30 + b.d - a.d;
}
function yearFraction(x: Arg, y: Arg, basis: number): number {
  const [from, to] = [dayOf(x), dayOf(y)].sort((p, q) => +p - +q) as [Date, Date], a = parts(from), b = parts(to), days = (+to - +from) / DAY;
  if (basis === 0) {
    // The end of February counts as day 30, but a 31st at the other end then stays a 31st.
    const last = (p: typeof a) => p.m === 1 && p.d === daysIn(p.y, 1), both = last(a) && last(b);
    if (!last(a)) return days360(from, to, false) / 360;
    return ((b.y - a.y) * 360 + (b.m - a.m) * 30 + (both ? 30 : b.d) - 30) / 360;
  }
  if (basis === 2) return days / 360;
  if (basis === 3) return days / 365;
  if (basis === 4) return days360(from, to, true) / 360;
  if (basis !== 1) throw FormulaError.NUM;
  // Up to one year: 366 only when a 29 February lies in it. Longer: the average length of the years it touches.
  if (a.y === b.y || (a.y + 1 === b.y && (a.m > b.m || (a.m === b.m && a.d >= b.d)))) {
    const day = (yr: number) => leap(yr) && serial(yr, 1, 29) >= (+from - START) / DAY && serial(yr, 1, 29) <= (+to - START) / DAY;
    return days / (a.y === b.y ? (leap(a.y) ? 366 : 365) : day(a.y) || day(b.y) ? 366 : 365);
  }
  return days / ((serial(b.y + 1, 0, 1) - serial(a.y, 0, 1)) / (b.y - a.y + 1));
}
function dateDif(x: Arg, y: Arg, unit: string): number {
  const from = dayOf(x), to = dayOf(y), a = parts(from), b = parts(to), months = (b.y - a.y) * 12 + b.m - a.m - (b.d < a.d ? 1 : 0);
  if (+from > +to) throw FormulaError.NUM;
  if (unit === 'd') return (+to - +from) / DAY;
  if (unit === 'm') return months;
  if (unit === 'y') return Math.floor(months / 12);
  if (unit === 'ym') return months % 12;
  if (unit === 'md') {
    if (b.d >= a.d) return b.d - a.d;
    const before = daysIn(b.y, b.m - 1);
    return before < a.d ? refuse('days since a day that the month before does not have') : before - a.d + b.d;
  }
  // Without the years. Whether 29 February counts is not the same in every program.
  if (unit !== 'yd') throw FormulaError.NUM;
  const over = b.m < a.m || (b.m === a.m && b.d < a.d), span = (yr: number) => serial(yr + (over ? 1 : 0), b.m, b.d) - serial(yr, a.m, a.d);
  return span(a.y) === span(b.y - (over ? 1 : 0)) ? span(a.y) : refuse('days that depend on a 29 February');
}
const isoWeek = (d: Date) => { const t = new Date(d); t.setUTCDate(t.getUTCDate() + 4 - (t.getUTCDay() || 7)); return Math.ceil(((+t - Date.UTC(t.getUTCFullYear(), 0, 1)) / DAY + 1) / 7); };
const WEEK_STARTS: Record<number, number> = { 1: 0, 2: 1, 11: 1, 12: 2, 13: 3, 14: 4, 15: 5, 16: 6, 17: 0 };
/** The days of the week that are free: 1 is Saturday and Sunday, 2 is Sunday and Monday, 11 is only Sunday, "0000011" names each day from Monday. */
function weekend(a: Arg): Set<number> {
  const v = one(a, 1);
  if (typeof v === 'string' && /^[01]{7}$/.test(v) && v !== '1111111') return new Set([...v].flatMap((x, i) => (x === '1' ? [(i + 1) % 7] : [])));
  const n = num(a, 1);
  if (n >= 1 && n <= 7) return new Set([(n + 5) % 7, (n + 6) % 7]);
  if (n >= 11 && n <= 17) return new Set([(n - 11) % 7]);
  throw FormulaError.NUM;
}
function workday(from: Arg, days: Arg, free: Set<number>, holidays?: Arg): number {
  const d = dayOf(from), off = new Set(holidays && !holidays.omitted ? nums([holidays]).map(Math.floor) : []), step = Math.sign(num(days));
  let n = Math.floor(num(from));
  for (let left = Math.abs(Math.trunc(num(days))); left > 0;) { n += step; d.setUTCDate(d.getUTCDate() + step); if (!free.has(d.getUTCDay()) && !off.has(n)) left--; }
  return n;
}
/** How many whole steps fit; 103.35/0.05 is 2067, although a computer gets slightly less. */
const steps = (n: number, step: number, how: (x: number) => number) => (step === 0 ? 0 : Number((how(Number((n / step).toPrecision(15))) * step).toPrecision(15)));
/** Where a value stands for XLOOKUP and XMATCH: exact (0), or else the next smaller (-1) or next larger (1); from the first or from the last (-1). */
function seek(x: any, all: any[], how: number, way: number): number {
  if (how === 2 || Math.abs(how) > 1 || Math.abs(way) !== 1) refuse('this kind of match'); // refused, not guessed
  let i = way > 0 ? position(x, all, 0, true) : -1;
  if (way < 0) for (let k = all.length - 1; k >= 0 && i < 0; k--) if (equal(all[k], x)) i = k;
  if (i < 0 && how) all.forEach((y, k) => { if (y != null && typeof y === typeof x && compare(y, x) * how > 0 && (i < 0 || compare(y, all[i]) * how < 0)) i = k; });
  return i;
}
/** A straight line through pairs of numbers. */
function line(ys: Arg, xs: Arg) {
  const y = flat(ys), x = flat(xs), at: number[] = [];
  if (y.length !== x.length) throw FormulaError.NA;
  for (const v of [...y, ...x]) if (v instanceof FormulaError) throw v;
  y.forEach((v, i) => { if (typeof v === 'number' && typeof x[i] === 'number') at.push(i); });
  const mx = mean(at.map(i => x[i])), my = mean(at.map(i => y[i])), sxx = sum(at.map(i => (x[i] - mx) ** 2)), syy = sum(at.map(i => (y[i] - my) ** 2)), sxy = sum(at.map(i => (x[i] - mx) * (y[i] - my)));
  if (!sxx) throw FormulaError.DIV0;
  return { slope: sxy / sxx, start: my - (sxy / sxx) * mx, r: syy ? sxy / Math.sqrt(sxx * syy) : NaN };
}
const through = (x: Arg, ys: Arg, xs: Arg) => { const l = line(ys, xs); return l.start + l.slope * num(x); };
const fit = (r: number) => { if (Number.isNaN(r)) throw FormulaError.DIV0; return r; };
/** Percentiles that leave out the ends. */
const outside = (a: Arg, k: number) => { const s = sorted([a]), at = k * (s.length + 1) - 1, low = Math.floor(at); if (!s.length || at < 0 || at > s.length - 1) throw FormulaError.NUM; return s[low]! + (at - low) * ((s[low + 1] ?? s[low]!) - s[low]!); };
function percentRank(a: Arg, v: Arg, digits?: Arg): number {
  const s = sorted([a]), x = num(v), d = 10 ** Math.trunc(num(digits, 3)), i = s.findIndex(y => y >= x);
  if (!s.length || x < s[0]! || i < 0) throw FormulaError.NA;
  const p = s.length === 1 ? 1 : (s[i] === x ? i : i - 1 + (x - s[i - 1]!) / (s[i]! - s[i - 1]!)) / (s.length - 1);
  return Math.floor(Number((p * d).toPrecision(12))) / d;
}
const letters: [RegExp, Record<string, string>][] = [[/^[TMJ\W]+$/i, { t: 'd', j: 'y' }], [/^[zla\W]+$/i, { z: 'd', l: 'm', a: 'y' }], [/^[jma\W]+$/i, { j: 'd', a: 'y' }], [/^[gma\W]+$/i, { g: 'd', a: 'y' }], [/^[dma\W]+$/i, { a: 'y' }]];
/** The parser library does not know dots between day, month and year, nor TT.MM.JJJJ and zz.ll.aaaa, which programs in other languages keep. */
export const dateFormat = (f: any) => {
  if (typeof f !== 'string' || /["\\[]/.test(f)) return f;
  const words = !/y/i.test(f) && /[ja]{2}/i.test(f) ? letters.find(([re]) => re.test(f))?.[1] : undefined, t = words ? f.replace(/[a-z]/gi, x => words[x.toLowerCase()] ?? x.toLowerCase()) : f;
  return t.replace(/([dmy])\.(?=\s?[dmy])/gi, '$1"."');
};

export const functions: Record<string, (...a: any[]) => any> = {
  EDATE: (a: Arg, months: Arg) => { const d = dayOf(a), y = d.getUTCFullYear(), m = d.getUTCMonth() + Math.trunc(num(months)); return serial(y, m, Math.min(d.getUTCDate(), new Date(Date.UTC(y, m + 1, 0)).getUTCDate())); },
  YEARFRAC: (a: Arg, b: Arg, basis?: Arg) => yearFraction(a, b, Math.trunc(num(basis, 0))),
  DAYS360: (a: Arg, b: Arg, european?: Arg) => days360(dayOf(a), dayOf(b), !!num(european)),
  DATEDIF: (a: Arg, b: Arg, unit: Arg) => dateDif(a, b, String(one(unit, '')).toLowerCase()),
  WORKDAY: (from: Arg, days: Arg, holidays?: Arg) => workday(from, days, new Set([0, 6]), holidays),
  'WORKDAY.INTL': (from: Arg, days: Arg, free?: Arg, holidays?: Arg) => workday(from, days, weekend(free), holidays),
  ISOWEEKNUM: (a: Arg) => isoWeek(dayOf(a)),
  WEEKNUM: (a: Arg, type?: Arg) => { const t = num(type, 1), d = dayOf(a), first = WEEK_STARTS[t]; if (t === 21) return isoWeek(d); if (first === undefined) throw FormulaError.NUM; const jan = Date.UTC(d.getUTCFullYear(), 0, 1); return Math.floor(((+d - jan) / DAY + ((new Date(jan).getUTCDay() - first + 7) % 7)) / 7) + 1; },
  TIME: (h: Arg, m: Arg, s: Arg) => { const t = Math.trunc(num(h)) * 3600 + Math.trunc(num(m)) * 60 + Math.trunc(num(s)); if (t < 0) throw FormulaError.NUM; return (t % 86400) / 86400; },
  FLOOR: (a: Arg, by: Arg) => { const n = num(a), s = num(by); if (n > 0 && s < 0) throw FormulaError.NUM; if (s === 0 && n !== 0) throw FormulaError.DIV0; return steps(n, s, Math.floor); },
  CEILING: (a: Arg, by: Arg) => { if (!by) refuse('CEILING without a step'); const n = num(a), s = num(by); if (n > 0 && s < 0) throw FormulaError.NUM; return steps(n, s, Math.ceil); },
  'FLOOR.MATH': (a: Arg, by?: Arg, mode?: Arg) => { const n = num(a), s = Math.abs(num(by, 1)); return n < 0 && num(mode) ? -steps(-n, s, Math.floor) : steps(n, s, Math.floor); },
  'CEILING.MATH': (a: Arg, by?: Arg, mode?: Arg) => { const n = num(a), s = Math.abs(num(by, 1)); return n < 0 && num(mode) ? -steps(-n, s, Math.ceil) : steps(n, s, Math.ceil); },
  MROUND: (a: Arg, by: Arg) => { const n = num(a), s = num(by); if (n * s < 0) throw FormulaError.NUM; const q = s && n / s; if (s % 1 && Math.abs(Math.abs(q % 1) - 0.5) < 1e-9) refuse('a half that Excel rounds either way'); return steps(n, s, Math.round); },
  INT: (a: Arg) => { const x = num(a), n = Math.floor(x); if (Math.floor(Number(x.toPrecision(15))) !== n) refuse('a number a hair below a whole one'); return n; }, // =INT(4.35*100)
  IFERROR: (v: Arg, other?: Arg) => (v?.value instanceof FormulaError ? other?.value : v?.value) ?? 0,
  IFNA: (v: Arg, other?: Arg) => (v?.value instanceof FormulaError && v.value.error === '#N/A' ? other?.value : v?.value) ?? 0,
  CONCAT: (...a: Arg[]) => text(a.flatMap(flat)), CONCATENATE: (...a: Arg[]) => text(a.map(x => one(x))),
  FIXED: (a: Arg, digits?: Arg, plain?: Arg) => { const d = Math.trunc(num(digits, 2)), x = rounded(n => Math.floor(n + 0.5))(a, { value: d }), t = Math.abs(x).toFixed(Math.max(0, d)); return (x < 0 ? '-' : '') + (num(plain) ? t : t.replace(/\B(?<!\..*)(?=(?:\d{3})+(?!\d))/g, ',')); },
  DOLLAR: () => refuse('the currency of the computer'),
  DATEVALUE: (t: Arg) => { const v = String(one(t, '')).trim(); return /^\d{4}-\d\d?-\d\d?$/.test(v) ? meant(v) : refuse('a date that depends on the country'); },
  ISBLANK: (a: any) => !!(a.ref || a.isCellRef) && a.value == null, // "" worked out by a formula is not empty
  ISODD: (a: Arg) => Math.abs(Math.trunc(num(a))) % 2 === 1, ISEVEN: (a: Arg) => Math.trunc(num(a)) % 2 === 0,
  IFS: (...a: Arg[]) => { for (let i = 0; i + 1 < a.length; i += 2) if (num(a[i])) return one(a[i + 1], 0); throw FormulaError.NA; },
  SYD: (cost: Arg, end: Arg, life: Arg, at: Arg) => ((num(cost) - num(end)) * (num(life) - num(at) + 1) * 2) / (num(life) * (num(life) + 1)),
  DB: (cost: Arg, end: Arg, life: Arg, at: Arg, month?: Arg) => {
    const c = num(cost), n = num(life), p = Math.trunc(num(at)), m = num(month, 12), rate = Number((1 - (num(end) / c) ** (1 / n)).toFixed(3));
    if (p < 1 || p > n + (m < 12 ? 1 : 0)) throw FormulaError.NUM;
    let gone = 0, d = 0;
    for (let k = 1; k <= p; k++) { d = k === 1 ? (c * rate * m) / 12 : k > n ? ((c - gone) * rate * (12 - m)) / 12 : (c - gone) * rate; gone += d; }
    return d;
  },
  DDB: (cost: Arg, end: Arg, life: Arg, at: Arg, factor?: Arg) => {
    const c = num(cost), p = num(at), n = num(life);
    if (p < 1 || p > n || p % 1) refuse('part of a period');
    let gone = 0, d = 0;
    for (let k = 1; k <= p; k++) { d = Math.min(((c - gone) * num(factor, 2)) / n, Math.max(0, c - num(end) - gone)); gone += d; }
    return d;
  },
  MIRR: (values: Arg, pay: Arg, earn: Arg) => {
    const v = nums([values]), n = v.length, worth = (rate: number, sign: number) => sum(v.map((x, i) => (x * sign > 0 ? x / (1 + rate) ** i : 0))), out = worth(num(pay), -1), back = worth(num(earn), 1);
    if (!out || !back) throw FormulaError.DIV0;
    return ((-back * (1 + num(earn)) ** (n - 1)) / out) ** (1 / (n - 1)) - 1;
  },
  SLOPE: (y: Arg, x: Arg) => line(y, x).slope, INTERCEPT: (y: Arg, x: Arg) => line(y, x).start, RSQ: (y: Arg, x: Arg) => fit(line(y, x).r) ** 2, CORREL: (y: Arg, x: Arg) => fit(line(y, x).r), PEARSON: (y: Arg, x: Arg) => fit(line(y, x).r),
  FORECAST: through, 'FORECAST.LINEAR': through,
  TREND: (y: Arg, x: Arg, at: Arg) => (!at || at.omitted || !x || x.omitted || Array.isArray(at.value) ? refuse('TREND for several values') : through(at, y, x)),
  TRIMMEAN: (a: Arg, part: Arg) => { const s = sorted([a]), p = num(part), cut = Math.floor((s.length * p) / 2 + 1e-9); if (p < 0 || p >= 1) throw FormulaError.NUM; return mean(s.slice(cut, s.length - cut)); },
  'RANK.AVG': (v: Arg, all: Arg, up: Arg) => order(v, all, up) + (nums([all]).filter(y => y === num(v)).length - 1) / 2,
  PERCENTRANK: percentRank, 'PERCENTRANK.INC': percentRank,
  'PERCENTILE.EXC': (a: Arg, k: Arg) => outside(a, num(k)), 'QUARTILE.EXC': (a: Arg, q: Arg) => outside(a, Math.trunc(num(q)) / 4),
  PRODUCT: (...a: Arg[]) => { const v = nums(a); return v.length ? v.reduce((x, y) => x * y, 1) : 0; },
  ...withReferences,
  SUM: (...a: Arg[]) => { const p = growing(a); return p ? p.of.first(p.rows).sum : sum(nums(a)); },
  MAX: (...a: Arg[]) => { const p = growing(a), t = p?.of.first(p.rows); return t ? (t.count ? t.most : 0) : biggest(nums(a), 1); },
  MIN: (...a: Arg[]) => { const p = growing(a), t = p?.of.first(p.rows); return t ? (t.count ? t.least : 0) : biggest(nums(a), -1); },
  AVERAGE: (...a: Arg[]) => { const p = growing(a), t = p?.of.first(p.rows); if (!t) return mean(nums(a)); if (!t.count) throw FormulaError.DIV0; return t.sum / t.count; },
  COUNT: (...a: Arg[]) => a.flatMap(x => { if (!direct(x)) return flat(x); try { return [toNumber(x!.value)]; } catch (e) { if (e instanceof FormulaError) return []; throw e; } }).filter(v => typeof v === 'number').length,
  COUNTA: (...a: Arg[]) => a.flatMap(flat).filter(v => v !== null && v !== undefined).length,
  MEDIAN: (...a: Arg[]) => { const s = sorted(a), h = s.length >> 1; if (!s.length) throw FormulaError.NUM; return s.length % 2 ? s[h] : (s[h - 1]! + s[h]!) / 2; },
  LARGE: (a: Arg, k: Arg) => nth(sorted([a]).reverse(), num(k)),
  SMALL: (a: Arg, k: Arg) => nth(sorted([a]), num(k)),
  STDEV: stdev, 'STDEV.S': stdev, STDEVP: stdevp, 'STDEV.P': stdevp,
  VAR: (...a: Arg[]) => spread(nums(a), 1), 'VAR.S': (...a: Arg[]) => spread(nums(a), 1), VARP: (...a: Arg[]) => spread(nums(a), 0), 'VAR.P': (...a: Arg[]) => spread(nums(a), 0),
  RANK: order, 'RANK.EQ': order,
  ROUND: rounded(n => Math.floor(n + 0.5)), ROUNDUP: rounded(Math.ceil), ROUNDDOWN: rounded(Math.floor), TRUNC: rounded(Math.floor),
  SEARCH: (what: Arg, text: Arg, from?: Arg) => {
    const start = Math.trunc(num(from, 1)), t = String(one(text, '')), at = start < 1 ? -1 : firstPlace(String(one(what, '')), t.slice(start - 1));
    if (at < 0) throw FormulaError.VALUE;
    return at + start;
  },
  TRIM: (t: Arg) => String(one(t, '')).replace(/ +/g, ' ').replace(/^ | $/g, ''),
  SUMPRODUCT: (...a: Arg[]) => {
    const all = a.map(x => (Array.isArray(x!.value) ? (x!.value as any[][]) : [[x!.value]]));
    if (all.some(x => x.length !== all[0]!.length || x[0]!.length !== all[0]![0]!.length)) throw FormulaError.VALUE;
    let t = 0;
    all[0]!.forEach((row, i) => row.forEach((_v, j) => { let p = 1; for (const x of all) { const v = x[i]![j]; if (v instanceof FormulaError) throw v; p *= typeof v === 'number' ? v : 0; } t += p; }));
    return t;
  },
  SUMIFS: (r: Arg, ...p: Arg[]) => sum(chosen(r, where(p))),
  COUNTIF: (r: Arg, c: Arg) => where([r, c]).length,
  COUNTIFS: (...p: Arg[]) => where(p).length,
  AVERAGEIFS: (r: Arg, ...p: Arg[]) => mean(chosen(r, where(p))),
  MAXIFS: (r: Arg, ...p: Arg[]) => biggest(chosen(r, where(p)), 1),
  MINIFS: (r: Arg, ...p: Arg[]) => biggest(chosen(r, where(p)), -1),
  MATCH: (v: Arg, list: Arg, type?: Arg) => found(position(one(v), flat(list), type === undefined || type.omitted ? 1 : num(type))) + 1,
  VLOOKUP: (v: Arg, table: Arg, col: Arg, near?: Arg) => {
    const rows: any[][] = Array.isArray(table?.value) ? table!.value : [[table?.value]], exact = near !== undefined && !num(near, 0);
    const i = found(position(one(v), firstColumn(rows), exact ? 0 : 1)), c = num(col);
    if (c < 1 || c > rows[0]!.length) throw FormulaError.REF;
    return rows[i]![c - 1] ?? 0;
  },
  HLOOKUP: (v: Arg, table: Arg, row: Arg, near?: Arg) => {
    const rows: any[][] = Array.isArray(table?.value) ? table!.value : [[table?.value]], exact = near !== undefined && !num(near, 0);
    const i = found(position(one(v), rows[0]!, exact ? 0 : 1)), r = num(row);
    if (r < 1 || r > rows.length) throw FormulaError.REF;
    return rows[r - 1]![i] ?? 0;
  },
  LOOKUP: (v: Arg, where: Arg, result?: Arg) => {
    const rows: any[][] = Array.isArray(where?.value) ? where!.value : [[where?.value]], table = !result && rows.length > 1 && rows[0]!.length > 1, across = rows[0]!.length > rows.length;
    const from = !table ? flat(where) : across ? rows[0]! : firstColumn(rows), to = !table ? flat(result ?? where) : across ? rows[rows.length - 1]! : rows.map(r => r[r.length - 1]);
    return to[found(position(one(v), from, 1))] ?? 0;
  },
  XMATCH: (v: Arg, values: Arg, mode?: Arg, way?: Arg) => found(seek(one(v), flat(values), num(mode), num(way, 1))) + 1,
  XLOOKUP: (v: Arg, values: Arg, result: Arg, none?: Arg, mode?: Arg, way?: Arg) => {
    const i = seek(one(v), flat(values), num(mode), num(way, 1)), rows: any[][] = Array.isArray(result!.value) ? result!.value : [[result!.value]];
    if (i < 0) { if (none && !none.omitted) return one(none); throw FormulaError.NA; }
    const across = Array.isArray(values!.value) && values!.value.length === 1 && values!.value[0].length > 1;
    if (across ? rows.length === 1 : rows[0]!.length === 1) return flat(result)[i] ?? 0;
    return across ? rows.map(r => [r[i] ?? 0]) : [rows[i]!.map(y => y ?? 0)];
  },
  PMT: (rate: Arg, n: Arg, pv: Arg, fv?: Arg, start?: Arg) => payment(num(rate), num(n), num(pv), num(fv), num(start)),
  PV: (rate: Arg, n: Arg, pay: Arg, fv?: Arg, start?: Arg) => present(num(rate), num(n), num(pay), num(fv), num(start)),
  FV: (rate: Arg, n: Arg, pay: Arg, pv?: Arg, start?: Arg) => future(num(rate), num(n), num(pay), num(pv), num(start)),
  IPMT: (rate: Arg, k: Arg, n: Arg, pv: Arg, fv?: Arg, start?: Arg) => interest(num(rate), num(k), num(n), num(pv), num(fv), num(start)),
  PPMT: (rate: Arg, k: Arg, n: Arg, pv: Arg, fv?: Arg, start?: Arg) => payment(num(rate), num(n), num(pv), num(fv), num(start)) - interest(num(rate), num(k), num(n), num(pv), num(fv), num(start)),
  CUMIPMT: (rate: Arg, n: Arg, pv: Arg, from: Arg, to: Arg, start: Arg) => { let t = 0; for (let k = num(from); k <= num(to); k++) t += interest(num(rate), k, num(n), num(pv), 0, num(start)); return t; },
  CUMPRINC: (rate: Arg, n: Arg, pv: Arg, from: Arg, to: Arg, start: Arg) => { let t = 0; for (let k = num(from); k <= num(to); k++) t += payment(num(rate), num(n), num(pv), 0, num(start)) - interest(num(rate), k, num(n), num(pv), 0, num(start)); return t; },
  NPER: (rate: Arg, pay: Arg, pv: Arg, fv?: Arg, start?: Arg) => { const r = num(rate), p = num(pay) * (1 + r * num(start)); return r === 0 ? -(num(pv) + num(fv)) / num(pay) : Math.log((p - num(fv) * r) / (p + num(pv) * r)) / Math.log(1 + r); },
  RATE: (n: Arg, pay: Arg, pv: Arg, fv?: Arg, start?: Arg) => solve(r => future(r, num(n), num(pay), num(pv), num(start)) - num(fv)),
  SLN: (cost: Arg, end: Arg, life: Arg) => (num(cost) - num(end)) / num(life),
  EFFECT: (rate: Arg, n: Arg) => (1 + num(rate) / Math.trunc(num(n))) ** Math.trunc(num(n)) - 1,
  XNPV: (rate: Arg, values: Arg, days: Arg) => dated(values, days)(num(rate)),
  XIRR: (values: Arg, days: Arg) => solve(dated(values, days)),
  NPV: (rate: Arg, ...a: Arg[]) => sum(nums(a).map((v, i) => v / (1 + num(rate)) ** (i + 1))),
  IRR: (list: Arg) => {
    const v = nums([list]);
    if (!v.some(x => x > 0) || !v.some(x => x < 0)) throw FormulaError.NUM;
    return solve(r => sum(v.map((x, i) => x / (1 + r) ** i)));
  },
  PERCENTILE: (a: Arg, k: Arg) => share(a, num(k)), 'PERCENTILE.INC': (a: Arg, k: Arg) => share(a, num(k)), QUARTILE: (a: Arg, q: Arg) => share(a, Math.trunc(num(q)) / 4), 'QUARTILE.INC': (a: Arg, q: Arg) => share(a, Math.trunc(num(q)) / 4),
  MODE: often, 'MODE.SNGL': often,
  COUNTBLANK: (a: Arg) => flat(a).filter(v => v == null || v === '').length,
  AND: (...a: Arg[]) => truths(a).every(Boolean), OR: (...a: Arg[]) => truths(a).some(Boolean), XOR: (...a: Arg[]) => truths(a).filter(Boolean).length % 2 === 1,
  CHOOSE: (_c: unknown, i: Arg, ...a: Arg[]) => { const x = a[Math.trunc(num(i)) - 1]; if (!x) throw FormulaError.VALUE; return x.value ?? 0; },
  SWITCH: (v: Arg, ...a: Arg[]) => {
    const x = one(v);
    if (x === undefined) refuse('an empty cell compared with a list'); // programs do not agree whether it is 0
    for (let i = 0; i + 1 < a.length; i += 2) if (compare(x, one(a[i])) === 0) return one(a[i + 1], 0);
    if (a.length % 2) return one(a[a.length - 1], 0);
    throw FormulaError.NA;
  },
  UPPER: (t: Arg) => String(one(t, '')).toUpperCase(),
  SUBSTITUTE: (t: Arg, old: Arg, by: Arg, which?: Arg) => { const x = String(one(t, '')), o = String(one(old, '')), n = String(one(by, '')); if (!o) return x; let k = 0; return x.split(o).reduce((a, p) => a + (which === undefined || which.omitted || ++k === num(which) ? n : o) + p); },
  VALUE: (t: Arg) => toNumber(typeof one(t) === 'string' ? String(one(t)).replace(/(\d),(?=\d{3})/g, '$1') : one(t)),
  TEXTJOIN: (by: Arg, skip: Arg, ...a: Arg[]) => { const all = a.flatMap(flat).map(v => { if (v instanceof FormulaError) throw v; return toText(v); }); return all.filter(v => !num(skip) || v !== '').join(String(one(by, ''))); },
};

/** SUBTOTAL and AGGREGATE leave out some cells of their range. The calculator says which ones. */
export const subtotal = (code: number, args: Arg[]) => { const f = aggregate[code % 100]; if (!f) throw new Error(`function ${code} inside AGGREGATE`); return f(args); };

/** Functions of one value. Given a whole range, they answer for every cell of it: SUMPRODUCT((MONTH(A2:A9)=3)*B2:B9). */
export const OF_ONE = `ABS ROUND ROUNDUP ROUNDDOWN TRUNC INT MOD SQRT SIGN EXP LN LOG LOG10 POWER CEILING FLOOR MROUND YEAR MONTH DAY WEEKDAY DATE HOUR LEN LEFT RIGHT MID
  UPPER LOWER TRIM SUBSTITUTE VALUE TEXT FIND SEARCH EXACT ISNUMBER ISBLANK ISERROR ISERR ISNA ISTEXT ISNONTEXT ISLOGICAL IFERROR IFNA NOT`.split(/\s+/);
export const overRanges = (f: (...a: any[]) => any) => (...args: any[]) => {
  if (!args.some(a => Array.isArray(a?.value))) return f(...args);
  onRange();
  return each(args.map(a => (Array.isArray(a?.value) ? a.value.map((r: any[]) => r.map(value => ({ value, isCellRef: true }))) : a)), (...a) => { try { return f(...a); } catch (e) { if (e instanceof FormulaError) return e; throw e; } });
};

const second = (i: number) => i === 1, first = (i: number) => i === 0, conditions = (i: number) => i > 0 && i % 2 === 0;
/** SUMIFS(..., {"Open","Paid"}) and LARGE(..., {1,2,3}) answer once for every value of the list. The rule says which arguments may be a list. */
export const LISTS: Record<string, (i: number) => boolean> = { SUMIFS: conditions, AVERAGEIFS: conditions, MAXIFS: conditions, MINIFS: conditions, COUNTIFS: i => i % 2 === 1, COUNTIF: second, LARGE: second, SMALL: second, MATCH: first, VLOOKUP: first, XLOOKUP: first };
export const overLists = (f: (...a: any[]) => any, may: (i: number) => boolean) => (...args: any[]) => {
  const several = args.map((a, i) => may(i) && Array.isArray(a?.value));
  if (!several.includes(true)) return f(...args);
  if (args.some((a, i) => several[i] && a.isRangeRef)) onRange();
  return each(args.map((a, i) => (several[i] ? a.value : 0)), (...v) => { try { return f(...args.map((a, i) => (several[i] ? { value: v[i], isCellRef: true } : a))); } catch (e) { if (e instanceof FormulaError) return e; throw e; } });
};
