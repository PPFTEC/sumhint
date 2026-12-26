import { isError, type Value } from './workbook';

/** A spreadsheet program allows no longer one. */
const LONGEST = 255;
export type Kind = 'number' | 'percent' | 'date' | 'duration';

/** What a number format means, without its colours, currency and fixed words. */
export function kindOf(format: string | undefined): Kind {
  if (!format || format.length > LONGEST) return 'number';
  if (/\[(h+|m+|s+)\]/i.test(format)) return 'duration';
  const f = format.split(';')[0]!.replace(/"[^"]*"|\\.|\[[^\]]*\]|_./g, '');
  return f.includes('%') ? 'percent' : /[dmyhs]/i.test(f) && !/[#?]|0(?!\.?0*$)/.test(f.replace(/[dmyhs][\s\S]*[dmyhs]/i, '')) ? 'date' : 'number';
}

interface Dress { before: string; after: string; /** #,##0, shows thousands */ scale: number }
const dresses = new Map<string, Dress>();
/** What a format writes around the number, such as "€", "lei" or "pcs". Longer words are left out. */
function dress(format: string | undefined): Dress {
  if (!format || format.length > LONGEST) return { before: '', after: '', scale: 1 };
  let d = dresses.get(format);
  if (d) return d;
  let before = '', after = '', digits = '';
  const word = (t: string) => { if (digits) after += t; else before += t; };
  for (const m of format.matchAll(/"([^"]*)"|\\(.)|\[\$([^\]-]*)[^\]]*\]|\[[^\]]*\]|[_*].|([#0?.,/]+)|(;)|([\s\S])/g)) {
    if (m[5]) break;
    if (m[4]) { if (after.trim()) return keep('', '', 1); digits += m[4]; } else word(m[1] ?? m[2] ?? m[3] ?? m[6] ?? '');
  }
  const clean = (t: string) => { const x = t.replace(/[()+\s-]+/g, ' ').trim(); return x.length <= 4 && /[^\d.,:;/|*]/.test(x) ? x : ''; };
  return keep(clean(before), clean(after), 1000 ** /,*$/.exec(digits)![0].length);
  function keep(b: string, a: string, scale: number) { dresses.set(format!, d = { before: b, after: a, scale }); return d; }
}

const DAY = 86400000, MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const printers = [1, 2, 4].map(d => [d, new Intl.NumberFormat('en-US', { maximumFractionDigits: d })] as const);
const number = (v: number, digits: 1 | 2 = 2) => printers.find(([d]) => d === (Math.abs(v) < 1 && v !== 0 ? 4 : digits))![1].format(v);

function date(serial: number, format: string, from1904?: boolean): string {
  const when = new Date(Math.round((serial + (from1904 ? 1462 : 0)) * DAY) + Date.UTC(1899, 11, 30)), f = format.replace(/"[^"]*"|\\.|\[[^\]]*\]/g, '');
  if (Number.isNaN(when.getTime())) return number(serial);
  const two = (n: number) => String(n).padStart(2, '0'), month = MONTHS[when.getUTCMonth()]!;
  const day = /d/i.test(f), year = /y/i.test(f), hour = /h/i.test(f), words: string[] = [];
  if (day || year) words.push([day && when.getUTCDate(), month.slice(0, 3), year && when.getUTCFullYear()].filter(Boolean).join(' '));
  if (hour) words.push(`${two(when.getUTCHours())}:${two(when.getUTCMinutes())}`);
  return words.join(', ') || month;
}

/** 144,900 with the sign and the unit the sheet uses: -€144,900 or 144,900 lei. */
function amount(v: number, format?: string): string {
  const { before, after, scale } = dress(format), n = number(Math.abs(v) / scale);
  return `${v < 0 && n !== '0' ? '-' : ''}${before}${/\p{L}$/u.test(before) ? ' ' : ''}${n}${after && ' '}${after}`;
}

/** A value the way a person reads it: a date as a date, a share as a percentage, an amount with its unit, an error by its name. */
export function show(v: Value | undefined, format?: string, from1904?: boolean): string {
  if (v === null || v === undefined) return '';
  if (isError(v)) return v.error;
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'string') return v;
  const kind = kindOf(format);
  if (kind === 'percent') return `${number(v * 100)}%`;
  if (kind === 'date') return date(v, format!, from1904);
  if (kind === 'duration') { const m = Math.round(Math.abs(v) * 1440); return `${v < 0 ? '-' : ''}${Math.floor(m / 60)}:${String(m % 60).padStart(2, '0')}`; }
  return amount(v, format);
}

/** The change in words: "42,300 higher", "2.5 percentage points lower", "31 days later". Null when one side is not a number. */
export function change(now: Value, after: Value, format?: string): string | null {
  if (typeof now !== 'number' || typeof after !== 'number') return null;
  const d = after - now, size = Math.abs(d), kind = kindOf(format), up = d > 0;
  if (kind === 'percent') return `${number(size * 100)} percentage points ${up ? 'higher' : 'lower'}`;
  if (kind === 'date') { const n = number(size, 1); return `${n} ${n === '1' ? 'day' : 'days'} ${up ? 'later' : 'earlier'}`; }
  if (kind === 'duration') return `${show(size, format)} ${up ? 'longer' : 'shorter'}`;
  return `${amount(size, format)} ${up ? 'higher' : 'lower'}`;
}
