/** Cell references: parsing, printing, and a position-independent form used to compare formulas. */
export const MAX_ROW = 1048576, MAX_COL = 16384;
export const colToNum = (s: string) => [...s].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
const letters: string[] = [''];
export const numToCol = (n: number): string => (letters[n] ??= (n > 26 ? numToCol(Math.floor((n - 1) / 26)) : '') + String.fromCharCode(65 + ((n - 1) % 26)));
export const key = (sheet: string, row: number, col: number) => `${sheet}!${numToCol(col)}${row}`;
export const quoted = (sheet: string) => `'${sheet.replace(/'/g, "''")}'`;

const REF = /(?<![\w.$⟦])(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?![\w(!])/g;
/** B:B and 4:4 */
const LINES = /(?<![\w.$:])(?:(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3})|(\$?)(\d{1,7}):(\$?)(\d{1,7}))(?![\w(!:])/g;
const REL = /⟦(R|r)(-?\d+)(C|c)(-?\d+)⟧/g, REL_LINE = /⟦(K|k|L|l)(-?\d+)⟧/g;

/** Runs `fn` on the parts of a formula outside "text", 'sheet names' and [table columns]. */
const outsideQuotes = (f: string, fn: (part: string) => string) =>
  f.split(/("(?:[^"]|"")*"|\[(?:'.|[^'[\]]|\[(?:'.|[^'[\]])*\])*\]|'(?:[^']|'')*')/).map((p, i) => (i % 2 ? p : fn(p))).join('');

/** The same formula copied down a column has the same pattern in every row. */
export const toPattern = (f: string, row: number, col: number) => {
  const k = (abs: string, c: string) => (abs ? `⟦K${colToNum(c)}⟧` : `⟦k${colToNum(c) - col}⟧`), l = (abs: string, r: string) => (abs ? `⟦L${r}⟧` : `⟦l${+r - row}⟧`);
  return outsideQuotes(f, p => p
    .replace(LINES, (_m, a, b, c, d, e, g, h, i) => (b ? `${k(a, b)}:${k(c, d)}` : `${l(e, g)}:${l(h, i)}`))
    .replace(REF, (_m, absC: string, c: string, absR: string, r: string) => `⟦${absR ? 'R' : 'r'}${absR ? r : +r - row}${absC ? 'C' : 'c'}${absC ? colToNum(c) : colToNum(c) - col}⟧`));
};

/** Prints a pattern back as a formula for one cell, or null when a reference would leave the sheet. */
export const fromPattern = (pattern: string, row: number, col: number): string | null => {
  let ok = true;
  const inside = (n: number, max: number) => { if (n < 1 || n > max) ok = false; return Math.min(Math.max(n, 1), max); };
  const out = pattern.replace(REL, (_m, R: string, r: string, C: string, c: string) => {
    const rr = inside(R === 'R' ? +r : +r + row, MAX_ROW), cc = inside(C === 'C' ? +c : +c + col, MAX_COL);
    return `${C === 'C' ? '$' : ''}${numToCol(cc)}${R === 'R' ? '$' : ''}${rr}`;
  }).replace(REL_LINE, (_m, t: string, n: string) => t === 'K' ? `$${numToCol(+n)}` : t === 'k' ? numToCol(inside(+n + col, MAX_COL)) : t === 'L' ? `$${n}` : String(inside(+n + row, MAX_ROW)));
  return ok ? out : null;
};

export interface Box { r1: number; c1: number; r2: number; c2: number }
export interface Ref extends Box { sheet: string }
const CORNER = /^\$?([A-Z]{1,3})?\$?(\d{1,7})?$/;
/** `B2`, `$A$1:C9`, `B:B` or `4:6` as rows and columns. */
export function box(ref: string): Box {
  const [a, b] = ref.split(':'), x = CORNER.exec(a!)!, y = CORNER.exec(b ?? a!)!;
  const r = [x[2] ? +x[2] : 1, y[2] ? +y[2] : MAX_ROW], c = [x[1] ? colToNum(x[1]) : 1, y[1] ? colToNum(y[1]) : MAX_COL];
  return { r1: Math.min(...r), r2: Math.max(...r), c1: Math.min(...c), c2: Math.max(...c) };
}

export const AREA = String.raw`\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d{1,7}:\$?\d{1,7}`;
const READS = new RegExp(String.raw`"(?:[^"]|"")*"|(?<![\w.$:])(?:('(?:[^']|'')+'|[\w.\u0080-\uFFFF]+)!)?(${AREA})(?![\w(!])`, 'g');

/** Every cell and range a plain formula reads. */
export function refsIn(formula: string, sheet: string): Ref[] {
  const out: Ref[] = [];
  for (const m of formula.matchAll(READS)) if (m[2]) out.push({ sheet: m[1] ? (m[1][0] === "'" ? m[1].slice(1, -1).replace(/''/g, "'") : m[1]) : sheet, ...box(m[2]) });
  return out;
}
