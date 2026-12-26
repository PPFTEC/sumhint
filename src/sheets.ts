import { columnName, label, rowName } from './labels';
import { linesOf, runs, type Place, type Way } from './lines';
import { AREA, fromPattern, key, refsIn, toPattern } from './refs';
import type { Cell, Sheet, Workbook } from './workbook';

/** Sheets that look alike, such as one per month: the same words in the same places. */
export function families(wb: Workbook): Sheet[][] {
  const words = new Map(wb.sheets.map(s => [s.name, new Map((linesOf(wb, 'sheet').get(s.name) ?? []).flatMap(c => (typeof c.value === 'string' && !c.formula ? [[`${c.row},${c.col}`, c.value] as const] : [])))]));
  const alike = (a: Map<string, string>, b: Map<string, string>) => { let n = 0; for (const [p, t] of a) if (b.get(p) === t) n++; return n >= 3 && n >= 0.8 * Math.max(a.size, b.size); };
  const out: Sheet[][] = [];
  for (const s of wb.sheets) {
    const family = out.find(f => alike(words.get(f[0]!.name)!, words.get(s.name)!));
    if (family) family.push(s); else out.push([s]);
  }
  return out.filter(f => f.length >= 4);
}

const SHEET = /"(?:[^"]|"")*"|(?:'((?:[^']|'')+)'|(?<![\w.])([A-Za-z_\u0080-\uFFFF][\w.\u0080-\uFFFF]*))!/g;
const plainName = (s: string) => (/^[A-Za-z_][\w.]*$/.test(s) && !/^(?:[A-Z]{1,3}\d+|R\d*C?\d*|C\d*)$/i.test(s) ? s : `'${s.replace(/'/g, "''")}'`);

/** The same cell in all sheets that look alike. This also finds single formulas, such as a total, that have no similar neighbours in their own sheet. */
export function* sheetRuns(wb: Workbook): Generator<{ run: Place[]; print(pattern: string, at: number): string | null }> {
  for (const family of families(wb)) {
    const index = new Map(family.map((s, i) => [s.name, i])), places = new Set<string>();
    for (const s of family) for (const c of linesOf(wb, 'sheet').get(s.name) ?? []) if (c.formula) places.add(`${c.row},${c.col}`);
    // Another sheet of the same family is written as "the one before" or "the one after".
    const pattern = (c: Cell, i: number) => toPattern(c.formula!, c.row, c.col).replace(SHEET, (m, q?: string, w?: string) => { const j = index.get(q?.replace(/''/g, "'") ?? w ?? ''); return j === undefined ? m : `⟦s${j - i}⟧!`; });
    const name = (c: Cell) => label(wb, key(c.sheet, c.row, c.col));
    for (const p of places) {
      const [row, col] = p.split(',').map(Number) as [number, number];
      let run: (Place & { sheet: number })[] = [];
      family.forEach((s, i) => {
        const c = wb.cells.get(key(s.name, row, col));
        if (c && (c.formula || (typeof c.value === 'number' && !c.spill))) run.push({ cell: c, pattern: c.formula ? pattern(c, i) : null, sheet: i });
      });
      if (run.every(r => r.pattern)) continue;
      const model = run.find(r => r.pattern)!;
      run = run.filter(r => r.pattern || name(r.cell) === name(model.cell)); // the same place must also mean the same thing
      yield {
        run,
        print: (text, i) => {
          let ok = true;
          const named = text.replace(/⟦s(-?\d+)⟧/g, (_m, d: string) => { const s = family[run[i]!.sheet + +d]; if (!s) ok = false; return s ? plainName(s.name) : ''; });
          return ok ? fromPattern(named, row, col) : null;
        },
      };
    }
  }
}

const OTHER = new RegExp(`"(?:[^"]|"")*"|(?:'((?:[^']|'')+)'|(?<![\\w.])([A-Za-z_\\u0080-\\uFFFF][\\w.\\u0080-\\uFFFF]*))!(${AREA})(?![\\w(!])`, 'g');
/** The formula with its one other sheet taken out: =Jan!B8 and =Feb!B8 are the same then. */
function apart(c: Cell): { sheet: string; pattern: string } | null {
  if (!c.formula?.includes('!')) return null;
  let sheet: string | null = null, one = true;
  const text = c.formula.replace(OTHER, (m, q: string | undefined, w: string | undefined, area: string | undefined) => {
    if (!area) return m;
    const name = q?.replace(/''/g, "'") ?? w!;
    if (sheet !== null && sheet !== name) one = false;
    sheet = name;
    return `"§${area.replace(/\$/g, '')}"`; // the same cell there, wherever the formula stands
  });
  return sheet === null || !one || sheet === c.sheet || text.includes('!') ? null : { sheet, pattern: toPattern(text, c.row, c.col) };
}

export interface OneEach { cell: Cell; way: Way; /** null when nothing tells which sheet belongs here */ formula: string | null; like: Cell; count: number; inside: boolean }
/** A summary whose lines read the same cell of one sheet after the other, =Jan!B8, =Feb!B8, =Mar!B8, and the typed numbers among them. */
export function* oneSheetEach(wb: Workbook): Generator<OneEach> {
  const order = new Map(wb.sheets.map((s, i) => [s.name, i]));
  if (order.size < 4) return;
  const same = (a: string, b: string | null) => { const x = a.trim().toLowerCase(), y = b?.trim().toLowerCase() ?? ''; return y.length > 1 && (x === y || x.startsWith(`${y} `) || y.startsWith(`${x} `)); };
  for (const way of ['column', 'row'] as const) for (const line of linesOf(wb, way).values()) {
    if (!line.some(c => c.formula?.includes('!')) || line.every(c => c.formula || typeof c.value !== 'number')) continue;
    for (const run of runs(wb, line, way)) {
      if (run.length < 3 || run.every(p => p.pattern)) continue;
      const parts = run.map(p => (p.pattern ? apart(p.cell) : null)), tally = new Map<string, number>();
      for (const p of parts) if (p) tally.set(p.pattern, (tally.get(p.pattern) ?? 0) + 1);
      const [pattern, count] = [...tally].sort((a, b) => b[1] - a[1])[0] ?? ['', 0], at = parts.flatMap((p, i) => (p?.pattern === pattern ? [i] : [])), first = at[0]!, last = at.at(-1)!;
      if (count < 2 || new Set(at.map(i => parts[i]!.sheet)).size < count || count < (last - first + 1) * 0.6) continue;
      const named = (i: number) => (way === 'column' ? rowName(wb, run[i]!.cell) : columnName(wb, run[i]!.cell)), used = new Set(at.map(i => parts[i]!.sheet));
      const base = order.get(parts[first]!.sheet)!, step = at.length > 1 ? (order.get(parts[last]!.sheet)! - base) / (last - first) : 0, inOrder = Math.abs(step) === 1 && at.every(i => order.get(parts[i]!.sheet) === base + step * (i - first)), byName = at.every(i => same(parts[i]!.sheet, named(i)));
      const target = (sheet: string) => refsIn((run[at[0]!]!.cell.formula ?? '').replace(OTHER, (m, _q, _w, area) => (area ? `${plainName(sheet)}!${area}` : m)), '').map(r => label(wb, key(r.sheet, r.r1, r.c1))).join('|');
      for (const [i, p] of run.entries()) {
        const inside = i > first && i < last;
        if (p.pattern || typeof p.cell.value !== 'number' || i < first - 1 || i > last + 1) continue;
        const next = inOrder ? wb.sheets[base + step * (i - first)]?.name : undefined, names = byName ? wb.sheets.filter(s => same(s.name, named(i))) : [];
        const sheet = names.length === 1 ? names[0]!.name : byName ? undefined : next;
        // The sheet must be free, and hold the same thing in the same place.
        const right = sheet && sheet !== p.cell.sheet && !used.has(sheet) && target(sheet) === target(parts[first]!.sheet) ? sheet : null;
        if (!right && !inside) continue;
        const like = run[at.reduce((a, b) => (Math.abs(b - i) < Math.abs(a - i) ? b : a))]!.cell, print = right && fromPattern(pattern.replace(/"§([^"]*)"/g, (_m, area: string) => `"§${area}"`), p.cell.row, p.cell.col);
        yield { cell: p.cell, way, formula: print ? print.replace(/"§([^"]*)"/g, (_m, area: string) => `${plainName(right!)}!${area}`) : null, like, count, inside };
      }
    }
  }
}
