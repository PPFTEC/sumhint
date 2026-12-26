import { calculate, readers } from './calc';
import { withResults } from './impact';
import { columnName, rowName } from './labels';
import { kindOf } from './show';
import { covered, formulaAt, linesOf, looseOf, most, patternOf, runs, type Place, type Way } from './lines';
import { plain } from './plain';
import { fromPattern, key, numToCol, refsIn, type Ref } from './refs';
import { oneSheetEach, sheetRuns } from './sheets';
import { fromTables } from './tables';
import { cellAt, isError, type Cell, type Workbook } from './workbook';

/** What tells us which formula was there. */
export type Basis = Way | 'sheets' | 'one sheet each' | 'table' | 'total' | 'earlier version';
export interface Overwritten {
  cell: string;
  /** what stands there now; null when somebody emptied the cell */
  typed: number | string | null;
  /** the formula that belongs there */
  formula: string;
  confidence: 'high' | 'medium'; basis: Basis;
  /** how many cells hold the same formula; for a total, how many numbers stand above it */
  neighbours: number;
  /** a cell nearby that still holds the same formula */
  like?: string;
  /** the neighbours hold {=...}, so this one has to as well */
  array?: true;
  /** so few cells hold this formula that one typed number is hardly an exception */
  few?: true;
  /** the neighbours only repeat the cell before them, so this may be a new amount from here on, such as a higher rent */
  carried?: true;
}
/** A row or a column where typed numbers and formulas are mixed, and nothing tells which of them is the exception. */
export interface Mixed { sheet: string; way: Way; at: number; name: string | null; typed: number }

interface Rule {
  basis: Basis;
  print(pattern: string, at: number): string | null;
  /** the places are every second, third or fourth one of a list; this is the formula of the list itself, if it has one */
  every?: string | null;
}

/** Finds what was typed where the cells around it all hold the same formula. */
export function findOverwritten(wb: Workbook): Overwritten[] { return search(wb).found; }

const searched = new WeakMap<Workbook, { found: Overwritten[]; mixed: Mixed[] }>();
export function search(wb: Workbook): { found: Overwritten[]; mixed: Mixed[] } {
  const known = searched.get(wb);
  if (known) return known;
  const found = new Map<string, Overwritten>(), unsure = new Map<string, { cell: Cell; way: Way }>(), others = new Map<string, Cell[]>();
  for (const line of linesOf(wb, 'row').values()) sumsBeside(line);
  for (const line of linesOf(wb, 'column').values()) sumAbove(line);
  for (const way of ['column', 'row'] as const) for (const line of linesOf(wb, way).values()) if (line.some(c => c.formula)) { compareAll(line, way); gaps(line, way); }
  for (const { run, print } of sheetRuns(wb)) check(run, { basis: 'sheets', print });
  for (const s of oneSheetEach(wb)) {
    const c = s.cell, k = key(c.sheet, c.row, c.col);
    if (found.has(k)) continue;
    // A line of typed numbers next to it is a period without a sheet of its own.
    const go = goesOn(c, [s.like], '', s.formula ?? '');
    if (!s.formula || !fits(c, s.formula, [s.like], false) || (go && go.typed > go.same)) { if (s.inside) unsure.set(k, { cell: c, way: s.way }); continue; }
    found.set(k, { cell: k, typed: c.value as number, formula: s.formula, confidence: s.inside && s.count >= 3 ? 'high' : 'medium', basis: 'one sheet each', neighbours: s.count, ...(s.count < 3 ? { few: true as const } : {}), ...next(s.like) });
  }
  for (const t of fromTables(wb)) found.set(t.cell, t);
  const out = { found: [...found.values()], mixed: mixed() };
  searched.set(wb, out);
  return out;

  /** Compares every unbroken stretch of a line, every 2nd, 3rd or 4th place of it, and all stretches that hold the same formula. */
  function compareAll(line: Cell[], way: Way) {
    const all = runs(wb, line, way);
    const compare = (run: Place[], every?: string | null) => { if (run.some(p => !p.pattern)) check(run, { basis: way, ...(every === undefined ? {} : { every }), print: (p, i) => formulaAt(p, run[i]!.cell) }); };
    for (const run of all) {
      const top = most(run);
      if (!top || run.length < 6 || run.every(p => p.pattern)) continue;
      const whole = top.count >= run.length * 0.6 ? top.pattern : null;
      for (let step = 2; step <= 4; step++) for (let from = 0; from < step && run.length >= 3 * step; from++) compare(run.filter((_, i) => i % step === from), whole);
    }
    for (const run of all) compare(run);
    const top = all.length > 1 ? most(all.flat()) : null;
    if (!top || top.count < 3) return;
    // A number that stands alone may be one of them.
    compare(all.filter(run => (run.length === 1 && !run[0]!.pattern) || run.some(p => p.pattern === top.pattern)).flat());
  }

  /** One series of places that should all hold the same formula. */
  function check(run: Place[], rule: Rule) {
    const top = most(run), typed = run.filter(p => !p.pattern).length;
    if (!top || top.count < 2 || !typed) return;
    const { pattern, count } = top, patterns = run.map(p => p.pattern), first = patterns.indexOf(pattern), last = patterns.lastIndexOf(pattern), way = rule.basis === 'sheets' ? null : (rule.basis as Way);
    if (way === 'row' && addsUp(pattern)) return; // rows of sums are looked at one by one, because a rate or an average may stand in them
    // Only the stretch between the first and the last formula counts: shipping, tax and totals below it are other lines.
    const enough = run.length >= 4 && count >= 3 && count >= (last - first + 1) * 0.6;
    // Every second place counts only when nothing but one typed number breaks the order; a total may follow.
    if (rule.every !== undefined && (!enough || typed > 1 || pattern === rule.every || patterns.slice(0, last).some(p => p && p !== pattern))) return;
    // In a short list one typed number is still an exception when the same formula stands on both sides of it.
    const few = !enough && typed === 1 && count + 2 >= run.length;
    // A formula that reads the place before it cannot stand in the first one: that is the opening balance or the first period.
    let late = last;
    while (late > 0 && (run[late]!.opens || patterns[late] !== pattern)) late--;
    const chain = way ? late > 0 && reads(run[late]!.cell, run[late]!.cell.formula!).some(r => within(r, run[late - 1]!.cell)) : /⟦s-\d+⟧/.test(pattern);
    const starts = chain ? evenly(patterns) : null, carried = chain && REPEATS.test(pattern);
    /**
     * A typed number next to this one is no obstacle when it belongs to another kind of line, such as a row of years.
     * In a list where every formula reads the place before it, two typed numbers at the start are what happened so far, and the plan follows.
     */
    const calm = (at: number) => {
      if (!run[at] || patterns[at]) return 'free';
      const c = run[at]!.cell, near = closest(run, patterns, pattern, at), formula = way && rule.print(pattern, at), go = formula ? goesOn(c, near, pattern, formula) : null;
      return way && ((go && refuses(go, false)) || (!chain && (!formula || readsItself(c, formula) || !fits(c, formula, [near[0]!], false)))) ? 'other line' : null;
    };
    run.forEach(({ cell: c, opens }, i) => {
      if (c.formula || typeof c.value !== 'number' || starts?.has(i)) return;
      const inside = i > first && i < last, edge = inside ? null : first === i + 1 ? calm(i - 1) : last === i - 1 ? calm(i + 1) : null;
      // One typed number at the very edge may be a mistake; several are normally real inputs, such as actual months before a forecast.
      if (!inside && !edge) return;
      const formula = rule.print(pattern, i), k = key(c.sheet, c.row, c.col), old = found.get(k);
      if (!formula || old?.basis === 'total' || old?.confidence === 'high' || (chain && ((first === i + 1 && edge === 'free') || (way && (opens || newName(c, way)))))) return;
      const near = closest(run, patterns, pattern, i), model = near[0]!, sure = inside && !few;
      if (readsItself(c, formula) || !fits(c, formula, sure ? near.slice(0, 2) : [model], sure, sure ? run.filter((_, j) => patterns[j] === pattern) : [])) return;
      if (way) {
        const go = goesOn(c, near, pattern, formula);
        if (go && refuses(go, sure)) { if (inside && go.typed > go.same) unsure.set(k, { cell: c, way: way === 'column' ? 'row' : 'column' }); return; }
        if (!go && (edge === 'other line' || (opens && (run.length < 2 || !run[i + 1] || run[i + 1]!.opens)) || (!(way === 'row' && staysIn(pattern, way)) && named(c, way) !== named(model, way)))) return;
      }
      if (!enough && !(few && patterns[i - 1] === pattern && patterns[i + 1] === pattern)) { if (inside && way) unsure.set(k, { cell: c, way }); return; }
      if (old && !inside) return;
      found.set(k, { cell: k, typed: c.value, formula, confidence: sure && !carried ? 'high' : 'medium', basis: rule.basis, neighbours: count, ...(few ? { few: true as const } : {}), ...(carried ? { carried: true as const } : {}), ...next(model) });
    });
  }

  /** What a formula reads, with names and table columns written as cells. */
  function reads(c: Cell, formula: string): Ref[] {
    let text = formula;
    try { text = plain(wb, c, formula); } catch { /* then only what can be seen */ }
    return refsIn(text, c.sheet);
  }
  /** An input next to the formulas that use it is not one of them: B2 before =$B2/12. */
  function readsItself(c: Cell, formula: string): boolean { return reads(c, formula).some(r => within(r, c)); }

  /**
   * The formula finds here what it finds next door. Where it would read an empty cell or a text instead of a number, another kind of line begins,
   * such as a lump sum without a quantity. Unless the formula has to live with texts in the other lines too.
   */
  function fits(c: Cell, formula: string, models: (Cell | undefined)[], loose: boolean, all: Place[] = []): boolean {
    const here = reads(c, formula), there = models.flatMap(m => (m ? [reads(m, m.formula!)] : []));
    if (loose) return here.every((r, i) => holdsNumber(r) || there.some(t => !t[i] || !holdsNumber(t[i]!)) || (typeof wb.cells.get(key(r.sheet, r.r1, r.c1))?.value === 'string' && all.slice(0, 200).some(({ cell: m }) => { const t = reads(m, m.formula!)[i]; return !!t && !holdsNumber(t); })));
    const kind = (r: Ref) => (r.r1 !== r.r2 || r.c1 !== r.c2 ? holdsNumber(r) : kindIn(wb.cells.get(key(r.sheet, r.r1, r.c1))));
    return there.every(t => t.length === here.length && here.every((r, i) => kind(r) === kind(t[i]!)));
  }
  function holdsNumber(r: Ref): boolean {
    if ((r.r2 - r.r1 + 1) * (r.c2 - r.c1 + 1) > 500) return true;
    for (let y = r.r1; y <= r.r2; y++) for (let x = r.c1; x <= r.c2; x++) { const v = wb.cells.get(key(r.sheet, y, x)); if (v && (v.formula || typeof v.value === 'number')) return true; }
    return false;
  }

  /**
   * The rest of the row, compared with the most similar of the rows next to it: how many cells hold the same formula there, how many are typed.
   * A line of typed numbers is a line of inputs, such as a fixed rent, and a row of years or of totals does not go on at all.
   */
  function goesOn(c: Cell, models: Cell[], pattern: string, formula: string): Likeness | null {
    const ranges = reads(c, formula).filter(r => r.r1 !== r.r2 || r.c1 !== r.c2);
    let best: Likeness | null = null;
    for (const model of models) {
      const down = c.col === model.col, way = down ? 'row' : 'column', all: Likeness = { same: 0, typed: 0, other: 0 }, alike: Likeness = { same: 0, typed: 0, other: 0 }, stays = staysIn(pattern, down ? 'column' : 'row');
      for (const m of linesOf(wb, way).get(`${c.sheet}!${down ? model.row : model.col}`) ?? []) {
        if (!m.formula || m === model || (down ? Math.abs(m.col - c.col) : Math.abs(m.row - c.row)) > 20) continue;
        const x = wb.cells.get(down ? key(c.sheet, c.row, m.col) : key(c.sheet, m.row, c.col)), p = patternOf(m)!;
        const what = x?.formula ? (patternOf(x) === p || looseOf(x) === looseOf(m) ? 'same' : 'other') : typeof x?.value !== 'number' ? 'other' : ranges.some(r => within(r, x)) ? null : 'typed';
        if (what) { all[what]++; if (stays && staysIn(p, down ? 'column' : 'row')) alike[what]++; }
      }
      // A formula that stays in its own column, such as sales less costs, is compared with others of that kind first.
      const now = alike.same + alike.typed + alike.other || (stays && !down) ? alike : all;
      if (now.same + now.typed + now.other && (!best || now.same - now.typed - now.other > best.same - best.typed - best.other)) best = now;
    }
    return best;
  }
  /** Is this line called a total, or a year among months? */
  function named(c: Cell, way: Way): boolean { return way === 'column' ? TOTAL.test(rowName(wb, c) ?? '') : TOTAL.test(columnName(wb, c) ?? '') || YEAR.test(columnName(wb, c) ?? ''); }
  /** A list starts again where a new name stands in front of it and goes on in the next line: Product 1, Product 1, Product 2, Product 2. */
  function newName(c: Cell, way: Way): boolean {
    const down = way === 'column', at = (step: number, i: number) => wb.cells.get(down ? key(c.sheet, c.row + step, i) : key(c.sheet, i, c.col + step));
    for (let i = (down ? c.col : c.row) - 1; i >= 1 && i > (down ? c.col : c.row) - 20; i--) {
      const x = at(0, i);
      if (x && !x.formula && x.value !== null && (typeof x.value === 'string' || !down) && at(1, i)?.value === x.value && at(-1, i)?.value !== x.value) return true;
    }
    return false;
  }

  /** A text or an empty cell exactly between two equal formulas, in a row where everything the formula needs is there. */
  function gaps(line: Cell[], way: Way) {
    const at = (c: Cell) => (way === 'column' ? c.row : c.col), here = new Map(line.map(c => [at(c), c])), groups = new Map<string, Cell[]>();
    for (const c of line) { const p = patternOf(c); if (p) { const g = groups.get(p); if (g) g.push(c); else groups.set(p, [c]); } }
    for (const [p, group] of groups) {
      const from = at(group[0]!), to = at(group[group.length - 1]!), holes: Overwritten[] = [], most = Math.max(1, group.length * 0.1);
      // A column that is not added up in a row of sums is empty on purpose.
      if (group.length < 4 || to - from + 1 === group.length || to - from > 3 * line.length + 50 || (way === 'row' && addsUp(p))) continue;
      let model = group[0]!, count = 0;
      for (let i = from; i <= to && count <= most; i++) {
        const x = here.get(i);
        if (x?.formula || x?.spill || (x && x.value !== null && typeof x.value !== 'string')) { if (x.formula && patternOf(x) === p) model = x; continue; }
        const row = way === 'column' ? i : model.row, col = way === 'column' ? model.col : i, k = key(model.sheet, row, col), c = x ?? cellAt(wb, k), formula = fromPattern(p, row, col);
        if (covered(wb, c.sheet).has(k) || !formula || readsItself(c, formula) || !fits(c, formula, [model], false)) continue;
        count++;
        const b = here.get(i + 1);
        if (at(model) === i - 1 && b && patternOf(b) === p && fits(c, formula, [b], false)) holes.push({ cell: k, typed: c.value as string | null, formula, confidence: 'medium', basis: way, neighbours: group.length, ...next(model) });
      }
      // One gap is a slip; many are the way this sheet is written.
      if (count <= most) for (const h of holes) if (!found.has(h.cell)) found.set(h.cell, h);
    }
  }

  /** A typed number in a row of sums. It should be close to what its own column adds up to, or to what the formula above it would give here. */
  function sumsBeside(line: Cell[]) {
    if (!line.some(c => c.formula && addsUp(patternOf(c)!)) || line.every(c => c.formula || typeof c.value !== 'number')) return;
    line.forEach((c, i) => {
      if (c.formula || typeof c.value !== 'number' || c.spill || kindOf(c.format) === 'date') return;
      // A text in between means that the sums belong to another table.
      const beside = [-1, 1].map(step => { for (let j = i + step; line[j] && (typeof line[j]!.value !== 'string' || line[j]!.formula); j += step) if (line[j]!.formula && addsUp(patternOf(line[j]!)!)) return line[j]!; return null; });
      const like = beside.flatMap(x => x ?? []).sort((a, b) => distance(a, c) - distance(b, c))[0], formula = like && formulaAt(patternOf(like)!, c), list = formula ? refsIn(formula, c.sheet).flatMap(numbers) : [];
      if (!formula || list.length < 2) return;
      const k = key(c.sheet, c.row, c.col), whole = add(list), other = above(c), p = other && patternOf(other.cell)!;
      // What do the other cells of this row hold under the same kind of column, and what do the other rows of sums hold here: a sum, or the formula of the column?
      const alike = p ? [...line.filter(x => x !== c && x.formula && patternOf(above(x)?.cell ?? x) === p), ...inOtherSums(c, like!, p)] : [], sums = alike.some(x => addsUp(patternOf(x)!)), same = !sums && alike.some(x => patternOf(x) === p);
      const result = other && !sums ? calculate(withResults(wb), new Map([[k, other.formula]]), { only: new Set([k]) }).value(k) : null, own = refsIn(formula, c.sheet).some(typedIn), rate = typeof result === 'number' && (same || off(result, whole) > (own ? 1e-9 : 0.005)) ? result : null;
      const toSum = Math.abs(c.value - whole), toRate = rate === null ? Infinity : Math.abs(c.value - rate);
      // Two results close to each other, or a list that holds typed numbers itself: this number cannot tell which formula was meant.
      const either = rate !== null && !same && (own || off(rate, whole) < 0.5);
      if (rate !== null && (same || (!either && toRate < toSum / 2 && off(c.value, rate) <= 0.35))) {
        found.set(k, { cell: k, typed: c.value, formula: other!.formula, confidence: same ? 'high' : 'medium', basis: 'column', neighbours: linesOf(wb, 'column').get(`${c.sheet}!${c.col}`)!.filter(x => patternOf(x) === p).length, ...next(other!.cell) });
      } else if ((!either && toSum < toRate / 2 && off(c.value, whole) <= 0.35) || (rate === null && beside[0] && beside[1] && (c.value > Math.max(...list) || c.value < Math.min(...list)) && !isRate(c, formula))) total(c, formula, list.length, like);
      else unsure.set(k, { cell: c, way: 'row' });
    });
  }
  /** A price, a rate or a discount: the lines multiply it by another cell of the same line, or it is a share. A sum of these means nothing. */
  function isRate(c: Cell, formula: string): boolean {
    const area = refsIn(formula, c.sheet)[0]!;
    for (let y = area.r1, looked = 0; y <= area.r2 && looked < 5; y++) {
      const x = wb.cells.get(key(c.sheet, y, c.col));
      if (typeof x?.value !== 'number') continue;
      looked++;
      if (kindOf(x.format) === 'percent') return true;
      for (const r of readers(wb).of(key(c.sheet, y, c.col)).slice(0, 20)) {
        const line = wb.cells.get(r);
        if (line?.sheet === c.sheet && line.row === y && line.formula && multiplies(patternOf(line)!, c.col - line.col, c.col)) return true;
      }
    }
    return false;
  }
  function typedIn(r: Ref): boolean {
    for (let y = r.r1; y <= r.r2; y++) { const x = wb.cells.get(key(r.sheet, y, r.c1)); if (x && !x.formula && typeof x.value === 'number') return true; }
    return false;
  }
  /** The cells of this column in other rows where the neighbour holds a sum too. */
  function inOtherSums(c: Cell, like: Cell, p: string): Cell[] {
    const name = `${c.sheet}!${c.col} ${like.col} ${p}`;
    let known = others.get(name);
    if (!known) {
      const rows = (linesOf(wb, 'column').get(`${c.sheet}!${like.col}`) ?? []).filter(x => x.formula && addsUp(patternOf(x)!)).slice(0, 200).flatMap(x => wb.cells.get(key(c.sheet, x.row, c.col)) ?? []);
      others.set(name, known = rows.filter(x => x.formula && (patternOf(x) === p || patternOf(above(x)?.cell ?? x) === p)));
    }
    return known;
  }
  /** The formula of the lines above, as it would read here, when it is not a sum itself. */
  function above(c: Cell): { cell: Cell; formula: string } | null {
    for (let row = c.row - 1; row >= 1 && row >= c.row - 4; row--) {
      const x = wb.cells.get(key(c.sheet, row, c.col)), p = x && patternOf(x);
      if (!p) { if (typeof x?.value === 'string') return null; continue; }
      const formula = !addsUp(p) && staysIn(p, 'column') ? formulaAt(p, c) : null;
      return formula && !readsItself(c, formula) && fits(c, formula, [x], true) ? { cell: x!, formula } : null;
    }
    return null;
  }
  /** A row called "Total" whose typed number is not what the list above it adds up to. */
  function sumAbove(line: Cell[]) {
    const all = runs(wb, line, 'column');
    all.forEach((run, i) => {
      const c = run[run.length - 1]!.cell, k = key(c.sheet, c.row, c.col);
      if (c.formula || typeof c.value !== 'number' || found.has(k) || unsure.has(k) || !TOTAL.test(rowName(wb, c) ?? '')) return;
      const before = run.length === 1 && all[i - 1]?.at(-1)!.cell.row === c.row - 2 ? all[i - 1]! : run.slice(0, -1), isTotal = (x: Cell) => (x.formula ? addsUp(patternOf(x)!) : false) || TOTAL.test(rowName(wb, x) ?? '');
      const higher = all.slice(0, i + (run.length > 1 ? 1 : 0)).flat().map(p => p.cell).filter(x => x !== c), totals = higher.filter(isTotal), right = before.map(p => p.cell);
      // The lines right above, or else the totals further up, or else everything further up.
      const lists = [...(right.some(isTotal) ? [] : [right]), totals.length ? totals : higher];
      for (const list of lists) {
        if (list.length < 2) continue;
        const top = list[0]!, end = list[list.length - 1]!, area = { sheet: c.sheet, r1: top.row, r2: end.row, c1: c.col, c2: c.col }, whole = add(list.flatMap(x => numbers({ ...area, r1: x.row, r2: x.row }))), wrong = off(c.value, whole);
        if (wrong > 0.35 || (wrong < 1e-9 && !list.some(x => x.formula))) continue;
        if ((c.value === 1 || c.value === 100) && wrong <= 0.02) continue; // shares that were rounded one by one
        // When another formula adds up the same list, this number is something else, such as a limit.
        if (readers(wb).of(key(top.sheet, top.row, top.col)).some(r => { const x = wb.cells.get(r); return x?.formula && reads(x, x.formula).some(a => within(a, top) && within(a, end)); })) continue;
        const col = numToCol(c.col);
        return total(c, list === totals ? list.map(x => `${col}${x.row}`).join('+') : `SUM(${col}${top.row}:${col}${end.row})`, list.length);
      }
    });
  }
  function total(c: Cell, formula: string, neighbours: number, like?: Cell) {
    const k = key(c.sheet, c.row, c.col);
    found.set(k, { cell: k, typed: c.value as number, formula, confidence: like ? 'high' : 'medium', basis: 'total', neighbours, ...(like ? next(like) : {}) });
  }
  function numbers(r: Ref): number[] {
    const out: number[] = [];
    if (r.r2 - r.r1 < 100000) for (let y = r.r1; y <= r.r2; y++) {
      const k = key(r.sheet, y, r.c1), x = wb.cells.get(k), v = x?.formula && x.value === null ? withResults(wb).cells.get(k)!.value : x?.value;
      if (typeof v === 'number') out.push(v);
    }
    return out;
  }

  function mixed(): Mixed[] {
    const out = new Map<string, Mixed>();
    for (const [k, { cell: c, way }] of unsure) {
      if (found.has(k)) continue;
      const at = way === 'column' ? c.col : c.row, name = `${c.sheet}!${way}${at}`, m = out.get(name);
      if (m) m.typed++; else out.set(name, { sheet: c.sheet, way, at, name: way === 'column' ? columnName(wb, c) : rowName(wb, c), typed: 1 });
    }
    return [...out.values()];
  }
}

/** Nothing but the cell before this one, as in =G2. */
const REPEATS = /^\+?⟦(?:r0c-\d+|r-\d+c0)⟧$/;
/** Is this column one side of a multiplication with another cell of the same line, as the price in =B5*C5*12 or the discount in =B5*(1-D5)? */
function multiplies(pattern: string, away: number, col: number): boolean {
  const it = `⟦r0(?:c${away}|C${col})⟧`, other = pattern.replace(new RegExp(it, 'g'), '');
  return /⟦r0[cC]/.test(other) && new RegExp(`(?:${it}|\\([^()]*${it}[^()]*\\))\\s*\\*|\\*\\s*(?:${it}|\\([^()]*${it}[^()]*\\))`).test(pattern);
}
/** Words for a sum, in the languages we could think of. */
const TOTAL = /(?:^|[^\p{L}])(?:(?:sub|grand )?-?total|totals|totaal|totale|sum|suma|summe|somme|gesamt|insgesamt|razem|overall|together|altogether)(?=$|[^\p{L}])|^all /iu;
const YEAR = /(?:^|[^\p{L}])(?:year|annual|ytd|jahr|année|an|año|anno|rok)(?=$|[^\p{L}])/iu;
const vertical = new Map<string, boolean>();
/** Nothing but a sum of cells above, in the same column: SUM(B2:B9), SUBTOTAL(9,B2:B9) or B9+B17. */
function addsUp(pattern: string): boolean {
  let known = vertical.get(pattern);
  if (known === undefined) vertical.set(pattern, known = /⟦r-\d+c0⟧/.test(pattern) && /^(?:SUM|[(),:+\s])*$/i.test(pattern.replace(/⟦(?:R\d+|r-\d+)c0⟧/g, '').replace(/SUBTOTAL\((?:10)?9,/gi, '(')) && /[:+,]/.test(pattern));
  return known;
}

const inOwn = new Map<string, boolean>();
/** The formula reads only its own row (in a column) or only its own column (in a row). */
function staysIn(pattern: string, way: Way): boolean {
  const name = way + pattern;
  let known = inOwn.get(name);
  if (known === undefined) inOwn.set(name, known = !(way === 'column' ? /⟦(?!r0c|r0C)|!/ : /⟦(?!(?:R\d+|r-?\d+)c0⟧)|!/).test(pattern));
  return known;
}

interface Likeness { same: number; typed: number; other: number }
const refuses = (l: Likeness, sure: boolean) => (sure ? l.typed > Math.max(1, l.same) || l.other > l.same : l.typed > l.same || (l.other >= l.same && l.other > 0));
/** The neighbour that still holds the formula. */
const next = (like: Cell) => ({ like: key(like.sheet, like.row, like.col), ...(like.array ? { array: true as const } : {}) });
const within = (r: Ref, c: Cell) => r.sheet === c.sheet && c.row >= r.r1 && c.row <= r.r2 && c.col >= r.c1 && c.col <= r.c2;
const distance = (a: Cell, b: Cell) => Math.abs(a.row - b.row) + Math.abs(a.col - b.col);
const kindIn = (c: Cell | undefined) => (!c || c.value === '' ? 'nothing' : c.value === null ? (c.formula ? 'number' : 'nothing') : isError(c.value) ? 'error' : typeof c.value);
const add = (list: number[]) => list.reduce((a, b) => a + b, 0);
const off = (typed: number, right: number) => (right ? Math.abs(typed - right) / Math.abs(right) : Infinity);
/** The three nearest places that hold the formula, the nearest first. */
function closest(run: Place[], patterns: (string | null)[], pattern: string, i: number): Cell[] {
  const out: Cell[] = [];
  for (let d = 1; out.length < 3 && d < run.length; d++) for (const j of [i - d, i + d]) if (patterns[j] === pattern && out.length < 3) out.push(run[j]!.cell);
  return out;
}
/** Typed numbers at equal distances: every list below the other starts with its own. */
function evenly(patterns: (string | null)[]): Set<number> | null {
  for (let d = 3; 2 * d < patterns.length; d++) {
    const at = new Set<number>();
    for (let i = 0; i < patterns.length && !patterns[i]; i += d) at.add(i);
    if (at.size === Math.ceil(patterns.length / d)) return at;
  }
  return null;
}
