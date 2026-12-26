import { functionsNotKnown, hasAllResults, readers } from './calc';
import { search, type Basis, type Mixed, type Overwritten } from './find';
import { downstream, measure, pathTo, type Effect, type Impact, type Lost } from './impact';
import { columnName, hiddenBy, label, resultLabel } from './labels';
import { box, key, numToCol } from './refs';
import { review, type Intended } from './review';
import { change, show } from './show';
import { compare, together, type Comparison, type Proven } from './versions';
import { cellAt, isError, type Value, type Workbook } from './workbook';

type Hidden = ReturnType<typeof hiddenBy>;
export interface Step { cell: string; label: string; now: string; after: string; hidden: Hidden }
/** What happens to one final result, in values and in the words the screen uses. */
export interface Outcome {
  cell: string; label: string; now: Value; after: Value; difference: number | null;
  nowText: string; afterText: string; /** "42,300 higher", or null when an error or a text is involved */ change: string | null;
  /** the typed number hides an error, or removes one */
  error: 'appears' | 'goes' | null;
}
/** A result that may change, and the first formula on the way to it that cannot be calculated here. */
export interface Unknown { cell: string; label: string; because: string; /** functions in that formula which this page does not know */ uses: string[] }
export interface Item {
  cell: string; label: string;
  /** what stands in the cell; empty when somebody emptied it */
  typed: string; kind: 'number' | 'text' | 'empty';
  /** what the formula gives; empty when it cannot be calculated here */
  should: string; shouldFail: boolean; known: boolean; formula: string;
  sure: 'proven' | 'table' | 'high' | 'medium'; basis: Basis; neighbours: number; /** a cell nearby holds the same formula */ like: boolean;
  /** what the formula gave in the earlier version, and whether that is the number typed here now */
  gave: { text: string; same: boolean } | null;
  /** see Overwritten */ few?: true; carried?: true;
  /** does another cell read this one? 'maybe' when some formulas hide what they read */ used: 'no' | 'maybe' | 'yes';
  /** a pivot table reads this cell or one that changes with it */ pivot?: true;
  effect: Outcome | null; unknown: Unknown | null; hidden: Hidden; around: Around; /** the comment on the cell */ comment: string | null;
  was?: { typed: string; reason: string; by: string; on: string; /** what changed since then */ changed: 'number' | 'formula'; gave: string };
  /** the exact values, for a note that holds only as long as they do not change */
  exact: Overwritten['typed']; gives: Value;
}
export interface Around { columns: { letter: string; name: string | null }[]; rows: { number: number; cells: { text: string; kind: 'text' | 'formula' | 'number' | 'empty' | 'typed' }[] }[] }
export interface Result extends Outcome {
  /** no formula is chosen yet, so this is what the number that matters most does by itself */
  alone: boolean;
  /** the chosen formulas change this result one by one, but together they cancel out; `each` when that is true for every one of them */
  stays: boolean; each: boolean;
  /** the person asked for this result instead of the one that changes most */ followed: boolean;
  trail: Step[]; /** cells left out of the middle of a very long path */ skipped: number;
  /** a decision or a check that says something else now */
  turns: Outcome[];
  /** more cells like those in `turns`, by name */ turnsToo: string[];
  others: Outcome[]; /** how many more there are */ more: number;
}
export interface Report {
  sheets: number; hiddenSheets: number; formulas: number;
  open: Item[]; intended: { cell: string; label: string; typed: string; reason: string; by: string; on: string; exact: Overwritten['typed']; gave: Value }[];
  /** the final result that changes most when the chosen formulas are put back */
  result: Result | null;
  unknown: { list: Unknown[]; more: number };
  /** rows and columns where nothing tells which numbers are the exception */
  mixed: Mixed[];
  /** formulas whose sources cannot be seen, such as OFFSET: an effect that passes through them can be missed */
  blind: number;
  /** false when the file holds formulas without their results, so our numbers could not be compared with the file */
  checked: boolean;
  /** null when no earlier version is open */ earlier: Omit<Comparison, 'proven'> | null;
}
export interface Progress { stage: 'search' | 'effect'; done: number; total: number }
export interface Options { /** cells whose formula goes back */ chosen?: ReadonlySet<string>; /** the result to follow instead of the one that changes most */ follow?: string | null; progress?: (p: Progress) => void }

/** The formula as a person sees it in the spreadsheet program, without the prefixes used only inside the file. */
export const readable = (formula: string) => formula.replace(/_xl(?:fn|ws|pm)\./g, '').replace(/\[\[#This Row\],\[([^[\]]*)\]\]/g, '[@[$1]]').replace(/\[@\[([\w]+)\]\]/g, '[@$1]');

function around(wb: Workbook, k: string): Around {
  const c = cellAt(wb, k), cols = [...new Set([1, c.col - 2, c.col - 1, c.col, c.col + 1])].filter(x => x >= 1).sort((a, b) => a - b), top = Math.max(1, c.row - 2);
  const out: Around = { columns: cols.map(col => ({ letter: numToCol(col), name: columnName(wb, { ...c, row: top, col, format: undefined }) })), rows: [] };
  for (let r = top; r <= c.row + 2; r++) out.rows.push({ number: r, cells: cols.map(col => {
    const x = wb.cells.get(key(c.sheet, r, col)), here = r === c.row && col === c.col;
    if (!x || x.value === null) return { text: '', kind: here ? ('typed' as const) : ('empty' as const) };
    return { text: show(x.value, x.format, wb.date1904), kind: here ? ('typed' as const) : x.formula || x.spill ? ('formula' as const) : typeof x.value === 'number' ? ('number' as const) : ('text' as const) };
  }) });
  return out;
}

function outcome(wb: Workbook, e: Effect): Outcome {
  const f = wb.cells.get(e.cell)?.format;
  return {
    cell: e.cell, label: resultLabel(wb, e.cell), now: e.now, after: e.restored, difference: e.difference,
    nowText: show(e.now, f, wb.date1904), afterText: show(e.restored, f, wb.date1904), change: change(e.now, e.restored, f),
    error: isError(e.restored) ? 'appears' : isError(e.now) ? 'goes' : null,
  };
}
function unknown(wb: Workbook, l: Lost, formulas: ReadonlyMap<string, string>): Unknown {
  return { cell: l.cell, label: resultLabel(wb, l.cell), because: l.because, uses: functionsNotKnown(formulas.get(l.because) ?? wb.cells.get(l.because)?.formula ?? '') };
}

/** What one typed number does. The new values of all cells are not kept, because there can be thousands of numbers with thousands of cells each. */
interface Brief { restored: Value; top: Effect | null; lost: Lost | null }
interface Kept { briefs: Map<string, Brief>; full: Map<string, Impact> }
const kept = new WeakMap<Workbook, Kept>(), numbers = new WeakMap<Workbook, number>();
let opened = 0;
/** Measuring again after every click would repeat the same work, so each answer is kept as long as the file is open. */
function remember(wb: Workbook, earlier: Workbook | null) {
  let all = kept.get(wb);
  if (!all) kept.set(wb, all = { briefs: new Map(), full: new Map() });
  if (earlier && !numbers.has(earlier)) numbers.set(earlier, ++opened);
  const id = (i: Overwritten) => `${i.cell}=${i.array ? '{' : ''}${i.formula}${i.basis === 'earlier version' && earlier ? ` ${numbers.get(earlier)}` : ''}`;
  const { briefs, full } = all;
  return {
    brief(i: Overwritten, tick?: () => void): Brief {
      let b = briefs.get(id(i));
      if (!b) { const m = measure(wb, [i], tick, earlier); briefs.set(id(i), b = { restored: m.restored, top: m.results[0] ?? null, lost: m.lost[0] ?? null }); }
      return b;
    },
    all(items: Overwritten[], tick?: () => void): Impact {
      const name = items.map(id).sort().join('\n');
      let m = full.get(name);
      if (!m) { if (full.size > 7) full.delete(full.keys().next().value!); full.set(name, m = measure(wb, items, tick, earlier)); }
      return m;
    },
    has: (items: Overwritten[]) => full.has(items.map(id).sort().join('\n')),
  };
}

/** Everything that was found, by one file or by both. */
export function findings(wb: Workbook, earlier: Workbook | null): { all: Map<string, Overwritten>; earlier: Report['earlier'] } {
  const v = earlier ? compare(earlier, wb) : null;
  return { all: together(search(wb).found, v?.proven ?? [], earlier), earlier: v && { moved: v.moved, gone: v.gone, added: v.added, homeless: v.homeless } };
}

const STEPS = 20; // of a very long path, this many cells at each end
/** Everything the screen needs, as plain data. */
export function report(wb: Workbook, earlier: Workbook | null, confirmed: ReadonlyMap<string, Intended>, { chosen = new Set(), follow = null, progress = () => {} }: Options = {}): Report {
  let formulas = 0;
  for (const c of wb.cells.values()) if (c.formula) formulas++;
  progress({ stage: 'search', done: 0, total: formulas });
  const { all, earlier: compared } = findings(wb, earlier), list = [...all.values()], memory = remember(wb, earlier);

  // How much there is to calculate, so the screen can say how far it is.
  const noted = list.filter(f => confirmed.get(f.cell)?.gave !== undefined), first = list.filter(f => !confirmed.has(f.cell)), want = list.filter(f => chosen.has(f.cell));
  let total = [...first, ...noted].reduce((n, f) => n + downstream(wb, [f.cell]).size, 0) + downstream(wb, list.map(f => f.cell)).size + (want.length > 1 && !memory.has(want) ? downstream(wb, want.map(f => f.cell)).size : 0), done = 0;
  const tick = () => { if (++done % 16 === 0) progress({ stage: 'effect', done: Math.min(done, total), total }); };
  progress({ stage: 'effect', done: 0, total });

  const sorted = review(list, confirmed, f => memory.brief(f, tick).restored), left = [...sorted.open, ...sorted.askAgain];
  const size = (f: Overwritten) => { const e = memory.brief(f, tick).top; return !e ? -1 : isError(e.now) || isError(e.restored) ? Infinity : e.difference === null ? 0 : Math.abs(e.difference); };
  const by = new Map(left.map(f => [f, size(f)]));
  // A new amount that is carried forward is often meant, so it comes after what was typed over.
  left.sort((a, b) => { const x = by.get(a)!, y = by.get(b)!; return +!!a.carried - +!!b.carried || (x === y ? 0 : y - x); });
  // The headline speaks about the first one. A number whose whole effect is not known may matter more, so it comes next.
  if (left.length > 2) { const [top, ...rest] = left; left.splice(0, left.length, top!, ...rest.filter(f => memory.brief(f).lost), ...rest.filter(f => !memory.brief(f).lost)); }
  const reads = readers(wb), inPivot = (k: string) => { const { r1, c1 } = box(k.slice(k.lastIndexOf('!') + 1)), sheet = k.slice(0, k.lastIndexOf('!')); return wb.pivots!.some(p => p.sheet === sheet && r1 >= p.r1 && r1 <= p.r2 && c1 >= p.c1 && c1 <= p.c2); };
  const open = left.map((f): Item => {
    const b = memory.brief(f), note = confirmed.get(f.cell), c = wb.cells.get(f.cell), format = c?.format ?? (f.like && wb.cells.get(f.like)?.format) ?? undefined, say = (v: Value | undefined) => show(v, format, wb.date1904), gave = (f as Partial<Proven>).gave ?? null;
    return {
      cell: f.cell, label: label(wb, f.cell), typed: say(f.typed), kind: f.typed === null ? 'empty' : typeof f.typed === 'number' ? 'number' : 'text', exact: f.typed,
      should: say(b.restored), shouldFail: isError(b.restored), known: b.restored !== null, gives: b.restored,
      formula: readable(f.formula), sure: f.basis === 'earlier version' ? 'proven' : f.basis === 'table' ? 'table' : f.confidence, basis: f.basis, neighbours: f.neighbours, like: !!f.like,
      gave: gave === null ? null : { text: say(gave), same: gave === f.typed }, ...(f.few ? { few: true as const } : {}), ...(f.carried ? { carried: true as const } : {}),
      used: reads.of(f.cell).length ? 'yes' : reads.blind.length ? 'maybe' : 'no', ...(wb.pivots && [...downstream(wb, [f.cell]).keys()].some(inPivot) ? { pivot: true as const } : {}),
      effect: b.top && outcome(wb, b.top), unknown: b.lost && unknown(wb, b.lost, new Map([[f.cell, f.formula]])), hidden: hiddenBy(wb, f.cell), around: around(wb, f.cell), comment: c?.note ?? null,
      ...(note ? { was: { typed: say(note.typed), reason: note.reason, by: note.by, on: note.on, changed: note.typed === f.typed ? ('formula' as const) : ('number' as const), gave: say(note.gave) } } : {}),
    };
  });

  const back = left.filter(f => chosen.has(f.cell)), alone = !back.length, use = alone ? left.slice(0, 1) : back;
  let result: Result | null = null, lost: Lost[] = [];
  if (use.length) {
    const i = memory.all(use, tick), each = [...new Set(use.map(f => memory.brief(f).top?.cell ?? ''))].filter(Boolean), stays = !follow && use.length > 1 && each.length > 0 && each.every(c => i.from.has(c) && !i.values.has(c));
    const same = (c: string): Effect => { const { value } = cellAt(wb, c); return { cell: c, now: value, restored: value, difference: 0 }; }, top = stays ? same(each[0]!) : i.results.find(e => e.cell === follow) ?? i.results[0]; lost = i.lost;
    if (top) {
      // The path starts at the number that matters most for this result.
      let path: string[] | null = null;
      for (const f of use.slice(0, 50)) { const from = downstream(wb, [f.cell]); if (from.has(top.cell)) { path = pathTo({ from }, top.cell); break; } }
      path ??= pathTo(i, top.cell);
      const rest = i.results.filter(e => e !== top), words = (e: Effect) => e.difference === null && !isError(e.now) && !isError(e.restored), others = rest.filter(e => !words(e)), turns = rest.filter(words), long = path.length > 2 * STEPS;
      result = {
        ...outcome(wb, top), ...(stays ? { change: null } : {}), alone, stays, each: stays && use.every(f => memory.brief(f).top?.cell === top.cell), followed: !!follow && top.cell === follow,
        turns: turns.slice(0, 3).map(e => outcome(wb, e)), turnsToo: turns.slice(3).map(e => resultLabel(wb, e.cell)), others: others.slice(0, 8).map(e => outcome(wb, e)), more: Math.max(0, others.length - 8),
        skipped: long ? path.length - 2 * STEPS : 0,
        trail: (long ? [...path.slice(0, STEPS), ...path.slice(-STEPS)] : path).map(c => {
          const x = cellAt(wb, c), now = show(x.value, x.format, wb.date1904);
          return { cell: c, label: label(wb, c), now, after: i.values.has(c) ? show(i.values.get(c), x.format, wb.date1904) : now, hidden: hiddenBy(wb, c) };
        }),
      };
    }
  }
  if (result) {
    const shown = [result, ...result.turns, ...result.others], times = new Map<string, number>();
    for (const o of shown) times.set(o.label, (times.get(o.label) ?? 0) + 1);
    for (const o of shown) if (times.get(o.label)! > 1) o.label = `${o.label} (${o.cell.slice(o.cell.lastIndexOf('!') + 1)})`;
  }
  const put = new Map(use.map(f => [f.cell, f.formula]));
  return {
    sheets: wb.sheets.length, hiddenSheets: wb.sheets.filter(s => s.hidden).length, formulas, open,
    intended: sorted.intended.map(f => ({ cell: f.cell, label: label(wb, f.cell), typed: show(f.typed, wb.cells.get(f.cell)?.format, wb.date1904) || 'an empty cell', reason: f.note.reason, by: f.note.by, on: f.note.on, exact: f.note.typed, gave: f.note.gave ?? null })),
    result, unknown: { list: lost.slice(0, 3).map(l => unknown(wb, l, put)), more: Math.max(0, lost.length - 3) }, mixed: search(wb).mixed,
    blind: reads.blind.length, checked: hasAllResults(wb), earlier: compared,
  };
}
