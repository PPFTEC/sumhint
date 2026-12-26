import { appendFileSync } from 'node:fs';
import { calculate } from '../src/calc';
import { search } from '../src/find';
import { downstream } from '../src/impact';
import { key } from '../src/refs';
import { readWorkbook, type Value, type Workbook } from '../src/workbook';
import { build } from './build';
import { rng } from './generate';
import { LATER, LAYOUTS, type Layout } from './layouts';

/**
 * How many real inputs are reported by mistake, and how many typed numbers are missed, in sheets laid out the way small companies build them.
 * LAYOUTS_LOG=file writes one line per sheet.
 */
const plain = (f: string) => f.replace(/\$/g, '');

interface Score { inputs: number; falseAlarms: string[]; mixed: string[]; planted: number; missed: string[]; wrong: string[]; extra: string[]; together: number; missedTogether: number }
/** Numbers near the true result, as after a correction by hand, or far from it. */
function measure(l: Layout, near: boolean): Score {
  const file = readWorkbook(build(l.book())), first = calculate(file), wb: Workbook = { ...file, cells: new Map([...file.cells].map(([k, c]) => [k, c.formula ? { ...c, value: first.value(k) } : c])) };
  const calc = calculate(wb), at = new Map([...wb.cells].filter(([, c]) => c.formula)), purpose = new Set(l.onPurpose ?? []);
  /** The same file after somebody typed these numbers; every sum is up to date, as it would be on the screen. */
  const after = (cells: string[]): Workbook => {
    const by = new Map(cells.map((k, i) => [k, typed(k, i)])), cells2 = new Map(wb.cells);
    for (const [k, value] of by) { const { formula: _f, ...rest } = at.get(k)!; cells2.set(k, { ...rest, value }); }
    const from = new Set(downstream(wb, cells).keys()), next = calculate({ ...wb, cells: cells2 }, new Map(), { only: from }), out = new Map(cells2);
    for (const k of from) if (!by.has(k)) out.set(k, { ...cells2.get(k)!, value: next.value(k) });
    return { ...wb, cells: out };
  };
  const base = search(wb), known = new Set(base.found.map(f => f.cell)), all = [...at.keys()], r = rng(7), pick = () => all[Math.floor(r() * all.length)]!;
  const typed = (k: string, i: number): number => { const v = calc.value(k) as Value; return !near || typeof v !== 'number' ? 777 + 10 * i : Number((v * (i % 2 ? 0.93 : 1.06) + (v ? 0 : 5)).toPrecision(4)); };
  const equal = (k: string, formula: string) => { const x = calc.value(k), y = calculate(wb, new Map([[k, formula]])).value(k); return typeof x === 'number' && typeof y === 'number' && Math.abs(x - y) < 1e-6 * Math.max(1, Math.abs(x)); };
  const out: Score = { inputs: [...wb.cells.values()].filter(c => !c.formula && typeof c.value === 'number').length - purpose.size, falseAlarms: base.found.filter(f => !purpose.has(f.cell)).map(f => `${f.cell} =${f.formula}`), mixed: base.mixed.map(m => `${m.way} ${m.at} ${m.name} ${m.typed}`), planted: all.length, missed: [], wrong: [], extra: [], together: 0, missedTogether: 0 };
  const beside = all.flatMap(k => { const c = at.get(k)!; return [key(c.sheet, c.row, c.col + 1), key(c.sheet, c.row + 1, c.col)].filter(x => at.has(x)).map(x => [k, x]); });
  const sets = [...all.map(k => [k]), ...Array.from({ length: 40 }, () => beside[Math.floor(r() * beside.length)]!), ...Array.from({ length: 40 }, () => [...new Set([pick(), pick(), pick()])])];
  for (const cells of sets) {
    const found = new Map(search(after(cells)).found.map(f => [f.cell, f.formula]));
    if (cells.length > 1) out.together += cells.length;
    for (const k of cells) {
      const got = found.get(k), right = at.get(k)!.formula!;
      if (got === undefined) { if (cells.length > 1) out.missedTogether++; else out.missed.push(k); }
      else if (plain(got) !== plain(right) && !equal(k, got)) out.wrong.push(`${cells.join('+')}: ${k} =${got}, was =${right}`);
    }
    for (const [k, f] of found) if (!cells.includes(k) && !known.has(k) && !purpose.has(k)) out.extra.push(`${cells.join('+')}: ${k} =${f}`);
  }
  return out;
}

/** All sheets of one kind. LAYOUTS_LOG=file adds one line per sheet. */
export function all(near: boolean) {
  const list = [...LAYOUTS, ...LATER].map(l => ({ l, s: measure(l, near) })), sum = (f: (s: Score) => number) => list.reduce((n, x) => n + f(x.s), 0), names = (f: (s: Score) => string[]) => list.flatMap(x => f(x.s).map(t => `${x.l.name}: ${t}`));
  if (process.env.LAYOUTS_LOG) appendFileSync(process.env.LAYOUTS_LOG, list.map(({ l, s }) => `${l.name} (${near ? 'near' : 'far'}): false ${s.falseAlarms.length}/${s.inputs} ${s.falseAlarms.slice(0, 5).join('; ')} | mixed ${s.mixed.length} ${s.mixed.slice(0, 6).join(', ')} | missed ${s.missed.length}/${s.planted} ${s.missed.join(' ')} | together ${s.missedTogether}/${s.together} | wrong ${s.wrong.length} ${s.wrong.slice(0, 4).join('; ')} | extra ${s.extra.length} ${s.extra.slice(0, 4).join('; ')}\n`).join(''));
  return { sheets: list.length, inputs: sum(s => s.inputs), planted: sum(s => s.planted), missed: sum(s => s.missed.length), together: sum(s => s.together), missedTogether: sum(s => s.missedTogether), falseAlarms: names(s => s.falseAlarms), wrong: names(s => s.wrong), extra: names(s => s.extra) };
}
