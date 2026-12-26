import type { Overwritten } from './find';
import { patternOf } from './lines';
import { plain } from './plain';
import { key, refsIn } from './refs';
import type { Cell, Value, Workbook } from './workbook';

export type Proven = Overwritten & { basis: 'earlier version'; /** what the formula gave in the earlier version */ gave: Value };
export interface Comparison {
  proven: Proven[]; /** sheets where rows, columns or references moved: nothing is claimed about them */ moved: string[];
  /** sheets that only the earlier or only the current file has */ gone: string[]; added: string[];
  /** formulas that read something the current file no longer has, and what that is: they cannot go back */ homeless: { cell: string; needs: string }[];
}

const TEXT = /"(?:[^"]|"")*"/;
const LINK = new RegExp(`${TEXT.source}|\\[(\\d+)\\](?=[^\\[\\]]*!)`, 'g');
/** Formulas read another file by its place in a list, [1] or [2], and that list can differ from one version to the next. Here the file itself is written. */
const spelled = (wb: Workbook, f: string) => (f.includes('[') ? f.replace(LINK, (m, n?: string) => (n ? `[${wb.links?.[+n - 1] ?? `? ${n}`}]` : m)) : f);
const fileName = (path: string) => path.split(/[\\/]/).pop() || 'another file';

/** The formula as it has to be written in the current file, or what it would be missing there. */
function moveTo(before: Workbook, now: Workbook, f: string): { formula: string } | { needs: string } {
  let needs: string | null = null;
  const formula = f.replace(LINK, (m, n?: string) => {
    if (!n) return m;
    const file = before.links?.[+n - 1], at = file ? (now.links ?? []).indexOf(file) : -1;
    if (at < 0) needs ??= file ? fileName(file) : 'another file';
    return `[${at + 1}]`;
  });
  const words = new Set((formula.replace(new RegExp(TEXT.source, 'g'), '""').replace(/'(?:[^']|'')*'!/g, '').match(/[\p{L}_\\][\p{L}\p{N}_.\\]*/gu) ?? []).map(w => w.toLowerCase()));
  for (const t of before.tables ?? []) {
    if (needs || !words.has(t.name.toLowerCase()) || !new RegExp(`${t.name.replace(/[.\\]/g, '\\$&')}\\[`, 'i').test(formula)) continue;
    const same = now.tables?.find(x => x.name.toLowerCase() === t.name.toLowerCase());
    const lost = same && t.columns.find(c => formula.toLowerCase().includes(`[${c.name.toLowerCase()}]`) && !same.columns.some(x => x.name.toLowerCase() === c.name.toLowerCase()));
    if (!same) needs = `the table ${t.name}`; else if (lost) needs = `the column ${lost.name} of the table ${t.name}`;
  }
  for (const n of before.names ?? []) if (!needs && words.has(n.name.toLowerCase()) && !now.names?.some(x => x.name.toLowerCase() === n.name.toLowerCase())) needs = `the name ${n.name}`;
  return needs ? { needs } : { formula };
}

/** Where each text that appears once in a sheet stands. */
function places(wb: Workbook, sheet: string) {
  const at = new Map<string, string | null>();
  for (const c of wb.cells.values()) if (c.sheet === sheet && typeof c.value === 'string' && !c.formula) at.set(c.value, at.has(c.value) ? null : `${c.row},${c.col}`);
  return at;
}

/** The same place means the same thing in both files only if no label moved and the surviving formulas still read the same. */
function steady(before: Workbook, now: Workbook, sheet: string) {
  const a = places(before, sheet), b = places(now, sheet);
  let labels = 0;
  for (const [text, p] of a) { const q = b.get(text); if (p && q) { if (p !== q) return false; labels++; } }
  let both = 0, same = 0;
  for (const [k, c] of before.cells) if (c.sheet === sheet && c.formula) { const f = now.cells.get(k)?.formula; if (f) { both++; if (f === c.formula || spelled(now, f) === spelled(before, c.formula)) same++; } }
  return both ? same / both >= 0.9 : labels > 0;
}

/** What a formula reads, with names and table columns written as cells. */
function reads(wb: Workbook, c: Cell) {
  let text = c.formula!;
  try { text = plain(wb, c, text); } catch { /* then only what can be seen */ }
  return refsIn(text, c.sheet);
}

/** With one file we can only suggest which formula was there. An earlier version proves it: the same place held this formula. */
export function compare(before: Workbook, now: Workbook): Comparison {
  const names = new Set(now.sheets.map(s => s.name)), moved = before.sheets.map(s => s.name).filter(n => !names.has(n) || !steady(before, now, n)), proven: Proven[] = [], homeless: Comparison['homeless'] = [];
  for (const [k, old] of before.cells) {
    if (!old.formula || moved.includes(old.sheet)) continue;
    const cell = now.cells.get(k), typed = cell?.value ?? null;
    // One cell of a formula that fills many cannot be put back alone.
    if (cell?.formula || cell?.spill || !(typeof typed === 'number' || typeof typed === 'string' || typed === null) || (old.array && (old.array.r1 !== old.array.r2 || old.array.c1 !== old.array.c2))) continue;
    const from = reads(before, old), single = from.filter(r => r.r1 === r.r2 && r.c1 === r.c2);
    if (from.some(r => moved.includes(r.sheet))) continue;
    // Where the numbers it needs are gone too, the whole line was emptied or replaced on purpose. A text or an empty cell counts only when all of them are still there.
    const gone = single.filter(r => { const at = key(r.sheet, r.r1, r.c1); return typeof before.cells.get(at)?.value === 'number' && typeof now.cells.get(at)?.value !== 'number'; }).length;
    if (gone && (typeof typed !== 'number' || gone === single.length) || (typeof typed !== 'number' && !single.length)) continue;
    const here = moveTo(before, now, old.formula);
    if ('needs' in here) { homeless.push({ cell: k, needs: here.needs }); continue; }
    proven.push({ cell: k, typed, formula: here.formula, confidence: 'high', basis: 'earlier version', neighbours: 0, gave: old.value, ...(old.array ? { array: true as const } : {}) });
  }
  return { proven, moved, homeless, gone: moved.filter(n => !names.has(n)), added: now.sheets.map(s => s.name).filter(n => !before.sheets.some(s => s.name === n)) };
}

/** Where both ways found the same place: the earlier version knows the formula, unless the whole line has got another one since then. */
export function together(found: Overwritten[], proven: Proven[], before: Workbook | null): Map<string, Overwritten> {
  const all = new Map<string, Overwritten>(found.map(f => [f.cell, f]));
  for (const p of proven) {
    const f = all.get(p.cell), like = f?.like && before?.cells.get(f.like);
    if (f && f.formula !== p.formula && like && like.formula) { if (patternOf(like) === patternOf(before!.cells.get(p.cell)!)) continue; }
    all.set(p.cell, { ...p, ...(f?.like ? { like: f.like } : {}) });
  }
  return all;
}
