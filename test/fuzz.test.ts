import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { gunzipSync, gzipSync, strFromU8, strToU8 } from 'fflate';
import { describe, expect, it } from 'vitest';
import { calculate } from '../src/calc';
import { findOverwritten } from '../src/find';
import { report } from '../src/report';
import { isError, readWorkbook, type Value } from '../src/workbook';
import { build } from './build';
import { fuzz, NOT_EXCEL, NUMERIC } from './fuzz';
import { key, refsIn } from '../src/refs';
import { recalculate } from './libreoffice';

/**
 * Invented budgets against the answers of LibreOffice, which are kept in files/fuzz.json.gz.
 * UPDATE_TRUTH=1 asks again. FUZZ_FROM=5000 FUZZ_FILES=100 tries other seeds with LibreOffice and keeps nothing. FUZZ_LOG=file writes every difference.
 */
const from = +(process.env.FUZZ_FROM ?? 0), files = +(process.env.FUZZ_FILES ?? 130), other = !!process.env.FUZZ_FROM;
const FILE = fileURLToPath(new URL('./files/fuzz.json.gz', import.meta.url)), books = Array.from({ length: files }, (_, i) => fuzz(from + i, NUMERIC[(from + i) % NUMERIC.length]));
type All = Record<string, Record<string, Value>>;
let truth: All;
if (other || process.env.UPDATE_TRUTH || !existsSync(FILE)) {
  const got = recalculate(Object.fromEntries(books.flatMap(b => [[`right${b.seed}`, build(b.right)], [`shown${b.seed}`, build(b.shown)]])));
  truth = Object.fromEntries(Object.entries(got).map(([n, all]) => { const b = books.find(x => n.endsWith(String(x.seed)) && +n.replace(/\D/g, '') === x.seed)!; return [n, Object.fromEntries(Object.entries(all).filter(([k]) => typeof b.right.sheets.find(s => k.startsWith(`${s.name}!`))?.cells[k.slice(k.lastIndexOf('!') + 1)] === 'object'))]; }));
  if (!other) writeFileSync(FILE, gzipSync(strToU8(JSON.stringify(truth)), { mtime: 0 }));
} else truth = JSON.parse(strFromU8(gunzipSync(readFileSync(FILE))));

const same = (a: Value, b: Value) => (typeof a === 'number' && typeof b === 'number' ? Math.abs(a - b) <= 1e-7 * Math.max(1, Math.abs(a), Math.abs(b)) : isError(a) && isError(b) ? a.error === b.error : (a ?? '') === (b ?? ''));
const saved = (n: string) => new Map(Object.entries(truth[n]!)) as any;
let log = '';
const note = (l: string[]) => { log += `${l.join('\n')}\n`; if (process.env.FUZZ_LOG) writeFileSync(process.env.FUZZ_LOG, log); return l; };

describe(`${files} invented budgets`, () => {
  it('every formula gives what LibreOffice gives, or is refused', () => {
    const wrong = new Map<string, string>(), refused = new Set<string>();
    let formulas = 0;
    for (const b of books) {
      const right = truth[`right${b.seed}`]!, wb = readWorkbook(build(b.right, saved(`right${b.seed}`)));
      for (const [k, t] of b.from) {
        if (NOT_EXCEL.has(t)) continue;
        formulas++;
        const c = calculate(wb, new Map(), { only: new Set([k]) }), v = c.value(k); // alone, so that one mistake is counted once
        if (c.usedSaved.has(k)) refused.add(t); else if (!same(v, right[k] ?? null)) wrong.set(t, `${b.seed} ${k} =${wb.cells.get(k)!.formula}  ours ${JSON.stringify(v)}  LibreOffice ${JSON.stringify(right[k] ?? null)}`);
      }
    }
    note([`${formulas} formulas, ${wrong.size} kinds wrong, refused: ${[...refused].join('  ')}`]);
    expect(note([...wrong.values()])).toEqual([]);
  });
  it('the headline is the true change of a true cell, and "no change" means that no number changes', () => {
    const wrong: string[] = [];
    let unsure = 0, good = 0;
    for (const b of books) {
      if (NOT_EXCEL.has(b.plant.template)) continue;
      const right = truth[`right${b.seed}`]!, shown = truth[`shown${b.seed}`]!, wb = readWorkbook(build(b.shown, saved(`shown${b.seed}`))), found = findOverwritten(wb), say = (s: string) => wrong.push(`${b.seed} ${b.plant.cell} =${b.plant.formula}  ${s}`);
      if (!found.some(f => f.cell === b.plant.cell)) {
        // A typed amount in a line without a quantity is a lump sum, so nothing is claimed there.
        const sheet = b.plant.cell.slice(0, b.plant.cell.lastIndexOf('!'));
        if (!refsIn(b.plant.formula, sheet).some(r => r.r1 === r.r2 && r.c1 === r.c2 && !wb.cells.has(key(r.sheet, r.r1, r.c1)))) say('not found');
        continue;
      }
      if (found.find(f => f.cell === b.plant.cell)!.formula !== b.plant.formula) { say('another formula'); continue; }
      if (found.length > 1) continue;
      const r = report(wb, null, new Map()), top = r.result, moved = Object.keys(right).filter(k => k !== b.plant.cell && typeof right[k] === 'number' && !same(right[k]!, shown[k] ?? null));
      if (r.unknown.list.length) unsure++;
      else if (!top) { if (moved.length) say(`"No final result changes", LibreOffice changes ${moved.map(k => `${k} ${shown[k]} -> ${right[k]}`).join(', ')}`); else good++; }
      else if (!same(top.after, right[top.cell] ?? null) || (top.cell !== b.plant.cell && !same(top.now, shown[top.cell] ?? null))) say(`${top.label} [${top.cell}] ours ${JSON.stringify([top.now, top.after])}  LibreOffice ${JSON.stringify([shown[top.cell], right[top.cell]])}`);
      else good++;
    }
    note([`${good} right, ${unsure} unsure, ${wrong.length} wrong`]);
    expect(note(wrong)).toEqual([]);
  });
});
