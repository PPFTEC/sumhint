import { describe, expect, it } from 'vitest';
import { calculate, same } from '../src/calc';
import { findOverwritten } from '../src/find';
import { measure } from '../src/impact';
import { corrected } from '../src/patch';
import { readWorkbook, type Value } from '../src/workbook';
import { CASES } from './hard';
import { hasLibreOffice, recalculate } from './libreoffice';
import { open, truth } from './truth';

const text = (v: Value | undefined) => JSON.stringify(v);

describe.each(CASES)('hard file: $name', c => {
  const data = open(c, 'shown'), wb = readWorkbook(data), found = findOverwritten(wb), original = readWorkbook(open(c, 'right'));

  it('gives the same answers as LibreOffice', () => {
    for (const which of ['right', 'shown'] as const) {
      const w = readWorkbook(open(c, which)), calc = calculate(w), wrong: string[] = [];
      for (const [k, v] of Object.entries(truth[c.name]![which])) if (!same(calc.value(k), v)) wrong.push(`${k} =${w.cells.get(k)?.formula}: ${text(calc.value(k))}, LibreOffice ${text(v)}`);
      expect(wrong).toEqual([]);
      expect([...calc.usedSaved].filter(k => !w.cells.get(k)!.spill).sort()).toEqual([...(c.saved ?? [])].sort());
    }
  });
  it('finds every typed number, with the formula that was there, and nothing else', () => {
    expect(found.map(f => f.cell).sort()).toEqual(Object.keys(c.typed).sort());
    for (const f of found) expect(f.formula, f.cell).toBe(original.cells.get(f.cell)!.formula);
    expect(findOverwritten(original)).toEqual([]);
  });
  it.skipIf(!Object.keys(c.typed).length)('knows what every other cell shows when the formulas are back', () => {
    const i = measure(wb, found), wrong: string[] = [];
    for (const [k, v] of Object.entries(truth[c.name]!.right)) { const got = i.values.get(k) ?? wb.cells.get(k)!.value; if (!same(got, v)) wrong.push(`${k}: ${text(got)}, LibreOffice ${text(v)}`); }
    expect(wrong).toEqual([]); expect(i.reliable).toBe(!c.unsure);
  });
  it.skipIf(!Object.keys(c.typed).length)('writes a corrected copy that is clean and shows the right results', () => {
    const again = readWorkbook(corrected(data, wb, found));
    expect(findOverwritten(again)).toEqual([]);
    for (const [k, v] of Object.entries(truth[c.name]!.right)) expect(same(again.cells.get(k)!.value, v), `${k}: ${text(again.cells.get(k)!.value)}, LibreOffice ${text(v)}`).toBe(true);
  });
});

describe.skipIf(!hasLibreOffice)('LibreOffice opens our files', () => {
  it('and calculates the corrected copies to the right results, from the formulas alone', () => {
    const list = CASES.filter(c => Object.keys(c.typed).length), copies = Object.fromEntries(list.map(c => { const data = open(c, 'shown'), wb = readWorkbook(data); return [c.name, corrected(data, wb, findOverwritten(wb))]; }));
    const got = recalculate(copies);
    for (const c of list) for (const [k, v] of Object.entries(truth[c.name]!.right)) expect(same(got[c.name]![k] ?? null, v), `${c.name} ${k}: ${text(got[c.name]![k])}, expected ${text(v)}`).toBe(true);
  }, 200_000);
});
