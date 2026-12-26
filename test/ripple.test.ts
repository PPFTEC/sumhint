import { describe, expect, it } from 'vitest';
import { calculate, same } from '../src/calc';
import { findOverwritten } from '../src/find';
import { measure, pathTo } from '../src/impact';
import { fromPattern, toPattern } from '../src/refs';
import { readWorkbook } from '../src/workbook';
import { budget } from './generate';

describe('formula patterns', () => {
  it('match for the same formula copied to another cell, and print back', () => {
    expect(toPattern('B2*C2', 2, 4)).toBe(toPattern('B9*C9', 9, 4));
    expect(toPattern('$B$1*C2', 2, 4)).not.toBe(toPattern('$B$2*C3', 3, 4));
    expect(fromPattern(toPattern("SUM('Q1 A1'!A$1:B2)&\"C3\"", 5, 5), 6, 6)).toBe("SUM('Q1 A1'!B$1:C3)&\"C3\"");
    expect(toPattern('LOG10(A1)', 1, 2)).toContain('LOG10(');
    expect(fromPattern(toPattern('A1', 2, 1), 1, 1)).toBeNull();
  });
});

describe('budgets with known answers', () => {
  const run = (from: number, to: number, plant: (s: number) => number) => {
    let planted = 0, hit = 0, extra = 0, exact = 0, reliable = 0, files = 0;
    for (let seed = from; seed < to; seed++) {
      const b = budget(seed, plant(seed)), wb = readWorkbook(b.data), found = findOverwritten(wb), names = found.map(f => f.cell);
      files++; planted += b.planted.length; hit += b.planted.filter(p => names.includes(p)).length; extra += names.filter(x => !b.planted.includes(x)).length;
      if (!found.length) continue;
      const i = measure(wb, found), top = i.results.find(r => r.cell === 'Summary!B1');
      if (i.reliable) reliable++;
      if (top && same(top.now, b.shown) && Math.abs((top.restored as number) - b.truth) < 1e-6 * b.truth && pathTo(i, top.cell)[0]!.startsWith('Sales!') && pathTo(i, top.cell).at(-1) === 'Summary!B1') exact++;
    }
    return { files, planted, hit, extra, exact, reliable };
  };
  it('recalculates untouched files to exactly what the file shows', () => {
    for (let seed = 0; seed < 40; seed++) {
      const wb = readWorkbook(budget(seed, 0).data), c = calculate(wb);
      expect(same(c.value('Summary!B1'), wb.cells.get('Summary!B1')!.value)).toBe(true); // the end result first, so nothing is ready in advance
      for (const [k, cell] of wb.cells) expect(same(c.value(k), cell.value), `${seed} ${k}`).toBe(true);
      expect(c.usedSaved.size).toBe(0);
    }
  });
  it('stays silent on 150 clean files', () => expect(run(1000, 1150, () => 0)).toMatchObject({ planted: 0, extra: 0 }));
  it('finds every planted number in 150 files and gives the true total', () => {
    const r = run(2000, 2150, s => 1 + (s % 3)); console.log(r);
    expect(r.hit).toBe(r.planted); expect(r.extra).toBe(0); expect(r.exact).toBe(r.files); expect(r.reliable).toBe(r.files);
  });
  it('says so when it cannot reproduce the file, instead of showing a number', () => {
    const wb = readWorkbook(budget(7, 1).data), found = findOverwritten(wb);
    wb.cells.get('Summary!B1')!.formula = 'NOSUCHFUNCTION(Sales!C21)+' + wb.cells.get('Summary!B1')!.formula;
    expect(measure(wb, found).reliable).toBe(false);
  });
  it('survives a running balance of 5,000 rows and a circular reference', () => {
    const cells = new Map(), n = 5000;
    for (let r = 1; r <= n; r++) cells.set(`S!A${r}`, { sheet: 'S', row: r, col: 1, value: r, ...(r > 1 ? { formula: `A${r - 1}+1` } : {}) });
    const wb = { sheets: [{ name: 'S', rows: n, cols: 3 }], cells };
    expect(calculate(wb).value(`S!A${n}`)).toBe(n);
    cells.set('S!B1', { sheet: 'S', row: 1, col: 2, value: 4, formula: 'C1' }); cells.set('S!C1', { sheet: 'S', row: 1, col: 3, value: 4, formula: 'B1' });
    const c = calculate(wb); expect(c.value('S!B1')).toBe(4); expect(c.usedSaved.size).toBeGreaterThan(0);
  });
});
