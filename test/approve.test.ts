import { describe, expect, it } from 'vitest';
import { findOverwritten } from '../src/find';
import { measure, pathTo } from '../src/impact';
import { review } from '../src/review';
import { compare } from '../src/versions';
import { readWorkbook } from '../src/workbook';
import { budget } from './generate';
import { story } from './story';

describe('the person who approves the budget', () => {
  const wb = readWorkbook(story({ typed: true })), found = findOverwritten(wb);
  it('sees both typed numbers, and what the wrong one does to the total, across sheets', () => {
    expect(found.map(f => f.cell).sort()).toEqual(['Costs!D5', 'Rent!B5']);
    const i = measure(wb, found.filter(f => f.cell === 'Costs!D5'));
    expect(i.reliable).toBe(true);
    expect(i.results).toMatchObject([{ cell: 'Board!B1', difference: 42300 }]); expect(pathTo(i, 'Board!B1')).toEqual(['Costs!D5', 'Costs!D8', 'Board!B1']);
  });
  it('can confirm a number that is right, and is asked again only if that number changes', () => {
    const yes = new Map([['Rent!B5', { typed: 5200, reason: 'One-off repair', by: 'reviewer', on: '2026-12-24' }]]);
    expect(review(found, yes).open.map(f => f.cell)).toEqual(['Costs!D5']); expect(review(found, yes).intended).toHaveLength(1);
    const later = review(findOverwritten(readWorkbook(story({ typed: true, rent: 9900 }))), yes);
    expect(later.intended).toHaveLength(0); expect(later.askAgain).toMatchObject([{ cell: 'Rent!B5', typed: 9900, note: { typed: 5200 } }]);
  });
});

describe('an earlier version', () => {
  it('proves every planted number in 100 files, with the exact old formula', () => {
    for (let s = 3000; s < 3100; s++) {
      const old = readWorkbook(budget(s, 0).data), b = budget(s, 1 + (s % 3)), r = compare(old, readWorkbook(b.data));
      expect(r.moved).toEqual([]); expect(r.proven.map(p => p.cell).sort()).toEqual(b.planted);
      for (const p of r.proven) expect(p.formula).toBe(old.cells.get(p.cell)!.formula);
    }
  });
  it('also catches a typed total that has no similar neighbours, which one file alone cannot show', () => {
    const old = readWorkbook(story()), now = readWorkbook(story()), c = now.cells.get('Board!B1')!; delete c.formula; c.value = 1;
    expect(findOverwritten(now).map(f => f.cell)).not.toContain('Board!B1');
    expect(compare(old, now).proven).toMatchObject([{ cell: 'Board!B1', typed: 1, formula: 'Costs!D8+Rent!B8' }]);
  });
  it('claims nothing where rows moved, instead of putting back a formula for another row', () => {
    const r = compare(readWorkbook(story()), readWorkbook(story({ typed: true, insertedRow: true })));
    expect(r.moved).toContain('Costs'); expect(r.proven.filter(p => p.cell.startsWith('Costs!'))).toEqual([]);
  });
});
