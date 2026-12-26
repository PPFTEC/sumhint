import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { calculate } from '../src/calc';
import { findOverwritten } from '../src/find';
import { putBack } from '../src/patch';
import { measure } from '../src/impact';
import { label } from '../src/labels';
import { report } from '../src/report';
import { readWorkbook } from '../src/workbook';
import { build } from './build';
import { budget } from './generate';
import { withoutResults } from './libreoffice';
import { CASES } from './hard';
import { story } from './story';
import { open, truth } from './truth';

describe('the report', () => {
  it('names the result in the words of the sheet and shows the way to it', () => {
    const r = report(readWorkbook(story({ typed: true })), null, new Map([['Rent!B5', { typed: 5200, reason: 'One-off repair', by: 'me', on: '2026-12-24' }]]));
    expect(r.result).toMatchObject({ cell: 'Board!B1', label: 'Budget to approve', difference: 42300, alone: true });
    expect(r.result!.trail.map(s => s.label)).toEqual(['Sales, year cost', 'All teams, year cost', 'Budget to approve']);
    expect(r.open.map(i => i.cell)).toEqual(['Costs!D5']); expect(r.intended).toMatchObject([{ label: 'Month 4, rent', reason: 'One-off repair' }]);
    expect(() => structuredClone(r)).not.toThrow();
  });
  it('speaks about the number that matters most until the person chooses, and then about the chosen ones', () => {
    const wb = readWorkbook(story({ typed: true })), r = (...chosen: string[]) => report(wb, null, new Map(), { chosen: new Set(chosen) });
    expect([r(), r('Costs!D5'), r('Rent!B5'), r('Costs!D5', 'Rent!B5')].map(x => [x.result!.difference, x.result!.alone])).toEqual([[42300, true], [42300, false], [-1200, false], [41100, false]]);
    expect(r('Rent!B5').result!.trail[0]!.cell).toBe('Rent!B5'); expect(r('Rent!B5').open.map(i => i.cell)).toEqual(['Costs!D5', 'Rent!B5']);
  });
  it('says nothing is wrong when nothing is', () => expect(report(readWorkbook(budget(5, 0).data), null, new Map())).toMatchObject({ open: [], result: null }));
  it('refuses a file that is not a spreadsheet instead of calling it clean', () => { for (const t of ['hello, not a sheet', '', 'a,b\n1,2']) expect(() => readWorkbook(strToU8(t))).toThrow(/Not an/); });
  it('falls back to the cell address when the sheet has no words', () => expect(label({ sheets: [], cells: new Map([['S!A1', { sheet: 'S', row: 1, col: 1, value: 2 }]]) }, 'S!A1')).toBe('S!A1'));
});

describe('the corrected copy', () => {
  it('holds the old formulas again and gives the true total, in 60 files', () => {
    for (let s = 4000; s < 4060; s++) {
      const b = budget(s, 1 + (s % 3)), wb = readWorkbook(b.data), found = findOverwritten(wb), fix = new Map(found.map(f => [f.cell, f.formula])), again = readWorkbook(putBack(b.data, { formulas: fix, values: measure(wb, found).values })), bare = readWorkbook(putBack(b.data, { formulas: fix }));
      expect(findOverwritten(again)).toEqual([]);
      const near = (v: unknown) => expect(Math.abs((v as number) - b.truth)).toBeLessThan(1e-6 * b.truth);
      near(again.cells.get('Summary!B1')!.value); near(calculate(again).value('Summary!B1')); near(calculate(bare).value('Summary!B1')); // saved result, recalculated, and with no saved result to lean on
      const c = calculate(again); for (const [k, cell] of again.cells) if (cell.formula) expect(Math.abs((c.value(k) as number) - (cell.value as number)), k).toBeLessThan(1e-6);
      for (const f of found) expect(again.cells.get(f.cell)?.formula).toBe(f.formula);
    }
  });
  it('leaves every other part of the file untouched, byte for byte, and keeps the original as it was', () => {
    const data = story({ typed: true }), copy = data.slice(), a = unzipSync(data), b = unzipSync(putBack(data, { formulas: new Map([['Costs!D5', 'B5*C5*12']]), values: new Map([['Costs!D5', 187200], ['Costs!D8', 1]]) }));
    const changed = Object.keys(a).filter(p => !b[p] || Buffer.compare(Buffer.from(a[p]!), Buffer.from(b[p]!)) !== 0);
    expect(changed.sort()).toEqual(['xl/workbook.xml', 'xl/worksheets/sheet1.xml']); expect(data).toEqual(copy);
    expect(new TextDecoder().decode(b['xl/workbook.xml'])).toContain('fullCalcOnLoad="1"');
  });
  it('works on fill-down formulas the way Excel stores them: written once, then only referred to', () => {
    const zip = unzipSync(story({ typed: true })), p = 'xl/worksheets/sheet1.xml', xml = strFromU8(zip[p]!);
    const shared = xml.replace(/<f>B2\*C2\*12<\/f>/, '<f t="shared" ref="D2:D7" si="0">B2*C2*12</f>').replace(/<f>B([3-7])\*C\1\*12<\/f>/g, '<f t="shared" si="0"/>');
    expect(shared.match(/si="0"\/>/g)).toHaveLength(4); zip[p] = strToU8(shared);
    const data = zipSync(zip), wb = readWorkbook(data), r = report(wb, null, new Map()); expect(r.open.map(i => [i.cell, i.formula])).toContainEqual(['Costs!D5', 'B5*C5*12']);
    const found = findOverwritten(wb), again = readWorkbook(putBack(data, { formulas: new Map(found.map(f => [f.cell, f.formula])), values: measure(wb, found).values }));
    expect(findOverwritten(again)).toEqual([]); expect(again.cells.get('Board!B1')!.value).toBe(1477200); expect(again.cells.get('Costs!D6')!.formula).toBe('B6*C6*12');
  });
  it('refuses a sheet or a result that is not there', () => { for (const c of [{ formulas: new Map([['Nowhere!A1', '1']]) }, { formulas: new Map(), values: new Map([['Costs!Z99', 1]]) }]) expect(() => putBack(story(), c)).toThrow(/not found/); });
});

describe('what the screen says about hard files', () => {
  const about = (name: string) => { const c = CASES.find(x => x.name === name)!; return report(readWorkbook(open(c, 'shown')), null, new Map()); };
  const item = (r: ReturnType<typeof report>, cell: string) => r.open.find(i => i.cell === cell)!;
  it('knows a table column without guessing, and names it as the sheet does', () => {
    const r = about('tables');
    expect(item(r, 'Orders!E6')).toMatchObject({ sure: 'table', label: 'Paint, net #', formula: '[@Qty]*[@[Unit price]]'.replace(/\[@/g, 'Orders[@') });
    expect(item(r, 'Money!D3')).toMatchObject({ sure: 'table', neighbours: 1, typed: '900', should: '936' });
  });
  it('writes dates and shares the way the sheet does', () => {
    const r = about('dates');
    expect(item(r, 'Forecast!H5')).toMatchObject({ typed: '61%', label: 'Margin, Jul 2026' });
    expect(item(r, 'Forecast!H5').effect).toMatchObject({ label: 'Average margin', change: expect.stringMatching(/percentage points lower$/) });
    expect(item(r, 'Forecast!J7')).toMatchObject({ label: 'Paid on, Sep 2026', should: '30 Oct 2026' });
  });
  it('says that a typed number hides an error', () => {
    const r = about('errors');
    expect(item(r, 'Shops!D4')).toMatchObject({ should: '#DIV/0!', shouldFail: true, effect: { label: 'Average, done of plan', nowText: '110.05%', afterText: '#DIV/0!' } });
    expect(r.result).toMatchObject({ error: 'appears', afterText: '#DIV/0!' }); expect(r.unknown.list).toEqual([]);
  });
  it('says where a person could not have seen the number', () => {
    const r = about('hidden');
    expect(['Calc!D5', 'Deep!D7', 'Seen!D6'].map(c => item(r, c).hidden)).toEqual(['sheet', 'sheet', 'row']); expect(r.hiddenSheets).toBe(2);
    expect(report(readWorkbook(open(CASES.find(x => x.name === 'hidden')!, 'shown')), null, new Map(), { chosen: new Set(r.open.map(i => i.cell)) }).result!.after).toBe(truth.hidden!.right['Offer!B2']);
  });
  it('compares the same cell on sheets that look alike', () => {
    const r = about('months');
    expect(item(r, 'Aug!B9')).toMatchObject({ basis: 'sheets', neighbours: 11, label: 'Change in the month, amount' });
    const all = report(readWorkbook(open(CASES.find(x => x.name === 'months')!, 'shown')), null, new Map(), { chosen: new Set(r.open.map(i => i.cell)) }).result!;
    expect(all).toMatchObject({ cell: 'Year 2026!B3', label: 'Balance at the end', more: 0 }); expect(all.others).toHaveLength(3); // carried through the balance of every later month
  });
  it('takes the name of a row from a formula that repeats it', () => {
    const r = about('names');
    expect(item(r, 'Plan!B4').label).toBe('Product 3, net'); expect(r.result!.label).toBe('Product 3, in lei');
  });
  it('does not take a worked-out text such as "fine" for the name of a row', () => {
    const book = { sheets: [{ name: 'S', cells: { A1: 'Place', B1: 'State', C1: 'Cost', A2: 'North', B2: { f: 'IF(C2>5,"high","fine")' }, C2: 3 } }] };
    expect(label(readWorkbook(build(book, new Map([['S!B2', 'fine']]))), 'S!C2')).toBe('North, cost');
  });
  it('reads merged headings as a person does', () => expect(item(about('merged'), 'Report!E11').label).toBe('Branch 4, together'));
  it('admits what it cannot see', () => {
    const wb = readWorkbook(story({ typed: true })), c = wb.cells.get('Board!B1')!; c.formula = 'OFFSET(Costs!A1,7,3)+Rent!B8';
    expect(report(wb, null, new Map()).blind).toBe(1);
  });
  it('works on a file whose formulas were saved without results', () => {
    const r = report(readWorkbook(withoutResults(story({ typed: true }))), null, new Map());
    expect(r.checked).toBe(false); expect(r.result).toMatchObject({ cell: 'Board!B1', difference: 42300 });
  });
  it('tells how far it is, and never goes backwards', () => {
    const seen: number[] = []; report(readWorkbook(budget(5, 3).data), null, new Map(), { progress: p => { if (p.stage === 'effect') { seen.push(p.done); expect(p.done).toBeLessThanOrEqual(p.total); } } });
    expect(seen[0]).toBe(0); expect([...seen].sort((a, b) => a - b)).toEqual(seen);
  });
});
