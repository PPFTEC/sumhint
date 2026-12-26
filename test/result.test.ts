import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { findOverwritten } from '../src/find';
import { corrected } from '../src/patch';
import { numToCol } from '../src/refs';
import { report } from '../src/report';
import { compare } from '../src/versions';
import { readWorkbook } from '../src/workbook';
import { build, type BookSpec, type Spec } from './build';
import { example } from './example';
import { hasLibreOffice, recalculate } from './libreoffice';
import { saved } from './saved';

type Cells = Record<string, Spec>;
const about = (b: BookSpec, earlier?: BookSpec) => report(readWorkbook(saved(b)), earlier ? readWorkbook(saved(earlier)) : null, new Map());
const teams = ['Design', 'Engineering', 'Support', 'Sales', 'Finance', 'Operations', 'Marketing', 'Legal'];
/** A cost budget; the cost of Sales is typed over =B5*C5*12 and is 64,500 too low. */
function costs(extra: Cells = {}, typed = true): BookSpec {
  const c: Cells = { A1: 'Team', B1: 'People', C1: 'Monthly pay', D1: 'Year cost', A10: 'Total budget', D10: { f: 'SUM(D2:D9)' }, ...extra };
  teams.forEach((t, i) => { const r = i + 2; c[`A${r}`] = t; c[`B${r}`] = 2 + i; c[`C${r}`] = 4000 + 150 * i; c[`D${r}`] = typed && t === 'Sales' ? 202500 : { f: `B${r}*C${r}*12` }; });
  return { sheets: [{ name: 'Budget 2027', cells: c }] };
}
const lines = (f: (r: number) => string): Cells => Object.fromEntries(teams.map((_, i) => [`E${i + 2}`, { f: f(i + 2) }]));

describe('the result a person asks about', () => {
  /** What people put next to a total, and the cell that is still the result. */
  const BESIDE: Record<string, [Cells, string]> = {
    'a share': [{ E1: 'Share of total', ...lines(r => `D${r}/$D$10`) }, 'D10'],
    'a share with an error guard': [{ E1: 'Share', ...lines(r => `IFERROR(ROUND(D${r}/$D$10,4),0)`) }, 'D10'],
    'an average per month': [{ A11: 'Average per month', D11: { f: 'D10/12' } }, 'D10'],
    'a month that is used further on': [{ A11: 'Per month', D11: { f: 'D10/12' }, A12: 'With a margin', D12: { f: 'D11*1.1' } }, 'D12'],
    'a limit in words': [{ A12: 'Within the limit?', D12: { f: 'IF(D10<=2400000,"yes","no")' } }, 'D10'],
    'a limit as TRUE or FALSE': [{ A12: 'Within the limit?', D12: { f: 'D10<=2400000' } }, 'D10'],
    'a check that must be 0': [{ A12: 'Ledger', D12: 2400300, A13: 'Difference, must be 0', D13: { f: 'D10-D12' } }, 'D10'],
    'the average of the lines': [{ A12: 'Average', D12: { f: 'AVERAGE(D2:D9)' } }, 'D10'],
    'tax on top': [{ A12: 'With tax', D12: { f: 'ROUND(D10*1.19,2)' } }, 'D12'],
    'what is left under the limit': [{ A12: 'Limit', D12: 3000000, A13: 'Left', D13: { f: 'D12-D10' } }, 'D13'],
    'an IF that divides on both sides': [{ A12: 'Per person', D12: { f: 'IF(SUM(B2:B9)=0,0,D10/SUM(B2:B9))' } }, 'D10'],
    'a rank': [{ A12: 'Rank', D12: { f: 'RANK(D10,D2:D10)' } }, 'D10'],
  };
  it.each(Object.entries(BESIDE))('with %s beside the total', (_n, [extra, want]) => expect(about(costs(extra)).result).toMatchObject({ cell: `Budget 2027!${want}`, alone: true }));
  it.skipIf(!hasLibreOffice)('and LibreOffice sees the same change of the total', () => {
    const got = recalculate({ typed: build(costs()), right: build(costs({}, false)) }), r = about(costs()).result!;
    expect([got.typed!['Budget 2027!D10'], got.right!['Budget 2027!D10']]).toEqual([r.now, r.after]); expect(r.difference).toBe(64500);
  });
  it('is the end of a running total, not the month of the typed number', () => {
    const cells: Cells = { A1: 'Month', B1: 'In', C1: 'Out', D1: 'Net', E1: 'So far' };
    for (let r = 2; r <= 13; r++) Object.assign(cells, { [`A${r}`]: `Month ${r - 1}`, [`B${r}`]: 100 + r, [`C${r}`]: 60, [`D${r}`]: r === 4 ? 500 : { f: `B${r}-C${r}` }, [`E${r}`]: { f: `SUM(D$2:D${r})` } });
    expect(about({ sheets: [{ name: 'Cash', cells }, { name: 'Board', cells: { A1: 'Cash at the end of the year', B1: { f: 'Cash!E13' } } }] }).result).toMatchObject({ label: 'Cash at the end of the year', difference: -456 });
  });
  it('follows another result when the person asks for it', () => {
    const wb = readWorkbook(saved(example({ typed: true }))), r = report(wb, null, new Map(), { follow: 'Board!B7' }).result!;
    expect(r).toMatchObject({ cell: 'Board!B7', afterText: 'Over the limit' }); expect(r.trail.at(-1)!.cell).toBe('Board!B7'); expect(r.others.map(o => o.cell)).toEqual(['Board!B4']);
  });
  it('shows both ends of a very long path and says how many cells are between', () => {
    const cells: Cells = { A1: 'Day', B1: 'Change', C1: 'Balance', C2: 100 };
    for (let r = 3; r <= 402; r++) Object.assign(cells, { [`A${r}`]: `Day ${r}`, [`B${r}`]: r % 7, [`C${r}`]: r === 6 ? 5000 : { f: `C${r - 1}+B${r}` } });
    const r = about({ sheets: [{ name: 'Cash', cells }] }).result!;
    expect([r.trail.length, r.skipped, r.trail[0]!.cell, r.trail.at(-1)!.cell]).toEqual([40, 397 - 40, 'Cash!C6', 'Cash!C402']);
  });
});

describe('what is not a typed-over formula', () => {
  it.each([10, 11])('a typed total in row %i does not get the formula of the lines above it', at => {
    const b = costs({}, false), c = b.sheets[0]!.cells; delete c.D10; delete c.A10; c[`A${at}`] = 'Total budget'; c[`D${at}`] = 2400000;
    b.sheets.push({ name: 'Board', cells: { A1: 'To approve', B1: { f: `'Budget 2027'!D${at}` } } });
    expect(about(b).open.map(i => i.formula)).not.toContain(`B${at}*C${at}*12`);
  });
  it('the first opening amount of a year', () => {
    const c: Cells = { A2: 'Opening cash', A3: 'Income', A4: 'Cost', A5: 'Closing cash', A7: 'Cash at the end of the year', B7: { f: 'M5' } };
    for (let m = 0; m < 12; m++) { const x = numToCol(m + 2); Object.assign(c, { [`${x}1`]: `Month ${m + 1}`, [`${x}2`]: m ? { f: `${numToCol(m + 1)}5` } : 250000, [`${x}3`]: 81000 + 1300 * m, [`${x}4`]: { f: `${x}3*0.9` }, [`${x}5`]: { f: `${x}2+${x}3-${x}4` } }); }
    expect(about({ sheets: [{ name: 'Cash flow', cells: c }] }).open).toEqual([]);
  });
  it('the first balance of a loan', () => {
    const c: Cells = { A1: 'Month', B1: 'Opening balance', C1: 'Payment', D1: 'Interest', E1: 'Closing balance', A27: 'Interest together', D27: { f: 'SUM(D2:D25)' } };
    for (let r = 2; r <= 25; r++) Object.assign(c, { [`A${r}`]: `Month ${r - 1}`, [`B${r}`]: r === 2 ? 60000 : { f: `E${r - 1}` }, [`C${r}`]: 2650, [`D${r}`]: { f: `ROUND(B${r}*0.06/12,2)` }, [`E${r}`]: { f: `B${r}+D${r}-C${r}` } });
    expect(about({ sheets: [{ name: 'Loan', cells: c }] }).open).toEqual([]);
  });
  it('the first amount of a growing column, also under a number as its heading', () => {
    const c: Cells = { A1: 'Shop' }; for (const k of 'BCD') { c[`${k}1`] = 2026 + k.charCodeAt(0) - 66; c[`${k}2`] = 1000 * k.charCodeAt(0); for (let r = 3; r <= 10; r++) c[`${k}${r}`] = { f: `${k}${r - 1}*1.05` }; }
    for (let r = 2; r <= 10; r++) c[`A${r}`] = `Shop ${r}`;
    expect(about({ sheets: [{ name: 'Growth', cells: c }] }).open).toEqual([]);
  });
  it('the first stock of every item in one long list, but a number in the middle of an item is one', () => {
    const c: Cells = { A1: 'Item', B1: 'Moved', C1: 'Stock' };
    let r = 1;
    [['Mug', 5], ['Bag', 8], ['Pen', 4]].forEach(([name, n], k) => { for (let i = 0; i < Number(n); i++) { r++; Object.assign(c, { [`A${r}`]: name!, [`B${r}`]: 3 * i + k, [`C${r}`]: i ? { f: `C${r - 1}+B${r}` } : 100 * (k + 1) }); } });
    expect(about({ sheets: [{ name: 'Stock', cells: c }] }).open).toEqual([]);
    expect(about({ sheets: [{ name: 'Stock', cells: { ...c, C11: 260 } }] }).open.map(i => i.cell)).toEqual(['Stock!C11']);
  });
  it('a yearly amount split over the months', () => {
    const c: Cells = { A1: 'Cost', B1: 'Year' };
    for (let r = 2; r <= 6; r++) { c[`A${r}`] = `Cost ${r}`; c[`B${r}`] = 1200 * r; for (const k of 'CDEFGHIJKLMN') { c[`${k}1`] = `Month ${k}`; c[`${k}${r}`] = { f: `$B${r}/12` }; } }
    expect(about({ sheets: [{ name: 'Plan', cells: c }] }).open).toEqual([]);
  });
});

describe('what cannot be seen or calculated', () => {
  const eight = (): Cells => { const c: Cells = { A1: 'Item', B1: 'Count', C1: 'Price', D1: 'Cost' }; for (let r = 2; r <= 9; r++) Object.assign(c, { [`A${r}`]: `Item ${r}`, [`B${r}`]: r, [`C${r}`]: 10, [`D${r}`]: r === 5 ? 1000 : { f: `B${r}*C${r}` } }); return c; };
  it('says so when a name that uses OFFSET hides what a total reads', () => {
    const book: BookSpec = { sheets: [{ name: 'Costs', cells: eight() }, { name: 'Board', cells: { A1: 'Budget to approve', B1: { f: 'SUM(CostList)' } } }], names: [{ name: 'CostList', ref: 'OFFSET(Costs!$D$2,0,0,COUNTA(Costs!$A:$A)-1,1)' }] };
    const results = new Map<string, number>([['Board!B1', 1390]]); for (let r = 2; r <= 9; r++) results.set(`Costs!D${r}`, r * 10);
    expect(report(readWorkbook(build(book, results)), null, new Map()).blind).toBe(1); // LibreOffice: Board!B1 goes from 1390 to 440
  });
  it('stops at the last result it can vouch for when the file shows another number after it', () => {
    const c = { ...eight(), A11: 'Total', D11: { f: 'SUM(D2:D9)' }, A12: 'With tax', D12: { f: 'D11*1.19' } }, results = new Map<string, number>([['Costs!D11', 1390], ['Costs!D12', 9999]]); for (let r = 2; r <= 9; r++) results.set(`Costs!D${r}`, r * 10);
    const wrong = report(readWorkbook(build({ sheets: [{ name: 'Costs', cells: c }] }, results)), null, new Map()), right = report(readWorkbook(build({ sheets: [{ name: 'Costs', cells: c }] }, new Map([...results, ['Costs!D12', 1390 * 1.19]]))), null, new Map());
    expect([wrong.result?.cell, wrong.unknown.list.map(u => [u.cell, u.because, u.uses])]).toEqual(['Costs!D11', [['Costs!D12', 'Costs!D12', []]]]);
    expect([right.result!.cell, right.unknown.list]).toEqual(['Costs!D12', []]);
  });
  it('names the result, the formula in the way and the function that is missing', () => {
    const c = { ...eight(), A11: 'Return', D11: { f: 'XIRR(D2:D9,B2:B9)' } }, results = new Map<string, number>([['Costs!D11', 0.5]]); for (let r = 2; r <= 9; r++) results.set(`Costs!D${r}`, r * 10);
    const r = report(readWorkbook(build({ sheets: [{ name: 'Costs', cells: c }] }, results)), null, new Map());
    expect(r.unknown).toEqual({ list: [{ cell: 'Costs!D11', label: 'Return, cost', because: 'Costs!D11', uses: [] }], more: 0 });
  });
});

describe('an earlier version', () => {
  it('keeps {=...} when the formula goes back', () => {
    const make = (typed: boolean): BookSpec => { const cells: Cells = { A1: 'Team' }; for (let r = 2; r <= 8; r++) { cells[`A${r}`] = `Team ${r}`; ['B', 'C', 'D', 'E'].forEach((c, i) => { cells[`${c}${r}`] = r + i; }); cells[`F${r}`] = typed && r === 5 ? 500 : { f: `SUM(B${r}:C${r}*D${r}:E${r})`, array: `F${r}` }; } return { sheets: [{ name: 'Costs', cells: { ...cells, A10: 'Total', F10: { f: 'SUM(F2:F8)' } } }] }; };
    const data = saved(make(true)), wb = readWorkbook(data), before = readWorkbook(saved(make(false)));
    expect(report(wb, before, new Map()).result).toMatchObject({ difference: -417 });
    expect(strFromU8(unzipSync(corrected(data, wb, compare(before, wb).proven, before))['xl/worksheets/sheet1.xml']!)).toContain('<c r="F5"><f t="array" ref="F5">SUM(B5:C5*D5:E5)</f><v>83</v></c>');
  });
  it('leaves out only formulas that read a changed sheet, whatever its name', () => {
    const items = (): Cells => { const c: Cells = { A1: 'Item', B1: 'Count', C1: 'Price', D1: 'Cost' }; for (let r = 2; r <= 9; r++) Object.assign(c, { [`A${r}`]: `Item ${r}`, [`B${r}`]: r, [`C${r}`]: 10, [`D${r}`]: { f: `B${r}*C${r}` } }); return c; };
    const make = (third: string, typed: boolean) => readWorkbook(saved({ sheets: [{ name: 'Costs', cells: items() }, { name: 'Board', cells: { A1: 'Budget', B1: typed ? 5 : { f: 'SUM(Costs!D2:D9)' }, A2: 'Other', B2: typed ? 6 : { f: `'${third.replace(/'/g, "''")}'!B1*2` }, A3: 'Best', B3: { f: 'MAX(Costs!D2:D9)' } } }, { name: third, cells: typed ? { A3: 'Rate', B3: 5 } : { A1: 'Rate', B1: 5 } }] }));
    for (const third of ['Notes', 'Cost', 'SUM', "Children's"]) { const c = compare(make(third, false), make(third, true)); expect([third, c.moved, c.proven.map(p => p.cell)]).toEqual([third, [third], ['Board!B1']]); }
  });
  it('tells what the formula gave then', () => expect(about(example({ typed: true }), example({ lastWeek: true })).open[0]!.gave).toEqual({ text: '140,400', same: true }));
  it('asks again when the formula would give something else than when the number was kept', () => {
    const wb = readWorkbook(saved(example({ typed: true }))), first = report(wb, null, new Map()).open[0]!, note = { typed: first.exact, reason: 'agreed', by: 'you', on: '2026-12-25' };
    expect(report(wb, null, new Map([[first.cell, { ...note, gave: first.gives }]])).intended.map(i => i.cell)).toEqual(['People!D5']);
    expect(report(wb, null, new Map([[first.cell, { ...note, gave: 140400 }]])).open[0]).toMatchObject({ cell: 'People!D5', was: { reason: 'agreed', changed: 'formula', gave: '140,400' } });
  });
});
it('a found number is gone in the corrected copy', () => {
  const data = saved(costs()), wb = readWorkbook(data), copy = readWorkbook(corrected(data, wb, findOverwritten(wb)));
  expect(findOverwritten(copy)).toEqual([]); expect(copy.cells.get('Budget 2027!D10')!.value).toBe(2464800);
});
