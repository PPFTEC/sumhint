import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { search } from '../src/find';
import { label } from '../src/labels';
import { save } from '../src/patch';
import { findings, report, type Options, type Report } from '../src/report';
import { Session } from '../src/session';
import { readWorkbook, type Workbook } from '../src/workbook';
import * as words from '../src/words';
import { build, type BookSpec, type SheetSpec, type Spec } from './build';
import { saved } from './saved';

/** What three reviewers found on 25 December 2026. Each case is one of their files, made smaller. */
type Cells = Record<string, Spec>;
const read = (...sheets: SheetSpec[]) => readWorkbook(saved({ sheets }));
const about = (wb: Workbook, o: Options = {}, earlier: Workbook | null = null): Report => report(wb, earlier, new Map(), o);
const open = (r: Report) => r.open.map(i => [i.cell, i.formula, i.sure]);
/** Lines 2 to `to`: item, two numbers and their product. */
const lines = (to: number, more: (r: number) => Cells = () => ({})): Cells => Object.assign({ A1: 'Item', B1: 'Pieces', C1: 'Unit price', D1: 'Amount' }, ...Array.from({ length: to - 1 }, (_, i) => { const r = i + 2; return { [`A${r}`]: `Item ${r}`, [`B${r}`]: r + 1, [`C${r}`]: 10 + r, [`D${r}`]: { f: `B${r}*C${r}` }, ...more(r) }; }));

describe('what is said about a number', () => {
  const cells: Cells = { ...lines(6), A7: 'Total to approve', D7: 400, A9: 'Limit', D9: 390, A10: 'Decision', D10: { f: 'IF(D7<=D9,"Within the limit","Over the limit")' }, A11: 'Per person', D11: { f: 'D7/60' } };
  it('"No other cell uses it" is not said when others compare it or divide it', () => {
    const i = (c: Cells) => about(read({ name: 'Board', cells: c })).open.find(x => x.cell === 'Board!D7')!, { D10: _a, D11: _b, ...alone } = cells;
    expect(i(cells)).toBeDefined(); expect(words.effect(i(cells))).toBe('This is the last amount. Other cells only compare it or divide it, or stay the same.');
    expect(words.effect(i(alone))).toBe('No other cell uses it.');
  });
  /** Years of use typed over a policy; the total goes through VDB, which is not calculated here. */
  const machines = (more: SheetSpec[] = []) => {
    const c: Cells = { A1: 'Machine', B1: 'Price', C1: 'Rest', D1: 'Years', E1: 'This year', A9: 'Total', E9: { f: 'SUM(E2:E8)' } }, results = new Map<string, any>();
    for (let r = 2; r <= 8; r++) { Object.assign(c, { [`A${r}`]: `Machine ${r}`, [`B${r}`]: 1000 * r, [`C${r}`]: 10, [`D${r}`]: r === 5 ? 15 : { f: 'Policy!$B$2' }, [`E${r}`]: { f: `VDB(B${r},C${r},D${r},0,1)` } }); results.set(`Assets!D${r}`, 5); results.set(`Assets!E${r}`, r === 5 ? 666.67 : 400 * r); }
    results.set('Assets!E9', 12666.67); results.set('Board!B3', 12666.67);
    const book: BookSpec = { sheets: [{ name: 'Assets', cells: c }, { name: 'Policy', cells: { A2: 'Years of use', B2: 5 } }, { name: 'Board', cells: { A3: 'Budget to approve', B3: { f: 'Assets!E9' } } }, ...more] };
    for (const s of more) for (let r = 2; r <= 9; r++) results.set(`${s.name}!B${r}`, r === 9 ? 28100 : 4000);
    return readWorkbook(build(book, results));
  };
  it('an effect that cannot be calculated is said on the card', () => {
    const i = about(machines()).open[0]!;
    expect(i.cell).toBe('Assets!D5'); expect(words.effect(i)).toBe('Budget to approve may change, but this page cannot calculate it. The formula in Assets E5 uses VDB, which this page does not know. Check it in Excel.');
  });
  it('"matters most" is not said while the effect of another number is unknown', () => {
    const office: Cells = { D2: 4000, A9: 'Office, year', B9: { f: 'SUM(B2:B8)' } }; for (let r = 2; r <= 8; r++) Object.assign(office, { [`A${r}`]: `Room ${r}`, [`B${r}`]: r === 6 ? 4100 : { f: '$D$2' } });
    const r = about(machines([{ name: 'Office', cells: office }]));
    expect(r.open.map(i => i.cell)).toEqual(['Office!B6', 'Assets!D5']); expect(r.result!.difference).toBe(-100);
    expect(words.scope(r, 0)).toBe('This is the largest change we can calculate. For 1 other number we cannot calculate the whole effect: Machine 5, years (Assets D5). Tick formulas to see them together.');
  });
  it('a formula that changes nothing is not counted among those that cancel out', () => {
    const wb = read({ name: 'Costs', cells: { ...lines(12), D4: 170, D7: 36, D10: 220, A13: 'Total', D13: { f: 'SUM(D2:D12)' } } }), r = (...c: string[]) => { const x = about(wb, { chosen: new Set(c.map(k => `Costs!${k}`)) }); return [x.result!.stays, words.scope(x, c.length)?.split(',')[0]]; };
    expect(r('D4', 'D7', 'D10')).toEqual([true, 'Some of these formulas change it']); expect(r('D4', 'D7')).toEqual([true, 'Each of these formulas changes it']);
  });
  it('a number in a short list is not called an edge', () => {
    const c: Cells = { A1: 'Team', B1: 'People', C1: 'Pay', D1: 'Year', A5: 'Total', D5: { f: 'SUM(D2:D4)' } }; for (let r = 2; r <= 4; r++) Object.assign(c, { [`A${r}`]: `Team ${r}`, [`B${r}`]: r, [`C${r}`]: 4000, [`D${r}`]: r === 3 ? 170000 : { f: `B${r}*C${r}*12` } });
    expect(words.why(about(read({ name: 'S', cells: c })).open[0]!)).toBe('Only 2 cells here show this formula, so look twice.');
  });
  it('checks that change are counted apart from amounts, and named', () => {
    const c: Cells = { A1: 'Month', B1: 'In', C1: 'Rent', D1: 'Closing', E1: 'Check', A15: 'Lowest allowed', B15: 9000 };
    for (let r = 2; r <= 13; r++) Object.assign(c, { [`A${r}`]: `Month ${r - 1}`, [`B${r}`]: 1000, [`C${r}`]: r === 4 ? 9000 : { f: `B${r}/2` }, [`D${r}`]: { f: r === 2 ? 'B2-C2+5000' : `D${r - 1}+B${r}-C${r}` }, [`E${r}`]: { f: `IF(D${r}>=$B$15,"OK","Too low")` } });
    const r = about(read({ name: 'Cash', cells: c })), t = r.result!;
    expect(t.turns).toHaveLength(3); expect(t.turnsToo.length).toBeGreaterThan(0); expect(t.more).toBe(0);
    expect(words.turnsToo(t.turnsToo)).toBe(`${t.turnsToo.length} more cell${t.turnsToo.length > 1 ? 's say' : ' says'} something else then: ${t.turnsToo.join(', ').replace(/, (Month \d+, check)$/, t.turnsToo.length > 1 ? ' and $1' : ', $1')}.`);
  });
  it('a check with SUM in it does not take the headline', () => {
    const ledger: Cells = { A1: 'Account', B1: 'Amount' }; for (let r = 2; r <= 19; r++) Object.assign(ledger, { [`A${r}`]: `Acc ${r % 6}`, [`B${r}`]: 100 * r });
    for (const check of ['B8-SUM(Ledger!B2:B19)', 'ROUND(B8-SUM(Ledger!B2:B19),2)']) {
      const c: Cells = { A1: 'Account', B1: 'Spent', A8: 'Total spent', B8: { f: 'SUM(B2:B7)' }, A10: 'Difference to ledger', B10: { f: check } }; for (let r = 2; r <= 7; r++) Object.assign(c, { [`A${r}`]: `Acc ${r - 2}`, [`B${r}`]: r === 4 ? 2500 : { f: `SUMIF(Ledger!A$2:A$19,A${r},Ledger!B$2:B$19)` } });
      expect(about(read({ name: 'Report', cells: c }, { name: 'Ledger', cells: ledger })).result!.cell).toBe('Report!B8');
    }
  });
});

describe('what counts as typed over', () => {
  it.each<[string, Cells]>([
    ['a price of 0 in the total row', { ...lines(9), A10: 'Total', B10: { f: 'SUM(B2:B9)' }, C10: 0, D10: { f: 'SUM(D2:D9)' } }],
    ['an average price in the total row', { ...lines(9), A10: 'Total', B10: { f: 'SUM(B2:B9)' }, C10: 25, D10: { f: 'SUM(D2:D9)' } }],
    ['a discount in the total row', { ...lines(9, r => ({ [`D${r}`]: { v: 0.05, s: 'percent' }, [`E${r}`]: { f: `B${r}*C${r}*(1-D${r})` } })), D1: 'Discount', E1: 'Amount', A10: 'Total', B10: { f: 'SUM(B2:B9)' }, C10: 15, D10: 0, E10: { f: 'SUM(E2:E9)' } }],
  ])('%s is not a sum', (_n, cells) => { const wb = read({ name: 'Order', cells }); expect(open(about(wb))).toEqual([]); expect(search(wb).mixed.length).toBeGreaterThan(0); });
  it('but an amount far from its sum still is one', () => {
    const c: Cells = { ...lines(9, r => ({ [`E${r}`]: 7 * r, [`F${r}`]: { f: `D${r}+E${r}` } })), E1: 'Transport', F1: 'Together', A10: 'Total', D10: { f: 'SUM(D2:D9)' }, E10: 9000, F10: { f: 'SUM(F2:F9)' } };
    expect(open(about(read({ name: 'Order', cells: c })))).toEqual([['Order!E10', 'SUM(E2:E9)', 'high']]);
  });

  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug'], sheets = (names = months): SheetSpec[] => names.map((name, m) => { const c: Cells = { A1: 'Cost', B1: 'Amount', A8: 'Total', B8: { f: 'SUM(B2:B7)' } }; for (let r = 2; r <= 7; r++) Object.assign(c, { [`A${r}`]: `Cost ${r}`, [`B${r}`]: 100 * r + m }); return { name, cells: c }; });
  const year = (typed: number, names = months, f = (n: string) => `${n}!B8`): SheetSpec => { const c: Cells = { A1: 'Month', B1: 'Cost', A12: 'Year', B12: { f: 'SUM(B2:B9)' } }; names.forEach((n, i) => { c[`A${i + 2}`] = n; c[`B${i + 2}`] = i === typed ? 9999 : { f: f(n) }; }); return { name: 'Year', cells: c }; };
  it('a typed month in a summary of month sheets', () => {
    const r = about(read(year(5), ...sheets()));
    expect(open(r)).toEqual([['Year!B7', 'Jun!B8', 'high']]); expect(r.result).toMatchObject({ label: 'Year, cost', difference: 2730 - 9999 }); expect(words.why(r.open[0]!)).toContain('one sheet after the other');
  });
  it('also side by side, at the end, and with the sheets in another order', () => {
    const side: Cells = { A2: 'Cost', J2: { f: 'SUM(B2:I2)' }, J1: 'Year' }; months.forEach((m, i) => { const x = String.fromCharCode(66 + i); side[`${x}1`] = m; side[`${x}2`] = i === 2 ? 9999 : { f: `${m}!$B$8` }; });
    expect(open(about(read({ name: 'Year', cells: side }, ...sheets())))).toEqual([['Year!D2', 'Mar!B8', 'high']]);
    expect(open(about(read(year(7), ...sheets())))).toEqual([['Year!B9', 'Aug!B8', 'medium']]);
    expect(open(about(read(year(5), ...sheets().sort((a, b) => a.name.localeCompare(b.name)))))).toEqual([['Year!B7', 'Jun!B8', 'high']]);
  });
  it('where nothing tells which sheet belongs there, the line is named', () => {
    const wb = read(year(5, months, n => `${n}!B8`), ...sheets(months.filter(m => m !== 'Jun')));
    expect(open(about(wb))).toEqual([]); expect(search(wb).mixed).toMatchObject([{ sheet: 'Year', way: 'column', typed: 1 }]);
    expect(open(about(read(year(-1), ...sheets())))).toEqual([]);
    // A second line for March is something else, not March once more.
    const twice = year(-1, ['Jan', 'Feb', 'Mar', 'Mar', 'Apr', 'May', 'Jun', 'Jul']); twice.cells.B5 = 120;
    expect(open(about(read(twice, ...sheets())))).toEqual([]);
    // Another sheet stands where Jun should be, with something else in B8.
    const notes: SheetSpec = { name: 'Notes', cells: { A8: 'Phone', B8: 4711, A9: 'x', B9: 3 } }, plain = year(5); for (let i = 2; i <= 9; i++) plain.cells[`A${i}`] = `Month ${i - 1}`;
    expect(open(about(read(plain, ...sheets().map(s => (s.name === 'Jun' ? notes : s)))))).toEqual([]);
  });
  it('a typed amount in a short invoice with shipping, tax and a total below', () => {
    const r = about(read({ name: 'Invoice', cells: { ...lines(7), D4: 500, A8: 'Shipping', D8: 45, A9: 'Together', D9: { f: 'SUM(D2:D8)' }, A10: 'VAT', D10: { f: 'D9*0.19' }, A11: 'To pay', D11: { f: 'D9+D10' } } }));
    expect(open(r)).toEqual([['Invoice!D4', 'B4*C4', 'high']]); expect(r.result!.label).toBe('To pay, amount');
  });
  it('a new amount that is carried forward is a question, and never the headline before a real one', () => {
    const c: Cells = { A1: 'Cost', A2: 'Rent', A3: 'Pay', N1: 'Year', N2: { f: 'SUM(B2:M2)' }, N3: { f: 'SUM(B3:M3)' }, A4: 'Total', N4: { f: 'N2+N3' }, A6: 'People', A7: 'Monthly pay', B7: 2000 };
    'BCDEFGHIJKLM'.split('').forEach((x, i) => { const before = String.fromCharCode(x.charCodeAt(0) - 1); Object.assign(c, { [`${x}1`]: `Month ${i + 1}`, [`${x}2`]: x === 'B' ? 1500 : x === 'H' ? 1650 : { f: `${before}2` }, [`${x}6`]: 3 + (i % 3), [`${x}3`]: { f: `${x}6*$B$7` } }); });
    const one = about(read({ name: 'Costs', cells: c })), two = about(read({ name: 'Costs', cells: { ...c, F3: 8300 } }));
    expect(open(one)).toEqual([['Costs!H2', 'G2', 'medium']]); expect(words.why(one.open[0]!)).toBe('The cells next to it repeat the one before them. From here on a new amount is used. Is that meant?');
    expect(two.open.map(i => i.cell)).toEqual(['Costs!F3', 'Costs!H2']); expect(two.result!.trail[0]!.cell).toBe('Costs!F3');
    expect(words.scope(two, 0)).toBe('1 other number may be a new amount on purpose. Tick formulas to see them together.');
  });
});

describe('names', () => {
  it('skips a currency, a unit and a text that is the same in most rows', () => {
    const wb = read({ name: 'S', cells: { A1: 'Budget to approve', B1: 'EUR', C1: { f: 'C9*2' }, A3: 'Paint', B3: 'Main shop', C3: 1, A4: 'Glue', B4: 'Main shop', C4: 2, A5: 'Tape', B5: 'Main shop', C5: 3, A6: 'Wood', B6: 'Corner shop', C6: 4, A7: 'VAT', C7: 5, A9: 'Total', B9: 'pcs', C9: { f: 'SUM(C3:C7)' } } });
    expect(['C1', 'C3', 'C6', 'C7', 'C9'].map(k => label(wb, `S!${k}`))).toEqual(['Budget to approve', 'Paint', 'Corner shop', 'VAT', 'Total']);
  });
  it.each<[string, Cells]>([['1 and 2', { B9: 1, C9: 2 }], ['two years', { B9: 2026, C9: { f: 'B9+1' } }]])('takes the heading of its own table, also beside %s', (_n, head) => {
    const c: Cells = { A1: 'Product', B1: 'Price', C1: 'Cost', D1: 'Supplier', A9: 'Pieces', D9: 'Both months', ...head }; for (let r = 2; r <= 6; r++) Object.assign(c, { [`A${r}`]: `Mug ${r}`, [`B${r}`]: r, [`C${r}`]: 2 * r, [`D${r}`]: `Shop ${r}` }); for (let r = 10; r <= 14; r++) Object.assign(c, { [`A${r}`]: `Mug ${r - 8}`, [`B${r}`]: r, [`C${r}`]: 3 * r, [`D${r}`]: { f: `B${r}+C${r}` } });
    expect(label(read({ name: 'S', cells: c }), 'S!D12')).toBe('Mug 4, both months');
  });
  it('adds the sheet when several results have the same name', () => {
    const team = (name: string, k: number): SheetSpec => ({ name, cells: { ...lines(7, r => ({ [`D${r}`]: { f: `B${r}*C${r}*Rates!$B$5` } })), B2: k, A8: 'Total', D8: { f: 'SUM(D2:D7)' } } }), rates: Cells = { A1: 'Year', B1: 'Rate' }; for (let r = 2; r <= 8; r++) Object.assign(rates, { [`A${r}`]: `Rate ${r}`, [`B${r}`]: r === 5 ? 3 : { f: `C${r}*2` }, [`C${r}`]: r });
    const t = about(read(team('HR', 5), team('IT', 9), team('Law', 14), { name: 'Rates', cells: rates })).result!;
    expect([t.label, ...t.others.map(o => o.label)].sort()).toEqual(['Total, amount (HR)', 'Total, amount (IT)', 'Total, amount (Law)']);
  });
});

describe('an earlier version', () => {
  const plan = (o: { typed?: boolean | number; links?: string[]; table?: boolean; name?: boolean; f: string; extra?: SheetSpec[] }) => {
    const c: Cells = { A1: 'Item', B1: 'Count', C1: 'Cost', A7: 'Total', C7: { f: 'SUM(C2:C6)' } }, results = new Map<string, any>([['Plan!C7', 1000]]); for (let r = 2; r <= 6; r++) { Object.assign(c, { [`A${r}`]: `Item ${r}`, [`B${r}`]: r - 1, [`C${r}`]: o.typed === true || o.typed === r ? 50 * (r - 1) : { f: o.f.replace(/#/g, String(r)) } }); results.set(`Plan!C${r}`, 50 * (r - 1)); }
    const orders: SheetSpec = { name: 'Orders', cells: { A1: 'Item', B1: 'Cost', A2: 'x', B2: 50, A3: 'y', B3: 0 }, ...(o.table ? { table: { name: 'OrderList', ref: 'A1:B3', columns: ['Item', 'Cost'] } } : {}) };
    const z = unzipSync(build({ sheets: [{ name: 'Plan', cells: c }, orders, ...(o.extra ?? [])], names: o.name ? [{ name: 'Rate', ref: 'Orders!$B$2' }] : [] }, results));
    if (o.links) {
      z['xl/workbook.xml'] = strToU8(strFromU8(z['xl/workbook.xml']!).replace('</sheets>', `</sheets><externalReferences>${o.links.map((_, i) => `<externalReference r:id="rIdL${i}"/>`).join('')}</externalReferences>`));
      z['xl/_rels/workbook.xml.rels'] = strToU8(strFromU8(z['xl/_rels/workbook.xml.rels']!).replace('</Relationships>', `${o.links.map((_, i) => `<Relationship Id="rIdL${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink${i + 1}.xml"/>`).join('')}</Relationships>`));
      o.links.forEach((l, i) => { z[`xl/externalLinks/externalLink${i + 1}.xml`] = strToU8('<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>'); z[`xl/externalLinks/_rels/externalLink${i + 1}.xml.rels`] = strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="x" Target="${l}" TargetMode="External"/></Relationships>`); });
    }
    return readWorkbook(zipSync(z));
  };
  const back = (before: Workbook, now: Workbook) => { const f = findings(now, before); return { formulas: [...f.all.values()].map(x => x.formula), says: words.compared('last week', f.earlier!) }; };
  it('a formula that reads another file goes back only when that file is still linked, under its new number', () => {
    const f = 'B#*[1]Rates!$B$2', old = plan({ f, links: ['Rates%202027.xlsx', 'Taxes.xlsx'] });
    expect(back(old, plan({ f, typed: true, links: ['Taxes.xlsx', 'Rates%202027.xlsx'] })).formulas[0]).toBe('B2*[2]Rates!$B$2');
    expect(back(old, plan({ f: f.replace('[1]', '[2]'), typed: 4, links: ['Taxes.xlsx', 'Rates%202027.xlsx'] }))).toEqual({ formulas: ['B4*[2]Rates!$B$2'], says: 'Compared with last week. Every sheet could be compared.' });
    const gone = back(old, plan({ f, typed: true, links: ['Taxes.xlsx'] }));
    expect(gone).toEqual({ formulas: [], says: 'Compared with last week. Every sheet could be compared. 5 old formulas are not offered (Plan C2, Plan C3, Plan C4, Plan C5 and Plan C6), because this file no longer has Rates 2027.xlsx.' });
  });
  it.each<[string, string, object]>([['the table OrderList', 'B#*SUM(OrderList[Cost])', { table: true }], ['the name Rate', 'B#*Rate', { name: true }]])('nor when %s is gone', (what, f, has) => {
    expect(back(plan({ f, ...has }), plan({ f, typed: true, ...has })).formulas).toHaveLength(5); const gone = back(plan({ f, ...has }), plan({ f, typed: true }));
    expect(gone.formulas).toEqual([]); expect(gone.says).toContain(`because this file no longer has ${what}.`);
  });
  it('says which sheets are new', () => {
    const f = 'B#*50', extra = [{ name: 'New projects', cells: { A1: 'Move', B1: 30000 } }];
    expect(back(plan({ f }), plan({ f, extra })).says).toBe('Compared with last week. New projects is not in the earlier version, so nothing was compared there.'); expect(back(plan({ f, extra }), plan({ f })).says).toBe('Compared with last week. New projects is only in the earlier version.');
  });
});

describe('what the person has decided', () => {
  const office = (rent: number, people = 1): BookSpec => { const c: Cells = { A1: 'Room', B1: 'Rent', C1: 'People', F1: 'Rent of a room', F2: rent, A12: 'Total', B12: { f: 'SUM(B2:B11)' } }; for (let r = 2; r <= 11; r++) Object.assign(c, { [`A${r}`]: `Room ${r}`, [`B${r}`]: r === 8 ? 0 : { f: '$F$2' }, [`C${r}`]: r * people }); return { sheets: [{ name: 'Office', cells: c }] }; };
  const keep = (s: Session) => { const i = (s.answer({ do: 'open', data: saved(office(4000)), again: false }) as any).report.open[0]; return s.answer({ do: 'keep', cell: i.cell, note: { typed: i.exact, reason: 'Agreed with the landlord', by: 'you', on: '2026-12-25', gave: i.gives } }) as any; };
  it('counts for a newer copy of the same file, but not for another file with the same name', () => {
    const s = new Session(); expect(keep(s).report.intended).toHaveLength(1);
    expect(s.answer({ do: 'open', data: saved({ sheets: [{ ...office(4000).sheets[0]!, cells: { ...office(4000).sheets[0]!.cells, C3: 99 } }] }), again: true })).toMatchObject({ ok: true, report: { open: [], intended: [{ cell: 'Office!B8' }] } });
    const other = s.answer({ do: 'open', data: saved(office(4000, 3)), again: true }) as any; expect([other.forgot, other.report.open.length, other.report.intended.length]).toEqual([1, 1, 0]);
    keep(s); expect((s.answer({ do: 'open', data: saved(office(4000)), again: false }) as any).report.intended).toEqual([]);
  });
  it('after another earlier version the copy can still be saved', () => {
    const make = (single: Spec, typed: boolean): Uint8Array => saved({ sheets: [{ name: 'Costs', cells: { ...lines(9), ...(typed ? { D5: 7 } : {}), A11: 'Rate', B11: single, A12: 'Total', D12: { f: 'SUM(D2:D9)*B11' } } }] }), s = new Session();
    s.answer({ do: 'open', data: make(3, true), again: false }); s.answer({ do: 'earlier', data: make({ f: '1+1' }, false) });
    expect((s.answer({ do: 'choose', cells: ['Costs!B11', 'Costs!D5'] }) as any).report.result.stays).toBeDefined();
    s.answer({ do: 'earlier', data: make(3, false) }); expect(s.answer({ do: 'save' })).toMatchObject({ ok: true, saved: { formulas: 1 } });
  });
  it('a comparison that fails changes nothing, and keeping a number ends "Show how"', () => {
    const s = new Session(), cells: Cells = { ...lines(9), D5: 700, A10: 'Total', D10: { f: 'SUM(D2:D9)' }, A11: 'Highest', D11: { f: 'MAX(D2:D9)' } }; s.answer({ do: 'open', data: saved({ sheets: [{ name: 'Costs', cells }] }), again: false });
    expect(s.answer({ do: 'follow', cell: 'Costs!D11' })).toMatchObject({ report: { result: { cell: 'Costs!D11', followed: true } } });
    expect(s.answer({ do: 'earlier', data: strToU8('PK no spreadsheet') })).toMatchObject({ ok: false }); expect(s.answer({ do: 'earlier', data: strToU8('hello') })).toEqual({ ok: false, why: 'This is not an .xlsx or .xlsm file.' });
    expect(s.answer({ do: 'keep', cell: 'Costs!D5', note: null })).toMatchObject({ report: { result: { followed: false } } });
  });
});

describe('the copy and what stays old in it', () => {
  it('a pivot table reads the number: said on the card, among the limits and after saving', () => {
    const z = unzipSync(saved({ sheets: [{ name: 'Costs', cells: { ...lines(9), D5: 9000 } }, { name: 'Pivot', cells: { A3: 'Sum', B3: 12900 } }] })); z['xl/pivotCache/pivotCacheDefinition1.xml'] = strToU8('<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cacheSource type="worksheet"><worksheetSource ref="A1:D9" sheet="Costs"/></cacheSource></pivotCacheDefinition>');
    const data = zipSync(z), wb = readWorkbook(data), r = about(wb), i = r.open[0]!;
    expect(words.effect(i)).toBe('A pivot table reads this too. Its numbers change only after you refresh it in Excel, and that is not shown here.'); expect(words.limits(r)[0]).toContain('until you refresh it');
    expect(words.saved('x.xlsx', save(data, wb, search(wb).found))).toContain('Refresh the pivot tables in it');
  });
  it('counts only the results that differ, and says which were left out', () => {
    const b: BookSpec = { sheets: [{ name: 'Costs', cells: { ...lines(9), D5: 9000, A10: 'Total', D10: { f: 'SUM(D2:D9)' }, A11: 'Other', D11: { f: 'XYZ(D10)' }, A12: 'Twice', D12: { f: 'D11*2' } } }] }, bare = build(b), results = new Map<string, any>([['Costs!D10', 9999], ['Costs!D11', 1], ['Costs!D12', 2]]);
    for (let r = 2; r <= 9; r++) results.set(`Costs!D${r}`, (r + 1) * (10 + r)); results.set('Costs!D10', [2, 3, 4, 6, 7, 8, 9].reduce((a, r) => a + (r + 1) * (10 + r), 9000));
    const count = (d: Uint8Array) => { const wb = readWorkbook(d), s = save(d, wb, search(wb).found); return [s.formulas, s.results, s.removed]; };
    expect(count(bare)).toEqual([1, 1, 0]); expect(count(build(b, results))).toEqual([1, 1, 2]);
    expect(words.saved('x', { formulas: 1, results: 1, removed: 2, same: 30, refresh: false })).toContain('only this cell and 1 result are different. 2 old results were left out, because this page cannot calculate them.');
  });
  it.each(['kit_x2024_blue', 'kit_x005F_x2024_blue', '"&CHAR(13)&CHAR(10)&"', '"&CHAR(9)&"  a <b> & c'])('a text such as %s does not stop the copy', t => {
    const d = saved({ sheets: [{ name: 'Costs', cells: { ...lines(9), D5: 9000, A10: 'Total', D10: { f: 'SUM(D2:D9)' }, A11: 'Kit', D11: { f: `IF(D10>5000,"none","${t}")` } } }] }), wb = readWorkbook(d); expect(save(d, wb, search(wb).found).formulas).toBe(1);
  });
  it('opens a file packed with the long size fields, and one with its sheets in another folder', () => {
    const d = saved({ sheets: [{ name: 'Costs', cells: { ...lines(9), D5: 9000 } }] }), z = unzipSync(d), moved: Record<string, Uint8Array> = {};
    for (const [p, b] of Object.entries(z)) moved[p.replace('xl/worksheets/', 'sheets/')] = strToU8(strFromU8(b).replace(/"worksheets\/sheet1\.xml"/, '"/sheets/sheet1.xml"').replace('/xl/worksheets/sheet1.xml', '/sheets/sheet1.xml'));
    const wb = readWorkbook(zipSync(moved)); expect(search(wb).found.map(f => f.cell)).toEqual(['Costs!D5']); expect(save(zipSync(moved), wb, search(wb).found).formulas).toBe(1);
  });
  it('does not unpack pictures, whatever size they claim', () => {
    const z = unzipSync(saved({ sheets: [{ name: 'Costs', cells: { ...lines(9), D5: 9000 } }] })); z['xl/media/image1.png'] = new Uint8Array(30e6); const d = zipSync(z), t = performance.now(); expect(search(readWorkbook(d)).found).toHaveLength(1); expect(performance.now() - t).toBeLessThan(1000);
  });
  it('a number format of 8,000 signs costs no time', () => {
    const d = saved({ sheets: [{ name: 'Costs', cells: { ...lines(9), D5: { v: 9000, s: 'euro' } } }] }), z = unzipSync(d); z['xl/styles.xml'] = strToU8(strFromU8(z['xl/styles.xml']!).replace('[$€-2]\\ #,##0.00', '[$'.repeat(4000)));
    const t = performance.now(); expect(about(readWorkbook(zipSync(z))).open[0]!.typed).toBe('9,000'); expect(performance.now() - t).toBeLessThan(1000);
  });
});
