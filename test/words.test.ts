import { describe, expect, it } from 'vitest';
import { checkAll } from '../src/check';
import { report, type Report } from '../src/report';
import { readWorkbook } from '../src/workbook';
import * as words from '../src/words';
import { build, type BookSpec, type Spec } from './build';
import { example } from './example';
import { saved } from './saved';

type Cells = Record<string, Spec>;
const costs = (over: Cells = {}, extra: Cells = {}): BookSpec => { const c: Cells = { A1: 'Item', B1: 'Count', C1: 'Price', D1: 'Cost', A11: 'Total', D11: { f: 'SUM(D2:D10)' }, ...extra }; for (let r = 2; r <= 10; r++) Object.assign(c, { [`A${r}`]: `Item ${r}`, [`B${r}`]: r, [`C${r}`]: 10, [`D${r}`]: { f: `B${r}*C${r}` } }); return { sheets: [{ name: 'Costs', cells: { ...c, ...over } }] }; };
const open = (b: BookSpec) => readWorkbook(saved(b)), about = (b: BookSpec, kept: Map<string, any> = new Map()): Report => report(open(b), null, kept);
const all = (wb: ReturnType<typeof open>) => { const g = checkAll(wb, -1); let turns = 0; for (;;) { const x = g.next(); if (x.done) return { found: x.value, turns }; turns++; } };

describe('the headline', () => {
  it.each<[string, BookSpec, string, string | null]>([
    ['one number', costs({ D5: 90 }), 'Total, cost would be 40 lower without one typed number.', null],
    ['two numbers', costs({ D5: 90, D7: 30 }), 'Total, cost would be 40 lower without one typed number.', 'Of the 2 numbers below, this one matters most. Tick formulas to see them together.'],
    ['a text', costs({ D5: 'later' }), 'Total, cost would be 50 higher with one formula back.', null],
    ['nothing found', costs(), 'We found no number that replaces a formula.', null],
    ['no formulas', { sheets: [{ name: 'S', cells: { A1: 'a', B1: 2 } }] }, 'This file has no formulas.', null],
    ['no result that changes', costs({ D5: 50 }), 'One number replaces a formula in this file.', null],
  ])('%s', (_n, b, line, note) => { const r = about(b); expect([words.headline(r, 0).replace(/^1 number/, 'One number'), words.scope(r, 0)]).toEqual([line, note]); });
  it('counts only the formulas that are ticked, and says when they cancel out', () => {
    const wb = open(costs({ D5: 90, D7: 30, D9: 100 })), with_ = (...cells: string[]) => { const r = report(wb, null, new Map(), { chosen: new Set(cells) }); return [words.headline(r, cells.length), words.scope(r, cells.length)]; };
    expect(with_('Costs!D5', 'Costs!D9')).toEqual(['Total, cost would be 50 lower with 2 formulas back.', 'This is the effect of both ticked formulas together. The path starts at the number that matters most.']);
    expect(with_('Costs!D5', 'Costs!D7')).toEqual(['Total, cost stays 550 with 2 formulas back.', 'Each of these formulas changes it, but together the changes cancel out. That can hide a mistake, so look at them one by one.']);
    expect(report(wb, null, new Map(), { chosen: new Set(['Costs!D5', 'Costs!D7']), follow: 'Costs!D7' }).result).toMatchObject({ stays: false, cell: 'Costs!D7' });
  });
});
describe('one card', () => {
  it('names the value, the formula, the reason and the effect', () => {
    const i = about(costs({ D5: 90 })).open[0]!;
    expect([words.facts(i), words.why(i), words.effect(i)]).toEqual([['Typed here: ', { typed: '90' }, '. ', 'The formula ', { code: '=B5*C5' }, ' gives ', { right: '50' }, '.'], 'The cells above and below it use this formula.', 'With the formula back, Total, cost would be 40 lower.']);
  });
  it('does not call an empty cell or a text a number', () => {
    const text = about(costs({ D5: 'later' })), gone = about(costs({ D5: null }));
    expect([words.toDecide(text), words.facts(text.open[0]!)[1]]).toEqual(['1 cell to decide on', { typed: '“later”' }]);
    if (gone.open.length) expect(words.facts(gone.open[0]!)[0]).toBe('This cell is empty. ');
  });
  it('a kept number that changed is shown again, with the old reason', () => {
    const i = about(costs({ D5: 90 }), new Map([['Costs!D5', { typed: 80, reason: 'agreed with the supplier', by: 'you', on: '2026-12-01' }]])).open[0]!;
    expect(words.before(i)).toBe('You kept 80 here before (agreed with the supplier). The number has changed since.');
  });
});
describe('what the page admits', () => {
  it('names a result it cannot calculate, and the function that is missing', () => {
    const b = costs({ D5: 90 }, { A13: 'Return', D13: { f: 'VDB(D11,10,5,0,1)' } }), wb = readWorkbook(build(b, new Map<string, number>([...Array.from({ length: 9 }, (_, i): [string, number] => [`Costs!D${i + 2}`, (i + 2) * 10]), ['Costs!D11', 580], ['Costs!D13', 232]]))), r = report(wb, null, new Map());
    expect(words.unknown(r)).toBe(`One result may change${r.result ? ' too' : ''}, but this page cannot calculate it: Return, cost (Costs D13). The formula in Costs D13 uses VDB, which this page does not know.`);
    expect(words.checked(all(wb).found!)).toBe('We calculated 9 of 10 formulas again and got the results the file shows. 1 formula uses VDB that this page cannot calculate.');
  });
  it('says so when the file holds no results, or other ones', () => {
    const none = readWorkbook(build(costs({ D5: 90 })));
    expect(words.limits(report(none, null, new Map()))[0]).toContain('saved without its results'); expect(all(none).found).toBeNull();
    const old = new Map<string, number>([...Array.from({ length: 9 }, (_, i): [string, number] => [`Costs!D${i + 2}`, (i + 2) * 10]), ['Costs!D11', 580]]); old.set('Costs!D8', 999);
    expect(words.checked(all(readWorkbook(build(costs({ D5: 90 }), old))).found!)).toMatch(/^We calculated 9 of 9 formulas again\. \d formulas give something else here than the file shows: Costs D8 and Costs D11\.$/);
  });
  it('checks in short turns, so that a click does not wait', () => { const wb = open(costs()); expect(all(wb)).toMatchObject({ found: { formulas: 10, same: 10, others: 0, unknown: 0 }, turns: 10 }); });
});
it('the question to the author holds every cell once, and the person decides where it goes', () => {
  const r = about(example({ typed: true })), q = words.question('Example budget.xlsx', r);
  expect(q).toMatch(/^Can you check these 3 cells in Example budget\.xlsx\? Each one holds a typed number where a formula was\./); for (const i of r.open) expect(q.split(words.address(i.cell))).toHaveLength(2);
  const c: Cells = { A1: 'Item', B1: 'Count', C1: 'Cost' }; for (let i = 2; i <= 120; i++) Object.assign(c, { [`A${i}`]: `Item ${i}`, [`B${i}`]: i, [`C${i}`]: i % 4 === 0 ? 7 : { f: `B${i}*2` } });
  const many = about({ sheets: [{ name: 'Costs', cells: { ...c, A121: 'Total', C121: { f: 'SUM(C2:C120)' } } }] }); expect(many.open.length).toBeGreaterThan(20); expect(words.question('x', many)).toContain(`And ${many.open.length - 20} more.`);
});
