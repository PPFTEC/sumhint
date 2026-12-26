import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { calculate, same } from '../src/calc';
import { findOverwritten } from '../src/find';
import { open } from '../src/parts';
import { save } from '../src/patch';
import { readWorkbook, type Value } from '../src/workbook';
import { build } from './build';
import { hasLibreOffice, recalculate } from './libreoffice';
import { badXml, base, budget, CONTENT, edit, FORMS, MORE, parts, S1, S2, TYPES, type Files } from './odd';

/** One small budget, saved the way different programs save it: found, corrected, and well formed again. */
describe('the same budget in another form', () => {
  it.each(Object.entries(FORMS))('%s', (_n, form) => {
    const d = form(base()), wb = readWorkbook(d), found = findOverwritten(wb);
    expect(found.map(f => f.formula)).toEqual(['A7*B7*12']);
    const s = save(d, wb, found), copy = readWorkbook(s.file); // save opens the copy itself and compares every cell
    expect(badXml(s.file)).toEqual([]); expect(findOverwritten(copy)).toEqual([]);
    expect([...copy.cells.values()].find(c => c.formula && /C11\*1\.1$/.test(c.formula))!.value).toBeCloseTo(81312, 6);
  });
  it('has one result per cell where the program left an empty one (openpyxl)', () => {
    const empty = (x: string) => x.replace(/ t="str"/g, '').replace(/(<\/f>)<v>[^<]*<\/v>/g, '$1<v />'), d = edit({ [S1]: empty, [S2]: empty })(base()), wb = readWorkbook(d), z = unzipSync(save(d, wb, findOverwritten(wb)).file);
    for (const p of [S1, S2]) expect(strFromU8(z[p]!)).not.toMatch(/<c\b[^>]*>(?:(?!<\/c>)[\s\S])*<v\b(?:(?!<\/c>)[\s\S])*<v\b/);
  });
  it('shows every right result where the program saved 0 for all of them (XlsxWriter)', () => {
    const zero = (x: string) => x.replace(/ t="str"/g, '').replace(/(<\/f>)<v>[^<]*<\/v>/g, '$1<v>0</v>'), d = edit({ [S1]: zero, [S2]: zero })(base()), wb = readWorkbook(d), copy = readWorkbook(save(d, wb, findOverwritten(wb)).file);
    expect(['Costs!C7', 'Costs!C11', 'Summary!B1'].map(k => Math.round(copy.cells.get(k)!.value as number))).toEqual([12 * 70 * 12, 73920, 81312]);
  });
  it('opens when the workbook part has another name', () => {
    const d = parts(z => { const o: Files = {}; for (const [p, b] of Object.entries(z)) o[p.replace('workbook.xml', 'workbook2.xml')] = b; for (const p of [TYPES, '_rels/.rels']) o[p] = strToU8(strFromU8(o[p]!).replace('workbook.xml', 'workbook2.xml')); return o; })(base()), wb = readWorkbook(d);
    expect(readWorkbook(save(d, wb, findOverwritten(wb)).file).cells.get('Summary!B1')!.value).toBeCloseTo(81312, 6);
  });
  it('is refused, not unpacked, when it would fill the memory', () => {
    expect(() => open(base(), 2000)).toThrow('more than a browser can hold');
    // The list at the end of a zip says how large each part becomes. Here it says 2 GB for one part.
    const z = zipSync(unzipSync(base())); new DataView(z.buffer, z.byteOffset).setUint32(Buffer.from(z).indexOf(Buffer.from([0x50, 0x4b, 1, 2])) + 24, 2e9, true);
    expect(() => readWorkbook(z)).toThrow();
  });
});

/** Budgets with unusual names, texts and formulas. LibreOffice's answers are kept; UPDATE_TRUTH=1 asks again. Excel does not allow a sheet to be called Jan:Dec. */
const cases = Object.entries({ ...CONTENT, ...MORE }).filter(([n]) => n !== 'name Jan:Dec'), FILE = fileURLToPath(new URL('./files/forms.json', import.meta.url));
const make = ([b, f]: (typeof cases)[number][1], results?: ReadonlyMap<string, any>) => (f ?? ((x: Uint8Array) => x))(b ? build(b, results) : base());
if (process.env.UPDATE_TRUTH || !existsSync(FILE)) {
  const got = recalculate(Object.fromEntries(cases.map(([, c], i) => [`f${i}`, make(c)])));
  writeFileSync(FILE, JSON.stringify(Object.fromEntries(cases.map(([n, c], i) => { const wb = readWorkbook(make(c)); return [n, Object.entries(got[`f${i}`]!).filter(([k]) => wb.cells.get(k)?.formula)]; }))));
}
const truth: Record<string, [string, Value][]> = JSON.parse(readFileSync(FILE, 'utf8'));
/** These are refused on purpose. The effect is then not known, and the copy says nothing instead of something wrong. */
const REFUSED = new Set(['LET', 'LAMBDA', 'SINGLE', 'dummy', "name a'!b"]);
const copies = new Map<string, Uint8Array>();
describe('unusual names, texts and formulas', () => {
  it.each(cases)('%s', (n, ...rest) => {
    const c = cases.find(x => x[0] === n)![1], want = new Map(truth[n]!), d = make(c, want), wb = readWorkbook(d), calc = calculate(wb), wrong: string[] = [];
    expect(rest).toHaveLength(1);
    for (const [k, v] of want) if (!same(calc.value(k), v)) wrong.push(`${k} =${wb.cells.get(k)!.formula}: ${JSON.stringify(calc.value(k))}, LibreOffice ${JSON.stringify(v)}`);
    expect(wrong).toEqual([]); expect(calc.usedSaved.size > 0).toBe(REFUSED.has(n));
    const found = findOverwritten(wb); expect(found).toHaveLength(1);
    const s = save(d, wb, found); expect(badXml(s.file)).toEqual([]); copies.set(n, s.file);
  });
  it.skipIf(!hasLibreOffice)('LibreOffice calculates every corrected copy to the results saved in it', () => {
    const names = [...copies.keys()], got = recalculate(Object.fromEntries(names.map((n, i) => [`f${i}`, copies.get(n)!]))), wrong: string[] = [];
    names.forEach((n, i) => { for (const [k, c] of readWorkbook(copies.get(n)!).cells) if (c.formula && c.value !== null && !same(c.value, got[`f${i}`]![k] ?? null)) wrong.push(`${n} ${k}: ${JSON.stringify(c.value)}, LibreOffice ${JSON.stringify(got[`f${i}`]![k])}`); });
    expect(wrong).toEqual([]); expect(names.length).toBe(cases.length);
  }, 200_000);
});
it('the budget used here is right', () => expect(readWorkbook(build(budget())).cells.size).toBeGreaterThan(30));
