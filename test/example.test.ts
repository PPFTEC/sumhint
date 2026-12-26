import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { findOverwritten } from '../src/find';
import { save } from '../src/patch';
import { report } from '../src/report';
import { readWorkbook } from '../src/workbook';
import * as words from '../src/words';
import { build, type Spec } from './build';
import { example, FILES, TYPED } from './example';
import { hasLibreOffice, recalculate, resave } from './libreoffice';

const FOLDER = fileURLToPath(new URL('../web/public/', import.meta.url)), names = Object.keys(FILES) as (keyof typeof FILES)[];
/** The two files are saved by LibreOffice, so the example is a file of a real spreadsheet program. UPDATE_EXAMPLE=1 npm test writes them again. */
if (process.env.UPDATE_EXAMPLE) {
  const made = resave(Object.fromEntries(names.map((n, i) => [`file${i}`, build(example(FILES[n]))])));
  mkdirSync(FOLDER, { recursive: true }); names.forEach((n, i) => writeFileSync(`${FOLDER}${n}`, made[`file${i}`]!));
}
const file = (n: keyof typeof FILES) => new Uint8Array(readFileSync(FOLDER + n));
const today = file('example-budget.xlsx'), wb = readWorkbook(today), lastWeek = readWorkbook(file('example-budget-last-week.xlsx'));

describe('the example on the page', () => {
  it.each(names)('%s holds what example.ts says, and no name of a person', n => {
    const got = readWorkbook(file(n)), plain = (f?: string) => f?.replace(/\s/g, '');
    for (const s of example(FILES[n]).sheets) for (const [at, x] of Object.entries(s.cells)) {
      const o = (typeof x === 'object' && x !== null ? x : { v: x }) as Exclude<Spec, string | number | boolean | null>, c = got.cells.get(`${s.name}!${at}`)!;
      expect([at, plain(c.formula), o.f ? null : c.value]).toEqual([at, plain(o.f), o.f ? null : o.v]);
    }
    const about = Object.entries(unzipSync(file(n))).filter(([p]) => p.startsWith('docProps/')).map(([, b]) => strFromU8(b)).join('');
    expect(about).not.toMatch(/<(?:dc:creator|cp:lastModifiedBy|Company|Manager)>[^<]/);
  });
  it('has three typed numbers with three different answers', () => {
    const r = report(wb, null, new Map());
    expect(r.open.map(i => [i.cell, i.exact, i.effect?.change ?? null])).toEqual([['People!D5', 140400, '46,800 higher'], ['Office!B8', 0, '4,000 higher'], ['Software!C5', 36, null]]);
    expect(Object.keys(TYPED).sort()).toEqual(r.open.map(i => i.cell).sort());
    expect(words.headline(r, 0)).toBe('Budget to approve would be 46,800 higher without one typed number.');
    expect(r.result!.turns.map(words.would)).toEqual(['Decision would say “Over the limit” instead of “Within the limit”']);
    expect(r.result!.trail.map(s => s.cell)).toEqual(['People!D5', 'People!D9', 'Board!B1', 'Board!B4']);
    expect(words.effect(r.open[2]!)).toBe('The formula gives the same number today, but the typed one will not follow later changes.');
    expect(r.open[1]!.comment).toBe('July is rent-free, see the contract.');
    expect(findOverwritten(readWorkbook(build(example())))).toEqual([]);
  });
  it('knows from the earlier version that the typed number is the one from last week', () => {
    const r = report(wb, lastWeek, new Map());
    expect(words.compared('last week', r.earlier!)).toBe('Compared with last week. Every sheet could be compared.'); expect(words.why(r.open[0]!)).toBe('The earlier version had this formula here, and it gave 140,400: the same number that is typed here now.');
  });
  it.skipIf(!hasLibreOffice)('gives a copy that LibreOffice calculates to the same numbers', () => {
    const chosen = findOverwritten(wb).filter(f => f.cell !== 'Office!B8'), s = save(today, wb, chosen), copy = readWorkbook(s.file), lo = recalculate({ copy: s.file }).copy!;
    expect([copy.cells.get('Board!B4')!.value, copy.cells.get('Board!B7')!.value]).toEqual([1756352, 'Over the limit']);
    for (const [k, c] of copy.cells) if (c.formula) expect([k, c.value]).toEqual([k, lo[k]]);
    expect(words.saved('Example budget corrected.xlsx', s)).toBe('Saved as Example budget corrected.xlsx, with 2 formulas back. We opened the copy again and compared all 103 cells with your file: only these 2 cells and 4 results are different.');
  });
});
