import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { findOverwritten } from '../src/find';
import { save } from '../src/patch';
import { report } from '../src/report';
import { readWorkbook } from '../src/workbook';
import * as words from '../src/words';
import { hasLibreOffice, recalculate } from './libreoffice';

/**
 * The example budget, opened, changed (People C7: 3,620) and saved by Excel for the web on 25 December 2026.
 * WITH_FORMULA is what Excel itself showed after =B5*C5*12 was typed back into People D5.
 */
const data = new Uint8Array(readFileSync(fileURLToPath(new URL('files/saved-by-excel.xlsx', import.meta.url)))), wb = readWorkbook(data);
const WITH_FORMULA = { 'People!D5': 187200, 'People!D9': 1698000, 'Board!B1': 1698000, 'Board!B4': 1757552, 'Board!B7': 'Over the limit' };

describe('a file saved by Excel', () => {
  it('really comes from Excel and names nobody', () => {
    const parts = unzipSync(data);
    expect(strFromU8(parts['docProps/app.xml']!)).toContain('<Application>Microsoft Excel Online</Application>');
    expect(Object.values(parts).map(b => strFromU8(b)).join('')).not.toMatch(/<(?:dc:creator|cp:lastModifiedBy|Company|Manager)>[^<]|sharepoint/i);
  });
  it('gives the same three findings and the total Excel gives', () => {
    const r = report(wb, null, new Map());
    expect(r.open.map(i => [i.cell, i.exact, i.effect?.change ?? null])).toEqual([['People!D5', 140400, '46,800 higher'], ['Office!B8', 0, '4,000 higher'], ['Software!C5', 36, null]]);
    expect([r.open[0]!.effect!.now, r.open[0]!.effect!.after]).toEqual([1710752, WITH_FORMULA['Board!B4']]);
    expect(words.headline(r, 0)).toBe('Budget to approve would be 46,800 higher without one typed number.');
  });
  it('gives a corrected copy with the values Excel shows', () => {
    const s = save(data, wb, findOverwritten(wb).filter(f => f.cell === 'People!D5')), copy = readWorkbook(s.file);
    expect(Object.fromEntries(Object.keys(WITH_FORMULA).map(k => [k, copy.cells.get(k)!.value]))).toEqual(WITH_FORMULA);
    if (hasLibreOffice) { const lo = recalculate({ copy: s.file }).copy!; for (const [k, c] of copy.cells) if (c.formula) expect([k, c.value]).toEqual([k, lo[k]]); }
  });
});
