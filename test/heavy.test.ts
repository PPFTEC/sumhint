import { expect, it } from 'vitest';
import { findOverwritten } from '../src/find';
import { save } from '../src/patch';
import { report } from '../src/report';
import { readWorkbook } from '../src/workbook';
import { HEAVY } from './heavy';

/** Large workbooks of the kinds companies have, at a quarter of their full size. HEAVY_FULL=1 takes the full size, up to 100,000 formulas. */
const part = process.env.HEAVY_FULL ? 1 : 0.25;
it.each(Object.entries(HEAVY).filter(([n]) => n !== 'list'))('a large workbook: %s', (name, h) => {
  const file = h.make(Math.round((h.size * part) / 20) * 20), wb = readWorkbook(file.data), t = performance.now(), r = report(wb, null, new Map()), ms = performance.now() - t;
  expect(findOverwritten(wb).map(f => f.cell).sort()).toEqual([...file.typed].sort());
  expect(r.unknown.list).toEqual([]); expect(r.result?.difference).toBeTruthy(); expect(JSON.stringify(r).length).toBeLessThan(200_000 + 1800 * r.open.length); // grows with the findings, not with the file
  expect(ms, `${name} took ${Math.round(ms)} ms`).toBeLessThan(15_000); // it takes about a second; the limit only catches work that grows with the square of the size
  const s = save(file.data, wb, findOverwritten(wb).slice(0, 20), null); expect(s.same + s.formulas + s.results).toBe(wb.cells.size);
}, 90_000);
