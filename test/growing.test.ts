import { expect, it } from 'vitest';
import { calculate } from '../src/calc';
import { readWorkbook } from '../src/workbook';
import { build, type Spec } from './build';
import { rng } from './generate';

/** Ranges that get longer from row to row are not read again from the start. The answer must be the one each formula gives on its own. */
const KINDS = ['SUM(B$2:B#)', 'SUM(B$2:C#)', 'AVERAGE(B$2:B#)', 'MAX(B$1:B#)+1', 'MIN(B$2:C#)', 'COUNT(B$2:B#)', 'COUNTA(B$2:B#)', 'COUNTIF(A$2:A#,A#)', 'SUMIF(A$2:A#,A#,B$2:B#)', 'SUMIFS(B$2:B#,A$2:A#,A#,C$2:C#,">20")', 'MATCH(A#,A$2:A#,0)', 'SUM(B$2:B#)/SUM(B$2:B$81)', 'SUM(B#:B$81)', 'LARGE(B$2:B#,1)', 'SUMPRODUCT((A$2:A#=A#)*(C$2:C#))'];
it.each([[1, 'numbers'], [2, 'numbers, texts and empty cells'], [3, 'an error in the middle']])('growing ranges over %i: %s', (seed, what) => {
  const r = rng(seed as number), cells: Record<string, Spec> = { A1: 'Account', B1: 'Amount', C1: 'Count' };
  for (let i = 2; i <= 81; i++) {
    cells[`A${i}`] = seed === 2 && i % 9 === 0 ? null : `Acc ${Math.floor(r() * 9)}`; cells[`C${i}`] = Math.floor(r() * 50);
    cells[`B${i}`] = seed === 2 && i % 7 === 0 ? 'n/a' : seed === 2 && i % 11 === 0 ? true : seed === 3 && i === 50 ? { f: '1/0' } : i % 3 ? Math.round(r() * 9999) / 100 : { f: `C${i}*1.1` };
    KINDS.forEach((k, j) => { cells[`${String.fromCharCode(69 + j)}${i}`] = { f: k.replace(/#/g, String(i)) }; });
  }
  const wb = readWorkbook(build({ sheets: [{ name: 'S', cells }] })), together = calculate(wb), wrong: string[] = []; let compared = 0;
  const backwards = calculate(wb), keys = [...wb.cells].filter(([, c]) => c.formula && c.col >= 5).map(([k]) => k);
  for (const k of [...keys].reverse()) backwards.value(k);
  for (const k of keys) { const alone = calculate(wb).value(k), a = together.value(k), b = backwards.value(k); compared++; if (JSON.stringify([alone, alone]) !== JSON.stringify([a, b])) wrong.push(`${k} =${wb.cells.get(k)!.formula}: alone ${JSON.stringify(alone)}, together ${JSON.stringify(a)}, backwards ${JSON.stringify(b)}`); }
  expect(what && wrong).toEqual([]); expect(compared).toBe(80 * KINDS.length);
});
