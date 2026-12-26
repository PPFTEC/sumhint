import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { expect, it } from 'vitest';
import { calculate } from '../src/calc';
import { isError, readWorkbook, type Value } from '../src/workbook';
import { build, type Spec } from './build';
import { hasLibreOffice, recalculate } from './libreoffice';

/** Pairs of days around the ends of months, 29 February and New Year: where day counts go wrong. */
const day = (y: number, m: number, d: number) => Date.UTC(y, m - 1, d) / 86400000 + 25569;
const DAYS = [day(2023, 12, 31), day(2024, 1, 30), day(2024, 1, 31), day(2024, 2, 28), day(2024, 2, 29), day(2024, 3, 1), day(2024, 7, 1), day(2024, 8, 31), day(2024, 12, 31), day(2025, 1, 1), day(2025, 2, 28), day(2025, 3, 1), day(2025, 5, 31), day(2025, 7, 1), day(2026, 2, 28), day(2026, 5, 31), day(2028, 2, 29), day(2028, 3, 31)];
const ASK = ['YEARFRAC(A#,B#)', 'YEARFRAC(A#,B#,1)', 'YEARFRAC(A#,B#,2)', 'YEARFRAC(A#,B#,3)', 'YEARFRAC(A#,B#,4)', 'DAYS360(A#,B#)', 'DAYS360(A#,B#,TRUE)', 'DATEDIF(A#,B#,"y")', 'DATEDIF(A#,B#,"m")', 'DATEDIF(A#,B#,"d")', 'DATEDIF(A#,B#,"ym")', 'DATEDIF(A#,B#,"md")', 'DATEDIF(A#,B#,"yd")'];
const cells: Record<string, Spec> = {}; let r = 0;
for (const a of DAYS) for (const b of DAYS) if (a <= b) { r++; cells[`A${r}`] = a; cells[`B${r}`] = b; ASK.forEach((f, i) => (cells[`${String.fromCharCode(67 + i)}${r}`] = { f: f.replaceAll('#', String(r)) })); }
const file = build({ sheets: [{ name: 'Days', cells }] }), at = join(import.meta.dirname, 'files', 'dates.json');

it(`${r * ASK.length} day counts are LibreOffice's, or none`, () => {
  if (hasLibreOffice && (process.env.UPDATE_TRUTH || !existsSync(at))) writeFileSync(at, JSON.stringify(recalculate({ dates: file }).dates));
  const truth = JSON.parse(readFileSync(at, 'utf8')) as Record<string, Value>, wb = readWorkbook(file), calc = calculate(wb), wrong: string[] = [], none = new Map<string, number>();
  const iso = (v: Value) => new Date(((v as number) - 25569) * 86400000).toISOString().slice(0, 10);
  for (const [k, c] of wb.cells) {
    if (!c.formula) continue;
    const got = calc.value(k), want = truth[k] ?? 0, kind = ASK[c.col - 3]!;
    if (calc.usedSaved.has(k)) { none.set(kind, (none.get(kind) ?? 0) + 1); continue; }
    if (!(typeof got === 'number' && typeof want === 'number' ? Math.abs(got - want) < 1e-9 : isError(got) && isError(want))) wrong.push(`${kind} ${iso(wb.cells.get(`Days!A${c.row}`)!.value)} ${iso(wb.cells.get(`Days!B${c.row}`)!.value)}: ${JSON.stringify(got)}, LibreOffice ${JSON.stringify(want)}`);
  }
  expect(wrong).toEqual([]);
  // Refused: the month before has no such day, or a 29 February decides. Programs do not agree there.
  expect(Object.fromEntries(none)).toEqual({ [ASK[11]!]: 16, [ASK[12]!]: 30 });
});
