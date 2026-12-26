import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import type { Value } from '../src/workbook';
import { build, type BookSpec } from './build';
import { CASES, EXCEL, overtyped, type Case } from './hard';
import { recalculate } from './libreoffice';

type Results = Record<string, Value>;
const FILE = fileURLToPath(new URL('./files/libreoffice.json', import.meta.url));

/** `UPDATE_TRUTH=1 npm test` asks LibreOffice again and keeps its answers for computers that do not have it. */
if (process.env.UPDATE_TRUTH) {
  const got = recalculate(Object.fromEntries(CASES.flatMap(c => [[`${c.name}-right`, build(c.book())], [`${c.name}-shown`, build(overtyped(c))]])));
  const formulas = (b: BookSpec, all: Results) => Object.fromEntries(b.sheets.flatMap(s => Object.entries(s.cells).filter(([, x]) => typeof x === 'object' && x && (x.f || x.spill)).map(([k]) => [`${s.name}!${k}`, all[`${s.name}!${k}`] ?? null])));
  writeFileSync(FILE, JSON.stringify(Object.fromEntries(CASES.map(c => [c.name, { right: formulas(c.book(), got[`${c.name}-right`]!), shown: formulas(overtyped(c), got[`${c.name}-shown`]!) }])), null, 1));
}

/** What LibreOffice shows for every formula: with the formulas as they should be, and with the typed numbers over them. */
export const truth: Record<string, { right: Results; shown: Results }> = existsSync(FILE) ? JSON.parse(readFileSync(FILE, 'utf8')) : {};
for (const c of CASES) for (const all of Object.values(truth[c.name] ?? {})) for (const s of c.book().sheets) for (const [at, x] of Object.entries(s.cells)) if (typeof x === 'object' && x?.f && x.f in EXCEL) all[`${s.name}!${at}`] = EXCEL[x.f]!;

/** The file as a person would have it, with the results saved inside. */
export const open = (c: Case, which: 'right' | 'shown') => build(which === 'right' ? c.book() : overtyped(c), new Map(Object.entries(truth[c.name]![which])));
