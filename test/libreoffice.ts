import { spawnSync } from 'node:child_process';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import * as XLSX from 'xlsx';
import type { Value } from '../src/workbook';

/** LibreOffice is the second opinion: a separate program, with its own reader and its own calculation. */
const PROGRAM = process.env.SOFFICE === 'none' ? undefined : [process.env.SOFFICE, '/opt/homebrew/bin/soffice', '/Applications/LibreOffice.app/Contents/MacOS/soffice', '/usr/bin/soffice'].find(p => p && existsSync(p));
export const hasLibreOffice = !!PROGRAM;

/** Removes the saved result of every formula, so that nothing old can be mistaken for a new calculation. */
export function withoutResults(file: Uint8Array): Uint8Array {
  const zip = unzipSync(file);
  for (const p of Object.keys(zip)) if (/^xl\/worksheets\/[^/]+\.xml$/.test(p))
    zip[p] = strToU8(strFromU8(zip[p]!).replace(/<c\b([^>]*)>(<f\b[^>]*?(?:\/>|>[\s\S]*?<\/f>))<v>[^<]*<\/v><\/c>/g, (_m, a: string, f: string) => `<c${a.replace(/\st="[^"]*"/, '')}>${f}</c>`));
  return zipSync(zip);
}

const ERROR: Record<number, string> = { 0: '#NULL!', 7: '#DIV/0!', 15: '#VALUE!', 23: '#REF!', 29: '#NAME?', 36: '#NUM!', 42: '#N/A' };
/** Opens every file in LibreOffice, calculates it from the formulas alone, and saves it again. */
export function resave(files: Record<string, Uint8Array>): Record<string, Uint8Array> {
  const dir = mkdtempSync(join(tmpdir(), 'sumhint-')), from = join(dir, 'in'), to = join(dir, 'out');
  try {
    mkdirSync(from); mkdirSync(to);
    for (const [name, data] of Object.entries(files)) writeFileSync(join(from, `${name}.xlsx`), withoutResults(data));
    const run = spawnSync(PROGRAM!, [`-env:UserInstallation=file://${join(dir, 'profile')}`, '--headless', '--convert-to', 'xlsx', '--outdir', to, ...Object.keys(files).map(n => join(from, `${n}.xlsx`))], { encoding: 'utf8', timeout: 180_000 });
    return Object.fromEntries(Object.keys(files).map(name => {
      const at = join(to, `${name}.xlsx`);
      if (!existsSync(at)) throw new Error(`LibreOffice did not convert ${name}: ${run.stdout} ${run.stderr}`);
      return [name, new Uint8Array(readFileSync(at))];
    }));
  } finally { rmSync(dir, { recursive: true, force: true }); }
}
/** What LibreOffice shows in each cell of these files. */
export function recalculate(files: Record<string, Uint8Array>): Record<string, Record<string, Value>> {
  return Object.fromEntries(Object.entries(resave(files)).map(([name, data]) => {
    const wb = XLSX.read(data, { sheetStubs: false }), out: Record<string, Value> = {};
    for (const s of wb.SheetNames) for (const [k, c] of Object.entries(wb.Sheets[s]!) as [string, XLSX.CellObject][]) if (k[0] !== '!' && c.v !== undefined) out[`${s}!${k}`] = c.t === 'e' ? { error: ERROR[c.v as number] ?? '#VALUE!' } : (c.v as Value);
    return [name, out];
  }));
}
