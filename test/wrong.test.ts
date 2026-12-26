import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import { same } from '../src/calc';
import { report } from '../src/report';
import { readWorkbook, type Value } from '../src/workbook';
import { build } from './build';
import { recalculate } from './libreoffice';
import { WRONG, withTyped } from './wrong';

/** Answers of LibreOffice, kept so that this runs without it. UPDATE_TRUTH=1 asks again. */
const FILE = fileURLToPath(new URL('./files/wrong.json', import.meta.url));
type All = Record<string, Record<string, Value>>;
if (process.env.UPDATE_TRUTH || !existsSync(FILE)) writeFileSync(FILE, JSON.stringify(recalculate(Object.fromEntries(WRONG.flatMap((w, i) => [[`right${i}`, build(w.right)], [`shown${i}`, build(withTyped(w))]]))), null, 1));
const truth: All = JSON.parse(readFileSync(FILE, 'utf8'));
let log = '';

describe('a confident answer is the right one', () => {
  WRONG.forEach((w, i) => it(w.name, () => {
    const right = truth[`right${i}`]!, shown = truth[`shown${i}`]!, wb = readWorkbook(build(withTyped(w), new Map(Object.entries(shown)) as any)), r = report(wb, null, new Map()), item = r.open.find(x => x.cell === w.cell);
    const top = r.result;
    log += `${w.name}\n   found ${!!item} formula =${item?.formula} | page: should be ${item?.should}, known ${item?.known} | headline ${top ? `${top.label} [${top.cell}] ${top.change ?? `${top.nowText} -> ${top.afterText}`}` : 'NONE ("No final result changes.")'}\n   LibreOffice: cell ${JSON.stringify(right[w.cell])}, ${w.total} ${JSON.stringify(shown[w.total])} -> ${JSON.stringify(right[w.total])} (${(right[w.total] as number) - ((shown[w.total] ?? w.typed) as number)})\n`;
    if (process.env.LOG) writeFileSync(process.env.LOG, log);
    expect(item).toBeDefined();
    if (r.unknown.list.length) return; // saying "I cannot tell" is allowed
    expect(top && top.cell === w.total && same(top.after, right[w.total]!), 'the page names the total and gives the right one').toBe(true);
  }));
});
