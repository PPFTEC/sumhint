import { calculate } from '../src/calc';
import { readWorkbook } from '../src/workbook';
import { build, type BookSpec } from './build';

/** The file with the result of every formula saved in it, as after a visit to a spreadsheet program. */
export function saved(b: BookSpec): Uint8Array {
  const wb = readWorkbook(build(b)), calc = calculate(wb), all = new Map<string, any>();
  for (const [k, c] of wb.cells) if (c.formula) all.set(k, calc.value(k));
  return build(b, all);
}
