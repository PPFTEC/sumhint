import { calculate, functionsNotKnown, hasAllResults, same } from './calc';
import type { Checked } from './words';
import type { Workbook } from './workbook';

/**
 * Calculates every formula of the file again, each from the values saved in the file, and compares it with what the file shows.
 * It works in short turns, so that a person who clicks something meanwhile does not wait. Gives null when the file holds no results to compare with.
 */
export function* checkAll(wb: Workbook, turn = 25): Generator<undefined, Checked | null> {
  if (!hasAllResults(wb)) return null;
  const calc = calculate(wb, new Map(), { alone: true }), uses = new Map<string, number>(), out: Checked = { formulas: 0, same: 0, other: [], others: 0, unknown: 0, uses: [] };
  let until = performance.now() + turn;
  for (const [k, c] of wb.cells) {
    if (!c.formula) continue;
    out.formulas++;
    const ok = same(calc.value(k), c.value);
    if (calc.usedSaved.has(k)) { out.unknown++; for (const f of functionsNotKnown(c.formula)) uses.set(f, (uses.get(f) ?? 0) + 1); }
    else if (ok) out.same++;
    else { out.others++; if (out.other.length < 5) out.other.push(k); }
    if (performance.now() > until) { yield; until = performance.now() + turn; }
  }
  out.uses = [...uses].sort((a, b) => b[1] - a[1]).slice(0, 5).map(([f]) => f);
  return out;
}
