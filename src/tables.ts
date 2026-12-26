import type { Overwritten } from './find';
import { key, toPattern } from './refs';
import type { Cell, Workbook } from './workbook';

/** A table keeps the formula of each calculated column, so a typed number in such a column needs no guess. */
export function fromTables(wb: Workbook): Overwritten[] {
  const out: Overwritten[] = [];
  for (const t of wb.tables ?? []) t.columns.forEach((column, i) => {
    if (!column.formula || /⟦[rkl]|⟦R\d+c/.test(toPattern(column.formula, 1, 1))) return; // a relative reference would need a guess about its row
    const cells = Array.from({ length: t.r2 - t.totals - t.r1 - t.headers + 1 }, (_, r) => wb.cells.get(key(t.sheet, t.r1 + t.headers + r, t.c1 + i)));
    const typed = cells.filter((c): c is Cell & { value: number | string } => !!c && !c.formula && !c.spill && (typeof c.value === 'number' || typeof c.value === 'string')), same = cells.filter(c => c?.formula === column.formula);
    if (same.length < Math.max(1, typed.length)) return; // the whole column was turned into values: a decision, not a slip
    for (const c of typed) out.push({ cell: key(c.sheet, c.row, c.col), typed: c.value, formula: column.formula!, confidence: 'high', basis: 'table', neighbours: same.length, like: key(same[0]!.sheet, same[0]!.row, same[0]!.col) });
  });
  return out;
}
