import { cellAt, type Value, type Workbook } from './workbook';
import type { Intended } from './review';

/** One line of a team's record. Lines are only added, so the last line about a cell is what the team thinks now. */
export interface Decision { id: number; cell: string; kind: 'kept' | 'undone'; typed: Value; gave: Value; reason: string; /** the name of the person, or null when their account is gone or they left */ by: string | null; at: string }
export const GONE = 'A former member';

const latest = (record: Decision[]) => { const last = new Map<string, Decision>(); for (const d of [...record].sort((a, b) => a.id - b.id)) last.set(d.cell, d); return [...last.values()]; };
/** The numbers the team keeps, as the review understands them. */
export const standing = (record: Decision[]): Map<string, Intended> =>
  new Map(latest(record).filter(d => d.kind === 'kept').map(d => [d.cell, { typed: d.typed as Intended['typed'], gave: d.gave, reason: d.reason, by: d.by ?? GONE, on: d.at.slice(0, 10) }]));

/** Is the file that is open the one this record is about? Two departments can use one file name. At least half of the numbers in the record must still stand where they stood. Otherwise a person has to say so. */
export function sameFile(record: Decision[], wb: Workbook): boolean {
  const last = latest(record), still = last.filter(d => { const c = cellAt(wb, d.cell); return !c.formula && c.value === d.typed; });
  return still.length * 2 >= last.length;
}
