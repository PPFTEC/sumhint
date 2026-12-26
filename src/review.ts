import type { Overwritten } from './find';
import { isError, type Value, type Workbook } from './workbook';

/** What a person decided about one place: the number that stood there, and why it is right. */
export interface Intended { typed: Overwritten['typed']; reason: string; by: string; on: string; /** what the formula gave at that time */ gave?: Value }
type Noted<T> = T & { note: Intended };
export interface Review<T extends Overwritten> { open: T[]; intended: Noted<T>[]; /** confirmed once, but since then the number changed, or what the formula gives */ askAgain: Noted<T>[] }

const alike = (a: Value, b: Value) => a === b || (typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) <= 1e-9 * Math.max(Math.abs(a), Math.abs(b))) || (isError(a) && isError(b) && a.error === b.error);

/** Some typed numbers are right. A person confirms them with a reason, and the confirmation holds only for that exact number and as long as the formula would give what it gave then. */
export function review<T extends Overwritten>(found: T[], confirmed: ReadonlyMap<string, Intended>, gives?: (f: T) => Value): Review<T> {
  const out: Review<T> = { open: [], intended: [], askAgain: [] };
  for (const f of found) {
    const note = confirmed.get(f.cell);
    if (!note) out.open.push(f);
    else (note.typed === f.typed && (note.gave === undefined || !gives || alike(note.gave, gives(f))) ? out.intended : out.askAgain).push({ ...f, note });
  }
  return out;
}

/** Two departments can fill in one form and give it the same name. It is a newer copy of the same file only when most typed numbers stand where they stood. */
export function sameBook(a: Workbook, b: Workbook): boolean {
  const numbers = (wb: Workbook) => new Map([...wb.cells].flatMap(([k, c]) => (typeof c.value === 'number' && !c.formula && !c.spill ? [[k, c.value] as const] : []))), x = numbers(a), y = numbers(b);
  let same = 0;
  for (const [k, v] of x) if (y.get(k) === v) same++;
  return same >= 0.7 * Math.max(x.size, y.size, 1);
}
