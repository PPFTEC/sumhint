import type { Item, Outcome, Report, Unknown } from './report';
import type { Saved } from './patch';

/** Every sentence of the page that depends on the file, so that tests can read them too. */
const n = (v: number) => v.toLocaleString('en-US');
export const count = (k: number, one: string, many: string) => `${n(k)} ${k === 1 ? one : many}`;
/** Costs!D5 as people say it: Costs D5 */
export const address = (cell: string) => cell.replace(/!(?=[^!]*$)/, ' ');
const quote = (t: string) => `“${t}”`;
/** the person at this page, as opposed to a colleague with a name */
export const ME = 'you';
export const day = (iso: string) => new Date(`${iso.slice(0, 10)}T12:00:00Z`).toLocaleDateString('en-GB', { day: 'numeric', month: 'long', year: 'numeric', timeZone: 'UTC' });
const list = (words: string[]) => (words.length < 2 ? words.join('') : `${words.slice(0, -1).join(', ')} and ${words.at(-1)}`);

/** "Budget to approve would be 42,300 higher" */
export function would(o: Outcome): string {
  if (o.change) return `${o.label} would be ${o.change}`;
  if (o.error) return `${o.label} would show ${o.afterText || 'nothing'}${o.nowText ? ` instead of ${o.nowText}` : ''}`;
  return typeof o.after === 'number' ? `${o.label} would be ${o.afterText}` : `${o.label} would say ${quote(o.afterText)}${o.nowText ? ` instead of ${quote(o.nowText)}` : ''}`;
}

const onlyNumbers = (items: Item[]) => items.every(i => i.kind === 'number');
export function headline(r: Report, chosen: number): string {
  if (!r.formulas) return 'This file has no formulas.';
  if (!r.open.length) return r.intended.length ? 'Every typed number here is one you kept.' : 'We found no number that replaces a formula.';
  if (!r.result) return onlyNumbers(r.open) ? `${count(r.open.length, 'number replaces a formula', 'numbers replace formulas')} in this file.` : `${count(r.open.length, 'cell has', 'cells have')} lost ${r.open.length === 1 ? 'its formula' : 'their formulas'} in this file.`;
  if (r.result.stays) return `${r.result.label} stays ${r.result.nowText} with ${count(chosen, 'formula', 'formulas')} back.`;
  return `${would(r.result)} ${!r.result.alone ? `with ${count(chosen, 'formula', 'formulas')} back` : r.open[0]!.kind === 'number' ? 'without one typed number' : 'with one formula back'}.`;
}
/** The title above the cards. */
export const toDecide = (r: Report) => (onlyNumbers(r.open) ? count(r.open.length, 'number to decide on', 'numbers to decide on') : count(r.open.length, 'cell to decide on', 'cells to decide on'));
/** What the headline is about, when that is not plain. */
export function scope(r: Report, chosen: number): string | null {
  if (!r.result || r.result.followed) return null;
  if (r.result.stays) return `${r.result.each ? 'Each of these formulas changes it' : 'Some of these formulas change it'}, but together the changes cancel out. That can hide a mistake, so look at them one by one.`;
  if (r.result.alone) {
    if (r.open.length < 2) return null;
    const rest = r.open.slice(1), dark = rest.filter(i => i.unknown), carried = rest.filter(i => i.carried).length, thing = (k: number) => (onlyNumbers(r.open) ? (k === 1 ? 'number' : 'numbers') : k === 1 ? 'cell' : 'cells');
    if (dark.length) return `This is the largest change we can calculate. For ${n(dark.length)} other ${thing(dark.length)} we cannot calculate the whole effect: ${list([...dark.slice(0, 3).map(i => `${i.label} (${address(i.cell)})`), ...(dark.length > 3 ? [`${n(dark.length - 3)} more`] : [])])}. Tick formulas to see them together.`;
    if (carried && !r.open[0]!.carried) return `${carried + 1 < r.open.length ? `Of the ${n(r.open.length - carried)} ${thing(2)} that replace a formula, this one matters most. ` : ''}${n(carried)} other ${thing(carried)} may be ${carried === 1 ? 'a new amount' : 'new amounts'} on purpose. Tick formulas to see them together.`;
    return `Of the ${n(r.open.length)} ${thing(2)} below, this one matters most. Tick formulas to see them together.`;
  }
  return chosen > 1 ? `This is the effect of ${chosen === 2 ? 'both ticked formulas' : `all ${n(chosen)} ticked formulas`} together. The path starts at the number that matters most.` : null;
}

const reason = (u: Unknown) => `The formula in ${address(u.because)} ${u.uses.length ? `uses ${list(u.uses)}, which this page does not know` : 'gives something else here than the file shows'}.`;
export function unknown(r: Report): string | null {
  const { list: some, more } = r.unknown, all = some.length + more;
  if (!all) return null;
  const names = some.map(u => `${u.label} (${address(u.cell)})`), what = more ? [...names, `${n(more)} more`] : names;
  return `${all === 1 ? 'One result' : `${n(all)} results`} may change${r.result ? ' too' : ''}, but this page cannot calculate ${all === 1 ? 'it' : 'them'}: ${list(what)}. ${reason(some[0]!)}`;
}

/** Why we think this formula belongs here. */
export function why(i: Item): string {
  if (i.sure === 'proven') return `The earlier version had this formula here${!i.gave ? '' : i.gave.same ? `, and it gave ${i.gave.text}: the same number that is typed here now` : `, and it gave ${i.gave.text} then`}.`;
  if (i.sure === 'table') return 'The table keeps this formula for the whole column.';
  const edge = i.sure === 'medium' && !i.few;
  if (i.basis === 'sheets') return `The same cell holds this formula on ${count(i.neighbours, 'other sheet', 'other sheets')} with the same layout.${edge ? ' This sheet is the first or the last of them, so look twice.' : i.few ? ' That is not many, so look twice.' : ''}`;
  if (i.basis === 'one sheet each') return `The cells next to it read the same cell of one sheet after the other.${i.few ? ' There are only 2 of them, so look twice.' : edge ? ' This one is at the edge, so look twice.' : ''}`;
  if (i.basis === 'total') return i.like ? 'The cells beside it add up their own columns.' : `This row is called a total, but its number is typed and the ${n(i.neighbours)} above it are not added up. Look twice.`;
  if (i.kind !== 'number') return 'The cells on both sides of it use this formula.';
  if (i.carried) return 'The cells next to it repeat the one before them. From here on a new amount is used. Is that meant?';
  if (i.few) return `Only ${n(i.neighbours)} cells here show this formula, so look twice.`;
  if (edge) return 'The cells next to it use this formula. This one is at the edge, so look twice.';
  return i.basis === 'column' ? 'The cells above and below it use this formula.' : 'The cells to its left and right use this formula.';
}
export function effect(i: Item): string { return [reach(i), i.pivot && PIVOT].filter(Boolean).join(' '); }
const PIVOT = 'A pivot table reads this too. Its numbers change only after you refresh it in Excel, and that is not shown here.';
function reach(i: Item): string | null {
  // What we cannot calculate is said first: it may be the largest change of all.
  if (i.unknown && (!i.effect || i.effect.cell === i.cell)) return `${i.unknown.cell === i.cell ? 'The effect' : i.unknown.label} may change, but this page cannot calculate it. ${reason(i.unknown)} Check it in Excel.`;
  if (!i.effect) return i.known && i.exact === i.gives ? 'The formula gives the same number today, but the typed one will not follow later changes.' : i.pivot ? null : 'No final result changes.';
  if (i.effect.cell === i.cell) return i.used === 'yes' ? 'This is the last amount. Other cells only compare it or divide it, or stay the same.' : i.pivot ? null : i.used === 'maybe' ? 'We found no other cell that uses it.' : 'No other cell uses it.';
  return `With the formula back, ${would(i.effect)}.${i.unknown ? ` ${i.unknown.label} may change too, but this page cannot calculate it.` : ''}`;
}
/** The pieces of "Typed here: 140,400. The formula =B5*C5*12 gives 187,200." The page colours the values, a message writes them one after the other. */
export type Piece = string | { code: string } | { typed: string } | { right: string } | { wrong: string };
export function facts(i: Item): Piece[] {
  const here: Piece[] = i.kind === 'empty' ? ['This cell is empty. '] : ['Typed here: ', { typed: i.kind === 'text' ? quote(i.typed) : i.typed }, '. '];
  const formula: Piece[] = ['The formula ', { code: `=${i.formula}` }];
  return [...here, ...formula, ...(!i.known ? [' cannot be calculated here.'] : i.shouldFail ? [' gives the error ', { wrong: i.should }, `, which ${i.kind === 'number' ? 'the typed number hides' : i.kind === 'text' ? 'the text hides' : 'nobody can see now'}.`] : [' gives ', { right: i.should }, '.'])];
}
const plainText = (p: Piece[]) => p.map(x => (typeof x === 'string' ? x : Object.values(x)[0]!)).join('');
export function before(i: Item): string | null {
  const w = i.was;
  return !w ? null : `${w.by === ME ? 'You' : w.by} kept ${w.typed || 'this'} here ${w.by === ME ? 'before' : `on ${day(w.on)}`} (${w.reason}). ${w.changed === 'number' ? 'The number has changed since.' : `The formula gave ${w.gave} then and gives something else now.`}`;
}
export const HIDDEN = { sheet: 'This cell is on a hidden sheet.', row: 'This row is hidden in the file.', column: 'This column is hidden in the file.' };

/** What nobody should expect from this page. */
export const NOT_LOOKED_FOR = 'Not looked for: a number typed inside a formula, as in =B5*1.05+2000. A number typed over a formula that stood alone is found only with an earlier version of the file.';
/** What this page could not see or check in the file. Said every time, not only when something was found. */
export function limits(r: Report): string[] {
  return [
    !r.checked && 'The file was saved without its results, so our numbers could not be compared with what Excel shows.',
    r.open.some(i => i.pivot) && 'A pivot table reads some of these cells. It keeps its old numbers, also in the corrected copy, until you refresh it in Excel (Data, Refresh All).',
    r.blind > 0 && `${count(r.blind, 'formula chooses its cells', 'formulas choose their cells')} in a way this page cannot follow, for example with OFFSET or INDIRECT. An effect that passes through ${r.blind === 1 ? 'it' : 'them'} can be missing here.`,
  ].filter((x): x is string => !!x);
}
/** The cells that say something else too, beyond the three that are written out. */
export function turnsToo(names: string[]): string | null {
  return names.length ? `${count(names.length, 'more cell says', 'more cells say')} something else then: ${list([...names.slice(0, 8), ...(names.length > 8 ? [`${n(names.length - 8)} more`] : [])])}.` : null;
}
/** What the earlier version could tell, and what not. */
export function compared(name: string, e: NonNullable<Report['earlier']>): string {
  const moved = e.moved.filter(s => !e.gone.includes(s)), is = (k: string[]) => (k.length === 1 ? 'is' : 'are'), needs = [...new Set(e.homeless.map(h => h.needs))];
  return [
    `Compared with ${name}.`,
    moved.length && `Rows, columns or formulas moved in ${list(moved)}, so nothing was compared there.`,
    e.added.length && `${list(e.added)} ${is(e.added)} not in the earlier version, so nothing was compared there.`,
    e.gone.length && `${list(e.gone)} ${is(e.gone)} only in the earlier version.`,
    !moved.length && !e.added.length && !e.gone.length && 'Every sheet could be compared.',
    e.homeless.length && `${count(e.homeless.length, 'old formula is', 'old formulas are')} not offered (${list([...e.homeless.slice(0, 5).map(h => address(h.cell)), ...(e.homeless.length > 5 ? [`${n(e.homeless.length - 5)} more`] : [])])}), because this file no longer has ${list(needs.slice(0, 3))}.`,
  ].filter(Boolean).join(' ');
}
/** Rows and columns where we could not tell. */
export const mixed = (r: Report) => r.mixed.map(m => `${m.sheet}, ${m.way} ${m.way === 'row' ? m.at : letters(m.at)}${m.name ? ` (${m.name})` : ''}: ${count(m.typed, 'typed number', 'typed numbers')} among formulas`);
const letters = (c: number): string => (c > 26 ? letters(Math.floor((c - 1) / 26)) : '') + String.fromCharCode(65 + ((c - 1) % 26));

export interface Checked { formulas: number; /** calculated here with the result the file shows */ same: number; /** with another result */ other: string[]; others: number; /** not calculated here, and the functions that are missing */ unknown: number; uses: string[] }
export function checked(c: Checked): string {
  const all = c.same === c.formulas;
  return [
    !c.same && !c.others ? `We could not calculate ${c.formulas === 1 ? 'the formula' : `any of the ${n(c.formulas)} formulas`} again.` : all ? `We calculated ${c.formulas === 1 ? 'the formula' : `all ${n(c.formulas)} formulas`} again and got the results the file shows.` : `We calculated ${n(c.same + c.others)} of ${n(c.formulas)} formulas again${c.others ? '' : ' and got the results the file shows'}.`,
    c.others && `${count(c.others, 'formula gives', 'formulas give')} something else here than the file shows: ${list([...c.other.map(address), ...(c.others > c.other.length ? [`${n(c.others - c.other.length)} more`] : [])])}.`,
    c.unknown && `${count(c.unknown, 'formula uses', 'formulas use')} ${c.uses.length ? list(c.uses) : 'something'} that this page cannot calculate.`,
  ].filter(Boolean).join(' ');
}

export const saved = (name: string, s: Omit<Saved, 'file'>) => `Saved as ${name}, with ${count(s.formulas, 'formula', 'formulas')} back. We opened the copy again and compared all ${n(s.formulas + s.results + s.removed + s.same)} cells with your file: only ${s.formulas === 1 ? 'this cell' : `these ${n(s.formulas)} cells`} and ${count(s.results, 'result', 'results')} are different.${s.removed ? ` ${count(s.removed, 'old result was', 'old results were')} left out, because this page cannot calculate ${s.removed === 1 ? 'it' : 'them'}. Excel fills ${s.removed === 1 ? 'it' : 'them'} in when it opens the file.` : ''}${s.refresh ? ' Refresh the pivot tables in it: Data, Refresh All.' : ''}`;

/** A message for the person who made the file. Nothing is sent: it is copied, and the person decides what to do with it. */
export function question(file: string, r: Report): string {
  const most = 20, some = r.open.slice(0, most), rest = r.open.length - some.length, one = r.open.length === 1;
  return [
    `Can you check ${one ? 'this cell' : `these ${n(r.open.length)} cells`} in ${file}? ${onlyNumbers(r.open) ? (one ? 'It holds a typed number where a formula was.' : 'Each one holds a typed number where a formula was.') : one ? 'It has lost its formula.' : 'Each one has lost its formula.'}`,
    '',
    ...some.map((i, k) => `${one ? '' : `${k + 1}. `}${address(i.cell)} (${i.label}): ${plainText(facts(i)).replace(/^Typed here: /, 'typed ').replace(/^This cell is empty/, 'empty now')} ${effect(i)}`),
    ...(rest ? [`And ${n(rest)} more.`] : []),
    '',
    one ? 'Is it meant to be there? If it is right, please tell me why.' : 'Are they meant to be there? If one of them is right, please tell me why.',
  ].join('\n');
}
