import type { BookSpec, Spec } from './build';

/**
 * The invented budget on the page. Three numbers stand where a formula was, with three different answers:
 * Sales costs too little (somebody typed last week's number, and since then there is one person more), the rent of July is 0 on purpose,
 * and the 36 people of the helpdesk are right today but will not follow when somebody is hired.
 */
export const TYPED = { 'People!D5': 140400, 'Office!B8': 0, 'Software!C5': 36 };
export function example(o: { typed?: boolean; lastWeek?: boolean } = {}): BookSpec {
  const t = (k: keyof typeof TYPED, f: string): Spec => (o.typed ? { v: TYPED[k], s: 'whole' } : { f, s: 'whole' });
  const head = (...words: string[]) => Object.fromEntries(words.map((w, i) => [`${'ABCD'[i]}1`, { v: w, s: 'head' as const }])), line = (f: string): Spec => ({ f, s: 'whole' }), sum = (f: string): Spec => ({ f, s: 'sum' });

  const people: Record<string, Spec> = { ...head('Team', 'People', 'Monthly pay', 'Year cost'), A9: { v: 'All teams', s: 'head' }, B9: sum('SUM(B2:B8)'), D9: sum('SUM(D2:D8)') };
  ([['Design', 3, 4200], ['Engineering', 9, 5100], ['Support', 6, 3400], ['Sales', o.lastWeek ? 3 : 4, 3900], ['Finance', 2, 4300], ['Operations', 5, 3600], ['Warehouse', 7, 2900]] as const)
    .forEach(([name, n, pay], i) => { const r = i + 2; Object.assign(people, { [`A${r}`]: name, [`B${r}`]: n, [`C${r}`]: { v: pay, s: 'whole' }, [`D${r}`]: r === 5 ? t('People!D5', 'B5*C5*12') : line(`B${r}*C${r}*12`) }); });

  const office: Record<string, Spec> = { ...head('Month', 'Rent'), D1: { v: 'Monthly rent', s: 'head' }, D2: { v: 4000, s: 'whole' }, A14: { v: 'Whole year', s: 'head' }, B14: sum('SUM(B2:B13)') };
  ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
    .forEach((m, i) => { office[`A${i + 2}`] = m; office[`B${i + 2}`] = i === 6 && (o.typed || o.lastWeek) ? { v: 0, s: 'whole' } : line('$D$2'); });

  const software: Record<string, Spec> = { ...head('Tool', 'Price per person', 'People', 'Year cost'), A7: { v: 'All tools', s: 'head' }, D7: sum('SUM(D2:D6)') };
  ([['Mail and files', 11], ['Chat', 7], ['Accounting', 4], ['Helpdesk', 9], ['Security', 5]] as const)
    .forEach(([name, price], i) => { const r = i + 2; Object.assign(software, { [`A${r}`]: name, [`B${r}`]: price, [`C${r}`]: r === 5 ? t('Software!C5', 'People!$B$9') : line('People!$B$9'), [`D${r}`]: line(`B${r}*C${r}*12`) }); });

  const board: Record<string, Spec> = {
    A1: 'Teams', B1: line('People!D9'), A2: 'Office', B2: line('Office!B14'), A3: 'Software', B3: line('Software!D7'), A4: { v: 'Budget to approve', s: 'head' }, B4: sum('SUM(B1:B3)'),
    A6: 'Limit for 2027', B6: { v: 1740000, s: 'whole' }, A7: 'Decision', B7: { f: 'IF(B4<=B6,"Within the limit","Over the limit")', s: 'head' },
  };
  return { sheets: [
    { name: 'Board', cells: board, widths: [22, 18] }, { name: 'People', cells: people, widths: [16, 10, 14, 12] },
    { name: 'Office', cells: office, widths: [14, 10, 4, 14], ...(o.typed || o.lastWeek ? { comments: { B8: 'July is rent-free, see the contract.' } } : {}) },
    { name: 'Software', cells: software, widths: [16, 17, 10, 12] },
  ] };
}
/** The files the page offers: the budget as it arrives, and the version from the week before. */
export const FILES = { 'example-budget.xlsx': { typed: true }, 'example-budget-last-week.xlsx': { lastWeek: true } } as const;
