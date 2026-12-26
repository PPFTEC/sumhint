import * as XLSX from 'xlsx';

/** The invented budget for the demo: one number typed over a formula hides 42,300 of cost; one typed number is right on purpose. */
export function story(o: { typed?: boolean; insertedRow?: boolean; rent?: number } = {}): Uint8Array {
  const n = (v: number) => ({ t: 'n' as const, v }), t = (v: string) => ({ t: 's' as const, v }), f = (x: string, v: number) => ({ t: 'n' as const, f: x, v });
  const people: [string, number, number][] = [['Design', 3, 4200], ['Engineering', 9, 5100], ['Support', 6, 3400], ['Sales', 4, 3900], ['Finance', 2, 4300], ['Operations', 5, 3600]];
  const at = (i: number) => i + 2 + (o.insertedRow && i >= 2 ? 1 : 0), cost = people.map(([, k, pay]) => k * pay * 12);
  const typedAt = 3, value = (i: number) => (o.typed && i === typedAt ? cost[i]! - 42300 : cost[i]!), sum = people.reduce((a, _p, i) => a + value(i), 0), last = at(5), T = last + 1;
  const costs: XLSX.WorkSheet = { '!ref': `A1:D${T}`, A1: t('Team'), B1: t('People'), C1: t('Monthly pay'), D1: t('Year cost') };
  people.forEach(([name, k, pay], i) => { const R = at(i); costs[`A${R}`] = t(name); costs[`B${R}`] = n(k); costs[`C${R}`] = n(pay); costs[`D${R}`] = o.typed && i === typedAt ? n(value(i)) : f(`B${R}*C${R}*12`, cost[i]!); });
  costs[`A${T}`] = t('All teams'); costs[`D${T}`] = f(`SUM(D2:D${last})`, sum);
  const rent = [4000, 4000, 4000, o.rent ?? 5200, 4000, 4000], other: XLSX.WorkSheet = { '!ref': 'A1:C8', A1: t('Month'), B1: t('Rent'), C1: t('Base rent'), C2: n(4000) };
  rent.forEach((v, i) => { other[`A${i + 2}`] = t(`Month ${i + 1}`); other[`B${i + 2}`] = i === 3 ? n(v) : f('$C$2', v); });
  const rents = rent.reduce((a, b) => a + b, 0); other.A8 = t('Half year'); other.B8 = f('SUM(B2:B7)', rents);
  const board: XLSX.WorkSheet = { '!ref': 'A1:B1', A1: t('Budget to approve'), B1: f(`Costs!D${T}+Rent!B8`, sum + rents) };
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, costs, 'Costs'); XLSX.utils.book_append_sheet(wb, other, 'Rent'); XLSX.utils.book_append_sheet(wb, board, 'Board');
  return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }));
}
