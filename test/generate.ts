import * as XLSX from 'xlsx';
import { numToCol } from '../src/refs';

/** Small repeatable random generator, so every failure can be replayed from its seed. */
export const rng = (seed: number) => () => { seed |= 0; seed = (seed + 0x6d2b79f5) | 0; let t = Math.imul(seed ^ (seed >>> 15), 1 | seed); t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t; return ((t ^ (t >>> 14)) >>> 0) / 4294967296; };

export interface Sample { data: Uint8Array; planted: string[]; truth: number; shown: number }

/**
 * A company budget with known answers. The expected numbers come from plain arithmetic here, not from the engine under test.
 * Traps on purpose: typed inputs, an opening balance, and months of real figures before a forecast.
 */
export function budget(seed: number, plant: number): Sample {
  const r = rng(seed), lines = 5 + Math.floor(r() * 12), months = 6 + Math.floor(r() * 7), actual = 2 + Math.floor(r() * 2);
  const price = Array.from({ length: lines }, () => Math.round(500 + r() * 9000) / 100);
  const units = Array.from({ length: lines }, () => Array.from({ length: months }, () => Math.round(20 + r() * 400)));
  const growth = Math.round(r() * 80) / 1000, opening = Math.round(1000 + r() * 20000);
  const cells = new Map<string, number>();
  const slots: [number, number][] = [];
  for (let i = 0; i < lines; i++) for (let m = 0; m < months; m++) if (i > 0 && i < lines - 1 && m > 0 && m < months - 1) slots.push([i, m]);
  while (cells.size < Math.min(plant, slots.length)) {
    const [i, m] = slots[Math.floor(r() * slots.length)]!;
    if ([...cells.keys()].some(k => { const [a, b] = k.split(',').map(Number); return a === i || b === m; })) { if (r() < 0.02) break; continue; }
    cells.set(`${i},${m}`, Math.round(price[i]! * units[i]![m]! * (0.3 + r() * 1.5)));
  }
  const solve = (over: Map<string, number>) => {
    const sale = units.map((u, i) => u.map((n, m) => over.get(`${i},${m}`) ?? n * price[i]!));
    const month = Array.from({ length: months }, (_, m) => sale.reduce((t, s) => t + s[m]!, 0));
    const cash: number[] = []; month.forEach((v, m) => cash.push((m ? cash[m - 1]! : opening) + v * 0.4));
    const plan: number[] = []; for (let m = 0; m < months; m++) plan.push(m < actual ? 1000 + 37 * m : plan[m - 1]! * (1 + growth));
    return { sale, month, cash, plan, total: month.reduce((a, b) => a + b, 0) * 0.4 + opening + plan.reduce((a, b) => a + b, 0) };
  };
  const s = solve(cells), good = solve(new Map());
  const f = (formula: string, v: number) => ({ t: 'n' as const, f: formula, v }), n = (v: number) => ({ t: 'n' as const, v }), t = (v: string) => ({ t: 's' as const, v });
  const col = (m: number) => numToCol(m + 3);
  const inp: XLSX.WorkSheet = { '!ref': `A1:${col(months)}${lines + 1}` }, sal: XLSX.WorkSheet = { '!ref': `A1:${col(months)}${lines + 8}` };
  for (let i = 0; i < lines; i++) {
    const R = i + 2;
    inp[`A${R}`] = t(`Product ${i + 1}`); inp[`B${R}`] = n(price[i]!); sal[`A${R}`] = t(`Product ${i + 1}`);
    for (let m = 0; m < months; m++) {
      inp[`${col(m)}${R}`] = n(units[i]![m]!);
      sal[`${col(m)}${R}`] = cells.has(`${i},${m}`) ? n(cells.get(`${i},${m}`)!) : f(`Inputs!$B${R}*Inputs!${col(m)}${R}`, s.sale[i]![m]!);
    }
  }
  const T = lines + 3, C = lines + 5, P = lines + 7;
  sal[`A${T}`] = t('Total'); sal[`A${C}`] = t('Cash'); sal[`B${C}`] = n(opening); sal[`A${P}`] = t('Services plan'); sal[`A${P + 1}`] = t('Growth'); sal[`B${P + 1}`] = n(growth);
  for (let m = 0; m < months; m++) {
    sal[`${col(m)}${T}`] = f(`SUM(${col(m)}2:${col(m)}${lines + 1})`, s.month[m]!);
    sal[`${col(m)}${C}`] = f(`${numToCol(m + 2)}${C}+${col(m)}${T}*0.4`, s.cash[m]!);
    sal[`${col(m)}${P}`] = m < actual ? n(s.plan[m]!) : f(`${numToCol(m + 2)}${P}*(1+$B$${P + 1})`, s.plan[m]!);
  }
  const end = col(months - 1), sum: XLSX.WorkSheet = { '!ref': 'A1:B1', A1: t('Year result'), B1: f(`Sales!${end}${C}+SUM(Sales!C${P}:${end}${P})`, s.total) };
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, inp, 'Inputs'); XLSX.utils.book_append_sheet(wb, sal, 'Sales'); XLSX.utils.book_append_sheet(wb, sum, 'Summary');
  return { data: new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' })), planted: [...cells.keys()].map(k => { const [i, m] = k.split(',').map(Number); return `Sales!${col(m!)}${i! + 2}`; }).sort(), truth: good.total, shown: s.total };
}
