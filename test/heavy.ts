import { build, type BookSpec, type SheetSpec, type Spec } from './build';

/** Invented workbooks close to what companies have, with every saved result right for the numbers shown. n sets the size. */
type Results = Map<string, number | string | boolean | { error: string } | null>;
export interface Heavy { data: Uint8Array; typed: string[] }
class Book {
  sheets: SheetSpec[] = []; results: Results = new Map(); typed: string[] = [];
  sheet(name: string) { const s: SheetSpec = { name, cells: {} }; this.sheets.push(s); return {
    put: (at: string, v: Spec) => { s.cells[at] = v; },
    f: (at: string, f: string, v: number | string) => { s.cells[at] = { f }; this.results.set(`${name}!${at}`, v); return v as number; },
    typed: (at: string, v: number) => { s.cells[at] = v; this.typed.push(`${name}!${at}`); return v; },
  }; }
  done(): Heavy { const spec: BookSpec = { sheets: this.sheets }; return { data: build(spec, this.results), typed: this.typed }; }
}
const code = (i: number) => `P${String(i).padStart(5, '0')}`;

export const HEAVY: Record<string, { size: number; make(n: number): Heavy }> = {
  /** n formulas in 20 sheets, three typed numbers */
  sheets20: { size: 100_000, make(n) {
    const b = new Book(), rows = Math.round(n / 20 / 5), board = b.sheet('Board'); board.put('A1', 'Name'); board.put('B1', 'Net'); let all = 0;
    for (let s = 1; s <= 20; s++) {
      const w = b.sheet(`Dept ${s}`); ['Item', 'Count', 'Price', 'Gross', 'Discount', 'Net', 'VAT', 'Total'].forEach((t, i) => w.put(`${'ABCDEFGH'[i]}1`, t + (i ? ` ${s}` : ''))); let sum = 0;
      for (let r = 2; r <= rows + 1; r++) {
        w.put(`A${r}`, `Item ${r} of ${s}`); const q = 1 + (r * s) % 17, p = 10 + (r * 7) % 90; w.put(`B${r}`, q); w.put(`C${r}`, p);
        const g = r === rows / 2 && s % 7 === 0 ? w.typed(`D${r}`, q * p + 1000) : w.f(`D${r}`, `B${r}*C${r}`, q * p), d = w.f(`E${r}`, `IF(D${r}>500,D${r}*0.05,0)`, g > 500 ? g * 0.05 : 0), e = w.f(`F${r}`, `D${r}-E${r}`, g - d), v = w.f(`G${r}`, `F${r}*0.19`, e * 0.19); w.f(`H${r}`, `F${r}+G${r}`, e + v); sum += e + v;
      }
      w.put(`A${rows + 3}`, 'Total'); w.f(`H${rows + 3}`, `SUM(H2:H${rows + 1})`, sum); board.put(`A${s + 1}`, `Dept ${s}`); all += board.f(`B${s + 1}`, `'Dept ${s}'!H${rows + 3}`, sum);
    }
    board.put('A23', 'Budget to approve'); board.f('B23', 'SUM(B2:B21)', all); return b.done();
  } },
  lookup: { size: 5000, make: n => lookup(n, (r, m) => `VLOOKUP(B${r},Prices!$A$2:$C$${m},3,FALSE)`) },
  indexmatch: { size: 5000, make: n => lookup(n, (r, m) => `INDEX(Prices!$C$2:$C$${m},MATCH(B${r},Prices!$A$2:$A$${m},0))`) },
  lookupcol: { size: 5000, make: n => lookup(n, r => `VLOOKUP(B${r},Prices!A:C,3,FALSE)`) },
  /** 500 SUMIFS over n rows */
  sumifs: { size: 10_000, make: n => conditional(n, 500, (r, m) => `SUMIFS(Data!$E$2:$E$${m},Data!$A$2:$A$${m},$A${r},Data!$B$2:$B$${m},$B${r})`) },
  sumifscol: { size: 10_000, make: n => conditional(n, 500, r => `SUMIFS(Data!E:E,Data!A:A,$A${r},Data!B:B,$B${r})`) },
  /** running totals */
  running: { size: 9000, make(n) {
    const b = new Book(), w = b.sheet('Cash'), top = b.sheet('Board'); ['Day', 'In', 'Out', 'Net', 'Balance'].forEach((t, i) => w.put(`${'ABCDE'[i]}1`, t)); let sum = 0;
    for (let r = 2; r <= n + 1; r++) { w.put(`A${r}`, `Day ${r}`); const x = 100 + r % 50, y = 80 + r % 31; w.put(`B${r}`, x); w.put(`C${r}`, y); sum += r === 10 ? w.typed(`D${r}`, 500) : w.f(`D${r}`, `B${r}-C${r}`, x - y); w.f(`E${r}`, `SUM(D$2:D${r})`, sum); }
    top.put('A1', 'Balance at the end'); top.f('B1', `Cash!E${n + 1}`, sum); return b.done();
  } },
  /** n monthly sheets with one layout */
  months: { size: 60, make(n) {
    const b = new Book(); let open = 1000;
    for (let m = 1; m <= n; m++) {
      const w = b.sheet(`M${m}x`); w.put('A1', 'Item'); w.put('B1', 'Plan'); w.put('C1', 'Real'); w.put('D1', 'Left'); let sum = 0;
      for (let r = 2; r <= 101; r++) { w.put(`A${r}`, `Item ${r}`); w.put(`B${r}`, r * 10); w.put(`C${r}`, r * 9 + m); sum += m === 5 && r === 50 ? w.typed(`D${r}`, 999) : w.f(`D${r}`, `B${r}-C${r}`, r - m); }
      w.put('A103', 'Sum'); w.f('D103', 'SUM(D2:D101)', sum); w.put('A104', 'Opening'); m === 1 ? w.put('D104', open) : w.f('D104', `M${m - 1}x!D105`, open); w.put('A105', 'Closing'); open = w.f('D105', 'D104+D103', open + sum);
    }
    return b.done();
  } },
  /** 300 columns, n rows */
  wide: { size: 200, make(n) {
    const b = new Book(), w = b.sheet('Plan'), A = (c: number): string => (c > 26 ? A(Math.floor((c - 1) / 26)) : '') + String.fromCharCode(65 + ((c - 1) % 26)); w.put('A1', 'Line'); w.put('B1', 'Start');
    const end: number[] = []; for (let c = 3; c <= 300; c++) w.put(`${A(c)}1`, `Week ${c}`);
    for (let r = 2; r <= n + 1; r++) { w.put(`A${r}`, `Line ${r}`); w.put(`B${r}`, r); let v = r; for (let c = 3; c <= 300; c++) v = r === 5 && c === 9 ? w.typed(`${A(c)}${r}`, v + 40) : w.f(`${A(c)}${r}`, `${A(c - 1)}${r}+1`, v + 1); end.push(v); }
    w.put(`A${n + 3}`, 'Total'); w.f(`${A(300)}${n + 3}`, `SUM(${A(300)}2:${A(300)}${n + 1})`, end.reduce((a, x) => a + x, 0)); return b.done();
  } },
  /** a list of n rows and six columns without formulas */
  list: { size: 50_000, make(n) {
    const b = new Book(), w = b.sheet('List'); ['Id', 'Name', 'Town', 'Amount', 'Tax', 'Day'].forEach((t, i) => w.put(`${'ABCDEF'[i]}1`, t));
    for (let r = 2; r <= n + 1; r++) { w.put(`A${r}`, code(r)); w.put(`B${r}`, `Name ${r % 900}`); w.put(`C${r}`, `Town ${r % 40}`); w.put(`D${r}`, r % 1000); w.put(`E${r}`, (r % 1000) * 0.19); w.put(`F${r}`, 45000 + (r % 700)); } return b.done();
  } },
  /** a running balance of n rows with one typed number at the start */
  chain: { size: 20_000, make: n => chain(n, r => r === 12) },
  /** the same, with the balance also shown in another currency beside it, which nothing else reads */
  ledger: { size: 20_000, make: n => chain(n, r => r === 12, true) },
  ledger400: { size: 20_000, make: n => chain(n, r => r % Math.round(n / 400) === 12 % Math.round(n / 400), true) },
  chain20: { size: 20_000, make: n => chain(n, r => r % Math.round(n / 20) === 12) },
  /** n typed numbers, each in its own row of a big list with one total */
  typed: { size: 2000, make(n) {
    const b = new Book(), w = b.sheet('Costs'), top = b.sheet('Board'); ['Item', 'Count', 'Price', 'Cost'].forEach((t, i) => w.put(`${'ABCD'[i]}1`, t)); let sum = 0;
    for (let r = 2; r <= n * 5 + 1; r++) { w.put(`A${r}`, `Item ${r}`); w.put(`B${r}`, r % 9 + 1); w.put(`C${r}`, r % 50 + 1); const v = (r % 9 + 1) * (r % 50 + 1); sum += r % 5 === 4 ? w.typed(`D${r}`, v + 1) : w.f(`D${r}`, `B${r}*C${r}`, v); }
    w.put(`A${n * 5 + 2}`, 'Total'); w.f(`D${n * 5 + 2}`, `SUM(D2:D${n * 5 + 1})`, sum); top.put('A1', 'Budget'); top.f('B1', `Costs!D${n * 5 + 2}`, sum); return b.done();
  } },
};
function chain(n: number, typed: (r: number) => boolean, euro = false): Heavy {
  const b = new Book(), w = b.sheet('Cash'), top = b.sheet('Board'); ['Day', 'In', 'Out', 'Balance', ...(euro ? ['In euro'] : [])].forEach((t, i) => w.put(`${'ABCDE'[i]}1`, t)); w.put('A2', 'Start'); w.put('D2', 1000); let v = 1000;
  for (let r = 3; r <= n + 2; r++) { w.put(`A${r}`, `Day ${r}`); const x = 100 + r % 50, y = 80 + r % 31; w.put(`B${r}`, x); w.put(`C${r}`, y); v = typed(r) ? w.typed(`D${r}`, v + 500) : w.f(`D${r}`, `D${r - 1}+B${r}-C${r}`, v + x - y); if (euro) w.f(`E${r}`, `D${r}/5`, v / 5); }
  top.put('A1', 'Balance at the end'); top.f('B1', `Cash!D${n + 2}`, v); return b.done();
}
/** n orders look their price up in a list of n products; one price in the list is typed over its formula */
function lookup(n: number, f: (r: number, m: number) => string): Heavy {
  const b = new Book(), o = b.sheet('Orders'), p = b.sheet('Prices'), top = b.sheet('Board'); ['Order', 'Product', 'Count', 'Price', 'Amount'].forEach((t, i) => o.put(`${'ABCDE'[i]}1`, t)); ['Code', 'Cost', 'Sell'].forEach((t, i) => p.put(`${'ABC'[i]}1`, t));
  const price: number[] = [];
  for (let r = 2; r <= n + 1; r++) { p.put(`A${r}`, code(r)); p.put(`B${r}`, 10 + r % 80); price[r] = r === 40 ? p.typed(`C${r}`, 999) : p.f(`C${r}`, `B${r}*1.25`, (10 + r % 80) * 1.25); }
  let sum = 0;
  for (let r = 2; r <= n + 1; r++) { const k = 2 + (r * 7919) % n; o.put(`A${r}`, `Order ${r}`); o.put(`B${r}`, code(k)); o.put(`C${r}`, r % 12 + 1); o.f(`D${r}`, f(r, n + 1), price[k]!); sum += o.f(`E${r}`, `C${r}*D${r}`, (r % 12 + 1) * price[k]!); }
  top.put('A1', 'Sales'); top.f('B1', `SUM(Orders!E2:E${n + 1})`, sum); return b.done();
}
function conditional(n: number, k: number, f: (r: number, m: number) => string): Heavy {
  const b = new Book(), d = b.sheet('Data'), w = b.sheet('Sums'), top = b.sheet('Board'); ['Account', 'Month', 'Count', 'Price', 'Amount'].forEach((t, i) => d.put(`${'ABCDE'[i]}1`, t)); const sums = new Map<string, number>();
  for (let r = 2; r <= n + 1; r++) { const a = `Account ${r % 50}`, m = (r * 7) % 10 + 1, q = r % 9 + 1, p = r % 40 + 1; d.put(`A${r}`, a); d.put(`B${r}`, m); d.put(`C${r}`, q); d.put(`D${r}`, p); const v = r === 77 ? d.typed(`E${r}`, 5000) : d.f(`E${r}`, `C${r}*D${r}`, q * p); sums.set(`${a}/${m}`, (sums.get(`${a}/${m}`) ?? 0) + v); }
  w.put('A1', 'Account'); w.put('B1', 'Month'); w.put('C1', 'Sum'); let all = 0;
  for (let i = 0; i < k; i++) { const r = i + 2, a = `Account ${i % 50}`, m = Math.floor(i / 50) + 1; w.put(`A${r}`, a); w.put(`B${r}`, m); all += w.f(`C${r}`, f(r, n + 1), sums.get(`${a}/${m}`) ?? 0); }
  top.put('A1', 'Spent'); top.f('B1', `SUM(Sums!C2:C${k + 1})`, all); return b.done();
}
