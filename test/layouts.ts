import type { BookSpec, Spec } from './build';
import { numToCol } from '../src/refs';

/**
 * Invented sheets, laid out the way small companies build them. In every book each typed number is a real input,
 * so nothing may be reported. Tests plant numbers over the formulas themselves.
 */
export interface Layout { name: string; book: () => BookSpec; /** cells typed on purpose among matching formulas: only a person can tell them from a mistake */ onPurpose?: string[] }
type Cells = Record<string, Spec>;
const M = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'], L = numToCol;
const row = (c: Cells, r: number, v: (Spec | undefined)[], from = 1) => v.forEach((x, i) => { if (x !== null && x !== undefined) c[`${L(from + i)}${r}`] = x; });
const f = (x: string): Spec => ({ f: x });
const n = (a: number, b = 0) => 100 + ((a * 7919 + b * 104729) % 900); // repeatable invented numbers
const one = (name: string, cells: Cells): BookSpec => ({ sheets: [{ name, cells }] });
const times = <T>(k: number, fn: (i: number) => T) => Array.from({ length: k }, (_, i) => fn(i));

/** Jan Feb Mar Q1 ... Dec Q4 Year */
const QUARTERS = [...times(16, i => (i % 4 === 3 ? `Q${(i + 1) / 4}` : M[i - Math.floor(i / 4)]!)), 'Year'];
function quarterRow(c: Cells, r: number, name: string, month: (col: string, m: number) => Spec) {
  row(c, r, [name, ...QUARTERS.map((q, i): Spec => { const at = L(i + 2); return q === 'Year' ? f(`E${r}+I${r}+M${r}+Q${r}`) : q[0] === 'Q' ? f(`SUM(${L(i - 1)}${r}:${L(i + 1)}${r})`) : month(at, i); })]);
}
function incomeQuarters() {
  const c: Cells = {}, d: Cells = {};
  row(d, 1, ['Units', 'Price', ...QUARTERS.slice(0, 16)]);
  for (let r = 4; r <= 6; r++) { row(d, r, [`Product ${r - 3}`]); QUARTERS.slice(0, 16).forEach((q, i) => { if (q[0] !== 'Q') d[`${L(i + 2)}${r}`] = n(r, i); }); d[`T${r}`] = 12 + r; }
  row(c, 3, ['', ...QUARTERS]);
  for (let r = 4; r <= 6; r++) quarterRow(c, r, `Product ${r - 3}`, at => f(`Units!${at}${r}*Units!$T${r}`));
  row(c, 7, ['Sales', ...QUARTERS.map((_, i) => f(`SUM(${L(i + 2)}4:${L(i + 2)}6)`))]);
  quarterRow(c, 9, 'Materials', at => f(`${at}7*0.38`)); quarterRow(c, 10, 'Pay', (_a, m) => n(10, m)); quarterRow(c, 11, 'Rent', () => 450);
  row(c, 12, ['Costs', ...QUARTERS.map((_, i) => f(`SUM(${L(i + 2)}9:${L(i + 2)}11)`))]);
  row(c, 14, ['Result', ...QUARTERS.map((_, i) => f(`${L(i + 2)}7-${L(i + 2)}12`))]);
  return { sheets: [{ name: 'Income', cells: c }, { name: 'Units', cells: d }] };
}
function incomeSubtotals() {
  const c: Cells = {}; let r = 4; const subs: number[] = [];
  row(c, 3, ['Costs', 'Per month', ...M, 'Year']);
  for (const [g, k] of [['People', 4], ['Office', 3], ['Marketing', 5]] as const) {
    const a = r;
    for (let i = 0; i < k; i++, r++) row(c, r, [`${g} ${i + 1}`, null, ...M.map((_m, m): Spec => (i % 2 ? n(r, m) : f(`ROUND(Rates!$B$${r}*Rates!${L(m + 3)}$2,0)`))), f(`SUM(C${r}:N${r})`)]);
    row(c, r, [`${g} together`, null, ...times(13, m => f(`SUM(${L(m + 3)}${a}:${L(m + 3)}${r - 1})`))]); subs.push(r++);
  }
  row(c, r, ['All costs', null, ...times(13, m => f(subs.map(s => `${L(m + 3)}${s}`).join('+')))]);
  const d: Cells = {}; row(d, 1, ['Line', 'Rate', ...M]); row(d, 2, ['Days', null, ...M.map((_m, m) => 20 + (m % 4))]); for (let i = 4; i < 20; i++) row(d, i, [`Line ${i}`, 30 + i]);
  return { sheets: [{ name: 'Costs', cells: c }, { name: 'Rates', cells: d }] };
}
/** Teams with two or three lines each, one empty row between the teams, the same formula in all of them. */
function shortGroups() {
  const c: Cells = {}; let r = 3; const subs: number[] = [];
  row(c, 1, ['Line', 'People', 'Per month', 'Year cost']);
  for (const [g, k] of [['Sales', 3], ['Service', 2], ['Office', 3], ['Warehouse', 2], ['IT', 3]] as const) {
    row(c, r++, [g]); const a = r;
    for (let i = 0; i < k; i++, r++) row(c, r, [`${g} ${i + 1}`, 1 + (i * r) % 5, 900 + n(r), f(`B${r}*C${r}*12`)]);
    row(c, r, [`${g} together`, null, null, f(`SUM(D${a}:D${r - 1})`)]); subs.push(r); r += 2;
  }
  row(c, r, ['All teams', null, null, f(subs.map(s => `D${s}`).join('+'))]);
  return one('Teams', c);
}
function payroll() {
  const c: Cells = {}; row(c, 1, ['Name', 'Gross', 'Pension', 'Health', 'Tax base', 'Tax', 'Net', 'Employer', 'Cost']);
  for (let r = 2; r <= 13; r++) row(c, r, [`Person ${r - 1}`, 4000 + n(r), f(`ROUND(B${r}*0.25,0)`), f(`ROUND(B${r}*0.1,0)`), f(`B${r}-C${r}-D${r}`), f(`ROUND(E${r}*0.1,0)`), f(`E${r}-F${r}`), f(`ROUND(B${r}*0.0225,0)`), f(`B${r}+H${r}`)]);
  row(c, 14, ['Together', ...times(8, i => f(`SUM(${L(i + 2)}2:${L(i + 2)}13)`))]);
  return one('Payroll', c);
}
/** Opening balance, receipts, payments, closing balance. The first months are real, the rest is a forecast. */
const cash = (real: number, forecast: (r: number, at: string, before: string) => string) => () => {
  const c: Cells = {}, d: Cells = {};
  row(c, 2, ['', ...M]); row(c, 3, ['Opening balance', 15000, ...times(11, m => f(`${L(m + 2)}11`))]);
  ['Customers', 'Other income', 'Suppliers', 'Pay', 'Rent', 'Taxes'].forEach((w, i) => row(c, 4 + i, [w, ...M.map((_m, m): Spec => (m < real ? (i < 2 ? 1 : -1) * n(i, m) : f(forecast(4 + i, L(m + 2), L(m + 1)))))]));
  row(c, 10, ['Change', ...M.map((_m, m) => f(`SUM(${L(m + 2)}4:${L(m + 2)}9)`))]); row(c, 11, ['Closing balance', ...M.map((_m, m) => f(`${L(m + 2)}3+${L(m + 2)}10`))]);
  row(d, 2, ['Activity', ...M.map((_m, m) => 80 + m)]); for (let i = 0; i < 6; i++) d[`P${4 + i}`] = 1 + i / 10;
  return { sheets: [{ name: 'Cash', cells: c }, { name: 'Drivers', cells: d }] };
};
function loan() {
  const c: Cells = {}; row(c, 1, ['Loan', 60000]); row(c, 2, ['Rate', 0.07]); row(c, 3, ['Months', 24]); row(c, 5, ['Month', 'Opening', 'Payment', 'Interest', 'Principal', 'Closing']);
  for (let r = 6; r <= 29; r++) row(c, r, [r === 6 ? 1 : f(`A${r - 1}+1`), r === 6 ? 60000 : f(`F${r - 1}`), f('-PMT($B$2/12,$B$3,$B$1)'), f(`B${r}*$B$2/12`), f(`C${r}-D${r}`), f(`B${r}-E${r}`)]);
  row(c, 30, ['Together', null, f('SUM(C6:C29)'), f('SUM(D6:D29)'), f('SUM(E6:E29)')]);
  return one('Loan', c);
}
/** Stock cards below each other, each with its own opening stock and no in or out on that line. */
function stockCards() {
  const c: Cells = {}; let r = 2; row(c, 1, ['Product', 'What', 'In', 'Out', 'Stock']);
  for (let p = 1; p <= 4; p++) { row(c, r++, [`Product ${p}`, 'Opening', null, null, 200 * p]); for (let i = 0; i < 6; i++, r++) row(c, r, [`Product ${p}`, `Week ${i + 1}`, n(r) % 60, n(r, 1) % 50, f(`E${r - 1}+C${r}-D${r}`)]); }
  return one('Stock', c);
}
/** Yearly plan per product, below each other: every product starts with its own number and grows. */
function productPlans() {
  const c: Cells = { G1: 'Growth', H1: 0.04 }; let r = 2; row(c, 1, ['Product', 'Year', 'Sales']);
  for (let p = 1; p <= 4; p++) for (let y = 0; y < 5; y++, r++) row(c, r, [`Product ${p}`, `Year ${y + 1}`, y ? f(`C${r - 1}*(1+$H$1)`) : 1000 * p + n(p)]);
  return one('Plans', c);
}
function priceList() {
  const c: Cells = { H1: 'Discount', I1: 0.1 }; row(c, 1, ['Product', 'Cost', 'Margin', 'List price', 'Discount', 'Price']);
  for (let r = 2; r <= 16; r++) row(c, r, [`Item ${r}`, n(r), 0.2 + (r % 4) / 20, f(`ROUND(B${r}/(1-C${r}),2)`), r === 6 || r === 11 ? 0.25 : f('$I$1'), f(`ROUND(D${r}*(1-E${r}),2)`)]);
  return one('Prices', c);
}
function projectPlan() {
  const c: Cells = {}; row(c, 1, ['Task', 'Days', 'Start', 'End', 'Rate', 'Cost']);
  for (let r = 2; r <= 17; r++) row(c, r, [`Task ${r - 1}`, 2 + (r % 6), r === 2 ? { v: 46030, s: 'date' } : { f: `D${r - 1}+1`, s: 'date' }, { f: `C${r}+B${r}-1`, s: 'date' }, 300 + 10 * r, f(`B${r}*E${r}`)]);
  row(c, 18, ['Project', f('SUM(B2:B17)'), { f: 'MIN(C2:C17)', s: 'date' }, { f: 'MAX(D2:D17)', s: 'date' }, null, f('SUM(F2:F17)')]);
  return one('Project', c);
}
function stockList() {
  const c: Cells = {}; row(c, 3, ['Code', 'Item', 'In stock', 'Minimum', 'Unit cost', 'Worth', 'To order', 'Order cost']);
  for (let r = 4; r <= 23; r++) row(c, r, [1000 + r, `Item ${r}`, n(r) % 90, 40, 5 + (r % 9), f(`C${r}*E${r}`), f(`MAX(0,D${r}-C${r})`), f(`G${r}*E${r}`)]);
  row(c, 25, ['Together', null, f('SUM(C4:C23)'), null, null, f('SUM(F4:F23)'), f('SUM(G4:G23)'), f('SUM(H4:H23)')]);
  return one('Stock list', c);
}
/** Hours from the clock; on a day off there is no clock, only the 8 hours that are paid. */
function timesheet() {
  const c: Cells = {}; row(c, 1, ['Day', 'From', 'To', 'Break', 'Hours', 'Note']);
  for (let r = 2; r <= 23; r++) row(c, r, r === 9 || r === 10 || r === 17 ? [`Day ${r - 1}`, null, null, null, 8, r === 17 ? 'Holiday' : 'Sick'] : [`Day ${r - 1}`, 8 + (r % 3) / 2, 16.5 + (r % 4) / 2, 0.5, f(`C${r}-B${r}-D${r}`)]);
  row(c, 24, ['Together', null, null, null, f('SUM(E2:E23)')]);
  return one('Hours', c);
}
/** The VAT rate comes from a cell; books have their own rate. */
function invoices() {
  const c: Cells = { I1: 'VAT', J1: 0.21 }; row(c, 1, ['No', 'Customer', 'Net', 'Rate', 'VAT', 'Gross']);
  for (let r = 2; r <= 21; r++) row(c, r, [500 + r, `Customer ${r}`, n(r), r % 7 === 5 ? 0.11 : f('$J$1'), f(`ROUND(C${r}*D${r},2)`), f(`C${r}+E${r}`)]);
  row(c, 22, ['Together', null, f('SUM(C2:C21)'), null, f('SUM(E2:E21)'), f('SUM(F2:F21)')]);
  return one('Invoices', c);
}
function sideBySide() {
  const c: Cells = {}; row(c, 1, ['Cars', null, null, null, 'Phones']); row(c, 2, ['Car', 'Km', 'Per km', 'Cost', 'Person', 'Lines', 'Price', 'Year']);
  for (let r = 3; r <= 12; r++) row(c, r, [`Car ${r}`, n(r), 0.4, f(`B${r}*C${r}`), `Person ${r}`, 1 + (r % 3), 12 + r, f(`F${r}*G${r}*12`)]);
  row(c, 13, ['Together', f('SUM(B3:B12)'), null, f('SUM(D3:D12)'), 'Together', f('SUM(F3:F12)'), null, f('SUM(H3:H12)')]);
  return one('Cars and phones', c);
}
function priceQuantityValue() {
  const c: Cells = {}; row(c, 1, ['', ...M, 'Year']); const values: number[] = [];
  for (let p = 0; p < 4; p++) { const r = 2 + 3 * p; row(c, r, [`Product ${p + 1}, pieces`, ...M.map((_m, m) => n(p, m)), f(`SUM(B${r}:M${r})`)]); row(c, r + 1, [`Product ${p + 1}, price`, ...M.map((_m, m) => 20 + p + (m > 5 ? 1 : 0))]); row(c, r + 2, [`Product ${p + 1}, sales`, ...M.map((_m, m) => f(`${L(m + 2)}${r}*${L(m + 2)}${r + 1}`)), f(`SUM(B${r + 2}:M${r + 2})`)]); values.push(r + 2); }
  row(c, 14, ['All sales', ...times(13, m => f(values.map(v => `${L(m + 2)}${v}`).join('+')))]);
  return one('Sales', c);
}
/** One amount column: pay, then the tax on it, for every person. */
function everySecondRow() {
  const c: Cells = {}; row(c, 1, ['Line', 'Hours', 'Rate', 'Amount']);
  for (let p = 0; p < 7; p++) { const r = 2 + 2 * p; row(c, r, [`Person ${p + 1}, pay`, 120 + p, 30 + p, f(`B${r}*C${r}`)]); row(c, r + 1, [`Person ${p + 1}, tax`, null, null, f(`ROUND(D${r}*0.23,0)`)]); }
  row(c, 16, ['Together', null, null, f('SUM(D2:D15)')]);
  return one('Pay and tax', c);
}
function yearToDate() {
  const c: Cells = {}; row(c, 1, ['', ...times(24, i => (i % 2 ? `${M[(i - 1) / 2]} to date` : M[i / 2]!))]);
  for (let r = 2; r <= 9; r++) row(c, r, [`Line ${r - 1}`, ...times(24, (i): Spec => (i % 2 === 0 ? n(r, i) : i === 1 ? f(`B${r}`) : f(`${L(i)}${r}+${L(i + 1)}${r}`)))]);
  row(c, 10, ['Together', ...times(24, i => f(`SUM(${L(i + 2)}2:${L(i + 2)}9)`))]);
  return one('To date', c);
}
function triples() {
  const c: Cells = {}; row(c, 2, ['', ...times(12, i => ['Budget', 'Actual', 'Difference'][i % 3]!)]);
  for (let r = 3; r <= 9; r++) row(c, r, [`Line ${r - 2}`, ...times(12, (i): Spec => (i % 3 === 2 ? f(`${L(i + 1)}${r}-${L(i)}${r}`) : n(r, i)))]);
  row(c, 10, ['Together', ...times(12, i => f(`SUM(${L(i + 2)}3:${L(i + 2)}9)`))]);
  return one('Budget and actual', c);
}
/** One sheet per department and one that adds them up. */
function departments() {
  const names = ['Sales', 'Service', 'Office', 'Store', 'Garage'];
  const sheets = names.map((name, k) => { const c: Cells = {}; row(c, 1, ['Costs', 'Q1', 'Q2', 'Q3', 'Q4', 'Year']);
    ['Pay', 'Travel', 'Phone', 'Training'].forEach((w, i) => row(c, 2 + i, [w, ...times(4, q => n(k * 4 + i, q)), f(`SUM(B${2 + i}:E${2 + i})`)]));
    row(c, 6, ['Social costs', ...times(4, q => f(`${L(q + 2)}2*0.0225`)), f('SUM(B6:E6)')]); row(c, 7, ['Together', ...times(5, q => f(`SUM(${L(q + 2)}2:${L(q + 2)}6)`))]); return { name, cells: c }; });
  const all: Cells = {}; row(all, 1, ['Department', 'Q1', 'Q2', 'Q3', 'Q4', 'Year']); names.forEach((x, i) => row(all, 2 + i, [x, ...times(5, q => f(`${x}!${L(q + 2)}7`))])); row(all, 7, ['Company', ...times(5, q => f(`SUM(${L(q + 2)}2:${L(q + 2)}6)`))]);
  return { sheets: [...sheets, { name: 'All', cells: all }] };
}
function percentRows() {
  const c: Cells = {}; row(c, 1, ['', ...M]); row(c, 2, ['Sales', ...M.map((_m, m) => 5000 + n(1, m))]);
  ['Materials', 'Pay', 'Rent', 'Other'].forEach((w, i) => { const r = 3 + 2 * i; row(c, r, [w, ...M.map((_m, m) => n(r, m))]); row(c, r + 1, ['% of sales', ...M.map((_m, m): Spec => ({ f: `${L(m + 2)}${r}/${L(m + 2)}$2`, s: 'percent' }))]); });
  row(c, 11, ['Result', ...M.map((_m, m) => { const a = L(m + 2); return f(`${a}2-${a}3-${a}5-${a}7-${a}9`); })]); row(c, 12, ['% of sales', ...M.map((_m, m): Spec => ({ f: `${L(m + 2)}11/${L(m + 2)}$2`, s: 'percent' }))]);
  return one('Margins', c);
}
function consolidation() {
  const shops = ['Cluj', 'Iasi', 'Arad'], lines = ['Sales', 'Materials', 'Pay', 'Rent', 'Energy'];
  const sheets = shops.map((name, k) => { const c: Cells = {}; row(c, 1, [name, ...M]); lines.forEach((w, i) => row(c, 2 + i, [w, ...M.map((_m, m) => n(k * 5 + i, m))])); return { name, cells: c }; });
  const all: Cells = {}; row(all, 1, ['Group', ...M, 'Year']); lines.forEach((w, i) => row(all, 2 + i, [w, ...M.map((_m, m) => f(shops.map(s => `${s}!${L(m + 2)}${2 + i}`).join('+'))), f(`SUM(B${2 + i}:M${2 + i})`)]));
  row(all, 7, ['Between shops', ...M.map((_m, m) => (m % 3 === 0 ? -50 : 0)), f('SUM(B7:M7)')]); row(all, 8, ['Result', ...times(13, m => f(`${L(m + 2)}2-SUM(${L(m + 2)}3:${L(m + 2)}7)`))]);
  return { sheets: [...sheets, { name: 'Group', cells: all }] };
}
function exception() {
  const c: Cells = {}; row(c, 1, ['Customer', 'Pieces', 'Price', 'Amount', 'Note']);
  for (let r = 2; r <= 15; r++) row(c, r, [`Customer ${r}`, n(r), 9, r === 8 ? 2500 : f(`B${r}*C${r}`), r === 8 ? 'Fixed price, see contract' : null]);
  row(c, 16, ['Together', null, null, f('SUM(D2:D15)')]);
  return one('Orders', c);
}
function scenarios() {
  const c: Cells = {}; row(c, 1, ['', 'Low', 'Expected', 'High']); row(c, 2, ['Factor', 0.8, 1, 1.25]); row(c, 4, ['Line', 'Low', 'Expected', 'High', 'Base']);
  for (let r = 5; r <= 10; r++) row(c, r, [`Line ${r}`, ...times(3, i => f(`$E${r}*${L(i + 2)}$2`)), n(r)]);
  row(c, 11, ['Together', ...times(4, i => f(`SUM(${L(i + 2)}5:${L(i + 2)}10)`))]);
  return one('Scenarios', c);
}
/** An index that starts again from 100 in a later year. */
function newBase() {
  const c: Cells = {}; row(c, 1, ['', ...times(12, i => `Y${2015 + i}`)]); row(c, 2, ['Change', null, ...times(11, i => 0.01 + i / 500)]);
  row(c, 3, ['Index', ...times(12, (i): Spec => (i === 0 || i === 7 ? 100 : f(`${L(i + 1)}3*(1+${L(i + 2)}2)`)))]);
  return one('Index', c);
}
/** The price stands right before the months that use it. */
function priceBeforeMonths() {
  const c: Cells = {}, d: Cells = {}; row(c, 1, ['Product', 'Price', ...M, 'Year']); row(d, 1, ['Product', 'Unit', ...M]);
  for (let r = 2; r <= 9; r++) { row(c, r, [`Product ${r - 1}`, 10 + r, ...M.map((_m, m) => f(`$B${r}*Pieces!${L(m + 3)}${r}`)), f(`SUM(C${r}:N${r})`)]); row(d, r, [`Product ${r - 1}`, 'pcs', ...M.map((_m, m) => n(r, m))]); }
  row(c, 10, ['Together', null, ...times(13, m => f(`SUM(${L(m + 3)}2:${L(m + 3)}9)`))]);
  return { sheets: [{ name: 'Sales', cells: c }, { name: 'Pieces', cells: d }] };
}
/** A year amount, spread over the months. */
function yearOverMonths() {
  const c: Cells = {}; row(c, 1, ['Cost', 'Year', ...M]);
  for (let r = 2; r <= 9; r++) row(c, r, [`Cost ${r - 1}`, 12 * n(r), ...M.map(() => f(`$B${r}/12`))]);
  row(c, 10, ['Together', ...times(13, m => f(`SUM(${L(m + 2)}2:${L(m + 2)}9)`))]);
  return one('Spread', c);
}
/** Account numbers down, month numbers across, amounts looked up in the ledger. */
function accountsByMonth() {
  const c: Cells = {}, d: Cells = {}; row(d, 1, ['Account', 'Month', 'Amount']); for (let r = 2; r <= 60; r++) row(d, r, [6000 + 10 * (r % 8), 1 + (r % 12), n(r)]);
  row(c, 3, ['Account', ...times(12, m => m + 1), 'Year']);
  for (let r = 4; r <= 11; r++) row(c, r, [6000 + 10 * (r - 4), ...times(12, m => f(`SUMIFS(Ledger!$C$2:$C$60,Ledger!$A$2:$A$60,$A${r},Ledger!$B$2:$B$60,${L(m + 2)}$3)`)), f(`SUM(B${r}:M${r})`)]);
  row(c, 12, ['Together', ...times(13, m => f(`SUM(${L(m + 2)}4:${L(m + 2)}11)`))]);
  return { sheets: [{ name: 'By month', cells: c }, { name: 'Ledger', cells: d }] };
}
/** Years typed as numbers, right above the calculated lines. */
function yearHeads() {
  const c: Cells = {}, d: Cells = {}; row(c, 2, ['Plan', ...times(5, y => 2026 + y)]); row(d, 2, ['Now', ...times(5, y => 2026 + y)]);
  for (let r = 3; r <= 8; r++) { row(c, r, [`Line ${r - 2}`, ...times(5, y => f(`Now!${L(y + 2)}${r}*1.05`))]); row(d, r, [`Line ${r - 2}`, ...times(5, y => n(r, y))]); }
  row(c, 9, ['Together', ...times(5, y => f(`SUM(${L(y + 2)}3:${L(y + 2)}8)`))]);
  return { sheets: [{ name: 'Plan', cells: c }, { name: 'Now', cells: d }] };
}
/** Most costs are per month times 12; a few are known only for the year. The reserve at the end is one amount. */
function costList() {
  const c: Cells = {}; row(c, 1, ['Cost', 'Per month', 'Year']);
  for (let r = 2; r <= 15; r++) row(c, r, r === 7 || r === 12 ? [`Insurance ${r}`, null, 4800] : [`Cost ${r}`, n(r), f(`B${r}*12`)]);
  row(c, 16, ['Reserve', null, 5000]); row(c, 18, ['Together', null, f('SUM(C2:C16)')]);
  return one('Costs', c);
}
/** Plan and actual side by side in the third quarter: its actual is not known yet. */
function planActual() {
  const c: Cells = {}, d: Cells = {}; row(c, 1, ['', 'Q1 plan', 'Q1 actual', 'Q2 plan', 'Q2 actual', 'Q3 plan', 'Q3 actual']); row(d, 1, ['', 'Q1', 'x', 'Q2', 'x', 'Q3']);
  for (let r = 2; r <= 8; r++) { row(c, r, [`Line ${r - 1}`, ...times(5, (i): Spec => (i % 2 ? n(r, i) : f(`Before!${L(i + 2)}${r}*1.05`)))]); row(d, r, [`Line ${r - 1}`, n(r), null, n(r, 2), null, n(r, 4)]); }
  row(c, 9, ['Together', ...times(6, i => f(`SUM(${L(i + 2)}2:${L(i + 2)}8)`))]);
  return { sheets: [{ name: 'Plan and actual', cells: c }, { name: 'Before', cells: d }] };
}

/** Every line grows from month to month, but rent and insurance are fixed amounts, typed for each month. */
function fixedLines() {
  const c: Cells = {}; row(c, 1, ['', ...M, 'Year']);
  ['Materials', 'Pay', 'Rent', 'Energy', 'Transport', 'Insurance', 'Marketing', 'Phone', 'Other'].forEach((w, i) => { const r = 2 + i; row(c, r, [w, ...M.map((_m, m): Spec => (m === 0 || w === 'Rent' || w === 'Insurance' ? (w === 'Rent' && m > 5 ? 480 : n(r)) : f(`ROUND(${L(m + 1)}${r}*1.02,0)`))), f(`SUM(B${r}:M${r})`)]); });
  row(c, 11, ['Together', ...times(13, m => f(`SUM(${L(m + 2)}2:${L(m + 2)}10)`))]);
  return one('Costs', c);
}
/** Last year stands right after the months, and one amount without details stands right above the total. */
function edges() {
  const c: Cells = {}, d: Cells = {}; row(c, 1, ['', ...M.slice(0, 6), 'Last year']); row(d, 1, ['Hours', ...M.slice(0, 6), 'Rate']);
  for (let r = 2; r <= 8; r++) { row(c, r, [`Line ${r - 1}`, ...times(6, m => f(`Hours!${L(m + 2)}${r}*Hours!$H${r}`)), 6 * n(r)]); row(d, r, [`Line ${r - 1}`, ...times(6, m => 10 + n(r, m) % 40), 30 + r]); }
  row(c, 9, ['Reserve', ...times(6, () => 1000), 5200]); row(c, 10, ['Together', ...times(7, m => f(`SUM(${L(m + 2)}2:${L(m + 2)}9)`))]);
  return { sheets: [{ name: 'Half year', cells: c }, { name: 'Hours', cells: d }] };
}
/** Subscriptions by group, an empty row between groups; in each group one line is a yearly fee without a monthly price. */
function yearlyFees() {
  const c: Cells = {}; let r = 2; row(c, 1, ['What', 'Licences', 'Per month', 'Year']); const a = r;
  for (const g of ['Office', 'Design', 'Security', 'Books']) { row(c, r++, [g]); for (let i = 0; i < 3; i++, r++) row(c, r, [`${g} tool ${i + 1}`, 2 + i, 9 + r, f(`B${r}*C${r}*12`)]); row(c, r, [`${g}, yearly fee`, null, null, 300 + r]); r += 2; }
  row(c, r, ['Together', null, null, f(`SUM(D${a}:D${r - 1})`)]);
  return one('Subscriptions', c);
}

const drivers = (r: number, at: string) => `Drivers!${at}$2*Drivers!$P${r}`;
export const LAYOUTS: Layout[] = [
  { name: 'income statement, quarters between months', book: incomeQuarters }, { name: 'income statement, subtotal rows', book: incomeSubtotals },
  { name: 'short groups', book: shortGroups }, { name: 'payroll', book: payroll },
  { name: 'cash plan, 3 real months', book: cash(3, (r, _a, before) => `${before}${r}*1.02`) }, { name: 'cash plan, 1 real month', book: cash(1, drivers) },
  { name: 'loan schedule', book: loan }, { name: 'stock cards below each other', book: stockCards }, { name: 'yearly plans below each other', book: productPlans },
  { name: 'price list, discount exceptions', book: priceList, onPurpose: ['Prices!E6', 'Prices!E11'] }, { name: 'project plan', book: projectPlan }, { name: 'stock list', book: stockList },
  { name: 'timesheet with days off', book: timesheet }, { name: 'invoices, other VAT rate', book: invoices, onPurpose: ['Invoices!D5', 'Invoices!D12', 'Invoices!D19'] }, { name: 'two tables side by side', book: sideBySide },
  { name: 'pieces, price, sales rows', book: priceQuantityValue }, { name: 'every second row another formula', book: everySecondRow }, { name: 'month and year to date', book: yearToDate },
  { name: 'budget, actual, difference', book: triples }, { name: 'a sheet per department', book: departments }, { name: 'percent rows', book: percentRows }, { name: 'consolidation', book: consolidation },
  { name: 'one fixed price on purpose', book: exception, onPurpose: ['Orders!D8'] }, { name: 'scenarios', book: scenarios }, { name: 'index with a new base year', book: newBase, onPurpose: ['Index!I3'] },
  { name: 'price before the months', book: priceBeforeMonths }, { name: 'year amount over months', book: yearOverMonths }, { name: 'accounts by month', book: accountsByMonth },
  { name: 'years as heads', book: yearHeads }, { name: 'costs known only per year', book: costList }, { name: 'plan and actual, last one open', book: planActual },
  { name: 'fixed lines among growing lines', book: fixedLines }, { name: 'last year and reserve at the edge', book: edges }, { name: 'yearly fees in groups', book: yearlyFees },
];

/** Written after the rules were settled, to see whether they hold on sheets they were not made for. */
function headcount() {
  const c: Cells = {}; row(c, 1, ['', ...M, 'Year']); const costs: number[] = [];
  ['Kitchen', 'Bar', 'Service', 'Cleaning'].forEach((w, i) => { const r = 2 + 4 * i; costs.push(r + 2); row(c, r, [`${w}, people`, ...M.map((_m, m) => 2 + ((i + m) % 4))]); row(c, r + 1, [`${w}, pay each`, ...M.map((_m, m) => 900 + 30 * i + (m > 6 ? 40 : 0))]); row(c, r + 2, [`${w}, cost`, ...M.map((_m, m) => f(`${L(m + 2)}${r}*${L(m + 2)}${r + 1}*1.0225`)), f(`SUM(B${r + 2}:M${r + 2})`)]); });
  row(c, 18, ['All pay', ...times(13, m => f(costs.map(x => `${L(m + 2)}${x}`).join('+')))]);
  return one('People', c);
}
function assets() {
  const c: Cells = {}; row(c, 1, ['Asset', 'Bought', 'Cost', 'Years', 'Per year', 2026, 2027, 2028, 2029, 'Left']);
  for (let r = 2; r <= 12; r++) row(c, r, [`Asset ${r}`, 2020 + (r % 6), 10 * n(r), 3 + (r % 5), f(`C${r}/D${r}`), ...times(4, y => f(`IF(${L(6 + y)}$1<$B${r}+$D${r},$E${r},0)`)), r === 5 ? 0 : f(`C${r}-SUM(F${r}:I${r})`)]);
  row(c, 13, ['Land', 2019, 25000, null, 0, 0, 0, 0, 0, 25000]); row(c, 14, ['Together', null, ...times(8, i => (i === 1 ? null : f(`SUM(${L(i + 3)}2:${L(i + 3)}13)`)))]);
  return one('Assets', c);
}
function balance() {
  const c: Cells = {}; row(c, 1, ['', 2023, 2024, 2025, 2026, 2027]); let r = 2; const t: number[] = [];
  for (const g of ['Cash and bank', 'Stock', 'Machines']) { const a = r; for (let i = 0; i < 3; i++, r++) row(c, r, [`${g} ${i + 1}`, n(r), n(r, 1), n(r, 2), f(`ROUND(D${r}*1.03,0)`), f(`ROUND(E${r}*1.03,0)`)]); row(c, r, [`${g} together`, ...times(5, y => f(`SUM(${L(y + 2)}${a}:${L(y + 2)}${r - 1})`))]); t.push(r); r += 2; }
  row(c, r, ['All', ...times(5, y => f(t.map(x => `${L(y + 2)}${x}`).join('+')))]); row(c, r + 1, ['Change', null, ...times(4, y => f(`${L(y + 3)}${r}-${L(y + 2)}${r}`))]);
  return one('Balance', c);
}
function commissions() {
  const c: Cells = {}; let r = 2; row(c, 1, ['Seller', 'Sales', 'Target', 'Reached', 'Rate', 'Commission', 'Bonus', 'To pay']); const t: number[] = [];
  for (const g of ['North', 'South', 'West']) { row(c, r++, [g]); const a = r; for (let i = 0; i < 4; i++, r++) row(c, r, [`${g} ${i + 1}`, 20 * n(r), 9000 + 500 * i, f(`B${r}/C${r}`), f(`IF(D${r}>=1,0.05,0.03)`), f(`ROUND(B${r}*E${r},0)`), i === 2 ? 250 : 0, f(`F${r}+G${r}`)]); row(c, r, [`${g} together`, ...times(7, i => (i === 3 ? null : i === 2 ? f(`B${r}/C${r}`) : f(`SUM(${L(i + 2)}${a}:${L(i + 2)}${r - 1})`)))]); t.push(r); r += 2; }
  row(c, r, ['All sellers', ...times(7, i => (i === 3 ? null : i === 2 ? f(`B${r}/C${r}`) : f(t.map(x => `${L(i + 2)}${x}`).join('+'))))]);
  return one('Commission', c);
}
function project12() {
  const c: Cells = {}; row(c, 1, ['Phase', 'Budget', 'Done', 'Spent', 'Expected', 'Left', 'Over']);
  for (let r = 2; r <= 9; r++) row(c, r, r === 6 ? ['Permits', 1800, null, 1750, 1750, null, null] : [`Phase ${r - 1}`, 10 * n(r), 0.2 + (r % 5) / 10, 4 * n(r), f(`D${r}/C${r}`), f(`B${r}-D${r}`), f(`E${r}-B${r}`)]);
  row(c, 10, ['Unforeseen', 2000, null, null, 2000]); row(c, 11, ['Project', f('SUM(B2:B10)'), null, f('SUM(D2:D10)'), f('SUM(E2:E10)'), f('B11-D11'), f('E11-B11')]);
  return one('Phases', c);
}
export const LATER: Layout[] = [{ name: 'people, pay, cost by month', book: headcount }, { name: 'assets, one written off', book: assets, onPurpose: ['Assets!J5'] }, { name: 'balance sheet, 3 real years', book: balance }, { name: 'commissions by region', book: commissions }, { name: 'phases with a fixed price', book: project12, onPurpose: ['Phases!F6', 'Phases!G6'] }];
