import type { BookSpec, SheetSpec, Spec } from './build';
import { numToCol } from '../src/refs';
import type { Value } from '../src/workbook';

/**
 * Invented spreadsheets with the things real ones have. Every case exists twice: as it should be, and with numbers
 * typed over some formulas. The right answers are calculated by LibreOffice, never by the engine under test.
 */
export interface Case {
  name: string;
  /** the workbook as it should be */
  book: () => BookSpec;
  /** numbers typed over formulas, as "Sheet!A1" */
  typed: Record<string, number>;
  /** cells this engine is known not to calculate; the saved value is used for them */
  saved?: string[];
  /** the effect cannot be proved, and the report has to say so */
  unsure?: true;
}

type Cells = Record<string, Spec>;
const row = (cells: Cells, r: number, values: Spec[], from = 1) => values.forEach((v, i) => { if (v !== null) cells[`${numToCol(from + i)}${r}`] = v; });

/** The same workbook with the typed numbers in place of the formulas. */
export function overtyped(c: Case): BookSpec {
  const b = c.book();
  for (const [k, v] of Object.entries(c.typed)) {
    const cut = k.lastIndexOf('!'), cells = b.sheets.find(s => s.name === k.slice(0, cut))!.cells, old = cells[k.slice(cut + 1)] as { f?: string; s?: any };
    if (!old?.f) throw new Error(`${k} holds no formula in ${c.name}`);
    cells[k.slice(cut + 1)] = old.s ? { v, s: old.s } : v;
  }
  return b;
}

/** Excel table with a column name that needs escaping, a totals row, and a second table with only two rows. */
function tables(): BookSpec {
  const cells: Cells = {}, net = 'Orders[[#This Row],[Qty]]*Orders[[#This Row],[Unit price]]', total = "Orders[[#This Row],[Net '#]]*(1-Orders[[#This Row],[Discount]])";
  row(cells, 3, ['Item', 'Qty', 'Unit price', 'Discount', 'Net #', 'To pay']);
  const items: [string, number, number, number][] = [['Paint', 12, 31.5, 0], ['Brush', 40, 4.25, 0.1], ['Paint', 7, 33, 0], ['Ladder', 3, 118, 0.05], ['Tape', 90, 1.8, 0], ['Brush', 25, 4.6, 0], ['Paint', 18, 29.9, 0.15]];
  items.forEach(([n, q, p, d], i) => row(cells, 4 + i, [n, q, { v: p, s: 'money' }, { v: d, s: 'percent' }, { f: net, s: 'money' }, { f: total, s: 'money' }]));
  row(cells, 11, ['Total', { f: 'SUBTOTAL(109,Orders[Qty])' }, null, null, null, { f: 'SUBTOTAL(109,Orders[To pay])', s: 'money' }]);
  const rates: Cells = {}, eur = 'Rates[[#This Row],[Amount]]*Rates[[#This Row],[Rate]]';
  row(rates, 1, ['Currency', 'Amount', 'Rate', 'In euro']);
  row(rates, 2, ['USD', 1200, 0.91, { f: eur }]); row(rates, 3, ['GBP', 800, 1.17, { f: eur }]);
  row(rates, 5, ['Both', { f: 'SUM(Rates[In euro])' }]);
  return {
    sheets: [
      { name: 'Orders', cells, table: { name: 'Orders', ref: 'A3:F11', totals: true, columns: ['Item', 'Qty', 'Unit price', 'Discount', { name: 'Net #', formula: net }, { name: 'To pay', formula: total, total: 'sum' }] } },
      { name: 'Money', cells: rates, table: { name: 'Rates', ref: 'A1:D3', columns: ['Currency', 'Amount', 'Rate', { name: 'In euro', formula: eur }] } },
      { name: 'Summary', cells: {
        A1: 'All orders', B1: { f: 'SUM(Orders[To pay])' }, A2: 'Paint only', B2: { f: 'SUMIFS(Orders[To pay],Orders[Item],"Paint")' }, A3: 'Lines', B3: { f: 'ROWS(Orders[Item])' },
        A4: 'From the totals row', B4: { f: 'Orders[[#Totals],[To pay]]' }, A5: 'With other currencies', B5: { f: 'B1+Money!B5' }, A6: 'Net and to pay', B6: { f: 'SUM(Orders[[Net \'#]:[To pay]])' },
      } },
    ],
  };
}

/** Defined names: a constant, a cell, a range, a calculation, one name with two meanings, and a name inside a name. */
function names(): BookSpec {
  const input: Cells = {}, plan: Cells = {}, prices = [120, 80, 45, 230, 15, 60];
  row(input, 1, ['Product', 'Price', 'Units']);
  prices.forEach((p, i) => row(input, i + 2, [`Product ${i + 1}`, p, 10 + i * 7]));
  row(input, 10, ['Exchange', 4.97]);
  row(plan, 1, ['Product', 'Net', 'With VAT', 'In lei', 'Share']);
  prices.forEach((_p, i) => { const r = i + 2; row(plan, r, [{ f: `Input!A${r}` }, { f: `Input!B${r}*Input!C${r}*Load` }, { f: `B${r}*(1+Vat)` }, { f: `ROUND(C${r}*Exchange,2)` }, { f: `B${r}/SUM(Net_Column)`, s: 'percent' }]); });
  row(plan, 9, ['Best price', { f: 'MAX(Price_List)' }]); row(plan, 10, ['Gross', { f: 'Gross' }]); row(plan, 11, ['Reserve', { f: 'Gross_and_Reserve-Gross' }]);
  row(input, 12, ['Load here', { f: 'Load*100' }]);
  return {
    sheets: [{ name: 'Input', cells: input }, { name: 'Plan', cells: plan }],
    names: [
      { name: 'Vat', ref: '0.19' }, { name: 'Exchange', ref: 'Input!$B$10' }, { name: 'Price_List', ref: 'Input!$B$2:$B$7' }, { name: 'Net_Column', ref: 'Plan!$B$2:$B$7' },
      { name: 'Load', ref: '1.1', sheet: 1 }, { name: 'Load', ref: '3', sheet: 0 }, { name: 'Gross', ref: 'SUM(Plan!$C$2:$C$7)' }, { name: 'Gross_and_Reserve', ref: 'Gross*(1+Vat/2)' },
    ],
  };
}

/** A report made for printing: a merged title, merged group names, and two sheet rows for every line. */
function merged(): BookSpec {
  const cells: Cells = { A1: 'Branch costs, first half', A3: 'Region', B3: 'Branch', C3: 'Costs', F3: 'Share' }, merges = ['A1:F1', 'C3:E3', 'A3:A4', 'B3:B4', 'F3:F4'];
  row(cells, 4, ['Rent', 'Pay', 'Together'], 3);
  for (let i = 0; i < 8; i++) {
    const r = 5 + 2 * i;
    if (i % 4 === 0) { cells[`A${r}`] = i ? 'South' : 'North'; merges.push(`A${r}:A${r + 7}`); }
    row(cells, r, [`Branch ${i + 1}`, 900 + 45 * i, 4100 + 310 * i, { f: `C${r}+D${r}` }, { f: `E${r}/$E$21`, s: 'percent' }], 2);
    for (const c of 'BCDEF') merges.push(`${c}${r}:${c}${r + 1}`);
  }
  row(cells, 21, ['All branches', null, { f: 'SUM(C5:C20)' }, { f: 'SUM(D5:D20)' }, { f: 'SUM(E5:E20)' }]);
  return { sheets: [{ name: 'Report', cells, merges }] };
}

/** Dates and shares: a month row made with EDATE, payment dates, growth and margins. */
function dates(): BookSpec {
  const cells: Cells = { A1: 'Month', B1: { v: 46023, s: 'month' }, A2: 'Sales', B2: 80000, A3: 'Growth', A4: 'Cost', A5: 'Margin', A6: 'Closing day', A7: 'Paid on', A9: 'Average margin', A10: 'Last payment', A11: 'Days to the last payment', A12: 'Year of the last payment' };
  const growth = [0.02, 0.03, 0.01, 0.025, 0.04, 0.015, 0.02, 0.03, 0.01, 0.02, 0.05];
  for (let m = 0; m < 12; m++) {
    const c = numToCol(m + 2), p = numToCol(m + 1);
    if (m) { cells[`${c}1`] = { f: `EDATE(${p}1,1)`, s: 'month' }; cells[`${c}2`] = { f: `${p}2*(1+${c}3)`, s: 'money' }; cells[`${c}3`] = { v: growth[m - 1]!, s: 'percent' }; }
    cells[`${c}4`] = 51000 + 900 * m; cells[`${c}5`] = { f: `(${c}2-${c}4)/${c}2`, s: 'percent' };
    cells[`${c}6`] = { f: `EOMONTH(${c}1,0)`, s: 'date' }; cells[`${c}7`] = { f: `${c}6+30`, s: 'date' };
  }
  Object.assign(cells, { B9: { f: 'AVERAGE(B5:M5)', s: 'percent' }, B10: { f: 'MAX(B7:M7)', s: 'date' }, B11: { f: 'B10-B1' }, B12: { f: 'YEAR(B10)' } } satisfies Cells);
  return { sheets: [{ name: 'Forecast', cells }] };
}

/** Errors: a typed number that hides one, a total that would show it, and errors a person typed or pasted. */
function errors(): BookSpec {
  const cells: Cells = {}, plan = [100, 120, 0, 90, 150, 80, 110, 60];
  row(cells, 1, ['Shop', 'Done', 'Plan', 'Done of plan', 'Safe', 'Code', 'Price']);
  plan.forEach((p, i) => { const r = i + 2; row(cells, r, [`Shop ${i + 1}`, 70 + 9 * i, p, { f: `B${r}/C${r}`, s: 'percent' }, { f: `IFERROR(B${r}/C${r},0)`, s: 'percent' }, 100 + i, { f: `VLOOKUP(F${r},List!$A$2:$B$8,2,FALSE)` }]); });
  row(cells, 11, ['Average', null, null, { f: 'AVERAGE(D2:D9)', s: 'percent' }, { f: 'AVERAGE(E2:E9)', s: 'percent' }, null, { f: 'SUM(G2:G9)' }]);
  row(cells, 12, ['Checked', null, null, { f: 'IF(ISERROR(D11),"look again","fine")' }]);
  const list: Cells = {};
  row(list, 1, ['Code', 'Price']);
  for (let i = 0; i < 7; i++) row(list, i + 2, [100 + i, 12 + 3 * i]); // code 107 is missing on purpose
  const pasted: Cells = {};
  row(pasted, 1, ['Row', 'A', 'B', 'Sum']);
  for (let r = 2; r <= 9; r++) row(pasted, r, [`Row ${r}`, r === 5 ? { v: { error: '#N/A' } } : r * 3, r * 2, r === 7 ? { v: { error: '#REF!' } } : { f: `B${r}+C${r}` }]);
  row(pasted, 11, ['Good rows', { f: 'SUMIF(D2:D9,">0")' }]);
  return { sheets: [{ name: 'Shops', cells }, { name: 'List', cells: list }, { name: 'Pasted', cells: pasted }] };
}

/** Things a person does not see: a hidden sheet, a sheet only a macro can show, a hidden row and a hidden column. */
function hidden(): BookSpec {
  const calc = (k: number): Cells => { const c: Cells = {}; row(c, 1, ['Line', 'Hours', 'Rate', 'Cost']); for (let r = 2; r <= 9; r++) row(c, r, [`Line ${r - 1}`, 10 * k + r, 30 + r, { f: `B${r}*C${r}` }]); row(c, 10, ['Total', { f: 'SUM(D2:D9)' }]); return c; };
  return {
    sheets: [
      { name: 'Offer', cells: { A1: 'Price of the offer', B1: { f: 'Calc!B10+Deep!B10+Seen!B10' }, A2: 'With margin', B2: { f: 'ROUND(B1*1.2,-1)' } } },
      { name: 'Calc', cells: calc(1), hidden: 'hidden' }, { name: 'Deep', cells: calc(2), hidden: 'veryHidden' }, { name: 'Seen', cells: calc(3), hiddenRows: [6], hiddenCols: [3] },
    ],
  };
}

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
/** One sheet per month with the same layout, a balance carried from sheet to sheet, and a year that adds all of them. */
function months(): BookSpec {
  const sheets = MONTHS.map((m, i): SheetSpec => {
    const c: Cells = { A1: `Cash in ${m}` };
    row(c, 2, ['What', 'Amount']); row(c, 3, ['Opening balance', i ? { f: `${MONTHS[i - 1]}!B11` } : 5000]);
    ['Sales', 'Services', 'Rent', 'Pay', 'Other'].forEach((w, j) => row(c, 4 + j, [w, j < 2 ? 2400 + 310 * j + 17 * i : -(900 + 130 * j)]));
    row(c, 9, ['Change in the month', { f: 'SUM(B4:B8)' }]); row(c, 10, ['Tax', { f: 'IF(B9>0,B9*0.16,0)' }]); row(c, 11, ['Closing balance', { f: 'B3+B9-B10' }]);
    return { name: m, cells: c };
  });
  return { sheets: [...sheets, { name: 'Year 2026', cells: { A1: 'Change in the year', B1: { f: 'SUM(Jan:Dec!B9)' }, A2: 'Tax in the year', B2: { f: 'SUM(Jan:Dec!B10)' }, A3: 'Balance at the end', B3: { f: 'Dec!B11' }, A4: 'Best month', B4: { f: 'MAX(Jan:Dec!B9)' } } }] };
}

/** One formatted cell at the far end of the sheet, whole columns, array formulas, and a filtered list. */
function shapes(): BookSpec {
  const far: Cells = { XFD1048576: { s: 'money' } };
  row(far, 1, ['Day', 'Pieces', 'Price', 'Worth']);
  for (let r = 2; r <= 13; r++) row(far, r, [`Day ${r - 1}`, 5 + r, 2.5, { f: `B${r}*C${r}` }]);
  row(far, 1, ['Total', { f: 'SUM(D:D)' }, { f: 'SUM($2:$3)' }], 7);
  const array: Cells = {};
  row(array, 1, ['Item', 'Count', 'Price', 'Worth']);
  for (let r = 2; r <= 7; r++) row(array, r, [`Item ${r - 1}`, r, 10 + r, r === 2 ? { f: 'B2:B7*C2:C7', array: 'D2:D7' } : { spill: true }]);
  row(array, 9, ['Worth', { f: 'SUM(B2:B7*C2:C7)', array: 'B9' }]); row(array, 10, ['The same', { f: 'SUMPRODUCT(B2:B7,C2:C7)' }]); row(array, 11, ['Doubled', { f: 'B9*2' }]);
  const list: Cells = {};
  row(list, 1, ['City', 'Orders', 'Each', 'Value']);
  for (let r = 2; r <= 11; r++) row(list, r, [r % 2 ? 'Cluj' : 'Iasi', r, 7, { f: `B${r}*C${r}` }]);
  row(list, 12, ['Shown', null, null, { f: 'SUBTOTAL(9,D2:D11)' }]); row(list, 13, ['All', { f: 'SUM(D2:D11)' }]); row(list, 14, ['Shown again', { f: 'SUBTOTAL(109,D2:D12)' }]);
  row(list, 15, ['No errors', { f: '_xlfn.AGGREGATE(9,6,D2:D11)' }]);
  const conditions: Cells = {};
  row(conditions, 1, ['City', 'Orders', '', 'City', 'Most orders', 'Half of all']);
  for (let r = 2; r <= 9; r++) row(conditions, r, [['Cluj', 'Iasi', 'Arad'][r % 3]!, 3 * r + (r % 4)]);
  ['Cluj', 'Iasi', 'Arad', 'cluj', 'Iasi'].forEach((n, i) => row(conditions, i + 2, [n, { f: `MAX(IF($A$2:$A$9=D${i + 2},$B$2:$B$9))`, array: `E${i + 2}` }, { f: `SUMPRODUCT(($A$2:$A$9=D${i + 2})*($B$2:$B$9>5)*$B$2:$B$9)/2` }], 4));
  row(conditions, 8, ['Sum', { f: 'SUM(E2:E6)' }, { f: 'SUM(F2:F6)' }], 4);
  return { sheets: [{ name: 'Far', cells: far }, { name: 'Array', cells: array }, { name: 'List', cells: list, filter: 'A1:D11', hiddenRows: [3, 5, 7, 9, 11] }, { name: 'Conditions', cells: conditions }] };
}

/** Typed numbers that are right: real months before a forecast, a row of inputs, a scenario, a fixed price among formulas of another kind. */
function honest(): BookSpec {
  const cells: Cells = {};
  row(cells, 1, ['', 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug']);
  row(cells, 2, ['Real, then forecast', 100, 104, 99, { f: 'D2*1.02' }, { f: 'E2*1.02' }, { f: 'F2*1.02' }, { f: 'G2*1.02' }, { f: 'H2*1.02' }]);
  row(cells, 3, ['Stock', 500, { f: 'B3-B2' }, { f: 'C3-C2' }, { f: 'D3-D2' }, { f: 'E3-E2' }, { f: 'F3-F2' }, { f: 'G3-G2' }, { f: 'H3-H2' }]);
  row(cells, 4, ['Units', 5, 6, 7, 8, 9, 10, 11, 12]);
  row(cells, 5, ['Scenario', { f: 'B4*2' }, 20, { f: 'D4*3' }, 25, { f: 'F4+1' }, 30, { f: 'H4/2' }, 31]);
  row(cells, 6, ['Total', ...Array.from({ length: 8 }, (_, i): Spec => { const c = numToCol(i + 2); return { f: `SUM(${c}2:${c}5)` }; })]);
  return { sheets: [{ name: 'Plan', cells }] };
}

/** Functions that budgets use, on the same small list, so that every answer can be compared with LibreOffice. */
export const FORMULAS = [
  'SUM(B2:B9)', 'AVERAGE(B2:B9)', 'MEDIAN(B2:B9)', 'MIN(B2:B9)', 'MAX(B2:B9,900)', 'COUNT(A1:C9)', 'COUNTA(A1:C10)', 'COUNTBLANK(A1:C10)', 'LARGE(B2:B9,2)', 'SMALL(B2:B9,3)', 'STDEV(B2:B9)', 'STDEVP(B2:B9)', 'VAR(B2:B9)', 'RANK(B4,B2:B9)', 'RANK(B4,B2:B9,1)', 'PRODUCT(C2:C5)',
  'SUMIF(A2:A9,"North",B2:B9)', 'SUMIF(B2:B9,">200")', 'SUMIFS(B2:B9,A2:A9,"N*",C2:C9,">=3")', 'COUNTIF(A2:A9,"<>North")', 'COUNTIFS(A2:A9,"South",B2:B9,"<300")', 'AVERAGEIF(A2:A9,"South",B2:B9)', 'AVERAGEIFS(B2:B9,C2:C9,">2",A2:A9,"?orth")', 'MAXIFS(B2:B9,A2:A9,"South")', 'MINIFS(B2:B9,A2:A9,"North")', 'SUMPRODUCT(B2:B9,C2:C9)', 'SUMPRODUCT((A2:A9="North")*B2:B9)',
  'VLOOKUP("West",A2:C9,2,FALSE)', 'VLOOKUP(3.5,E2:F6,2)', 'VLOOKUP(3.5,E2:F6,2,TRUE)', 'HLOOKUP("Pieces",A1:C9,4,FALSE)', 'INDEX(B2:B9,3)', 'INDEX(A2:C9,MATCH("West",A2:A9,0),3)', 'MATCH(4,E2:E6,1)', 'LOOKUP(4,E2:E6,F2:F6)', 'IFERROR(VLOOKUP("East",A2:C9,2,FALSE),-1)', 'IFNA(MATCH("East",A2:A9,0),0)', 'CHOOSE(2,B2,B3,B4)',
  'IF(B2>100,"high","low")', 'IF(AND(B2>100,C2<9),1,2)', 'IF(OR(B2>1000,NOT(C2>9)),1,2)', 'IFS(B2>1000,1,B2>100,2,TRUE,3)', 'ROUND(B2/7,2)', 'ROUNDUP(B2/7,1)', 'ROUNDDOWN(B2/7,0)', 'ROUND(12345.678,-2)', 'INT(-B2/7)', 'TRUNC(-B2/7)', 'MOD(-7,3)', 'ABS(-3.5)', 'CEILING(B2/7,5)', 'FLOOR(B2/7,5)', 'MROUND(B2,25)', 'POWER(1.05,3)', '1.05^3', '-2^2', '10%*B2', 'SQRT(B2)', 'EXP(1)', 'LN(10)', 'LOG10(1000)', 'LOG(8,2)', 'SIGN(-4)', 'QUOTIENT(17,5)',
  'PMT(0.05/12,24,-10000)', 'PMT(0,24,-10000)', 'PV(0.04,5,-1000)', 'FV(0.03/12,36,-200,-1000,1)', 'NPV(0.08,B2:B5)', 'IRR(G2:G6)',
  'DATE(2026,2,29)', 'YEAR(D2)', 'MONTH(D2)', 'DAY(D2)', 'EDATE(D2,1)', 'EOMONTH(D2,1)', 'WEEKDAY(D2,2)', 'NETWORKDAYS(D2,D2+30)', 'WORKDAY(D2,10)', 'DATEDIF(D2,D2+400,"m")', 'DAYS(D2+9,D2)', 'YEARFRAC(D2,D2+180)',
  'LEFT(A2,2)&"-"&RIGHT(A2,2)', 'MID(A2,2,3)', 'LEN(A2)', 'UPPER(A2)', 'TRIM("  a  b ")', 'CONCATENATE(A2," ",B2)', 'SUBSTITUTE(A2,"o","0")', 'FIND("r",A2)', 'TEXTJOIN(", ",TRUE,A2:A4)', 'VALUE("12.5")+1', 'EXACT("a","A")', 'REPT("ab",3)', 'PROPER("north side")',
  'B2/0', 'NA()', 'VLOOKUP("East",A2:C9,2,FALSE)', 'SUM(B2:B9)/COUNTIF(A2:A9,"East")', 'SQRT(-1)', '"a"+1', 'ISNUMBER(B2)', 'ISBLANK(A10)', 'ISERROR(1/0)', 'A10+1', 'A10&"x"', '"5"*2', 'TRUE+1', 'SUM(TRUE,2)', '(B2+B3)*-1', 'B2>B3', '"a"="A"', 'B2&""',
  'XLOOKUP("West",A2:A9,B2:B9)', 'XLOOKUP("East",A2:A9,B2:B9,0)',
  'ROUND(2.675,2)', 'ROUND(1.005,2)', 'ROUND(-2.5,0)', 'ROUNDUP(420/7,1)', 'ROUNDUP(-3.21,1)', 'ROUNDDOWN(-3.29,1)', 'ROUNDDOWN(1234,-2)', 'ROUNDUP(1234,-2)', 'TRUNC(3.999,2)', '0.1+0.2=0.3', '0.3-0.2-0.1=0', 'IF(0.1*3-0.3=0,"equal","not")', '1/3*3=1',
  'SUMIF(A2:A9,"north",B2:B9)', 'COUNTIF(A2:A9,"NORTH")', 'SUMIF(A2:A9,A4,C2:C9)', 'SUMIF(B2:B9,"<>95")', 'COUNTIF(B2:B9,B3)', 'COUNTIF(A2:A10,"")', 'COUNTIF(A1:A10,"*")', 'AVERAGEIF(B2:B9,">100")', 'SUMIFS(B2:B9,C2:C9,"<="&C5)',
  'SUMPRODUCT(--(A2:A9="North"),B2:B9)', 'SUMPRODUCT((A2:A9="North")*(C2:C9>2)*B2:B9)', 'SUMPRODUCT((A2:A9="North")+(A2:A9="West"))', 'SUMPRODUCT(B2:B9/C2:C9)', 'SUMPRODUCT(ABS(G2:G6))', 'SUMPRODUCT((MONTH(E2:E6)=1)*F2:F6)', 'SUMPRODUCT(ROUND(B2:B9/7,1))', 'SUMPRODUCT(--ISNUMBER(A1:C9))', 'SUMPRODUCT((LEFT(A2:A9,1)="N")*B2:B9)', 'SUMPRODUCT(LEN(A2:A9))', 'COUNTBLANK(A1:C40)', 'SEARCH("t?",A2)', 'SEARCH("o","foo",3)', 'LOOKUP(2,1/(A2:A9="North"),B2:B9)', 'SUMPRODUCT(MAX((A2:A9="South")*B2:B9))',
  'INDEX(A2:C9,2,2)', 'SUM(INDEX(A2:C9,0,2))', 'SUM(INDEX(B2:C9,3,0))', 'INDEX(A1:G1,3)', 'INDEX(B2:B9,99)', 'INDEX(A2:A9,MATCH(MAX(B2:B9),B2:B9,0))', 'MATCH("W*",A2:A9,0)', 'MATCH("south",A2:A9,0)', 'VLOOKUP("we*",A2:C9,2,FALSE)', 'SUM(B2:INDEX(B2:B9,3))',
  'IF(B2>100,)', 'IF(FALSE,1)', 'IF(A10="","empty","full")', 'IF(A10=0,"zero","no")', 'IF(B2>100,IF(C2=1,"a","b"),"c")', 'AND(B2:B9)', 'OR(B2:B9>500)', 'XOR(TRUE,FALSE)', 'SWITCH(C3,1,"one",2,"two","many")', 'NOT(B2=420)', 'IFERROR(1/0,"n/a")', 'IFERROR(B2,0)',
  'TEXT(B2,"#,##0.00")', 'TEXT(0.256,"0.0%")', 'TEXT(D2,"yyyy-mm-dd")', 'TEXT(D2,"mmm yyyy")', 'LEFT("abc")', 'SEARCH("R",A2)', 'REPLACE("abcdef",2,3,"x")', 'CHAR(65)', 'B2/3&" pcs"', '1/3&""', '100&"%"',
  'RATE(24,-450,10000)', 'NPER(0.01,-300,5000)', 'SLN(10000,1000,5)', 'IPMT(0.01,1,12,1000)', 'PPMT(0.01,1,12,1000)', 'CUMIPMT(0.01,12,1000,1,6,0)', 'DB(10000,1000,5,1)', 'DDB(10000,1000,5,1)', 'EFFECT(0.05,12)', 'XNPV(0.1,G2:G6,E2:E6)', 'XIRR(G2:G6,H2:H6)', 'IPMT(0.01,3,12,1000,0,1)', 'CUMPRINC(0.01,12,1000,2,5,0)', 'SUBSTITUTE("a-b-c","-","+",2)', 'VALUE("1,234.5")',
  'PERCENTILE(B2:B9,0.9)', 'QUARTILE(B2:B9,1)', 'CORREL(B2:B9,C2:C9)', 'SLOPE(B2:B9,C2:C9)', 'FORECAST(9,B2:B9,C2:C9)', 'TREND(B2:B9,C2:C9,9)', 'MODE(1,2,2,3)', 'AVERAGEA(B2:B9)', 'MAX(A10:C10)', 'SUM(A1:C9)', 'SUMSQ(1,2,3)', 'GEOMEAN(1,2,4)', 'TRIMMEAN(B2:B9,0.25)', 'COUNT("5",TRUE,"x")',
  'ROW(A5)', 'COLUMN(C1)', 'ROWS(A2:C9)', 'COLUMNS(A2:C9)', 'HOUR(0.75)', 'TIME(6,30,0)', 'WEEKNUM(D2)', 'ISOWEEKNUM(D2)', 'DATEVALUE("2026-03-01")', 'EVEN(3)', 'ODD(4)', 'FACT(5)', 'COMBIN(5,2)', 'GCD(12,18)', 'LCM(4,6)', 'PI()', 'SUM((B2,B3),C2)', 'SUM(B2:C3 C2:C9)', '+B2', '--"5"', '50%', 'B2=""', '""=""', 'A10=""', 'A10=0', '"b">"A"', '2>"1"',
];
/** This engine does not know these. It has to say so and keep the value saved in the file. The first one compares a whole range in an ordinary formula, which older Excel files mean differently. */
export const NOT_CALCULATED = ['OR(B2:B9>500)', 'SUM(B2:INDEX(B2:B9,3))'];
/** Excel documents another answer than LibreOffice gives. */
export const EXCEL: Record<string, Value> = { 'SQRT(-1)': { error: '#NUM!' } };
function functions(): BookSpec {
  const cells: Cells = {}, names = ['North', 'South', 'North', 'West', 'South', 'North', 'South', 'West'];
  row(cells, 1, ['Region', 'Value', 'Pieces', 'Day', 'From', 'Rate', 'Flow']);
  names.forEach((x, i) => row(cells, i + 2, [x, [420, 180, 260, 95, 310, 77, 505, 150][i]!, i + 1]));
  row(cells, 2, [{ v: 46037, s: 'date' }], 4);
  [0, 2, 4, 8, 16].forEach((v, i) => row(cells, i + 2, [v, 0.05 + i / 100], 5));
  [-1000, 300, 420, 380, 210].forEach((v, i) => row(cells, i + 2, [v], 7));
  [46000, 46090, 46181, 46273, 46365].forEach((v, i) => row(cells, i + 2, [{ v, s: 'date' }], 8));
  const out: Cells = {};
  FORMULAS.forEach((f, i) => { const at = f.replace(/(?<![\w.$"])([A-H]\d+)(?::([A-H]\d+))?(?![\w("])/g, (_m, a: string, b?: string) => `Data!${a}${b ? `:${b}` : ''}`); row(out, i + 1, [f, { f: at.replace(/\b(XLOOKUP|TEXTJOIN|IFS|MAXIFS|MINIFS|IFNA|DAYS|XOR|SWITCH|ISOWEEKNUM)\(/g, '_xlfn.$1(') }]); });
  return { sheets: [{ name: 'Data', cells }, { name: 'Answers', cells: out }] };
}

export const CASES: Case[] = [
  { name: 'tables', book: tables, typed: { 'Orders!E6': 200, 'Orders!F9': 100, 'Money!D3': 900 } },
  { name: 'names', book: names, typed: { 'Plan!B4': 700, 'Plan!D6': 1000 } },
  { name: 'merged', book: merged, typed: { 'Report!E11': 3000 } },
  { name: 'dates', book: dates, typed: { 'Forecast!H5': 0.61, 'Forecast!J7': 46400 } },
  { name: 'errors', book: errors, typed: { 'Shops!D4': 0.88, 'Shops!G9': 25 } },
  { name: 'hidden', book: hidden, typed: { 'Calc!D5': 90, 'Deep!D7': 1500, 'Seen!D6': 100 } },
  { name: 'months', book: months, typed: { 'Aug!B9': 2500, 'May!B10': 0 } },
  { name: 'shapes', book: shapes, typed: { 'Far!D8': 99, 'List!D6': 1, 'Conditions!E4': 5, 'Conditions!F5': 5 } },
  { name: 'honest', book: honest, typed: {} },
  { name: 'functions', book: functions, typed: {}, saved: NOT_CALCULATED.map(f => `Answers!B${FORMULAS.indexOf(f) + 1}`) },
];
