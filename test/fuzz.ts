import type { BookSpec, SheetSpec, Spec } from './build';
import { numToCol } from '../src/refs';

/**
 * Invented budgets of many shapes. The same seed always gives the same workbook.
 * Every formula column is one TEMPLATE copied down, so a number typed into it is an "overtyped" cell with a known formula.
 */
export interface Fuzzed { seed: number; right: BookSpec; shown: BookSpec; plant: { cell: string; typed: number; formula: string; template: string }; /** "Sheet!A1" -> template it was made from */ from: Map<string, string> }

export function random(seed: number) {
  let s = (seed + 1) * 0x9e3779b1 >>> 0;
  const next = () => { s = (s + 0x6d2b79f5) >>> 0; let t = Math.imul(s ^ (s >>> 15), 1 | s); t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t; return ((t ^ (t >>> 14)) >>> 0) / 4294967296; };
  const int = (a: number, b: number) => a + Math.floor(next() * (b - a + 1));
  return { next, int, pick: <T>(l: readonly T[]) => l[int(0, l.length - 1)]!, chance: (p: number) => next() < p };
}

/**
 * Input columns: A account code, B region, C start date, D end date, E quantity, F price, G rate, H mixed (number, text, blank, TRUE), I status.
 * `#` is the row, `^` the row above, `~` the first data row, `$$` the last one, `{p}` an earlier numeric column, `{R}` the rates sheet, `{D}` this sheet.
 */
export const NUMERIC: string[] = [
  'E#*F#', 'E#*F#*(1+G#)', 'E#*F#*(1-10%)', 'ROUND(E#*F#,2)', 'ROUND(F#*G#,1)', 'ROUNDUP(E#*F#*G#,0)', 'ROUNDDOWN(F#*G#,2)', 'ROUND(E#*F#,-2)', 'ROUNDUP(E#*F#,-3)', 'ROUND(E#*F#,12)', 'ROUND(F#,-20)', 'TRUNC(F#*1.19,1)', 'INT(E#*F#/7)',
  'E#/SUM(E$~:E$$$)', '{p}#/SUM({p}$~:{p}$$$)', 'SUM(E$~:E#)', 'SUM({p}$~:{p}#)', 'AVERAGE(E$~:E#)', 'E#-F#', '-E#^2', '-E#*-2', '2^3^2+E#', 'E#%*F#', 'E#*F#-{p}#',
  'IF(E#>50,E#*F#,E#*F#*0.9)', 'IF(B#="North",{p}#*2,IF(B#="South",{p}#,0))', 'IF(AND(E#>10,F#<100),1,0)*E#', 'IF(OR(B#="north",G#>0.1),E#,F#)', 'IF(H#="",0,1)', 'IF(H#>10,1,2)', 'IF(NOT(I#="Open"),E#,0)', 'IF(E#,F#,-F#)', 'IF(H#,E#,F#)',
  'IFERROR(E#/H#,0)', 'IFERROR(F#/0,E#)', 'IFERROR(VLOOKUP(A#,{R}!$A$2:$C$7,2,FALSE),0)', 'IFERROR(H#*2,-1)', 'IFNA(MATCH(B#,{R}!$E$2:$E$5,0),99)', 'IF(ISNUMBER(H#),H#,0)', 'IF(ISBLANK(H#),1,0)', 'IF(ISTEXT(H#),1,0)', 'IF(ISERROR(E#/H#),0,E#/H#)', 'N(H#)+E#', 'IFS(E#>100,3,E#>50,2,TRUE,1)', 'SWITCH(B#,"North",1,"South",2,9)', 'CHOOSE(MONTH(C#),1,2,3,4,5,6,7,8,9,10,11,12)*E#',
  'SUMIFS(E$~:E$$$,B$~:B$$$,B#)', 'SUMIFS(E$~:E$$$,B$~:B$$$,B#,F$~:F$$$,">50")', 'SUMIFS(E$~:E$$$,C$~:C$$$,">="&C#)', 'SUMIFS(E$~:E$$$,C$~:C$$$,">="&DATE(2026,3,1),C$~:C$$$,"<"&DATE(2026,7,1))', 'SUMIF(A$~:A$$$,A#,E$~:E$$$)', 'SUMIF(A:A,A#,E:E)', 'SUMIF(H$~:H$$$,H#,E$~:E$$$)', 'SUMIF(H$~:H$$$,"<>",E$~:E$$$)', 'SUMIF(H$~:H$$$,"",E$~:E$$$)', 'SUMIF(B$~:B$$$,"<>North",E$~:E$$$)', 'SUMIF(B$~:B$$$,"N*",E$~:E$$$)', 'SUMIF(E$~:E$$$,">"&E#)',
  'COUNTIF(B$~:B$$$,B#)', 'COUNTIF(A$~:A$$$,A#)', 'COUNTIF(H$~:H$$$,">0")', 'COUNTIF(H$~:H$$$,H#)', 'COUNTIF(A$~:A$$$,4010)', 'COUNTIF(A$~:A$$$,"4*")', 'COUNTIFS(B$~:B$$$,B#,I$~:I$$$,"<>Closed")', 'COUNTIF(H$~:H$$$,TRUE)', 'COUNTIF(G$~:G$$$,"<=10%")', 'AVERAGEIF(B$~:B$$$,B#,E$~:E$$$)', 'AVERAGEIFS(E$~:E$$$,B$~:B$$$,B#)', 'MAXIFS(E$~:E$$$,B$~:B$$$,B#)', 'MINIFS(E$~:E$$$,B$~:B$$$,"West")',
  'VLOOKUP(E#,{R}!$G$2:$H$6,2)', 'VLOOKUP(E#,{R}!$G$2:$H$6,2,TRUE)*F#', 'VLOOKUP(B#,{R}!$E$2:$F$5,2,FALSE)', 'INDEX({R}!$F$2:$F$5,MATCH(B#,{R}!$E$2:$E$5,0))*E#', 'INDEX({R}!$A$2:$C$7,MATCH(A#,{R}!$A$2:$A$7,0),3)', 'XLOOKUP(B#,{R}!$E$2:$E$5,{R}!$F$2:$F$5,0)', 'XLOOKUP(E#,{R}!$G$2:$G$6,{R}!$H$2:$H$6,0,-1)', 'LOOKUP(E#,{R}!$G$2:$G$6,{R}!$H$2:$H$6)', 'LOOKUP(E#,{R}!$G$2:$H$6)', 'HLOOKUP("Rate",{R}!$E$1:$F$5,3,FALSE)*E#', 'SUMPRODUCT((B$~:B$$$=B#)*E$~:E$$$)', 'SUMPRODUCT(E$~:E#,F$~:F#)', 'SUMPRODUCT(--(MONTH(C$~:C$$$)=MONTH(C#)),E$~:E$$$)', 'MATCH(E#,{R}!$G$2:$G$6)',
  'EDATE(C#,1)', 'EDATE(C#,E#)', 'EDATE(D#,-1)', 'EOMONTH(C#,0)', 'EOMONTH(C#,-1)+1', 'EOMONTH(D#,3)', 'YEARFRAC(C#,D#)', 'YEARFRAC(C#,D#,1)', 'YEARFRAC(C#,D#,3)*F#', 'NETWORKDAYS(C#,D#)', 'NETWORKDAYS(C#,D#,{R}!$J$2:$J$5)', 'WORKDAY(C#,E#)', 'WORKDAY(D#,-10)', 'DATEDIF(C#,D#,"m")', 'DATEDIF(C#,D#,"ym")', 'DATEDIF(C#,D#,"y")', 'DATEDIF(C#,D#,"d")', 'D#-C#', 'DAYS(D#,C#)', 'DAYS360(C#,D#)', 'YEAR(C#)*100+MONTH(C#)', 'DAY(EOMONTH(C#,0))*F#', 'WEEKDAY(C#)', 'WEEKDAY(C#,2)', 'WEEKNUM(C#)', 'WEEKNUM(C#,2)', 'ISOWEEKNUM(C#)', 'DATE(YEAR(C#),MONTH(C#)+1,0)', 'DATE(YEAR(C#),MONTH(C#)+1,DAY(C#))', 'ROUNDUP(MONTH(C#)/3,0)', 'MAX(0,MIN(D#,DATE(2026,6,30))-MAX(C#,DATE(2026,1,1))+1)',
  'E#+H#', 'SUM(E#,H#)', 'SUM(E#:H#)', 'H#*1', 'MAX(E#,H#)', 'AVERAGE(E#:H#)', 'COUNT(E#:H#)', 'COUNTA(A#:I#)', 'MIN(H$~:H#)', 'MAX(J$~:J$$$)+E#', 'MIN(J$~:J$$$)', 'PRODUCT(E#:F#)', 'PRODUCT(H#,E#)', 'COUNTBLANK(A#:I#)', 'ABS(E#-F#)', 'MOD(E#,7)', 'MOD(E#-60,12)', 'MOD(F#,0.5)', 'SIGN(E#-50)*F#', 'POWER(1+G#,E#/12)*F#', 'SQRT(F#)', 'F#*(1+G#)^3',
  'CEILING(F#,0.05)', 'FLOOR(F#,0.05)', 'CEILING(F#,10)', 'MROUND(F#,0.05)', 'MROUND(E#*F#,50)', 'CEILING.MATH(F#,5)', 'FLOOR.MATH(F#,5)', 'CEILING(F#,1)', 'FLOOR(E#*F#,100)', 'EVEN(E#)', 'QUOTIENT(E#,12)',
  'SUM(F#*1.1,F#*2.2)-F#*3.3', '(0.1+0.2-0.3)*E#', 'IF(F#*3=F#+F#+F#,1,0)', 'E#*1000000000', 'E#/1000000000', 'F#*F#*F#*F#*F#', 'SUBTOTAL(9,E$~:E#)', 'SUBTOTAL(109,E$~:E$$$)', 'SUBTOTAL(1,F$~:F$$$)', 'AGGREGATE(9,6,E$~:E$$$)',
  'LARGE(E$~:E$$$,2)', 'SMALL(E$~:E$$$,1)', 'RANK(E#,E$~:E$$$)', 'MEDIAN(E$~:E$$$)', 'STDEV(E$~:E$$$)', 'PERCENTRANK(E$~:E$$$,E#)', 'PMT(G#/12,36,-F#*100)', 'IPMT(5%/12,1,36,-F#*100)', 'FV(4%,5,-F#)', 'PV(4%,5,-F#)', 'NPV(8%,E#:F#)', 'SLN(F#*10,F#,5)', 'SYD(F#*10,F#,5,2)', 'DB(F#*10,F#,5,1)',
  'VALUE(RIGHT(A#,2))', 'LEN(B#)*E#', 'VALUE(TEXT(C#,"yyyymm"))', 'VALUE(SUBSTITUTE(TEXT(E#,"0.0"),".",""))', 'VAT*E#', 'E#*(1+VAT)', '{p}#+{p}^', 'E#*{R}!$F$2', 'E#*F#*IF(G#>AVERAGE(G$~:G$$$),1,0)', 'E#*Growth^(ROW()-ROW(E$~))', 'COLUMN()*E#', 'IF({p}#<0,0,{p}#)', '{p}#*(1+G#)', 'E#*(B#="North")', 'E#+TRUE', 'IF(E#>20,TRUE,FALSE)*F#', 'IF(E#>20,F#)', 'IF(AND(B#="North",C#>DATE(2026,2,1)),E#)', 'SUM(E#,TRUE)', 'IF(EXACT(B#,"North"),1,0)', 'FIND("-",I#&"-")', 'SEARCH("o",B#&"o")', 'IF(LEFT(A#,1)="4",E#,-E#)', 'IF(LEFT(A#,1)=4,E#,-E#)', 'IF(A#=4010,E#,0)', 'IF(A#="4010",E#,0)', 'IF(C#>DATE(2026,6,1),E#,0)', 'IF(B#>"M",1,0)',
  'IF(LEN(H#)=0,0,1)', 'LEN(H#)', 'LEN(CONCATENATE(B#," ",H#))', 'IF(LEFT(H#,1)="",1,0)', 'ABS(H#)', 'INT(E#)', 'ABS(E#)*F#', 'IF(E#="",0,F#)', 'IF(E#=0,1,0)', 'MAX(H#,0)', 'IFERROR(VLOOKUP(A#,{R}!$A$2:$C$7,3,FALSE),0)', 'IFERROR(INDEX({R}!$F$2:$F$5,MATCH(B#,{R}!$E$2:$E$5,0)),E#)', 'IFS(E#>50,E#,TRUE,H#)',
  'SUMIF(C$~:C$$$,">=2026-03-01",E$~:E$$$)', 'SUMIF(A$~:A$$$,"4010",E$~:E$$$)', 'SUMIF(A$~:A$$$,4010,E$~:E$$$)', 'SUMIFS(E$~:E$$$,A$~:A$$$,A#,B$~:B$$$,B#)', 'SUMIF(A$~:A$$$,"<>"&A#,E$~:E$$$)', 'SUMIF(A$~:A$$$,"="&A#,E$~:E$$$)', 'SUMIF(A$~:A$$$,">=4100",E$~:E$$$)', 'SUMIF(G$~:G$$$,">"&G#,E$~:E$$$)', 'SUMIF(G$~:G$$$,"10%",E$~:E$$$)', 'SUMIF(H$~:H$$$,"n/a",E$~:E$$$)', 'COUNTIF(E$~:E$$$,"<>0")', 'COUNTIF(E$~:E$$$,0)', 'COUNTIF(H$~:H$$$,"")', 'COUNTIF(H$~:H$$$,"<>")', 'SUMIF(E$~:E$$$,"<0")', 'IFERROR(AVERAGEIF(E$~:E$$$,">0"),0)', 'COUNTIF(B$~:B$$$,"?????")', 'COUNTIFS(C$~:C$$$,">"&C#,E$~:E$$$,">=20")', 'SUMIFS(F$~:F$$$,B$~:B$$$,"North",I$~:I$$$,"Open")/2',
  'XLOOKUP(B#,B$~:B$$$,E$~:E$$$,0,0,-1)', 'SUM(XLOOKUP(A#,{R}!$A$2:$A$7,{R}!$B$2:$C$7,0))', 'XLOOKUP(E#,{R}!$G$2:$G$6,{R}!$H$2:$H$6)', 'MATCH("S*",{R}!$E$2:$E$5,0)', 'VLOOKUP(LEFT(B#,1)&"*",{R}!$E$2:$F$5,2,FALSE)', 'SUM(VLOOKUP(E#,{R}!$G$2:$H$6,2),1)', 'INDEX(E$~:E$$$,ROW()-1)', 'INDEX($E#:$F#,1,2)', 'INDEX($E#:$F#,2)',
  'SUMPRODUCT((B$~:B$$$="North")*(F$~:F$$$>50)*E$~:E$$$*F$~:F$$$)', 'SUMPRODUCT(E$~:E$$$*F$~:F$$$)', 'SUMPRODUCT(--(B$~:B$$$=B#),E$~:E$$$,F$~:F$$$)', 'SUMPRODUCT(E$~:E$$$,H$~:H$$$)', 'SUMPRODUCT(E$~:E$$$,G$~:G$$$)/SUM(E$~:E$$$)', 'SUMPRODUCT((A$~:A$$$=A#)*1)', 'SUMPRODUCT(MAX((B$~:B$$$=B#)*E$~:E$$$))', 'SUMPRODUCT((YEAR(C$~:C$$$)=2026)*(E$~:E$$$))', 'SUMPRODUCT(ROUND(E$~:E$$$*F$~:F$$$,1))',
  'ROUND(-F#*1.5,0)', 'ROUND(-E#/8,1)', 'ROUNDUP(-F#,1)', 'INT(-F#)', 'TRUNC(-F#)', 'CEILING(-F#,1)', 'CEILING(-F#,-0.05)', 'FLOOR(-F#,1)', 'FLOOR(-F#,-1)', 'MROUND(-F#,-0.05)', 'MOD(-E#,7)', 'MOD(-F#,3)', 'CEILING.MATH(-F#,5)', 'FLOOR.MATH(-F#,5)', 'FLOOR(E#,12)', 'CEILING(E#,12)', 'CEILING(F#,0.01)', 'FLOOR(F#,0.01)', 'FLOOR(F#,0.1)', 'CEILING(F#,0.1)', 'ROUND(F#/0.05,0)*0.05', 'INT(F#*100)', 'INT(F#/0.05)', 'ROUND(F#*1.005,2)', 'ROUNDUP(F#*1.1,2)', 'ROUNDDOWN(F#*1.1,2)', 'ROUNDUP(F#/0.05,0)', 'MOD(F#,0.05)', 'MOD(F#,1)', 'EVEN(E#+0.5)', 'ODD(E#)',
  'SUMSQ(E#,F#)', 'AVERAGEA(E$~:E$$$)', 'MAXA(E$~:E$$$)', 'PRODUCT(J$~:J$$$)', 'PRODUCT(E$~:E#)', 'GEOMEAN(F$~:F$$$)', 'NPER(1%,-F#*5,F#*100)', 'CUMIPMT(1%,36,F#*100,1,12,0)', 'EFFECT(5%,12)*E#', 'NOMINAL(5%,12)*E#', 'RRI(5,100,100+F#)', 'FORECAST(E#,F$~:F$$$,E$~:E$$$)', 'INTERCEPT(F$~:F$$$,E$~:E$$$)', 'CORREL(F$~:F$$$,E$~:E$$$)', 'PERCENTILE(F$~:F$$$,0.9)', 'QUARTILE(F$~:F$$$,3)', 'RANK(E#,E$~:E$$$,1)', '_xlfn.RANK.AVG(E#,E$~:E$$$)', 'ROW()*E#', 'ROWS(E$~:E#)', 'COLUMNS($A#:E#)*2', 'HOUR(F#/24)', 'MINUTE(F#/24)', 'TIME(8,E#,0)', 'DATEVALUE("2026-03-01")', 'DAYS360(C#,D#,TRUE)', 'YEARFRAC(C#,D#,4)', 'NETWORKDAYS(D#,C#)', 'NETWORKDAYS.INTL(C#,D#,11)', 'WORKDAY(C#,5,{R}!$J$2:$J$5)', 'WORKDAY.INTL(C#,5,1)', 'WEEKDAY(C#,3)', 'EDATE(C#,12)-1', 'EDATE(C#,-3)', 'DATE(YEAR(C#)+1,MONTH(C#),1)-1', 'DATE(2026,MONTH(C#)-3,15)', 'IF(EOMONTH(C#,0)=C#,1,0)', 'DATEDIF(C#,D#,"md")', 'DATEDIF(C#,EDATE(C#,14),"yd")',
];
export const TEXTS: string[] = [
  'B#&" "&E#', 'B#&": "&TEXT(E#*F#,"#,##0.00")', 'TEXT(C#,"mmm yyyy")', 'TEXT(C#,"dd/mm/yyyy")', 'TEXT(G#,"0.0%")', 'TEXT(F#*-1,"#,##0;(#,##0)")', 'IF(E#>50,"high","low")', 'E#/3&""', 'F#*1.1&" EUR"', 'CONCATENATE(A#,"-",B#)', 'LEFT(B#,1)&RIGHT(B#,2)', 'UPPER(B#)&LOWER(I#)', 'PROPER(B#&" "&I#)', 'TEXTJOIN(", ",TRUE,A#,H#,B#)', 'A#&H#', 'MID(B#,2,3)', 'TRIM(" "&B#&"  x ")', 'TEXT(E#,"000")', 'TEXT(C#,"ddd")', 'TEXT(C#,"mmmm")', 'FIXED(F#,1)', 'CONCAT(A#,B#)', 'G#*100&"%"', 'TEXT(H#,"0")', 'IF(H#="","",H#)', 'TEXT(F#/24,"h:mm")', 'TEXT(E#*F#*1000,"0.0,,")&"m"', 'TEXT(F#,"# ??/??")', 'REPT("*",E#/10)', 'DOLLAR(F#)', 'B#&" "&H#', 'CONCATENATE(B#," ",H#)', 'LEFT(H#,2)', 'RIGHT("000"&E#,3)', 'TEXT(D#-C#,"0")&" days"', 'TEXT(C#,"d mmmm yyyy")', '"Q"&ROUNDUP(MONTH(C#)/3,0)', 'TEXT(-F#,"0.00;[Red]-0.00")', 'TEXT(F#,"€ #,##0.00")', 'TEXT(E#,"General")', 'IFERROR(VLOOKUP(A#,{R}!$A$2:$C$7,3,FALSE),"missing")', 'F#/3&""', 'E#/1000000&""', 'E#*123456789012&""', 'REPLACE(B#,1,1,"X")', 'T(H#)', 'LOWER(H#)',
];
/** Where LibreOffice answers differently from Excel (codes kept as numbers against "4*", rounding up inside INT, TRUE counted as 1, 31 December as week 1), so its answer proves nothing. */
export const NOT_EXCEL = new Set(['COUNTIF(A$~:A$$$,"4*")', 'COUNTIF(A$~:A$$$,4010)', 'SUMIF(A$~:A$$$,4010,E$~:E$$$)', 'MROUND(E#*F#,50)', 'INT(F#*100)', 'INT(F#/0.05)', 'ROUNDUP(F#/0.05,0)', 'MOD(F#,0.05)', 'MROUND(F#,0.05)', 'MROUND(-F#,-0.05)', 'DAYS360(C#,D#)', 'COUNTIF(H$~:H$$$,TRUE)', 'WEEKNUM(C#)', 'WEEKNUM(C#,2)', 'total SUMIF(@,"<>#N/A")', 'total AVERAGE(@)', 'total SUBTOTAL(9,@)', 'PRODUCT(J$~:J$$$)', 'PRODUCT(E$~:E#)']);
const TOTALS = ['SUM(@)', 'SUBTOTAL(9,@)', 'AVERAGE(@)', 'MAX(@)-MIN(@)', 'SUM(@)*1.19', 'ROUND(SUM(@),0)', 'SUMIF(@,">0")', 'SUMPRODUCT(@,G#)', 'SUMIFS(@,B#,"North")', 'IFERROR(SUM(@),0)', 'AGGREGATE(9,6,@)', 'SUMIF(@,"<>#N/A")'];
const NAMES = ['Data', 'Budget 2026', "Q1 '26", 'R&D plan', 'Cheltuieli', 'Plan-A', 'Été', '2026'];

export function fuzz(seed: number, force?: string): Fuzzed {
  const r = random(seed), sheet = r.pick(NAMES), rates = r.pick(['Rates', 'Rate card', "Tom's list"]), quote = (s: string) => (/^[A-Za-z]\w*$/.test(s) ? s : `'${s.replace(/'/g, "''")}'`);
  const n = r.int(6, 11), first = 2, last = first + n - 1, cells: Record<string, Spec> = {}, from = new Map<string, string>();
  ['Code', 'Region', 'Start', 'End', 'Quantity', 'Price', 'Rate', 'Note', 'Status', 'Empty'].forEach((h, i) => { cells[`${numToCol(i + 1)}1`] = h; });
  const codeAsText = r.chance(0.5), blanks = r.chance(0.3), messy = r.chance(0.6), monthEnds = r.chance(0.4), negatives = r.chance(0.2);
  for (let i = first; i <= last; i++) {
    const code = r.pick([4010, 4020, 4110, 5010, 5020, 6000]), start = 46023 + r.int(0, 364);
    cells[`A${i}`] = blanks && r.chance(0.2) ? null : codeAsText ? String(code) : code;
    cells[`B${i}`] = blanks && r.chance(0.15) ? null : r.pick(['North', 'South', 'East', 'West', 'north']);
    cells[`C${i}`] = { v: monthEnds ? r.pick([46053, 46052, 46081, 46112, 46142, 46173, 46203, 46387, 45688]) : start, s: 'date' };
    cells[`D${i}`] = { v: (monthEnds ? r.pick([46418, 46446, 46477, 46507, 46783, 46811]) : start + r.int(1, 900)), s: 'date' };
    cells[`E${i}`] = blanks && r.chance(0.15) ? null : r.int(negatives ? -40 : 0, 120);
    cells[`F${i}`] = { v: r.pick([() => r.int(1, 400), () => r.int(100, 40000) / 100, () => r.int(1, 400) / 20])(), s: 'money' };
    cells[`G${i}`] = { v: r.pick([0.05, 0.1, 0.19, 0.075, 0.2, 0, 0.033]), s: 'percent' };
    cells[`H${i}`] = messy ? r.pick<Spec>([null, null, 'n/a', '12', 7, 25.5, 0, -3, { f: `IF(E${i}>60,"",E${i}+0)` }]) : r.int(1, 30);
    cells[`I${i}`] = r.pick(['Open', 'Closed', 'On hold']);
  }
  const rate: Record<string, Spec> = { A1: 'Code', B1: 'Share', C1: 'Limit', E1: 'Region', F1: 'Rate', G1: 'From', H1: 'Tier', J1: 'Holidays' };
  [4010, 4020, 4110, 5010, 5020, 6000].forEach((c, i) => { rate[`A${i + 2}`] = codeAsText ? String(c) : c; rate[`B${i + 2}`] = r.int(1, 99) / 100; rate[`C${i + 2}`] = r.chance(0.1) ? null : r.int(100, 900); });
  ['North', 'South', 'East', 'West'].forEach((c, i) => { rate[`E${i + 2}`] = c; rate[`F${i + 2}`] = r.int(50, 150) / 100; });
  [-50, 10, 30, 60, 90].forEach((c, i) => { rate[`G${i + 2}`] = c; rate[`H${i + 2}`] = r.int(1, 20) / 100; });
  [46023, 46118, 46143, 46381].forEach((c, i) => { rate[`J${i + 2}`] = { v: c, s: 'date' }; });

  const numeric: string[] = [], put = (at: string, f: string, t: string, s?: 'money') => { cells[at] = { f, ...(s ? { s } : {}) }; from.set(`${sheet}!${at}`, t); };
  const print = (t: string, i: number, p: string) => t.replace(/\$\$\$/g, `$${last}`).replace(/\$\$/g, String(last)).replace(/\{p\}/g, p).replace(/\{R\}/g, quote(rates)).replace(/#/g, String(i)).replace(/\^(?=\)|$|,)/g, String(Math.max(i - 1, 1))).replace(/~/g, String(first)).replace(/\b(IFS|SWITCH|XLOOKUP|MAXIFS|MINIFS|TEXTJOIN|CONCAT|IFNA|DAYS|AGGREGATE|RRI|ISOWEEKNUM|CEILING\.MATH|FLOOR\.MATH)\(/g, '_xlfn.$1(');
  const count = r.int(3, 6), chosen: { col: string; t: string; p: string }[] = [];
  let at = 11;
  for (let j = 0; j < count; j++, at++) {
    const text = !force && j > 0 && r.chance(0.12), t = j === 0 && force ? force : r.pick(text ? TEXTS : NUMERIC), p = numeric.length ? r.pick(numeric) : 'F', col = numToCol(at);
    if (t.includes('{p}#+{p}^') && p === col) continue;
    cells[`${col}1`] = `Calc ${j + 1}`;
    for (let i = first; i <= last; i++) put(`${col}${i}`, print(t, i, p), t);
    if (!TEXTS.includes(t)) { numeric.push(col); chosen.push({ col, t, p }); }
  }
  // a running balance, whose first row differs
  if (r.chance(0.35)) { const col = numToCol(at++), p = r.pick(numeric); cells[`${col}1`] = 'Balance'; for (let i = first; i <= last; i++) put(`${col}${i}`, i === first ? `1000+${p}${i}` : `${col}${i - 1}+${p}${i}`, 'balance'); numeric.push(col); }
  const total = last + 1;
  cells[`B${total}`] = 'Total';
  for (const c of numeric) { const t = r.pick(TOTALS); put(`${c}${total}`, t.replace('AGGREGATE', '_xlfn.AGGREGATE').replace(/@/g, `${c}${first}:${c}${last}`).replace(/([BG])#/g, `$1${first}:$1${last}`), `total ${t}`, 'money'); }

  const q = quote(sheet), sum: Record<string, Spec> = {}, keep = (a: string, f: string, t: string) => { sum[a] = { f }; from.set(`Summary!${a}`, t); };
  const c1 = r.pick(numeric), c2 = r.pick(numeric), c3 = r.pick(numeric);
  sum.A1 = 'Net'; keep('B1', `${q}!${c1}${total}+${q}!${c2}${total}`, 'summary add');
  sum.A2 = 'Of North'; keep('B2', r.pick([`SUMIFS(${q}!${c1}:${c1},${q}!B:B,"North")`, `SUMIF(${q}!B:B,"North",${q}!${c1}:${c1})`, `SUMIFS(${q}!$${c1}$${first}:$${c1}$${last},${q}!$B$${first}:$B$${last},"north")`]), 'summary region');
  sum.A3 = 'Growth'; keep('B3', r.pick([`IFERROR(B1/B2-1,0)`, `IF(B2=0,0,B1/B2)`, `B1*(1+Growth)`]), 'summary ratio');
  sum.A4 = 'Whole column'; keep('B4', `SUM(${q}!${c3}:${c3})/2`, 'summary column');
  sum.A5 = 'Budget to approve'; keep('B5', r.pick([`SUM(B1:B2)+B4`, `ROUND(B1+B2,0)`, `B1-B4+Reserve`, `MAX(B1:B4)`]), 'summary final');
  sum.A6 = 'Verdict'; keep('B6', r.pick([`IF(B5>50000,"over","within")`, `"Total: "&TEXT(B5,"#,##0")`, `IF(ROUND(B1-B5,2)=0,"OK","check")`]), 'summary text');

  const sheets: SheetSpec[] = [{ name: sheet, cells, ...(r.chance(0.2) ? { hiddenRows: [first + 1, first + 3] } : {}) }, { name: rates, cells: rate }];
  if (r.chance(0.3)) { // three months with the same layout, added up through the sheets
    for (const m of ['Jan', 'Feb', 'Mar']) { const c: Record<string, Spec> = {}; for (let i = 1; i <= 4; i++) { c[`A${i}`] = `Line ${i}`; c[`B${i}`] = r.int(1, 90); c[`C${i}`] = r.int(1, 40); c[`D${i}`] = { f: `B${i}*C${i}` }; from.set(`${m}!D${i}`, 'month'); } sheets.push({ name: m, cells: c }); }
    sum.A7 = 'Quarter'; keep('B7', 'SUM(Jan:Mar!D1:D4)', '3-D sum'); sum.A8 = 'Average month'; keep('B8', 'AVERAGE(Jan:Mar!D4)', '3-D average');
  }
  sheets.push({ name: 'Summary', cells: sum });
  const right: BookSpec = { sheets, names: [{ name: 'VAT', ref: '0.19' }, { name: 'Growth', ref: `${quote(rates)}!$F$3` }, { name: 'Reserve', ref: '5%*20000' }] };

  const where = force ? chosen[0]! : r.pick(chosen), row = r.int(first + 1, last - 1), typed = r.pick([r.int(1, 90000), r.int(100, 9000) / 100, 0, -r.int(1, 500)]), k = `${where.col}${row}`, shown = structuredClone(right);
  shown.sheets[0]!.cells[k] = { v: typed };
  return { seed, right, shown, from, plant: { cell: `${sheet}!${k}`, typed, formula: print(where.t, row, where.p), template: where.t } };
}
