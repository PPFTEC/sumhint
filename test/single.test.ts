import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { expect, it } from 'vitest';
import { calculate, functionsNotKnown } from '../src/calc';
import { isError, readWorkbook, type Value } from '../src/workbook';
import { build, type BookSpec, type Spec } from './build';
import { COMPARED } from '../src/compared';
import { FORMULAS, NOT_CALCULATED } from './hard';
import { recalculate } from './libreoffice';

/** Single formulas over a small table, compared with LibreOffice one by one. Its answers are kept; UPDATE_TRUTH=1 asks again. */
const F = `SUM(SUMIFS(C2:C9,B2:B9,{"North","South"}))
SUMPRODUCT(SUMIF(B2:B9,F2:F3,C2:C9))
SUM(LARGE(C2:C9,{1,2,3}))
SUMPRODUCT(LARGE(C2:C9,{1,2,3}))
SUM(COUNTIF(B2:B9,{"North","East"}))
SUMPRODUCT(SUMIFS(C2:C9,B2:B9,F2:F3))
SUMPRODUCT(COUNTIF(B2:B9,B2:B9))
SUMPRODUCT(1/COUNTIF(B2:B9,B2:B9))
SUMPRODUCT(SMALL(C2:C9,{1,2}))
SUM(INDEX(C2:E9,0,2))
SUM(INDEX(C2:E9,3,0))
SUMPRODUCT((B2:B9=F2)*(D2:D9),C2:C9)
SUMPRODUCT((B2:B9="North")+(B2:B9="South"),C2:C9)
SUMPRODUCT(ISNUMBER(SEARCH("o",B2:B9))*C2:C9)
SUMPRODUCT(ISNUMBER(MATCH(B2:B9,F2:F3,0))*C2:C9)
SUMPRODUCT(VLOOKUP(B2,F2:G4,2,FALSE)*C2:C9)
SUMPRODUCT(MOD(ROW(C2:C9),2)*C2:C9)
SUMPRODUCT((MOD(ROW(C2:C9),2)=0)*C2:C9)
LOOKUP(2,1/(C2:C9<>""),C2:C9)
LOOKUP(2,1/(B2:B9="North"),C2:C9)
LOOKUP(9.99E+307,C2:C9)
INDEX(C2:C9,MATCH(1,INDEX((B2:B9="South")*(D2:D9>1),0),0))
INDEX(C2:E9,MATCH("South",B2:B9,0),MATCH("Price",C1:E1,0))
VLOOKUP("South",B2:E9,COLUMN(C1)-1,0)
VLOOKUP("South",B2:E9,MATCH("Price",B1:E1,0),0)
VLOOKUP("South",B2:E9,3,)
VLOOKUP(35,H2:I6,2)
MATCH(35,H2:H6,1)
MATCH(35,K2:K6,-1)
MATCH("Sou",B2:B9,1)
SUMIF(B2:E9,"North",C2:F9)
SUMIF(C2:D9,">10")
SUMIF(J2:J9,J2,C2:C9)
AVERAGEIFS(C2:C9,B2:B9,"Nobody")
MAX(IF(B2="North",C2,0),D2)
SUM(C2:C9*1)
SUM(C2,D2:D3,5)
SUM(C2:C4,C6:C9)
SUM((C2:C4,C6:C9))
SUM(C2:C9)-SUMIF(B2:B9,"East",C2:C9)
ABS(J2)
INT(J2)
MOD(J2,3)
SQRT(J2)
YEAR(J2)
MONTH(J2)
TEXT(J2,"0.00")
TEXT(J2,"yyyy")
ROUND(J2,2)
CEILING(J2,5)
FLOOR(J2,5)
EDATE(J2,1)
EOMONTH(L2,J2)
EDATE(L2,J2)
NETWORKDAYS(J2,L2)
POWER(J2,2)
LEFT(J2,3)&"x"
J2&"x"
CONCATENATE(B2,J2)
CONCAT(B2,J2,"x")
MID(J2,1,2)&"x"
FIND("x",J2&"x")
EXACT(J2,"")
PROPER(J2)&"x"
SUBSTITUTE(J2,"a","b")&"x"
UPPER(J2)&"x"
LOWER(J2)&"x"
RIGHT(J2,1)&"x"
LEN(J2)
LEN(TRIM(J2))
LEN(B2)
T(J2)&"x"
N(J2)
IFERROR(J2,5)
IFERROR(1/0,J2)
IFERROR(C2/0,J2)
IFNA(J2,5)
IF(TRUE,J2,1)
IF(J2,1,2)
AND(J2=0,C2>1)
NOT(J2)
NOT(C2)
IFS(C2<0,1,TRUE,J2)
CHOOSE(1,J2,2)
SWITCH(J2,0,1,2)
SIGN(J2)
EXP(J2)
PRODUCT(J2,C2)
PRODUCT(C2:C9)
PRODUCT(J2:J9)
PRODUCT(J2:J9,C2)
MAX(J2:J9)
SUBTOTAL(6,J2:J9)
SUBTOTAL(2,C2:C9)
SUBTOTAL(3,B2:B9)
QUOTIENT(J2,2)
RATE(36,-350,10000)
RATE(36,-350,10000)*12
IRR(M2:M7)
IRR(M2:M7,0.1)
MIRR(M2:M7,0.1,0.12)
XNPV(0.1,M2:M7,N2:N7)
XIRR(M2:M7,N2:N7)
NPV(0.1,M3:M7)+M2
PMT(0.05/12,36,-10000,0,1)
PPMT(0.05/12,2,36,-10000)
CUMPRINC(0.05/12,36,10000,1,12,0)
DDB(10000,1000,5,2)
SYD(10000,1000,5,2)
VDB(10000,1000,5,0,1)
AVEDEV(C2:C9)
PERCENTRANK(C2:C9,C3)
PERCENTRANK.INC(C2:C9,C3)
PERCENTILE.EXC(C2:C9,0.5)
QUARTILE.EXC(C2:C9,1)
RANK.AVG(C3,C2:C9)
GROWTH(C2:C9)
FORECAST.LINEAR(5,C2:C9,D2:D9)
RSQ(C2:C9,D2:D9)
MODE.SNGL(D2:D9)
HARMEAN(C2:C9)
AVERAGEA(C2:C9)
MAXA(C2:C9)
MINA(C2:C9)
COUNTA(B2:B9)
ISEVEN(C2)
ISODD(C2)
ISFORMULA(C2)
ADDRESS(2,3)
DATEVALUE("1 March 2026")
DATEVALUE("2026-03-01")
TIMEVALUE("08:30")
DAYS(L3,L2)
"2026-03-01"+1
"5"+1
"1,250"+1
"12%"*100
TEXT(L2,"mmm-yy")
TEXT(L2,"MMMM YYYY")
TEXT(L2,"[$-409]mmm yyyy")
TEXT(C2,"#,##0")
TEXT(C2/7,"0.00%")
TEXT(C2*1000,"#,##0,")&"k"
TEXT(-C2,"#,##0;[Red]-#,##0")
TEXT(0.5,"# ?/?")
TEXT(C2,"$#,##0.00")
TEXT(L2,"dddd")
TEXT(L2,"d.m.yyyy")
TEXT(L2,"yyyy-mm-dd")
TEXT(L2,"q")
TEXT("abc","0")
TEXT(TRUE,"0")
VALUE("1,250.50")
VALUE("12%")
VALUE("$1,250")
NUMBERVALUE("1.250,50",",",".")
FIXED(C2*1000,0,TRUE)
FIXED(-C2*1000,1)
DOLLAR(-C2,1)
ROMAN(C2)
CHAR(10)&"x"
UNICHAR(8364)&"x"
SUMSQ(C2:C4)
SUMXMY2(C2:C4,D2:D4)
MMULT(C2:D3,D2:E3)
GCD(C2,12)
LCM(D2,12)
LET(x,C2,x*2)
SUM(C2:C9 C4:C12)
XLOOKUP("South",B2:B9,C2:C9)
XLOOKUP("S*",B2:B9,C2:C9,0,2)
XLOOKUP(35,H2:H6,I2:I6,0,-1)
XLOOKUP(35,H2:H6,I2:I6,0,1)
XLOOKUP("Price",C1:E1,C3:E3)
XMATCH("South",B2:B9)
XMATCH(35,H2:H6,-1)
MAXIFS(C2:C9,B2:B9,"North",D2:D9,">1")
MINIFS(C2:C9,B2:B9,"Nobody")
COUNTIFS(B2:B9,"<>")
COUNTIFS(J2:J9,"")
COUNTIF(B2:B9,"~*")
COUNTIF(C2:C9,"<>"&C2)
COUNTIF(C2:C9,">="&AVERAGE(C2:C9))
COUNTIF(L2:L5,"<="&DATE(2026,2,28))
COUNTIF(L2:L5,L2)
SUMIFS(C2:C5,L2:L5,">"&L2,L2:L5,"<="&EOMONTH(L2,1))
CEILING(2.5,1)
CEILING(C2)
CEILING.MATH(C2/7)
FLOOR.MATH(C2/7)
CEILING.MATH(2.31,0.05)
ROUND(2.675,2)
ROUND(1.005,2)
ROUND(-2.5,0)
ROUND(1234.5678,-2)
ROUNDUP(3.2,0)
ROUNDUP(2.1*100,0)
ROUNDUP(1.1*3,1)
ROUNDDOWN(4.35*100,0)
INT(4.35*100)
INT(-0.1*30)
TRUNC(4.35*100)
MROUND(7.5,5)
MROUND(1.25,0.1)
MROUND(6.05,0.1)
MROUND(2.675,0.05)
FLOOR(2.35,0.05)
FLOOR(C2/10,0.1)
CEILING(2.35,0.05)
MOD(5.5,0.5)
MOD(-7,12)
MOD(1.1,0.1)
10^-2
-2^2
(-2)^2
-(2^2)
2^-1
8/2/2
2-3-4
50%
50%%
5+10%
100*(1+5%)^2
1=1
"a"="A"
"a"<"B"
C2=""
J2=""
J2=0
SUM(TRUE,2)
TRUE+1
1E+15+0.1
123456789*987654321
1/3
0.1+0.2=0.3
1.1-1=0.1
SUM(0.1,0.2,-0.3)
SUM(0.1,0.2)-0.3
SUM(P2:P4)
SUM(P2:P4)=0
IF(SUM(P2:P4)=0,1,0)
ROW()
COLUMN()
ROWS(C2:C9)
COLUMNS(C2:E9)
AVERAGE(J2:J9)
STDEV(C2)
LARGE(C2:C9,20)
HLOOKUP("Price",C1:E9,3,0)
HLOOKUP("Price",C1:E9,3,FALSE)*2
INDEX(C2:C9,3)
INDEX(C2:C9,20)
CHOOSE(2,C2,D2,E2)
CHOOSE(9,C2,D2)
SUM(CHOOSE(2,C2:C4,D2:D4))
SUM(C2:INDEX(C2:C9,3))
WEEKDAY(L2,2)>5
WORKDAY(L2,-1)
WORKDAY(L2,0)
WORKDAY(L2,1)
WORKDAY(L2+3,1)
WORKDAY.INTL(L2,-5,1)
WEEKNUM(L3)
WEEKNUM(L3,21)
ISOWEEKNUM(L4)
DATE(2026,13,1)
DATE(2026,0,1)
DATE(2026,3,0)
EOMONTH(L2,0)-L2
TIME(8,30,0)
TIME(25,0,0)
HOUR(0.75)
MINUTE(0.52)
HOUR(1/3)
YEARFRAC(L2,L5)
YEARFRAC(L2,L5,1)
SUMIF(B2:B9,B2,C2)
AND(C2:C9)
OR(B2="North",J2)
TEXTJOIN("; ",TRUE,B2:B9)
CONCAT(B2:B4)
BAHTTEXT(1)
CLEAN("ab")
CODE("A")
UNICODE("€")
DEVSQ(C2:C9)
NORM.DIST(C2,30,10,TRUE)
NORM.DIST(C2,30,10,FALSE)
NORM.INV(0.9,30,10)
NORM.S.DIST(1.2,TRUE)
NORM.S.INV(0.95)
STANDARDIZE(C2,30,10)
CONFIDENCE.NORM(0.05,10,8)
COVARIANCE.P(C2:C9,D2:D9)
COVARIANCE.S(C2:C9,D2:D9)
PEARSON(C2:C9,D2:D9)
POISSON.DIST(3,2.5,TRUE)
BINOM.DIST(3,10,0.4,FALSE)
EXPON.DIST(2,0.5,TRUE)
KURT(C2:C9)
ERROR.TYPE(1/0)
ISERR(1/0)
ISNA(NA())
ISLOGICAL(C2>1)
ISNONTEXT(C2)
ISREF(C2)
TYPE(C2)
SECOND(0.52)
TRUE()
FALSE()
SUMX2MY2(C2:C9,D2:D9)
SUMX2PY2(C2:C9,D2:D9)
MULTINOMIAL(2,3,4)
RADIANS(180)
DEGREES(1)
SIN(1)
COS(1)
TAN(1)
ATAN(1)
ATAN2(1,2)
ASIN(0.5)
ACOS(0.5)
STDEV.S(C2:C9)
STDEV.P(C2:C9)
VAR.S(C2:C9)
VAR.P(C2:C9)
VARP(C2:C9)
RANK.EQ(C3,C2:C9)
PERCENTILE.INC(C2:C9,0.3)
QUARTILE.INC(C2:C9,3)
SUM(FREQUENCY(C2:C9,H2:H6))
INDEX(FREQUENCY(C2:C9,H2:H6),2)
SUMPRODUCT(TRANSPOSE(H2:H6))
BASE(255,16)
DECIMAL("FF",16)
CEILING.PRECISE(4.3,2)
FLOOR.PRECISE(4.3,2)
ISO.CEILING(4.3,2)
COMBINA(4,3)
SQRTPI(2)
LOGNORM.DIST(4,3,1,TRUE)
GAMMA(5)
SERIESSUM(2,0,1,D2:D9)
FACTDOUBLE(6)
SINH(1)
INTERCEPT(C2:C9,D2:D9)
ISTEXT(B2)
NETWORKDAYS.INTL(L2,L5,11)
NETWORKDAYS.INTL(L2,L5,"0000011",L3)
DAYS360(L2,L5)
DAYS360(L2,L5,TRUE)
AGGREGATE(9,6,C2:C9)`.split('\n');
/** No answer is given for these: the page then says that it cannot tell. */
const REFUSED = `"1,250"+1
"2026-03-01"+1
50%%
CEILING(C2)
DATEVALUE("1 March 2026")
DOLLAR(-C2,1)
EDATE(J2,1)
INDEX(C2:C9,MATCH(1,INDEX((B2:B9="South")*(D2:D9>1),0),0))
INT(4.35*100)
ISFORMULA(C2)
LET(x,C2,x*2)
MATCH("Sou",B2:B9,1)
MAXA(C2:C9)
MINA(C2:C9)
MROUND(1.25,0.1)
MROUND(2.675,0.05)
MROUND(6.05,0.1)
SUM(C2:C9*1)
SUM(C2:INDEX(C2:C9,3))
SUMIF(B2:B9,B2,C2)
SWITCH(J2,0,1,2)
TEXT(J2,"yyyy")
VALUE("$1,250")
VDB(10000,1000,5,0,1)
XLOOKUP("S*",B2:B9,C2:C9,0,2)`.split('\n');
/** Excel's own rule is followed here, and LibreOffice has another one. LARGE beyond the end is #NUM! in Excel, BAHTTEXT exists there, and "q" is no format there. */
const EXCEL: Record<string, Value> = { 'BAHTTEXT(1)': 'หนึ่งบาทถ้วน', 'LARGE(C2:C9,20)': { error: '#NUM!' }, 'TEXT(L2,"q")': 'q' };

const c: Record<string, Spec> = { B1: 'Region', C1: 'Qty', D1: 'Price', E1: 'Rate', F1: 'R', G1: 'Share' };
['North', 'South', 'East', 'North', 'West', 'South', 'North', 'East'].forEach((r, i) => { c[`B${i + 2}`] = r; c[`C${i + 2}`] = [12, 40, 7, 55, 23, 90, 31, 18][i]!; c[`D${i + 2}`] = [2, 3, 1, 2, 4, 3, 1, 2][i]!; c[`E${i + 2}`] = (i + 1) / 10; });
['North', 'South', 'West'].forEach((r, i) => { c[`F${i + 2}`] = r; c[`G${i + 2}`] = (i + 1) / 4; });
[0, 10, 30, 60, 90].forEach((v, i) => { c[`H${i + 2}`] = v; c[`I${i + 2}`] = (i + 1) / 100; c[`K${i + 2}`] = 90 - v; });
[46053, 46054, 46082, 46203].forEach((v, i) => { c[`L${i + 2}`] = { v, s: 'date' }; });
[-1000, 300, 300, 300, 200, 100].forEach((v, i) => { c[`M${i + 2}`] = v; c[`N${i + 2}`] = { v: 46023 + i * 91, s: 'date' }; });
[0.1, 0.2, -0.3].forEach((v, i) => { c[`P${i + 2}`] = v; });
/** The names as they stand in a file. */
const inFile = (f: string) => f.replace(/\b(IFS|SWITCH|XLOOKUP|XMATCH|MAXIFS|MINIFS|TEXTJOIN|CONCAT|IFNA|DAYS|ISOWEEKNUM|CEILING\.MATH|FLOOR\.MATH|PERCENTRANK\.INC|PERCENTILE\.EXC|QUARTILE\.EXC|RANK\.AVG|FORECAST\.LINEAR|MODE\.SNGL|UNICODE|AGGREGATE|NORM\.DIST|NORM\.INV|NORM\.S\.DIST|NORM\.S\.INV|CONFIDENCE\.NORM|COVARIANCE\.P|COVARIANCE\.S|POISSON\.DIST|BINOM\.DIST|EXPON\.DIST|STDEV\.S|STDEV\.P|VAR\.S|VAR\.P|RANK\.EQ|PERCENTILE\.INC|QUARTILE\.INC|BASE|DECIMAL|CEILING\.PRECISE|FLOOR\.PRECISE|COMBINA|LOGNORM\.DIST|GAMMA|NUMBERVALUE|UNICHAR|ISFORMULA)\(/g, '_xlfn.$1(').replace('LET(x,C2,x*2)', '_xlfn.LET(_xlpm.x,C2,_xlpm.x*2)');
const book: BookSpec = { sheets: [{ name: 'S', cells: c }, { name: 'T', cells: Object.fromEntries(F.map((f, i) => [`A${i + 1}`, { f: inFile(f).replace(/(?<![\w"!.:$])([B-P]\d+)(:[B-P]\d+)?(?![\w(])/g, (_m, a, b) => `S!${a}${b ?? ''}`) }])) }] };

const FILE = fileURLToPath(new URL('./files/single.json', import.meta.url));
if (process.env.UPDATE_TRUTH || !existsSync(FILE)) { const all = recalculate({ p: build(book) }).p!; writeFileSync(FILE, JSON.stringify(Object.fromEntries(F.map((f, i) => [f, all[`T!A${i + 1}`] ?? null])), null, 1)); }
const truth: Record<string, Value> = JSON.parse(readFileSync(FILE, 'utf8'));

it(`${F.length} single formulas give LibreOffice's answer, Excel's own, or none`, () => {
  const wb = readWorkbook(build(book, new Map(F.map((f, i) => [`T!A${i + 1}`, truth[f]!])))), refused: string[] = [], wrong: string[] = [];
  F.forEach((f, i) => {
    const k = `T!A${i + 1}`, want = f in EXCEL ? EXCEL[f]! : truth[f]!, q = calculate(wb, new Map(), { only: new Set([k]) }), v = q.value(k);
    if (q.usedSaved.has(k)) refused.push(f);
    else if (!(typeof v === 'number' && typeof want === 'number' ? Math.abs(v - want) <= 1e-9 * Math.max(1, Math.abs(want)) : isError(v) && isError(want) ? v.error === want.error : v === want)) wrong.push(`${f}: ${JSON.stringify(v)}, LibreOffice ${JSON.stringify(truth[f])}`);
  });
  expect(wrong).toEqual([]);
  expect(refused.sort()).toEqual([...REFUSED].sort());
});

it('only functions that were compared with LibreOffice give an answer', () => {
  const names = new Set([...F, ...FORMULAS].filter(f => !REFUSED.includes(f) && !NOT_CALCULATED.includes(f)).flatMap(f => [...f.replace(/"[^"]*"/g, '""').matchAll(/([A-Z][A-Z0-9.]*)\(/g)].map(m => m[1]!)));
  expect([...COMPARED].filter(f => !names.has(f))).toEqual([]);
  // The library also knows T.DIST and RAND, but nobody has checked the first one here and nobody can check the second.
  expect(functionsNotKnown('T.DIST(1,2,TRUE)+RAND()+LEN("a")+SUM(1)')).toEqual(['T.DIST', 'RAND']);
  const wb = readWorkbook(build({ sheets: [{ name: 'S', cells: { A1: { f: '_xlfn.T.DIST(1,10,TRUE)' } } }] }, new Map([['S!A1', 0.5]]))), q = calculate(wb, new Map(), { alone: true });
  expect([q.value('S!A1'), q.usedSaved.has('S!A1')]).toEqual([0.5, true]);
});
