import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { calculate } from '../src/calc';
import { report } from '../src/report';
import { firstPlace, form } from '../src/wildcards';
import { readWorkbook } from '../src/workbook';
import { build, type Spec } from './build';
import { saved } from './saved';

const change = (d: Uint8Array, path: string, f: (x: string) => string) => { const z = unzipSync(d), a = strFromU8(z[path]!), b = f(a); expect(b).not.toBe(a); z[path] = strToU8(b); return zipSync(z); };

describe('what the file reader must not miss', () => {
  it('a > inside a column name', () => {
    const cells: Record<string, Spec> = { A1: 'Item', B1: 'Count', C1: 'Late > 30 days', D1: 'Cost' };
    for (let r = 2; r <= 6; r++) Object.assign(cells, { [`A${r}`]: `Item ${r}`, [`B${r}`]: r, [`C${r}`]: 0, [`D${r}`]: r === 4 ? 900 : { f: `B${r}*10` } });
    const d = change(saved({ sheets: [{ name: 'Orders', cells, table: { name: 'Orders', ref: 'A1:D6', columns: ['Item', 'Count', 'Late > 30 days', 'Cost'] } }, { name: 'Board', cells: { A1: 'Total', B1: { f: 'SUM(Orders[Cost])' } } }] }), 'xl/tables/table1.xml', x => x.replace('Late &gt; 30', 'Late > 30')), r = report(readWorkbook(d), null, new Map());
    expect(r.result).toMatchObject({ cell: 'Board!B1', difference: -860 });
  });
  it('a what-if table: the results that pass through it are named, not forgotten', () => {
    const cells: Record<string, Spec> = { A1: 'Rate', B1: 0.1, A3: 'Item', B3: 'Count', C3: 'Price', D3: 'Cost', A11: 'Total', D11: { f: 'SUM(D4:D10)*(1+B1)' }, F3: 'Rate', G3: { f: 'D11' }, F9: 'Worst case', G9: { f: 'MAX(G4:G7)' } };
    for (let r = 4; r <= 10; r++) Object.assign(cells, { [`A${r}`]: `Item ${r}`, [`B${r}`]: 10, [`C${r}`]: 70, [`D${r}`]: r === 7 ? 9000 : { f: `B${r}*C${r}` } });
    for (let r = 4; r <= 7; r++) Object.assign(cells, { [`F${r}`]: r * 0.05, [`G${r}`]: 14000 + r });
    const d = change(saved({ sheets: [{ name: 'Plan', cells }] }), 'xl/worksheets/sheet1.xml', x => x.replace('<c r="G4">', '<c r="G4"><f t="dataTable" ref="G4:G7" dt2D="0" dtr="0" r1="B1"/>')), wb = readWorkbook(d);
    expect(wb.cells.get('Plan!G6')!.formula).toBe('TABLE(G$3,$F6,$B$1)');
    expect(report(wb, null, new Map()).unknown.list.map(u => [u.cell, u.uses])).toEqual([['Plan!G9', ['TABLE']]]);
  });
  it('a sheet that ends in the middle is refused', () => {
    const z = unzipSync(saved({ sheets: [{ name: 'S', cells: { A1: 1, A2: { f: 'A1*2' } } }] })); z['xl/worksheets/sheet1.xml'] = z['xl/worksheets/sheet1.xml']!.slice(0, -30);
    expect(() => readWorkbook(zipSync(z))).toThrow('not complete');
  });
});
describe('small files that ask for endless work', () => {
  const quick = (f: () => unknown) => { const t = performance.now(); f(); expect(performance.now() - t).toBeLessThan(1500); };
  it('many stars in a condition', () => { const text = 'a'.repeat(60); quick(() => expect(form('*a*a*a*a*a*a*a*a*b')(text)).toBe(false)); expect([form('Nor*h?')('North!'), form('~*x')('*x'), firstPlace('b?d', 'abcd'), firstPlace('z', 'abcd')]).toEqual([true, true, 1, -1]); });
  it('names inside names', () => {
    const names = Array.from({ length: 8 }, (_, i) => ({ name: `Nam_${i}`, ref: Array(8).fill(i === 7 ? 'S!$A$1' : `Nam_${i + 1}`).join('+') }));
    quick(() => { const wb = readWorkbook(build({ sheets: [{ name: 'S', cells: { A1: 1, A2: { f: 'Nam_0' } } }], names })); const c = calculate(wb); c.value('S!A2'); expect(c.usedSaved.has('S!A2')).toBe(true); });
  });
  it('an IF inside an IF, 40 times', () => {
    let f = 'D11/12'; for (let i = 40; i; i--) f = `IF($B$1=${i},0,${f})`;
    const cells: Record<string, Spec> = { B1: 0, D11: { f: 'SUM(D2:D9)' }, D13: { f } }; for (let r = 2; r <= 9; r++) Object.assign(cells, { [`B${r}`]: r, [`D${r}`]: r === 5 ? 900 : { f: `B${r}*10` } });
    const wb = readWorkbook(saved({ sheets: [{ name: 'S', cells }] })); quick(() => expect(report(wb, null, new Map()).result!.cell).toBe('S!D11'));
  });
});
