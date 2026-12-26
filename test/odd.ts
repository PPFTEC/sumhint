import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { deflateRawSync } from 'node:zlib';
import { build, type BookSpec, type Spec } from './build';

export type Files = Record<string, Uint8Array>;
export const S1 = 'xl/worksheets/sheet1.xml', S2 = 'xl/worksheets/sheet2.xml', WB = 'xl/workbook.xml', RELS = 'xl/_rels/workbook.xml.rels', TYPES = '[Content_Types].xml';
/** Changes the text of some parts. */
export const edit = (changes: Record<string, (x: string) => string>, more: Record<string, string> = {}) => (d: Uint8Array) => {
  const z = unzipSync(d);
  for (const [p, f] of Object.entries(changes)) { const before = strFromU8(z[p]!), after = f(before); if (after === before) throw new Error(`nothing changed in ${p}`); z[p] = strToU8(after); }
  for (const [p, x] of Object.entries(more)) z[p] = strToU8(x);
  return zipSync(z);
};
export const parts = (f: (z: Files) => Files | void) => (d: Uint8Array) => { const z = unzipSync(d); return zipSync(f(z) || z); };

/** Six cost lines, the price of line 4 typed over: C7 should be 40*25*12 = 12000 and shows 9000. */
export function budget(name1 = 'Costs', name2 = 'Summary', formula = (r: number) => `A${r}*B${r}*12`): BookSpec {
  const cells: BookSpec['sheets'][0]['cells'] = { A3: 'Qty', B3: 'Price', C3: 'Year', D3: 'Note' };
  for (let r = 4; r <= 10; r++) { cells[`A${r}`] = r * 10; cells[`B${r}`] = r + 5; cells[`C${r}`] = r === 7 ? 9000 : { f: formula(r), v: 0 }; cells[`D${r}`] = `Line ${r}`; }
  cells.C11 = { f: 'SUM(C4:C10)', s: 'money' }; cells.B11 = 'Total';
  return { sheets: [{ name: name1, cells }, { name: name2, cells: { A1: 'Budget to approve', B1: { f: `'${name1.replace(/'/g, "''")}'!C11*1.1`, s: 'money' }, A2: 'Verdict', B2: { f: 'IF(B1>60000,"over","fine")' } } }] };
}
export function results(name1 = 'Costs', name2 = 'Summary') {
  const m = new Map<string, number | string>(); let t = 0;
  for (let r = 4; r <= 10; r++) { const v = r * 10 * (r + 5) * 12; if (r === 7) t += 9000; else { m.set(`${name1}!C${r}`, v); t += v; } }
  m.set(`${name1}!C11`, t); m.set(`${name2}!B1`, t * 1.1); m.set(`${name2}!B2`, t * 1.1 > 60000 ? 'over' : 'fine');
  return m;
}
export const base = (a?: string, b?: string) => build(budget(a, b), results(a, b));


/** Problems in the XML of a file: a tag that is not closed, or an attribute written twice. Empty when there are none. */
export function badXml(d: Uint8Array): string[] {
  const out: string[] = [];
  for (const [p, b] of Object.entries(unzipSync(d))) {
    if (!/\.(?:xml|rels)$/i.test(p) || (b[0] === 0xff && b[1] === 0xfe)) continue;
    const open: string[] = [];
    for (const m of strFromU8(b).replace(/<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>/g, '').matchAll(/<(\/?)([\w:.-]+)((?:\s+[\w:.-]+\s*=\s*(?:"[^"<]*"|'[^'<]*'))*)\s*(\/?)>|<[^>]*>?|&(?!(?:amp|lt|gt|quot|apos|#\d+|#x[0-9a-f]+);)/gi)) {
      const [t, close, name, attrs, self] = m;
      if (!name) { out.push(`${p}: ${t.slice(0, 60)}`); break; }
      const names = [...(attrs ?? '').matchAll(/([\w:.-]+)\s*=/g)].map(x => x[1]);
      if (new Set(names).size !== names.length) out.push(`${p}: twice in ${t.slice(0, 80)}`);
      if (close) { if (open.pop() !== name) { out.push(`${p}: ${t} closes nothing`); break; } } else if (!self) open.push(name);
    }
    if (open.length) out.push(`${p}: ${open.join(' ')} not closed`);
  }
  return out;
}

/** One small budget, saved the way different programs save it. */
const cellsOnly = (f: (x: string) => string) => (x: string) => x.replace(/<sheetData>[\s\S]*<\/sheetData>/, f);
const single = (x: string) => x.replace(/="([^"']*)"/g, "='$1'");
const strict = (x: string) => x.replaceAll('http://schemas.openxmlformats.org/spreadsheetml/2006/main', 'http://purl.oclc.org/ooxml/spreadsheetml/main').replaceAll('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'http://purl.oclc.org/ooxml/officeDocument/relationships');
const utf16 = (x: string) => { const b = Buffer.from('\ufeff' + x.replace('UTF-8', 'UTF-16'), 'utf16le'); return new Uint8Array(b); };
const calc = (to: string) => (x: string) => x.replace(/<calcPr[^>]*>/, to);
const v = (to: string) => (x: string) => x.replace(/(<\/f>)<v>[^<]*<\/v>/g, `$1${to}`);
export const FORMS: Record<string, (d: Uint8Array) => Uint8Array> = {
  same: d => d,
  'attr-order': edit({ [S1]: x => x.replace(/<c r="(\w+)"( s="\d+")?( t="\w+")?/g, (_m, r, s = '', t = '') => `<c${t}${s} r="${r}"`) }),
  'single-cells': edit({ [S1]: cellsOnly(single), [S2]: cellsOnly(single) }),
  'single-workbook': edit({ [WB]: x => x.replace(/<sheet [^>]*>/g, single) }),
  'single-rels': edit({ [RELS]: x => x.replace(/<Relationship [^>]*>/g, single) }),
  'no-r-cells': edit({ [S1]: x => x.replace(/<c r="\w+"/g, '<c').replace(/(<row r="11">)/, '$1<c/>') }),
  'no-r-rows': edit({ [S1]: x => x.replace(/<row r="3"/, '<row r="1"/><row r="2"/><row').replace(/<row r="\d+"(?!\/)/g, '<row') }),
  bom: parts(z => { for (const p of [S1, S2, WB, RELS]) z[p] = strToU8('\ufeff' + strFromU8(z[p]!)); }),
  'utf16-sheet': parts(z => { z[S1] = utf16(strFromU8(z[S1]!)); }),
  'utf16-all': parts(z => { for (const p of [S1, S2, WB, RELS]) z[p] = utf16(strFromU8(z[p]!)); }),
  comment: edit({ [S1]: x => x.replace('<sheetData>', '<sheetData><!-- <row r="7"><c r="C7"><v>1</v></c></row> -->') }),
  cdata: edit({ [S1]: x => x.replace(/<f>([^<]*)<\/f>/g, '<f><![CDATA[$1]]></f>') }),
  'empty-v-self': edit({ [S1]: v('<v/>'), [S2]: x => v('<v/>')(x).replace(/ t="str"/g, '') }),
  'empty-v-space': edit({ [S1]: v('<v />'), [S2]: x => v('<v />')(x).replace(/ t="str"/g, '') }),
  'empty-v-pair': edit({ [S1]: v('<v></v>'), [S2]: x => v('<v></v>')(x).replace(/ t="str"/g, '') }),
  'no-v': edit({ [S1]: v(''), [S2]: x => v('')(x).replace(/ t="str"/g, '') }),
  'zero-v': edit({ [S1]: v('<v>0</v>'), [S2]: x => v('<v>0</v>')(x).replace(/ t="str"/g, '') }),
  'v-space-preserve': edit({ [S2]: x => x.replace('<v>over</v>', '<v xml:space="preserve">over</v>').replace('<v>fine</v>', '<v xml:space="preserve">fine</v>') }),
  't-n': edit({ [S1]: x => x.replace(/<c r="(C\d+)"( s="\d+")?><f>/g, '<c r="$1"$2 t="n"><f aca="false">') }),
  ca: edit({ [S1]: x => x.replace(/<f>/g, '<f ca="1">') }),
  equals: edit({ [S1]: x => x.replace(/<f>/g, '<f>=') }),
  lower: edit({ [S1]: x => x.replace(/<f>([^<]*)/g, (_m, f) => `<f>${f.toLowerCase()}`) }),
  'vm-cm-ph': edit({ [S1]: x => x.replace('<c r="C7">', '<c r="C7" cm="1" vm="1" ph="1">').replace('<v>9000</v>', '<v>9000</v><extLst><ext uri="x"/></extLst>') }),
  extlst: edit({ [S1]: x => x.replace('</worksheet>', '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings/></ext></extLst></worksheet>') }),
  dimension: edit({ [S1]: x => x.replace('<sheetData>', '<dimension ref="A1"/><sheetData>') }),
  'calc-none': edit({ [WB]: calc('') }),
  'calc-manual': edit({ [WB]: calc('<calcPr calcId="191029" calcMode="manual" iterate="1" fullCalcOnLoad="0"/>') }),
  'calc-pair': edit({ [WB]: calc('<calcPr calcId="191029"></calcPr>') }),
  'calc-none-external': edit({ [WB]: x => x.replace(/<calcPr[^>]*>/, '<externalReferences/>') }),
  'calc-none-emptynames': edit({ [WB]: x => x.replace(/<calcPr[^>]*>/, '<definedNames/>') }),
  strict: parts(z => { for (const p of Object.keys(z)) z[p] = strToU8(strict(strFromU8(z[p]!))); }),
  'other-prefix': edit({ [WB]: x => x.replace('xmlns:r=', 'xmlns:rel=').replace(/ r:id=/g, ' rel:id=') }),
  order: edit({ [WB]: x => x.replace(/(<sheet [^>]*>)(<sheet [^>]*>)/, '$2$1') }),
  swapped: parts(z => { const a = z[S1]!; z[S1] = z[S2]!; z[S2] = a; z[RELS] = strToU8(strFromU8(z[RELS]!).replace('sheet1.xml', 'sheetX.xml').replace('sheet2.xml', 'sheet1.xml').replace('sheetX.xml', 'sheet2.xml')); }),
  'absolute-rels': edit({ [RELS]: x => x.replace(/Target="/g, 'Target="/xl/') }),
  'upper-paths': parts(z => Object.fromEntries(Object.entries(z).map(([p, b]) => [p.replace('xl/workbook.xml', 'xl/Workbook.xml').replace('sheet1.xml', 'Sheet1.xml'), b]))),
  'upper-rels-only': parts(z => { z[RELS] = strToU8(strFromU8(z[RELS]!).replace('sheet1.xml', 'Sheet1.xml')); }),
  backslash: parts(z => Object.fromEntries(Object.entries(z).map(([p, b]) => [p.replace(/\//g, '\\'), b]))),
  workbook2: parts(z => { const o: Files = {}; for (const [p, b] of Object.entries(z)) o[p.replace('workbook.xml', 'workbook2.xml')] = b; for (const p of [TYPES, '_rels/.rels']) o[p] = strToU8(strFromU8(o[p]!).replace('workbook.xml', 'workbook2.xml')); return o; }),
  chartsheet: d => { const z = unzipSync(d); z[WB] = strToU8(strFromU8(z[WB]!).replace('<sheets>', '<sheets><sheet name="Chart1" sheetId="9" r:id="rId9"/>')); z[RELS] = strToU8(strFromU8(z[RELS]!).replace('</Relationships>', '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>')); z['xl/chartsheets/sheet1.xml'] = strToU8('<?xml version="1.0"?><chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"/></sheetViews></chartsheet>'); z[TYPES] = strToU8(strFromU8(z[TYPES]!).replace('</Types>', '<Override PartName="/xl/chartsheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"/></Types>')); return zipSync(z); },
  calcchain: d => { const z = unzipSync(d); z['xl/calcChain.xml'] = strToU8('<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="C4" i="1"/></calcChain>'); z[RELS] = strToU8(strFromU8(z[RELS]!).replace('</Relationships>', '<Relationship Id="rId19" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>')); z[TYPES] = strToU8(strFromU8(z[TYPES]!).replace('</Types>', '<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>')); return zipSync(z); },
  shared: edit({ [S1]: x => x.replace('<c r="C4"><f>', '<c r="C4"><f t="shared" ref="C4:C10" si="0">').replace(/<c r="(C(?:5|6|8|9|10))"><f>[^<]*<\/f>/g, '<c r="$1"><f t="shared" si="0"/>') }),
};

type Cells = Record<string, Spec>;
const share = (ref: string, first: string, si = 0) => edit({ [S1]: x => {
  const [a, b] = ref.split(':'), col = (s: string) => s.replace(/\d/g, ''), row = (s: string) => +s.replace(/\D/g, '');
  return x.replace(/<c r="([A-Z]+)(\d+)"([^>]*)><f>([^<]*)<\/f>/g, (m, c, r, rest, f) => c < col(a!) || c > col(b!) || +r < row(a!) || +r > row(b!) ? m : `${c}${r}` === first ? `<c r="${c}${r}"${rest}><f t="shared" ref="${ref}" si="${si}">${f}</f>` : `<c r="${c}${r}"${rest}><f t="shared" si="${si}"/>`);
} });
/** Purchases with a quarter in words, and a table of twelve lines that adds up quarter Q1. */
function quarters(text: string): BookSpec {
  const c: Cells = { A1: 'Purchases', A3: 'Supplier', B3: text, D3: 'Supplier', E3: 'Quarter', F3: 'Amount' };
  for (let r = 4; r <= 11; r++) { c[`A${r}`] = `Firm ${r}`; c[`B${r}`] = r === 8 ? 5000 : { f: `SUMIFS($F$4:$F$40,$D$4:$D$40,A${r},$E$4:$E$40,"${text}")` }; }
  c.A12 = 'Total'; c.B12 = { f: 'SUM(B4:B11)' };
  for (let i = 0; i < 24; i++) { c[`D${4 + i}`] = `Firm ${4 + (i % 8)}`; c[`E${4 + i}`] = i < 16 ? text : 'other'; c[`F${4 + i}`] = 100 * (i + 1); }
  return { sheets: [{ name: 'Plan', cells: c }, { name: 'Summary', cells: { A1: 'Budget to approve', B1: { f: 'Plan!B12' } } }] };
}
/** Costs per category and month, added from whole columns on the same sheet (B:B, C:C ...). */
function columns(): BookSpec {
  const c: Cells = { A1: 'Category' }; const M = ['H', 'I', 'J', 'K'];
  M.forEach((m, i) => { c[`${'BCDE'[i]}1`] = `Month ${i + 1}`; c[`${m}1`] = `Month ${i + 1}`; }); c.G1 = 'Category';
  for (let r = 2; r <= 7; r++) { c[`A${r}`] = `Cat ${r}`; M.forEach((m, i) => { c[`${'BCDE'[i]}${r}`] = r === 4 && i === 2 ? 777 : { f: `SUMIF($G:$G,$A${r},${m}:${m})` }; }); }
  c.A8 = 'Total'; M.forEach((_m, i) => { const k = 'BCDE'[i]; c[`${k}8`] = { f: `SUM(${k}2:${k}7)` }; });
  for (let i = 0; i < 18; i++) { c[`G${2 + i}`] = `Cat ${2 + (i % 6)}`; M.forEach((m, j) => { c[`${m}${2 + i}`] = (i + 1) * 10 ** j; }); }
  return { sheets: [{ name: 'Plan', cells: c }, { name: 'Summary', cells: { A1: 'Budget to approve', B1: { f: 'SUM(Plan!B8:E8)' } } }] };
}
/** Sales sheets called Q1 and Q2, read by shared formulas (Excel writes these in full, other programs may not). */
function other(name: string): BookSpec {
  const c: Cells = { A1: 'Product', B1: 'Q1 with VAT' }, q: Cells = { A1: 'Product', B1: 'Sales' }, w: Cells = { A1: 'x' };
  for (let r = 2; r <= 9; r++) { c[`A${r}`] = `P${r} item`; q[`A${r}`] = `P${r} item`; q[`B${r}`] = r * 100; w[`B${r}`] = r; c[`B${r}`] = r === 5 ? 999 : { f: `'${name}'!B${r}*1.2` }; }
  c.B10 = { f: 'SUM(B2:B9)' };
  return { sheets: [{ name: 'Plan', cells: c }, { name, cells: q }, { name: name.replace('1', '2'), cells: w }] };
}
const f1 = (f: (r: number) => string, extra?: (b: BookSpec) => void) => { const b = budget('Costs', 'Summary', f); delete (b.sheets[1]!.cells as any).A2; delete (b.sheets[1]!.cells as any).B2; extra?.(b); return b; };
const named = (n: string) => { const b = budget(n); delete (b.sheets[1]!.cells as any).B2; return b; };
export const CONTENT: Record<string, [BookSpec, ((d: Uint8Array) => Uint8Array)?]> = {
  plain: [f1(r => `A${r}*B${r}*12`)],
  'shared text Q1': [quarters('Q1'), share('B4:B11', 'B4')], 'full text Q1': [quarters('Q1')], 'shared text FY26': [quarters('FY26'), share('B4:B11', 'B4')], 'shared text Rent': [quarters('Rent'), share('B4:B11', 'B4')],
  'shared H:H': [columns(), share('B2:E7', 'B2')], 'full H:H': [columns()],
  "shared 'Q1'!": [other('Q1'), share('B2:B9', 'B2')], "shared 'Sales Q1'!": [other('Sales Q1'), share('B2:B9', 'B2')],
  'shared ref wider': [f1(r => `A${r}*B${r}*12`), d => edit({ [S1]: x => x.replace('ref="C5:C10"', 'ref="C4:C10"') })(share('C5:C10', 'C5')(d))],
  LET: [f1(r => `_xlfn.LET(_xlpm.x,A${r}*B${r},_xlpm.x*12)`)],
  LAMBDA: [f1(r => `_xlfn.LAMBDA(_xlpm.q,_xlpm.q*12)(A${r}*B${r})`)],
  SINGLE: [f1(r => `_xlfn.SINGLE(A${r}:A${r})*B${r}*12`)],
  dummy: [f1(r => `IFERROR(__xludf.DUMMYFUNCTION("""COMPUTED_VALUE"""),A${r}*B${r}*12)`)],
  text: [f1(r => `IF(D${r}="a&b<c>""d'e",0,A${r}*B${r}*12)`)],
  newline: [f1(r => `IF(A${r}>0,\n  A${r}*B${r}*12,\n  0)`)],
  dollar: [f1(r => `IF(D${r}="$& $1 $\`",0,$A${r}*$B${r}*12)`)],
  euro: [f1(r => `IF(D${r}="€ ș 😀",0,A${r}*B${r}*12)`)],
  'text numbers': [f1(r => `A${r}*B${r}*12`, b => { b.sheets[0]!.cells.A5 = '50'; })],
  'error cell': [f1(r => `IFERROR(A${r}*B${r}*12,0)`, b => { b.sheets[0]!.cells.A5 = { v: { error: '#N/A' } }; })],
  ...Object.fromEntries(['A!B', "O'Neil & Co", 'Q "1" <b>', '😀 plan', 'Trail ', '__proto__', 'constructor', 'toString', "a'!b", 'R1C1', '2026', 'Jan:Dec'].map(n => [`name ${n}`, [named(n)] as [BookSpec]])),
};

/** Costs added per category from whole columns, the way most people write it: SUMIF($G:$G,A4,$H:$H) */
function whole(f: (r: number) => string): BookSpec {
  const c: Cells = { A3: 'Category', B3: 'Budget', G3: 'Category', H3: 'Amount' };
  for (let r = 4; r <= 11; r++) { c[`A${r}`] = `Cat ${r}`; c[`B${r}`] = r === 7 ? 5000 : { f: f(r) }; }
  c.A12 = 'Total'; c.B12 = { f: 'SUM(B4:B11)' };
  for (let i = 0; i < 24; i++) { c[`G${4 + i}`] = `Cat ${4 + (i % 8)}`; c[`H${4 + i}`] = 100 * (i + 1); }
  return { sheets: [{ name: 'Plan', cells: c }, { name: 'Summary', cells: { A1: 'Budget to approve', B1: { f: 'Plan!B12' } } }] };
}
function block(): BookSpec {
  const c: Cells = { A1: 'Weight' };
  'BCDE'.split('').forEach((k, j) => { c[`${k}1`] = `Month ${j + 1}`; c[`${'HIJK'[j]}1`] = `Month ${j + 1}`; for (let i = 0; i < 9; i++) c[`${'HIJK'[j]}${2 + i}`] = (i + 1) * 10 ** j; });
  for (let r = 2; r <= 7; r++) { c[`A${r}`] = r; 'BCDE'.split('').forEach((k, j) => { c[`${k}${r}`] = r === 4 && j === 2 ? 777 : { f: `$A${r}*SUM(${'HIJK'[j]}:${'HIJK'[j]})` }; }); }
  c.A8 = 'Total'; for (const k of 'BCDE') c[`${k}8`] = { f: `SUM(${k}2:${k}7)` };
  return { sheets: [{ name: 'Plan', cells: c }] };
}
const shareAll = edit({ [S1]: x => x.replace(/<c r="([B-E])([2-7])"([^>]*)><f>([^<]*)<\/f>/g, (_m, c, r, rest, f) => `<c r="${c}${r}"${rest}><f t="shared" ${c + r === 'B2' ? 'ref="B2:E7" ' : ''}si="0"${c + r === 'B2' ? `>${f}</f>` : '/>'}`) });
/** A zip with data descriptors (sizes after the data), as streaming writers make them. */
function streamed(d: Uint8Array, store = false): Uint8Array {
  const crcT = Array.from({ length: 256 }, (_, n) => { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; return c >>> 0; });
  const crc = (b: Uint8Array) => { let c = 0xffffffff; for (const x of b) c = crcT[(c ^ x) & 255]! ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };
  const out: Buffer[] = [], dir: Buffer[] = []; let at = 0, n = 0;
  for (const [p, b] of Object.entries(unzipSync(d))) {
    const name = Buffer.from(p), z = store ? Buffer.from(b) : deflateRawSync(b), flag = store ? 0 : 8, h = Buffer.alloc(30);
    h.writeUInt32LE(0x04034b50, 0); h.writeUInt16LE(20, 4); h.writeUInt16LE(flag, 6); h.writeUInt16LE(store ? 0 : 8, 8); h.writeUInt16LE(name.length, 26);
    if (store) { h.writeUInt32LE(crc(b), 14); h.writeUInt32LE(z.length, 18); h.writeUInt32LE(b.length, 22); }
    const dd = Buffer.alloc(store ? 0 : 16); if (!store) { dd.writeUInt32LE(0x08074b50, 0); dd.writeUInt32LE(crc(b), 4); dd.writeUInt32LE(z.length, 8); dd.writeUInt32LE(b.length, 12); }
    const c = Buffer.alloc(46); c.writeUInt32LE(0x02014b50, 0); c.writeUInt16LE(20, 4); c.writeUInt16LE(20, 6); c.writeUInt16LE(flag, 8); c.writeUInt16LE(store ? 0 : 8, 10); c.writeUInt32LE(crc(b), 16); c.writeUInt32LE(z.length, 20); c.writeUInt32LE(b.length, 24); c.writeUInt16LE(name.length, 28); c.writeUInt32LE(at, 42);
    out.push(h, name, z, dd); dir.push(c, name); at += 30 + name.length + z.length + dd.length; n++;
  }
  const cd = Buffer.concat(dir), e = Buffer.alloc(22); e.writeUInt32LE(0x06054b50, 0); e.writeUInt16LE(n, 8); e.writeUInt16LE(n, 10); e.writeUInt32LE(cd.length, 12); e.writeUInt32LE(at, 16);
  return new Uint8Array(Buffer.concat([...out, cd, e]));
}
const macro = parts(z => { z['xl/vbaProject.bin'] = new Uint8Array([1, 2, 3, 0, 255]); z['_xmlsignatures/sig1.xml'] = strToU8('<Signature/>'); z[TYPES] = strToU8(strFromU8(z[TYPES]!).replace('sheet.main+xml', 'sheet.main+xml').replace('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml', 'application/vnd.ms-excel.sheet.macroEnabled.main+xml').replace('<Default Extension="xml"', '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/><Default Extension="xml"')); z[RELS] = strToU8(strFromU8(z[RELS]!).replace('</Relationships>', '<Relationship Id="rId77" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>')); z['xl/comments1.xml'] = strToU8('<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>x</author></authors><commentList><comment ref="C7" authorId="0"><text><t>old</t></text></comment></commentList></comments>'); });
export const MORE: Record<string, [BookSpec | null, ((d: Uint8Array) => Uint8Array)?]> = {
  'SUMIF $G:$G': [whole(r => `SUMIF($G:$G,A${r},$H:$H)`)], 'SUMIF G:G': [whole(r => `SUMIF(G:G,A${r},H:H)`)], 'SUMIFS $H:$H': [whole(r => `SUMIFS($H:$H,$G:$G,A${r})`)],
  'VLOOKUP $G:$H': [whole(r => `VLOOKUP(A${r},$G:$H,2,FALSE)`)], 'INDEX MATCH': [whole(r => `INDEX($H:$H,MATCH(A${r},$G:$G,0))`)], 'share of $H:$H': [whole(r => `H${r}/SUM($H:$H)`)],
  'block full': [block()], 'block shared': [block(), shareAll],
  'data descriptors': [null, d => streamed(d)], stored: [null, d => streamed(d, true)], macro: [null, macro],
  'date t=d': [(() => { const b = budget('Costs', 'Summary', r => `(D${r}-D$3)*B${r}`); for (let r = 3; r <= 10; r++) b.sheets[0]!.cells[`D${r}`] = { v: 46000 + r, s: 'date' }; delete (b.sheets[1]!.cells as any).B2; return b; })(), edit({ [S1]: x => x.replace(/<c r="(D\d+)" s="3"><v>(\d+)<\/v>/g, (_m, a, v) => `<c r="${a}" s="3" t="d"><v>${new Date(Date.UTC(1899, 11, 30) + v * 864e5).toISOString().slice(0, 10)}</v>`) })],
  verdict: [budget()],
};
