import { strToU8, zipSync } from 'fflate';
import { escape } from '../src/parts';
import { box, numToCol } from '../src/refs';

/**
 * Writes .xlsx parts by hand, the way Excel stores tables, names, merged cells, shared formulas and errors.
 * The usual spreadsheet libraries do not write all of these.
 */
export type Spec = number | string | boolean | null | { f?: string; v?: number | string | boolean | { error: string }; s?: keyof typeof STYLES; /** array formula over this range */ array?: string; /** filled by an array formula that stands in another cell */ spill?: true };
export interface TableSpec { name: string; ref: string; columns: (string | { name: string; formula?: string; total?: string })[]; totals?: boolean }
export interface SheetSpec { name: string; cells: Record<string, Spec>; hidden?: 'hidden' | 'veryHidden'; merges?: string[]; table?: TableSpec; hiddenRows?: number[]; hiddenCols?: number[]; filter?: string; /** column widths from A on */ widths?: number[]; /** comments, as { B8: 'text' } */ comments?: Record<string, string> }
export interface BookSpec { sheets: SheetSpec[]; names?: { name: string; ref: string; sheet?: number }[] }

const STYLES = { general: 0, money: 1, percent: 2, date: 3, month: 4, euro: 5, whole: 6, head: 7, sum: 8 };
const FORMATS = '<numFmts count="2"><numFmt numFmtId="164" formatCode="mmm\\ yyyy"/><numFmt numFmtId="165" formatCode="[$€-2]\\ #,##0.00"/></numFmts>';
const IDS = [0, 4, 10, 14, 164, 165, 3, 0, 3], BOLD = [STYLES.head, STYLES.sum];
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', PKG = 'http://schemas.openxmlformats.org/package/2006';

/** `results` gives the saved result of each formula, as "Sheet!A1". Without it the formulas are saved without results. */
export function build(book: BookSpec, results?: ReadonlyMap<string, number | string | boolean | { error: string } | null>): Uint8Array {
  const files: Record<string, Uint8Array> = {}, put = (p: string, xml: string) => { files[p] = strToU8(HEAD + xml); };
  const types: string[] = [];
  let tables = 0;
  book.sheets.forEach((s, i) => {
    const rows = new Map<number, [number, string][]>();
    for (const [at, spec] of Object.entries(s.cells)) {
      const { r1: r, c1: c } = box(at), o = typeof spec === 'object' && spec !== null ? spec : { v: spec ?? undefined }, style = o.s ? ` s="${STYLES[o.s]}"` : '';
      const v = o.f !== undefined || o.spill ? results?.get(`${s.name}!${at}`) ?? undefined : o.v, f = o.f === undefined ? '' : o.array ? `<f t="array" ref="${o.array}">${escape(o.f)}</f>` : `<f>${escape(o.f)}</f>`;
      const [t, x] = v === undefined ? ['', ''] : typeof v === 'object' ? [' t="e"', `<v>${v.error}</v>`] : typeof v === 'boolean' ? [' t="b"', `<v>${+v}</v>`] : typeof v === 'number' ? ['', `<v>${v}</v>`] : o.f !== undefined ? [' t="str"', `<v>${escape(v)}</v>`] : [' t="inlineStr"', `<is><t>${escape(v)}</t></is>`];
      const l = rows.get(r) ?? []; l.push([c, `<c r="${at}"${style}${t}>${f}${x}</c>`]); rows.set(r, l);
    }
    const data = [...rows].sort((a, b) => a[0] - b[0]).map(([r, l]) => `<row r="${r}"${s.hiddenRows?.includes(r) ? ' hidden="1"' : ''}>${l.sort((a, b) => a[0] - b[0]).map(x => x[1]).join('')}</row>`).join('');
    const col = [...(s.widths ?? []).map((w, c) => `<col min="${c + 1}" max="${c + 1}" width="${w}" customWidth="1"/>`), ...(s.hiddenCols ?? []).map(c => `<col min="${c}" max="${c}" width="9" hidden="1" customWidth="1"/>`)], cols = col.length ? `<cols>${col.join('')}</cols>` : '';
    if (s.comments) {
      const at = Object.entries(s.comments);
      put(`xl/comments${i + 1}.xml`, `<comments xmlns="${MAIN}"><authors><author>Budget</author></authors><commentList>${at.map(([k, t]) => `<comment ref="${k}" authorId="0"><text><t>${escape(t)}</t></text></comment>`).join('')}</commentList></comments>`);
      types.push(`<Override PartName="/xl/comments${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>`);
      if (!s.table) put(`xl/worksheets/_rels/sheet${i + 1}.xml.rels`, `<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId9" Type="${REL}/comments" Target="../comments${i + 1}.xml"/></Relationships>`);
    }
    put(`xl/worksheets/sheet${i + 1}.xml`, `<worksheet xmlns="${MAIN}" xmlns:r="${REL}">${cols}<sheetData>${data}</sheetData>${s.filter ? `<autoFilter ref="${s.filter}"/>` : ''}${s.merges ? `<mergeCells count="${s.merges.length}">${s.merges.map(m => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>` : ''}${s.table ? '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' : ''}</worksheet>`);
    types.push(`<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`);
    if (!s.table) return;
    const t = s.table, id = ++tables, b = box(t.ref), body = `${numToCol(b.c1)}${b.r1}:${numToCol(b.c2)}${b.r2 - (t.totals ? 1 : 0)}`;
    const columns = t.columns.map((c, j) => { const o = typeof c === 'string' ? { name: c } : c, name = escape(o.name).replace(/"/g, '&quot;'); return `<tableColumn id="${j + 1}" name="${name}"${'total' in o && o.total ? ` totalsRowFunction="${o.total}"` : ''}${'formula' in o && o.formula ? `><calculatedColumnFormula>${escape(o.formula)}</calculatedColumnFormula></tableColumn>` : '/>'}`; }).join('');
    put(`xl/tables/table${id}.xml`, `<table xmlns="${MAIN}" id="${id}" name="${t.name}" displayName="${t.name}" ref="${t.ref}"${t.totals ? ' totalsRowCount="1"' : ' totalsRowShown="0"'}><autoFilter ref="${body}"/><tableColumns count="${t.columns.length}">${columns}</tableColumns></table>`);
    put(`xl/worksheets/_rels/sheet${i + 1}.xml.rels`, `<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table${id}.xml"/>${s.comments ? `<Relationship Id="rId9" Type="${REL}/comments" Target="../comments${i + 1}.xml"/>` : ''}</Relationships>`);
    types.push(`<Override PartName="/xl/tables/table${id}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>`);
  });
  const names = book.names?.length ? `<definedNames>${book.names.map(n => `<definedName name="${n.name}"${n.sheet !== undefined ? ` localSheetId="${n.sheet}"` : ''}>${escape(n.ref)}</definedName>`).join('')}</definedNames>` : '';
  put('xl/workbook.xml', `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets>${book.sheets.map((s, i) => `<sheet name="${escape(s.name).replace(/"/g, "&quot;")}" sheetId="${i + 1}"${s.hidden ? ` state="${s.hidden}"` : ''} r:id="rId${i + 1}"/>`).join('')}</sheets>${names}<calcPr calcId="191029"/></workbook>`);
  put('xl/_rels/workbook.xml.rels', `<Relationships xmlns="${PKG}/relationships">${book.sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${REL}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rId${book.sheets.length + 1}" Type="${REL}/styles" Target="styles.xml"/></Relationships>`);
  put('xl/styles.xml', `<styleSheet xmlns="${MAIN}">${FORMATS}<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${IDS.length}">${IDS.map((n, i) => `<xf numFmtId="${n}" fontId="${+BOLD.includes(i)}" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`).join('')}</cellXfs></styleSheet>`);
  put('_rels/.rels', `<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  const all = { '[Content_Types].xml': strToU8(`${HEAD}<Types xmlns="${PKG}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${types.join('')}</Types>`), ...files };
  return zipSync(all, { mtime: new Date('2026-01-01T00:00:00Z') });
}
