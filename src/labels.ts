import { linesOf } from './lines';
import { key, type Box } from './refs';
import { kindOf, show } from './show';
import { cellAt, type Cell, type Workbook } from './workbook';

/** Words that keep their capital in the middle of a sentence: months, days, years, short codes such as VAT or Q1. */
const PROPER = /^(?:[A-Z0-9]{2}|[A-Z]\d|\d|(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec|Mon|Tue|Wed|Thu|Fri|Sat|Sun)[a-z]*\b)/;

const blocks = new WeakMap<Workbook, Map<string, { places: Map<string, string>; large: Box[] }>>();
/** The merged blocks of a sheet: from every cell in them to the first one. */
function merged(wb: Workbook, sheet: string) {
  let all = blocks.get(wb);
  if (!all) blocks.set(wb, all = new Map());
  let out = all.get(sheet);
  if (!out) {
    all.set(sheet, out = { places: new Map(), large: [] });
    for (const m of wb.sheets.find(s => s.name === sheet)?.merges ?? []) {
      if ((m.r2 - m.r1 + 1) * (m.c2 - m.c1 + 1) > 5000) { out.large.push(m); continue; }
      for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) out.places.set(`${r},${c}`, key(sheet, m.r1, m.c1));
    }
  }
  return out;
}
/** The cell a person sees at this place: inside a merged block that is its first cell. */
function seen(wb: Workbook, sheet: string, row: number, col: number): Cell | undefined {
  const { places, large } = merged(wb, sheet), m = large.find(b => row >= b.r1 && row <= b.r2 && col >= b.c1 && col <= b.c2);
  return wb.cells.get((places.size ? places.get(`${row},${col}`) : undefined) ?? (m ? key(sheet, m.r1, m.c1) : key(sheet, row, col)));
}

/** A formula that only repeats another cell, as in =Input!A4: its text is a name. A text that is worked out, such as "fine" or "look again", is not. */
const ECHO = /^(?:(?:'(?:[^']|'')+'|[^\s'!()&+*\/^=<>,;"-]+)!)?\$?[A-Z]{1,3}\$?\d+$/i;

const text = (x: Cell | undefined) => (typeof x?.value === 'string' && (!x.formula || ECHO.test(x.formula)) && x.value.trim() ? x.value.trim() : null);

/** A currency or a unit beside an amount: no name of a row. */
const UNIT = /^(?:[€$£¥%]|EUR|USD|GBP|RON|LEI|CHF|SEK|NOK|DKK|PLN|CZK|HUF|BGN|RSD|TRY|UAH|JPY|CNY|INR|KRW|AUD|CAD|NZD|SGD|HKD|ZAR|BRL|MXN|AED|SAR|ILS|euros?|dollars?|pounds?|pcs?\.?|pieces?|units?|buc\.?|stk\.?|st\.?|k?g|kgs?|tons?|lbs?|k?m[²³23]?|cm|mm|l|ml|litres?|liters?|h|hrs?|hours?|days?|months?|k?wh|x)$/i;
const repeated = new WeakMap<Workbook, Map<string, string | null>>();
/** A text that fills most of its column, such as a unit or one supplier. It tells nothing about a single row. */
function fills(wb: Workbook, sheet: string, col: number): string | null {
  let all = repeated.get(wb);
  if (!all) repeated.set(wb, all = new Map());
  const name = `${sheet}!${col}`;
  let out = all.get(name);
  if (out === undefined) {
    const count = new Map<string, number>(); let texts = 0;
    for (const c of linesOf(wb, 'column').get(name) ?? []) { const t = text(c); if (t && !UNIT.test(t)) { texts++; count.set(t, (count.get(t) ?? 0) + 1); } }
    const top = [...count].sort((a, b) => b[1] - a[1])[0];
    all.set(name, out = top && top[1] >= 3 && top[1] > texts / 2 ? top[0] : null);
  }
  return out;
}

/** The nearest text to the left that is neither a unit nor the same in most rows: what this row is called. */
export function rowName(wb: Workbook, c: Pick<Cell, 'sheet' | 'row' | 'col'>): string | null {
  let second: string | null = null;
  for (let i = c.col - 1; i >= 1; i--) {
    const t = text(seen(wb, c.sheet, c.row, i));
    if (t && !UNIT.test(t) && fills(wb, c.sheet, i) !== t) return t;
    second ??= t;
  }
  return second;
}

const lines = new WeakMap<Workbook, Map<string, Set<number>>>();
const year = (v: number) => Number.isInteger(v) && v >= 1990 && v <= 2060;
/** This cell stands in an unbroken stretch of a row that also holds amounts. A text there is an entry of the list, not the heading of a column. */
function amongAmounts(wb: Workbook, sheet: string, row: number, col: number): boolean {
  let all = lines.get(wb);
  if (!all) lines.set(wb, all = new Map());
  const name = `${sheet}!${row}`;
  let cols = all.get(name);
  if (!cols) {
    all.set(name, cols = new Set());
    const width = wb.sheets.find(s => s.name === sheet)?.cols ?? 0;
    for (let c = 1, from = 1, amounts: number[] = []; c <= width + 1; c++) {
      const x = c <= width ? seen(wb, sheet, row, c) : undefined;
      if (x) { if (typeof x.value === 'number' && kindOf(x.format) !== 'date' && (!!x.formula || !year(x.value))) amounts.push(x.value); continue; }
      // 1, 2, 3 and 2026, 2027 are the headings of periods, also when the second one is =B9+1.
      const counted = amounts.length > 1 || amounts.some(year) ? amounts.every((v, i) => Number.isInteger(v) && (!i || v === amounts[i - 1]! + 1)) : false;
      if (amounts.length && !counted) for (let i = from; i < c; i++) cols.add(i);
      from = c + 1; amounts = [];
    }
  }
  return cols.has(col);
}

interface Above { /** the nearest text */ up: string | null; /** the first cell of the unbroken stretch that ends here */ top: Cell | null }
const columns = new WeakMap<Workbook, Map<string, Above[]>>();
/** What stands above each row of a column. Walking up again for every cell would take minutes in a list of 20,000 rows. */
function above(wb: Workbook, c: Pick<Cell, 'sheet' | 'row' | 'col'>): Above {
  let all = columns.get(wb);
  if (!all) columns.set(wb, all = new Map());
  const name = `${c.sheet}!${c.col}`;
  let list = all.get(name);
  if (!list) all.set(name, list = [{ up: null, top: null }, { up: null, top: null }]);
  for (let r = list.length; r <= c.row; r++) { const x = seen(wb, c.sheet, r - 1, c.col), old = list[r - 1]!; const t = text(x); list[r] = { up: t && !(old.up && amongAmounts(wb, c.sheet, r - 1, c.col)) ? t : old.up, top: x ? old.top ?? x : null }; }
  return list[c.row]!;
}

/** The nearest text or date above: what this column is called. */
export function columnName(wb: Workbook, c: Pick<Cell, 'sheet' | 'row' | 'col' | 'format'>): string | null {
  let { up, top } = above(wb, c);
  // A date heads a column when it stands at its very top and is not itself one of a list of dates.
  if (!up && top && typeof top.value === 'number' && kindOf(top.format) === 'date' && top.format !== c.format && top.format !== wb.cells.get(key(c.sheet, top.row + 1, c.col))?.format) up = show(top.value, top.format, wb.date1904);
  return up;
}

/** What a person would call this cell: the nearest text to its left, and the nearest text or date above it. */
export function label(wb: Workbook, k: string): string {
  const c = cellAt(wb, k), left = rowName(wb, c), up = columnName(wb, c);
  return left && up && left !== up ? `${left}, ${PROPER.test(up) ? up : up.charAt(0).toLowerCase() + up.slice(1)}` : left ?? up ?? k;
}

/** The name of a result. When the same place on another sheet has the same name, the sheet is added: "Total, next year (HR)". */
export function resultLabel(wb: Workbook, k: string): string {
  const c = cellAt(wb, k), name = label(wb, k), twin = wb.sheets.some(s => { if (s.name === c.sheet) return false; const at = key(s.name, c.row, c.col); return !!wb.cells.get(at)?.formula && label(wb, at) === name; });
  return twin ? `${name} (${c.sheet})` : name;
}

/** Where a person would not see this cell in the spreadsheet program. */
export function hiddenBy(wb: Workbook, k: string): 'sheet' | 'row' | 'column' | null {
  const c = cellAt(wb, k), s = wb.sheets.find(x => x.name === c.sheet);
  return !s ? null : s.hidden ? 'sheet' : s.hiddenRows?.has(c.row) ? 'row' : s.hiddenCols?.has(c.col) ? 'column' : null;
}
