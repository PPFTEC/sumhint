/** "North*" and "?" the way a spreadsheet reads them; ~* is a real star. No regular expression: one with many stars can take minutes. */
type Piece = (string | null)[];
/** The text between the stars. Null stands for any one character. */
function pieces(pattern: string): Piece[] {
  const out: Piece[] = [[]];
  for (const m of pattern.toLowerCase().matchAll(/~([*?~])|([\s\S])/g)) { if (m[2] === '*') out.push([]); else out[out.length - 1]!.push(m[2] === '?' ? null : m[1] ?? m[2]!); }
  return out;
}
const fits = (text: string, p: Piece, at: number) => { for (let i = 0; i < p.length; i++) if (p[i] !== null && p[i] !== text[at + i]) return false; return true; };
/** The first place from here on where this piece stands, or -1. */
function next(text: string, p: Piece, from: number, end: number): number {
  for (let i = from; i + p.length <= end; i++) if (fits(text, p, i)) return i;
  return -1;
}

/** Does the whole text have this form? */
export function form(pattern: string): (text: string) => boolean {
  const all = pieces(pattern), first = all[0]!, last = all[all.length - 1]!, middle = all.slice(1, -1).filter(p => p.length);
  return raw => {
    const text = raw.toLowerCase();
    if (all.length === 1) return text.length === first.length && fits(text, first, 0);
    const end = text.length - last.length;
    if (end < first.length || !fits(text, first, 0) || !fits(text, last, end)) return false;
    let at = first.length;
    for (const p of middle) { const i = next(text, p, at, end); if (i < 0) return false; at = i + p.length; }
    return true;
  };
}
/** Where the pattern starts for the first time inside the text, or -1. */
export function firstPlace(pattern: string, raw: string): number {
  const text = raw.toLowerCase(), [first, ...rest] = pieces(pattern), start = next(text, first!, 0, text.length);
  let at = start + first!.length;
  if (start >= 0) for (const p of rest) { const i = next(text, p, at, text.length); if (i < 0) return -1; at = i + p.length; }
  return start;
}
