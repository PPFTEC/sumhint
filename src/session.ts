import { save, type Saved } from './patch';
import { findings, report, type Progress, type Report } from './report';
import { sameBook, type Intended } from './review';
import { sameFile, standing, type Decision } from './team';
import { readWorkbook, type Workbook } from './workbook';

export type Ask =
  | { do: 'open'; data: Uint8Array; /** it has the name of the file that is open: if it is a newer copy, what the person kept stays kept */ again: boolean }
  | { do: 'earlier'; data: Uint8Array }
  | { do: 'choose'; cells: string[] }
  | { do: 'follow'; cell: string | null }
  | { do: 'keep'; cell: string; note: Intended | null }
  | { do: 'team'; record: Decision[]; /** a person said that this file is the one the record is about */ sure: boolean }
  | { do: 'alone' }
  | { do: 'save' };
export type Reply = { ok: true; report?: Report; saved?: Saved; /** decisions that were not carried over, because this file holds other numbers */ forgot?: number; /** the record has this file's name, but other numbers: nothing was taken from it */ unlike?: true } | { ok: false; why: string };

/** Files with a password and files from before 2007 start with these bytes. */
const oldOrLocked = (d: Uint8Array) => d[0] === 0xd0 && d[1] === 0xcf && d[2] === 0x11 && d[3] === 0xe0;
const WHY: Record<Ask['do'], string> = {
  open: 'This page cannot read this file. Open it in Excel, save it again as .xlsx and try once more.', earlier: 'This page cannot read that file, so nothing was compared. Open it in Excel, save it again as .xlsx and try once more.',
  save: 'The corrected copy could not be written. Your file is unchanged.', choose: 'This could not be calculated. Your file is unchanged.', follow: 'This could not be calculated. Your file is unchanged.', keep: 'This could not be calculated. Your file is unchanged.', team: 'The decisions of the team could not be used here. Your file is unchanged.', alone: 'This could not be calculated. Your file is unchanged.',
};

/** What the person has open and has decided. Everything the page shows comes from here, so the two cannot disagree. */
export class Session {
  now: Workbook | null = null;
  private bytes: Uint8Array | null = null;
  private earlier: Workbook | null = null;
  private chosen = new Set<string>();
  private follow: string | null = null;
  private kept = new Map<string, Intended>();
  /** what the team keeps; it wins over a note that only this browser has */
  private team = new Map<string, Intended>();

  answer(ask: Ask, progress: (p: Progress) => void = () => {}): Reply {
    try {
      if ('data' in ask && oldOrLocked(ask.data)) return { ok: false, why: 'This file has a password, or it is in the old .xls format. Save it as .xlsx without a password and open it again.' };
      if ('data' in ask && (ask.data[0] !== 0x50 || ask.data[1] !== 0x4b)) return { ok: false, why: 'This is not an .xlsx or .xlsm file.' };
      let forgot = 0;
      if (ask.do === 'open') {
        const wb = readWorkbook(ask.data);
        if (!ask.again || !this.now || !sameBook(this.now, wb)) { forgot = ask.again ? this.kept.size : 0; this.kept.clear(); }
        this.team.clear();
        this.bytes = ask.data; this.now = wb; this.earlier = null; this.chosen = new Set(); this.follow = null;
      }
      const { now, bytes } = this;
      if (!now || !bytes) return { ok: false, why: 'Open a file first.' };
      if (ask.do === 'earlier') { this.earlier = readWorkbook(ask.data); this.follow = null; }
      if (ask.do === 'choose') { this.chosen = new Set(ask.cells); this.follow = null; }
      if (ask.do === 'follow') this.follow = ask.cell;
      if (ask.do === 'keep') { if (ask.note) { this.kept.set(ask.cell, ask.note); this.chosen.delete(ask.cell); } else this.kept.delete(ask.cell); this.follow = null; }
      if (ask.do === 'team') {
        if (!ask.sure && !sameFile(ask.record, now)) return { ok: true, unlike: true };
        this.team = standing(ask.record);
        // What the team has a line about is the team's to decide, also when that line takes a decision back.
        for (const d of ask.record) this.kept.delete(d.cell);
        for (const c of this.team.keys()) this.chosen.delete(c);
        this.follow = null;
      }
      if (ask.do === 'alone') { this.team.clear(); this.follow = null; }
      const { all } = findings(now, this.earlier);
      // Another earlier version can know less than the one before: what is no longer found is no longer ticked.
      for (const c of this.chosen) if (!all.has(c)) this.chosen.delete(c);
      if (ask.do === 'save') return { ok: true, saved: save(bytes, now, [...this.chosen].map(c => all.get(c)!), this.earlier) };
      return { ok: true, report: report(now, this.earlier, new Map([...this.kept, ...this.team]), { chosen: this.chosen, follow: this.follow, progress }), ...(forgot ? { forgot } : {}) };
    } catch (err) {
      console.error(err);
      return { ok: false, why: WHY[ask.do] };
    }
  }
}
