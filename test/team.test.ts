import { describe, expect, it } from 'vitest';
import { Session } from '../src/session';
import { GONE, sameFile, standing, type Decision } from '../src/team';
import { readWorkbook } from '../src/workbook';
import { before } from '../src/words';
import { example } from './example';
import { saved } from './saved';

const file = (typed = true) => saved(example({ typed })), start = () => { const s = new Session(), r = (s.answer({ do: 'open', data: file(), again: false }) as any).report; return { s, first: r.open[0], many: r.open.length as number }; };
let id = 0;
const said = (over: Partial<Decision>): Decision => ({ id: ++id, cell: '', kind: 'kept', typed: 0, gave: null, reason: 'Agreed with the landlord', by: 'Ana', at: '2026-12-25T10:00:00+00:00', ...over });

describe('the record of a team', () => {
  it('takes the last line about a cell, whatever order the lines arrive in', () => {
    const a = said({ cell: 'A!B1', typed: 5 }), b = said({ cell: 'A!B1', kind: 'undone', typed: 5, by: 'Ben' }), c = said({ cell: 'A!B1', typed: 6, by: null });
    expect(standing([b, a]).size).toBe(0);
    expect(standing([c, a, b]).get('A!B1')).toMatchObject({ typed: 6, by: GONE, on: '2026-12-25' });
  });

  it('moves a number a colleague kept off the list, with the name and the reason', () => {
    const { s, first, many } = start(), r = (s.answer({ do: 'team', sure: false, record: [said({ cell: first.cell, typed: first.exact, gave: first.gives })] }) as any).report;
    expect(r.open).toHaveLength(many - 1);
    expect(r.intended[0]).toMatchObject({ cell: first.cell, by: 'Ana', on: '2026-12-25', reason: 'Agreed with the landlord' });
  });

  it('asks again, with the name, when the number or what the formula gives is not what the colleague saw', () => {
    const { s, first } = start();
    for (const [over, words] of [[{ typed: 1 }, 'The number has changed since.'], [{ typed: first.exact, gave: 1 }, 'gives something else now']] as const) {
      const r = (s.answer({ do: 'team', sure: true, record: [said({ cell: first.cell, gave: first.gives, ...over })] }) as any).report, i = r.open.find((x: any) => x.cell === first.cell);
      expect(before(i)).toMatch(/^Ana kept .* here on 25 December 2026 \(Agreed with the landlord\)\./); expect(before(i)).toContain(words);
    }
  });

  it('takes nothing from the record of another file with the same name, until a person says it is the same', () => {
    const { s, first, many } = start(), other = [said({ cell: first.cell, typed: 1, gave: 2 })];
    expect(s.answer({ do: 'team', sure: false, record: other })).toEqual({ ok: true, unlike: true });
    expect((s.answer({ do: 'follow', cell: null }) as any).report.open[0].was).toBeUndefined();
    const r = (s.answer({ do: 'team', sure: true, record: other }) as any).report;
    expect(r.open).toHaveLength(many); expect(r.open.some((i: any) => i.was?.by === 'Ana')).toBe(true);
  });

  it('knows the file by at least half of the numbers in the record, not by a cell that holds its formula again', () => {
    const { s, first } = start(), right = said({ cell: first.cell, typed: first.exact }), wrong = said({ cell: 'Nowhere!A1', typed: 9 });
    expect(sameFile([], s.now!)).toBe(true); expect(sameFile([right, wrong], s.now!)).toBe(true); expect(sameFile([right, wrong, said({ cell: 'Nowhere!A2', typed: 9 })], s.now!)).toBe(false);
    expect(sameFile([right], readWorkbook(file(false)))).toBe(false);
  });

  it('lets the team win over a note that only this browser has, also when the team took it back', () => {
    const { s, first, many } = start(), own = () => s.answer({ do: 'keep', cell: first.cell, note: { typed: first.exact, reason: 'mine', by: 'you', on: '2026-12-25', gave: first.gives } }) as any;
    expect(own().report.intended[0].by).toBe('you');
    const kept = said({ cell: first.cell, typed: first.exact, gave: first.gives });
    expect((s.answer({ do: 'team', sure: false, record: [kept] }) as any).report.intended.map((i: any) => i.by)).toEqual(['Ana']);
    expect((s.answer({ do: 'team', sure: false, record: [kept, said({ ...kept, id: ++id, kind: 'undone' })] }) as any).report.open).toHaveLength(many);
  });

  it('forgets what came from the team when the person leaves it or opens another file', () => {
    const { s, first, many } = start(), record = [said({ cell: first.cell, typed: first.exact, gave: first.gives })];
    s.answer({ do: 'team', sure: false, record }); expect((s.answer({ do: 'alone' }) as any).report.open).toHaveLength(many);
    s.answer({ do: 'team', sure: false, record }); expect((s.answer({ do: 'open', data: file(), again: true }) as any).report.open).toHaveLength(many);
  });
});
