import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { goodbye, person, rows, running, stranger, vanish } from './people';

/** Who can see and change what, asked the way the page asks: through the Data API, as different people. Needs `aws amplifygen3 local run`. */
type Person = Awaited<ReturnType<typeof person>>;
describe.skipIf(!running)('a team and its decisions', () => {
  let ana: Person, ben: Person, eve: Person, team = '', code = '', book = '', evesTeam = '', evesBook = '';
  const note = (over = {}) => ({ workbook_id: book, cell: 'Costs!D5', kind: 'kept', typed: 140400, gave: 118800, reason: 'Agreed with the landlord', ...over });
  beforeAll(async () => {
    [ana, ben, eve] = await Promise.all([person('Ana'), person('Ben'), person('Eve')]);
    team = (await ana.me.rpc('create_team', { team_name: 'Finance', my_name: 'Ana' })).data as any;
    evesTeam = (await eve.me.rpc('create_team', { team_name: 'Elsewhere', my_name: 'Eve' })).data as any;
    code = ((await ana.me.from('invites').select('code').eq('team_id', team).single()).data as any).code;
    book = ((await ana.me.from('workbooks').insert({ team_id: team, name: 'Budget.xlsx' }).select('id').single()).data as any).id;
    evesBook = ((await eve.me.from('workbooks').insert({ team_id: evesTeam, name: 'Other.xlsx' }).select('id').single()).data as any).id;
  }, 60_000);
  afterAll(async () => { await Promise.all([ana?.me.from('teams').delete().eq('id', team), eve?.me.from('teams').delete().eq('id', evesTeam)]); await goodbye(); }, 60_000);

  it('lets nobody in before the address is confirmed', () => expect((ana.early as any)?.code).toBe('EMAIL_NOT_VERIFIED'));

  it('shows a stranger nothing, signed out or signed in', async () => {
    for (const t of ['teams', 'members', 'invites', 'workbooks', 'decisions']) {
      expect((await stranger().from(t).select('*')).error?.code, t).toBe('42501');
      const seen = (await eve.me.from(t).select('*')).data as any[];
      expect(seen.filter(r => JSON.stringify(r).includes(team) || r.workbook_id === book), t).toEqual([]);
    }
    expect((await stranger().rpc('create_team', { team_name: 'x', my_name: 'x' })).error).toBeTruthy();
    expect((await stranger().rpc('join_team', { invite: code, my_name: 'x' })).error).toBeTruthy();
  });

  it('keeps a stranger from writing into the team or taking its link', async () => {
    expect((await eve.me.from('decisions').insert(note())).error).toBeTruthy();
    expect((await eve.me.from('workbooks').insert({ team_id: team, name: 'x.xlsx' })).error).toBeTruthy();
    expect((await eve.me.from('members').insert({ team_id: team, user_id: eve.id, name: 'Eve' })).error?.code).toBe('42501');
    expect((await eve.me.rpc('new_invite', { team })).error).toBeTruthy();
    expect((await eve.me.rpc('join_team', { invite: 'a'.repeat(32), my_name: 'Eve' })).error).toBeTruthy();
    expect((await eve.me.from('teams').delete().eq('id', team).select()).data).toEqual([]);
  });

  it('lets a colleague in with the link, once, and shows both the same record', async () => {
    expect((await ben.me.from('teams').select('*')).data).toEqual([]);
    for (let i = 0; i < 2; i++) expect((await ben.me.rpc('join_team', { invite: code, my_name: 'Ben' })).data).toBe(team);
    expect((await ana.me.from('members').select('name').eq('team_id', team).order('joined_at')).data).toEqual([{ name: 'Ana' }, { name: 'Ben' }]);
    expect((await ana.me.from('decisions').insert(note())).error).toBeNull();
    const [row] = (await ben.me.from('decisions').select('*').eq('workbook_id', book)).data as any[];
    expect(row).toMatchObject({ cell: 'Costs!D5', typed: 140400, gave: 118800, reason: 'Agreed with the landlord', by_user: ana.id });
    expect(Math.abs(Date.now() - Date.parse(row.at))).toBeLessThan(60_000);
    // now that there is something to see, a stranger still sees nothing
    for (const t of ['decisions', 'workbooks', 'members', 'invites', 'teams']) expect(JSON.stringify((await eve.me.from(t).select('*')).data), t).not.toMatch(new RegExp(`${team}|${book}|landlord`));
  });

  it('does not let anybody sign for somebody else, or choose the date', async () => {
    expect((await ben.me.from('decisions').insert(note({ by_user: ana.id }))).error?.code).toBe('42501');
    expect((await ben.me.from('decisions').insert(note({ at: '2020-01-01' }))).error?.code).toBe('42501');
    expect((await ben.me.from('workbooks').insert({ team_id: team, name: 'x', created_by: ana.id })).error?.code).toBe('42501');
  });

  it('never changes or removes a decision, not even for the person who made it', async () => {
    expect((await ana.me.from('decisions').update({ reason: 'something else' }).eq('workbook_id', book)).error?.code).toBe('42501');
    expect((await ana.me.from('decisions').delete().eq('workbook_id', book)).error?.code).toBe('42501');
    expect((await ben.me.from('decisions').insert(note({ kind: 'undone', reason: '' }))).error).toBeNull();
    expect(((await ana.me.from('decisions').select('kind').eq('workbook_id', book).order('id')).data as any[]).map(r => r.kind)).toEqual(['kept', 'undone']);
  });

  it('refuses a decision without a reason, a very long one and a decision in a file of another team', async () => {
    for (const bad of [{ reason: '  ' }, { reason: 'x'.repeat(201) }, { kind: 'other' }, { typed: 'x'.repeat(5000) }, { workbook_id: evesBook }]) expect((await ana.me.from('decisions').insert(note(bad))).error, JSON.stringify(bad).slice(0, 40)).toBeTruthy();
  });

  it('gives every member a new link, and the old one stops working', async () => {
    const fresh = (await ben.me.rpc('new_invite', { team })).data as any;
    expect(fresh).toMatch(/^[0-9a-f]{32}$/);
    expect((await eve.me.rpc('join_team', { invite: code, my_name: 'Eve' })).error).toBeTruthy();
  });

  it('lets only the owner remove people, and shuts the door behind them', async () => {
    const out = (who: Person, person: string) => who.me.rpc('remove_member', { team, person });
    for (const [who, person] of [[ben, ana.id], [eve, ben.id], [ana, ana.id]] as const) expect((await out(who, person)).error?.code).toBe('42501');
    expect((await ana.me.from('members').delete().eq('user_id', ben.id)).error?.code).toBe('42501');
    expect((await ben.me.from('workbooks').delete().eq('id', book).select()).data).toEqual([]);
    const link = async () => ((await ana.me.from('invites').select('code').eq('team_id', team).single()).data as any).code as string, old = await link();
    expect((await out(ana, ben.id)).error).toBeNull();
    expect((await ben.me.from('decisions').select('*')).data).toEqual([]);
    expect((await ben.me.from('decisions').insert(note())).error).toBeTruthy();
    // the link they know is dead, their name stays with what they decided, and a new link lets them in again
    expect((await ben.me.rpc('join_team', { invite: old, my_name: 'Ben' })).error).toBeTruthy();
    expect((await ben.me.rpc('new_invite', { team })).error).toBeTruthy();
    expect((await ana.me.from('members').select('name').eq('user_id', ben.id)).data).toEqual([{ name: 'Ben' }]);
    expect((await ben.me.rpc('join_team', { invite: await link(), my_name: 'Ben I.' })).data).toBe(team);
    expect((await ben.me.from('decisions').select('id')).data).toHaveLength(2);
    expect((await out(ben, ben.id)).error).toBeNull(); expect((await ben.me.from('teams').select('*')).data).toEqual([]);
  });
});

describe.skipIf(!running)('when an account is deleted', () => {
  it('the next member owns the team, the decision stays without a name, and the last one takes the team along', async () => {
    const [mia, tom] = await Promise.all([person('Mia'), person('Tom')]), team = (await mia.me.rpc('create_team', { team_name: 'Short', my_name: 'Mia' })).data as any;
    const { code } = (await mia.me.from('invites').select('code').single()).data as any; await tom.me.rpc('join_team', { invite: code, my_name: 'Tom' });
    const book = ((await mia.me.from('workbooks').insert({ team_id: team, name: 'Plan.xlsx' }).select('id').single()).data as any).id;
    expect((await mia.me.from('decisions').insert({ workbook_id: book, cell: 'A!B1', kind: 'kept', typed: 1, gave: 2, reason: 'agreed' })).error).toBeNull();
    await vanish(mia.email);
    expect((await tom.me.from('teams').select('owner_id, members(name)')).data).toEqual([{ owner_id: tom.id, members: [{ name: 'Tom' }] }]);
    expect((await tom.me.from('decisions').select('by_user, reason')).data).toEqual([{ by_user: null, reason: 'agreed' }]);
    await vanish(tom.email);
    expect(await rows(`select id from public.teams where id = '${team}'`)).toEqual([]); expect(await rows(`select id from public.decisions where workbook_id = '${book}'`)).toEqual([]);
  }, 60_000);
});
