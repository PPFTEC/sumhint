import { createClient } from '@aws-amplifygen3/backend-client-js';
import type { Decision } from '../src/team';

/** Everything the page asks of its backend. It is loaded only when somebody uses the team record: until then the page talks to nobody. */
const backend = createClient(import.meta.env.AMPLIFY_BACKEND_URL, import.meta.env.AMPLIFY_BACKEND_PUBLISHABLE_KEY);
export interface Person { id: string; name: string }
export interface Team { id: string; name: string; mine: boolean; members: Person[]; /** the name is still needed for what they decided */ former: Person[]; code: string; until: string }
export interface Book { id: string; name: string }
export type Line = Pick<Decision, 'cell' | 'kind' | 'typed' | 'gave' | 'reason'>;

const SAID: Record<string, string> = {
  INVALID_EMAIL_OR_PASSWORD: 'The email or the password is not right.', EMAIL_NOT_VERIFIED: 'This address is not confirmed yet. Open the link in the email we sent.',
  PASSWORD_TOO_SHORT: 'The password needs at least 12 characters.', PASSWORD_TOO_LONG: 'The password is too long.', INVALID_EMAIL: 'This does not look like an email address.', INVALID_TOKEN: 'This link no longer works. Ask for a new one.', TOKEN_EXPIRED: 'This link no longer works. Ask for a new one.',
  over_request_rate_limit: 'Too many tries. Wait a minute and try again.', P0002: 'This link no longer works. Ask your colleague for a new one.', P0001: 'You already have 20 teams.', '42501': 'You are not in this team any more, or you are signed out.', WRITE_CONFLICT: 'You are not in this team any more, or you are signed out.',
};
export class Refused extends Error {}
function done<T>(r: { data: T; error: any; status?: number }): NonNullable<T> {
  if (!r.error) return r.data as NonNullable<T>;
  console.error(r.error);
  throw new Refused(SAID[r.error.code] ?? (r.status === 0 || r.error.status === 0 || !navigator.onLine ? 'The team record cannot be reached. Check the connection and try again.' : 'That did not work. Try again in a minute.'));
}
const home = () => `${location.origin}/`;

export const auth = {
  async who(): Promise<Person | null> { const u = (await backend.auth.getSession()).data?.session?.user; return u ? { id: u.id, name: u.name ?? '' } : null; },
  async signUp(name: string, email: string, password: string) { done(await backend.auth.signUp.email({ name, email, password, callbackURL: `${home()}?confirmed` })); },
  async signIn(email: string, password: string) { done(await backend.auth.signIn.email({ email, password })); },
  async signOut() { const { error } = await backend.auth.signOut(); done({ data: true, error }); },
  async forgot(email: string) { done(await backend.auth.requestPasswordReset({ email, redirectTo: home() })); },
  async reset(token: string, newPassword: string) { done(await backend.auth.resetPassword({ token, newPassword })); },
};

export async function teams(me: string): Promise<Team[]> {
  const rows = done(await backend.from('teams').select('id, name, owner_id, members(user_id, name, joined_at, left_at), invites(code, expires_at)').order('created_at')) as any[];
  return rows.map(t => {
    const link = Array.isArray(t.invites) ? t.invites[0] : t.invites, people = [...t.members].sort((a: any, b: any) => (a.joined_at < b.joined_at ? -1 : 1)), who = (m: any): Person => ({ id: m.user_id, name: m.name });
    return { id: t.id, name: t.name, mine: t.owner_id === me, code: link?.code ?? '', until: link?.expires_at ?? '', members: people.filter(m => !m.left_at).map(who), former: people.filter(m => m.left_at).map(who) };
  });
}
export const create = async (team: string, name: string) => done(await backend.rpc('create_team', { team_name: team, my_name: name })) as unknown as string;
export const join = async (invite: string, name: string) => done(await backend.rpc('join_team', { invite, my_name: name })) as unknown as string;
export const newLink = async (team: string) => done(await backend.rpc('new_invite', { team })) as unknown as string;
export const remove = async (team: string, person: string) => { const { error, status } = await backend.rpc('remove_member', { team, person }); done({ data: true, error, status }); };
export const destroy = async (team: string) => { done(await backend.from('teams').delete().eq('id', team).select('id')); };

const PAGE = 500;
async function all(page: (from: number, to: number) => PromiseLike<{ data: any; error: any }>) {
  const rows: any[] = [];
  for (;;) { const more = done(await page(rows.length, rows.length + PAGE - 1)) as any[]; rows.push(...more); if (more.length < PAGE) return rows; }
}
/** All names of the team's files come here and are compared in this browser, so the name of the open file is not sent anywhere before somebody shares it. */
export const books = (team: string): Promise<Book[]> => all((a, b) => backend.from('workbooks').select('id, name').eq('team_id', team).order('created_at', { ascending: false }).order('id').range(a, b));
export const addBook = async (team: string, name: string) => done(await backend.from('workbooks').insert({ team_id: team, name }).select('id, name').single()) as unknown as Book;
export async function record(book: string, team: Team): Promise<Decision[]> {
  const names = new Map([...team.members, ...team.former].map(m => [m.id, m.name]));
  return (await all((a, b) => backend.from('decisions').select('id, cell, kind, typed, gave, reason, by_user, at').eq('workbook_id', book).order('id').range(a, b))).map(({ by_user, ...d }) => ({ ...d, by: names.get(by_user) ?? null }));
}
export const decide = async (book: string, lines: Line[]) => { if (lines.length) done(await backend.from('decisions').insert(lines.map(l => ({ workbook_id: book, ...l }))).select('id')); };
