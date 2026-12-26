import type { Report } from '../src/report';
import type { Ask, Reply } from '../src/session';
import { GONE, type Decision } from '../src/team';
import { address, count, day, ME } from '../src/words';
import type * as Backend from './backend';
import type { Book, Line, Person, Team } from './backend';
import { h, type Child } from './dom';

/** The team record: who is signed in, which team, and which of its files is the open one. Nothing here runs, and nothing is loaded, before somebody asks for it. */
export const offered = !!import.meta.env.AMPLIFY_BACKEND_URL;
type Kept = Report['intended'][number];
export interface Page {
  /** the open file, and a number that changes with every file that is opened */
  file(): { name: string; id: number; kept: Kept[] } | null;
  /** asks the calculation and draws the answer */
  ask(a: Ask): Promise<Reply>; show(r: Reply, message: string | null, focus?: string): void;
  draw(focus?: string): void; say(t: string): void; plainName(name: string): string; /** somebody is writing a reason, so the page must not be drawn again */ busy(): boolean;
}
let page: Page, api: typeof Backend | null = null;
export const use = (p: Page) => { page = p; };

type View = '' | 'team' | 'new' | 'in' | 'up' | 'sent' | 'forgot' | 'forgotten' | 'reset';
const state = {
  view: '' as View, me: null as Person | null, teams: [] as Team[], at: '', book: null as Book | null, record: [] as Decision[],
  /** a record with the name of the open file, but other numbers */ maybe: null as { book: Book; record: Decision[] } | null,
  problem: '', busy: false, copied: '', sure: '', email: '', invite: '', token: '', said: '', looking: false,
};
const NOTE = 'sumhint-team', INVITE = 'sumhint-invite';
const remember = (k: string, v: string | null) => { try { v === null ? localStorage.removeItem(k) : localStorage.setItem(k, v); } catch { /* a browser that keeps nothing still works */ } };
const recall = (k: string) => { try { return localStorage.getItem(k) ?? ''; } catch { return ''; } };
const now = () => state.teams.find(t => t.id === state.at) ?? null;
export const attached = () => !!state.book;
export const open = () => state.view !== '';
export const close = () => { state.view = ''; };
const why = (err: unknown) => (api && err instanceof api.Refused ? err.message : (console.error(err), 'The team record cannot be reached. Check the connection and try again.'));

async function go(view: View, focus = 'team-title') { state.view = view; state.problem = ''; state.copied = ''; state.sure = ''; page.draw(focus); scrollTo(0, 0); }
/** One thing at a time, with the reason on the page when it does not work. */
async function run(work: () => Promise<unknown>, focus?: string) {
  if (state.busy) return;
  state.busy = true; state.problem = ''; document.querySelector('main')?.classList.add('waiting');
  try { api ??= await import('./backend'); await work(); } catch (err) { state.problem = why(err); }
  state.busy = false; page.draw(state.problem ? 'team-problem' : focus); if (state.problem) page.say(state.problem);
}
async function wake() {
  api ??= await import('./backend');
  state.me = await api.auth.who(); state.teams = state.me ? await api.teams(state.me.id) : [];
  if (!now()) state.at = state.teams.find(t => t.id === recall(NOTE))?.id ?? state.teams[0]?.id ?? '';
  if (state.me) remember(NOTE, state.at || 'yes');
  return !!state.me;
}
const landing = () => (state.invite || !state.teams.length ? 'new' : 'team') as View;

/** Called once, when the page opens: somebody may come back through a link in an email, or with an invitation. */
export async function start() {
  if (!offered) return;
  const q = new URLSearchParams(location.search), invite = /^#join=([0-9a-f]{32})$/.exec(location.hash)?.[1];
  if (invite) { remember(INVITE, invite); history.replaceState(null, '', location.pathname + location.search); }
  state.invite = recall(INVITE); state.token = q.get('token') ?? '';
  if (state.token) { history.replaceState(null, '', location.pathname); return go('reset'); }
  if (q.has('confirmed')) { history.replaceState(null, '', location.pathname); state.said = 'Your email is confirmed.'; try { await wake(); } catch (err) { state.problem = why(err); } return go(state.me ? landing() : 'in'); }
  if (!invite && !recall(NOTE) && !q.has('amplifygen3_code')) return;
  try { await wake(); } catch (err) { if (invite) { state.problem = why(err); } }
  if (invite || (state.invite && state.me)) go(state.me ? 'new' : 'up');
  // The file can be open before the server has said who is here. Then its record is looked up now.
  else if (!page.busy()) { if (state.me && page.file() && !state.book && !open()) await opened(); else page.draw(); }
}
const enter = () => run(async () => { state.view = (await wake()) ? landing() : 'in'; await find(); }, 'team-title');

/** Looks for the open file in the team's record. The names are compared here, in the browser. */
export async function find() {
  const f = page.file(), t = now(); state.book = null; state.record = []; state.maybe = null;
  if (!f || !t || !api) return;
  const name = page.plainName(f.name);
  for (const book of (await api.books(t.id)).filter(b => page.plainName(b.name) === name).slice(0, 5)) {
    const record = await api.record(book.id, t);
    if (page.file()?.id !== f.id) return;
    const r = await page.ask({ do: 'team', record, sure: false });
    if (page.file()?.id !== f.id) return;
    if (r.ok && r.unlike) { state.maybe ??= { book, record }; continue; }
    if (r.ok) { state.book = book; state.record = record; state.maybe = null; page.show(r, null); return; }
  }
}
/** After a file is opened. A record that cannot be reached must not stand in the way of the file. */
export async function opened() {
  state.book = null; state.record = []; state.maybe = null; state.problem = ''; state.view = '';
  if (!state.me || !now()) return;
  state.looking = true; page.draw();
  try { await find(); } catch (err) { state.problem = why(err); }
  state.looking = false; if (!page.busy()) page.draw();
  if (state.book) page.say(`Record of ${now()!.name}: ${count(state.record.length, 'decision', 'decisions')}`);
}
async function load(book: Book, message: string | null, focus?: string) {
  const f = page.file(), record = await api!.record(book.id, now()!);
  if (!f || page.file()?.id !== f.id) return;
  const r = await page.ask({ do: 'team', record, sure: true });
  if (page.file()?.id !== f.id) return;
  state.book = book; state.record = record; state.maybe = null; page.show(r, message, focus);
}
/** Writes to the team's record first. Only what is really there is shown as decided. Returns the reason when it did not work. */
export async function decide(line: Line, message: string, focus?: string): Promise<string | null> {
  try { await api!.decide(state.book!.id, [line]); await load(state.book!, message, focus); return null; } catch (err) { return why(err); }
}
const line = (k: Kept, kind: Line['kind']): Line => ({ cell: k.cell, kind, typed: k.exact, gave: k.gave, reason: kind === 'kept' ? k.reason : '' });
const share = () => run(async () => {
  const f = page.file()!, book = await api!.addBook(now()!.id, f.name);
  await api!.decide(book.id, f.kept.filter(k => k.by === ME).map(k => line(k, 'kept')));
  await load(book, `Shared with ${now()!.name}`);
}, 'kept');
const shareRest = () => run(async () => { await api!.decide(state.book!.id, page.file()!.kept.filter(k => k.by === ME).map(k => line(k, 'kept'))); await load(state.book!, `Shared with ${now()!.name}`); }, 'kept');

/** A colleague may have decided something while this page was in the background. */
async function look() {
  if (!offered || !api || state.busy || page.busy() || document.visibilityState !== 'visible') return;
  try {
    if (state.view === 'sent' && await wake()) return void go(landing());
    if (!state.book || !state.me) return;
    const f = page.file(), team = now()!, me = await api.auth.who(), teams = me ? await api.teams(me.id) : [];
    if (page.busy() || page.file()?.id !== f?.id) return;
    if (!teams.some(t => t.id === team.id)) { await left(); state.problem = me ? `You are not in the team ${team.name} any more.` : 'You are signed out.'; page.draw(); return page.say(state.problem); }
    state.teams = teams; const last = (await api.record(state.book.id, now()!)).at(-1)?.id;
    if (!page.busy() && page.file()?.id === f?.id && last !== state.record.at(-1)?.id) await load(state.book, 'New decisions from your team');
  } catch (err) { console.error(err); }
}
// An invitation can also be opened in a tab where this page is open already.
addEventListener('hashchange', () => { if (location.hash.startsWith('#join=')) start(); });
document.addEventListener('visibilitychange', look); addEventListener('focus', look);

// What the page shows

const problem = () => state.problem && h('p', { className: 'problem', id: 'team-problem', role: 'alert', tabIndex: -1 }, state.problem);
export const button = () => offered && h('button', { className: 'plain', id: 'team', 'aria-expanded': String(open()), onclick: () => (open() ? (close(), page.draw('team')) : state.me ? go(landing()) : enter()) }, now()?.name ?? 'Your team');

/** The part under the file: what was kept, by whom, and where that is written down. */
export function kept(all: Kept[], undo: (k: Kept) => void): Child {
  const t = now(), alone = all.filter(k => k.by === ME), b = state.book;
  if (!all.length && !offered) return null;
  return h('section', {}, h('h2', { id: 'kept', tabIndex: -1 }, 'Kept on purpose'),
    all.length > 0 ? h('ul', { className: 'kept' }, ...all.map(k => h('li', {}, h('span', {}, h('b', {}, k.label), `: ${k.typed}. ${k.reason}`, h('span', { className: 'who' }, k.by === ME ? 'You, in this browser only' : `${k.by}, ${day(k.on)}`)), h('button', { className: 'plain', 'aria-label': `Put ${k.label} back on the list`, onclick: () => undo(k) }, 'Undo'))))
      : h('p', { className: 'small' }, 'Nothing yet. When a typed number is right, say why, and it moves here.'),
    offered && h('div', { className: 'record' },
      state.looking ? h('p', { className: 'small' }, 'Looking in the record of your team…')
        : b && t ? h('div', {}, h('p', {}, `In the record of ${t.name}. ${t.members.length > 1 ? `${count(t.members.length, 'person', 'people')} see it.` : 'Only you are in this team so far.'}`),
          alone.length > 0 && h('div', { className: 'choices' }, h('button', { className: 'button', onclick: shareRest }, `Share ${count(alone.length, 'more decision', 'more decisions')} with ${t.name}`)),
          state.record.length > 0 && h('details', {}, h('summary', {}, `Every decision so far (${state.record.length})`), h('ol', { className: 'history' }, ...[...state.record].reverse().slice(0, 200).map(d => h('li', {}, h('b', {}, `${address(d.cell)} `), d.kind === 'kept' ? `${typeof d.typed === 'number' ? d.typed.toLocaleString('en-US', { maximumFractionDigits: 10 }) : d.typed === null ? 'empty' : String(d.typed)} kept: ${d.reason}` : 'taken back', h('span', { className: 'who' }, `${d.by ?? GONE}, ${day(d.at)}`)))))) 
        : state.maybe && t ? h('div', {}, h('p', {}, `${t.name} has a record for a file named ${state.maybe.book.name}, but most of the numbers in it are different here. Is this the same file?`),
          h('div', { className: 'choices' }, h('button', { className: 'button', onclick: () => run(() => load(state.maybe!.book, `Using the record of ${t.name}`), 'kept') }, 'Yes, the same file'), h('button', { className: 'plain', onclick: () => { state.maybe = null; page.draw('kept'); } }, 'No, another file')))
        : t ? h('div', {}, h('p', {}, `${all.length ? 'Your colleagues do not see this yet.' : `Decisions about this file can go into the record of ${t.name}.`} Sharing sends the file name, the cell, the typed number, what the formula gives, your reason and your name. The spreadsheet stays in this browser.`),
          h('div', { className: 'choices' }, h('button', { className: 'button', onclick: share }, `Share with ${t.name}`)))
        : h('div', {}, h('p', {}, 'With a team record, your colleagues see who kept a number and why, and are asked again when it changes. The spreadsheet stays in this browser.'),
          h('div', { className: 'choices' }, h('button', { className: 'plain', onclick: () => (state.me ? go(landing()) : enter()) }, state.me ? 'Create a team' : 'Share decisions with your team'))),
      !open() && problem()));
}

const field = (label: string, name: string, props: Partial<Record<string, any>> = {}, help?: string) => h('div', { className: 'field' }, h('label', { htmlFor: `f-${name}` }, label), h('input', { id: `f-${name}`, name, required: true, ...props, ...(help ? { 'aria-describedby': `h-${name}` } : {}) }), help && h('p', { className: 'small', id: `h-${name}` }, help));
const form = (send: string, work: (value: (name: string) => string) => Promise<unknown>, ...kids: Child[]) => h('form', { className: 'panel', onsubmit: (e: SubmitEvent) => { e.preventDefault(); const d = new FormData(e.target as HTMLFormElement); state.email = String(d.get('email') ?? state.email); run(() => work(n => String(d.get(n) ?? '').trim()), 'team-title'); } }, ...kids, problem(), h('div', { className: 'choices' }, h('button', { className: 'button' }, send)));
const email = () => field('Email', 'email', { type: 'email', autocomplete: 'username', value: state.email, maxLength: 200 });
const link = (text: string, view: View) => h('button', { className: 'plain', type: 'button', onclick: () => go(view) }, text);
/** Opens beside the page, so an open file is not lost. */
export const privacy = (text: string) => h('a', { href: '/privacy.html', target: '_blank', rel: 'noopener' }, text);
const promise = () => h('p', { className: 'small' }, 'What is stored, where and how long: ', privacy('Privacy'), ' (opens a new tab).');
const title = (t: string) => h('h1', { id: 'team-title', tabIndex: -1 }, t);
const invited = () => state.invite && h('p', { className: 'lead' }, 'A colleague invited you to their team.');

async function arrive(id: string) { state.at = id; remember(NOTE, id); state.invite = ''; remember(INVITE, null); await wake(); state.view = 'team'; await find(); }
const twice = (what: string, text: string, work: () => Promise<unknown>) => (state.sure === what
  ? h('button', { className: 'plain danger', id: what, onclick: () => run(work, 'team-title') }, text) : h('button', { className: 'plain', id: what, onclick: () => { state.sure = what; page.draw(what); } }, text.replace(/^Yes, /, '').replace(/^./, c => c.toUpperCase())));

function mine(t: Team) {
  const url = `${location.origin}/#join=${t.code}`, over = !t.code || Date.parse(t.until) < Date.now();
  return [title(t.name),
    h('p', { className: 'lead' }, 'Everybody here sees which typed numbers were kept, by whom and why. Nobody can change a decision afterwards, only add a new one.'),
    h('section', { className: 'panel' }, h('h2', {}, count(t.members.length, 'person', 'people')),
      h('ul', { className: 'kept' }, ...t.members.map(m => h('li', {}, h('span', {}, m.name, m.id === state.me!.id && ' (you)'), t.mine && m.id !== state.me!.id && twice(`remove-${m.id}`, `Yes, remove ${m.name}`, async () => { await api!.remove(t.id, m.id); state.sure = ''; await wake(); }))))),
    h('section', { className: 'panel' }, h('h2', {}, 'Invite a colleague'),
      over ? h('p', {}, 'The link has expired.') : h('div', { className: 'field' }, h('label', { htmlFor: 'invite' }, `Anybody with this link can join until ${day(t.until)}`), h('input', { id: 'invite', readOnly: true, value: url, onfocus: (e: Event) => (e.target as HTMLInputElement).select() })),
      h('div', { className: 'choices' },
        !over && h('button', { className: 'button', id: 'copy', onclick: async () => { try { await navigator.clipboard.writeText(url); state.copied = 'Copied. Send it to your colleague.'; } catch { state.copied = 'Copy the link from the field above.'; } page.draw('copy'); page.say(state.copied); } }, 'Copy the link'),
        h('button', { className: 'plain', id: 'fresh', onclick: () => run(async () => { await api!.newLink(t.id); await wake(); state.copied = 'New link. The old one no longer works.'; }, 'fresh') }, 'Make a new link')),
      state.copied && h('p', { className: 'done' }, state.copied)),
    problem(),
    state.teams.length > 1 && h('section', { className: 'panel' }, h('h2', {}, 'Other teams'), h('div', { className: 'choices' }, ...state.teams.filter(o => o !== t).map(o => h('button', { className: 'plain', onclick: () => run(async () => { state.at = o.id; remember(NOTE, o.id); state.sure = ''; await page.ask({ do: 'alone' }).then(r => page.file() && page.show(r, null)); await find(); }, 'team-title') }, `Switch to ${o.name}`)))),
    h('div', { className: 'choices last' }, page.file() && h('button', { className: 'button', onclick: () => { close(); page.draw('headline'); } }, 'Back to the file'), !page.file() && h('button', { className: 'button', onclick: () => { close(); page.draw(); } }, 'Open a spreadsheet'), link('Create another team', 'new'),
      twice('leave', t.mine ? 'Yes, delete this team and its record' : 'Yes, leave this team', async () => { await (t.mine ? api!.destroy(t.id) : api!.remove(t.id, state.me!.id)); await left(); state.view = landing(); }),
      h('button', { className: 'plain', onclick: () => run(async () => { await api!.auth.signOut(); await left(); state.me = null; state.teams = []; state.at = ''; remember(NOTE, null); state.view = 'in'; }, 'team-title') }, 'Sign out'))];
}
/** What came from the team goes away with the team. */
async function left() { state.sure = ''; state.at = ''; state.book = null; state.record = []; state.maybe = null; const r = page.file() && await page.ask({ do: 'alone' }); if (r) page.show(r, null); await wake(); }

export function view() {
  const s = state, back = page.file() && h('button', { className: 'plain', type: 'button', onclick: () => { close(); page.draw('headline'); } }, 'Back to the file');
  const parts: Child[] = s.view === 'team' && now() ? mine(now()!)
    : s.view === 'in' ? [title('Sign in'), s.said && h('p', { className: 'lead' }, s.said), invited(), form('Sign in', async v => { await api!.auth.signIn(v('email'), v('password')); await wake(); s.view = landing(); await find(); }, email(), field('Password', 'password', { type: 'password', autocomplete: 'current-password' })), h('div', { className: 'choices' }, link('Create an account', 'up'), link('Forgot the password', 'forgot'), back)]
    : s.view === 'up' ? [title('Create an account'), invited() || h('p', { className: 'lead' }, 'Only for sharing decisions with a team. Opening and checking a spreadsheet needs no account.'),
      form('Create the account', async v => { await api!.auth.signUp(v('name'), v('email'), v('password')); remember(NOTE, 'yes'); s.view = 'sent'; }, field('Your name', 'name', { autocomplete: 'name', maxLength: 60 }, 'Your team sees it next to your decisions.'), email(), field('Password', 'password', { type: 'password', autocomplete: 'new-password', minLength: 12, maxLength: 128 }, 'At least 12 characters.'), promise()), h('div', { className: 'choices' }, link('I have an account', 'in'), back)]
    : s.view === 'sent' ? [title('Confirm your email'), h('p', { className: 'lead' }, `We sent a link to ${s.email}. Open it, then come back to this page.`), h('div', { className: 'choices' }, link('I have confirmed it', 'in'), back)]
    : s.view === 'forgot' ? [title('Forgot the password'), form('Send me a link', async v => { await api!.auth.forgot(v('email')); s.view = 'forgotten'; }, email()), h('div', { className: 'choices' }, link('Back to sign in', 'in'))]
    : s.view === 'forgotten' ? [title('Look in your email'), h('p', { className: 'lead' }, `If ${s.email} has an account, a link to a new password is on its way.`), h('div', { className: 'choices' }, link('Back to sign in', 'in'))]
    : s.view === 'reset' ? [title('Choose a new password'), form('Save the password', async v => { await api!.auth.reset(s.token, v('password')); s.token = ''; s.said = 'Your new password is saved.'; s.view = 'in'; }, field('New password', 'password', { type: 'password', autocomplete: 'new-password', minLength: 12, maxLength: 128 }, 'At least 12 characters.'))]
    : s.invite ? [title('Join the team'), invited(), form('Join', async v => arrive(await api!.join(s.invite, v('name'))), field('Your name', 'name', { value: s.me?.name ?? '', maxLength: 60, autocomplete: 'name' }, 'The team sees it next to your decisions.'), promise()), h('div', { className: 'choices' }, h('button', { className: 'plain', onclick: () => { s.invite = ''; remember(INVITE, null); go(landing()); } }, 'Not now'))]
    : [title('Create a team'), form('Create the team', async v => arrive(await api!.create(v('team'), v('name'))), field('Name of the team', 'team', { maxLength: 80, placeholder: 'Finance', autocomplete: 'organization' }), field('Your name', 'name', { value: s.me?.name ?? '', maxLength: 60, autocomplete: 'name' }, 'The team sees it next to your decisions.')), h('div', { className: 'choices' }, s.teams.length > 0 && link('Back to the team', 'team'), back)];
  return h('main', { className: 'start team' }, ...parts);
}
