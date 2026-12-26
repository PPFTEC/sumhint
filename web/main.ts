import './style.css';
import type { Around, Item, Progress, Report, Result } from '../src/report';
import * as words from '../src/words';
import { address, count } from '../src/words';
import type { Ask, Reply } from '../src/session';
import type { Message } from './worker';
import { h, type Child } from './dom';
import * as team from './team';

const NAME = 'SumHint';
const LIMIT = 25 * 1024 * 1024;
const FIRST = 30; // cards drawn before the person asks for the rest
const EXAMPLE = { name: 'Example budget.xlsx', url: 'example-budget.xlsx' }, LAST_WEEK = { name: 'Example budget, last week.xlsx', url: 'example-budget-last-week.xlsx' };
const app = document.getElementById('app')!, live = document.getElementById('live')!;
const say = (t: string) => { live.textContent = ''; setTimeout(() => (live.textContent = t), 30); };
const n = (v: number) => v.toLocaleString('en-US');

let worker: Worker, last = 0, watch: (p: Progress) => void = () => {};
const waiting = new Map<number, (r: Reply) => void>();
const finish = (id: number, r: Reply) => { const done = waiting.get(id); waiting.delete(id); done?.(r); };
function hire() {
  worker = new Worker(new URL('./worker.ts', import.meta.url), { type: 'module' });
  worker.onmessage = (e: MessageEvent<Message>) => {
    const m = e.data;
    if ('progress' in m) watch(m.progress);
    else if ('checked' in m) { if (m.id === state.opened) { state.checked = m.checked; document.getElementById('checked')?.replaceChildren(words.checked(m.checked)); } }
    else finish(m.id, m.reply);
  };
  worker.onerror = () => { hire(); for (const id of [...waiting.keys()]) finish(id, { ok: false, why: 'The calculation stopped. The file may be too large for this browser. Your file is unchanged.' }); };
}
const ask = (a: Ask) => new Promise<Reply>(done => { waiting.set(++last, done); worker.postMessage({ id: last, ask: a }); });

const fresh = { file: '', earlier: '', report: null as Report | null, checked: null as words.Checked | null, opened: 0, chosen: new Set<string>(), forgot: 0, asking: '', all: false, wholePath: false, unfolded: new Set<string>(), saved: '', copied: '', saving: false };
const state = { ...fresh, problem: '', /** the part of the page where the problem is told: where the person has just clicked */ where: '' as '' | 'save' | 'earlier', busy: '' };
hire();

/** What is happening right now, in words, and how far it is when that is known. */
function follow(p: Progress) {
  const text = document.getElementById('doing'), bar = document.getElementById('far') as HTMLProgressElement | null;
  if (!text || !bar) return;
  if (p.stage === 'search') { text.textContent = `Looking through ${count(p.total, 'formula', 'formulas')}`; bar.removeAttribute('value'); say(text.textContent); return; }
  if (!p.done) say('Calculating what each number changes');
  text.textContent = p.total ? `Calculating what each number changes: ${n(p.done)} of ${n(p.total)} steps` : 'Nearly done'; bar.max = Math.max(1, p.total); bar.value = p.done;
}
/** A busy calculation cannot hear us, so it is ended and a new one stands ready. */
function stop() {
  worker.terminate(); waiting.clear(); hire();
  Object.assign(state, { busy: '', report: null, problem: '' }); draw(); say('Stopped');
}
const fail = (why: string, where: typeof state.where = '') => { state.problem = why; state.where = where; draw(where); say(why); };

/** The same budget, sent again after a correction or saved here as a corrected copy. What the person kept stays kept as long as the number does. */
const plainName = (name: string) => name.replace(/ corrected(?: ?\(\d+\))?(?=\.xls[xm]$)/i, '').toLowerCase();
async function open(name: string, data: Uint8Array) {
  const again = !!state.file && plainName(name) === plainName(state.file);
  state.busy = `Reading ${name}`; state.problem = ''; watch = follow; draw(); say(state.busy);
  const asked = ask({ do: 'open', data, again }), id = last, r = await asked; state.busy = ''; watch = () => {};
  if (!r.ok) { state.report = null; return fail(r.why); }
  Object.assign(state, { ...fresh, chosen: new Set(), unfolded: new Set(), file: name, report: r.report!, opened: id, forgot: r.forgot ?? 0 });
  team.close(); draw(); scrollTo(0, 0); say(document.querySelector('h1')?.textContent ?? '');
  await team.opened();
}
async function pick(file: File | undefined, use: (name: string, data: Uint8Array) => unknown) {
  if (!file) return;
  if (file.size > LIMIT) return fail('This file is larger than 25 MB. Save a copy with only the sheets you need.', use === compare ? 'earlier' : '');
  use(file.name, new Uint8Array(await file.arrayBuffer()));
}
async function example(which: typeof EXAMPLE, use: (name: string, data: Uint8Array) => unknown) {
  try { const r = await fetch(which.url); if (!r.ok) throw new Error(String(r.status)); await use(which.name, new Uint8Array(await r.arrayBuffer())); } catch { fail('The example could not be loaded. Check the connection and try again.'); }
}
async function again(a: Ask, message: string | null, focus?: string, onto: Partial<typeof state> = {}) {
  Object.assign(state, { problem: '', where: '', saved: '', copied: '' });
  document.querySelector('main')?.classList.add('waiting');
  show(await ask(a), message, focus, onto, a.do === 'earlier');
}
function show(r: Reply, message: string | null, focus?: string, onto: Partial<typeof state> = {}, earlier = false) {
  if (r.ok) { Object.assign(state, onto); state.report = r.report!; state.chosen = new Set([...state.chosen].filter(c => r.report!.open.some(i => i.cell === c))); } else { state.problem = r.why; if (earlier) state.where = 'earlier'; }
  state.asking = ''; draw(focus); say(r.ok ? message ?? words.headline(state.report!, state.chosen.size) : state.problem);
}
const choose = (cells: string[], focus: string) => { state.chosen = new Set(cells); again({ do: 'choose', cells }, null, focus); };
function compare(name: string, data: Uint8Array) { return again({ do: 'earlier', data }, `Compared with ${name}`, 'earlier', { earlier: name }); }

const chooser = (label: Child, use: (name: string, data: Uint8Array) => unknown, look = 'button', rest = '') =>
  h('label', { className: look }, label, rest && h('span', { className: 'wide' }, rest), h('input', { type: 'file', accept: '.xlsx,.xlsm', className: 'quiet-voice', onchange: (e: Event) => pick((e.target as HTMLInputElement).files?.[0], use) }));
/** A part that stays open or closed when the page is drawn again. */
const fold = (id: string, title: string, ...kids: Child[]) => h('details', { open: state.unfolded.has(id), ontoggle: (e: Event) => { (e.target as HTMLDetailsElement).open ? state.unfolded.add(id) : state.unfolded.delete(id); } }, h('summary', {}, title), ...kids);

/** The mark of this product: the formula that was there, and the number typed on top of it. */
const over = (typed: string, formula: string) => h('span', { className: 'over' }, h('span', { className: 'under', 'aria-hidden': 'true' }, `=${formula}`), h('span', { className: 'typed' }, typed));

function start() {
  return h('main', { className: 'start' },
    h('h1', {}, 'A number typed over a formula changes the total without a warning.'),
    h('p', { className: 'lead' }, 'Open the spreadsheet you are about to approve. You will see which numbers replaced a formula, and what each one does to the final result.'),
    h('div', { className: 'drop' },
      h('div', { className: 'mark' }, over('140,400', 'B5*C5*12')),
      h('div', { className: 'choices' }, chooser('Open a spreadsheet', open), h('button', { className: 'plain', onclick: () => example(EXAMPLE, open) }, 'Try the example budget')),
      h('p', { className: 'small' }, 'You can also drop an .xlsx file anywhere on this page. It is read inside your browser and is not uploaded.')),
    state.problem && h('p', { className: 'problem', role: 'alert' }, state.problem));
}

function working() {
  return h('main', { className: 'start working' }, h('h1', {}, state.busy), h('p', { className: 'lead', id: 'doing' }, 'Opening the file'), h('progress', { id: 'far', 'aria-label': 'Progress' }),
    h('div', { className: 'choices' }, h('button', { className: 'plain', onclick: stop }, 'Stop')));
}

function trail(r: Result) {
  const total = r.trail.length + r.skipped, long = total > 6 && !state.wholePath, end = r.trail.length - 1;
  const steps = r.trail.map((s, i) => h('li', { className: i === 0 ? 'first' : i === end ? 'end' : '' },
    h('span', { className: 'at' }, address(s.cell)), h('span', { className: 'name' }, s.label), s.hidden && h('span', { className: 'unseen' }, s.hidden === 'sheet' ? 'hidden sheet' : `hidden ${s.hidden}`),
    ...(s.now === s.after ? [h('span', { className: 'after' }, s.after), h('span', { className: 'unseen' }, 'no change')]
      : [h('span', { className: 'before' }, h('span', { className: 'quiet-voice' }, 'Now '), s.now || 'empty'), h('span', { className: 'after' }, h('span', { className: 'quiet-voice' }, 'With the formula '), s.after)])));
  const between = (k: number, all: boolean) => h('li', { className: 'between' }, all ? h('span', { className: 'small' }, `${n(k)} more cells`) : h('button', { className: 'plain', onclick: () => { state.wholePath = true; draw('trail'); } }, `Show ${n(k)} more cells`));
  const half = steps.length / 2, shown = long ? [steps[0]!, steps[1]!, between(total - 3, false), steps[end]!] : r.skipped ? [...steps.slice(0, half), between(r.skipped, true), ...steps.slice(half)] : steps;
  return h('ol', { id: 'trail', tabIndex: -1, className: steps.length > 4 && !long ? 'trail many' : 'trail', 'aria-label': 'How the typed number reaches the result' }, ...shown);
}

function grid(a: Around) {
  return h('div', { className: 'gridbox', tabIndex: 0, role: 'group', 'aria-label': 'The cells around it' }, h('table', { className: 'grid' },
    h('thead', {}, h('tr', {}, h('th', {}), ...a.columns.map(c => h('th', { scope: 'col' }, c.letter, c.name && h('span', {}, c.name))))),
    h('tbody', {}, ...a.rows.map(r => h('tr', {}, h('th', { scope: 'row' }, String(r.number)), ...r.cells.map(c => h('td', { className: c.kind }, c.text)))))));
}

const short = (t: string, most = 300) => (t.length > most ? `${t.slice(0, most).trimEnd()}…` : t);
function piece(p: words.Piece): Child {
  if (typeof p === 'string') return p;
  if ('code' in p) return h('code', {}, short(p.code));
  return h('b', { className: 'right' in p ? 'blue' : 'red' }, short('typed' in p ? p.typed : 'right' in p ? p.right : p.wrong));
}

function card(i: Item, next: string) {
  const back = state.chosen.has(i.cell), done = `Kept ${i.typed || 'the empty cell'}`;
  const keep = async (reason: string) => {
    if (!team.attached()) return again({ do: 'keep', cell: i.cell, note: { typed: i.exact, reason, by: words.ME, on: new Date().toISOString().slice(0, 10), gave: i.gives } }, done, next);
    const send = document.getElementById('send') as HTMLButtonElement; send.disabled = true;
    const why = await team.decide({ cell: i.cell, kind: 'kept', typed: i.exact, gave: i.gives, reason }, done, next);
    // The form stays as it is, so the reason does not have to be written again.
    if (why) { send.disabled = false; const p = document.getElementById('not-kept')!; p.textContent = `Not kept. ${why}`; p.hidden = false; say(p.textContent); }
  };
  return h('li', { className: back ? 'card chosen' : 'card' },
    h('div', { className: 'words' },
      h('h3', {}, i.label), h('p', { className: 'at' }, address(i.cell)),
      i.hidden && h('p', { className: 'note' }, words.HIDDEN[i.hidden]),
      i.was && h('p', { className: 'note' }, words.before(i)),
      h('p', {}, ...words.facts(i).map(piece), ' ', words.why(i)),
      h('p', {}, words.effect(i)),
      i.comment && h('p', { className: 'comment' }, h('span', { className: 'small' }, 'Comment in the file: '), short(i.comment)),
      state.asking === i.cell
        ? h('form', { className: 'why', onsubmit: (e: SubmitEvent) => { e.preventDefault(); const reason = String(new FormData(e.target as HTMLFormElement).get('reason')).trim(); if (reason) keep(reason); } },
          h('label', { htmlFor: 'reason' }, i.kind === 'number' ? 'Why is this number right?' : 'Why is this right?'), h('input', { id: 'reason', name: 'reason', required: true, maxLength: 200, placeholder: 'Agreed with the landlord', autocomplete: 'off' }), h('p', { className: 'problem', id: 'not-kept', role: 'alert', hidden: true }),
          h('div', { className: 'choices' }, h('button', { className: 'button', id: 'send' }, i.kind === 'number' ? 'Keep this number' : 'Keep it like this'), h('button', { type: 'button', className: 'plain', onclick: () => { state.asking = ''; draw(`keep-${i.cell}`); } }, 'Cancel')))
        : h('div', { className: 'choices' },
          h('label', { className: 'tick' }, h('input', { type: 'checkbox', checked: back, id: `tick-${i.cell}`, onchange: (e: Event) => choose([...[...state.chosen].filter(c => c !== i.cell), ...((e.target as HTMLInputElement).checked ? [i.cell] : [])], `tick-${i.cell}`) }), 'Put the formula back'),
          h('button', { className: 'plain', id: `keep-${i.cell}`, onclick: () => { state.asking = i.cell; draw('reason'); } }, i.kind === 'number' ? 'This number is right' : 'This is right'))),
    grid(i.around));
}

/** A number goes back on the list. In a team this is a new line in the record, so everybody sees who took it back. */
async function undo(k: Report['intended'][number]) {
  if (k.by === words.ME) return again({ do: 'keep', cell: k.cell, note: null }, 'Back on the list', 'decide');
  const why = await team.decide({ cell: k.cell, kind: 'undone', typed: k.exact, gave: k.gave, reason: '' }, 'Back on the list', 'decide');
  if (why) fail(why);
}

async function save() {
  Object.assign(state, { problem: '', where: '', saved: '', copied: '', saving: true }); draw('save'); say('Writing the copy');
  const r = await ask({ do: 'save' }); state.saving = false;
  if (!r.ok) return fail(r.why, 'save');
  const { file, ...counts } = r.saved!, name = state.file.replace(/(?: corrected(?: ?\(\d+\))?)?(\.xls[xm])$/i, ' corrected$1');
  const url = URL.createObjectURL(new Blob([file as BlobPart])), a = h('a', { href: url, download: name }); a.click(); setTimeout(() => URL.revokeObjectURL(url), 5000);
  state.saved = words.saved(name, counts); draw('save'); say(state.saved);
}
async function copyQuestion() {
  const text = words.question(state.file, state.report!); state.saved = '';
  try { await navigator.clipboard.writeText(text); state.copied = 'Copied. Paste it into a message to the person who made the file.'; } catch { state.copied = text; }
  draw('question'); say(state.copied);
}

const trouble = () => state.problem && h('p', { className: 'problem', role: 'alert' }, state.problem);
/** Stays in view while the person ticks, so the new result is seen without scrolling back to the top. */
function saveBar(r: Report) {
  const chosen = state.chosen.size, top = r.result;
  return h('div', { className: 'save' },
    h('p', { className: 'sum' }, !chosen ? 'Tick the formulas that should go back. You get a corrected copy, and your file stays as it is.' : h('span', {}, h('b', {}, `${count(chosen, 'formula', 'formulas')} back`), top && !top.alone ? `: ${top.label} ${top.afterText}${top.change ? `, ${top.change}` : top.stays ? ', no change' : ''}` : '')),
    h('div', { className: 'choices' }, h('button', { className: 'button', id: 'save', disabled: !chosen, 'aria-disabled': state.saving || null, onclick: () => { if (!state.saving) save(); } }, ...(state.saving ? ['Writing the copy…'] : ['Save a', h('span', { className: 'wide' }, ' corrected'), ' copy'])),
      h('button', { className: 'plain', id: 'question', onclick: copyQuestion }, 'Copy a question', h('span', { className: 'wide' }, ' to the author'))),
    state.where === 'save' && trouble(),
    state.saved && h('p', { className: 'done' }, state.saved),
    state.copied && (state.copied.includes('\n') ? h('textarea', { className: 'done', readOnly: true, rows: 6, 'aria-label': 'Question to the author', onfocus: (e: Event) => (e.target as HTMLTextAreaElement).select() }, state.copied) : h('p', { className: 'done' }, state.copied)));
}

function others(r: Report) {
  const top = r.result;
  if (!top || !(top.others.length + top.more)) return null;
  const all = top.others.length + top.more;
  return fold('others', `${count(all, 'other result changes', 'other results change')} too`,
    h('ul', { className: 'others' }, ...top.others.map(o => h('li', {}, h('span', {}, `${words.would(o)}.`), h('button', { className: 'plain', onclick: () => { state.wholePath = false; again({ do: 'follow', cell: o.cell }, null, 'headline'); } }, 'Show how'))), top.more > 0 && h('li', { className: 'small' }, `And ${n(top.more)} more with a smaller change.`)));
}

function sure(r: Report) {
  if (!r.formulas) return null;
  const doubts = words.mixed(r);
  return h('section', { className: 'sure' }, h('h2', {}, 'What was checked'), h('ul', {},
    r.checked && h('li', { id: 'checked' }, state.checked ? words.checked(state.checked) : 'Calculating every formula again to compare with what the file shows…'),
    ...words.limits(r).map(x => h('li', {}, x)), h('li', {}, words.NOT_LOOKED_FOR)),
    doubts.length > 0 && fold('mixed', `${count(doubts.length, 'row or column', 'rows and columns')} where we could not tell`, h('p', { className: 'small' }, 'So many numbers are typed here that nothing shows which of them are the exception.'), h('ul', {}, ...doubts.slice(0, 40).map(x => h('li', {}, x)), doubts.length > 40 && h('li', {}, `And ${n(doubts.length - 40)} more.`))));
}

function result() {
  const r = state.report!, top = r.result, chosen = state.chosen.size, shown = state.all ? r.open : r.open.slice(0, FIRST), unknown = words.unknown(r), scope = words.scope(r, chosen), too = words.turnsToo(top?.turnsToo ?? []), isExample = state.file === EXAMPLE.name;
  return h('main', { className: 'result' },
    h('p', { className: 'file' }, h('b', {}, state.file), `, ${count(r.formulas, 'formula', 'formulas')} in ${count(r.sheets, 'sheet', 'sheets')}${r.hiddenSheets ? `, ${n(r.hiddenSheets)} of them hidden` : ''}. `, isExample && h('a', { href: EXAMPLE.url, download: EXAMPLE.name }, 'Download it to look inside')),
    state.forgot > 0 && h('p', { className: 'note' }, `This file has the name of the one you had open, but other numbers. ${state.forgot === 1 ? 'The number you kept there was' : `The ${n(state.forgot)} numbers you kept there were`} not carried over.`),
    h('div', { className: 'answer' },
      h('h1', { id: 'headline', tabIndex: -1 }, words.headline(r, chosen)),
      ...(top?.turns ?? []).map(t => h('p', { className: 'turn' }, `${words.would(t)}.`)),
      too && h('p', { className: 'small' }, too),
      top && trail(top),
      scope && h('p', { className: 'small' }, scope),
      top?.followed && h('p', {}, h('button', { className: 'plain', onclick: () => { again({ do: 'follow', cell: null }, null, 'headline'); } }, 'Back to the biggest change')),
      others(r), unknown && h('p', { className: 'note' }, unknown)),
    !r.open.length && !r.intended.length && h('p', { className: 'lead' }, !r.formulas ? 'It may be a copy saved as values. Open the original file, the one that calculates.' : 'We looked for typed numbers inside runs of matching formulas, in table columns, in totals, in summaries that read one sheet after the other and on sheets with the same layout.'),
    r.open.length > 0 && h('section', { className: 'decide' },
      h('div', { className: 'above' }, h('h2', { id: 'decide', tabIndex: -1 }, words.toDecide(r)),
        r.open.length > 1 && h('button', { className: 'plain', id: 'all', onclick: () => choose(chosen === r.open.length ? [] : r.open.map(i => i.cell), 'all') }, chosen === r.open.length ? 'Untick all' : `Tick all ${n(r.open.length)}`)),
      h('ul', { className: 'cards' }, ...shown.map((i, k) => card(i, r.open.length > 1 ? `keep-${(r.open[k + 1] ?? r.open[k - 1])!.cell}` : 'headline'))),
      !state.all && r.open.length > FIRST && h('p', { className: 'more' }, h('button', { className: 'plain', onclick: () => { state.all = true; draw(`keep-${r.open[FIRST]!.cell}`); } }, `Show the other ${n(r.open.length - FIRST)}`)),
      saveBar(r)),
    (r.open.length > 0 || r.intended.length > 0) && team.kept(r.intended, undo),
    h('section', { className: 'earlier' }, h('h2', { id: 'earlier', tabIndex: -1 }, 'Earlier version'),
      h('p', {}, state.earlier && r.earlier ? words.compared(state.earlier, r.earlier) : 'With an earlier version of the same file, the old formula is known instead of suggested, and single formulas are checked too.'),
      h('div', { className: 'choices' }, chooser(state.earlier ? 'Choose another version' : 'Compare with an earlier version', compare, 'plain'),
        !state.earlier && plainName(state.file) === plainName(EXAMPLE.name) && h('button', { className: 'plain', onclick: () => example(LAST_WEEK, compare) }, 'Use the example from last week')),
      state.where === 'earlier' && trouble()),
    sure(r),
    !state.where && trouble());
}

function draw(focus?: string) {
  app.replaceChildren(
    h('header', {}, h('button', { className: 'brand', onclick: () => { if (state.busy) return stop(); team.close(); Object.assign(state, { report: null, file: '', problem: '', where: '' }); draw(); }, 'aria-label': `${NAME}, start again` }, NAME), !state.busy && h('div', { className: 'choices' }, team.button(), state.report && !team.open() && chooser('Open another', open, 'plain', ' file'))),
    state.busy ? working() : team.open() ? team.view() : state.report ? result() : start(),
    h('footer', {}, h('p', {}, 'The file stays in this browser. A typed number can be right: you decide, this page only shows its effect.'), h('p', {}, team.privacy('Privacy'), ' · ', h('a', { href: '/licences.txt', target: '_blank', rel: 'noopener' }, 'Licences of the parts we use'))));
  // On a narrow screen the typed number comes into view, not the first columns.
  for (const box of document.querySelectorAll<HTMLElement>('.gridbox')) { const cell = box.querySelector<HTMLElement>('.typed'); if (cell) box.scrollLeft = cell.offsetLeft + cell.offsetWidth + 24 - box.clientWidth; }
  if (focus) document.getElementById(focus)?.focus({ preventScroll: focus !== 'headline' && focus !== 'decide' });
}

// A file can be dropped anywhere on the page.
let inside = 0;
const hover = (on: boolean) => document.body.classList.toggle('here', on);
addEventListener('dragenter', () => { inside++; hover(true); });
addEventListener('dragleave', () => { if (--inside <= 0) { inside = 0; hover(false); } });
addEventListener('dragover', e => e.preventDefault());
addEventListener('drop', e => { e.preventDefault(); inside = 0; hover(false); if (!state.busy) pick(e.dataTransfer?.files[0], open); });

team.use({
  file: () => (state.report ? { name: state.file, id: state.opened, kept: state.report.intended } : null),
  ask, show, draw, say, plainName, busy: () => !!state.busy || !!state.asking || state.saving || !!document.activeElement?.matches('.panel input:not([readonly])'),
});
draw();
team.start();
if (new URLSearchParams(location.search).has('example')) example(EXAMPLE, open);
