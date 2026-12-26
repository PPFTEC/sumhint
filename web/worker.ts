import { checkAll } from '../src/check';
import type { Progress } from '../src/report';
import { Session, type Ask, type Reply } from '../src/session';
import type { Workbook } from '../src/workbook';
import type { Checked } from '../src/words';

/** All reading and calculating happens here, inside the browser. The page never sends the file anywhere. */
export type Message = { id: number; reply: Reply } | { id: number; progress: Progress } | { id: number; checked: Checked };
const session = new Session(), post = (m: Message) => self.postMessage(m);

/** Goes on while nobody asks for anything else, and ends when another file is opened. */
function check(id: number, wb: Workbook) {
  const steps = checkAll(wb);
  const next = () => {
    if (session.now !== wb) return;
    try { const s = steps.next(); if (!s.done) setTimeout(next); else if (s.value) post({ id, checked: s.value }); } catch (err) { console.error(err); }
  };
  setTimeout(next);
}

self.onmessage = (e: MessageEvent<{ id: number; ask: Ask }>) => {
  const { id, ask } = e.data;
  let last = 0;
  const reply = session.answer(ask, p => { const t = performance.now(); if (p.done && t - last < 60) return; last = t; post({ id, progress: p }); });
  post({ id, reply });
  if (ask.do === 'open' && reply.ok) check(id, session.now!);
};
