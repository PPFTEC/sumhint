import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import { readFileSync } from 'node:fs';
import { createClient } from '@aws-amplifygen3/backend-client-js';

/** Normally the local stack. With BACKEND_URL and BACKEND_KEY set, the same questions go to the deployed preview: the accounts are then made and deleted with the AWS CLI, because no test address can receive a letter there. */
const cloud = process.env.BACKEND_URL ? { endpoint: process.env.BACKEND_URL, key: process.env.BACKEND_KEY ?? '' } : null;
/** Made-up people. Each has a client of their own, so each one is really a different caller. */
const here = new URL('../../amplify.local.json', import.meta.url), tag = Math.random().toString(36).slice(2, 8);
export const local = (() => { try { return JSON.parse(readFileSync(here, 'utf8')).local as { endpoint: string; mail_port?: number }; } catch { return null; } })();
export const running = !!cloud || !!local && await fetch(`${local.endpoint}/auth/token`).then(() => true, () => false);
const MAIL = `http://localhost:${local?.mail_port ?? 8025}`, PASSWORD = `test-${crypto.randomUUID().slice(0, 15)}`;
const made: string[] = [];
const run = promisify(execFile);
const cli = (args: string[], stdin?: string) => { const p = run('aws', ['amplifygen3', ...(cloud ? [] : ['local']), ...args]); if (stdin !== undefined) p.child.stdin!.end(stdin); return p; };

export const stranger = () => (cloud ? createClient(cloud.endpoint, cloud.key, { auth: { sessionStore: 'memory' } }) : createClient(local!.endpoint, 'hpk_v1.local'));
export async function letter(to: string, words: string) {
  for (let i = 0; i < 40; i++) {
    const found = await (await fetch(`${MAIL}/api/v1/search?query=${encodeURIComponent(`to:"${to}"`)}`)).json() as { messages: { ID: string }[] };
    for (const m of found.messages) { const { Text } = await (await fetch(`${MAIL}/api/v1/message/${m.ID}`)).json() as { Text: string }; if (Text.includes(words)) return Text; }
    await new Promise(r => setTimeout(r, 150));
  }
  throw new Error(`no letter to ${to}`);
}
export async function person(name: string) {
  const email = `${name.toLowerCase()}-${tag}@sumhint.test`, me = stranger();
  if (cloud) { made.push(email); await cli(['backend', 'user', 'create', '--email', email, '--name', name], PASSWORD); }
  else { const up = await me.auth.signUp.email({ email, password: PASSWORD, name }); made.push(email); if (up.error) throw up.error; }
  const early = await me.auth.signIn.email({ email, password: PASSWORD });
  if (cloud) await cli(['backend', 'user', 'edit', '--email', email, '--email-verified']);
  else await fetch((await letter(email, 'http')).match(/https?:\/\/\S+/)![0], { redirect: 'manual' });
  const { data, error } = await me.auth.signIn.email({ email, password: PASSWORD });
  if (error) throw error;
  return { me, email, id: data.user!.id as string, early: early.error };
}
/** Deletes the account, the way the owner of the app would do it for somebody who asks. */
export async function vanish(email: string) { made.splice(made.indexOf(email), 1); await cli(['backend', 'user', 'delete', '--email', email, '--yes']); }
/** What is really in the table, past every rule. */
export const rows = async (sql: string) => JSON.parse((await cli(['db', 'query', sql, '--output', 'json'])).stdout) as any[];
export const goodbye = () => Promise.all([...made].map(vanish));
