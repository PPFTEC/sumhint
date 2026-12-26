export type Child = Node | string | null | false | undefined;
/** Text always goes in as text, so nothing written inside a spreadsheet or by a colleague can become part of the page. */
export function h<K extends keyof HTMLElementTagNameMap>(tag: K, props: Partial<Record<string, any>> = {}, ...kids: Child[]): HTMLElementTagNameMap[K] {
  const e = document.createElement(tag);
  for (const [k, v] of Object.entries(props)) { if (v == null || v === false) continue; if (k.startsWith('on')) e.addEventListener(k.slice(2), v); else if (k in e && k !== 'list') (e as any)[k] = v; else e.setAttribute(k, v === true ? '' : String(v)); }
  e.append(...kids.filter((k): k is Node | string => k != null && k !== false));
  return e;
}
