import { existsSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { defineConfig, type Plugin } from 'vite';
/** `aws amplifygen3 local run` and every deployment set these two. Both may be public: the rules in migrations/ protect the data. Without them the page works alone and offers no team record. */
const url = process.env.AMPLIFY_BACKEND_URL ?? '', key = process.env.AMPLIFY_BACKEND_PUBLISHABLE_KEY ?? '';
/** The packages that end up in the page or in its worker. Their licences ask to travel with every copy, so the build writes them into licences.txt. The fonts come in through the style sheet. */
const used = new Set(['node_modules/@fontsource/ibm-plex-sans', 'node_modules/@fontsource/ibm-plex-mono'].map(p => `${import.meta.dirname}/${p}`));
const collect = (): Plugin => ({
  name: 'collect-packages',
  generateBundle() { for (const id of this.getModuleIds()) { const from = id.replace(/^\0/, '').match(/^(.*\/node_modules\/(?:@[^/]+\/)?[^/]+)\//); if (from && existsSync(`${from[1]}/package.json`)) used.add(from[1]!); } },
});
const licence = (dir: string) => {
  const { name, version, license } = JSON.parse(readFileSync(`${dir}/package.json`, 'utf8')) as Record<string, string>;
  const texts = readdirSync(dir).filter(f => /^(licen[sc]e|notice|copying)/i.test(f)).map(f => readFileSync(`${dir}/${f}`, 'utf8').trim());
  return `${name} ${version}${license ? ` (${license})` : ''}\n\n${texts.join('\n\n') || 'The package has no licence file.'}`;
};
export default defineConfig({
  root: 'web',
  build: { outDir: '../dist', emptyOutDir: true, target: 'es2022', rollupOptions: { input: ['web/index.html', 'web/privacy.html'] } },
  define: { 'import.meta.env.AMPLIFY_BACKEND_URL': JSON.stringify(url), 'import.meta.env.AMPLIFY_BACKEND_PUBLISHABLE_KEY': JSON.stringify(key) },
  // Loaded late by the page. Without this the dev server prepares it at that moment and loads the page again.
  optimizeDeps: { include: ['@aws-amplifygen3/backend-client-js'] },
  worker: { plugins: () => [collect()] },
  plugins: [collect(), {
    name: 'write-licences', apply: 'build',
    closeBundle: () => writeFileSync('dist/licences.txt', [...used].map(licence).sort().join(`\n\n${'-'.repeat(80)}\n\n`) + '\n'),
  }, {
    name: 'only-our-backend',
    // The page may talk to its own backend and to nothing else.
    transformIndexHtml: html => (url ? html.replace("connect-src 'self'", `connect-src 'self' ${new URL(url).origin}`) : html),
  }],
});
