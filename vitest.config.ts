import { defineConfig } from 'vitest/config';
// Several tests read hundreds of files. The default limit of 5 seconds failed them whenever the computer was busy with something else.
export default defineConfig({ test: { include: ['test/**/*.test.ts'], testTimeout: 30_000 } });
