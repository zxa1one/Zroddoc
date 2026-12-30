import { defineConfig } from 'vite';
import fs from 'node:fs';
import path from 'node:path';
import react from '@vitejs/plugin-react';

// Optional local artwork is never copied into the source tree or a standard build.
const covers = process.env.ZRODDOC_COVERS_DIR;
export default defineConfig(({ command }) => ({
  define: { 'import.meta.env.PERSONAL_COVERS': JSON.stringify(Boolean(covers && command === 'build')) },
  plugins: [react(), {
    name: 'local-cover-pack',
    apply: 'build',
    buildStart() {
      if (!covers) return;
      const files = fs.readdirSync(covers);
      for (let n = 1; n <= 8; n++) {
        const matches = files.filter(f => f.startsWith('0' + n + '-') && /\.jpe?g$/i.test(f));
        if (matches.length !== 1) this.error('Expected one JPG for cover 0' + n);
        this.emitFile({ type: 'asset', fileName: 'themes/' + n + '.jpg',
          source: fs.readFileSync(path.join(covers, matches[0])) });
      }
    },
  }],
  base: './',
  build: {
    outDir: 'dist',
    emptyOutDir: true,
    sourcemap: false,
  },
  server: {
    port: 5179,
    strictPort: true,
  },
}));
