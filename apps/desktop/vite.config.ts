import { defineConfig } from 'vite';
import fs from 'node:fs';
import path from 'node:path';
import react from '@vitejs/plugin-react';

// Optional local artwork is never copied into the source tree or a standard build.
const covers = process.env.ZRODDOC_COVERS_DIR;
// Only register corrected typesetting for the matching artwork in the personal pack.
const stampedFiles = [
  '05-火影-宇智波佐助-侠隐江湖-2K.jpg',
  '06-火影-侠隐佐助-烬影绝踪-2K.jpg',
  '07-火影-马斑-神驹佑将-2K.jpg',
  '08-火影-马斑-骥玄凌霄-2K.jpg',
];
const stampIds = covers ? stampedFiles.filter(f => fs.existsSync(path.join(covers, f))).map(f => Number(f.slice(0, 2))) : [];
export default defineConfig(({ command }) => ({
  define: {
    'import.meta.env.PERSONAL_COVERS': JSON.stringify(Boolean(covers && command === 'build')),
    'import.meta.env.STAMP_IDS': JSON.stringify(stampIds),
  },
  plugins: [react(), {
    name: 'local-cover-pack',
    apply: 'build',
    buildStart() {
      if (!covers) return;
      const files = fs.readdirSync(covers);
      // Keep the original file numbers so existing local collections still work.
      for (const n of [1, 2, 4, 5, 6, 7, 8]) {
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
