import { mkdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import * as esbuild from 'esbuild';

const __dirname = dirname(fileURLToPath(import.meta.url));
const rootDir = dirname(__dirname);
const srcDir = join(rootDir, 'viewer', 'src');
const outDir = join(rootDir, 'viewer', 'dist');

mkdirSync(outDir, { recursive: true });

const entries = [
  { name: 'excel', entry: join(srcDir, 'excel-entry.js') },
  { name: 'word', entry: join(srcDir, 'word-entry.js') },
  { name: 'ppt', entry: join(srcDir, 'ppt-entry.js') },
];

await Promise.all(
  entries.map(({ name, entry }) =>
    esbuild.build({
      entryPoints: [entry],
      bundle: true,
      format: 'esm',
      platform: 'browser',
      target: ['chrome114', 'safari16'],
      outfile: join(outDir, `${name}.js`),
      minify: true,
      sourcemap: false,
      define: { 'process.env.NODE_ENV': '"production"' },
      loader: {
        '.css': 'css',
        '.woff': 'dataurl',
        '.woff2': 'dataurl',
        '.ttf': 'dataurl',
        '.svg': 'dataurl',
        '.png': 'dataurl',
      },
      logLevel: 'info',
    })
  )
);

console.log('[build-viewer] Built code-split excel/word/ppt bundles in viewer/dist/');
