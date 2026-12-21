// Copies the on-device OCR engine (Tesseract) into www/vendor so the app
// works offline and nothing is loaded from a CDN. Runs after npm install.
import { copyFileSync, mkdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const require = createRequire(import.meta.url);
const pkgDir = (name) => dirname(require.resolve(`${name}/package.json`));
const out = join(root, 'www/vendor/tesseract');
mkdirSync(out, { recursive: true });

const files = [
  [join(pkgDir('tesseract.js'), 'dist/tesseract.esm.min.js'), 'tesseract.esm.min.js'],
  [join(pkgDir('tesseract.js'), 'dist/worker.min.js'), 'worker.min.js'],
  [join(pkgDir('tesseract.js-core'), 'tesseract-core-simd-lstm.wasm.js'), 'tesseract-core-simd-lstm.wasm.js'],
  [join(pkgDir('tesseract.js-core'), 'tesseract-core-lstm.wasm.js'), 'tesseract-core-lstm.wasm.js'],
  [join(pkgDir('@tesseract.js-data/eng'), '4.0.0_best_int/eng.traineddata.gz'), 'eng.traineddata.gz'],
];
for (const [from, to] of files) copyFileSync(from, join(out, to));
console.log(`OCR engine copied to www/vendor/tesseract (${files.length} files)`);
