// On-device receipt scanning. The OCR engine runs in a Web Worker inside
// the app; the photo never leaves the phone.
import { parseReceipt } from './receipt.js';

const BASE = new URL('../vendor/tesseract/', import.meta.url).href;
// Smallest WebAssembly module using a SIMD instruction (from wasm-feature-detect).
const SIMD_TEST = new Uint8Array([0, 97, 115, 109, 1, 0, 0, 0, 1, 5, 1, 96, 0, 1, 123, 3, 2, 1, 0, 10, 10, 1, 8, 0, 65, 0, 253, 15, 253, 98, 11]);

let workerPromise = null;
let progressCb = () => {};

async function getWorker() {
  if (!workerPromise) {
    workerPromise = (async () => {
      const mod = await import(BASE + 'tesseract.esm.min.js');
      const createWorker = mod.createWorker || mod.default?.createWorker;
      const simd = typeof WebAssembly === 'object' && WebAssembly.validate(SIMD_TEST);
      return createWorker('eng', 1, {
        workerPath: BASE + 'worker.min.js',
        corePath: BASE + (simd ? 'tesseract-core-simd-lstm.wasm.js' : 'tesseract-core-lstm.wasm.js'),
        langPath: BASE.replace(/\/$/, ''),
        gzip: true,
        cacheMethod: 'none',
        workerBlobURL: false,
        logger: (m) => {
          if (m.status === 'recognizing text') progressCb(0.25 + m.progress * 0.75, 'Reading the receipt');
          else if (/load|initializ/.test(m.status)) progressCb(Math.min(0.25, (m.progress || 0) * 0.25), 'Getting ready');
        },
      });
    })().catch((e) => {
      workerPromise = null;
      throw e;
    });
  }
  return workerPromise;
}

/** Downscale and convert to grayscale with extra contrast, which helps OCR on phone photos. */
async function prepare(file) {
  const bmp = await createImageBitmap(file);
  const scale = Math.min(1, 1800 / Math.max(bmp.width, bmp.height));
  const w = Math.round(bmp.width * scale);
  const h = Math.round(bmp.height * scale);
  const canvas = document.createElement('canvas');
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext('2d', { willReadFrequently: true });
  ctx.drawImage(bmp, 0, 0, w, h);
  const img = ctx.getImageData(0, 0, w, h);
  const d = img.data;
  for (let i = 0; i < d.length; i += 4) {
    const g = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
    const v = Math.max(0, Math.min(255, (g - 128) * 1.4 + 128));
    d[i] = d[i + 1] = d[i + 2] = v;
  }
  ctx.putImageData(img, 0, 0);
  return canvas;
}

export async function scanReceipt(file, onProgress = () => {}) {
  progressCb = onProgress;
  onProgress(0, 'Getting ready');
  const [worker, image] = await Promise.all([getWorker(), prepare(file)]);
  const { data } = await worker.recognize(image);
  onProgress(1, 'Done');
  return { ...parseReceipt(data.text), text: data.text };
}
