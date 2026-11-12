import { defineConfig } from 'vite';
import fs from 'node:fs';
import path from 'node:path';

// Ο χρόνος εκτέλεσης ONNX (για την τοπική απομαγνητοφώνηση) αντιγράφεται στο dist/ort και φορτώνεται μόνο όταν χρειαστεί.
const copyOrt = () => ({
  name: 'copy-ort', apply: 'build',
  writeBundle(opts) {
    const src = path.resolve('node_modules/onnxruntime-web/dist'); const out = path.join(opts.dir || 'dist', 'ort'); fs.mkdirSync(out, { recursive: true });
    for (const f of ['ort-wasm-simd-threaded.wasm', 'ort-wasm-simd-threaded.mjs']) if (fs.existsSync(path.join(src, f))) fs.copyFileSync(path.join(src, f), path.join(out, f));
    // OCR (tesseract.js, Apache-2.0): worker, πυρήνας και ελληνικά/αγγλικά δεδομένα, ώστε να λειτουργεί χωρίς σύνδεση
    const t = path.join(opts.dir || 'dist', 'tess'); fs.mkdirSync(t, { recursive: true });
    const cp = (from, to) => { if (fs.existsSync(from)) fs.copyFileSync(from, path.join(t, to)); };
    cp('node_modules/tesseract.js/dist/worker.min.js', 'worker.min.js');
    for (const f of ['tesseract-core-simd-lstm.wasm.js', 'tesseract-core-lstm.wasm.js', 'tesseract-core-relaxedsimd-lstm.wasm.js']) cp('node_modules/tesseract.js-core/' + f, f);
    for (const l of ['ell', 'eng']) cp(`node_modules/@tesseract.js-data/${l}/4.0.0_best_int/${l}.traineddata.gz`, `${l}.traineddata.gz`);
  },
});

// Ο κώδικας συμπιέζεται και «ανακατεύεται» (minify + mangle), χωρίς source maps,
// ώστε να μην είναι αναγνώσιμος μέσα στην εφαρμογή.
export default defineConfig({
  clearScreen: false,
  plugins: [copyOrt()],
  // ONNX χωρίς ενσωματωμένο wasm και χωρίς WebGPU: ο χρόνος εκτέλεσης φορτώνεται από το dist/ort μόνο όταν χρειαστεί
  resolve: { alias: { 'onnxruntime-web/webgpu': path.resolve('node_modules/onnxruntime-web/dist/ort.wasm.min.mjs') } },
  // ο κοινός κώδικας (shared/) βρίσκεται έξω από τον φάκελο της εφαρμογής
  server: { port: 1420, strictPort: true, fs: { allow: ['.', '../../shared'] } },
  envPrefix: ['VITE_', 'TAURI_ENV_'],
  build: {
    target: 'chrome105',
    sourcemap: false,
    minify: 'terser',
    terserOptions: {
      compress: { passes: 2, drop_debugger: true },
      mangle: { toplevel: true },
      format: { comments: false },
    },
    cssCodeSplit: false,
    chunkSizeWarningLimit: 2000,
  },
});
