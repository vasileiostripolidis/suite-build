import { defineConfig } from 'vite';

// Ο κώδικας συμπιέζεται (minify), χωρίς source maps στην έκδοση εφαρμογής.
export default defineConfig({
  clearScreen: false,
  // ο κοινός κώδικας (shared/) βρίσκεται έξω από τον φάκελο της εφαρμογής
  server: { port: 1440, strictPort: true, fs: { allow: ['.', '../../shared'] } },
  envPrefix: ['VITE_', 'TAURI_ENV_'],
  build: { target: 'chrome105', sourcemap: false, minify: 'terser', chunkSizeWarningLimit: 1500 },
});
