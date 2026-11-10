import { defineConfig } from 'vite';

// Ο κώδικας συμπιέζεται (minify), χωρίς source maps στην έκδοση εφαρμογής.
export default defineConfig({
  clearScreen: false,
  server: { port: 1430, strictPort: true },
  envPrefix: ['VITE_', 'TAURI_ENV_'],
  build: { target: 'chrome105', sourcemap: false, minify: 'terser', chunkSizeWarningLimit: 1500 },
});
