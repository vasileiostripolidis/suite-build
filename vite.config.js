import { defineConfig } from 'vite';

// Ο κώδικας συμπιέζεται και «ανακατεύεται» (minify + mangle), χωρίς source maps,
// ώστε να μην είναι αναγνώσιμος μέσα στην εφαρμογή.
export default defineConfig({
  clearScreen: false,
  server: { port: 1420, strictPort: true },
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
