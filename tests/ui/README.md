# Δοκιμές διεπαφής

Τρέχουν σε πραγματικό Chromium με puppeteer-core, πάνω στην έκδοση που φτιάχνει το `npm run build`:

```
npm run build && npx vite preview --port 4175
node tests/ui/editing.mjs
node tests/ui/interaction.mjs
```

Χρειάζονται `puppeteer-core` και Chrome στο `/usr/bin/google-chrome` (δεν μπαίνουν στις εξαρτήσεις της εφαρμογής).
