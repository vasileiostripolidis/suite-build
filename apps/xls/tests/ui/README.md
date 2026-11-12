# Δοκιμές διεπαφής

Τρέχουν σε πραγματικό Chromium με puppeteer-core, πάνω στην έκδοση που φτιάχνει το `npm run build`:

```
npm run build && npx vite preview --port 4175
node tests/ui/editing.mjs
node tests/ui/interaction.mjs
node tests/ui/suite.mjs      # εμφάνιση σουίτας, πρότυπα, Claude, σχόλια
node tests/ui/shapes.mjs     # εικόνες, σχήματα, SmartArt, στοιχεία ελέγχου
node tests/ui/analysis.mjs   # διάρθρωση, μερικά σύνολα, Flash, πίνακες δεδομένων, σενάρια, Επίλυση
node tests/ui/charts2.mjs    # νέα γραφήματα, γραμμές τάσης, συγκεντρωτικά γραφήματα, χρονολόγια, υπολογιζόμενα πεδία
```

Χρειάζονται `puppeteer-core` και Chrome στο `/usr/bin/google-chrome` (δεν μπαίνουν στις εξαρτήσεις της εφαρμογής).

Δοκιμή αρχείων (χρειάζεται `LANG=C.UTF-8` ώστε ο Chrome να κρατά ελληνικά ονόματα λήψεων):

```
LANG=C.UTF-8 LC_ALL=C.UTF-8 node tests/ui/files.mjs tests/fixtures /tmp/dl tests/fixtures/greek.csv
```

Φάση 13 (ορθογραφία στον browser, παρακολούθηση αλλαγών, θέματα, .xls/.xltx, προσωπικά πρότυπα):

```
LANG=C.UTF-8 node tests/ui/phase13.mjs
```

Φάση 14 (Power Query, μοντέλο δεδομένων):

```
LANG=C.UTF-8 node tests/ui/phase14.mjs
```
