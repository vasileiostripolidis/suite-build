# Suite

Κοινό (ιδιωτικό) αποθετήριο για όλες τις εφαρμογές. Οι εφαρμογές είναι ανεξάρτητες· ό,τι χρησιμοποιούν από κοινού
βρίσκεται στο `shared/`.

| Φάκελος | Περιεχόμενο |
|---|---|
| `apps/doc` | DOC — επεξεργαστής κειμένου (`.docx`) |
| `apps/xls` | XLS — υπολογιστικό φύλλο (`.xlsx`) |
| `shared/vba` | Διερμηνέας VBA (`configureVba`) και έργα VBA / vbaProject.bin (`vbaTools`) |
| `shared/io` | Εγγραφή Compound File Binary (vbaProject.bin, ActiveX, .xls, κρυπτογραφημένα αρχεία) |
| `shared/rust/winspell` | Ορθογραφικός έλεγχος με τα λεξικά των Windows (crate Rust) |
| `shared/scripts` | Εργαλεία χτισίματος (π.χ. εικονίδια Lucide) |

Το ιστορικό των παλιών αποθετηρίων `doc` και `xls` διατηρείται ολόκληρο (`git log -- apps/doc`).

## Ανάπτυξη

```
cd apps/xls      # ή apps/doc
npm ci
npm run dev      # ή: npm test, npm run build, npm run tauri build
```

## Εκδόσεις

Όλες οι εκδόσεις δημοσιεύονται στο **δημόσιο `suite-releases`**, που δεν έχει κανένα αρχείο, μόνο εκδόσεις.
Η «τελευταία έκδοση» εκεί περιέχει πάντα:

- `Suite_Setup.exe`: ο χρήστης επιλέγει ποιες εφαρμογές θα κατεβούν και θα εγκατασταθούν.
- `Suite_Setup_Offline.exe`: περιέχει όλες τις εφαρμογές.
- `doc.json`, `xls.json`: τα αρχεία αυτόματων ενημερώσεων (οι εφαρμογές τα διαβάζουν από `releases/latest/download/`).

Για νέα έκδοση: αλλαγή του `version` (package.json, package-lock.json, src-tauri/Cargo.toml), push, και
Actions → **Έκδοση** → Run workflow με `apps` = `doc`, `xls`, `doc,xls` ή `none` (μόνο το Suite_Setup).
Το workflow χτίζει, υπογράφει για τις ενημερώσεις, φτιάχνει τα Suite_Setup και δημοσιεύει. Χρειάζεται το secret
`RELEASES_TOKEN` (token με «Contents: read and write» μόνο στο `suite-releases`).

Το πρόγραμμα εγκατάστασης είναι στο `installer/suite.nsi` (NSIS).

## Νέα εφαρμογή (π.χ. PPT)

1. `apps/ppt` με την ίδια δομή (Vite + Tauri)· ό,τι κοινό χρειάζεται εισάγεται από το `shared/`.
2. Στο `release.yml`: η `ppt` στις επιτρεπτές εφαρμογές και ένα `ppt.json`.
3. Μία γραμμή `!insertmacro APP …` στο `installer/suite.nsi`· το endpoint ενημερώσεων της εφαρμογής: `…/suite-releases/releases/latest/download/ppt.json`.
