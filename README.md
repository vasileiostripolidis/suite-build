# Suite

Κοινό (ιδιωτικό) αποθετήριο για όλες τις εφαρμογές. Οι εφαρμογές είναι ανεξάρτητες· ό,τι χρησιμοποιούν από κοινού
βρίσκεται στο `shared/`.

| Φάκελος | Περιεχόμενο |
|---|---|
| `apps/doc` | DOC — επεξεργαστής κειμένου (`.docx`) |
| `apps/xls` | XLS — υπολογιστικό φύλλο (`.xlsx`) |
| `shared/vba` | Διερμηνέας VBA (ρύθμιση ανά εφαρμογή με `configureVba`) |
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

Κάθε εφαρμογή έχει δικό της workflow (`.github/workflows/doc.yml`, `xls.yml`), που τρέχει μόνο χειροκίνητα και αποθηκεύει
το πρόγραμμα εγκατάστασης στον κλάδο `builds` (`doc/vX.Y.Z`, `xls/vX.Y.Z`). Η δημοσίευση γίνεται στα δημόσια αποθετήρια
`doc-releases` / `xls-releases` (εκεί ψάχνουν ενημερώσεις οι εγκατεστημένες εφαρμογές) και ενημερώνεται αυτόματα το
κοινό πρόγραμμα εγκατάστασης στο `suite-releases`.

## Νέα εφαρμογή (π.χ. PPT)

1. `apps/ppt` με την ίδια δομή (Vite + Tauri)· ό,τι κοινό χρειάζεται εισάγεται από το `shared/`.
2. Workflow `.github/workflows/ppt.yml` (αντίγραφο του `xls.yml`) και δημόσιο `ppt-releases` για τις ενημερώσεις.
3. Μία γραμμή `!insertmacro APP …` στο `installer/suite.nsi` του `suite-releases`.
