// Έλεγχοι προστασίας πριν από κάθε αλλαγή (φύλλο/βιβλίο). denied(…) εμφανίζει μήνυμα και επιστρέφει true αν απαγορεύεται.
import { S, sheet, toast } from './state.js';
import { allowed, cellLocked } from '../core/protect.js';

const MSG = 'Το κελί ή το γράφημα που προσπαθείτε να αλλάξετε βρίσκεται σε προστατευμένο φύλλο. Για να το αλλάξετε, καταργήστε την προστασία του φύλλου (Αναθεώρηση → Κατάργηση προστασίας φύλλου).';
/** Ενέργεια φύλλου (formatCells, insertRows, sort, objects…). */
export function denied(action, si = S.si) { const sh = S.wb?.sheets[si]; if (!sh?.props.protection?.on || allowed(sh, action)) return false; toast(MSG, 4500); return true; }
/** Κάποιο κλειδωμένο κελί μέσα στις περιοχές; (για επεξεργασία, απαλοιφή, επικόλληση, συμπλήρωση) */
export function lockedIn(ranges, si = S.si) {
  const sh = S.wb?.sheets[si]; if (!sh?.props.protection?.on) return false;
  for (const g of ranges) { const r2 = Math.min(g.r2, g.r1 + 2000); const c2 = Math.min(g.c2, g.c1 + 200); for (let r = g.r1; r <= r2; r++) for (let c = g.c1; c <= c2; c++) if (cellLocked(S.wb, sh, r, c)) { toast(MSG, 4500); return true; } }
  return false;
}
/** Δομή βιβλίου (φύλλα): προσθήκη, διαγραφή, μετονομασία, μετακίνηση, απόκρυψη. */
export function structureDenied() { if (!S.wb?.props.protection?.structure) return false; toast('Η δομή του βιβλίου εργασίας είναι προστατευμένη: δεν επιτρέπεται προσθήκη, διαγραφή, μετονομασία, μετακίνηση ή απόκρυψη φύλλων.', 4500); return true; }
export const isProtected = (si = S.si) => !!S.wb?.sheets[si]?.props.protection?.on;
void sheet;
