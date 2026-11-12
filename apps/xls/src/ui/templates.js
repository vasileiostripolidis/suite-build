// Πρότυπα βιβλίων εργασίας για την «Αρχική» του Αρχείου (όπως τα πρότυπα του DOC).
// Κάθε πρότυπο φτιάχνει ένα νέο Workbook με τιμές, τύπους, στυλ, πλάτη στηλών και (όπου ταιριάζει) πίνακα.
import { Workbook } from '../engine/workbook.js';
import { intern } from '../core/styles.js';

const EUR = '#,##0.00 €';
const H = { font: { b: true, color: '#ffffff' }, fill: { color: '#1d6b41' }, align: { v: 'center' } };
const TITLE = { font: { b: true, size: 18, color: '#1d6b41' } };
const SUB = { font: { color: '#5a6371', i: true } };
const TOT = { font: { b: true }, border: { t: { style: 'thin', color: '#1d6b41' }, b: { style: 'double', color: '#1d6b41' } }, numFmt: EUR };

/** Βοηθός: γράφει τιμή/τύπο και στυλ σε κελί. */
function writer(wb, si = 0) {
  const sh = wb.sheets[si];
  const put = (r, c, val, style) => {
    if (val != null && val !== '') wb.setInput(si, r, c, String(val));
    if (style) { const s = intern(wb, style); const cell = sh.cell(r, c); if (cell) cell.s = s; else wb.setCell(si, r, c, { s }); }
  };
  const row = (r, c0, vals, style) => vals.forEach((v, i) => put(r, c0 + i, v, typeof style === 'function' ? style(i) : style));
  const widths = (ws) => ws.forEach((w, c) => { if (w) sh.cols.set(c, { ...(sh.cols.get(c) || {}), w }); });
  const height = (r, h) => sh.rows.set(r, { ...(sh.rows.get(r) || {}), h });
  return { sh, put, row, widths, height };
}
function book(name) { const wb = new Workbook(); wb.addSheet(name); return wb; }

function budget() {
  const wb = book('Προϋπολογισμός'); const { put, row, widths, height, sh } = writer(wb);
  wb.transact(() => {
    put(0, 0, 'Οικογενειακός προϋπολογισμός', TITLE); height(0, 32);
    put(1, 0, 'Συμπλήρωσε τα ποσά του μήνα· τα σύνολα υπολογίζονται αυτόματα.', SUB);
    row(3, 0, ['Έσοδα', 'Ποσό'], H);
    const inc = [['Μισθός', 1450], ['Πρόσθετα έσοδα', 200], ['Άλλα', 0]];
    inc.forEach(([n, v], i) => { put(4 + i, 0, n); put(4 + i, 1, v, { numFmt: EUR }); });
    put(7, 0, 'Σύνολο εσόδων', { font: { b: true } }); put(7, 1, '=SUM(B5:B7)', TOT);
    row(9, 0, ['Έξοδα', 'Προϋπολογισμός', 'Πραγματικά', 'Διαφορά'], H);
    const exp = [['Ενοίκιο / δόση', 450, 450], ['Ρεύμα, νερό, τηλέφωνο', 140, 152], ['Σούπερ μάρκετ', 380, 365], ['Μεταφορές', 120, 98], ['Υγεία', 50, 30], ['Ψυχαγωγία', 80, 110], ['Αποταμίευση', 150, 150]];
    exp.forEach(([n, b, a], i) => { const r = 10 + i; put(r, 0, n); put(r, 1, b, { numFmt: EUR }); put(r, 2, a, { numFmt: EUR }); put(r, 3, `=B${r + 1}-C${r + 1}`, { numFmt: EUR }); });
    const last = 10 + exp.length; put(last, 0, 'Σύνολο εξόδων', { font: { b: true } });
    for (const c of [1, 2, 3]) { const L = 'ABCD'[c]; put(last, c, `=SUM(${L}11:${L}${last})`, TOT); }
    put(last + 2, 0, 'Υπόλοιπο μήνα', { font: { b: true, size: 13 } }); put(last + 2, 1, `=B8-C${last + 1}`, { font: { b: true, size: 13, color: '#1d6b41' }, numFmt: EUR });
    widths([220, 130, 130, 120]);
    sh.cf.push({ ranges: [{ r1: 10, c1: 3, r2: last - 1, c2: 3 }], type: 'cellIs', operator: 'lessThan', formulas: ['0'], style: { font: { color: '#c4373c' } }, priority: 1 });
  });
  return wb;
}

function invoice() {
  const wb = book('Τιμολόγιο'); const { put, row, widths, height } = writer(wb);
  wb.transact(() => {
    put(0, 0, 'ΤΙΜΟΛΟΓΙΟ', { font: { b: true, size: 22, color: '#1b2230' } }); height(0, 36);
    put(0, 3, 'Αρ.:', { align: { h: 'right' }, font: { color: '#5a6371' } }); put(0, 4, '0001', { font: { b: true } });
    put(1, 3, 'Ημερομηνία:', { align: { h: 'right' }, font: { color: '#5a6371' } }); put(1, 4, '=TODAY()', { numFmt: 'd/m/yyyy', align: { h: 'left' } });
    put(3, 0, 'Η επιχείρησή σας', { font: { b: true } }); put(4, 0, 'Διεύθυνση · ΑΦΜ · Τηλέφωνο', SUB);
    put(3, 3, 'Πελάτης', { font: { b: true } }); put(4, 3, 'Επωνυμία πελάτη', SUB);
    row(7, 0, ['Περιγραφή', 'Ποσότητα', 'Τιμή μονάδας', 'ΦΠΑ %', 'Σύνολο'], (i) => ({ ...H, align: { h: i ? 'right' : 'left', v: 'center' } }));
    const items = [['Υπηρεσία / προϊόν', 1, 100, 0.24], ['', '', '', ''], ['', '', '', ''], ['', '', '', ''], ['', '', '', '']];
    items.forEach(([d, q, p, v], i) => {
      const r = 8 + i; const n = r + 1; const line = { border: { b: { style: 'thin', color: '#dde1e6' } } };
      put(r, 0, d, line); put(r, 1, q, line); put(r, 2, p, { ...line, numFmt: EUR }); put(r, 3, v, { ...line, numFmt: '0%' });
      put(r, 4, `=IF(B${n}="","",B${n}*C${n})`, { ...line, numFmt: EUR });
    });
    const e = 8 + items.length; const lab = { align: { h: 'right' }, font: { color: '#5a6371' } };
    put(e + 1, 3, 'Καθαρή αξία', lab); put(e + 1, 4, `=SUM(E9:E${e})`, { numFmt: EUR });
    put(e + 2, 3, 'ΦΠΑ', lab); put(e + 2, 4, `=SUMPRODUCT(B9:B${e},C9:C${e},D9:D${e})`, { numFmt: EUR });
    put(e + 3, 3, 'Πληρωτέο', { align: { h: 'right' }, font: { b: true } }); put(e + 3, 4, `=E${e + 2}+E${e + 3}`, TOT);
    put(e + 6, 0, 'Τρόπος πληρωμής: τραπεζική κατάθεση · IBAN GR…', SUB);
    widths([260, 80, 110, 70, 120]);
  });
  return wb;
}

function todo() {
  const wb = book('Εργασίες'); const { put, row, widths, height } = writer(wb);
  wb.transact(() => {
    put(0, 0, 'Λίστα εργασιών', TITLE); height(0, 32);
    put(1, 0, '=COUNTIF(D4:D200,"Ολοκληρώθηκε")&" από "&COUNTA(A4:A200)&" ολοκληρώθηκαν"', SUB);
    row(2, 0, ['Εργασία', 'Υπεύθυνος', 'Προθεσμία', 'Κατάσταση', 'Σημειώσεις'], H);
    const rows = [['Σχεδιασμός', 'Μαρία', 3, 'Ολοκληρώθηκε'], ['Προσφορές προμηθευτών', 'Γιώργος', 7, 'Σε εξέλιξη'], ['Παρουσίαση', 'Ελένη', 14, 'Δεν ξεκίνησε']];
    rows.forEach(([t, w, d, s], i) => { const r = 3 + i; put(r, 0, t); put(r, 1, w); put(r, 2, `=TODAY()+${d}`, { numFmt: 'd/m/yyyy' }); put(r, 3, s); });
    widths([240, 120, 100, 130, 240]);
  });
  wb.tables.push({ name: 'Εργασίες', sheet: 0, r1: 2, c1: 0, r2: 5, c2: 4, header: true, totals: false, columns: ['Εργασία', 'Υπεύθυνος', 'Προθεσμία', 'Κατάσταση', 'Σημειώσεις'], style: 'TableStyleMedium7', rowStripes: true, filter: true, filterCols: {} });
  wb.sheets[0].validations.push({ ranges: [{ r1: 3, c1: 3, r2: 200, c2: 3 }], type: 'list', formulas: ['"Δεν ξεκίνησε,Σε εξέλιξη,Ολοκληρώθηκε"'], allowBlank: true });
  wb.sheets[0].cf.push({ ranges: [{ r1: 3, c1: 0, r2: 200, c2: 4 }], type: 'expression', formulas: ['$D4="Ολοκληρώθηκε"'], style: { font: { color: '#8a929c', s: true } }, priority: 1 });
  return wb;
}

function expenses() {
  const wb = book('Έξοδα'); const { put, row, widths, height } = writer(wb);
  const cols = ['Ημερομηνία', 'Κατηγορία', 'Περιγραφή', 'Ποσό'];
  wb.transact(() => {
    put(0, 0, 'Παρακολούθηση εξόδων', TITLE); height(0, 32);
    put(1, 0, 'Σύνολο:', { font: { b: true } }); put(1, 1, '=SUM(D4:D500)', { font: { b: true, color: '#1d6b41' }, numFmt: EUR });
    row(2, 0, cols, H);
    const data = [[-9, 'Τρόφιμα', 'Σούπερ μάρκετ', 64.3], [-7, 'Μεταφορές', 'Καύσιμα', 45], [-4, 'Λογαριασμοί', 'Ρεύμα', 82.15], [-2, 'Ψυχαγωγία', 'Σινεμά', 18], [-1, 'Τρόφιμα', 'Φούρνος', 6.4]];
    data.forEach(([d, c, t, a], i) => { const r = 3 + i; put(r, 0, `=TODAY()${d}`, { numFmt: 'd/m/yyyy' }); put(r, 1, c); put(r, 2, t); put(r, 3, a, { numFmt: EUR }); });
    put(0, 5, 'Ανά κατηγορία', { font: { b: true } });
    ['Τρόφιμα', 'Μεταφορές', 'Λογαριασμοί', 'Ψυχαγωγία', 'Άλλα'].forEach((c, i) => { put(1 + i, 5, c); put(1 + i, 6, `=SUMIF(B:B,F${2 + i},D:D)`, { numFmt: EUR }); });
    widths([100, 130, 220, 100, 24, 130, 100]);
  });
  wb.tables.push({ name: 'Έξοδα', sheet: 0, r1: 2, c1: 0, r2: 7, c2: 3, header: true, totals: false, columns: cols, style: 'TableStyleMedium7', rowStripes: true, filter: true, filterCols: {} });
  return wb;
}

function schedule() {
  const wb = book('Πρόγραμμα'); const { put, row, widths, sh } = writer(wb);
  const days = ['Δευτέρα', 'Τρίτη', 'Τετάρτη', 'Πέμπτη', 'Παρασκευή'];
  wb.transact(() => {
    put(0, 0, 'Εβδομαδιαίο πρόγραμμα', TITLE);
    row(2, 0, ['Ώρα', ...days], (i) => ({ ...H, align: { h: 'center', v: 'center' } }));
    for (let i = 0; i < 10; i++) {
      const r = 3 + i; put(r, 0, `${8 + i}:00`, { font: { color: '#5a6371' }, align: { h: 'center' } });
      for (let c = 1; c <= 5; c++) put(r, c, null, { border: { b: { style: 'thin', color: '#dde1e6' }, r: { style: 'thin', color: '#dde1e6' } }, fill: i % 2 ? { color: '#f3f8f5' } : undefined });
    }
    widths([70, 130, 130, 130, 130, 130]);
    sh.props.freeze = { r: 3, c: 1 };
  });
  return wb;
}

const g = (cells) => `<div class="tg-grid">${cells.map((c) => `<i class="${c}"></i>`).join('')}</div>`;
export const TEMPLATES = [
  { id: 'budget', name: 'Προϋπολογισμός', desc: 'Έσοδα, έξοδα, υπόλοιπο', build: budget, thumb: g(['ttl', '', '', '', '', '', '', '', 'h', 'h', '', '', 't', 'n', '', '', 't', 'n', '', '', 'b', 'b', '', '', '', '', '', '', 'h', 'h', 'h', 'h', 't', 'n', 'n', 'n', 't', 'n', 'n', 'n', 't', 'n', 'n', 'n', 't', 'n', 'n', 'n', 'b', 'b', 'b', 'b']) },
  { id: 'invoice', name: 'Τιμολόγιο', desc: 'Με ΦΠΑ και σύνολα', build: invoice, thumb: g(['ttl', '', '', '', '', '', '', 't', '', '', '', 't', 't', '', 't', '', '', '', '', '', 'h', 'h', 'h', 'h', 't', 'n', 'n', 'n', 't', 'n', 'n', 'n', '', '', '', '', '', '', '', '', '', '', 't', 'n', '', '', 't', 'n', '', '', 'b', 'b']) },
  { id: 'todo', name: 'Λίστα εργασιών', desc: 'Υπεύθυνοι και προθεσμίες', build: todo, thumb: g(['ttl', '', '', '', '', '', '', '', 'h', 'h', 'h', 'h', 'ck', 't', 'n', 't', 's', 's', 's', 's', 'ck', 't', 'n', 't', 's', 's', 's', 's', 'ck', 't', 'n', 't']) },
  { id: 'expenses', name: 'Παρακολούθηση εξόδων', desc: 'Πίνακας με κατηγορίες', build: expenses, thumb: g(['ttl', '', '', '', '', '', '', '', 'h', 'h', 'h', 'h', 't', 't', 't', 'n', 's', 's', 's', 's', 't', 't', 't', 'n', 's', 's', 's', 's']) + '<div class="tg-bars"><i style="height:70%"></i><i style="height:45%"></i><i style="height:90%"></i><i style="height:30%"></i></div>' },
  { id: 'schedule', name: 'Εβδομαδιαίο πρόγραμμα', desc: 'Ώρες × ημέρες', build: schedule, thumb: g(['ttl', '', '', '', '', '', '', '', 'h', 'h', 'h', 'h', 't', '', 's', '', 't', 's', '', '', 't', '', '', 's', 't', 's', '', '', 't', '', 's', '', 't', '', '', '']) },
];
