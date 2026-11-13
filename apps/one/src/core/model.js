// Μοντέλο: σημειωματάριο → ενότητες → σελίδες. Κάθε σελίδα έχει ελεύθερα τοποθετημένα πλαίσια σημειώσεων
// (όπως στο OneNote), μελάνι (πένα/μαρκαδόρος) και ρυθμίσεις εμφάνισης.
export const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
export const SECTION_COLORS = ['#8e5bd0', '#d0552f', '#2f8ad0', '#2e9e5b', '#c9a227', '#d04a8a', '#4a5bd0', '#3aa6a0', '#8a8f98', '#b8692e'];
export const NOTEBOOK_COLORS = ['#7a3fb0', '#1f5aa6', '#1e7a4c', '#b7472a', '#a6781f', '#a62a6b', '#2a7f8a', '#4b5563'];

export function newPage(title = '', level = 0) {
  const now = Date.now();
  return { id: uid(), title, created: now, modified: now, level, blocks: [], ink: [], bg: null, rules: 'none' };
}
export function newSection(name = 'Νέα ενότητα', color = SECTION_COLORS[0]) {
  return { id: uid(), name, color, pages: [newPage()] };
}
export function newNotebook(name = 'Σημειωματάριο', color = NOTEBOOK_COLORS[0]) {
  return { format: 'one-notebook', v: 1, id: uid(), name, color, created: Date.now(), sections: [newSection('Γρήγορες σημειώσεις', SECTION_COLORS[0])], trash: [] };
}
/** Ένα πλαίσιο σημειώσεων στη θέση (x, y) σε pt της σελίδας. */
export const newBlock = (x, y, html = '<p><br></p>', w = 480) => ({ id: uid(), x: Math.round(x), y: Math.round(y), w, html });

/** Έλεγχος και συμπλήρωση ενός σημειωματαρίου που διαβάστηκε από αρχείο. */
export function normalizeNotebook(o) {
  if (!o || typeof o !== 'object' || !Array.isArray(o.sections)) throw new Error('Δεν είναι σημειωματάριο ONE.');
  const nb = { format: 'one-notebook', v: 1, id: String(o.id || uid()), name: String(o.name || 'Σημειωματάριο'), color: String(o.color || NOTEBOOK_COLORS[0]), created: +o.created || Date.now(), sections: [], trash: Array.isArray(o.trash) ? o.trash : [] };
  for (const s of o.sections) {
    const sec = { id: String(s.id || uid()), name: String(s.name || 'Ενότητα'), color: String(s.color || SECTION_COLORS[0]), pages: [] };
    if (s.prot && typeof s.prot.salt === 'string' && typeof s.prot.data === 'string' && typeof s.prot.iv === 'string') sec.prot = { salt: s.prot.salt, iv: s.prot.iv, data: s.prot.data };
    for (const p of s.pages || []) sec.pages.push(normalizePage(p));
    nb.sections.push(sec);
  }
  return nb;
}
export function normalizePage(p) {
  const pg = { ...newPage(), ...p }; pg.id = String(pg.id); pg.title = String(pg.title || ''); pg.level = pg.level ? 1 : 0;
  pg.files = {}; for (const [k, f] of Object.entries(p.files || {})) if (f && typeof f.data === 'string' && /^[\w-]+$/.test(k)) pg.files[k] = { name: String(f.name || 'αρχείο').slice(0, 200), mime: String(f.mime || 'application/octet-stream').slice(0, 100), data: f.data, size: +f.size || 0 };
  pg.versions = (Array.isArray(p.versions) ? p.versions : []).slice(-15).map((v) => ({ at: +v.at || 0, title: String(v.title || ''), blocks: Array.isArray(v.blocks) ? v.blocks : [], ink: Array.isArray(v.ink) ? v.ink : [] }));
  pg.blocks = (Array.isArray(p.blocks) ? p.blocks : []).map((b) => ({ id: String(b.id || uid()), x: +b.x || 0, y: +b.y || 0, w: Math.max(80, +b.w || 480), html: String(b.html || '') }));
  pg.ink = (Array.isArray(p.ink) ? p.ink : []).filter((s) => Array.isArray(s.pts)).map((s) => ({ id: String(s.id || uid()), tool: s.tool === 'hl' ? 'hl' : 'pen', color: String(s.color || '#000'), size: +s.size || 2, pts: s.pts.map((q) => [+q[0] || 0, +q[1] || 0]) }));
  return pg;
}

/** Απλό κείμενο από HTML (για αναζήτηση και προεπισκόπηση). */
export function htmlText(html) {
  return String(html).replace(/<(br|\/p|\/div|\/li|\/h\d|\/tr)[^>]*>/gi, '\n').replace(/<\/t[dh]>/gi, '\t').replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&amp;/g, '&');
}
/** Τα πλαίσια με τη σειρά ανάγνωσης (από πάνω προς τα κάτω, μετά από αριστερά προς τα δεξιά). */
export const readingOrder = (page) => [...page.blocks].sort((a, b) => (Math.abs(a.y - b.y) < 12 ? a.x - b.x : a.y - b.y));
export const pageText = (page) => readingOrder(page).map((b) => htmlText(b.html).trim()).filter(Boolean).join('\n').replace(/\n{3,}/g, '\n\n').trim();
export const pageTitle = (page) => page.title.trim() || pageText(page).split('\n').find((l) => l.trim())?.trim().slice(0, 60) || 'Σελίδα χωρίς τίτλο';

/** Ετικέτες (όπως στο OneNote). Η κλάση μπαίνει στην παράγραφο. */
export const TAGS = [
  { id: 'todo', label: 'Εκκρεμότητα', key: '1', color: '#5b5fc7' },
  { id: 'important', label: 'Σημαντικό', key: '2', color: '#e3a008' },
  { id: 'question', label: 'Ερώτηση', key: '3', color: '#7a3fb0' },
  { id: 'remember', label: 'Να θυμηθώ', key: '4', color: '#d9a400' },
  { id: 'definition', label: 'Ορισμός', key: '5', color: '#2e9e5b' },
  { id: 'idea', label: 'Ιδέα', key: '6', color: '#d0552f' },
  { id: 'contact', label: 'Επαφή', key: '7', color: '#2f8ad0' },
  { id: 'critical', label: 'Κρίσιμο', key: '8', color: '#c4373c' },
];
export const PAGE_COLORS = [[null, 'Χωρίς χρώμα'], ['#fff9e6', 'Κρεμ'], ['#fdeceb', 'Ροζ'], ['#eaf4ea', 'Πράσινο'], ['#e8f1fb', 'Γαλάζιο'], ['#f2ebfa', 'Λιλά'], ['#f4f4f4', 'Γκρι'], ['#fff3e6', 'Πορτοκαλί']];
export const RULES = [['none', 'Χωρίς γραμμές'], ['narrow', 'Στενές γραμμές'], ['college', 'Γραμμές'], ['wide', 'Φαρδιές γραμμές'], ['grid-s', 'Μικρό πλέγμα'], ['grid', 'Πλέγμα'], ['grid-l', 'Μεγάλο πλέγμα']];
