// Λειτουργία πράκτορα (Agent Mode) του Claude: αλλαγές ανά παράγραφο σε πολλά βήματα, χωρίς να χάνονται
// τα ειδικά στοιχεία του εγγράφου. Κάθε στοιχείο που δεν είναι απλό κείμενο (πεδία, στοιχεία ελέγχου, υποσημειώσεις,
// παραπομπές, εικόνες/γραφήματα, εξισώσεις, σελιδοδείκτες, καταχωρίσεις ευρετηρίου…) γίνεται σημάδι ⟦kN⟧ που το Claude
// κρατά αυτούσιο· τα ειδικά μπλοκ (πίνακες περιεχομένων, ευρετήρια, αλλαγές ενότητας, γραφήματα, φόρμες…) γίνονται ⟦bN⟧.
// Μετά την απάντηση τα σημάδια αντικαθίστανται με τα πρωτότυπα, άρα δεν χάνεται καμία ιδιότητα.
import { DOMSerializer } from '@tiptap/pm/model';
import { generateJSON } from '@tiptap/core';
import { editor } from '../app/editor.js';
import { setDirty } from '../app/ui.js';
import { layoutPageBreaks } from '../editor/layout.js';

const TEXT_BLOCKS = new Set(['paragraph', 'heading', 'blockquote', 'bulletList', 'orderedList', 'taskList', 'table', 'codeBlock', 'columns']);
const INLINE_OK = new Set(['text', 'hardBreak']);

/** Έγγραφο → HTML με αριθμημένα μπλοκ και σημάδια διατήρησης. */
export function agentDocHtml() {
  const keep = new Map(); let k = 0; let b = 0;
  const ser = DOMSerializer.fromSchema(editor.schema); const div = document.createElement('div'); let n = 0;
  const tokenize = (node) => {
    // αντικατάσταση των inline στοιχείων με κείμενο-σημάδι
    const json = node.toJSON();
    const walk = (j) => {
      if (!j.content) return j;
      j.content = j.content.map((c) => { if (c.type && !INLINE_OK.has(c.type) && editor.schema.nodes[c.type]?.isInline) { const id = 'k' + (++k); keep.set(id, c); return { type: 'text', text: `⟦${id}⟧`, ...(c.marks ? { marks: c.marks } : {}) }; } return walk(c); });
      return j;
    };
    return editor.schema.nodeFromJSON(walk(json));
  };
  editor.state.doc.forEach((node) => {
    let el;
    if (TEXT_BLOCKS.has(node.type.name)) el = ser.serializeNode(tokenize(node));
    else { const id = 'b' + (++b); keep.set(id, node.toJSON()); el = document.createElement('p'); el.textContent = `⟦${id}⟧`; el.setAttribute('data-kind', node.type.name); }
    if (el.nodeType === 1) el.setAttribute('data-p', String(++n)); div.appendChild(el);
  });
  return { html: div.innerHTML, keep };
}

/** HTML του Claude → κόμβοι, με επαναφορά των σημαδιών στα πρωτότυπα. */
export function agentNodes(html, keep) {
  const json = generateJSON(html, editor.extensionManager.extensions);
  const fix = (j) => {
    if (!j.content) return j;
    const out = [];
    for (const c of j.content) {
      if (c.type === 'paragraph' && c.content?.length === 1 && c.content[0].type === 'text' && /^\s*⟦(b\d+)⟧\s*$/.test(c.content[0].text) && keep.has(c.content[0].text.trim().slice(1, -1))) { out.push(keep.get(c.content[0].text.trim().slice(1, -1))); continue; }
      if (c.type === 'text' && /⟦k\d+⟧/.test(c.text)) {
        for (const part of c.text.split(/(⟦k\d+⟧)/)) { if (!part) continue; const m = part.match(/^⟦(k\d+)⟧$/); if (m && keep.has(m[1])) out.push(keep.get(m[1])); else out.push({ ...c, text: part }); }
        continue;
      }
      out.push(fix(c));
    }
    j.content = out; return j;
  };
  return fix(json).content || [];
}

/** Θέσεις μπλοκ ανώτατου επιπέδου. */
function blocks() { const out = []; editor.state.doc.forEach((node, pos) => out.push({ node, pos })); return out; }

/** Εφαρμογή των αλλαγών του πράκτορα (από το τέλος προς την αρχή ώστε να ισχύουν οι αριθμοί). Επιστρέφει πλήθος. */
export function applyAgentEdits(edits, keep) {
  const list = blocks(); const tr = editor.state.tr; let n = 0;
  const sorted = [...edits].filter((e) => e && e.p).sort((a, b) => b.p - a.p);
  for (const e of sorted) {
    const blk = list[e.p - 1]; if (!blk && e.op !== 'insert_after') continue;
    const from = blk ? tr.mapping.map(blk.pos) : tr.doc.content.size; const to = blk ? tr.mapping.map(blk.pos + blk.node.nodeSize) : from;
    try {
      if (e.op === 'delete_block') { tr.delete(from, to); n++; }
      else if (e.op === 'replace_block' || e.op === 'insert_after' || e.op === 'insert_before') {
        const nodes = agentNodes(e.html || '<p></p>', keep).map((j) => editor.schema.nodeFromJSON(j)); if (!nodes.length) continue;
        if (e.op === 'replace_block') tr.replaceWith(from, to, nodes); else if (e.op === 'insert_after') tr.insert(to, nodes); else tr.insert(from, nodes);
        n++;
      }
    } catch (err) { console.warn('agent edit', e, err); }
  }
  if (n) { editor.view.dispatch(tr.scrollIntoView()); setDirty(true); layoutPageBreaks(editor); }
  return n;
}

export const AGENT_SYSTEM = `Είσαι ο πράκτορας (Agent Mode) του επεξεργαστή κειμένου «DOC». Εκτελείς εργασίες στο έγγραφο σε βήματα.
Λαμβάνεις το έγγραφο ως HTML: κάθε μπλοκ έχει data-p="n". Τα σημάδια ⟦k…⟧ (μέσα στο κείμενο) και ⟦b…⟧ (ολόκληρο μπλοκ) είναι ειδικά στοιχεία
(πεδία, φόρμες, υποσημειώσεις, παραπομπές, εικόνες, γραφήματα, πίνακες περιεχομένων κ.λπ.): ΔΕΝ τα αλλάζεις, ΔΕΝ τα σβήνεις και ΔΕΝ τα αντιγράφεις·
όταν ξαναγράφεις ένα μπλοκ που τα περιέχει, τα κρατάς ακριβώς όπως είναι (μπορείς να τα μετακινήσεις στο ίδιο μπλοκ).
Απάντησε ΜΟΝΟ με JSON:
{"reply":"τι έκανες/τι θα κάνεις","edits":[...],"ops":[...],"continue":false}
Κάθε edit: {"op":"replace_block","p":n,"html":"…"} | {"op":"insert_after","p":n,"html":"…"} | {"op":"insert_before","p":n,"html":"…"} | {"op":"delete_block","p":n}.
Οι αριθμοί p αναφέρονται στο έγγραφο όπως σου δόθηκε σε αυτό το βήμα. Άλλαξε μόνο ό,τι χρειάζεται· μην ξαναγράφεις μπλοκ που δεν αλλάζουν.
HTML: <p>, <h1>-<h4>, <strong>, <em>, <u>, <s>, <ul>, <ol>, <li>, <blockquote>, <table>, <tr>, <td>, <th>, <a>, <br>, <span style="color:..;font-size:..pt">, <mark>.
Το "ops" δέχεται τις ίδιες ενέργειες με τη συνηθισμένη λειτουργία (comment, header, footer, margins, orientation, toc, fill_control κ.λπ.).
Αν η εργασία θέλει κι άλλα βήματα (π.χ. να δεις το αποτέλεσμα πριν συνεχίσεις), βάλε "continue": true. Το πολύ 6 βήματα.`;
