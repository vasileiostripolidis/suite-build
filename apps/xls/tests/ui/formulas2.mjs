// Καρτέλα «Τύποι» και σύνδεσμοι: συναρτήσεις ανά κατηγορία, εντοπισμός προηγούμενων/εξαρτημένων, έλεγχος σφαλμάτων,
// αξιολόγηση τύπου, εισαγωγή/άνοιγμα/κατάργηση συνδέσμου, σύμβολο.
import puppeteer from 'puppeteer-core';
const b = await puppeteer.launch({ executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox'] });
const p = await b.newPage(); await p.setViewport({ width: 1600, height: 900 });
const errs = []; p.on('pageerror', (e) => errs.push(e.message)); p.on('console', (m) => { if (m.type() === 'error') errs.push(m.text()); });
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const res = []; const ok = (n, c, x = '') => res.push(`${c ? '✅' : '❌'} ${n}${x ? ` — ${x}` : ''}`);
const ev = (f, ...a) => p.evaluate(f, ...a);
const menuPick = (txt) => ev((t) => { const all = [...document.querySelectorAll('.menu button')]; const it = all.find((x) => x.textContent.trim() === t) || all.find((x) => x.textContent.includes(t)); if (!it) return false; for (const e of ['mousedown', 'mouseup', 'click']) it.dispatchEvent(new MouseEvent(e, { bubbles: true, cancelable: true })); return true; }, txt);
await p.goto('http://localhost:4175/'); await wait(1500);
await ev(() => indexedDB.deleteDatabase('xls-recovery')); await p.reload(); await wait(1500);
await ev(() => { const { S } = window.__xls; const d = S.doc; d.change('δοκιμή', () => { d.input(0, 0, 0, '10'); d.input(0, 1, 0, '20'); d.input(0, 2, 0, '=A1+A2'); d.input(0, 0, 1, '=A3*2'); d.input(0, 0, 2, '=1/0'); }); });
await wait(200);
await ev(() => window.__xls.commands.selectTab?.('formulas') || document.querySelector('.tab[data-tab="formulas"]').click()); await wait(200);

// προηγούμενα / εξαρτημένα
await ev(() => window.__xls.selectCell(2, 0)); await p.click('[data-cmd="tracePrecedents"]'); await wait(150);
ok('εντοπισμός προηγούμενων: 2 βέλη (A1, A2 → A3)', await ev(() => window.__xls.S.arrows.length === 2 && window.__xls.S.arrows.every((a) => a.to.r === 2 && a.to.c === 0)));
await p.click('[data-cmd="traceDependents"]'); await wait(150);
ok('εντοπισμός εξαρτημένων: + βέλος A3 → B1', await ev(() => window.__xls.S.arrows.some((a) => a.from.r1 === 2 && a.to.r === 0 && a.to.c === 1)));
await p.click('[data-cmd="removeArrows"]'); await wait(100);
ok('κατάργηση βελών', await ev(() => window.__xls.S.arrows.length === 0));

// έλεγχος σφαλμάτων
await p.click('[data-cmd="errorCheck"]'); await wait(300);
ok('έλεγχος σφαλμάτων: βρίσκει το C1 (#DIV/0!)', await ev(() => { const rows = [...document.querySelectorAll('dialog[open] .err-row')]; return rows.length === 1 && rows[0].textContent.includes('C1') && rows[0].textContent.includes('#DIV/0!'); }));
await ev(() => document.querySelector('dialog[open] .err-row').click()); await wait(100);
ok('κλικ στο σφάλμα: μετάβαση στο κελί', await ev(() => window.__xls.S.sel.r === 0 && window.__xls.S.sel.c === 2));
await ev(() => document.querySelector('dialog[open]').close()); await wait(100);

// αξιολόγηση τύπου
await ev(() => window.__xls.selectCell(0, 1)); await p.click('[data-cmd="evaluateFormula"]'); await wait(300);
await ev(() => document.querySelector('#evAll').click()); await wait(100);
const steps = await ev(() => [...document.querySelectorAll('#evBox div')].map((x) => x.textContent));
ok('αξιολόγηση τύπου βήμα-βήμα', steps[0] === '=A3*2' && steps.includes('=30*2') && /60/.test(steps.at(-1)), steps.join(' → '));
await ev(() => document.querySelector('dialog[open]').close()); await wait(100);

// συναρτήσεις ανά κατηγορία
await ev(() => window.__xls.selectCell(4, 0)); await p.click('[data-menu="fn_math"]'); await wait(200);
ok('μενού «Μαθηματικά»: περιέχει SUM και ROUND', await ev(() => { const t = [...document.querySelectorAll('.menu button')].map((x) => x.textContent); return t.some((x) => x.trim() === 'SUM') && t.some((x) => x.trim() === 'ROUND'); }));
await menuPick('ROUND'); await wait(200);
ok('επιλογή συνάρτησης: ξεκινά τύπος =ROUND(', await ev(() => (document.querySelector('#cellInput')?.value || document.querySelector('#fx')?.value || '').startsWith('=ROUND(')));
await p.keyboard.press('Escape'); await wait(100);
await p.click('[data-menu="fnRecent"]'); await wait(150);
ok('πρόσφατες: η ROUND πρώτη', await ev(() => document.querySelector('.menu button')?.textContent.trim() === 'ROUND'));
await p.keyboard.press('Escape'); await ev(() => document.querySelectorAll('.menu').forEach((m) => m.remove()));

// σύνδεσμος
await ev(() => window.__xls.selectCell(6, 0)); await ev(() => document.querySelector('.tab[data-tab="insert"]').click()); await wait(150);
await p.click('[data-cmd="insertLink"]'); await wait(300);
await ev(() => { const d = document.querySelector('dialog[open]'); d.querySelector('[name="text"]').value = 'Ιστοσελίδα'; d.querySelector('[name="url"]').value = 'example.com'; d.querySelector('form').requestSubmit(); }); await wait(300);
ok('εισαγωγή συνδέσμου (https:// προστίθεται)', await ev(() => { const { S } = window.__xls; const l = S.wb.sheets[0].props.links?.[0]; return l?.target === 'https://example.com' && S.wb.getInput(0, 6, 0) === 'Ιστοσελίδα'; }));
ok('ο σύνδεσμος εμφανίζεται μπλε και υπογραμμισμένος', await ev(() => { const { S } = window.__xls; const c = S.wb.sheets[0].cells.get(6 * 16384); const st = S.wb.styles[c?.s || 0]; return st?.font?.color?.toLowerCase?.() === '#0563c1' && !!st.font.u; }));
await ev(() => { window.__opened = []; window.open = (u) => { window.__opened.push(u); return null; }; });
await ev(() => window.__xls.commands.openLink()); await wait(100);
ok('άνοιγμα συνδέσμου', await ev(() => window.__opened[0] === 'https://example.com'));
await ev(() => window.__xls.commands.undo()); await wait(150);
ok('αναίρεση εισαγωγής συνδέσμου', await ev(() => !window.__xls.S.wb.sheets[0].props.links?.length));
await ev(() => window.__xls.commands.redo()); await wait(150);
await ev(() => window.__xls.commands.removeLink()); await wait(150);
ok('κατάργηση συνδέσμου', await ev(() => !window.__xls.S.wb.sheets[0].props.links?.length));
// Ctrl+K
await ev(() => window.__xls.selectCell(7, 0)); await p.keyboard.down('Control'); await p.keyboard.press('k'); await p.keyboard.up('Control'); await wait(300);
ok('Ctrl+K ανοίγει το παράθυρο συνδέσμου', await ev(() => !!document.querySelector('dialog[open] [name="url"]')));
await ev(() => document.querySelector('dialog[open]').close());
// σύμβολο
await p.click('[data-menu="symbolMenu"]'); await wait(200);
await ev(() => { const t = [...document.querySelectorAll('.menu .menu-tile')].find((x) => x.title === '€'); for (const e of ['mousedown', 'mouseup', 'click']) t.dispatchEvent(new MouseEvent(e, { bubbles: true, cancelable: true })); }); await wait(200);
ok('σύμβολο €', await ev(() => (document.querySelector('#cellInput')?.value || '').includes('€')));
ok('χωρίς σφάλματα JS', !errs.length, errs.join(' | '));
console.log(res.join('\n'));
await b.close();
