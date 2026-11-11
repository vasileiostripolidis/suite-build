// Διάταξη σελίδας σε .xlsx: sheetPr/pageSetUpPr, printOptions, pageMargins, pageSetup, headerFooter, row/colBreaks.
import { tag, esc, kid, kids, text } from './xml.js';
import { PAPERS, paperByCode, DEFAULT_PAGE, joinHF, splitHF } from '../core/print.js';

/** { pr: στοιχείο για το sheetPr, tail: στοιχεία μετά τις επικυρώσεις } */
export function pageXml(sh) {
  const p = sh.props.page || {}; const m = { ...DEFAULT_PAGE.margins, ...(p.margins || {}) };
  const fit = p.fitW != null || p.fitH != null;
  const po = p.gridlines || p.headings || p.centerH || p.centerV ? tag('printOptions', { horizontalCentered: p.centerH ? 1 : null, verticalCentered: p.centerV ? 1 : null, headings: p.headings ? 1 : null, gridLines: p.gridlines ? 1 : null }) : '';
  const margins = tag('pageMargins', { left: m.l, right: m.r, top: m.t, bottom: m.b, header: m.h, footer: m.f });
  const setup = !sh.props.page ? '' : tag('pageSetup', {
    paperSize: PAPERS[p.paper || 'A4']?.code ?? 9, scale: !fit && p.scale && p.scale !== 100 ? Math.round(p.scale) : null,
    firstPageNumber: p.firstPage || null, fitToWidth: fit ? p.fitW ?? 0 : null, fitToHeight: fit ? p.fitH ?? 0 : null,
    pageOrder: p.order === 'over' ? 'overThenDown' : null, orientation: p.orientation === 'landscape' ? 'landscape' : 'portrait', useFirstPageNumber: p.firstPage ? 1 : null, blackAndWhite: p.bw ? 1 : null,
  });
  const hdr = joinHF(p.header); const ftr = joinHF(p.footer);
  const hf = hdr || ftr ? `<headerFooter>${hdr ? `<oddHeader>${esc(hdr)}</oddHeader>` : ''}${ftr ? `<oddFooter>${esc(ftr)}</oddFooter>` : ''}</headerFooter>` : '';
  const brk = (name, list, max) => (list?.length ? `<${name} count="${list.length}" manualBreakCount="${list.length}">${list.map((i) => tag('brk', { id: i, max, man: 1 })).join('')}</${name}>` : '');
  return { pr: fit ? '<pageSetUpPr fitToPage="1"/>' : '', tail: po + margins + setup + hf + brk('rowBreaks', sh.props.rowBreaks, 16383) + brk('colBreaks', sh.props.colBreaks, 1048575) };
}
/** Ανάγνωση στο sh.props.page (μόνο όταν υπάρχει κάτι διαφορετικό από τα προεπιλεγμένα). */
export function readPage(x, sh) {
  const page = {}; let any = false;
  const pm = kid(x, 'pageMargins'); if (pm) { const a = pm.a; const m = { l: +a.left, r: +a.right, t: +a.top, b: +a.bottom, h: +a.header, f: +a.footer }; if (Object.values(m).every(Number.isFinite)) { page.margins = m; any = any || ['l', 'r', 't', 'b', 'h', 'f'].some((k) => Math.abs(m[k] - DEFAULT_PAGE.margins[k]) > 1e-6); } }
  const po = kid(x, 'printOptions'); const on = (v) => v === '1' || v === 'true';
  if (po) { page.centerH = on(po.a.horizontalCentered); page.centerV = on(po.a.verticalCentered); page.headings = on(po.a.headings); page.gridlines = on(po.a.gridLines); any = any || page.centerH || page.centerV || page.headings || page.gridlines; }
  const ps = kid(x, 'pageSetup');
  if (ps) {
    const a = ps.a; if (a.paperSize) page.paper = paperByCode(a.paperSize); if (a.orientation === 'landscape') page.orientation = 'landscape';
    if (a.scale && +a.scale !== 100) page.scale = +a.scale; if (a.pageOrder === 'overThenDown') page.order = 'over'; if (on(a.useFirstPageNumber) && a.firstPageNumber) page.firstPage = +a.firstPageNumber; if (on(a.blackAndWhite)) page.bw = true;
    const fitPr = kid(kid(x, 'sheetPr'), 'pageSetUpPr');
    if (fitPr && on(fitPr.a.fitToPage)) { const w = a.fitToWidth != null ? +a.fitToWidth : 1; const h = a.fitToHeight != null ? +a.fitToHeight : 1; page.fitW = w || null; page.fitH = h || null; if (!page.fitW && !page.fitH) page.fitW = 1; }
    any = any || page.paper && page.paper !== 'A4' || !!page.orientation || page.scale || page.order || page.firstPage || page.fitW || page.fitH;
  }
  const hf = kid(x, 'headerFooter');
  if (hf) { const h = text(kid(hf, 'oddHeader')); const f = text(kid(hf, 'oddFooter')); if (h) { page.header = splitHF(h); any = true; } if (f) { page.footer = splitHF(f); any = true; } }
  const brks = (name) => kids(kid(x, name), 'brk').filter((b) => b.a.man !== '0').map((b) => +b.a.id).filter((n) => n > 0);
  const rb = brks('rowBreaks'); const cb = brks('colBreaks'); if (rb.length) sh.props.rowBreaks = rb; if (cb.length) sh.props.colBreaks = cb;
  if (any) sh.props.page = Object.fromEntries(Object.entries(page).filter(([, v]) => v !== false && v != null));
}
