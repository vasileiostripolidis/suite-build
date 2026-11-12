// Στυλ βιβλιογραφίας του Word (.xsl): εκτέλεση με τον XSLTProcessor του προγράμματος περιήγησης.
// Το Word καλεί το XSL με διαφορετικές «ερωτήσεις»: b:StyleNameLocalized (όνομα), b:Citation (παραπομπή), b:Bibliography (λίστα).
// Οι επεκτάσεις msxsl:node-set (Microsoft) μετατρέπονται σε exsl:node-set που υποστηρίζει ο libxslt.
import { sourcesToBXml } from '../io/docprops.js';

const B = 'http://schemas.openxmlformats.org/officeDocument/2006/bibliography';
const cache = new Map();
export const xslStore = { list: () => [], lcid: () => 1032, onReady: null };

function prepare(xsl) {
  let t = xsl.replace(/^﻿/, '');
  if (/msxsl:node-set|urn:schemas-microsoft-com:xslt/.test(t)) {
    t = t.replace(/msxsl:node-set\(/g, 'exsl:node-set(');
    if (!/xmlns:exsl=/.test(t)) t = t.replace(/<xsl:stylesheet\b/, '<xsl:stylesheet xmlns:exsl="http://exslt.org/common"');
    t = t.replace(/extension-element-prefixes="([^"]*)"/, (m, v) => `extension-element-prefixes="${v.replace(/\bmsxsl\b/, '').trim()} exsl"`);
  }
  return t;
}
function browserProc(xslText) {
  if (typeof XSLTProcessor === 'undefined') return null;
  try { const p = new XSLTProcessor(); p.importStylesheet(new DOMParser().parseFromString(prepare(xslText), 'application/xml')); return p; } catch { return null; }
}
function browserRun(xslText, xml) {
  const p = browserProc(xslText); if (!p) return null;
  try { const d = p.transformToDocument(new DOMParser().parseFromString(xml, 'application/xml')); const body = d?.body || d?.querySelector?.('body'); return body ? body.innerHTML : d?.documentElement ? new XMLSerializer().serializeToString(d.documentElement) : null; } catch { return null; }
}
const bodyOf = (html) => { const m = String(html || '').match(/<body[^>]*>([\s\S]*)<\/body>/i); return (m ? m[1] : String(html || '')).replace(/<script[\s\S]*?<\/script>/gi, '').replace(/\son\w+="[^"]*"/gi, ''); };
/** Εκτέλεση: MSXML (εφαρμογή Windows) ή XSLTProcessor (πρόγραμμα περιήγησης). */
export async function transformMany(xslText, xmls) {
  if (window.__TAURI_INTERNALS__) { try { const { invoke } = await import('@tauri-apps/api/core'); const out = await invoke('xslt_transform', { xsl: xslText, xmls }); return out.map((h) => (h ? bodyOf(h) : null)); } catch (e) { console.warn('xslt', e); } }
  return xmls.map((x) => { const h = browserRun(xslText, x); return h == null ? null : bodyOf(h); });
}
let queue = new Map(); let timer = null;
function run(id0, xml) {
  const id = String(id0).replace(/^xsl:/, '');
  const key = id + '\u0001' + xml; if (cache.has(key)) return cache.get(key);
  const st = xslStore.list().find((x) => x.id === id); if (!st) return null;
  if (!queue.has(id)) queue.set(id, new Set()); queue.get(id).add(xml);
  clearTimeout(timer); timer = setTimeout(flush, 30);
  return null;
}
async function flush() {
  const q = queue; queue = new Map(); let any = false;
  for (const [id, set] of q) {
    const st = xslStore.list().find((x) => x.id === id); if (!st) continue; const xmls = [...set];
    const out = await transformMany(st.xsl, xmls);
    xmls.forEach((x, i) => { cache.set(id + '\u0001' + x, out[i]); if (out[i] != null) any = true; });
  }
  if (cache.size > 800) { const keep = [...cache].slice(-400); cache.clear(); keep.forEach(([k, v]) => cache.set(k, v)); }
  if (any) xslStore.onReady?.();
}
/** Όνομα στυλ από το ίδιο το XSL (όπως το δείχνει το Word). */
export async function xslStyleName(xslText) {
  for (const q of ['StyleNameLocalized', 'StyleName']) {
    const [h] = await transformMany(xslText, [`<b:${q} xmlns:b="${B}"><b:Lcid>1032</b:Lcid></b:${q}>`]);
    const t = (h || '').replace(/<[^>]+>/g, '').trim(); if (t && t.length < 120) return t;
  }
  return null;
}
export function xslCitation(id, sources, opts = {}) {
  const x = (v) => String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;');
  const xml = `<b:Citation xmlns:b="${B}"><b:LCID>${xslStore.lcid()}</b:LCID>${sourcesToBXml(sources, { guid: false })}${opts.first ? '<b:FirstAuthor/>' : ''}${opts.last ? '<b:LastAuthor/>' : ''}${opts.pages ? `<b:Pages>${x(opts.pages)}</b:Pages>` : ''}${opts.noAuthor ? '<b:NoAuthor/>' : ''}${opts.noYear ? '<b:NoYear/>' : ''}${opts.noTitle ? '<b:NoTitle/>' : ''}</b:Citation>`;
  const h = run(id, xml); if (h == null) return null;
  const d = document.createElement('div'); d.innerHTML = h; return d.textContent.trim() || null;
}
export function xslBibliography(id, sources) {
  const xml = `<b:Bibliography xmlns:b="${B}"><b:Locals><b:LCID>${xslStore.lcid()}</b:LCID></b:Locals>${sourcesToBXml(sources, { guid: false })}</b:Bibliography>`;
  return run(id, xml);
}
export function resetXslCache() { cache.clear(); }
