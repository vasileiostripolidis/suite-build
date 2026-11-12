// Εμφάνιση εικόνων EMF/WMF (συνηθισμένες σε έγγραφα Word και σε προεπισκοπήσεις αντικειμένων OLE) ως SVG.
// Χρησιμοποιεί τους αναλυτές EMFJS/WMFJS του rtf.js (MIT), που φορτώνονται μόνο όταν χρειαστούν.
let E = null; let Wm = null;
async function libs() {
  if (!E) { const m = await import('rtf.js/dist/EMFJS.bundle.min.js'); E = m.default?.Renderer ? m.default : m.EMFJS || m.default || m; }
  if (!Wm) { const m = await import('rtf.js/dist/WMFJS.bundle.min.js'); Wm = m.default?.Renderer ? m.default : m.WMFJS || m.default || m; }
  try { E.loggingEnabled?.(false); Wm.loggingEnabled?.(false); } catch { /* */ }
}
function emfBounds(u8) { const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength); const l = dv.getInt32(8, true); const t = dv.getInt32(12, true); const r = dv.getInt32(16, true); const b = dv.getInt32(20, true); const fl = dv.getInt32(24, true); const ft = dv.getInt32(28, true); const fr = dv.getInt32(32, true); const fb = dv.getInt32(36, true); return { w: r - l + 1, h: b - t + 1, mmw: (fr - fl) / 100, mmh: (fb - ft) / 100 }; }
/** Μετατρέπει EMF ή WMF σε data URL SVG· επιστρέφει { src, w, h } (px) ή null. */
async function viaWindows(u8, kind) {
  const P = await import('../core/platform.js'); if (!P.isDesktop) return null;
  try {
    const { invoke } = await import('@tauri-apps/api/core'); const dir = (await invoke('temp_dir')).replace(/[\\/]$/, ''); const sep = dir.includes('\\') ? '\\' : '/';
    const id = Date.now().toString(36) + Math.random().toString(36).slice(2, 6); const src = `${dir}${sep}DOC-mf-${id}.${kind}`; const dst = `${dir}${sep}DOC-mf-${id}.png`;
    await invoke('write_file', u8, { headers: { 'x-path': encodeURIComponent(src) } });
    await invoke('metafiles_to_png', { files: [[src, dst]], scale: 2 });
    const f = await P.readPath(dst); const png = new Uint8Array(f.data); if (png.length < 60) return null;
    const dv = new DataView(png.buffer, png.byteOffset); const w = dv.getUint32(16) / 2; const h = dv.getUint32(20) / 2;
    let b = ''; for (let i = 0; i < png.length; i += 0x8000) b += String.fromCharCode(...png.subarray(i, i + 0x8000));
    return { src: 'data:image/png;base64,' + btoa(b), w: Math.round(w), h: Math.round(h) };
  } catch (e) { console.warn('metafile (windows)', e); return null; }
}
export async function metafileToSvg(bytes, kind) {
  { const u = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes); const r = await viaWindows(u, kind); if (r) return r; }
  try {
    await libs();
    const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    const ab = u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength);
    let w; let h; let svg;
    if (kind === 'emf') {
      const b = emfBounds(u8); w = Math.max(1, Math.round(b.mmw > 0 ? (b.mmw / 25.4) * 96 : b.w)); h = Math.max(1, Math.round(b.mmh > 0 ? (b.mmh / 25.4) * 96 : b.h));
      const r = new E.Renderer(ab); svg = r.render({ width: w + 'px', height: h + 'px', xExt: Math.round(b.mmw * 100) || b.w, yExt: Math.round(b.mmh * 100) || b.h, mapMode: 8 });
    } else {
      const dv = new DataView(ab); let xExt = 1000; let yExt = 1000; let inch = 1440;
      if (dv.getUint32(0, true) === 0x9ac6cdd7) { const l = dv.getInt16(6, true); const t = dv.getInt16(8, true); const r0 = dv.getInt16(10, true); const b0 = dv.getInt16(12, true); inch = dv.getUint16(14, true) || 1440; xExt = r0 - l; yExt = b0 - t; }
      w = Math.max(1, Math.round((xExt / inch) * 96)); h = Math.max(1, Math.round((yExt / inch) * 96));
      const r = new Wm.Renderer(ab); svg = r.render({ width: w + 'px', height: h + 'px', xExt, yExt, mapMode: 8 });
    }
    if (!svg) return null;
    const s = new XMLSerializer().serializeToString(svg);
    if (/NaN/.test(s)) return null;
    return { src: 'data:image/svg+xml;base64,' + btoa(unescape(encodeURIComponent(s))), w, h };
  } catch (e) { console.warn('metafile', e); return null; }
}
