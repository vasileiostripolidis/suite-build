// Παράθυρα διαλόγου.
import { icons } from './icons.js';

/** Γενικό παράθυρο: επιστρέφει Promise με τα πεδία της φόρμας (ή null αν ακυρωθεί). */
export function dialog({ title, body, ok = 'OK', cancel = 'Άκυρο', onOpen, width }) {
  return new Promise((resolve) => {
    const prev = document.activeElement;
    const d = document.createElement('dialog'); if (width) d.style.width = width;
    d.innerHTML = `<form method="dialog"><div class="dlg-h">${title}</div><div class="dlg-b">${body}</div><div class="dlg-f">${cancel ? `<button class="pbtn" value="cancel" type="button" data-x>${cancel}</button>` : ''}${ok ? `<button class="pbtn primary" value="ok">${ok}</button>` : ''}</div></form>`;
    document.body.appendChild(d); icons(d);
    const form = d.querySelector('form'); let res = null;
    form.addEventListener('submit', (e) => { e.preventDefault(); const fd = new FormData(form); res = Object.fromEntries(fd.entries()); for (const cb of form.querySelectorAll('input[type=checkbox]')) res[cb.name] = cb.checked; d.close(); });
    d.querySelector('[data-x]')?.addEventListener('click', () => d.close());
    d.addEventListener('close', () => { d.remove(); resolve(res); prev?.focus?.(); });
    d.showModal(); onOpen?.(d, (v) => { res = v; d.close(); });
    const first = d.querySelector('input:not([type=radio]):not([type=checkbox]), select, textarea'); first?.focus(); first?.select?.();
  });
}
export const confirmBox = (msg, ok = 'Ναι', title = 'PPT') => dialog({ title, body: `<p style="max-width:440px;margin:0">${msg}</p>`, ok }).then((r) => !!r);
