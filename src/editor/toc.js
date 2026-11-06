// Πίνακας περιεχομένων με αυτόματη ενημέρωση και αριθμούς σελίδων.
// cfg: { min, max, leader: dots|dashes|line|none, pages, right, links, styles: {styleId: level}, outline, tc, title, format }
import { Node } from '@tiptap/core';
import { debounce, esc } from './util.js';

export const tocCtx = { styleName: (id) => id };
export const TableOfContents = Node.create({
  name: 'toc',
  group: 'block',
  atom: true,
  selectable: true,
  addAttributes() {
    return {
      maxLevel: { default: 3, parseHTML: (el) => +el.getAttribute('data-max') || 3 },
      cfg: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-cfg')); } catch { return null; } } },
    };
  },
  parseHTML() { return [{ tag: 'div[data-toc]' }]; },
  renderHTML({ node }) { return ['div', { 'data-toc': '', 'data-max': node.attrs.maxLevel, ...(node.attrs.cfg ? { 'data-cfg': JSON.stringify(node.attrs.cfg) } : {}), class: 'toc' }]; },
  addNodeView() {
    return ({ editor, node }) => {
      const dom = document.createElement('div');
      dom.className = 'toc';
      dom.setAttribute('data-toc', '');
      dom.contentEditable = 'false';
      let cur = node;
      const render = () => {
        const c = { min: 1, max: cur.attrs.maxLevel || 3, leader: 'dots', pages: true, right: true, links: true, outline: true, tc: false, styles: {}, title: 'Πίνακας περιεχομένων', format: '', ...(cur.attrs.cfg || {}) };
        dom.className = `toc toc-fmt-${c.format || 'default'} toc-lead-${c.leader}${c.right ? '' : ' toc-noright'}`;
        const items = [];
        editor.state.doc.descendants((n, pos) => {
          let level = null;
          if (n.type.name === 'heading' && c.outline !== false) level = n.attrs.level;
          if (n.isTextblock && n.attrs?.pstyle && c.styles?.[n.attrs.pstyle]) level = c.styles[n.attrs.pstyle];
          if (n.type.name === 'paragraph' && n.attrs?.titleStyle && c.styles?.title) level = c.styles.title;
          if (level != null && level >= c.min && level <= c.max && n.textContent.trim()) items.push({ level, text: n.textContent, pos });
          if (c.tc && n.type.name === 'indexEntry' && n.attrs.kind === 'tc') { const lv = n.attrs.level || 1; if (lv >= c.min && lv <= c.max) items.push({ level: lv, text: n.attrs.term, pos }); }
          return true;
        });
        items.sort((a, b) => a.pos - b.pos);
        dom.innerHTML = (c.title ? `<div class="toc-title">${esc(c.title)}</div>` : '') + (items.length
          ? items.map((i) => `<a class="toc-l${i.level}" data-pos="${i.pos}"><span class="t"></span>${c.pages ? '<span class="dots"></span><span class="pg"></span>' : ''}</a>`).join('')
          : '<div class="toc-empty">Πρόσθεσε επικεφαλίδες (Επικεφ. 1–3) για να εμφανιστούν εδώ.</div>');
        if (c.pages) setTimeout(() => {
          const st = editor.storage.PaginationPlus || {};
          const stride = (st.pageHeight || 1123) + (st.pageGap ?? 28);
          const root = editor.view.dom; const rr = root.getBoundingClientRect();
          const scale = rr.height / (root.offsetHeight || 1) || 1;
          dom.querySelectorAll('a').forEach((a, k) => {
            let top;
            const nd = editor.view.nodeDOM(items[k].pos);
            if (nd?.getBoundingClientRect) top = nd.getBoundingClientRect().top; else { try { top = editor.view.coordsAtPos(items[k].pos).top; } catch { return; } }
            a.querySelector('.pg').textContent = String(Math.floor(((top - rr.top) / scale) / stride) + 1);
          });
        }, 120);
        dom.querySelectorAll('a').forEach((a, k) => {
          a.querySelector('.t').textContent = items[k].text;
          a.onclick = (e) => {
            e.preventDefault();
            if (!c.links && !e.ctrlKey) return;
            const p = +a.dataset.pos + 1;
            editor.chain().focus().setTextSelection(p).run();
            editor.view.domAtPos(p).node.parentElement?.scrollIntoView({ block: 'center', behavior: 'smooth' });
          };
        });
      };
      render();
      const onUpd = debounce(render, 250);
      const onTr = ({ transaction }) => { if (transaction.getMeta('tocRefresh')) render(); };
      editor.on('update', onUpd); editor.on('transaction', onTr);
      return { dom, update: (n) => { if (n.type !== cur.type) return false; cur = n; render(); return true; }, destroy: () => { editor.off('update', onUpd); editor.off('transaction', onTr); }, ignoreMutation: () => true };
    };
  },
});
