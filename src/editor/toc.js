// Πίνακας περιεχομένων με αυτόματη ενημέρωση και αριθμούς σελίδων.
import { Node } from '@tiptap/core';
import { debounce } from './util.js';

export const TableOfContents = Node.create({
  name: 'toc',
  group: 'block',
  atom: true,
  selectable: true,
  addAttributes() { return { maxLevel: { default: 3, parseHTML: (el) => +el.getAttribute('data-max') || 3 } }; },
  parseHTML() { return [{ tag: 'div[data-toc]' }]; },
  renderHTML({ HTMLAttributes }) { return ['div', { 'data-toc': '', 'data-max': HTMLAttributes.maxLevel, class: 'toc' }]; },
  addNodeView() {
    return ({ editor, node }) => {
      const dom = document.createElement('div');
      dom.className = 'toc';
      dom.setAttribute('data-toc', '');
      dom.contentEditable = 'false';
      const render = () => {
        const items = [];
        editor.state.doc.descendants((n, pos) => {
          if (n.type.name === 'heading' && n.attrs.level <= (node.attrs.maxLevel || 3) && n.textContent.trim()) items.push({ level: n.attrs.level, text: n.textContent, pos });
        });
        dom.innerHTML = '<div class="toc-title">Πίνακας περιεχομένων</div>' + (items.length
          ? items.map((i) => `<a class="toc-l${i.level}" data-pos="${i.pos}"><span class="t"></span><span class="dots"></span><span class="pg"></span></a>`).join('')
          : '<div class="toc-empty">Πρόσθεσε επικεφαλίδες (Επικεφ. 1–3) για να εμφανιστούν εδώ.</div>');
        setTimeout(() => {
          const st = editor.storage.PaginationPlus || {};
          const stride = (st.pageHeight || 1123) + (st.pageGap ?? 28);
          const root = editor.view.dom; const rr = root.getBoundingClientRect();
          const scale = rr.height / (root.offsetHeight || 1) || 1;
          dom.querySelectorAll('a').forEach((a, k) => {
            const nd = editor.view.nodeDOM(items[k].pos);
            if (!nd || !nd.getBoundingClientRect) return;
            const top = (nd.getBoundingClientRect().top - rr.top) / scale;
            a.querySelector('.pg').textContent = String(Math.floor(top / stride) + 1);
          });
        }, 120);
        dom.querySelectorAll('a').forEach((a, k) => {
          a.querySelector('.t').textContent = items[k].text;
          a.onclick = (e) => {
            e.preventDefault();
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
      return { dom, destroy: () => { editor.off('update', onUpd); editor.off('transaction', onTr); }, ignoreMutation: () => true };
    };
  },
});
