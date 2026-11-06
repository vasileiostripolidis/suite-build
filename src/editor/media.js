// Online βίντεο (YouTube, Vimeo, Dailymotion) και συνημμένα αρχεία (Αντικείμενο → Από αρχείο, εμφάνιση ως εικονίδιο).
import { Node, mergeAttributes } from '@tiptap/core';

/** Μετατρέπει διεύθυνση βίντεο σε διεύθυνση ενσωμάτωσης (ιδιωτικότητα: youtube-nocookie). */
export function videoEmbedUrl(url) {
  const u = String(url || '').trim();
  let m = u.match(/(?:youtube\.com\/(?:watch\?(?:.*&)?v=|embed\/|shorts\/|live\/)|youtu\.be\/)([\w-]{11})/);
  if (m) return { provider: 'youtube', src: `https://www.youtube-nocookie.com/embed/${m[1]}`, thumb: `https://i.ytimg.com/vi/${m[1]}/hqdefault.jpg` };
  m = u.match(/vimeo\.com\/(?:video\/)?(\d+)/); if (m) return { provider: 'vimeo', src: `https://player.vimeo.com/video/${m[1]}`, thumb: null };
  m = u.match(/dailymotion\.com\/video\/([a-z0-9]+)|dai\.ly\/([a-z0-9]+)/i); if (m) return { provider: 'dailymotion', src: `https://www.dailymotion.com/embed/video/${m[1] || m[2]}`, thumb: `https://www.dailymotion.com/thumbnail/video/${m[1] || m[2]}` };
  return null;
}

export const OnlineVideo = Node.create({
  name: 'onlineVideo',
  group: 'block',
  atom: true,
  draggable: true,
  addAttributes() {
    return {
      url: { default: '', parseHTML: (el) => el.getAttribute('data-video') || '' },
      width: { default: 560, parseHTML: (el) => +el.getAttribute('data-w') || 560 },
      title: { default: '', parseHTML: (el) => el.getAttribute('data-title') || '' },
    };
  },
  parseHTML() { return [{ tag: 'div[data-video]' }]; },
  renderHTML({ node }) {
    const e = videoEmbedUrl(node.attrs.url);
    return ['div', { 'data-video': node.attrs.url, 'data-w': node.attrs.width, 'data-title': node.attrs.title, class: 'online-video' },
      ['a', { href: node.attrs.url, target: '_blank', rel: 'noopener' }, e?.thumb ? ['img', { src: e.thumb, alt: node.attrs.title || 'Βίντεο', width: node.attrs.width }] : '▶ ' + (node.attrs.title || node.attrs.url)]];
  },
  addNodeView() {
    return ({ node }) => {
      const dom = document.createElement('div'); dom.className = 'online-video'; dom.contentEditable = 'false';
      const e = videoEmbedUrl(node.attrs.url); const w = node.attrs.width;
      if (e) {
        const f = document.createElement('iframe');
        f.src = e.src; f.width = w; f.height = Math.round(w * 9 / 16); f.allow = 'encrypted-media; picture-in-picture; fullscreen'; f.allowFullscreen = true;
        f.setAttribute('sandbox', 'allow-scripts allow-same-origin allow-presentation allow-popups'); f.referrerPolicy = 'strict-origin-when-cross-origin'; f.title = node.attrs.title || 'Βίντεο';
        dom.appendChild(f);
      } else dom.textContent = '▶ ' + node.attrs.url;
      const cap = document.createElement('div'); cap.className = 'ov-cap'; cap.textContent = '▶ ' + (node.attrs.title || node.attrs.url); dom.appendChild(cap);
      return { dom, ignoreMutation: () => true, stopEvent: (ev) => ev.target.tagName === 'IFRAME' };
    };
  },
});

const ICON = { pdf: '📕', doc: '📘', docx: '📘', xls: '📗', xlsx: '📗', csv: '📗', ppt: '📙', pptx: '📙', zip: '🗜️', txt: '📄', png: '🖼️', jpg: '🖼️', jpeg: '🖼️', mp3: '🎵', wav: '🎵', mp4: '🎬' };
export const fileIcon = (name) => ICON[String(name).split('.').pop().toLowerCase()] || '📎';
export const FileObject = Node.create({
  name: 'fileObject',
  group: 'inline',
  inline: true,
  atom: true,
  draggable: true,
  addAttributes() {
    return {
      name: { default: 'αρχείο', parseHTML: (el) => el.getAttribute('data-file') || 'αρχείο' },
      data: { default: null, parseHTML: (el) => el.getAttribute('data-src') },
      size: { default: 0, parseHTML: (el) => +el.getAttribute('data-size') || 0 },
      path: { default: null, parseHTML: (el) => el.getAttribute('data-path') },
      linked: { default: false, parseHTML: (el) => el.hasAttribute('data-linked') },
      caption: { default: null, parseHTML: (el) => el.getAttribute('data-caption') },
    };
  },
  parseHTML() { return [{ tag: 'span[data-file]' }]; },
  renderHTML({ node, HTMLAttributes }) {
    const a = node.attrs;
    return ['span', mergeAttributes({ 'data-file': a.name, 'data-size': a.size, class: 'file-object', title: a.name }, a.data ? { 'data-src': a.data } : {}, a.path ? { 'data-path': a.path } : {}, a.linked ? { 'data-linked': '' } : {}, a.caption ? { 'data-caption': a.caption } : {}, HTMLAttributes.class ? {} : {}),
      ['span', { class: 'fo-ico' }, fileIcon(a.name)], ['span', { class: 'fo-name' }, a.caption || a.name]];
  },
});
