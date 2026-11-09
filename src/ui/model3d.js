// Μοντέλα 3D (όπως Εισαγωγή → Μοντέλα 3D στο Word): .glb/.gltf, .obj, .stl, .ply, .fbx, .3mf.
// Το αρχείο αποθηκεύεται μέσα στο έγγραφο (attr model3d) μαζί με μια εικόνα της τρέχουσας όψης (για οθόνη, εκτύπωση, .docx).
// Διπλό κλικ: προβολή 3D με περιστροφή (σύρσιμο), ζουμ (ροδέλα) και έτοιμες όψεις. Το three.js φορτώνεται μόνο όταν χρειαστεί.
import { $, ch, commands, escHtml } from '../app/context.js';
import { editor } from '../app/editor.js';
import { closeMenus, dialog, toast } from '../app/ui.js';
import * as P from '../core/platform.js';

const FORMATS = ['glb', 'gltf', 'obj', 'stl', 'ply', 'fbx', '3mf'];
const VIEWS = { front: ['Μπροστά', 0, 0], back: ['Πίσω', 0, 180], left: ['Αριστερά', 0, -90], right: ['Δεξιά', 0, 90], top: ['Πάνω', -90, 0], bottom: ['Κάτω', 90, 0], iso: ['Ισομετρική', -25, -35], iso2: ['Ισομετρική (δεξιά)', -25, 35], below: ['Από κάτω υπό γωνία', 25, -35] };
const b64 = (u8) => { let s = ''; for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000)); return btoa(s); };
const unb64 = (s) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));

let THREE = null; const loaded = new Map();
async function three() { if (!THREE) THREE = await import('three'); return THREE; }
async function loadObject(m) {
  if (loaded.has(m.data)) return loaded.get(m.data).clone(true);
  const T = await three(); const buf = unb64(m.data).buffer; let obj;
  switch (m.fmt) {
    case 'glb': case 'gltf': { const { GLTFLoader } = await import('three/examples/jsm/loaders/GLTFLoader.js'); obj = await new Promise((res, rej) => new GLTFLoader().parse(m.fmt === 'gltf' ? new TextDecoder().decode(buf) : buf, '', (g) => res(g.scene), rej)); break; }
    case 'obj': { const { OBJLoader } = await import('three/examples/jsm/loaders/OBJLoader.js'); obj = new OBJLoader().parse(new TextDecoder().decode(buf)); break; }
    case 'stl': { const { STLLoader } = await import('three/examples/jsm/loaders/STLLoader.js'); const g = new STLLoader().parse(buf); g.computeVertexNormals(); obj = new T.Mesh(g, new T.MeshStandardMaterial({ color: g.hasColors ? 0xffffff : 0x9aa7b8, vertexColors: !!g.hasColors, metalness: 0.1, roughness: 0.6 })); break; }
    case 'ply': { const { PLYLoader } = await import('three/examples/jsm/loaders/PLYLoader.js'); const g = new PLYLoader().parse(buf); g.computeVertexNormals(); obj = new T.Mesh(g, new T.MeshStandardMaterial({ color: g.hasAttribute('color') ? 0xffffff : 0x9aa7b8, vertexColors: g.hasAttribute('color') })); break; }
    case 'fbx': { const { FBXLoader } = await import('three/examples/jsm/loaders/FBXLoader.js'); obj = new FBXLoader().parse(buf, ''); break; }
    case '3mf': { const { ThreeMFLoader } = await import('three/examples/jsm/loaders/3MFLoader.js'); obj = new ThreeMFLoader().parse(buf); break; }
    default: throw new Error('Μη υποστηριζόμενη μορφή 3D');
  }
  // κέντρο και κλίμακα στη μονάδα
  const box = new T.Box3().setFromObject(obj); const size = box.getSize(new T.Vector3()); const c = box.getCenter(new T.Vector3());
  const k = 2 / Math.max(size.x, size.y, size.z, 1e-6); const root = new T.Group(); obj.position.sub(c); root.add(obj); root.scale.setScalar(k);
  loaded.set(m.data, root); return root.clone(true);
}
/** Σκηνή, κάμερα, φώτα και απεικονιστής για ένα μοντέλο. */
async function makeScene(m, canvas, w, h) {
  const T = await three();
  const renderer = new T.WebGLRenderer({ canvas, antialias: true, alpha: !m.bg, preserveDrawingBuffer: true });
  renderer.setPixelRatio(1); renderer.setSize(w, h, false); renderer.outputColorSpace = T.SRGBColorSpace;
  const scene = new T.Scene(); if (m.bg) scene.background = new T.Color(m.bg);
  scene.add(new T.HemisphereLight(0xffffff, 0x445566, 1.6)); const d1 = new T.DirectionalLight(0xffffff, 1.6); d1.position.set(3, 4, 5); scene.add(d1); const d2 = new T.DirectionalLight(0xffffff, 0.6); d2.position.set(-4, -2, -3); scene.add(d2);
  const cam = new T.PerspectiveCamera(35, w / h, 0.01, 100);
  const obj = await loadObject(m); scene.add(obj);
  const draw = () => { obj.rotation.set(T.MathUtils.degToRad(m.rx || 0), T.MathUtils.degToRad(m.ry || 0), T.MathUtils.degToRad(m.rz || 0), 'YXZ'); cam.position.set(0, 0, 5.2 / (m.zoom || 1)); cam.lookAt(0, 0, 0); renderer.render(scene, cam); };
  draw(); return { renderer, draw, dispose: () => { renderer.dispose(); renderer.forceContextLoss?.(); } };
}
/** Εικόνα (PNG data URL) της τρέχουσας όψης. */
export async function snapshot(m, w = 640, h = 480) {
  const c = document.createElement('canvas'); c.width = w * 2; c.height = h * 2;
  const s = await makeScene(m, c, w * 2, h * 2); const url = c.toDataURL('image/png'); s.dispose(); return url;
}

async function insert3d(fromStock) {
  closeMenus();
  const f = await P.openFile(); if (!f) return;
  const ext = f.name.split('.').pop().toLowerCase(); if (!FORMATS.includes(ext)) return toast(`Υποστηρίζονται αρχεία 3D: ${FORMATS.map((x) => '.' + x).join(', ')}.`, null, true);
  if (f.data.length > 40 * 1024 * 1024) return toast('Το μοντέλο είναι πολύ μεγάλο (όριο 40 MB).', null, true);
  const m = { data: b64(f.data instanceof Uint8Array ? f.data : new Uint8Array(f.data)), fmt: ext, name: f.name, rx: -20, ry: -30, rz: 0, zoom: 1 };
  try {
    const src = await snapshot(m);
    ch().insertContent({ type: 'image', attrs: { src, width: 400, model3d: m, alt: f.name.replace(/\.[^.]+$/, '') } }).run();
  } catch (e) { toast('Δεν διαβάστηκε το μοντέλο: ' + escHtml(e.message || String(e)), null, true); }
  void fromStock;
}
async function view3d(pos) {
  const n = pos != null ? editor.state.doc.nodeAt(pos) : editor.state.selection.node; if (!n?.attrs.model3d) return toast('Επίλεξε ένα μοντέλο 3D.');
  if (pos == null) pos = editor.state.selection.from;
  const m = { ...n.attrs.model3d }; let scene = null;
  const r = await dialog('Μοντέλο 3D', `<div class="m3d"><canvas id="m3dCv" width="440" height="330"></canvas>
    <div class="m3d-side"><label>Όψεις μοντέλου 3D</label><div class="m3d-views">${Object.entries(VIEWS).map(([k, [l]]) => `<button type="button" class="pill sm" data-v="${k}">${l}</button>`).join('')}</div>
    <div class="grid2"><div><label>Χ (°)</label><input type="number" id="m3dX" step="5"></div><div><label>Υ (°)</label><input type="number" id="m3dY" step="5"></div><div><label>Ζ (°)</label><input type="number" id="m3dZ" step="5"></div><div><label>Ζουμ</label><input type="range" id="m3dZoom" min="0.4" max="3" step="0.05"></div></div>
    <label class="tg"><input type="checkbox" id="m3dBgOn"> Φόντο</label> <input type="color" id="m3dBg" value="#ffffff">
    <p class="muted small">Σύρε με το ποντίκι για περιστροφή· ροδέλα για ζουμ.</p></div></div>`,
  [{ label: 'Επαναφορά', value: 'reset' }, { label: 'Άκυρο', value: 'cancel' }, { label: 'OK', value: 'ok', primary: true }], async (d) => {
    const g = (id) => d.querySelector('#' + id); const cv = g('m3dCv');
    const sync = () => { g('m3dX').value = Math.round(m.rx); g('m3dY').value = Math.round(m.ry); g('m3dZ').value = Math.round(m.rz || 0); g('m3dZoom').value = m.zoom || 1; g('m3dBgOn').checked = !!m.bg; if (m.bg) g('m3dBg').value = m.bg; };
    const redraw = async (rebuild) => { if (rebuild && scene) { scene.dispose(); scene = null; } if (!scene) scene = await makeScene(m, cv, cv.width, cv.height); scene.draw(); sync(); };
    sync(); try { await redraw(); } catch (e) { cv.replaceWith(Object.assign(document.createElement('p'), { textContent: 'Δεν είναι διαθέσιμη η προβολή 3D (WebGL): ' + (e.message || e) })); return; }
    let drag = null;
    cv.addEventListener('mousedown', (e) => { drag = { x: e.clientX, y: e.clientY, rx: m.rx, ry: m.ry }; e.preventDefault(); });
    window.addEventListener('mousemove', (e) => { if (!drag) return; m.ry = drag.ry + (e.clientX - drag.x) * 0.6; m.rx = Math.max(-90, Math.min(90, drag.rx + (e.clientY - drag.y) * 0.6)); scene?.draw(); sync(); });
    window.addEventListener('mouseup', () => { drag = null; });
    cv.addEventListener('wheel', (e) => { e.preventDefault(); m.zoom = Math.max(0.4, Math.min(3, (m.zoom || 1) * (e.deltaY < 0 ? 1.08 : 0.92))); scene?.draw(); sync(); }, { passive: false });
    d.querySelectorAll('[data-v]').forEach((b) => b.addEventListener('click', () => { const [, x, y] = VIEWS[b.dataset.v]; m.rx = x; m.ry = y; m.rz = 0; scene?.draw(); sync(); }));
    for (const [id, k] of [['m3dX', 'rx'], ['m3dY', 'ry'], ['m3dZ', 'rz'], ['m3dZoom', 'zoom']]) g(id).addEventListener('input', (e) => { m[k] = +e.target.value; scene?.draw(); });
    const bg = () => { m.bg = g('m3dBgOn').checked ? g('m3dBg').value : null; redraw(true); };
    g('m3dBgOn').addEventListener('change', bg); g('m3dBg').addEventListener('input', bg);
    d.addEventListener('close', () => { scene?.dispose(); scene = null; }, { once: true });
  });
  if (r === 'reset') { Object.assign(m, { rx: -20, ry: -30, rz: 0, zoom: 1, bg: null }); }
  else if (r !== 'ok') return;
  const src = await snapshot(m); const cur = editor.state.doc.nodeAt(pos);
  if (cur?.type.name === 'image') editor.view.dispatch(editor.state.tr.setNodeMarkup(pos, undefined, { ...cur.attrs, src, model3d: m }));
}

export function init() {
  Object.assign(commands, { models3d: () => insert3d(false), view3d: () => view3d() });
  const anchor = document.querySelector('[data-cmd="chart"]') || document.querySelector('[data-cmd="smartArt"]');
  anchor?.insertAdjacentHTML('afterend', '<button class="btn big" data-cmd="models3d" title="Εισαγωγή μοντέλου 3D (.glb, .obj, .stl, .ply, .fbx, .3mf)"><i data-lucide="box"></i><span>Μοντέλα 3D</span></button>');
  editor.view.dom.addEventListener('dblclick', (e) => { const img = e.target.closest('img'); if (!img) return; const pos = editor.view.posAtDOM(img, 0); const n = editor.state.doc.nodeAt(pos) || editor.state.doc.nodeAt(pos - 1); if (n?.attrs.model3d) { e.preventDefault(); e.stopPropagation(); view3d(editor.state.doc.nodeAt(pos)?.attrs.model3d ? pos : pos - 1); } }, true);
}
