// Εικονίδια των «Συνόλων εικονιδίων» της μορφοποίησης υπό όρους (σχεδίαση σε canvas).
// idx: 0 = χαμηλότερη τιμή … n-1 = υψηλότερη.
const RED = '#e02020'; const YEL = '#f0b400'; const GRN = '#2e9e44'; const GRY = '#808080';
const tri3 = (i) => [RED, YEL, GRN][i];

export function drawIcon(x, set, idx, n, X, Y, S) {
  x.save(); x.translate(X, Y); const s = S / 16; x.scale(s, s); x.lineJoin = 'round';
  const circle = (col) => { x.fillStyle = col; x.beginPath(); x.arc(8, 8, 6.5, 0, Math.PI * 2); x.fill(); };
  const arrow = (dir, col) => { // dir: 'up' | 'down' | 'right' | 'ur' | 'dr'
    x.fillStyle = col; x.save(); x.translate(8, 8); x.rotate({ up: 0, ur: Math.PI / 4, right: Math.PI / 2, dr: (3 * Math.PI) / 4, down: Math.PI }[dir]);
    x.beginPath(); x.moveTo(0, -7); x.lineTo(6, -1); x.lineTo(2.2, -1); x.lineTo(2.2, 7); x.lineTo(-2.2, 7); x.lineTo(-2.2, -1); x.lineTo(-6, -1); x.closePath(); x.fill(); x.restore();
  };
  const name = set.replace(/\d$/, '') + (set.endsWith('2') && set.startsWith('3Symbols') ? '2' : '');
  switch (name) {
    case '3Arrows': case '4Arrows': case '5Arrows': case '3ArrowsGray': case '4ArrowsGray': case '5ArrowsGray': {
      const gray = name.includes('Gray'); const dirs = n === 3 ? ['down', 'right', 'up'] : n === 4 ? ['down', 'dr', 'ur', 'up'] : ['down', 'dr', 'right', 'ur', 'up'];
      const cols = n === 3 ? [RED, YEL, GRN] : n === 4 ? [RED, YEL, YEL, GRN] : [RED, YEL, YEL, YEL, GRN];
      arrow(dirs[idx], gray ? GRY : cols[idx]); break;
    }
    case '3TrafficLights': case '4TrafficLights': { const cols = n === 3 ? [RED, YEL, GRN] : ['#222', RED, YEL, GRN]; if (set === '3TrafficLights2') { x.fillStyle = '#333'; x.beginPath(); x.roundRect(1, 1, 14, 14, 3); x.fill(); x.fillStyle = cols[idx]; x.beginPath(); x.arc(8, 8, 5, 0, Math.PI * 2); x.fill(); } else circle(cols[idx]); break; }
    case '4RedToBlack': circle(['#222', GRY, '#f4a0a0', RED][idx]); break;
    case '3Signs': { const c = tri3(idx); x.fillStyle = c; x.beginPath(); if (idx === 0) { x.moveTo(8, 1); x.lineTo(15, 8); x.lineTo(8, 15); x.lineTo(1, 8); } else if (idx === 1) { x.moveTo(8, 1.5); x.lineTo(15, 14.5); x.lineTo(1, 14.5); } else x.arc(8, 8, 6.5, 0, Math.PI * 2); x.closePath(); x.fill(); break; }
    case '3Symbols': case '3Symbols2': {
      const c = tri3(idx); const circ = name === '3Symbols';
      if (circ) circle(c); x.strokeStyle = circ ? '#fff' : c; x.lineWidth = circ ? 2 : 2.6; x.lineCap = 'round'; x.beginPath();
      if (idx === 0) { x.moveTo(5, 5); x.lineTo(11, 11); x.moveTo(11, 5); x.lineTo(5, 11); } else if (idx === 1) { x.moveTo(8, 3.5); x.lineTo(8, 9.5); x.moveTo(8, 12.3); x.lineTo(8, 12.4); } else { x.moveTo(4.2, 8.4); x.lineTo(7, 11.2); x.lineTo(12, 5); }
      x.stroke(); break;
    }
    case '3Flags': { x.fillStyle = '#555'; x.fillRect(3, 2, 1.4, 13); x.fillStyle = tri3(idx); x.beginPath(); x.moveTo(4.4, 2.5); x.lineTo(14, 5.5); x.lineTo(4.4, 9); x.closePath(); x.fill(); break; }
    case '3Stars': {
      const star = () => { x.beginPath(); for (let i = 0; i < 10; i++) { const a = -Math.PI / 2 + (i * Math.PI) / 5; const r = i % 2 ? 3 : 7; x.lineTo(8 + r * Math.cos(a), 8.5 + r * Math.sin(a)); } x.closePath(); };
      x.strokeStyle = '#c99a00'; x.lineWidth = 1; star(); x.stroke(); x.fillStyle = '#f5c400';
      if (idx === 2) { star(); x.fill(); } else if (idx === 1) { x.save(); x.beginPath(); x.rect(0, 0, 8, 16); x.clip(); star(); x.fill(); x.restore(); }
      break;
    }
    case '3Triangles': { x.fillStyle = tri3(idx); x.beginPath(); if (idx === 0) { x.moveTo(2, 4); x.lineTo(14, 4); x.lineTo(8, 13); } else if (idx === 1) { x.rect(3, 6.5, 10, 3); } else { x.moveTo(2, 12); x.lineTo(14, 12); x.lineTo(8, 3); } x.fill(); break; }
    case '4Rating': case '5Rating': { const bars = n; for (let i = 0; i < bars - 1 + (n === 5 ? 0 : 1); i++) { const h = 3 + i * 3; x.fillStyle = i < idx + (n === 4 ? 1 : 0) ? '#2f6db5' : '#c8c8c8'; x.fillRect(1 + i * 3.6, 15 - h, 2.6, h); } break; }
    case '5Quarters': { x.strokeStyle = '#444'; x.lineWidth = 1; x.beginPath(); x.arc(8, 8, 6.5, 0, Math.PI * 2); x.stroke(); if (idx) { x.fillStyle = '#444'; x.beginPath(); x.moveTo(8, 8); x.arc(8, 8, 6.5, -Math.PI / 2, -Math.PI / 2 + (idx / 4) * Math.PI * 2); x.closePath(); x.fill(); } break; }
    case '5Boxes': { for (let i = 0; i < 4; i++) { x.fillStyle = i < idx ? '#2f6db5' : '#c8c8c8'; x.fillRect(1.5 + (i % 2) * 7, 1.5 + Math.floor(i / 2) * 7, 6, 6); } break; }
    default: circle(tri3(Math.min(2, idx)));
  }
  x.restore();
}
/** Εικόνα (data URL) με όλα τα εικονίδια ενός συνόλου, για τα μενού. */
export function iconSetPreview(set, n) {
  const c = document.createElement('canvas'); c.width = n * 18; c.height = 16; const x = c.getContext('2d');
  for (let i = n - 1, k = 0; i >= 0; i--, k++) drawIcon(x, set, i, n, k * 18, 0, 16);
  return c.toDataURL();
}
