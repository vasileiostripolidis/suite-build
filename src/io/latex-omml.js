// Μετατροπή απλού LaTeX σε εξισώσεις Word (OMML) μέσω της βιβλιοθήκης docx.
import { Math as OMath, MathRun, MathFraction, MathRadical, MathSuperScript, MathSubScript, MathSubSuperScript, MathSum, MathIntegral } from 'docx';

const SYM = {
  alpha: 'α', beta: 'β', gamma: 'γ', delta: 'δ', epsilon: 'ε', zeta: 'ζ', eta: 'η', theta: 'θ', iota: 'ι', kappa: 'κ', lambda: 'λ', mu: 'μ', nu: 'ν', xi: 'ξ',
  pi: 'π', rho: 'ρ', sigma: 'σ', tau: 'τ', phi: 'φ', chi: 'χ', psi: 'ψ', omega: 'ω', Gamma: 'Γ', Delta: 'Δ', Theta: 'Θ', Lambda: 'Λ', Pi: 'Π', Sigma: 'Σ', Phi: 'Φ', Omega: 'Ω',
  pm: '±', mp: '∓', times: '×', cdot: '·', div: '÷', leq: '≤', geq: '≥', neq: '≠', approx: '≈', infty: '∞', rightarrow: '→', leftarrow: '←', Rightarrow: '⇒',
  in: '∈', notin: '∉', subset: '⊂', cup: '∪', cap: '∩', forall: '∀', exists: '∃', partial: '∂', nabla: '∇', ldots: '…', cdots: '⋯', circ: '∘', degree: '°',
  ',': ' ', ';': ' ', quad: '  ', ' ': ' ',
};

export function latexToOmml(src) {
  let i = 0;
  const s = String(src);
  const group = () => {
    while (s[i] === ' ') i++;
    if (s[i] === '{') { i++; const r = seq('}'); i++; return r; }
    return atom();
  };
  const atom = () => {
    while (s[i] === ' ') i++;
    const c = s[i];
    if (c === undefined) return [];
    if (c === '\\') {
      i++;
      let name = '';
      if (/[a-zA-Z]/.test(s[i])) { while (/[a-zA-Z]/.test(s[i] || '')) name += s[i++]; } else name = s[i++];
      if (name === 'frac' || name === 'dfrac' || name === 'tfrac') { const n = group(); const d = group(); return [new MathFraction({ numerator: n, denominator: d })]; }
      if (name === 'binom') { const n = group(); const d = group(); return [new MathRun('('), new MathFraction({ numerator: n, denominator: d }), new MathRun(')')]; }
      if (name === 'sqrt') {
        let degree;
        if (s[i] === '[') { i++; degree = seq(']'); i++; }
        return [new MathRadical({ children: group(), ...(degree ? { degree } : {}) })];
      }
      if (name === 'sum' || name === 'int') return [{ big: name }];
      if (['left', 'right', 'big', 'Big', 'mathrm', 'text', 'mathbf', 'operatorname'].includes(name)) return name.startsWith('math') || name === 'text' || name === 'operatorname' ? group() : [];
      return [new MathRun(SYM[name] ?? name)];
    }
    i++;
    return [new MathRun(c)];
  };
  const seq = (end) => {
    const out = [];
    while (i < s.length && s[i] !== end) {
      if (s[i] === ' ') { i++; continue; }
      let base = atom();
      let sub = null; let sup = null;
      for (let k = 0; k < 2; k++) {
        while (s[i] === ' ') i++;
        if (s[i] === '_') { i++; sub = group(); } else if (s[i] === '^') { i++; sup = group(); }
      }
      if (base.length === 1 && base[0]?.big) {
        const C = base[0].big === 'sum' ? MathSum : MathIntegral;
        const body = [];
        // το σώμα του αθροίσματος/ολοκληρώματος είναι το επόμενο στοιχείο
        while (s[i] === ' ') i++;
        if (i < s.length && s[i] !== end) body.push(...atom());
        out.push(new C({ children: body.length ? body : [new MathRun(' ')], ...(sub ? { subScript: sub } : {}), ...(sup ? { superScript: sup } : {}) }));
        continue;
      }
      if (sub && sup) out.push(new MathSubSuperScript({ children: base, subScript: sub, superScript: sup }));
      else if (sup) out.push(new MathSuperScript({ children: base, superScript: sup }));
      else if (sub) out.push(new MathSubScript({ children: base, subScript: sub }));
      else out.push(...base);
    }
    return out;
  };
  try { return new OMath({ children: seq(undefined) }); } catch { return new OMath({ children: [new MathRun(s)] }); }
}
