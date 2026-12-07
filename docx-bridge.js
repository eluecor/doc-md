let cachedMml2Omml = null;
let mml2OmmlLoadAttempted = false;

async function ensureMml2OmmlLoaded() {
  if (mml2OmmlLoadAttempted) return cachedMml2Omml;
  mml2OmmlLoadAttempted = true;
  try {
    const mod = await import('https://cdn.jsdelivr.net/npm/mathml2omml-plus@0.6.4/+esm');
    cachedMml2Omml = mod.mml2omml || mod.default?.mml2omml || null;
  } catch (err) {
    console.warn('mathml2omml-plus CDN no disponible, usando conversor OMML integrado:', err);
    cachedMml2Omml = null;
  }
  return cachedMml2Omml;
}

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const WPS_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const ASVG_NS = 'http://schemas.microsoft.com/office/drawing/2016/SVG/main';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';

export const WORD_STYLES = [
  { key: 'Titulo', wordStyleId: 'Titulo', wordName: 'Titulo', kind: 'heading', level: 0, color: '0F172A', sizePt: 22, bold: true },
  { key: 'Titulo1', wordStyleId: 'Titulo1', wordName: 'Titulo 1', kind: 'heading', level: 1, color: '1E3A8A', sizePt: 16, bold: true },
  { key: 'Titulo2', wordStyleId: 'Titulo2', wordName: 'Titulo 2', kind: 'heading', level: 2, color: '1D4ED8', sizePt: 13, bold: true },
  { key: 'Titulo3', wordStyleId: 'Titulo3', wordName: 'Titulo 3', kind: 'heading', level: 3, color: '334155', sizePt: 11.5, bold: true },
  { key: 'Titulo4', wordStyleId: 'Titulo4', wordName: 'Titulo 4', kind: 'heading', level: 4, color: '475569', sizePt: 11, bold: true },
  { key: 'Titulo5', wordStyleId: 'Titulo5', wordName: 'Titulo 5', kind: 'heading', level: 5, color: '475569', sizePt: 10.5, bold: true },
  { key: 'Titulo6', wordStyleId: 'Titulo6', wordName: 'Titulo 6', kind: 'heading', level: 6, color: '64748B', sizePt: 10, bold: true },
  { key: 'Titulo1-Num', wordStyleId: 'Titulo1Num', wordName: 'Título 1 numerado', kind: 'heading', level: 1, numberedHeading: true, basedOn: 'Titulo1', color: '1E3A8A', sizePt: 16, bold: true },
  { key: 'Titulo2-Num', wordStyleId: 'Titulo2Num', wordName: 'Título 2 numerado', kind: 'heading', level: 2, numberedHeading: true, basedOn: 'Titulo2', color: '1D4ED8', sizePt: 13, bold: true },
  { key: 'Titulo3-Num', wordStyleId: 'Titulo3Num', wordName: 'Título 3 numerado', kind: 'heading', level: 3, numberedHeading: true, basedOn: 'Titulo3', color: '334155', sizePt: 11.5, bold: true },
  { key: 'Titulo4-Num', wordStyleId: 'Titulo4Num', wordName: 'Título 4 numerado', kind: 'heading', level: 4, numberedHeading: true, basedOn: 'Titulo4', color: '475569', sizePt: 11, bold: true },
  { key: 'Normal', wordStyleId: 'Normal', wordName: 'Normal', kind: 'paragraph', color: '111827', sizePt: 11 },
  { key: 'Normal-Rev', wordStyleId: 'NormalRev', wordName: 'Normal Rev', kind: 'paragraph', basedOn: 'Normal', color: 'DC2626', sizePt: 11 },
  { key: 'Normal-OK', wordStyleId: 'NormalOK', wordName: 'Normal OK', kind: 'paragraph', basedOn: 'Normal', color: '15803D', sizePt: 11 },
  { key: 'Parrafo-lista', wordStyleId: 'Parrafolista', wordName: 'Párrafo lista', kind: 'list-bullet', basedOn: 'Normal', color: '111827', sizePt: 11 },
  { key: 'Parrafo-lista-Rev', wordStyleId: 'ParrafolistaRev', wordName: 'Párrafo lista Rev', kind: 'list-bullet', basedOn: 'Parrafolista', color: 'DC2626', sizePt: 11 },
  { key: 'Parrafo-lista-OK', wordStyleId: 'ParrafolistaOK', wordName: 'Párrafo lista OK', kind: 'list-bullet', basedOn: 'Parrafolista', color: '15803D', sizePt: 11 },
  { key: 'Parrafo-numerado', wordStyleId: 'Parrafonumerado', wordName: 'Párrafo numerado', kind: 'list-num', basedOn: 'Normal', color: '111827', sizePt: 11 },
  { key: 'Parrafo-numerado-Rev', wordStyleId: 'ParrafonumeradoRev', wordName: 'Párrafo numerado Rev', kind: 'list-num', basedOn: 'Parrafonumerado', color: 'DC2626', sizePt: 11 },
  { key: 'Parrafo-numerado-OK', wordStyleId: 'ParrafonumeradoOK', wordName: 'Párrafo numerado OK', kind: 'list-num', basedOn: 'Parrafonumerado', color: '15803D', sizePt: 11 },
  { key: 'Tabla', wordStyleId: 'Tabla', wordName: 'Tabla', kind: 'table', color: '111827' },
  { key: 'Pie-de-Tabla', wordStyleId: 'PiedeTabla', wordName: 'Pie de Tabla', kind: 'caption', basedOn: 'Normal', color: '475569', sizePt: 9.5, italic: true },
  { key: 'Imagen', wordStyleId: 'Imagen', wordName: 'Imagen', kind: 'image', basedOn: 'Normal', color: '111827', sizePt: 11 },
  { key: 'Pie-de-Imagen', wordStyleId: 'PiedeImagen', wordName: 'Pie de Imagen', kind: 'caption', basedOn: 'Normal', color: '475569', sizePt: 9.5, italic: true },
];

const STYLE_BY_KEY = Object.fromEntries(WORD_STYLES.map((s) => [s.key, s]));

function normalizeToken(str) {
  return (str || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');
}

const ALIAS_TO_KEY = {
  titulo: 'Titulo',
  title: 'Titulo',
  ttulo: 'Titulo',
  titulo1: 'Titulo1',
  ttulo1: 'Titulo1',
  heading1: 'Titulo1',
  titulo2: 'Titulo2',
  ttulo2: 'Titulo2',
  heading2: 'Titulo2',
  titulo3: 'Titulo3',
  ttulo3: 'Titulo3',
  heading3: 'Titulo3',
  titulo4: 'Titulo4',
  ttulo4: 'Titulo4',
  heading4: 'Titulo4',
  titulo5: 'Titulo5',
  ttulo5: 'Titulo5',
  heading5: 'Titulo5',
  titulo6: 'Titulo6',
  ttulo6: 'Titulo6',
  heading6: 'Titulo6',
  titulo1num: 'Titulo1-Num',
  titulo1numerado: 'Titulo1-Num',
  ttulo1numerado: 'Titulo1-Num',
  heading1num: 'Titulo1-Num',
  heading1numbered: 'Titulo1-Num',
  titulo2num: 'Titulo2-Num',
  titulo2numerado: 'Titulo2-Num',
  ttulo2numerado: 'Titulo2-Num',
  heading2num: 'Titulo2-Num',
  heading2numbered: 'Titulo2-Num',
  titulo3num: 'Titulo3-Num',
  titulo3numerado: 'Titulo3-Num',
  ttulo3numerado: 'Titulo3-Num',
  heading3num: 'Titulo3-Num',
  heading3numbered: 'Titulo3-Num',
  titulo4num: 'Titulo4-Num',
  titulo4numerado: 'Titulo4-Num',
  ttulo4numerado: 'Titulo4-Num',
  heading4num: 'Titulo4-Num',
  heading4numbered: 'Titulo4-Num',
  normal: 'Normal',
  normalrev: 'Normal-Rev',
  normalok: 'Normal-OK',
  parrafolista: 'Parrafo-lista',
  prrafolista: 'Parrafo-lista',
  listparagraph: 'Parrafo-lista',
  parrafolistarev: 'Parrafo-lista-Rev',
  prrafolistarev: 'Parrafo-lista-Rev',
  parrafolistaok: 'Parrafo-lista-OK',
  prrafolistaok: 'Parrafo-lista-OK',
  parrafonumerado: 'Parrafo-numerado',
  prrafonumerado: 'Parrafo-numerado',
  parrafonumeradorev: 'Parrafo-numerado-Rev',
  prrafonumeradorev: 'Parrafo-numerado-Rev',
  parrafonumeradook: 'Parrafo-numerado-OK',
  prrafonumeradook: 'Parrafo-numerado-OK',
  tabla: 'Tabla',
  tablegrid: 'Tabla',
  tablaconcuadricula: 'Tabla',
  piedetabla: 'Pie-de-Tabla',
  tablecaption: 'Pie-de-Tabla',
  imagen: 'Imagen',
  piedeimagen: 'Pie-de-Imagen',
  caption: 'Pie-de-Imagen',
};

export function resolveCanonicalStyleKey(rawStyleName, extraStyles = null) {
  if (!rawStyleName) return null;
  if (STYLE_BY_KEY[rawStyleName]) return rawStyleName;
  if (Array.isArray(extraStyles)) {
    const exact = extraStyles.find((s) => s.key === rawStyleName || s.wordStyleId === rawStyleName);
    if (exact) return exact.key;
    const normExtra = normalizeToken(rawStyleName);
    const byNorm = extraStyles.find(
      (s) => normalizeToken(s.key) === normExtra || normalizeToken(s.wordName) === normExtra
    );
    if (byNorm) return byNorm.key;
  }
  const norm = normalizeToken(rawStyleName);
  return ALIAS_TO_KEY[norm] || null;
}

export function parseNumberedHeadingPrefix(rawText) {
  const s = String(rawText || '').trim();
  const m = s.match(/^(?:(\d+)\.|(\d+(?:\.\d+)+)\.?)\s+(.*)$/);
  if (!m) return null;
  const numStr = m[1] || m[2];
  const segments = numStr.split('.').map((n) => parseInt(n, 10));
  if (segments.some((n) => !Number.isFinite(n) || n < 0)) return null;
  return {
    numStr,
    hasTrailingDot: Boolean(m[1]) || s.slice(0, numStr.length + 1).endsWith('.'),
    segments,
    rest: m[3] || '',
  };
}

function escapeXml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function parseXml(xmlText) {
  return new DOMParser().parseFromString(xmlText, 'application/xml');
}

function getElementsByLocalName(root, localName) {
  const out = [];
  if (!root) return out;
  for (const child of root.children || []) {
    if (child.localName === localName) out.push(child);
  }
  return out;
}

function getFirstDescendant(root, localName) {
  if (!root) return null;
  for (const el of root.getElementsByTagName('*')) {
    if (el.localName === localName) return el;
  }
  return null;
}

function getAllDescendants(root, localName) {
  if (!root) return [];
  return Array.from(root.getElementsByTagName('*')).filter((el) => el.localName === localName);
}

function getAttr(el, localName) {
  if (!el || !el.attributes) return null;
  for (const attr of el.attributes) {
    if (attr.localName === localName) return attr.value;
  }
  return null;
}

/* ==========================================================================
   OMML (<m:oMath>) -> LaTeX Converter (Browser Native XML)
   ========================================================================== */

const UNICODE_TO_LATEX = {
  'α': '\\alpha ',
  'β': '\\beta ',
  'γ': '\\gamma ',
  'δ': '\\delta ',
  'ε': '\\varepsilon ',
  'ϵ': '\\epsilon ',
  'ζ': '\\zeta ',
  'η': '\\eta ',
  'θ': '\\theta ',
  'ϑ': '\\vartheta ',
  'ι': '\\iota ',
  'κ': '\\kappa ',
  'λ': '\\lambda ',
  'μ': '\\mu ',
  'ν': '\\nu ',
  'ξ': '\\xi ',
  'π': '\\pi ',
  'ρ': '\\rho ',
  'σ': '\\sigma ',
  'τ': '\\tau ',
  'υ': '\\upsilon ',
  'φ': '\\varphi ',
  'ϕ': '\\phi ',
  'χ': '\\chi ',
  'ψ': '\\psi ',
  'ω': '\\omega ',
  'Γ': '\\Gamma ',
  'Δ': '\\Delta ',
  'Θ': '\\Theta ',
  'Λ': '\\Lambda ',
  'Ξ': '\\Xi ',
  'Π': '\\Pi ',
  'Σ': '\\Sigma ',
  'Υ': '\\Upsilon ',
  'Φ': '\\Phi ',
  'Ψ': '\\Psi ',
  'Ω': '\\Omega ',
  '∞': '\\infty ',
  '≤': '\\le ',
  '≥': '\\ge ',
  '≠': '\\ne ',
  '≈': '\\approx ',
  '≡': '\\equiv ',
  '±': '\\pm ',
  '∓': '\\mp ',
  '×': '\\times ',
  '÷': '\\div ',
  '·': '\\cdot ',
  '⋅': '\\cdot ',
  '→': '\\to ',
  '←': '\\leftarrow ',
  '⇒': '\\Rightarrow ',
  '⇔': '\\Leftrightarrow ',
  '∈': '\\in ',
  '∉': '\\notin ',
  '⊂': '\\subset ',
  '⊆': '\\subseteq ',
  '∪': '\\cup ',
  '∩': '\\cap ',
  '∀': '\\forall ',
  '∃': '\\exists ',
  '∂': '\\partial ',
  '∇': '\\nabla ',
  '∑': '\\sum ',
  '∏': '\\prod ',
  '∫': '\\int ',
  '∬': '\\iint ',
  '∭': '\\iiint ',
  '∮': '\\oint ',
  'ℝ': '\\mathbb{R}',
  'ℕ': '\\mathbb{N}',
  'ℤ': '\\mathbb{Z}',
  'ℚ': '\\mathbb{Q}',
  'ℂ': '\\mathbb{C}',
  '−': '-',
  '…': '\\dots ',
  '⋯': '\\cdots ',
};

function mapMathTextToLatex(raw) {
  let out = '';
  for (const ch of raw || '') {
    out += UNICODE_TO_LATEX[ch] ?? ch;
  }
  return out;
}

export function ommlToLatex(node) {
  if (!node) return '';
  const name = node.localName;

  if (name === 'oMathPara') {
    const parts = getElementsByLocalName(node, 'oMath').map((m) => ommlToLatex(m).trim()).filter(Boolean);
    if (parts.length > 1) {
      return `\\begin{aligned}\n${parts.join(' \\\\\n')}\n\\end{aligned}`;
    }
    return parts[0] || '';
  }

  if (name === 'oMath' || name === 'e' || name === 'num' || name === 'den' || name === 'sub' || name === 'sup' || name === 'deg' || name === 'fName' || name === 'lim') {
    return Array.from(node.children || []).map(ommlToLatex).join('');
  }

  if (name === 'r') {
    const tNodes = getElementsByLocalName(node, 't');
    const txt = tNodes.map((t) => t.textContent || '').join('');
    const rPr = getFirstDescendant(node, 'rPr');
    const isNormalText = rPr && getFirstDescendant(rPr, 'nor');
    if (isNormalText) {
      return `\\text{${txt.replace(/[{}]/g, '')}}`;
    }
    return mapMathTextToLatex(txt);
  }

  if (name === 'f') {
    const fPr = getFirstDescendant(node, 'fPr');
    const typeEl = fPr ? getFirstDescendant(fPr, 'type') : null;
    const fType = getAttr(typeEl, 'val') || 'bar';
    const num = ommlToLatex(getFirstDescendant(node, 'num')).trim() || ' ';
    const den = ommlToLatex(getFirstDescendant(node, 'den')).trim() || ' ';
    if (fType === 'noBar') return `\\binom{${num}}{${den}}`;
    if (fType === 'lin') return `{${num}}/{${den}}`;
    return `\\frac{${num}}{${den}}`;
  }

  if (name === 'sSup') {
    const base = ommlToLatex(getFirstDescendant(node, 'e')).trim();
    const sup = ommlToLatex(getFirstDescendant(node, 'sup')).trim();
    return `${base}^{${sup}}`;
  }

  if (name === 'sSub') {
    const base = ommlToLatex(getFirstDescendant(node, 'e')).trim();
    const sub = ommlToLatex(getFirstDescendant(node, 'sub')).trim();
    return `${base}_{${sub}}`;
  }

  if (name === 'sSubSup') {
    const base = ommlToLatex(getFirstDescendant(node, 'e')).trim();
    const sub = ommlToLatex(getFirstDescendant(node, 'sub')).trim();
    const sup = ommlToLatex(getFirstDescendant(node, 'sup')).trim();
    return `${base}_{${sub}}^{${sup}}`;
  }

  if (name === 'sPre') {
    const base = ommlToLatex(getFirstDescendant(node, 'e')).trim();
    const sub = ommlToLatex(getFirstDescendant(node, 'sub')).trim();
    const sup = ommlToLatex(getFirstDescendant(node, 'sup')).trim();
    return `{}_{${sub}}^{${sup}}${base}`;
  }

  if (name === 'rad') {
    const degEl = getFirstDescendant(node, 'deg');
    const deg = degEl ? ommlToLatex(degEl).trim() : '';
    const base = ommlToLatex(getFirstDescendant(node, 'e')).trim();
    return deg ? `\\sqrt[${deg}]{${base}}` : `\\sqrt{${base}}`;
  }

  if (name === 'nary') {
    const naryPr = getFirstDescendant(node, 'naryPr');
    const chrEl = naryPr ? getFirstDescendant(naryPr, 'chr') : null;
    const chr = getAttr(chrEl, 'val') || '∫';
    const opMap = {
      '∑': '\\sum',
      '∏': '\\prod',
      '∫': '\\int',
      '∬': '\\iint',
      '∭': '\\iiint',
      '∮': '\\oint',
      '⋃': '\\bigcup',
      '⋂': '\\bigcap',
    };
    const op = opMap[chr] || mapMathTextToLatex(chr).trim() || '\\int';
    const subEl = getFirstDescendant(node, 'sub');
    const supEl = getFirstDescendant(node, 'sup');
    const sub = subEl ? ommlToLatex(subEl).trim() : '';
    const sup = supEl ? ommlToLatex(supEl).trim() : '';
    const body = ommlToLatex(getFirstDescendant(node, 'e')).trim();
    return `${op}${sub ? `_{${sub}}` : ''}${sup ? `^{${sup}}` : ''} ${body}`.trim();
  }

  if (name === 'd') {
    const dPr = getFirstDescendant(node, 'dPr');
    const beg = getAttr(dPr ? getFirstDescendant(dPr, 'begChr') : null, 'val') ?? '(';
    const end = getAttr(dPr ? getFirstDescendant(dPr, 'endChr') : null, 'val') ?? ')';
    const sep = getAttr(dPr ? getFirstDescendant(dPr, 'sepChr') : null, 'val') ?? '|';
    const eNodes = getElementsByLocalName(node, 'e');

    // Check if inner is a matrix
    if (eNodes.length === 1) {
      const mat = getElementsByLocalName(eNodes[0], 'm')[0];
      if (mat) {
        const rows = getElementsByLocalName(mat, 'mr')
          .map((mr) => getElementsByLocalName(mr, 'e').map((cell) => ommlToLatex(cell).trim()).join(' & '))
          .join(' \\\\ ');
        const envMap = { '(': 'pmatrix', '[': 'bmatrix', '{': 'Bmatrix', '|': 'vmatrix' };
        const env = envMap[beg];
        if (env && (end === ')' || end === ']' || end === '}' || end === '|')) {
          return `\\begin{${env}} ${rows} \\end{${env}}`;
        }
      }
    }

    const leftDelim = beg === '{' ? '\\{' : beg === '' ? '.' : beg;
    const rightDelim = end === '}' ? '\\}' : end === '' ? '.' : end;
    const inner = eNodes.map((e) => ommlToLatex(e).trim()).join(` ${sep} `);
    return `\\left${leftDelim} ${inner} \\right${rightDelim}`;
  }

  if (name === 'm') {
    const rows = getElementsByLocalName(node, 'mr')
      .map((mr) => getElementsByLocalName(mr, 'e').map((c) => ommlToLatex(c).trim()).join(' & '))
      .join(' \\\\ ');
    return `\\begin{matrix} ${rows} \\end{matrix}`;
  }

  if (name === 'eqArr') {
    const lines = getElementsByLocalName(node, 'e').map((e) => ommlToLatex(e).trim());
    return `\\begin{aligned} ${lines.join(' \\\\ ')} \\end{aligned}`;
  }

  if (name === 'acc') {
    const accPr = getFirstDescendant(node, 'accPr');
    const chr = getAttr(accPr ? getFirstDescendant(accPr, 'chr') : null, 'val') || '^';
    const base = ommlToLatex(getFirstDescendant(node, 'e')).trim();
    const accMap = {
      '^': '\\hat',
      '\u0302': '\\hat',
      '¯': '\\bar',
      '\u0304': '\\bar',
      '→': '\\vec',
      '\u20d7': '\\vec',
      '˙': '\\dot',
      '\u0307': '\\dot',
      '¨': '\\ddot',
      '\u0308': '\\ddot',
      '~': '\\tilde',
      '\u0303': '\\tilde',
    };
    const cmd = accMap[chr] || '\\hat';
    return `${cmd}{${base}}`;
  }

  if (name === 'bar') {
    const barPr = getFirstDescendant(node, 'barPr');
    const pos = getAttr(barPr ? getFirstDescendant(barPr, 'pos') : null, 'val') || 'top';
    const base = ommlToLatex(getFirstDescendant(node, 'e')).trim();
    return pos === 'bot' ? `\\underline{${base}}` : `\\overline{${base}}`;
  }

  if (name === 'func') {
    const fName = ommlToLatex(getFirstDescendant(node, 'fName')).trim();
    const body = ommlToLatex(getFirstDescendant(node, 'e')).trim();
    const knownFuncs = ['sin', 'cos', 'tan', 'cot', 'sec', 'csc', 'log', 'ln', 'exp', 'lim', 'max', 'min', 'sup', 'inf', 'det', 'arg', 'dim'];
    const cleanName = fName.replace(/\\text\{([^}]*)\}/g, '$1').trim();
    const prefix = knownFuncs.includes(cleanName) ? `\\${cleanName}` : fName;
    return `${prefix} ${body}`;
  }

  if (name === 'limLow') {
    const base = ommlToLatex(getFirstDescendant(node, 'e')).trim();
    const lim = ommlToLatex(getFirstDescendant(node, 'lim')).trim();
    if (/^\\?lim\b/.test(base)) return `\\lim_{${lim}}`;
    return `\\underset{${lim}}{${base}}`;
  }

  if (name === 'limUpp') {
    const base = ommlToLatex(getFirstDescendant(node, 'e')).trim();
    const lim = ommlToLatex(getFirstDescendant(node, 'lim')).trim();
    return `\\overset{${lim}}{${base}}`;
  }

  if (name === 'groupChr') {
    const gPr = getFirstDescendant(node, 'groupChrPr');
    const chr = getAttr(gPr ? getFirstDescendant(gPr, 'chr') : null, 'val') || '⏟';
    const base = ommlToLatex(getFirstDescendant(node, 'e')).trim();
    return chr === '⏞' ? `\\overbrace{${base}}` : `\\underbrace{${base}}`;
  }

  if (name === 'borderBox' || name === 'box') {
    const base = ommlToLatex(getFirstDescendant(node, 'e')).trim();
    return name === 'borderBox' ? `\\boxed{${base}}` : base;
  }

  // Fallback: concatenate children
  return Array.from(node.children || []).map(ommlToLatex).join('');
}

/* ==========================================================================
   LaTeX -> MathML (KaTeX) -> OMML (<m:oMath>) Converter
   ========================================================================== */

const NARY_OPERATORS = new Set(['∫', '∬', '∭', '∮', '∑', '∏', '⋃', '⋂', '⋁', '⋀']);

function isNodeEmptyOmml(el) {
  if (!el) return true;
  if ((el.children || []).length === 0) return !(el.textContent || '').trim();
  for (const child of el.children) {
    if (child.localName === 'r') {
      const txt = getAllDescendants(child, 't').map((t) => t.textContent || '').join('');
      if (txt.trim()) return false;
    } else {
      return false;
    }
  }
  return true;
}

function getOmmlRunText(el) {
  if (!el || el.localName !== 'r') return '';
  return getAllDescendants(el, 't').map((t) => t.textContent || '').join('');
}

function fixNaryOperandsInOmml(ommlStr) {
  if (!ommlStr || !ommlStr.includes(':nary') && !ommlStr.includes('<nary')) return ommlStr;
  try {
    const wrapped = /xmlns:m=/.test(ommlStr) ? ommlStr : ommlStr.replace('<m:oMath', `<m:oMath xmlns:m="${M_NS}"`);
    const doc = parseXml(wrapped);
    const root = doc.documentElement;
    if (!root || root.querySelector('parsererror')) return ommlStr;

    const STOP_OPS = new Set(['=', '≠', '<', '>', '≤', '≥', '≈', '≡', '⇒', '⇔', '→', '↦', ',', ';']);

    const visit = (container) => {
      const kids = Array.from(container.children || []);
      for (const ch of kids) visit(ch);

      let i = 0;
      while (i < container.children.length) {
        const nary = container.children[i];
        if (nary.localName !== 'nary') {
          i++;
          continue;
        }
        let eEl = Array.from(nary.children).find((c) => c.localName === 'e');
        if (!eEl) {
          eEl = doc.createElementNS(M_NS, 'm:e');
          nary.appendChild(eEl);
        }
        if (isNodeEmptyOmml(eEl)) {
          const collected = [];
          let j = i + 1;
          while (j < container.children.length) {
            const sib = container.children[j];
            if (sib.localName === 'nary') {
              // If previous collected sibling was a + / - separator right before another n-ary, leave it outside
              if (collected.length > 0) {
                const lastTxt = getOmmlRunText(collected[collected.length - 1]).trim();
                if (lastTxt === '+' || lastTxt === '-' || lastTxt === '±') {
                  collected.pop();
                }
              }
              break;
            }
            if (sib.localName === 'r') {
              const t = getOmmlRunText(sib).trim();
              if (STOP_OPS.has(t)) break;
            }
            collected.push(sib);
            j++;
          }
          if (collected.length > 0) {
            while (eEl.firstChild) eEl.removeChild(eEl.firstChild);
            for (const item of collected) {
              eEl.appendChild(item);
            }
          }
        }
        i++;
      }
    };

    visit(root);
    return new XMLSerializer().serializeToString(root);
  } catch {
    return ommlStr;
  }
}

function mathmlNodeToOmmlFallback(node) {
  if (!node) return '';
  if (node.nodeType === 3) {
    const txt = node.textContent || '';
    return txt.trim() ? `<m:r><m:t xml:space="preserve">${escapeXml(txt)}</m:t></m:r>` : '';
  }
  const ln = node.localName;
  const kids = Array.from(node.childNodes || []);
  const childrenOmml = () => kids.map(mathmlNodeToOmmlFallback).join('');

  if (ln === 'math' || ln === 'semantics' || ln === 'mstyle' || ln === 'mpadded') {
    return childrenOmml();
  }
  if (ln === 'annotation' || ln === 'annotation-xml') return '';
  if (ln === 'mrow') return childrenOmml();
  if (ln === 'mspace') {
    const w = getAttr(node, 'width') || '';
    return w && !w.startsWith('-') ? '<m:r><m:t xml:space="preserve"> </m:t></m:r>' : '';
  }
  if (ln === 'mfenced') {
    const open = getAttr(node, 'open') ?? '(';
    const close = getAttr(node, 'close') ?? ')';
    return `<m:d><m:dPr><m:begChr m:val="${escapeXml(open)}"/><m:endChr m:val="${escapeXml(close)}"/></m:dPr><m:e>${childrenOmml()}</m:e></m:d>`;
  }
  if (ln === 'mi' || ln === 'mn' || ln === 'mo' || ln === 'mtext') {
    const txt = node.textContent || '';
    const trimmed = txt.trim();
    if (ln === 'mo' && NARY_OPERATORS.has(trimmed)) {
      return `<m:nary><m:naryPr><m:chr m:val="${escapeXml(trimmed)}"/><m:limLoc m:val="subSup"/><m:subHide m:val="1"/><m:supHide m:val="1"/></m:naryPr><m:sub/><m:sup/><m:e/></m:nary>`;
    }
    const rPr = ln === 'mtext' ? '<m:rPr><m:nor/></m:rPr>' : '';
    return `<m:r>${rPr}<m:t xml:space="preserve">${escapeXml(txt)}</m:t></m:r>`;
  }
  if (ln === 'mfrac') {
    const elKids = Array.from(node.children || []);
    return `<m:f><m:num>${mathmlNodeToOmmlFallback(elKids[0])}</m:num><m:den>${mathmlNodeToOmmlFallback(elKids[1])}</m:den></m:f>`;
  }
  if (ln === 'msup' || ln === 'msub' || ln === 'msubsup' || ln === 'munderover' || ln === 'munder' || ln === 'mover') {
    const elKids = Array.from(node.children || []);
    const baseTxt = (elKids[0]?.textContent || '').trim();
    if (elKids[0]?.localName === 'mo' && NARY_OPERATORS.has(baseTxt)) {
      const limLoc = ln === 'munderover' || ln === 'munder' || ln === 'mover' ? 'undOvr' : 'subSup';
      let subXml = '';
      let supXml = '';
      if (ln === 'msubsup' || ln === 'munderover') {
        subXml = mathmlNodeToOmmlFallback(elKids[1]);
        supXml = mathmlNodeToOmmlFallback(elKids[2]);
      } else if (ln === 'msub' || ln === 'munder') {
        subXml = mathmlNodeToOmmlFallback(elKids[1]);
      } else {
        supXml = mathmlNodeToOmmlFallback(elKids[1]);
      }
      const subHide = subXml ? '' : '<m:subHide m:val="1"/>';
      const supHide = supXml ? '' : '<m:supHide m:val="1"/>';
      return `<m:nary><m:naryPr><m:chr m:val="${escapeXml(baseTxt)}"/><m:limLoc m:val="${limLoc}"/>${subHide}${supHide}</m:naryPr><m:sub>${subXml}</m:sub><m:sup>${supXml}</m:sup><m:e/></m:nary>`;
    }
    if (ln === 'msup' || ln === 'mover') {
      return `<m:sSup><m:e>${mathmlNodeToOmmlFallback(elKids[0])}</m:e><m:sup>${mathmlNodeToOmmlFallback(elKids[1])}</m:sup></m:sSup>`;
    }
    if (ln === 'msub' || ln === 'munder') {
      return `<m:sSub><m:e>${mathmlNodeToOmmlFallback(elKids[0])}</m:e><m:sub>${mathmlNodeToOmmlFallback(elKids[1])}</m:sub></m:sSub>`;
    }
    return `<m:sSubSup><m:e>${mathmlNodeToOmmlFallback(elKids[0])}</m:e><m:sub>${mathmlNodeToOmmlFallback(elKids[1])}</m:sub><m:sup>${mathmlNodeToOmmlFallback(elKids[2])}</m:sup></m:sSubSup>`;
  }
  if (ln === 'msqrt') {
    return `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${childrenOmml()}</m:e></m:rad>`;
  }
  if (ln === 'mroot') {
    const elKids = Array.from(node.children || []);
    return `<m:rad><m:deg>${mathmlNodeToOmmlFallback(elKids[1])}</m:deg><m:e>${mathmlNodeToOmmlFallback(elKids[0])}</m:e></m:rad>`;
  }
  if (ln === 'mtable') {
    const rows = Array.from(node.children || [])
      .filter((r) => r.localName === 'mtr')
      .map(
        (r) =>
          `<m:mr>${Array.from(r.children || [])
            .filter((c) => c.localName === 'mtd')
            .map((c) => `<m:e>${mathmlNodeToOmmlFallback(c)}</m:e>`)
            .join('')}</m:mr>`
      )
      .join('');
    return `<m:m>${rows}</m:m>`;
  }
  return childrenOmml();
}

export function latexToOmmlXml(tex, displayMode = false) {
  const cleanTex = (tex || '').trim();
  if (!cleanTex) return '';

  let oMathInner = '';
  try {
    if (typeof window.katex !== 'undefined') {
      const mmlHtml = window.katex.renderToString(cleanTex, {
        output: 'mathml',
        displayMode,
        throwOnError: false,
        strict: false,
      });
      const match = mmlHtml.match(/<math[\s\S]*?<\/math>/i);
      if (match) {
        let mathml = match[0]
          .replace(/<annotation[\s\S]*?<\/annotation>/gi, '')
          .replace(/<semantics>([\s\S]*?)<\/semantics>/gi, '$1')
          .replace(/&nbsp;/g, '&#160;');
        if (cachedMml2Omml) {
          const omml = cachedMml2Omml(mathml);
          if (omml && omml.includes('<m:oMath')) {
            oMathInner = fixNaryOperandsInOmml(omml);
          }
        }
        if (!oMathInner) {
          const mmlDoc = parseXml(mathml);
          const converted = mathmlNodeToOmmlFallback(mmlDoc.documentElement);
          if (converted) {
            oMathInner = fixNaryOperandsInOmml(`<m:oMath xmlns:m="${M_NS}">${converted}</m:oMath>`);
          }
        }
      }
    }
  } catch (err) {
    console.warn('OMML conversion fallback triggered for:', cleanTex, err);
  }

  if (!oMathInner) {
    oMathInner = `<m:oMath xmlns:m="${M_NS}"><m:r><m:t>${escapeXml(cleanTex)}</m:t></m:r></m:oMath>`;
  }

  if (displayMode) {
    return `<m:oMathPara xmlns:m="${M_NS}">${oMathInner}</m:oMathPara>`;
  }
  return oMathInner;
}

/* ==========================================================================
   DOCX DrawingML Shapes -> SVG & SVG -> PNG Rasterizer
   ========================================================================== */

const EMU_PER_PX = 9525;

function emuToPx(emuStr, fallback = 160) {
  const n = Number(emuStr);
  if (!Number.isFinite(n) || n <= 0) return fallback;
  return Math.max(16, Math.round(n / EMU_PER_PX));
}

function extractColorFromDrawingNode(node, defaultHex = '#e2e8f0') {
  if (!node) return defaultHex;
  const srgb = getFirstDescendant(node, 'srgbClr');
  const val = getAttr(srgb, 'val');
  if (val && /^[0-9a-fA-F]{6}$/.test(val)) return `#${val}`;
  const scheme = getFirstDescendant(node, 'schemeClr');
  const sval = getAttr(scheme, 'val');
  if (sval === 'accent1') return '#3b82f6';
  if (sval === 'accent2') return '#ef4444';
  if (sval === 'accent3') return '#22c55e';
  return defaultHex;
}

function drawingShapeToSvg(drawingEl, shapeId) {
  const extent = getFirstDescendant(drawingEl, 'extent');
  const width = emuToPx(getAttr(extent, 'cx'), 240);
  const height = emuToPx(getAttr(extent, 'cy'), 90);

  const wsp = getFirstDescendant(drawingEl, 'wsp') || drawingEl;
  const spPr = getFirstDescendant(wsp, 'spPr');
  const prstGeom = spPr ? getFirstDescendant(spPr, 'prstGeom') : null;
  const geom = getAttr(prstGeom, 'prst') || 'rect';

  const solidFill = spPr ? getElementsByLocalName(spPr, 'solidFill')[0] : null;
  const noFill = spPr ? getElementsByLocalName(spPr, 'noFill')[0] : null;
  const fill = noFill ? 'none' : extractColorFromDrawingNode(solidFill, '#dbeafe');

  const ln = spPr ? getFirstDescendant(spPr, 'ln') : null;
  const lnFill = ln ? getFirstDescendant(ln, 'solidFill') : null;
  const stroke = extractColorFromDrawingNode(lnFill, '#1d4ed8');
  const strokeWidth = Math.max(1.5, Math.min(6, Math.round((Number(getAttr(ln, 'w')) || 19050) / 12700)));

  const texts = getAllDescendants(wsp, 't').map((t) => t.textContent || '').join(' ').trim();

  let shapeMarkup = '';
  const pad = Math.ceil(strokeWidth);
  const iw = Math.max(4, width - pad * 2);
  const ih = Math.max(4, height - pad * 2);

  if (geom === 'ellipse' || geom === 'oval') {
    shapeMarkup = `<ellipse cx="${width / 2}" cy="${height / 2}" rx="${iw / 2}" ry="${ih / 2}" fill="${fill}" stroke="${stroke}" stroke-width="${strokeWidth}"/>`;
  } else if (geom === 'roundRect') {
    shapeMarkup = `<rect x="${pad}" y="${pad}" width="${iw}" height="${ih}" rx="12" ry="12" fill="${fill}" stroke="${stroke}" stroke-width="${strokeWidth}"/>`;
  } else if (geom === 'rightArrow') {
    const midY = height / 2;
    const headX = Math.max(pad + 10, width - Math.min(width * 0.32, height * 0.8));
    const barTop = height * 0.28;
    const barBot = height * 0.72;
    shapeMarkup = `<polygon points="${pad},${barTop} ${headX},${barTop} ${headX},${pad} ${width - pad},${midY} ${headX},${height - pad} ${headX},${barBot} ${pad},${barBot}" fill="${fill}" stroke="${stroke}" stroke-width="${strokeWidth}"/>`;
  } else if (geom === 'triangle') {
    shapeMarkup = `<polygon points="${width / 2},${pad} ${width - pad},${height - pad} ${pad},${height - pad}" fill="${fill}" stroke="${stroke}" stroke-width="${strokeWidth}"/>`;
  } else if (geom === 'line' || geom === 'straightConnector1') {
    shapeMarkup = `<line x1="${pad}" y1="${height / 2}" x2="${width - pad}" y2="${height / 2}" stroke="${stroke}" stroke-width="${strokeWidth}"/>`;
  } else {
    shapeMarkup = `<rect x="${pad}" y="${pad}" width="${iw}" height="${ih}" fill="${fill}" stroke="${stroke}" stroke-width="${strokeWidth}"/>`;
  }

  const textMarkup = texts
    ? `<text x="50%" y="50%" dominant-baseline="middle" text-anchor="middle" fill="#0f172a" font-family="Segoe UI, sans-serif" font-size="13" font-weight="600">${escapeXml(texts)}</text>`
    : '';

  return `<svg xmlns="http://www.w3.org/2000/svg" class="docx-shape" data-docx-shape="${escapeXml(shapeId)}" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}">${shapeMarkup}${textMarkup}</svg>`;
}

export function svgToDrawingMlShapeXml(svgMarkup, docPrId = 100) {
  try {
    const doc = new DOMParser().parseFromString(svgMarkup, 'image/svg+xml');
    const svgEl = doc.documentElement;
    if (!svgEl || svgEl.tagName.toLowerCase() !== 'svg') return null;

    const shapeNodes = Array.from(svgEl.children).filter((el) =>
      ['rect', 'circle', 'ellipse', 'polygon', 'line'].includes(el.tagName.toLowerCase())
    );
    const complexNodes = Array.from(svgEl.children).filter((el) =>
      ['path', 'g', 'polyline', 'image'].includes(el.tagName.toLowerCase())
    );
    if (shapeNodes.length !== 1 || complexNodes.length > 0) return null;

    const wAttr = parseFloat(svgEl.getAttribute('width'));
    const hAttr = parseFloat(svgEl.getAttribute('height'));
    const vb = (svgEl.getAttribute('viewBox') || '').trim().split(/\s+/).map(Number);
    const width = Number.isFinite(wAttr) && wAttr > 0 ? wAttr : vb[2] || 280;
    const height = Number.isFinite(hAttr) && hAttr > 0 ? hAttr : vb[3] || 90;
    const cx = Math.min(5800000, Math.max(91440, Math.round(width * EMU_PER_PX)));
    const cy = Math.min(7200000, Math.max(91440, Math.round(height * EMU_PER_PX)));

    const shp = shapeNodes[0];
    const tag = shp.tagName.toLowerCase();
    let prst = 'rect';
    if (tag === 'rect') {
      const rx = parseFloat(shp.getAttribute('rx') || '0');
      prst = rx > 0 ? 'roundRect' : 'rect';
    } else if (tag === 'circle' || tag === 'ellipse') {
      prst = 'ellipse';
    } else if (tag === 'line') {
      prst = 'line';
    } else if (tag === 'polygon') {
      const pts = (shp.getAttribute('points') || '').trim().split(/\s+/).filter(Boolean);
      prst = pts.length === 3 ? 'triangle' : pts.length >= 6 ? 'rightArrow' : 'rect';
    }

    const normHex = (raw, fallback) => {
      const s = String(raw || '').trim();
      if (/^none$/i.test(s)) return 'none';
      const m = s.match(/^#([0-9a-f]{6})$/i);
      if (m) return m[1].toUpperCase();
      const m3 = s.match(/^#([0-9a-f]{3})$/i);
      if (m3) return m3[1].split('').map((c) => c + c).join('').toUpperCase();
      return fallback;
    };

    const fillHex = normHex(shp.getAttribute('fill'), 'DBEAFE');
    const strokeHex = normHex(shp.getAttribute('stroke'), '1D4ED8');
    const strokePx = Math.max(1, parseFloat(shp.getAttribute('stroke-width') || '2'));
    const dashRaw = (shp.getAttribute('stroke-dasharray') || '').trim();
    const dashNums = dashRaw.split(/[\s,]+/).map(Number).filter(Number.isFinite);
    const dashXml = dashRaw
      ? `<a:prstDash val="${dashNums.length && dashNums[0] <= 3 ? 'dot' : 'dash'}"/>`
      : '';
    const lnW = Math.round(strokePx * 12700);
    const fillXml = fillHex === 'none' ? '<a:noFill/>' : `<a:solidFill><a:srgbClr val="${fillHex}"/></a:solidFill>`;
    const lnXml =
      strokeHex === 'none'
        ? '<a:ln><a:noFill/></a:ln>'
        : `<a:ln w="${lnW}"><a:solidFill><a:srgbClr val="${strokeHex}"/></a:solidFill>${dashXml}</a:ln>`;

    const textEl = Array.from(svgEl.children).find((el) => el.tagName.toLowerCase() === 'text');
    const labelText = (textEl?.textContent || '').trim();
    const txtColor = normHex(textEl?.getAttribute('fill'), '0F172A');
    const txtPt = Math.max(8, Math.min(48, Math.round((parseFloat(textEl?.getAttribute('font-size') || '13') || 13) * 0.75)));
    const txbxXml = labelText
      ? `<wps:txbx><w:txbxContent><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:color w:val="${txtColor === 'none' ? '0F172A' : txtColor}"/><w:sz w:val="${txtPt * 2}"/><w:szCs w:val="${txtPt * 2}"/></w:rPr><w:t>${escapeXml(labelText)}</w:t></w:r></w:p></w:txbxContent></wps:txbx>`
      : '';

    return `<mc:AlternateContent xmlns:mc="${MC_NS}">
      <mc:Choice Requires="wps">
        <w:drawing>
          <wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="${WP_NS}">
            <wp:extent cx="${cx}" cy="${cy}"/>
            <wp:docPr id="${docPrId}" name="SvgShape${docPrId}"/>
            <wp:cNvGraphicFramePr/>
            <a:graphic xmlns:a="${A_NS}">
              <a:graphicData uri="${WPS_NS}">
                <wps:wsp xmlns:wps="${WPS_NS}">
                  <wps:cNvSpPr${labelText ? ' txBox="1"' : ''}/>
                  <wps:spPr>
                    <a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>
                    <a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>
                    ${fillXml}
                    ${lnXml}
                  </wps:spPr>
                  ${txbxXml}
                  <wps:bodyPr rot="0" vert="horz" wrap="square" anchor="ctr"/>
                </wps:wsp>
              </a:graphicData>
            </a:graphic>
          </wp:inline>
        </w:drawing>
      </mc:Choice>
    </mc:AlternateContent>`;
  } catch {
    return null;
  }
}

export function svgMarkupToPngBytes(svgMarkup) {
  return new Promise((resolve, reject) => {
    try {
      const parser = new DOMParser();
      const doc = parser.parseFromString(svgMarkup, 'image/svg+xml');
      const svgEl = doc.documentElement;
      const wAttr = parseFloat(svgEl.getAttribute('width'));
      const hAttr = parseFloat(svgEl.getAttribute('height'));
      const vb = (svgEl.getAttribute('viewBox') || '').trim().split(/\s+/).map(Number);
      const width = Number.isFinite(wAttr) && wAttr > 0 ? wAttr : vb[2] || 320;
      const height = Number.isFinite(hAttr) && hAttr > 0 ? hAttr : vb[3] || 140;

      if (!svgEl.getAttribute('xmlns')) svgEl.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
      const serialized = new XMLSerializer().serializeToString(svgEl);
      const blob = new Blob([serialized], { type: 'image/svg+xml;charset=utf-8' });
      const url = URL.createObjectURL(blob);

      const img = new Image();
      img.onload = () => {
        const scale = 2; // Crisp 2x rasterization for Word
        const canvas = document.createElement('canvas');
        canvas.width = Math.round(width * scale);
        canvas.height = Math.round(height * scale);
        const ctx = canvas.getContext('2d');
        ctx.scale(scale, scale);
        ctx.drawImage(img, 0, 0, width, height);
        URL.revokeObjectURL(url);

        canvas.toBlob((pngBlob) => {
          if (!pngBlob) return reject(new Error('No se pudo rasterizar SVG a PNG'));
          pngBlob.arrayBuffer().then((buf) => resolve({ bytes: new Uint8Array(buf), width, height }));
        }, 'image/png');
      };
      img.onerror = () => {
        URL.revokeObjectURL(url);
        reject(new Error('SVG inválido para exportar a imagen Word'));
      };
      img.src = url;
    } catch (err) {
      reject(err);
    }
  });
}

/* ==========================================================================
   DOCX -> Markdown Parser
   ========================================================================== */

function readUint8ArrayToDataUrl(bytes, ext) {
  const mimeMap = {
    png: 'image/png',
    jpg: 'image/jpeg',
    jpeg: 'image/jpeg',
    gif: 'image/gif',
    webp: 'image/webp',
    svg: 'image/svg+xml',
    bmp: 'image/bmp',
  };
  const mime = mimeMap[(ext || '').toLowerCase()] || 'application/octet-stream';
  let bin = '';
  const chunkSize = 4096;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunkSize));
  }
  return `data:${mime};base64,${btoa(bin)}`;
}

function findZipFile(zip, pathPattern) {
  const exact = zip.file(pathPattern);
  if (exact) return exact;
  const lowerTarget = pathPattern.toLowerCase();
  const match = Object.keys(zip.files).find((k) => !zip.files[k].dir && k.toLowerCase() === lowerTarget);
  return match ? zip.file(match) : null;
}

function isTogglePropOn(rPr, localName) {
  if (!rPr) return false;
  const el = getElementsByLocalName(rPr, localName)[0];
  if (!el) return false;
  const val = (getAttr(el, 'val') || '').toLowerCase();
  return val !== '0' && val !== 'false' && val !== 'off';
}

function buildStyleLookupFromStylesXml(stylesXmlText) {
  const map = {};
  const customStyles = [];
  const styleMetaByKey = { ...STYLE_BY_KEY };
  const styleNumPrMap = {};
  if (!stylesXmlText) return { map, customStyles, styleMetaByKey, styleNumPrMap };
  const doc = parseXml(stylesXmlText);
  const styles = getAllDescendants(doc, 'style');
  for (const st of styles) {
    const type = getAttr(st, 'type') || 'paragraph';
    if (type !== 'paragraph' && type !== 'table') continue;
    const styleId = getAttr(st, 'styleId');
    const nameEl = getFirstDescendant(st, 'name');
    const styleName = getAttr(nameEl, 'val') || styleId;
    const pPr = getElementsByLocalName(st, 'pPr')[0];
    const numPrEl = pPr ? getElementsByLocalName(pPr, 'numPr')[0] : null;
    if (styleId && numPrEl) {
      const nIdEl = getFirstDescendant(numPrEl, 'numId');
      const iEl = getFirstDescendant(numPrEl, 'ilvl');
      const nId = getAttr(nIdEl, 'val');
      if (nId && nId !== '0') {
        styleNumPrMap[styleId] = {
          numId: nId,
          ilvl: Math.max(0, parseInt(getAttr(iEl, 'val') || '0', 10)),
        };
      }
    }

    const canonical = resolveCanonicalStyleKey(styleName) || resolveCanonicalStyleKey(styleId);
    if (styleId && canonical) {
      map[styleId] = canonical;
    } else if (styleId) {
      const safeKey = styleId.replace(/[^A-Za-z0-9_-]/g, '-').replace(/^-+|-+$/g, '') || `Estilo-${customStyles.length + 1}`;
      const rPr = getElementsByLocalName(st, 'rPr')[0];
      const basedOnEl = getFirstDescendant(st, 'basedOn');
      const colorEl = rPr ? getElementsByLocalName(rPr, 'color')[0] : null;
      const szEl = rPr ? getElementsByLocalName(rPr, 'sz')[0] : null;
      const outlineEl = pPr ? getElementsByLocalName(pPr, 'outlineLvl')[0] : null;
      const rawColor = (getAttr(colorEl, 'val') || '').toUpperCase();
      const colorHex = /^[0-9A-F]{6}$/.test(rawColor) ? rawColor : '111827';
      const szHalf = parseInt(getAttr(szEl, 'val') || '22', 10);
      const basedRaw = getAttr(basedOnEl, 'val');
      const basedKey = resolveCanonicalStyleKey(basedRaw) || 'Normal';
      const level = outlineEl ? Math.min(4, Math.max(1, parseInt(getAttr(outlineEl, 'val') || '0', 10) + 1)) : undefined;
      const kind = type === 'table' ? 'table' : level ? 'heading' : numPrEl ? 'list-bullet' : 'paragraph';

      const customObj = {
        key: safeKey,
        wordStyleId: styleId,
        wordName: styleName || styleId,
        kind,
        level,
        numberedHeading: Boolean(kind === 'heading' && numPrEl),
        basedOn: basedKey,
        color: colorHex,
        sizePt: Number.isFinite(szHalf) ? szHalf / 2 : 11,
        bold: isTogglePropOn(rPr, 'b'),
        italic: isTogglePropOn(rPr, 'i'),
        isCustomFromDocx: true,
      };
      map[styleId] = safeKey;
      styleMetaByKey[safeKey] = customObj;
      customStyles.push(customObj);
    }
  }
  return { map, customStyles, styleMetaByKey, styleNumPrMap };
}

function parseDocDefaultsFromStylesXml(stylesXmlText) {
  let docFont = 'Calibri';
  let docFontSizePt = 11;
  if (!stylesXmlText) return { docFont, docFontSizePt };
  const doc = parseXml(stylesXmlText);
  const rPrDef = getFirstDescendant(doc, 'rPrDefault');
  const rPr = rPrDef ? getFirstDescendant(rPrDef, 'rPr') : null;
  if (rPr) {
    const rFonts = getFirstDescendant(rPr, 'rFonts');
    const ascii = rFonts ? getAttr(rFonts, 'ascii') || getAttr(rFonts, 'hAnsi') : '';
    if (ascii && /^[A-Za-z0-9 _-]+$/.test(ascii)) docFont = ascii;
    const szEl = getFirstDescendant(rPr, 'sz');
    const halfPt = parseInt(getAttr(szEl, 'val') || '', 10);
    if (Number.isFinite(halfPt) && halfPt >= 12 && halfPt <= 144) docFontSizePt = halfPt / 2;
  }
  return { docFont, docFontSizePt };
}

function parseNumberingDefinitions(numberingXmlText) {
  const kindMap = {};
  const abstractDefs = {};
  const numDefs = {};
  const pStyleNumMap = {};
  if (!numberingXmlText) return { kindMap, abstractDefs, numDefs, pStyleNumMap };

  const doc = parseXml(numberingXmlText);
  for (const abs of getAllDescendants(doc, 'abstractNum')) {
    const absId = getAttr(abs, 'abstractNumId');
    if (!absId) continue;
    const levels = {};
    for (const lvl of getElementsByLocalName(abs, 'lvl')) {
      const ilvl = Math.max(0, parseInt(getAttr(lvl, 'ilvl') || '0', 10));
      const numFmtEl = getFirstDescendant(lvl, 'numFmt');
      const startEl = getFirstDescendant(lvl, 'start');
      const lvlTextEl = getFirstDescendant(lvl, 'lvlText');
      const pStyleEl = getFirstDescendant(lvl, 'pStyle');
      levels[ilvl] = {
        numFmt: getAttr(numFmtEl, 'val') || 'decimal',
        start: parseInt(getAttr(startEl, 'val') || '1', 10) || 1,
        lvlText: getAttr(lvlTextEl, 'val') ?? `%${ilvl + 1}.`,
        pStyle: getAttr(pStyleEl, 'val') || null,
      };
    }
    abstractDefs[absId] = levels;
  }

  for (const num of getAllDescendants(doc, 'num')) {
    const numId = getAttr(num, 'numId');
    const absRef = getFirstDescendant(num, 'abstractNumId');
    const absId = getAttr(absRef, 'val');
    if (!numId || !absId) continue;

    const overrides = {};
    for (const ov of getElementsByLocalName(num, 'lvlOverride')) {
      const ilvl = Math.max(0, parseInt(getAttr(ov, 'ilvl') || '0', 10));
      const startOv = getFirstDescendant(ov, 'startOverride');
      if (startOv) {
        const sVal = parseInt(getAttr(startOv, 'val') || '1', 10);
        if (Number.isFinite(sVal)) overrides[ilvl] = sVal;
      }
    }
    numDefs[numId] = { abstractNumId: absId, overrides };

    const absLevels = abstractDefs[absId] || {};
    const fmt0 = absLevels[0]?.numFmt || 'bullet';
    kindMap[numId] = fmt0 === 'bullet' ? 'bullet' : 'decimal';

    for (const [ilvlKey, lDef] of Object.entries(absLevels)) {
      if (lDef.pStyle && !pStyleNumMap[lDef.pStyle]) {
        pStyleNumMap[lDef.pStyle] = { numId, ilvl: Number(ilvlKey) };
      }
    }
  }

  return { kindMap, abstractDefs, numDefs, pStyleNumMap };
}

function formatOutlineLevelLabel(counters, ilvl, lvlDef) {
  const tpl = lvlDef?.lvlText || `${Array.from({ length: ilvl + 1 }, (_, k) => `%${k + 1}`).join('.')}.`;
  return tpl
    .replace(/%([1-9])/g, (_, d) => {
      const idx = parseInt(d, 10) - 1;
      return String(counters[idx] || 1);
    })
    .trim();
}

function parseRelsMap(relsXmlText) {
  const map = {};
  if (!relsXmlText) return map;
  const doc = parseXml(relsXmlText);
  for (const rel of getAllDescendants(doc, 'Relationship')) {
    const id = getAttr(rel, 'Id');
    const target = getAttr(rel, 'Target');
    if (id && target) map[id] = target;
  }
  return map;
}

function detectRunColorKind(pNode) {
  let hasRev = false;
  let hasOk = false;
  let hasUncoloredRun = false;

  for (const rEl of getAllDescendants(pNode, 'r')) {
    const text = getAllDescendants(rEl, 't').map((t) => t.textContent || '').join('');
    if (!text.trim()) continue;
    const rPr = getElementsByLocalName(rEl, 'rPr')[0];
    const colorEl = rPr ? getElementsByLocalName(rPr, 'color')[0] : null;
    const val = (colorEl ? getAttr(colorEl, 'val') : '' || '').toUpperCase();
    if (/^(FF0000|DC2626|C00000|E11D48|B91C1C)$/.test(val)) hasRev = true;
    else if (/^(008000|00B050|15803D|16A34A|22C55E)$/.test(val)) hasOk = true;
    else hasUncoloredRun = true;
  }

  // Only treat the whole paragraph as Rev/OK if all non-empty text runs share that color
  if (hasRev && !hasOk && !hasUncoloredRun) return 'rev';
  if (hasOk && !hasRev && !hasUncoloredRun) return 'ok';
  return null;
}

export async function parseDocxToMarkdown(arrayBuffer) {
  const JSZip = window.JSZip;
  if (!JSZip) throw new Error('JSZip no está disponible.');

  const zip = await JSZip.loadAsync(arrayBuffer);
  let docXmlFile = findZipFile(zip, 'word/document.xml');
  if (!docXmlFile) {
    // Fallback: inspect _rels/.rels for officeDocument target
    const rootRels = findZipFile(zip, '_rels/.rels');
    if (rootRels) {
      const rootRelsDoc = parseXml(await rootRels.async('string'));
      for (const rel of getAllDescendants(rootRelsDoc, 'Relationship')) {
        if ((getAttr(rel, 'Type') || '').includes('officeDocument')) {
          const t = (getAttr(rel, 'Target') || '').replace(/^\/+/, '');
          docXmlFile = findZipFile(zip, t);
          if (docXmlFile) break;
        }
      }
    }
  }
  if (!docXmlFile) throw new Error('El archivo no es un .docx válido (falta word/document.xml).');

  const docXmlText = await docXmlFile.async('string');
  const stylesXmlText = (await findZipFile(zip, 'word/styles.xml')?.async('string')) || '';
  const numberingXmlText = (await findZipFile(zip, 'word/numbering.xml')?.async('string')) || '';
  const relsXmlText = (await findZipFile(zip, 'word/_rels/document.xml.rels')?.async('string')) || '';
  const footnotesXmlText = (await findZipFile(zip, 'word/footnotes.xml')?.async('string')) || '';
  const commentsXmlText = (await findZipFile(zip, 'word/comments.xml')?.async('string')) || '';

  const footnotesMap = {};
  if (footnotesXmlText) {
    try {
      const fnDoc = parseXml(footnotesXmlText);
      for (const fn of getAllDescendants(fnDoc, 'footnote')) {
        const id = getAttr(fn, 'id');
        const typ = (getAttr(fn, 'type') || '').toLowerCase();
        if (!id || typ === 'separator' || typ === 'continuationseparator') continue;
        const txt = getAllDescendants(fn, 't').map((t) => t.textContent || '').join('').trim();
        if (txt) footnotesMap[id] = txt;
      }
    } catch {}
  }

  const commentsMap = {};
  if (commentsXmlText) {
    try {
      const cmDoc = parseXml(commentsXmlText);
      for (const cm of getAllDescendants(cmDoc, 'comment')) {
        const id = getAttr(cm, 'id');
        if (!id) continue;
        const author = getAttr(cm, 'author') || 'Revisor';
        const date = (getAttr(cm, 'date') || '').slice(0, 10);
        const txt = getAllDescendants(cm, 't').map((t) => t.textContent || '').join('').trim();
        if (txt) commentsMap[id] = { author, date, text: txt };
      }
    } catch {}
  }
  const usedFootnoteIds = new Set();

  const { map: styleLookup, customStyles, styleMetaByKey, styleNumPrMap } = buildStyleLookupFromStylesXml(stylesXmlText);
  const { docFont, docFontSizePt } = parseDocDefaultsFromStylesXml(stylesXmlText);
  const { kindMap: numKindMap, abstractDefs, numDefs, pStyleNumMap } = parseNumberingDefinitions(numberingXmlText);
  const absCounters = {};
  const appliedNumOverrides = new Set();
  const relsMap = parseRelsMap(relsXmlText);
  const usedStyleKeys = new Set();

  const mediaStore = {};
  const preservedDrawings = {};
  let shapeCounter = 0;

  // Extract media files from word/media/*
  for (const [path, fileObj] of Object.entries(zip.files)) {
    if (!fileObj.dir && /^word\/media\//i.test(path)) {
      const relKey = `media/${path.slice('word/media/'.length)}`;
      const bytes = await fileObj.async('uint8array');
      const ext = relKey.split('.').pop() || 'png';
      mediaStore[relKey] = {
        bytes,
        ext,
        dataUrl: readUint8ArrayToDataUrl(bytes, ext),
      };
    }
  }

  const doc = parseXml(docXmlText);
  const body = getFirstDescendant(doc, 'body');
  if (!body) throw new Error('Documento Word sin cuerpo (<w:body>).');

  const serializer = new XMLSerializer();
  const blocks = [];

  function resolveMediaKeyFromTarget(rawTarget) {
    const clean = (rawTarget || '').replace(/^\/?/, '');
    const base = clean.split('/').pop();
    const candidate = clean.startsWith('media/') ? clean : `media/${base}`;
    if (mediaStore[candidate]) return candidate;
    const found = Object.keys(mediaStore).find((k) => k.toLowerCase() === candidate.toLowerCase());
    return found || candidate;
  }

  function processDrawingNode(d, standaloneBlocks) {
    const svgBlipEl = getFirstDescendant(d, 'svgBlip');
    const rIdSvg = svgBlipEl ? getAttr(svgBlipEl, 'embed') : null;
    if (rIdSvg && relsMap[rIdSvg]) {
      const svgKey = resolveMediaKeyFromTarget(relsMap[rIdSvg]);
      const svgAsset = mediaStore[svgKey];
      if (svgAsset?.bytes) {
        const svgText = new TextDecoder().decode(svgAsset.bytes).trim();
        if (/^<svg\b/i.test(svgText)) {
          standaloneBlocks.push(svgText);
          return;
        }
      }
    }
    const blip = getFirstDescendant(d, 'blip');
    const rId = blip ? getAttr(blip, 'embed') : null;
    if (rId && relsMap[rId]) {
      const mediaKey = resolveMediaKeyFromTarget(relsMap[rId]);
      const descr =
        getAttr(getFirstDescendant(d, 'docPr'), 'descr') ||
        getAttr(getFirstDescendant(d, 'docPr'), 'name') ||
        'Imagen';
      standaloneBlocks.push(`![${descr}](${mediaKey}) {.Imagen}`);
    } else {
      shapeCounter += 1;
      const shapeId = `shape-${shapeCounter}`;
      const svg = drawingShapeToSvg(d, shapeId);
      preservedDrawings[shapeId] = {
        xml: serializer.serializeToString(d),
        svg,
      };
      standaloneBlocks.push(svg);
    }
  }

  function processPictNode(p, standaloneBlocks) {
    const imagedata = getFirstDescendant(p, 'imagedata');
    const rId = imagedata ? getAttr(imagedata, 'id') : null;
    if (rId && relsMap[rId]) {
      const mediaKey = resolveMediaKeyFromTarget(relsMap[rId]);
      standaloneBlocks.push(`![Imagen](${mediaKey}) {.Imagen}`);
    } else {
      shapeCounter += 1;
      const shapeId = `shape-${shapeCounter}`;
      const txt = getAllDescendants(p, 't').map((t) => t.textContent || '').join(' ').trim();
      const svg = `<svg xmlns="http://www.w3.org/2000/svg" class="docx-shape" data-docx-shape="${shapeId}" width="220" height="72" viewBox="0 0 220 72"><rect x="2" y="2" width="216" height="68" rx="8" fill="#fef3c7" stroke="#d97706" stroke-width="2"/><text x="50%" y="50%" dominant-baseline="middle" text-anchor="middle" fill="#0f172a" font-family="Segoe UI, sans-serif" font-size="13">${escapeXml(txt || 'Forma Word')}</text></svg>`;
      preservedDrawings[shapeId] = {
        xml: serializer.serializeToString(p),
        svg,
      };
      standaloneBlocks.push(svg);
    }
  }

  function serializeParagraphContent(pNode) {
    let inlineText = '';
    const standaloneBlocks = [];
    const paraComments = [];

    function walkNodes(container) {
      for (const child of container.children || []) {
        const ln = child.localName;

        if (ln === 'del' || ln === 'moveFrom' || ln === 'pPr' || ln === 'commentRangeStart' || ln === 'commentRangeEnd') continue;

        if (ln === 'ins' || ln === 'sdt' || ln === 'sdtContent' || ln === 'smartTag' || ln === 'fldSimple') {
          walkNodes(child);
          continue;
        }

        if (ln === 'AlternateContent') {
          const choice = getElementsByLocalName(child, 'Choice')[0];
          if (choice) walkNodes(choice);
          else {
            const fb = getElementsByLocalName(child, 'Fallback')[0];
            if (fb) walkNodes(fb);
          }
          continue;
        }

        if (ln === 'oMathPara') {
          const tex = ommlToLatex(child).trim();
          if (tex) standaloneBlocks.push(`$$\n${tex}\n$$`);
          continue;
        }

        if (ln === 'oMath') {
          const tex = ommlToLatex(child).trim();
          if (tex) inlineText += `$${tex}$`;
          continue;
        }

        if (ln === 'hyperlink') {
          const rId = getAttr(child, 'id');
          const linkTarget = rId && relsMap[rId] ? relsMap[rId] : '';
          const linkLabel = getAllDescendants(child, 't').map((t) => t.textContent || '').join('');
          inlineText += linkTarget ? `[${linkLabel}](${linkTarget})` : linkLabel;
          continue;
        }

        if (ln === 'r') {
          let handledGraphic = false;
          for (const rc of child.children || []) {
            if (rc.localName === 'AlternateContent') {
              const choice = getElementsByLocalName(rc, 'Choice')[0];
              const targetContainer = choice || getElementsByLocalName(rc, 'Fallback')[0];
              if (targetContainer) {
                for (const d of getElementsByLocalName(targetContainer, 'drawing')) {
                  processDrawingNode(d, standaloneBlocks);
                  handledGraphic = true;
                }
                for (const p of getElementsByLocalName(targetContainer, 'pict')) {
                  processPictNode(p, standaloneBlocks);
                  handledGraphic = true;
                }
              }
            } else if (rc.localName === 'drawing') {
              processDrawingNode(rc, standaloneBlocks);
              handledGraphic = true;
            } else if (rc.localName === 'pict') {
              processPictNode(rc, standaloneBlocks);
              handledGraphic = true;
            }
          }
          if (handledGraphic) continue;

          const rPr = getElementsByLocalName(child, 'rPr')[0];
          const isBold = isTogglePropOn(rPr, 'b');
          const isItalic = isTogglePropOn(rPr, 'i');
          const isUnderline = isTogglePropOn(rPr, 'u');
          const isStrike = isTogglePropOn(rPr, 'strike') || isTogglePropOn(rPr, 'dstrike');
          const vertAlignEl = rPr ? getElementsByLocalName(rPr, 'vertAlign')[0] : null;
          const vertVal = (vertAlignEl ? getAttr(vertAlignEl, 'val') : '' || '').toLowerCase();
          const colorEl = rPr ? getElementsByLocalName(rPr, 'color')[0] : null;
          const colorVal = (colorEl ? getAttr(colorEl, 'val') : '' || '').toUpperCase();
          const rFontsEl = rPr ? getElementsByLocalName(rPr, 'rFonts')[0] : null;
          const runFont = rFontsEl ? getAttr(rFontsEl, 'ascii') || getAttr(rFontsEl, 'hAnsi') || '' : '';
          const szEl = rPr ? getElementsByLocalName(rPr, 'sz')[0] : null;
          const szHalf = szEl ? parseInt(getAttr(szEl, 'val') || '', 10) : NaN;
          let runText = '';
          let hasPageBreak = false;
          for (const rc of child.children || []) {
            if (rc.localName === 't') runText += rc.textContent || '';
            else if (rc.localName === 'tab') runText += '  ';
            else if (rc.localName === 'br') {
              if ((getAttr(rc, 'type') || '').toLowerCase() === 'page') {
                hasPageBreak = true;
              } else {
                runText += '  \n';
              }
            } else if (rc.localName === 'footnoteReference') {
              const fnId = getAttr(rc, 'id');
              if (fnId && footnotesMap[fnId]) {
                usedFootnoteIds.add(fnId);
                inlineText += `[^${fnId}]`;
              }
            } else if (rc.localName === 'commentReference') {
              const cmId = getAttr(rc, 'id');
              if (cmId && commentsMap[cmId]) paraComments.push(commentsMap[cmId]);
            }
          }
          if (hasPageBreak) {
            standaloneBlocks.push('___');
          }
          if (runText) {
            if (isBold && isItalic) runText = `***${runText}***`;
            else if (isBold) runText = `**${runText}**`;
            else if (isItalic) runText = `*${runText}*`;
            if (isUnderline) runText = `<u>${runText}</u>`;
            if (isStrike) runText = `~~${runText}~~`;
            if (vertVal === 'subscript') runText = `<sub>${runText}</sub>`;
            else if (vertVal === 'superscript') runText = `<sup>${runText}</sup>`;

            const spanProps = [];
            if (colorVal && colorVal !== 'AUTO' && colorVal !== '000000') {
              const hex = /^(FF0000|DC2626|C00000|E11D48|B91C1C)$/.test(colorVal)
                ? '#dc2626'
                : /^(008000|00B050|15803D|16A34A|22C55E)$/.test(colorVal)
                  ? '#15803d'
                  : `#${colorVal.toLowerCase()}`;
              spanProps.push(`color:${hex}`);
            }
            if (runFont && /^[A-Za-z0-9 _-]+$/.test(runFont) && runFont !== docFont && runFont !== 'Consolas') {
              spanProps.push(`font-family:${runFont}`);
            }
            if (Number.isFinite(szHalf) && szHalf >= 12 && szHalf <= 144 && szHalf / 2 !== docFontSizePt) {
              spanProps.push(`font-size:${szHalf / 2}pt`);
            }
            if (spanProps.length > 0) {
              runText = `<span style="${spanProps.join(';')}">${runText}</span>`;
            }
            inlineText += runText;
          }
        }
      }
    }

    walkNodes(pNode);
    return { inlineText: inlineText.trim(), standaloneBlocks, paraComments };
  }

  let currentImportCols = 1;
  function processBodyContainer(container) {
    for (const child of container.children || []) {
      if (child.localName === 'sdt' || child.localName === 'sdtContent') {
        processBodyContainer(child);
        continue;
      }
      if (child.localName === 'p') {
      const pPr = getFirstDescendant(child, 'pPr');
      const pStyleEl = pPr ? getFirstDescendant(pPr, 'pStyle') : null;
      const rawStyleId = getAttr(pStyleEl, 'val') || '';
      let styleKey =
        styleLookup[rawStyleId] || resolveCanonicalStyleKey(rawStyleId) || 'Normal';

      const numPr = pPr ? getFirstDescendant(pPr, 'numPr') : null;
      const numIdEl = numPr ? getFirstDescendant(numPr, 'numId') : null;
      const ilvlEl = numPr ? getFirstDescendant(numPr, 'ilvl') : null;
      const numId = getAttr(numIdEl, 'val');
      const ilvl = Math.max(0, parseInt(getAttr(ilvlEl, 'val') || '0', 10));

      const colorHint = detectRunColorKind(child);
      if (styleKey === 'Normal' && colorHint === 'rev') styleKey = 'Normal-Rev';
      if (styleKey === 'Normal' && colorHint === 'ok') styleKey = 'Normal-OK';
      if (styleKey === 'Parrafo-lista' && colorHint === 'rev') styleKey = 'Parrafo-lista-Rev';
      if (styleKey === 'Parrafo-lista' && colorHint === 'ok') styleKey = 'Parrafo-lista-OK';
      if (styleKey === 'Parrafo-numerado' && colorHint === 'rev') styleKey = 'Parrafo-numerado-Rev';
      if (styleKey === 'Parrafo-numerado' && colorHint === 'ok') styleKey = 'Parrafo-numerado-OK';

      // If paragraph has numbering properties and wasn't explicitly a heading/Rev/OK list style
      if (numPr && numId && numId !== '0') {
        const listKind = numKindMap[numId] || 'bullet';
        if (styleKey === 'Normal' || styleKey === 'Normal-Rev' || styleKey === 'Normal-OK') {
          const base = listKind === 'decimal' ? 'Parrafo-numerado' : 'Parrafo-lista';
          styleKey =
            colorHint === 'rev' || styleKey === 'Normal-Rev'
              ? `${base}-Rev`
              : colorHint === 'ok' || styleKey === 'Normal-OK'
                ? `${base}-OK`
                : base;
        }
      }

      let { inlineText, standaloneBlocks, paraComments } = serializeParagraphContent(child);
      if (paraComments.length > 0) {
        for (const cm of paraComments) {
          blocks.push(`<!-- comment: ${cm.author} | ${cm.date || 'Hoy'} | ${cm.text.replace(/-->/g, '')} -->`);
        }
      }
      // If whole paragraph already carries -Rev / -OK style, strip redundant full-wrap span colors
      if (styleKey.endsWith('-Rev')) {
        inlineText = inlineText.replace(/<span\s+style="color:#dc2626">([\s\S]*?)<\/span>/gi, '$1');
      } else if (styleKey.endsWith('-OK')) {
        inlineText = inlineText.replace(/<span\s+style="color:#15803d">([\s\S]*?)<\/span>/gi, '$1');
      }

      // Pure display math paragraph or pure image/shape paragraph
      if (!inlineText && standaloneBlocks.length > 0) {
        blocks.push(...standaloneBlocks);
        continue;
      }

      if (!inlineText && standaloneBlocks.length === 0) {
        continue;
      }

      const st = styleMetaByKey[styleKey] || STYLE_BY_KEY[styleKey] || STYLE_BY_KEY.Normal;
      usedStyleKeys.add(st.key);

      const jcEl = pPr ? getFirstDescendant(pPr, 'jc') : null;
      const jcRaw = (jcEl ? getAttr(jcEl, 'val') : '' || '').toLowerCase();
      const alignNorm = jcRaw === 'both' ? 'justify' : ['center', 'right', 'justify'].includes(jcRaw) ? jcRaw : null;
      const alignSuffix =
        alignNorm && st.key !== 'Titulo' && st.key !== 'Imagen' && st.key !== 'Pie-de-Imagen' && st.key !== 'Pie-de-Tabla'
          ? ` {.align-${alignNorm}}`
          : '';

      let headingNumLabel = '';
      if (st.kind === 'heading') {
        const effNum =
          numPr && numId && numId !== '0'
            ? { numId, ilvl }
            : styleNumPrMap[rawStyleId] || pStyleNumMap[rawStyleId] || null;
        if (effNum && effNum.numId && effNum.numId !== '0') {
          const nDef = numDefs[effNum.numId];
          const absId = nDef?.abstractNumId;
          const absLevels = absId ? abstractDefs[absId] : null;
          const hIlvl = Math.max(0, Math.min(8, effNum.ilvl ?? Math.max(0, (st.level || 1) - 1)));
          const lvlDef = absLevels?.[hIlvl] || {};
          if (lvlDef.numFmt !== 'bullet' && absId) {
            if (!absCounters[absId]) absCounters[absId] = Array(9).fill(0);
            const cArr = absCounters[absId];
            const ovKey = `${effNum.numId}:${hIlvl}`;
            if (nDef.overrides && !appliedNumOverrides.has(ovKey)) {
              appliedNumOverrides.add(ovKey);
              for (const [kStr, startOv] of Object.entries(nDef.overrides)) {
                const k = Number(kStr);
                if (k <= hIlvl) cArr[k] = k === hIlvl ? startOv - 1 : startOv;
              }
            }
            const startVal = lvlDef.start || 1;
            cArr[hIlvl] = cArr[hIlvl] > 0 ? cArr[hIlvl] + 1 : startVal;
            for (let k = hIlvl + 1; k < cArr.length; k++) cArr[k] = 0;
            headingNumLabel = formatOutlineLevelLabel(cArr, hIlvl, lvlDef);
          }
        }
      }

      if (st.kind === 'heading') {
        if (st.key === 'Titulo') {
          blocks.push(`# ${inlineText} {.Titulo}`);
        } else if (st.numberedHeading || headingNumLabel) {
          const hashes = '#'.repeat(Math.max(1, Math.min(4, st.level || 1)));
          const cleanText =
            headingNumLabel && !parseNumberedHeadingPrefix(inlineText)
              ? `${headingNumLabel} ${inlineText}`
              : inlineText;
          if (st.isCustomFromDocx && st.numberedHeading === false) {
            blocks.push(`${hashes} ${cleanText} {.${st.key}}${alignSuffix}`);
          } else {
            blocks.push(`${hashes} ${cleanText}${alignSuffix}`);
          }
        } else if (st.isCustomFromDocx) {
          const hashes = '#'.repeat(Math.max(1, Math.min(4, st.level || 1)));
          blocks.push(`${hashes} ${inlineText} {.${st.key}}${alignSuffix}`);
        } else {
          const hashes = '#'.repeat(Math.max(1, Math.min(4, st.level || 1)));
          blocks.push(`${hashes} ${inlineText}${alignSuffix}`);
        }
      } else if (st.kind === 'list-bullet') {
        const indent = '  '.repeat(ilvl);
        const tag = st.key === 'Parrafo-lista' ? '' : ` {.${st.key}}`;
        blocks.push(`${indent}- ${inlineText}${tag}${alignSuffix}`);
      } else if (st.kind === 'list-num') {
        const indent = '  '.repeat(ilvl);
        const tag = st.key === 'Parrafo-numerado' ? '' : ` {.${st.key}}`;
        blocks.push(`${indent}1. ${inlineText}${tag}${alignSuffix}`);
      } else if (st.key !== 'Normal') {
        blocks.push(`${inlineText} {.${st.key}}${alignSuffix}`);
      } else {
        blocks.push(`${inlineText}${alignSuffix}`);
      }

      if (standaloneBlocks.length > 0) {
        blocks.push(...standaloneBlocks);
      }
    } else if (child.localName === 'tbl') {
      const rows = getElementsByLocalName(child, 'tr');
      if (rows.length === 0) continue;

      const spanList = [];
      const vSpanList = [];
      const cellBg = {};
      const activeVMerge = {}; // logicalCol -> { startRow, span }
      const colAligns = [];
      const mdRows = rows.map((tr, rIdx) => {
        const cells = getElementsByLocalName(tr, 'tc');
        const rowOut = [];
        let logicalCol = 0;
        for (const tc of cells) {
          const tcPr = getFirstDescendant(tc, 'tcPr');
          const gSpanEl = tcPr ? getFirstDescendant(tcPr, 'gridSpan') : null;
          const gSpan = Math.max(1, parseInt(getAttr(gSpanEl, 'val') || '1', 10));
          const vMergeEl = tcPr ? getFirstDescendant(tcPr, 'vMerge') : null;
          const shdEl = tcPr ? getFirstDescendant(tcPr, 'shd') : null;
          const shdFill = shdEl ? String(getAttr(shdEl, 'fill') || '').trim().toUpperCase() : '';
          if (shdFill && shdFill !== 'AUTO' && !(rIdx === 0 && shdFill === 'E2E8F0') && /^[0-9A-F]{6}$/.test(shdFill)) {
            cellBg[`${rIdx}:${logicalCol}`] = `#${shdFill}`;
          }
          if (vMergeEl) {
            const vmVal = (getAttr(vMergeEl, 'val') || '').toLowerCase();
            if (vmVal === 'restart') {
              activeVMerge[logicalCol] = { startRow: rIdx, span: 1 };
            } else if (activeVMerge[logicalCol]) {
              activeVMerge[logicalCol].span += 1;
            }
          } else if (activeVMerge[logicalCol]) {
            if (activeVMerge[logicalCol].span > 1) {
              vSpanList.push([activeVMerge[logicalCol].startRow, logicalCol, activeVMerge[logicalCol].span]);
            }
            delete activeVMerge[logicalCol];
          }
          const cellParts = [];
          for (const p of getElementsByLocalName(tc, 'p')) {
            if (!colAligns[logicalCol]) {
              const cpPr = getFirstDescendant(p, 'pPr');
              const jcEl = cpPr ? getFirstDescendant(cpPr, 'jc') : null;
              const jcV = (jcEl ? getAttr(jcEl, 'val') : '' || '').toLowerCase();
              if (jcV === 'center' || jcV === 'right') colAligns[logicalCol] = jcV;
            }
            const { inlineText, standaloneBlocks } = serializeParagraphContent(p);
            const joined = [inlineText, ...standaloneBlocks.map((b) => b.replace(/\n+/g, ' '))]
              .filter(Boolean)
              .join(' ');
            if (joined) cellParts.push(joined);
          }
          rowOut.push(cellParts.join(' <br> ').replace(/\|/g, '\\|'));
          if (gSpan > 1) {
            spanList.push([rIdx, logicalCol, gSpan]);
            for (let k = 1; k < gSpan; k++) rowOut.push('');
          }
          logicalCol += gSpan;
        }
        return rowOut;
      });
      Object.entries(activeVMerge).forEach(([colStr, info]) => {
        if (info.span > 1) vSpanList.push([info.startRow, Number(colStr), info.span]);
      });

      const colCount = Math.max(...mdRows.map((r) => r.length), 1);
      const padRow = (r) => {
        const copy = [...r];
        while (copy.length < colCount) copy.push('');
        return `| ${copy.join(' | ')} |`;
      };

      const headerLine = padRow(mdRows[0]);
      const sepCells = Array.from({ length: colCount }, (_, cIdx) => {
        const a = colAligns[cIdx];
        if (a === 'center') return ':---:';
        if (a === 'right') return '---:';
        return '---';
      });
      const sepLine = `| ${sepCells.join(' | ')} |`;
      const bodyLines = mdRows.slice(1).map(padRow);
      if (spanList.length > 0 || vSpanList.length > 0 || Object.keys(cellBg).length > 0) {
        const tblObj = { fit: 'window' };
        if (spanList.length) tblObj.spans = spanList;
        if (vSpanList.length) tblObj.vSpans = vSpanList;
        if (Object.keys(cellBg).length) tblObj.cellBg = cellBg;
        blocks.push(`<!-- table-layout: ${JSON.stringify(tblObj)} -->`);
      }
      blocks.push([headerLine, sepLine, ...bodyLines].join('\n'));
    }
  }
  }

  const parseSectPrLayout = (sectEl) => {
    const out = { size: 'A4', orientation: 'portrait', margins: 'normal', customMargins: null, columns: 1 };
    if (!sectEl) return out;
    const pgSz = getFirstDescendant(sectEl, 'pgSz');
    const pgMar = getFirstDescendant(sectEl, 'pgMar');
    const colsEl = getFirstDescendant(sectEl, 'cols');
    if (pgSz) {
      const pw = parseInt(getAttr(pgSz, 'w') || '11906', 10);
      const ph = parseInt(getAttr(pgSz, 'h') || '16838', 10);
      const orient = getAttr(pgSz, 'orient');
      if (orient === 'landscape' || pw > ph) out.orientation = 'landscape';
      const maxDim = Math.max(pw, ph);
      const minDim = Math.min(pw, ph);
      if (maxDim > 20000) out.size = 'A3';
      else if (Math.abs(minDim - 12240) < 300 && Math.abs(maxDim - 15840) < 300) out.size = 'Letter';
      else out.size = 'A4';
    }
    if (pgMar) {
      const toCm = (tw) => Math.max(0.5, Math.round((tw * 2.54 / 1440) * 20) / 20);
      const mTop = parseInt(getAttr(pgMar, 'top') || '1440', 10);
      const mRight = parseInt(getAttr(pgMar, 'right') || '1440', 10);
      const mBottom = parseInt(getAttr(pgMar, 'bottom') || '1440', 10);
      const mLeft = parseInt(getAttr(pgMar, 'left') || '1440', 10);
      const isNear = (a, b) => Math.abs(a - b) <= 60;
      if (isNear(mTop, 1440) && isNear(mRight, 1440) && isNear(mBottom, 1440) && isNear(mLeft, 1440)) out.margins = 'normal';
      else if (isNear(mTop, 720) && isNear(mRight, 720) && isNear(mBottom, 720) && isNear(mLeft, 720)) out.margins = 'narrow';
      else if (isNear(mTop, 1440) && isNear(mRight, 1080) && isNear(mBottom, 1440) && isNear(mLeft, 1080)) out.margins = 'moderate';
      else if (isNear(mTop, 1440) && isNear(mRight, 2880) && isNear(mBottom, 1440) && isNear(mLeft, 2880)) out.margins = 'wide';
      else {
        out.margins = 'custom';
        out.customMargins = { top: toCm(mTop), right: toCm(mRight), bottom: toCm(mBottom), left: toCm(mLeft) };
      }
    }
    if (colsEl) {
      const numCols = parseInt(getAttr(colsEl, 'num') || '1', 10);
      if (numCols === 2 || numCols === 3) out.columns = numCols;
    }
    return out;
  };

  // Group body children by <w:sectPr>; emit *** section breaks in Markdown and keep layout per section in Word View state
  const sectElsAll = getAllDescendants(body, 'sectPr');
  const finalBodySect = Array.from(body.children || []).find((ch) => ch.localName === 'sectPr') || sectElsAll[sectElsAll.length - 1] || null;
  const bodySections = [];
  let curSecNodes = [];
  for (const ch of body.children || []) {
    if (ch.localName === 'sectPr') continue;
    curSecNodes.push(ch);
    const chPPr = ch.localName === 'p' ? getFirstDescendant(ch, 'pPr') : null;
    const chSect = chPPr ? getFirstDescendant(chPPr, 'sectPr') : null;
    if (chSect) {
      bodySections.push({ sectPr: chSect, nodes: curSecNodes });
      curSecNodes = [];
    }
  }
  if (curSecNodes.length > 0 || bodySections.length === 0) {
    bodySections.push({ sectPr: finalBodySect, nodes: curSecNodes });
  }
  const hasMultiSections = bodySections.length > 1;
  const sectionLayouts = {};
  bodySections.forEach((sec, secIdx) => {
    sectionLayouts[secIdx] = parseSectPrLayout(sec.sectPr);
    if (hasMultiSections && secIdx > 0) {
      blocks.push('***');
    }
    if (sec.nodes.length > 0) {
      processBodyContainer({ children: sec.nodes });
    }
  });

  // Extract page setup (size, orientation, margins, columns) from main <w:sectPr>
  let pageLayout = parseSectPrLayout(finalBodySect || (sectElsAll.length ? sectElsAll[sectElsAll.length - 1] : null));
  const sectEls = sectElsAll;
  const mainSect = finalBodySect || (sectEls.length ? sectEls[sectEls.length - 1] : null);
  if (mainSect) {
    const pgSz = getFirstDescendant(mainSect, 'pgSz');
    const pgMar = getFirstDescendant(mainSect, 'pgMar');
    const colsEl = getFirstDescendant(mainSect, 'cols');
    const hdrRefs = getAllDescendants(mainSect, 'headerReference');
    const ftrRefs = getAllDescendants(mainSect, 'footerReference');
    const readChromeByType = async (refEls, typeName) => {
      const ref = typeName === 'default'
        ? refEls.find((r) => (getAttr(r, 'type') || 'default') === 'default') || refEls[0]
        : refEls.find((r) => (getAttr(r, 'type') || '') === typeName);
      const rid = ref ? getAttr(ref, 'id') : null;
      const target = rid ? relsMap[rid] : null;
      if (!target) return '';
      const cleanT = target.replace(/^\/+/, '');
      const f = findZipFile(zip, cleanT.startsWith('word/') ? cleanT : `word/${cleanT}`);
      if (!f) return '';
      const xmlStr = await f.async('string');
      const xDoc = parseXml(xmlStr);
      const paras = getAllDescendants(xDoc, 'p');
      const out = [];
      for (const p of paras) {
        let lineTxt = '';
        const walkChrome = (node) => {
          if (!node || node.nodeType !== 1) return;
          const ln = node.localName;
          if (ln === 'fldSimple') {
            const instr = (getAttr(node, 'instr') || '').toUpperCase();
            if (instr.includes('NUMPAGES')) { lineTxt += '{total}'; return; }
            if (instr.includes('PAGE')) { lineTxt += '{pág}'; return; }
          }
          if (ln === 't') { lineTxt += node.textContent || ''; return; }
          if (ln === 'tab') { lineTxt += '   '; return; }
          for (const ch of node.childNodes) walkChrome(ch);
        };
        walkChrome(p);
        if (lineTxt.trim()) out.push(lineTxt.trim());
      }
      return out.join(' | ');
    };
    const hdrTxt = await readChromeByType(hdrRefs, 'default');
    const ftrTxt = await readChromeByType(ftrRefs, 'default');
    const hdrFirstTxt = await readChromeByType(hdrRefs, 'first');
    const ftrFirstTxt = await readChromeByType(ftrRefs, 'first');
    const hdrEvenTxt = await readChromeByType(hdrRefs, 'even');
    const ftrEvenTxt = await readChromeByType(ftrRefs, 'even');
    if (hdrTxt) pageLayout.header = hdrTxt;
    if (ftrTxt) pageLayout.footer = ftrTxt;
    if (getFirstDescendant(mainSect, 'titlePg') || hdrFirstTxt || ftrFirstTxt) {
      pageLayout.firstPageDifferent = true;
      if (hdrFirstTxt) pageLayout.headerFirst = hdrFirstTxt;
      if (ftrFirstTxt) pageLayout.footerFirst = ftrFirstTxt;
    }
    if (hdrEvenTxt || ftrEvenTxt) {
      pageLayout.evenOddDifferent = true;
      if (hdrEvenTxt) pageLayout.headerEven = hdrEvenTxt;
      if (ftrEvenTxt) pageLayout.footerEven = ftrEvenTxt;
    }
    if (pgSz) {
      const pw = parseInt(getAttr(pgSz, 'w') || '11906', 10);
      const ph = parseInt(getAttr(pgSz, 'h') || '16838', 10);
      const orient = getAttr(pgSz, 'orient');
      if (orient === 'landscape' || pw > ph) pageLayout.orientation = 'landscape';
      const maxDim = Math.max(pw, ph);
      const minDim = Math.min(pw, ph);
      if (maxDim > 20000) pageLayout.size = 'A3';
      else if (Math.abs(minDim - 12240) < 300 && Math.abs(maxDim - 15840) < 300) pageLayout.size = 'Letter';
      else pageLayout.size = 'A4';
    }
    if (pgMar) {
      const toCm = (tw) => Math.max(0.5, Math.round((tw * 2.54 / 1440) * 20) / 20);
      const mTop = parseInt(getAttr(pgMar, 'top') || '1440', 10);
      const mRight = parseInt(getAttr(pgMar, 'right') || '1440', 10);
      const mBottom = parseInt(getAttr(pgMar, 'bottom') || '1440', 10);
      const mLeft = parseInt(getAttr(pgMar, 'left') || '1440', 10);
      const isNear = (a, b) => Math.abs(a - b) <= 60;
      if (isNear(mTop, 1440) && isNear(mRight, 1440) && isNear(mBottom, 1440) && isNear(mLeft, 1440)) {
        pageLayout.margins = 'normal';
        pageLayout.customMargins = null;
      } else if (isNear(mTop, 720) && isNear(mRight, 720) && isNear(mBottom, 720) && isNear(mLeft, 720)) {
        pageLayout.margins = 'narrow';
        pageLayout.customMargins = null;
      } else if (isNear(mTop, 1440) && isNear(mRight, 1080) && isNear(mBottom, 1440) && isNear(mLeft, 1080)) {
        pageLayout.margins = 'moderate';
        pageLayout.customMargins = null;
      } else if (isNear(mTop, 1440) && isNear(mRight, 2880) && isNear(mBottom, 1440) && isNear(mLeft, 2880)) {
        pageLayout.margins = 'wide';
        pageLayout.customMargins = null;
      } else {
        pageLayout.margins = 'custom';
        pageLayout.customMargins = {
          top: toCm(mTop),
          right: toCm(mRight),
          bottom: toCm(mBottom),
          left: toCm(mLeft),
        };
      }
    }
    if (colsEl) {
      const numCols = parseInt(getAttr(colsEl, 'num') || '1', 10);
      if (numCols === 2 || numCols === 3) pageLayout.columns = numCols;
    }
  }

  if (usedFootnoteIds.size > 0) {
    const fnLines = [];
    for (const id of usedFootnoteIds) {
      if (footnotesMap[id]) fnLines.push(`[^${id}]: ${footnotesMap[id]}`);
    }
    if (fnLines.length) blocks.push(fnLines.join('\n'));
  }

  return {
    markdown: blocks.join('\n\n'),
    mediaStore,
    preservedDrawings,
    originalZip: zip,
    importedStyles: customStyles,
    activeStyleKeys: Array.from(usedStyleKeys),
    docFont,
    docFontSizePt,
    pageLayout,
    sectionLayouts,
  };
}

/* ==========================================================================
   Markdown -> DOCX Writer (OOXML with Custom Styles, OMML, Images & Shapes)
   ========================================================================== */

function parseTrailingStyleAttr(line, extraStyles = null) {
  let rest = String(line || '');
  let styleKey = null;
  let align = null;
  const attrRe = /\s+\{([^}]+)\}\s*$/;
  while (true) {
    const m = rest.match(attrRe);
    if (!m) break;
    const tokens = m[1].trim().split(/\s+/);
    let consumed = false;
    for (const tok of tokens) {
      if (/^\.align-(left|center|right|justify)$/i.test(tok)) {
        align = RegExp.$1.toLowerCase();
        consumed = true;
      } else if (tok.startsWith('.')) {
        const resolved = resolveCanonicalStyleKey(tok.slice(1), extraStyles);
        if (resolved) {
          styleKey = resolved;
          consumed = true;
        }
      }
    }
    if (!consumed) break;
    rest = rest.slice(0, m.index).trimEnd();
  }
  return { text: rest, styleKey, align };
}

function parseMarkdownBlocks(md, extraStyles = null) {
  const lines = (md || '').replace(/\r\n/g, '\n').split('\n');
  const blocks = [];
  const footnotes = {};
  const linkRefs = {};

  // Pre-collect reference links [id]: url "title" and footnotes [^id]: text
  let preFence = false;
  for (let k = 0; k < lines.length; k++) {
    const tr = lines[k].trim();
    if (/^(```|~~~)/.test(tr)) { preFence = !preFence; continue; }
    if (preFence) continue;
    const fnM = tr.match(/^\[\^([^\]]+)\]:\s*(.+)$/);
    if (fnM) { footnotes[fnM[1].trim()] = fnM[2].trim(); continue; }
    const refM = tr.match(/^\[([^\]]+)\]:\s+(\S+)(?:\s+"([^"]*)")?\s*$/);
    if (refM) { linkRefs[refM[1].trim().toLowerCase()] = refM[2].replace(/^<|>$/g, ''); }
  }

  let i = 0;

  while (i < lines.length) {
    const rawLine = lines[i];
    const trimmed = rawLine.trim();

    if (!trimmed) {
      i++;
      continue;
    }

    // Hidden export style block <!-- hidden: ... --> (multi-line)
    if (/^<!--\s*hidden\b/i.test(trimmed)) {
      while (i < lines.length && !/-->/.test(lines[i])) i++;
      if (i < lines.length) i++;
      continue;
    }

    // Footnote or reference link definition line
    if (/^\[\^([^\]]+)\]:\s*(.+)$/.test(trimmed) || /^\[([^\]]+)\]:\s+\S+(?:\s+"[^"]*")?\s*$/.test(trimmed)) {
      i++;
      continue;
    }

    // Explicit page break (___ or legacy <!-- pagebreak --> / \newpage)
    if (/^(?:_{3,}|<!--\s*pagebreak\s*-->|---pagebreak---|\\newpage)$/i.test(trimmed)) {
      blocks.push({ type: 'pagebreak' });
      i++;
      continue;
    }

    // Explicit section break (***)
    if (/^\*{3,}\s*$/.test(trimmed)) {
      blocks.push({ type: 'sectionbreak' });
      i++;
      continue;
    }

    // Legacy section columns directive: <!-- columns: 1|2|3 -->
    const secColsM = trimmed.match(/^<!--\s*columns:\s*([123])\s*-->$/i);
    if (secColsM) {
      blocks.push({ type: 'section-cols', cols: Number(secColsM[1]) });
      i++;
      continue;
    }

    // Explicit [TOC] block
    if (/^\[TOC\]$/i.test(trimmed)) {
      blocks.push({ type: 'toc' });
      i++;
      continue;
    }

    // Fenced code block ```lang
    const fenceM = trimmed.match(/^```([A-Za-z0-9_-]*)\s*$/);
    if (fenceM) {
      const lang = fenceM[1] || '';
      const codeLines = [];
      i++;
      while (i < lines.length && !/^```\s*$/.test(lines[i].trim())) {
        codeLines.push(lines[i]);
        i++;
      }
      if (i < lines.length) i++;
      blocks.push({ type: 'codeblock', lang, code: codeLines.join('\n') });
      continue;
    }

    // Optional explicit HTML comment directives: <!-- style: ... --> / <!-- table-layout: ... --> / <!-- comment: ... -->
    let pendingStyleOverride = null;
    let pendingTableLayout = null;
    const pendingComments = [];
    for (let dirPass = 0; dirPass < 4 && i < lines.length; dirPass++) {
      const curDir = lines[i].trim();
      const commentStyle = curDir.match(/^<!--\s*style:\s*(.+?)\s*-->$/i);
      const commentTblLayout = curDir.match(/^<!--\s*table-layout:\s*(\{.*\})\s*-->$/i);
      const commentNote = curDir.match(/^<!--\s*comment:\s*(.+?)\s*-->$/i);
      if (commentStyle) {
        pendingStyleOverride = resolveCanonicalStyleKey(commentStyle[1], extraStyles);
        i++;
      } else if (commentTblLayout) {
        try {
          pendingTableLayout = JSON.parse(commentTblLayout[1]);
        } catch {}
        i++;
      } else if (commentNote) {
        const parts = commentNote[1].split('|').map((s) => s.trim());
        pendingComments.push(
          parts.length >= 3
            ? { author: parts[0], date: parts[1], text: parts.slice(2).join(' | ') }
            : { author: 'Revisor', date: new Date().toISOString().slice(0, 10), text: commentNote[1] }
        );
        i++;
      } else {
        break;
      }
    }
    if (i >= lines.length) break;

    const pushWithComments = (blk) => {
      if (pendingComments.length) blk.comments = pendingComments;
      blocks.push(blk);
    };

    const line = lines[i];
    const lineTrimmed = line.trim();

    // Display math block $$ ... $$
    if (lineTrimmed.startsWith('$$')) {
      if (lineTrimmed.length > 4 && lineTrimmed.endsWith('$$')) {
        blocks.push({ type: 'math-block', tex: lineTrimmed.slice(2, -2).trim() });
        i++;
        continue;
      }
      const mathLines = [];
      const firstRest = lineTrimmed.slice(2).trim();
      if (firstRest) mathLines.push(firstRest);
      i++;
      while (i < lines.length) {
        const cur = lines[i];
        const endIdx = cur.indexOf('$$');
        if (endIdx !== -1) {
          const before = cur.slice(0, endIdx).trim();
          if (before) mathLines.push(before);
          i++;
          break;
        }
        mathLines.push(cur);
        i++;
      }
      blocks.push({ type: 'math-block', tex: mathLines.join('\n').trim() });
      continue;
    }

    // Inline SVG shape block (<svg ...>...</svg>)
    if (/^<svg\b/i.test(lineTrimmed)) {
      const svgLines = [line];
      while (!/<\/svg>/i.test(svgLines[svgLines.length - 1]) && i + 1 < lines.length) {
        i++;
        svgLines.push(lines[i]);
      }
      i++;
      const svgMarkup = svgLines.join('\n');
      const shapeMatch = svgMarkup.match(/data-docx-shape=["']([^"']+)["']/i);
      blocks.push({
        type: 'svg',
        svg: svgMarkup,
        shapeId: shapeMatch ? shapeMatch[1] : null,
      });
      continue;
    }

    // Horizontal rule ---
    if (/^-{3,}\s*$/.test(lineTrimmed)) {
      blocks.push({ type: 'paragraph', styleKey: 'Normal', text: '───────────────' });
      i++;
      continue;
    }

    // 4-space or tab indented code block (when not a list item)
    if (/^(?: {4}|\t)\S/.test(line) && !/^\s*(?:[-*+]|\d+[.)])\s/.test(line)) {
      const codeLines = [];
      while (i < lines.length && (/^(?: {4}|\t)/.test(lines[i]) || lines[i].trim() === '')) {
        if (lines[i].trim() === '' && (i + 1 >= lines.length || !/^(?: {4}|\t)/.test(lines[i + 1]))) break;
        codeLines.push(lines[i].replace(/^(?: {4}|\t)/, ''));
        i++;
      }
      blocks.push({ type: 'codeblock', lang: '', code: codeLines.join('\n').trimEnd() });
      continue;
    }

    // Blockquote > ... (supports nested >> and multiline)
    if (/^>\s?/.test(lineTrimmed)) {
      const qLines = [];
      while (i < lines.length && /^>\s?/.test(lines[i].trim())) {
        qLines.push(lines[i].trim().replace(/^(?:>\s?)+/, ''));
        i++;
      }
      const { text, styleKey: attrStyle, align } = parseTrailingStyleAttr(qLines.join(' '), extraStyles);
      pushWithComments({ type: 'paragraph', styleKey: attrStyle || pendingStyleOverride || 'Normal', align, ilvl: 1, indentNonList: true, text });
      continue;
    }

    // Linked image [![alt](src)](href) or Standalone image line ![alt|width?](src "title"?) {.Imagen?}
    const linkedImgM = lineTrimmed.match(/^\[!\[([^\]]*)\]\(([^)\s]+)(?:\s+"[^"]*")?\)\]\(([^)\s]+)(?:\s+"[^"]*")?\)(?:\s+\{([^}]+)\})?$/);
    const imgOnlyMatch = !linkedImgM && lineTrimmed.match(/^!\[([^\]]*)\]\(([^)\s]+)(?:\s+"[^"]*")?\)(?:\s+\{([^}]+)\})?$/);
    if (linkedImgM || imgOnlyMatch) {
      const rawAlt = (linkedImgM ? linkedImgM[1] : imgOnlyMatch[1]) || 'Imagen';
      const altM = rawAlt.match(/^(.*?)\|(\d+)(?:x\d+)?$/);
      const rawAttrs = linkedImgM ? linkedImgM[4] : imgOnlyMatch[3];
      const { styleKey: attrStyle, align } = rawAttrs
        ? parseTrailingStyleAttr(`x {${rawAttrs}}`, extraStyles)
        : { styleKey: null, align: null };
      blocks.push({
        type: 'image',
        alt: (altM ? altM[1] : rawAlt) || 'Imagen',
        widthPx: altM ? Number(altM[2]) : null,
        src: (linkedImgM ? linkedImgM[2] : imgOnlyMatch[2]).trim(),
        align,
        styleKey: attrStyle || pendingStyleOverride || 'Imagen',
      });
      i++;
      continue;
    }

    // Markdown Table
    if (
      lineTrimmed.startsWith('|') &&
      i + 1 < lines.length &&
      /^\s*\|?[\s:|-]+\|[\s:|-]*$/.test(lines[i + 1])
    ) {
      const tableLines = [lineTrimmed];
      const sepRaw = lines[i + 1].trim();
      i += 2; // skip header + separator
      while (i < lines.length && lines[i].trim().startsWith('|')) {
        tableLines.push(lines[i].trim());
        i++;
      }
      const parseRow = (rowStr) =>
        rowStr
          .replace(/^\|/, '')
          .replace(/\|$/, '')
          .split(/(?<!\\)\|/)
          .map((c) => c.replace(/\\\|/g, '|').trim());

      const aligns = parseRow(sepRaw).map((cell) => {
        const left = cell.startsWith(':');
        const right = cell.endsWith(':');
        if (left && right) return 'center';
        if (right) return 'right';
        return 'left';
      });

      blocks.push({
        type: 'table',
        styleKey: pendingStyleOverride || 'Tabla',
        tableLayout: pendingTableLayout,
        aligns,
        rows: tableLines.map(parseRow),
      });
      continue;
    }

    // Setext heading: line followed by === (H1) or --- (H2)
    if (i + 1 < lines.length && /^(?:={2,}|-{2,})\s*$/.test(lines[i + 1].trim()) && !lineTrimmed.startsWith('#') && !lineTrimmed.startsWith('|')) {
      const lvl = lines[i + 1].trim().startsWith('=') ? 1 : 2;
      const { text, styleKey: attrStyle, align } = parseTrailingStyleAttr(lineTrimmed, extraStyles);
      pushWithComments({
        type: 'paragraph',
        styleKey: attrStyle || pendingStyleOverride || `Titulo${lvl}`,
        align,
        ilvl: lvl - 1,
        text,
      });
      i += 2;
      continue;
    }

    // Heading (# .. ######), upgrading # 1., ## 1.1., ### 1.1.1. automatically to numbered Word heading styles
    const headingMatch = lineTrimmed.match(/^(#{1,6})\s+(.+)$/);
    if (headingMatch) {
      const level = headingMatch[1].length;
      const { text, styleKey: attrStyle, align } = parseTrailingStyleAttr(headingMatch[2], extraStyles);
      const numParsed = level <= 4 ? parseNumberedHeadingPrefix(text) : null;
      const canUpgradeToNumbered = Boolean(numParsed) && (!attrStyle || /^Titulo[1-4]$/.test(attrStyle));
      const styleKey = canUpgradeToNumbered
        ? `Titulo${level}-Num`
        : attrStyle || pendingStyleOverride || `Titulo${level}`;
      pushWithComments({
        type: 'paragraph',
        styleKey,
        align,
        ilvl: level - 1,
        outlineNums: numParsed ? numParsed.segments : null,
        text: numParsed && styleKey.endsWith('-Num') ? numParsed.rest : text,
      });
      i++;
      continue;
    }

    // Checklist / Task list item (- [ ] / - [x])
    const taskMatch = line.match(/^(\s*)[-*+]\s+\[([ xX])\]\s+(.*)$/);
    if (taskMatch) {
      const ilvl = Math.min(3, Math.floor(taskMatch[1].length / 2));
      const checked = taskMatch[2].toLowerCase() === 'x';
      const { text, styleKey: attrStyle, align } = parseTrailingStyleAttr(taskMatch[3], extraStyles);
      blocks.push({
        type: 'paragraph',
        styleKey: attrStyle || pendingStyleOverride || 'Normal',
        align,
        ilvl,
        indentNonList: ilvl > 0,
        text: `${checked ? '☑' : '☐'} ${text}`,
      });
      i++;
      continue;
    }

    // Bullet list item
    const bulletMatch = line.match(/^(\s*)[-*+]\s+(.+)$/);
    if (bulletMatch) {
      const ilvl = Math.min(3, Math.floor(bulletMatch[1].length / 2));
      const { text, styleKey: attrStyle, align } = parseTrailingStyleAttr(bulletMatch[2], extraStyles);
      pushWithComments({
        type: 'paragraph',
        styleKey: attrStyle || pendingStyleOverride || 'Parrafo-lista',
        align,
        ilvl,
        text,
      });
      i++;
      continue;
    }

    // Numbered list item
    const numMatch = line.match(/^(\s*)\d+[.)]\s+(.+)$/);
    if (numMatch) {
      const ilvl = Math.min(3, Math.floor(numMatch[1].length / 2));
      const { text, styleKey: attrStyle, align } = parseTrailingStyleAttr(numMatch[2], extraStyles);
      pushWithComments({
        type: 'paragraph',
        styleKey: attrStyle || pendingStyleOverride || 'Parrafo-numerado',
        align,
        ilvl,
        text,
      });
      i++;
      continue;
    }

    // Regular paragraph (consume consecutive non-empty plain lines unless next starts another construct)
    const paraLines = [{ raw: line, trimmed: lineTrimmed }];
    i++;
    while (i < lines.length) {
      const next = lines[i].trim();
      if (
        !next ||
        next.startsWith('#') ||
        next.startsWith('$$') ||
        next.startsWith('|') ||
        /^<svg\b/i.test(next) ||
        /^!\[/.test(next) ||
        /^[-*+]\s+/.test(next) ||
        /^\d+[.)]\s+/.test(next) ||
        /^(-{3,}|_{3,}|\*{3,}|={2,})\s*$/.test(next) ||
        /^<!--\s*(?:style|pagebreak|columns|comment|table-layout|hidden):?/i.test(next) ||
        /^```/.test(next) ||
        /^\[TOC\]$/i.test(next) ||
        /^\[\^[^\]]+\]:\s+/.test(next)
      ) {
        break;
      }
      paraLines.push({ raw: lines[i], trimmed: next });
      i++;
    }

    const joined = paraLines.reduce((acc, pl, idx) => {
      const hasBr = idx < paraLines.length - 1 && / {2,}$/.test(pl.raw);
      return idx === 0 ? `${pl.trimmed}${hasBr ? '<br>' : ''}` : `${acc}${acc.endsWith('<br>') ? '' : ' '}${pl.trimmed}${hasBr ? '<br>' : ''}`;
    }, '');
    const { text, styleKey: attrStyle, align } = parseTrailingStyleAttr(joined, extraStyles);
    const leadingIndent = Math.min(3, Math.floor(((line.match(/^(\s*)/)?.[1] || '').length) / 2));
    pushWithComments({
      type: 'paragraph',
      styleKey: attrStyle || pendingStyleOverride || 'Normal',
      align,
      ilvl: leadingIndent,
      indentNonList: leadingIndent > 0,
      text,
    });
  }

  blocks.footnotes = footnotes;
  blocks.linkRefs = linkRefs;
  return blocks;
}

function parseInlineSpanStyleAttr(styleRaw) {
  const res = { colorHex: null, fontFamily: null, fontSizePt: null };
  for (const decl of String(styleRaw || '').split(';')) {
    const colon = decl.indexOf(':');
    if (colon === -1) continue;
    const prop = decl.slice(0, colon).trim().toLowerCase();
    const val = decl.slice(colon + 1).trim();
    if (!val) continue;
    if (prop === 'color') {
      const v = val.toLowerCase();
      if (v === 'red' || v === '#dc2626' || v === '#ef4444' || v === '#ff0000') res.colorHex = 'DC2626';
      else if (v === 'green' || v === '#15803d' || v === '#22c55e' || v === '#008000') res.colorHex = '15803D';
      else {
        const m = v.match(/^#([0-9a-f]{6})$/i);
        if (m) res.colorHex = m[1].toUpperCase();
      }
    } else if (prop === 'font-family') {
      const cleanFont = val.split(',')[0].replace(/^['"]|['"]$/g, '').trim();
      if (cleanFont && /^[A-Za-z0-9 _-]+$/.test(cleanFont)) res.fontFamily = cleanFont;
    } else if (prop === 'font-size') {
      const mPt = val.match(/^(\d+(?:\.\d+)?)\s*pt$/i);
      const mPx = val.match(/^(\d+(?:\.\d+)?)\s*px$/i);
      const pt = mPt ? parseFloat(mPt[1]) : mPx ? parseFloat(mPx[1]) * 0.75 : NaN;
      if (Number.isFinite(pt) && pt >= 6 && pt <= 72) res.fontSizePt = pt;
    }
  }
  return res;
}

function buildInlineRunsXml(text, runColorHex = null, fnCtx = null) {
  // Split by <span style="...">...</span> supporting color, font-family, and font-size
  const spanRegex = /<span\s+style=["']([^"']+)["']\s*>([\s\S]*?)<\/span>/gi;
  const tokenRegex = /(\\([\\`*_{}[\]()#+\-.!|$<>~])|\[\^[^\]\n]+\]|\$[^\n$]+?\$|<u>[\s\S]*?<\/u>|<sub>[\s\S]*?<\/sub>|<sup>[\s\S]*?<\/sup>|<br\s*\/?>|<https?:\/\/[^>\s]+>|<[^\s@<>]+@[^\s@<>]+\.[^\s@<>]+>|\[[^\]\n]+\]\([^)\n]+\)|\[[^\]\n]+\]\[[^\]\n]+\]|~~[^~\n]+?~~|``[\s\S]+?``|\*\*\*[^*]+?\*\*\*|___[^_]+?___|\*\*_[^_]+?_\*\*|__\*[^*]+?\*__|\*\*[^*]+?\*\*|__[^_]+?__|(?<![\w\\])\*[^*\n]+?\*(?!\w)|(?<![\w\\])_[^_\n]+?_(?!\w)|`[^`\n]+?`)/gi;
  let xml = '';

  const emitChunk = (chunkText, overrideStyle = null) => {
    const activeColor = overrideStyle?.colorHex || runColorHex;
    const activeFont = overrideStyle?.fontFamily || null;
    const activeSizePt = overrideStyle?.fontSizePt || null;
    const pushTextRun = (
      str,
      { bold = false, italic = false, underline = false, strike = false, sub = false, sup = false, code = false } = {}
    ) => {
      if (!str) return;
      // Strict ECMA-376 CT_RPr sequence: rFonts -> b -> i -> strike -> color -> sz -> szCs -> u -> vertAlign
      const rPrParts = [];
      if (code) {
        rPrParts.push('<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/>');
      } else if (activeFont) {
        const fEsc = escapeXml(activeFont);
        rPrParts.push(`<w:rFonts w:ascii="${fEsc}" w:hAnsi="${fEsc}" w:cs="${fEsc}"/>`);
      }
      if (bold) rPrParts.push('<w:b/>');
      if (italic) rPrParts.push('<w:i/>');
      if (strike) rPrParts.push('<w:strike/>');
      if (activeColor) rPrParts.push(`<w:color w:val="${activeColor}"/>`);
      if (activeSizePt) {
        const halfPt = Math.round(activeSizePt * 2);
        rPrParts.push(`<w:sz w:val="${halfPt}"/><w:szCs w:val="${halfPt}"/>`);
      }
      if (underline) rPrParts.push('<w:u w:val="single"/>');
      if (sub) rPrParts.push('<w:vertAlign w:val="subscript"/>');
      if (sup) rPrParts.push('<w:vertAlign w:val="superscript"/>');
      const rPr = rPrParts.length ? `<w:rPr>${rPrParts.join('')}</w:rPr>` : '';
      xml += `<w:r>${rPr}<w:t xml:space="preserve">${escapeXml(str)}</w:t></w:r>`;
    };

    const emitHyperlinkRun = (label, rawUrl) => {
      const cleanLabel = String(label || rawUrl || '');
      const cleanUrl = String(rawUrl || '').trim();
      if (fnCtx?.addHyperlink && /^(https?:\/\/|mailto:|#)/i.test(cleanUrl)) {
        const rId = fnCtx.addHyperlink(cleanUrl);
        const rPr = `<w:rPr><w:color w:val="1D4ED8"/><w:u w:val="single"/></w:rPr>`;
        xml += `<w:hyperlink r:id="${rId}" w:history="1"><w:r>${rPr}<w:t xml:space="preserve">${escapeXml(cleanLabel)}</w:t></w:r></w:hyperlink>`;
      } else {
        pushTextRun(cleanLabel, { underline: true });
      }
    };

    let lastIndex = 0;
    for (const match of chunkText.matchAll(tokenRegex)) {
      if (match.index > lastIndex) {
        pushTextRun(chunkText.slice(lastIndex, match.index));
      }
      const tok = match[0];
      if (tok.startsWith('\\') && tok.length === 2) {
        pushTextRun(tok[1]);
      } else if (/^<br\s*\/?>$/i.test(tok)) {
        xml += '<w:r><w:br/></w:r>';
      } else if (/^<https?:\/\/[^>\s]+>$/i.test(tok)) {
        const u = tok.slice(1, -1);
        emitHyperlinkRun(u, u);
      } else if (/^<[^\s@<>]+@[^\s@<>]+\.[^\s@<>]+>$/i.test(tok)) {
        const em = tok.slice(1, -1);
        emitHyperlinkRun(em, `mailto:${em}`);
      } else if (tok.startsWith('[^') && tok.endsWith(']')) {
        const key = tok.slice(2, -1).trim();
        if (fnCtx && fnCtx.defs[key]) {
          let numId = fnCtx.idMap[key];
          if (!numId) {
            numId = fnCtx.nextId++;
            fnCtx.idMap[key] = numId;
            fnCtx.ordered.push({ id: numId, text: fnCtx.defs[key] });
          }
          xml += `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${numId}"/></w:r>`;
        } else {
          pushTextRun(tok, { sup: true });
        }
      } else if (tok.startsWith('[') && /\]\([^)]+\)$/.test(tok)) {
        const lm = tok.match(/^\[([^\]]+)\]\(([^)\s]+)(?:\s+"[^"]*")?\)$/);
        if (lm) emitHyperlinkRun(lm[1], lm[2]);
        else pushTextRun(tok, { underline: true });
      } else if (tok.startsWith('[') && /\]\[[^\]]+\]$/.test(tok)) {
        const rm = tok.match(/^\[([^\]]+)\]\[([^\]]+)\]$/);
        const resolvedRef = rm ? fnCtx?.linkRefs?.[rm[2].trim().toLowerCase()] : null;
        if (rm && resolvedRef) emitHyperlinkRun(rm[1], resolvedRef);
        else pushTextRun(rm ? rm[1] : tok, { underline: true });
      } else if (tok.startsWith('$') && tok.endsWith('$')) {
        xml += latexToOmmlXml(tok.slice(1, -1), false);
      } else if (/^<u>[\s\S]*<\/u>$/i.test(tok)) {
        const innerU = tok.slice(3, -4);
        const boldU = innerU.startsWith('**') && innerU.endsWith('**');
        const cleanU = boldU ? innerU.slice(2, -2) : innerU;
        pushTextRun(cleanU, { bold: boldU, underline: true });
      } else if (/^<sub>[\s\S]*<\/sub>$/i.test(tok)) {
        pushTextRun(tok.slice(5, -6), { sub: true });
      } else if (/^<sup>[\s\S]*<\/sup>$/i.test(tok)) {
        pushTextRun(tok.slice(5, -6), { sup: true });
      } else if (tok.startsWith('~~') && tok.endsWith('~~')) {
        pushTextRun(tok.slice(2, -2), { strike: true });
      } else if ((tok.startsWith('***') && tok.endsWith('***')) || (tok.startsWith('___') && tok.endsWith('___')) || (tok.startsWith('**_') && tok.endsWith('_**')) || (tok.startsWith('__*') && tok.endsWith('*__'))) {
        pushTextRun(tok.slice(3, -3), { bold: true, italic: true });
      } else if ((tok.startsWith('**') && tok.endsWith('**')) || (tok.startsWith('__') && tok.endsWith('__'))) {
        pushTextRun(tok.slice(2, -2), { bold: true });
      } else if ((tok.startsWith('*') && tok.endsWith('*')) || (tok.startsWith('_') && tok.endsWith('_'))) {
        pushTextRun(tok.slice(1, -1), { italic: true });
      } else if (tok.startsWith('``') && tok.endsWith('``')) {
        pushTextRun(tok.slice(2, -2).trim(), { code: true });
      } else if (tok.startsWith('`') && tok.endsWith('`')) {
        pushTextRun(tok.slice(1, -1), { code: true });
      }
      lastIndex = match.index + tok.length;
    }
    if (lastIndex < chunkText.length) {
      pushTextRun(chunkText.slice(lastIndex));
    }
  };

  let outerLast = 0;
  for (const sm of text.matchAll(spanRegex)) {
    if (sm.index > outerLast) {
      emitChunk(text.slice(outerLast, sm.index), null);
    }
    emitChunk(sm[2], parseInlineSpanStyleAttr(sm[1]));
    outerLast = sm.index + sm[0].length;
  }
  if (outerLast < text.length) {
    emitChunk(text.slice(outerLast), null);
  }

  return xml || '<w:r><w:t xml:space="preserve"></w:t></w:r>';
}

function buildStylesXml(stylesList = WORD_STYLES, { baseFontFamily = 'Calibri', baseFontSizePt = 11 } = {}) {
  const list = Array.isArray(stylesList) && stylesList.length ? stylesList : WORD_STYLES;
  const safeBaseFont = escapeXml(
    /^[A-Za-z0-9 _-]+$/.test(baseFontFamily || '') ? baseFontFamily : 'Calibri'
  );
  const safeBaseHalfPt = Math.max(12, Math.min(144, Math.round((Number(baseFontSizePt) || 11) * 2)));
  const styleDefs = list.map((st) => {
    if (st.kind === 'table') {
      return `
  <w:style w:type="table" w:styleId="${st.wordStyleId}">
    <w:name w:val="${escapeXml(st.wordName)}"/>
    <w:basedOn w:val="TableNormal"/>
    <w:qFormat/>
    <w:tblPr>
      <w:tblBorders>
        <w:top w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>
        <w:left w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>
        <w:bottom w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>
        <w:right w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>
        <w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
        <w:insideV w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>
      </w:tblBorders>
      <w:tblCellMar>
        <w:top w:w="90" w:type="dxa"/>
        <w:left w:w="120" w:type="dxa"/>
        <w:bottom w:w="90" w:type="dxa"/>
        <w:right w:w="120" w:type="dxa"/>
      </w:tblCellMar>
    </w:tblPr>
  </w:style>`;
    }

    const basedOn = st.basedOn ? `<w:basedOn w:val="${st.basedOn}"/>` : '';
    const isHeading = st.kind === 'heading';
    const sizes = { Titulo: 44, Titulo1: 32, Titulo2: 26, Titulo3: 23, Titulo4: 22, Titulo5: 20, Titulo6: 19 };
    const sz = st.sizePt ? Math.round(st.sizePt * 2) : sizes[st.wordStyleId] || (st.kind === 'caption' ? 19 : safeBaseHalfPt);
    const bold = st.bold !== undefined ? (st.bold ? '<w:b/>' : '') : isHeading ? '<w:b/>' : '';
    const italic = st.italic !== undefined ? (st.italic ? '<w:i/>' : '') : st.kind === 'caption' ? '<w:i/>' : '';
    const rFontXml =
      st.fontFamily && /^[A-Za-z0-9 _-]+$/.test(st.fontFamily)
        ? `<w:rFonts w:ascii="${escapeXml(st.fontFamily)}" w:hAnsi="${escapeXml(st.fontFamily)}" w:cs="${escapeXml(st.fontFamily)}"/>`
        : '';
    const colorHex = String(st.color || '111827').replace('#', '').toUpperCase();
    const jc = st.key === 'Titulo' || st.key === 'Imagen' || st.key === 'Pie-de-Imagen' || st.key === 'Pie-de-Tabla'
      ? '<w:jc w:val="center"/>'
      : '';
    const numPr =
      st.kind === 'list-bullet'
        ? '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
        : st.kind === 'list-num'
          ? '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>'
          : st.numberedHeading
            ? `<w:numPr><w:ilvl w:val="${Math.max(0, (st.level || 1) - 1)}"/><w:numId w:val="3"/></w:numPr>`
            : '';
    const outline =
      st.level >= 1 ? `<w:outlineLvl w:val="${st.level - 1}"/>` : '';
    const spacing =
      st.key === 'Titulo'
        ? '<w:spacing w:before="120" w:after="240"/>'
        : isHeading
          ? '<w:spacing w:before="240" w:after="100"/>'
          : '<w:spacing w:before="40" w:after="120" w:line="276" w:lineRule="auto"/>';

    return `
  <w:style w:type="paragraph" ${st.key === 'Normal' ? 'w:default="1"' : ''} w:styleId="${st.wordStyleId}">
    <w:name w:val="${escapeXml(st.wordName)}"/>
    ${basedOn}
    <w:qFormat/>
    <w:pPr>${numPr}${spacing}${jc}${outline}</w:pPr>
    <w:rPr>${rFontXml}${bold}${italic}<w:color w:val="${colorHex}"/><w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/></w:rPr>
  </w:style>`;
  }).join('\n');

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="${W_NS}">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="${safeBaseFont}" w:hAnsi="${safeBaseFont}" w:cs="${safeBaseFont}"/>
        <w:sz w:val="${safeBaseHalfPt}"/>
        <w:szCs w:val="${safeBaseHalfPt}"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
  <w:style w:type="table" w:default="1" w:styleId="TableNormal">
    <w:name w:val="Normal Table"/>
  </w:style>
  ${styleDefs}
</w:styles>`;
}

function buildNumberingXml(extraHeadingNums = []) {
  const levelsBullet = [0, 1, 2, 3]
    .map(
      (lvl) => `
    <w:lvl w:ilvl="${lvl}">
      <w:start w:val="1"/>
      <w:numFmt w:val="bullet"/>
      <w:lvlText w:val="${lvl % 2 === 0 ? '•' : '◦'}"/>
      <w:lvlJc w:val="left"/>
      <w:pPr><w:ind w:left="${720 * (lvl + 1)}" w:hanging="360"/></w:pPr>
    </w:lvl>`
    )
    .join('');

  const levelsNum = [0, 1, 2, 3]
    .map(
      (lvl) => `
    <w:lvl w:ilvl="${lvl}">
      <w:start w:val="1"/>
      <w:numFmt w:val="decimal"/>
      <w:lvlText w:val="%${lvl + 1}."/>
      <w:lvlJc w:val="left"/>
      <w:pPr><w:ind w:left="${720 * (lvl + 1)}" w:hanging="360"/></w:pPr>
    </w:lvl>`
    )
    .join('');

  const levelsHeadings = [0, 1, 2, 3]
    .map((lvl) => {
      const lvlText = `${Array.from({ length: lvl + 1 }, (_, k) => `%${k + 1}`).join('.')}.`;
      return `
    <w:lvl w:ilvl="${lvl}">
      <w:start w:val="1"/>
      <w:numFmt w:val="decimal"/>
      <w:pStyle w:val="Titulo${lvl + 1}Num"/>
      <w:suff w:val="space"/>
      <w:lvlText w:val="${lvlText}"/>
      <w:lvlJc w:val="left"/>
    </w:lvl>`;
    })
    .join('');

  const extraNumsXml = extraHeadingNums
    .map((ov) => {
      const lvlOverrides = ov.overrides
        .map(
          (item) =>
            `<w:lvlOverride w:ilvl="${item.ilvl}"><w:startOverride w:val="${item.start}"/></w:lvlOverride>`
        )
        .join('');
      return `  <w:num w:numId="${ov.numId}"><w:abstractNumId w:val="3"/>${lvlOverrides}</w:num>`;
    })
    .join('\n');

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="${W_NS}">
  <w:abstractNum w:abstractNumId="1">${levelsBullet}</w:abstractNum>
  <w:abstractNum w:abstractNumId="2">${levelsNum}</w:abstractNum>
  <w:abstractNum w:abstractNumId="3">
    <w:multiLevelType w:val="multilevel"/>${levelsHeadings}
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
  <w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>
  <w:num w:numId="3"><w:abstractNumId w:val="3"/></w:num>
${extraNumsXml}
</w:numbering>`;
}

function buildImageDrawingXml(rId, docPrId, name, widthPx, heightPx, rIdSvg = null) {
  const cx = Math.min(5800000, Math.max(91440, Math.round(widthPx * EMU_PER_PX)));
  const cy = Math.min(7200000, Math.max(91440, Math.round(heightPx * EMU_PER_PX)));
  const svgExtXml = rIdSvg
    ? `<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="${ASVG_NS}" r:embed="${rIdSvg}"/></a:ext></a:extLst>`
    : '';
  return `<w:drawing>
    <wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="${WP_NS}">
      <wp:extent cx="${cx}" cy="${cy}"/>
      <wp:docPr id="${docPrId}" name="${escapeXml(name)}"/>
      <a:graphic xmlns:a="${A_NS}">
        <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
          <pic:pic xmlns:pic="${PIC_NS}">
            <pic:nvPicPr>
              <pic:cNvPr id="${docPrId}" name="${escapeXml(name)}"/>
              <pic:cNvPicPr/>
            </pic:nvPicPr>
            <pic:blipFill>
              <a:blip r:embed="${rId}" xmlns:r="${R_NS}">${svgExtXml}</a:blip>
              <a:stretch><a:fillRect/></a:stretch>
            </pic:blipFill>
            <pic:spPr>
              <a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>
              <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
            </pic:spPr>
          </pic:pic>
        </a:graphicData>
      </a:graphic>
    </wp:inline>
  </w:drawing>`;
}

function getImageDimensionsFromBytes(bytes, ext) {
  return new Promise((resolve) => {
    const dataUrl = readUint8ArrayToDataUrl(bytes, ext);
    const img = new Image();
    img.onload = () => resolve({ width: img.naturalWidth || 320, height: img.naturalHeight || 180 });
    img.onerror = () => resolve({ width: 320, height: 180 });
    img.src = dataUrl;
  });
}

function dataUrlToUint8Array(dataUrl) {
  const [meta, b64] = dataUrl.split(',');
  const mimeMatch = meta.match(/data:image\/([a-zA-Z0-9+]+);/);
  const ext = (mimeMatch ? mimeMatch[1] : 'png').replace('svg+xml', 'svg').replace('jpeg', 'jpg');
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return { bytes, ext };
}

export async function buildDocxFromMarkdown(
  markdown,
  {
    mediaStore = {},
    preservedDrawings = {},
    styles = null,
    baseFontFamily = 'Calibri',
    baseFontSizePt = 11,
    pageLayout = null,
    sectionLayouts = null,
  } = {}
) {
  const JSZip = window.JSZip;
  if (!JSZip) throw new Error('JSZip no está disponible.');
  await ensureMml2OmmlLoaded();

  const effectiveStyles = Array.isArray(styles) && styles.length ? styles : WORD_STYLES;
  const styleMap = Object.fromEntries(effectiveStyles.map((s) => [s.key, s]));

  const zip = new JSZip();
  const blocks = parseMarkdownBlocks(markdown, effectiveStyles);
  const rels = [
    { id: 'rIdStyles', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles', target: 'styles.xml' },
    { id: 'rIdNumbering', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering', target: 'numbering.xml' },
  ];
  const mediaExts = new Set(['png']);
  let relSeq = 1;
  const linkRelCache = {};
  const fnCtx = {
    defs: blocks.footnotes || {},
    linkRefs: blocks.linkRefs || {},
    idMap: {},
    ordered: [],
    nextId: 1,
    addHyperlink: (url) => {
      if (linkRelCache[url]) return linkRelCache[url];
      const rId = `rIdLink${relSeq++}`;
      linkRelCache[url] = rId;
      rels.push({
        id: rId,
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
        target: url,
        external: true,
      });
      return rId;
    },
  };
  const commentsOut = [];
  let nextCommentId = 1;

  const layout = {
    size: pageLayout?.size || 'A4',
    orientation: pageLayout?.orientation || 'portrait',
    margins: pageLayout?.margins || 'normal',
    columns: Number(pageLayout?.columns) || 1,
    header: String(pageLayout?.header || '').trim(),
    footer: String(pageLayout?.footer || '').trim(),
    firstPageDifferent: Boolean(pageLayout?.firstPageDifferent),
    evenOddDifferent: Boolean(pageLayout?.evenOddDifferent),
    headerFirst: String(pageLayout?.headerFirst || '').trim(),
    footerFirst: String(pageLayout?.footerFirst || '').trim(),
    headerEven: String(pageLayout?.headerEven || '').trim(),
    footerEven: String(pageLayout?.footerEven || '').trim(),
  };

  const pageDimsTwips = {
    A4: { w: 11906, h: 16838 },
    Letter: { w: 12240, h: 15840 },
    A3: { w: 16838, h: 23811 },
  };
  const baseDim = pageDimsTwips[layout.size] || pageDimsTwips.A4;
  const pgW = layout.orientation === 'landscape' ? baseDim.h : baseDim.w;
  const pgH = layout.orientation === 'landscape' ? baseDim.w : baseDim.h;
  const orientAttr = layout.orientation === 'landscape' ? ' w:orient="landscape"' : '';
  const marSpecsTwips = {
    normal: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
    narrow: { top: 720, right: 720, bottom: 720, left: 720 },
    moderate: { top: 1440, right: 1080, bottom: 1440, left: 1080 },
    wide: { top: 1440, right: 2880, bottom: 1440, left: 2880 },
  };
  const cmToTwips = (cm) => Math.max(280, Math.round((Number(cm) || 2.54) * 1440 / 2.54));
  const mar =
    layout.margins === 'custom' && pageLayout?.customMargins
      ? {
          top: cmToTwips(pageLayout.customMargins.top),
          right: cmToTwips(pageLayout.customMargins.right),
          bottom: cmToTwips(pageLayout.customMargins.bottom),
          left: cmToTwips(pageLayout.customMargins.left),
        }
      : marSpecsTwips[layout.margins] || marSpecsTwips.normal;

  let activeSectionIdx = 0;
  let activeSectionCols = layout.columns;
  const resolveSectProps = (secIdx) => {
    const sl = sectionLayouts && sectionLayouts[secIdx] ? sectionLayouts[secIdx] : null;
    const sSize = sl?.size || layout.size;
    const sOrient = sl?.orientation || layout.orientation;
    const sMarKey = sl?.margins || layout.margins;
    const sCustom = sl?.customMargins || pageLayout?.customMargins;
    const sCols = Number(sl?.columns) || activeSectionCols || layout.columns || 1;
    const bDim = pageDimsTwips[sSize] || pageDimsTwips.A4;
    const sw = sOrient === 'landscape' ? bDim.h : bDim.w;
    const sh = sOrient === 'landscape' ? bDim.w : bDim.h;
    const sOrientAttr = sOrient === 'landscape' ? ' w:orient="landscape"' : '';
    const sMar =
      sMarKey === 'custom' && sCustom
        ? { top: cmToTwips(sCustom.top), right: cmToTwips(sCustom.right), bottom: cmToTwips(sCustom.bottom), left: cmToTwips(sCustom.left) }
        : marSpecsTwips[sMarKey] || mar;
    return { sw, sh, sOrientAttr, sMar, sCols };
  };
  const buildSectPrXml = (colsCountOrIdx, includeChrome = false, hdrRef = '', ftrRef = '', isIdx = false) => {
    const sp = isIdx ? resolveSectProps(colsCountOrIdx) : { sw: pgW, sh: pgH, sOrientAttr: orientAttr, sMar: mar, sCols: colsCountOrIdx };
    const cXml = sp.sCols > 1 ? `<w:cols w:num="${Math.min(3, Math.max(2, sp.sCols))}" w:space="720"/>` : '';
    const typXml = includeChrome ? '' : '<w:type w:val="nextPage"/>';
    const titlePgXml = includeChrome && layout.firstPageDifferent ? '<w:titlePg/>' : '';
    return `<w:sectPr>${includeChrome ? `${hdrRef}${ftrRef}` : ''}${typXml}<w:pgSz w:w="${sp.sw}" w:h="${sp.sh}"${sp.sOrientAttr}/><w:pgMar w:top="${sp.sMar.top}" w:right="${sp.sMar.right}" w:bottom="${sp.sMar.bottom}" w:left="${sp.sMar.left}"/>${cXml}${titlePgXml}</w:sectPr>`;
  };
  let docPrSeq = 1;
  let bodyXml = '';
  const headingCounters = [0, 0, 0, 0];
  let activeHeadingNumId = 3;
  let nextHeadingNumId = 10;
  const extraHeadingNums = [];

  for (const blk of blocks) {
    if (blk.type === 'pagebreak') {
      bodyXml += '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
      continue;
    }

    if (blk.type === 'sectionbreak') {
      bodyXml += `<w:p><w:pPr>${buildSectPrXml(activeSectionIdx, false, '', '', true)}</w:pPr></w:p>`;
      activeSectionIdx += 1;
      continue;
    }

    if (blk.type === 'section-cols') {
      bodyXml += `<w:p><w:pPr>${buildSectPrXml(activeSectionCols, false)}</w:pPr></w:p>`;
      activeSectionCols = blk.cols;
      continue;
    }

    if (blk.type === 'toc') {
      const tocHeadings = blocks.filter((b) => b.type === 'paragraph' && /^Titulo[1-3]/.test(b.styleKey));
      bodyXml += `<w:p><w:pPr><w:pStyle w:val="Titulo2"/></w:pPr><w:r><w:t>Tabla de Contenidos</w:t></w:r></w:p>`;
      bodyXml += `<w:p><w:fldSimple w:instr='TOC \\o "1-3" \\h \\z \\u'/></w:p>`;
      for (const th of tocHeadings) {
        const ind = th.styleKey.includes('2') ? 360 : th.styleKey.includes('3') ? 720 : 0;
        bodyXml += `<w:p><w:pPr><w:pStyle w:val="Normal"/><w:ind w:left="${ind}"/></w:pPr><w:r><w:color w:val="1E3A8A"/><w:t xml:space="preserve">${escapeXml(th.text)}</w:t></w:r></w:p>`;
      }
      continue;
    }

    if (blk.type === 'codeblock') {
      const codeLines = String(blk.code || '').split('\n');
      for (const cl of codeLines) {
        bodyXml += `<w:p><w:pPr><w:pStyle w:val="Normal"/><w:shd w:val="clear" w:color="auto" w:fill="F1F5F9"/><w:spacing w:before="20" w:after="20"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/><w:sz w:val="19"/></w:rPr><w:t xml:space="preserve">${escapeXml(cl || ' ')}</w:t></w:r></w:p>`;
      }
      continue;
    }
    if (blk.type === 'math-block') {
      const omml = latexToOmmlXml(blk.tex, true);
      bodyXml += `<w:p><w:pPr><w:pStyle w:val="Normal"/><w:jc w:val="center"/></w:pPr>${omml}</w:p>`;
      continue;
    }

    if (blk.type === 'svg') {
      const preserved = blk.shapeId && preservedDrawings[blk.shapeId];
      const canReusePreserved =
        preserved &&
        preserved.svg.trim() === blk.svg.trim() &&
        !/r:(embed|id)\s*=/i.test(preserved.xml) &&
        (!/<wps:wsp\b/i.test(preserved.xml) || /<wps:bodyPr\b/i.test(preserved.xml));
      if (canReusePreserved) {
        bodyXml += `<w:p><w:pPr><w:pStyle w:val="Imagen"/></w:pPr><w:r>${preserved.xml}</w:r></w:p>`;
        continue;
      }
      const nativeDrawing = svgToDrawingMlShapeXml(blk.svg, docPrSeq++);
      if (nativeDrawing) {
        bodyXml += `<w:p><w:pPr><w:pStyle w:val="Imagen"/></w:pPr><w:r>${nativeDrawing}</w:r></w:p>`;
        continue;
      }
      const { bytes, width, height } = await svgMarkupToPngBytes(blk.svg);
      const rIdPng = `rIdImg${relSeq++}`;
      const pngName = `shape_${relSeq}.png`;
      zip.file(`word/media/${pngName}`, bytes);
      rels.push({
        id: rIdPng,
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
        target: `media/${pngName}`,
      });
      const rIdSvg = `rIdImg${relSeq++}`;
      const svgName = `shape_${relSeq}.svg`;
      const svgClean = /xmlns=/.test(blk.svg)
        ? blk.svg
        : blk.svg.replace(/<svg\b/i, '<svg xmlns="http://www.w3.org/2000/svg"');
      zip.file(`word/media/${svgName}`, svgClean);
      mediaExts.add('svg');
      rels.push({
        id: rIdSvg,
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
        target: `media/${svgName}`,
      });
      bodyXml += `<w:p><w:pPr><w:pStyle w:val="Imagen"/></w:pPr><w:r>${buildImageDrawingXml(rIdPng, docPrSeq++, pngName, width, height, rIdSvg)}</w:r></w:p>`;
      continue;
    }

    if (blk.type === 'image') {
      let bytes = null;
      let ext = 'png';
      if (blk.src.startsWith('data:image/')) {
        const parsed = dataUrlToUint8Array(blk.src);
        bytes = parsed.bytes;
        ext = parsed.ext;
      } else if (mediaStore[blk.src]) {
        bytes = mediaStore[blk.src].bytes;
        ext = mediaStore[blk.src].ext || 'png';
      }

      if (bytes) {
        if (ext === 'svg') {
          const svgText = new TextDecoder().decode(bytes);
          const png = await svgMarkupToPngBytes(svgText);
          bytes = png.bytes;
          ext = 'png';
        }
        mediaExts.add(ext);
        const rId = `rIdImg${relSeq++}`;
        const filename = `image_${relSeq}.${ext}`;
        const dims = await getImageDimensionsFromBytes(bytes, ext);
        zip.file(`word/media/${filename}`, bytes);
        rels.push({
          id: rId,
          type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
          target: `media/${filename}`,
        });
        const st = styleMap[blk.styleKey] || styleMap.Imagen || STYLE_BY_KEY.Imagen;
        const targetW = blk.widthPx ? Math.min(580, Math.max(32, blk.widthPx)) : Math.min(560, dims.width);
        const targetH = Math.round((targetW / Math.max(1, dims.width)) * dims.height);
        bodyXml += `<w:p><w:pPr><w:pStyle w:val="${st.wordStyleId}"/></w:pPr><w:r>${buildImageDrawingXml(rId, docPrSeq++, blk.alt || filename, targetW, Math.min(680, targetH))}</w:r></w:p>`;
      } else {
        bodyXml += `<w:p><w:pPr><w:pStyle w:val="Imagen"/></w:pPr><w:r><w:t>[Imagen no encontrada: ${escapeXml(blk.src)}]</w:t></w:r></w:p>`;
      }
      continue;
    }

    if (blk.type === 'table') {
      const colCount = Math.max(...blk.rows.map((r) => r.length), 1);
      const tblLay = blk.tableLayout || {};
      const fitMode = tblLay.fit || 'window';
      const customCols = Array.isArray(tblLay.cols) && tblLay.cols.length === colCount
        ? tblLay.cols.map((px) => Math.max(600, Math.round((Number(px) || 120) * 15)))
        : null;
      const defaultColW = Math.floor(9000 / colCount);
      const colWidthsTwips = customCols || Array(colCount).fill(defaultColW);
      const totalGridW = colWidthsTwips.reduce((a, b) => a + b, 0);
      const gridCols = colWidthsTwips.map((w) => `<w:gridCol w:w="${w}"/>`).join('');
      const tblWXml =
        fitMode === 'content'
          ? '<w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="autofit"/>'
          : fitMode === 'fixed' && customCols
            ? `<w:tblW w:w="${totalGridW}" w:type="dxa"/><w:tblLayout w:type="fixed"/>`
            : '<w:tblW w:w="5000" w:type="pct"/>';

      const spanMap = new Map();
      if (Array.isArray(tblLay.spans)) {
        for (const sp of tblLay.spans) {
          if (Array.isArray(sp) && sp.length >= 3) spanMap.set(`${sp[0]}:${sp[1]}`, Math.max(1, Number(sp[2]) || 1));
        }
      }
      const vMergeStateMap = new Map(); // "r:c" -> 'restart' | 'continue'
      if (Array.isArray(tblLay.vSpans)) {
        for (const vp of tblLay.vSpans) {
          if (Array.isArray(vp) && vp.length >= 3) {
            const sr = Number(vp[0]);
            const sc = Number(vp[1]);
            const rCount = Math.max(2, Number(vp[2]) || 2);
            vMergeStateMap.set(`${sr}:${sc}`, 'restart');
            for (let k = 1; k < rCount; k++) vMergeStateMap.set(`${sr + k}:${sc}`, 'continue');
          }
        }
      }
      const cellBgMap = tblLay.cellBg && typeof tblLay.cellBg === 'object' ? tblLay.cellBg : {};

      const trsXml = blk.rows
        .map((row, rowIdx) => {
          const tcs = [];
          for (let c = 0; c < colCount; c++) {
            const cellText = row[c] || '';
            const spanVal = spanMap.get(`${rowIdx}:${c}`) || 1;
            const vmState = vMergeStateMap.get(`${rowIdx}:${c}`);
            const customBg = cellBgMap[`${rowIdx}:${c}`];
            const cleanBg = customBg && /^#?[0-9A-Fa-f]{6}$/.test(customBg) ? String(customBg).replace('#', '').toUpperCase() : null;
            const shading = cleanBg
              ? `<w:shd w:val="clear" w:color="auto" w:fill="${cleanBg}"/>`
              : rowIdx === 0
                ? '<w:shd w:val="clear" w:color="auto" w:fill="E2E8F0"/>'
                : '';
            const colAlign = blk.aligns?.[c] || 'left';
            const jcXml = colAlign !== 'left' ? `<w:jc w:val="${colAlign}"/>` : '';
            const runs = vmState === 'continue'
              ? ''
              : buildInlineRunsXml(rowIdx === 0 && !cellText.includes('**') ? `**${cellText}**` : cellText, null, fnCtx);
            const gridSpanXml = spanVal > 1 ? `<w:gridSpan w:val="${spanVal}"/>` : '';
            const vMergeXml = vmState === 'restart' ? '<w:vMerge w:val="restart"/>' : vmState === 'continue' ? '<w:vMerge/>' : '';
            const spanTwips = colWidthsTwips.slice(c, c + spanVal).reduce((a, b) => a + b, 0);
            const tcWXml =
              fitMode === 'content'
                ? '<w:tcW w:w="0" w:type="auto"/>'
                : `<w:tcW w:w="${spanTwips}" w:type="dxa"/>`;
            tcs.push(
              `<w:tc><w:tcPr>${tcWXml}${gridSpanXml}${vMergeXml}${shading}</w:tcPr><w:p><w:pPr><w:pStyle w:val="Normal"/><w:spacing w:before="20" w:after="20"/>${jcXml}</w:pPr>${runs}</w:p></w:tc>`
            );
            if (spanVal > 1) c += spanVal - 1;
          }
          return `<w:tr>${tcs.join('')}</w:tr>`;
        })
        .join('');

      bodyXml += `<w:tbl><w:tblPr><w:tblStyle w:val="Tabla"/>${tblWXml}</w:tblPr><w:tblGrid>${gridCols}</w:tblGrid>${trsXml}</w:tbl>`;
      continue;
    }

    if (blk.type === 'paragraph') {
      const st = styleMap[blk.styleKey] || styleMap.Normal || STYLE_BY_KEY.Normal;
      const pPrParts = [`<w:pStyle w:val="${st.wordStyleId}"/>`];
      if (st.kind === 'list-bullet') {
        pPrParts.push(`<w:numPr><w:ilvl w:val="${blk.ilvl || 0}"/><w:numId w:val="1"/></w:numPr>`);
      } else if (st.kind === 'list-num') {
        pPrParts.push(`<w:numPr><w:ilvl w:val="${blk.ilvl || 0}"/><w:numId w:val="2"/></w:numPr>`);
      } else if (st.numberedHeading || blk.outlineNums) {
        const lvl = Math.max(1, Math.min(4, st.level || 1));
        const ilvl = lvl - 1;
        const expected = [...headingCounters];
        for (let k = 0; k < ilvl; k++) {
          if (expected[k] === 0) expected[k] = 1;
        }
        expected[ilvl] = expected[ilvl] + 1;
        for (let k = ilvl + 1; k < 4; k++) expected[k] = 0;

        if (Array.isArray(blk.outlineNums) && blk.outlineNums.length > 0) {
          const target = [0, 0, 0, 0];
          for (let k = 0; k < Math.min(4, blk.outlineNums.length); k++) {
            target[k] = blk.outlineNums[k];
          }
          const matchesExpected = target.slice(0, lvl).every((v, idx) => v === expected[idx]);
          if (!matchesExpected) {
            const ovNumId = nextHeadingNumId++;
            const overrides = [];
            for (let k = 0; k <= ilvl; k++) {
              overrides.push({ ilvl: k, start: Math.max(1, target[k] || 1) });
            }
            extraHeadingNums.push({ numId: ovNumId, overrides });
            activeHeadingNumId = ovNumId;
          }
          for (let k = 0; k < 4; k++) headingCounters[k] = k <= ilvl ? target[k] || expected[k] : 0;
        } else {
          for (let k = 0; k < 4; k++) headingCounters[k] = expected[k];
        }
        pPrParts.push(`<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${activeHeadingNumId}"/></w:numPr>`);
      }
      if (blk.indentNonList && blk.ilvl > 0) {
        pPrParts.push(`<w:ind w:left="${blk.ilvl * 480}"/>`);
      }
      if (blk.align) {
        pPrParts.push(`<w:jc w:val="${blk.align === 'justify' ? 'both' : blk.align}"/>`);
      }
      const hexNorm = String(st.color || '').replace('#', '').toUpperCase();
      const explicitColor = hexNorm && hexNorm !== '111827' && hexNorm !== '000000' ? hexNorm : null;
      const runsXml = buildInlineRunsXml(blk.text, explicitColor, fnCtx);
      const commentStartXml = '';
      let commentEndXml = '';
      if (Array.isArray(blk.comments) && blk.comments.length) {
        const starts = [];
        const ends = [];
        for (const cm of blk.comments) {
          const cid = nextCommentId++;
          commentsOut.push({ id: cid, ...cm });
          starts.push(`<w:commentRangeStart w:id="${cid}"/>`);
          ends.push(`<w:commentRangeEnd w:id="${cid}"/><w:r><w:commentReference w:id="${cid}"/></w:r>`);
        }
        commentEndXml = ends.join('');
        bodyXml += `<w:p><w:pPr>${pPrParts.join('')}</w:pPr>${starts.join('')}${runsXml}${commentEndXml}</w:p>`;
      } else {
        bodyXml += `<w:p><w:pPr>${pPrParts.join('')}</w:pPr>${commentStartXml}${runsXml}</w:p>`;
      }
    }
  }

  if (!bodyXml) bodyXml = '<w:p/>';

  const buildChromeXml = (rootTag, rawText) => {
    const tokens = String(rawText || '').split(/(\{(?:p[aá]g|page|total|pages)\})/gi);
    const inner = tokens
      .filter(Boolean)
      .map((tok) => {
        if (/^\{(?:p[aá]g|page)\}$/i.test(tok)) return '<w:fldSimple w:instr="PAGE"/>';
        if (/^\{(?:total|pages)\}$/i.test(tok)) return '<w:fldSimple w:instr="NUMPAGES"/>';
        return `<w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve">${escapeXml(tok)}</w:t></w:r>`;
      })
      .join('');
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:${rootTag} xmlns:w="${W_NS}" xmlns:r="${R_NS}">
  <w:p><w:pPr><w:jc w:val="center"/></w:pPr>${inner || '<w:r><w:t/></w:r>'}</w:p>
</w:${rootTag}>`;
  };

  let hdrRefXml = '';
  let ftrRefXml = '';
  const extraOverrides = [];
  const registerChromePart = (kind, refType, fileName, textVal) => {
    const isHdr = kind === 'hdr';
    const rId = `rId${isHdr ? 'Hdr' : 'Ftr'}${relSeq++}`;
    const relType = isHdr
      ? 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header'
      : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer';
    const ct = isHdr
      ? 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml'
      : 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml';
    rels.push({ id: rId, type: relType, target: fileName });
    zip.file(`word/${fileName}`, buildChromeXml(kind, textVal));
    extraOverrides.push(`<Override PartName="/word/${fileName}" ContentType="${ct}"/>`);
    return `<w:${isHdr ? 'headerReference' : 'footerReference'} w:type="${refType}" r:id="${rId}"/>`;
  };
  if (layout.header) hdrRefXml += registerChromePart('hdr', 'default', 'header1.xml', layout.header);
  if (layout.footer) ftrRefXml += registerChromePart('ftr', 'default', 'footer1.xml', layout.footer);
  if (layout.firstPageDifferent) {
    if (layout.headerFirst || layout.header) hdrRefXml += registerChromePart('hdr', 'first', 'headerFirst.xml', layout.headerFirst);
    if (layout.footerFirst || layout.footer) ftrRefXml += registerChromePart('ftr', 'first', 'footerFirst.xml', layout.footerFirst);
  }
  if (layout.evenOddDifferent) {
    if (layout.headerEven || layout.header) hdrRefXml += registerChromePart('hdr', 'even', 'headerEven.xml', layout.headerEven || layout.header);
    if (layout.footerEven || layout.footer) ftrRefXml += registerChromePart('ftr', 'even', 'footerEven.xml', layout.footerEven || layout.footer);
    rels.push({
      id: `rIdSettings${relSeq++}`,
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings',
      target: 'settings.xml',
    });
    zip.file(
      'word/settings.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:settings xmlns:w="${W_NS}">\n  <w:evenAndOddHeaders/>\n</w:settings>`
    );
    extraOverrides.push('<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>');
  }
  if (fnCtx.ordered.length > 0) {
    rels.push({
      id: `rIdFn${relSeq++}`,
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes',
      target: 'footnotes.xml',
    });
    const fnEntries = fnCtx.ordered
      .map(
        (fn) =>
          `<w:footnote w:id="${fn.id}"><w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> ${escapeXml(fn.text)}</w:t></w:r></w:p></w:footnote>`
      )
      .join('\n  ');
    const footnotesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:footnotes xmlns:w="${W_NS}">
  <w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>
  <w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>
  ${fnEntries}
</w:footnotes>`;
    zip.file('word/footnotes.xml', footnotesXml);
    extraOverrides.push('<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>');
  }

  if (commentsOut.length > 0) {
    rels.push({
      id: `rIdCm${relSeq++}`,
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments',
      target: 'comments.xml',
    });
    const cmEntries = commentsOut
      .map(
        (cm) =>
          `<w:comment w:id="${cm.id}" w:author="${escapeXml(cm.author)}" w:date="${escapeXml(cm.date || '2026-01-01')}T12:00:00Z"><w:p><w:r><w:t xml:space="preserve">${escapeXml(cm.text)}</w:t></w:r></w:p></w:comment>`
      )
      .join('\n  ');
    const commentsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="${W_NS}">
  ${cmEntries}
</w:comments>`;
    zip.file('word/comments.xml', commentsXml);
    extraOverrides.push('<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>');
  }

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${W_NS}" xmlns:m="${M_NS}" xmlns:r="${R_NS}" xmlns:wp="${WP_NS}" xmlns:a="${A_NS}" xmlns:pic="${PIC_NS}" xmlns:wps="${WPS_NS}" xmlns:mc="${MC_NS}" mc:Ignorable="wps">
  <w:body>
    ${bodyXml}
    ${buildSectPrXml(activeSectionIdx, true, hdrRefXml, ftrRefXml, true)}
  </w:body>
</w:document>`;

  const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${REL_NS}">
  ${rels.map((r) => `<Relationship Id="${r.id}" Type="${r.type}" Target="${escapeXml(r.target)}"${r.external ? ' TargetMode="External"' : ''}/>`).join('\n  ')}
</Relationships>`;

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${REL_NS}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  const extDefaults = Array.from(mediaExts)
    .map((ext) => {
      const ct = ext === 'jpg' ? 'image/jpeg' : ext === 'svg' ? 'image/svg+xml' : `image/${ext}`;
      return `<Default Extension="${ext}" ContentType="${ct}"/>`;
    })
    .join('\n  ');

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="${CT_NS}">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  ${extDefaults}
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
  ${extraOverrides.join('\n  ')}
</Types>`;

  zip.file('[Content_Types].xml', contentTypesXml);
  zip.file('_rels/.rels', rootRelsXml);
  zip.file('word/document.xml', documentXml);
  zip.file('word/styles.xml', buildStylesXml());
  zip.file('word/numbering.xml', buildNumberingXml());
  zip.file('word/_rels/document.xml.rels', docRelsXml);

  return await zip.generateAsync({ type: 'uint8array' });
}

/* ==========================================================================
   Sample DOCX Generator (All Requested Styles + OMML + Image + DrawingML Shape)
   ========================================================================== */

export async function createDemoDocxBytes() {
  const JSZip = window.JSZip;
  if (!JSZip) throw new Error('JSZip no está disponible.');
  await ensureMml2OmmlLoaded();

  // Generate a crisp PNG plot to include as a native embedded Word image
  const canvas = document.createElement('canvas');
  canvas.width = 460;
  canvas.height = 170;
  const ctx = canvas.getContext('2d');
  ctx.fillStyle = '#f8fafc';
  ctx.fillRect(0, 0, 460, 170);
  ctx.strokeStyle = '#cbd5e1';
  ctx.strokeRect(1, 1, 458, 168);
  ctx.strokeStyle = '#2563eb';
  ctx.lineWidth = 3;
  ctx.beginPath();
  for (let x = 20; x <= 440; x += 2) {
    const t = (x - 230) / 55;
    const y = 140 - Math.exp(-t * t) * 105;
    if (x === 20) ctx.moveTo(x, y);
    else ctx.lineTo(x, y);
  }
  ctx.stroke();
  ctx.fillStyle = '#0f172a';
  ctx.font = 'bold 14px sans-serif';
  ctx.fillText('Curva Gaussiana f(x) = exp(-x²)', 125, 25);
  const pngDataUrl = canvas.toDataURL('image/png');
  const { bytes: pngBytes } = dataUrlToUint8Array(pngDataUrl);

  const zip = new JSZip();

  const nativeShapeXml = `<mc:AlternateContent xmlns:mc="${MC_NS}">
    <mc:Choice Requires="wps">
      <w:drawing>
        <wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="${WP_NS}">
          <wp:extent cx="2667000" cy="762000"/>
          <wp:docPr id="99" name="ShapeProceso"/>
          <wp:cNvGraphicFramePr/>
          <a:graphic xmlns:a="${A_NS}">
            <a:graphicData uri="${WPS_NS}">
              <wps:wsp xmlns:wps="${WPS_NS}">
                <wps:cNvSpPr txBox="1"/>
                <wps:spPr>
                  <a:xfrm><a:off x="0" y="0"/><a:ext cx="2667000" cy="762000"/></a:xfrm>
                  <a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>
                  <a:solidFill><a:srgbClr val="DBEAFE"/></a:solidFill>
                  <a:ln w="25400"><a:solidFill><a:srgbClr val="1D4ED8"/></a:solidFill></a:ln>
                </wps:spPr>
                <wps:txbx>
                  <w:txbxContent>
                    <w:p><w:r><w:t>Shape Word: Entrada → Modelo → Salida</w:t></w:r></w:p>
                  </w:txbxContent>
                </wps:txbx>
                <wps:bodyPr rot="0" vert="horz" wrap="square" anchor="ctr"/>
              </wps:wsp>
            </a:graphicData>
          </a:graphic>
        </wp:inline>
      </w:drawing>
    </mc:Choice>
  </mc:AlternateContent>`;

  const eq1 = latexToOmmlXml('E = mc^2', false);
  const eq2 = latexToOmmlXml('\\int_{-\\infty}^{\\infty} e^{-x^2}\\,dx = \\sqrt{\\pi}', true);

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${W_NS}" xmlns:m="${M_NS}" xmlns:r="${R_NS}" xmlns:wp="${WP_NS}" xmlns:a="${A_NS}" xmlns:pic="${PIC_NS}" xmlns:wps="${WPS_NS}" xmlns:mc="${MC_NS}" mc:Ignorable="wps">
  <w:body>
    <w:p><w:pPr><w:pStyle w:val="Titulo"/></w:pPr><w:r><w:t>Especificación Técnica de Cálculo</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Titulo1Num"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr></w:pPr><w:r><w:t>Introducción y Formulación</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr><w:r><w:t xml:space="preserve">Este párrafo usa estilo Normal e incluye una ecuación en línea </w:t></w:r>${eq1}<w:r><w:t xml:space="preserve"> dentro del texto.</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="NormalRev"/></w:pPr><w:r><w:t>Este párrafo tiene estilo Normal Rev (rojo) pendiente de revisión técnica.</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="NormalOK"/></w:pPr><w:r><w:t>Este párrafo tiene estilo Normal OK (verde) ya verificado.</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Normal"/><w:jc w:val="center"/></w:pPr>${eq2}</w:p>
    <w:p><w:pPr><w:pStyle w:val="Titulo2Num"/><w:numPr><w:ilvl w:val="1"/><w:numId w:val="3"/></w:numPr></w:pPr><w:r><w:t>Listas con estados de revisión</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Parrafolista"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Elemento de lista estándar (Párrafo lista).</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="ParrafolistaRev"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Elemento de lista a revisar (Párrafo lista Rev).</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="ParrafolistaOK"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Elemento de lista validado (Párrafo lista OK).</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Parrafonumerado"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>Paso numerado estándar.</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="ParrafonumeradoRev"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>Paso numerado en revisión (rojo).</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="ParrafonumeradoOK"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>Paso numerado aprobado (verde).</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Titulo3Num"/><w:numPr><w:ilvl w:val="2"/><w:numId w:val="3"/></w:numPr></w:pPr><w:r><w:t>Tabla y figura</w:t></w:r></w:p>
    <w:tbl>
      <w:tblPr><w:tblStyle w:val="Tabla"/><w:tblW w:w="9000" w:type="dxa"/></w:tblPr>
      <w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>
      <w:tr>
        <w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Magnitud</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Fórmula</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Unidad</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Energía cinética</w:t></w:r></w:p></w:tc>
        <w:tc><w:p>${latexToOmmlXml('\\frac{1}{2}mv^2', false)}</w:p></w:tc>
        <w:tc><w:p><w:r><w:t>J</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:pPr><w:pStyle w:val="PiedeTabla"/></w:pPr><w:r><w:t>Tabla 1: Resumen de magnitudes físicas.</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Imagen"/></w:pPr><w:r>${buildImageDrawingXml('rIdDemoImg', 1, 'curva_gaussiana.png', 460, 170)}</w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="PiedeImagen"/></w:pPr><w:r><w:t>Figura 1: Distribución gaussiana incrustada en Word.</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Imagen"/></w:pPr><w:r>${nativeShapeXml}</w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="PiedeImagen"/></w:pPr><w:r><w:t>Figura 2: Shape DrawingML nativo de Word convertido a SVG.</w:t></w:r></w:p>
  </w:body>
</w:document>`;

  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="${CT_NS}">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
</Types>`);
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${REL_NS}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`);
  zip.file('word/document.xml', documentXml);
  zip.file('word/styles.xml', buildStylesXml());
  zip.file('word/numbering.xml', buildNumberingXml());
  zip.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${REL_NS}">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rIdNumbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
  <Relationship Id="rIdDemoImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/curva_gaussiana.png"/>
</Relationships>`);
  zip.file('word/media/curva_gaussiana.png', pngBytes);

  return await zip.generateAsync({ type: 'uint8array' });
}
