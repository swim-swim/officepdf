'use strict';
/* Word (.docx/.docm) → HTML */

const HL = { yellow: '#FFFF00', green: '#00FF00', cyan: '#00FFFF', magenta: '#FF00FF', blue: '#0000FF', red: '#FF0000', darkBlue: '#000080', darkCyan: '#008080', darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000', darkYellow: '#808000', darkGray: '#808080', lightGray: '#C0C0C0', black: '#000000', white: '#FFFFFF' };

async function inspectDocx(zip) {
  const app = await zip.xml('docProps/app.xml');
  const p = app && all(app, 'Pages')[0];
  const n = p ? parseInt(p.textContent, 10) : NaN;
  return { total: isFinite(n) && n > 0 ? n : null, hidden: 0, unit: 'ページ', approx: true };
}

function readRPr(el, ctx) {
  const o = {};
  if (!el) return o;
  for (const c of el.children) {
    switch (c.localName) {
      case 'b': o.b = onOff(c); break;
      case 'i': o.i = onOff(c); break;
      case 'u': o.u = at(c, 'val') !== 'none'; break;
      case 'strike': case 'dstrike': o.strike = onOff(c); break;
      case 'sz': o.sz = num(at(c, 'val'), 21) / 2; break;
      case 'color': { const v = at(c, 'val'); o.color = v && v !== 'auto' ? '#' + v : (at(c, 'themeColor') ? null : undefined); if (at(c, 'themeColor') && ctx.theme) { const k = { text1: 'dk1', text2: 'dk2', background1: 'lt1', background2: 'lt2', dark1: 'dk1', light1: 'lt1', dark2: 'dk2', light2: 'lt2' }[at(c, 'themeColor')] || at(c, 'themeColor'); if (ctx.theme.colors[k]) o.color = '#' + ctx.theme.colors[k]; } break; }
      case 'highlight': o.hl = HL[at(c, 'val')]; break;
      case 'shd': { const f = at(c, 'fill'); if (f && f !== 'auto') o.hl = '#' + f; break; }
      case 'rFonts': o.fonts = [at(c, 'eastAsia'), at(c, 'ascii'), at(c, 'hAnsi')]; o.fontThemes = [at(c, 'eastAsiaTheme'), at(c, 'asciiTheme')]; break;
      case 'vertAlign': o.va = at(c, 'val'); break;
      case 'caps': o.caps = onOff(c); break;
      case 'vanish': o.hidden = onOff(c); break;
      case 'rStyle': o.rStyle = at(c, 'val'); break;
      default: break;
    }
  }
  return o;
}
function readPPr(el) {
  const o = {};
  if (!el) return o;
  for (const c of el.children) {
    switch (c.localName) {
      case 'jc': o.jc = at(c, 'val'); break;
      case 'ind': {
        const g = n => at(c, n) != null ? num(at(c, n)) / 20 : undefined;
        const ch = n => at(c, n) != null ? num(at(c, n)) / 100 : undefined; // 文字単位
        o.ind = Object.assign({}, o.ind, Object.fromEntries(Object.entries({
          left: g('left') ?? g('start'), right: g('right') ?? g('end'), first: g('firstLine'), hang: g('hanging'),
          leftCh: ch('leftChars') ?? ch('startChars'), firstCh: ch('firstLineChars'), hangCh: ch('hangingChars'),
        }).filter(([, v]) => v !== undefined)));
        break;
      }
      case 'spacing': {
        const s = {};
        if (at(c, 'before') != null) s.before = num(at(c, 'before')) / 20;
        if (at(c, 'after') != null) s.after = num(at(c, 'after')) / 20;
        if (at(c, 'beforeLines') != null) s.beforeLines = num(at(c, 'beforeLines')) / 100;
        if (at(c, 'afterLines') != null) s.afterLines = num(at(c, 'afterLines')) / 100;
        if (at(c, 'line') != null) { s.line = num(at(c, 'line')); s.rule = at(c, 'lineRule') || 'auto'; }
        o.sp = Object.assign({}, o.sp, s);
        break;
      }
      case 'numPr': o.num = { id: at(kid(c, 'numId'), 'val'), lvl: +(at(kid(c, 'ilvl'), 'val') || 0) }; break;
      case 'pageBreakBefore': o.pbb = onOff(c); break;
      case 'shd': { const f = at(c, 'fill'); if (f && f !== 'auto') o.shd = '#' + f; break; }
      case 'pStyle': o.style = at(c, 'val'); break;
      case 'pBdr': o.bdr = true; break;
      default: break;
    }
  }
  return o;
}
const mergeObj = (a, b) => { const o = Object.assign({}, a); for (const k in b) if (b[k] !== undefined) o[k] = (k === 'ind' || k === 'sp') ? Object.assign({}, a[k], b[k]) : b[k]; return o; };

async function wStyles(zip, ctx) {
  const st = { byId: {}, defP: null, docR: {}, docP: {}, defT: null };
  const d = await zip.xml('word/styles.xml');
  if (!d) return st;
  const dd = all(d, 'docDefaults')[0];
  if (dd) { st.docR = readRPr(all(dd, 'rPr')[0], ctx); st.docP = readPPr(all(dd, 'pPr')[0]); }
  for (const s of kids(d.documentElement, 'style')) {
    const id = at(s, 'styleId'), type = at(s, 'type');
    st.byId[id] = { type, name: at(kid(s, 'name'), 'val') || '', basedOn: at(kid(s, 'basedOn'), 'val'), r: readRPr(kid(s, 'rPr'), ctx), p: readPPr(kid(s, 'pPr')), tblBorders: dig(s, 'tblPr', 'tblBorders') };
    if (at(s, 'default') === '1' && type === 'paragraph') st.defP = id;
    if (at(s, 'default') === '1' && type === 'table') st.defT = id;
  }
  return st;
}
function styleChain(st, id, key, depth = 0) {
  const s = id && st.byId[id];
  if (!s || depth > 20) return {};
  return mergeObj(styleChain(st, s.basedOn, key, depth + 1), s[key] || {});
}
function styleTblBorders(st, id, depth = 0) {
  const s = id && st.byId[id];
  if (!s || depth > 20) return null;
  return s.tblBorders || styleTblBorders(st, s.basedOn, depth + 1);
}

async function wNumbering(zip) {
  const N = { abs: {}, nums: {} };
  const d = await zip.xml('word/numbering.xml');
  if (!d) return N;
  for (const a of all(d, 'abstractNum')) {
    const lv = {};
    for (const l of kids(a, 'lvl')) {
      lv[+at(l, 'ilvl')] = { fmt: at(kid(l, 'numFmt'), 'val') || 'decimal', text: at(kid(l, 'lvlText'), 'val') ?? '', start: +(at(kid(l, 'start'), 'val') || 1), p: readPPr(kid(l, 'pPr')), font: at(dig(l, 'rPr', 'rFonts'), 'ascii') };
    }
    N.abs[at(a, 'abstractNumId')] = lv;
  }
  for (const n of kids(d.documentElement, 'num')) {
    const ov = {};
    for (const o of kids(n, 'lvlOverride')) { const so = kid(o, 'startOverride'); if (so) ov[+at(o, 'ilvl')] = +at(so, 'val'); }
    N.nums[at(n, 'numId')] = { abs: at(kid(n, 'abstractNumId'), 'val'), ov };
  }
  return N;
}
function roman(n) { const m = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']]; let s = ''; for (const [v, r] of m) while (n >= v) { s += r; n -= v; } return s; }
function kanji(n) { const d = '〇一二三四五六七八九'; if (n < 10) return d[n]; if (n < 20) return '十' + (n % 10 ? d[n % 10] : ''); if (n < 100) return d[Math.floor(n / 10)] + '十' + (n % 10 ? d[n % 10] : ''); return String(n); }
function numFmt(n, fmt) {
  switch (fmt) {
    case 'lowerLetter': return String.fromCharCode(97 + (n - 1) % 26).repeat(Math.ceil(n / 26));
    case 'upperLetter': return String.fromCharCode(65 + (n - 1) % 26).repeat(Math.ceil(n / 26));
    case 'lowerRoman': return roman(n);
    case 'upperRoman': return roman(n).toUpperCase();
    case 'decimalFullWidth': case 'decimalFullWidth2': return String(n).replace(/\d/g, c => String.fromCharCode(c.charCodeAt(0) + 0xFEE0));
    case 'decimalEnclosedCircle': case 'decimalEnclosedCircleChinese': return n <= 20 ? String.fromCharCode(0x2460 + n - 1) : String(n);
    case 'aiueo': case 'aiueoFullWidth': return 'アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン'[(n - 1) % 46];
    case 'iroha': case 'irohaFullWidth': return 'イロハニホヘトチリヌルヲワカヨタレソツネナラムウヰノオクヤマケフコエテアサキユメミシヱヒモセス'[(n - 1) % 47];
    case 'japaneseCounting': case 'ideographTraditional': case 'chineseCounting': return kanji(n);
    case 'decimalZero': return String(n).padStart(2, '0');
    case 'none': return '';
    default: return String(n);
  }
}
function numLabel(ctx, numId, lvl) {
  const N = ctx.numbering.nums[numId];
  if (!N || numId === '0') return null;
  const abs = ctx.numbering.abs[N.abs];
  if (!abs || !abs[lvl]) return null;
  const key = N.abs; // Word は同じ abstractNum の番号を続ける
  const c = ctx.counters[key] || (ctx.counters[key] = {});
  for (let l = lvl + 1; l < 9; l++) delete c[l];
  c[lvl] = c[lvl] == null ? (N.ov[lvl] ?? abs[lvl].start) : c[lvl] + 1;
  const L = abs[lvl];
  if (L.fmt === 'bullet') {
    let ch = L.text || '•';
    const code = ch.charCodeAt(0);
    if (code >= 0xF000 || /symbol|wingdings/i.test(L.font || '')) ch = { 0xF0B7: '•', 0xF0A7: '▪', 0xF06E: '■', 0xF075: '◆', 0xF0D8: '➢', 0xF0FC: '✓', 0xF076: '❖', 0xF06C: '●', 0xF0A8: '□' }[code] || '•';
    if (ch === 'o' && /courier/i.test(L.font || '')) ch = '◦';
    return { text: ch, p: L.p };
  }
  const text = L.text.replace(/%(\d)/g, (_, k) => { const i = +k - 1; const lv = abs[i]; return numFmt(c[i] ?? (lv ? lv.start : 1), (lv || L).fmt); });
  return { text, p: L.p };
}

function runCss(r, ctx) {
  const st = [];
  if (r.b) st.push('font-weight:bold');
  if (r.i) st.push('font-style:italic');
  const dec = [r.u && 'underline', r.strike && 'line-through'].filter(Boolean);
  if (dec.length) st.push('text-decoration:' + dec.join(' '));
  if (r.sz) st.push(`font-size:${r.sz}pt`);
  if (r.color) st.push('color:' + r.color);
  if (r.hl) st.push('background:' + r.hl);
  const th = (r.fontThemes || []).map(t => t ? (t.startsWith('major') ? '+mj-' : '+mn-') + (/EastAsia/i.test(t) ? 'ea' : 'lt') : null);
  const names = [...(r.fonts || []), ...th];
  if (names.some(Boolean)) st.push('font-family:' + fontStack(names, ctx.theme, true));
  if (r.va === 'superscript') st.push('vertical-align:super;font-size:' + ((r.sz || 10.5) * 0.65) + 'pt');
  if (r.va === 'subscript') st.push('vertical-align:sub;font-size:' + ((r.sz || 10.5) * 0.65) + 'pt');
  if (r.caps) st.push('text-transform:uppercase');
  return st.join(';');
}

async function renderDocx(zip, opt, urls, report) {
  const ctx = { zip, counters: {}, fld: [] };
  const doc = await zip.xml('word/document.xml');
  if (!doc) throw new Error('Wordファイルとして読めませんでした');
  ctx.rels = await loadRels(zip, 'word/document.xml');
  ctx.theme = await loadTheme(zip, 'word/theme/theme1.xml');
  ctx.styles = await wStyles(zip, ctx);
  ctx.numbering = await wNumbering(zip);
  ctx.media = await loadMedia(zip, 'word/media/', urls);
  report && report('本文');
  const body = dig(doc.documentElement, 'body');
  const sect = kid(body, 'sectPr') || all(body, 'sectPr').pop();
  const pg = kid(sect, 'pgSz'), mar = kid(sect, 'pgMar');
  const pw = num(at(pg, 'w'), 11906) / 20, ph = num(at(pg, 'h'), 16838) / 20;
  const ml = num(at(mar, 'left'), 1701) / 20, mr = num(at(mar, 'right'), 1701) / 20;
  ctx.contentW = Math.max(100, pw - ml - mr);
  const baseR = mergeObj(ctx.styles.docR, styleChain(ctx.styles, ctx.styles.defP, 'r'));
  ctx.defSz = baseR.sz || 10.5;
  const fam = fontStack([...(baseR.fonts || []), ...((baseR.fontThemes || []).map(t => t ? (t.startsWith('major') ? '+mj-' : '+mn-') + (/EastAsia/i.test(t) ? 'ea' : 'lt') : null))], ctx.theme, true);
  const html = blocks(ctx, body.children);
  const orient = (at(pg, 'orient') === 'landscape' || pw > ph) ? 'landscape' : 'portrait';
  return {
    css: '',
    sections: [{ html: `<div class="docx" style="width:${ctx.contentW}pt;font-size:${ctx.defSz}pt;font-family:${esc(fam)}">${html}</div>`, orient, fit: 'width', flow: true, label: '本文' }],
    notes: [],
  };
}

function blocks(ctx, nodes) {
  let h = '';
  for (const n of nodes) {
    switch (n.localName) {
      case 'p': h += para(ctx, n); break;
      case 'tbl': h += table(ctx, n); break;
      case 'sdt': h += blocks(ctx, (kid(n, 'sdtContent') || n).children); break;
      case 'customXml': case 'ins': case 'smartTag': h += blocks(ctx, n.children); break;
      case 'AlternateContent': { const c = kid(n, 'Choice') || kid(n, 'Fallback'); if (c) h += blocks(ctx, c.children); break; }
      default: break;
    }
  }
  return h;
}

function para(ctx, p) {
  const S = ctx.styles;
  const pPrEl = kid(p, 'pPr');
  const direct = readPPr(pPrEl);
  const sid = direct.style || S.defP;
  let pp = mergeObj(mergeObj(S.docP, styleChain(S, sid, 'p')), direct);
  const baseR = mergeObj(mergeObj(S.docR, styleChain(S, sid, 'r')), readRPr(kid(pPrEl, 'rPr'), ctx).sz ? {} : {});
  let label = null;
  if (pp.num && pp.num.id) {
    label = numLabel(ctx, pp.num.id, pp.num.lvl);
    if (label && label.p) pp = mergeObj(mergeObj(mergeObj(S.docP, styleChain(S, sid, 'p')), label.p), direct);
  }
  const inner = inline(ctx, p.children, baseR);
  const sz = baseR.sz || ctx.defSz;
  const st = [];
  const JC = { center: 'center', right: 'right', end: 'right', both: 'justify', distribute: 'justify', left: 'left', start: 'left' };
  if (pp.jc && JC[pp.jc]) st.push('text-align:' + JC[pp.jc]);
  if (pp.jc === 'distribute') st.push('text-align-last:justify');
  const ind = pp.ind || {};
  const left = ind.leftCh != null ? ind.leftCh * sz : ind.left;
  if (left) st.push(`margin-left:${left}pt`);
  if (ind.right) st.push(`margin-right:${ind.right}pt`);
  const hang = ind.hangCh != null ? ind.hangCh * sz : ind.hang;
  const first = ind.firstCh != null ? ind.firstCh * sz : ind.first;
  if (hang) st.push(`text-indent:-${hang}pt`); else if (first) st.push(`text-indent:${first}pt`);
  const sp = pp.sp || {};
  const lineH = sz * 1.45;
  const before = sp.beforeLines != null ? sp.beforeLines * lineH : sp.before;
  const after = sp.afterLines != null ? sp.afterLines * lineH : sp.after;
  if (before) st.push(`margin-top:${before}pt`);
  if (after) st.push(`margin-bottom:${after}pt`);
  if (sp.line) st.push(sp.rule === 'auto' ? `line-height:${(1.45 * sp.line / 240).toFixed(3)}` : `line-height:${sp.line / 20}pt`);
  if (pp.shd) st.push('background:' + pp.shd);
  if (pp.pbb) st.push('break-before:page');
  const rcss = runCss(baseR, ctx);
  if (rcss) st.push(rcss);
  let lab = '';
  if (label) {
    const w = hang || Math.max(sz * 1.5, label.text.length * sz * 0.6);
    lab = `<span class="nl" style="min-width:${w}pt">${esc(label.text)}</span>`;
  }
  const empty = !inner.replace(/<[^>]+>/g, '').trim() && !/<img|<svg|class="pbr"|class="tb"/.test(inner);
  let out = `<p class="wp"${st.length ? ` style="${esc(st.join(';'))}"` : ''}>${lab}${inner}${empty && !lab ? '&#8203;' : ''}</p>`;
  const sectPr = kid(pPrEl, 'sectPr');
  if (sectPr && at(kid(sectPr, 'type'), 'val') !== 'continuous') out += '<div class="pbr"></div>';
  return out;
}

function inline(ctx, nodes, baseR) {
  let h = '';
  for (const n of nodes) {
    switch (n.localName) {
      case 'r': h += run(ctx, n, baseR); break;
      case 'hyperlink': case 'ins': case 'smartTag': case 'customXml': case 'fldSimple': case 'moveTo': case 'dir': case 'bdo':
        h += inline(ctx, n.children, baseR); break;
      case 'sdt': h += inline(ctx, (kid(n, 'sdtContent') || n).children, baseR); break;
      case 'oMath': case 'oMathPara': h += `<span class="math">${esc(n.textContent)}</span>`; break;
      case 'AlternateContent': { const c = kid(n, 'Choice') || kid(n, 'Fallback'); if (c) h += inline(ctx, c.children, baseR); break; }
      default: break;
    }
  }
  return h;
}

function run(ctx, r, baseR) {
  const S = ctx.styles;
  const direct = readRPr(kid(r, 'rPr'), ctx);
  const rp = mergeObj(mergeObj(baseR, direct.rStyle ? styleChain(S, direct.rStyle, 'r') : {}), direct);
  if (rp.hidden) return '';
  let h = '';
  for (const c of r.children) {
    switch (c.localName) {
      case 'fldChar': {
        const t = at(c, 'fldCharType');
        if (t === 'begin') ctx.fld.push('instr'); else if (t === 'separate') ctx.fld[ctx.fld.length - 1] = 'result'; else if (t === 'end') ctx.fld.pop();
        break;
      }
      case 'instrText': break;
      case 't': if (ctx.fld[ctx.fld.length - 1] !== 'instr') h += esc(c.textContent); break;
      case 'tab': h += '<span class="tab"></span>'; break;
      case 'br': h += at(c, 'type') === 'page' ? '<span class="pbr"></span>' : '<br>'; break;
      case 'cr': h += '<br>'; break;
      case 'noBreakHyphen': h += '‑'; break;
      case 'sym': { const code = parseInt(at(c, 'char') || '0', 16); h += code >= 0xF000 ? '•' : esc(String.fromCharCode(code)); break; }
      case 'drawing': h += drawing(ctx, c); break;
      case 'pict': case 'object': h += pict(ctx, c); break;
      case 'AlternateContent': { const ch = kid(c, 'Choice'); if (ch && all(ch, 'drawing').length) h += all(ch, 'drawing').map(d => drawing(ctx, d)).join(''); else { const fb = kid(c, 'Fallback'); if (fb) h += pict(ctx, fb); } break; }
      default: break;
    }
  }
  if (!h) return '';
  const css = runCss(direct.rStyle ? mergeObj(styleChain(S, direct.rStyle, 'r'), direct) : direct, ctx);
  return css ? `<span style="${esc(css)}">${h}</span>` : h;
}

function drawing(ctx, d) {
  const ext = all(d, 'extent')[0];
  const w = ext ? num(at(ext, 'cx')) / EMU_PT : 0, h = ext ? num(at(ext, 'cy')) / EMU_PT : 0;
  const anchor = kid(d, 'anchor');
  const cls = anchor ? 'wimg anchor' : 'wimg';
  const txbx = all(d, 'txbxContent');
  if (txbx.length) {
    return txbx.map(t => `<div class="tb ${cls}" style="width:${w}pt;min-height:${h}pt">${blocks(ctx, t.children)}</div>`).join('');
  }
  const blips = all(d, 'blip');
  if (blips.length) {
    return blips.map(b => {
      const rel = ctx.rels[rAt(b, 'embed')];
      const url = rel && ctx.media[rel.target];
      return url ? `<img class="${cls}" src="${url}" style="width:${w}pt;height:${h}pt" alt="">` : `<span class="${cls} ph" style="width:${w}pt;height:${h}pt">画像</span>`;
    }).join('');
  }
  if (all(d, 'chart').length) return `<span class="${cls} ph" style="width:${w}pt;height:${h}pt">グラフ</span>`;
  return '';
}
function pict(ctx, p) {
  const im = all(p, 'imagedata')[0];
  if (im) {
    const rel = ctx.rels[rAt(im, 'id')];
    const url = rel && ctx.media[rel.target];
    const shape = im.parentElement;
    const style = at(shape, 'style') || '';
    const w = (/width:([\d.]+)pt/.exec(style) || [])[1], h = (/height:([\d.]+)pt/.exec(style) || [])[1];
    return url ? `<img class="wimg" src="${url}" style="${w ? `width:${w}pt;` : ''}${h ? `height:${h}pt` : ''}" alt="">` : '';
  }
  const tb = all(p, 'txbxContent')[0];
  return tb ? `<div class="tb wimg">${blocks(ctx, tb.children)}</div>` : '';
}

function bordersOf(el) {
  if (!el) return null;
  const o = {};
  for (const c of el.children) {
    const v = at(c, 'val');
    o[c.localName] = v && v !== 'nil' && v !== 'none' ? `${Math.max(0.5, num(at(c, 'sz'), 4) / 8)}pt ${v === 'double' ? 'double' : /dash|dot/.test(v) ? 'dashed' : 'solid'} ${at(c, 'color') && at(c, 'color') !== 'auto' ? '#' + at(c, 'color') : '#000'}` : 'none';
  }
  return o;
}

function table(ctx, tbl) {
  const S = ctx.styles;
  const tp = kid(tbl, 'tblPr');
  const sid = at(kid(tp, 'tblStyle'), 'val') || S.defT;
  const B = Object.assign({}, bordersOf(styleTblBorders(S, sid)), bordersOf(kid(tp, 'tblBorders')));
  const grid = kids(kid(tbl, 'tblGrid'), 'gridCol').map(g => num(at(g, 'w')) / 20);
  const rows = kids(tbl, 'tr');
  // 結合セル（縦）を先に数える
  const matrix = rows.map(tr => {
    let col = +(at(dig(tr, 'trPr', 'gridBefore'), 'val') || 0);
    return kids(tr, 'tc').map(tc => {
      const pr = kid(tc, 'tcPr'), span = +(at(kid(pr, 'gridSpan'), 'val') || 1);
      const vm = kid(pr, 'vMerge');
      const cell = { tc, col, span, vm: vm ? (at(vm, 'val') === 'restart' ? 'restart' : 'cont') : null, rs: 1 };
      col += span; return cell;
    });
  });
  matrix.forEach((row, ri) => row.forEach(c => {
    if (c.vm !== 'restart') return;
    for (let k = ri + 1; k < matrix.length; k++) { const m = matrix[k].find(x => x.col === c.col); if (m && m.vm === 'cont') c.rs++; else break; }
  }));
  const jc = at(kid(tp, 'jc'), 'val');
  const tw = grid.reduce((a, b) => a + b, 0);
  const ind = num(at(kid(tp, 'tblInd'), 'w')) / 20;
  let h = `<table class="wt" style="width:${tw ? tw + 'pt' : '100%'};${jc === 'center' ? 'margin-left:auto;margin-right:auto;' : ind ? `margin-left:${ind}pt;` : ''}">`;
  if (grid.length) h += '<colgroup>' + grid.map(w => `<col style="width:${w}pt">`).join('') + '</colgroup>';
  rows.forEach((tr, ri) => {
    const trh = dig(tr, 'trPr', 'trHeight');
    h += `<tr${trh ? ` style="height:${num(at(trh, 'val')) / 20}pt"` : ''}>`;
    const gb = +(at(dig(tr, 'trPr', 'gridBefore'), 'val') || 0);
    if (gb) h += `<td colspan="${gb}" style="border:none"></td>`;
    const nRow = matrix[ri].length;
    matrix[ri].forEach((c, ci) => {
      if (c.vm === 'cont') return;
      const pr = kid(c.tc, 'tcPr');
      const st = [];
      const edge = { top: ri === 0, bottom: ri + c.rs >= rows.length, left: ci === 0, right: ci === nRow - 1 };
      for (const side of ['top', 'bottom', 'left', 'right']) {
        const outer = B[side] || B[side === 'left' ? 'start' : side === 'right' ? 'end' : side];
        const inner = side === 'top' || side === 'bottom' ? B.insideH : B.insideV;
        const v = edge[side] ? outer : inner;
        if (v && v !== 'none') st.push(`border-${side}:${v}`);
      }
      const cb = bordersOf(kid(pr, 'tcBorders'));
      if (cb) for (const [k, v] of Object.entries(cb)) { const side = k === 'start' ? 'left' : k === 'end' ? 'right' : k; if (['top', 'bottom', 'left', 'right'].includes(side)) st.push(`border-${side}:${v}`); }
      const shd = at(kid(pr, 'shd'), 'fill');
      if (shd && shd !== 'auto') st.push('background:#' + shd);
      const va = at(kid(pr, 'vAlign'), 'val');
      if (va) st.push('vertical-align:' + (va === 'center' ? 'middle' : va));
      h += `<td${c.span > 1 ? ` colspan="${c.span}"` : ''}${c.rs > 1 ? ` rowspan="${c.rs}"` : ''}${st.length ? ` style="${esc(st.join(';'))}"` : ''}>${blocks(ctx, c.tc.children)}</td>`;
    });
    h += '</tr>';
  });
  return h + '</table>';
}
