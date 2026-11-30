'use strict';
/* Excel (.xlsx/.xlsm) → HTML */

const XL_IDX = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080', '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
  '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF', '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
  '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696', '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333'];
const XL_THEME_KEYS = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];

function xlColor(el, theme) {
  if (!el || at(el, 'auto') === '1') return null;
  let rgb;
  const r = at(el, 'rgb'), th = at(el, 'theme'), ix = at(el, 'indexed');
  if (r) rgb = hex2rgb(r);
  else if (th != null) rgb = hex2rgb(theme.colors[XL_THEME_KEYS[+th]] || '000000');
  else if (ix != null) { if (+ix >= 64) return null; rgb = hex2rgb(XL_IDX[+ix] || '000000'); }
  else return null;
  const tint = num(at(el, 'tint'));
  if (tint) { const h = rgb2hsl(rgb); h[2] = tint < 0 ? h[2] * (1 + tint) : h[2] * (1 - tint) + tint; rgb = hsl2rgb(h); }
  return rgbCss(rgb);
}

// ---------- 表示形式 ----------
const XL_BUILTIN = {
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 5: '"¥"#,##0;"¥"\\-#,##0', 6: '"¥"#,##0;[Red]"¥"\\-#,##0', 7: '"¥"#,##0.00;"¥"\\-#,##0.00', 8: '"¥"#,##0.00;[Red]"¥"\\-#,##0.00',
  9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??', 14: 'yyyy/m/d', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy',
  18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'yyyy/m/d h:mm',
  27: '[$-411]ge.m.d', 28: '[$-411]ggge"年"m"月"d"日"', 29: '[$-411]ggge"年"m"月"d"日"', 30: 'm/d/yy', 31: 'yyyy"年"m"月"d"日"',
  32: 'h"時"mm"分"', 33: 'h"時"mm"分"ss"秒"', 34: 'yyyy"年"m"月"', 35: 'm"月"d"日"', 36: '[$-411]ge.m.d',
  37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)', 39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)',
  45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mm:ss.0', 48: '##0.0E+0', 49: '@',
  50: '[$-411]ge.m.d', 51: '[$-411]ggge"年"m"月"d"日"', 52: 'yyyy"年"m"月"', 53: 'm"月"d"日"', 54: '[$-411]ggge"年"m"月"d"日"',
  55: 'yyyy"年"m"月"', 56: 'm"月"d"日"', 57: '[$-411]ge.m.d', 58: '[$-411]ggge"年"m"月"d"日"',
};
const ERAS = [[2019, 5, 1, '令和', 'R'], [1989, 1, 8, '平成', 'H'], [1926, 12, 25, '昭和', 'S'], [1912, 7, 30, '大正', 'T'], [1868, 1, 1, '明治', 'M']];

function xlDate(serial, d1904) {
  const ms = Math.round((serial + (d1904 ? 1462 : 0)) * 86400000);
  return new Date(Date.UTC(1899, 11, 30) + ms);
}
function stripFmt(c) { return c.replace(/\[(?!h\]|m\]|s\])[^\]]*\]/gi, ''); }

function fmtDate(code, v, d1904) {
  const dt = xlDate(v, d1904);
  const Y = dt.getUTCFullYear(), M = dt.getUTCMonth() + 1, D = dt.getUTCDate(), h = dt.getUTCHours(), mi = dt.getUTCMinutes(), s = dt.getUTCSeconds();
  const era = ERAS.find(e => Y > e[0] || (Y === e[0] && (M > e[1] || (M === e[1] && D >= e[2])))) || ERAS[ERAS.length - 1];
  const ampm = /AM\/PM|A\/P/i.test(code);
  const wd = ['日', '月', '火', '水', '木', '金', '土'][dt.getUTCDay()];
  const mon = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][M - 1];
  const toks = code.match(/"[^"]*"|\\.|\[h+\]|\[m+\]|\[s+\]|yyyy|yy|e+|g+|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|aaaa|aaa|AM\/PM|A\/P|\.0+|./gi) || [];
  let out = '', lastH = false;
  toks.forEach((t, i) => {
    const lt = t.toLowerCase();
    if (t[0] === '"') { out += t.slice(1, -1); return; }
    if (t[0] === '\\') { out += t[1]; return; }
    if (/^\[h+\]$/i.test(t)) { out += Math.floor(v * 24); lastH = true; return; }
    if (/^\[m+\]$/i.test(t)) { out += Math.floor(v * 1440); return; }
    if (/^\[s+\]$/i.test(t)) { out += Math.round(v * 86400); return; }
    switch (lt) {
      case 'yyyy': out += Y; break; case 'yy': out += String(Y).slice(-2); break;
      case 'e': case 'ee': out += Y - era[0] + 1; break;
      case 'g': out += era[4]; break; case 'gg': out += era[3][0]; break; case 'ggg': out += era[3]; break;
      case 'mmmm': out += mon; break; case 'mmm': out += mon; break;
      case 'mm': case 'm': {
        const rest = toks.slice(i + 1).join('').toLowerCase();
        const isMin = lastH || /^[^a-z]*s/.test(rest);
        const val = isMin ? mi : M;
        out += lt === 'mm' ? String(val).padStart(2, '0') : val; break;
      }
      case 'dddd': case 'aaaa': out += wd + '曜日'; break; case 'ddd': case 'aaa': out += wd; break;
      case 'dd': out += String(D).padStart(2, '0'); break; case 'd': out += D; break;
      case 'hh': case 'h': { const hh = ampm ? (h % 12 || 12) : h; out += lt === 'hh' ? String(hh).padStart(2, '0') : hh; lastH = true; break; }
      case 'ss': out += String(s).padStart(2, '0'); break; case 's': out += s; break;
      case 'am/pm': out += h < 12 ? 'AM' : 'PM'; break; case 'a/p': out += h < 12 ? 'A' : 'P'; break;
      default: if (/^\.0+$/.test(t)) out += ''; else out += t;
    }
    if (!/^h|^\[h/i.test(lt) && /[ydg]/.test(lt)) lastH = false;
  });
  return out;
}

function fmtNumber(v, code, d1904) {
  if (!code || /^general$/i.test(code)) return fmtGeneral(v);
  if (code === '@') return fmtGeneral(v);
  const secs = code.split(/;(?=(?:[^"]*"[^"]*")*[^"]*$)/);
  let sec = secs[0], val = v;
  if (v < 0 && secs.length > 1) { sec = secs[1]; val = -v; }
  else if (v === 0 && secs.length > 2) sec = secs[2];
  sec = stripFmt(sec);
  const bare = sec.replace(/"[^"]*"|\\./g, '');
  if (/[yd]|[hs]|ge|aaa/i.test(bare) || /m/i.test(bare) && !/[0#?]/.test(bare)) return fmtDate(sec, val, d1904);
  if (!/[0#?]/.test(bare)) return sec.replace(/"([^"]*)"/g, '$1').replace(/\\(.)/g, '$1').replace(/_./g, ' ').replace(/\*./g, '') || fmtGeneral(v);
  const pct = /%/.test(bare) ? 100 : 1;
  if (/E\+/i.test(bare)) {
    const dec = (bare.split('.')[1] || '').replace(/[^0#]/g, '').split(/E/i)[0].length;
    return (val * pct).toExponential(dec).toUpperCase().replace(/E\+?(-?)(\d)$/, 'E+$10$2');
  }
  const first = sec.search(/[0#?]/), lastIdx = Math.max(sec.lastIndexOf('0'), sec.lastIndexOf('#'), sec.lastIndexOf('?'));
  const core = sec.slice(first, lastIdx + 1);
  const unq = s => s.replace(/"([^"]*)"/g, '$1').replace(/\\(.)/g, '$1').replace(/_./g, ' ').replace(/\*./g, '');
  const pre = unq(sec.slice(0, first)), suf = unq(sec.slice(lastIdx + 1));
  const decPart = core.split('.')[1] || '';
  const dmin = (decPart.match(/0/g) || []).length, dmax = (decPart.match(/[0#?]/g) || []).length;
  const group = /,/.test(core.split('.')[0]);
  let x = val * pct;
  const trailingCommas = (core.match(/,+$/) || [''])[0].length;
  if (trailingCommas) x /= Math.pow(1000, trailingCommas);
  let s = Math.abs(x).toLocaleString('en-US', { minimumFractionDigits: dmin, maximumFractionDigits: dmax, useGrouping: group });
  const intZeros = (core.split('.')[0].match(/0/g) || []).length;
  if (intZeros === 0 && s.startsWith('0') && dmax > 0) s = s.slice(1);
  const neg = x < 0 && secs.length === 1 && s.replace(/[0.,]/g, '') !== '' ? '-' : '';
  return pre + neg + s + suf;
}
function fmtGeneral(v) {
  if (Number.isInteger(v)) return String(v);
  const a = Math.abs(v);
  if (a !== 0 && (a >= 1e11 || a < 1e-9)) return v.toExponential(5).replace(/\.?0+e/, 'E').toUpperCase().replace(/E\+?(-?)(\d)$/, 'E+$10$2');
  return String(+v.toPrecision(11));
}

// ---------- 参照 ----------
function colNum(s) { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64; return n; }
function parseRef(ref) { const m = /^\$?([A-Z]+)\$?(\d+)$/i.exec(ref); return m ? { c: colNum(m[1]), r: +m[2] } : null; }
function parseRange(s) {
  s = s.replace(/^.*!/, '').replace(/\$/g, '');
  const [a, b = a] = s.split(':');
  const ca = /^[A-Z]+$/i.test(a), cb = /^[A-Z]+$/i.test(b), ra = /^\d+$/.test(a), rb = /^\d+$/.test(b);
  if (ca && cb) return { c1: colNum(a), c2: colNum(b), r1: 1, r2: Infinity };
  if (ra && rb) return { c1: 1, c2: Infinity, r1: +a, r2: +b };
  const p = parseRef(a), q = parseRef(b);
  return p && q ? { c1: Math.min(p.c, q.c), c2: Math.max(p.c, q.c), r1: Math.min(p.r, q.r), r2: Math.max(p.r, q.r) } : null;
}

// ---------- 読み取り ----------
async function xlWorkbook(zip) {
  const wb = await zip.xml('xl/workbook.xml');
  if (!wb) throw new Error('Excelファイルとして読めませんでした');
  const rels = await loadRels(zip, 'xl/workbook.xml');
  const sheets = all(wb, 'sheet').map((s, i) => ({
    name: at(s, 'name'), hidden: /hidden/i.test(at(s, 'state') || ''), index: i,
    path: (rels[rAt(s, 'id')] || {}).target, chartsheet: ((rels[rAt(s, 'id')] || {}).type || '').endsWith('/chartsheet'),
  }));
  for (const dn of all(wb, 'definedName')) {
    if (at(dn, 'localSheetId') == null) continue;
    const sh = sheets[+at(dn, 'localSheetId')];
    if (!sh) continue;
    if (at(dn, 'name') === '_xlnm.Print_Area') sh.printArea = dn.textContent;
    if (at(dn, 'name') === '_xlnm.Print_Titles') sh.printTitles = dn.textContent;
  }
  const pr = all(wb, 'workbookPr')[0];
  return { sheets, d1904: pr && /^(1|true)$/.test(at(pr, 'date1904') || '') };
}

async function inspectXlsx(zip) {
  const { sheets } = await xlWorkbook(zip);
  return { total: sheets.length, hidden: sheets.filter(s => s.hidden).length, unit: 'シート', names: sheets.map(s => s.name) };
}

async function xlStyles(zip, theme) {
  const S = { numFmts: {}, fonts: [], fills: [], borders: [], xfs: [] };
  const d = await zip.xml('xl/styles.xml');
  if (!d) return S;
  const root = d.documentElement;
  for (const f of all(root, 'numFmt')) S.numFmts[at(f, 'numFmtId')] = at(f, 'formatCode');
  for (const f of kids(kid(root, 'fonts'), 'font')) {
    const u = kid(f, 'u');
    S.fonts.push({
      b: !!onOff(kid(f, 'b')), i: !!onOff(kid(f, 'i')), u: !!u && at(u, 'val') !== 'none', strike: !!onOff(kid(f, 'strike')),
      sz: num(at(kid(f, 'sz'), 'val'), 11), color: xlColor(kid(f, 'color'), theme), name: at(kid(f, 'name'), 'val'),
      va: at(kid(f, 'vertAlign'), 'val'),
    });
  }
  for (const f of kids(kid(root, 'fills'), 'fill')) {
    const p = kid(f, 'patternFill'), g = kid(f, 'gradientFill');
    let bg = null;
    if (p && at(p, 'patternType') && at(p, 'patternType') !== 'none') bg = xlColor(kid(p, 'fgColor'), theme) || (at(p, 'patternType') === 'solid' ? null : xlColor(kid(p, 'bgColor'), theme));
    if (p && at(p, 'patternType') === 'gray125') bg = null;
    if (g) { const st = all(g, 'stop')[0]; bg = st ? xlColor(kid(st, 'color'), theme) : null; }
    S.fills.push(bg);
  }
  const BW = { thin: '1px solid', hair: '1px dotted', dotted: '1px dotted', dashed: '1px dashed', dashDot: '1px dashed', dashDotDot: '1px dashed', medium: '2px solid', mediumDashed: '2px dashed', mediumDashDot: '2px dashed', mediumDashDotDot: '2px dashed', slantDashDot: '2px dashed', thick: '3px solid', double: '3px double' };
  for (const b of kids(kid(root, 'borders'), 'border')) {
    const o = {};
    for (const side of ['left', 'right', 'top', 'bottom']) {
      const e = kid(b, side) || kid(b, side === 'left' ? 'start' : side === 'right' ? 'end' : '');
      const st = e && at(e, 'style');
      if (st && BW[st]) o[side] = BW[st] + ' ' + (xlColor(kid(e, 'color'), theme) || '#000');
    }
    S.borders.push(o);
  }
  for (const x of kids(kid(root, 'cellXfs'), 'xf')) {
    const al = kid(x, 'alignment');
    S.xfs.push({
      numFmtId: at(x, 'numFmtId') || '0', font: +(at(x, 'fontId') || 0), fill: +(at(x, 'fillId') || 0), border: +(at(x, 'borderId') || 0),
      h: al && at(al, 'horizontal'), v: al && at(al, 'vertical'), wrap: al && /^(1|true)$/.test(at(al, 'wrapText') || ''),
      indent: al ? num(at(al, 'indent')) : 0, rot: al ? num(at(al, 'textRotation')) : 0, shrink: al && /^(1|true)$/.test(at(al, 'shrinkToFit') || ''),
    });
  }
  return S;
}

function xfCss(S, i, uid) {
  const x = S.xfs[i]; if (!x) return '';
  const f = S.fonts[x.font] || {}, f0 = S.fonts[0] || {};
  const st = [];
  if (f.b) st.push('font-weight:bold');
  if (f.i) st.push('font-style:italic');
  const dec = [f.u && 'underline', f.strike && 'line-through'].filter(Boolean);
  if (dec.length) st.push('text-decoration:' + dec.join(' '));
  if (f.sz && f.sz !== f0.sz) st.push(`font-size:${f.sz}pt`);
  if (f.color) st.push('color:' + f.color);
  if (f.name && f.name !== f0.name) st.push('font-family:' + fontStack([f.name], null, false));
  const bg = S.fills[x.fill]; if (bg) st.push('background:' + bg);
  const b = S.borders[x.border] || {};
  for (const side of ['left', 'right', 'top', 'bottom']) if (b[side]) st.push(`border-${side}:${b[side]}`);
  const H = { left: 'left', center: 'center', centerContinuous: 'center', right: 'right', justify: 'justify', distributed: 'justify', fill: 'left' };
  if (x.h && H[x.h]) st.push('text-align:' + H[x.h]);
  const V = { top: 'top', center: 'middle', bottom: 'bottom', justify: 'middle', distributed: 'middle' };
  if (x.v && V[x.v]) st.push('vertical-align:' + V[x.v]);
  if (x.wrap) st.push('white-space:pre-wrap;word-break:break-all;overflow:hidden');
  if (x.indent) st.push(`padding-${x.h === 'right' ? 'right' : 'left'}:${x.indent * 9}pt`);
  if (x.rot === 255) st.push('writing-mode:vertical-rl;text-orientation:upright');
  if (f.va === 'superscript' || f.va === 'subscript') st.push('vertical-align:' + (f.va === 'superscript' ? 'super' : 'sub'));
  return st.length ? `.${uid} .x${i}{${st.join(';')}}` : '';
}

// ---------- 描画 ----------
async function renderXlsx(zip, opt, urls, report) {
  const wb = await xlWorkbook(zip);
  const theme = await loadTheme(zip, 'xl/theme/theme1.xml');
  const S = await xlStyles(zip, theme);
  const media = await loadMedia(zip, 'xl/media/', urls);
  const sst = [];
  const sd = await zip.xml('xl/sharedStrings.xml');
  if (sd) for (const si of kids(sd.documentElement, 'si')) sst.push(siRich(si, theme));
  // 列幅の基準（標準フォントの数字1文字の幅）：日本語フォントは約8px、Calibri等は約7px（11pt時）
  const fz = S.fonts[0] || {};
  const jpFont = /[^\x00-\x7f]|gothic|mincho|meiryo|yu |osaka|hiragino/i.test(fz.name || '');
  S.mdw = Math.max(5, Math.round((fz.sz || 11) * (jpFont ? 8 : 7) / 11));
  const uid = 'wb' + Math.random().toString(36).slice(2, 8);
  const f0 = S.fonts[0] || { sz: 11, name: 'Calibri' };
  let css = `.${uid} table.xl{font-size:${f0.sz}pt;font-family:${fontStack([f0.name, theme.fonts.minorFont && theme.fonts.minorFont.ea], theme, false)}}`;
  css += S.xfs.map((_, i) => xfCss(S, i, uid)).join('');
  const sections = [], notes = [];
  for (const sh of wb.sheets) {
    if (sh.hidden && !opt.hidden) continue;
    if (!sh.path) continue;
    report && report(`シート「${sh.name}」`);
    try {
      const res = await renderSheet(zip, sh, wb, S, sst, theme, media, opt, uid);
      if (!res) { notes.push(`「${sh.name}」は空のシートのため出力しません`); continue; }
      if (res.note) notes.push(res.note);
      sections.push({ html: `<div class="${uid}">${opt.sheetName ? `<div class="sheet-name">${esc(sh.name)}</div>` : ''}${res.html}</div>`, orient: res.orient, fit: res.fit, scale: res.scale, center: res.center, label: sh.name });
    } catch (e) {
      notes.push(`「${sh.name}」を読めませんでした（${e.message}）`);
    }
  }
  return { css, sections, notes };
}

function siRich(si, theme) {
  let text = '', html = '', rich = false;
  for (const c of si.children) {
    if (c.localName === 't') { text += c.textContent; html += esc(c.textContent); }
    else if (c.localName === 'r') {
      const t = kid(c, 't'); if (!t) continue;
      text += t.textContent;
      const pr = kid(c, 'rPr');
      if (!pr) { html += esc(t.textContent); continue; }
      rich = true;
      const st = [`font-weight:${onOff(kid(pr, 'b')) ? 'bold' : 'normal'}`, `font-style:${onOff(kid(pr, 'i')) ? 'italic' : 'normal'}`];
      const sz = at(kid(pr, 'sz'), 'val'); if (sz) st.push(`font-size:${num(sz)}pt`);
      const col = xlColor(kid(pr, 'color'), theme); if (col) st.push('color:' + col);
      const u = kid(pr, 'u'), k = kid(pr, 'strike');
      const dec = [u && at(u, 'val') !== 'none' && 'underline', k && onOff(k) && 'line-through'].filter(Boolean);
      if (dec.length) st.push('text-decoration:' + dec.join(' '));
      const va = at(kid(pr, 'vertAlign'), 'val');
      if (va === 'superscript' || va === 'subscript') st.push(`vertical-align:${va === 'superscript' ? 'super' : 'sub'};font-size:smaller`);
      html += `<span style="${esc(st.join(';'))}">${esc(t.textContent)}</span>`;
    }
  }
  return { text, html: rich ? html : null };
}

/** 表示形式の [Red] などの色 */
function fmtColor(code, v) {
  if (!code || !/\[/.test(code)) return null;
  const secs = code.split(/;(?=(?:[^"]*"[^"]*")*[^"]*$)/);
  const sec = v < 0 && secs.length > 1 ? secs[1] : v === 0 && secs.length > 2 ? secs[2] : secs[0];
  const m = /\[(Red|赤|Blue|青|Green|緑|Magenta|紫|Cyan|水|Yellow|黄|Black|黒|White|白)\]/i.exec(sec);
  if (!m) return null;
  return { red: '#FF0000', 赤: '#FF0000', blue: '#0000FF', 青: '#0000FF', green: '#008000', 緑: '#008000', magenta: '#FF00FF', 紫: '#FF00FF', cyan: '#00FFFF', 水: '#00FFFF', yellow: '#FFFF00', 黄: '#FFFF00', black: '#000000', 黒: '#000000', white: '#FFFFFF', 白: '#FFFFFF' }[m[1].toLowerCase()] || null;
}

async function renderSheet(zip, sh, wb, S, sst, theme, media, opt, uid) {
  const d = await zip.xml(sh.path);
  if (!d) return null;
  const ws = d.documentElement;
  if (sh.chartsheet) {
    const dr = relOfType(await loadRels(zip, sh.path), '/drawing');
    if (!dr) return null;
    const dd = await zip.xml(dr.target), drels = await loadRels(zip, dr.target);
    const gf = all(dd, 'graphicFrame')[0], ch = gf && all(gf, 'chart')[0];
    if (!ch || !drels[rAt(ch, 'id')]) return null;
    return { html: await renderChart(zip, drels[rAt(ch, 'id')].target, 720, 480, { theme }), orient: 'landscape', fit: 'page' };
  }
  const fp = kid(ws, 'sheetFormatPr');
  const defColW = fp && at(fp, 'defaultColWidth') ? num(at(fp, 'defaultColWidth')) : num(at(fp, 'baseColWidth'), 8) + 0.71;
  const defRowH = num(at(fp, 'defaultRowHeight'), 15) || 15;
  const colW = {}, colHidden = {}, colStyle = {};
  for (const c of all(kid(ws, 'cols'), 'col')) {
    for (let i = +at(c, 'min'); i <= +at(c, 'max') && i <= 16384; i++) {
      if (at(c, 'width')) colW[i] = num(at(c, 'width'));
      if (/^(1|true)$/.test(at(c, 'hidden') || '')) colHidden[i] = true;
      if (at(c, 'style')) colStyle[i] = +at(c, 'style');
      if (+at(c, 'max') - +at(c, 'min') > 300 && i > +at(c, 'min') + 300) break;
    }
  }
  const rowH = {}, rowHidden = {}, cells = new Map();
  let maxR = 0, maxC = 0;
  const styledMeaningful = s => { const x = S.xfs[s]; return x && (S.fills[x.fill] || Object.keys(S.borders[x.border] || {}).length); };
  for (const row of kids(kid(ws, 'sheetData'), 'row')) {
    const r = +at(row, 'r');
    if (at(row, 'ht')) rowH[r] = num(at(row, 'ht'));
    if (/^(1|true)$/.test(at(row, 'hidden') || '')) rowHidden[r] = true;
    let ci = 0;
    for (const c of kids(row, 'c')) {
      const ref = at(c, 'r'); let col;
      if (ref) { const p = parseRef(ref); col = p ? p.c : ci + 1; } else col = ci + 1;
      ci = col;
      const s = +(at(c, 's') || 0), t = at(c, 't'), vEl = kid(c, 'v');
      let text = '', isNum = false, html = null, color = null;
      if (t === 's') { const e = sst[+(vEl && vEl.textContent)]; text = e ? e.text : ''; html = e ? e.html : null; }
      else if (t === 'inlineStr') text = all(kid(c, 'is'), 't').map(x => x.textContent).join('');
      else if (t === 'str' || t === 'e') text = vEl ? vEl.textContent : '';
      else if (t === 'b') text = vEl && vEl.textContent === '1' ? 'TRUE' : 'FALSE';
      else if (t === 'd') text = vEl ? vEl.textContent.replace('T', ' ').replace(/(\.\d+)?Z?$/, '') : '';
      else if (vEl && vEl.textContent !== '') {
        const v = +vEl.textContent; isNum = true;
        const x = S.xfs[s] || { numFmtId: '0' };
        const code = S.numFmts[x.numFmtId] || XL_BUILTIN[x.numFmtId] || 'General';
        try { text = fmtNumber(v, code, wb.d1904); } catch (_) { text = fmtGeneral(v); }
        color = fmtColor(code, v);
      }
      if (text === '' && !styledMeaningful(s)) { if (s) cells.set(r * 20000 + col, { text: '', s, isNum }); continue; }
      cells.set(r * 20000 + col, { text, s, isNum, html, color });
      if (r > maxR) maxR = r;
      if (col > maxC) maxC = col;
    }
  }
  const merges = all(kid(ws, 'mergeCells'), 'mergeCell').map(m => parseRange(at(m, 'ref'))).filter(Boolean);
  for (const m of merges) { if (cells.has(m.r1 * 20000 + m.c1) && cells.get(m.r1 * 20000 + m.c1).text !== '') { maxR = Math.max(maxR, m.r2); maxC = Math.max(maxC, m.c2); } }

  // 図形・画像・グラフ
  const anchors = [];
  const drRel = relOfType(await loadRels(zip, sh.path), '/drawing');
  if (drRel) {
    const dd = await zip.xml(drRel.target), drels = await loadRels(zip, drRel.target);
    if (dd) for (const a of Array.from(dd.documentElement.children)) {
      const from = kid(a, 'from'), to = kid(a, 'to');
      const pos = e => e ? { c: num(kid(e, 'col') && kid(e, 'col').textContent) + 1, co: num(kid(e, 'colOff') && kid(e, 'colOff').textContent) / EMU_PX, r: num(kid(e, 'row') && kid(e, 'row').textContent) + 1, ro: num(kid(e, 'rowOff') && kid(e, 'rowOff').textContent) / EMU_PX } : null;
      const ext = kid(a, 'ext');
      const item = { from: pos(from), to: pos(to), w: ext ? num(at(ext, 'cx')) / EMU_PX : 0, h: ext ? num(at(ext, 'cy')) / EMU_PX : 0 };
      if (!item.from) continue;
      const blip = all(a, 'blip')[0], chart = all(a, 'chart')[0];
      if (blip) { const rel = drels[rAt(blip, 'embed')]; item.img = rel ? media[rel.target] : null; item.kind = 'img'; }
      else if (chart) { const rel = drels[rAt(chart, 'id')]; item.chart = rel && rel.target; item.kind = 'chart'; }
      else if (all(a, 'txBody').length) { item.kind = 'text'; item.text = all(all(a, 'txBody')[0], 'p').map(p => all(p, 't').map(t => t.textContent).join('')).join('\n'); }
      else continue;
      anchors.push(item);
      const end = item.to || item.from;
      maxR = Math.max(maxR, end.r); maxC = Math.max(maxC, end.c);
    }
  }
  if (!maxR || !maxC) return null;

  // 印刷範囲
  let ranges = [{ r1: 1, c1: 1, r2: maxR, c2: maxC }];
  if (sh.printArea && !opt.ignorePrintArea) {
    const pr = sh.printArea.split(/,(?=(?:[^']*'[^']*')*[^']*$)/).map(parseRange).filter(Boolean)
      .map(r => ({ r1: r.r1, c1: r.c1, r2: Math.min(r.r2, maxR), c2: Math.min(r.c2, maxC) })).filter(r => r.r2 >= r.r1 && r.c2 >= r.c1);
    if (pr.length) ranges = pr;
  }
  let note = '';
  const LIMIT_R = 5000, LIMIT_C = 200;
  ranges = ranges.map(r => {
    if (r.r2 - r.r1 + 1 > LIMIT_R || r.c2 - r.c1 + 1 > LIMIT_C) note = `「${sh.name}」は大きすぎるため先頭${LIMIT_R}行×${LIMIT_C}列までを出力`;
    return { r1: r.r1, c1: r.c1, r2: Math.min(r.r2, r.r1 + LIMIT_R - 1), c2: Math.min(r.c2, r.c1 + LIMIT_C - 1) };
  });

  const ps = kid(ws, 'pageSetup'), spr = dig(ws, 'sheetPr', 'pageSetUpPr');
  let fit = opt.fit ? 'page' : 'width';
  if (!opt.fit && spr && /^(1|true)$/.test(at(spr, 'fitToPage') || '')) {
    const fh = at(ps, 'fitToHeight'), fw = at(ps, 'fitToWidth');
    if ((fh == null || fh === '1') && (fw == null || fw === '1')) fit = 'page';
  }
  const orientAttr = ps && at(ps, 'orientation');
  const mdw = S.mdw || 7;
  const baseW = num(at(fp, 'baseColWidth'), 8);
  const defPx = fp && at(fp, 'defaultColWidth') && num(at(fp, 'defaultColWidth')) >= baseW + 0.9
    ? Math.round(num(at(fp, 'defaultColWidth')) * mdw)
    : Math.ceil(((fp && at(fp, 'defaultColWidth') ? num(at(fp, 'defaultColWidth')) : baseW) * mdw + 5) / 8) * 8;
  const colPx = c => colHidden[c] ? 0 : (colW[c] != null ? Math.round(colW[c] * mdw) : defPx);
  const scale = fit === 'width' && ps && at(ps, 'scale') && !(spr && /^(1|true)$/.test(at(spr, 'fitToPage') || '')) ? Math.min(4, Math.max(0.1, num(at(ps, 'scale'), 100) / 100)) : 1;
  const po = kid(ws, 'printOptions');
  const gridLines = po && /^(1|true)$/.test(at(po, 'gridLines') || '');
  const center = po && /^(1|true)$/.test(at(po, 'horizontalCentered') || '');
  const breaks = new Set(all(kid(ws, 'rowBreaks'), 'brk').map(b => +at(b, 'id')));
  let titles = null;
  if (sh.printTitles) {
    const m = /\$?(\d+):\$?(\d+)/.exec(sh.printTitles.split(',').find(x => /\$?\d+:\$?\d+\s*$/.test(x.replace(/^.*!/, ''))) || '');
    if (m) titles = { r1: +m[1], r2: +m[2] };
  }
  const rowPt = r => rowHidden[r] ? 0 : (rowH[r] ?? defRowH);
  const mergeAt = new Map(), covered = new Set();
  for (const m of merges) {
    mergeAt.set(m.r1 * 20000 + m.c1, m);
    for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) if (r !== m.r1 || c !== m.c1) covered.add(r * 20000 + c);
  }

  let html = '';
  for (const R of ranges) {
    // 印刷タイトル行（毎ページ繰り返す見出し）：範囲の先頭にあればそれを、範囲より上なら先頭に追加して見出しにする
    const tMode = titles && ranges.length === 1 ? (titles.r2 < R.r1 ? 'above' : titles.r1 >= R.r1 && titles.r2 <= R.r2 ? 'inside' : null) : null;
    let tw = 0;
    const colX = {};
    let cg = '<colgroup>';
    for (let c = R.c1; c <= R.c2; c++) { colX[c] = tw; const w = colPx(c); if (!w) continue; tw += w; cg += `<col style="width:${w}px">`; }
    cg += '</colgroup>';
    colX[R.c2 + 1] = tw;
    let body = '', y = 0;
    const rowY = {};
    const rowOrder = [];
    if (tMode === 'above') for (let r = titles.r1; r <= titles.r2; r++) rowOrder.push([r, true]);
    for (let r = R.r1; r <= R.r2; r++) rowOrder.push([r, tMode === 'inside' && r >= titles.r1 && r <= titles.r2]);
    const hasText = (r, c) => { const k = r * 20000 + c; if (covered.has(k) || mergeAt.has(k)) return true; const x = cells.get(k); return !!(x && x.text !== ''); };
    for (const [r, isTitle] of rowOrder) {
      if (!(tMode === 'above' && isTitle)) rowY[r] = y;
      const h = rowPt(r);
      if (!h) continue;
      y += h * 4 / 3;
      const trc = [fit !== 'page' && breaks.has(r - 1) && r > R.r1 && !(tMode === 'above' && isTitle) ? 'brk' : '', isTitle ? 'ttl' : ''].filter(Boolean).join(' ');
      let tr = `<tr style="height:${h}pt"${trc ? ` class="${trc}"` : ''}>`;
      for (let c = R.c1; c <= R.c2; c++) {
        if (colHidden[c]) continue;
        const k = r * 20000 + c;
        if (covered.has(k)) continue;
        const cell = cells.get(k);
        const m = mergeAt.get(k);
        let span = '';
        if (m) {
          let cs = 0, rs = 0;
          for (let cc = c; cc <= Math.min(m.c2, R.c2); cc++) if (!colHidden[cc]) cs++;
          for (let rr = r; rr <= Math.min(m.r2, R.r2); rr++) if (!rowHidden[rr]) rs++;
          if (cs > 1) span += ` colspan="${cs}"`;
          if (rs > 1) span += ` rowspan="${rs}"`;
        }
        const s = cell ? cell.s : (colStyle[c] || 0);
        const xf = S.xfs[s] || {};
        let clip = false;
        if (cell && cell.text !== '' && !cell.isNum && !xf.wrap && !m) {
          let nc = c + 1; while (nc <= R.c2 && colHidden[nc]) nc++;
          clip = nc <= R.c2 && hasText(r, nc);
        }
        const cls = `x${s}${cell && cell.isNum ? ' n' : ''}${m ? ' m' : ''}${clip ? ' clip' : ''}`;
        let inner = cell ? (cell.html || esc(cell.text)) : '';
        if (inner && xf.wrap) {
          let hp = 0; for (let rr = r; rr <= (m ? Math.min(m.r2, R.r2) : r); rr++) hp += rowPt(rr);
          inner = `<div class="w" style="max-height:${hp}pt">${inner}</div>`;
        }
        tr += `<td class="${cls}"${span}${cell && cell.color ? ` style="color:${cell.color}"` : ''}>${inner}</td>`;
      }
      body += tr + '</tr>';
    }
    rowY[R.r2 + 1] = y;
    let over = '';
    for (const a of anchors) {
      if (a.from.r < R.r1 || a.from.r > R.r2 || a.from.c < R.c1 || a.from.c > R.c2) continue;
      const left = (colX[a.from.c] || 0) + a.from.co, top = (rowY[a.from.r] || 0) + a.from.ro;
      let w = a.w, h = a.h;
      if (a.to && !w) {
        const tc = Math.min(a.to.c, R.c2 + 1), trr = Math.min(a.to.r, R.r2 + 1);
        w = (colX[tc] ?? tw) + (a.to.c <= R.c2 ? a.to.co : 0) - left;
        h = (rowY[trr] ?? y) + (a.to.r <= R.r2 ? a.to.ro : 0) - top;
      }
      if (w <= 0 || h <= 0) continue;
      const pos = `left:${left}px;top:${top}px;width:${w}px;height:${h}px`;
      if (a.kind === 'img') over += a.img ? `<img class="xl-img" src="${a.img}" style="${pos}" alt="">` : `<div class="xl-img ph" style="${pos}">画像（表示できない形式）</div>`;
      else if (a.kind === 'chart' && a.chart) over += `<div class="xl-img" style="${pos}">${await renderChart(zip, a.chart, w * 0.75, h * 0.75, { theme })}</div>`;
      else if (a.kind === 'text') over += `<div class="xl-img xl-text" style="${pos}">${esc(a.text)}</div>`;
    }
    html += `<div class="xl-wrap" style="width:${tw}px"><table class="xl${gridLines ? ' grid' : ''}" style="width:${tw}px">${cg}<tbody>${body}</tbody></table>${over}</div>`;
  }
  return { html, orient: orientAttr === 'landscape' ? 'landscape' : orientAttr === 'portrait' ? 'portrait' : 'auto', fit, note, scale, center };
}
