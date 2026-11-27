'use strict';
/* OfficePDF Web — 共通処理（ZIP展開・XML・色・フォント・グラフ）
   すべてブラウザ内で処理します。外部への通信はしません（index.html の CSP で禁止）。 */

// ---------- DOM / XML ヘルパー ----------
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const kids = (el, n) => el ? Array.from(el.children).filter(c => c.localName === n) : [];
const kid = (el, n) => { if (!el) return null; for (const c of el.children) if (c.localName === n) return c; return null; };
const dig = (el, ...ns) => { for (const n of ns) { el = kid(el, n); if (!el) return null; } return el; };
const all = (el, n) => el ? Array.from(el.getElementsByTagNameNS('*', n)) : [];
const at = (el, n) => {
  if (!el) return null;
  if (el.hasAttribute(n)) return el.getAttribute(n);
  for (const a of el.attributes) if (a.localName === n && !(a.namespaceURI || '').includes('relationships')) return a.value;
  return null;
};
const rAt = (el, n) => {
  if (!el) return null;
  for (const a of el.attributes) if (a.localName === n && (a.namespaceURI || '').includes('relationships')) return a.value;
  return null;
};
const num = (v, d = 0) => { const n = parseFloat(v); return isFinite(n) ? n : d; };
const onOff = el => { if (!el) return undefined; const v = at(el, 'val'); return !(v === '0' || v === 'false' || v === 'off' || v === 'none'); };
const EMU_PT = 12700, EMU_PX = 9525;

// ---------- ZIP（ブラウザ標準の DecompressionStream を使用）----------
async function unzip(buf) {
  const dv = new DataView(buf), u8 = new Uint8Array(buf);
  let eocd = -1;
  for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) {
    if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('ZIP形式ではありません（古い形式 .xls/.doc/.ppt、パスワード付き、または破損）');
  const cnt = dv.getUint16(eocd + 10, true);
  let off = dv.getUint32(eocd + 16, true);
  const entries = new Map(), td = new TextDecoder();
  for (let n = 0; n < cnt && off + 46 <= u8.length; n++) {
    if (dv.getUint32(off, true) !== 0x02014b50) break;
    const method = dv.getUint16(off + 10, true), csize = dv.getUint32(off + 20, true);
    const nlen = dv.getUint16(off + 28, true), elen = dv.getUint16(off + 30, true), clen = dv.getUint16(off + 32, true);
    const loff = dv.getUint32(off + 42, true);
    const name = td.decode(u8.subarray(off + 46, off + 46 + nlen));
    entries.set(name, { method, csize, loff });
    off += 46 + nlen + elen + clen;
  }
  const lower = new Map([...entries.keys()].map(k => [k.toLowerCase(), k]));
  const z = {
    names: () => [...entries.keys()],
    has: n => entries.has(n) || lower.has(n.toLowerCase()),
    async bytes(name) {
      const e = entries.get(name) || entries.get(lower.get(name.toLowerCase()));
      if (!e) return null;
      const l = e.loff, nlen = dv.getUint16(l + 26, true), elen = dv.getUint16(l + 28, true);
      const start = l + 30 + nlen + elen, data = u8.subarray(start, start + e.csize);
      if (e.method === 0) return data.slice();
      if (e.method === 8) {
        const ds = new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
        return new Uint8Array(await new Response(ds).arrayBuffer());
      }
      throw new Error('未対応の圧縮形式です');
    },
    async text(name) { const b = await z.bytes(name); return b ? new TextDecoder().decode(b) : null; },
    async xml(name) {
      const t = await z.text(name);
      if (!t) return null;
      const d = new DOMParser().parseFromString(t, 'application/xml');
      return d.getElementsByTagName('parsererror').length ? null : d;
    },
  };
  return z;
}

function resolvePath(base, target) {
  try { target = decodeURIComponent(target); } catch (_) { /* そのまま */ }
  if (target.startsWith('/')) return target.slice(1);
  const parts = base.split('/'); parts.pop();
  for (const seg of target.split('/')) {
    if (seg === '..') parts.pop(); else if (seg && seg !== '.') parts.push(seg);
  }
  return parts.join('/');
}

async function loadRels(zip, part) {
  const i = part.lastIndexOf('/');
  const relPath = part.slice(0, i + 1) + '_rels/' + part.slice(i + 1) + '.rels';
  const doc = await zip.xml(relPath), map = {};
  if (doc) for (const r of all(doc, 'Relationship')) {
    const ext = r.getAttribute('TargetMode') === 'External';
    const t = r.getAttribute('Target') || '';
    map[r.getAttribute('Id')] = { type: r.getAttribute('Type') || '', target: ext ? t : resolvePath(part, t), external: ext };
  }
  return map;
}
const relOfType = (rels, suffix) => Object.values(rels).find(r => r.type.endsWith(suffix));

const MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp', tif: 'image/tiff', tiff: 'image/tiff' };
/** zip内の画像をすべて blob: URL にしておく（描画を同期処理にするため） */
async function loadMedia(zip, prefix, urls) {
  const media = {};
  for (const n of zip.names()) {
    if (!n.startsWith(prefix)) continue;
    const ext = n.split('.').pop().toLowerCase();
    if (!MIME[ext]) { media[n] = null; continue; } // emf/wmf 等は表示不可
    const b = await zip.bytes(n);
    const u = URL.createObjectURL(new Blob([b], { type: MIME[ext] }));
    urls.push(u); media[n] = u;
  }
  return media;
}

// ---------- 色 ----------
const hex2rgb = h => { h = String(h || '000000').replace('#', ''); if (h.length === 8) h = h.slice(2); const n = parseInt(h, 16) || 0; return [(n >> 16) & 255, (n >> 8) & 255, n & 255]; };
function rgb2hsl([r, g, b]) {
  r /= 255; g /= 255; b /= 255;
  const mx = Math.max(r, g, b), mn = Math.min(r, g, b); let h = 0, s = 0; const l = (mx + mn) / 2;
  if (mx !== mn) {
    const d = mx - mn; s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn);
    h = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; h /= 6;
  }
  return [h, s, l];
}
function hsl2rgb([h, s, l]) {
  l = Math.min(1, Math.max(0, l)); s = Math.min(1, Math.max(0, s));
  if (!s) return [l, l, l].map(v => Math.round(v * 255));
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
  const f = t => { t = (t + 1) % 1; return t < 1 / 6 ? p + (q - p) * 6 * t : t < 1 / 2 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p; };
  return [f(h + 1 / 3), f(h), f(h - 1 / 3)].map(v => Math.round(v * 255));
}
const rgbCss = (rgb, a = 1) => a < 1 ? `rgba(${rgb.join(',')},${+a.toFixed(3)})` : '#' + rgb.map(v => Math.max(0, Math.min(255, v)).toString(16).padStart(2, '0')).join('');
const PRST = { black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', grey: '808080', orange: 'FFA500', lightGray: 'D3D3D3', darkGray: 'A9A9A9' };
const CLR_TAGS = ['srgbClr', 'schemeClr', 'sysClr', 'prstClr', 'scrgbClr', 'hslClr'];

/** DrawingML の色（solidFill 等の入れ物を渡す）。ctx: {theme:{colors}, clrMap, phClr} */
function dmlRGB(c, ctx) {
  if (!c) return null;
  const el = CLR_TAGS.includes(c.localName) ? c : Array.from(c.children).find(x => CLR_TAGS.includes(x.localName));
  if (!el) return null;
  let rgb;
  switch (el.localName) {
    case 'srgbClr': rgb = hex2rgb(at(el, 'val')); break;
    case 'sysClr': rgb = hex2rgb(at(el, 'lastClr') || (at(el, 'val') === 'window' ? 'FFFFFF' : '000000')); break;
    case 'schemeClr': {
      let v = at(el, 'val');
      if (v === 'phClr' && ctx && ctx.phClr) { rgb = ctx.phClr.rgb.slice(); break; }
      v = (ctx && ctx.clrMap && ctx.clrMap[v]) || ({ bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' }[v]) || v;
      rgb = hex2rgb((ctx && ctx.theme && ctx.theme.colors[v]) || '000000'); break;
    }
    case 'prstClr': rgb = hex2rgb(PRST[at(el, 'val')] || '000000'); break;
    case 'scrgbClr': rgb = ['r', 'g', 'b'].map(k => Math.round(num(at(el, k)) / 100000 * 255)); break;
    case 'hslClr': rgb = hsl2rgb([num(at(el, 'hue')) / 21600000, num(at(el, 'sat')) / 100000, num(at(el, 'lum')) / 100000]); break;
    default: rgb = [0, 0, 0];
  }
  let a = 1;
  for (const m of el.children) {
    const v = num(at(m, 'val')) / 100000;
    switch (m.localName) {
      case 'alpha': a = v; break;
      case 'lumMod': { const h = rgb2hsl(rgb); h[2] *= v; rgb = hsl2rgb(h); break; }
      case 'lumOff': { const h = rgb2hsl(rgb); h[2] += v; rgb = hsl2rgb(h); break; }
      case 'satMod': { const h = rgb2hsl(rgb); h[1] *= v; rgb = hsl2rgb(h); break; }
      case 'tint': rgb = rgb.map(c2 => Math.round(c2 * v + 255 * (1 - v))); break;
      case 'shade': rgb = rgb.map(c2 => Math.round(c2 * v)); break;
      default: break;
    }
  }
  return { rgb, a };
}
const dmlColor = (c, ctx) => { const r = dmlRGB(c, ctx); return r ? rgbCss(r.rgb, r.a) : null; };

async function loadTheme(zip, path) {
  const theme = { colors: {}, fonts: {} };
  const d = path ? await zip.xml(path) : null;
  if (!d) {
    Object.assign(theme.colors, { dk1: '000000', lt1: 'FFFFFF', dk2: '44546A', lt2: 'E7E6E6', accent1: '4472C4', accent2: 'ED7D31', accent3: 'A5A5A5', accent4: 'FFC000', accent5: '5B9BD5', accent6: '70AD47', hlink: '0563C1', folHlink: '954F72' });
    return theme;
  }
  const cs = all(d, 'clrScheme')[0];
  if (cs) for (const c of cs.children) {
    const s = kid(c, 'srgbClr'), y = kid(c, 'sysClr');
    theme.colors[c.localName] = s ? at(s, 'val') : y ? (at(y, 'lastClr') || (at(y, 'val') === 'window' ? 'FFFFFF' : '000000')) : '000000';
  }
  const fs = all(d, 'fontScheme')[0];
  for (const k of ['majorFont', 'minorFont']) {
    const f = kid(fs, k); if (!f) continue;
    const jp = kids(f, 'font').find(x => at(x, 'script') === 'Jpan');
    theme.fonts[k] = { latin: at(kid(f, 'latin'), 'typeface'), ea: at(kid(f, 'ea'), 'typeface') || (jp && at(jp, 'typeface')) || '' };
  }
  theme.fmt = all(d, 'fmtScheme')[0] || null;
  return theme;
}

// ---------- フォント ----------
const SANS_FB = '"Hiragino Sans","Hiragino Kaku Gothic ProN","Yu Gothic","YuGothic","Meiryo","Noto Sans JP","Noto Sans CJK JP",sans-serif';
const SERIF_FB = '"Hiragino Mincho ProN","Yu Mincho","YuMincho","MS Mincho","Noto Serif JP","Noto Serif CJK JP",serif';
function fontStack(names, theme, preferSerif) {
  const list = [];
  for (let n of names) {
    if (!n) continue;
    if (n.startsWith('+')) { // +mj-lt / +mn-ea など
      const f = theme && theme.fonts[n.startsWith('+mj') ? 'majorFont' : 'minorFont'];
      n = f ? (n.endsWith('ea') ? f.ea : f.latin) : '';
    }
    if (n && !list.includes(n)) list.push(n);
  }
  const sans = list.some(n => /gothic|ゴシック|meiryo|メイリオ|arial|calibri|helvetica|segoe|sans|ヒラギノ角|aptos|verdana|tahoma|游ゴ|ＭＳ Ｐゴ|ms pgothic|ud デジタル/i.test(n));
  const serif = list.some(n => /mincho|明朝|times|century|serif|georgia|cambria/i.test(n));
  const fb = serif || (preferSerif && !sans) ? SERIF_FB : SANS_FB;
  return list.map(n => `"${n.replace(/["\\]/g, '')}"`).concat(fb).join(',');
}

// ---------- グラフ（キャッシュ値からSVGを描く。Excel / PowerPoint 共通）----------
async function renderChart(zip, path, wPt, hPt, ctx) {
  const d = await zip.xml(path);
  const box = (msg) => `<div class="chart-ph" style="width:${wPt}pt;height:${hPt}pt">${esc(msg)}</div>`;
  if (!d) return box('グラフ');
  const plot = all(d, 'plotArea')[0];
  if (!plot) return box('グラフ');
  const txt = el => el ? all(el, 't').map(t => t.textContent).join('') : '';
  const titleEl = all(d, 'title')[0];
  const autoDel = all(d, 'autoTitleDeleted')[0];
  let title = titleEl ? txt(titleEl) : '';
  const types = ['barChart', 'bar3DChart', 'lineChart', 'line3DChart', 'pieChart', 'pie3DChart', 'doughnutChart', 'areaChart', 'scatterChart'];
  const chartEl = Array.from(plot.children).find(c => types.includes(c.localName));
  if (!chartEl) return box('グラフ（この種類は未対応）');
  const type = chartEl.localName.replace('3D', '').replace('Chart', '');
  const cache = el => {
    if (!el) return [];
    const c = all(el, 'numCache')[0] || all(el, 'strCache')[0] || all(el, 'multiLvlStrCache')[0] || all(el, 'strLit')[0] || all(el, 'numLit')[0];
    if (!c) return [];
    const n = num(at(kid(c, 'ptCount'), 'val'), 0), out = new Array(n).fill('');
    for (const p of kids(kid(c, 'lvl') || c, 'pt')) out[+at(p, 'idx')] = kid(p, 'v') ? kid(p, 'v').textContent : '';
    return out;
  };
  const accents = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'];
  const series = kids(chartEl, 'ser').map((s, i) => {
    const sp = kid(s, 'spPr');
    const fill = sp && (dmlColor(kid(sp, 'solidFill'), ctx) || dmlColor(kid(kid(sp, 'ln'), 'solidFill'), ctx));
    const pts = {};
    for (const dp of kids(s, 'dPt')) { const f = dmlColor(kid(kid(dp, 'spPr'), 'solidFill'), ctx); if (f) pts[at(kid(dp, 'idx'), 'val')] = f; }
    return {
      name: cache(kid(s, 'tx')).join('') || txt(kid(s, 'tx')) || `系列${i + 1}`,
      cats: cache(kid(s, 'cat')).length ? cache(kid(s, 'cat')) : cache(kid(s, 'xVal')),
      vals: (cache(kid(s, 'val')).length ? cache(kid(s, 'val')) : cache(kid(s, 'yVal'))).map(v => num(v, NaN)),
      color: fill || rgbCss(hex2rgb((ctx.theme && ctx.theme.colors[accents[i % 6]]) || '4472C4')),
      pts,
    };
  });
  if (!series.length) return box('グラフ');
  if (!title && !autoDel && series.length === 1 && type !== 'scatter') title = series[0].name;
  if (autoDel && at(autoDel, 'val') === '1' && !titleEl) title = '';
  const W = wPt, H = hPt, pad = 6, fs = Math.max(6, Math.min(10, H / 22));
  let svg = '';
  const titleH = title ? fs * 1.8 : 0;
  const legendH = fs * 1.8;
  if (title) svg += `<text x="${W / 2}" y="${pad + fs * 1.2}" font-size="${fs * 1.3}" text-anchor="middle" font-weight="bold">${esc(title)}</text>`;
  const cats = series[0].cats.length ? series[0].cats : series[0].vals.map((_, i) => String(i + 1));
  if (type === 'pie' || type === 'doughnut') {
    const s = series[0], tot = s.vals.reduce((a, v) => a + (isFinite(v) && v > 0 ? v : 0), 0) || 1;
    const cx = W * 0.38, cy = titleH + (H - titleH) / 2, r = Math.max(5, Math.min(W * 0.33, (H - titleH) / 2 - pad));
    let ang = -Math.PI / 2;
    s.vals.forEach((v, i) => {
      if (!(v > 0)) return;
      const a2 = ang + v / tot * Math.PI * 2;
      const col = s.pts[i] || rgbCss(hex2rgb(ctx.theme.colors[accents[i % 6]] || '4472C4'));
      const large = a2 - ang > Math.PI ? 1 : 0;
      const p = (a) => `${cx + r * Math.cos(a)},${cy + r * Math.sin(a)}`;
      svg += v / tot > 0.9999 ? `<circle cx="${cx}" cy="${cy}" r="${r}" fill="${col}"/>` : `<path d="M${cx},${cy} L${p(ang)} A${r},${r} 0 ${large} 1 ${p(a2)} Z" fill="${col}" stroke="#fff" stroke-width="0.5"/>`;
      ang = a2;
    });
    if (type === 'doughnut') svg += `<circle cx="${cx}" cy="${cy}" r="${r * 0.5}" fill="#fff"/>`;
    cats.forEach((c, i) => {
      const y = titleH + pad + i * fs * 1.5;
      if (y > H - fs) return;
      const col = s.pts[i] || rgbCss(hex2rgb(ctx.theme.colors[accents[i % 6]] || '4472C4'));
      svg += `<rect x="${W * 0.76}" y="${y}" width="${fs}" height="${fs}" fill="${col}"/><text x="${W * 0.76 + fs * 1.4}" y="${y + fs * 0.9}" font-size="${fs}">${esc(c)}</text>`;
    });
  } else {
    const horiz = type === 'bar' && at(kid(chartEl, 'barDir'), 'val') === 'bar';
    const grouping = at(kid(chartEl, 'grouping'), 'val') || 'clustered';
    const stacked = /stacked/i.test(grouping);
    const n = Math.max(...series.map(s => s.vals.length));
    let mx = 0, mn = 0;
    for (let i = 0; i < n; i++) {
      if (stacked) { let p = 0, q = 0; series.forEach(s => { const v = s.vals[i]; if (v > 0) p += v; else if (v < 0) q += v; }); mx = Math.max(mx, p); mn = Math.min(mn, q); }
      else series.forEach(s => { const v = s.vals[i]; if (isFinite(v)) { mx = Math.max(mx, v); mn = Math.min(mn, v); } });
    }
    if (/percentStacked/.test(grouping)) { mx = 1; mn = 0; }
    const step = niceStep((mx - mn) || 1);
    mx = Math.ceil(mx / step) * step || step; mn = Math.floor(mn / step) * step;
    const axisW = fs * 4, x0 = pad + (horiz ? fs * 6 : axisW), y0 = titleH + pad, x1 = W - pad, y1 = H - legendH - fs * 2;
    const pw = Math.max(1, x1 - x0), ph = Math.max(1, y1 - y0);
    const vPos = v => horiz ? x0 + (v - mn) / (mx - mn) * pw : y1 - (v - mn) / (mx - mn) * ph;
    for (let v = mn; v <= mx + step / 2; v += step) {
      const p = vPos(v), lab = fmtAxis(v);
      svg += horiz ? `<line x1="${p}" y1="${y0}" x2="${p}" y2="${y1}" stroke="#ddd" stroke-width="0.5"/><text x="${p}" y="${y1 + fs * 1.2}" font-size="${fs}" text-anchor="middle">${lab}</text>`
        : `<line x1="${x0}" y1="${p}" x2="${x1}" y2="${p}" stroke="#ddd" stroke-width="0.5"/><text x="${x0 - 3}" y="${p + fs * 0.35}" font-size="${fs}" text-anchor="end">${lab}</text>`;
    }
    const band = (horiz ? ph : pw) / n;
    const totals = [];
    if (/percentStacked/.test(grouping)) for (let i = 0; i < n; i++) totals[i] = series.reduce((a, s) => a + Math.abs(s.vals[i] || 0), 0) || 1;
    if (type === 'bar') {
      const gap = band * 0.2, bw = stacked ? band - 2 * gap : (band - 2 * gap) / series.length;
      const base = [], baseN = [];
      series.forEach((s, si) => s.vals.forEach((v0, i) => {
        if (!isFinite(v0)) return;
        const v = totals.length ? v0 / totals[i] : v0;
        const start = stacked ? (v >= 0 ? base[i] || 0 : baseN[i] || 0) : 0;
        const end = start + v;
        if (stacked) { if (v >= 0) base[i] = end; else baseN[i] = end; }
        const a = vPos(Math.min(start, end)), b = vPos(Math.max(start, end));
        const off = (horiz ? y0 : x0) + band * i + gap + (stacked ? 0 : bw * si);
        const col = s.pts[i] || s.color;
        svg += horiz ? `<rect x="${a}" y="${off}" width="${Math.max(0, b - a)}" height="${bw}" fill="${col}"/>`
          : `<rect x="${off}" y="${b}" width="${bw}" height="${Math.max(0, a - b)}" fill="${col}"/>`;
      }));
    } else {
      const acc = [];
      series.forEach(s => {
        const pts = [];
        s.vals.forEach((v0, i) => {
          if (!isFinite(v0)) return;
          let v = totals.length ? v0 / totals[i] : v0;
          if (stacked) { acc[i] = (acc[i] || 0) + v; v = acc[i]; }
          pts.push([x0 + band * (i + 0.5), vPos(v)]);
        });
        if (!pts.length) return;
        if (type === 'area') svg += `<path d="M${pts[0][0]},${vPos(0)} ${pts.map(p => 'L' + p.join(',')).join(' ')} L${pts[pts.length - 1][0]},${vPos(0)} Z" fill="${s.color}" opacity="0.75"/>`;
        else {
          if (type !== 'scatter' || kid(chartEl, 'scatterStyle') && /line/i.test(at(kid(chartEl, 'scatterStyle'), 'val'))) svg += `<polyline points="${pts.map(p => p.join(',')).join(' ')}" fill="none" stroke="${s.color}" stroke-width="1.5"/>`;
          pts.forEach(p => { svg += `<circle cx="${p[0]}" cy="${p[1]}" r="1.8" fill="${s.color}"/>`; });
        }
      });
    }
    svg += horiz ? `<line x1="${vPos(0)}" y1="${y0}" x2="${vPos(0)}" y2="${y1}" stroke="#888" stroke-width="0.7"/>` : `<line x1="${x0}" y1="${vPos(0)}" x2="${x1}" y2="${vPos(0)}" stroke="#888" stroke-width="0.7"/>`;
    const every = Math.max(1, Math.ceil(n * fs * (horiz ? 1.3 : 3) / (horiz ? ph : pw)));
    cats.forEach((c, i) => {
      if (i % every) return;
      const p = (horiz ? y0 : x0) + band * (i + 0.5);
      svg += horiz ? `<text x="${x0 - 3}" y="${p + fs * 0.35}" font-size="${fs}" text-anchor="end">${esc(String(c).slice(0, 14))}</text>`
        : `<text x="${p}" y="${y1 + fs * 1.2}" font-size="${fs}" text-anchor="middle">${esc(String(c).slice(0, 12))}</text>`;
    });
    if (series.length > 1 || all(d, 'legend').length) {
      let lx = x0; const ly = H - legendH + fs * 0.2;
      series.forEach(s => {
        svg += `<rect x="${lx}" y="${ly}" width="${fs}" height="${fs}" fill="${s.color}"/><text x="${lx + fs * 1.3}" y="${ly + fs * 0.9}" font-size="${fs}">${esc(s.name)}</text>`;
        lx += fs * 2.5 + String(s.name).length * fs * 0.9;
      });
    }
  }
  return `<svg class="chart" viewBox="0 0 ${W} ${H}" width="${W}pt" height="${H}pt" font-family='${SANS_FB.replace(/'/g, '')}' fill="#333">${svg}</svg>`;
}
function niceStep(range) {
  const raw = range / 5, p = Math.pow(10, Math.floor(Math.log10(raw))), f = raw / p;
  return (f < 1.5 ? 1 : f < 3 ? 2 : f < 7 ? 5 : 10) * p;
}
function fmtAxis(v) {
  const a = Math.abs(v);
  if (a >= 1e8) return +(v / 1e8).toFixed(1) + '億';
  if (a >= 1e4 && a % 1e4 === 0) return +(v / 1e4).toFixed(1) + '万';
  return +v.toFixed(6) === Math.round(v) ? Math.round(v).toLocaleString('ja-JP') : (+v.toPrecision(4)).toLocaleString('ja-JP');
}
