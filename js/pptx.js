'use strict';
/* PowerPoint (.pptx/.pptm/.ppsx) → HTML */

async function pptSlides(zip) {
  const pres = await zip.xml('ppt/presentation.xml');
  if (!pres) throw new Error('PowerPointファイルとして読めませんでした');
  const rels = await loadRels(zip, 'ppt/presentation.xml');
  const sz = all(pres, 'sldSz')[0];
  const slides = [];
  for (const s of all(pres, 'sldId')) {
    const rel = rels[rAt(s, 'id')];
    if (!rel) continue;
    slides.push({ path: rel.target });
  }
  return { pres, slides, W: num(at(sz, 'cx'), 9144000), H: num(at(sz, 'cy'), 6858000) };
}

async function inspectPptx(zip) {
  const { slides } = await pptSlides(zip);
  let hidden = 0;
  for (const s of slides) {
    const t = await zip.text(s.path);
    if (t && /<p:sld\b[^>]*\bshow="(0|false)"/.test(t)) hidden++;
  }
  return { total: slides.length, hidden, unit: 'スライド' };
}

const PH_MAP = { ctrTitle: 'title', subTitle: 'body', obj: 'body' };
function phInfo(sp) {
  const nv = sp && (kid(sp, 'nvSpPr') || kid(sp, 'nvPicPr') || kid(sp, 'nvGraphicFramePr') || kid(sp, 'nvGrpSpPr'));
  const ph = nv && dig(nv, 'nvPr', 'ph');
  if (!ph) return null;
  return { type: at(ph, 'type') || 'body', idx: at(ph, 'idx'), hasType: !!at(ph, 'type') };
}
function findPh(tree, info) {
  if (!tree || !info) return null;
  const shapes = all(tree, 'sp').concat(all(tree, 'pic'));
  const withPh = shapes.map(s => [s, phInfo(s)]).filter(x => x[1]);
  if (info.idx != null) { const m = withPh.find(([, p]) => p.idx === info.idx); if (m) return m[0]; }
  const t = PH_MAP[info.type] || info.type;
  let m = withPh.find(([, p]) => p.type === info.type);
  if (!m) m = withPh.find(([, p]) => (PH_MAP[p.type] || p.type) === t);
  return m ? m[0] : null;
}

async function loadPart(zip, path, cache) {
  if (cache[path]) return cache[path];
  const doc = await zip.xml(path);
  const rels = await loadRels(zip, path);
  cache[path] = { doc, rels, path };
  return cache[path];
}

async function renderPptx(zip, opt, urls, report) {
  const { slides, W, H } = await pptSlides(zip);
  const media = await loadMedia(zip, 'ppt/media/', urls);
  const cache = {}, themes = {};
  const sections = [], notes = [];
  const Wpt = W / EMU_PT, Hpt = H / EMU_PT;
  let n = 0;
  for (const s of slides) {
    n++;
    const slide = await loadPart(zip, s.path, cache);
    if (!slide.doc) continue;
    const root = slide.doc.documentElement;
    if (/^(0|false)$/.test(at(root, 'show') || '') && !opt.hidden) continue;
    report && report(`スライド ${n}`);
    const layRel = relOfType(slide.rels, '/slideLayout');
    const layout = layRel ? await loadPart(zip, layRel.target, cache) : null;
    const masRel = layout && relOfType(layout.rels, '/slideMaster');
    const master = masRel ? await loadPart(zip, masRel.target, cache) : null;
    const thRel = master && relOfType(master.rels, '/theme');
    const thPath = thRel ? thRel.target : 'ppt/theme/theme1.xml';
    if (!themes[thPath]) themes[thPath] = await loadTheme(zip, thPath);
    const theme = themes[thPath];
    const mroot = master && master.doc && master.doc.documentElement;
    const clrMap = {};
    const cm = mroot && kid(mroot, 'clrMap');
    if (cm) for (const a of cm.attributes) clrMap[a.localName] = a.value;
    const ovr = all(root, 'overrideClrMapping')[0] || (layout && layout.doc && all(layout.doc, 'overrideClrMapping')[0]);
    if (ovr) for (const a of ovr.attributes) clrMap[a.localName] = a.value;
    const ctx = { zip, theme, clrMap, media, slide, layout, master, opt, autoNum: {} };
    try {
      const html = await renderSlide(ctx, root, Wpt, Hpt);
      sections.push({ html, orient: Wpt >= Hpt ? 'landscape' : 'portrait', fit: 'page', label: `スライド${n}` });
    } catch (e) {
      notes.push(`スライド${n}を読めませんでした（${e.message}）`);
    }
  }
  return { css: '', sections, notes };
}

function bgOf(ctx, root, part) {
  const bg = root && dig(root, 'cSld', 'bg');
  if (!bg) return null;
  const pr = kid(bg, 'bgPr');
  if (pr) return fillCss(ctx, pr, part);
  const ref = kid(bg, 'bgRef');
  if (ref) {
    const c = dmlColor(ref, ctx);
    const idx = num(at(ref, 'idx'));
    const fmt = ctx.theme.fmt;
    if (fmt && idx >= 1001) {
      const list = kid(fmt, 'bgFillStyleLst');
      const f = list && list.children[idx - 1001];
      if (f) {
        const rgb = dmlRGB(ref, ctx);
        return fillCss(Object.assign({}, ctx, { phClr: rgb }), { children: [f] }, part) || c;
      }
    }
    return c;
  }
  return null;
}

function fillCss(ctx, spPr, part) {
  if (!spPr) return null;
  for (const c of spPr.children) {
    switch (c.localName) {
      case 'noFill': return 'transparent';
      case 'solidFill': return dmlColor(c, ctx);
      case 'gradFill': {
        const gs = all(c, 'gs').map(g => [num(at(g, 'pos')) / 1000, dmlColor(g, ctx)]).filter(x => x[1]).sort((a, b) => a[0] - b[0]);
        if (!gs.length) return null;
        if (gs.length === 1) return gs[0][1];
        const lin = kid(c, 'lin');
        const ang = lin ? num(at(lin, 'ang')) / 60000 + 90 : 180;
        return `linear-gradient(${ang}deg,${gs.map(([p, col]) => `${col} ${p}%`).join(',')})`;
      }
      case 'blipFill': {
        const b = kid(c, 'blip');
        const rel = b && part.rels[rAt(b, 'embed')];
        const url = rel && ctx.media[rel.target];
        return url ? `url(${url}) center/100% 100% no-repeat` : null;
      }
      case 'pattFill': return dmlColor(kid(c, 'fgClr'), ctx);
      default: break;
    }
  }
  return null;
}

async function renderSlide(ctx, root, W, H) {
  const { slide, layout, master } = ctx;
  const lroot = layout && layout.doc && layout.doc.documentElement;
  const mroot = master && master.doc && master.doc.documentElement;
  const bg = bgOf(ctx, root, slide) || bgOf(ctx, lroot, layout) || bgOf(ctx, mroot, master) || '#fff';
  let h = '';
  const showMaster = at(root, 'showMasterSp') !== '0' && at(root, 'showMasterSp') !== 'false';
  if (showMaster && mroot && (!lroot || (at(lroot, 'showMasterSp') !== '0' && at(lroot, 'showMasterSp') !== 'false'))) {
    h += await tree(ctx, dig(mroot, 'cSld', 'spTree'), master, 'master', null);
  }
  if (showMaster && lroot) h += await tree(ctx, dig(lroot, 'cSld', 'spTree'), layout, 'layout', null);
  h += await tree(ctx, dig(root, 'cSld', 'spTree'), slide, 'slide', null);
  return `<div class="slide" style="width:${W}pt;height:${H}pt;background:${esc(bg)}">${h}</div>`;
}

function xfrmOf(el) {
  const x = el && (kid(el, 'xfrm') || (el.localName === 'xfrm' ? el : null));
  if (!x) return null;
  const off = kid(x, 'off'), ext = kid(x, 'ext');
  if (!off || !ext) return null;
  return {
    x: num(at(off, 'x')), y: num(at(off, 'y')), w: num(at(ext, 'cx')), h: num(at(ext, 'cy')),
    rot: num(at(x, 'rot')) / 60000, fh: at(x, 'flipH') === '1', fv: at(x, 'flipV') === '1',
    chOff: kid(x, 'chOff'), chExt: kid(x, 'chExt'),
  };
}
const applyT = (t, x) => t ? { x: t.ox + (x.x - t.cx) * t.sx, y: t.oy + (x.y - t.cy) * t.sy, w: x.w * t.sx, h: x.h * t.sy, rot: x.rot, fh: x.fh, fv: x.fv } : x;

async function tree(ctx, el, part, level, T) {
  if (!el) return '';
  let h = '';
  for (const c of el.children) {
    try {
      switch (c.localName) {
        case 'sp': h += await shape(ctx, c, part, level, T); break;
        case 'cxnSp': h += await shape(ctx, c, part, level, T); break;
        case 'pic': h += picture(ctx, c, part, level, T); break;
        case 'grpSp': {
          const gx = xfrmOf(kid(c, 'grpSpPr'));
          let T2 = T;
          if (gx && gx.chOff && gx.chExt) {
            const g = applyT(T, gx);
            const chw = num(at(gx.chExt, 'cx')) || 1, chh = num(at(gx.chExt, 'cy')) || 1;
            T2 = { ox: g.x, oy: g.y, cx: num(at(gx.chOff, 'x')), cy: num(at(gx.chOff, 'y')), sx: g.w / chw, sy: g.h / chh };
          }
          h += await tree(ctx, c, part, level, T2);
          break;
        }
        case 'graphicFrame': h += await frame(ctx, c, part, level, T); break;
        case 'AlternateContent': { const fb = kid(c, 'Fallback') || kid(c, 'Choice'); if (fb) h += await tree(ctx, fb, part, level, T); break; }
        default: break;
      }
    } catch (e) { console.warn(e); }
  }
  return h;
}

function placeholderChain(ctx, sp, level) {
  const info = phInfo(sp);
  if (!info) return { info: null, chain: [] };
  const lt = ctx.layout && ctx.layout.doc && dig(ctx.layout.doc.documentElement, 'cSld', 'spTree');
  const mt = ctx.master && ctx.master.doc && dig(ctx.master.doc.documentElement, 'cSld', 'spTree');
  const chain = [];
  if (level === 'slide') { const l = findPh(lt, info); if (l) chain.push(l); const m = findPh(mt, phInfo(l) || info); if (m) chain.push(m); }
  else if (level === 'layout') { const m = findPh(mt, info); if (m) chain.push(m); }
  return { info, chain };
}

function posStyle(x) {
  const st = [`left:${x.x / EMU_PT}pt`, `top:${x.y / EMU_PT}pt`, `width:${Math.max(0, x.w) / EMU_PT}pt`, `height:${Math.max(0, x.h) / EMU_PT}pt`];
  if (x.rot) st.push(`transform:rotate(${x.rot}deg)`);
  return st.join(';');
}

async function shape(ctx, sp, part, level, T) {
  const { info, chain } = placeholderChain(ctx, sp, level);
  if (info && level !== 'slide') return ''; // レイアウト／マスターの枠は描かない
  const spPr = kid(sp, 'spPr');
  let x = xfrmOf(spPr);
  if (!x) for (const c of chain) { x = xfrmOf(kid(c, 'spPr')); if (x) break; }
  if (!x) return '';
  x = applyT(T, x);
  const style = kid(sp, 'style');
  let fill = fillCss(ctx, spPr, part);
  if (fill == null) for (const c of chain) { fill = fillCss(ctx, kid(c, 'spPr'), part); if (fill != null) break; }
  if (fill == null && style) { const fr = kid(style, 'fillRef'); if (fr && num(at(fr, 'idx')) > 0) fill = dmlColor(fr, ctx); }
  const ln = kid(spPr, 'ln');
  let stroke = null, sw = 0.75, dash = null;
  if (ln) {
    if (kid(ln, 'noFill')) stroke = 'none';
    else if (kid(ln, 'solidFill')) stroke = dmlColor(kid(ln, 'solidFill'), ctx);
    if (at(ln, 'w')) sw = num(at(ln, 'w')) / EMU_PT;
    const pd = at(kid(ln, 'prstDash'), 'val');
    if (pd && pd !== 'solid') dash = /dot/i.test(pd) ? `${sw},${sw * 2}` : `${sw * 4},${sw * 3}`;
  }
  if (stroke == null && style) { const lr = kid(style, 'lnRef'); if (lr && num(at(lr, 'idx')) > 0) stroke = dmlColor(lr, ctx); }
  const geomEl = kid(spPr, 'prstGeom'), cust = kid(spPr, 'custGeom');
  const prst = geomEl ? at(geomEl, 'prst') : cust ? 'cust' : 'rect';
  const wpt = x.w / EMU_PT, hpt = x.h / EMU_PT;
  let svg = '';
  const isLine = sp.localName === 'cxnSp' || /^(line|straightConnector1|bentConnector\d|curvedConnector\d)$/.test(prst);
  if (isLine) {
    const col = stroke && stroke !== 'none' ? stroke : (stroke === 'none' ? null : '#000');
    if (col) {
      let [x1, y1, x2, y2] = [0, 0, wpt, hpt];
      if (x.fh) [x1, x2] = [x2, x1];
      if (x.fv) [y1, y2] = [y2, y1];
      const mid = 'm' + Math.random().toString(36).slice(2, 8);
      const tail = ln && kid(ln, 'tailEnd') && at(kid(ln, 'tailEnd'), 'type') !== 'none';
      const head = ln && kid(ln, 'headEnd') && at(kid(ln, 'headEnd'), 'type') !== 'none';
      const mk = `<defs><marker id="${mid}" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="5" markerHeight="5" orient="auto-start-reverse"><path d="M0,0 L10,5 L0,10 z" fill="${col}"/></marker></defs>`;
      let d = `M${x1},${y1} L${x2},${y2}`;
      if (/bentConnector/.test(prst)) d = `M${x1},${y1} L${(x1 + x2) / 2},${y1} L${(x1 + x2) / 2},${y2} L${x2},${y2}`;
      svg = `<svg class="shp line" style="width:${Math.max(wpt, 1)}pt;height:${Math.max(hpt, 1)}pt" viewBox="0 0 ${Math.max(wpt, 1)} ${Math.max(hpt, 1)}">${mk}<path d="${d}" fill="none" stroke="${col}" stroke-width="${sw}"${dash ? ` stroke-dasharray="${dash}"` : ''}${tail ? ` marker-end="url(#${mid})"` : ''}${head ? ` marker-start="url(#${mid})"` : ''}/></svg>`;
    }
  } else if ((fill && fill !== 'transparent') || (stroke && stroke !== 'none')) {
    const isGrad = fill && /gradient|url\(/.test(fill);
    const d = geomPath(prst, wpt, hpt, geomEl, cust);
    const fl = !fill || fill === 'transparent' || isGrad ? 'none' : fill;
    const st = stroke && stroke !== 'none' ? ` stroke="${stroke}" stroke-width="${sw}"${dash ? ` stroke-dasharray="${dash}"` : ''}` : '';
    if (isGrad && (prst === 'rect' || prst === 'roundRect')) {
      svg = `<div class="shp" style="background:${esc(fill)};${prst === 'roundRect' ? `border-radius:${Math.min(wpt, hpt) * 0.1667}pt;` : ''}"></div>`;
      if (st) svg += `<svg class="shp" viewBox="0 0 ${wpt} ${hpt}" preserveAspectRatio="none"><path d="${d}" fill="none"${st}/></svg>`;
    } else {
      const flip = (x.fh || x.fv) ? ` style="transform:scale(${x.fh ? -1 : 1},${x.fv ? -1 : 1})"` : '';
      svg = `<svg class="shp" viewBox="0 0 ${wpt || 1} ${hpt || 1}" preserveAspectRatio="none"${flip}><path d="${d}" fill="${isGrad ? '#ccc' : fl}"${st}/></svg>`;
    }
  }
  const tx = kid(sp, 'txBody');
  const text = tx ? textBody(ctx, tx, sp, chain, info, level, x) : '';
  if (!svg && !text) return '';
  return `<div class="sp" style="${posStyle(x)}">${svg}${text}</div>`;
}

function geomPath(prst, w, h, geomEl, cust) {
  const adj = (name, def) => { const g = geomEl && all(geomEl, 'gd').find(e => at(e, 'name') === name); return g ? num((at(g, 'fmla') || '').split(' ')[1], def) : def; };
  const m = Math.min(w, h);
  switch (prst) {
    case 'ellipse': case 'flowChartConnector': { const rx = w / 2, ry = h / 2; return `M0,${ry} A${rx},${ry} 0 1 0 ${w},${ry} A${rx},${ry} 0 1 0 0,${ry} Z`; }
    case 'roundRect': case 'flowChartAlternateProcess': { const r = m * adj('adj', 16667) / 100000; return `M${r},0 H${w - r} Q${w},0 ${w},${r} V${h - r} Q${w},${h} ${w - r},${h} H${r} Q0,${h} 0,${h - r} V${r} Q0,0 ${r},0 Z`; }
    case 'triangle': case 'flowChartExtract': { const a = w * adj('adj', 50000) / 100000; return `M${a},0 L${w},${h} L0,${h} Z`; }
    case 'rtTriangle': return `M0,0 L0,${h} L${w},${h} Z`;
    case 'diamond': case 'flowChartDecision': return `M${w / 2},0 L${w},${h / 2} L${w / 2},${h} L0,${h / 2} Z`;
    case 'parallelogram': case 'flowChartInputOutput': { const a = m * adj('adj', 25000) / 100000; return `M${a},0 L${w},0 L${w - a},${h} L0,${h} Z`; }
    case 'trapezoid': { const a = m * adj('adj', 25000) / 100000; return `M${a},0 L${w - a},0 L${w},${h} L0,${h} Z`; }
    case 'homePlate': { const a = w - m * adj('adj', 50000) / 100000; return `M0,0 L${a},0 L${w},${h / 2} L${a},${h} L0,${h} Z`; }
    case 'chevron': { const a = m * adj('adj', 50000) / 100000; return `M0,0 L${w - a},0 L${w},${h / 2} L${w - a},${h} L0,${h} L${a},${h / 2} Z`; }
    case 'pentagon': return `M${w / 2},0 L${w},${h * 0.38} L${w * 0.81},${h} L${w * 0.19},${h} L0,${h * 0.38} Z`;
    case 'hexagon': { const a = m * adj('adj', 25000) / 100000; return `M${a},0 L${w - a},0 L${w},${h / 2} L${w - a},${h} L${a},${h} L0,${h / 2} Z`; }
    case 'octagon': { const a = m * adj('adj', 29289) / 100000; return `M${a},0 L${w - a},0 L${w},${a} L${w},${h - a} L${w - a},${h} L${a},${h} L0,${h - a} L0,${a} Z`; }
    case 'rightArrow': case 'leftArrow': {
      const sh = h * adj('adj1', 50000) / 100000, hl = m * adj('adj2', 50000) / 100000, y1 = (h - sh) / 2, y2 = (h + sh) / 2;
      const p = [[0, y1], [w - hl, y1], [w - hl, 0], [w, h / 2], [w - hl, h], [w - hl, y2], [0, y2]];
      return 'M' + p.map(([px, py]) => `${prst === 'leftArrow' ? w - px : px},${py}`).join(' L') + ' Z';
    }
    case 'upArrow': case 'downArrow': {
      const sw = w * adj('adj1', 50000) / 100000, hl = m * adj('adj2', 50000) / 100000, x1 = (w - sw) / 2, x2 = (w + sw) / 2;
      const p = [[x1, h], [x1, hl], [0, hl], [w / 2, 0], [w, hl], [x2, hl], [x2, h]];
      return 'M' + p.map(([px, py]) => `${px},${prst === 'downArrow' ? h - py : py}`).join(' L') + ' Z';
    }
    case 'star5': {
      let d = '';
      for (let i = 0; i < 10; i++) { const r = i % 2 ? 0.38 : 0.5, a = -Math.PI / 2 + i * Math.PI / 5; d += (i ? 'L' : 'M') + `${w / 2 + Math.cos(a) * r * w},${h / 2 + Math.sin(a) * r * h} `; }
      return d + 'Z';
    }
    case 'wedgeRectCallout': case 'wedgeRoundRectCallout': return `M0,0 H${w} V${h * 0.8} H${w * 0.4} L${w * 0.2},${h} L${w * 0.25},${h * 0.8} H0 Z`;
    case 'cust': {
      let d = '';
      for (const p of all(cust, 'path')) {
        const pw = num(at(p, 'w'), w) || w, ph = num(at(p, 'h'), h) || h, sx = w / pw, sy = h / ph;
        const pt = e => `${num(at(e, 'x')) * sx},${num(at(e, 'y')) * sy}`;
        for (const c of p.children) {
          const pts = kids(c, 'pt');
          if (c.localName === 'moveTo') d += 'M' + pt(pts[0]) + ' ';
          else if (c.localName === 'lnTo') d += 'L' + pt(pts[0]) + ' ';
          else if (c.localName === 'cubicBezTo') d += 'C' + pts.map(pt).join(' ') + ' ';
          else if (c.localName === 'quadBezTo') d += 'Q' + pts.map(pt).join(' ') + ' ';
          else if (c.localName === 'close') d += 'Z ';
        }
      }
      return d || `M0,0 H${w} V${h} H0 Z`;
    }
    default: return `M0,0 H${w} V${h} H0 Z`;
  }
}

function picture(ctx, pic, part, level, T) {
  const { info, chain } = placeholderChain(ctx, pic, level);
  if (info && level !== 'slide') return '';
  const spPr = kid(pic, 'spPr');
  let x = xfrmOf(spPr);
  if (!x) for (const c of chain) { x = xfrmOf(kid(c, 'spPr')); if (x) break; }
  if (!x) return '';
  x = applyT(T, x);
  const bf = kid(pic, 'blipFill'), b = kid(bf, 'blip');
  const rel = b && part.rels[rAt(b, 'embed')];
  const url = rel && ctx.media[rel.target];
  if (!url) return `<div class="sp ph" style="${posStyle(x)}">画像</div>`;
  const src = kid(bf, 'srcRect');
  const prst = at(kid(spPr, 'prstGeom'), 'val') || at(kid(spPr, 'prstGeom'), 'prst');
  const rad = prst === 'ellipse' ? 'border-radius:50%;' : '';
  const flip = (x.fh || x.fv) ? `transform:scale(${x.fh ? -1 : 1},${x.fv ? -1 : 1});` : '';
  if (src) {
    const l = num(at(src, 'l')) / 1000, t = num(at(src, 't')) / 1000, r = num(at(src, 'r')) / 1000, bt = num(at(src, 'b')) / 1000;
    const iw = 100 / Math.max(0.01, (100 - l - r) / 100), ih = 100 / Math.max(0.01, (100 - t - bt) / 100);
    return `<div class="sp" style="${posStyle(x)};overflow:hidden;${rad}"><img src="${url}" alt="" style="position:absolute;${flip}width:${iw}%;height:${ih}%;left:${-l * iw / 100}%;top:${-t * ih / 100}%"></div>`;
  }
  return `<div class="sp" style="${posStyle(x)};overflow:hidden;${rad}"><img src="${url}" alt="" style="width:100%;height:100%;display:block;${flip}"></div>`;
}

async function frame(ctx, gf, part, level, T) {
  const { info } = placeholderChain(ctx, gf, level);
  if (info && level !== 'slide') return '';
  let x = xfrmOf(gf);
  if (!x) return '';
  x = applyT(T, x);
  const gd = all(gf, 'graphicData')[0];
  const uri = gd ? at(gd, 'uri') || '' : '';
  const wpt = x.w / EMU_PT, hpt = x.h / EMU_PT;
  if (uri.endsWith('/table')) return `<div class="sp" style="${posStyle(x)};height:auto">${pptTable(ctx, all(gd, 'tbl')[0])}</div>`;
  if (uri.endsWith('/chart')) {
    const c = all(gd, 'chart')[0], rel = c && part.rels[rAt(c, 'id')];
    if (rel) return `<div class="sp" style="${posStyle(x)}">${await renderChart(ctx.zip, rel.target, wpt, hpt, ctx)}</div>`;
  }
  if (uri.endsWith('/diagram')) {
    // SmartArt は描画済みの図形（drawing）があればそれを使う
    const dm = all(gd, 'relIds')[0];
    const dataRel = dm && part.rels[rAt(dm, 'dm')];
    let drawPath = null;
    if (dataRel) {
      const dd = await ctx.zip.xml(dataRel.target);
      const ext = dd && all(dd, 'dataModelExt')[0];
      const rid = ext && at(ext, 'relId');
      if (rid && part.rels[rid]) drawPath = part.rels[rid].target;
    }
    if (!drawPath) { const r = Object.values(part.rels).find(r2 => /diagramDrawing/.test(r2.type)); if (r) drawPath = r.target; }
    if (drawPath) {
      const dp = await loadPart(ctx.zip, drawPath, {});
      const st = dp.doc && all(dp.doc, 'spTree')[0];
      if (st) {
        const T2 = { ox: x.x, oy: x.y, cx: 0, cy: 0, sx: 1, sy: 1 };
        return await tree(ctx, st, dp, 'diagram', T2);
      }
    }
    return `<div class="sp ph" style="${posStyle(x)}">SmartArt</div>`;
  }
  const blip = all(gf, 'blip')[0];
  if (blip) { const rel = part.rels[rAt(blip, 'embed')]; const url = rel && ctx.media[rel.target]; if (url) return `<div class="sp" style="${posStyle(x)}"><img src="${url}" alt="" style="width:100%;height:100%"></div>`; }
  return `<div class="sp ph" style="${posStyle(x)}">（未対応のオブジェクト）</div>`;
}

function pptTable(ctx, tbl) {
  if (!tbl) return '';
  const tp = kid(tbl, 'tblPr');
  const firstRow = at(tp, 'firstRow') === '1', band = at(tp, 'bandRow') === '1';
  const grid = kids(kid(tbl, 'tblGrid'), 'gridCol').map(g => num(at(g, 'w')) / EMU_PT);
  const acc = '#' + (ctx.theme.colors.accent1 || '4472C4');
  let h = `<table class="pt" style="width:${grid.reduce((a, b) => a + b, 0)}pt"><colgroup>${grid.map(w => `<col style="width:${w}pt">`).join('')}</colgroup>`;
  kids(tbl, 'tr').forEach((tr, ri) => {
    h += `<tr style="height:${num(at(tr, 'h')) / EMU_PT}pt">`;
    for (const tc of kids(tr, 'tc')) {
      if (at(tc, 'hMerge') === '1' || at(tc, 'vMerge') === '1') continue;
      const pr = kid(tc, 'tcPr');
      let bg = fillCss(ctx, pr, { rels: {} });
      let color = null;
      const isHead = firstRow && ri === 0;
      if (bg == null) {
        if (isHead) { bg = acc; color = '#fff'; }
        else if (band) bg = rgbCss(hex2rgb(acc).map(v => Math.round(v * (ri % 2 ? 0.2 : 0.35) + 255 * (ri % 2 ? 0.8 : 0.65))));
      }
      const st = [];
      if (bg && bg !== 'transparent') st.push('background:' + bg);
      for (const [k, side] of [['lnL', 'left'], ['lnR', 'right'], ['lnT', 'top'], ['lnB', 'bottom']]) {
        const l = kid(pr, k);
        if (l && !kid(l, 'noFill')) { const c = dmlColor(kid(l, 'solidFill'), ctx); if (c) st.push(`border-${side}:${num(at(l, 'w'), 12700) / EMU_PT}pt solid ${c}`); }
      }
      if (!st.some(s => s.startsWith('border'))) st.push('border:1px solid #fff');
      const anchor = at(pr, 'anchor');
      if (anchor) st.push('vertical-align:' + ({ t: 'top', ctr: 'middle', b: 'bottom' }[anchor] || 'top'));
      if (color) st.push('color:' + color + ';font-weight:bold');
      const gs = +(at(tc, 'gridSpan') || 1), rs = +(at(tc, 'rowSpan') || 1);
      const body = kid(tc, 'txBody');
      h += `<td${gs > 1 ? ` colspan="${gs}"` : ''}${rs > 1 ? ` rowspan="${rs}"` : ''} style="${esc(st.join(';'))}">${body ? paragraphs(ctx, body, [], 'other', 18, 1, color) : ''}</td>`;
    }
    h += '</tr>';
  });
  return h + '</table>';
}

// ---------- テキスト ----------
function lvlStyles(ctx, sp, chain, info, level) {
  // 優先順: 図形自身の lstStyle → レイアウト/マスターの同じ枠 → マスターの既定書式
  const list = [kid(kid(sp, 'txBody'), 'lstStyle')];
  for (const c of chain) list.push(kid(kid(c, 'txBody'), 'lstStyle'));
  const mroot = ctx.master && ctx.master.doc && ctx.master.doc.documentElement;
  const tx = mroot && kid(mroot, 'txStyles');
  const t = info ? (PH_MAP[info.type] || info.type) : 'other';
  const key = t === 'title' ? 'titleStyle' : (t === 'body' ? 'bodyStyle' : 'otherStyle');
  const ms = tx ? kid(tx, key) : null;
  if (ms) list.push(ms);
  return { list: list.filter(Boolean), kind: key, masterStyle: ms };
}

function textBody(ctx, tx, sp, chain, info, level, x) {
  const bp = [kid(tx, 'bodyPr'), ...chain.map(c => kid(kid(c, 'txBody'), 'bodyPr'))].filter(Boolean);
  const bAttr = n => { for (const b of bp) { const v = at(b, n); if (v != null) return v; } return null; };
  const anchor = bAttr('anchor') || 't';
  const ins = (n, d) => num(bAttr(n) ?? d) / EMU_PT;
  const auto = bp.map(b => kid(b, 'normAutofit')).find(Boolean);
  const scale = auto ? num(at(auto, 'fontScale'), 100000) / 100000 : 1;
  const lnRed = auto ? num(at(auto, 'lnSpcReduction'), 0) / 100000 : 0;
  const vert = bAttr('vert');
  const wrapNone = bAttr('wrap') === 'none';
  const { list, masterStyle } = lvlStyles(ctx, sp, chain, info, level);
  const style = kid(sp, 'style');
  const fontRef = style && kid(style, 'fontRef');
  const refColor = fontRef ? dmlColor(fontRef, ctx) : null;
  const inner = paragraphs(ctx, tx, list, info ? info.type : 'other', 18, scale, refColor, lnRed, masterStyle);
  if (!inner) return '';
  const st = [`padding:${ins('tIns', 45720)}pt ${ins('rIns', 91440)}pt ${ins('bIns', 45720)}pt ${ins('lIns', 91440)}pt`,
    `justify-content:${{ t: 'flex-start', ctr: 'center', b: 'flex-end' }[anchor] || 'flex-start'}`];
  if (wrapNone) st.push('white-space:nowrap');
  if (vert && /vert|eaVert/.test(vert)) st.push('writing-mode:vertical-rl');
  if (x && x.fh && x.fv) st.push('transform:rotate(180deg)');
  return `<div class="tx" style="${esc(st.join(';'))}">${inner}</div>`;
}

function paragraphs(ctx, tx, list, phType, defSz, scale = 1, refColor = null, lnRed = 0, masterStyle = null) {
  let h = '';
  const counters = {};
  const ps = kids(tx, 'p');
  const hasText = ps.some(p => all(p, 't').some(t => t.textContent.length));
  if (!hasText) return '';
  for (const p of ps) {
    const pPr = kid(p, 'pPr');
    const lvl = +(at(pPr, 'lvl') || 0);
    const lk = `lvl${lvl + 1}pPr`;
    const lv = [pPr, ...list.map(l => kid(l, lk)), ...list.map(l => kid(l, 'defPPr'))].filter(Boolean);
    const pAttr = n => { for (const e of lv) { const v = at(e, n); if (v != null) return v; } return null; };
    const pChild = n => { for (const e of lv) { const c = kid(e, n); if (c) return c; } return null; };
    const defR = lv.map(e => kid(e, 'defRPr')).filter(Boolean);
    const rAttr = (rPr, n) => { if (rPr && at(rPr, n) != null) return at(rPr, n); for (const e of defR) { const v = at(e, n); if (v != null) return v; } return null; };
    const rChild = (rPr, n) => { const c = rPr && kid(rPr, n); if (c) return c; for (const e of defR) { const k = kid(e, n); if (k) return k; } return null; };
    const algn = pAttr('algn');
    const marL = num(pAttr('marL')) / EMU_PT, indent = num(pAttr('indent')) / EMU_PT;
    const lnSpc = pChild('lnSpc'), spcBef = pChild('spcBef'), spcAft = pChild('spcAft');
    const spc = (e, sz) => { if (!e) return 0; const pts = kid(e, 'spcPts'), pct = kid(e, 'spcPct'); return pts ? num(at(pts, 'val')) / 100 : pct ? num(at(pct, 'val')) / 100000 * sz : 0; };
    const firstR = kids(p, 'r').map(r => kid(r, 'rPr'))[0] || kid(p, 'endParaRPr');
    const sz0 = num(rAttr(firstR, 'sz'), defSz * 100) / 100 * scale;
    const st = [];
    if (algn) st.push('text-align:' + ({ l: 'left', ctr: 'center', r: 'right', just: 'justify', dist: 'justify' }[algn] || 'left'));
    if (marL) st.push(`padding-left:${marL}pt`);
    if (indent) st.push(`text-indent:${indent}pt`);
    if (lnSpc) {
      const pct = kid(lnSpc, 'spcPct'), pts = kid(lnSpc, 'spcPts');
      if (pct) st.push(`line-height:${(1.2 * num(at(pct, 'val')) / 100000 * (1 - lnRed)).toFixed(3)}`);
      else if (pts) st.push(`line-height:${num(at(pts, 'val')) / 100}pt`);
    } else st.push(`line-height:${(1.2 * (1 - lnRed)).toFixed(3)}`);
    const b1 = spc(spcBef, sz0), a1 = spc(spcAft, sz0);
    if (b1) st.push(`margin-top:${b1}pt`);
    if (a1) st.push(`margin-bottom:${a1}pt`);
    st.push(`font-size:${sz0}pt`);
    // 箇条書き
    let bullet = '';
    const runs = Array.from(p.children).filter(c => ['r', 'br', 'fld'].includes(c.localName));
    const hasRunText = runs.some(r => r.localName !== 'br' && (kid(r, 't') || {}).textContent);
    if (hasRunText) {
      const firstBu = lv.find(e => kid(e, 'buNone') || kid(e, 'buChar') || kid(e, 'buAutoNum'));
      const bEl = firstBu && (kid(firstBu, 'buChar') || kid(firstBu, 'buAutoNum'));
      if (bEl) {
        let ch;
        if (bEl.localName === 'buChar') {
          ch = at(bEl, 'char') || '•';
          const code = ch.charCodeAt(0);
          if (code >= 0xF000 || /wingdings|symbol/i.test(at(pChild('buFont'), 'typeface') || '')) ch = { '§': '▪', 'Ø': '➢', 'ü': '✓', 'n': '■', 'q': '❑', 'v': '❖', 'l': '●', 'Ÿ': '•', 'o': '○' }[ch] || '•';
        } else {
          counters[lvl] = (counters[lvl] || (num(at(bEl, 'startAt'), 1) - 1)) + 1;
          for (const k in counters) if (+k > lvl) delete counters[k];
          const n = counters[lvl], t = at(bEl, 'type') || 'arabicPeriod';
          const base = /alphaLc/.test(t) ? String.fromCharCode(96 + n) : /alphaUc/.test(t) ? String.fromCharCode(64 + n) : /romanLc/.test(t) ? roman(n) : /romanUc/.test(t) ? roman(n).toUpperCase() : /circleNum/.test(t) ? String.fromCharCode(0x2460 + n - 1) : String(n);
          ch = /ParenBoth/.test(t) ? `(${base})` : /ParenR/.test(t) ? `${base})` : /Period/.test(t) ? `${base}.` : base;
        }
        const bc = pChild('buClr') ? dmlColor(pChild('buClr'), ctx) : null;
        const bs = pChild('buSzPct') ? num(at(pChild('buSzPct'), 'val'), 100000) / 100000 : 1;
        const w = indent < 0 ? -indent : sz0 * 1.2;
        bullet = `<span class="bu" style="width:${w}pt;${bc ? 'color:' + bc + ';' : ''}${bs !== 1 ? `font-size:${bs * 100}%;` : ''}">${esc(ch)}</span>`;
      }
    }
    if (!bullet && counters[lvl] && !pChild('buAutoNum')) delete counters[lvl];
    let inner = '';
    for (const r of runs) {
      if (r.localName === 'br') { inner += '<br>'; continue; }
      const t = kid(r, 't');
      const text = t ? t.textContent : '';
      if (!text) continue;
      const rPr = kid(r, 'rPr');
      const s = [];
      const sz = num(rAttr(rPr, 'sz'), defSz * 100) / 100 * scale;
      if (Math.abs(sz - sz0) > 0.01) s.push(`font-size:${sz}pt`);
      if (/^(1|true)$/.test(rAttr(rPr, 'b') || '')) s.push('font-weight:bold');
      if (/^(1|true)$/.test(rAttr(rPr, 'i') || '')) s.push('font-style:italic');
      const u = rAttr(rPr, 'u'), strike = rAttr(rPr, 'strike');
      const dec = [u && u !== 'none' && 'underline', strike && strike !== 'noStrike' && 'line-through'].filter(Boolean);
      if (dec.length) s.push('text-decoration:' + dec.join(' '));
      // 文字色の優先順: 文字の直接指定 → 図形/枠の書式 → 図形スタイル(fontRef) → マスター既定
      let col = null;
      if (rPr && kid(rPr, 'solidFill')) col = dmlColor(kid(rPr, 'solidFill'), ctx);
      if (!col) {
        const own = lv.filter(e => !masterStyle || e.parentElement !== masterStyle).map(e => kid(kid(e, 'defRPr'), 'solidFill')).find(Boolean);
        if (own) col = dmlColor(own, ctx);
        else if (refColor) col = refColor;
        else { const mc = defR.map(e => kid(e, 'solidFill')).find(Boolean); if (mc) col = dmlColor(mc, ctx); }
      }
      if (col) s.push('color:' + col);
      const hl = rPr && kid(rPr, 'highlight');
      if (hl) s.push('background:' + dmlColor(hl, ctx));
      const latin = at(rChild(rPr, 'latin'), 'typeface'), ea = at(rChild(rPr, 'ea'), 'typeface');
      s.push('font-family:' + fontStack([latin || '+mn-lt', ea || '+mn-ea'], ctx.theme, false));
      const base = rAttr(rPr, 'baseline');
      if (base && +base) s.push(`vertical-align:${+base > 0 ? 'super' : 'sub'};font-size:${sz * 0.65}pt`);
      const cap = rAttr(rPr, 'cap');
      if (cap === 'all') s.push('text-transform:uppercase');
      inner += `<span style="${esc(s.join(';'))}">${esc(text)}</span>`;
    }
    if (!inner) inner = '&#8203;';
    h += `<p class="pp" style="${esc(st.join(';'))}">${bullet}${inner}</p>`;
  }
  return h;
}
