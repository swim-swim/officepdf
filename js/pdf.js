'use strict';
/* 印刷機能を使わずにPDFファイルを作る。
   プレビューに描いた内容を canvas に描き直して画像化し、自前でPDFを組み立てます（通信なし）。
   iPhoneのホーム画面アプリでは window.print() が使えないため、こちらが標準の保存方法です。 */

const PDF_DPR = 2;               // 解像度（画面の2倍）
const JPEG_Q = 0.9;

// ---------- 1) 画面の内容を「描画命令リスト」に変換（同期的に一気に測る） ----------
function collectOps(inner) {
  const IR = inner.getBoundingClientRect();
  const ops = [];
  const range = document.createRange();
  const transparent = c => !c || c === 'transparent' || /rgba\([^)]*,\s*0\)$/.test(c);

  function clipOf(parentClip, el, cs, x, y, w, h) {
    if (cs.overflow === 'visible' && cs.overflowX === 'visible' && cs.overflowY === 'visible') return parentClip;
    const r = parseFloat(cs.borderTopLeftRadius) || 0;
    const ell = /%/.test(cs.borderTopLeftRadius) ? parseFloat(cs.borderTopLeftRadius) >= 50 : r >= Math.min(w, h) / 2 - 0.5 && r > 0;
    return { x, y, w, h, ell, parent: parentClip };
  }

  function walk(el, clip) {
    const cs = getComputedStyle(el);
    if (cs.display === 'none' || cs.visibility === 'hidden') return;
    const r = el.getBoundingClientRect();
    const x = r.left - IR.left, y = r.top - IR.top, w = r.width, h = r.height;
    const rot = el._rot || 0;
    if (rot) ops.push({ t: 'push', rot, cx: x + w / 2, cy: y + h / 2 });
    const tag = el.tagName.toLowerCase();
    if (tag !== 'svg' && w > 0 && h > 0) {
      const radius = /%/.test(cs.borderTopLeftRadius) ? Math.min(w, h) * parseFloat(cs.borderTopLeftRadius) / 100 : parseFloat(cs.borderTopLeftRadius) || 0;
      if (!transparent(cs.backgroundColor)) ops.push({ t: 'rect', x, y, w, h, fill: cs.backgroundColor, radius, clip });
      const bi = cs.backgroundImage;
      if (bi && bi !== 'none') {
        const m = /url\(["']?([^"')]+)["']?\)/.exec(bi);
        if (m) ops.push({ t: 'bgimg', x, y, w, h, url: m[1], clip });
        else if (/linear-gradient/.test(bi)) ops.push({ t: 'grad', x, y, w, h, css: bi, radius, clip });
      }
      const sides = [];
      for (const s of ['Top', 'Right', 'Bottom', 'Left']) {
        const bw = parseFloat(cs['border' + s + 'Width']) || 0, bs = cs['border' + s + 'Style'];
        if (bw > 0 && bs !== 'none' && bs !== 'hidden' && !transparent(cs['border' + s + 'Color'])) sides.push({ s, bw, bs, c: cs['border' + s + 'Color'] });
      }
      if (sides.length) ops.push({ t: 'border', x, y, w, h, sides, radius, clip });
    }
    if (tag === 'img') {
      if (el.complete && el.naturalWidth) {
        const tr = el.style.transform || '';
        ops.push({ t: 'img', x, y, w, h, el, clip, fx: /scale\(-1/.test(tr), fy: /scale\([^,]*,\s*-1/.test(tr) });
      }
    } else if (tag === 'svg') {
      const tr = el.style.transform || '';
      const clone = el.cloneNode(true);
      clone.removeAttribute('style');
      clone.removeAttribute('class');
      clone.setAttribute('width', w);
      clone.setAttribute('height', h);
      if (!clone.getAttribute('font-family')) clone.setAttribute('font-family', cs.fontFamily.replace(/"/g, "'"));
      ops.push({ t: 'svg', x, y, w, h, data: new XMLSerializer().serializeToString(clone), clip, fx: /scale\(-1/.test(tr), fy: /scale\([^,]*,\s*-1/.test(tr) });
    } else {
      const c2 = clipOf(clip, el, cs, x, y, w, h);
      for (const n of el.childNodes) {
        if (n.nodeType === 3) textOps(n, c2);
        else if (n.nodeType === 1) walk(n, c2);
      }
    }
    if (rot) ops.push({ t: 'pop' });
  }

  function decoOf(el) {
    const d = { u: false, s: false };
    for (let e = el; e && e !== inner; e = e.parentElement) {
      const c = getComputedStyle(e);
      const l = c.textDecorationLine || c.textDecoration || '';
      if (/underline/.test(l)) d.u = true;
      if (/line-through/.test(l)) d.s = true;
      if (/^(block|table-cell|list-item|flex)$/.test(c.display)) break;
    }
    return d;
  }

  function textOps(node, clip) {
    const s = node.textContent;
    if (!s || !/\S| /.test(s)) return;
    const el = node.parentElement;
    const cs = getComputedStyle(el);
    if (cs.visibility === 'hidden') return;
    const font = `${cs.fontStyle} ${cs.fontWeight} ${cs.fontSize} ${cs.fontFamily}`;
    const base = { font, color: cs.color, deco: decoOf(el), clip, size: parseFloat(cs.fontSize) };
    range.selectNodeContents(node);
    const rects = range.getClientRects();
    const simple = rects.length === 1 && (/^pre|nowrap/.test(cs.whiteSpace) ? !/\n/.test(s) : !/^\s|\s$|\s\s/.test(s));
    if (simple) {
      const rr = rects[0];
      ops.push(Object.assign({ t: 'text', x: rr.left - IR.left, y: rr.top - IR.top, w: rr.width, h: rr.height, str: s }, base));
      return;
    }
    // 折り返しや空白を含む文字列は1文字ずつ位置を測り、同じ行ごとにまとめる
    let run = null;
    const chars = Array.from(s);
    let idx = 0;
    for (const ch of chars) {
      const len = ch.length;
      range.setStart(node, idx); range.setEnd(node, idx + len);
      idx += len;
      const rr = range.getClientRects()[0];
      if (!rr || rr.width === 0 || /[\n\r\t]/.test(ch)) { if (run && ch === ' ' && rr) run.str += ' '; continue; }
      const cx = rr.left - IR.left, cy = rr.top - IR.top;
      if (run && Math.abs(cy - run.y) < 1 && Math.abs(cx - (run.x + run.w)) < Math.max(2, rr.width * 0.6)) {
        run.str += ch; run.w = cx + rr.width - run.x;
      } else {
        if (run) ops.push(run);
        run = Object.assign({ t: 'text', x: cx, y: cy, w: rr.width, h: rr.height, str: ch }, base);
      }
    }
    if (run) ops.push(run);
  }

  walk(inner, null);
  return ops;
}

// ---------- 2) 描画命令を canvas に描く ----------
function loadImg(url) {
  return new Promise(res => { const i = new Image(); i.onload = () => res(i); i.onerror = () => res(null); i.src = url; });
}
async function prepareOps(ops) {
  const cache = {};
  for (const op of ops) {
    if (op.t === 'svg') {
      const u = URL.createObjectURL(new Blob([op.data], { type: 'image/svg+xml' }));
      op.img = await loadImg(u);
      URL.revokeObjectURL(u);
    } else if (op.t === 'bgimg') {
      op.img = cache[op.url] || (cache[op.url] = await loadImg(op.url));
    }
  }
}

function applyClip(ctx, clip) {
  const chain = [];
  for (let c = clip; c; c = c.parent) chain.push(c);
  for (const c of chain.reverse()) {
    ctx.beginPath();
    if (c.ell) ctx.ellipse(c.x + c.w / 2, c.y + c.h / 2, c.w / 2, c.h / 2, 0, 0, Math.PI * 2);
    else ctx.rect(c.x, c.y, c.w, c.h);
    ctx.clip();
  }
}
function rrect(ctx, x, y, w, h, r) {
  r = Math.min(r || 0, w / 2, h / 2);
  ctx.beginPath();
  if (r > 0 && r >= Math.min(w, h) / 2 - 0.5 && Math.abs(w - h) > 1) { ctx.ellipse(x + w / 2, y + h / 2, w / 2, h / 2, 0, 0, Math.PI * 2); return; }
  ctx.moveTo(x + r, y); ctx.arcTo(x + w, y, x + w, y + h, r); ctx.arcTo(x + w, y + h, x, y + h, r); ctx.arcTo(x, y + h, x, y, r); ctx.arcTo(x, y, x + w, y, r); ctx.closePath();
}
function gradient(ctx, op) {
  const m = /linear-gradient\((.*)\)\s*$/.exec(op.css);
  if (!m) return null;
  const parts = m[1].split(/,(?![^(]*\))/).map(s => s.trim());
  let ang = 180;
  if (/deg$/.test(parts[0])) ang = parseFloat(parts.shift());
  else if (/^to /.test(parts[0])) { const d = parts.shift(); ang = { 'to top': 0, 'to right': 90, 'to bottom': 180, 'to left': 270 }[d] ?? 180; }
  const a = (ang - 90) * Math.PI / 180, cx = op.x + op.w / 2, cy = op.y + op.h / 2;
  const L = Math.abs(op.w * Math.cos(a)) / 2 + Math.abs(op.h * Math.sin(a)) / 2;
  const g = ctx.createLinearGradient(cx - Math.cos(a) * L, cy - Math.sin(a) * L, cx + Math.cos(a) * L, cy + Math.sin(a) * L);
  parts.forEach((p, i) => {
    const mm = /^(.*?)(?:\s+([\d.]+)%)?$/.exec(p);
    try { g.addColorStop(mm[2] != null ? Math.min(1, parseFloat(mm[2]) / 100) : i / Math.max(1, parts.length - 1), mm[1]); } catch (_) { /* 無視 */ }
  });
  return g;
}

function drawOps(ctx, ops) {
  const stack = [];
  for (const op of ops) {
    if (op.t === 'push') { ctx.save(); stack.push(1); ctx.translate(op.cx, op.cy); ctx.rotate(op.rot * Math.PI / 180); ctx.translate(-op.cx, -op.cy); continue; }
    if (op.t === 'pop') { if (stack.pop()) ctx.restore(); continue; }
    ctx.save();
    if (op.clip) applyClip(ctx, op.clip);
    switch (op.t) {
      case 'rect': ctx.fillStyle = op.fill; rrect(ctx, op.x, op.y, op.w, op.h, op.radius); ctx.fill(); break;
      case 'grad': { const g = gradient(ctx, op); if (g) { ctx.fillStyle = g; rrect(ctx, op.x, op.y, op.w, op.h, op.radius); ctx.fill(); } break; }
      case 'bgimg': if (op.img) ctx.drawImage(op.img, op.x, op.y, op.w, op.h); break;
      case 'img': case 'svg': {
        const im = op.t === 'img' ? op.el : op.img;
        if (!im) break;
        ctx.translate(op.x + (op.fx ? op.w : 0), op.y + (op.fy ? op.h : 0));
        ctx.scale(op.fx ? -1 : 1, op.fy ? -1 : 1);
        try { ctx.drawImage(im, 0, 0, op.w, op.h); } catch (_) { /* 描けない画像は飛ばす */ }
        break;
      }
      case 'border': {
        for (const sd of op.sides) {
          ctx.strokeStyle = sd.c;
          ctx.lineWidth = sd.bs === 'double' ? Math.max(0.5, sd.bw / 3) : sd.bw;
          ctx.setLineDash(sd.bs === 'dashed' ? [sd.bw * 3, sd.bw * 2] : sd.bs === 'dotted' ? [sd.bw, sd.bw * 1.5] : []);
          const hw = sd.bw / 2;
          const seg = {
            Top: [op.x, op.y + hw, op.x + op.w, op.y + hw], Bottom: [op.x, op.y + op.h - hw, op.x + op.w, op.y + op.h - hw],
            Left: [op.x + hw, op.y, op.x + hw, op.y + op.h], Right: [op.x + op.w - hw, op.y, op.x + op.w - hw, op.y + op.h],
          }[sd.s];
          if (op.radius > 0 && op.sides.length === 4 && sd.s === 'Top') { rrect(ctx, op.x + hw, op.y + hw, op.w - sd.bw, op.h - sd.bw, op.radius); ctx.stroke(); break; }
          const lines = sd.bs === 'double' ? [0, 1] : [0];
          for (const k of lines) {
            const off = k ? (sd.s === 'Top' || sd.s === 'Left' ? 1 : -1) * sd.bw * 2 / 3 : (sd.bs === 'double' ? (sd.s === 'Top' || sd.s === 'Left' ? -1 : 1) * sd.bw / 3 : 0);
            const v = sd.s === 'Top' || sd.s === 'Bottom';
            ctx.beginPath();
            ctx.moveTo(seg[0] + (v ? 0 : off), seg[1] + (v ? off : 0));
            ctx.lineTo(seg[2] + (v ? 0 : off), seg[3] + (v ? off : 0));
            ctx.stroke();
          }
        }
        break;
      }
      case 'text': {
        ctx.font = op.font;
        ctx.fillStyle = op.color;
        ctx.textBaseline = 'alphabetic';
        const m = ctx.measureText(op.str);
        const asc = m.fontBoundingBoxAscent || op.size * 0.88, desc = m.fontBoundingBoxDescent || op.size * 0.12;
        const base = op.y + (op.h - (asc + desc)) / 2 + asc;
        const ratio = m.width > 0 ? op.w / m.width : 1;
        if (ratio > 0.75 && ratio < 1.33 && Math.abs(ratio - 1) > 0.01) {
          ctx.save(); ctx.translate(op.x, 0); ctx.scale(ratio, 1); ctx.fillText(op.str, 0, base); ctx.restore();
        } else ctx.fillText(op.str, op.x, base);
        if (op.deco.u || op.deco.s) {
          ctx.strokeStyle = op.color; ctx.lineWidth = Math.max(0.5, op.size / 16);
          for (const [on, yy] of [[op.deco.u, base + desc * 0.5], [op.deco.s, base - asc * 0.35]]) {
            if (!on) continue;
            ctx.beginPath(); ctx.moveTo(op.x, yy); ctx.lineTo(op.x + op.w, yy); ctx.stroke();
          }
        }
        break;
      }
      default: break;
    }
    ctx.restore();
  }
  while (stack.pop()) ctx.restore();
}

// ---------- 3) 改ページ位置 ----------
function breakPoints(inner, z) {
  const IR = inner.getBoundingClientRect();
  const soft = new Set(), hard = [];
  for (const el of inner.querySelectorAll('tr, p, .pp, .wimg, .tb, table, .xl-wrap, .sheet-name, .chart, .chart-ph')) {
    const r = el.getBoundingClientRect();
    soft.add(Math.round((r.bottom - IR.top) * z * 10) / 10);
    if (el.tagName === 'P' || el.tagName === 'TABLE') soft.add(Math.round((r.top - IR.top) * z * 10) / 10);
  }
  for (const el of inner.querySelectorAll('.pbr, tr.brk')) hard.push((el.getBoundingClientRect().top - IR.top) * z);
  return { soft: [...soft].sort((a, b) => a - b), hard: hard.sort((a, b) => a - b) };
}
function slices(total, pageH, bp, nextH = pageH) {
  const out = [];
  let pos = 0;
  while (pos < total - 1) {
    const ph = out.length ? nextH : pageH;
    let end = pos + ph;
    const hb = bp.hard.find(v => v > pos + 1 && v <= end);
    if (hb != null) end = hb;
    else if (end < total) {
      const cand = bp.soft.filter(v => v > pos + ph * 0.4 && v <= end);
      if (cand.length) end = cand[cand.length - 1];
    }
    end = Math.min(end, total);
    if (end - pos > 1 || hb == null) out.push([pos, end]);
    pos = end;
  }
  return out.length ? out : [[0, Math.max(1, total)]];
}

// ---------- 4) まとめてPDFにする ----------
async function canvasToJpeg(canvas) {
  const blob = await new Promise(r => canvas.toBlob(r, 'image/jpeg', JPEG_Q));
  if (blob) return new Uint8Array(await blob.arrayBuffer());
  const d = canvas.toDataURL('image/jpeg', JPEG_Q).split(',')[1];
  return Uint8Array.from(atob(d), c => c.charCodeAt(0));
}

async function buildPdf(pageEls, paper, onProgress) {
  const out = document.getElementById('output');
  const oldZoom = out.style.zoom;
  out.style.zoom = 1;
  const pages = [];
  try {
    for (let i = 0; i < pageEls.length; i++) {
      onProgress && onProgress(i + 1, pageEls.length);
      await new Promise(r => setTimeout(r, 0));
      const p = pageEls[i];
      const inner = p.firstElementChild;
      const z = parseFloat(inner.style.zoom) || 1;
      inner.style.zoom = 1;
      const rotated = [];
      for (const el of inner.querySelectorAll('[style*="rotate("]')) {
        const m = /rotate\(([-\d.]+)deg\)/.exec(el.style.transform);
        if (!m) continue;
        rotated.push([el, el.style.transform]);
        el._rot = +m[1];
        el.style.transform = el.style.transform.replace(/rotate\([^)]*\)/, '').trim();
      }
      try {
        const land = p.classList.contains('pg-land');
        const [pw0, ph0] = PAPER[paper] || PAPER.A4;
        const [pwMm, phMm] = land ? [ph0, pw0] : [pw0, ph0];
        const paperW = pwMm * PX_MM, paperH = phMm * PX_MM, mg = MARGIN_MM * PX_MM;
        const printW = paperW - mg * 2, printH = paperH - mg * 2;
        const ops = collectOps(inner);
        const bp = breakPoints(inner, z);
        const total = inner.scrollHeight * z;
        await prepareOps(ops);
        const fits = p.dataset.fit === 'page' || (total <= printH + 2 && !bp.hard.length);
        // 印刷タイトル（毎ページ繰り返す見出し行）
        const IR0 = inner.getBoundingClientRect();
        const ttl = Array.from(inner.querySelectorAll('table.xl tr.ttl'));
        let headTop = 0, headH = 0;
        if (ttl.length && inner.querySelectorAll('table.xl').length === 1) {
          const a = ttl[0].getBoundingClientRect(), b = ttl[ttl.length - 1].getBoundingClientRect();
          headTop = (a.top - IR0.top) * z; headH = (b.bottom - a.top) * z;
          if (headH > printH * 0.5) headH = 0;
        }
        const sl = fits ? [[0, total]] : slices(total, printH, bp, printH - headH);
        let si = 0;
        for (const [y0, y1] of sl) {
          const cv = document.createElement('canvas');
          cv.width = Math.round(paperW * PDF_DPR); cv.height = Math.round(paperH * PDF_DPR);
          const ctx = cv.getContext('2d');
          ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, cv.width, cv.height);
          ctx.scale(PDF_DPR, PDF_DPR);
          // 中央寄せ（スライド・1ページに収めたシート）
          const contentW = inner.scrollWidth * z;
          const dx = p.dataset.kind === 'ppt' || p.dataset.center ? Math.max(0, (printW - contentW) / 2) : 0;
          const dy = p.dataset.kind === 'ppt' ? Math.max(0, (printH - total) / 2) : 0;
          ctx.translate(mg + dx, mg + dy);
          if (si++ > 0 && headH > 0 && y0 > headTop + headH - 1) {
            ctx.save();
            ctx.beginPath(); ctx.rect(-1, 0, printW + 2, headH); ctx.clip();
            ctx.translate(0, -headTop); ctx.scale(z, z);
            drawOps(ctx, ops);
            ctx.restore();
            ctx.translate(0, headH);
          }
          ctx.beginPath(); ctx.rect(-1, 0, printW + 2, y1 - y0 + 0.5); ctx.clip();
          ctx.translate(0, -y0);
          ctx.scale(z, z);
          drawOps(ctx, ops);
          pages.push({ jpeg: await canvasToJpeg(cv), w: cv.width, h: cv.height, pw: pwMm * 72 / 25.4, ph: phMm * 72 / 25.4 });
          cv.width = cv.height = 0;
        }
      } finally {
        inner.style.zoom = z;
        for (const [el, tr] of rotated) { el.style.transform = tr; delete el._rot; }
      }
    }
  } finally {
    out.style.zoom = oldZoom;
  }
  return { blob: writePdf(pages), pages: pages.length };
}

function writePdf(pages) {
  const enc = new TextEncoder();
  const chunks = [];
  let len = 0;
  const offs = [];
  const push = d => { const b = typeof d === 'string' ? enc.encode(d) : d; chunks.push(b); len += b.length; };
  const obj = (id, fn) => { offs[id] = len; push(`${id} 0 obj\n`); fn(); push('\nendobj\n'); };
  push('%PDF-1.4\n'); push(new Uint8Array([37, 226, 227, 207, 211, 10]));
  const n = pages.length;
  obj(1, () => push('<< /Type /Catalog /Pages 2 0 R >>'));
  obj(2, () => push(`<< /Type /Pages /Count ${n} /Kids [${pages.map((_, i) => `${3 + i * 3} 0 R`).join(' ')}] >>`));
  pages.forEach((p, i) => {
    const pid = 3 + i * 3, cid = pid + 1, iid = pid + 2;
    const W = p.pw.toFixed(2), H = p.ph.toFixed(2);
    obj(pid, () => push(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${W} ${H}] /Resources << /XObject << /Im0 ${iid} 0 R >> >> /Contents ${cid} 0 R >>`));
    const cs = `q ${W} 0 0 ${H} 0 0 cm /Im0 Do Q`;
    obj(cid, () => push(`<< /Length ${cs.length} >>\nstream\n${cs}\nendstream`));
    obj(iid, () => {
      push(`<< /Type /XObject /Subtype /Image /Width ${p.w} /Height ${p.h} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${p.jpeg.length} >>\nstream\n`);
      push(p.jpeg); push('\nendstream');
    });
  });
  const total = 3 + n * 3;
  const xref = len;
  push(`xref\n0 ${total}\n0000000000 65535 f \n`);
  for (let i = 1; i < total; i++) push(String(offs[i]).padStart(10, '0') + ' 00000 n \n');
  push(`trailer\n<< /Size ${total} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`);
  return new Blob(chunks, { type: 'application/pdf' });
}
