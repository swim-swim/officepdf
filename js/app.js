'use strict';
/* OfficePDF Web — 画面とPDF出力（ブラウザの印刷機能で「PDFとして保存」） */

const $ = s => document.querySelector(s);
const state = { files: [], seq: 0, urls: [], renderToken: 0 };
const PAPER = { A4: [210, 297], A3: [297, 420], 'JIS-B5': [182, 257], letter: [215.9, 279.4] };
const MARGIN_MM = 10, PX_MM = 96 / 25.4;
const NAMED_PAGES = typeof CSS !== 'undefined' && CSS.supports && CSS.supports('page', 'land');
const KIND = { excel: { label: 'Excel', icon: '📗' }, word: { label: 'Word', icon: '📘' }, ppt: { label: 'PowerPoint', icon: '📙' } };
const EXT = { xlsx: 'excel', xlsm: 'excel', docx: 'word', docm: 'word', pptx: 'ppt', pptm: 'ppt', ppsx: 'ppt' };
const OLD = /\.(xls|xlsb|doc|ppt|pps|rtf|odt|ods|odp)$/i;

function opts() {
  return {
    hidden: $('#o-hidden').checked, fit: $('#o-fit').checked, ignorePrintArea: $('#o-ignore').checked,
    sheetName: $('#o-sheetname').checked, paper: $('#o-paper').value, orient: $('#o-orient').value,
  };
}

// ---------- ファイル追加 ----------
async function addFiles(list) {
  for (const file of list) {
    const ext = (file.name.split('.').pop() || '').toLowerCase();
    const f = { id: ++state.seq, file, name: file.name, kind: EXT[ext] || null, info: null, error: null, notes: [], status: '読み込み中…' };
    if (!f.kind) f.error = OLD.test(file.name) ? '古い形式／非対応形式です。Excel・Word・PowerPointで「.xlsx / .docx / .pptx」形式で保存し直すか、PC版をお使いください。' : '対応していない形式です';
    state.files.push(f);
  }
  renderList();
  for (const f of state.files) {
    if (f.info || f.error) continue;
    try {
      f.zip = await unzip(await f.file.arrayBuffer());
      f.info = f.kind === 'excel' ? await inspectXlsx(f.zip) : f.kind === 'word' ? await inspectDocx(f.zip) : await inspectPptx(f.zip);
      f.status = '';
    } catch (e) {
      f.error = e.message || String(e);
    }
    renderList();
  }
  await renderAll();
}

function countText(f) {
  const i = f.info;
  if (!i) return '';
  if (i.total == null) return i.unit === 'ページ' ? 'ページ数は出力時に確定' : '';
  return `${i.approx ? '約' : ''}${i.total}${i.unit}${i.hidden ? `（うち非表示 ${i.hidden}）` : ''}`;
}

function renderList() {
  const ul = $('#files');
  ul.innerHTML = '';
  for (const f of state.files) {
    const li = document.createElement('li');
    li.className = 'card' + (f.error ? ' err' : '');
    const k = KIND[f.kind] || { icon: '📄', label: '不明' };
    const out = f.outCount != null && f.kind !== 'word' ? `<span class="pill ok">出力 ${f.outCount}${f.kind === 'excel' ? 'シート' : '枚'}</span>` : f.outCount ? '<span class="pill ok">変換OK</span>' : '';
    li.innerHTML = `<div class="ico">${k.icon}</div>
      <div class="meta"><div class="name">${esc(f.name)}</div>
        <div class="sub">${esc(k.label)} ・ ${(f.file.size / 1024).toFixed(0)}KB ${f.info ? '・ <b>' + esc(countText(f)) + '</b>' : ''} ${out}</div>
        ${f.error ? `<div class="msg bad">✖ ${esc(f.error)}</div>` : ''}
        ${f.status ? `<div class="msg">${esc(f.status)}</div>` : ''}
        ${f.notes.map(n => `<div class="msg warn">⚠ ${esc(n)}</div>`).join('')}
      </div>
      <div class="acts">${!f.error && f.info ? `<button class="btn sm" data-print="${f.id}">PDF</button>` : ''}<button class="btn sm ghost" data-del="${f.id}" aria-label="削除">✕</button></div>`;
    ul.appendChild(li);
  }
  const ok = state.files.filter(f => f.info && !f.error).length;
  $('#count').textContent = state.files.length ? `${state.files.length}件（変換できるもの ${ok}件）` : '';
  $('#print-all').disabled = !ok;
  $('#clear').hidden = !state.files.length;
  $('#empty').hidden = !!state.files.length;
}

// ---------- 描画 ----------
async function renderAll() {
  const token = ++state.renderToken;
  state.urls.forEach(u => URL.revokeObjectURL(u));
  state.urls = [];
  const o = opts();
  const out = $('#output');
  out.innerHTML = '';
  let css = '';
  for (const f of state.files) {
    if (!f.info || f.error) continue;
    f.status = '変換中…'; f.notes = []; f.outCount = null; renderList();
    try {
      const fn = f.kind === 'excel' ? renderXlsx : f.kind === 'word' ? renderDocx : renderPptx;
      const res = await fn(f.zip, o, state.urls, msg => { if (token === state.renderToken) { f.status = `変換中… ${msg}`; } });
      if (token !== state.renderToken) return;
      css += res.css || '';
      f.notes = res.notes;
      f.outCount = res.sections.length;
      const group = document.createElement('div');
      group.className = 'file';
      group.dataset.id = f.id;
      group.innerHTML = res.sections.map(s => `<div class="page ${s.flow ? 'flow' : ''}" data-kind="${f.kind}" data-orient="${s.orient}" data-fit="${s.fit}"><div class="inner">${s.html}</div></div>`).join('');
      out.appendChild(group);
      if (!res.sections.length) f.notes.push('出力する内容がありません');
      f.status = '';
    } catch (e) {
      console.error(e);
      f.error = '変換できませんでした: ' + (e.message || e);
      f.status = '';
    }
    renderList();
  }
  $('#dyn-style').textContent = css;
  await layout();
}

function pageBox(paper, orient) {
  const [w, h] = PAPER[paper] || PAPER.A4;
  const [W, H] = orient === 'landscape' ? [h, w] : [w, h];
  return { w: (W - MARGIN_MM * 2) * PX_MM * 0.985, h: (H - MARGIN_MM * 2) * PX_MM * 0.975 };
}

async function layout() {
  const o = opts();
  const pages = Array.from(document.querySelectorAll('#output .page'));
  const imgs = Array.from(document.querySelectorAll('#output img')).filter(i => !i.complete);
  await Promise.all(imgs.map(i => new Promise(r => { i.onload = i.onerror = r; })));
  // 1) 向きを決める
  for (const p of pages) {
    const inner = p.firstElementChild;
    inner.style.zoom = 1;
    p.style.width = 'auto';
    const nat = { w: inner.scrollWidth, h: inner.scrollHeight };
    p._nat = nat;
    let orient = p.dataset.orient;
    if (p.dataset.kind !== 'ppt' && o.orient !== 'auto') orient = o.orient;
    if (orient === 'auto') orient = nat.w > pageBox(o.paper, 'portrait').w * 1.02 ? 'landscape' : 'portrait';
    p._orient = orient;
  }
  // 名前付きページ非対応のブラウザでは用紙の向きを1つに揃える
  let global = 'portrait';
  if (!NAMED_PAGES) {
    const land = pages.filter(p => p._orient === 'landscape').length;
    global = land > pages.length / 2 ? 'landscape' : 'portrait';
    if (o.orient !== 'auto' && !pages.some(p => p.dataset.kind === 'ppt')) global = o.orient;
  }
  // 2) 拡大縮小
  for (const p of pages) {
    const orient = NAMED_PAGES ? p._orient : global;
    const box = pageBox(o.paper, orient);
    const nat = p._nat;
    let z = 1;
    if (p.dataset.fit === 'page') {
      z = Math.min(box.w / nat.w, box.h / nat.h);
      if (p.dataset.kind !== 'ppt') z = Math.min(1, z);
    } else z = Math.min(1, box.w / nat.w);
    if (!isFinite(z) || z <= 0) z = 1;
    p.firstElementChild.style.zoom = z;
    p.style.width = box.w + 'px';
    if (!p.classList.contains('flow')) p.style.minHeight = '';
    p.classList.toggle('pg-land', orient === 'landscape');
    p.classList.toggle('pg-port', orient !== 'landscape');
  }
  const [pw, ph] = PAPER[o.paper] || PAPER.A4;
  const size = { A4: 'A4', A3: 'A3', 'JIS-B5': 'JIS-B5', letter: 'letter' }[o.paper] || 'A4';
  $('#page-style').textContent = NAMED_PAGES
    ? `@page{size:${size} portrait;margin:${MARGIN_MM}mm}@page land{size:${size} landscape;margin:${MARGIN_MM}mm}@page port{size:${size} portrait;margin:${MARGIN_MM}mm}.pg-land{page:land}.pg-port{page:port}`
    : `@page{size:${size} ${global};margin:${MARGIN_MM}mm}`;
  void pw; void ph;
  fitPreview();
  markFirst();
}

function fitPreview() {
  const out = $('#output');
  const maxW = Math.max(0, ...Array.from(out.querySelectorAll('.page')).map(p => parseFloat(p.style.width) || 0));
  const avail = out.parentElement.clientWidth - 16;
  out.style.zoom = maxW > avail ? (avail / maxW).toFixed(4) : 1;
}

function markFirst() {
  const vis = Array.from(document.querySelectorAll('#output .page')).filter(p => p.offsetParent !== null || document.body.classList.contains('printing'));
  document.querySelectorAll('#output .page.first').forEach(p => p.classList.remove('first'));
  const first = vis.find(p => !document.body.classList.contains('one') || p.closest('.file.sel'));
  if (first) first.classList.add('first');
}

// ---------- 印刷（PDF保存）----------
function doPrint(id) {
  const body = document.body;
  document.querySelectorAll('#output .file').forEach(g => g.classList.toggle('sel', id != null && g.dataset.id == id));
  body.classList.toggle('one', id != null);
  const f = id != null ? state.files.find(x => x.id == id) : null;
  const old = document.title;
  const d = new Date();
  document.title = f ? f.name.replace(/\.[^.]+$/, '') : `OfficePDF_${d.getFullYear()}${String(d.getMonth() + 1).padStart(2, '0')}${String(d.getDate()).padStart(2, '0')}`;
  markFirst();
  const restore = () => { document.title = old; body.classList.remove('one'); window.removeEventListener('afterprint', restore); };
  window.addEventListener('afterprint', restore);
  window.print();
  setTimeout(() => { if (document.title !== old && !matchMedia('print').matches) restore(); }, 60000);
}

// ---------- イベント ----------
function init() {
  const input = $('#file');
  input.addEventListener('change', () => { if (input.files.length) addFiles(Array.from(input.files)); input.value = ''; });
  $('#pick').addEventListener('click', () => input.click());
  $('#print-all').addEventListener('click', () => doPrint(null));
  $('#clear').addEventListener('click', () => { state.files = []; renderList(); renderAll(); });
  $('#files').addEventListener('click', e => {
    const b = e.target.closest('button'); if (!b) return;
    if (b.dataset.print) doPrint(b.dataset.print);
    if (b.dataset.del) { state.files = state.files.filter(f => f.id != b.dataset.del); renderList(); renderAll(); }
  });
  let t = null;
  for (const el of document.querySelectorAll('.opt input, .opt select')) {
    el.addEventListener('change', () => {
      clearTimeout(t);
      const reRender = ['o-hidden', 'o-fit', 'o-ignore', 'o-sheetname'].includes(el.id);
      t = setTimeout(() => reRender ? renderAll() : layout(), 120);
    });
  }
  window.addEventListener('resize', () => { clearTimeout(t); t = setTimeout(fitPreview, 150); });
  // PCではドラッグ＆ドロップも可
  const dz = document.body;
  dz.addEventListener('dragover', e => { e.preventDefault(); document.body.classList.add('drag'); });
  dz.addEventListener('dragleave', e => { if (!e.relatedTarget) document.body.classList.remove('drag'); });
  dz.addEventListener('drop', e => { e.preventDefault(); document.body.classList.remove('drag'); if (e.dataTransfer.files.length) addFiles(Array.from(e.dataTransfer.files)); });
  window.addEventListener('beforeprint', () => { document.body.classList.add('printing'); markFirst(); });
  window.addEventListener('afterprint', () => document.body.classList.remove('printing'));
  const ua = navigator.userAgent;
  const tip = /iPhone|iPad|iPod/.test(ua) || (/Macintosh/.test(ua) && 'ontouchend' in document)
    ? 'iPhone/iPad：印刷画面が開いたら、右上の共有ボタン（□↑）→「ファイルに保存」でPDFになります。'
    : /Android/.test(ua) ? 'Android：印刷画面の上部でプリンタを「PDFとして保存」にして、PDFボタンを押してください。'
      : 'PC：印刷画面で送信先を「PDFに保存」にしてください。';
  $('#tip').textContent = tip;
  if (!window.DecompressionStream) $('#compat').hidden = false;
  if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(() => {});
  renderList();
}
document.addEventListener('DOMContentLoaded', init);
