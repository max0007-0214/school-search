'use strict';
// 校内資料検索 v0.8.16（蛍光ペン風の半透明オレンジ／OCRの位置を1文字ずつに／画面下の版表示を自動更新／予定拾いの改善）
// 既存のIndexedDB（school-search-local-v1 / docs・events）は名前も構造も変えない。
// 追加項目：原本PDF（blob）と位置情報（layout）を新しく取り込んだ資料にだけ保存する。
// 通信：資料の内容は送信しない。PDF解析・OCRのプログラムだけをCDNから読み込む。

let db;
let wakeLock = null;
let searchMode = 'exact';   // 'exact' = 完全一致 / 'fuzzy' = あいまい検索
const $ = id => document.getElementById(id);
const escapeHtml = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const nfkc = s => String(s ?? '').normalize('NFKC');
const countChars = s => [...s].filter(c => !/\s/u.test(c)).length;
const setStatus = msg => { $('importStatus').textContent = msg; };
const r1 = v => Math.round(v * 10) / 10;

// ---- 画面上の診断欄（起動状況・エラーを表示） ----------------------------
const diagBox = (() => {
  const el = document.createElement('pre');
  el.id = 'diag';
  el.style.cssText = 'white-space:pre-wrap;font-size:13px;line-height:1.6;background:#1b2532;color:#cfe3ff;border:1px solid #435369;border-radius:10px;padding:10px;margin:0 0 15px;font-family:inherit';
  const m = document.querySelector('main');
  if (m) m.prepend(el);
  return el;
})();
function diag(msg) { diagBox.textContent += msg + '\n'; }
diag('app.js v0.8.16');
// 画面下の版表示を、このファイルの版に合わせる（index.htmlを触らずに、更新の確認ができるように）
(function () {
  const V = 'v0.8.16（行事計画表だけ拾う）';
  const go = () => {
    for (const el of document.querySelectorAll('footer, footer *, p, div, small, span')) {
      if (el.children.length === 0 && /端末内保存版\s*v\d/.test(el.textContent)) {
        el.textContent = el.textContent.replace(/v\d+\.\d+(\.\d+)?[^\s]*(（[^）]*）)?/, V);
        break;
      }
    }
  };
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', go); else go();
})();
window.addEventListener('error', e => diag('エラー: ' + (e.message || e.type)));
window.addEventListener('unhandledrejection', e => diag('エラー(非同期): ' + ((e.reason && e.reason.message) || e.reason)));

// ---- 設定 ---------------------------------------------------------------
const PDFJS_BASE = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/';
const OCR_JS = 'https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js';
const OCR_WORKER = 'https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/worker.min.js';
const OCR_CORE = 'https://cdn.jsdelivr.net/npm/tesseract.js-core@5.1.0/';
const OCR_LANG_DATA = 'https://cdn.jsdelivr.net/npm/@tesseract.js-data/jpn/4.0.0_best_int/';
const OCR_LANG = 'jpn';
const OCR_SCALE = 4;                 // 1pt=1/72インチ。4倍は約288dpi相当（精度を上げるため3→4）
const OCR_MAX_PIXELS = 12000000;     // iPad Safariのcanvas上限より余裕を持たせる

// ---- 画面切替 -----------------------------------------------------------
function showTab(t) {
  for (const x of ['docs', 'events', 'help']) {
    $(x).classList.toggle('hide', x !== t);
    $('tab' + x[0].toUpperCase() + x.slice(1)).classList.toggle('active', x === t);
  }
  if (t === 'help') storageInfo();
}

// ---- IndexedDB（版の番号を指定せず開く：既存データを壊さないため） ----------
function init() {
  return new Promise((resolve, reject) => {
    const r = indexedDB.open('school-search-local-v1');
    r.onupgradeneeded = () => {
      const d = r.result;
      if (!d.objectStoreNames.contains('docs')) d.createObjectStore('docs', {keyPath: 'id'});
      if (!d.objectStoreNames.contains('events')) d.createObjectStore('events', {keyPath: 'id'});
    };
    r.onsuccess = () => {
      db = r.result;
      if (!db.objectStoreNames.contains('docs') || !db.objectStoreNames.contains('events')) {
        db.close();
        reject(Error('保存領域の構成が想定と違います。データは変更していません'));
        return;
      }
      diag('保存領域の版: ' + db.version + '（資料・予定の保存先あり）');
      resolve();
    };
    r.onerror = () => reject(r.error);
  });
}
function store(name, mode = 'readonly') { return db.transaction(name, mode).objectStore(name); }
function getAll(name) {
  return new Promise((resolve, reject) => {
    const r = store(name).getAll();
    r.onsuccess = () => resolve(r.result);
    r.onerror = () => reject(r.error);
  });
}
function getOne(name, id) {
  return new Promise((resolve, reject) => {
    const r = store(name).get(id);
    r.onsuccess = () => resolve(r.result);
    r.onerror = () => reject(r.error);
  });
}
function put(name, obj) {
  return new Promise((resolve, reject) => {
    const r = store(name, 'readwrite').put(obj);
    r.onsuccess = resolve;
    r.onerror = () => reject(r.error);
  });
}
function del(name, id) {
  return new Promise((resolve, reject) => {
    const r = store(name, 'readwrite').delete(id);
    r.onsuccess = resolve;
    r.onerror = () => reject(r.error);
  });
}

// ---- Word / Excel（zip内のXMLを読む） ----------------------------------
const decoder = new TextDecoder();
const u16 = (v, p) => v.getUint16(p, true);
const u32 = (v, p) => v.getUint32(p, true);
async function unzip(buffer) {
  const v = new DataView(buffer), bytes = new Uint8Array(buffer), entries = {};
  let end = -1;
  for (let p = bytes.length - 22; p >= Math.max(0, bytes.length - 65557); p--) {
    if (u32(v, p) === 0x06054b50) { end = p; break; }
  }
  if (end < 0) throw Error('ZIPの終端が見つかりません');
  const n = u16(v, end + 10);
  let p = u32(v, end + 16);
  for (let i = 0; i < n; i++) {
    if (u32(v, p) !== 0x02014b50) break;
    const method = u16(v, p + 10), size = u32(v, p + 20), nameLen = u16(v, p + 28);
    const extra = u16(v, p + 30), comment = u16(v, p + 32), off = u32(v, p + 42);
    const name = decoder.decode(bytes.slice(p + 46, p + 46 + nameLen));
    p += 46 + nameLen + extra + comment;
    if (!/^(word\/document\.xml|xl\/sharedStrings\.xml|xl\/worksheets\/sheet\d+\.xml|xl\/workbook\.xml)$/.test(name)) continue;
    if (u32(v, off) !== 0x04034b50) continue;
    const start = off + 30 + u16(v, off + 26) + u16(v, off + 28);
    let part = bytes.slice(start, start + size);
    if (method === 8) {
      if (!('DecompressionStream' in window)) throw Error('このSafariは圧縮ファイル展開に対応していません');
      const stream = new Blob([part]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
      part = new Uint8Array(await new Response(stream).arrayBuffer());
    } else if (method !== 0) continue;
    entries[name] = decoder.decode(part);
  }
  return entries;
}
const parseXml = xml => new DOMParser().parseFromString(xml, 'application/xml');
const byLocalName = (root, name) => [...root.getElementsByTagName('*')].filter(n => n.localName === name);
async function extractOfficeXml(file, ext) {
  const e = await unzip(await file.arrayBuffer());
  if (ext === 'docx') {
    if (!e['word/document.xml']) throw Error('Word本文がありません');
    return byLocalName(parseXml(e['word/document.xml']), 'p').map(p => p.textContent).join('\n');
  }
  const strings = e['xl/sharedStrings.xml'] ? byLocalName(parseXml(e['xl/sharedStrings.xml']), 'si').map(n => n.textContent) : [];
  const lines = [];
  for (const key of Object.keys(e).filter(k => /^xl\/worksheets\/sheet/.test(k)).sort()) {
    lines.push(key);
    for (const c of byLocalName(parseXml(e[key]), 'c')) {
      const val = [...c.getElementsByTagName('*')].find(n => n.localName === 'v' || n.localName === 'is');
      if (!val) continue;
      let text = val.textContent || '';
      if (c.getAttribute('t') === 's') text = strings[Number(text)] ?? text;
      lines.push((c.getAttribute('r') || '') + ': ' + text);
    }
  }
  return lines.join('\n');
}

// ---- 取り込みの振り分け ----------------------------------------------
async function extract(file, progress) {
  const ext = file.name.split('.').pop().toLowerCase();
  if (['txt', 'csv', 'md', 'html', 'htm', 'json', 'xml'].includes(ext)) return {text: await file.text(), note: '', method: 'text'};
  if (['doc', 'xls'].includes(ext)) return {text: '', note: '旧形式の本文抽出には未対応', method: ''};
  if (ext === 'docx' || ext === 'xlsx') return {text: await extractOfficeXml(file, ext), note: '', method: 'text'};
  if (ext === 'pdf') {
    const r = await extractPdf(await file.arrayBuffer(), progress);
    return {...r, blob: file};   // 原本PDFも端末内に保存する
  }
  return {text: '', note: '本文抽出非対応', method: ''};
}

// ---- 外部ライブラリの読み込み（初回のみ、以後は再利用） ------------------
const loadingScripts = {};
function loadScript(url, globalName, message) {
  if (window[globalName]) return Promise.resolve(window[globalName]);
  if (!loadingScripts[url]) {
    loadingScripts[url] = new Promise((resolve, reject) => {
      const s = document.createElement('script');
      s.src = url;
      const fail = err => { delete loadingScripts[url]; reject(err); };
      s.onload = () => window[globalName] ? resolve(window[globalName]) : fail(Error(message));
      s.onerror = () => fail(Error(message + '（インターネット接続を確認してください）'));
      document.head.appendChild(s);
    });
  }
  return loadingScripts[url];
}
async function ensurePdfJs() {
  const lib = await loadScript(PDFJS_BASE + 'pdf.min.js', 'pdfjsLib', 'PDF解析ライブラリを読み込めません');
  lib.GlobalWorkerOptions.workerSrc = PDFJS_BASE + 'pdf.worker.min.js';
  return lib;
}

// ---- 位置情報つきの「かけら」 --------------------------------------------
// 1かけら = [文字列] または [文字列, x, y, w, h]（x,y,w,h は原本の1倍サイズ・左上原点）
// 本文は必ず「かけらの文字列を順につなげたもの」になる。こうしておくと、検索位置と原本の位置がずれない。
const pieceText = pieces => pieces.map(p => p[0]).join('');
const lastIsNewline = pieces => pieces.length > 0 && pieces[pieces.length - 1][0].endsWith('\n');
function itemPiece(it, s, vp) {
  const t = it.transform || [1, 0, 0, 1, 0, 0];
  const h = Math.abs(it.height) || Math.abs(t[3]) || 10;
  const w = Math.abs(it.width) || 0;
  const a = vp.convertToViewportPoint(t[4], t[5] + h);
  const b = vp.convertToViewportPoint(t[4] + w, t[5]);
  return [s, r1(Math.min(a[0], b[0])), r1(Math.min(a[1], b[1])), r1(Math.abs(b[0] - a[0])), r1(Math.abs(b[1] - a[1]))];
}

// ---- PDF：文字データの読み取り ----------------------------------------
async function readTextLayer(page) {
  const vp = page.getViewport({scale: 1});
  const content = await page.getTextContent({disableCombineTextItems: false, includeMarkedContent: false});
  const items = content.items.filter(i => typeof i.str === 'string');
  const pieces = [];
  let prev = null;
  for (const it of items) {
    const s = nfkc(it.str);
    if (prev && s && prev.transform && it.transform) {
      const dy = Math.abs(it.transform[5] - prev.transform[5]);
      if (dy > 3) {
        if (!lastIsNewline(pieces)) pieces.push(['\n']);
      } else {
        const size = Math.abs(prev.transform[3]) || Math.abs(prev.transform[0]) || 10;
        const gap = it.transform[4] - (prev.transform[4] + (prev.width || 0));
        if (gap > size * 0.3) pieces.push([' ']);
      }
    }
    if (s) { pieces.push(itemPiece(it, s, vp)); prev = it; }
    if (it.hasEOL && !lastIsNewline(pieces)) pieces.push(['\n']);
  }
  return {pieces, chars: countChars(pieceText(pieces)), itemCount: items.length};
}

// ---- PDF：OCR（画像だけのページ用） -----------------------------------
// 表の横線の位置を調べる（行事計画表の「日ごとの枠」を見つけるため）。白黒化したあとの画面を使う。
function findHLines(data, w, h, scale) {
  const minRun = Math.max(20, 25 * scale), gapOk = 2;
  const groups = [];
  let active = [];
  for (let y = 0; y < h; y++) {
    const runs = [];
    let st = -1, last = -1;
    const base = y * w * 4;
    for (let x = 0; x < w; x++) {
      if (data[base + x * 4] < 128) { if (st < 0) st = x; last = x; }
      else if (st >= 0 && x - last > gapOk) { if (last - st + 1 >= minRun) runs.push([st, last]); st = -1; }
    }
    if (st >= 0 && last - st + 1 >= minRun) runs.push([st, last]);
    const next = [];
    for (const r of runs) {
      let g = active.find(a => Math.min(a.x1, r[1]) - Math.max(a.x0, r[0]) >= 0.7 * Math.min(a.x1 - a.x0, r[1] - r[0]));
      if (g) { g.y1 = y; g.x0 = Math.min(g.x0, r[0]); g.x1 = Math.max(g.x1, r[1]); active.splice(active.indexOf(g), 1); }
      else { g = {x0: r[0], x1: r[1], y0: y, y1: y}; groups.push(g); }
      next.push(g);
    }
    active = next;
  }
  const out = [], thick = 2.5 * scale;
  for (const g of groups) {
    const x0 = r1(g.x0 / scale), x1 = r1(g.x1 / scale);
    if (g.y1 - g.y0 <= thick) out.push([r1((g.y0 + g.y1) / 2 / scale), x0, x1]);
    else out.push([r1(g.y0 / scale), x0, x1], [r1(g.y1 / scale), x0, x1]);   // 塗りつぶし（土日の灰色など）は上下の縁を線とみなす
  }
  return out.sort((a, b) => a[0] - b[0]);
}
function linesOf(canvas, scale) {
  try {
    const img = canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height);
    return findHLines(img.data, canvas.width, canvas.height, scale);
  } catch (_) { return []; }
}
async function renderPageForOcr(page) {
  const base = page.getViewport({scale: 1});
  let scale = OCR_SCALE;
  if (base.width * base.height * scale * scale > OCR_MAX_PIXELS) {
    scale = Math.sqrt(OCR_MAX_PIXELS / (base.width * base.height));
  }
  const viewport = page.getViewport({scale});
  const canvas = document.createElement('canvas');
  canvas.width = Math.ceil(viewport.width);
  canvas.height = Math.ceil(viewport.height);
  const ctx = canvas.getContext('2d', {alpha: false});
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  await page.render({canvasContext: ctx, viewport}).promise;
  binarizeCanvas(canvas);
  return canvas;
}
// 白黒化（大津の方法）：スキャンの文字を読みやすくして、OCRの誤認識を減らす
function binarizeCanvas(canvas) {
  const ctx = canvas.getContext('2d');
  const img = ctx.getImageData(0, 0, canvas.width, canvas.height);
  const d = img.data;
  const hist = new Array(256).fill(0);
  for (let i = 0; i < d.length; i += 4) {
    const g = Math.round(0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2]);
    d[i] = d[i + 1] = d[i + 2] = g;
    hist[g]++;
  }
  const total = canvas.width * canvas.height;
  let sumAll = 0;
  for (let t = 0; t < 256; t++) sumAll += t * hist[t];
  let sumB = 0, wB = 0, best = -1, thr = 128;
  for (let t = 0; t < 256; t++) {
    wB += hist[t];
    if (wB === 0) continue;
    const wF = total - wB;
    if (wF === 0) break;
    sumB += t * hist[t];
    const mB = sumB / wB, mF = (sumAll - sumB) / wF;
    const between = wB * wF * (mB - mF) * (mB - mF);
    if (between > best) { best = between; thr = t; }
  }
  for (let i = 0; i < d.length; i += 4) {
    const v = d[i] > thr ? 255 : 0;
    d[i] = d[i + 1] = d[i + 2] = v;
  }
  ctx.putImageData(img, 0, 0);
}
async function createOcrWorker() {
  const T = await loadScript(OCR_JS, 'Tesseract', 'OCRライブラリを読み込めません');
  return T.createWorker(OCR_LANG, 1, {
    workerPath: OCR_WORKER,
    corePath: OCR_CORE,
    langPath: OCR_LANG_DATA,
    logger: () => {}
  });
}
// OCR結果を「かけら」にする（単語ごとの位置を使う。位置が取れない場合は行単位）
function ocrPieces(data, scale) {
  const pieces = [];
  const lines = [];
  for (const b of (data && data.blocks) || []) for (const p of b.paragraphs || []) for (const l of p.lines || []) lines.push(l.words || []);
  if (lines.length) {
    for (const words of lines) {
      let prev = '';
      for (const w of words) {
        const t = nfkc(w.text || '').trim();
        if (!t) continue;
        if (/[A-Za-z0-9]$/.test(prev) && /^[A-Za-z0-9]/.test(t)) pieces.push([' ']);
        // 1文字ずつの位置が取れるときは、それを使う（単語の幅を文字数で割る方法は、表のように
        // 文字の間隔が一定でない場合に、枠が文字からずれるため）
        const sy = (w.symbols || []).filter(x => x && x.bbox && x.text);
        const joined = sy.map(x => nfkc(x.text)).join('').replace(/\s/g, '');
        if (sy.length && joined === t.replace(/\s/g, '')) {
          for (const x of sy) {
            const ct = nfkc(x.text).trim();
            if (!ct) continue;
            const b = x.bbox;
            pieces.push([ct, r1(b.x0 / scale), r1(b.y0 / scale), r1((b.x1 - b.x0) / scale), r1((b.y1 - b.y0) / scale)]);
          }
        } else {
          const bb = w.bbox;
          pieces.push(bb ? [t, r1(bb.x0 / scale), r1(bb.y0 / scale), r1((bb.x1 - bb.x0) / scale), r1((bb.y1 - bb.y0) / scale)] : [t]);
        }
        prev = t;
      }
      pieces.push(['\n']);
    }
  } else {
    for (const line of String((data && data.text) || '').split('\n')) {
      const t = nfkc(line).trim();
      if (t) pieces.push([t]);
      pieces.push(['\n']);
    }
  }
  return pieces;
}
function confirmOcr(targetCount, total) {
  return window.confirm(
    `このPDFは${total}ページ中${targetCount}ページに文字データがありません。\n` +
    '画像から日本語を認識（OCR）します。時間がかかるため、画面を開いたままにしてください。\n\n続けますか？'
  );
}
async function setKeepAwake(on) {
  try {
    if (on) wakeLock = await navigator.wakeLock?.request('screen');
    else { await wakeLock?.release(); wakeLock = null; }
  } catch (_) { wakeLock = null; }
}

// ---- PDF：全体の流れ --------------------------------------------------
// 1) 全ページの文字データを読む  2) 文字が無かったページだけOCR  3) 本文と位置情報を作る
async function extractPdf(buffer, progress = () => {}) {
  const lib = await ensurePdfJs();
  const pdf = await lib.getDocument({
    data: new Uint8Array(buffer),
    useSystemFonts: true,
    cMapUrl: PDFJS_BASE + 'cmaps/',
    cMapPacked: true,
    standardFontDataUrl: PDFJS_BASE + 'standard_fonts/'
  }).promise;
  try {
    const total = pdf.numPages;
    const pages = new Array(total);
    for (let n = 1; n <= total; n++) {
      progress(`文字データを確認中 ${n}/${total}ページ`);
      const page = await pdf.getPage(n);
      try {
        const r = await readTextLayer(page);
        pages[n - 1] = {pieces: r.pieces, chars: r.chars, method: r.chars ? 'text' : 'none'};
      } finally { page.cleanup(); }
    }

    const targets = [];
    pages.forEach((x, i) => { if (x.chars === 0) targets.push(i + 1); });
    const ocrFailed = [];
    if (targets.length) {
      if (!confirmOcr(targets.length, total)) throw Error('OCRをキャンセルしたため保存しません');
      await setKeepAwake(true);
      let worker = null;
      try {
        worker = await createOcrWorker();
        for (let k = 0; k < targets.length; k++) {
          const n = targets[k];
          progress(`OCRで文字認識中 ${k + 1}/${targets.length}ページ（PDFの${n}ページ目）`);
          const page = await pdf.getPage(n);
          let canvas = null;
          try {
            const vp1 = page.getViewport({scale: 1});
            canvas = await renderPageForOcr(page);
            const scale = canvas.width / vp1.width;
            const {data} = await worker.recognize(canvas, {}, {text: true, blocks: true});
            const pieces = ocrPieces(data, scale);
            const chars = countChars(pieceText(pieces));
            if (chars > 0) pages[n - 1] = {pieces, chars, method: 'ocr', hl: linesOf(canvas, scale)};
            else ocrFailed.push(n);
          } catch (_) {
            ocrFailed.push(n);
          } finally {
            if (canvas) { canvas.width = 0; canvas.height = 0; }
            page.cleanup();
          }
        }
      } finally {
        if (worker) await worker.terminate().catch(() => {});
        await setKeepAwake(false);
      }
    }

    const chars = pages.reduce((sum, p) => sum + (p.chars || 0), 0);
    if (chars === 0) throw Error(`文字を取得できませんでした（${total}ページ、文字データ・OCRとも0文字）`);
    const textPages = pages.filter(p => p.method === 'text').length;
    const ocrPages = pages.filter(p => p.method === 'ocr').length;
    let note = `抽出 ${chars}文字 / ${total}ページ（文字データ${textPages}ページ・OCR${ocrPages}ページ）`;
    if (ocrFailed.length) note += `・OCR失敗${ocrFailed.length}ページ（${ocrFailed.slice(0, 10).join(', ')}）`;
    return {
      text: pages.map((p, i) => '【' + (i + 1) + 'ページ】\n' + pieceText(p.pieces)).join('\n\n'),
      layout: pages.map((p, i) => p.hl && p.hl.length ? {n: i + 1, p: p.pieces, hl: p.hl} : {n: i + 1, p: p.pieces}),
      note,
      method: ocrPages ? 'ocr' : 'text'
    };
  } finally {
    await pdf.destroy();
  }
}

// ---- 資料の保存 -------------------------------------------------------
async function saveDoc(file, result) {
  const id = file.name + '|' + file.size + '|' + file.lastModified;
  const old = await getOne('docs', id);
  const rec = {
    id,
    name: file.name,
    size: file.size,
    modified: file.lastModified,
    added: old?.added ?? Date.now(),   // 再登録しても登録日時は残す
    text: result.text,
    note: result.note,
    method: result.method || ''
  };
  if (result.layout) rec.layout = result.layout;
  if (result.blob) rec.blob = result.blob;
  await put('docs', rec);
}

$('files').addEventListener('change', async e => {
  const files = [...e.target.files];
  let ok = 0;
  const fail = [];
  for (const f of files) {
    try {
      setStatus(`${f.name} を読み込み中…`);
      const result = await extract(f, setStatus);
      if (!result.text.replace(/【\d+ページ】/g, '').trim()) throw Error('本文が空のため保存しません');
      await saveDoc(f, result);
      ok++;
    } catch (err) {
      fail.push(f.name + '：' + err.message);
    }
  }
  setStatus(`${ok}件保存しました。` + (fail.length ? ' 失敗: ' + fail.join(' / ') : ''));
  e.target.value = '';
  renderDocs();
});

// ---- 検索：ページ分け・完全一致・あいまい検索 ---------------------------------
// 本文の「【n ページ】」の見出しでページに分ける。見出しがなければ全文を1ページとして扱う。
function splitPages(text) {
  const out = [];
  const re = /【(\d+)ページ】\n/g;
  let m, last = null;
  while ((m = re.exec(text))) {
    if (last) out.push({n: last.n, text: text.slice(last.end, m.index - 2)});   // 直前の「\n\n」を除く
    last = {n: Number(m[1]), end: re.lastIndex};
  }
  if (last) out.push({n: last.n, text: text.slice(last.end)});
  else out.push({n: 0, text});
  return out;
}
// あいまい検索（近似文字列照合）：空白を無視し、誤字を許容する。許容数は語の長さで決める。
function fuzzyRanges(T, term) {
  const pat = term.replace(/\s+/g, '');
  const m = pat.length;
  if (!m) return [];
  const k = m <= 2 ? 0 : m <= 5 ? 1 : 2;
  const idx = [];
  let C = '';
  for (let i = 0; i < T.length; i++) {
    if (!/\s/.test(T[i])) { C += T[i]; idx.push(i); }
  }
  const n = C.length;
  let cost = new Array(m + 1), start = new Array(m + 1);
  for (let i = 0; i <= m; i++) { cost[i] = i; start[i] = 0; }
  const cand = [];
  for (let j = 0; j < n; j++) {
    const nc = new Array(m + 1), ns = new Array(m + 1);
    nc[0] = 0; ns[0] = j;   // 語の先頭がこの位置から始まる
    for (let i = 1; i <= m; i++) {
      // 1文字目の一致は、今の位置(j)から始まる
      let best = cost[i - 1] + (pat[i - 1] === C[j] ? 0 : 1), bs = i === 1 ? j : start[i - 1];
      if (cost[i] + 1 < best) { best = cost[i] + 1; bs = start[i]; }
      if (nc[i - 1] + 1 < best) { best = nc[i - 1] + 1; bs = ns[i - 1]; }
      nc[i] = best; ns[i] = bs;
    }
    cost = nc; start = ns;
    if (cost[m] <= k) cand.push({s: start[m], e: j + 1, c: cost[m]});
  }
  // 誤りが少なく、長い候補を優先し、重ならないものだけ残す
  cand.sort((a, b) => (a.c - b.c) || ((b.e - b.s) - (a.e - a.s)) || (a.s - b.s));
  const chosen = [];
  for (const x of cand) {
    if (chosen.every(y => x.e <= y.s || x.s >= y.e)) chosen.push(x);
  }
  chosen.sort((a, b) => a.s - b.s);
  return chosen.map(x => [idx[x.s], idx[x.e - 1] + 1]);
}
// 語の一致箇所（[開始, 終了) の配列）。T は正規化済み・小文字の本文
function termRanges(T, term, mode) {
  if (!term) return [];
  if (mode === 'fuzzy') return fuzzyRanges(T, term);
  const r = [];
  let i = 0;
  while ((i = T.indexOf(term, i)) >= 0) { r.push([i, i + term.length]); i += term.length; }
  return r;
}
// 資料がすべての語に当てはまるか調べ、一致箇所を返す（すべての語がないと null）
function docHits(d, terms, mode) {
  const nameN = nfkc(d.name).toLowerCase();
  const pages = splitPages(String(d.text || '')).map(p => ({n: p.n, T: nfkc(p.text).toLowerCase(), hits: []}));
  for (const term of terms) {
    let found = termRanges(nameN, term, mode).length > 0;
    for (const pg of pages) {
      for (const [s, e] of termRanges(pg.T, term, mode)) {
        pg.hits.push({s, e, term});
        found = true;
      }
    }
    if (!found) return null;
  }
  const hits = [];
  for (const pg of pages) for (const h of pg.hits) hits.push({page: pg.n, s: h.s, e: h.e, term: h.term, T: pg.T});
  hits.sort((a, b) => (a.page - b.page) || (a.s - b.s));
  return {hits, pages};
}

// ---- 画面：検索モードの切替 -------------------------------------------
function setupSearchMode() {
  const q = $('query');
  q.removeAttribute('oninput');
  const bar = document.createElement('div');
  bar.className = 'row';
  bar.style.marginBottom = '10px';
  bar.innerHTML = '<button id="modeExact">完全一致</button><button id="modeFuzzy">あいまい検索</button>';
  q.insertAdjacentElement('beforebegin', bar);
  const hint = document.createElement('p');
  hint.id = 'modeHint';
  hint.className = 'hint';
  hint.style.margin = '6px 0 0';
  q.insertAdjacentElement('afterend', hint);
  const apply = () => {
    $('modeExact').classList.toggle('active', searchMode === 'exact');
    $('modeFuzzy').classList.toggle('active', searchMode === 'fuzzy');
    $('modeHint').textContent = searchMode === 'exact'
      ? '完全一致：入力した語をそのまま探します。'
      : 'あいまい検索：OCRの誤字や表記のゆれを許して探します。結果が出ないときは検索ボタンを押してください。';
  };
  $('modeExact').onclick = () => { searchMode = 'exact'; apply(); renderDocs(); };
  $('modeFuzzy').onclick = () => { searchMode = 'fuzzy'; apply(); renderDocs(); };
  q.addEventListener('input', () => { if (searchMode === 'exact') renderDocs(); });
  q.addEventListener('keydown', e => { if (e.key === 'Enter') renderDocs(); });
  apply();
}

// ---- 画面：資料一覧 ---------------------------------------------------
async function renderDocs() {
  try { await renderDocsInner(); } catch (e) { diag('資料一覧の表示でエラー: ' + e.message); }
}
async function renderDocsInner() {
  if (!db) return;
  const terms = nfkc($('query').value).trim().toLowerCase().split(/\s+/).filter(Boolean);
  const docs = (await getAll('docs')).sort((a, b) => b.added - a.added);
  let shown = 0;
  const cards = [];
  for (const d of docs) {
    const res = terms.length ? docHits(d, terms, searchMode) : {hits: [], pages: []};
    if (!res) continue;
    shown++;
    cards.push(cardHtml(d, res, terms));
  }
  $('docsList').innerHTML =
    `<p class="hint">${shown}件表示 / 保存済み${docs.length}件（${searchMode === 'fuzzy' ? 'あいまい検索' : '完全一致'}）</p>` +
    cards.join('');
}
function cardHtml(d, res, terms) {
  const pill = d.note ? `<span class="pill">${d.method === 'ocr' ? 'OCR抽出' : '抽出メモあり'}</span> ` : '';
  const original = d.blob ? '<span class="pill">原本あり</span>' : '<span class="pill">原本なし</span>';
  const pages = [...new Set(res.hits.map(h => h.page))];
  const pageLabel = pages.slice(0, 8).map(n => n ? n + 'ページ' : '本文').join('、') + (pages.length > 8 ? '…' : '');
  const hitLine = res.hits.length
    ? `一致${res.hits.length}か所（${pageLabel}）`
    : (terms.length ? '名前で一致' : '');
  const first = res.hits[0];
  const snippet = first
    ? first.T.slice(Math.max(0, first.s - 60), first.e + 100)
    : (d.note || '本文を抽出できませんでした');
  return `<div class="item"><div class="name">${escapeHtml(d.name)}</div>` +
    `<div class="meta">${new Date(d.added).toLocaleString('ja-JP')} · ${Math.ceil(d.size / 1024)}KB ${pill}${original}</div>` +
    (hitLine ? `<div class="meta"><b>${escapeHtml(hitLine)}</b></div>` : '') +
    `<div class="snippet">${escapeHtml(snippet)}</div>` +
    `<div class="row"><button class="small" data-action="view" data-id="${escapeHtml(d.id)}">見る</button>` +
    `<button class="small danger" data-action="delete" data-id="${escapeHtml(d.id)}">削除</button></div></div>`;
}
$('docsList').addEventListener('click', async e => {
  const b = e.target.closest('button[data-action]');
  if (!b) return;
  const id = b.dataset.id;
  if (b.dataset.action === 'delete') {
    if (confirm('この資料を削除しますか？')) { await del('docs', id); renderDocs(); }
    return;
  }
  const d = await getOne('docs', id);
  if (!d) return;
  const terms = nfkc($('query').value).trim().toLowerCase().split(/\s+/).filter(Boolean);
  const res = terms.length ? docHits(d, terms, searchMode) : null;
  openViewer(d, res ? res.hits : [], res ? res.pages : []);
});

// ---- 画面：表示（原本・本文） ------------------------------------------
// 一致箇所を本文欄の中だけでスクロールする（画面全体をずらすと上部のボタンが隠れるため）
function centerInBody(el) {
  const b = document.querySelector('#viewer .sv-body');
  if (!b || !el) return;
  const r = el.getBoundingClientRect(), br = b.getBoundingClientRect();
  b.scrollTop += (r.top - br.top) - br.height / 2 + r.height / 2;
  const v = document.getElementById('viewer');
  if (v) v.scrollTop = 0;
}
function makeOverlay() {
  const old = document.getElementById('viewer');
  if (old) old.remove();
  if (!document.getElementById('sv-style')) {
    const st = document.createElement('style');
    st.id = 'sv-style';
    st.textContent =
      '.sv-hit{position:absolute;background:rgba(0,170,255,.20);mix-blend-mode:multiply;border-radius:1px;pointer-events:none}' +
      '.sv-cur{position:absolute;background:rgba(255,140,0,.30);mix-blend-mode:multiply;border-radius:1px;pointer-events:none}' +
      'mark.hit{background:#ff8a00;color:#000;font-weight:700;border-radius:3px;padding:0 2px}' +
      'mark.hit.cur{background:#ff3b30;color:#fff}' +
      '.sv-top{flex:none;background:#1b2532;border-bottom:1px solid #435369;padding:10px 12px;position:relative;z-index:2}' +
      '.sv-body{flex:1 1 auto;overflow:auto;padding:12px;-webkit-overflow-scrolling:touch}';
    document.head.appendChild(st);
  }
  const v = document.createElement('div');
  v.id = 'viewer';
  v.style.cssText = 'position:fixed;inset:0;background:#141a23;z-index:50;display:flex;flex-direction:column;overflow:hidden;';
  document.body.appendChild(v);
  return v;
}
// 上部に固定するボタン（閉じる・前の一致・次の一致）
function barHtml(name, extra) {
  return '<div class="sv-top">' +
    '<div class="row" style="margin-bottom:6px"><button class="primary" data-v="close">閉じる</button>' +
    '<button data-v="prev">◀ 前の一致</button>' +
    '<button data-v="next">次の一致 ▶</button></div>' +
    (extra || '') +
    '<div class="name">' + escapeHtml(name) + '</div></div>';
}
function openViewer(d, hits, pages) {
  if (d.blob && d.layout) openOriginalViewer(d, hits);
  else openTextViewer(d, hits, pages);
}
// 本文の表示（原本がない古い資料用。一致箇所をオレンジで囲む）
function markedHtml(text, ranges) {
  let out = '', pos = 0;
  for (const h of [...ranges].sort((a, b) => a.s - b.s)) {
    if (h.s < pos) continue;
    out += escapeHtml(text.slice(pos, h.s)) + '<mark class="hit">' + escapeHtml(text.slice(h.s, h.e)) + '</mark>';
    pos = h.e;
  }
  return out + escapeHtml(text.slice(pos));
}
function openTextViewer(d, hits) {
  const v = makeOverlay();
  const pages = splitPages(String(d.text || ''));
  let body = '';
  for (const pg of pages) {
    const text = nfkc(pg.text);
    const ph = hits.filter(h => h.page === pg.n).map(h => ({s: h.s, e: h.e}));
    body += `<div class="meta" style="margin-top:12px"><b>${pg.n ? pg.n + 'ページ' : '本文'}</b></div>` +
      `<div style="white-space:pre-wrap;line-height:1.7;font-size:16px;overflow-wrap:anywhere">${markedHtml(text, ph)}</div>`;
  }
  v.innerHTML = barHtml(d.name, '<div class="meta">原本が保存されていないため、本文を表示しています（一致' + hits.length + 'か所）</div>') +
    '<div class="sv-body">' + body + '</div>';
  let cur = -1;
  const marks = () => v.querySelectorAll('mark.hit');
  const go = delta => {
    const ms = marks();
    if (!ms.length) return;
    cur = (cur + delta + ms.length) % ms.length;
    ms.forEach(m => m.classList.remove('cur'));
    ms[cur].classList.add('cur');
    centerInBody(ms[cur]);
  };
  v.onclick = e => {
    const b = e.target.closest('[data-v]');
    if (!b) return;
    if (b.dataset.v === 'close') v.remove();
    else if (b.dataset.v === 'prev') go(-1);
    else if (b.dataset.v === 'next') go(1);
  };
}
// 原本PDFの表示（一致箇所を囲み、前後の一致・ページへ移動できる）
async function openOriginalViewer(d, hits) {
  const v = makeOverlay();
  const st = {d, hits, idx: 0, page: hits.length ? hits[0].page : 1, total: 0, pdf: null};
  const hitOptions = hits.map((h, i) =>
    `<option value="${i}">${h.page}ページ：${escapeHtml(h.T.slice(Math.max(0, h.s - 20), h.e + 20))}</option>`).join('');
  v.innerHTML = barHtml(d.name, `<div class="meta">一致${hits.length}件 ・ 原本あり ・ 位置情報${d.layout ? 'あり' : 'なし'}</div>`) + '<div class="sv-body">' +
    '<div class="row" style="margin-bottom:8px"><button data-v="pprev">◀ 前のページ</button>' +
    '<span id="pinfo" class="meta" style="flex:0 0 auto"></span><button data-v="pnext">次のページ ▶</button></div>' +
    (hits.length
      ? `<select id="hitsel" style="margin-bottom:10px">${hitOptions}</select><div class="meta" id="hitinfo"></div>`
      : '<p class="hint">この資料では、検索語の一致箇所はありません。</p>') +
    '<div id="pagewrap" style="position:relative;display:inline-block;max-width:100%;background:#fff"><canvas id="pcanvas" style="display:block"></canvas><div id="pover" style="position:absolute;left:0;top:0"></div></div></div>';
  try {
    const lib = await ensurePdfJs();
    st.pdf = await lib.getDocument({
      data: new Uint8Array(await d.blob.arrayBuffer()),
      cMapUrl: PDFJS_BASE + 'cmaps/', cMapPacked: true,
      standardFontDataUrl: PDFJS_BASE + 'standard_fonts/'
    }).promise;
    st.total = st.pdf.numPages;
    await showPage(st);
  } catch (err) {
    diag('原本の表示でエラー: ' + err.message);
    v.insertAdjacentHTML('beforeend', `<p class="hint">原本を表示できませんでした：${escapeHtml(err.message)}</p>`);
  }
  v.onclick = async e => {
    const b = e.target.closest('[data-v]');
    if (!b) return;
    const a = b.dataset.v;
    if (a === 'close') { v.remove(); try { await st.pdf?.destroy(); } catch (_) {} return; }
    if (a === 'prev' || a === 'next') {
      if (!st.hits.length) return;
      st.idx = (st.idx + (a === 'next' ? 1 : -1) + st.hits.length) % st.hits.length;
      st.page = st.hits[st.idx].page;
      await showPage(st);
    } else if (a === 'pprev' || a === 'pnext') {
      const np = st.page + (a === 'pnext' ? 1 : -1);
      if (np < 1 || np > st.total) return;
      st.page = np;
      const i = st.hits.findIndex(h => h.page === np);
      if (i >= 0) st.idx = i;
      await showPage(st);
    }
  };
  v.onchange = async e => {
    if (e.target.id !== 'hitsel') return;
    st.idx = Number(e.target.value);
    st.page = st.hits[st.idx].page;
    await showPage(st);
  };
}
// 原本の1ページを描画し、そのページの一致箇所を重ねる
async function showPage(st) {
  const page = await st.pdf.getPage(st.page);
  const vp1 = page.getViewport({scale: 1});
  const cssW = Math.min(window.innerWidth - 40, 900);
  const fit = cssW / vp1.width;
  const dpr = Math.min(window.devicePixelRatio || 1, 2);
  const vp = page.getViewport({scale: fit * dpr});
  const canvas = $('pcanvas');
  canvas.width = Math.floor(vp.width);
  canvas.height = Math.floor(vp.height);
  canvas.style.width = cssW + 'px';
  canvas.style.height = (vp1.height * fit) + 'px';
  try {
    await page.render({canvasContext: canvas.getContext('2d'), viewport: vp}).promise;
  } catch (_) { /* 連続で切り替えたときの描画の取り消しは無視 */ }
  page.cleanup();

  const over = $('pover');
  over.style.width = cssW + 'px';
  over.style.height = (vp1.height * fit) + 'px';
  const lp = (st.d.layout || []).find(p => p.n === st.page);
  let html = '';
  st.hits.forEach((h, i) => {
    if (h.page !== st.page) return;
    for (const [x, y, w, hh] of rectsFor(lp, h.s, h.e)) {
      // 塗る範囲を、文字より上下左右に広げる（他の文字にかかってもよい）
      const px = hh * 0.35, py = hh * 0.3;
      html += `<div class="${i === st.idx ? 'sv-cur' : 'sv-hit'}" style="left:${(x - px) * fit}px;top:${(y - py) * fit}px;width:${(w + px * 2) * fit}px;height:${(hh + py * 2) * fit}px"></div>`;
    }
  });
  over.innerHTML = html;
  const boxes = (over.querySelectorAll ? over.querySelectorAll('.sv-cur,.sv-hit').length : 0);
  $('pinfo').textContent = `${st.page}ページ / ${st.total}ページ・このページの囲み${boxes}か所`;
  if (st.hits.length) {
    const sel = $('hitsel');
    if (sel) sel.value = String(st.idx);
    const info = $('hitinfo');
    if (info) info.textContent = `一致 ${st.idx + 1} / ${st.hits.length}`;
    const cur = over.querySelector('.sv-cur');
    if (cur) centerInBody(cur);
  }
}
// 原本の位置：一致範囲 [s,e) を、各かけらの位置から囲む四角（原本の1倍サイズ）に変換
function rectsFor(lp, s, e) {
  const out = [];
  if (!lp) return out;
  let off = 0;
  for (const p of lp.p) {
    const len = p[0].length;
    const a = Math.max(s, off), b = Math.min(e, off + len);
    if (p.length >= 5 && len > 0 && b > a) {
      out.push([p[1] + p[3] * (a - off) / len, p[2], p[3] * (b - a) / len, p[4]]);
    }
    off += len;
    if (off >= e) break;
  }
  return mergeRects(out);
}
// 同じ行で隣り合う四角を1つにまとめ、少しだけ余白をつける（OCRは1文字ずつの枠になることがある）
function mergeRects(rs) {
  const out = [];
  for (const r of rs) {
    const l = out[out.length - 1];
    if (l) {
      const hMax = Math.max(l[3], r[3]);
      const sameLine = Math.abs((l[1] + l[3] / 2) - (r[1] + r[3] / 2)) < hMax * 0.6;
      const gap = r[0] - (l[0] + l[2]);
      if (sameLine && gap < hMax * 1.2 && gap > -hMax * 2) {
        const x0 = Math.min(l[0], r[0]), y0 = Math.min(l[1], r[1]);
        const x1 = Math.max(l[0] + l[2], r[0] + r[2]), y1 = Math.max(l[1] + l[3], r[1] + r[3]);
        l[0] = x0; l[1] = y0; l[2] = x1 - x0; l[3] = y1 - y0;
        continue;
      }
    }
    out.push(r.slice());
  }
  return out.map(r => [r[0] - 1, r[1] - 1, r[2] + 2, r[3] + 2]);
}

// ---- 予定 -------------------------------------------------------------
async function addEvent() {
  const date = $('eventDate').value, title = $('eventTitle').value.trim();
  if (!date || !title) { $('eventStatus').textContent = '日付と予定名を入力してください'; return; }
  await put('events', {id: crypto.randomUUID(), date, time: $('eventTime').value, title, note: $('eventNote').value});
  $('eventStatus').textContent = '保存しました';
  $('eventTitle').value = '';
  $('eventNote').value = '';
  renderEvents();
}
async function renderEvents() {
  try { await renderEventsInner(); } catch (e) { diag('予定一覧の表示でエラー: ' + e.message); }
}
async function renderEventsInner() {
  if (!db) return;
  const q = $('eventQuery').value.trim().toLowerCase();
  const all = (await getAll('events')).sort((a, b) => (a.date + a.time).localeCompare(b.date + b.time));
  $('eventsList').innerHTML = all
    .filter(x => (x.date + ' ' + x.title + ' ' + x.note).toLowerCase().includes(q))
    .map(x => `<div class="item"><div class="name">${escapeHtml(x.date)} ${escapeHtml(x.time)}${x.end ? '〜' + escapeHtml(x.end) : ''}　${escapeHtml(x.title)}</div>` +
      `<div class="snippet">${escapeHtml(x.note)}</div>` +
      `<div class="row"><button class="small" data-action="calendar" data-id="${escapeHtml(x.id)}">カレンダーに追加</button>` +
      `<button class="small danger" data-action="delete" data-id="${escapeHtml(x.id)}">削除</button></div></div>`)
    .join('') || '<p class="hint">予定はありません。</p>';
}
$('eventsList').addEventListener('click', async e => {
  const b = e.target.closest('button[data-action]');
  if (!b) return;
  const x = await getOne('events', b.dataset.id);
  if (!x) return;
  if (b.dataset.action === 'delete') {
    if (confirm('予定を削除しますか？')) { await del('events', x.id); renderEvents(); }
  } else {
    calendarFile(x);
  }
});
// ---- 資料から予定を拾う／まとめてカレンダーへ（外部には何も送らない・無料） ----------
let cands = [];
function setupExtractPanel() {
  const ev = $('events');
  const div = document.createElement('div');
  div.className = 'panel';
  div.innerHTML = '<h2>資料から予定を拾う</h2>' +
    '<p class="hint">資料の本文から日付を探し、行事の日付を探し、同じ行（なければ直前の行）の文字を予定名にします。会議・起案の日時、毎日の連絡（来校・閉舎）、祝日は、初期設定では除きます。学期ごと・月ごとの行事計画表（カレンダー形式）だけを拾います。普通の文章のページは、誤りが多いため、初期設定では拾いません。確認・修正してから登録できます。</p>' +
    '<select id="xDoc"></select>' +
    '<input id="xPages" inputmode="numeric" placeholder="対象ページ（例：2 または 1-3,5）空欄＝全ページ" style="margin-top:9px">' +
    '<label style="display:flex;gap:8px;align-items:center"><input type="checkbox" id="xTxt" style="width:22px;height:22px"> 表以外（文章・時刻つき日程表）からも拾う（誤りが多い）</label>' +
    '<label style="display:flex;gap:8px;align-items:center"><input type="checkbox" id="xAll" style="width:22px;height:22px"> 会議・毎日の連絡・祝日なども表示する</label>' +
    '<div class="row" style="margin-top:9px"><button class="primary" id="xRun">予定を拾う</button></div>' +
    '<div id="xList"></div>';
  ev.insertBefore(div, ev.firstChild);
  const div2 = document.createElement('div');
  div2.className = 'panel';
  div2.innerHTML = '<h2>予定をまとめてカレンダーへ</h2>' +
    '<p class="hint">今日以降の予定を、1つのファイル（.ics）にまとめます。時刻なしの予定は前日9:00と当日9:00に、時刻ありの予定は前日と30分前に通知します。ファイルを開くと、iPad標準カレンダーへ一括で追加できます。</p>' +
    '<button class="primary" id="xIcs">今日以降の予定をまとめて書き出す</button><div id="xIcsStatus" class="status"></div>';
  ev.appendChild(div2);
  $('xRun').addEventListener('click', runExtract);
  $('xIcs').addEventListener('click', exportIcs);
  $('xList').addEventListener('click', xListClick);
  $('tabEvents').addEventListener('click', fillXDocs);
}
async function fillXDocs() {
  if (!db) return;
  const docs = (await getAll('docs')).sort((a, b) => b.added - a.added);
  $('xDoc').innerHTML = docs.map(d => `<option value="${escapeHtml(d.id)}">${escapeHtml(d.name)}</option>`).join('') || '<option value="">資料がありません</option>';
}
// ---- 行事計画表（カレンダー形式）から拾う：OCR文字の位置を使う --------------------
const WDAYS = '日月火水木金土';
function daysIn(y, m) { return new Date(y, m, 0).getDate(); }
function gridExtract(pieces, yearOf, hl) {
  const P = (pieces || []).filter(p => p.length >= 5 && p[3] > 0 && p[4] > 0 && String(p[0]).trim());
  if (P.length < 30) return [];
  const hs = P.map(p => p[4]).sort((a, b) => a - b);
  const medH = hs[hs.length >> 1];
  // 1) 文字を行にまとめ、間が空いたところで区切って「かたまり」にする
  const it = P.map(p => ({t: nfkc(String(p[0])).trim(), x0: p[1], x1: p[1] + p[3], cy: p[2] + p[4] / 2}));
  it.sort((a, b) => a.cy - b.cy);
  const lines = [];
  for (const e of it) {
    const L = lines[lines.length - 1];
    if (L && Math.abs(e.cy - L.cy) <= medH * 0.55) { L.items.push(e); L.cy = (L.cy * (L.items.length - 1) + e.cy) / L.items.length; }
    else lines.push({cy: e.cy, items: [e]});
  }
  const segs = [];
  for (const L of lines) {
    L.items.sort((a, b) => a.x0 - b.x0);
    let cur = null;
    for (const e of L.items) {
      if (cur && e.x0 - cur.x1 <= medH * 1.0) { cur.t += e.t; cur.x1 = Math.max(cur.x1, e.x1); }
      else { cur = {t: e.t, x0: e.x0, x1: e.x1, cy: L.cy}; segs.push(cur); }
    }
  }
  const clean = t => t.replace(/[|｜Il丨.,、。\s]/g, '');
  // 2) 月の見出し
  let heads = [];
  const hc = segs.filter(s => /^\d{1,2}月$/.test(clean(s.t)));
  const bands = [];
  for (const h of hc.sort((a, b) => a.cy - b.cy)) {
    const B = bands[bands.length - 1];
    if (B && Math.abs(h.cy - B[0].cy) < medH * 1.5) B.push(h); else bands.push([h]);
  }
  for (const B of bands) {
    B.sort((a, b) => a.x0 - b.x0);
    const ms = B.map(h => parseInt(clean(h.t), 10));
    if (B.length < 2) continue;
    // 「11月」を「1月」と読み間違えるなど、1つ2つの誤りは、月が順に並ぶことを使って直す
    let bestStart = 0, bestHit = 0;
    for (let i = 0; i < ms.length; i++) {
      const st = (((ms[i] - 1 - i) % 12) + 12) % 12 + 1;
      const hit = ms.filter((m, j) => m === ((st - 1 + j) % 12) + 1).length;
      if (hit > bestHit) { bestHit = hit; bestStart = st; }
    }
    if (bestHit >= Math.max(2, B.length - 1)) { heads = B.map((h, i) => ({m: ((bestStart - 1 + i) % 12) + 1, cx: (h.x0 + h.x1) / 2, cy: h.cy})); break; }
  }
  let titleMonth = 0, titleY = 0;
  if (!heads.length) {
    const ts = segs.filter(s => /\d{1,2}月/.test(s.t) && /行事|計画|予定/.test(s.t)).sort((a, b) => a.cy - b.cy)[0];
    if (ts) titleMonth = parseInt(/(\d{1,2})月/.exec(ts.t)[1], 10);
  }
  for (const s of segs) {
    const m = /(20\d{2})年?度|令和(\d{1,2})年/.exec(s.t);
    if (m) { titleY = m[1] ? Number(m[1]) : 2018 + Number(m[2]); break; }
    const m2 = /\((20\d{2})\)/.exec(s.t);
    if (m2) { titleY = Number(m2[1]); break; }
  }
  const headSet = new Set(hc);
  // 3) 日付の欄（左端の「日・曜日」）
  const anchors = segs.filter(s => !headSet.has(s) && s.t.length <= 6 && /^(\d{1,2})?[日月火水木金土]?$/.test(clean(s.t)) && clean(s.t) !== '');
  anchors.sort((a, b) => a.x0 - b.x0);
  const clusters = [];
  for (const a of anchors) {
    const C = clusters[clusters.length - 1];
    if (C && a.x0 - C.items[C.items.length - 1].x0 <= medH * 8) C.items.push(a); else clusters.push({items: [a]});
  }
  const cols = clusters.filter(c => c.items.length >= 6);
  cols.forEach(c => { c.minX = Math.min(...c.items.map(a => a.x0)); c.maxX = Math.max(...c.items.map(a => a.x1)); });
  // 月の見出しが読めなかったときは、「何日が何曜日か」から月を当てる
  if (!heads.length && !titleMonth) {
    let bestM = 0, bestS = 0, tie = false;
    for (let m = 1; m <= 12; m++) {
      const y = yearOf(m, titleY);
      let sc = 0;
      for (const c of cols) for (const a of c.items) {
        const cl = clean(a.t), dm = /^(\d{1,2})([日月火水木金土])$/.exec(cl);
        if (dm && Number(dm[1]) <= daysIn(y, m) && new Date(y, m - 1, Number(dm[1])).getDay() === WDAYS.indexOf(dm[2])) sc++;
      }
      if (sc > bestS) { bestS = sc; bestM = m; tie = false; } else if (sc === bestS && sc > 0) tie = true;
    }
    if (bestS >= 4 && !tie) titleMonth = bestM;
  }
  const out = [];
  // ---- 横線が取れているときは、線で区切られた「枠」を1日ぶんとして読む（いちばん確実） ----
  const byLines = () => {
    const HL = (hl || []).filter(l => l[2] - l[1] >= 6 * medH);
    if (HL.length < 8) return [];
    let C = [];   // 列：{cx, x0, x1, m}
    if (heads.length) {
      const sp = heads.length > 1 ? (heads[heads.length - 1].cx - heads[0].cx) / (heads.length - 1) : 200;
      C = heads.map(h => ({cx: h.cx, x0: h.cx - sp / 2, x1: h.cx + sp / 2, m: h.m, headCy: h.cy}));
    } else {
      if (!titleMonth) return [];
      const xs = HL.map(l => l[1]).sort((a, b) => a - b);
      const groups = [];
      for (const x of xs) { const G = groups[groups.length - 1]; if (G && x - G[G.length - 1] <= 100) G.push(x); else groups.push([x]); }
      const mins = groups.filter(g => g.length >= 4).map(g => g[0]);
      if (!mins.length) return [];
      const maxX1 = Math.max(...HL.map(l => l[2]));
      mins.forEach((mn, i) => {
        const nx = i + 1 < mins.length ? mins[i + 1] : maxX1 + 1;
        C.push({cx: mn + 0.6 * (nx - mn), x0: mn, x1: nx - 1, m: titleMonth, headCy: -1});
      });
    }
    const res = [];
    let offset = 0;
    for (const c of C) {
      const ys = HL.filter(l => l[1] <= c.cx && l[2] >= c.cx).map(l => l[0]).sort((a, b) => a - b);
      const mg = [];
      for (const y of ys) { const L = mg[mg.length - 1]; if (L && y - L.y < 3) { L.y = (L.y * L.n + y) / (L.n + 1); L.n++; } else mg.push({y, n: 1}); }
      let cells = [];
      for (let i = 0; i + 1 < mg.length; i++) if (mg[i + 1].y - mg[i].y >= medH * 0.8 && mg[i].y > c.headCy + medH * 0.3) cells.push({y0: mg[i].y, y1: mg[i + 1].y});
      if (cells.length < 5) continue;
      const year = yearOf(c.m, titleY), N = daysIn(year, c.m);
      let low = false;
      const start = heads.length ? 0 : offset;
      if (start + cells.length < N) {
        const hh = cells.map(q => q.y1 - q.y0).sort((a, b) => a - b), med = hh[hh.length >> 1];
        const uniform = hh.every(v => Math.abs(v - med) <= med * 0.15);
        if (uniform && heads.length) { while (cells.length < N) { const l = cells[cells.length - 1]; cells.push({y0: l.y1, y1: l.y1 + med}); } }
        else if (heads.length) low = true;
      }
      if (start + cells.length > N) cells = cells.slice(0, N - start);
      if (!cells.length) continue;
      if (heads.length && start + cells.length < N - 2) continue;   // 1か月分の枠がそろわない列は、表ではないとみなす
      const lastY = cells[cells.length - 1].y1;
      // この列の文字だけで、改めて行ごとのかたまりを作る（隣の列の文字と混ざらないように）
      const csegs = [];
      for (const L of lines) {
        let cur = null;
        for (const e of L.items) {
          if (e.x0 < c.x0 || e.x0 >= c.x1) continue;
          if (cur && e.x0 - cur.x1 <= medH) { cur.t += e.t; cur.x1 = Math.max(cur.x1, e.x1); }
          else { cur = {t: e.t, x0: e.x0, x1: e.x1, cy: L.cy}; csegs.push(cur); }
        }
      }
      // 2行にまたがる予定名は、1つにまとめる（前の行が枠の右端近くまで届いている、または括弧が閉じていない場合）
      const merged = [];
      for (const sg of csegs) {
        const pv = merged[merged.length - 1];
        const open = pv && (pv.t.match(/[(（〈]/g) || []).length > (pv.t.match(/[)）〉]/g) || []).length;
        const conn = pv && (/[のをにでとはがもやへ・、,（(〈\-ー～〜]$/.test(pv.t) || /^[)）〉]/.test(sg.t));
        if (pv && sg.cy - pv.cy > 0 && sg.cy - pv.cy <= medH * 2.2 && Math.abs(sg.x0 - pv.x0) <= medH * 2.5 && (pv.x1 >= c.x1 - medH * 3 || open || conn)) {
          pv.t += sg.t; pv.x1 = Math.max(pv.x1, sg.x1); pv.cy2 = sg.cy;
        } else merged.push({...sg});
      }
      for (const sg of merged) {
        if (sg.x0 < c.x0 + 6 * medH) for (let k = 0; k < 2; k++) sg.t = sg.t.replace(/^[\d|｜丨Il]{0,3}[日月火水木金土央以]?[|｜丨]?/, '');
        if (!sg.t || sg.cy < cells[0].y0 || sg.cy > lastY) continue;
        const k = cells.findIndex(q => sg.cy >= q.y0 && sg.cy < q.y1);
        if (k < 0) continue;
        const day = start + k + 1;
        let title = sg.t, time = '';
        const tm = /(\d{1,2})[:：](\d{2})/.exec(title);
        if (tm) time = String(tm[1]).padStart(2, '0') + ':' + tm[2];
        title = title.replace(/\d{1,2}[:：]\d{2}([～〜~\-]\d{1,2}[:：]\d{2})?/g, '').replace(/^[\s・●○◎■□▲△※\[\]【】()（）:：.]+/, '').replace(/[\s・:：、,，]+$/, '').trim();
        if ((title.match(/[一-龥ぁ-んァ-ヶA-Za-z]/g) || []).length < 2) continue;
        res.push({date: year + '-' + String(c.m).padStart(2, '0') + '-' + String(day).padStart(2, '0'), time, title: title.slice(0, 40), low});
      }
      offset += cells.length;
      try { diag(`行事表 ${c.m}月：枠${cells.length}個／月は${N}日`); } catch (_) {}
    }
    // 横に並んだ列の日数の合計が、その月の日数に合わないときは、日付が不確かとして印を付ける
    if (!heads.length) {
      const diff = Math.abs(offset - daysIn(yearOf(titleMonth, titleY), titleMonth));
      if (diff > 2) return [];   // 日数が合わない＝日ごとの表ではない（時刻表など）
      if (diff > 0) res.forEach(r => { r.low = true; });
    }
    return res;
  };
  const viaLines = byLines();
  if (viaLines.length >= 3) return viaLines;
  if (!cols.length) return [];
  cols.forEach((c, ci) => {
    const end = ci + 1 < cols.length ? cols[ci + 1].minX - medH : Infinity;
    let month = titleMonth;
    if (heads.length) {
      month = heads.length === cols.length ? heads[ci].m
        : heads.reduce((b, h) => Math.abs(h.cx - c.minX) < Math.abs(b.cx - c.minX) ? h : b).m;
    }
    if (!month) return;
    const year = yearOf(month, titleY);
    const N = daysIn(year, month);
    const A = c.items.slice().sort((a, b) => a.cy - b.cy);
    // 日付を決める：数字と曜日（月と年から分かる）の両方を使い、読み間違いを補う
    const rows = [];
    let prev = 0;
    for (const a of A) {
      const cl = clean(a.t);
      const dm = /^(\d{1,2})/.exec(cl), wm = /([日月火水木金土])$/.exec(cl);
      const v = dm ? parseInt(dm[1], 10) : 0, wd = wm ? WDAYS.indexOf(wm[1]) : -1;
      const okWd = d => wd < 0 || new Date(year, month - 1, d).getDay() === wd;
      let d = 0, low = false;
      if (v >= 1 && v <= 31 && v > prev && v <= prev + 4 && okWd(v)) d = v;
      else if (wd >= 0) { for (let k = prev + 1; k <= prev + 3; k++) if (okWd(k)) { d = k; break; } low = d > prev + 1; }
      else if (v > prev && v <= prev + 4) { d = v; low = true; }
      if (!d) { d = prev + 1; low = true; }
      if (d > N) continue;
      rows.push({d, cy: a.cy, low});
      prev = d;
    }
    if (rows.length < 5) return;
    const top = rows[0].cy - medH * 3, bot = rows[rows.length - 1].cy + medH * 3;
    const anchorSet = new Set(c.items);
    for (const s of segs) {
      if (anchorSet.has(s) || headSet.has(s)) continue;
      if (s.x0 < c.minX + medH || s.x0 >= end || s.cy < top || s.cy > bot) continue;
      let best = rows[0];
      for (const r of rows) if (Math.abs(r.cy - s.cy) < Math.abs(best.cy - s.cy)) best = r;
      let title = s.t, time = '';
      const tm = /(\d{1,2})[:：](\d{2})/.exec(title);
      if (tm) time = String(tm[1]).padStart(2, '0') + ':' + tm[2];
      title = title.replace(/\d{1,2}[:：]\d{2}([～〜~\-]\d{1,2}[:：]\d{2})?/g, '').replace(/^[\s・●○◎■□▲△※\[\]【】()（）:：.]+/, '').replace(/[\s・:：、,，]+$/, '').trim();
      if ((title.match(/[一-龥ぁ-んァ-ヶA-Za-z]/g) || []).length < 2) continue;
      out.push({date: year + '-' + String(month).padStart(2, '0') + '-' + String(best.d).padStart(2, '0'), time, title: title.slice(0, 40), low: best.low});
    }
  });
  return out;
}
const OFF_RE = /会議|委員会|打合せ|打ち合わせ|協議|連絡会|検討会|運営会|起案|作成日|発行日|施行日|決裁|受付日|文書番号/;
const ROUTINE_RE = /来校|閉舎|寄宿舎部会|^(敬老の日|国民の祝日|海の日|スポーツの日|勤労感謝の日|文化の日|成人の日|春分の日|秋分の日|山の日|体育の日|みどりの日|憲法記念日|こどもの日|昭和の日|建国記念の日|天皇誕生日|休日)$/;
function normLine(l) { return nfkc(l).replace(/\s+/g, ''); }
// 時刻つきの日程表から、時刻・終了時刻つきの予定を拾う
function timeSchedule(text, yearFor) {
  const z = n => String(n).padStart(2, '0');
  const fixMin = t => t.replace(/[OoＯ]/g, '0');
  let date = '', section = '';
  const out = [];
  for (const raw of String(text).split('\n')) {
    const L = nfkc(raw).replace(/\s+/g, '');
    if (!L) continue;
    const tm = /^(\d{1,2})[:：]([0-9OoＯ]{2})(?:[^\d:：]{0,2}(\d{1,2})[:：]([0-9OoＯ]{2}))?(.*)$/.exec(L);
    if (tm) {
      if (!date) continue;
      const h1 = Number(tm[1]), m1 = Number(fixMin(tm[2]));
      if (h1 > 23 || m1 > 59) continue;
      let end = '';
      if (tm[3] !== undefined) {
        const h2 = Number(tm[3]), m2 = Number(fixMin(tm[4]));
        if (h2 <= 23 && m2 <= 59 && (h2 * 60 + m2) > (h1 * 60 + m1)) end = z(h2) + ':' + z(m2);
      }
      let title = tm[5].replace(/^[～〜~\-ー―:：\s<>＜＞]+/, '').replace(/^[てとンCcへ]{1,2}(?=[一-龥])/, '').replace(/[\s_~～]+$/, '').trim();
      if ((title.match(/[一-龥ぁ-んァ-ヶA-Za-z]/g) || []).length < 2) continue;
      out.push({date, time: z(h1) + ':' + z(m1), end, title: (section ? section + ' ' : '') + title.slice(0, 40)});
      continue;
    }
    const dm = /(\d{1,2})月(\d{1,2})日/.exec(L);
    if (dm && L.length <= 24) {
      const m = Number(dm[1]), d = Number(dm[2]);
      if (m >= 1 && m <= 12 && d >= 1 && d <= 31) { date = yearFor(m) + '-' + z(m) + '-' + z(d); section = ''; }
      continue;
    }
    const sm = /^[〈<＜(（【\[]?([^〉>＞)）】\]]{2,8})[〉>＞)）】\]]$/.exec(L);
    if (sm && /^[〈<＜(（【\[]/.test(L)) section = sm[1];
  }
  return out;
}
function extractFromDoc(d, pageSet) {
  const T = d.text || '';
  const fm = /R(\d)(\d{2})(\d{2})/.exec(d.name || '');
  let ref = new Date();
  if (fm) ref = new Date(2018 + Number(fm[1]), Number(fm[2]) - 1, Number(fm[3]));
  const out = [], seen = new Set();
  const z = n => String(n).padStart(2, '0');
  const yearFor = m => {
    let y = ref.getFullYear();
    if (m - (ref.getMonth() + 1) < -3) y++;
    return y;
  };
  const yearOf = (m, ty) => ty ? (m >= 4 ? ty : ty + 1) : yearFor(m);
  for (const pg of splitPages(T)) {
    if (pageSet && !pageSet.has(pg.n)) continue;
    // 行事計画表（カレンダー形式）なら、文字の位置から読む
    const lp = (d.layout || []).find(q => q.n === pg.n);
    const g = lp ? gridExtract(lp.p, yearOf, lp.hl) : [];
    if (g.length >= 3) {
      for (const c of g) {
        const key = c.date + '|' + c.title;
        if (seen.has(key)) continue;
        seen.add(key);
        out.push({date: c.date, time: c.time, title: c.title, page: pg.n, off: OFF_RE.test(c.title) || ROUTINE_RE.test(c.title), low: c.low});
      }
      continue;
    }
    // 時刻つきの日程表（「【12月25日（金）】」の下に「8:40～9:30 授業」と並ぶもの）
    const ts = timeSchedule(pg.text, yearFor);
    if (ts.length >= 3) {
      for (const c of ts) {
        const key = c.date + '|' + c.time + '|' + c.title;
        if (seen.has(key)) continue;
        seen.add(key);
        out.push({date: c.date, time: c.time, end: c.end, title: c.title, page: pg.n, off: false, low: false, txt: true});
      }
      continue;
    }
    const lines = pg.text.split('\n').map(normLine);
    lines.forEach((L, li) => {
      if (!L) return;
      let rest = L;
      const found = [];
      const take = (re, f) => {
        rest = rest.replace(re, (...a) => {
          const r = f(a);
          if (r) found.push(r);
          return '\u0000';
        });
      };
      take(/(?:令和|R)(\d{1,2})[年.\-/](\d{1,2})[月.\-/](\d{1,2})日?/gi, a => [2018 + Number(a[1]), Number(a[2]), Number(a[3])]);
      take(/(20\d{2})[年/.\-](\d{1,2})[月/.\-](\d{1,2})日?/g, a => [Number(a[1]), Number(a[2]), Number(a[3])]);
      take(/(\d{1,2})月(\d{1,2})日/g, a => [yearFor(Number(a[1])), Number(a[1]), Number(a[2])]);
      take(/(?<![\d/.:])(\d{1,2})\/(\d{1,2})(?![\d/:])/g, a => [yearFor(Number(a[1])), Number(a[1]), Number(a[2])]);
      if (!found.length) return;
      let time = '';
      const tm = /(\d{1,2}):(\d{2})/.exec(rest) || /(\d{1,2})時(\d{2})分?/.exec(rest) || /(\d{1,2})時/.exec(rest);
      if (tm) time = z(Number(tm[1])) + ':' + z(Number(tm[2] || 0));
      const clean = t => t.replace(/\u0000/g, '').replace(/[（(][月火水木金土日祝・]+[）)]/g, '').replace(/\d{1,2}[:時]\d{0,2}分?/g, '')
        .replace(/[～〜~\-ー―]+/g, ' ').replace(/^[\s・●○◎■□▲△※【】\[\]()（）:：\d.]+/, '').replace(/[\s:：、,，]+$/, '').trim();
      let title = clean(rest);
      // 「日時：」「日程：」などの見出しだけのときは、その前の行から会議名などを探す
      const label = /^(会議)?(日時|日程|期日|期間|開催日時?|実施日時?|とき|日)$/;
      if (title.length < 2 || label.test(title)) {
        let best = '';
        for (let k = li - 1; k >= Math.max(0, li - 8); k--) {
          const c = clean(lines[k].replace(/\u0000/g, ''));
          if (c.length < 3 || /\u0000/.test(lines[k]) || label.test(c)) continue;
          if (/会議|委員会|研修|説明会|行事|式|試験|考査|訓練|会|集会|大会|旅行|検診/.test(c)) { best = c; break; }
          if (!best) best = c;
        }
        title = best || ((d.name || '').replace(/\.[^.]+$/, '').replace(/^R\d{5}\s*/, ''));
      }
      const off = /会議|委員会|打合せ|打ち合わせ|協議|連絡会|検討会|運営会|起案|作成日|発行日|施行日|決裁|受付日|文書番号/.test(L + title);
      if (!title) title = '（予定名を入力）';
      title = title.slice(0, 40);
      for (const [y, m, dd] of found) {
        if (m < 1 || m > 12 || dd < 1 || dd > 31) continue;
        const date = y + '-' + z(m) + '-' + z(dd);
        const key = date + '|' + title;
        if (seen.has(key)) continue;
        seen.add(key);
        out.push({date, time, title, page: pg.n, off, txt: true});
      }
    });
  }
  return out;
}
async function runExtract() {
  const d = await getOne('docs', $('xDoc').value);
  if (!d) { $('xList').innerHTML = '<p class="hint">資料を選んでください。</p>'; return; }
  const ps = new Set();
  for (const part of nfkc($('xPages').value).split(/[,、\s]+/).filter(Boolean)) {
    const m = /^(\d+)(?:[-~〜](\d+))?$/.exec(part);
    if (m) for (let n = Number(m[1]); n <= Number(m[2] || m[1]) && n < 5000; n++) ps.add(n);
  }
  const all = extractFromDoc(d, ps.size ? ps : null).map(c => ({...c, doc: d.name}));
  const txtN = all.filter(c => c.txt).length;
  const base = $('xTxt').checked ? all : all.filter(c => !c.txt);
  const hidden = base.filter(c => c.off).length;
  cands = $('xAll').checked ? base : base.filter(c => !c.off);
  if (!cands.length) { $('xList').innerHTML = '<p class="hint">行事計画表（学期ごと・月ごと）の日付が見つかりませんでした。対象ページを指定してください。' + (txtN ? `（表以外の文章から${txtN}件の候補があります。「表以外の文章からも拾う」で表示できます）` : '') + (hidden ? `（会議・起案などの日時${hidden}件は表示していません）` : '') + '</p>'; return; }
  $('xList').innerHTML = `<p class="hint">${cands.length}件見つかりました。${hidden && !$('xAll').checked ? `（会議・起案などの日時${hidden}件は除きました）` : ''}不要なものはチェックを外し、日付・予定名は直せます。</p>` +
    cands.map((c, i) => `<div class="item" data-i="${i}"><label style="display:flex;gap:8px;align-items:center;margin:0"><input type="checkbox" ${c.off ? '' : 'checked'} style="width:24px;height:24px"> <span class="meta">${escapeHtml(c.page ? c.page + 'ページ' : '本文')}${c.off ? '（会議・毎日の連絡・祝日などのため、チェックなし）' : ''}${c.low ? '（日付が不確かです。日付を確認してください）' : ''}</span></label>` +
      `<div class="row"><input type="date" class="xd" value="${escapeHtml(c.date)}"><input type="time" class="xt" value="${escapeHtml(c.time)}"><input type="time" class="xe" value="${escapeHtml(c.end || '')}"></div>` +
      `<input class="xn" value="${escapeHtml(c.title)}" style="margin-top:6px"></div>`).join('') +
    '<div class="row" style="margin-top:10px"><button class="primary" data-x="reg">チェックした予定を登録</button></div><div id="xStatus" class="status"></div>';
}
async function xListClick(e) {
  const b = e.target.closest('button[data-x="reg"]');
  if (!b) return;
  const existing = await getAll('events');
  let n = 0, skip = 0;
  for (const row of $('xList').querySelectorAll('.item')) {
    if (!row.querySelector('input[type=checkbox]').checked) continue;
    const c = cands[Number(row.dataset.i)];
    const date = row.querySelector('.xd').value, time = row.querySelector('.xt').value, end = row.querySelector('.xe').value, title = row.querySelector('.xn').value.trim();
    if (!date || !title) continue;
    if (existing.some(x => x.date === date && x.title === title)) { skip++; continue; }
    await put('events', {id: crypto.randomUUID(), date, time, end: time ? end : '', title, note: `${c.doc} ${c.page ? c.page + 'ページ' : ''}`.trim()});
    n++;
  }
  $('xStatus').textContent = `${n}件登録しました` + (skip ? `（同じ予定${skip}件は重複のため省略）` : '');
  renderEvents();
}
function buildIcs(list) {
  const z = n => String(n).padStart(2, '0');
  const esc = t => String(t || '').replace(/\\/g, '\\\\').replace(/\n/g, '\\n').replace(/,/g, '\\,').replace(/;/g, '\;');
  const fold = line => { const o = []; let l = line; while (l.length > 70) { o.push(l.slice(0, 70)); l = ' ' + l.slice(70); } o.push(l); return o.join('\r\n'); };
  const stampNow = new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d+/, '');
  const alarm = (trig, desc) => ['BEGIN:VALARM', 'ACTION:DISPLAY', 'DESCRIPTION:' + esc(desc), 'TRIGGER:' + trig, 'END:VALARM'];
  const L = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//SchoolSearch//JP', 'CALSCALE:GREGORIAN'];
  for (const x of list) {
    const ymd = x.date.replaceAll('-', '');
    L.push('BEGIN:VEVENT', `UID:${x.id}@school-search.local`, 'DTSTAMP:' + stampNow);
    if (x.time) {
      const st = new Date(x.date + 'T' + x.time + ':00'), en = x.end ? new Date(x.date + 'T' + x.end + ':00') : new Date(st.getTime() + 3600000);
      const f = d => d.getFullYear() + z(d.getMonth() + 1) + z(d.getDate()) + 'T' + z(d.getHours()) + z(d.getMinutes()) + '00';
      L.push('DTSTART:' + f(st), 'DTEND:' + f(en));
    } else {
      const nx = new Date(x.date + 'T00:00:00'); nx.setDate(nx.getDate() + 1);
      L.push('DTSTART;VALUE=DATE:' + ymd, 'DTEND;VALUE=DATE:' + nx.getFullYear() + z(nx.getMonth() + 1) + z(nx.getDate()));
    }
    L.push(fold('SUMMARY:' + esc(x.title)));
    if (x.note) L.push(fold('DESCRIPTION:' + esc(x.note)));
    if (x.time) L.push(...alarm('-P1D', '明日：' + x.title), ...alarm('-PT30M', '30分後：' + x.title));
    else L.push(...alarm('-PT15H', '明日：' + x.title), ...alarm('PT9H', '今日：' + x.title));
    L.push('END:VEVENT');
  }
  L.push('END:VCALENDAR');
  return L.join('\r\n') + '\r\n';
}
async function exportIcs() {
  const t = new Date(); const today = t.getFullYear() + '-' + String(t.getMonth() + 1).padStart(2, '0') + '-' + String(t.getDate()).padStart(2, '0');
  const list = (await getAll('events')).filter(x => x.date >= today).sort((a, b) => (a.date + a.time).localeCompare(b.date + b.time));
  if (!list.length) { $('xIcsStatus').textContent = '今日以降の予定がありません'; return; }
  download('予定まとめ.ics', buildIcs(list), 'text/calendar');
  $('xIcsStatus').textContent = `${list.length}件を書き出しました。開いて「すべて追加」を押してください。`;
}
function download(name, content, type) {
  const url = URL.createObjectURL(new Blob([content], {type}));
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 3000);
}
function calendarFile(x) {
  const z = n => String(n).padStart(2, '0');
  const stamp = x.date.replaceAll('-', '') + 'T' + (x.time || '09:00').replace(':', '') + '00';
  const start = new Date(x.date + 'T' + (x.time || '09:00') + ':00');
  const end = x.end && x.time ? new Date(x.date + 'T' + x.end + ':00') : new Date(start.getTime() + 3600000);
  const fmt = d => d.getFullYear() + z(d.getMonth() + 1) + z(d.getDate()) + 'T' + z(d.getHours()) + z(d.getMinutes()) + '00';
  const esc = s => String(s || '').replace(/\\/g, '\\\\').replace(/\n/g, '\\n').replace(/,/g, '\\,').replace(/;/g, '\\;');
  download('予定-' + x.date + '.ics',
    `BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//SchoolSearch//JP\r\nBEGIN:VEVENT\r\n` +
    `UID:${x.id}@school-search.local\r\nDTSTAMP:${new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d+/, '')}\r\n` +
    `DTSTART:${stamp}\r\nDTEND:${fmt(end)}\r\nSUMMARY:${esc(x.title)}\r\nDESCRIPTION:${esc(x.note)}\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n`,
    'text/calendar');
}

// ---- バックアップ（版1のJSON形式。原本PDFは含めない） --------------------
async function exportBackup() {
  alert('原本PDFはバックアップに含まれません。原本はこの端末内に残ります。');
  const docs = (await getAll('docs')).map(d => {
    const {blob, ...rest} = d;   // 原本は形式が大きいため含めない
    return rest;
  });
  download('校内資料検索バックアップ-' + new Date().toISOString().slice(0, 10) + '.json',
    JSON.stringify({version: 1, docs, events: await getAll('events')}), 'application/json');
}
$('restore').addEventListener('change', async e => {
  try {
    const f = e.target.files[0];
    if (!f) return;
    const data = JSON.parse(await f.text());
    if (data.version !== 1 || !Array.isArray(data.docs) || !Array.isArray(data.events)) throw Error('対応していないバックアップです');
    if (!confirm(`資料${data.docs.length}件・予定${data.events.length}件を復元しますか？\n同じIDの既存データは上書きされます（既存の原本は残します）。`)) return;
    for (const d of data.docs) {
      const old = await getOne('docs', d.id);
      if (old) {
        if (!d.blob && old.blob) d.blob = old.blob;      // 原本を消さない
        if (!d.layout && old.layout) d.layout = old.layout;
      }
      await put('docs', d);
    }
    for (const x of data.events) await put('events', x);
    alert('復元しました');
    renderDocs();
    renderEvents();
  } catch (err) {
    alert('復元失敗: ' + err.message);
  } finally {
    e.target.value = '';
  }
});
async function storageInfo() {
  try {
    $('storageStatus').textContent = `資料 ${(await getAll('docs')).length}件、予定 ${(await getAll('events')).length}件を保存中。`;
  } catch (e) {
    $('storageStatus').textContent = '保存件数の取得でエラー: ' + e.message;
  }
}

// ---- 起動 -------------------------------------------------------------
$('docsList').innerHTML = '<p class="hint">端末内の保存領域を準備中…</p>';
init().then(async () => {
  diag('データベース接続: OK');
  try { navigator.storage?.persist?.(); } catch (_) {}
  setupSearchMode();
  renderDocs();
  renderEvents();
  try {
    const [d, x] = await Promise.all([getAll('docs'), getAll('events')]);
    diag(`保存されている資料: ${d.length}件 / 予定: ${x.length}件`);
  } catch (e) {
    diag('保存データの読み取りエラー: ' + e.message);
  }
  $('eventDate').value = new Date().toLocaleDateString('sv-SE');
  if ('serviceWorker' in navigator && location.protocol === 'https:') {
    navigator.serviceWorker.register('./sw.js').catch(() => {});
  }
}).catch(e => { diag('データベース接続: 失敗（' + e.message + '）'); alert('端末内保存を利用できません: ' + e.message); });
setupExtractPanel();
