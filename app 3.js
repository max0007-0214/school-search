'use strict';
// 校内資料検索 v0.7
// 既存のIndexedDB（school-search-local-v1 / docs・events）の構造と名前は変更しない。
// 通信: 資料の内容は一切送信しない。PDF解析・OCRのプログラム本体のみCDNから読み込む。

let db;
let wakeLock = null;
const $ = id => document.getElementById(id);
const escapeHtml = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const nfkc = s => String(s ?? '').normalize('NFKC');
const countChars = s => [...s].filter(c => !/\s/u.test(c)).length;
const setStatus = msg => { $('importStatus').textContent = msg; };
// 診断欄：起動状況やエラーを画面上部に表示する（データには触れない）
const diagBox = (() => {
  const el = document.createElement('pre');
  el.id = 'diag';
  el.style.cssText = 'white-space:pre-wrap;font-size:13px;line-height:1.6;background:#1b2532;color:#cfe3ff;border:1px solid #435369;border-radius:10px;padding:10px;margin:0 0 15px;font-family:inherit';
  const m = document.querySelector('main');
  if (m) m.prepend(el);
  return el;
})();
function diag(msg) { diagBox.textContent += msg + '\n'; }
diag('起動: 校内資料検索 v0.7.2（診断版）の読み込みOK');
window.addEventListener('error', e => diag('エラー: ' + (e.message || e.type)));
window.addEventListener('unhandledrejection', e => diag('エラー(非同期): ' + ((e.reason && e.reason.message) || e.reason)));

// ---- 設定 -------------------------------------------------------------
const PDFJS_BASE = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/';
// OCR（Tesseract.js、無料・オープンソース）。初回のみ読み込み、Service Workerがキャッシュします。
const OCR_JS = 'https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js';
const OCR_WORKER = 'https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/worker.min.js';
const OCR_CORE = 'https://cdn.jsdelivr.net/npm/tesseract.js-core@5.1.0/';
const OCR_LANG_DATA = 'https://cdn.jsdelivr.net/npm/@tesseract.js-data/jpn/4.0.0_best_int/';
const OCR_LANG = 'jpn';
const OCR_SCALE = 3;                 // 1pt=1/72インチ。3倍は約216dpi相当
const OCR_MAX_PIXELS = 12000000;     // iPad Safariのcanvas上限より余裕を持たせる

// ---- 画面切替 ---------------------------------------------------------
function showTab(t) {
  for (const x of ['docs', 'events', 'help']) {
    $(x).classList.toggle('hide', x !== t);
    $('tab' + x[0].toUpperCase() + x.slice(1)).classList.toggle('active', x === t);
  }
  if (t === 'help') storageInfo();
}

// ---- IndexedDB（既存データを壊さないよう、既存ストアは作り直さない） ----
function init() {
  return new Promise((resolve, reject) => {
    // 版の番号を指定せずに開く（既存の版が新しくても、データを消さずに開けるようにするため）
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

// ---- Word / Excel（zip内のXMLを読む） ---------------------------------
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
  if (ext === 'pdf') return extractPdf(await file.arrayBuffer(), progress);
  return {text: '', note: '本文抽出非対応', method: ''};
}

// ---- 外部ライブラリの読み込み（初回のみ、以後は再利用） --------------------
const loadingScripts = {};
function loadScript(url, globalName, message) {
  if (window[globalName]) return Promise.resolve(window[globalName]);
  if (!loadingScripts[url]) {
    loadingScripts[url] = new Promise((resolve, reject) => {
      const s = document.createElement('script');
      s.src = url;
      const fail = err => { delete loadingScripts[url]; reject(err) };
      s.onload = () => window[globalName] ? resolve(window[globalName]) : fail(Error(message));
      s.onerror = () => fail(Error(message + '（インターネット接続を確認してください）'));
      document.head.appendChild(s);
    });
  }
  return loadingScripts[url];
}

// ---- PDF：文字データの読み取り ----------------------------------------
// v0.6の不具合: 全項目の後ろに空白を入れていたため、日本語の語句が「短縮 B 校時」のように分割された。
// 修正: 実際に文字間の隙間がある場合だけ空白を入れる。
function joinTextItems(items) {
  let out = '', prev = null;
  for (const item of items) {
    const s = item.str || '';
    if (prev && s && item.transform && prev.transform) {
      const dy = Math.abs(item.transform[5] - prev.transform[5]);
      if (dy > 3) {
        if (!out.endsWith('\n')) out += '\n';
      } else {
        const size = Math.abs(prev.transform[3]) || Math.abs(prev.transform[0]) || 10;
        const gap = item.transform[4] - (prev.transform[4] + (prev.width || 0));
        if (gap > size * 0.3) out += ' ';
      }
    }
    out += s;
    if (item.hasEOL && !out.endsWith('\n')) out += '\n';
    if (s) prev = item;
  }
  return out;
}
function normalizeText(s) {
  return nfkc(s).replace(/[ \t]+/g, ' ').replace(/ *\n */g, '\n').replace(/\n{3,}/g, '\n\n').trim();
}
async function readTextLayer(page) {
  const content = await page.getTextContent({disableCombineTextItems: false, includeMarkedContent: false});
  const items = content.items.filter(i => typeof i.str === 'string');
  const text = normalizeText(joinTextItems(items));
  return {text, itemCount: items.length, chars: countChars(text)};
}

// ---- PDF：OCR（画像だけのページ用） ------------------------------------
// OCRの認識結果は「日 本 語」のように文字間に空白が入りやすいため、日本語どうしの間の空白を除きます。
function compactCjkSpaces(s) {
  const cjk = '[\\u3000-\\u9fff\\uf900-\\ufaff\\uff00-\\uffef]';
  return s.replace(new RegExp('(' + cjk + ')[ ]+(?=' + cjk + ')', 'g'), '$1');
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
  return canvas;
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
// 1) 全ページの文字データを読む  2) 文字が無かったページだけOCR  3) 合わせて保存用の本文を作る
async function extractPdf(buffer, progress = () => {}) {
  const lib = await loadScript(PDFJS_BASE + 'pdf.min.js', 'pdfjsLib', 'PDF解析ライブラリを読み込めません');
  lib.GlobalWorkerOptions.workerSrc = PDFJS_BASE + 'pdf.worker.min.js';
  const pdf = await lib.getDocument({
    data: new Uint8Array(buffer),
    useSystemFonts: true,
    cMapUrl: PDFJS_BASE + 'cmaps/',
    cMapPacked: true,
    standardFontDataUrl: PDFJS_BASE + 'standard_fonts/'
  }).promise;
  try {
    const total = pdf.numPages;
    const texts = new Array(total).fill('');
    const info = new Array(total);

    for (let n = 1; n <= total; n++) {
      progress(`文字データを確認中 ${n}/${total}ページ`);
      const page = await pdf.getPage(n);
      try {
        const r = await readTextLayer(page);
        texts[n - 1] = r.text;
        info[n - 1] = {items: r.itemCount, chars: r.chars, method: r.chars ? 'text' : 'none'};
      } finally { page.cleanup(); }
    }

    const targets = [];
    info.forEach((x, i) => { if (x.chars === 0) targets.push(i + 1); });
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
            canvas = await renderPageForOcr(page);
            const r = await worker.recognize(canvas);
            texts[n - 1] = compactCjkSpaces(normalizeText(r.data?.text || ''));
            info[n - 1].method = 'ocr';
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

    const chars = texts.reduce((sum, t) => sum + countChars(t), 0);
    if (chars === 0) throw Error(`文字を取得できませんでした（${total}ページ、文字データ・OCRとも0文字）`);
    const textPages = info.filter(x => x.method === 'text').length;
    const ocrPages = info.filter(x => x.method === 'ocr').length;
    let note = `抽出 ${chars}文字 / ${total}ページ（文字データ${textPages}ページ・OCR${ocrPages}ページ）`;
    if (ocrFailed.length) note += `・OCR失敗${ocrFailed.length}ページ（${ocrFailed.slice(0, 10).join(', ')}）`;
    return {
      text: texts.map((t, i) => '【' + (i + 1) + 'ページ】\n' + t).join('\n\n'),
      note,
      method: ocrPages ? 'ocr' : 'text'
    };
  } finally {
    await pdf.destroy();
  }
}

// ---- 資料の保存・一覧 -------------------------------------------------
async function saveDoc(file, result) {
  const id = file.name + '|' + file.size + '|' + file.lastModified;
  const old = await getOne('docs', id);
  await put('docs', {
    id,
    name: file.name,
    size: file.size,
    modified: file.lastModified,
    added: old?.added ?? Date.now(),   // 再登録しても登録日時は残す
    text: result.text,
    note: result.note,
    method: result.method || ''
  });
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

// 検索結果の「何ページ目か」「一致の数」を作る（本文中の【n ページ】の見出しから判定）
function hitInfo(body, ix, term) {
  const heads = [...body.slice(0, ix).matchAll(/【(\d+)ページ】/g)];
  const page = heads.length ? heads[heads.length - 1][1] + 'ページ目' : '';
  const count = body.toLowerCase().split(term).length - 1;
  return [page, count > 1 ? '一致' + count + 'か所' : ''].filter(Boolean).join(' · ');
}
// 全文表示：検索語を黄色で囲む（最初の一致までスクロール）
function highlightHtml(text, term) {
  if (!term) return escapeHtml(text);
  const lower = text.toLowerCase(), t = term.toLowerCase();
  let out = '', i = 0, idx;
  while ((idx = lower.indexOf(t, i)) >= 0) {
    out += escapeHtml(text.slice(i, idx));
    out += '<mark style="background:#ff8a00;color:#000;font-weight:700;padding:0 2px;border-radius:3px">' + escapeHtml(text.slice(idx, idx + t.length)) + '</mark>';
    i = idx + t.length;
  }
  return out + escapeHtml(text.slice(i));
}
function openViewer(doc, term) {
  let v = document.getElementById('viewer');
  if (!v) {
    v = document.createElement('div');
    v.id = 'viewer';
    v.style.cssText = 'position:fixed;inset:0;background:#141a23;z-index:50;overflow:auto;padding:16px;';
    document.body.appendChild(v);
  }
  const text = nfkc(doc.text || doc.note || '本文なし');
  v.innerHTML =
    '<div class="row" style="margin-bottom:12px"><button class="primary" id="viewerClose">閉じる</button></div>' +
    '<div class="name">' + escapeHtml(doc.name) + '</div>' +
    '<div class="meta">' + (term ? '検索語「' + escapeHtml(term) + '」をオレンジ色で表示（最初の語のみ）' : '') + '</div>' +
    '<div style="white-space:pre-wrap;line-height:1.7;font-size:16px;overflow-wrap:anywhere;margin-top:10px">' + highlightHtml(text, term) + '</div>';
  v.style.display = 'block';
  document.getElementById('viewerClose').onclick = () => { v.style.display = 'none'; };
  const first = v.querySelector('mark');
  if (first) first.scrollIntoView({block: 'center'});
}

async function renderDocs() {
  try { await renderDocsInner(); } catch (e) { diag('資料一覧の表示でエラー: ' + e.message); }
}
async function renderDocsInner() {
  if (!db) return;
  const q = nfkc($('query').value).trim().toLowerCase().split(/\s+/).filter(Boolean);
  const docs = (await getAll('docs')).sort((a, b) => b.added - a.added);
  const found = docs.filter(d => {
    const hay = nfkc(d.name + ' ' + (d.text || '')).toLowerCase();
    return q.every(w => hay.includes(w));
  });
  $('docsList').innerHTML = `<p class="hint">${found.length}件表示 / 保存済み${docs.length}件</p>` + found.map(d => {
    const body = nfkc(d.text || '');
    const ix = q.length ? body.toLowerCase().indexOf(q[0]) : -1;
    const snippet = ix >= 0 ? body.slice(Math.max(0, ix - 65), ix + 150) : body.slice(0, 180);
    const where = ix >= 0 ? hitInfo(body, ix, q[0]) : '';
    const pill = d.note ? `<span class="pill">${d.method === 'ocr' ? 'OCR抽出' : '抽出メモあり'}</span>` : '';
    return `<div class="item"><div class="name">${escapeHtml(d.name)}</div>` +
      `<div class="meta">${new Date(d.added).toLocaleString('ja-JP')} · ${Math.ceil(d.size / 1024)}KB ${pill}${where ? ' · ' + where : ''}</div>` +
      `<div class="snippet">${escapeHtml(snippet || d.note || '本文を抽出できませんでした')}</div>` +
      `<div class="row"><button class="small" data-action="view" data-id="${escapeHtml(d.id)}">本文を見る</button>` +
      `<button class="small danger" data-action="delete" data-id="${escapeHtml(d.id)}">削除</button></div></div>`;
  }).join('');
}
$('docsList').addEventListener('click', async e => {
  const b = e.target.closest('button[data-action]');
  if (!b) return;
  const id = b.dataset.id;
  if (b.dataset.action === 'delete') {
    if (confirm('この資料を削除しますか？')) { await del('docs', id); renderDocs(); }
  } else {
    const d = await getOne('docs', id);
    const term = nfkc($('query').value).trim().toLowerCase().split(/\s+/).filter(Boolean)[0] || '';
    if (d) openViewer(d, term);
  }
});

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
    .map(x => `<div class="item"><div class="name">${escapeHtml(x.date)} ${escapeHtml(x.time)}　${escapeHtml(x.title)}</div>` +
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
  const end = new Date(start.getTime() + 3600000);
  const fmt = d => d.getFullYear() + z(d.getMonth() + 1) + z(d.getDate()) + 'T' + z(d.getHours()) + z(d.getMinutes()) + '00';
  const esc = s => String(s || '').replace(/\\/g, '\\\\').replace(/\n/g, '\\n').replace(/,/g, '\\,').replace(/;/g, '\\;');
  download('予定-' + x.date + '.ics',
    `BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//SchoolSearch//JP\r\nBEGIN:VEVENT\r\n` +
    `UID:${x.id}@school-search.local\r\nDTSTAMP:${new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d+/, '')}\r\n` +
    `DTSTART:${stamp}\r\nDTEND:${fmt(end)}\r\nSUMMARY:${esc(x.title)}\r\nDESCRIPTION:${esc(x.note)}\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n`,
    'text/calendar');
}

// ---- バックアップ（形式はv0.6と同じversion 1のJSON） --------------------
async function exportBackup() {
  download('校内資料検索バックアップ-' + new Date().toISOString().slice(0, 10) + '.json',
    JSON.stringify({version: 1, docs: await getAll('docs'), events: await getAll('events')}), 'application/json');
}
$('restore').addEventListener('change', async e => {
  try {
    const f = e.target.files[0];
    if (!f) return;
    const data = JSON.parse(await f.text());
    if (data.version !== 1 || !Array.isArray(data.docs) || !Array.isArray(data.events)) throw Error('対応していないバックアップです');
    if (!confirm(`資料${data.docs.length}件・予定${data.events.length}件を復元しますか？\n同じIDの既存データは上書きされます。`)) return;
    for (const d of data.docs) await put('docs', d);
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
// v0.6にあった「起動時に旧PDFの本文を消す処理」は、既存データ保護のため削除しました。
$('docsList').innerHTML = '<p class="hint">端末内の保存領域を準備中…</p>';
init().then(async () => {
  diag('データベース接続: OK');
  try { navigator.storage?.persist?.(); } catch (_) {}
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
