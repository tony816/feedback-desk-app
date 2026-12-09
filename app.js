// 피드백 작업대: 넣기 → 탭으로 짚고 손잡이로 늘이기·줄이기 → 메모 → 길게 눌러 순서 바꾸기 → 묶음 복사
import { chunkWords, splitSentences, splitWords } from './segment.js';
import { markdownToHtml, docxToHtml, imageToDataUrl, pdfToPages } from './loaders.js';
import { saveWork, loadWork, loadCurrent, listWorks, setCurrent, deleteWork, clearWorks } from './store.js';

const $ = (id) => document.getElementById(id);
const doc = $('doc');
const memo = $('memo');
const reason = $('reason');
const selbar = $('selbar');

const freshState = () => ({ feedback: [], ops: [], fig: 0, eid: 0, fseq: 0, src: 0, pageTexts: {} });
let state = freshState();
/** 지금 잡힌 범위. text: {kind,a,b,anchor,editFid} (a·b: 처음·끝 단어) / box: {kind,eid,cx,cy,w,h,whole,editFid} */
let sel = null;

// ───────────────────────── 글자 다루기 ─────────────────────────
const SKIP = '.badge, .skip, .box, .cap';
function textNodes(el) {
  const out = [];
  const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT, {
    acceptNode: (n) => (n.parentElement && n.parentElement.closest(SKIP) ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT),
  });
  while (w.nextNode()) out.push(w.currentNode);
  return out;
}
const textOf = (el) => textNodes(el).map((n) => n.data).join('');
const norm = (s) => s.replace(/\s+/g, ' ').trim();
const clip = (s, n) => { s = norm(s); return s.length > n ? s.slice(0, n - 1) + '…' : s; };
const tail = (s, n) => { s = norm(s); return s.length > n ? '…' + s.slice(-n) : s; };
const clipMid = (s, n) => {
  s = norm(s);
  if (s.length <= n) return s;
  const a = Math.round(n * 0.62);
  return s.slice(0, a) + ' … ' + s.slice(-(n - a - 3));
};
const clamp = (v, a, b) => Math.min(b, Math.max(a, v));
const pct = (v) => Math.round(clamp(v, 0, 1) * 100);

function newEid(el) { el.dataset.eid = 'e' + ++state.eid; return el.dataset.eid; }
const byEid = (id) => doc.querySelector(`[data-eid="${id}"]`);

const LABEL = {
  P: '문단', LI: '항목', H1: '제목', H2: '제목', H3: '제목', H4: '제목', H5: '제목', H6: '제목',
  TD: '칸', TH: '칸', TR: '행', TABLE: '표', UL: '목록', OL: '목록', BLOCKQUOTE: '인용', PRE: '코드', DD: '설명', DT: '용어',
};
const labelOf = (el) => (el.classList.contains('sent') ? '문장' : el.classList.contains('lead') ? '항목' : LABEL[el.tagName] || '부분');

// ───────────────────────── 넣은 것을 짚을 수 있게 다듬기 ─────────────────────────
const BLOCK_TAGS = new Set(['P', 'LI', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'TD', 'TH', 'DT', 'DD', 'BLOCKQUOTE', 'PRE', 'DIV', 'UL', 'OL', 'DL', 'TABLE', 'THEAD', 'TBODY', 'TR', 'SECTION', 'ARTICLE', 'HR', 'FIGURE']);
const HOSTS = 'p,li,h1,h2,h3,h4,h5,h6,td,th,dt,dd,pre';

function lineRanges(text) {
  const out = [];
  const re = /[^\n]+/g;
  let m;
  while ((m = re.exec(text))) {
    let s = m.index, e = m.index + m[0].length;
    while (s < e && /\s/.test(text[s])) s++;
    while (e > s && /\s/.test(text[e - 1])) e--;
    if (e > s) out.push({ start: s, end: e });
  }
  return out;
}

/** 한 덩어리(문단·항목·칸) 안의 글을 문장 span 으로 나누고, 문장 안은 단어 span 으로 나눈다. */
function segmentHost(host, lineMode) {
  const nodes = textNodes(host);
  const text = nodes.map((n) => n.data).join('');
  if (!text.trim()) return;
  const ranges = lineMode ? lineRanges(text) : splitSentences(text);
  if (!ranges.length) return;
  const starts = [];
  let acc = 0;
  for (const n of nodes) { starts.push(acc); acc += n.data.length; }
  const at = (off, isEnd) => {
    for (let i = 0; i < nodes.length; i++) {
      const s = starts[i], e = s + nodes[i].data.length;
      if (isEnd ? off <= e : off < e) return [nodes[i], off - s];
    }
    const last = nodes[nodes.length - 1];
    return [last, last.data.length];
  };
  const frag = (a, b) => {
    const r = document.createRange();
    if (a) r.setStart(a[0], a[1]); else r.setStart(host, 0);
    if (b) r.setEnd(b[0], b[1]); else r.setEnd(host, host.childNodes.length);
    return r.cloneContents();
  };
  const parts = [];
  let prevEnd = null;
  for (const r of ranges) {
    parts.push(frag(prevEnd === null ? null : at(prevEnd, true), at(r.start, false)));
    const sent = document.createElement('span');
    sent.className = 'sent';
    sent.appendChild(frag(at(r.start, false), at(r.end, true)));
    parts.push(sent);
    prevEnd = r.end;
  }
  parts.push(frag(at(prevEnd, true), null));
  host.replaceChildren(...parts);
  host.dataset.tb = '1';
  for (const s of host.querySelectorAll('.sent')) wrapWords(s);
}

function wrapWords(sent) {
  const text = textOf(sent);
  const words = splitWords(text);
  let off = 0;
  for (const tn of textNodes(sent)) {
    const ns = off, ne = off + tn.data.length;
    off = ne;
    const out = document.createDocumentFragment();
    let cur = ns;
    for (let i = 0; i < words.length; i++) {
      const w = words[i];
      if (w.end <= ns || w.start >= ne) continue;
      const s = Math.max(w.start, ns), e = Math.min(w.end, ne);
      if (s > cur) out.append(text.slice(cur, s));
      const sp = document.createElement('span');
      sp.className = 'w';
      sp.dataset.w = String(i);
      sp.textContent = text.slice(s, e);
      out.append(sp);
      cur = e;
    }
    if (cur < ne) out.append(text.slice(cur, ne));
    tn.replaceWith(out);
  }
}

function prepareText(root) {
  for (const host of [...root.querySelectorAll(HOSTS)]) {
    if (host.closest('.skip, .img-item, .page')) continue;
    const kids = [...host.childNodes];
    const hasBlock = kids.some((k) => k.nodeType === 1 && BLOCK_TAGS.has(k.tagName));
    if (!hasBlock) { segmentHost(host, host.tagName === 'PRE'); continue; }
    // 목록 항목 안에 하위 목록이 있으면, 항목 자기 글만 따로 묶는다.
    let run = [];
    const flush = () => {
      if (run.some((n) => n.textContent.trim())) {
        const span = document.createElement('span');
        span.className = 'lead';
        run[0].before(span);
        for (const n of run) span.appendChild(n);
        segmentHost(span, false);
      }
      run = [];
    };
    for (const k of kids) {
      if (k.nodeType === 1 && BLOCK_TAGS.has(k.tagName)) flush();
      else run.push(k);
    }
    flush();
  }
}

function makeFigure(img, n, name, inline) {
  const el = document.createElement(inline ? 'span' : 'figure');
  el.className = inline ? 'imgwrap' : 'img-item';
  el.dataset.fig = String(n);
  el.dataset.name = name;
  const frame = document.createElement('span');
  frame.className = 'frame';
  frame.style.display = inline ? 'inline-block' : 'block';
  img.draggable = false;
  frame.appendChild(img);
  el.appendChild(frame);
  if (!inline) {
    const cap = document.createElement('span');
    cap.className = 'cap skip';
    cap.textContent = `그림 ${n} · ${name}`;
    el.appendChild(cap);
  }
  return el;
}

function hoistImages(root, srcName) {
  for (const img of [...root.querySelectorAll('img')]) {
    if (img.closest('.img-item, .imgwrap, .page')) continue;
    const n = ++state.fig;
    const name = (img.getAttribute('alt') || '').trim() || `${srcName} 안 그림`;
    const p = img.parentElement;
    const alone = p && p !== root && (p.tagName === 'P' || p.tagName === 'DIV') && p.querySelectorAll('img').length === 1 && !p.textContent.trim();
    const item = makeFigure(img.cloneNode(), n, name, !alone);
    if (alone) p.replaceWith(item); else img.replaceWith(item);
  }
}

const ID_TARGETS = '.sent, [data-tb], p, li, h1, h2, h3, h4, h5, h6, td, th, tr, table, ul, ol, blockquote, pre, dd, dt, .img-item, .imgwrap, .page';
function assignIds(root) {
  for (const el of root.querySelectorAll(ID_TARGETS)) if (!el.dataset.eid) newEid(el);
  if (root.matches?.(ID_TARGETS) && !root.dataset.eid) newEid(root);
}

// ── 되돌리기(Ctrl+Z)·다시 하기(Ctrl+Y) ──
// 바뀌기 직전 모습을 쌓아 둔다. 그림 data URL 은 복제해도 브라우저가 문자열을 함께 써서 메모리를 크게 먹지 않는다.
let undoStack = [], redoStack = [];
function snap() {
  const c = doc.cloneNode(true);
  c.querySelectorAll('.box.live').forEach((e) => e.remove());
  c.querySelectorAll('.hl, .hl-whole, .drag-src').forEach((e) => e.classList.remove('hl', 'hl-whole', 'drag-src'));
  return { doc: c, state: { ...state, feedback: structuredClone(state.feedback), ops: structuredClone(state.ops) } };
}
/** 사용자가 무언가를 바꾸기 직전에 부른다 */
function checkpoint() {
  if (state.sample) return;
  undoStack.push(snap());
  if (undoStack.length > 40) undoStack.shift();
  redoStack = [];
}
function putSnap(sn) {
  clearSel();
  doc.replaceChildren(...sn.doc.cloneNode(true).childNodes);
  state = { ...sn.state, feedback: structuredClone(sn.state.feedback), ops: structuredClone(sn.state.ops) };
  doc.querySelectorAll('.moved').forEach((e) => e.classList.remove('moved'));
  for (const o of state.ops) doc.querySelector(`[data-eid="${o.eid}"]`)?.classList.add('moved');
  afterChange();
}
function undo() {
  if (!undoStack.length) return toast('되돌릴 게 없어요');
  redoStack.push(snap());
  putSnap(undoStack.pop());
  toast('되돌렸어요', null, null, 1400);
}
function redo() {
  if (!redoStack.length) return toast('다시 할 게 없어요');
  undoStack.push(snap());
  putSnap(redoStack.pop());
  toast('다시 했어요', null, null, 1400);
}
const resetUndo = () => { undoStack = []; redoStack = []; };

/** 넣은 덩어리(붙여 넣은 글·파일·그림)마다 이름표 줄과 [지우기]. 화면을 그릴 때마다 새로 단다. */
function syncDividers() {
  doc.querySelectorAll(':scope > .src-divider').forEach((d) => d.remove());
  if (state.sample) return;
  let prev = null;
  for (const el of [...doc.children]) {
    const s = el.dataset.src;
    if (s && s !== prev) {
      const d = document.createElement('div');
      d.className = 'src-divider skip';
      const name = document.createElement('span');
      name.textContent = s;
      const b = document.createElement('button');
      b.className = 'src-del quiet';
      b.textContent = '지우기';
      b.setAttribute('aria-label', `${s} 지우기`);
      b.addEventListener('pointerdown', (e) => e.stopPropagation());
      b.onclick = (e) => { e.stopPropagation(); deleteSource(s); };
      d.append(name, b);
      el.before(d);
    }
    if (s) prev = s;
  }
}
function deleteSource(s) {
  checkpoint();
  clearSel();
  for (const el of [...doc.children]) if (el.dataset.src === s) el.remove();
  state.ops = state.ops.filter((o) => doc.querySelector(`[data-eid="${o.eid}"]`));
  afterChange(); // 지운 덩어리에 달린 피드백은 renderMarks 가 뺀다
  toast(`"${s}" 지웠어요`, '되돌리기', undo, 6000);
}

function addDivider(label) {
  if (!doc.children.length) return;
  const d = document.createElement('div');
  d.className = 'src-divider skip';
  d.textContent = label;
  doc.appendChild(d);
}

function addHtml(html, srcName) {
  const tmp = document.createElement('div');
  tmp.innerHTML = html;
  for (const n of [...tmp.childNodes]) {
    if (n.nodeType === 3) {
      if (!n.data.trim()) { n.remove(); continue; }
      const p = document.createElement('p');
      p.textContent = n.data;
      n.replaceWith(p);
    }
  }
  checkpoint();
  hoistImages(tmp, srcName);
  prepareText(tmp);
  assignIds(tmp);
  addDivider(srcName);
  for (const n of [...tmp.children]) { n.dataset.src = srcName; doc.appendChild(n); }
  afterChange();
}

function addMarkdown(md, srcName) {
  leaveSample();
  addHtml(markdownToHtml(md), srcName || `붙여 넣은 글 ${++state.src}`);
}
/** 클립보드 글을 구별하는 짧은 표: 같은 글을 두 번 새 작업으로 열지 않으려고 */
const clipKey = (t) => { const n = norm(t || ''); return n.length + ':' + n.slice(0, 300); };
/** 클립보드에서 가져온 글을 넣고, 이 작업이 어떤 글에서 왔는지 적어 둔다 */
function addClip(t) {
  addMarkdown(t);
  state.clips = [...(state.clips || []), clipKey(t)].slice(-5);
  persistSoon();
}

async function addImageFile(file) {
  leaveSample();
  checkpoint();
  const url = await imageToDataUrl(file);
  const img = new Image();
  img.src = url;
  img.alt = file.name || '붙여 넣은 그림';
  const fig = makeFigure(img, ++state.fig, img.alt, false);
  fig.dataset.src = img.alt;
  assignIds(fig);
  doc.appendChild(fig);
  afterChange();
}

async function addPdf(file, quiet = false) {
  const name = file.name || 'PDF';
  if (!quiet) { busy(`${name} 읽는 중…`); checkpoint(); }
  let first = true;
  await pdfToPages(await file.arrayBuffer(), ({ num, total, dataUrl, items }) => {
    if (quiet && !state.sample) return; // 샘플을 읽는 사이 사용자가 자기 것을 넣음
    if (first) { addDivider(name); first = false; }
    const page = document.createElement('div');
    page.className = 'page';
    page.dataset.pdf = name;
    page.dataset.page = String(num);
    page.dataset.src = name;
    const frame = document.createElement('span');
    frame.className = 'frame';
    frame.style.display = 'block';
    const img = new Image();
    img.src = dataUrl;
    img.alt = `${name} p.${num}`;
    img.draggable = false;
    frame.appendChild(img);
    const cap = document.createElement('span');
    cap.className = 'cap skip';
    cap.textContent = `${name} · p.${num}`;
    page.append(frame, cap);
    state.pageTexts[newEid(page)] = items;
    doc.appendChild(page);
    if (!quiet) busy(`${name} 읽는 중… ${num}/${total}`);
  });
  afterChange();
  if (!quiet) toast(`${name} 넣었어요`);
}

// 첫 화면에만 보이는 연습용 샘플. 내 것을 넣는 순간 사라지고, 저장되지 않는다.
async function loadSample() {
  state.sample = true;
  afterChange();
  try {
    const blob = await (await fetch('sample/sample.pdf')).blob();
    if (!state.sample || doc.children.length) return;
    await addPdf(new File([blob], '샘플.pdf', { type: 'application/pdf' }), true);
  } catch (err) {
    console.warn('샘플을 못 불러옴', err);
  }
}
function leaveSample() {
  if (!state.sample) return;
  clearSel();
  doc.replaceChildren();
  state = freshState();
}

async function addFiles(files) {
  leaveSample();
  for (const f of files) {
    const name = f.name || '';
    try {
      if (/\.pdf$/i.test(name) || f.type === 'application/pdf') await addPdf(f);
      else if (/\.docx$/i.test(name)) { busy(`${name} 읽는 중…`); addHtml(await docxToHtml(await f.arrayBuffer()), name); toast(`${name} 넣었어요`); }
      else if (f.type.startsWith('image/')) await addImageFile(f);
      else if (/\.(md|markdown|txt)$/i.test(name) || f.type.startsWith('text/')) addMarkdown(await f.text(), name);
      else if (/\.pptx?$/i.test(name)) toast('PPT는 PDF로 저장해서 넣어 주세요');
      else if (/\.doc$/i.test(name)) toast('예전 .doc 형식은 못 읽어요. .docx로 저장해 주세요');
      else toast(`${name || '이 파일'}: 넣을 수 없는 형식이에요`);
    } catch (err) {
      console.error(err);
      toast(`${name || '파일'}을(를) 읽지 못했어요`);
    }
  }
}

// ───────────────────────── 짚기 ─────────────────────────
// 탭 = 정해 둔 단위(단어·구·절·문장·문단)로 잡기 → 양 끝 손잡이를 끌어 늘이고 줄이기.
// [−][+] 는 그 단위를 바꾼다(다음 탭에도 그대로 쓰임). 구·절은 문장 안에서 어림으로 끊는다(segment.js chunkWords).
const MODES = ['word', 'phrase', 'clause', 'sent', 'para'];
const MODE_LABEL = { word: '단어 단위', phrase: '구 단위', clause: '절 단위', sent: '문장 단위', para: '문단 단위' };
const MODE_TAP = { word: '단어로', phrase: '구로', clause: '절로', sent: '문장 전체로', para: '문단 전체로' };
let mode = MODES.includes(localStorage.getItem('desk-mode')) ? localStorage.getItem('desk-mode') : 'sent';

const sentOf = (w) => w.closest('.sent');
const hostOf = (w) => w.closest('[data-tb]') || sentOf(w);
const wordsIn = (el) => [...el.querySelectorAll('.w')].filter((w) => w.closest('.sent'));
const allWords = () => wordsIn(doc);
/** x 가 y 와 같거나 앞에 있나(문서 순서) */
const atOrBefore = (x, y) => x === y || !!(x.compareDocumentPosition(y) & Node.DOCUMENT_POSITION_FOLLOWING);
const wordRef = (w) => ({ eid: sentOf(w).dataset.eid, w: Number(w.dataset.w) });
const wordAt = (ref) => byEid(ref.eid)?.querySelector(`.w[data-w="${ref.w}"]`) || null;
function wordsBetween(a, b) {
  if (!a || !b) return [];
  const all = allWords();
  const i = all.indexOf(a), j = all.indexOf(b);
  return i < 0 || j < i ? [] : all.slice(i, j + 1);
}
function rangeFor(word, m) {
  if (m === 'word') return [word, word];
  if (m === 'phrase' || m === 'clause') {
    const ws = wordsIn(sentOf(word));
    const i = ws.indexOf(word);
    const [a, b] = chunkWords(ws.map((w) => w.textContent), m).find(([s, e]) => s <= i && i <= e) || [i, i];
    return [ws[a], ws[b]];
  }
  const ws = wordsIn(m === 'sent' ? sentOf(word) : hostOf(word));
  return [ws[0], ws[ws.length - 1]];
}

/** 잡은 범위를 저장용 꼴로: 한 단어 / 딱 맞는 덩어리(문장·문단·칸·표…) / 그 밖의 구간 */
function textDesc(a, b) {
  if (a === b) return { type: 'word', ...wordRef(a) };
  let best = null;
  for (let el = sentOf(a); el && el !== doc; el = el.parentElement) {
    if (!el.contains(b)) continue;
    const ws = wordsIn(el);
    if (ws[0] !== a || ws[ws.length - 1] !== b) break;
    if (el.dataset.eid && (el.classList.contains('sent') || el.matches('[data-tb]') || LABEL[el.tagName])) best = el;
  }
  if (best) return { type: 'el', eid: best.dataset.eid };
  return { type: 'range', s: wordRef(a), e: wordRef(b) };
}

function stepEls(d) {
  const el = byEid(d.eid);
  if (!el) return [];
  if (d.type === 'word') return [...el.querySelectorAll(`.w[data-w="${d.w}"]`)];
  return [el];
}
/** 저장된 글자 피드백이 덮는 단어들 */
function wordsOf(d) {
  if (d.type === 'word') return stepEls(d);
  if (d.type === 'range') return wordsBetween(wordAt(d.s), wordAt(d.e));
  const el = byEid(d.eid);
  return el ? wordsIn(el) : [];
}

function currentDesc() {
  if (!sel) return null;
  if (sel.kind === 'text') return textDesc(sel.a, sel.b);
  const { eid, cx, cy, w, h, whole } = sel;
  return { type: 'box', eid, cx, cy, w, h, whole };
}

function sameDesc(a, b) {
  if (!a || !b || a.type !== b.type) return false;
  if (a.type === 'range') return a.s.eid === b.s.eid && a.s.w === b.s.w && a.e.eid === b.e.eid && a.e.w === b.e.w;
  if (a.eid !== b.eid) return false;
  if (a.type === 'word') return a.w === b.w;
  if (a.type === 'box') return a.whole === b.whole && (a.whole || (Math.abs(a.cx - b.cx) < 0.01 && Math.abs(a.cy - b.cy) < 0.01 && Math.abs(a.w - b.w) < 0.01 && Math.abs(a.h - b.h) < 0.01));
  return true;
}

const MIN_BOX = 0.02; // PDF 한 줄도 잡히게
function clampBox(b) {
  b.w = clamp(b.w, MIN_BOX, 1);
  b.h = clamp(b.h, MIN_BOX, 1);
  b.cx = clamp(b.cx, b.w / 2, 1 - b.w / 2);
  b.cy = clamp(b.cy, b.h / 2, 1 - b.h / 2);
}
function placeBox(el, b) {
  el.style.left = (b.cx - b.w / 2) * 100 + '%';
  el.style.top = (b.cy - b.h / 2) * 100 + '%';
  el.style.width = b.w * 100 + '%';
  el.style.height = b.h * 100 + '%';
}

function setSel(next) {
  const prevEdit = sel?.editFid;
  sel = next;
  if (sel.kind === 'box' && !sel.whole) clampBox(sel);
  const match = state.feedback.find((f) => sameDesc(f.desc, currentDesc()));
  if (match) { sel.editFid = match.id; sel.editMode = match.edit != null; memo.value = match.edit ?? match.memo; reason.value = match.edit != null ? match.memo : ''; if (sel.editMode) sel.editSeed = match.edit; }
  else if (prevEdit) { memo.value = ''; reason.value = ''; }
  renderSel();
  showBar(true);
}

function clearSel() {
  sel = null;
  memo.value = '';
  reason.value = '';
  $('reason-row').hidden = true;
  selbar.classList.remove('editing');
  memo.placeholder = MEMO_HINT;
  renderSel();
  showBar(false);
}

function renderSel() {
  doc.querySelectorAll('.hl').forEach((e) => e.classList.remove('hl'));
  doc.querySelectorAll('.hl-whole').forEach((e) => e.classList.remove('hl-whole'));
  doc.querySelectorAll('.box.live').forEach((e) => e.remove());
  if (!sel) return placeHandles();
  let label, canMinus, canPlus, first;
  if (sel.kind === 'text') {
    const ws = wordsBetween(sel.a, sel.b);
    if (!ws.length) return clearSel();
    ws.forEach((e) => e.classList.add('hl'));
    first = ws[0];
    const [ma, mb] = rangeFor(sel.anchor, mode);
    label = ma === sel.a && mb === sel.b ? MODE_LABEL[mode] : '직접 고름';
    canMinus = mode !== 'word';
    canPlus = mode !== 'para';
  } else {
    const host = byEid(sel.eid);
    if (!host) return clearSel();
    first = host;
    if (sel.whole) host.classList.add('hl-whole');
    else {
      const b = document.createElement('div');
      b.className = 'box live';
      // 네 변은 막대 손잡이(변 전체가 잡힘), 네 귀퉁이는 가로·세로 함께
      for (const z of ['t', 'b', 'l', 'r']) { const k = document.createElement('i'); k.className = `edge ${z}`; k.dataset.z = z; b.append(k); }
      for (const z of ['tl', 'tr', 'bl', 'br']) { const k = document.createElement('i'); k.className = `corner ${z}`; k.dataset.z = z; b.append(k); }
      placeBox(b, sel);
      host.querySelector('.frame').appendChild(b);
      bindBoxMove(b);
      first = b;
    }
    const isPage = host.classList.contains('page');
    label = sel.whole ? (isPage ? '페이지 전체' : '그림 전체') : '영역';
    canMinus = sel.whole;
    canPlus = !sel.whole;
  }
  $('sel-label').textContent = label;
  $('sel-minus').disabled = !canMinus;
  $('sel-plus').disabled = !canPlus;
  $('sel-del').hidden = !sel.editFid;
  $('sel-save').textContent = sel.editFid ? '고치기' : '추가';
  // 고쳐 쓰기: 글자를 잡았을 때만. 범위가 바뀌면(손으로 고치기 전이라면) 원문을 다시 채운다.
  const ed = $('sel-edit');
  ed.hidden = !(sel.kind === 'text' || boxEditable());
  if (ed.hidden && sel.editMode) { sel.editMode = false; memo.value = reason.value; reason.value = ''; }
  ed.setAttribute('aria-pressed', String(!!sel.editMode));
  selbar.classList.toggle('editing', !!sel.editMode);
  $('reason-row').hidden = !sel.editMode;
  memo.placeholder = sel.editMode ? EDIT_HINT : MEMO_HINT;
  if (sel.editMode && !sel.dragging && memo.value === sel.editSeed && !sel.editFid) {
    sel.editSeed = editSeedText();
    memo.value = sel.editSeed;
  }
  placeHandles();
  if (first && !sel.dragging) keepVisible(first);
}

function keepVisible(el) {
  requestAnimationFrame(() => {
    const r = el.getBoundingClientRect();
    const barTop = selbar.hidden ? innerHeight : selbar.getBoundingClientRect().top;
    const topLimit = $('top').getBoundingClientRect().bottom + 8;
    if (r.bottom > barTop - 12 && r.height < barTop - topLimit) window.scrollBy({ top: r.bottom - barTop + 24, behavior: 'smooth' });
    else if (r.top < topLimit && r.height < barTop - topLimit) window.scrollBy({ top: r.top - topLimit - 12, behavior: 'smooth' });
    requestAnimationFrame(placeHandles);
  });
}

/** [−][+]: 글자는 단위(단어↔구↔절↔문장↔문단)를 바꾸고, 그림은 영역↔전체 */
function stepSel(dir) {
  if (!sel) return;
  if (sel.kind === 'text') {
    mode = MODES[clamp(MODES.indexOf(mode) + dir, 0, MODES.length - 1)];
    localStorage.setItem('desk-mode', mode);
    [sel.a, sel.b] = rangeFor(sel.anchor, mode);
    toast(`이제 탭하면 ${MODE_TAP[mode]} 잡혀요`, null, null, 1600);
  } else if (dir < 0 && sel.whole) {
    sel.whole = false; sel.w = 0.6; sel.h = 0.6;
    clampBox(sel);
  } else if (dir > 0) sel.whole = true;
  renderSel();
}

// 강조 양 끝 손잡이
const handles = ['start', 'end'].map((side) => {
  const h = document.createElement('div');
  h.className = `handle ${side}`;
  h.hidden = true;
  h.setAttribute('aria-hidden', 'true');
  document.body.append(h);
  bindHandle(h, side);
  return h;
});
function placeHandles() {
  const on = sel?.kind === 'text' && !selbar.hidden;
  handles.forEach((h) => { h.hidden = !on; });
  if (!on) return;
  const ra = sel.a.getClientRects()[0];
  const rbs = sel.b.getClientRects();
  const rb = rbs[rbs.length - 1];
  if (!ra || !rb) return;
  const put = (h, x, r) => { h.style.left = x + scrollX + 'px'; h.style.top = r.top + scrollY + 'px'; h.style.height = r.height + 'px'; };
  put(handles[0], ra.left, ra);
  put(handles[1], rb.right, rb);
}
window.addEventListener('resize', () => requestAnimationFrame(placeHandles));

// 조절하는 동안 손가락 위에 띄우는 미리보기: 지금 잡힌 단위와 글자
const preview = document.createElement('div');
preview.id = 'preview';
preview.hidden = true;
preview.setAttribute('aria-live', 'polite');
document.body.append(preview);
/** 미리보기 내용만 새로 쓴다(바뀔 때만) */
let previewSize = { w: 0, h: 0 };
function setPreviewContent() {
  if (!sel) return;
  let kind, text;
  if (sel.kind === 'text') {
    const d = describe(textDesc(sel.a, sel.b));
    const n = wordsBetween(sel.a, sel.b).length;
    kind = `${d.kind} · ${n}단어`;
    text = clipMid(d.quote, 70);
  } else {
    const host = byEid(sel.eid);
    const inside = host ? regionText(host, sel) : '';
    kind = `영역 · 가로 ${pct(sel.w)}% × 세로 ${pct(sel.h)}%`;
    text = inside ? clipMid(inside, 70) : '';
  }
  preview.innerHTML = '';
  const b = document.createElement('b');
  b.textContent = kind;
  preview.append(b);
  if (text) { const t = document.createElement('span'); t.textContent = text; preview.append(t); }
  preview.hidden = false;
  document.body.classList.add('resizing');
  previewSize = { w: preview.offsetWidth, h: preview.offsetHeight };
}
/** 미리보기 자리만 옮긴다(매 프레임, 가벼움) */
function placePreview(x, y) {
  const { w, h } = previewSize;
  const top = $('top').getBoundingClientRect().bottom + 6;
  let py = y - 56 - h; // 손가락에 가리지 않게 위로
  if (py < top) py = y + 56; // 위가 모자라면 아래로
  preview.style.left = clamp(x - w / 2, 8, innerWidth - w - 8) + 'px';
  preview.style.top = py + 'px';
}
function showPreview(x, y) {
  if (!sel) return hidePreview();
  setPreviewContent();
  placePreview(x, y);
}
function hidePreview() {
  preview.hidden = true;
  document.body.classList.remove('resizing');
}

// 손잡이 끌기: 손잡이는 손가락을 그대로 따라가고(가로는 연속, 세로는 줄에 붙음),
// 경계 단어는 손잡이까지만 칠해진다. 손을 떼면 그 단어의 절반을 넘었는지로 넣고 뺀다.
// 무거운 일(단어 목록·위치)은 잡을 때 한 번만, 그리기는 화면 프레임마다 한 번만, 바뀐 단어만 고친다.
const LIVE = '#ffd23f';
function bindHandle(h, side) {
  h.addEventListener('pointerdown', (e) => {
    if (sel?.kind !== 'text') return;
    e.preventDefault();
    e.stopPropagation();
    try { h.setPointerCapture(e.pointerId); } catch { /* 가짜 포인터 */ }
    h.classList.add('active');
    h.classList.remove('settle');
    sel.dragging = true;

    const words = allWords();
    const index = new Map(words.map((w, i) => [w, i]));
    // 줄을 넘어가며 쪼개진 단어는 줄마다 조각으로 나누고, 조각마다 단어 전체에서 차지하는 몫(f0~f1)을 적어 둔다.
    // (배경 그라데이션도 줄 조각을 이어 붙인 길이 기준이라 몫이 그대로 맞는다)
    const boxes = words.flatMap((w, i) => {
      const rs = [...w.getClientRects()].filter((q) => q.width > 0);
      const total = rs.reduce((s, q) => s + q.width, 0) || 1;
      let acc = 0;
      return rs.map((q) => {
        const f0 = acc / total;
        acc += q.width;
        return { w, i, f0, f1: acc / total, l: q.left + scrollX, r: q.right + scrollX, t: q.top + scrollY, b: q.bottom + scrollY };
      });
    });
    const ia = index.get(sel.a), ib = index.get(sel.b);
    if (ia == null || ib == null || !boxes.length) return;
    const fixed = side === 'start' ? ib : ia; // 움직이지 않는 쪽 끝
    const pieces = (i) => boxes.filter((o) => o.i === i);
    const ref = side === 'start' ? pieces(ia)[0] : pieces(ib).at(-1);
    const off = { x: e.clientX + scrollX - (side === 'start' ? ref.l : ref.r), y: e.clientY + scrollY - (ref.t + ref.b) / 2 };

    let full = [ia, ib]; // 지금 통째로 칠해진 범위
    let partial = null; // 반쯤 칠해진 경계 단어
    let inc = side === 'start' ? ia : ib; // 손을 떼면 들어갈 끝 단어
    const setFull = (lo, hi) => {
      const [olo, ohi] = full;
      for (let i = Math.min(lo, olo); i <= Math.max(hi, ohi); i++) {
        const was = i >= olo && i <= ohi, now = i >= lo && i <= hi;
        if (was !== now) words[i].classList.toggle('hl', now);
      }
      full = [lo, hi];
    };
    const setPartial = (w, from, to) => {
      if (partial && partial !== w) partial.style.background = '';
      partial = w;
      if (w) w.style.background = `linear-gradient(90deg, transparent ${from}%, ${LIVE} ${from}%, ${LIVE} ${to}%, transparent ${to}%)`;
    };

    let last = { x: e.clientX, y: e.clientY };
    const down = { x: e.clientX, y: e.clientY, t: performance.now() };
    let dirty = true, raf = 0;
    setPreviewContent();
    placePreview(last.x, last.y);

    const frame = () => {
      raf = requestAnimationFrame(frame);
      const topLimit = $('top').getBoundingClientRect().bottom + 28;
      const barTop = selbar.getBoundingClientRect().top - 28;
      const dy = last.y < topLimit ? -9 : last.y > barTop ? 9 : 0;
      if (dy) { window.scrollBy(0, dy); dirty = true; }
      if (!dirty || !sel) return;
      dirty = false;

      const px = last.x - off.x + scrollX, py = last.y - off.y + scrollY;
      let best = null, bd = Infinity;
      for (const o of boxes) {
        const vy = py < o.t ? o.t - py : py > o.b ? py - o.b : 0;
        const vx = px < o.l ? o.l - px : px > o.r ? px - o.r : 0;
        const d = vy * 4 + vx; // 줄(세로)을 먼저 맞춘다
        if (d < bd) { bd = d; best = o; }
      }
      if (!best) return;
      let i = best.i;
      const local = clamp((px - best.l) / Math.max(1, best.r - best.l), 0, 1);
      let f = best.f0 + local * (best.f1 - best.f0); // 단어 전체에서의 몫
      // 반대쪽 끝을 넘어가지 않게: 적어도 그 단어 하나는 남긴다
      if (side === 'end' && i <= fixed) { if (i < fixed) f = 0; i = fixed; f = Math.max(f, 0.3); }
      if (side === 'start' && i >= fixed) { if (i > fixed) f = 1; i = fixed; f = Math.min(f, 0.7); }
      // f 가 들어 있는 줄 조각을 찾아 손잡이를 거기에 둔다(가로는 손가락 그대로, 세로는 그 줄에)
      const ps = pieces(i);
      const o = ps.find((q) => f <= q.f1 + 1e-6) || ps.at(-1);
      const lf = clamp((f - o.f0) / Math.max(1e-6, o.f1 - o.f0), 0, 1);
      h.style.left = o.l + lf * (o.r - o.l) + 'px';
      h.style.top = o.t + 'px';
      h.style.height = o.b - o.t + 'px';

      // 칠하기: 경계 단어 앞(뒤)까지 통째로 + 경계 단어는 손잡이까지
      if (side === 'end') { setFull(fixed, i - 1); setPartial(words[i], 0, f * 100); }
      else { setFull(i + 1, fixed); setPartial(words[i], f * 100, 100); }

      // 손을 떼면 들어갈 범위(단어 절반 기준)
      const next = side === 'end' ? (f >= 0.5 || i === fixed ? i : i - 1) : (f <= 0.5 || i === fixed ? i : i + 1);
      if (next !== inc) {
        inc = next;
        if (side === 'end') sel.b = words[inc]; else sel.a = words[inc];
        navigator.vibrate?.(4);
        const [ma, mb] = rangeFor(sel.anchor, mode);
        $('sel-label').textContent = ma === sel.a && mb === sel.b ? MODE_LABEL[mode] : '직접 고름';
        setPreviewContent();
      }
      placePreview(last.x, last.y);
    };
    raf = requestAnimationFrame(frame);

    const move = (ev) => { last = { x: ev.clientX, y: ev.clientY }; dirty = true; };
    const up = () => {
      cancelAnimationFrame(raf);
      setPartial(null);
      hidePreview();
      h.classList.remove('active');
      h.classList.add('settle'); // 단어 끝으로 살짝 미끄러져 붙는다
      setTimeout(() => h.classList.remove('settle'), 160);
      h.removeEventListener('pointermove', move);
      h.removeEventListener('pointerup', up);
      h.removeEventListener('pointercancel', up);
      if (sel) { sel.dragging = false; renderSel(); }
      if (Math.hypot(last.x - down.x, last.y - down.y) < 8 && performance.now() - down.t < 500) {
        handles.forEach((x) => { x.style.pointerEvents = 'none'; });
        const under = document.elementFromPoint(last.x, last.y);
        handles.forEach((x) => { x.style.pointerEvents = ''; });
        if (under && doc.contains(under)) handleTap(under, last.x, last.y);
      }
    };
    h.addEventListener('pointermove', move);
    h.addEventListener('pointerup', up);
    h.addEventListener('pointercancel', up);
  });
}

/** 그림 영역: 몸통을 끌면 옮기고, 네 귀퉁이를 끌면 크기를 바꾼다 */
// 영역 끌기: 변·귀퉁이는 손가락을 그대로 따라가고(잡은 자리와 변 사이 거리 유지), 안쪽은 통째로 옮긴다.
// 화면 끝에 닿으면 저절로 넘겨서 긴 PDF 쪽도 한 번에 늘인다. 그리기는 프레임마다 한 번.
function bindBoxMove(b) {
  b.addEventListener('pointerdown', (e) => {
    if (e.button > 0 || !sel || sel.kind !== 'box') return;
    e.stopPropagation();
    e.preventDefault();
    try { b.setPointerCapture(e.pointerId); } catch { /* 가짜 포인터 */ }
    const frame = b.parentElement;
    const z = e.target.closest('[data-z]')?.dataset.z || 'move';
    const has = (c) => z !== 'move' && z.includes(c);
    const s = { x0: sel.cx - sel.w / 2, x1: sel.cx + sel.w / 2, y0: sel.cy - sel.h / 2, y1: sel.cy + sel.h / 2 };
    const r0 = frame.getBoundingClientRect();
    const fx = (e.clientX - r0.left) / r0.width, fy = (e.clientY - r0.top) / r0.height;
    const off = { l: fx - s.x0, r: fx - s.x1, t: fy - s.y0, b: fy - s.y1 };
    const t0 = performance.now(), sx = e.clientX, sy = e.clientY;
    let px = sx, py = sy, raf = 0, moved = false;
    b.classList.add('adjusting');
    const draw = () => {
      raf = 0;
      const top = $('top').getBoundingClientRect().bottom;
      const bottom = selbar.hidden ? innerHeight : selbar.getBoundingClientRect().top;
      let dy = 0;
      if (moved && py < top + 36) dy = -Math.ceil((top + 36 - py) / 3);
      else if (moved && py > bottom - 36) dy = Math.ceil((py - bottom + 36) / 3);
      if (dy) window.scrollBy(0, dy);
      const r = frame.getBoundingClientRect();
      const x = (px - r.left) / r.width, y = (py - r.top) / r.height;
      const mw = 24 / r.width, mh = 16 / r.height;
      let { x0, x1, y0, y1 } = s;
      if (z === 'move') {
        const w = x1 - x0, h = y1 - y0;
        x0 = clamp(x - off.l, 0, 1 - w); x1 = x0 + w;
        y0 = clamp(y - off.t, 0, 1 - h); y1 = y0 + h;
      } else {
        if (has('l')) x0 = clamp(x - off.l, 0, x1 - mw);
        if (has('r')) x1 = clamp(x - off.r, x0 + mw, 1);
        if (has('t')) y0 = clamp(y - off.t, 0, y1 - mh);
        if (has('b')) y1 = clamp(y - off.b, y0 + mh, 1);
      }
      sel.cx = (x0 + x1) / 2; sel.w = x1 - x0;
      sel.cy = (y0 + y1) / 2; sel.h = y1 - y0;
      placeBox(b, sel);
      showPreview(px, py);
      if (dy) raf = requestAnimationFrame(draw); // 끝에 대고 있으면 계속 넘긴다
    };
    const move = (ev) => {
      px = ev.clientX; py = ev.clientY;
      if (!moved && Math.hypot(px - sx, py - sy) > 6) moved = true;
      if (moved && !raf) raf = requestAnimationFrame(draw);
    };
    const up = () => {
      cancelAnimationFrame(raf); raf = 0;
      b.classList.remove('adjusting');
      hidePreview();
      b.removeEventListener('pointermove', move);
      b.removeEventListener('pointerup', up);
      b.removeEventListener('pointercancel', up);
      if (!moved && performance.now() - t0 < 500) return releaseSel(); // 잡은 영역을 다시 탭하면 놓기
      boxChanged();
    };
    b.addEventListener('pointermove', move);
    b.addEventListener('pointerup', up);
    b.addEventListener('pointercancel', up);
  });
}
/** 영역을 옮기거나 늘인 뒤: 고쳐 쓰기 칸이 손대기 전이면 새 영역 글자로 다시 채운다 */
function boxChanged() {
  if (!sel || sel.kind !== 'box') return;
  const can = boxEditable();
  $('sel-edit').hidden = !can;
  if (!can && sel.editMode) { sel.editMode = false; memo.value = reason.value; reason.value = ''; renderSel(); return; }
  if (sel.editMode && !sel.editFid && memo.value === sel.editSeed) { sel.editSeed = editSeedText(); memo.value = sel.editSeed; }
}

function handleTap(target, x, y) {
  const badge = target.closest('.badge, .ins');
  if (badge) return openFeedback(badge.dataset.fid);
  const savedBox = target.closest('.box.saved');
  if (savedBox) return openFeedback(savedBox.dataset.fid);
  const host = target.closest('.img-item, .imgwrap, .page');
  if (host) {
    if (sel?.kind === 'box' && sel.whole && sel.eid === host.dataset.eid) return releaseSel();
    const r = host.querySelector('.frame').getBoundingClientRect();
    const cx = clamp((x - r.left) / r.width, 0, 1), cy = clamp((y - r.top) / r.height, 0, 1);
    if (host.classList.contains('page')) {
      const it = itemAt(host.dataset.eid, cx, cy);
      if (it) {
        const [a, c, d, e] = it.b, px = 6 / r.width, py = 4 / r.height;
        setSel({ kind: 'box', eid: host.dataset.eid, cx: (a + d) / 2, cy: (c + e) / 2, w: d - a + 2 * px, h: e - c + 2 * py, whole: false });
      } else setSel({ kind: 'box', eid: host.dataset.eid, cx, cy, w: 0.5, h: (0.2 * r.width) / r.height, whole: false });
    }
    else setSel({ kind: 'box', eid: host.dataset.eid, cx, cy, w: 0.6, h: 0.6, whole: true });
    return;
  }
  let word = target.closest('.w');
  if (!word || !word.closest('.sent')) word = wordNear(x, y); // 띄어쓰기·줄 사이를 눌러도 가장 가까운 단어로
  if (word) {
    // 잡혀 있는 곳을 다시 누르면 놓는다
    if (sel?.kind === 'text' && atOrBefore(sel.a, word) && atOrBefore(word, sel.b)) return releaseSel();
    const [a, b] = rangeFor(word, mode);
    return setSel({ kind: 'text', a, b, anchor: word });
  }
  if (sel && !memo.value.trim()) clearSel();
}

/** 누른 곳 가까이(가로 30px, 세로 14px 안)의 단어. 없으면 null */
function wordNear(x, y) {
  let best = null, bd = Infinity;
  for (const w of allWords()) {
    for (const q of w.getClientRects()) {
      const dy = y < q.top ? q.top - y : y > q.bottom ? y - q.bottom : 0;
      const dx = x < q.left ? q.left - x : x > q.right ? x - q.right : 0;
      if (dy > 14 || dx > 30) continue;
      const d = dy * 3 + dx;
      if (d < bd) { bd = d; best = w; }
    }
  }
  return best;
}

/** 적던 글이 있으면 지키고, 없으면 놓는다 */
function releaseSel() {
  const saved = sel?.editFid && state.feedback.find((f) => f.id === sel.editFid);
  const base = sel?.editMode ? sel.editSeed : saved ? saved.memo : '';
  const dirtyReason = sel?.editMode && reason.value.trim() !== (saved?.memo || '').trim();
  if ((memo.value.trim() && memo.value !== base) || dirtyReason) return toast('적던 내용이 있어요. 추가하거나 ✕로 닫아 주세요');
  clearSel();
}

function openFeedback(fid) {
  const f = state.feedback.find((x) => x.id === fid);
  if (!f) return;
  const d = f.desc;
  let next;
  if (d.type === 'box') next = { kind: 'box', ...d };
  else {
    const ws = wordsOf(d);
    if (!ws.length) return;
    next = { kind: 'text', a: ws[0], b: ws[ws.length - 1], anchor: ws[0] };
  }
  next.editFid = f.id;
  next.editMode = f.edit != null;
  if (next.editMode) next.editSeed = f.edit;
  sel = next;
  memo.value = f.edit ?? f.memo;
  reason.value = f.edit != null ? f.memo : '';
  renderSel();
  showBar(true);
}

const MEMO_HINT = '피드백 (음성 입력도 돼요)';
const EDIT_HINT = '이렇게 고쳐 쓰기 (비우면 지우기)';
/** [고쳐 쓰기] 켜고 끄기: 켜면 잡은 원문을 윗칸에 채우고, 적던 주석은 아랫칸으로 옮긴다.
 *  끄면 주석을 윗칸으로 되돌린다. 주석은 어느 쪽으로 바꿔도 남는다. */
function toggleEdit() {
  if (!sel || !(sel.kind === 'text' || boxEditable())) return;
  sel.editMode = !sel.editMode;
  if (sel.editMode) {
    reason.value = memo.value.trim() ? memo.value : '';
    sel.editSeed = editSeedText();
    memo.value = sel.editSeed;
  } else {
    memo.value = reason.value;
    reason.value = '';
    sel.editSeed = '';
  }
  renderSel();
  memo.focus();
  if (sel.editMode) memo.setSelectionRange(memo.value.length, memo.value.length);
}
/** 고친 뒤 문장: 그 문장 안의 고쳐 쓰기를 모두 적용한 글(한 문장 안일 때만) */
function afterText(f) {
  if (f.desc.type === 'box') return '';
  const ws0 = wordsOf(f.desc);
  const s = ws0.length && sentOf(ws0[0]);
  if (!s || s !== sentOf(ws0[ws0.length - 1])) return '';
  const at = new Map(); // 단어 → 어느 고쳐 쓰기의 몇 번째인지
  for (const g of state.feedback) {
    if (g.edit == null || g.desc.type === 'box') continue;
    const e = wordsOf(g.desc);
    if (!e.length || sentOf(e[0]) !== s || sentOf(e[e.length - 1]) !== s) continue;
    e.forEach((w, k) => at.set(w, { g, first: k === 0 }));
  }
  const ws = wordsIn(s);
  const part = (r) => { const c = document.createElement('div'); c.append(r.cloneContents()); c.querySelectorAll(SKIP).forEach((x) => x.remove()); return c.textContent; };
  const r1 = document.createRange(); r1.setStart(s, 0); r1.setEndBefore(ws[0]);
  const r2 = document.createRange(); r2.setStartAfter(ws[ws.length - 1]); r2.setEnd(s, s.childNodes.length);
  let out = part(r1);
  ws.forEach((w, i) => {
    const m = at.get(w), pm = i && at.get(ws[i - 1]);
    if (i && !(m && pm && m.g === pm.g)) out += gapText(ws[i - 1], w);
    if (!m) out += w.textContent;
    else if (m.first) out += m.g.edit;
  });
  return clip(out + part(r2), 200);
}

function saveSel() {
  if (!sel) return;
  const d = currentDesc();
  let edit = sel.editMode ? memo.value.trim() : null;
  const note = (edit != null ? reason.value : memo.value).trim();
  const orig = d.type === 'box' ? regionFull(byEid(d.eid), d) : spanText(wordsOf(d));
  if (edit != null && edit === norm(orig)) {
    if (!note) return toast('바뀐 글자가 없어요');
    edit = null; // 고친 글자 없이 주석만 → 주석 항목
  }
  checkpoint();
  let f = sel.editFid && state.feedback.find((x) => x.id === sel.editFid);
  if (!f) { f = { id: 'f' + ++state.fseq }; state.feedback.push(f); }
  f.desc = d;
  f.memo = note;
  if (edit != null) f.edit = edit;
  else delete f.edit;
  f.info = describe(d);
  clearSel();
  afterChange();
}

function deleteSel() {
  if (!sel?.editFid) return;
  checkpoint();
  state.feedback = state.feedback.filter((f) => f.id !== sel.editFid);
  clearSel();
  afterChange();
}

// ───────────────────────── 표시(번호·밑줄·상자) ─────────────────────────
function anchorOf(f) {
  const d = f.desc;
  if (d.type === 'word' || d.type === 'range') return wordsOf(d)[0];
  return byEid(d.eid);
}
function badgeEl(f) {
  const b = document.createElement('span');
  b.className = 'badge skip';
  b.dataset.fid = f.id;
  b.textContent = String(f.n);
  return b;
}
function badgeHost(el) {
  if (el.matches('[data-tb], .sent')) return el;
  const tbs = el.querySelectorAll('[data-tb]');
  return tbs[tbs.length - 1] || el;
}
function docOrder(a, b) {
  const ea = anchorOf(a), eb = anchorOf(b);
  if (!ea || !eb) return 0;
  if (ea === eb) return (a.desc.cy ?? 0) - (b.desc.cy ?? 0);
  return ea.compareDocumentPosition(eb) & Node.DOCUMENT_POSITION_FOLLOWING ? -1 : 1;
}

function renderMarks() {
  doc.querySelectorAll('.badge, .box.saved, .ins').forEach((e) => e.remove());
  doc.querySelectorAll('.fb').forEach((e) => e.classList.remove('fb'));
  doc.querySelectorAll('.del').forEach((e) => e.classList.remove('del'));
  doc.querySelectorAll('.fb-whole').forEach((e) => e.classList.remove('fb-whole'));
  for (const f of state.feedback) if (f.reason) { f.memo = f.memo || f.reason; delete f.reason; }
  state.feedback = state.feedback.filter((f) => anchorOf(f));
  state.feedback.sort(docOrder);
  state.feedback.forEach((f, i) => { f.n = i + 1; });
  for (const f of state.feedback) {
    const d = f.desc;
    if (f.edit != null && d.type !== 'box') {
      // 고쳐 쓰기: 원래 글에 취소선, 바로 뒤에 새 글
      const els = wordsOf(d);
      els.forEach((e) => e.classList.add('del'));
      let after = els[els.length - 1];
      if (f.edit) {
        const ins = document.createElement('span');
        ins.className = 'ins skip';
        ins.dataset.fid = f.id;
        ins.textContent = f.edit;
        after.after(ins);
        after = ins;
      }
      after.after(badgeEl(f));
      continue;
    }
    if (d.type === 'word' || d.type === 'range') {
      const els = wordsOf(d);
      els.forEach((e) => e.classList.add('fb'));
      els[els.length - 1].after(badgeEl(f));
    } else if (d.type === 'el') {
      const el = byEid(d.eid);
      el.classList.add('fb');
      badgeHost(el).append(badgeEl(f));
    } else {
      const host = byEid(d.eid);
      const frame = host.querySelector('.frame');
      if (d.whole) {
        host.classList.add('fb-whole');
        const b = badgeEl(f);
        b.classList.add('whole-badge');
        frame.append(b);
      } else {
        const bx = document.createElement('div');
        bx.className = 'box saved';
        bx.dataset.fid = f.id;
        placeBox(bx, d);
        if (f.edit != null) {
          bx.classList.add('edit', f.edit ? 'repl' : 'gone');
          if (f.edit) { const ins = document.createElement('span'); ins.className = 'box-ins'; ins.textContent = f.edit; bx.append(ins); }
        }
        bx.append(badgeEl(f));
        frame.append(bx);
      }
    }
  }
}

// ───────────────────────── 묶음(내보내기) ─────────────────────────
function topBlock(el) {
  while (el && el.parentElement && el.parentElement !== doc) el = el.parentElement;
  return el && el.parentElement === doc ? el : null;
}
function hostName(host) {
  if (host.classList.contains('page')) return `${host.dataset.pdf} p.${host.dataset.page}`;
  return `그림 ${host.dataset.fig} (${host.dataset.name})`;
}
function whereOf(el) {
  const top = topBlock(el);
  if (!top) return '';
  const parts = [];
  const sources = new Set([...doc.children].map((c) => c.dataset.src).filter(Boolean));
  if (sources.size > 1 && top.dataset.src && !top.classList.contains('page') && !top.classList.contains('img-item')) parts.push(top.dataset.src);
  let h = /^H[1-6]$/.test(top.tagName) && !top.contains(el) ? top : null;
  for (let p = top.previousElementSibling; p && !h; p = p.previousElementSibling) {
    if (/^H[1-6]$/.test(p.tagName)) h = p;
    if (p.dataset.src !== top.dataset.src) break;
  }
  if (h && !h.contains(el)) parts.push(`"${clip(textOf(h), 30)}" 아래`);
  return parts.join(' · ');
}
const readOrder = (p, q) => (Math.abs(p.b[1] - q.b[1]) > 0.008 ? p.b[1] - q.b[1] : p.b[0] - q.b[0]);
const inBox = ({ b: [a, c, d, e] }, b) => {
  const mx = (a + d) / 2, my = (c + e) / 2;
  return mx >= b.cx - b.w / 2 && mx <= b.cx + b.w / 2 && my >= b.cy - b.h / 2 && my <= b.cy + b.h / 2;
};
/** PDF 쪽에서 영역 안 글자 조각들(읽는 차례) */
function regionItems(eid, b) {
  return (state.pageTexts[eid] || []).filter((it) => inBox(it, b)).sort(readOrder);
}
/** 조각을 원래 간격대로 잇는다(붙어 있으면 붙이고, 줄이 바뀌거나 떨어져 있으면 한 칸) */
function joinItems(items) {
  let out = '';
  items.forEach((it, i) => {
    const p = items[i - 1];
    if (p) out += Math.abs(it.b[1] - p.b[1]) > 0.008 || it.b[0] - p.b[2] > 0.003 ? ' ' : '';
    out += it.s;
  });
  return norm(out);
}
function regionFull(host, b) { return host ? joinItems(regionItems(host.dataset.eid, b)) : ''; }
function regionText(host, b) { return clip(regionFull(host, b), 120); }
/** 탭한 자리의 PDF 글자 조각(조금 비켜 눌러도) */
function itemAt(eid, x, y) {
  let best = null, bd = Infinity;
  for (const it of state.pageTexts[eid] || []) {
    const [a, c, d, e] = it.b;
    const dx = x < a ? a - x : x > d ? x - d : 0, dy = y < c ? c - y : y > e ? y - e : 0;
    const dd = dy * 3 + dx;
    if (dx < 0.02 && dy < 0.012 && dd < bd) { best = it; bd = dd; }
  }
  return best;
}
/** 이 영역은 고쳐 쓸 수 있나: PDF 쪽의 일부 영역이고 안에 글자가 있을 때 */
function boxEditable() {
  if (sel?.kind !== 'box' || sel.whole || !state.pageTexts[sel.eid]) return false;
  return regionItems(sel.eid, sel).length > 0;
}
function editSeedText() {
  if (sel.kind === 'text') return spanText(wordsBetween(sel.a, sel.b));
  return regionFull(byEid(sel.eid), sel);
}

/** 단어들을 원래 띄어쓰기·문장부호 그대로 이어 붙인 글 */
function spanText(ws) {
  let q = '';
  ws.forEach((w, i) => { if (i) q += sentOf(ws[i - 1]) === sentOf(w) ? gapText(ws[i - 1], w) : ' '; q += w.textContent; });
  return q;
}

/** 같은 문장 안 두 단어 사이 글자(번호 표시는 뺌) */
function gapText(a, b) {
  const r = document.createRange();
  r.setStartAfter(a);
  r.setEndBefore(b);
  const c = document.createElement('div');
  c.append(r.cloneContents());
  c.querySelectorAll(SKIP).forEach((e) => e.remove());
  return c.textContent.replace(/\s+/g, ' ');
}

function describe(d) {
  if (d.type === 'box') {
    const host = byEid(d.eid);
    const name = hostName(host);
    if (d.whole) return { kind: `${name} 전체`, where: '' };
    const inside = clipMid(regionFull(host, d), 240);
    const pos = `가로 ${pct(d.cx - d.w / 2)}~${pct(d.cx + d.w / 2)}%, 세로 ${pct(d.cy - d.h / 2)}~${pct(d.cy + d.h / 2)}% (왼쪽 위가 0)`;
    return { kind: `${name}의 일부 영역`, where: '', quoteLabel: '영역 안 글자', quote: inside, ctx: `영역 위치: ${pos}` };
  }
  if (d.type === 'range') {
    const ws = wordsOf(d);
    const q = spanText(ws);
    const s1 = sentOf(ws[0]), one = s1 === sentOf(ws[ws.length - 1]);
    return { kind: one ? '문장 일부' : '여러 문장에 걸친 부분', where: whereOf(s1), quote: clipMid(q, 240), ctx: one ? `들어 있는 문장: "${clip(textOf(s1), 140)}"` : '' };
  }
  const el = byEid(d.eid);
  const where = whereOf(el);
  if (d.type === 'word') {
    const q = stepEls(d).map((e) => e.textContent).join('');
    return { kind: '단어', where, quote: q, ctx: `들어 있는 문장: "${clip(textOf(el), 140)}"` };
  }
  if (el.classList.contains('sent')) {
    // 앞뒤 문장은 같은 문단(덩어리) 안에서만 가져온다. 위치는 where(제목) 가 맡는다.
    const all = [...(el.closest('[data-tb]') || doc).querySelectorAll('.sent')];
    const i = all.indexOf(el);
    const ctx = [all[i - 1] && `앞: "${tail(textOf(all[i - 1]), 36)}"`, all[i + 1] && `뒤: "${clip(textOf(all[i + 1]), 36)}"`].filter(Boolean).join(' / ');
    return { kind: '문장', where, quote: norm(textOf(el)), ctx };
  }
  return { kind: labelOf(el), where, quote: clipMid(textOf(el), 240) };
}

function describeMoved(el) {
  if (el.classList.contains('sent')) return `문장 "${clip(textOf(el), 36)}"`;
  if (el.matches('.img-item, .imgwrap, .page')) return hostName(el);
  return `${labelOf(el)} "${clip(textOf(el), 24)}"`;
}

// 받는 AI에게 지침이 없어도 알아듣게, 묶음 첫머리에 읽는 법을 붙인다(묶음에 든 종류만).
function readingGuide() {
  const fb = state.feedback;
  const L = [
    '[읽는 법]',
    '- 네가 앞서 낸 결과물에서 내가 고칠 곳을 짚어 적은 수정 요청이다.',
    '- 항목마다 따옴표 안 원문과 그 아래 문맥(들어 있는 문장·앞뒤 문장)으로 자리를 찾는다. 짚지 않은 곳은 한 글자도 바꾸지 않는다.',
  ];
  if (fb.some((f) => f.edit == null)) L.push('- → 뒤가 그 부분에 대한 요청이다. 짚은 범위 안에서만 고친다.');
  if (fb.some((f) => f.edit != null)) L.push('- "바꾸기"는 화살표 오른쪽 글자 그대로 바꾸고, "지우기"는 그 부분을 지운다. "고친 뒤"는 바꾼 결과 문장이다.');
  if (fb.some((f) => f.edit != null && f.memo)) L.push('- 바꾸기·지우기 아래의 → 뒤는 그렇게 고치는 이유나 덧붙인 말이다. 같은 지적이 다시 나오지 않게 할 규칙의 근거로 쓴다.');
  if (fb.some((f) => f.desc.type === 'box')) L.push('- 그림·PDF 영역은 함께 붙인 그림에 같은 번호의 상자로 표시했다(파랑 = 주석, 빨강 = 바꾸기·지우기). 그림이 없으면 위치(%)와 영역 안 글자로 찾는다. 직접 고칠 수 없으면 어디를 무엇으로 바꿀지 적는다.');
  if (state.ops.length) L.push('- [순서 변경]은 내용을 고친 뒤 위에서부터 차례로 적용한다.');
  L.push(
    '- 자리를 못 찾으면 추측하지 말고 그 번호를 알려 준다.',
    '- 답은 ① 고친 전체 결과물 ② 항목마다 바꾼 내용 한 줄 ③ 같은 지적이 다시 나오지 않게 앞으로 지킬 규칙(이번 한 번뿐인 지적은 빼고) 순서로 쓴다.',
    '',
  );
  return L;
}

function buildBundle() {
  const L = ['아래 항목만 고치고, 나머지는 건드리지 마세요.', '', ...readingGuide()];
  if (state.feedback.length) {
    L.push('[피드백]');
    for (const f of state.feedback) {
      const i = f.info;
      const head = f.edit == null ? i.kind : `${f.edit ? '바꾸기' : '지우기'} · ${i.kind}`;
      L.push(`${f.n}) ${head}${i.where ? ' · ' + i.where : ''}`);
      if (f.edit != null) {
        L.push(`   "${i.quote}"${f.edit ? ` → "${f.edit}"` : ''}`);
        if (i.ctx) L.push(`   ${i.ctx}`);
        const after = afterText(f);
        if (after) L.push(`   고친 뒤: "${after}"`);
        if (f.memo) L.push(`   → ${f.memo}`);
      } else {
        if (i.quote) L.push(`   ${i.quoteLabel ? i.quoteLabel + ': ' : ''}"${i.quote}"`);
        if (i.ctx) L.push(`   ${i.ctx}`);
        L.push(`   → ${f.memo || '이 부분을 다시 검토해 주세요.'}`);
      }
      L.push('');
    }
  }
  if (state.ops.length) {
    L.push('[순서 변경] 위에서부터 차례로 적용');
    state.ops.forEach((o, k) => L.push(`${k + 1}) ${o.what} → ${o.where}${o.where.endsWith('앞') ? '으로' : '로'} 옮기기`));
  }
  return L.join('\n').trim();
}

async function copyText(text) {
  if (window.desk?.writeClipboardText) return !!(await window.desk.writeClipboardText(text));
  try { await navigator.clipboard.writeText(text); return true; } catch { /* 아래로 */ }
  const ta = document.createElement('textarea');
  ta.value = text;
  ta.style.cssText = 'position:fixed;top:0;left:0;opacity:0';
  document.body.appendChild(ta);
  ta.select();
  let ok = false;
  try { ok = document.execCommand('copy'); } catch { ok = false; }
  ta.remove();
  return ok;
}

/** 수정본: 고쳐 쓰기(바꾸기·지우기)와 옮기기를 적용한 본문만, 주석·번호 없이 평문으로.
 *  AI에게 줄 요청이 아니라 쓰고 있는 보고서·명세서에 그대로 넣을 글이다. */
function cleanText() {
  const box = document.createElement('div');
  box.className = 'doc';
  box.style.cssText = 'position:fixed;left:-10000px;top:0;width:700px;white-space:normal';
  box.append(...[...doc.children].map((c) => c.cloneNode(true)));
  box.querySelectorAll('.page').forEach((pg) => {
    const out = document.createElement('div');
    for (const t of pageParas(pg.dataset.eid)) { const p = document.createElement('p'); p.textContent = t; out.append(p); }
    pg.replaceWith(out);
  });
  box.querySelectorAll('.w.del').forEach((w) => w.remove());
  box.querySelectorAll('.ins').forEach((x) => x.replaceWith(document.createTextNode(x.textContent)));
  box.querySelectorAll(SKIP).forEach((x) => x.remove());
  box.querySelectorAll('ol').forEach((ol) => {
    let k = Number(ol.getAttribute('start') || 1);
    for (const li of ol.children) if (li.tagName === 'LI') li.prepend(`${k++}. `);
  });
  box.querySelectorAll('ul > li').forEach((li) => li.prepend('• '));
  document.body.append(box);
  const t = box.innerText;
  box.remove();
  return t
    .replace(/[ \t\u00a0]{2,}/g, ' ')          // 지운 자리에 남은 겹친 칸
    .replace(/ +([,.;:!?)\]」』])/g, '$1')      // 지운 자리 뒤 문장부호 앞 칸
    .replace(/^ +| +$/gm, '')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}
/** PDF 한 쪽의 글을 문단으로: 영역 고쳐 쓰기를 적용하고, 줄 간격이 넓으면 문단을 나눈다 */
function pageParas(eid) {
  const items = (state.pageTexts[eid] || []).map((it) => ({ ...it })).sort(readOrder);
  const used = new Set();
  for (const f of state.feedback) {
    const d = f.desc;
    if (f.edit == null || d.type !== 'box' || d.whole || d.eid !== eid) continue;
    const inside = items.filter((it) => !used.has(it) && inBox(it, d));
    if (!inside.length) continue;
    inside.forEach((it) => used.add(it));
    if (f.edit) { inside[0].s = f.edit; used.delete(inside[0]); inside[0].keep = true; }
  }
  const kept = items.filter((it) => !used.has(it));
  const lines = [];
  for (const it of kept) {
    const L = lines[lines.length - 1];
    if (L && Math.abs(it.b[1] - L.items[0].b[1]) <= 0.008) { L.items.push(it); L.y1 = Math.max(L.y1, it.b[3]); }
    else lines.push({ items: [it], y0: it.b[1], y1: it.b[3] });
  }
  const paras = [];
  lines.forEach((L, i) => {
    const text = joinItems(L.items);
    const p = lines[i - 1];
    const h = L.y1 - L.y0;
    if (p && L.y0 - p.y1 < h * 0.9 && paras.length) paras[paras.length - 1] += ' ' + text;
    else paras.push(text);
  });
  return paras.filter(Boolean);
}
async function copyClean() {
  clearSel();
  const t = cleanText();
  if (!t) return;
  const ok = await copyText(t);
  const edits = state.feedback.filter((f) => f.edit != null).length;
  const notes = state.feedback.length - edits;
  const figs = doc.querySelector('.img-item, .imgwrap') ? ', 그림은 빼고' : '';
  if (ok) toast(`수정본을 복사했어요 (고쳐 쓰기 ${edits}곳 반영${notes ? `, 주석 ${notes}개는 빼고` : ''}${figs})`, null, null, 5000);
  else { lastBundle = t; showSheet(); }
}

// ── 영역 표시 그림: 그림·PDF 영역 피드백은 글만으로는 자리가 안 보이니, 그림 위에 같은 번호로 그려 함께 넘긴다 ──
/** 영역을 짚은 그림·PDF 쪽마다 영역과 번호를 그려 한 장(세로로 이어 붙임)으로 만든다 */
async function markedImage() {
  const groups = new Map();
  for (const f of state.feedback) {
    if (f.desc.type !== 'box') continue;
    const h = byEid(f.desc.eid);
    if (!h) continue;
    if (!groups.has(h)) groups.set(h, []);
    groups.get(h).push(f);
  }
  if (!groups.size) return null;
  const parts = [...groups].map(([h, fs]) => ({ h, fs, img: h.querySelector('.frame img') })).filter((p) => p.img?.naturalWidth);
  if (!parts.length) return null;
  const CAP = 44, GAP = 28;
  let W = 1200;
  const height = (w) => parts.reduce((s, p) => s + CAP + Math.round(p.img.naturalHeight * w / p.img.naturalWidth) + GAP, GAP);
  if (height(W) > 12000) W = Math.max(600, Math.floor(W * 12000 / height(W)));
  const cv = document.createElement('canvas');
  cv.width = W + 2 * GAP;
  cv.height = height(W);
  const g = cv.getContext('2d');
  g.fillStyle = '#fff'; g.fillRect(0, 0, cv.width, cv.height);
  const font = (px, bold) => `${bold ? '700 ' : ''}${px}px -apple-system, "Segoe UI", "Malgun Gothic", sans-serif`;
  let y = GAP;
  for (const { h, fs, img } of parts) {
    g.fillStyle = '#1d2330'; g.font = font(24, true); g.textBaseline = 'middle';
    g.fillText(hostName(h), GAP, y + CAP / 2 - 4);
    y += CAP;
    const ih = Math.round(img.naturalHeight * W / img.naturalWidth);
    g.drawImage(img, GAP, y, W, ih);
    g.strokeStyle = '#e4e3dd'; g.lineWidth = 1; g.strokeRect(GAP + .5, y + .5, W - 1, ih - 1);
    for (const f of fs) {
      const d = f.desc, red = f.edit != null;
      const col = red ? '#d0021b' : '#2f6fde';
      const x0 = d.whole ? 0 : (d.cx - d.w / 2) * W, y0 = d.whole ? 0 : (d.cy - d.h / 2) * ih;
      const bw = d.whole ? W : d.w * W, bh = d.whole ? ih : d.h * ih;
      g.fillStyle = red ? 'rgba(208,2,27,.10)' : 'rgba(47,111,222,.10)';
      if (!d.whole) g.fillRect(GAP + x0, y + y0, bw, bh);
      g.strokeStyle = col; g.lineWidth = 4; g.strokeRect(GAP + x0, y + y0, bw, bh);
      const r = 17, bx = GAP + x0, by = y + y0;
      g.beginPath(); g.arc(bx, by, r, 0, Math.PI * 2); g.fillStyle = col; g.fill();
      g.lineWidth = 3; g.strokeStyle = '#fff'; g.stroke();
      g.fillStyle = '#fff'; g.font = font(19, true); g.textAlign = 'center';
      g.fillText(String(f.n), bx, by + 1);
      g.textAlign = 'left';
    }
    y += ih + GAP;
  }
  return new Promise((res) => cv.toBlob(res, 'image/png'));
}
const blobToDataUrl = (blob) => new Promise((res) => { const r = new FileReader(); r.onload = () => res(r.result); r.readAsDataURL(blob); });
async function copyImage(blob) {
  if (window.desk?.writeClipboardImage) return !!(await window.desk.writeClipboardImage(await blobToDataUrl(blob)));
  try { await navigator.clipboard.write([new ClipboardItem({ 'image/png': blob })]); return true; } catch { return false; }
}
let lastImage = null;
async function copyMarkedImage() {
  if (!lastImage) return;
  if (await copyImage(lastImage)) toast('그림을 복사했어요. 같은 AI 채팅에 붙여 넣으세요', null, null, 5000);
  else { showSheet(); toast('그림을 길게 눌러 복사하거나 저장해 주세요', null, null, 5000); }
}

let lastBundle = '';
async function exportBundle() {
  if (!state.feedback.length && !state.ops.length) return;
  clearSel();
  lastBundle = buildBundle();
  const ok = await copyText(lastBundle); // 글 먼저(아이폰은 누른 바로 그때만 복사를 허락)
  lastImage = await markedImage().catch(() => null);
  if (ok) {
    if (lastImage) toast('글을 복사했어요. 붙여 넣은 뒤 표시한 그림도 붙여 넣으세요', '그림 복사', copyMarkedImage, 15000);
    else toast('복사했어요. AI 채팅에 붙여 넣으세요', '보기', showSheet, 6000);
    state.exported = lastBundle; // PC 앱: 다음에 열 때 AI 답을 복사해 왔으면 새 작업으로(지금 작업은 지난 작업에 남음)
    persistSoon();
  } else showSheet();
}
function showSheet() {
  $('sheet-text').textContent = lastBundle;
  const box = $('sheet-img');
  box.hidden = !lastImage;
  if (lastImage) {
    const url = URL.createObjectURL(lastImage);
    const im = box.querySelector('img');
    if (im.src.startsWith('blob:')) URL.revokeObjectURL(im.src);
    im.src = url;
  }
  $('sheet').hidden = false;
}

// ───────────────────────── 길게 눌러 순서 바꾸기 ─────────────────────────
let press = null;
let drag = null;

function dragItemFrom(target) {
  if (target.closest('.box.live, .badge, .box.saved')) return null;
  return target.closest('.img-item, .imgwrap, .page') || target.closest('.sent');
}

function startDrag(item, x, y) {
  clearSel();
  drag = { item, kind: item.classList.contains('sent') ? 'sent' : 'block', target: null, before: false, x, y, v: 0 };
  item.classList.add('drag-src');
  const g = document.createElement('div');
  g.id = 'ghost';
  g.textContent = drag.kind === 'sent' ? clip(textOf(item), 40) : hostName(item);
  const ind = document.createElement('div');
  ind.id = 'drop';
  ind.hidden = true;
  document.body.append(g, ind);
  drag.ghost = g;
  drag.ind = ind;
  navigator.vibrate?.(12);
  moveDrag(x, y);
  requestAnimationFrame(scrollTick);
}

function scrollTick() {
  if (!drag) return;
  if (drag.v) { window.scrollBy(0, drag.v); findDrop(drag.x, drag.y); }
  requestAnimationFrame(scrollTick);
}

function moveDrag(x, y) {
  drag.x = x;
  drag.y = y;
  drag.ghost.style.left = x + 'px';
  drag.ghost.style.top = y + 'px';
  const edge = 80;
  const topEdge = $('top').getBoundingClientRect().bottom + edge;
  drag.v = y < topEdge ? -Math.ceil((topEdge - y) / 6) : y > innerHeight - edge ? Math.ceil((y - (innerHeight - edge)) / 6) : 0;
  findDrop(x, y);
}

function findDrop(x, y) {
  const el = document.elementFromPoint(x, y);
  let t = null, before = false;
  const ind = drag.ind;
  if (el && doc.contains(el)) {
    if (drag.kind === 'sent') {
      t = el.closest('.sent');
      if (t && (t === drag.item || drag.item.contains(t) || t.contains(drag.item))) t = null;
      if (t) {
        const rects = [...t.getClientRects()].filter((r) => r.width > 0);
        let i = rects.findIndex((r) => y >= r.top - 2 && y <= r.bottom + 2);
        if (i < 0) i = 0;
        const mid = (rects.length - 1) / 2;
        before = rects.length === 1 ? x < (rects[0].left + rects[0].right) / 2 : i < mid || (i === mid && x < (rects[i].left + rects[i].right) / 2);
        const r = before ? rects[0] : rects[rects.length - 1];
        Object.assign(ind.style, { left: (before ? r.left - 3 : r.right) + 'px', top: r.top + 'px', width: '3px', height: r.height + 'px' });
      }
    } else {
      t = el.closest('.img-item, .page, .imgwrap') || topBlock(el);
      if (t && (t === drag.item || t.contains(drag.item) || drag.item.contains(t) || t.classList.contains('skip'))) t = null;
      if (t) {
        const r = t.getBoundingClientRect();
        before = y < r.top + r.height / 2;
        Object.assign(ind.style, { left: r.left + 'px', top: (before ? r.top - 5 : r.bottom + 2) + 'px', width: r.width + 'px', height: '3px' });
      }
    }
  }
  ind.hidden = !t;
  drag.target = t;
  drag.before = before;
}

function endDrag() {
  const { item, target: t, before, kind } = drag;
  stopDrag();
  if (!t) return;
  const what = describeMoved(item);
  const where = `${describeMoved(t)} ${before ? '앞' : '뒤'}`;
  checkpoint();
  const undo = { parent: item.parentNode, next: item.nextSibling };
  t.parentNode.insertBefore(item, before ? t : t.nextSibling);
  if (kind === 'sent') {
    const p = item.previousSibling, n = item.nextSibling;
    if (p && !(p.nodeType === 3 && /\s$/.test(p.data))) item.before(' ');
    if (n && !(n.nodeType === 3 && /^\s/.test(n.data))) item.after(' ');
  }
  item.classList.add('moved');
  const op = { what, where, eid: item.dataset.eid };
  state.ops.push(op);
  afterChange();
  toast('옮겼어요', '되돌리기', () => {
    if (undo.next && undo.next.parentNode === undo.parent) undo.parent.insertBefore(item, undo.next);
    else undo.parent.appendChild(item);
    state.ops = state.ops.filter((o) => o !== op);
    if (!state.ops.some((o) => o.eid === op.eid)) item.classList.remove('moved');
    afterChange();
  }, 5000);
}

function stopDrag() {
  if (!drag) return;
  drag.item.classList.remove('drag-src');
  drag.ghost.remove();
  drag.ind.remove();
  drag = null;
}

doc.addEventListener('pointerdown', (e) => {
  if (e.button !== 0 || drag) return;
  press = { x: e.clientX, y: e.clientY, t: performance.now(), target: e.target, moved: false };
  const item = dragItemFrom(e.target);
  if (item) {
    const p = press;
    p.timer = setTimeout(() => { if (press === p && !p.moved) startDrag(item, p.x, p.y); }, e.pointerType === 'mouse' ? 380 : 450);
  }
});
window.addEventListener('pointermove', (e) => {
  if (drag) { moveDrag(e.clientX, e.clientY); return; }
  if (press && Math.hypot(e.clientX - press.x, e.clientY - press.y) > 10) { press.moved = true; clearTimeout(press.timer); }
});
window.addEventListener('pointerup', (e) => {
  if (drag) { endDrag(); press = null; return; }
  if (!press) return;
  clearTimeout(press.timer);
  if (!press.moved && performance.now() - press.t < 700) handleTap(press.target, e.clientX, e.clientY);
  press = null;
});
window.addEventListener('pointercancel', () => {
  if (press) clearTimeout(press.timer);
  press = null;
  stopDrag();
});
// 끄는 동안에는 화면이 스크롤되지 않게 한다(아이폰).
doc.addEventListener('touchmove', (e) => { if (drag) e.preventDefault(); }, { passive: false });
doc.addEventListener('contextmenu', (e) => e.preventDefault());
doc.addEventListener('click', (e) => { if (e.target.closest('a')) e.preventDefault(); });

// ───────────────────────── 넣기(붙여 넣기 · 첨부) ─────────────────────────
async function pasteFromClipboard() {
  try {
    if (window.desk?.readClipboardText) {
      const t = await window.desk.readClipboardText();
      if (t.trim()) return addClip(t);
      // 글이 없으면 그림(화면 캡처·복사한 그림)을 본다
      const url = await window.desk.readClipboardImage?.().catch(() => '');
      if (url) {
        const blob = await (await fetch(url)).blob();
        return addImageFile(new File([blob], '붙여 넣은 그림', { type: blob.type || 'image/png' }));
      }
    }
    if (navigator.clipboard?.read) {
      const items = await navigator.clipboard.read();
      for (const it of items) {
        if (it.types.includes('text/plain')) {
          const t = await (await it.getType('text/plain')).text();
          if (t.trim()) return addClip(t);
        }
        const imgType = it.types.find((ty) => ty.startsWith('image/'));
        if (imgType) {
          const blob = await it.getType(imgType);
          return addImageFile(new File([blob], '붙여 넣은 그림.png', { type: imgType }));
        }
      }
      return toast('클립보드가 비어 있어요');
    }
    const t = await navigator.clipboard.readText();
    if (!t.trim()) return toast('클립보드가 비어 있어요');
    addMarkdown(t);
  } catch (err) {
    console.warn(err);
    showManual();
  }
}

function showManual() {
  $('empty').hidden = false;
  $('manual').hidden = false;
  $('manual-text').focus();
  window.scrollTo({ top: 0 });
}

// Ctrl+V·길게 눌러 붙여 넣기: 그림도 받는다. 메모 칸에서는 글만(그림은 무시), 붙여 넣기 칸에서는 그림도.
document.addEventListener('paste', (e) => {
  const dt = e.clipboardData;
  if (!dt) return;
  let files = [...dt.files];
  if (!files.length) files = [...dt.items].filter((i) => i.kind === 'file').map((i) => i.getAsFile()).filter(Boolean);
  files = files.map((f) => (f.name ? f : new File([f], '붙여 넣은 그림', { type: f.type })));
  if (e.target.closest?.('input, textarea') && !(files.length && e.target.id === 'manual-text')) return;
  e.preventDefault();
  if (files.length) return void addFiles(files);
  const t = dt.getData('text/plain');
  if (t.trim()) addMarkdown(t);
});
window.addEventListener('dragover', (e) => e.preventDefault());
window.addEventListener('drop', (e) => { e.preventDefault(); if (e.dataTransfer?.files.length) addFiles([...e.dataTransfer.files]); });

// ───────────────────────── 화면 조각 ─────────────────────────
function showBar(on) {
  selbar.hidden = !on;
  document.body.classList.toggle('selecting', on);
  if (on) placeBar();
  placeHandles();
}
function placeBar() {
  const vv = window.visualViewport;
  if (!vv) return;
  const off = Math.max(0, innerHeight - vv.height - vv.offsetTop);
  selbar.style.transform = off ? `translateY(${-off}px)` : '';
}
window.visualViewport?.addEventListener('resize', placeBar);
window.visualViewport?.addEventListener('scroll', placeBar);

let toastTimer;
function toast(msg, act, fn, ms = 2600) {
  const t = $('toast');
  $('toast-msg').textContent = msg;
  const b = $('toast-act');
  b.hidden = !act;
  b.textContent = act || '';
  b.onclick = act ? () => { t.hidden = true; fn(); } : null;
  t.hidden = false;
  clearTimeout(toastTimer);
  if (ms) toastTimer = setTimeout(() => { t.hidden = true; }, ms);
}
const busy = (msg) => toast(msg, null, null, 0);

function afterChange() {
  syncDividers();
  renderMarks();
  const n = state.feedback.length + state.ops.length;
  $('count').textContent = String(n);
  $('btn-export').disabled = n === 0;
  $('btn-clean').hidden = !state.feedback.some((f) => f.edit != null) && !state.ops.length;
  const has = doc.children.length > 0;
  $('empty').hidden = has && !state.sample;
  $('sample-note').hidden = !(state.sample && has);
  document.body.classList.toggle('sample', !!state.sample);
  // 제목: 넣은 것의 이름(15자 안쪽). 아무것도 없으면 비운다.
  const srcs = state.sample ? [] : [...new Set([...doc.children].map((c) => c.dataset.src).filter(Boolean))];
  $('title').textContent = srcs.length ? clip(srcs[0], 15) + (srcs.length > 1 ? ` 외 ${srcs.length - 1}` : '') : '';
  if (has) $('manual').hidden = true;
  persistSoon();
}

let saveTimer;
function persistSoon() { clearTimeout(saveTimer); saveTimer = setTimeout(persist, 400); }
/** 작업 이름: 넣은 파일 이름, 없으면 첫 글 몇 자 */
function workTitle() {
  const srcs = [...new Set([...doc.children].map((c) => c.dataset.src).filter((s) => s && !s.startsWith('붙여 넣은 글')))];
  if (srcs.length) return clip(srcs[0], 24) + (srcs.length > 1 ? ` 외 ${srcs.length - 1}` : '');
  const first = [...doc.children].filter((c) => !c.matches('.skip')).map((c) => norm(c.textContent || '')).find(Boolean); // 붙여 넣은 글은 첫 줄(제목)로
  return clip(first || '', 24) || '이름 없는 작업';
}
async function persist() {
  try {
    if (state.sample) return;
    if (!doc.children.length) return void (await setCurrent(null)); // 지난 작업은 지우지 않는다
    state.wid ||= 'w' + Date.now().toString(36);
    const c = doc.cloneNode(true);
    c.querySelectorAll('.hl, .hl-whole, .drag-src').forEach((e) => e.classList.remove('hl', 'hl-whole', 'drag-src'));
    c.querySelectorAll('.box.live').forEach((e) => e.remove());
    await saveWork({ id: state.wid, html: c.innerHTML, state, meta: { title: workTitle(), at: Date.now(), n: state.feedback.length + state.ops.length } });
  } catch (err) { console.warn('저장 실패', err); }
}
function showWork(w) {
  clearSel();
  resetUndo();
  doc.innerHTML = w.html;
  state = { ...freshState(), ...w.state };
  lastBundle = '';
  lastImage = null;
  afterChange();
}
async function restore() {
  try {
    const w = await loadCurrent();
    if (!w?.html) return false;
    showWork(w);
    toast('하던 작업을 이어서 보여 드려요', '지난 작업', showHistory, 5000);
    return true;
  } catch { return false; }
}
/** 빈 작업으로: 지금 작업은 지난 작업 목록에 그대로 남는다 */
async function newWork() {
  clearTimeout(saveTimer);
  await persist();
  clearSel();
  doc.replaceChildren();
  state = freshState();
  resetUndo();
  lastBundle = '';
  lastImage = null;
  await setCurrent(null);
  afterChange();
}
async function resetAll() {
  const had = doc.children.length && !state.sample;
  await newWork(); // 빈 화면으로. 샘플은 처음 쓸 때만 보인다
  refreshHistoryLink();
  if (had) toast('지금 작업은 [지난 작업]에 남겨 뒀어요', '지난 작업', showHistory, 5000);
}
/** 빈 화면의 [지난 작업 이어서 하기]: 저장된 작업이 있을 때만 */
async function refreshHistoryLink() {
  const n = (await listWorks().catch(() => [])).length;
  $('big-history').hidden = !n || !!state.sample;
}
/** 지금 화면의 작업이 지워졌을 때: 빈 화면으로 */
function blankAfterDelete() {
  clearSel(); doc.replaceChildren(); state = freshState(); lastBundle = ''; lastImage = null; afterChange();
}

// ── 지난 작업 ──
const when = (t) => {
  const d = new Date(t), now = new Date();
  const hm = `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
  return d.toDateString() === now.toDateString() ? `오늘 ${hm}` : `${d.getMonth() + 1}월 ${d.getDate()}일 ${hm}`;
};
async function showHistory() {
  clearTimeout(saveTimer);
  await persist();
  const list = $('history-list');
  list.replaceChildren();
  const works = await listWorks().catch(() => []);
  $('history-empty').hidden = works.length > 0;
  for (const m of works) {
    const li = document.createElement('li');
    const open = document.createElement('button');
    open.className = 'hist-open';
    const t = document.createElement('b');
    t.textContent = m.title;
    const sub = document.createElement('small');
    sub.textContent = `${when(m.at)} · 피드백 ${m.n}${m.id === state.wid ? ' · 지금 작업' : ''}`;
    open.append(t, sub);
    open.onclick = () => openWork(m.id);
    const del = document.createElement('button');
    del.className = 'hist-del quiet';
    del.setAttribute('aria-label', `${m.title} 지우기`);
    del.textContent = '지우기';
    del.onclick = async () => {
      // 바로 지우고 [되돌리기]를 준다(하나씩 지울 때마다 묻지 않는다)
      clearTimeout(saveTimer);
      const w = await loadWork(m.id).catch(() => null);
      const wasCur = m.id === state.wid;
      await deleteWork(m.id);
      if (wasCur) blankAfterDelete();
      await showHistory();
      refreshHistoryLink();
      toast(`"${m.title}" 지웠어요`, '되돌리기', async () => {
        if (!w) return;
        await saveWork({ id: m.id, html: w.html, state: w.state, meta: { title: m.title, at: m.at, n: m.n } });
        if (wasCur) showWork(w); else await setCurrent(state.wid || null);
        refreshHistoryLink();
        if (!$('history').hidden) showHistory();
      }, 6000);
    };
    li.append(open, del);
    list.append(li);
  }
  $('history').hidden = false;
}
async function clearHistory() {
  const works = await listWorks().catch(() => []);
  if (!works.length) return;
  if (!confirm(`지난 작업 ${works.length}개를 모두 지울까요? 되돌릴 수 없어요.`)) return;
  clearTimeout(saveTimer);
  await clearWorks();
  if (state.wid) blankAfterDelete();
  $('history').hidden = true;
  refreshHistoryLink();
  toast('지난 작업을 모두 지웠어요');
}
async function openWork(id) {
  $('history').hidden = true;
  if (id === state.wid) return;
  clearTimeout(saveTimer);
  await persist();
  const w = await loadWork(id);
  if (!w?.html) return toast('그 작업을 못 열었어요');
  showWork(w);
  await setCurrent(id);
  toast(`"${workTitle()}" 이어서 해요`, null, null, 2600);
}

// ───────────────────────── 버튼 연결 ─────────────────────────
const attach = () => $('file').click();
const startOver = () => resetAll(); // 지금 작업은 지난 작업에 남으니 묻지 않는다
$('big-paste').onclick = pasteFromClipboard;
$('big-attach').onclick = attach;
$('file').onchange = (e) => { const fs = [...e.target.files]; e.target.value = ''; addFiles(fs); };
$('manual-go').onclick = () => { const t = $('manual-text').value; if (t.trim()) { $('manual-text').value = ''; addMarkdown(t); } };
$('btn-export').onclick = exportBundle;
$('btn-clean').onclick = copyClean;

// [+] 넣기 · [⋯] 더 보기 메뉴
const MENUS = { 'btn-add': 'menu-add', 'btn-more': 'menu-more' };
function closeMenus() {
  for (const [b, m] of Object.entries(MENUS)) { $(m).hidden = true; $(b).setAttribute('aria-expanded', 'false'); }
}
for (const [b, m] of Object.entries(MENUS)) {
  $(b).onclick = (e) => {
    e.stopPropagation();
    const open = $(m).hidden;
    closeMenus();
    if (!open) return;
    if (m === 'menu-more') $(m).querySelector('[data-act="sheet"]').disabled = !lastBundle;
    $(m).style.top = $('top').getBoundingClientRect().bottom + 6 + 'px';
    $(m).hidden = false;
    $(b).setAttribute('aria-expanded', 'true');
  };
}
function toggleApplied() {
  const on = document.body.classList.toggle('applied');
  $('applied-label').textContent = on ? '변경 표시로 보기' : '변경 적용해 보기';
  requestAnimationFrame(placeHandles);
}
const ACTS = { undo, paste: pasteFromClipboard, attach, sheet: () => showSheet(), applied: toggleApplied, history: showHistory, new: startOver };
document.querySelectorAll('.menu [data-act]').forEach((btn) => {
  btn.onclick = () => { closeMenus(); ACTS[btn.dataset.act](); };
});
document.addEventListener('pointerdown', (e) => { if (!e.target.closest('.menu, #btn-add, #btn-more')) closeMenus(); });
window.addEventListener('scroll', () => document.body.classList.toggle('scrolled', scrollY > 4), { passive: true });
$('sel-minus').onclick = () => stepSel(-1);
$('sel-plus').onclick = () => stepSel(1);
$('sel-close').onclick = clearSel;
$('sel-save').onclick = saveSel;
$('sel-edit').onclick = toggleEdit;
$('sel-del').onclick = deleteSel;
// Ctrl+Z 되돌리기, Ctrl+Y·Ctrl+Shift+Z 다시 하기. 한글 입력 중에도 되도록 글쇠 위치(code)로 본다. 메모 칸 안에서는 칸의 되돌리기.
document.addEventListener('keydown', (e) => {
  if (!(e.ctrlKey || e.metaKey) || e.altKey || e.isComposing) return;
  if (e.target.closest?.('input, textarea, [contenteditable]')) return;
  if (e.code === 'KeyZ' && !e.shiftKey) { e.preventDefault(); undo(); }
  else if (e.code === 'KeyY' || (e.code === 'KeyZ' && e.shiftKey)) { e.preventDefault(); redo(); }
});
memo.addEventListener('keydown', (e) => { if (e.key === 'Enter' && !e.isComposing) { e.preventDefault(); saveSel(); } });
reason.addEventListener('keydown', (e) => { if (e.key === 'Enter' && !e.isComposing) { e.preventDefault(); saveSel(); } });
$('sheet-close').onclick = () => { $('sheet').hidden = true; };
$('sheet-img-copy').onclick = copyMarkedImage;
$('history-close').onclick = () => { $('history').hidden = true; };
$('history-clear').onclick = clearHistory;
$('big-history').onclick = showHistory;
$('history').addEventListener('click', (e) => { if (e.target.id === 'history') $('history').hidden = true; });
$('sheet').addEventListener('click', (e) => { if (e.target.id === 'sheet') $('sheet').hidden = true; });

// ───────────────────────── 시작 ─────────────────────────
/** PC 앱: 창을 닫으면 그 작업은 거기서 끝. 열 때마다 새로 시작하고, 하던 작업은 [이어서 하기]로 연다.
 *  열자마자 방금 복사한 AI 답을 올려 둔다(왕복 줄이기). 단, 우리가 [복사]한 글이나
 *  지난 작업을 만든 그 글이 아직 클립보드에 남아 있으면 다시 넣지 않는다. */
async function startDesktop() {
  const last = await loadCurrent().catch(() => null);
  if (last?.html && !last.id) { showWork(last); return; } // 옛 판에서 옮겨 온 작업: 그대로 이어서
  const t = await window.desk.readClipboardText().catch(() => '');
  const seen = new Set([...(last?.state?.clips || []), last?.state?.exported && clipKey(last.state.exported)]);
  if (t && t.trim() && !seen.has(clipKey(t))) addClip(t);
  if (!last?.html) return;
  const title = (await listWorks().catch(() => [])).find((m) => m.id === last.id)?.title || '지난 작업';
  toast(`"${title}" 이어서 할 수 있어요`, '이어서 하기', () => openWork(last.id), 7000);
}

(async function start() {
  if (window.desk?.readClipboardText) await startDesktop();
  else await restore(); // 아이폰 등: 다른 앱에 다녀오면 페이지가 새로 열리므로 하던 작업을 그대로 이어서 보여 준다
  afterChange();
  // 연습용 샘플은 처음 쓸 때 한 번만(저장된 작업도 없고 샘플을 본 적도 없을 때). 그 뒤로는 빈 화면.
  let seen = true;
  try { seen = !!localStorage.getItem('desk-sample-seen'); localStorage.setItem('desk-sample-seen', '1'); } catch {}
  if (!doc.children.length && !seen && !(await listWorks().catch(() => [])).length) await loadSample();
  refreshHistoryLink();
  if ('serviceWorker' in navigator && location.protocol.startsWith('http') && !/localhost|127\.0\.0\.1/.test(location.hostname)) {
    navigator.serviceWorker.register('sw.js').catch(() => {});
  }
})();

// 점검용: 내 컴퓨터에서 띄운 개발 화면에서만 연다(앱·배포본에는 없음).
if (/^(localhost|127.0.0.1)$/.test(location.hostname)) window.__desk = { state: () => state, buildBundle, addMarkdown, addFiles };
