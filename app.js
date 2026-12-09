// 피드백 작업대: 넣기 → 탭으로 짚고 손잡이로 늘이기·줄이기 → 메모 → 길게 눌러 순서 바꾸기 → 묶음 복사
import { chunkWords, splitSentences, splitWords } from './segment.js';
import { markdownToHtml, docxToHtml, imageToDataUrl, pdfToPages } from './loaders.js';
import { saveWork, loadWork, clearWork } from './store.js';

const $ = (id) => document.getElementById(id);
const doc = $('doc');
const memo = $('memo');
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

async function addImageFile(file) {
  leaveSample();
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
  if (!quiet) busy(`${name} 읽는 중…`);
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
  if (a.type === 'box') return a.whole === b.whole && (a.whole || (Math.abs(a.cx - b.cx) < 0.01 && Math.abs(a.cy - b.cy) < 0.01 && Math.abs(a.w - b.w) < 0.01));
  return true;
}

const MIN_BOX = 0.06;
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
  if (match) { sel.editFid = match.id; memo.value = match.memo; }
  else if (prevEdit) memo.value = '';
  renderSel();
  showBar(true);
}

function clearSel() {
  sel = null;
  memo.value = '';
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
      for (const c of ['tl', 'tr', 'bl', 'br']) { const k = document.createElement('i'); k.className = `knob ${c}`; b.append(k); }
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

function nearestWord(boxes, x, y) {
  let best = null, bd = Infinity;
  for (const o of boxes) {
    const dy = y < o.t ? o.t - y : y > o.b ? y - o.b : 0;
    const dx = x < o.l ? o.l - x : x > o.r ? x - o.r : 0;
    const d = dy * 4 + dx; // 줄(세로)을 먼저 맞춘다
    if (d < bd) { bd = d; best = o.w; }
  }
  return best;
}

// 조절하는 동안 손가락 위에 띄우는 미리보기: 지금 잡힌 단위와 글자
const preview = document.createElement('div');
preview.id = 'preview';
preview.hidden = true;
preview.setAttribute('aria-live', 'polite');
document.body.append(preview);
function showPreview(x, y) {
  if (!sel) return hidePreview();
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
  const w = preview.offsetWidth, hgt = preview.offsetHeight;
  const top = $('top').getBoundingClientRect().bottom + 6;
  let py = y - 56 - hgt; // 손가락에 가리지 않게 위로
  if (py < top) py = y + 56; // 위가 모자라면 아래로
  preview.style.left = clamp(x - w / 2, 8, innerWidth - w - 8) + 'px';
  preview.style.top = py + 'px';
}
function hidePreview() {
  preview.hidden = true;
  document.body.classList.remove('resizing');
}

function bindHandle(h, side) {
  h.addEventListener('pointerdown', (e) => {
    if (sel?.kind !== 'text') return;
    e.preventDefault();
    e.stopPropagation();
    try { h.setPointerCapture(e.pointerId); } catch { /* 가짜 포인터 */ }
    h.classList.add('active');
    sel.dragging = true;
    const ref = (side === 'start' ? sel.a : sel.b).getBoundingClientRect();
    const off = { x: e.clientX - (side === 'start' ? ref.left : ref.right), y: e.clientY - (ref.top + ref.height / 2) };
    const boxes = allWords().map((w) => {
      const q = w.getBoundingClientRect();
      return { w, l: q.left + scrollX, r: q.right + scrollX, t: q.top + scrollY, b: q.bottom + scrollY };
    });
    let last = { x: e.clientX, y: e.clientY };
    let raf = 0;
    showPreview(last.x, last.y);
    const apply = () => {
      if (!sel) return;
      const w = nearestWord(boxes, last.x - off.x + scrollX, last.y - off.y + scrollY);
      if (!w) return;
      const na = side === 'start' ? (atOrBefore(w, sel.b) ? w : sel.b) : sel.a;
      const nb = side === 'end' ? (atOrBefore(sel.a, w) ? w : sel.a) : sel.b;
      if (na === sel.a && nb === sel.b) return;
      sel.a = na; sel.b = nb;
      navigator.vibrate?.(4);
      renderSel();
    };
    const tick = () => {
      const topLimit = $('top').getBoundingClientRect().bottom + 28;
      const barTop = selbar.getBoundingClientRect().top - 28;
      const dy = last.y < topLimit ? -9 : last.y > barTop ? 9 : 0;
      if (dy) { window.scrollBy(0, dy); apply(); }
      raf = requestAnimationFrame(tick);
    };
    raf = requestAnimationFrame(tick);
    const move = (ev) => { last = { x: ev.clientX, y: ev.clientY }; apply(); showPreview(last.x, last.y); };
    const up = () => {
      cancelAnimationFrame(raf);
      hidePreview();
      h.classList.remove('active');
      h.removeEventListener('pointermove', move);
      h.removeEventListener('pointerup', up);
      h.removeEventListener('pointercancel', up);
      if (sel) { sel.dragging = false; renderSel(); }
    };
    h.addEventListener('pointermove', move);
    h.addEventListener('pointerup', up);
    h.addEventListener('pointercancel', up);
  });
}

/** 그림 영역: 몸통을 끌면 옮기고, 네 귀퉁이를 끌면 크기를 바꾼다 */
function bindBoxMove(b) {
  b.addEventListener('pointerdown', (e) => {
    e.stopPropagation();
    try { b.setPointerCapture(e.pointerId); } catch { /* 가짜 포인터 */ }
    const r = b.parentElement.getBoundingClientRect();
    const sx = e.clientX, sy = e.clientY;
    const knob = e.target.closest('.knob');
    const s = { x0: sel.cx - sel.w / 2, x1: sel.cx + sel.w / 2, y0: sel.cy - sel.h / 2, y1: sel.cy + sel.h / 2, cx: sel.cx, cy: sel.cy };
    const move = (ev) => {
      const dx = (ev.clientX - sx) / r.width, dy = (ev.clientY - sy) / r.height;
      if (knob) {
        let { x0, x1, y0, y1 } = s;
        if (knob.classList.contains('tl') || knob.classList.contains('bl')) x0 = clamp(s.x0 + dx, 0, x1 - MIN_BOX);
        else x1 = clamp(s.x1 + dx, x0 + MIN_BOX, 1);
        if (knob.classList.contains('tl') || knob.classList.contains('tr')) y0 = clamp(s.y0 + dy, 0, y1 - MIN_BOX);
        else y1 = clamp(s.y1 + dy, y0 + MIN_BOX, 1);
        sel.cx = (x0 + x1) / 2; sel.w = x1 - x0;
        sel.cy = (y0 + y1) / 2; sel.h = y1 - y0;
      } else {
        sel.cx = s.cx + dx;
        sel.cy = s.cy + dy;
      }
      clampBox(sel);
      placeBox(b, sel);
      b.classList.add('adjusting');
      showPreview(ev.clientX, ev.clientY);
    };
    const up = () => {
      b.classList.remove('adjusting');
      hidePreview();
      b.removeEventListener('pointermove', move);
      b.removeEventListener('pointerup', up);
      b.removeEventListener('pointercancel', up);
    };
    b.addEventListener('pointermove', move);
    b.addEventListener('pointerup', up);
    b.addEventListener('pointercancel', up);
  });
}

function handleTap(target, x, y) {
  const badge = target.closest('.badge');
  if (badge) return openFeedback(badge.dataset.fid);
  const savedBox = target.closest('.box.saved');
  if (savedBox) return openFeedback(savedBox.dataset.fid);
  const host = target.closest('.img-item, .imgwrap, .page');
  if (host) {
    const r = host.querySelector('.frame').getBoundingClientRect();
    const cx = clamp((x - r.left) / r.width, 0, 1), cy = clamp((y - r.top) / r.height, 0, 1);
    if (host.classList.contains('page')) setSel({ kind: 'box', eid: host.dataset.eid, cx, cy, w: 0.5, h: (0.2 * r.width) / r.height, whole: false });
    else setSel({ kind: 'box', eid: host.dataset.eid, cx, cy, w: 0.6, h: 0.6, whole: true });
    return;
  }
  const word = target.closest('.w');
  if (word && word.closest('.sent')) {
    const [a, b] = rangeFor(word, mode);
    return setSel({ kind: 'text', a, b, anchor: word });
  }
  if (sel && !memo.value.trim()) clearSel();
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
  sel = next;
  memo.value = f.memo;
  renderSel();
  showBar(true);
}

function saveSel() {
  if (!sel) return;
  const d = currentDesc();
  let f = sel.editFid && state.feedback.find((x) => x.id === sel.editFid);
  if (!f) { f = { id: 'f' + ++state.fseq }; state.feedback.push(f); }
  f.desc = d;
  f.memo = memo.value.trim();
  f.info = describe(d);
  clearSel();
  afterChange();
}

function deleteSel() {
  if (!sel?.editFid) return;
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
  doc.querySelectorAll('.badge, .box.saved').forEach((e) => e.remove());
  doc.querySelectorAll('.fb').forEach((e) => e.classList.remove('fb'));
  doc.querySelectorAll('.fb-whole').forEach((e) => e.classList.remove('fb-whole'));
  state.feedback = state.feedback.filter((f) => anchorOf(f));
  state.feedback.sort(docOrder);
  state.feedback.forEach((f, i) => { f.n = i + 1; });
  for (const f of state.feedback) {
    const d = f.desc;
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
function regionText(host, b) {
  const items = state.pageTexts[host.dataset.eid];
  if (!items) return '';
  const x0 = b.cx - b.w / 2, x1 = b.cx + b.w / 2, y0 = b.cy - b.h / 2, y1 = b.cy + b.h / 2;
  const inside = items.filter(({ b: [a, c, d, e] }) => {
    const mx = (a + d) / 2, my = (c + e) / 2;
    return mx >= x0 && mx <= x1 && my >= y0 && my <= y1;
  });
  inside.sort((p, q) => (Math.abs(p.b[1] - q.b[1]) > 0.008 ? p.b[1] - q.b[1] : p.b[0] - q.b[0]));
  return clip(inside.map((i) => i.s).join(' '), 120);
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
    const inside = regionText(host, d);
    const pos = `가로 ${pct(d.cx - d.w / 2)}~${pct(d.cx + d.w / 2)}%, 세로 ${pct(d.cy - d.h / 2)}~${pct(d.cy + d.h / 2)}% (왼쪽 위가 0)`;
    return { kind: `${name}의 일부 영역`, where: '', quoteLabel: '영역 안 글자', quote: inside, ctx: `영역 위치: ${pos}` };
  }
  if (d.type === 'range') {
    const ws = wordsOf(d);
    let q = '';
    ws.forEach((w, i) => { if (i) q += sentOf(ws[i - 1]) === sentOf(w) ? gapText(ws[i - 1], w) : ' '; q += w.textContent; });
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

function buildBundle() {
  const L = ['아래 항목만 고치고, 나머지는 건드리지 마세요.', ''];
  if (state.feedback.length) {
    L.push('[피드백]');
    for (const f of state.feedback) {
      const i = f.info;
      L.push(`${f.n}) ${i.kind}${i.where ? ' · ' + i.where : ''}`);
      if (i.quote) L.push(`   ${i.quoteLabel ? i.quoteLabel + ': ' : ''}"${i.quote}"`);
      if (i.ctx) L.push(`   ${i.ctx}`);
      L.push(`   → ${f.memo || '이 부분을 다시 검토해 주세요.'}`);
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

let lastBundle = '';
async function exportBundle() {
  if (!state.feedback.length && !state.ops.length) return;
  clearSel();
  lastBundle = buildBundle();
  const ok = await copyText(lastBundle);
  if (ok) {
    toast('복사했어요. AI 채팅에 붙여 넣으세요', '보기', showSheet, 6000);
    await clearWork(); // 내보낸 뒤에는 저장하지 않는다(⑥)
  } else showSheet();
}
function showSheet() { $('sheet-text').textContent = lastBundle; $('sheet').hidden = false; }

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
      if (t.trim()) return addMarkdown(t);
    }
    if (navigator.clipboard?.read) {
      const items = await navigator.clipboard.read();
      for (const it of items) {
        if (it.types.includes('text/plain')) {
          const t = await (await it.getType('text/plain')).text();
          if (t.trim()) return addMarkdown(t);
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

document.addEventListener('paste', (e) => {
  if (e.target.closest?.('input, textarea')) return;
  const dt = e.clipboardData;
  if (!dt) return;
  const files = [...dt.files];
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
  renderMarks();
  const n = state.feedback.length + state.ops.length;
  $('count').textContent = String(n);
  $('btn-export').disabled = n === 0;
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
async function persist() {
  try {
    if (!doc.children.length || state.sample) return void (await clearWork());
    const c = doc.cloneNode(true);
    c.querySelectorAll('.hl, .hl-whole, .drag-src').forEach((e) => e.classList.remove('hl', 'hl-whole', 'drag-src'));
    c.querySelectorAll('.box.live').forEach((e) => e.remove());
    await saveWork({ v: 1, html: c.innerHTML, state });
  } catch (err) { console.warn('임시 보관 실패', err); }
}

async function restore() {
  try {
    const w = await loadWork();
    if (!w?.html) return false;
    doc.innerHTML = w.html;
    state = { ...freshState(), ...w.state };
    afterChange();
    toast('하던 작업을 이어서 보여 드려요', '새로 시작', resetAll, 5000);
    return true;
  } catch { return false; }
}

async function resetAll() {
  clearSel();
  doc.replaceChildren();
  state = freshState();
  await clearWork();
  afterChange();
  loadSample();
}

// ───────────────────────── 버튼 연결 ─────────────────────────
const attach = () => $('file').click();
const startOver = () => { if (!doc.children.length || state.sample || confirm('지금 작업을 지우고 새로 시작할까요?')) resetAll(); };
$('big-paste').onclick = pasteFromClipboard;
$('big-attach').onclick = attach;
$('file').onchange = (e) => { const fs = [...e.target.files]; e.target.value = ''; addFiles(fs); };
$('manual-go').onclick = () => { const t = $('manual-text').value; if (t.trim()) { $('manual-text').value = ''; addMarkdown(t); } };
$('btn-export').onclick = exportBundle;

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
const ACTS = { paste: pasteFromClipboard, attach, sheet: () => showSheet(), new: startOver };
document.querySelectorAll('.menu [data-act]').forEach((btn) => {
  btn.onclick = () => { closeMenus(); ACTS[btn.dataset.act](); };
});
document.addEventListener('pointerdown', (e) => { if (!e.target.closest('.menu, #btn-add, #btn-more')) closeMenus(); });
window.addEventListener('scroll', () => document.body.classList.toggle('scrolled', scrollY > 4), { passive: true });
$('sel-minus').onclick = () => stepSel(-1);
$('sel-plus').onclick = () => stepSel(1);
$('sel-close').onclick = clearSel;
$('sel-save').onclick = saveSel;
$('sel-del').onclick = deleteSel;
memo.addEventListener('keydown', (e) => { if (e.key === 'Enter' && !e.isComposing) { e.preventDefault(); saveSel(); } });
$('sheet-close').onclick = () => { $('sheet').hidden = true; };
$('sheet').addEventListener('click', (e) => { if (e.target.id === 'sheet') $('sheet').hidden = true; });

// ───────────────────────── 시작 ─────────────────────────
(async function start() {
  const restored = await restore();
  afterChange();
  // PC 앱은 열자마자 방금 복사한 AI 답을 올려 둔다(왕복 줄이기).
  if (!restored && window.desk?.readClipboardText) {
    const t = await window.desk.readClipboardText().catch(() => '');
    if (t && t.trim()) addMarkdown(t);
  }
  if (!doc.children.length) loadSample();
  if ('serviceWorker' in navigator && location.protocol.startsWith('http') && !/localhost|127\.0\.0\.1/.test(location.hostname)) {
    navigator.serviceWorker.register('sw.js').catch(() => {});
  }
})();

// 점검용: 내 컴퓨터에서 띄운 개발 화면에서만 연다(앱·배포본에는 없음).
if (/^(localhost|127.0.0.1)$/.test(location.hostname)) window.__desk = { state: () => state, buildBundle, addMarkdown, addFiles };
