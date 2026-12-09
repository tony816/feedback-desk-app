// 문장·단어 분리. 브라우저와 Node 양쪽에서 쓴다.
// 규칙(⑥): "청구항 1.", "(a)", "1)" 같은 번호는 문장의 끝으로 보지 않는다. 단어는 띄어쓰기 단위.

const sentenceSegmenter = new Intl.Segmenter('ko', { granularity: 'sentence' });

// 이 꼴로 끝나는 조각은 문장이 끝난 게 아니라 번호·약어이므로 다음 조각과 붙인다.
const NUMBERING_END = new RegExp(
  '(?:^|[\\s(\\[（「『"\'“‘])' +
    '(?:청구항\\s*|제\\s*|항목\\s*|단계\\s*|step\\s*|claim\\s*|fig\\.?\\s*|figure\\s*|no\\.?\\s*)?' +
    '(?:\\d{1,4}(?:\\.\\d{1,3})*|[a-zA-Z]|[ivxlcIVXLC]{1,5}|[가-하])' +
    '[.)]\\s*$',
  'i'
);
const ABBREV_END = /(?:^|[\s(])(?:fig|figs|no|nos|vs|etc|e\.g|i\.e|cf|approx|dr|mr|mrs|ms|prof|inc|ltd|co|corp|jr|sr|st|vol|pp|ref|refs|eq|eqs|sec|ch|pat|al)\.\s*$/i;

function shouldJoin(text) {
  const t = text.replace(/\s+$/, '');
  if (!t) return true;
  if (NUMBERING_END.test(text)) return true;
  if (ABBREV_END.test(text)) return true;
  // 글자가 거의 없는 조각(예: "1." 단독)
  if (t.replace(/[\s\d.)(\-–—*•·]/g, '').length === 0) return true;
  return false;
}

/**
 * 문장 범위 목록. 각 범위는 [start, end) 이고 앞뒤 공백은 뺀다.
 * @param {string} text
 * @returns {{start:number,end:number}[]}
 */
export function splitSentences(text) {
  const raw = [];
  for (const seg of sentenceSegmenter.segment(text)) {
    // ICU는 "넣는다. (b) 가열한다"처럼 끝맺음 뒤에 소문자 번호가 오면 자르지 않는다. 여기서 직접 자른다.
    const base = seg.index;
    const chunk = seg.segment;
    let s = 0;
    const re = /[.!?。]["'”’)\]]*\s+(?=[(\[]?(?:\d{1,3}|[a-zA-Z]|[가-하])[.)]\s)/g;
    let m;
    while ((m = re.exec(chunk))) {
      const cut = m.index + m[0].length;
      raw.push({ start: base + s, end: base + cut });
      s = cut;
    }
    raw.push({ start: base + s, end: base + chunk.length });
  }
  // 줄바꿈도 문장 경계로 본다(목록·코드·<br>).
  const pieces = [];
  for (const r of raw) {
    let s = r.start;
    const chunk = text.slice(r.start, r.end);
    const re = /\n+/g;
    let m;
    while ((m = re.exec(chunk))) {
      const cut = r.start + m.index + m[0].length;
      pieces.push({ start: s, end: cut, hardBreak: true });
      s = cut;
    }
    if (s < r.end) pieces.push({ start: s, end: r.end, hardBreak: false });
  }
  // 번호·약어 뒤에서 잘린 조각은 다음 조각과 합친다(줄바꿈으로 끝난 조각은 제외).
  const merged = [];
  for (const p of pieces) {
    const prev = merged[merged.length - 1];
    // 공백 없이 바로 글자가 이어지면(예: "됐다."라고) 한 문장으로 본다.
    const glued = prev && !/\s/.test(text[prev.end - 1] || '') && /^\p{L}/u.test(text.slice(p.start, p.start + 1));
    if (prev && !prev.hardBreak && (glued || shouldJoin(text.slice(prev.start, prev.end)))) {
      prev.end = p.end;
      prev.hardBreak = p.hardBreak;
    } else {
      merged.push({ ...p });
    }
  }
  // 앞뒤 공백 빼기, 빈 조각 버리기
  const out = [];
  for (const p of merged) {
    let s = p.start;
    let e = p.end;
    while (s < e && /\s/.test(text[s])) s++;
    while (e > s && /\s/.test(text[e - 1])) e--;
    if (e > s) out.push({ start: s, end: e });
  }
  return out;
}

/**
 * 단어(띄어쓰기 단위) 범위 목록.
 * @param {string} text
 */
export function splitWords(text) {
  const out = [];
  const re = /\S+/g;
  let m;
  while ((m = re.exec(text))) out.push({ start: m.index, end: m.index + m[0].length });
  return out;
}
