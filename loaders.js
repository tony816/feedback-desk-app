// 넣는 것들을 HTML 조각이나 페이지 그림으로 바꾼다. 모든 처리는 기기 안에서만 한다(⑥).
import { marked } from './vendor/marked.esm.js';
import DOMPurify from './vendor/purify.es.mjs';

const base = new URL('./vendor/', import.meta.url).href;

export function markdownToHtml(md) {
  return DOMPurify.sanitize(marked.parse(md, { gfm: true, breaks: false }));
}

let mammothReady;
function loadMammoth() {
  if (window.mammoth) return Promise.resolve(window.mammoth);
  mammothReady ??= new Promise((resolve, reject) => {
    const s = document.createElement('script');
    s.src = base + 'mammoth.browser.min.js';
    s.onload = () => resolve(window.mammoth);
    s.onerror = () => reject(new Error('워드 읽기 도구를 불러오지 못했어요'));
    document.head.appendChild(s);
  });
  return mammothReady;
}

export async function docxToHtml(arrayBuffer) {
  const mammoth = await loadMammoth();
  const r = await mammoth.convertToHtml({ arrayBuffer });
  return DOMPurify.sanitize(r.value);
}

/** 이미지를 너무 크지 않게 줄여 data URL 로 바꾼다. */
export function imageToDataUrl(file, max = 1800) {
  return new Promise((resolve, reject) => {
    const url = URL.createObjectURL(file);
    const img = new Image();
    img.onload = () => {
      const k = Math.min(1, max / Math.max(img.naturalWidth, img.naturalHeight));
      const c = document.createElement('canvas');
      c.width = Math.max(1, Math.round(img.naturalWidth * k));
      c.height = Math.max(1, Math.round(img.naturalHeight * k));
      const ctx = c.getContext('2d');
      const png = /png|gif|svg|webp/.test(file.type);
      if (!png) { ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height); }
      ctx.drawImage(img, 0, 0, c.width, c.height);
      URL.revokeObjectURL(url);
      resolve(c.toDataURL(png ? 'image/png' : 'image/jpeg', 0.88));
    };
    img.onerror = () => { URL.revokeObjectURL(url); reject(new Error('그림을 읽지 못했어요')); };
    img.src = url;
  });
}

let pdfjsP;
async function loadPdfjs() {
  pdfjsP ??= import('./vendor/pdfjs/pdf.min.mjs').then((m) => {
    m.GlobalWorkerOptions.workerSrc = base + 'pdfjs/pdf.worker.min.mjs';
    return m;
  });
  return pdfjsP;
}

/**
 * PDF 페이지를 그림으로 그리고, 페이지 안 글자 위치(0~1 비율)를 함께 넘긴다.
 * @param {ArrayBuffer} data
 * @param {(p:{num:number,total:number,dataUrl:string,items:{s:string,b:number[]}[]})=>void} onPage
 */
export async function pdfToPages(data, onPage) {
  const pdfjs = await loadPdfjs();
  const task = pdfjs.getDocument({
    data,
    cMapUrl: base + 'pdfjs/cmaps/',
    cMapPacked: true,
    standardFontDataUrl: base + 'pdfjs/standard_fonts/',
  });
  const doc = await task.promise;
  for (let n = 1; n <= doc.numPages; n++) {
    const page = await doc.getPage(n);
    const vp1 = page.getViewport({ scale: 1 });
    const scale = Math.min(2.2, 1500 / vp1.width);
    const vp = page.getViewport({ scale });
    const canvas = document.createElement('canvas');
    canvas.width = Math.ceil(vp.width);
    canvas.height = Math.ceil(vp.height);
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#fff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvas, canvasContext: ctx, viewport: vp }).promise;
    const dataUrl = canvas.toDataURL('image/jpeg', 0.86);

    const tc = await page.getTextContent();
    const items = [];
    for (const it of tc.items) {
      if (!it.str || !it.str.trim()) continue;
      const [, , c, d, e, f] = it.transform;
      const h = it.height || Math.hypot(c, d) || 10;
      const p1 = vp1.convertToViewportPoint(e, f);
      const p2 = vp1.convertToViewportPoint(e + (it.width || 0), f + h);
      const x0 = Math.min(p1[0], p2[0]) / vp1.width, x1 = Math.max(p1[0], p2[0]) / vp1.width;
      const y0 = Math.min(p1[1], p2[1]) / vp1.height, y1 = Math.max(p1[1], p2[1]) / vp1.height;
      items.push({ s: it.str, b: [x0, y0, x1, y1].map((v) => Math.round(v * 1000) / 1000) });
    }
    onPage({ num: n, total: doc.numPages, dataUrl, items });
    page.cleanup();
  }
  // pdf.js 판마다 정리 함수 자리가 달라서(문서 / 불러오기 작업) 있는 쪽을 쓴다. 정리 실패로 넣기가 멈추지 않게.
  try { await (doc.destroy?.() ?? task.destroy?.()); } catch (err) { console.warn('PDF 정리 실패', err); }
}
