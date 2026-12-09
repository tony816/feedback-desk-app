// 작업을 기기 안(IndexedDB)에만 저장한다. 서버로는 보내지 않는다.
// 작업마다 'w:<id>' 에 통째로, 'index' 에 목록(제목·시각·피드백 수), 'cur' 에 지금 작업 id.
const DB = 'feedback-desk';
const STORE = 'kv';
const IDX = 'index';
const CUR = 'cur';
const MAX = 30; // 지난 작업은 최근 30개까지

function open() {
  return new Promise((resolve, reject) => {
    const r = indexedDB.open(DB, 1);
    r.onupgradeneeded = () => r.result.createObjectStore(STORE);
    r.onsuccess = () => resolve(r.result);
    r.onerror = () => reject(r.error);
  });
}

async function run(mode, fn) {
  const db = await open();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE, mode);
    const req = fn(tx.objectStore(STORE));
    tx.oncomplete = () => { resolve(req?.result); db.close(); };
    tx.onerror = () => { reject(tx.error); db.close(); };
  });
}

/** 지금 작업 저장: 본문을 쓰고, 목록 맨 위로 올리고, 지금 작업으로 표시한다 */
export async function saveWork({ id, html, state, meta }) {
  const db = await open();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE, 'readwrite');
    const s = tx.objectStore(STORE);
    s.put({ v: 2, id, html, state }, 'w:' + id);
    s.put(id, CUR);
    const g = s.get(IDX);
    g.onsuccess = () => {
      const idx = (g.result || []).filter((m) => m.id !== id);
      idx.unshift({ id, ...meta });
      for (const old of idx.splice(MAX)) s.delete('w:' + old.id);
      s.put(idx, IDX);
    };
    tx.oncomplete = () => { db.close(); resolve(); };
    tx.onerror = () => { db.close(); reject(tx.error); };
  });
}
export const listWorks = () => run('readonly', (s) => s.get(IDX)).then((x) => x || []);
export const loadWork = (id) => run('readonly', (s) => s.get('w:' + id));
export const setCurrent = (id) => run('readwrite', (s) => (id ? s.put(id, CUR) : s.delete(CUR)));
export async function deleteWork(id) {
  const db = await open();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE, 'readwrite');
    const s = tx.objectStore(STORE);
    s.delete('w:' + id);
    const g = s.get(IDX);
    g.onsuccess = () => s.put((g.result || []).filter((m) => m.id !== id), IDX);
    const c = s.get(CUR);
    c.onsuccess = () => { if (c.result === id) s.delete(CUR); };
    tx.oncomplete = () => { db.close(); resolve(); };
    tx.onerror = () => { db.close(); reject(tx.error); };
  });
}
/** 지난 작업을 모두 지운다 */
export async function clearWorks() {
  const db = await open();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE, 'readwrite');
    const s = tx.objectStore(STORE);
    const g = s.get(IDX);
    g.onsuccess = () => { for (const m of g.result || []) s.delete('w:' + m.id); s.delete(IDX); s.delete(CUR); };
    tx.oncomplete = () => { db.close(); resolve(); };
    tx.onerror = () => { db.close(); reject(tx.error); };
  });
}
/** 앱을 열 때 이어서 보여 줄 작업. 앞 판('work' 하나만 두던 때)의 작업도 옮겨 온다. */
export async function loadCurrent() {
  const id = await run('readonly', (s) => s.get(CUR));
  if (id) return loadWork(id);
  const old = await run('readonly', (s) => s.get('work'));
  if (old?.html) { await run('readwrite', (s) => s.delete('work')); return old; }
  return null;
}
