// 내보내기 전까지 작업을 기기 안(IndexedDB)에 임시로 붙잡아 둔다(⑥). 서버로는 보내지 않는다.
const DB = 'feedback-desk';
const STORE = 'kv';
const KEY = 'work';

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

export const saveWork = (v) => run('readwrite', (s) => s.put(v, KEY));
export const loadWork = () => run('readonly', (s) => s.get(KEY));
export const clearWork = () => run('readwrite', (s) => s.delete(KEY));
