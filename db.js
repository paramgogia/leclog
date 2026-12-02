const open = new Promise((ok, fail) => {
  const r = indexedDB.open('lecture-log', 1);
  r.onupgradeneeded = () => ['lectures', 'classes'].forEach(s => r.result.createObjectStore(s, { keyPath: 'id' }));
  r.onsuccess = () => ok(r.result);
  r.onerror = () => fail(r.error);
});
// ops: [store, 'put' | 'delete', value]. Everything commits or nothing does.
export async function write(ops) {
  const db = await open;
  return new Promise((ok, fail) => {
    const tx = db.transaction(['lectures', 'classes'], 'readwrite', { durability: 'strict' });
    tx.oncomplete = () => ok();
    tx.onabort = tx.onerror = () => fail(tx.error);
    ops.forEach(([s, op, v]) => tx.objectStore(s)[op](v));
  });
}
export async function readAll() {
  const db = await open;
  return new Promise((ok, fail) => {
    const tx = db.transaction(['lectures', 'classes']);
    const a = tx.objectStore('lectures').getAll(), b = tx.objectStore('classes').getAll();
    tx.oncomplete = () => ok({ lectures: a.result, classes: b.result });
    tx.onerror = () => fail(tx.error);
  });
}
