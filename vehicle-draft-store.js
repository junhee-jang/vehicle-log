(() => {
  "use strict";
  const DB_NAME = "vehicleLogLocalDrafts";
  const STORE_NAME = "drafts";
  const TTL_MS = 10 * 60 * 1000;
  const fallbackPrefix = "vehicleLogDraftFallback:";
  let dbPromise = null;

  function openDb() {
    if (!("indexedDB" in window)) return Promise.reject(new Error("indexeddb_unavailable"));
    if (dbPromise) return dbPromise;
    dbPromise = new Promise((resolve, reject) => {
      const request = indexedDB.open(DB_NAME, 1);
      request.onupgradeneeded = () => {
        const db = request.result;
        if (!db.objectStoreNames.contains(STORE_NAME)) db.createObjectStore(STORE_NAME, { keyPath: "key" });
      };
      request.onsuccess = () => {
        const db = request.result;
        db.onversionchange = () => db.close();
        resolve(db);
      };
      request.onerror = () => reject(request.error || new Error("indexeddb_open_failed"));
      request.onblocked = () => reject(new Error("indexeddb_blocked"));
    }).catch(error => { dbPromise = null; throw error; });
    return dbPromise;
  }

  function requestResult(request) {
    return new Promise((resolve, reject) => {
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error || new Error("indexeddb_request_failed"));
    });
  }

  async function save(key, data, lastActivityAt = Date.now()) {
    const record = {
      key: String(key),
      data,
      lastActivityAt: Number(lastActivityAt) || Date.now(),
      expiresAt: (Number(lastActivityAt) || Date.now()) + TTL_MS,
      updatedAt: Date.now()
    };
    try {
      const db = await openDb();
      const tx = db.transaction(STORE_NAME, "readwrite");
      tx.objectStore(STORE_NAME).put(record);
      await new Promise((resolve, reject) => {
        tx.oncomplete = resolve;
        tx.onerror = () => reject(tx.error || new Error("indexeddb_write_failed"));
        tx.onabort = () => reject(tx.error || new Error("indexeddb_write_aborted"));
      });
      try { localStorage.removeItem(fallbackPrefix + record.key); } catch (_) {}
      return record;
    } catch (error) {
      try {
        localStorage.setItem(fallbackPrefix + record.key, JSON.stringify(record));
        return record;
      } catch (fallbackError) {
        console.warn("로컬 임시 저장 실패", error, fallbackError);
        throw fallbackError;
      }
    }
  }

  async function get(key) {
    const normalizedKey = String(key);
    let record = null;
    try {
      const db = await openDb();
      const tx = db.transaction(STORE_NAME, "readonly");
      record = await requestResult(tx.objectStore(STORE_NAME).get(normalizedKey));
    } catch (error) {
      record = null;
    }
    if (!record) {
      try {
        const raw = localStorage.getItem(fallbackPrefix + normalizedKey);
        record = raw ? JSON.parse(raw) : null;
      } catch (_) { record = null; }
    }
    if (!record) return null;
    if (!Number.isFinite(Number(record.expiresAt)) || Number(record.expiresAt) <= Date.now()) {
      await remove(normalizedKey);
      return null;
    }
    return record;
  }

  async function remove(key) {
    const normalizedKey = String(key);
    try {
      const db = await openDb();
      const tx = db.transaction(STORE_NAME, "readwrite");
      tx.objectStore(STORE_NAME).delete(normalizedKey);
      await new Promise((resolve, reject) => {
        tx.oncomplete = resolve;
        tx.onerror = () => reject(tx.error || new Error("indexeddb_delete_failed"));
        tx.onabort = () => reject(tx.error || new Error("indexeddb_delete_aborted"));
      });
    } catch (_) {}
    try { localStorage.removeItem(fallbackPrefix + normalizedKey); } catch (_) {}
  }

  window.vehicleDraftStore = Object.freeze({ save, get, remove, ttlMs: TTL_MS });
})();