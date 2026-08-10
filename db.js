(function (root) {
  "use strict";

  const DB_NAME = "yuwang-fqc-pwa-v2";
  const DB_VERSION = 1;

  function requestResult(request) {
    return new Promise((resolve, reject) => {
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error || new Error("本机数据读取失败"));
    });
  }

  function open() {
    return new Promise((resolve, reject) => {
      const request = indexedDB.open(DB_NAME, DB_VERSION);
      request.onupgradeneeded = () => {
        const db = request.result;
        if (!db.objectStoreNames.contains("meta")) db.createObjectStore("meta", { keyPath: "key" });
        if (!db.objectStoreNames.contains("masters")) db.createObjectStore("masters", { keyPath: "version" });
        if (!db.objectStoreNames.contains("batches")) {
          const store = db.createObjectStore("batches", { keyPath: "id" });
          store.createIndex("status", "status", { unique: false });
          store.createIndex("date", "date", { unique: false });
        }
        if (!db.objectStoreNames.contains("records")) {
          const store = db.createObjectStore("records", { keyPath: "id" });
          store.createIndex("batchId", "batchId", { unique: false });
          store.createIndex("partNo", "partNo", { unique: false });
          store.createIndex("status", "status", { unique: false });
        }
        if (!db.objectStoreNames.contains("photos")) {
          const store = db.createObjectStore("photos", { keyPath: "id" });
          store.createIndex("recordId", "recordId", { unique: false });
          store.createIndex("batchId", "batchId", { unique: false });
        }
        if (!db.objectStoreNames.contains("audits")) {
          const store = db.createObjectStore("audits", { keyPath: "id" });
          store.createIndex("recordId", "recordId", { unique: false });
          store.createIndex("batchId", "batchId", { unique: false });
        }
      };
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error || new Error("无法打开本机数据库"));
    });
  }

  async function withStore(storeName, mode, work) {
    const db = await open();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(storeName, mode);
      const store = tx.objectStore(storeName);
      let result;
      try { result = work(store); } catch (error) { db.close(); reject(error); return; }
      tx.oncomplete = () => { db.close(); resolve(result); };
      tx.onerror = () => { db.close(); reject(tx.error || new Error("本机数据操作失败")); };
      tx.onabort = () => { db.close(); reject(tx.error || new Error("本机数据操作已取消")); };
    });
  }

  async function get(storeName, key) {
    const db = await open();
    try { return await requestResult(db.transaction(storeName, "readonly").objectStore(storeName).get(key)); }
    finally { db.close(); }
  }

  function put(storeName, value) { return withStore(storeName, "readwrite", store => store.put(value)); }

  async function getAll(storeName) {
    const db = await open();
    try { return await requestResult(db.transaction(storeName, "readonly").objectStore(storeName).getAll()); }
    finally { db.close(); }
  }

  async function getByIndex(storeName, indexName, value) {
    const db = await open();
    try {
      const store = db.transaction(storeName, "readonly").objectStore(storeName);
      return await requestResult(store.index(indexName).getAll(IDBKeyRange.only(value)));
    } finally { db.close(); }
  }

  function remove(storeName, key) { return withStore(storeName, "readwrite", store => store.delete(key)); }

  async function getMeta(key, fallback) {
    const row = await get("meta", key);
    return row ? row.value : fallback;
  }

  function setMeta(key, value) { return put("meta", { key, value, updatedAt: new Date().toISOString() }); }

  async function saveMaster(master) {
    await put("masters", master);
    await setMeta("currentMasterVersion", master.version);
  }

  async function getCurrentMaster() {
    const version = await getMeta("currentMasterVersion", "");
    return version ? get("masters", version) : null;
  }

  async function saveBatch(batch) {
    await put("batches", batch);
    if (batch.status === "active") await setMeta("activeBatchId", batch.id);
  }

  async function getActiveBatch() {
    const id = await getMeta("activeBatchId", "");
    if (!id) return null;
    const batch = await get("batches", id);
    return batch && batch.status === "active" ? batch : null;
  }

  function saveRecord(record) { return put("records", record); }
  function getRecord(id) { return get("records", id); }
  function recordsForBatch(batchId) { return getByIndex("records", "batchId", batchId); }
  function savePhoto(photo) { return put("photos", photo); }
  function getPhoto(id) { return get("photos", id); }
  function photosForRecord(recordId) { return getByIndex("photos", "recordId", recordId); }
  function photosForBatch(batchId) { return getByIndex("photos", "batchId", batchId); }
  function deletePhoto(id) { return remove("photos", id); }
  function saveAudit(audit) { return put("audits", audit); }
  function auditsForBatch(batchId) { return getByIndex("audits", "batchId", batchId); }

  async function snapshot() {
    const names = ["meta", "masters", "batches", "records", "photos", "audits"];
    const output = {};
    for (const name of names) output[name] = await getAll(name);
    return output;
  }

  async function restoreSnapshot(data) {
    const names = ["meta", "masters", "batches", "records", "photos", "audits"];
    const db = await open();
    try {
      await new Promise((resolve, reject) => {
        const tx = db.transaction(names, "readwrite");
        names.forEach(name => {
          const store = tx.objectStore(name);
          (data[name] || []).forEach(row => store.put(row));
        });
        tx.oncomplete = resolve;
        tx.onerror = () => reject(tx.error || new Error("恢复失败"));
        tx.onabort = () => reject(tx.error || new Error("恢复已取消"));
      });
    } finally { db.close(); }
  }

  root.FqcDb = {
    open, getMeta, setMeta, saveMaster, getCurrentMaster,
    saveBatch, getActiveBatch, getBatch: id => get("batches", id), listBatches: () => getAll("batches"),
    saveRecord, getRecord, recordsForBatch, listRecords: () => getAll("records"),
    savePhoto, getPhoto, photosForRecord, photosForBatch, deletePhoto,
    saveAudit, auditsForBatch, snapshot, restoreSnapshot
  };
})(window);
