(function () {
  'use strict';
  const database = 'gylsjqx-quarter-budget-files';
  const roles = new Set(['negotiated', 'ledger', 'budget', 'manualBudget']);
  let queue = Promise.resolve();
  const listeners = new Set();
  let channel = null;
  try { if (typeof BroadcastChannel === 'function') channel = new BroadcastChannel(database + '-changes'); } catch (_) {}
  if (channel) channel.onmessage = event => {
    if (event.data?.type === 'changed') for (const callback of listeners) queueMicrotask(callback);
  };
  function changed(work) {
    return work.then(value => { try { channel?.postMessage({type:'changed'}); } catch (_) {} return value; });
  }
  function failure(code, message) { return Object.assign(new Error(message), {code}); }
  const object = value => value !== null && typeof value === 'object' && !Array.isArray(value);
  const sameFingerprints = (a, b) => object(a) && object(b) && Object.keys(a).length === Object.keys(b).length && Object.keys(a).every(role => roles.has(role) && typeof a[role] === 'string' && a[role] === b[role]);

  function transaction(mode, action) {
    return new Promise((resolve, reject) => {
      const request = indexedDB.open(database, 1);
      let blocked = false;
      request.onupgradeneeded = () => request.result.createObjectStore('files');
      request.onerror = () => reject(request.error || new Error('无法打开文件缓存'));
      request.onblocked = () => { blocked = true; reject(new Error('文件缓存被其他窗口占用')); };
      request.onsuccess = () => {
        const db = request.result;
        if (blocked) { db.close(); return; }
        db.onversionchange = () => db.close();
        try {
          const tx = db.transaction('files', mode);
          let value, actionError;
          const operation = action(tx.objectStore('files'), next => { value = next; }, error => { actionError = error; tx.abort(); });
          if (operation) operation.onsuccess = () => { value = operation.result; };
          tx.oncomplete = () => { db.close(); resolve(value); };
          tx.onerror = tx.onabort = () => { db.close(); reject(actionError || tx.error || new Error('文件缓存操作未完成')); };
        } catch (error) { db.close(); reject(error); }
      };
    });
  }
  function run(mode, action) {
    const next = queue.then(() => transaction(mode, action));
    queue = next.catch(() => {});
    return next;
  }
  function checkRole(role) {
    if (!roles.has(role)) throw new Error('未知文件槽位');
  }
  function state(store, settings) {
    store.put({kind:'settings', value:settings}, '@settings');
  }
  function fileFingerprints(store, complete) {
    const fingerprints = {};
    let pending = roles.size;
    for (const role of roles) {
      const request = store.get(role);
      request.onsuccess = () => {
        if (request.result?.kind === 'file' && request.result.role === role) fingerprints[role] = request.result.value?.fingerprint;
        if (!--pending) complete(fingerprints);
      };
    }
  }
  function guardedState(settings, modifiedRole, write) {
    if (!sameFingerprints(settings?.fingerprints, settings?.fingerprints)) throw failure('CACHE_INVALID_SETTINGS', '文件缓存上下文无效，请重新读取文件后操作。');
    const snapshot = structuredClone(settings), expected = {...snapshot.fingerprints};
    if (modifiedRole) delete expected[modifiedRole];
    return changed(run('readwrite', (store, setValue, abort) => {
      fileFingerprints(store, actual => {
        try {
          if (modifiedRole) delete actual[modifiedRole];
          if (!sameFingerprints(actual, expected)) throw failure('CACHE_STATE_CONFLICT', '其他页面已更换来源文件，请重新读取当前缓存后再操作，现有核对选择未覆盖。');
          write(store);state(store, snapshot);
        } catch (error) { abort(error); }
      });
    }));
  }
  window.QuarterBudgetCache = {
    database,
    async load() {
      const entries = await run('readonly', store => store.getAll());
      const files = {};
      let settings = null;
      for (const entry of entries || []) {
        if (entry?.kind === 'file' && roles.has(entry.role)) files[entry.role] = entry.value;
        else if (entry?.kind === 'settings') settings = entry.value;
      }
      const migrated = Boolean(settings && settings.schema !== 2) || (entries || []).some(entry => entry?.kind === 'file' && ['evidence','existing'].includes(entry.role));
      if (migrated) {
        await changed(run('readwrite', store => { store.delete('evidence'); store.delete('existing'); store.delete('@settings'); }));
        settings = null;
      }
      return {files, settings, migrated};
    },
    async loadState() {
      const entry = await run('readonly', store => store.get('@settings'));
      return entry?.kind === 'settings' ? entry.value : null;
    },
    onChange(callback) {
      if (typeof callback !== 'function') throw new TypeError('缓存通知回调必须是函数');
      listeners.add(callback);
      return () => listeners.delete(callback);
    },
    async loadReviews() {
      const rows = await run('readonly',store => store.getAll(IDBKeyRange.bound('@review:', '@review:\uffff')));
      return new Map(rows.map(row => [row.key,row.value]));
    },
    async updateChoices(settings, patch={}, reviews=new Map()) {
      if (!object(settings) || settings.schema !== 2 || !/^\d{4}-(0[1-9]|1[0-2])$/.test(settings.budgetStartMonth || '') || !sameFingerprints(settings.fingerprints, settings.fingerprints)) throw failure('CACHE_INVALID_SETTINGS', '核对上下文无效，请重新读取文件后操作。');
      if (!object(patch) || Object.keys(patch).some(key => !['decisions','matches'].includes(key)) || ['decisions','matches'].some(key => patch[key] !== undefined && !object(patch[key]))) throw failure('CACHE_INVALID_PATCH', '核对选择格式无效。');
      for (const [id, choice] of Object.entries(patch.decisions || {})) if (!id || choice !== null && (!object(choice) || choice.excluded !== undefined && !['','是','否'].includes(choice.excluded) || choice.reason !== undefined && typeof choice.reason !== 'string' || choice.estimatedPaymentDate !== undefined && typeof choice.estimatedPaymentDate !== 'string')) throw failure('CACHE_INVALID_PATCH', '保留或剔除选择格式无效。');
      for (const [id, value] of Object.entries(patch.matches || {})) if (!id || value !== null && typeof value !== 'string') throw failure('CACHE_INVALID_PATCH', '付款依据选择格式无效。');
      const baseline = structuredClone(settings), changes = structuredClone(patch);
      return changed(run('readwrite', (store, setValue, abort) => {
        let cached, actualFingerprints, pending = 2;
        function complete() {
          if (--pending) return;
          try {
            if (!sameFingerprints(actualFingerprints, baseline.fingerprints) || cached && (cached.kind !== 'settings' || cached.value?.schema !== baseline.schema || cached.value.budgetStartMonth !== baseline.budgetStartMonth || !sameFingerprints(cached.value.fingerprints, baseline.fingerprints))) throw failure('CACHE_STATE_CONFLICT', '其他页面已更换来源文件或预算月份，请重新读取当前缓存后再核对。');
            const merged = structuredClone(cached ? cached.value : baseline);
            for (const key of ['decisions','matches']) {
              const entries = new Map(Object.entries(merged[key] || {}));
              for (const [id, choice] of Object.entries(changes[key] || {})) { if (choice === null) entries.delete(id); else entries.set(id, choice); }
              merged[key] = Object.fromEntries(entries);
            }
            for (const [key,value] of reviews) store.put({kind:'review',key,value},'@review:'+key);
            state(store, merged);setValue(merged);
          } catch (error) { abort(error); }
        }
        const request = store.get('@settings');
        request.onsuccess = () => { cached = request.result;complete(); };
        fileFingerprints(store, actual => { actualFingerprints = actual;complete(); });
      }));
    },
    saveFile(role, file, settings) {
      checkRole(role);
      const entry = {...file};
      if (typeof entry.fingerprint !== 'string' || settings?.fingerprints?.[role] !== entry.fingerprint) throw failure('CACHE_INVALID_SETTINGS', '文件指纹与当前核对上下文不一致，请重新读取文件。');
      return guardedState(settings, role, store => store.put({kind:'file', role, value:entry}, role));
    },
    removeFile(role, settings) {
      checkRole(role);
      if (Object.hasOwn(settings?.fingerprints || {}, role)) throw failure('CACHE_INVALID_SETTINGS', '移除文件后的缓存上下文无效，请重新读取文件。');
      return guardedState(settings, role, store => store.delete(role));
    },
    saveState(settings) { return guardedState(settings, null, () => {}); },
    clear() { return changed(run('readwrite', store => store.clear())); }
  };
})();
