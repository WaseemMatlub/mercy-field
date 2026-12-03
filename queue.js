/* Mercy Appeal field app — the outbox.
   Photos and videos are saved on the phone first (IndexedDB), then sent when there is signal.
   Used by the app page AND the background service worker, so Android can finish sending
   even after the app is closed. Nothing is deleted from the phone until the server confirms. */
(function (root) {
  const DB_NAME = 'ma-field', DB_VERSION = 1;
  // errors the server gives that retrying will not fix: the worker has to act
  const PERMANENT = ['unknown_code', 'wrong_country', 'bad_type', 'too_big', 'empty', 'no_files'];

  function openDb() {
    return new Promise((resolve, reject) => {
      const r = indexedDB.open(DB_NAME, DB_VERSION);
      r.onupgradeneeded = () => {
        const db = r.result;
        db.createObjectStore('jobs', { keyPath: 'id' });            // one "send" from the worker
        const f = db.createObjectStore('files', { keyPath: 'id' });  // each photo/video, with its bytes
        f.createIndex('job', 'job');
        db.createObjectStore('kv');                                  // sign-in, cached codes, history
      };
      r.onsuccess = () => resolve(r.result);
      r.onerror = () => reject(r.error);
    });
  }
  function tx(store, mode, fn) {
    return openDb().then(db => new Promise((resolve, reject) => {
      const t = db.transaction(store, mode), s = t.objectStore(store);
      let out; const req = fn(s);
      if (req) req.onsuccess = () => { out = req.result; };
      t.oncomplete = () => { db.close(); resolve(out); };
      t.onerror = () => { db.close(); reject(t.error); };
      t.onabort = () => { db.close(); reject(t.error || new Error('Storage full or blocked')); };
    }));
  }
  const kvGet = k => tx('kv', 'readonly', s => s.get(k));
  const kvSet = (k, v) => tx('kv', 'readwrite', s => s.put(v, k));
  const all = store => tx(store, 'readonly', s => s.getAll());
  const put = (store, v) => tx(store, 'readwrite', s => s.put(v));
  const del = (store, k) => tx(store, 'readwrite', s => s.delete(k));

  function uid() { return (self.crypto && crypto.randomUUID) ? crypto.randomUUID() : Date.now().toString(36) + Math.random().toString(36).slice(2); }

  /** Save a send on the phone. files: [{blob, name, type, capture}] */
  async function queueSend(code, note, files) {
    const job = { id: uid(), code, note: note || '', createdAt: new Date().toISOString(), state: 'waiting', error: '' };
    // write the files first, then the job, so a crash never leaves a job without its files
    for (const f of files) {
      await put('files', { id: uid(), job: job.id, code, blob: f.blob, name: f.name || 'file', type: f.type, size: f.blob.size,
                           capture: f.capture || 'gallery', state: 'waiting', file_id: '', error: '' });
    }
    await put('jobs', job);
    return job;
  }

  async function base64(blob) {
    const buf = new Uint8Array(await blob.arrayBuffer());
    let s = '';
    for (let i = 0; i < buf.length; i += 0x8000) s += String.fromCharCode.apply(null, buf.subarray(i, i + 0x8000));
    return btoa(s);
  }

  async function call(apiUrl, action, payload) {
    let res;
    try {
      res = await fetch(apiUrl, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' },
                                  body: JSON.stringify({ action, payload }), redirect: 'follow' });
    } catch (e) { const err = new Error('offline'); err.offline = true; throw err; }
    if (!res.ok) { const err = new Error('Server busy (' + res.status + ')'); err.offline = true; throw err; }
    const data = await res.json();
    if (!data.ok) { const err = new Error(data.error || 'Error'); err.code = data.code || ''; err.auth = /sign in again|switched off/i.test(data.error || ''); throw err; }
    return data.data;
  }

  let running = null;
  /** Send everything waiting. Safe to call often; only one run at a time per phone. */
  function processQueue(onProgress) {
    if (running) return running;
    const run = async () => {
      const cfg = await kvGet('config'), session = await kvGet('session');
      if (!cfg || !session) return { sent: 0, waiting: 0, stopped: 'signed-out' };
      const report = p => onProgress && onProgress(p);
      let sentNow = 0;
      const jobs = (await all('jobs')).filter(j => j.state !== 'done').sort((a, b) => a.createdAt.localeCompare(b.createdAt));
      for (const job of jobs) {
        if (job.state === 'error') continue;                         // needs the worker to fix it
        const files = (await all('files')).filter(f => f.job === job.id);
        try {
          for (const f of files) {
            if (f.state === 'sent') continue;
            if (f.state === 'error') throw Object.assign(new Error(f.error), { code: 'file_error' });
            f.state = 'uploading'; await put('files', f); report({ job, file: f });
            try {
              const r = await call(cfg.apiUrl, 'uploadFile', { token: session.token, code: job.code, client_file_id: f.id,
                name: f.name, mime: f.type, base64: await base64(f.blob), capture: f.capture });
              f.state = 'sent'; f.file_id = r.file_id; f.error = ''; await put('files', f); sentNow++; report({ job, file: f });
            } catch (e) {
              f.state = PERMANENT.includes(e.code) ? 'error' : 'waiting'; f.error = e.offline ? '' : e.message; await put('files', f);
              throw e;
            }
          }
          const ids = files.map(f => f.file_id).filter(Boolean);
          const r = await call(cfg.apiUrl, 'submit', { token: session.token, code: job.code, file_ids: ids, note: job.note, client_sub_id: job.id });
          job.state = 'done'; job.doneAt = new Date().toISOString(); job.addedToExisting = !!r.added_to_existing; job.fileCount = files.length;
          await put('jobs', job);
          // the server has everything: free the phone's storage, keep a small record
          for (const f of files) await del('files', f.id);
          report({ job });
        } catch (e) {
          if (e.offline) { report({ offline: true }); break; }       // no signal: stop, try again later
          if (e.auth) { await kvSet('needsLogin', true); report({ auth: true }); break; }
          job.state = 'error'; job.error = e.message; await put('jobs', job); report({ job });
        }
      }
      const left = (await all('jobs')).filter(j => j.state !== 'done');
      return { sent: sentNow, waiting: left.length };
    };
    const go = () => run().finally(() => { running = null; });
    running = (root.navigator && navigator.locks) ? navigator.locks.request('ma-upload', go) : go();
    return running;
  }

  async function outbox() {
    const jobs = await all('jobs'), files = await all('files');
    return jobs.map(j => Object.assign({}, j, { files: files.filter(f => f.job === j.id) }))
               .sort((a, b) => b.createdAt.localeCompare(a.createdAt));
  }
  async function retryJob(id) {               // after the worker fixes something (e.g. removed a too-big file)
    const j = (await all('jobs')).find(x => x.id === id); if (!j) return;
    j.state = 'waiting'; j.error = ''; await put('jobs', j);
  }
  async function removeFile(id) { await del('files', id); }
  async function removeJob(id) {
    for (const f of (await all('files')).filter(f => f.job === id)) await del('files', f.id);
    await del('jobs', id);
  }

  root.MAQueue = { queueSend, processQueue, outbox, retryJob, removeFile, removeJob, kvGet, kvSet, call, uid };
})(typeof self !== 'undefined' ? self : this);
