/**
 * Mercy Appeal field evidence — server (Google Apps Script, runs in the Mercy Appeal Google account).
 * Data: the Google Sheet this script belongs to. Files: a Drive folder (one folder per ID code).
 * Emails: sent from this Google account's Gmail.
 *
 *   <web app link>?page=admin  -> Mercy Appeal admin page
 *   POST <web app link>        -> API used by the offline field worker app
 */

var SHEETS = {
  Workers:     ['worker_id', 'name', 'pin', 'countries', 'active', 'created_at'],
  Admins:      ['admin_id', 'name', 'pin', 'active', 'created_at'],
  Codes:       ['code', 'type', 'kind', 'country', 'location', 'placard', 'notes_for_worker', 'donor_count',
                'status', 'created_at', 'created_by', 'updated_at'],
  Donors:      ['code', 'name', 'email', 'placard', 'added_at'],
  Submissions: ['sub_id', 'client_sub_id', 'code', 'worker_id', 'worker_name', 'submitted_at', 'updated_at', 'note',
                'file_ids', 'extra', 'status', 'reviewed_by', 'reviewed_at', 'review_note'],
  Files:       ['file_id', 'client_file_id', 'code', 'sub_id', 'worker_id', 'name', 'mime', 'size', 'sha256',
                'drive_id', 'capture', 'uploaded_at'],
  Emails:      ['email_id', 'sub_id', 'code', 'to', 'donor_name', 'status', 'attempts', 'error', 'sent_at', 'created_at'],
  Settings:    ['key', 'value', 'notes'],
  Log:         ['time', 'who', 'role', 'action', 'ref', 'detail']
};
var MAX_SEND_ATTEMPTS = 3;

// ---------------------------------------------------------------- setup

/** Run once from the script editor. Safe to run again. */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var props = PropertiesService.getScriptProperties();
  props.setProperty('SHEET_ID', ss.getId());
  if (!props.getProperty('SECRET')) props.setProperty('SECRET', Utilities.getUuid() + Utilities.getUuid());
  Object.keys(SHEETS).forEach(function (name) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, SHEETS[name].length).setValues([SHEETS[name]]).setFontWeight('bold');
      sh.getRange('A:Z').setNumberFormat('@');
      sh.setFrozenRows(1);
    }
  });
  var first = ss.getSheetByName('Sheet1');
  if (first && first.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(first);
  if (!props.getProperty('FOLDER_ID')) props.setProperty('FOLDER_ID', DriveApp.createFolder('Mercy Appeal - Field evidence').getId());
  if (!table_('Admins').rows.length) {
    var pin = randomPin_();
    append_('Admins', { admin_id: 'ADM-1', name: 'Admin', pin: pin, active: 'yes', created_at: now_() });
    Logger.log('First admin created. Name: Admin   PIN: ' + pin + '   (change it in the Admins sheet)');
  }
  if (!table_('Settings').rows.length) {
    Object.keys(TYPES).forEach(function (t) {
      append_('Settings', { key: 'continue_after_' + t, value: t === 'WP' ? '489' : '0',
        notes: 'Last ' + TYPES[t].name + ' number used before this app (new codes start one above)' });
    });
    append_('Settings', { key: 'reply_to', value: '', notes: 'Optional reply-to address for donor emails' });
  }
  ScriptApp.getProjectTriggers().forEach(function (tr) { if (tr.getHandlerFunction() === 'processQueue') ScriptApp.deleteTrigger(tr); });
  ScriptApp.newTrigger('processQueue').timeBased().everyHours(1).create();
  Logger.log('Setup complete.');
}

// ---------------------------------------------------------------- entry points

function doGet(e) {
  if (e && e.parameter && e.parameter.page === 'admin') {
    return HtmlService.createHtmlOutputFromFile('Admin').setTitle('Mercy Appeal - Admin')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  return ContentService.createTextOutput(JSON.stringify({ ok: true, app: 'Mercy Appeal field API' }))
    .setMimeType(ContentService.MimeType.JSON);
}

/** The offline field app sends {action, payload} as text/plain JSON (no CORS pre-flight needed). */
function doPost(e) {
  var body = {};
  try { body = JSON.parse(e && e.postData && e.postData.contents || '{}'); } catch (err) { body = {}; }
  var res = WORKER_ACTIONS.indexOf(body.action) >= 0 ? api(body.action, body.payload)
          : { ok: false, error: 'Unknown action' };
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}
var WORKER_ACTIONS = ['workerLogin', 'workerCodes', 'checkCode', 'uploadFile', 'submit', 'mySubmissions'];

/** Single dispatcher for the admin page (google.script.run.api) and the field app (doPost). */
function api(action, payload) {
  payload = payload || {};
  try {
    var fn = ACTIONS[action];
    if (!fn) throw new UserError('Unknown action');
    var who = null;
    if (fn.role) {
      who = readToken(payload.token, hmac_, Date.now());
      if (!who || who.r !== fn.role) throw new UserError('Please sign in again');
      if (!stillActive_(who)) throw new UserError('This account has been switched off. Contact Mercy Appeal.');
    }
    return { ok: true, data: fn.run(payload, who) };
  } catch (err) {
    if (err instanceof UserError) return { ok: false, error: err.message, code: err.code || '' };
    console.error(action, err && err.stack || err);
    return { ok: false, error: 'Something went wrong on the server. Please try again.', code: 'server' };
  }
}
function UserError(message, code) { this.message = message; this.code = code; this.name = 'UserError'; }
UserError.prototype = Object.create(Error.prototype);

var ACTIONS = {
  workerLogin: { run: function (p) { return login_('Workers', 'w', p); } },
  adminLogin:  { run: function (p) { return login_('Admins', 'a', p); } },

  // ---- field worker. Never returns donor names or emails (only the "name to show" for single projects).
  workerCodes: { role: 'w', run: function (p, who) {
    var allowed = workerCountries_(who.id), subs = table_('Submissions').rows, files = table_('Files').rows;
    return table_('Codes').rows.filter(function (c) {
      return !allowed.length || allowed.indexOf(String(c.country).toLowerCase()) >= 0;
    }).map(function (c) { return publicCode_(c, subs, files); });
  }},
  checkCode: { role: 'w', run: function (p, who) {
    var c = codeRow_(p.code);
    if (!c) throw new UserError('No project found with that ID code. Check the code and try again.', 'unknown_code');
    var allowed = workerCountries_(who.id);
    if (allowed.length && allowed.indexOf(String(c.country).toLowerCase()) < 0) throw new UserError('This ID code is not for your country.', 'wrong_country');
    return publicCode_(c, table_('Submissions').rows, table_('Files').rows);
  }},
  uploadFile: { role: 'w', run: function (p, who) { return uploadFile_(p, who); } },
  submit:     { role: 'w', run: function (p, who) { return submit_(p, who); } },
  mySubmissions: { role: 'w', run: function (p, who) {
    var subs = table_('Submissions').rows.filter(function (s) { return s.worker_id === who.id; });
    var byCode = {};
    subs.forEach(function (s) {
      var b = byCode[s.code] || (byCode[s.code] = { code: s.code, files: 0, last_at: '', status: '', review_note: '' });
      b.files += s.file_ids ? s.file_ids.split(',').length : 0;
      if (String(s.submitted_at) > b.last_at) { b.last_at = String(s.submitted_at); b.status = workerStatus_(s.status); b.review_note = s.status === 'rejected' ? s.review_note : ''; }
    });
    return Object.keys(byCode).map(function (k) { return byCode[k]; }).sort(function (a, b) { return b.last_at.localeCompare(a.last_at); });
  }},

  // ---- admin
  adminOverview: { role: 'a', run: function () {
    var files = table_('Files').rows, donors = table_('Donors').rows, emails = table_('Emails').rows;
    var subs = table_('Submissions').rows.sort(function (a, b) { return String(b.submitted_at).localeCompare(String(a.submitted_at)); });
    return {
      types: Object.keys(TYPES).map(function (k) { return { code: k, name: TYPES[k].name, kind: TYPES[k].kind, country: TYPES[k].country }; }),
      codes: table_('Codes').rows.map(function (c) {
        var o = strip_(c); o.donors = donors.filter(function (d) { return d.code === c.code; }).map(strip_); return o;
      }),
      submissions: subs.slice(0, 400).map(function (s) {
        var o = strip_(s);
        o.files = files.filter(function (f) { return f.sub_id === s.sub_id; }).map(function (f) {
          return { file_id: f.file_id, name: f.name, mime: f.mime, size: Number(f.size), capture: f.capture, uploaded_at: f.uploaded_at,
                   download_url: 'https://drive.google.com/uc?export=download&id=' + f.drive_id,
                   view_url: 'https://drive.google.com/file/d/' + f.drive_id + '/view' };
        });
        o.emails = emails.filter(function (m) { return m.sub_id === s.sub_id; }).map(strip_);
        return o;
      }),
      folder_url: 'https://drive.google.com/drive/folders/' + PropertiesService.getScriptProperties().getProperty('FOLDER_ID'),
      quotaLeft: MailApp.getRemainingDailyQuota()
    };
  }},
  thumbnail: { role: 'a', run: function (p) {
    var blob = DriveApp.getFileById(fileRow_(p.file_id).drive_id).getThumbnail();
    return blob ? 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes()) : '';
  }},
  fileData: { role: 'a', run: function (p) {
    var f = fileRow_(p.file_id);
    return 'data:' + f.mime + ';base64,' + Utilities.base64Encode(DriveApp.getFileById(f.drive_id).getBlob().getBytes());
  }},
  // "Download all": the project's Drive folder (in Drive: right-click the folder > Download gives a zip)
  codeFolder: { role: 'a', run: function (p) {
    var code = normaliseCode(p.code);
    if (!codeRow_(code)) throw new UserError('Unknown ID code');
    return 'https://drive.google.com/drive/folders/' + codeFolder_(code).getId();
  }},
  createCodes: { role: 'a', run: function (p, who) { return createCodes_(p, who); } },
  updateDonor: { role: 'a', run: function (p, who) {
    var d = table_('Donors').rows.filter(function (x) { return x.code === normaliseCode(p.code) && x.email === p.old_email && x.name === p.name; })[0];
    if (!d) throw new UserError('Donor not found');
    var email = String(p.email || '').trim().toLowerCase();
    if (email && !isEmail(email)) throw new UserError('That email address does not look right');
    update_('Donors', d, { email: email });
    log_(who, 'donor.email_changed', d.code, { name: d.name, from: p.old_email, to: email });
    // queued or failed emails to the old address move to the new one
    table_('Emails').rows.filter(function (m) { return m.code === d.code && m.to === (p.old_email || '') && m.status !== 'sent'; })
      .forEach(function (m) { update_('Emails', m, { to: email, status: 'queued', attempts: '0', error: '' }); });
    return { ok: true };
  }},
  review: { role: 'a', run: function (p, who) { return review_(p, who); } },
  resend: { role: 'a', run: function (p, who) {
    var s = subRow_(p.sub_id);
    if (!s || ['sent', 'failed', 'queued'].indexOf(s.status) < 0) throw new UserError('Only approved submissions can be emailed');
    if (s.status === 'sent') {
      if (!String(p.reason || '').trim()) throw new UserError('Give a reason for sending again');
      table_('Emails').rows.filter(function (m) { return m.sub_id === s.sub_id; })
        .forEach(function (m) { update_('Emails', m, { status: 'queued', attempts: '0', error: '' }); });
    } else {
      table_('Emails').rows.filter(function (m) { return m.sub_id === s.sub_id && m.status !== 'sent'; })
        .forEach(function (m) { update_('Emails', m, { status: 'queued', attempts: '0' }); });
    }
    log_(who, 'email.resend', s.sub_id, { reason: p.reason || '' });
    return sendForSubmission_(subRow_(s.sub_id), who);
  }}
};

// ---------------------------------------------------------------- sign-in

function login_(sheet, role, p) {
  var name = String(p.name || '').trim().toLowerCase(), pin = String(p.pin || '').trim();
  if (!name || !pin) throw new UserError('Enter your name and PIN');
  var cache = CacheService.getScriptCache(), key = 'fail:' + role + ':' + name, fails = Number(cache.get(key) || 0);
  if (fails >= 5) throw new UserError('Too many wrong attempts. Wait 15 minutes and try again.');
  var row = table_(sheet).rows.filter(function (r) {
    return String(r.name).trim().toLowerCase() === name && String(r.pin).trim() === pin && String(r.active).toLowerCase() === 'yes';
  })[0];
  if (!row) { cache.put(key, String(fails + 1), 900); log_({ n: name, r: role }, 'auth.failed', '', {}); throw new UserError('Name or PIN not recognised'); }
  cache.remove(key);
  var who = { id: row.worker_id || row.admin_id, n: row.name, r: role, exp: Date.now() + (role === 'w' ? 90 : 1) * 86400000 };
  log_(who, 'auth.login', '', {});
  return { token: makeToken(who, hmac_), name: row.name, countries: row.countries || '' };
}
function stillActive_(who) {
  var sheet = who.r === 'w' ? 'Workers' : 'Admins', col = who.r === 'w' ? 'worker_id' : 'admin_id';
  return table_(sheet).rows.some(function (r) { return r[col] === who.id && String(r.active).toLowerCase() === 'yes'; });
}
function workerCountries_(id) {
  var w = table_('Workers').rows.filter(function (r) { return r.worker_id === id; })[0];
  return String(w && w.countries || '').split(',').map(function (s) { return s.trim().toLowerCase(); }).filter(Boolean);
}

// ---------------------------------------------------------------- codes

function createCodes_(p, who) {
  var t = TYPES[p.type];
  var base = { type: p.type, country: String(p.country || '').trim(), location: String(p.location || '').trim(),
               notes_for_worker: String(p.notes_for_worker || '').trim() };
  var errs = validateCodeInput(base);
  if (errs.length) throw new UserError(errs.join('\n'));
  var donors;
  if (p.bulk) {
    var parsed = parseBulkLines(p.bulk);
    if (parsed.errors.length) throw new UserError(parsed.errors.join('\n'));
    donors = parsed.rows;
  } else {
    donors = [{ donor_name: String(p.donor_name || '').trim(), donor_email: String(p.donor_email || '').trim().toLowerCase(), placard: String(p.placard || '').trim() }];
  }
  donors = donors.filter(function (d) { return d.donor_name; });
  if (!donors.length) throw new UserError('Add at least one donor');
  donors.forEach(function (d) {
    if (d.donor_email && !isEmail(d.donor_email)) throw new UserError('Email does not look right: ' + d.donor_email);
    if (!d.placard) d.placard = d.donor_name;
  });
  // single projects: one ID code per donor. group projects: one ID code, every donor on it.
  var groups = t.kind === 'group' ? [donors] : donors.map(function (d) { return [d]; });
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var existing = table_('Codes').rows.map(function (c) { return c.code; });
    var n = nextCodeNumber(existing, base.type, settingValue_('continue_after_' + base.type));
    return groups.map(function (list) {
      var code = formatCode(base.type, n++);
      append_('Codes', Object.assign({}, base, { code: code, kind: t.kind, placard: t.kind === 'single' ? list[0].placard : '',
        donor_count: String(list.length), status: 'open', created_at: now_(), created_by: who.n, updated_at: now_() }));
      list.forEach(function (d) { append_('Donors', { code: code, name: d.donor_name, email: d.donor_email, placard: d.placard, added_at: now_() }); });
      log_(who, 'code.created', code, { donors: list.length, country: base.country });
      return { code: code, type: base.type, kind: t.kind, location: base.location, country: base.country,
               placard: t.kind === 'single' ? list[0].placard : '', donors: list.map(function (d) { return d.donor_name; }) };
    });
  } finally { lock.releaseLock(); }
}

function publicCode_(c, subs, files) {
  var mine = subs.filter(function (s) { return s.code === c.code; }).sort(function (a, b) { return String(b.submitted_at).localeCompare(String(a.submitted_at)); });
  var sentFiles = files.filter(function (f) { return f.code === c.code && f.sub_id && mine.some(function (s) { return s.sub_id === f.sub_id && s.status !== 'rejected'; }); }).length;
  return { code: c.code, type: c.type, type_name: (TYPES[c.type] || TYPES.OTH).name, kind: c.kind, country: c.country,
           location: c.location, placard: c.kind === 'single' ? c.placard : '', donor_count: Number(c.donor_count || 0),
           notes: c.notes_for_worker, status: c.status, files_sent: sentFiles,
           last_sent_at: mine[0] ? mine[0].submitted_at : '',
           review_note: mine[0] && mine[0].status === 'rejected' ? mine[0].review_note : '' };
}

// ---------------------------------------------------------------- uploads (always allowed: workers can add more at any time)

function uploadFile_(p, who) {
  var code = normaliseCode(p.code), c = codeRow_(code);
  if (!c) throw new UserError('No project found with ID code ' + (code || p.code) + '. Check the code.', 'unknown_code');
  if (!/^(image|video)\//.test(String(p.mime))) throw new UserError('Only photos and videos can be uploaded', 'bad_type');
  if (!p.client_file_id) throw new UserError('Missing upload ID');
  var files = table_('Files');
  var again = files.rows.filter(function (f) { return f.client_file_id === p.client_file_id && f.worker_id === who.id; })[0];
  if (again) return { file_id: again.file_id, duplicate: true };
  var bytes = Utilities.base64Decode(String(p.base64 || ''));
  if (!bytes.length) throw new UserError('The file was empty', 'empty');
  if (bytes.length > MAX_FILE_BYTES) throw new UserError('This file is too big (over 20 MB). Record a shorter video.', 'too_big');
  var sha = hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes));
  var rejected = table_('Submissions').rows.filter(function (s) { return s.status === 'rejected'; }).map(function (s) { return s.sub_id; });
  var same = files.rows.filter(function (f) { return f.code === code && f.sha256 === sha && rejected.indexOf(f.sub_id) < 0; })[0];
  if (same) return { file_id: same.file_id, duplicate: true };
  var safeName = String(p.name || 'file').replace(/[^\w.\- ]+/g, '_').slice(0, 80);
  var mime = /^video\/(quicktime|x-m4v)$/.test(p.mime) ? 'video/mp4' : p.mime;    // iPhone .mov plays as MP4
  var driveFile = codeFolder_(code).createFile(Utilities.newBlob(bytes, mime, code + '_' + safeName));
  var row = { file_id: 'F-' + Utilities.getUuid().slice(0, 8), client_file_id: p.client_file_id, code: code, sub_id: '',
              worker_id: who.id, name: safeName, mime: mime, size: String(bytes.length), sha256: sha,
              drive_id: driveFile.getId(), capture: p.capture === 'camera' ? 'camera' : 'gallery', uploaded_at: now_() };
  append_('Files', row);
  return { file_id: row.file_id, duplicate: false };
}

function submit_(p, who) {
  var code = normaliseCode(p.code);
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var subs = table_('Submissions').rows;
    var again = subs.filter(function (s) { return s.client_sub_id === p.client_sub_id && s.worker_id === who.id; })[0];
    if (again) return { sub_id: again.sub_id, duplicate: true, added_to_existing: false };
    var c = codeRow_(code);
    if (!c) throw new UserError('No project found with ID code ' + code, 'unknown_code');
    var wanted = (p.file_ids || []).map(String);
    var mine = table_('Files').rows.filter(function (f) { return wanted.indexOf(f.file_id) >= 0 && f.worker_id === who.id && f.code === code && !f.sub_id; });
    if (!mine.length) {
      // every file was already part of a submission (e.g. a retry after the reply was lost): nothing new to add
      var already = table_('Files').rows.some(function (f) { return wanted.indexOf(f.file_id) >= 0 && f.sub_id; });
      if (already) return { sub_id: '', duplicate: true, added_to_existing: false };
      throw new UserError('Add at least one photo or video', 'no_files');
    }
    var ids = mine.map(function (f) { return f.file_id; });
    var latest = subs.filter(function (s) { return s.code === code; }).sort(function (a, b) { return String(b.submitted_at).localeCompare(String(a.submitted_at)); })[0];
    var subId, added = false;
    if (latest && latest.status === 'pending' && latest.worker_id === who.id) {
      // still waiting for review: add to the same submission
      subId = latest.sub_id; added = true;
      update_('Submissions', latest, { file_ids: [latest.file_ids, ids.join(',')].filter(Boolean).join(','), updated_at: now_(),
        note: [latest.note, String(p.note || '').slice(0, 1000)].filter(Boolean).join('\n'), client_sub_id: latest.client_sub_id + ' ' + p.client_sub_id });
    } else {
      subId = 'S-' + Utilities.getUuid().slice(0, 8);
      var extra = !!(latest && ['approved', 'sent', 'failed', 'queued'].indexOf(latest.status) >= 0);
      append_('Submissions', { sub_id: subId, client_sub_id: p.client_sub_id, code: code, worker_id: who.id, worker_name: who.n,
        submitted_at: now_(), note: String(p.note || '').slice(0, 1000), file_ids: ids.join(','), extra: extra ? 'yes' : '', status: 'pending' });
    }
    mine.forEach(function (f) { update_('Files', f, { sub_id: subId }); });
    update_('Codes', c, { status: 'submitted', updated_at: now_() });
    log_(who, added ? 'submission.files_added' : 'submission.created', subId, { code: code, files: mine.length });
    return { sub_id: subId, duplicate: false, added_to_existing: added, files: mine.length };
  } finally { lock.releaseLock(); }
}

// ---------------------------------------------------------------- review and email

function review_(p, who) {
  var s = subRow_(p.sub_id);
  if (!s) throw new UserError('Unknown submission');
  if (s.status !== 'pending') throw new UserError('This submission has already been reviewed');
  var c = codeRow_(s.code);
  if (p.decision === 'reject') {
    var reason = String(p.reason || '').trim();
    if (!reason) throw new UserError('Write what the worker needs to fix');
    update_('Submissions', s, { status: 'rejected', reviewed_by: who.n, reviewed_at: now_(), review_note: reason });
    update_('Codes', c, { status: 'rejected', updated_at: now_() });
    log_(who, 'submission.rejected', s.sub_id, { code: s.code, reason: reason });
    return { status: 'rejected' };
  }
  if (p.decision === 'approve_quiet') {
    if (s.extra !== 'yes') throw new UserError('Only extra files can be approved without emailing');
    update_('Submissions', s, { status: 'approved', reviewed_by: who.n, reviewed_at: now_(), review_note: 'Approved without email' });
    var emailedBefore = table_('Submissions').rows.some(function (x) { return x.code === s.code && x.status === 'sent'; });
    update_('Codes', c, { status: emailedBefore ? 'sent' : 'approved', updated_at: now_() });
    log_(who, 'submission.approved_quiet', s.sub_id, { code: s.code });
    return { status: 'approved' };
  }
  if (p.decision !== 'approve') throw new UserError('Unknown decision');
  update_('Submissions', s, { status: 'approved', reviewed_by: who.n, reviewed_at: now_() });
  update_('Codes', c, { status: 'approved', updated_at: now_() });
  log_(who, 'submission.approved', s.sub_id, { code: s.code });
  // one email row per donor, so each donor is retried on their own and nobody is emailed twice
  table_('Donors').rows.filter(function (d) { return d.code === s.code; }).forEach(function (d) {
    append_('Emails', { email_id: 'E-' + Utilities.getUuid().slice(0, 8), sub_id: s.sub_id, code: s.code, to: d.email, donor_name: d.name,
      status: d.email ? 'queued' : 'failed', attempts: '0', error: d.email ? '' : 'No email address for this donor', created_at: now_() });
  });
  return sendForSubmission_(subRow_(s.sub_id), who);
}

/** Sends every queued email for one submission. A failed email never undoes the approval. */
function sendForSubmission_(s, who) {
  var c = codeRow_(s.code);
  var rows = table_('Emails').rows.filter(function (m) { return m.sub_id === s.sub_id; });
  var queued = rows.filter(function (m) { return m.status === 'queued'; });
  if (queued.length) {
    var files = table_('Files').rows.filter(function (f) { return f.sub_id === s.sub_id; }).map(function (f) {
      return { file_id: f.file_id, name: f.name, mime: f.mime, size: Number(f.size), uploaded_at: f.uploaded_at, drive_id: f.drive_id };
    });
    var plan = planEmailFiles(files);
    var donors = table_('Donors').rows.filter(function (d) { return d.code === s.code; });
    var prepared = null;
    queued.forEach(function (m) {
      if (MailApp.getRemainingDailyQuota() < 1) { update_('Emails', m, { error: "Today's email limit reached; it will send automatically." }); return; }
      var attempts = Number(m.attempts || 0) + 1;
      try {
        if (!prepared) prepared = prepareMedia_(plan);
        var donor = donors.filter(function (d) { return d.email === m.to; })[0] || { name: m.donor_name, email: m.to, placard: '' };
        var mail = buildEmail(c, donor, plan, { extra: s.extra === 'yes', dateText: Utilities.formatDate(new Date(), 'Europe/London', 'd MMMM yyyy') });
        var options = { htmlBody: mail.html, name: 'Mercy Appeal', inlineImages: prepared.inlineImages, attachments: prepared.attachments };
        var replyTo = settingValue_('reply_to');
        if (replyTo && isEmail(replyTo)) options.replyTo = replyTo;
        GmailApp.sendEmail(m.to, mail.subject, mail.plain, options);
        update_('Emails', m, { status: 'sent', sent_at: now_(), error: '', attempts: String(attempts) });
        log_(who, 'email.sent', s.sub_id, { to: m.to, attached: plan.inline.length + plan.attach.length, linked: plan.link.length });
      } catch (err) {
        var msg = String(err && err.message || err).slice(0, 300);
        update_('Emails', m, { status: attempts >= MAX_SEND_ATTEMPTS ? 'failed' : 'queued', error: msg, attempts: String(attempts) });
        log_(who, 'email.error', s.sub_id, { to: m.to, error: msg, attempt: attempts });
      }
    });
  }
  rows = table_('Emails').rows.filter(function (m) { return m.sub_id === s.sub_id; });
  var status = !rows.length ? 'failed' : rows.every(function (m) { return m.status === 'sent'; }) ? 'sent'
             : rows.some(function (m) { return m.status === 'queued'; }) ? 'queued' : 'failed';
  update_('Submissions', s, { status: status });
  if (status === 'sent') update_('Codes', c, { status: 'sent', updated_at: now_() });
  return { status: status, sent: rows.filter(function (m) { return m.status === 'sent'; }).map(function (m) { return m.to; }),
           problems: rows.filter(function (m) { return m.status !== 'sent'; }).map(function (m) { return { to: m.to || m.donor_name, error: m.error }; }) };
}

function prepareMedia_(plan) {
  plan.link.forEach(function (f) {
    var df = DriveApp.getFileById(f.drive_id);
    df.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    f.share_url = df.getUrl();
  });
  var inlineImages = { logo: Utilities.newBlob(Utilities.base64Decode(LOGO_PNG_BASE64), 'image/png', 'logo.png') };
  plan.inline.forEach(function (f, i) { inlineImages['photo' + (i + 1)] = DriveApp.getFileById(f.drive_id).getBlob(); });
  var attachments = plan.inline.concat(plan.attach).map(function (f) { return DriveApp.getFileById(f.drive_id).getBlob().setName(f.name); });
  return { inlineImages: inlineImages, attachments: attachments };
}

/** Hourly: sends anything queued (daily limit reached, or a temporary Gmail error). */
function processQueue() {
  var system = { id: 'system', n: 'Email queue', r: 'system' };
  var subIds = {};
  table_('Emails').rows.filter(function (m) { return m.status === 'queued'; }).forEach(function (m) { subIds[m.sub_id] = true; });
  Object.keys(subIds).forEach(function (id) { if (MailApp.getRemainingDailyQuota() > 0) sendForSubmission_(subRow_(id), system); });
}

// ---------------------------------------------------------------- sheet helpers

function ss_() {
  var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}
function table_(name) {
  var sh = ss_().getSheetByName(name), values = sh.getDataRange().getValues(), header = values[0];
  var rows = values.slice(1).map(function (r, i) {
    var o = { _row: i + 2 };
    header.forEach(function (k, j) { o[k] = r[j] === null || r[j] === undefined ? '' : String(r[j]); });
    return o;
  }).filter(function (o) { return header.some(function (k) { return o[k] !== ''; }); });
  return { sheet: sh, header: header, rows: rows };
}
function append_(name, obj) {
  ss_().getSheetByName(name).appendRow(SHEETS[name].map(function (k) { return obj[k] === undefined || obj[k] === null ? '' : String(obj[k]); }));
}
function update_(name, rowObj, changes) {
  var sh = ss_().getSheetByName(name);
  Object.keys(changes).forEach(function (k) {
    var col = SHEETS[name].indexOf(k) + 1;
    if (col > 0) { sh.getRange(rowObj._row, col).setValue(String(changes[k])); rowObj[k] = String(changes[k]); }
  });
}
function codeRow_(code) { var n = normaliseCode(code); return n ? table_('Codes').rows.filter(function (c) { return c.code === n; })[0] || null : null; }
function subRow_(id) { return table_('Submissions').rows.filter(function (s) { return s.sub_id === id; })[0] || null; }
function fileRow_(id) { var f = table_('Files').rows.filter(function (x) { return x.file_id === id; })[0]; if (!f) throw new UserError('File not found'); return f; }
function settingValue_(key) { var r = table_('Settings').rows.filter(function (s) { return s.key === key; })[0]; return r ? r.value : ''; }
function codeFolder_(code) {
  var root = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER_ID')), it = root.getFoldersByName(code);
  return it.hasNext() ? it.next() : root.createFolder(code);
}
function log_(who, action, ref, detail) {
  append_('Log', { time: now_(), who: who && who.n || '', role: who && who.r || '', action: action, ref: ref || '', detail: JSON.stringify(detail || {}) });
}
function workerStatus_(s) { return { pending: 'waiting', approved: 'approved', sent: 'approved', queued: 'approved', failed: 'approved', rejected: 'redo' }[s] || s; }
function strip_(o) { var c = {}; Object.keys(o).forEach(function (k) { if (k !== '_row') c[k] = o[k]; }); return c; }
function now_() { return new Date().toISOString(); }
function hex_(bytes) { return bytes.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join(''); }
function randomPin_() { return String(100000 + Math.floor(Math.random() * 900000)); }
function hmac_(s) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(s, PropertiesService.getScriptProperties().getProperty('SECRET'))); }
