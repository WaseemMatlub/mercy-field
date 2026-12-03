/**
 * Mercy Appeal field evidence app — core rules (no Google services used here,
 * so these functions can be tested outside Google).
 */

var PREFIX = 'MA';

// Mercy Appeal's projects (from mercyappeal.org). Add a new one here and it appears everywhere.
// kind 'single' = one donor per ID code (their name on the sign); 'group' = one distribution, many donors.
var TYPES = {
  WP:  { name: 'Clean water pump', kind: 'single', country: 'Pakistan',
         subject: 'Your water pump in {loc} is complete',
         sentence: 'the water hand pump you sponsored in {loc} has been installed and is now working, bringing clean water to the community.' },
  UGS: { name: "Sheep sacrifice in someone's name - Uganda", kind: 'single', country: 'Uganda',
         subject: 'Your sheep sacrifice in {loc} has been carried out',
         sentence: 'the sheep sacrifice in your chosen name has been carried out in {loc}, and the meat has been shared with families in need.' },
  QRB: { name: 'Qurbani', kind: 'single', country: 'Senegal',
         subject: 'Your qurbani in {loc} has been carried out',
         sentence: 'your qurbani in {loc} has been carried out, and the meat has been shared with families in need.' },
  MAD: { name: 'Madrassa', kind: 'single', country: 'Ivory Coast',
         subject: 'Your madrassa project in {loc} is complete',
         sentence: 'the madrassa project you supported in {loc} has been completed, giving children a place to learn.' },
  UGF: { name: 'Feed two villages - Uganda', kind: 'group', country: 'Uganda',
         subject: 'Your food aid in {loc} has been delivered',
         sentence: 'the food you helped provide has been given out to two villages in {loc}.' },
  JHL: { name: 'Monthly food aid - Jhelum', kind: 'group', country: 'Pakistan',
         subject: 'Your monthly food aid in {loc} has been delivered',
         sentence: "this month's food aid in {loc} has been given out to families in need." },
  FFP: { name: 'Family food parcels - Pakistan & Azad Kashmir', kind: 'group', country: 'Pakistan',
         subject: 'Your food parcels in {loc} have been delivered',
         sentence: 'the food parcels you sponsored have been given out to families in {loc}.' },
  MOR: { name: 'Relief for vulnerable families - Morocco', kind: 'group', country: 'Morocco',
         subject: 'Your relief for families in {loc} has been delivered',
         sentence: 'the relief you supported has reached vulnerable families in {loc}.' },
  SND: { name: 'Food aid - students in Sindh', kind: 'group', country: 'Pakistan',
         subject: 'Your food aid for students in {loc} has been delivered',
         sentence: 'the food aid you supported has reached students in {loc}.' },
  KPK: { name: 'Food aid - Peshawar & KPK', kind: 'group', country: 'Pakistan',
         subject: 'Your food aid in {loc} has been delivered',
         sentence: 'the food aid you supported has been given out to families in {loc}.' },
  OTH: { name: 'Other project', kind: 'single', country: '',
         subject: 'Your project in {loc} is complete',
         sentence: 'the project you supported in {loc} has been completed.' }
};

var MAX_FILE_BYTES = 20 * 1024 * 1024;        // per uploaded file
var MAX_ATTACH_BYTES = 23 * 1024 * 1024;      // per email (Google's limit is 25 MB; leave headroom)
var CODE_STATUSES = ['open', 'submitted', 'rejected', 'approved', 'sent'];

/** 'MA-QRB-0012' style. Numbers are never truncated. */
function formatCode(type, n) {
  var s = String(n);
  while (s.length < 4) s = '0' + s;
  return PREFIX + '-' + type + '-' + s;
}

/** Accepts 'ma qrb 12', 'MA-QRB-0012', 'maqrb0012', 'MA–QRB–12' and returns 'MA-QRB-0012' (or '' if not a code). */
function normaliseCode(input) {
  var s = String(input || '').toUpperCase().replace(/[‐-―]/g, '-').replace(/[\s_]+/g, '');
  var m = s.match(/^MA-?([A-Z]{2,5})-?(\d{1,7})$/);
  if (!m || !TYPES[m[1]]) return '';
  return formatCode(m[1], parseInt(m[2], 10));
}

/** Next number for a type: one above the highest used, and above the 'continue from' floor. */
function nextCodeNumber(existingCodes, type, floor) {
  var max = Number(floor) || 0;
  var re = new RegExp('^' + PREFIX + '-' + type + '-(\\d+)$');
  (existingCodes || []).forEach(function (c) {
    var m = String(c).match(re);
    if (m) max = Math.max(max, parseInt(m[1], 10));
  });
  return max + 1;
}

function isEmail(s) {
  return /^[^@\s,;]+@[^@\s,;]+\.[^@\s,;]{2,}$/.test(String(s || '').trim());
}

/** Checks a new ID code before it is saved. Returns a list of problems (empty = fine). */
function validateCodeInput(o) {
  var errs = [];
  if (!TYPES[o.type]) errs.push('Choose a project type');
  if (!String(o.country || '').trim()) errs.push('Country is required');
  if (!String(o.location || '').trim()) errs.push('Village or town is required');
  return errs;
}

/** One donor per line: "Name, email, name to show (optional)". Quotes allowed for commas inside a field. */
function parseBulkLines(text) {
  var rows = [], errors = [];
  String(text || '').split(/\r?\n/).forEach(function (line, i) {
    if (!line.trim()) return;
    var parts = splitCsvLine(line);
    var row = { donor_name: (parts[0] || '').trim(), donor_email: (parts[1] || '').trim().toLowerCase(),
                placard: (parts[2] || '').trim() };
    if (!row.donor_name) { errors.push('Line ' + (i + 1) + ': missing name'); return; }
    if (row.donor_email && !isEmail(row.donor_email)) { errors.push('Line ' + (i + 1) + ': email does not look right (' + row.donor_email + ')'); return; }
    rows.push(row);
  });
  return { rows: rows, errors: errors };
}

function splitCsvLine(line) {
  var out = [], cur = '', q = false;
  for (var i = 0; i < line.length; i++) {
    var ch = line[i];
    if (q) {
      if (ch === '"' && line[i + 1] === '"') { cur += '"'; i++; }
      else if (ch === '"') q = false;
      else cur += ch;
    } else if (ch === '"') q = true;
    else if (ch === ',' || ch === '\t') { out.push(cur); cur = ''; }
    else cur += ch;
  }
  out.push(cur);
  return out;
}

function firstName(full) {
  var s = String(full || '').trim().replace(/^(mr|mrs|ms|miss|dr|br|sis|brother|sister|haji|hajji)\.?\s+/i, '');
  return s.split(/\s+/)[0] || '';
}

function escapeHtml(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
  });
}

/**
 * Decides how each approved file travels: the first two photos shown in the email,
 * then as many files as fit attached, anything left over sent as a link.
 * files: [{id, name, mime, size, uploaded_at}]
 */
function planEmailFiles(files, maxBytes) {
  maxBytes = maxBytes || MAX_ATTACH_BYTES;
  var sorted = (files || []).slice().sort(function (a, b) {
    var pa = /^image\//.test(a.mime) ? 0 : 1, pb = /^image\//.test(b.mime) ? 0 : 1;
    if (pa !== pb) return pa - pb;
    return String(a.uploaded_at).localeCompare(String(b.uploaded_at));
  });
  var inline = [], attach = [], link = [], used = 0;
  sorted.forEach(function (f) {
    var size = Number(f.size) || 0;
    if (used + size > maxBytes) { link.push(f); return; }
    used += size;
    if (/^image\//.test(f.mime) && inline.length < 2) inline.push(f); else attach.push(f);
  });
  return { inline: inline, attach: attach, link: link, bytes: used };
}

/** The donor email, in Mercy Appeal's own wording. code = a Codes row, donor = {name, email, placard}. */
function buildEmail(code, donor, plan, opts) {
  opts = opts || {};
  var t = TYPES[code.type] || TYPES.OTH;
  var loc = [code.location, code.country].filter(Boolean).join(', ');
  var name = firstName(donor.name);
  var greeting = name ? 'Assalamu Alaikum ' + name + ',' : 'Assalamu Alaikum,';
  var sentence = t.sentence.replace('{loc}', loc);
  var opening = opts.extra ? 'Here are more photos and videos from your project, ' + code.code + ' in ' + loc + '.'
                           : 'Alhamdulillah, ' + sentence;
  var subject = opts.extra ? 'More photos from your project – ' + code.code
                           : t.subject.replace('{loc}', code.location || code.country) + ' – ' + code.code;
  var magenta = '#9a2274', teal = '#3c6f78';

  var rows = [['ID code', code.code], ['Project', t.name], ['Location', loc], ['Completed on', opts.dateText || '']];
  var shown = (t.kind === 'single') ? (donor.placard || code.placard) : '';
  if (shown) rows.push(['In the name of', shown]);

  var detailHtml = rows.filter(function (r) { return r[1]; }).map(function (r) {
    return '<tr><td style="padding:8px 18px 0;"><div style="font-size:12px;line-height:16px;color:' + teal +
      ';text-transform:uppercase;letter-spacing:.5px;">' + escapeHtml(r[0]) + '</div><div style="font-size:15px;line-height:22px;font-weight:600;">' +
      escapeHtml(r[1]) + '</div></td></tr>';
  }).join('');
  var photosHtml = plan.inline.map(function (f, i) {
    return '<td width="50%" style="padding:0 6px;"><img src="cid:photo' + (i + 1) + '" width="254" alt="Photo of your project" style="display:block;width:100%;height:auto;border-radius:8px;border:0;"></td>';
  }).join('');
  var attachedCount = plan.inline.length + plan.attach.length;
  var mediaLine = attachedCount ? 'Please see the attached photos and videos of your project.' : '';
  var linksHtml = plan.link.map(function (f) {
    return '<li style="margin:4px 0;"><a href="' + escapeHtml(f.share_url) + '" style="color:' + magenta + ';">' +
      escapeHtml(/^video\//.test(f.mime) ? 'Watch the video' : 'View ' + f.name) + '</a></li>';
  }).join('');

  var html =
    '<div style="background:#f4f1f3;padding:24px 12px;font-family:Helvetica,Arial,sans-serif;color:#2b2b2b;">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:600px;margin:0 auto;background:#fff;border-radius:12px;overflow:hidden;">' +
    '<tr><td align="center" style="padding:28px 24px 4px;"><img src="cid:logo" width="200" alt="Mercy Appeal - compassion for humanity" style="display:block;width:200px;height:auto;border:0;"></td></tr>' +
    '<tr><td style="padding:16px 36px 0;font-size:15px;line-height:24px;">' +
      '<p style="margin:0 0 14px;">' + escapeHtml(greeting) + '</p>' +
      '<p style="margin:0 0 14px;">' + escapeHtml(opening) + '</p></td></tr>' +
    '<tr><td style="padding:0 36px;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#f2f7f7;border-left:4px solid ' + teal + ';border-radius:6px;">' +
      detailHtml + '<tr><td style="padding:0 0 12px;"></td></tr></table></td></tr>' +
    (photosHtml ? '<tr><td style="padding:18px 30px 0;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr>' + photosHtml + '</tr></table></td></tr>' : '') +
    '<tr><td style="padding:18px 36px 0;font-size:15px;line-height:24px;">' +
      (mediaLine ? '<p style="margin:0 0 14px;">' + mediaLine + '</p>' : '') +
      (linksHtml ? '<ul style="margin:0 0 14px;padding-left:20px;">' + linksHtml + '</ul>' : '') +
      '<p style="margin:0 0 14px;">Thank you for your continuous and compassionate support of Mercy Appeal. It is your generosity that allows us to deliver life-changing projects to communities in need.</p>' +
      '<p style="margin:0 0 4px;">JazakAllahu Khayran,</p>' +
      '<p style="margin:0 0 24px;font-weight:600;color:' + magenta + ';">Mercy Appeal<br><span style="font-weight:400;color:' + teal + ';font-size:13px;">compassion for humanity</span></p></td></tr>' +
    '<tr><td style="background:' + teal + ';padding:16px 36px;font-size:12px;line-height:19px;color:#e8f1f1;">' +
      'www.mercyappeal.org &nbsp;&middot;&nbsp; Reply to this email to reach our team<br>' +
      'Mercy Appeal is a registered charity in England and Wales, no. 1196084</td></tr>' +
    '</table></div>';

  var plain = greeting + '\n\n' + opening + '\n\n' +
    rows.filter(function (r) { return r[1]; }).map(function (r) { return r[0] + ': ' + r[1]; }).join('\n') + '\n\n' +
    (mediaLine ? mediaLine + '\n' : '') +
    plan.link.map(function (f) { return (/^video\//.test(f.mime) ? 'Watch the video: ' : 'View: ') + f.share_url; }).join('\n') +
    '\n\nThank you for your continuous and compassionate support of Mercy Appeal.\n\nJazakAllahu Khayran,\nMercy Appeal\n' +
    'Registered charity no. 1196084 - www.mercyappeal.org';

  return { subject: subject, html: html, plain: plain };
}

/** Signed sign-in tokens, so the browser cannot pretend to be someone else. hmac(str) -> string. */
function makeToken(payload, hmac) {
  var body = JSON.stringify(payload);
  return encodeB64Url(body) + '.' + hmac(body);
}

function readToken(token, hmac, now) {
  var parts = String(token || '').split('.');
  if (parts.length !== 2) return null;
  var body;
  try { body = decodeB64Url(parts[0]); } catch (e) { return null; }
  if (hmac(body) !== parts[1]) return null;
  var p;
  try { p = JSON.parse(body); } catch (e) { return null; }
  if (!p.exp || p.exp < (now || Date.now())) return null;
  return p;
}

// Base64url helpers that work both inside Google (Utilities) and in tests (Buffer).
function encodeB64Url(s) {
  if (typeof Utilities !== 'undefined') return Utilities.base64EncodeWebSafe(s, Utilities.Charset.UTF_8);
  return Buffer.from(s, 'utf8').toString('base64').replace(/\+/g, '-').replace(/\//g, '_');
}
function decodeB64Url(s) {
  if (typeof Utilities !== 'undefined') return Utilities.newBlob(Utilities.base64DecodeWebSafe(s)).getDataAsString('UTF-8');
  return Buffer.from(s.replace(/-/g, '+').replace(/_/g, '/'), 'base64').toString('utf8');
}
