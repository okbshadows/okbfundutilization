/**
 * OKB Fund Utilization — back end (Google Apps Script)
 * OKB Secretariat, Bureau of Equipment, DPWH
 *
 * Data lives in the Google Sheet "OKB Fund Utilization Database (backend)".
 * Rules enforced here:
 *   - Figures are only ever ADDED (line_entries is append-only). A change is a new entry
 *     (UPDATE, CORRECTION or ADJUSTMENT) that points to the entry it replaces.
 *   - Every entry must point to a registered document, and every document must point to a
 *     file in Google Drive (checked with DriveApp when the document is registered).
 *   - Every write is logged in audit_log. Each audit row carries the SHA-256 hash of the
 *     previous row, so editing or deleting any row breaks the chain (verifyAuditChain()).
 *
 * Read API  (GET, no token):  <web app URL>?action=summary | regions | offices | current |
 *           region&region=IV-A | history&line=LN-0001 | reports&region=IV-A | documents |
 *           followups&region=IV-A | audit&limit=200 | verify | reportdata (everything the website draws) | app (website code)
 * Inbox: drop a .json change request (same body as the POST API, no token) into the Drive folder
 *           "00 Database inbox (change requests)". processInbox() runs every 5 minutes, applies it,
 *           and moves it to "processed" (with a result file) or "failed" (with the error). The request
 *           file's id is written into the audit log, so every change can be traced to its request.
 * Write API (POST JSON, token required): {"token":"...","action":"registerMessage"|"registerDocument"|"recordReport"|
 *           "recordEntry"|"closeLine"|"addFollowUp", ...}  — see README.md for the payloads.
 */

// ------------------------------------------------------------------ settings
var SHEET_ID = '1l71EFukdtg_8eCunYlQs8W6XFeKmM4OdQTth6ku5Ca0';
var DRIVE_ROOT_FOLDER_ID = '1GXtIqZFjRIdc5tKN9lVW_lQsB6xpIRt1'; // "OKB Fund Utilization of Regions 2026"
var INBOX_FOLDER_ID = '1b6ZMoZjskPvJafsKvIgKGHl6svTT2cwL';      // "00 Database inbox (change requests)"
var PROCESSED_FOLDER_ID = '1QyoT243MgjJSvFwLeN8-F4IGlIvg-A3g';  //   └ processed
var FAILED_FOLDER_ID = '1DIpVY8W_onJNcCnP2BR-UHatfB6pnB0s';     //   └ failed
var WEB_FOLDER_ID = '1O78FfpGKFmE2sWpDjd0rYQPO1EgGuSHJ';        // "00 Website pages": newest .json = website page, newest .pdf = download
var REGION_FOLDERS = {  // Drive folder of each region inside "OKB Fund Utilization of Regions 2026"
  'NCR': '1om3gwj08uattA17B-BONsuUIcGxX3CsH', 'CAR': '1izU8NTLtC5GBXVYydMTZpk5aWgTWIiTn', 'I': '1pY7jXPIEyK6tLHzZOelP7fKrvZabJwi3',
  'II': '1wr45Po7c-K6Ca5IehGFCgZGMo3VV_uaz', 'III': '17GHUak-k4N0dhiBzNjNDh1hTyZ72k8DK', 'IV-A': '1l8cVcMlsbclZZjOmBUVK-h1zYvyeXt5s',
  'MIMAROPA': '1ZUAx_3Gb4dlKUQ6KNvkZqrV6hzx0vIQS', 'V': '1K_kFP6DIrvq2igb3CMz9Ng2cqxE8URkt', 'VI': '1dnPsMhJKxtW-dunN8an418Jf2AfoVFM2',
  'NIR': '1A2vMsRyesbjpVa9BMOBo5nVX_ODMKMAG', 'VII': '1ij8Fu6OcS64evdvqpfUUd3vg23yNjhRM', 'VIII': '1vXKw2V2oEvfcWMz_M8QFuYyqka3oGQbR',
  'IX': '1CEeK_w9tuSfJ8Mhdm9-rQ_dE3d-nMjIk', 'X': '1xBjgILrc02hwq5Aj3lyx6DieXz4zCTza', 'XI': '19OtSp_dpEtrMLX-87PMYSu1xV8Lr9eAC',
  'XII': '1Q4y5hFJPJQyBYtO_jaDhBX9fRb97Sclv', 'XIII': '1LTenAJLV3gTjRFUZ-bGI65Lf24vwE41T'
};
var TZ = 'Asia/Manila';
var STAGES = { 0: 1, 1: 1, 2: 1, 3: 1, 4: 1, 5: 1, 6: 1 };
var ENTRY_TYPES = ['BASELINE', 'NEW_LINE', 'UPDATE', 'CORRECTION', 'ADJUSTMENT', 'CLOSED'];
var ID_PREFIX = {
  documents: ['document_id', 'DOC-', 4], region_reports: ['report_id', 'RPT-', 4], fund_lines: ['line_id', 'LN-', 4],
  line_entries: ['entry_id', 'EN-', 5], entry_details: ['detail_id', 'DT-', 4], milestones: ['milestone_id', 'MS-', 5],
  report_notes: ['note_id', 'NT-', 4], follow_ups: ['follow_up_id', 'FU-', 4], follow_up_points: ['point_id', 'FP-', 4],
  office_aliases: ['alias_id', 'AL-', 4], audit_log: ['audit_id', 'AU-', 5],
  senders: ['sender_id', 'SND-', 4], inbound_messages: ['message_id', 'MSG-', 4]
};
var AUDIT_COLS = ['audit_id', 'ts', 'actor', 'action', 'table_name', 'record_id', 'document_id', 'field', 'old_value', 'new_value', 'reason', 'prev_hash', 'row_hash'];

// ------------------------------------------------------------------ menu
function onOpen() {
  SpreadsheetApp.getUi().createMenu('OKB Database')
    .addItem('Verify audit chain', 'menuVerify')
    .addItem('Rebuild views', 'rebuildViews')
    .addItem('Protect append-only tabs', 'protectTables')
    .addItem('Process inbox now', 'processInbox')
    .addItem('Set API token…', 'menuSetToken')
    .addToUi();
}
function menuVerify() {
  var r = verifyAuditChain();
  SpreadsheetApp.getUi().alert(r.ok ? 'Audit chain OK: ' + r.rows + ' rows, no edits found.' : 'Audit chain BROKEN at ' + r.brokenAt + ' (' + r.message + ')');
}
function menuSetToken() {
  var ui = SpreadsheetApp.getUi();
  var res = ui.prompt('API token', 'Enter a long secret token for write access (keep it private):', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() === ui.Button.OK && res.getResponseText().length >= 24) {
    PropertiesService.getScriptProperties().setProperty('API_TOKEN', res.getResponseText());
    ui.alert('Token saved.');
  } else if (res.getSelectedButton() === ui.Button.OK) ui.alert('Token must be at least 24 characters.');
}

// ------------------------------------------------------------------ web API
function doGet(e) {
  var p = (e && e.parameter) || {};
  var out;
  try {
    switch (p.action || 'summary') {
      case 'summary': out = { regions: readTable('v_region_summary'), totals: totals_(readTable('v_region_summary')) }; break;
      case 'regions': out = readTable('regions'); break;
      case 'offices': out = readTable('offices').filter(function (o) { return !p.region || o.region_id === p.region; }); break;
      case 'current': out = readTable('v_current_lines').filter(function (o) { return !p.region || o.region_id === p.region; }); break;
      case 'region': out = regionDetail_(p.region); break;
      case 'history': out = lineHistory_(p.line); break;
      case 'reports': out = readTable('region_reports').filter(function (r) { return !p.region || r.region_id === p.region; }); break;
      case 'messages': out = messages_(p.region); break;
      case 'documents': out = readTable('documents').filter(function (d) { return !p.region || d.region_id === p.region; }); break;
      case 'followups': out = followUps_(p.region); break;
      case 'audit': var a = readTable('audit_log'); out = a.slice(Math.max(0, a.length - Number(p.limit || 200))); break;
      case 'verify': out = verifyAuditChain(); break;
      case 'page': out = webPage_(); break;
      case 'app': out = webApp_(); break;
      case 'reportdata': out = reportData_(); break;
      default: throw new Error('Unknown action: ' + p.action);
    }
    return json_({ ok: true, data: out, generated: now_() }, p.callback);
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) }, p.callback);
  }
}

function doPost(e) {
  var body;
  try { body = JSON.parse(e.postData.contents); } catch (x) { return json_({ ok: false, error: 'Body must be JSON' }); }
  var token = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
  if (!token || body.token !== token) return json_({ ok: false, error: 'Not authorized' });
  var actor = String(body.actor || 'API').slice(0, 120);
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return json_({ ok: false, error: 'Busy, try again' });
  try {
    var res = dispatch_(body, actor);
    rebuildViews();
    return json_({ ok: true, result: res });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function dispatch_(body, actor) {
  if (body.action === 'batch') return (body.steps || []).map(function (st) { return dispatch_(resolveRefs_(st, body.__refs || (body.__refs = {})), actor); });
  var res;
  switch (body.action) {
    case 'uploadFile': res = uploadFile(body.file, actor); break;
    case 'registerMessage': res = registerMessage(body.message, actor); break;
    case 'registerDocument': res = registerDocument(body.document, actor); break;
    case 'recordReport': res = recordReport(body.report, actor); break;
    case 'recordEntry': res = recordEntry(body.entry, actor); break;
    case 'closeLine': res = closeLine(body.line_id, body.document_id, body.reason, actor); break;
    case 'addFollowUp': res = addFollowUp(body.follow_up, actor); break;
    default: throw new Error('Unknown action: ' + body.action);
  }
  if (body.ref && body.__parentRefs) body.__parentRefs[body.ref] = res;
  return res;
}
/** In a batch, a step may name itself ("ref":"msg") and later steps may use "$msg.message_id". */
function resolveRefs_(step, refs) {
  var s = JSON.stringify(step).replace(/"\$([A-Za-z0-9_]+)\.([A-Za-z0-9_]+)"/g, function (m, r, k) {
    if (!refs[r] || refs[r][k] === undefined) throw new Error('Unknown reference $' + r + '.' + k);
    return JSON.stringify(refs[r][k]);
  });
  var o = JSON.parse(s); o.__parentRefs = refs; return o;
}

/** Apply every .json change request in the inbox folder (oldest first). Runs on a 5-minute trigger. */
function processInbox() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return 'busy';
  var done = 0;
  try {
    var inbox = DriveApp.getFolderById(INBOX_FOLDER_ID), ok = DriveApp.getFolderById(PROCESSED_FOLDER_ID), bad = DriveApp.getFolderById(FAILED_FOLDER_ID);
    var files = [], it = inbox.getFiles();
    while (it.hasNext()) { var f = it.next(); if (/\.json$/i.test(f.getName())) files.push(f); }
    files.sort(function (a, b) { return a.getDateCreated() - b.getDateCreated(); });
    files.forEach(function (f) {
      var stamp = Utilities.formatDate(new Date(), TZ, 'yyyy.MM.dd_HH.mm.ss');
      try {
        var body = JSON.parse(f.getBlob().getDataAsString('UTF-8'));
        var actor = String(body.actor || 'Inbox').slice(0, 120) + ' [request ' + f.getId() + ']';
        var res = dispatch_(body, actor);
        rebuildViews();
        ok.createFile(stamp + ' RESULT ' + f.getName(), JSON.stringify({ ok: true, request_file_id: f.getId(), result: res }, null, 1), 'application/json');
        f.moveTo(ok);
      } catch (err) {
        bad.createFile(stamp + ' ERROR ' + f.getName().replace(/\.json$/i, '') + '.txt', String(err && err.stack || err), 'text/plain');
        f.moveTo(bad);
      }
      done++;
    });
  } finally { lock.releaseLock(); }
  return done;
}

/** Run once after pasting the code: checks the data, builds the views, protects the tables and starts the inbox trigger. */
function setup() {
  var v = verifyAuditChain();
  if (!v.ok) throw new Error('Audit chain check failed at ' + v.brokenAt + ': ' + v.message);
  rebuildViews();
  protectTables();
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'processInbox') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('processInbox').timeBased().everyMinutes(5).create();
  Logger.log('Setup done. Audit rows: ' + v.rows + '. Inbox trigger every 5 minutes.');
  return v;
}

// ------------------------------------------------------------------ writes
/**
 * Record the email (or other message) that brought a report, and who sent it.
 * message = {channel:'OKB email (Outlook)', received_at:'2026-12-07T14:05:00+08:00', subject, outlook_item_id, region_id,
 *            sender:{name, email, position?, office?}, notes?}
 * The sender is matched by email address; a changed name, position or office is updated and audited.
 */
function registerMessage(message, actor) {
  if (!message || !message.received_at || !message.sender || !message.sender.email) throw new Error('received_at and sender.email are required');
  if (!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(:\d{2})?([+-]\d{2}:\d{2})$/.test(message.received_at)) throw new Error('received_at must be ISO 8601 with offset, e.g. 2026-12-07T14:05:00+08:00');
  if (message.region_id) mustExist_('regions', 'region_id', message.region_id);
  if (message.outlook_item_id) {
    var dupM = readTable('inbound_messages').filter(function (m) { return m.outlook_item_id && m.outlook_item_id === message.outlook_item_id; })[0];
    if (dupM) return { message_id: dupM.message_id, sender_id: dupM.sender_id, existing: true };
  }
  var sd = message.sender, email = String(sd.email).trim().toLowerCase();
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('sender.email is not a valid email address');
  var sender = readTable('senders').filter(function (x) { return String(x.sender_email).toLowerCase() === email; })[0];
  if (!sender) {
    sender = { sender_id: nextId_('senders'), sender_name: sd.name || '', sender_email: email, position: sd.position || '', office: sd.office || '',
               region_id: message.region_id || '', first_seen_at: message.received_at, notes: '' };
    appendRow_('senders', sender);
    audit_('INSERT', 'senders', sender.sender_id, '', '', '', '', 'New sender: ' + (sender.sender_name || email), actor);
  } else {
    ['sender_name', 'position', 'office'].forEach(function (f) {
      var nv = f === 'sender_name' ? sd.name : sd[f];
      if (nv && String(nv) !== String(sender[f])) {
        setCell_('senders', 'sender_id', sender.sender_id, f, nv);
        audit_('FIELD_CHANGE', 'senders', sender.sender_id, '', f, sender[f], nv, 'As shown in email of ' + message.received_at, actor);
      }
    });
  }
  var m = { message_id: nextId_('inbound_messages'), channel: message.channel || 'OKB email (Outlook)', received_at: message.received_at, region_id: message.region_id || '',
            subject: message.subject || '', sender_id: sender.sender_id, outlook_item_id: message.outlook_item_id || '', notes: message.notes || '' };
  appendRow_('inbound_messages', m);
  audit_('INSERT', 'inbound_messages', m.message_id, '', '', '', '', 'Received ' + m.received_at + ' from ' + (sd.name || email) + ' <' + email + '>', actor);
  return { message_id: m.message_id, sender_id: sender.sender_id, existing: false };
}

/** Register a file already saved in the Drive folder. doc = {message_id, region_id, date_received, drive_file_id, original_source_url?, storage_status?, notes?} */
function registerDocument(doc, actor) {
  if (!doc || !doc.region_id || !doc.date_received || !doc.drive_file_id) throw new Error('region_id, date_received and drive_file_id are required');
  if (!doc.message_id) throw new Error('message_id is required: register the email first (registerMessage)');
  mustExist_('inbound_messages', 'message_id', doc.message_id);
  mustExist_('regions', 'region_id', doc.region_id);
  checkDate_(doc.date_received, 'date_received');
  var dup = readTable('documents').filter(function (d) { return d.drive_file_id === doc.drive_file_id; })[0];
  if (dup) throw new Error('This Drive file is already registered as ' + dup.document_id);
  var f = DriveApp.getFileById(doc.drive_file_id); // throws if the file does not exist or is not shared
  var name = f.getName();
  if (!/^\d{4}\.\d{2}\.\d{2} /.test(name)) throw new Error('Drive file name must start with the date given (yyyy.mm.dd name). Found: ' + name);
  var row = {
    document_id: nextId_('documents'), region_id: doc.region_id, date_received: doc.date_received, drive_name: name, drive_file_id: doc.drive_file_id,
    drive_url: f.getUrl(), original_source_url: doc.original_source_url || '', storage_status: doc.storage_status || 'Saved in Drive',
    folder: '', notes: doc.notes || '', message_id: doc.message_id, duplicate_of: ''
  };
  appendRow_('documents', row);
  audit_('INSERT', 'documents', row.document_id, row.document_id, '', '', '', 'Registered: ' + name, actor);
  return row;
}

/**
 * Record a new version of a region's report (one submission). report = {
 *   region_id, report_as_of, primary_document_id, supporting_document_ids:[], coverage_as_described, reason,
 *   entries: [{office_id, line_label?, allotment_php, obligated_php, disbursed_php, stage_code, saa_reference?, status_remarks, details?:{attribute:value}}],
 *   notes: [{heading, note_text}], close_missing_lines: true|false }
 */
function recordReport(report, actor) {
  if (!report || !report.region_id || !report.report_as_of || !report.primary_document_id) throw new Error('region_id, report_as_of and primary_document_id are required');
  mustExist_('regions', 'region_id', report.region_id);
  checkDate_(report.report_as_of, 'report_as_of');
  var docs = [report.primary_document_id].concat(report.supporting_document_ids || []);
  docs.forEach(function (d) { mustHaveDriveFile_(d); });
  var rep = {
    report_id: nextId_('region_reports'), region_id: report.region_id, report_as_of: report.report_as_of, primary_document_id: report.primary_document_id,
    report_kind: 'UPDATE', coverage_as_described: report.coverage_as_described || '', region_allotment_reported_php: '', recorded_at: now_(), recorded_by: actor,
    monitor_version: '', reason: report.reason || 'Newer regional submission'
  };
  appendRow_('region_reports', rep);
  audit_('INSERT', 'region_reports', rep.report_id, rep.primary_document_id, '', '', '', rep.reason, actor);
  docs.forEach(function (d, i) { appendRow_('report_documents', { report_id: rep.report_id, document_id: d, role: i === 0 ? 'Primary' : 'Supporting' }); });
  (report.notes || []).forEach(function (n, i) {
    appendRow_('report_notes', { note_id: nextId_('report_notes'), report_id: rep.report_id, seq: i + 1, heading: n.heading || '', note_text: n.note_text || '' });
  });
  var seen = {}, written = [], warnings = [];
  (report.entries || []).forEach(function (en) {
    var offId = en.line_id ? mustExist_('fund_lines', 'line_id', en.line_id).office_id : en.office_id;
    if (mustExist_('offices', 'office_id', offId).region_id !== report.region_id) throw new Error((en.line_id || offId) + ' does not belong to ' + report.region_id);
    en.report_id = rep.report_id; en.document_id = rep.primary_document_id; en.as_of_date = report.report_as_of;
    var r = writeEntry_(en, actor, null);
    seen[r.line_id] = true;
    if (r.entry) written.push(r.entry.entry_id);
    warnings = warnings.concat(r.warnings);
  });
  if (report.close_missing_lines) {
    currentLines_().filter(function (c) { return c.region_id === report.region_id && !seen[c.line_id]; })
      .forEach(function (c) { closeLine(c.line_id, rep.primary_document_id, 'Not in ' + rep.report_id, actor, rep.report_id, report.report_as_of); });
  }
  return { report_id: rep.report_id, entries: written, unchanged: Object.keys(seen).length - written.length, warnings: warnings };
}

/**
 * Record one entry outside a full report: a CORRECTION (recording error against the same document)
 * or an ADJUSTMENT (e.g. negation, realignment). entry = {line_id | office_id+line_label, entry_type, document_id, report_id?, as_of_date,
 * allotment_php, obligated_php, disbursed_php, stage_code, status_remarks, reason}
 */
function recordEntry(entry, actor) {
  if (!entry || ['CORRECTION', 'ADJUSTMENT', 'UPDATE'].indexOf(entry.entry_type) < 0) throw new Error('entry_type must be CORRECTION, ADJUSTMENT or UPDATE');
  if (!entry.reason) throw new Error('A reason is required');
  if (!entry.document_id) throw new Error('document_id is required');
  mustHaveDriveFile_(entry.document_id);
  checkDate_(entry.as_of_date, 'as_of_date');
  var r = writeEntry_(entry, actor, entry.entry_type);
  return { entry: r.entry, warnings: r.warnings };
}

function closeLine(lineId, documentId, reason, actor, reportId, asOf) {
  var line = mustExist_('fund_lines', 'line_id', lineId);
  if (line.closed_report_id) throw new Error(lineId + ' is already closed');
  mustHaveDriveFile_(documentId);
  var prev = latestEntry_(lineId);
  var e = {
    entry_id: nextId_('line_entries'), line_id: lineId, report_id: reportId || '', document_id: documentId, entry_type: 'CLOSED',
    as_of_date: asOf || Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), allotment_php: 0, obligated_php: 0, disbursed_php: 0, stage_code: 0,
    saa_reference: '', status_remarks: 'Not in this report; line closed.', supersedes_entry_id: prev ? prev.entry_id : '', reason: reason || 'Line closed',
    recorded_at: now_(), recorded_by: actor
  };
  appendRow_('line_entries', e);
  setCell_('fund_lines', 'line_id', lineId, 'closed_report_id', reportId || documentId);
  audit_('CLOSE_LINE', 'fund_lines', lineId, documentId, 'closed_report_id', '', reportId || documentId, e.reason, actor);
  return e;
}

/** follow_up = {region_id, report_id, update_label, summary, requested_action, points:[{point_type, point_text}]} */
function addFollowUp(fu, actor) {
  mustExist_('regions', 'region_id', fu.region_id);
  if (fu.report_id) mustExist_('region_reports', 'report_id', fu.report_id);
  var row = {
    follow_up_id: nextId_('follow_ups'), region_id: fu.region_id, report_id: fu.report_id || '', update_label: fu.update_label || '', kind: fu.kind || 'fund',
    received_via: fu.received_via || '', summary: fu.summary || '', requested_action: fu.requested_action || '', status: 'Open', recorded_at: now_()
  };
  appendRow_('follow_ups', row);
  (fu.points || []).forEach(function (p, i) {
    appendRow_('follow_up_points', { point_id: nextId_('follow_up_points'), follow_up_id: row.follow_up_id, seq: i + 1, point_type: p.point_type || 'Note', point_text: p.point_text || '' });
  });
  audit_('INSERT', 'follow_ups', row.follow_up_id, '', '', '', '', 'Follow-up recorded', actor);
  return row;
}

// ------------------------------------------------------------------ entry core
function writeEntry_(en, actor, forcedType) {
  var warnings = [];
  var lineId = en.line_id;
  if (!lineId) {
    var off = mustExist_('offices', 'office_id', en.office_id);
    var label = en.line_label || '';
    var line = readTable('fund_lines').filter(function (l) { return l.office_id === off.office_id && String(l.line_label) === label && !l.closed_report_id; })[0];
    if (!line) {
      line = { line_id: nextId_('fund_lines'), office_id: off.office_id, line_label: label, opened_report_id: en.report_id || '', closed_report_id: '' };
      appendRow_('fund_lines', line);
      audit_('INSERT', 'fund_lines', line.line_id, en.document_id, '', '', '', 'Line first reported', actor);
    }
    lineId = line.line_id;
  } else {
    var l2 = mustExist_('fund_lines', 'line_id', lineId);
    if (l2.closed_report_id) throw new Error(lineId + ' is closed');
  }
  var a = num_(en.allotment_php, 'allotment_php'), ob = num_(en.obligated_php, 'obligated_php'), db = num_(en.disbursed_php, 'disbursed_php');
  var st = Number(en.stage_code || 0);
  if (!(st in STAGES)) throw new Error('stage_code must be 0–6');
  if (ob > a + 0.005) warnings.push(lineId + ': obligated is more than the allotment');
  if (db > ob + 0.005) warnings.push(lineId + ': disbursed is more than obligated');
  var prev = latestEntry_(lineId);
  var same = prev && Number(prev.allotment_php) === a && Number(prev.obligated_php) === ob && Number(prev.disbursed_php) === db &&
    Number(prev.stage_code) === st && String(prev.status_remarks) === String(en.status_remarks || '') && String(prev.saa_reference) === String(en.saa_reference || '');
  if (same && !forcedType) return { line_id: lineId, entry: null, warnings: warnings };
  var type = forcedType || (prev ? 'UPDATE' : 'NEW_LINE');
  var e = {
    entry_id: nextId_('line_entries'), line_id: lineId, report_id: en.report_id || '', document_id: en.document_id, entry_type: type, as_of_date: en.as_of_date,
    allotment_php: a, obligated_php: ob, disbursed_php: db, stage_code: st, saa_reference: en.saa_reference || '', status_remarks: en.status_remarks || '',
    supersedes_entry_id: prev ? prev.entry_id : '', reason: en.reason || '', recorded_at: now_(), recorded_by: actor
  };
  appendRow_('line_entries', e);
  audit_('INSERT', 'line_entries', e.entry_id, e.document_id, '', '', '', type + (e.reason ? ': ' + e.reason : ''), actor);
  if (prev) {
    [['allotment_php', a], ['obligated_php', ob], ['disbursed_php', db], ['stage_code', st], ['saa_reference', e.saa_reference]].forEach(function (f) {
      if (String(prev[f[0]]) !== String(f[1]) && !(f[0].indexOf('_php') > 0 && Number(prev[f[0]]) === Number(f[1])))
        audit_('FIELD_CHANGE', 'line_entries', e.entry_id, e.document_id, f[0], fmt_(prev[f[0]]), fmt_(f[1]), 'vs ' + prev.entry_id, actor);
    });
    if (String(prev.status_remarks) !== String(e.status_remarks)) audit_('FIELD_CHANGE', 'line_entries', e.entry_id, e.document_id, 'status_remarks', '(previous remarks)', '(new remarks)', 'vs ' + prev.entry_id, actor);
  }
  var det = en.details || {};
  Object.keys(det).forEach(function (k) { appendRow_('entry_details', { detail_id: nextId_('entry_details'), entry_id: e.entry_id, attribute: k, value: det[k] }); });
  return { line_id: lineId, entry: e, warnings: warnings };
}

// ------------------------------------------------------------------ views
function rebuildViews() {
  var cur = currentLines_();
  var regions = readTable('regions');
  writeTable_('v_current_lines', ['region_id', 'office_id', 'office_name', 'line_id', 'line_label', 'entry_id', 'as_of_date', 'allotment_php', 'obligated_php', 'disbursed_php',
    'unpaid_php', 'unobligated_php', 'stage_code', 'document_id', 'status_remarks'], cur);
  var reps = readTable('region_reports');
  var sum = regions.map(function (r) {
    var vs = cur.filter(function (c) { return c.region_id === r.region_id; });
    var a = 0, ob = 0, db = 0; vs.forEach(function (v) { a += v.allotment_php; ob += v.obligated_php; db += v.disbursed_php; });
    var last = reps.filter(function (x) { return x.region_id === r.region_id; }).pop() || {};
    return {
      region_id: r.region_id, short_name: r.short_name, latest_report_id: last.report_id || '', report_as_of: last.report_as_of || '', lines: vs.length,
      allotment_php: round2_(a), obligated_php: round2_(ob), disbursed_php: round2_(db), unpaid_php: round2_(ob - db), unobligated_php: round2_(a - ob),
      obligation_rate: a ? Math.round(ob / a * 10000) / 10000 : 0, disbursement_rate: a ? Math.round(db / a * 10000) / 10000 : 0
    };
  });
  writeTable_('v_region_summary', ['region_id', 'short_name', 'latest_report_id', 'report_as_of', 'lines', 'allotment_php', 'obligated_php', 'disbursed_php', 'unpaid_php',
    'unobligated_php', 'obligation_rate', 'disbursement_rate'], sum);
  return { lines: cur.length };
}

function currentLines_() {
  var offices = index_(readTable('offices'), 'office_id');
  var lines = readTable('fund_lines');
  var latest = {};
  readTable('line_entries').forEach(function (e) { latest[e.line_id] = e; });
  var order = {}; readTable('regions').forEach(function (r) { order[r.region_id] = r.sort_order; });
  return lines.filter(function (l) { return !l.closed_report_id && latest[l.line_id]; }).map(function (l) {
    var e = latest[l.line_id], o = offices[l.office_id];
    var a = Number(e.allotment_php) || 0, ob = Number(e.obligated_php) || 0, db = Number(e.disbursed_php) || 0;
    return {
      region_id: o.region_id, office_id: o.office_id, office_name: o.office_name, line_id: l.line_id, line_label: l.line_label, entry_id: e.entry_id,
      as_of_date: e.as_of_date, allotment_php: a, obligated_php: ob, disbursed_php: db, unpaid_php: round2_(ob - db), unobligated_php: round2_(a - ob),
      stage_code: Number(e.stage_code) || 0, document_id: e.document_id, status_remarks: e.status_remarks
    };
  }).sort(function (x, y) { return (order[x.region_id] - order[y.region_id]) || (x.office_id < y.office_id ? -1 : x.office_id > y.office_id ? 1 : 0) || String(x.line_label).localeCompare(String(y.line_label)); });
}

// ------------------------------------------------------------------ reads
function regionDetail_(regionId) {
  mustExist_('regions', 'region_id', regionId);
  var docs = index_(readTable('documents'), 'document_id');
  var lines = readTable('v_current_lines').filter(function (c) { return c.region_id === regionId; }).map(function (c) {
    var d = docs[c.document_id] || {}; c.document_name = d.drive_name; c.document_url = d.drive_url; return c;
  });
  var reps = readTable('region_reports').filter(function (r) { return r.region_id === regionId; });
  var last = reps[reps.length - 1] || {};
  var notes = readTable('report_notes').filter(function (n) { return n.report_id === last.report_id; });
  return { region: mustExist_('regions', 'region_id', regionId), latest_report: last, notes: notes, lines: lines, reports: reps, follow_ups: followUps_(regionId) };
}
function lineHistory_(lineId) {
  var line = mustExist_('fund_lines', 'line_id', lineId);
  var docs = index_(readTable('documents'), 'document_id');
  var entries = readTable('line_entries').filter(function (e) { return e.line_id === lineId; }).map(function (e) {
    var d = docs[e.document_id] || {}; e.document_name = d.drive_name; e.document_url = d.drive_url; return e;
  });
  var ids = {}; entries.forEach(function (e) { ids[e.entry_id] = 1; });
  return {
    line: line, office: mustExist_('offices', 'office_id', line.office_id), entries: entries,
    milestones: readTable('milestones').filter(function (m) { return ids[m.entry_id]; }),
    audit: readTable('audit_log').filter(function (a) { return a.record_id === lineId || ids[a.record_id]; })
  };
}
/** The website shows the newest report page published in the "00 Website pages" folder (file names start yyyy.mm.dd_hh.mm). */
function webPage_() {
  var it = DriveApp.getFolderById(WEB_FOLDER_ID).getFiles(), page = null, pdf = null;
  while (it.hasNext()) {
    var f = it.next(), n = f.getName();
    if (/\.json$/i.test(n) && !/app\.json$/i.test(n) && (!page || n > page.getName())) page = f;
    if (/\.pdf$/i.test(n) && (!pdf || n > pdf.getName())) pdf = f;
  }
  if (!page) throw new Error('No website page has been published yet.');
  var p = JSON.parse(page.getBlob().getDataAsString('UTF-8'));
  p.file = page.getName();
  if (pdf) p.pdf = { name: pdf.getName(), url: 'https://drive.google.com/uc?export=download&id=' + pdf.getId(), view: pdf.getUrl() };
  return p;
}
/** Website code bundle: the newest "... app.json" file in the "00 Website pages" folder. */
function webApp_() {
  var it = DriveApp.getFolderById(WEB_FOLDER_ID).getFiles(), app = null;
  while (it.hasNext()) { var f = it.next(); if (/app\.json$/i.test(f.getName()) && (!app || f.getName() > app.getName())) app = f; }
  if (!app) throw new Error('No website code has been published yet.');
  var p = JSON.parse(app.getBlob().getDataAsString('UTF-8')); p.file = app.getName(); return p;
}
/** Everything the website needs to draw the report, in one call. */
function reportData_() {
  var reps = readTable('region_reports'), latest = {};
  reps.forEach(function (r) { var c = latest[r.region_id]; if (!c || String(r.report_as_of) >= String(c.report_as_of)) latest[r.region_id] = r; });
  var ids = {}, statusDate = '';
  Object.keys(latest).forEach(function (k) { ids[latest[k].report_id] = 1; if (String(latest[k].report_as_of) > statusDate) statusDate = String(latest[k].report_as_of); });
  var fus = readTable('follow_ups'), pts = readTable('follow_up_points'), fl = {};
  fus.forEach(function (f) { fl[f.region_id] = f; });
  var follow = Object.keys(fl).map(function (k) { var f = fl[k]; f.points = pts.filter(function (p) { return p.follow_up_id === f.follow_up_id; }); return f; });
  return {
    status_date: statusDate,
    regions: readTable('regions'),
    offices: readTable('offices').map(function (o) { return { office_id: o.office_id, region_id: o.region_id, short_name: o.short_name, office_type: o.office_type, pgd_no: o.pgd_no, on_pgd_list: o.on_pgd_list }; }),
    lines: readTable('v_current_lines').map(function (l) { return { region_id: l.region_id, office_id: l.office_id, line_id: l.line_id, line_label: l.line_label, entry_id: l.entry_id, as_of_date: l.as_of_date, a: l.allotment_php, ob: l.obligated_php, db: l.disbursed_php, s: l.stage_code, doc: l.document_id, st: l.status_remarks }; }),
    reports: Object.keys(latest).map(function (k) { var r = latest[k]; return { region_id: r.region_id, report_id: r.report_id, report_as_of: r.report_as_of, src: r.coverage_as_described, doc: r.primary_document_id }; }),
    notes: readTable('report_notes').filter(function (n) { return ids[n.report_id]; }),
    follow: follow,
    docs: readTable('documents').map(function (d) { return { document_id: d.document_id, region_id: d.region_id, date_received: d.date_received, drive_name: d.drive_name, drive_url: d.drive_url }; })
  };
}
/** Save a submitted file into its region's Drive folder. file = {region_id, name, mime, base64}. The name must start with the date given (yyyy.mm.dd). */
function uploadFile(file, actor) {
  if (!file || !file.region_id || !file.name || !file.base64) throw new Error('region_id, name and base64 are required');
  var folderId = REGION_FOLDERS[file.region_id]; if (!folderId) throw new Error('No Drive folder for region ' + file.region_id);
  var name = String(file.name).replace(/[\\/:*?"<>|]/g, ' ').trim();
  if (!/^\d{4}\.\d{2}\.\d{2} /.test(name)) throw new Error('File name must start with the date given (yyyy.mm.dd name)');
  var blob = Utilities.newBlob(Utilities.base64Decode(file.base64), file.mime || 'application/octet-stream', name);
  var f = DriveApp.getFolderById(folderId).createFile(blob);
  audit_('UPLOAD', 'drive', f.getId(), '', '', '', name, 'Saved to the ' + file.region_id + ' folder', actor);
  return { drive_file_id: f.getId(), url: f.getUrl(), name: name };
}
function messages_(regionId) {
  var senders = index_(readTable('senders'), 'sender_id');
  var docs = readTable('documents');
  return readTable('inbound_messages').filter(function (m) { return !regionId || m.region_id === regionId; }).map(function (m) {
    m.sender = senders[m.sender_id] || null;
    m.documents = docs.filter(function (d) { return d.message_id === m.message_id; }).map(function (d) { return { document_id: d.document_id, drive_name: d.drive_name, drive_url: d.drive_url }; });
    return m;
  });
}
function followUps_(regionId) {
  var pts = readTable('follow_up_points');
  return readTable('follow_ups').filter(function (f) { return !regionId || f.region_id === regionId; }).map(function (f) {
    f.points = pts.filter(function (p) { return p.follow_up_id === f.follow_up_id; }); return f;
  });
}
function totals_(rows) {
  var t = { allotment_php: 0, obligated_php: 0, disbursed_php: 0 };
  rows.forEach(function (r) { t.allotment_php += Number(r.allotment_php) || 0; t.obligated_php += Number(r.obligated_php) || 0; t.disbursed_php += Number(r.disbursed_php) || 0; });
  Object.keys(t).forEach(function (k) { t[k] = round2_(t[k]); });
  t.unpaid_php = round2_(t.obligated_php - t.disbursed_php); t.unobligated_php = round2_(t.allotment_php - t.obligated_php);
  return t;
}

// ------------------------------------------------------------------ audit chain
function audit_(action, table, recordId, documentId, field, oldV, newV, reason, actor) {
  var sh = sheet_('audit_log');
  var last = sh.getLastRow();
  var prevHash = last > 1 ? String(sh.getRange(last, 13).getValue()) : 'GENESIS';
  var row = {
    audit_id: nextId_('audit_log'), ts: now_(), actor: actor || 'API', action: action, table_name: table, record_id: recordId || '', document_id: documentId || '',
    field: field || '', old_value: oldV === undefined || oldV === null ? '' : String(oldV), new_value: newV === undefined || newV === null ? '' : String(newV), reason: reason || ''
  };
  row.prev_hash = prevHash;
  row.row_hash = sha256_(prevHash + '|' + canon_(row));
  var vals = AUDIT_COLS.map(function (c) { return row[c]; });
  var r = sh.getRange(last + 1, 1, 1, vals.length);
  r.setNumberFormat('@');
  r.setValues([vals]);
  return row;
}
function canon_(a) {
  return [a.audit_id, a.ts, a.actor, a.action, a.table_name, a.record_id, a.document_id, a.field, a.old_value, a.new_value, a.reason].join('|');
}
function verifyAuditChain() {
  var sh = sheet_('audit_log');
  var vals = sh.getDataRange().getDisplayValues();
  var head = vals[0], prev = 'GENESIS';
  for (var i = 1; i < vals.length; i++) {
    var a = {}; head.forEach(function (h, j) { a[h] = vals[i][j]; });
    if (a.prev_hash !== prev) return { ok: false, brokenAt: a.audit_id, message: 'prev_hash does not match the row above', rows: i };
    var h = sha256_(prev + '|' + canon_(a));
    if (h !== a.row_hash) return { ok: false, brokenAt: a.audit_id, message: 'row content changed after it was written', rows: i };
    prev = h;
  }
  return { ok: true, rows: vals.length - 1, last_hash: prev };
}
function sha256_(s) {
  var b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8);
  return b.map(function (x) { var v = (x < 0 ? x + 256 : x).toString(16); return v.length === 1 ? '0' + v : v; }).join('');
}

/** Lock the append-only tabs so only the owner (and this script, which runs as the owner) can edit them. */
function protectTables() {
  ['line_entries', 'audit_log', 'documents', 'region_reports', 'report_documents', 'fund_lines', 'entry_details', 'milestones'].forEach(function (n) {
    var sh = sheet_(n);
    sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(function (p) { p.remove(); });
    var p = sh.protect().setDescription('Append-only: write through the OKB Database script');
    p.removeEditors(p.getEditors()); // the sheet owner and the account running this always keep access
    if (p.canDomainEdit()) p.setDomainEdit(false);
  });
  return 'Protected';
}

// ------------------------------------------------------------------ sheet helpers
var CACHE_ = {};
function sheet_(name) {
  var sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(name);
  if (!sh) throw new Error('Missing tab: ' + name);
  return sh;
}
function readTable(name) {
  if (CACHE_[name]) return CACHE_[name].map(function (r) { return Object.assign({}, r); });
  var vals = sheet_(name).getDataRange().getValues();
  if (vals.length < 1) return [];
  var head = vals[0];
  var rows = vals.slice(1).filter(function (r) { return r.join('') !== ''; }).map(function (r) {
    var o = {}; head.forEach(function (h, j) { var v = r[j]; o[h] = v instanceof Date ? Utilities.formatDate(v, TZ, "yyyy-MM-dd'T'HH:mm:ssXXX") : v; }); return o;
  });
  CACHE_[name] = rows;
  return rows.map(function (r) { return Object.assign({}, r); });
}
function appendRow_(name, obj) {
  var sh = sheet_(name);
  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var vals = head.map(function (h) { return obj[h] === undefined || obj[h] === null ? '' : obj[h]; });
  var r = sh.getRange(sh.getLastRow() + 1, 1, 1, head.length);
  var fmts = head.map(function (h) { return /_php$/.test(h) ? '#,##0.00' : (/^(stage_code|seq|sort_order|pgd_no)$/.test(h) ? '0' : '@'); });
  r.setNumberFormats([fmts]);
  r.setValues([vals]);
  delete CACHE_[name];
}
function setCell_(name, keyCol, key, col, value) {
  var sh = sheet_(name);
  var vals = sh.getDataRange().getValues(), head = vals[0];
  var kc = head.indexOf(keyCol), cc = head.indexOf(col);
  for (var i = 1; i < vals.length; i++) if (String(vals[i][kc]) === String(key)) { sh.getRange(i + 1, cc + 1).setValue(value); delete CACHE_[name]; return; }
  throw new Error(key + ' not found in ' + name);
}
function writeTable_(name, cols, rows) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clearContents();
  var data = [cols].concat(rows.map(function (r) { return cols.map(function (c) { return r[c] === undefined ? '' : r[c]; }); }));
  sh.getRange(1, 1, data.length, cols.length).setValues(data);
  delete CACHE_[name];
}
function nextId_(table) {
  var spec = ID_PREFIX[table];
  var rows = readTable(table), max = 0;
  rows.forEach(function (r) { var n = parseInt(String(r[spec[0]]).replace(spec[1], ''), 10); if (n > max) max = n; });
  var s = String(max + 1); while (s.length < spec[2]) s = '0' + s;
  CACHE_[table] = null; delete CACHE_[table];
  return spec[1] + s;
}
function latestEntry_(lineId) {
  var es = readTable('line_entries').filter(function (e) { return e.line_id === lineId; });
  return es.length ? es[es.length - 1] : null;
}
function mustExist_(table, col, val) {
  var r = readTable(table).filter(function (x) { return String(x[col]) === String(val); })[0];
  if (!r) throw new Error(table + ': ' + col + ' ' + val + ' not found');
  return r;
}
function mustHaveDriveFile_(docId) {
  var d = mustExist_('documents', 'document_id', docId);
  if (!d.drive_file_id) throw new Error(docId + ' has no Drive file; upload the file to Drive and register it first');
  return d;
}
function index_(rows, key) { var o = {}; rows.forEach(function (r) { o[r[key]] = r; }); return o; }
function num_(v, name) {
  if (v === '' || v === null || v === undefined) return 0;
  var n = Number(String(v).replace(/[₱,\s]/g, ''));
  if (isNaN(n) || n < 0) throw new Error(name + ' must be a number ≥ 0');
  return round2_(n);
}
function checkDate_(s, name) { if (!/^\d{4}-\d{2}-\d{2}$/.test(String(s || ''))) throw new Error(name + ' must be YYYY-MM-DD'); }
function round2_(n) { return Math.round(n * 100) / 100; }
function fmt_(v) { return typeof v === 'number' ? v.toFixed(2) : String(v === undefined || v === null ? '' : v); }
function now_() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ssXXX"); }
function json_(obj, callback) {
  var s = JSON.stringify(obj);
  if (callback && /^[A-Za-z_$][\w$.]*$/.test(callback))
    return ContentService.createTextOutput(callback + '(' + s + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.JSON);
}
