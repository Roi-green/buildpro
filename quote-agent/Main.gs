/**
 * סוכן הצעות מחיר — האחים גרין
 * ------------------------------------------------------------
 * כל יום א׳–ה׳ בבוקר:
 *  1. סורק מיילים חדשים ומזהה הצעות מחיר (Claude)
 *  2. מבין לאיזה פרויקט ולאיזה תחום ההצעה שייכת, וקורא סכומים וסעיפים
 *  3. מתייק בתיקיית הפרויקט → "הצעות מחיר והשוואת הצעות" → תחום (יוצר תיקיות שחסרות)
 *  4. כשיש 2+ הצעות באותו פרויקט ותחום — בונה/מעדכן טבלת השוואה ומסמן פערים
 *  5. שולח דוח סיכום במייל
 *
 * פונקציות להרצה ידנית:  setup · setApiKey · runNow · dryRun
 */

/* ================================================================== */
/* Entry points                                                       */
/* ================================================================== */

/** הפעלה ראשונה: יוצר אינדקס, תוויות וטריגרים א׳–ה׳ */
function setup() {
  getIndexSheet_();
  getOrCreateLabel_(CONFIG.LABEL_FILED);
  getOrCreateLabel_(CONFIG.LABEL_REVIEW);
  getOrCreateLabel_(CONFIG.LABEL_MANUAL);

  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (['runDaily', 'continueRun'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  [ScriptApp.WeekDay.SUNDAY, ScriptApp.WeekDay.MONDAY, ScriptApp.WeekDay.TUESDAY,
    ScriptApp.WeekDay.WEDNESDAY, ScriptApp.WeekDay.THURSDAY].forEach(function (day) {
    ScriptApp.newTrigger('runDaily').timeBased().onWeekDay(day).atHour(CONFIG.RUN_HOUR).create();
  });

  const hasKey = !!PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  Logger.log('✅ הוגדר: ריצה יומית א׳–ה׳ סביב ' + CONFIG.RUN_HOUR + ':00. אינדקס: ' + getIndexSheet_().getParent().getUrl());
  if (!hasKey) Logger.log('⚠️ חסר מפתח API — ערוך את setApiKey, הדבק את המפתח והרץ אותה פעם אחת.');
}

/** הדבק את המפתח בין המירכאות, הרץ פעם אחת, ואז מחק אותו מכאן. */
function setApiKey() {
  const KEY = 'PASTE_YOUR_ANTHROPIC_API_KEY_HERE';
  if (KEY.indexOf('PASTE_') === 0) throw new Error('הדבק קודם את המפתח בתוך הפונקציה');
  PropertiesService.getScriptProperties().setProperty('ANTHROPIC_API_KEY', KEY);
  Logger.log('המפתח נשמר. עכשיו מחק אותו מהקוד.');
}

/** טריגר יומי */
function runDaily() {
  // הגנה כפולה: רק א׳–ה׳ (u: 1=שני ... 7=ראשון)
  const dow = Number(Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'u'));
  if (dow === 5 || dow === 6) return;
  run_();
}

/** הרצה ידנית מיידית (מתעלם מיום בשבוע) */
function runNow() { run_(); }

/** בדיקה בלי לשמור / לתייג — רק מדפיס ללוג מה היה קורה */
function dryRun() {
  CONFIG.DRY_RUN = true;
  run_();
}

/** המשך אוטומטי אם ריצה קודמת נגמרה לה הזמן */
function continueRun() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'continueRun') ScriptApp.deleteTrigger(t);
  });
  run_();
}

/* ================================================================== */
/* Core run                                                           */
/* ================================================================== */

function run_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) { Logger.log('ריצה אחרת פעילה — מדלג'); return; }
  const started = Date.now();
  const outOfTime = function () { return Date.now() - started > CONFIG.TIME_BUDGET_MS; };
  const report = loadReport_();
  const touched = loadPendingGroups_();   // קבוצות (פרויקט|תחום) שצריך לעדכן להן השוואה

  try {
    const idx = readIndex_();
    const recs = idx.rows.map(rowToRecord_);

    // 1) שיוכים ידניים מחדש מהאינדקס
    if (!CONFIG.DRY_RUN) handleReassignments_(idx.sheet, recs, touched, report);

    // 2) מיילים חדשים
    const done = {};
    const errorRows = {};
    recs.forEach(function (r) {
      if (r.status === STATUS.ERROR) errorRows[r.messageId] = r.row;
      else done[r.messageId] = true;
    });
    const me = Session.getEffectiveUser().getEmail().toLowerCase();
    const query = 'newer_than:' + CONFIG.LOOKBACK_DAYS + 'd -in:sent -in:chats -in:spam -in:trash ' +
      '(has:attachment OR subject:(הצעת OR הצעה OR "כתב כמויות" OR quote OR quotation OR proposal) OR "הצעת מחיר")';
    // שרשורים שתייגת ידנית ב"הצעות מחיר/לעיבוד" — מעובדים בלי קשר לתאריך או לשולח
    const manual = GmailApp.search('label:' + CONFIG.LABEL_MANUAL.replace(/[\/ ]/g, '-'), 0, 50);
    const manualIds = {};
    manual.forEach(function (th) { manualIds[th.getId()] = true; });
    const threads = manual.concat(GmailApp.search(query, 0, 100).filter(function (th) { return !manualIds[th.getId()]; }));

    let stoppedEarly = false;
    outer:
    for (let t = 0; t < threads.length; t++) {
      const isManual = !!manualIds[threads[t].getId()];
      const msgs = threads[t].getMessages();
      for (let m = 0; m < msgs.length; m++) {
        const msg = msgs[m];
        if (done[msg.getId()]) continue;
        if (!isManual && me && msg.getFrom().toLowerCase().indexOf(me) >= 0) continue;
        if (!isManual && msg.getDate().getTime() < Date.now() - CONFIG.LOOKBACK_DAYS * 86400000) continue;
        if (outOfTime()) { stoppedEarly = true; break outer; }
        try {
          processMessage_(idx.sheet, threads[t], msg, recs, touched, report, errorRows[msg.getId()]);
        } catch (e) {
          Logger.log('שגיאה בהודעה ' + msg.getSubject() + ': ' + e.message);
          report.errors.push(msg.getSubject() + ' — ' + e.message);
          if (!CONFIG.DRY_RUN) {
            writeIndexRow_(idx.sheet, errorRows[msg.getId()], {
              'מזהה הודעה': msg.getId(), 'מזהה שרשור': threads[t].getId(), 'התקבל': msg.getDate(),
              'שולח': msg.getFrom(), 'נושא': msg.getSubject(), 'סטטוס': STATUS.ERROR, 'סיכום': String(e.message).slice(0, 500),
            });
          }
        }
        done[msg.getId()] = true;
      }
      if (isManual && !CONFIG.DRY_RUN) threads[t].removeLabel(getOrCreateLabel_(CONFIG.LABEL_MANUAL));
    }

    // 3) טבלאות השוואה
    if (!CONFIG.DRY_RUN) {
      const fresh = readIndex_().rows.map(rowToRecord_);
      const keys = Object.keys(touched);
      for (let k = 0; k < keys.length; k++) {
        if (outOfTime()) { stoppedEarly = true; break; }
        const parts = keys[k].split('|');
        const project = findProject_(parts[0]);
        const trade = parts[1];
        delete touched[keys[k]];
        if (!project) continue;
        const group = fresh.filter(function (r) {
          return r.status === STATUS.FILED && r.driveId === project.driveId && r.trade === trade && r.data && r.data.is_quote;
        });
        if (group.length < 2) continue;
        try {
          const res = buildComparison_(project, trade, group);
          report.comparisons.push({
            project: project.name, trade: trade, count: group.length, url: res.url, changed: res.changed,
            gaps: res.gaps, totalsGap: res.totalsGap ? {pct: res.totalsGap.pct, low: res.totalsGap.low.n, high: res.totalsGap.high.n, significant: res.totalsGap.significant} : null,
            summary: res.summary,
          });
        } catch (e) {
          report.errors.push('השוואה ' + project.name + ' / ' + trade + ' — ' + e.message);
          touched[keys[k]] = true; // לנסות שוב בריצה הבאה
        }
      }
    }

    if (stoppedEarly) {
      saveReport_(report);
      savePendingGroups_(touched);
      ScriptApp.newTrigger('continueRun').timeBased().after(60 * 1000).create();
      Logger.log('נגמר הזמן — ממשיך אוטומטית בעוד דקה');
    } else {
      savePendingGroups_(touched);
      clearReport_();
      sendReport_(report);
    }
  } finally {
    lock.releaseLock();
  }
}

/* ================================================================== */
/* Processing a single email                                          */
/* ================================================================== */

function processMessage_(sheet, thread, msg, recs, touched, report, existingRow) {
  const atts = msg.getAttachments({includeInlineImages: false, includeAttachments: true});
  const meta = {
    from: msg.getFrom(),
    subject: msg.getSubject() || '',
    date: fmtDate_(msg.getDate()),
    body: msg.getPlainBody() || '',
    attachmentNames: atts.map(function (a) { return a.getName(); }),
  };
  const baseRow = {
    'מזהה הודעה': msg.getId(), 'מזהה שרשור': thread.getId(), 'התקבל': msg.getDate(),
    'שולח': meta.from, 'נושא': meta.subject,
  };

  // --- שלב 1: האם זו הצעת מחיר?
  const tri = triageEmail_(meta);
  if (!tri.is_quote || tri.confidence < 0.5) {
    Logger.log('לא הצעה: ' + meta.subject + ' (' + tri.reason + ')');
    if (!CONFIG.DRY_RUN) writeIndexRow_(sheet, existingRow, Object.assign(baseRow, {'סטטוס': STATUS.NOT_QUOTE, 'סיכום': tri.reason}));
    return;
  }

  // --- שלב 2: קריאת ההצעה
  const prepared = prepareAttachments_(atts);
  const prev = recs.filter(function (r) { return r.threadId === thread.getId() && r.status === STATUS.FILED && r.driveId; })[0];
  const hint = prev ? 'הודעה קודמת באותו שרשור שויכה לפרויקט "' + prev.projectName + '" (driveId ' + prev.driveId + '), תחום ' + prev.trade : '';
  const q = extractQuote_(meta, prepared.blocks, hint);
  if (!q.is_quote) {
    if (!CONFIG.DRY_RUN) writeIndexRow_(sheet, existingRow, Object.assign(baseRow, {'סטטוס': STATUS.NOT_QUOTE, 'סיכום': q.summary_he || tri.reason}));
    return;
  }

  const project = q.project_driveId !== 'UNKNOWN' ? findProject_(q.project_driveId) : null;
  const confident = project && q.project_confidence >= CONFIG.MIN_PROJECT_CONFIDENCE;
  Logger.log((confident ? '✅ ' : '❓ ') + (project ? project.name : q.project_guess) + ' / ' + q.trade + ' / ' + q.vendor_name + ' / ' + q.total_before_vat);
  if (CONFIG.DRY_RUN) return;

  // --- שלב 3: תיוק
  const created = [];
  const folder = confident ? getTradeFolder_(project, q.trade, created) : getUnassignedFolder_(q.project_guess, q.trade);
  created.forEach(function (c) { report.foldersCreated.push(c); });

  const prefix = (q.quote_date || meta.date) + '_' + safeName_(q.vendor_name, 40) + '_';
  const wanted = q.quote_attachment_names && q.quote_attachment_names.length ? q.quote_attachment_names : null;
  const toSave = prepared.saveable.filter(function (a) { return !wanted || wanted.indexOf(a.getName()) >= 0; });
  const fileIds = [];
  const saved = toSave.length ? toSave : prepared.saveable;
  saved.forEach(function (a) {
    const f = folder.createFile(a.copyBlob().setName(prefix + safeName_(a.getName(), 80)));
    f.setDescription('הצעת מחיר מ-' + meta.from + ' | ' + meta.subject + ' | ' + meta.date);
    fileIds.push(f.getId());
  });
  if (!fileIds.length) {
    // ההצעה בגוף המייל — שומרים את המייל כ-PDF
    const html = '<div dir="rtl" style="font-family:Arial"><p><b>מאת:</b> ' + escapeHtml_(meta.from) + '<br><b>נושא:</b> ' + escapeHtml_(meta.subject) +
      '<br><b>תאריך:</b> ' + meta.date + '</p><hr>' + (msg.getBody() || '') + '</div>';
    const pdf = Utilities.newBlob(html, 'text/html', 'mail.html').getAs('application/pdf').setName(prefix + 'הצעה מהמייל.pdf');
    fileIds.push(folder.createFile(pdf).getId());
  }

  const status = confident ? STATUS.FILED : STATUS.PENDING;
  writeIndexRow_(sheet, existingRow, Object.assign(baseRow, {
    'סטטוס': status,
    'פרויקט': confident ? project.name : (q.project_guess || ''),
    'driveId': confident ? project.driveId : '',
    'תחום': q.trade,
    'ספק': q.vendor_name,
    'מס׳ הצעה': q.quote_number,
    'תאריך הצעה': q.quote_date,
    'סה"כ לפני מע"מ': q.total_before_vat === null ? '' : q.total_before_vat,
    'סה"כ כולל מע"מ': q.total_with_vat === null ? '' : q.total_with_vat,
    'קבצים': folder.getUrl(),
    'מזהי קבצים': fileIds.join(','),
    'ביטחון שיוך': Math.round(q.project_confidence * 100) + '%',
    'סיכום': q.summary_he,
    'נתונים (JSON)': compactJson_(q),
  }));
  recs.push({threadId: thread.getId(), status: status, driveId: confident ? project.driveId : '', projectName: confident ? project.name : '', trade: q.trade});

  thread.addLabel(getOrCreateLabel_(confident ? CONFIG.LABEL_FILED : CONFIG.LABEL_REVIEW));

  const item = {project: confident ? project.name : (q.project_guess || 'לא ידוע'), trade: q.trade, vendor: q.vendor_name,
    total: q.total_before_vat, folder: folder.getUrl(), summary: q.summary_he};
  if (confident) { report.filed.push(item); touched[project.driveId + '|' + q.trade] = true; }
  else report.pending.push(item);
}

/** ממיר קבצים מצורפים לבלוקי תוכן ל-Claude */
function prepareAttachments_(atts) {
  const blocks = [], saveable = [];
  let budget = 24 * 1024 * 1024; // מגבלת גודל בקשה
  atts.forEach(function (a) {
    const name = a.getName();
    const type = (a.getContentType() || '').toLowerCase();
    const size = a.getSize();
    if (size > CONFIG.MAX_ATTACHMENT_MB * 1024 * 1024) return;
    const lower = name.toLowerCase();
    try {
      if (type === 'application/pdf' || /\.pdf$/.test(lower)) {
        saveable.push(a);
        const b64 = Utilities.base64Encode(a.getBytes());
        if (b64.length > budget) return;
        budget -= b64.length;
        blocks.push({name: name, block: {type: 'document', source: {type: 'base64', media_type: 'application/pdf', data: b64}}});
      } else if (/^image\/(jpeg|png|gif|webp)$/.test(type)) {
        if (size < CONFIG.MIN_IMAGE_KB * 1024) return; // לוגו / חתימה
        saveable.push(a);
        const b64 = Utilities.base64Encode(a.getBytes());
        if (b64.length > budget) return;
        budget -= b64.length;
        blocks.push({name: name, block: {type: 'image', source: {type: 'base64', media_type: type, data: b64}}});
      } else if (/\.(xlsx|xls|ods)$/.test(lower) || type.indexOf('spreadsheet') >= 0 || type.indexOf('excel') >= 0) {
        saveable.push(a);
        blocks.push({name: name, block: {type: 'text', text: convertToText_(a, 'application/vnd.google-apps.spreadsheet')}});
      } else if (/\.csv$/.test(lower) || type === 'text/csv') {
        saveable.push(a);
        blocks.push({name: name, block: {type: 'text', text: a.getDataAsString().slice(0, 60000)}});
      } else if (/\.(docx|doc|odt|rtf)$/.test(lower) || type.indexOf('word') >= 0) {
        saveable.push(a);
        blocks.push({name: name, block: {type: 'text', text: convertToText_(a, 'application/vnd.google-apps.document')}});
      }
    } catch (e) {
      Logger.log('לא הצלחתי לקרוא קובץ ' + name + ': ' + e.message);
    }
  });
  return {blocks: blocks, saveable: saveable};
}

/** Excel/Word → טקסט (המרה זמנית ל-Google Sheets/Docs ומחיקה) */
function convertToText_(blob, targetMime) {
  const file = Drive.Files.create({name: 'tmp_quote_agent_' + blob.getName(), mimeType: targetMime}, blob.copyBlob());
  try {
    if (targetMime === 'application/vnd.google-apps.spreadsheet') {
      return SpreadsheetApp.openById(file.id).getSheets().map(function (s) {
        const vals = s.getDataRange().getDisplayValues()
          .filter(function (r) { return r.join('').trim(); })
          .map(function (r) { return r.join('\t'); });
        return '### גיליון: ' + s.getName() + '\n' + vals.join('\n');
      }).join('\n\n').slice(0, 60000);
    }
    return DocumentApp.openById(file.id).getBody().getText().slice(0, 60000);
  } finally {
    try { Drive.Files.remove(file.id); } catch (e) { DriveApp.getFileById(file.id).setTrashed(true); }
  }
}

/* ================================================================== */
/* Manual reassignment from the index sheet                           */
/* ================================================================== */

/**
 * בשורה באינדקס: בחר פרויקט ותחום נכונים, שנה סטטוס ל"שייך מחדש".
 * בריצה הבאה הסוכן יעביר את הקבצים לתיקייה הנכונה ויעדכן את ההשוואה.
 */
function handleReassignments_(sheet, recs, touched, report) {
  recs.filter(function (r) { return r.status === STATUS.REASSIGN; }).forEach(function (r) {
    const project = findProject_(r.projectName) || findProject_(r.driveId);
    const trade = TRADES.indexOf(r.trade) >= 0 ? r.trade : 'אחר';
    if (!project) {
      report.errors.push('שיוך מחדש: לא נמצא פרויקט בשם "' + r.projectName + '" (שורה ' + r.row + ')');
      return;
    }
    if (r.driveId && r.data) touched[r.driveId + '|' + (r.data.trade || '')] = true; // הקבוצה הישנה
    const created = [];
    const folder = getTradeFolder_(project, trade, created);
    created.forEach(function (c) { report.foldersCreated.push(c); });
    r.fileIds.forEach(function (id) {
      try { DriveApp.getFileById(id).moveTo(folder); } catch (e) { report.errors.push('העברת קובץ ' + id + ': ' + e.message); }
    });
    const data = r.data || {is_quote: true};
    data.trade = trade;
    data.project_driveId = project.driveId;
    patchIndexRow_(sheet, r.row, {
      'סטטוס': STATUS.FILED, 'פרויקט': project.name, 'driveId': project.driveId, 'תחום': trade,
      'קבצים': folder.getUrl(), 'ביטחון שיוך': 'ידני', 'נתונים (JSON)': compactJson_(data),
    });
    r.status = STATUS.FILED; r.driveId = project.driveId; r.trade = trade; r.data = data;
    touched[project.driveId + '|' + trade] = true;
    report.filed.push({project: project.name, trade: trade, vendor: r.vendor, total: data.total_before_vat, folder: folder.getUrl(), summary: 'שויך ידנית'});
  });
}

/* ================================================================== */
/* Report                                                             */
/* ================================================================== */

function emptyReport_() { return {filed: [], pending: [], comparisons: [], foldersCreated: [], errors: []}; }
function loadReport_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('RUN_REPORT')) || emptyReport_(); } catch (e) { return emptyReport_(); }
}
function saveReport_(r) {
  // מגבלת 9KB לערך ב-Properties — מקצרים תקצירים אם צריך
  let s = JSON.stringify(r);
  if (s.length > 8500) {
    r.filed.concat(r.pending).forEach(function (f) { f.summary = ''; });
    r.comparisons.forEach(function (c) { c.summary = ''; c.gaps = c.gaps.slice(0, 3); });
    s = JSON.stringify(r);
  }
  if (s.length <= 8500) PropertiesService.getScriptProperties().setProperty('RUN_REPORT', s);
}
function clearReport_() { PropertiesService.getScriptProperties().deleteProperty('RUN_REPORT'); }
function loadPendingGroups_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('PENDING_GROUPS')) || {}; } catch (e) { return {}; }
}
function savePendingGroups_(g) { PropertiesService.getScriptProperties().setProperty('PENDING_GROUPS', JSON.stringify(g)); }

function sendReport_(r) {
  const nothing = !r.filed.length && !r.pending.length && !r.comparisons.length && !r.errors.length;
  if (CONFIG.DRY_RUN) { Logger.log(JSON.stringify(r, null, 2)); return; }
  if (nothing && !CONFIG.REPORT_WHEN_EMPTY) return;

  const money = function (n) { return typeof n === 'number' ? '₪' + Math.round(n).toLocaleString() : '—'; };
  const td = 'style="border:1px solid #ddd;padding:6px;vertical-align:top"';
  const th = 'style="border:1px solid #ddd;padding:6px;background:#1f4e3d;color:#fff"';
  const table = function (headers, rows) {
    return '<table style="border-collapse:collapse;width:100%;font-size:13px"><tr>' +
      headers.map(function (h) { return '<th ' + th + '>' + h + '</th>'; }).join('') + '</tr>' +
      rows.map(function (row) { return '<tr>' + row.map(function (c) { return '<td ' + td + '>' + c + '</td>'; }).join('') + '</tr>'; }).join('') +
      '</table>';
  };
  let html = '<div dir="rtl" style="font-family:Arial,sans-serif;color:#222"><h2 style="color:#1f4e3d">📥 סוכן הצעות מחיר — דוח יומי</h2>';

  const cmpWithGaps = r.comparisons.filter(function (c) { return c.gaps.length || (c.totalsGap && c.totalsGap.significant); });
  if (r.comparisons.length) {
    html += '<h3>📊 טבלאות השוואה שעודכנו (' + r.comparisons.length + ')</h3>';
    r.comparisons.forEach(function (c) {
      html += '<div style="border:1px solid #ddd;border-radius:6px;padding:10px;margin:8px 0">' +
        '<b>' + escapeHtml_(c.project) + ' — ' + escapeHtml_(c.trade) + '</b> · ' + c.count + ' הצעות' +
        (c.changed ? ' · <span style="color:#b45309">עודכן</span>' : '') +
        ' · <a href="' + c.url + '">פתח טבלה</a><br>' +
        (c.totalsGap ? (c.totalsGap.significant ? '⚠️ ' : '') + 'פער כולל ' + c.totalsGap.pct.toFixed(1) + '% (' + escapeHtml_(c.totalsGap.low) + ' זול, ' + escapeHtml_(c.totalsGap.high) + ' יקר)<br>' : '') +
        (c.summary ? '<span style="color:#555">' + escapeHtml_(c.summary) + '</span>' : '') +
        (c.gaps.length ? '<ul style="margin:6px 0">' + c.gaps.slice(0, 8).map(function (g) {
          return '<li>' + (g.severity === 'גבוה' ? '🔴' : g.severity === 'בינוני' ? '🟡' : '⚪') + ' <b>' + escapeHtml_(g.type) + ':</b> ' + escapeHtml_(g.description) + '</li>';
        }).join('') + '</ul>' : '') +
        '</div>';
    });
  }
  if (r.filed.length) {
    html += '<h3>✅ הצעות שתויקו (' + r.filed.length + ')</h3>' + table(['פרויקט', 'תחום', 'ספק', 'סה"כ לפני מע"מ', 'תקציר', ''],
      r.filed.map(function (f) { return [escapeHtml_(f.project), escapeHtml_(f.trade), escapeHtml_(f.vendor), money(f.total), escapeHtml_(f.summary || ''), '<a href="' + f.folder + '">תיקייה</a>']; }));
  }
  if (r.pending.length) {
    html += '<h3>❓ ממתינות לשיוך (' + r.pending.length + ')</h3><p style="font-size:13px">לא זוהה פרויקט בוודאות. כדי לשייך: באינדקס בחר פרויקט ותחום ושנה סטטוס ל"' + STATUS.REASSIGN + '" — הסוכן יעביר את הקבצים בריצה הבאה. ' +
      '<a href="' + getIndexSheet_().getParent().getUrl() + '">פתח אינדקס</a></p>' +
      table(['ניחוש פרויקט', 'תחום', 'ספק', 'סה"כ', ''], r.pending.map(function (f) { return [escapeHtml_(f.project), escapeHtml_(f.trade), escapeHtml_(f.vendor), money(f.total), '<a href="' + f.folder + '">תיקייה</a>']; }));
  }
  if (r.foldersCreated.length) {
    html += '<h3>📁 תיקיות חדשות</h3><ul>' + r.foldersCreated.map(function (f) { return '<li>' + escapeHtml_(f) + '</li>'; }).join('') + '</ul>';
  }
  if (r.errors.length) {
    html += '<h3>⚠️ שגיאות</h3><ul style="color:#991b1b">' + r.errors.map(function (e) { return '<li>' + escapeHtml_(e) + '</li>'; }).join('') + '</ul>';
  }
  if (nothing) html += '<p>לא התקבלו הצעות מחיר חדשות.</p>';
  html += '</div>';

  const parts = [];
  if (r.filed.length) parts.push(r.filed.length + ' הצעות חדשות');
  if (cmpWithGaps.length) parts.push(cmpWithGaps.length + ' השוואות עם פערים');
  if (r.pending.length) parts.push(r.pending.length + ' לשיוך');
  const subject = 'סוכן הצעות מחיר — ' + (parts.join(' · ') || 'אין חדש') + ' — ' + Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'dd/MM');
  const to = CONFIG.REPORT_TO || Session.getEffectiveUser().getEmail();
  MailApp.sendEmail({to: to, subject: subject, htmlBody: html, name: 'סוכן הצעות מחיר'});
}

/* ================================================================== */
/* Helpers                                                            */
/* ================================================================== */

function getOrCreateLabel_(name) {
  return GmailApp.getUserLabelByName(name) || GmailApp.createLabel(name);
}

function escapeHtml_(s) {
  return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** תא בגיליון מוגבל ל-50,000 תווים — מקצר סעיפים אם צריך */
function compactJson_(q) {
  let s = JSON.stringify(q);
  if (s.length < 49000) return s;
  const copy = JSON.parse(s);
  while (s.length >= 49000 && copy.items.length > 10) {
    copy.items = copy.items.slice(0, Math.floor(copy.items.length * 0.8));
    copy.items_truncated = true;
    s = JSON.stringify(copy);
  }
  return s.slice(0, 49000);
}
