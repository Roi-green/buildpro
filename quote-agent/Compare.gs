/**
 * בניית / עדכון טבלת השוואה (Google Sheet) בתיקיית התחום
 */

const GREEN_DARK = '#1f4e3d';
const GREEN_LIGHT = '#d9ead3';
const RED_LIGHT = '#f4cccc';
const GREY = '#f3f3f3';

function colLetter_(n) {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

/** פערי מחיר כוללים — חישוב דטרמיניסטי, לא תלוי במודל */
function totalsGap_(names, totals) {
  const pairs = totals.map(function (t, i) { return {t: t, n: names[i]}; }).filter(function (p) { return typeof p.t === 'number' && p.t > 0; });
  if (pairs.length < 2) return null;
  pairs.sort(function (a, b) { return a.t - b.t; });
  const lo = pairs[0], hi = pairs[pairs.length - 1];
  const pct = (hi.t - lo.t) / lo.t * 100;
  return {low: lo, high: hi, pct: pct, significant: pct >= CONFIG.GAP_THRESHOLD_PCT};
}

/**
 * @param {Object} project
 * @param {string} trade
 * @param {Array} recs  רשומות מהאינדקס (עם data)
 * @return {{url:string, gaps:Array, changed:boolean, totalsGap:Object}}
 */
function buildComparison_(project, trade, recs) {
  // סדר קבוע (לפי תאריך הצעה ואז ספק) — כדי שהעמודות לא יקפצו בין ריצות
  recs = recs.slice().sort(function (a, b) {
    return String(a.data.quote_date || '').localeCompare(String(b.data.quote_date || '')) || a.vendor.localeCompare(b.vendor);
  });
  const quotes = recs.map(function (r) { return r.data; });
  const analysis = compareQuotes_(project.name, trade, quotes);

  const names = recs.map(function (r, i) { return safeName_(r.vendor || ('ספק ' + (i + 1)), 40); });
  const compTotals = recs.map(function (r, i) {
    const v = analysis.vendors[i];
    return (v && typeof v.comparable_total_before_vat === 'number') ? v.comparable_total_before_vat : r.data.total_before_vat;
  });
  const tg = totalsGap_(names, compTotals);

  const ss = getComparisonSpreadsheet_(project, trade);
  writeSummaryTab_(ss, project, trade, recs, names, compTotals, analysis, tg);
  writeItemsTab_(ss, names, analysis);
  writeGapsTab_(ss, analysis, tg);

  // בדיקה האם הפערים השתנו מאז הריצה הקודמת
  const key = 'gaps_' + project.driveId + '|' + trade;
  const sig = hash_(JSON.stringify({g: analysis.gaps.map(function (g) { return g.type + g.severity + g.description; }), n: names, t: compTotals}));
  const props = PropertiesService.getScriptProperties();
  const changed = props.getProperty(key) !== sig;
  props.setProperty(key, sig);

  return {url: ss.getUrl(), gaps: analysis.gaps, changed: changed, totalsGap: tg, summary: analysis.summary_he, recommendation: analysis.recommendation_he};
}

function getComparisonSpreadsheet_(project, trade) {
  const props = PropertiesService.getScriptProperties();
  const key = 'cmp_' + project.driveId + '|' + trade;
  const id = props.getProperty(key);
  if (id) {
    try {
      const f = DriveApp.getFileById(id);
      if (!f.isTrashed()) return SpreadsheetApp.openById(id);
    } catch (e) { /* נמחק */ }
  }
  const folder = getTradeFolder_(project, trade, []);
  const ss = SpreadsheetApp.create('השוואת הצעות — ' + trade + ' — ' + safeName_(project.name, 50));
  DriveApp.getFileById(ss.getId()).moveTo(folder);
  ss.getSheets()[0].setName('סיכום');
  ss.insertSheet('השוואה לפי סעיפים');
  ss.insertSheet('פערים והערות');
  ss.getSheets().forEach(function (s) { s.setRightToLeft(true); });
  props.setProperty(key, ss.getId());
  return ss;
}

function resetSheet_(ss, name) {
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.setRightToLeft(true); }
  sh.clear();
  sh.clearConditionalFormatRules();
  return sh;
}

function writeSummaryTab_(ss, project, trade, recs, names, compTotals, analysis, tg) {
  const sh = resetSheet_(ss, 'סיכום');
  const now = Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'dd/MM/yyyy HH:mm');
  sh.getRange('A1').setValue('השוואת הצעות מחיר — ' + trade).setFontSize(16).setFontWeight('bold').setFontColor(GREEN_DARK);
  sh.getRange('A2').setValue(project.name + '  ·  ' + recs.length + ' הצעות  ·  עודכן ' + now).setFontColor('#666666');

  const head = ['ספק', 'תאריך הצעה', 'מס׳ הצעה', 'סה"כ לפני מע"מ (בר-השוואה)', 'פער מהזולה ₪', 'פער מהזולה %',
    'מחירים כוללים מע"מ?', 'תנאי תשלום', 'תוקף', 'לו"ז', 'אחריות', 'סעיפים חסרים', 'לא כלול בהצעה', 'קובץ'];
  const r0 = 4;
  sh.getRange(r0, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground(GREEN_DARK).setFontColor('#ffffff').setWrap(true);

  const first = r0 + 1, last = r0 + recs.length;
  const D = 'D' + first + ':D' + last;
  const rows = recs.map(function (r, i) {
    const d = r.data, v = analysis.vendors[i] || {missing_items: []};
    const rowN = first + i;
    const fileLink = r.fileIds[0] ? '=HYPERLINK("https://drive.google.com/file/d/' + r.fileIds[0] + '/view","פתח")' : '';
    return [
      names[i], d.quote_date || '', d.quote_number || '',
      typeof compTotals[i] === 'number' ? compTotals[i] : '',
      '=IF(D' + rowN + '="","",D' + rowN + '-MIN(' + D + '))',
      '=IF(OR(D' + rowN + '="",MIN(' + D + ')=0),"",(D' + rowN + '-MIN(' + D + '))/MIN(' + D + '))',
      d.vat_included_in_prices === true ? 'כן' : d.vat_included_in_prices === false ? 'לא' : 'לא ברור',
      d.payment_terms || '', d.validity || '', d.timeline || '', d.warranty || '',
      (v.missing_items || []).join(' · '), (d.exclusions || []).join(' · '), fileLink,
    ];
  });
  sh.getRange(first, 1, rows.length, head.length).setValues(rows).setVerticalAlignment('top').setWrap(true);
  sh.getRange(first, 4, rows.length, 2).setNumberFormat('₪#,##0');
  sh.getRange(first, 6, rows.length, 1).setNumberFormat('0.0%');

  const rules = [
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($D' + first + '<>"",$D' + first + '=MIN($D$' + first + ':$D$' + last + '))')
      .setBackground(GREEN_LIGHT).setRanges([sh.getRange(first, 1, rows.length, 6)]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($F' + first + '<>"",$F' + first + '>=' + (CONFIG.GAP_THRESHOLD_PCT / 100) + ')')
      .setBackground(RED_LIGHT).setRanges([sh.getRange(first, 6, rows.length, 1)]).build(),
  ];
  sh.setConditionalFormatRules(rules);

  let r = last + 2;
  sh.getRange(r, 1).setValue('תקציר').setFontWeight('bold');
  sh.getRange(r, 2, 1, 8).merge().setValue(analysis.summary_he || '').setWrap(true);
  r++;
  sh.getRange(r, 1).setValue('המלצה').setFontWeight('bold');
  sh.getRange(r, 2, 1, 8).merge().setValue(analysis.recommendation_he || '').setWrap(true);
  if (tg) {
    r++;
    sh.getRange(r, 1).setValue('פער כולל').setFontWeight('bold');
    sh.getRange(r, 2, 1, 8).merge().setValue(
      (tg.significant ? '⚠️ ' : '') + 'הזולה: ' + tg.low.n + ' (₪' + Math.round(tg.low.t).toLocaleString() + ')  ·  היקרה: ' + tg.high.n +
      ' (₪' + Math.round(tg.high.t).toLocaleString() + ')  ·  פער ' + tg.pct.toFixed(1) + '%');
  }

  sh.setColumnWidth(1, 160);
  [2, 3].forEach(function (c) { sh.setColumnWidth(c, 95); });
  [4, 5, 6].forEach(function (c) { sh.setColumnWidth(c, 120); });
  [8, 9, 10, 11].forEach(function (c) { sh.setColumnWidth(c, 140); });
  [12, 13].forEach(function (c) { sh.setColumnWidth(c, 260); });
  sh.setFrozenRows(r0);
}

function writeItemsTab_(ss, names, analysis) {
  const sh = resetSheet_(ss, 'השוואה לפי סעיפים');
  const n = names.length;
  const head = ['סעיף', 'יחידה'].concat(names).concat(['מינימום', 'מקסימום', 'פער %', 'הערה']);
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground(GREEN_DARK).setFontColor('#ffffff').setWrap(true);
  const items = analysis.aligned_items || [];
  if (!items.length) { sh.getRange(2, 1).setValue('לא נמצאו סעיפים להשוואה'); return; }

  const vFirst = colLetter_(3), vLast = colLetter_(2 + n);
  const rows = items.map(function (it, i) {
    const rowN = i + 2;
    const rng = vFirst + rowN + ':' + vLast + rowN;
    const totals = [];
    for (let k = 0; k < n; k++) totals.push(typeof it.totals[k] === 'number' ? it.totals[k] : '');
    return [it.item, it.unit || ''].concat(totals).concat([
      '=IF(COUNT(' + rng + ')=0,"",MIN(' + rng + '))',
      '=IF(COUNT(' + rng + ')=0,"",MAX(' + rng + '))',
      '=IF(COUNT(' + rng + ')<2,"",IF(MIN(' + rng + ')=0,"",(MAX(' + rng + ')-MIN(' + rng + '))/MIN(' + rng + ')))',
      it.note || '',
    ]);
  });
  const lastRow = rows.length + 1;
  sh.getRange(2, 1, rows.length, head.length).setValues(rows).setVerticalAlignment('top');
  sh.getRange(2, 3, rows.length, n + 2).setNumberFormat('₪#,##0');
  sh.getRange(2, n + 5, rows.length, 1).setNumberFormat('0%');

  // שורת סה"כ
  const totalRow = lastRow + 1;
  const tot = ['סה"כ', ''];
  for (let k = 0; k < n; k++) { const L = colLetter_(3 + k); tot.push('=SUM(' + L + '2:' + L + lastRow + ')'); }
  sh.getRange(totalRow, 1, 1, tot.length).setValues([tot]).setFontWeight('bold').setBackground(GREY);
  sh.getRange(totalRow, 3, 1, n).setNumberFormat('₪#,##0');

  const pctCol = colLetter_(n + 5);
  sh.setConditionalFormatRules([
    // הזול בשורה — ירוק
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND(ISNUMBER(C2),C2=MIN($' + vFirst + '2:$' + vLast + '2))')
      .setBackground(GREEN_LIGHT).setRanges([sh.getRange(2, 3, rows.length, n)]).build(),
    // ספק שלא תמחר סעיף שאחרים תמחרו — אפור עם טקסט
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND(C2="",COUNT($' + vFirst + '2:$' + vLast + '2)>0)')
      .setBackground('#fff2cc').setRanges([sh.getRange(2, 3, rows.length, n)]).build(),
    // פער מעל הסף — אדום
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND(ISNUMBER($' + pctCol + '2),$' + pctCol + '2>=' + (CONFIG.GAP_THRESHOLD_PCT / 100) + ')')
      .setBackground(RED_LIGHT).setRanges([sh.getRange(2, n + 5, rows.length, 1)]).build(),
  ]);
  sh.setColumnWidth(1, 280);
  sh.setColumnWidth(head.length, 240);
  sh.getRange(2, 1, rows.length, 1).setWrap(true);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(2);
}

function writeGapsTab_(ss, analysis, tg) {
  const sh = resetSheet_(ss, 'פערים והערות');
  const head = ['חומרה', 'סוג', 'תיאור הפער'];
  sh.getRange(1, 1, 1, 3).setValues([head]).setFontWeight('bold').setBackground(GREEN_DARK).setFontColor('#ffffff');
  const order = {'גבוה': 0, 'בינוני': 1, 'נמוך': 2};
  const gaps = (analysis.gaps || []).slice().sort(function (a, b) { return order[a.severity] - order[b.severity]; });
  const rows = gaps.map(function (g) { return [g.severity, g.type, g.description]; });
  if (tg && tg.significant) rows.unshift(['גבוה', 'מחיר', 'פער של ' + tg.pct.toFixed(1) + '% בסה"כ בין ' + tg.low.n + ' ל-' + tg.high.n + ' (סף: ' + CONFIG.GAP_THRESHOLD_PCT + '%)']);
  if (!rows.length) rows.push(['—', '—', 'לא זוהו פערים משמעותיים']);
  sh.getRange(2, 1, rows.length, 3).setValues(rows).setWrap(true).setVerticalAlignment('top');
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('גבוה').setBackground(RED_LIGHT).setRanges([sh.getRange(2, 1, rows.length, 1)]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('בינוני').setBackground('#fff2cc').setRanges([sh.getRange(2, 1, rows.length, 1)]).build(),
  ]);
  sh.setColumnWidth(1, 70);
  sh.setColumnWidth(2, 100);
  sh.setColumnWidth(3, 700);
  sh.setFrozenRows(1);
}
