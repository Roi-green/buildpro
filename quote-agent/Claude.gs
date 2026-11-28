/**
 * קריאות ל-Claude API (Apps Script אין SDK רשמי, לכן HTTP ישיר דרך UrlFetchApp).
 */

const ANTHROPIC_URL = 'https://api.anthropic.com/v1/messages';
const ANTHROPIC_VERSION = '2026-10-21';

/**
 * שולח בקשה ל-Claude ומחזיר אובייקט JSON לפי הסכמה.
 * @param {Array} content  בלוקי תוכן (text / document / image)
 * @param {Object} schema  JSON Schema לפלט (structured outputs)
 * @param {string} effort  low|medium|high
 * @param {string} system  הנחיית מערכת
 * @param {number=} maxTokens
 */
function callClaudeJson_(content, schema, effort, system, maxTokens) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  if (!apiKey) throw new Error('חסר ANTHROPIC_API_KEY ב-Script Properties (הרץ setApiKey או הגדר ידנית).');

  const body = {
    model: CONFIG.MODEL,
    max_tokens: maxTokens || 16000,
    system: system,
    messages: [{role: 'user', content: content}],
    output_config: {
      effort: effort,
      format: {type: 'json_schema', schema: schema},
    },
    // אם מסווג בטיחות דוחה בטעות — ה-API מריץ אוטומטית על מודל חלופי
    fallbacks: 'default',
  };

  const options = {
    method: 'post',
    contentType: 'application/json',
    headers: {
      'x-api-key': apiKey,
      'anthropic-version': ANTHROPIC_VERSION,
      'anthropic-beta': 'server-side-fallback-2026-07-01',
    },
    payload: JSON.stringify(body),
    muteHttpExceptions: true,
  };

  let lastErr = '';
  for (let attempt = 0; attempt < 4; attempt++) {
    let res;
    try {
      res = UrlFetchApp.fetch(ANTHROPIC_URL, options);
    } catch (e) {
      lastErr = 'network: ' + e.message;
      Utilities.sleep(2000 * Math.pow(2, attempt));
      continue;
    }
    const code = res.getResponseCode();
    const text = res.getContentText();
    if (code === 200) {
      const msg = JSON.parse(text);
      if (msg.stop_reason === 'refusal') throw new Error('Claude סירב לבקשה: ' + JSON.stringify(msg.stop_details || {}));
      if (msg.stop_reason === 'max_tokens') throw new Error('התשובה נחתכה (max_tokens)');
      const out = (msg.content || []).filter(function (b) { return b.type === 'text'; }).map(function (b) { return b.text; }).join('');
      return JSON.parse(out);
    }
    lastErr = code + ': ' + text.slice(0, 500);
    // 429 / 5xx / 529 overloaded — לנסות שוב. שגיאות 4xx אחרות — לא.
    if (code === 429 || code >= 500) {
      const retryAfter = Number(res.getHeaders()['retry-after'] || res.getHeaders()['Retry-After'] || 0);
      Utilities.sleep(retryAfter > 0 ? Math.min(retryAfter, 30) * 1000 : 2000 * Math.pow(2, attempt));
      continue;
    }
    break;
  }
  throw new Error('Claude API נכשל: ' + lastErr);
}

/* ------------------------------------------------------------------ */
/* עזרי סכמה                                                          */
/* ------------------------------------------------------------------ */

function obj_(props, required) {
  return {type: 'object', properties: props, required: required || Object.keys(props), additionalProperties: false};
}
function nullable_(type) { return {type: [type, 'null']}; }
function arr_(items) { return {type: 'array', items: items}; }

/* ------------------------------------------------------------------ */
/* שלב 1: סינון מהיר — האם המייל הוא הצעת מחיר?                        */
/* ------------------------------------------------------------------ */

const TRIAGE_SCHEMA = obj_({
  is_quote: {type: 'boolean'},
  confidence: {type: 'number'},
  reason: {type: 'string'},
});

const TRIAGE_SYSTEM =
  'אתה עוזר למפקח בנייה (האחים גרין — פיקוח וניהול פרויקטים). ' +
  'קבע אם המייל מכיל הצעת מחיר / כתב כמויות מתומחר / הצעה מספק, קבלן או יועץ עבור עבודה או חומרים. ' +
  'לא הצעת מחיר: חשבוניות, קבלות, חשבונות חלקיים לתשלום, דרישות תשלום, ניוזלטרים, פרסום, תוכניות בלי מחיר, הצעות שכר טרחה שהמשרד עצמו שולח ללקוח. ' +
  'החזר is_quote, confidence בין 0 ל-1 ונימוק קצר בעברית.';

function triageEmail_(meta) {
  const text =
    'שולח: ' + meta.from + '\n' +
    'נושא: ' + meta.subject + '\n' +
    'קבצים מצורפים: ' + (meta.attachmentNames.join(', ') || 'אין') + '\n' +
    'גוף המייל (מקוצר):\n' + meta.body.slice(0, 3000);
  return callClaudeJson_([{type: 'text', text: text}], TRIAGE_SCHEMA, CONFIG.EFFORT_TRIAGE, TRIAGE_SYSTEM, 2000);
}

/* ------------------------------------------------------------------ */
/* שלב 2: קריאת ההצעה — פרויקט, תחום, ספק, סעיפים וסכומים               */
/* ------------------------------------------------------------------ */

const ITEM_SCHEMA = obj_({
  description: {type: 'string'},
  unit: nullable_('string'),
  qty: nullable_('number'),
  unit_price: nullable_('number'),
  total: nullable_('number'),
});

const EXTRACT_SCHEMA = obj_({
  is_quote: {type: 'boolean'},
  project_driveId: {type: 'string'},          // מזהה מהרשימה, או "UNKNOWN"
  project_confidence: {type: 'number'},
  project_guess: {type: 'string'},            // שם/כתובת הפרויקט כפי שמופיע בהצעה
  trade: {type: 'string', enum: TRADES},
  vendor_name: {type: 'string'},
  vendor_contact: {type: 'string'},
  quote_number: {type: 'string'},
  quote_date: {type: 'string'},               // YYYY-MM-DD או ריק
  total_before_vat: nullable_('number'),
  total_with_vat: nullable_('number'),
  vat_included_in_prices: nullable_('boolean'),
  payment_terms: {type: 'string'},
  validity: {type: 'string'},
  timeline: {type: 'string'},
  warranty: {type: 'string'},
  inclusions: arr_({type: 'string'}),
  exclusions: arr_({type: 'string'}),
  items: arr_(ITEM_SCHEMA),
  quote_attachment_names: arr_({type: 'string'}),  // אילו מהקבצים המצורפים הם ההצעה עצמה
  summary_he: {type: 'string'},
});

function extractSystem_() {
  const projects = PROJECTS.map(function (p) {
    return '- driveId: ' + p.driveId + ' | ' + p.name + ' | לקוח: ' + p.client + ' | כתובת: ' + (p.address || '—') +
      (p.keywords ? ' | מילות מפתח: ' + p.keywords.join(', ') : '') + ' | סטטוס: ' + p.status;
  }).join('\n');
  return (
    'אתה מנתח הצעות מחיר עבור משרד פיקוח וניהול פרויקטי בנייה (האחים גרין). ' +
    'קרא את המייל והקבצים המצורפים וחלץ את נתוני ההצעה.\n\n' +
    'רשימת הפרויקטים הפעילים:\n' + projects + '\n\n' +
    'כללים:\n' +
    '1. project_driveId — בחר פרויקט מהרשימה רק לפי ראיות (שם לקוח, כתובת, שם פרויקט, היסטוריית השרשור). ' +
    'שים לב: ללקוח אחד יכולים להיות כמה פרויקטים — הכרע לפי הכתובת. אם אין ראיה ברורה החזר "UNKNOWN" ו-project_confidence נמוך.\n' +
    '2. trade — בחר את התחום המתאים ביותר מהרשימה.\n' +
    '3. סכומים בש"ח כמספרים בלבד. אם המחירים לא כוללים מע"מ — total_before_vat הוא הסכום ו-total_with_vat יכול להיות null. ' +
    'אם לא ברור — vat_included_in_prices=null.\n' +
    '4. items — כל סעיף מתומחר בהצעה (תיאור, יחידה, כמות, מחיר יחידה, סה"כ). אם יש יותר מ-150 סעיפים — אחד סעיפים דומים.\n' +
    '5. exclusions — כל מה שההצעה מציינת במפורש שלא כלול. inclusions — מה שמצוין במפורש שכלול.\n' +
    '6. אם זו לא הצעת מחיר בפועל — is_quote=false ושאר השדות ריקים.\n' +
    '7. כתוב summary_he — 1–2 משפטים בעברית.'
  );
}

/**
 * @param {Object} meta  פרטי המייל
 * @param {Array<{name:string, block:Object}>} attachmentBlocks  בלוקי תוכן מוכנים לקבצים
 * @param {string} threadHint  רמז משרשור (שיוך קודם)
 */
function extractQuote_(meta, attachmentBlocks, threadHint) {
  const content = [];
  attachmentBlocks.forEach(function (a) {
    content.push({type: 'text', text: 'קובץ מצורף: ' + a.name});
    content.push(a.block);
  });
  content.push({
    type: 'text',
    text:
      'שולח: ' + meta.from + '\nנושא: ' + meta.subject + '\nתאריך: ' + meta.date + '\n' +
      (threadHint ? 'רמז: ' + threadHint + '\n' : '') +
      'גוף המייל:\n' + meta.body.slice(0, 8000),
  });
  return callClaudeJson_(content, EXTRACT_SCHEMA, CONFIG.EFFORT_EXTRACT, extractSystem_(), 16000);
}

/* ------------------------------------------------------------------ */
/* שלב 3: השוואה בין הצעות באותו פרויקט ותחום                          */
/* ------------------------------------------------------------------ */

const COMPARE_SCHEMA = obj_({
  aligned_items: arr_(obj_({
    item: {type: 'string'},
    unit: {type: 'string'},
    // מחיר כולל לסעיף לכל ספק, לפי סדר הספקים שנשלח. null = לא הופיע בהצעה
    totals: arr_(nullable_('number')),
    note: {type: 'string'},
  })),
  vendors: arr_(obj_({
    vendor: {type: 'string'},
    comparable_total_before_vat: nullable_('number'),
    missing_items: arr_({type: 'string'}),
    scope_notes: {type: 'string'},
  })),
  gaps: arr_(obj_({
    type: {type: 'string', enum: ['מחיר', 'היקף', 'כמויות', 'מע"מ', 'תנאי תשלום', 'לו"ז', 'אחריות', 'אחר']},
    severity: {type: 'string', enum: ['גבוה', 'בינוני', 'נמוך']},
    description: {type: 'string'},
  })),
  summary_he: {type: 'string'},
  recommendation_he: {type: 'string'},
});

const COMPARE_SYSTEM =
  'אתה מפקח בנייה מנוסה שמשווה בין הצעות מחיר לאותה עבודה. ' +
  'קיבלת נתונים מחולצים של כמה הצעות (באותו סדר — אינדקס 0, 1, 2...). ' +
  '1. aligned_items — יישר סעיפים מקבילים בין ההצעות גם אם התיאור שונה (שורה אחת לכל סעיף לוגי). totals לפי סדר ההצעות; null אם הספק לא תמחר את הסעיף. ' +
  '2. vendors — לכל הצעה: סה"כ לפני מע"מ בר-השוואה (נרמל מע"מ אם צריך), סעיפים שחסרים לעומת האחרות, והערות היקף. ' +
  '3. gaps — כל פער שמפקח צריך לדעת: הפרשי מחיר משמעותיים (כוללים ולפי סעיף), סעיפים חסרים, כמויות שונות לאותו סעיף, בסיס מע"מ שונה, החרגות, תנאי תשלום, לו"ז ואחריות. היה ספציפי עם מספרים. ' +
  '4. summary_he ו-recommendation_he — קצר ומעשי, בעברית. אל תמליץ רק לפי המחיר הזול אם ההיקף שונה.';

function compareQuotes_(projectName, trade, quotes) {
  const payload = quotes.map(function (q, i) {
    return {
      index: i, vendor: q.vendor_name, quote_date: q.quote_date, total_before_vat: q.total_before_vat,
      total_with_vat: q.total_with_vat, vat_included_in_prices: q.vat_included_in_prices,
      payment_terms: q.payment_terms, validity: q.validity, timeline: q.timeline, warranty: q.warranty,
      inclusions: q.inclusions, exclusions: q.exclusions, items: q.items,
    };
  });
  const text = 'פרויקט: ' + projectName + '\nתחום: ' + trade + '\nהצעות:\n' + JSON.stringify(payload);
  return callClaudeJson_([{type: 'text', text: text}], COMPARE_SCHEMA, CONFIG.EFFORT_COMPARE, COMPARE_SYSTEM, 16000);
}
