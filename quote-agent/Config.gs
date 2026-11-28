/**
 * סוכן הצעות מחיר — הגדרות
 * ------------------------------------------------------------
 * כאן משנים פרויקטים, תחומים, ספים ושעת ריצה.
 * מפתח ה-API של Claude נשמר ב-Script Properties בשם ANTHROPIC_API_KEY (לא בקוד).
 */

const CONFIG = {
  // מודל Claude לכל השלבים
  MODEL: 'claude-opus-5-5',
  // רמת מאמץ לכל שלב (low / medium / high). low = מהיר וזול, מספיק לזיהוי וחילוץ.
  EFFORT_TRIAGE: 'low',
  EFFORT_EXTRACT: 'low',
  EFFORT_COMPARE: 'medium',

  // כמה ימים אחורה לסרוק במייל בכל ריצה (מיילים שכבר טופלו מדולגים לפי האינדקס)
  LOOKBACK_DAYS: 7,
  // שעת הריצה היומית (שעון ישראל), ימים א׳–ה׳
  RUN_HOUR: 7,

  // שם תיקיית ההצעות בתוך תיקיית כל פרויקט (אם קיימת אחת מהחלופות — משתמשים בה)
  QUOTES_FOLDER_NAME: 'הצעות מחיר והשוואת הצעות',
  QUOTES_FOLDER_ALIASES: ['הצעות מחיר והשוואת הצעות', 'הצעות מחיר', 'הצעות מחיר והשוואות'],

  // תיקייה להצעות שלא זוהה להן פרויקט בוודאות (נוצרת ב-My Drive)
  UNASSIGNED_FOLDER_NAME: 'הצעות מחיר — ממתינות לשיוך',
  // גיליון האינדקס המרכזי של הסוכן (נוצר ב-My Drive)
  INDEX_SHEET_NAME: 'סוכן הצעות מחיר — אינדקס',

  // מתחת לביטחון הזה בשיוך פרויקט — ההצעה הולכת ל"ממתינות לשיוך"
  MIN_PROJECT_CONFIDENCE: 0.7,
  // פער מחיר (%) בין הזולה ליקרה שממנו מסמנים "פער משמעותי"
  GAP_THRESHOLD_PCT: 15,

  MAX_ATTACHMENT_MB: 20,
  // תמונות קטנות מזה הן כנראה לוגו/חתימה — מדלגים
  MIN_IMAGE_KB: 40,

  // מגבלת זמן לריצה (Apps Script עוצר ב-6 דקות). אם נגמר — ממשיך אוטומטית בעוד דקה.
  TIME_BUDGET_MS: 4.5 * 60 * 1000,

  // לאן לשלוח את דוח הסיכום היומי. ריק = לחשבון שמריץ את הסקריפט.
  REPORT_TO: '',
  // לשלוח דוח גם בימים שלא קרה כלום?
  REPORT_WHEN_EMPTY: false,

  // תוויות Gmail
  LABEL_FILED: 'הצעות מחיר/תויק',
  LABEL_REVIEW: 'הצעות מחיר/לבדיקה',
  // תייג ידנית כל מייל (גם ישן / גם ממך) כדי שהסוכן יעבד אותו בריצה הבאה
  LABEL_MANUAL: 'הצעות מחיר/לעיבוד',

  // true = רק מזהה ומדווח, לא שומר קבצים ולא מתייג (לבדיקה ראשונית)
  DRY_RUN: false,
};

/** תחומים — Claude ישייך כל הצעה לאחד מהם. אפשר להוסיף/לשנות. */
const TRADES = [
  'שלד',
  'עפר וחפירה',
  'איטום',
  'חשמל',
  'אינסטלציה',
  'מיזוג אוויר',
  'אלומיניום וחלונות',
  'נגרות',
  'מטבח',
  'דלתות',
  'ריצוף וחיפוי',
  'טיח וצבע',
  'גבס',
  'מסגרות ומעקות',
  'בריכה',
  'גינון ופיתוח',
  'סולארי',
  'מערכות חכמות ותקשורת',
  'יועצים ותכנון',
  'אחר',
];

/**
 * פרויקטים — מועתק מ-BuildPro. driveId = מזהה תיקיית הפרויקט ב-Drive.
 * keywords (לא חובה) = מילים נוספות שעוזרות לזהות את הפרויקט (שם רחוב, כינוי, שם אדריכל...).
 */
const PROJECTS = [
  {name: 'שוורץ יועד ומורן — הדר 47, קיסריה', client: 'משפחת שוורץ', address: 'הדר 47, קיסריה', driveId: '1DtISOCIq-lG4rGlSD29K5b_Br_kc0AyC', status: 'פעיל'},
  {name: 'הלל צחי ודפנה — זמיר 22, קיסריה', client: 'צחי ודפנה הלל', address: 'זמיר 22, קיסריה', driveId: '1VBQYfYHKtW7vZP-CbZXFx5DEqcDZx7fQ', status: 'פעיל'},
  {name: 'נווה ים — גלעד נהוראי', client: 'גלעד נהוראי', address: 'נווה ים', driveId: '1sbWz-W2wrfGQyRxgt8kcM_OOfKismJKp', status: 'פעיל'},
  {name: 'יחזקאל — אמנון ותמר 20, יקנעם עילית', client: 'אביעד ולירון יחזקאל', address: 'אמנון ותמר 20, יקנעם עילית', driveId: '1gRhusdQYfHEKUKpsp8i2ui5S6wdlURIz', status: 'פעיל'},
  {name: 'יובל ליאון — התאנה 3, עין איילה', client: 'יובל ליאון', address: 'התאנה 3, עין איילה', driveId: '1KeNGpR8pYLJ5iwlcUdsNjioxBokjayId', status: 'פעיל'},
  {name: 'אזולאי — מיכאל 45, כפר ביאליק', client: 'יוחאי ואורטל אזולאי', address: 'מיכאל 45, כפר ביאליק', driveId: '1uyLnM6y7_yZHbLHLLrkj1yGTzY0yWpU6', status: 'פעיל'},
  {name: 'הראל ותמר בית-און — מצפה הילה', client: 'הראל ותמר בית-און', address: 'מצפה הילה', driveId: '1YU3tZgRrlt2rPGmo8lpvuQIXjE9s63nL', status: 'הסתיים'},
  {name: 'שגיא בן משה — הדקל 65, גבע כרמל', client: 'שגיא בן משה', address: 'הדקל 65, גבע כרמל', driveId: '1cPmSvjeO4kr9Zq1LRfZBAcoJwbgnrLl6', status: 'פעיל'},
  {name: 'פרייליך רפאל ואודיה', client: 'רפאל ואודיה פרייליך', address: '', driveId: '1rpX3zKOoy4KsxSjmzFqWg_NbfhXlO020', status: 'הכנה'},
  {name: 'נופית דניאל ושירה פלד — קדים 32', client: 'דניאל ושירה פלד', address: 'קדים 32, נופית', driveId: '1ZcaUeU2bThMuFkMKhVP-72xnEkLY2poi', status: 'הכנה'},
  {name: 'מלון נחשולים — שיפוץ מטבח', client: 'מלון נחשולים', address: 'נחשולים', driveId: '1QSIixux7cHrg4VHwcR6DKhEZkK0DGr-u', status: 'הכנה'},
  {name: 'גלעד נהוראי — הצדפים 185, הבונים', client: 'גלעד נהוראי', address: 'הצדפים 185, הבונים', driveId: '1sadHIZ_1bJdX5RaZAtc9JhLtNvaRU3Cc', status: 'הכנה'},
  {name: 'אביסרור אלרן — דרך העמק, יקנעם', client: 'אלרן אביסרור', address: 'דרך העמק, יקנעם', driveId: '1Y-Iz8Xu5NNjnBA4Ku5H45A91qGqusjQJ', status: 'פעיל'},
];
