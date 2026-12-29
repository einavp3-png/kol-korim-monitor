// ============================================================
// מערכת מעקב משימות ופרויקטים — לשכת ראש המועצה קרני שומרון
// ============================================================
// הוראות הפעלה:
// 1. פתח Google Sheets חדש
// 2. כלים > עורך סקריפטים
// 3. מחק את הקוד הקיים והדבק את כל הקובץ הזה
// 4. שמור (Ctrl+S)
// 5. הרץ את הפונקציה: setupSpreadsheet
// 6. אשר הרשאות כשנדרש
// ============================================================

// ===== הגדרות =====
var CONFIG = {
  EMAILS: {
    yonatan: 'yonatan@kshomron.co.il',   // ראש המועצה
    sagi:    'sagi@kshomron.co.il',        // סגן
    ido:     'ido@kshomron.co.il',         // מנכ"ל
    einav:   'einav@kshomron.co.il',       // מנהלת לשכה
    yonatani:'yonatani@kshomron.co.il',    // עוזר
  },
  SENDER:    'maarav.lishka.ksh@gmail.com',
  NAMES: {
    'yonatan@kshomron.co.il':  'יונתן',
    'sagi@kshomron.co.il':     'שגיא',
    'ido@kshomron.co.il':      'עידו',
    'einav@kshomron.co.il':    'עינב',
    'yonatani@kshomron.co.il': 'יונתן י.',
  },
  SHEET_TOPICS:   'נושאים',
  SHEET_PROJECTS: 'פרויקטים',
  SHEET_DASHBOARD:'דשבורד',
  SHEET_LOG:      'לוג פעולות',
  SHEET_SETTINGS: 'הגדרות',
};

// עמודות גיליון נושאים
var COL = {
  ID:           1,
  DATE_OPEN:    2,
  TITLE:        3,
  DESCRIPTION:  4,
  OWNER:        5,
  PRIORITY:     6,
  STATUS:       7,
  DUE_DATE:     8,
  NOTES:        9,
  EINAV_NEEDED: 10,
  EINAV_STATUS: 11,
  EINAV_DATE:   12,
  EMAIL_SENT:   13,
};

// ===== הגדרת הגיליון הראשית =====
function setupSpreadsheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setName('מעקב לשכה — קרני שומרון');

  // יצירת/ניקוי לשוניות
  _ensureSheet(ss, CONFIG.SHEET_TOPICS);
  _ensureSheet(ss, CONFIG.SHEET_PROJECTS);
  _ensureSheet(ss, CONFIG.SHEET_DASHBOARD);
  _ensureSheet(ss, CONFIG.SHEET_LOG);
  _ensureSheet(ss, CONFIG.SHEET_SETTINGS);

  _setupTopicsSheet(ss);
  _setupProjectsSheet(ss);
  _setupDashboard(ss);
  _setupLogSheet(ss);
  _setupSettingsSheet(ss);
  _setupMenu();

  SpreadsheetApp.getUi().alert('✅ המערכת הוגדרה בהצלחה!\n\nכעת תוכלי:\n• להוסיף נושאים בלשונית "נושאים"\n• ללחוץ "אשר נושא" לאישור עינב\n• להגדיר טריגר שבועי ממנו תישלחנה סיכומים');
}

function _ensureSheet(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
  }
  return sh;
}

// ===== גיליון נושאים =====
function _setupTopicsSheet(ss) {
  var sh = ss.getSheetByName(CONFIG.SHEET_TOPICS);
  sh.clear();
  sh.setRightToLeft(true);

  // כותרות
  var headers = [
    'מס\'', 'תאריך פתיחה', 'נושא', 'תיאור / פרטים', 'אחראי',
    'עדיפות', 'סטטוס', 'תאריך יעד', 'הערות',
    'דרוש אישור עינב', 'אישור עינב', 'תאריך אישור', 'מייל נשלח'
  ];

  var hRow = sh.getRange(1, 1, 1, headers.length);
  hRow.setValues([headers]);
  hRow.setBackground('#1a73e8');
  hRow.setFontColor('white');
  hRow.setFontWeight('bold');
  hRow.setHorizontalAlignment('center');
  sh.setFrozenRows(1);

  // רוחב עמודות
  sh.setColumnWidth(COL.ID, 50);
  sh.setColumnWidth(COL.DATE_OPEN, 110);
  sh.setColumnWidth(COL.TITLE, 260);
  sh.setColumnWidth(COL.DESCRIPTION, 300);
  sh.setColumnWidth(COL.OWNER, 130);
  sh.setColumnWidth(COL.PRIORITY, 90);
  sh.setColumnWidth(COL.STATUS, 120);
  sh.setColumnWidth(COL.DUE_DATE, 110);
  sh.setColumnWidth(COL.NOTES, 200);
  sh.setColumnWidth(COL.EINAV_NEEDED, 110);
  sh.setColumnWidth(COL.EINAV_STATUS, 110);
  sh.setColumnWidth(COL.EINAV_DATE, 110);
  sh.setColumnWidth(COL.EMAIL_SENT, 90);

  // ולידציות
  var maxRows = 200;
  var ownerRange = sh.getRange(2, COL.OWNER, maxRows, 1);
  var ownerRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['יונתן','שגיא','עידו','עינב','יונתן י.','כולם'], true)
    .build();
  ownerRange.setDataValidation(ownerRule);

  var priorityRange = sh.getRange(2, COL.PRIORITY, maxRows, 1);
  var priorityRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['גבוהה','בינונית','נמוכה'], true)
    .build();
  priorityRange.setDataValidation(priorityRule);

  var statusRange = sh.getRange(2, COL.STATUS, maxRows, 1);
  var statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['חדש','בתכנון','בטיפול','ממתין לאישור','אושר','הושלם','בוטל'], true)
    .build();
  statusRange.setDataValidation(statusRule);

  var einvNeededRange = sh.getRange(2, COL.EINAV_NEEDED, maxRows, 1);
  var einvNeededRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['כן','לא'], true)
    .build();
  einvNeededRange.setDataValidation(einvNeededRule);

  var einvStatusRange = sh.getRange(2, COL.EINAV_STATUS, maxRows, 1);
  var einvStatusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['ממתין','אושר','נדחה'], true)
    .build();
  einvStatusRange.setDataValidation(einvStatusRule);

  // פורמט תאריכים
  sh.getRange(2, COL.DATE_OPEN, maxRows, 1).setNumberFormat('dd/mm/yyyy');
  sh.getRange(2, COL.DUE_DATE, maxRows, 1).setNumberFormat('dd/mm/yyyy');
  sh.getRange(2, COL.EINAV_DATE, maxRows, 1).setNumberFormat('dd/mm/yyyy');

  // דוגמה — שורה לדוגמה
  var today = new Date();
  var demoRow = [
    1, today, 'נושא לדוגמה', 'תיאור קצר של הנושא', 'עידו',
    'גבוהה', 'חדש', new Date(today.getTime() + 7*24*60*60*1000), '',
    'לא', '', '', 'לא'
  ];
  sh.getRange(2, 1, 1, demoRow.length).setValues([demoRow]);

  // עיצוב תנאי — עדיפות
  _applyConditionalFormats(sh, maxRows);

  sh.setTabColor('#1a73e8');
}

function _applyConditionalFormats(sh, maxRows) {
  var rules = [];

  // עדיפות גבוהה — אדום
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('גבוהה')
    .setBackground('#fce8e6')
    .setFontColor('#c5221f')
    .setRanges([sh.getRange(2, COL.PRIORITY, maxRows, 1)])
    .build());

  // עדיפות בינונית — כתום
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('בינונית')
    .setBackground('#fef7e0')
    .setFontColor('#e37400')
    .setRanges([sh.getRange(2, COL.PRIORITY, maxRows, 1)])
    .build());

  // סטטוס הושלם — ירוק
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('הושלם')
    .setBackground('#e6f4ea')
    .setFontColor('#137333')
    .setRanges([sh.getRange(2, COL.STATUS, maxRows, 1)])
    .build());

  // סטטוס בוטל — אפור
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('בוטל')
    .setBackground('#f1f3f4')
    .setFontColor('#80868b')
    .setRanges([sh.getRange(2, COL.STATUS, maxRows, 1)])
    .build());

  // אישור עינב — אושר ירוק
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('אושר')
    .setBackground('#e6f4ea')
    .setFontColor('#137333')
    .setRanges([sh.getRange(2, COL.EINAV_STATUS, maxRows, 1)])
    .build());

  // אישור עינב — נדחה אדום
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('נדחה')
    .setBackground('#fce8e6')
    .setFontColor('#c5221f')
    .setRanges([sh.getRange(2, COL.EINAV_STATUS, maxRows, 1)])
    .build());

  sh.setConditionalFormatRules(rules);
}

// ===== גיליון פרויקטים =====
function _setupProjectsSheet(ss) {
  var sh = ss.getSheetByName(CONFIG.SHEET_PROJECTS);
  sh.clear();
  sh.setRightToLeft(true);

  var headers = [
    'מס\'', 'תאריך פתיחה', 'שם פרויקט', 'תיאור', 'מוביל',
    'צוות', 'סטטוס', 'התקדמות %', 'תאריך יעד',
    'תקציב (₪)', 'הערות', 'תאריך עדכון אחרון'
  ];

  var hRow = sh.getRange(1, 1, 1, headers.length);
  hRow.setValues([headers]);
  hRow.setBackground('#0f9d58');
  hRow.setFontColor('white');
  hRow.setFontWeight('bold');
  hRow.setHorizontalAlignment('center');
  sh.setFrozenRows(1);

  sh.setColumnWidth(1, 50);
  sh.setColumnWidth(2, 110);
  sh.setColumnWidth(3, 250);
  sh.setColumnWidth(4, 300);
  sh.setColumnWidth(5, 130);
  sh.setColumnWidth(6, 200);
  sh.setColumnWidth(7, 120);
  sh.setColumnWidth(8, 100);
  sh.setColumnWidth(9, 110);
  sh.setColumnWidth(10, 120);
  sh.setColumnWidth(11, 200);
  sh.setColumnWidth(12, 120);

  var maxRows = 100;
  // ולידציה — מוביל
  sh.getRange(2, 5, maxRows, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(['יונתן','שגיא','עידו','עינב','יונתן י.'], true)
      .build()
  );
  // ולידציה — סטטוס
  sh.getRange(2, 7, maxRows, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(['תכנון','בביצוע','עצור','הושלם','בוטל'], true)
      .build()
  );
  // פורמט אחוז
  sh.getRange(2, 8, maxRows, 1).setNumberFormat('0"%"');
  sh.getRange(2, 2, maxRows, 1).setNumberFormat('dd/mm/yyyy');
  sh.getRange(2, 9, maxRows, 1).setNumberFormat('dd/mm/yyyy');
  sh.getRange(2, 12, maxRows, 1).setNumberFormat('dd/mm/yyyy');
  sh.getRange(2, 10, maxRows, 1).setNumberFormat('#,##0');

  sh.setTabColor('#0f9d58');
}

// ===== דשבורד =====
function _setupDashboard(ss) {
  var sh = ss.getSheetByName(CONFIG.SHEET_DASHBOARD);
  sh.clear();
  sh.setRightToLeft(true);
  sh.setTabColor('#fbbc04');

  // כותרת ראשית
  sh.getRange('A1').setValue('דשבורד — לשכת ראש המועצה קרני שומרון');
  sh.getRange('A1').setFontSize(18).setFontWeight('bold').setFontColor('#1a73e8');

  sh.getRange('A2').setValue('עודכן לאחרונה:');
  sh.getRange('B2').setFormula('=NOW()');
  sh.getRange('B2').setNumberFormat('dd/mm/yyyy HH:mm');

  // ===== סיכום נושאים =====
  sh.getRange('A4').setValue('סיכום נושאים');
  sh.getRange('A4').setFontSize(14).setFontWeight('bold').setBackground('#e8f0fe').setFontColor('#1a73e8');

  var summaryLabels = [
    ['סה"כ נושאים פעילים',  '=COUNTIF(נושאים!G:G,"חדש")+COUNTIF(נושאים!G:G,"בטיפול")+COUNTIF(נושאים!G:G,"ממתין לאישור")'],
    ['חדשים',               '=COUNTIF(נושאים!G:G,"חדש")'],
    ['בטיפול',              '=COUNTIF(נושאים!G:G,"בטיפול")'],
    ['ממתין לאישור',        '=COUNTIF(נושאים!G:G,"ממתין לאישור")'],
    ['הושלמו (סה"כ)',       '=COUNTIF(נושאים!G:G,"הושלם")'],
    ['בוטלו (סה"כ)',        '=COUNTIF(נושאים!G:G,"בוטל")'],
  ];
  for (var i = 0; i < summaryLabels.length; i++) {
    sh.getRange(5+i, 1).setValue(summaryLabels[i][0]);
    sh.getRange(5+i, 2).setFormula(summaryLabels[i][1]);
    sh.getRange(5+i, 2).setHorizontalAlignment('center').setFontWeight('bold').setFontSize(12);
  }
  sh.getRange(5, 1, summaryLabels.length, 2).setBorder(true, true, true, true, true, true);

  // ===== לפי עדיפות =====
  sh.getRange('D4').setValue('לפי עדיפות (פעיל)');
  sh.getRange('D4').setFontSize(14).setFontWeight('bold').setBackground('#fce8e6').setFontColor('#c5221f');

  var priorityData = [
    ['גבוהה',   '=COUNTIFS(נושאים!F:F,"גבוהה",נושאים!G:G,"<>הושלם",נושאים!G:G,"<>בוטל")',   '#fce8e6'],
    ['בינונית', '=COUNTIFS(נושאים!F:F,"בינונית",נושאים!G:G,"<>הושלם",נושאים!G:G,"<>בוטל")', '#fef7e0'],
    ['נמוכה',   '=COUNTIFS(נושאים!F:F,"נמוכה",נושאים!G:G,"<>הושלם",נושאים!G:G,"<>בוטל")',   '#e6f4ea'],
  ];
  for (var j = 0; j < priorityData.length; j++) {
    sh.getRange(5+j, 4).setValue(priorityData[j][0]);
    sh.getRange(5+j, 5).setFormula(priorityData[j][1]);
    sh.getRange(5+j, 4, 1, 2).setBackground(priorityData[j][2]);
    sh.getRange(5+j, 5).setHorizontalAlignment('center').setFontWeight('bold').setFontSize(12);
  }

  // ===== המתנה לאישור עינב =====
  sh.getRange('A12').setValue('ממתינים לאישור עינב');
  sh.getRange('A12').setFontSize(14).setFontWeight('bold').setBackground('#fef7e0').setFontColor('#e37400');
  sh.getRange('A13').setValue('=COUNTIFS(נושאים!J:J,"כן",נושאים!K:K,"ממתין")');
  sh.getRange('A13').setFontSize(20).setFontWeight('bold').setFontColor('#e37400').setHorizontalAlignment('center');

  // ===== לפי אחראי =====
  sh.getRange('D12').setValue('לפי אחראי (פעיל)');
  sh.getRange('D12').setFontSize(14).setFontWeight('bold').setBackground('#e8f0fe');

  var owners = ['יונתן','שגיא','עידו','עינב','יונתן י.'];
  for (var k = 0; k < owners.length; k++) {
    sh.getRange(13+k, 4).setValue(owners[k]);
    sh.getRange(13+k, 5).setFormula(
      '=COUNTIFS(נושאים!E:E,"'+owners[k]+'",נושאים!G:G,"<>הושלם",נושאים!G:G,"<>בוטל")'
    );
    sh.getRange(13+k, 5).setHorizontalAlignment('center').setFontWeight('bold');
  }

  // ===== פרויקטים =====
  sh.getRange('A19').setValue('סיכום פרויקטים');
  sh.getRange('A19').setFontSize(14).setFontWeight('bold').setBackground('#e6f4ea').setFontColor('#0f9d58');

  var projSummary = [
    ['סה"כ פרויקטים פעילים', '=COUNTIF(פרויקטים!G:G,"בביצוע")+COUNTIF(פרויקטים!G:G,"תכנון")'],
    ['בביצוע',               '=COUNTIF(פרויקטים!G:G,"בביצוע")'],
    ['בתכנון',               '=COUNTIF(פרויקטים!G:G,"תכנון")'],
    ['הושלמו',               '=COUNTIF(פרויקטים!G:G,"הושלם")'],
  ];
  for (var p = 0; p < projSummary.length; p++) {
    sh.getRange(20+p, 1).setValue(projSummary[p][0]);
    sh.getRange(20+p, 2).setFormula(projSummary[p][1]);
    sh.getRange(20+p, 2).setHorizontalAlignment('center').setFontWeight('bold').setFontSize(12);
  }

  sh.setColumnWidth(1, 200);
  sh.setColumnWidth(2, 100);
  sh.setColumnWidth(3, 30);
  sh.setColumnWidth(4, 180);
  sh.setColumnWidth(5, 100);
}

// ===== לוג פעולות =====
function _setupLogSheet(ss) {
  var sh = ss.getSheetByName(CONFIG.SHEET_LOG);
  sh.clear();
  sh.setRightToLeft(true);

  var headers = ['תאריך ושעה', 'משתמש', 'פעולה', 'פרטים'];
  var hRow = sh.getRange(1, 1, 1, 4);
  hRow.setValues([headers]);
  hRow.setBackground('#5f6368');
  hRow.setFontColor('white');
  hRow.setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.setColumnWidth(1, 150);
  sh.setColumnWidth(2, 120);
  sh.setColumnWidth(3, 150);
  sh.setColumnWidth(4, 400);
  sh.setTabColor('#5f6368');
}

// ===== הגדרות =====
function _setupSettingsSheet(ss) {
  var sh = ss.getSheetByName(CONFIG.SHEET_SETTINGS);
  sh.clear();
  sh.setRightToLeft(true);

  sh.getRange('A1').setValue('הגדרות מערכת');
  sh.getRange('A1').setFontSize(16).setFontWeight('bold').setFontColor('#1a73e8');

  var settings = [
    ['', ''],
    ['הגדרה', 'ערך'],
    ['כתובת מייל שולח', CONFIG.SENDER],
    ['מייל יונתן (ראש מועצה)', CONFIG.EMAILS.yonatan],
    ['מייל שגיא (סגן)', CONFIG.EMAILS.sagi],
    ['מייל עידו (מנכ"ל)', CONFIG.EMAILS.ido],
    ['מייל עינב (מנהלת לשכה)', CONFIG.EMAILS.einav],
    ['מייל יונתן י. (עוזר)', CONFIG.EMAILS.yonatani],
    ['', ''],
    ['יום שליחת סיכום שבועי', 'ראשון'],
    ['שעת שליחת סיכום שבועי', '08:00'],
  ];

  sh.getRange(1, 1, settings.length, 2).setValues(settings);
  sh.getRange(3, 1, 1, 2).setFontWeight('bold').setBackground('#e8f0fe');
  sh.setColumnWidth(1, 250);
  sh.setColumnWidth(2, 300);
  sh.setTabColor('#f1f3f4');
}

// ===== תפריט ראשי =====
function _setupMenu() {
  SpreadsheetApp.getUi()
    .createMenu('🏛️ לשכת ראש המועצה')
    .addItem('➕ הוסף נושא חדש', 'addNewTopic')
    .addSeparator()
    .addItem('✅ אשרי נושא (אישור עינב)', 'approveSelectedTopic')
    .addItem('❌ דחי נושא', 'rejectSelectedTopic')
    .addSeparator()
    .addItem('📧 שלח סיכום שבועי עכשיו', 'sendWeeklySummaryNow')
    .addItem('📧 שלח סיכום לאדם ספציפי...', 'sendSummaryToOne')
    .addSeparator()
    .addItem('🔄 רענן דשבורד', 'refreshDashboard')
    .addItem('⚙️ הגדר טריגר שבועי אוטומטי', 'setupWeeklyTrigger')
    .addSeparator()
    .addItem('🚀 אתחל מחדש (הגדרה ראשונית)', 'setupSpreadsheet')
    .addToUi();
}

function onOpen() {
  _setupMenu();
}

// ===== הוספת נושא חדש =====
function addNewTopic() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(CONFIG.SHEET_TOPICS);

  var ui = SpreadsheetApp.getUi();
  var titleResp = ui.prompt('נושא חדש', 'שם הנושא:', ui.ButtonSet.OK_CANCEL);
  if (titleResp.getSelectedButton() !== ui.Button.OK) return;
  var title = titleResp.getResponseText().trim();
  if (!title) return;

  var descResp = ui.prompt('נושא חדש', 'תיאור / פרטים (אפשרי לדלג):', ui.ButtonSet.OK_CANCEL);
  var desc = descResp.getSelectedButton() === ui.Button.OK ? descResp.getResponseText().trim() : '';

  // מציאת שורה הבאה + מספר רץ
  var lastRow = sh.getLastRow();
  var nextId = lastRow > 1 ? (sh.getRange(lastRow, COL.ID).getValue() || 0) + 1 : 1;

  var row = [
    nextId,
    new Date(),
    title,
    desc,
    '', // אחראי
    'בינונית',
    'חדש',
    '', // תאריך יעד
    '', // הערות
    'לא',
    '',
    '',
    'לא'
  ];

  sh.appendRow(row);
  _logAction('הוספת נושא', 'נושא מס\' ' + nextId + ': ' + title);

  // מעבר לשורה החדשה
  ss.setActiveSheet(sh);
  sh.getRange(lastRow + 1, COL.TITLE).activate();
  ui.alert('✅ הנושא נוסף בהצלחה!\n\nמלאי את שדות האחראי, עדיפות ותאריך יעד.');
}

// ===== אישור נושא (עינב) =====
function approveSelectedTopic() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(CONFIG.SHEET_TOPICS);
  var active = ss.getActiveSheet();

  if (active.getName() !== CONFIG.SHEET_TOPICS) {
    SpreadsheetApp.getUi().alert('⚠️ יש להיות בגיליון "נושאים" ולסמן את השורה הרצויה.');
    return;
  }

  var row = ss.getActiveRange().getRow();
  if (row <= 1) {
    SpreadsheetApp.getUi().alert('⚠️ בחרי שורת נושא (לא את הכותרת).');
    return;
  }

  var title = sh.getRange(row, COL.TITLE).getValue();
  var einNeeded = sh.getRange(row, COL.EINAV_NEEDED).getValue();

  if (einNeeded !== 'כן') {
    var confirm = SpreadsheetApp.getUi().alert(
      'שים לב',
      'הנושא לא סומן כ"דרוש אישור עינב".\nלאשר בכל זאת?',
      SpreadsheetApp.getUi().ButtonSet.YES_NO
    );
    if (confirm !== SpreadsheetApp.getUi().Button.YES) return;
  }

  sh.getRange(row, COL.EINAV_STATUS).setValue('אושר');
  sh.getRange(row, COL.EINAV_DATE).setValue(new Date());

  // עדכון סטטוס אוטומטי אם היה "ממתין לאישור"
  var currentStatus = sh.getRange(row, COL.STATUS).getValue();
  if (currentStatus === 'ממתין לאישור') {
    sh.getRange(row, COL.STATUS).setValue('בטיפול');
  }

  _logAction('אישור נושא', 'שורה ' + row + ': ' + title);
  _sendApprovalNotification(title, 'אושר', row, sh);

  SpreadsheetApp.getUi().alert('✅ הנושא אושר!\n\n"' + title + '"\n\nהאחראי קיבל הודעה.');
}

// ===== דחיית נושא =====
function rejectSelectedTopic() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(CONFIG.SHEET_TOPICS);

  if (ss.getActiveSheet().getName() !== CONFIG.SHEET_TOPICS) {
    SpreadsheetApp.getUi().alert('⚠️ יש להיות בגיליון "נושאים" ולסמן את השורה הרצויה.');
    return;
  }

  var row = ss.getActiveRange().getRow();
  if (row <= 1) return;

  var title = sh.getRange(row, COL.TITLE).getValue();
  var reasonResp = SpreadsheetApp.getUi().prompt(
    'דחיית נושא',
    'סיבת הדחייה (תישלח לאחראי):',
    SpreadsheetApp.getUi().ButtonSet.OK_CANCEL
  );
  if (reasonResp.getSelectedButton() !== SpreadsheetApp.getUi().Button.OK) return;

  var reason = reasonResp.getResponseText().trim();

  sh.getRange(row, COL.EINAV_STATUS).setValue('נדחה');
  sh.getRange(row, COL.EINAV_DATE).setValue(new Date());
  if (reason) {
    var existingNotes = sh.getRange(row, COL.NOTES).getValue();
    sh.getRange(row, COL.NOTES).setValue((existingNotes ? existingNotes + ' | ' : '') + 'סיבת דחייה: ' + reason);
  }

  _logAction('דחיית נושא', 'שורה ' + row + ': ' + title + ' | סיבה: ' + reason);
  _sendApprovalNotification(title, 'נדחה', row, sh, reason);

  SpreadsheetApp.getUi().alert('❌ הנושא נדחה.\n\nהאחראי קיבל הודעה.');
}

// ===== שליחת הודעה על אישור/דחייה =====
function _sendApprovalNotification(title, decision, row, sh, reason) {
  try {
    var owner = sh.getRange(row, COL.OWNER).getValue();
    var ownerEmail = _getEmailByName(owner);
    if (!ownerEmail) return;

    var ssUrl = SpreadsheetApp.getActiveSpreadsheet().getUrl();
    var decisionText = decision === 'אושר' ? '✅ אושר' : '❌ נדחה';
    var subject = 'עדכון נושא: ' + title + ' — ' + decisionText;

    var body = '<div dir="rtl" style="font-family: Arial, sans-serif;">';
    body += '<h2>עדכון מלשכת ראש המועצה</h2>';
    body += '<p>שלום ' + owner + ',</p>';
    body += '<p>הנושא <strong>"' + title + '"</strong> ' + (decision === 'אושר' ? '<span style="color:green">אושר</span>' : '<span style="color:red">נדחה</span>') + ' על ידי עינב.</p>';
    if (reason) body += '<p><strong>סיבה:</strong> ' + reason + '</p>';
    body += '<p><a href="' + ssUrl + '">לצפייה בגיליון</a></p>';
    body += '<hr><p style="font-size:11px;color:#888;">מערכת מעקב — לשכת ראש המועצה קרני שומרון</p>';
    body += '</div>';

    GmailApp.sendEmail(ownerEmail, subject, '', {
      from: CONFIG.SENDER,
      htmlBody: body,
      name: 'לשכת ראש המועצה'
    });
  } catch(e) {
    Logger.log('שגיאה בשליחת הודעת אישור: ' + e.message);
  }
}

// ===== סיכום שבועי =====
function sendWeeklySummary() {
  _doSendWeeklySummary(false);
}

function sendWeeklySummaryNow() {
  _doSendWeeklySummary(true);
}

function _doSendWeeklySummary(withConfirm) {
  if (withConfirm) {
    var confirm = SpreadsheetApp.getUi().alert(
      'שליחת סיכום שבועי',
      'האם לשלוח סיכום שבועי לכל חברי הלשכה עכשיו?',
      SpreadsheetApp.getUi().ButtonSet.YES_NO
    );
    if (confirm !== SpreadsheetApp.getUi().Button.YES) return;
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(CONFIG.SHEET_TOPICS);
  var data = sh.getDataRange().getValues();
  var headers = data[0];
  var ssUrl = ss.getUrl();
  var today = new Date();
  var dateStr = Utilities.formatDate(today, 'Asia/Jerusalem', 'dd/MM/yyyy');

  // איסוף נושאים פעילים לכל משתמש
  var activeStatuses = ['חדש','בתכנון','בטיפול','ממתין לאישור'];

  var byOwner = {};
  Object.keys(CONFIG.EMAILS).forEach(function(key) {
    byOwner[CONFIG.NAMES[CONFIG.EMAILS[key]]] = [];
  });
  byOwner['כולם'] = [];

  var pendingEinav = [];

  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (!row[COL.TITLE - 1]) continue;

    var status = row[COL.STATUS - 1];
    var owner = row[COL.OWNER - 1];
    var einNeeded = row[COL.EINAV_NEEDED - 1];
    var einStatus = row[COL.EINAV_STATUS - 1];

    if (activeStatuses.indexOf(status) === -1) continue;

    var topic = {
      id:       row[COL.ID - 1],
      title:    row[COL.TITLE - 1],
      desc:     row[COL.DESCRIPTION - 1],
      priority: row[COL.PRIORITY - 1],
      status:   status,
      dueDate:  row[COL.DUE_DATE - 1] ? Utilities.formatDate(new Date(row[COL.DUE_DATE - 1]), 'Asia/Jerusalem', 'dd/MM/yyyy') : '—',
      notes:    row[COL.NOTES - 1],
    };

    if (owner === 'כולם') {
      byOwner['כולם'].push(topic);
    } else if (byOwner[owner] !== undefined) {
      byOwner[owner].push(topic);
    }

    if (einNeeded === 'כן' && (!einStatus || einStatus === 'ממתין')) {
      pendingEinav.push(topic);
    }
  }

  // שליחה לכל אחד
  var allEmails = CONFIG.EMAILS;
  var sentCount = 0;

  Object.keys(allEmails).forEach(function(key) {
    var email = allEmails[key];
    var name = CONFIG.NAMES[email];
    var myTopics = (byOwner[name] || []).concat(byOwner['כולם'] || []);

    // לעינב — גם נושאים הממתינים לאישורה
    var isEinav = (email === CONFIG.EMAILS.einav);
    var extraSection = isEinav && pendingEinav.length > 0 ? pendingEinav : [];

    if (myTopics.length === 0 && extraSection.length === 0) return;

    var subject = '📋 סיכום שבועי — לשכת ראש המועצה | ' + dateStr;
    var html = _buildWeeklyEmailHtml(name, myTopics, extraSection, ssUrl, dateStr);

    try {
      GmailApp.sendEmail(email, subject, '', {
        from: CONFIG.SENDER,
        htmlBody: html,
        name: 'לשכת ראש המועצה'
      });
      sentCount++;
      _logAction('שליחת סיכום שבועי', 'נשלח ל: ' + name + ' (' + email + ')');
    } catch(e) {
      Logger.log('שגיאה בשליחה ל-' + email + ': ' + e.message);
    }
  });

  // סמן כנשלח
  for (var r = 2; r <= sh.getLastRow(); r++) {
    var s = sh.getRange(r, COL.STATUS).getValue();
    if (activeStatuses.indexOf(s) !== -1) {
      sh.getRange(r, COL.EMAIL_SENT).setValue(Utilities.formatDate(today, 'Asia/Jerusalem', 'dd/MM/yyyy'));
    }
  }

  if (withConfirm) {
    SpreadsheetApp.getUi().alert('✅ הסיכום השבועי נשלח!\n\nנשלח ל-' + sentCount + ' אנשים.');
  }
}

function _buildWeeklyEmailHtml(name, myTopics, pendingApproval, ssUrl, dateStr) {
  var priorityColor = { 'גבוהה': '#c5221f', 'בינונית': '#e37400', 'נמוכה': '#137333' };

  var html = '<div dir="rtl" style="font-family: Arial, sans-serif; max-width: 700px; margin: 0 auto;">';
  html += '<div style="background: #1a73e8; color: white; padding: 20px; border-radius: 8px 8px 0 0;">';
  html += '<h1 style="margin:0; font-size:22px;">📋 סיכום שבועי — לשכת ראש המועצה</h1>';
  html += '<p style="margin:5px 0 0 0; opacity:0.9;">' + dateStr + ' | שלום ' + name + '</p>';
  html += '</div>';
  html += '<div style="background: #f8f9fa; padding: 20px; border-radius: 0 0 8px 8px;">';

  if (myTopics.length > 0) {
    html += '<h2 style="color:#1a73e8;">הנושאים שלך (' + myTopics.length + ')</h2>';
    html += '<table style="width:100%; border-collapse:collapse; background:white; border-radius:8px; overflow:hidden;">';
    html += '<tr style="background:#e8f0fe;">';
    html += '<th style="padding:10px; text-align:right;">נושא</th>';
    html += '<th style="padding:10px; text-align:center; width:80px;">עדיפות</th>';
    html += '<th style="padding:10px; text-align:center; width:80px;">סטטוס</th>';
    html += '<th style="padding:10px; text-align:center; width:90px;">תאריך יעד</th>';
    html += '</tr>';

    myTopics.forEach(function(t) {
      var pColor = priorityColor[t.priority] || '#000';
      html += '<tr style="border-bottom:1px solid #e0e0e0;">';
      html += '<td style="padding:10px;"><strong>' + t.title + '</strong>';
      if (t.notes) html += '<br><span style="font-size:12px;color:#666;">' + t.notes + '</span>';
      html += '</td>';
      html += '<td style="padding:10px; text-align:center; color:' + pColor + '; font-weight:bold;">' + (t.priority||'—') + '</td>';
      html += '<td style="padding:10px; text-align:center;">' + t.status + '</td>';
      html += '<td style="padding:10px; text-align:center;">' + t.dueDate + '</td>';
      html += '</tr>';
    });
    html += '</table>';
  } else {
    html += '<p style="color:#666;">אין נושאים פעילים השבוע.</p>';
  }

  if (pendingApproval && pendingApproval.length > 0) {
    html += '<h2 style="color:#e37400; margin-top:30px;">⏳ ממתינים לאישורך (' + pendingApproval.length + ')</h2>';
    html += '<table style="width:100%; border-collapse:collapse; background:white; border-radius:8px; overflow:hidden;">';
    pendingApproval.forEach(function(t) {
      html += '<tr style="border-bottom:1px solid #fce8e6;">';
      html += '<td style="padding:10px; background:#fff8f0;"><strong>' + t.title + '</strong>';
      if (t.desc) html += '<br><span style="font-size:12px;color:#666;">' + t.desc + '</span>';
      html += '</td>';
      html += '<td style="padding:10px; text-align:center; width:100px; background:#fff8f0;">יעד: ' + t.dueDate + '</td>';
      html += '</tr>';
    });
    html += '</table>';
    html += '<p style="margin-top:10px;"><a href="' + ssUrl + '" style="background:#1a73e8;color:white;padding:10px 20px;border-radius:5px;text-decoration:none;font-weight:bold;">לאישור בגיליון ←</a></p>';
  }

  html += '<div style="margin-top:30px; padding-top:15px; border-top:1px solid #e0e0e0;">';
  html += '<a href="' + ssUrl + '" style="color:#1a73e8;">לצפייה בגיליון המלא</a>';
  html += ' &nbsp;|&nbsp; <span style="color:#888; font-size:12px;">מערכת מעקב לשכה — קרני שומרון</span>';
  html += '</div>';
  html += '</div></div>';

  return html;
}

// ===== שליחה לאדם ספציפי =====
function sendSummaryToOne() {
  var ui = SpreadsheetApp.getUi();
  var names = Object.values(CONFIG.NAMES);
  var nameList = names.join('\n');
  var resp = ui.prompt('שלח סיכום לאדם ספציפי', 'הכנס שם:\n' + nameList, ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;

  var name = resp.getResponseText().trim();
  var email = _getEmailByName(name);
  if (!email) {
    ui.alert('לא נמצא: ' + name);
    return;
  }

  // TODO: שלח רק לאותו אדם — אפשר להרחיב
  ui.alert('בקרוב! תכונה זו תשלח ל-' + name + ' (' + email + ').');
}

// ===== טריגר שבועי =====
function setupWeeklyTrigger() {
  // מחק טריגרים קיימים של הפונקציה
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(t) {
    if (t.getHandlerFunction() === 'sendWeeklySummary') {
      ScriptApp.deleteTrigger(t);
    }
  });

  // יצור טריגר חדש — כל יום ראשון ב-8 בבוקר
  ScriptApp.newTrigger('sendWeeklySummary')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.SUNDAY)
    .atHour(8)
    .create();

  _logAction('הגדרת טריגר', 'טריגר שבועי הוגדר — כל יום ראשון ב-8:00');
  SpreadsheetApp.getUi().alert('✅ טריגר שבועי הוגדר!\n\nהסיכום ישלח כל יום ראשון בשעה 8:00.');
}

// ===== רענון דשבורד =====
function refreshDashboard() {
  _setupDashboard(SpreadsheetApp.getActiveSpreadsheet());
  SpreadsheetApp.getActiveSpreadsheet().setActiveSheet(
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_DASHBOARD)
  );
  SpreadsheetApp.getUi().alert('✅ הדשבורד רוענן!');
}

// ===== עזר: לוג =====
function _logAction(action, details) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName(CONFIG.SHEET_LOG);
    if (!sh) return;
    var user = Session.getActiveUser().getEmail() || 'לא ידוע';
    sh.appendRow([new Date(), user, action, details]);
  } catch(e) {}
}

// ===== עזר: מייל לפי שם =====
function _getEmailByName(name) {
  for (var email in CONFIG.NAMES) {
    if (CONFIG.NAMES[email] === name) return email;
  }
  return null;
}
