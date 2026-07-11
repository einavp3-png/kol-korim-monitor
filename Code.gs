// ============================================================
// Code.gs — גרסה 12 — מערכת קולות קוראים — קרני שומרון
// ============================================================

const SHEET_ID      = '1NEsb7qWjnMPWRYiMY7GhJ4etfNxie7TMfMr7nuRgDnA';
const DRIVE_ROOT_ID = '1cbV-fuUKjrmtSEztdntQ1macfSPo8MOa';
const GMAIL_QUERY   = 'from:office@kolmagen.co.il after:2026/01/01';

const COL = {
  CALL_NUMBER:   0,
  NAME:          1,
  MINISTRY:      2,
  STATUS:        3,
  PUBLISH_DATE:  4,
  DEADLINE:      5,
  CATEGORIES:    6,
  SUPPORT_LINK:  7,
  DRIVE_FOLDER:  8,
  PROCESSED_IDS: 9,
  NOTES:         10,
  BUDGET:        11,
  MATCHING:      12,
  REGION:        13,
  QUESTIONS_DATE:14,
  DESCRIPTION:   15,
  RESPONSIBLE:   16
};

const HEADERS = [
  "מס' קול קורא", 'שם הקול קורא', 'משרד מפרסם', 'סטטוס',
  'תאריך פרסום', 'הגשה עד', 'קטגוריות',
  'קישור למבחן תמיכה', 'תיקיית Drive', 'מזהי מיילים', 'הערות',
  'תקציב (ש"ח)', 'השתתפות עצמית', 'אזור', 'מועד שאלות', 'תיאור (קול מגן)', 'אחראי'
];

const ISRAELI_MINISTRIES = [
  'משרד החינוך', 'משרד הבריאות', 'משרד הפנים', 'משרד האוצר',
  'משרד הרווחה והשירותים החברתיים', 'משרד הרווחה',
  'משרד התחבורה והבטיחות בדרכים', 'משרד התחבורה',
  'משרד התרבות והספורט', 'משרד התרבות',
  'משרד החקלאות ופיתוח הכפר', 'משרד החקלאות',
  'משרד הביטחון', 'משרד המשפטים',
  'משרד הבינוי והשיכון', 'משרד הבינוי', 'משרד השיכון',
  'משרד העבודה', 'משרד הכלכלה והתעשייה', 'משרד הכלכלה',
  'משרד האנרגיה והתשתיות', 'משרד האנרגיה',
  'משרד הגנת הסביבה', 'משרד הסביבה',
  'משרד התיירות', 'משרד המדע והטכנולוגיה', 'משרד המדע',
  'משרד התקשורת', 'משרד הדיגיטל הלאומי', 'משרד הדיגיטל',
  'משרד ירושלים ומסורת יהודית', 'משרד ירושלים',
  'משרד הדתות', 'משרד החוץ', 'משרד ראש הממשלה',
  'משרד העלייה והקליטה', 'משרד העלייה',
  'המשרד לשיתוף פעולה אזורי', 'המשרד לביטחון לאומי',
  'המשרד לשירותי דת', 'המשרד לענייני דיאספורה',
  'המשרד לקידום מעמד האישה', 'המשרד לפיתוח הנגב והגליל',
  'המשרד לשוויון חברתי', 'המשרד לנושאים אסטרטגיים',
  'קרן קימת לישראל', 'קק"ל',
  'רשות מקרקעי ישראל', 'רשות הטבע והגנים',
  'המוסד לביטוח לאומי', 'ביטוח לאומי'
];

// ───────── WEB APP ─────────

function doGet(e) {
  var action = e && e.parameter && e.parameter.action;
  if (action === 'getData') {
    return ContentService
      .createTextOutput(JSON.stringify(getSheetData()))
      .setMimeType(ContentService.MimeType.JSON);
  }

  var callId = e && e.parameter && e.parameter.id;
  if (callId) {
    var tmpl = HtmlService.createTemplateFromFile('callDetails');
    tmpl.callId = callId;
    tmpl.appUrl = ScriptApp.getService().getUrl();
    return tmpl.evaluate()
      .setTitle('פרטי קול קורא')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  var tmpl = HtmlService.createTemplateFromFile('dashboard');
  tmpl.data = JSON.stringify(getSheetData());
  tmpl.url  = ScriptApp.getService().getUrl();
  return tmpl.evaluate()
    .setTitle('קולות קוראים — קרני שומרון')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  var body = JSON.parse(e.postData.contents);
  if (body.action === 'updateStatus') {
    updateCallStatus(body.callNumber, body.status);
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ───────── DATA ─────────

function getSheetData() {
  var ss    = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName('קולות קוראים');
  if (!sheet) return { calls: [] };
  var rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return { calls: [] };
  var calls = [];
  for (var i = 1; i < rows.length; i++) {
    var r  = rows[i];
    var cn = String(r[COL.CALL_NUMBER] || '').trim();
    var nm = (r[COL.NAME] instanceof Date) ? '' : String(r[COL.NAME] || '').trim();
    if (!cn && !nm) continue;
    calls.push({
      callNumber:    cn,
      name:          nm,
      ministry:      String(r[COL.MINISTRY]      || '').trim(),
      status:        String(r[COL.STATUS]         || 'חדש').trim(),
      publishDate:   formatCellDate(r[COL.PUBLISH_DATE]),
      deadline:      formatCellDate(r[COL.DEADLINE]),
      categories:    String(r[COL.CATEGORIES]     || '').trim(),
      supportLink:   String(r[COL.SUPPORT_LINK]   || '').trim(),
      driveFolder:   String(r[COL.DRIVE_FOLDER]   || '').trim(),
      notes:         String(r[COL.NOTES]          || '').trim(),
      budget:        String(r[COL.BUDGET]         || '').trim(),
      matching:      String(r[COL.MATCHING]       || '').trim(),
      region:        String(r[COL.REGION]         || '').trim(),
      questionsDate: formatCellDate(r[COL.QUESTIONS_DATE]),
      description:   String(r[COL.DESCRIPTION]    || '').trim(),
      responsible:   String(r[COL.RESPONSIBLE]    || '').trim()
    });
  }
  return { calls: calls };
}

function getCallDetails(callNumber) {
  var data = getSheetData();
  for (var i = 0; i < data.calls.length; i++) {
    var call = data.calls[i];
    if (call.callNumber === callNumber) {
      // אם אין תיאור בגיליון — שלוף בזמן אמת מקול מגן
      if (!call.description && call.notes) {
        var km = String(call.notes).match(/kolmagen:([^\s|]+)/);
        if (km) {
          try {
            var desc = getKolmagenDescription_(km[1]);
            if (desc) {
              call.description = desc;
              // שמור בגיליון לפעם הבאה
              var ss = SpreadsheetApp.openById(SHEET_ID);
              var sheet = ss.getSheetByName('קולות קוראים');
              var rows = sheet.getDataRange().getValues();
              for (var r = 1; r < rows.length; r++) {
                if (String(rows[r][COL.CALL_NUMBER]).trim() === callNumber) {
                  sheet.getRange(r + 1, COL.DESCRIPTION + 1).setValue(desc);
                  break;
                }
              }
            }
          } catch(e) { Logger.log('getKolmagenDescription_ failed: ' + e); }
        }
      }
      return call;
    }
  }
  return null;
}

function getKolmagenDescription_(callId) {
  var calls = kolmagenGetCalls_();
  for (var i = 0; i < calls.length; i++) {
    if (calls[i].id === callId) return String(calls[i].description || '');
  }
  return '';
}

function updateCallFinancials(callNumber, budget, matching) {
  var ss    = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName('קולות קוראים') || ss.getSheets()[0];
  var data  = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][COL.CALL_NUMBER]).trim() === String(callNumber).trim()) {
      if (budget  !== undefined) sheet.getRange(i+1, COL.BUDGET+1).setValue(budget);
      if (matching !== undefined) sheet.getRange(i+1, COL.MATCHING+1).setValue(matching);
      return true;
    }
  }
  return false;
}

function formatCellDate(val) {
  if (!val) return '';
  if (val instanceof Date)
    return Utilities.formatDate(val, 'Asia/Jerusalem', 'dd/MM/yyyy');
  var s = String(val);
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) {
    var p = s.slice(0,10).split('-');
    return p[2] + '/' + p[1] + '/' + p[0];
  }
  return s;
}

function getResponsibleList() {
  var ss    = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName('הגדרות');
  if (!sheet) return [];
  var vals = sheet.getRange('A2:A' + sheet.getLastRow()).getValues();
  return vals.map(function(r){ return String(r[0]).trim(); }).filter(Boolean);
}

function saveResponsible(callNumber, name) {
  name = String(name || '').trim();
  var ss    = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName('קולות קוראים');
  var data  = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][COL.CALL_NUMBER]).trim() === String(callNumber).trim()) {
      sheet.getRange(i + 1, COL.RESPONSIBLE + 1).setValue(name);
      if (name) addToResponsibleList_(name);
      return true;
    }
  }
  return false;
}

function addToResponsibleList_(name) {
  name = String(name || '').trim();
  if (!name) return;
  var ss    = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName('הגדרות');
  if (!sheet) { initSettingsSheet_(); sheet = ss.getSheetByName('הגדרות'); }
  var existing = sheet.getRange('A2:A' + Math.max(sheet.getLastRow(), 2)).getValues()
    .map(function(r){ return String(r[0]).trim().toLowerCase(); });
  if (existing.indexOf(name.toLowerCase()) === -1) {
    sheet.appendRow([name]);
  }
}

function updateCallStatus(callNumber, status) {
  var ss    = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName('קולות קוראים');
  var data  = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][COL.CALL_NUMBER]).trim() === callNumber) {
      sheet.getRange(i + 1, COL.STATUS + 1).setValue(status);
      return;
    }
  }
}

// ───────── EMAIL SCANNING ─────────

function scanEmails() {
  var ss    = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName('קולות קוראים');

  var existingNumbers = {};
  var processedMsgIds = {};

  if (sheet.getLastRow() > 1) {
    var existing = sheet.getDataRange().getValues().slice(1);
    for (var i = 0; i < existing.length; i++) {
      var r = existing[i];
      if (r[COL.CALL_NUMBER])
        existingNumbers[String(r[COL.CALL_NUMBER]).trim()] = true;
      if (r[COL.PROCESSED_IDS]) {
        String(r[COL.PROCESSED_IDS]).split(',').forEach(function(id) {
          if (id.trim()) processedMsgIds[id.trim()] = true;
        });
      }
    }
  }

  var threads = GmailApp.search(GMAIL_QUERY, 0, 200);
  var added = 0;

  for (var t = 0; t < threads.length; t++) {
    var msgs = threads[t].getMessages();
    for (var m = 0; m < msgs.length; m++) {
      var msg   = msgs[m];
      var msgId = msg.getId();
      if (processedMsgIds[msgId]) continue;

      var html      = msg.getBody();
      var plainText = stripHtml(html);
      var callNumber = extractCallNumber(plainText);

      if (callNumber && existingNumbers[callNumber]) {
        Logger.log('כפילות — מדלג: ' + callNumber);
        markMsgProcessed(sheet, msgId, callNumber);
        processedMsgIds[msgId] = true;
        continue;
      }

      var name        = extractCallName(plainText, msg.getSubject());
      var ministry    = extractMinistry(plainText);
      var categories  = extractCategories(plainText);
      var pubDate     = extractDate(plainText, 'תאריך פרסום הקול הקורא');
      var deadline    = extractDate(plainText, 'הגשה עד תאריך');
      var supportLink = extractSupportLink(html, plainText);

      if (!name && !callNumber) {
        processedMsgIds[msgId] = true;
        continue;
      }

      var folderLabel = (callNumber || '') + (name ? ' — ' + name.substring(0, 50) : '');
      var folder = getOrCreateFolder(folderLabel.trim() || 'קול קורא');

      var attachments = msg.getAttachments();
      for (var a = 0; a < attachments.length; a++) {
        try { folder.createFile(attachments[a]); } catch(err) {
          Logger.log('שגיאת קובץ מצורף: ' + err);
        }
      }

      downloadLinkedDocuments(html, folder);

      var row = new Array(HEADERS.length).fill('');
      row[COL.CALL_NUMBER]    = callNumber   || '';
      row[COL.NAME]           = name         || '';
      row[COL.MINISTRY]       = ministry     || '';
      row[COL.STATUS]         = 'חדש';
      row[COL.PUBLISH_DATE]   = pubDate      || '';
      row[COL.DEADLINE]       = deadline     || '';
      row[COL.CATEGORIES]     = categories   || '';
      row[COL.SUPPORT_LINK]   = supportLink  || '';
      row[COL.DRIVE_FOLDER]   = folder.getId();
      row[COL.PROCESSED_IDS]  = msgId;
      row[COL.NOTES]          = '';
      row[COL.BUDGET]         = '';
      row[COL.MATCHING]       = '';
      row[COL.REGION]         = '';
      row[COL.QUESTIONS_DATE] = '';

      sheet.appendRow(row);

      if (callNumber) existingNumbers[callNumber] = true;
      processedMsgIds[msgId] = true;
      added++;
      Logger.log('נוסף: ' + (callNumber || '') + ' — ' + (name || '(ללא שם)'));
    }
  }

  Logger.log('סריקה הסתיימה. נוספו: ' + added);
  return added;
}

function markMsgProcessed(sheet, msgId, callNumber) {
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][COL.CALL_NUMBER]).trim() === callNumber) {
      var cell = sheet.getRange(i + 1, COL.PROCESSED_IDS + 1);
      var cur  = String(cell.getValue());
      if (cur.indexOf(msgId) === -1)
        cell.setValue(cur ? cur + ',' + msgId : msgId);
      return;
    }
  }
}

function downloadLinkedDocuments(html, folder) {
  // מוריד את כל קישורי המסמכים — PDF, Word, Excel, וגם קישורים עם מילות מפתח
  var urlsFound = {};

  // שלב 1: כל קישור שמסתיים בסיומת מסמך
  var extPattern = /href=["']([^"']+\.(pdf|doc|docx|xls|xlsx))["']/gi;
  var m;
  while ((m = extPattern.exec(html)) !== null) {
    var u = m[1];
    if (/^https?:\/\//i.test(u)) urlsFound[u] = true;
  }

  // שלב 2: קישורים שהטקסט שלהם מכיל מילות מפתח (גם אם אין סיומת ברורה)
  var kwPattern = /href=["']([^"']+)["'][^>]*>([^<]*(?:נספח|קריטריונים|הוראות|טופס|מסמך|criteria|annex)[^<]*)</gi;
  while ((m = kwPattern.exec(html)) !== null) {
    var u2 = m[1];
    if (/^https?:\/\//i.test(u2)) urlsFound[u2] = true;
  }

  var downloaded = 0;
  for (var url in urlsFound) {
    if (downloaded >= 15) break;
    try {
      var resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
      if (resp.getResponseCode() === 200) {
        var blob  = resp.getBlob();
        var fname = decodeURIComponent(url.split('/').pop().split('?')[0]) || ('document_' + downloaded + '.pdf');
        blob.setName(fname);
        folder.createFile(blob);
        downloaded++;
        Logger.log('הורד: ' + fname + ' מ-' + url);
      } else {
        Logger.log('HTTP ' + resp.getResponseCode() + ' מ-' + url);
      }
    } catch(err) {
      Logger.log('שגיאת הורדה מ-' + url + ': ' + err);
    }
  }
  Logger.log('downloadLinkedDocuments: הורדו ' + downloaded + ' קבצים');
}

/**
 * חוזר על כל המיילים הקיימים ומוריד קבצים לתיקיות Drive שעדיין ריקות
 * הרץ אחרי תיקון downloadLinkedDocuments
 */
function redownloadMissingDocuments() {
  Logger.log('=== redownloadMissingDocuments ===');
  var ss    = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName('קולות קוראים');
  if (!sheet || sheet.getLastRow() <= 1) { Logger.log('אין נתונים'); return; }

  var data = sheet.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    var row        = data[i];
    var callNumber = String(row[COL.CALL_NUMBER]   || '').trim();
    var folderId   = String(row[COL.DRIVE_FOLDER]  || '').trim();
    var msgIds     = String(row[COL.PROCESSED_IDS] || '').trim();

    if (!folderId || !msgIds) continue;

    // בדוק אם התיקייה ריקה
    var folder = DriveApp.getFolderById(folderId);
    var files  = folder.getFiles();
    if (files.hasNext()) {
      Logger.log('דולג (יש קבצים): ' + callNumber);
      continue;
    }

    // חפש את המיילים לפי מזהים
    var ids = msgIds.split(',');
    Logger.log('מחפש מסמכים עבור: ' + callNumber + ' (' + ids.length + ' מיילים)');
    for (var j = 0; j < ids.length; j++) {
      try {
        var msg  = GmailApp.getMessageById(ids[j].trim());
        var html = msg.getBody();

        // הורד קבצים מצורפים
        var attachments = msg.getAttachments();
        for (var a = 0; a < attachments.length; a++) {
          try { folder.createFile(attachments[a]); } catch(e) {}
        }

        // הורד קישורים
        downloadLinkedDocuments(html, folder);
      } catch(err) {
        Logger.log('שגיאה בטיפול במייל ' + ids[j] + ': ' + err);
      }
    }
    Utilities.sleep(1000);
  }
  Logger.log('=== סיום redownloadMissingDocuments ===');
}

// ───────── KKL / CALL PAGE SCRAPING ─────────

/**
 * עדכון תקציב + השתתפות עצמית לכל הקולות הקוראים
 * משתמש ב-supportLink (KKL/GOV) שכבר חולץ מהמייל
 * הרץ אחרי scanEmails
 */
function enrichAllCallsFromGovIl() {
  var ss    = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName('קולות קוראים');
  if (!sheet || sheet.getLastRow() <= 1) { Logger.log('אין נתונים'); return; }

  var data = sheet.getDataRange().getValues();
  var updated = 0;

  for (var i = 1; i < data.length; i++) {
    var row         = data[i];
    var callNumber  = String(row[COL.CALL_NUMBER]  || '').trim();
    var budget      = String(row[COL.BUDGET]       || '').trim();
    var matching    = String(row[COL.MATCHING]     || '').trim();
    var supportLink = String(row[COL.SUPPORT_LINK] || '').trim();

    if (budget && matching) continue;
    if (!supportLink) {
      Logger.log('דולג (אין קישור): ' + callNumber);
      continue;
    }

    Logger.log('מאתר נתונים עבור: ' + callNumber + ' | ' + supportLink);
    var result = scrapeCallPageForFinancials(supportLink);
    if (!result) { Utilities.sleep(500); continue; }

    if (result.budget && !budget)
      sheet.getRange(i + 1, COL.BUDGET + 1).setValue(result.budget);
    if (result.matching && !matching)
      sheet.getRange(i + 1, COL.MATCHING + 1).setValue(result.matching);
    if (result.questionsDate && !String(row[COL.QUESTIONS_DATE] || '').trim())
      sheet.getRange(i + 1, COL.QUESTIONS_DATE + 1).setValue(result.questionsDate);

    updated++;
    Utilities.sleep(1500);
  }

  Logger.log('enrichAllCallsFromGovIl: עודכנו ' + updated + ' שורות');
  return updated;
}

/**
 * גרידת עמוד KKL/GOV לפי URL קיים — מחזיר { budget, matching, questionsDate }
 * שלב 1: גרד HTML של העמוד
 * שלב 2: חפש PDF בעמוד
 * שלב 3: הורד PDF וחלץ טקסט דרך Drive OCR
 */
function scrapeCallPageForFinancials(url) {
  if (!url) return null;

  var headers = {
    'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
    'Accept-Language': 'he,en;q=0.9',
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120.0.0.0 Safari/537.36'
  };

  try {
    var resp = UrlFetchApp.fetch(url, {
      method: 'get',
      headers: headers,
      muteHttpExceptions: true,
      followRedirects: true
    });
    var code = resp.getResponseCode();
    Logger.log('scrapeCallPage HTTP ' + code + ' מ-' + url);
    if (code !== 200) return null;

    var html = resp.getContentText();

    // נסה לחלץ נתונים מה-HTML ישירות
    var plainText = stripHtml(html);
    var result = extractFinancialData(plainText);

    // אם לא נמצא — חפש PDF בעמוד
    if (!result.budget || !result.matching) {
      var pdfUrl = findPdfInHtml(html, url);
      if (pdfUrl) {
        Logger.log('נמצא PDF: ' + pdfUrl);
        var pdfResult = extractDataFromPdfUrl(pdfUrl);
        if (pdfResult) {
          result.budget        = result.budget        || pdfResult.budget;
          result.matching      = result.matching      || pdfResult.matching;
          result.questionsDate = result.questionsDate || pdfResult.questionsDate;
        }
      }
    }

    return result;
  } catch(err) {
    Logger.log('scrapeCallPageForFinancials שגיאה: ' + err);
    return null;
  }
}

// מציאת קישור PDF בתוך HTML
function findPdfInHtml(html, baseUrl) {
  // העדף PDF שנראה כמסמך קול קורא
  var patterns = [
    /href=["']([^"']*(?:kol[_\-]?kor|מבחן|תנאי|נוהל|תמיכה|criteria)[^"']*\.pdf[^"']*)["']/i,
    /href=["']([^"']+\.pdf)["']/i
  ];
  for (var p = 0; p < patterns.length; p++) {
    var m = html.match(patterns[p]);
    if (m) {
      var pdfUrl = m[1];
      if (!/^https?:\/\//.test(pdfUrl)) {
        var base = baseUrl.match(/^(https?:\/\/[^\/]+)/);
        pdfUrl = base ? base[1] + (pdfUrl.charAt(0) === '/' ? '' : '/') + pdfUrl : pdfUrl;
      }
      return pdfUrl;
    }
  }
  return null;
}

// הורדת PDF מ-URL וחילוץ טקסט דרך Drive OCR
function extractDataFromPdfUrl(pdfUrl) {
  if (!pdfUrl) return null;
  try {
    var resp = UrlFetchApp.fetch(pdfUrl, {
      method: 'get',
      muteHttpExceptions: true,
      followRedirects: true,
      headers: { 'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36' }
    });
    if (resp.getResponseCode() !== 200) {
      Logger.log('PDF HTTP ' + resp.getResponseCode() + ' מ-' + pdfUrl);
      return null;
    }
    var blob = resp.getBlob();
    Logger.log('PDF גודל: ' + blob.getBytes().length + ' bytes');

    // המר ל-Google Doc לחילוץ טקסט (דורש Drive Advanced Service)
    var resource = { title: 'gov_temp_' + new Date().getTime(), mimeType: 'application/pdf' };
    var driveFile;
    try {
      driveFile = Drive.Files.insert(resource, blob, { convert: true });
    } catch(driveErr) {
      Logger.log('Drive.Files.insert שגיאה — וודא שDrive Advanced Service מופעל: ' + driveErr);
      return null;
    }

    var docText = '';
    try {
      var doc = DocumentApp.openById(driveFile.id);
      docText = doc.getBody().getText();
      Logger.log('טקסט מ-PDF (200 תווים ראשונים): ' + docText.substring(0, 200));
    } catch(docErr) {
      Logger.log('DocumentApp שגיאה: ' + docErr);
    }
    try { Drive.Files.remove(driveFile.id); } catch(e) {}

    if (!docText) return null;
    return extractFinancialData(docText);
  } catch(err) {
    Logger.log('extractDataFromPdfUrl שגיאה: ' + err);
    return null;
  }
}

// בדיקה ידנית — שנה את ה-URL לקישור KKL אמיתי מהגיליון
function testScrapeCallPage() {
  var TEST_URL = 'https://www.kkl.org.il/...'; // הדבק כאן קישור מהגיליון
  Logger.log('בודק URL: ' + TEST_URL);
  var result = scrapeCallPageForFinancials(TEST_URL);
  Logger.log('תוצאה: ' + JSON.stringify(result, null, 2));
}

// ───────── FINANCIAL DATA EXTRACTION ─────────

function extractFinancialData(text) {
  var result = { budget: '', matching: '', questionsDate: '' };
  var NIS = '(?:ש"ח|שקל(?:ים)?|₪)';

  var budgetPatterns = [
    // היקף התקציב / היקף המענק עם סכום
    new RegExp('(?:היקף\\s+התקציב|היקף\\s+המענק|היקף\\s+התמיכה|סך\\s+התקציב)[^\\d\\n]{0,50}([\\d,]+)\\s*' + NIS),
    // סכום / מענק / תמיכה
    new RegExp('(?:סך\\s+המענק|סכום\\s+המענק|תקציב\\s+כולל|סכום\\s+התמיכה|סה"כ\\s+תמיכה|מסגרת\\s+תקציבית)[^\\d\\n]{0,30}([\\d,]+)\\s*' + NIS),
    // עד X ש"ח / ₪
    new RegExp('עד\\s+([\\d,]+)\\s*' + NIS),
    // X ש"ח לפרויקט / לרשות / למוסד
    new RegExp('([\\d,]+)\\s*' + NIS + '\\s*(?:לכל|לפרויקט|למוסד|לרשות|לזוכה)'),
    // מענק בסך / בסכום של
    new RegExp('(?:מענק|תמיכה|מימון)\\s+(?:בסך|בסכום(?:\\s+של)?)\\s+([\\d,]+)\\s*' + NIS),
  ];
  for (var b = 0; b < budgetPatterns.length; b++) {
    var bm = text.match(budgetPatterns[b]);
    if (bm) { result.budget = bm[1].replace(/,/g, ''); break; }
  }

  var matchingPatterns = [
    /(?:השתתפות\s+עצמית|מימון\s+עצמי|החלק\s+העצמי|תרומה\s+עצמית)[^\d\n%]{0,40}(\d+(?:\.\d+)?)\s*%/,
    /(\d+(?:\.\d+)?)\s*%\s*(?:השתתפות\s+עצמית|מימון\s+עצמי)/,
    /(?:ממומן\s+בשיעור|שיעור\s+המימון|שיעור\s+ההשתתפות)[^\d\n]{0,20}(\d+(?:\.\d+)?)\s*%/,
    /(?:לפחות|לא\s+פחות\s+מ)[^\d\n%]{0,20}(\d+(?:\.\d+)?)\s*%\s*(?:מימון\s+עצמי|השתתפות)/,
  ];
  for (var m = 0; m < matchingPatterns.length; m++) {
    var mm = text.match(matchingPatterns[m]);
    if (mm) { result.matching = mm[1] + '%'; break; }
  }

  var qPatterns = [
    /(?:הגשת\s+שאלות|מועד\s+שאלות|שאלות\s+הבהרה\s+עד|אחרון\s+להגשת\s+שאלות)[^\d\n]{0,30}(\d{1,2})[\/\.\-](\d{1,2})[\/\.\-](\d{4})/,
    /(\d{1,2})[\/\.\-](\d{1,2})[\/\.\-](\d{4})[^\n]{0,30}(?:שאלות|הבהרה)/
  ];
  for (var q = 0; q < qPatterns.length; q++) {
    var qm = text.match(qPatterns[q]);
    if (qm) {
      result.questionsDate = qm[1].padStart(2,'0') + '/' + qm[2].padStart(2,'0') + '/' + qm[3];
      break;
    }
  }

  return result;
}

// ───────── EXTRACTION HELPERS ─────────

function stripHtml(html) {
  return html
    .replace(/<style[^>]*>[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[^>]*>[\s\S]*?<\/script>/gi, ' ')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/p>/gi, '\n')
    .replace(/<\/div>/gi, '\n')
    .replace(/<\/tr>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/g, ' ')
    .replace(/&amp;/g, '&')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/[ \t]+/g, ' ')
    .trim();
}

function extractCallNumber(text) {
  var m = text.match(/מס[''׳`״]?\s*קול\s*קורא\s*[:\-]?\s*([0-9][0-9\/\-]*)/);
  if (m) return m[1].trim();
  m = text.match(/מספר\s*קול\s*קורא\s*[:\-]?\s*([0-9][0-9\/\-]*)/);
  if (m) return m[1].trim();
  return null;
}

function extractCallName(text, subject) {
  var nameMarkers = ['שם הקול קורא', 'שם קול קורא', 'שם הקול הקורא'];
  var after = null;

  for (var mi = 0; mi < nameMarkers.length; mi++) {
    var idx = text.indexOf(nameMarkers[mi]);
    if (idx !== -1) {
      var candidate = text.substring(idx + nameMarkers[mi].length).replace(/^[\s:]+/, '').trim();
      var nextField = candidate.search(/\nמשרד מפרסם|\nקטגוריות|\nקישור|\nתאריך פרסום|\nהגשה עד|\nפרטי/);
      if (nextField > 0) candidate = candidate.substring(0, nextField).trim();
      if (candidate.length > 5) { after = candidate; break; }
    }
  }

  if (!after) {
    var descIdx = text.indexOf('תיאור הקול הקורא');
    if (descIdx !== -1) {
      var descAfter = text.substring(descIdx + 'תיאור הקול הקורא'.length).replace(/^[\s:]+/, '').trim();
      var descEnd = descAfter.search(/\nפרטי הקול|\nמשרד מפרסם|\nקטגוריות/);
      if (descEnd > 0) descAfter = descAfter.substring(0, descEnd).trim();
      if (descAfter.length > 5) after = descAfter;
    }
  }

  if (!after) return null;

  after = after.replace(/^קול\s+קורא\s+מס[''׳`״]?\s*\S+\s+/, '').trim();
  after = after.replace(/^למימון/, 'מימון').trim();

  var yearMatch = after.match(/([\s\S]*?לשנת\s+\d{4})/);
  if (yearMatch && yearMatch[1].length > 5) after = yearMatch[1].trim();

  var descStop = after.search(/\s+(?:הוא|הינו|אחד|המימון|מיזמים|מסייע|ניתן\s+להגיש|העומד|הכולל|באמצעות)/);
  if (descStop > 10) after = after.substring(0, descStop).trim();

  if (after.length > 90) {
    after = after.substring(0, 90);
    var sp = after.lastIndexOf(' ');
    if (sp > 50) after = after.substring(0, sp);
  }

  return after.length > 3 ? after : null;
}

function extractMinistry(text) {
  var idx = text.indexOf('משרד מפרסם');
  if (idx === -1) return null;
  var after = text.substring(idx + 'משרד מפרסם'.length).replace(/^[\s:]+/, '').trim();
  var stop = after.search(/\nקטגוריות|\nקישור|\nתאריך|\nהגשה|\nפרטי/);
  var segment = stop > 0 ? after.substring(0, stop).trim() : after.substring(0, 80).trim();

  for (var i = 0; i < ISRAELI_MINISTRIES.length; i++) {
    if (segment.indexOf(ISRAELI_MINISTRIES[i]) !== -1)
      return ISRAELI_MINISTRIES[i];
  }

  var m = segment.match(/^((?:ה?משרד|רשות|המוסד|ביטוח)\s+[א-ת"'״׳\s]{2,40})/);
  if (m) return m[1].trim().substring(0, 40);

  return segment.substring(0, 40) || null;
}

function extractCategories(text) {
  var idx = text.indexOf('קטגוריות');
  if (idx === -1) return null;
  var after = text.substring(idx + 'קטגוריות'.length).replace(/^[\s:]+/, '').trim();
  var stop = after.search(/קישור|תאריך|הגשה|פרטי|משרד|סטטוס|סוג\s+בקשה|נושא|מהות/);
  var result = stop > 0 ? after.substring(0, stop).trim() : after.substring(0, 150).trim();
  result = result.replace(/\n/g, ', ').replace(/,\s*,/g, ',').replace(/^,|,$/g, '').trim();
  return result || null;
}

function extractDate(text, label) {
  var idx = text.indexOf(label);
  if (idx === -1) return null;
  var after = text.substring(idx + label.length, idx + label.length + 80);
  var m = after.match(/(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{4})/);
  if (!m) return null;
  return m[3] + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0');
}

function extractSupportLink(html, plainText) {
  // שלב 1: חפש לפי תוויות מפורשות ב-HTML
  var labels = ['קישור למבחן תמיכה', 'קישור לקול הקורא', 'לינק לקול הקורא', 'קישור לאתר', 'לחץ כאן', 'למידע נוסף'];
  for (var li = 0; li < labels.length; li++) {
    var idx = html.indexOf(labels[li]);
    if (idx !== -1) {
      var segment = html.substring(Math.max(0, idx - 400), idx + 400);
      var m = segment.match(/href=["']([^"']+)["']/i);
      if (m) {
        var url = m[1];
        if (/^mailto:/i.test(url)) continue;
        if (!/^https?:\/\//i.test(url)) url = 'https:' + url;
        if (/kolmagen|app\.kolmagen/i.test(url)) continue; // דלג על קישורי kolmagen
        return url.replace(/[,.\)]+$/, '');
      }
    }
  }

  // שלב 2: חפש לפי תוויות בטקסט רגיל
  for (var li2 = 0; li2 < labels.length; li2++) {
    var ptIdx = plainText.indexOf(labels[li2]);
    if (ptIdx !== -1) {
      var after = plainText.substring(ptIdx, ptIdx + 500);
      var m2 = after.match(/https?:\/\/[^\s\n\)]+/);
      if (m2) {
        var u2 = m2[0].replace(/[,.\)]+$/, '');
        if (!/kolmagen/i.test(u2)) return u2;
      }
    }
  }

  // שלב 3: חפש כל URL של gov.il / kkl.org.il / education.gov.il בתוך HTML
  var govPatterns = [
    /href=["'](https?:\/\/(?:www\.)?gov\.il\/[^"'\s]+)["']/i,
    /href=["'](https?:\/\/(?:www\.)?kkl\.org\.il\/[^"'\s]+)["']/i,
    /href=["'](https?:\/\/apps\d*\.education\.gov\.il\/[^"'\s]+)["']/i,
    /href=["'](https?:\/\/[^"'\s]*\.gov\.il\/[^"'\s]+)["']/i,
  ];
  for (var gp = 0; gp < govPatterns.length; gp++) {
    var gm = html.match(govPatterns[gp]);
    if (gm) return gm[1].replace(/[,.\)]+$/, '');
  }

  // שלב 4: חפש URL של gov.il / kkl בטקסט רגיל
  var urlInText = plainText.match(/https?:\/\/(?:[^\s\n]*\.)?(?:gov\.il|kkl\.org\.il|education\.gov\.il)[^\s\n]*/i);
  if (urlInText) return urlInText[0].replace(/[,.\)]+$/, '');

  return null;
}

// ───────── DRIVE ─────────

function getOrCreateFolder(name) {
  var root = DriveApp.getFolderById(DRIVE_ROOT_ID);
  var iter = root.getFoldersByName(name);
  if (iter.hasNext()) return iter.next();
  return root.createFolder(name);
}

function getDriveFiles(folderId) {
  if (!folderId) return [];
  try {
    var folder = DriveApp.getFolderById(folderId);
    var files  = folder.getFiles();
    var result = [];
    while (files.hasNext()) {
      var f = files.next();
      result.push({ id: f.getId(), name: f.getName(), size: f.getSize(), url: f.getDownloadUrl() });
    }
    return result;
  } catch(err) { return []; }
}

function uploadFileToDrive(folderId, fileName, base64Data, mimeType) {
  var folder  = DriveApp.getFolderById(folderId);
  var decoded = Utilities.newBlob(Utilities.base64Decode(base64Data), mimeType || 'application/octet-stream', fileName);
  folder.createFile(decoded);
  return fileName;
}

// פונקציה חכמה: מזהה אם URL הוא קובץ ישיר או דף אינטרנט
// אם קובץ — מורידה ישירות. אם דף — מחלצת קישורי קבצים ומחזירה רשימה.
// מחזיר: { type:'file', name } או { type:'links', files:[{name,url}] }
function downloadUrlOrScrape(folderId, url) {
  if (!folderId) throw new Error('לא נמצאה תיקיית Drive לקול הקורא');
  if (!url || !url.match(/^https?:\/\//i)) throw new Error('קישור לא תקין');

  var resp = UrlFetchApp.fetch(url, {
    muteHttpExceptions: true,
    followRedirects: true,
    headers: {
      'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36',
      'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,application/pdf,*/*;q=0.8',
      'Accept-Language': 'he-IL,he;q=0.9,en-US;q=0.8,en;q=0.7',
      'Accept-Encoding': 'gzip, deflate, br',
      'Cache-Control': 'no-cache',
      'Pragma': 'no-cache'
    }
  });

  var code = resp.getResponseCode();
  if (code === 403) throw new Error('האתר חוסם הורדה אוטומטית (HTTP 403). נסי להוריד את הקובץ ידנית מהדפדפן ולהעלות אותו דרך "העלה מהמחשב".');
  if (code === 404) throw new Error('הקישור לא נמצא (HTTP 404). בדקי שהקישור נכון.');
  if (code !== 200) throw new Error('שגיאת רשת: HTTP ' + code);

  var contentType = '';
  try { contentType = resp.getHeaders()['Content-Type'] || resp.getHeaders()['content-type'] || ''; } catch(e) {}

  var isHtml = contentType.toLowerCase().indexOf('text/html') !== -1;
  // אם Content-Type חסר — בדוק לפי סיומת URL
  if (!contentType) {
    var ext = url.split('?')[0].split('.').pop().toLowerCase();
    isHtml = ['html','htm','php','asp','aspx',''].indexOf(ext) !== -1;
  }

  if (!isHtml) {
    // קובץ ישיר — הורד לDrive
    var folder = DriveApp.getFolderById(folderId);
    var blob = resp.getBlob();
    var fname = decodeURIComponent(url.split('/').pop().split('?')[0]) || 'downloaded_file';
    // הוסף סיומת אם חסרה
    if (fname.indexOf('.') === -1) {
      var ct = contentType.split(';')[0].trim();
      var extMap = { 'application/pdf':'pdf', 'application/msword':'doc',
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document':'docx',
        'application/vnd.ms-excel':'xls',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet':'xlsx' };
      if (extMap[ct]) fname += '.' + extMap[ct];
    }
    var existing = folder.getFilesByName(fname);
    if (existing.hasNext()) throw new Error('הקובץ "' + fname + '" כבר קיים בתיקייה');
    blob.setName(fname);
    folder.createFile(blob);
    return { type: 'file', name: fname };
  }

  // דף HTML — חלץ קישורי קבצים
  var html = resp.getContentText();
  var baseOrigin = url.match(/^(https?:\/\/[^\/]+)/);
  baseOrigin = baseOrigin ? baseOrigin[1] : '';
  var links = extractFileLinksFromHtml_(html, baseOrigin);

  if (links.length === 0) throw new Error('לא נמצאו קבצים להורדה בדף זה. נסי להעתיק קישור ישיר לקובץ PDF.');
  return { type: 'links', files: links };
}

function extractFileLinksFromHtml_(html, baseOrigin) {
  var seen = {}, links = [];
  var FILE_EXT = /\.(pdf|doc|docx|xls|xlsx|ppt|pptx)(\?[^"']*)?$/i;

  function addLink(href) {
    if (!href || seen[href]) return;
    // הפוך ל-URL מלא
    if (href.charAt(0) === '/') href = baseOrigin + href;
    if (!href.match(/^https?:\/\//i)) return;
    if (!FILE_EXT.test(href.split('?')[0])) return;
    seen[href] = true;
    var name = decodeURIComponent(href.split('/').pop().split('?')[0]) || 'קובץ';
    links.push({ name: name, url: href });
  }

  // 1. קישורי href רגילים
  var hrefPat = /href=["']([^"']+)["']/gi, m;
  while ((m = hrefPat.exec(html)) !== null) addLink(m[1]);

  // 2. __NEXT_DATA__ — Next.js (gov.il משתמש בזה)
  var nextData = html.match(/<script[^>]*id=["']__NEXT_DATA__["'][^>]*>([\s\S]*?)<\/script>/i);
  if (nextData) {
    try {
      var dataStr = nextData[1];
      var urlPat = /https?:\\?\/\\?\/[^"\\]+\.(?:pdf|doc|docx|xls|xlsx)/gi, um;
      while ((um = urlPat.exec(dataStr)) !== null) {
        addLink(um[0].replace(/\\\/\\\//g,'//').replace(/\\\//g,'/'));
      }
    } catch(e) {}
  }

  // 3. JSON מוטמע כללי — כולל window.__data__ וכד'
  var jsonUrls = html.match(/["'](https?:\/\/[^"']+\.(?:pdf|doc|docx|xls|xlsx)[^"']*)["']/gi);
  if (jsonUrls) {
    jsonUrls.forEach(function(u) { addLink(u.replace(/^["']|["']$/g,'')); });
  }

  return links;
}

// הורדה ישירה של URL קובץ (לשימוש פנימי)
function downloadUrlToDrive(folderId, url) {
  var result = downloadUrlOrScrape(folderId, url);
  if (result.type === 'file') return result.name;
  throw new Error('הקישור מוביל לדף אינטרנט — השתמשי בפונקציית הגילוי');
}

// מחזיר רשימת קבצים זמינים לקול קורא מה-API של קול מגן
// אין endpoint לקול בודד — שולפים מהרשימה הכללית לפי ID
function getKolmagenFileList(kolmagenId) {
  if (!kolmagenId) return [];
  var calls = kolmagenGetCalls_();
  var call = null;
  for (var i = 0; i < calls.length; i++) {
    if (String(calls[i].id || '') === kolmagenId) { call = calls[i]; break; }
  }
  if (!call) return [];
  var all = (call.criteriaDocuments || []).concat(call.requiredDocumentsFiles || []);
  var DOC_EXT = /\.(pdf|doc|docx|xls|xlsx|ppt|pptx)(\?.*)?$/i;
  var FIREBASE = /firebasestorage\.googleapis\.com/i;
  return all.map(function(f) {
    var url  = String(f.url || f.downloadUrl || f.link || '').trim();
    var name = String(f.name || f.fileName || f.title || '').trim();
    if (!name && url) name = decodeURIComponent(url.split('/').pop().split('?')[0]) || 'קובץ';
    return { name: name, url: url };
  }).filter(function(f) {
    if (!f.url) return false;
    // כלול רק קבצי מסמכים אמיתיים (Firebase Storage או סיומת מסמך)
    return FIREBASE.test(f.url) || DOC_EXT.test(f.url.split('?')[0]);
  });
}

// מוריד קובץ בודד ל-Drive לפי URL ושם (עם בדיקת כפילות)
function downloadSingleFileToDrive(folderId, fileUrl, fileName) {
  if (!folderId) throw new Error('לא נמצאה תיקיית Drive לקול הקורא');
  var folder = DriveApp.getFolderById(folderId);

  // בדיקת כפילות לפי שם
  var existing = folder.getFilesByName(fileName);
  if (existing.hasNext()) throw new Error('הקובץ "' + fileName + '" כבר קיים בתיקייה');

  var resp = UrlFetchApp.fetch(fileUrl, { muteHttpExceptions: true, followRedirects: true });
  var code = resp.getResponseCode();
  if (code !== 200) throw new Error('שגיאת רשת: HTTP ' + code);

  var blob = resp.getBlob();
  if (!fileName) fileName = decodeURIComponent(fileUrl.split('/').pop().split('?')[0]) || 'קובץ';
  blob.setName(fileName);
  folder.createFile(blob);
  return fileName;
}

function deleteFileFromDrive(fileId) {
  DriveApp.getFileById(fileId).setTrashed(true);
  return true;
}

// ───────── SETUP ─────────

function initSheets() {
  var ss    = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName('קולות קוראים');
  if (!sheet) sheet = ss.insertSheet('קולות קוראים');
  sheet.clearContents();
  sheet.appendRow(HEADERS);
  sheet.setRightToLeft(true);
  sheet.setFrozenRows(1);
  var hdr = sheet.getRange(1, 1, 1, HEADERS.length);
  hdr.setBackground('#1a73e8').setFontColor('#ffffff').setFontWeight('bold');
  sheet.getRange(2, COL.NAME + 1, 2000, 1).setNumberFormat('@');
  sheet.setColumnWidth(COL.NAME + 1, 280);
  sheet.setColumnWidth(COL.CATEGORIES + 1, 200);
  initSettingsSheet_();
  Logger.log('גיליון אותחל בהצלחה');
}

function initSettingsSheet_() {
  var RESPONSIBLE_LIST = [
    'עינת שמש','אבינועם אלמגור','יוני יצחקי','כפיר בן שמחון',
    'מעיין מנשה','ישעיהו בן פינחס','סמדר הרשקוביץ','יגאל רוזנבלט',
    'תמיר לוי','רני שאול',"ואדים סנקביץ'",'איציק תורג\'מן',
    'ידידיה תם','שגיא הדרי','עידו מאושר','אוריה אילו'
  ];
  var ss    = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName('הגדרות');
  if (!sheet) sheet = ss.insertSheet('הגדרות');
  sheet.clearContents();
  sheet.setRightToLeft(true);
  sheet.getRange('A1').setValue('אחראים').setFontWeight('bold').setBackground('#1a73e8').setFontColor('#fff');
  RESPONSIBLE_LIST.forEach(function(name, i) {
    sheet.getRange(i + 2, 1).setValue(name);
  });
  sheet.setColumnWidth(1, 200);
  Logger.log('לשונית הגדרות אותחלה');
}

function setupTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'scanEmails')
      ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger('scanEmails')
    .timeBased().everyDays(1).atHour(9).nearMinute(0)
    .inTimezone('Asia/Jerusalem').create();
  Logger.log('טריגר הוגדר: כל יום ב-09:00');
}

function resetProcessedIds() {
  var ss    = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName('קולות קוראים');
  if (!sheet || sheet.getLastRow() <= 1) return;
  sheet.getRange(2, COL.PROCESSED_IDS + 1, sheet.getLastRow() - 1, 1).clearContent();
  Logger.log('מזהי עיבוד נוקו');
}

// ───────── ENRICH FROM DRIVE PDFs ─────────

/**
 * מחלץ תקציב + השתתפות מקבצי PDF שכבר הורדו לתיקיות Drive
 * מריץ Drive OCR על כל PDF בתיקייה ומעדכן את הגיליון
 * לא מצריך גישה לאתרים חיצוניים
 */
function enrichFromDrivePdfs() {
  var ss    = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName('קולות קוראים');
  if (!sheet || sheet.getLastRow() <= 1) { Logger.log('אין נתונים'); return; }

  var data    = sheet.getDataRange().getValues();
  var updated = 0;

  for (var i = 1; i < data.length; i++) {
    var row        = data[i];
    var callNumber = String(row[COL.CALL_NUMBER]  || '').trim();
    var folderId   = String(row[COL.DRIVE_FOLDER] || '').trim();
    var budget     = String(row[COL.BUDGET]        || '').trim();
    var matching   = String(row[COL.MATCHING]      || '').trim();

    if (budget && matching) continue;
    if (!folderId) { Logger.log('דולג (אין תיקייה): ' + callNumber); continue; }

    Logger.log('בודק תיקייה של: ' + callNumber + ' | ' + folderId);
    var result = extractFinancialsFromDriveFolder(folderId);
    if (!result) continue;

    var changed = false;
    if (result.budget && !budget) {
      sheet.getRange(i + 1, COL.BUDGET + 1).setValue(result.budget);
      changed = true;
    }
    if (result.matching && !matching) {
      sheet.getRange(i + 1, COL.MATCHING + 1).setValue(result.matching);
      changed = true;
    }
    if (result.questionsDate && !String(row[COL.QUESTIONS_DATE] || '').trim()) {
      sheet.getRange(i + 1, COL.QUESTIONS_DATE + 1).setValue(result.questionsDate);
      changed = true;
    }
    if (changed) {
      updated++;
      Logger.log('עודכן: ' + callNumber + ' | תקציב: ' + result.budget + ' | השתתפות: ' + result.matching);
    }
    Utilities.sleep(500);
  }

  Logger.log('enrichFromDrivePdfs: עודכנו ' + updated + ' שורות');
  return updated;
}

/**
 * מעבד את כל קבצי ה-PDF בתיקייה דרך Drive OCR
 * מחזיר { budget, matching, questionsDate } מהטקסט שחולץ
 */
function extractFinancialsFromDriveFolder(folderId) {
  var merged = { budget: '', matching: '', questionsDate: '' };
  try {
    var folder = DriveApp.getFolderById(folderId);
    var files  = folder.getFiles();
    while (files.hasNext()) {
      var f        = files.next();
      var mime     = f.getMimeType();
      var isPdf    = mime === 'application/pdf';
      var isDoc    = mime === MimeType.GOOGLE_DOCS;
      var isOffice = mime === 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' ||
                     mime === 'application/msword';

      var text = '';
      if (isDoc) {
        try { text = DocumentApp.openById(f.getId()).getBody().getText(); } catch(e) {}
      } else if (isPdf || isOffice) {
        text = ocrFileToText(f);
      }

      if (!text) continue;
      Logger.log('OCR קובץ: ' + f.getName() + ' (' + text.length + ' תווים)');

      var result = extractFinancialData(text);
      if (result.budget        && !merged.budget)        merged.budget        = result.budget;
      if (result.matching      && !merged.matching)      merged.matching      = result.matching;
      if (result.questionsDate && !merged.questionsDate) merged.questionsDate = result.questionsDate;

      if (merged.budget && merged.matching) break; // מצאנו הכל
    }
  } catch(err) {
    Logger.log('extractFinancialsFromDriveFolder שגיאה: ' + err);
  }
  return (merged.budget || merged.matching || merged.questionsDate) ? merged : null;
}

/**
 * ממיר PDF/Office ל-Google Doc דרך Drive OCR ומחזיר טקסט
 */
function ocrFileToText(driveFile) {
  var tempId = null;
  try {
    var blob     = driveFile.getBlob();
    var resource = { title: 'ocr_temp_' + driveFile.getId(), mimeType: blob.getContentType() };
    var uploaded = Drive.Files.insert(resource, blob, { convert: true });
    tempId = uploaded.id;
    var doc  = DocumentApp.openById(tempId);
    var text = doc.getBody().getText();
    return text;
  } catch(err) {
    Logger.log('ocrFileToText שגיאה עבור ' + driveFile.getName() + ': ' + err);
    return '';
  } finally {
    if (tempId) { try { Drive.Files.remove(tempId); } catch(e) {} }
  }
}

/**
 * פונקציית בדיקה — מריצה enrichFromDrivePdfs על שורה אחת לפי מספר קול קורא
 */
function testEnrichFromDriveByCallNumber() {
  var TEST_CALL_NUMBER = '1644/25'; // שנה לפי הצורך
  var ss    = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName('קולות קוראים');
  var data  = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][COL.CALL_NUMBER]).trim() === TEST_CALL_NUMBER) {
      var folderId = String(data[i][COL.DRIVE_FOLDER] || '').trim();
      Logger.log('תיקייה: ' + folderId);
      if (!folderId) { Logger.log('אין תיקיית Drive לקול קורא זה'); return; }
      var result = extractFinancialsFromDriveFolder(folderId);
      Logger.log('תוצאה: ' + JSON.stringify(result, null, 2));
      return;
    }
  }
  Logger.log('קול קורא לא נמצא: ' + TEST_CALL_NUMBER);
}

/**
 * אבחון מפורט — מה יש בגיליון ובתיקיות Drive
 * הרץ את זה כדי להבין למה enrichFromDrivePdfs לא עובד
 */
function diagnoseDriveFolders() {
  Logger.log('=== DIAGNOSE DRIVE FOLDERS ===');
  var ss    = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName('קולות קוראים');
  if (!sheet) { Logger.log('❌ גיליון לא נמצא!'); return; }

  var data = sheet.getDataRange().getValues();
  Logger.log('סה"כ שורות בגיליון (כולל כותרת): ' + data.length);

  if (data.length <= 1) { Logger.log('❌ הגיליון ריק — הרץ scanEmails קודם'); return; }

  for (var i = 1; i < data.length; i++) {
    var row        = data[i];
    var callNumber = String(row[COL.CALL_NUMBER]  || '').trim();
    var name       = String(row[COL.NAME]         || '').trim();
    var folderId   = String(row[COL.DRIVE_FOLDER] || '').trim();
    var budget     = String(row[COL.BUDGET]        || '').trim();
    var matching   = String(row[COL.MATCHING]      || '').trim();

    Logger.log('--- שורה ' + i + ' ---');
    Logger.log('  מספר: ' + (callNumber || '(ריק)'));
    Logger.log('  שם: '   + (name.substring(0,50) || '(ריק)'));
    Logger.log('  תקציב: ' + (budget || '(ריק)') + ' | השתתפות: ' + (matching || '(ריק)'));
    Logger.log('  תיקיית Drive: ' + (folderId || '❌ לא הוגדרה'));

    if (folderId) {
      try {
        var folder = DriveApp.getFolderById(folderId);
        var files  = folder.getFiles();
        var fileList = [];
        while (files.hasNext()) {
          var f = files.next();
          fileList.push(f.getName() + ' (' + f.getMimeType() + ')');
        }
        if (fileList.length === 0) {
          Logger.log('  📁 תיקייה ריקה — אין קבצים');
        } else {
          Logger.log('  📁 ' + fileList.length + ' קבצים:');
          fileList.forEach(function(fn) { Logger.log('    • ' + fn); });
        }
      } catch(err) {
        Logger.log('  ❌ שגיאה בפתיחת תיקייה: ' + err);
      }
    }
  }
  Logger.log('=== סיום אבחון ===');
}

// ───────── KOLMAGEN API ─────────

var KOLMAGEN_API_KEY   = 'AIzaSyBspJsUucv-8ZYj7WaI2oaIHkdI7ZNzWQc';
var KOLMAGEN_EMAIL     = 'einav@kshomron.co.il';
var KOLMAGEN_PASSWORD  = 'EINAVIS56';
var KOLMAGEN_API_BASE  = 'https://europe-west1-kol-magen.cloudfunctions.net/api';

function kolmagenGetToken() {
  var resp = UrlFetchApp.fetch(
    'https://identitytoolkit.googleapis.com/v1/accounts:signInWithPassword?key=' + KOLMAGEN_API_KEY,
    {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({ email: KOLMAGEN_EMAIL, password: KOLMAGEN_PASSWORD, returnSecureToken: true }),
      muteHttpExceptions: true
    }
  );
  var data = JSON.parse(resp.getContentText());
  if (!data.idToken) throw new Error('Login failed: ' + resp.getContentText());
  return data.idToken;
}

function kolmagenFetchCalls() {
  var token = kolmagenGetToken();
  var resp = UrlFetchApp.fetch(
    KOLMAGEN_API_BASE + '/municipality/calls?page=1&limit=5000&sortBy=publishDate&sortOrder=desc',
    {
      method: 'get',
      headers: {
        'Authorization': 'Bearer ' + token,
        'Content-Type': 'application/json',
        'Origin': 'https://app.kolmagen.co.il'
      },
      muteHttpExceptions: true
    }
  );
  Logger.log('Status: ' + resp.getResponseCode());
  var text = resp.getContentText();
  Logger.log('Response (first 500): ' + text.substring(0, 500));
  return JSON.parse(text);
}

function testKolmagenApi() {
  try {
    Logger.log('=== TEST KOLMAGEN API ===');
    var token = kolmagenGetToken();
    Logger.log('התחברות הצליחה');

    // שלב 1: רשימת קולות קוראים
    var resp = UrlFetchApp.fetch(
      KOLMAGEN_API_BASE + '/municipality/calls?page=1&limit=5000&sortBy=publishDate&sortOrder=desc',
      { method: 'get', headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json', 'Origin': 'https://app.kolmagen.co.il' }, muteHttpExceptions: true }
    );
    Logger.log('HTTP status: ' + resp.getResponseCode());
    var body = resp.getContentText();
    Logger.log('Response (500 chars): ' + body.substring(0, 500));
    if (body.trim().charAt(0) !== '[' && body.trim().charAt(0) !== '{') {
      Logger.log('❌ התגובה אינה JSON — ה-API מחזיר HTML או שגיאה');
      return;
    }
    var raw = JSON.parse(body);
    var calls = Array.isArray(raw) ? raw : (raw.calls || (raw.data && raw.data.calls) || raw.data || []);
    Logger.log('סה"כ קולות קוראים: ' + calls.length);

    if (calls.length > 0) {
      Logger.log('--- שדות ברשימה ---');
      Logger.log(Object.keys(calls[0]).join(', '));
      Logger.log('--- קול קורא לדוגמה ---');
      Logger.log(JSON.stringify(calls[0]));

      // שלב 2: פרטי קול קורא בודד (אולי יש שם קבצים ותקציב)
      var callId = calls[0].id || calls[0]._id || calls[0].callId;
      if (callId) {
        Logger.log('--- פרטים מורחבים של קול ' + callId + ' ---');
        var detailResp = UrlFetchApp.fetch(
          KOLMAGEN_API_BASE + '/municipality/calls/' + callId,
          { method: 'get', headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json', 'Origin': 'https://app.kolmagen.co.il' }, muteHttpExceptions: true }
        );
        Logger.log('Status: ' + detailResp.getResponseCode());
        Logger.log(detailResp.getContentText().substring(0, 2000));

        // שלב 3: נסה endpoint של קבצים
        var filesResp = UrlFetchApp.fetch(
          KOLMAGEN_API_BASE + '/municipality/calls/' + callId + '/files',
          { method: 'get', headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json', 'Origin': 'https://app.kolmagen.co.il' }, muteHttpExceptions: true }
        );
        Logger.log('--- קבצים (status ' + filesResp.getResponseCode() + ') ---');
        Logger.log(filesResp.getContentText().substring(0, 1000));

        // שלב 4: נסה endpoint של documents
        var docsResp = UrlFetchApp.fetch(
          KOLMAGEN_API_BASE + '/municipality/calls/' + callId + '/documents',
          { method: 'get', headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json', 'Origin': 'https://app.kolmagen.co.il' }, muteHttpExceptions: true }
        );
        Logger.log('--- מסמכים (status ' + docsResp.getResponseCode() + ') ---');
        Logger.log(docsResp.getContentText().substring(0, 1000));
      }
    }
  } catch(e) {
    Logger.log('שגיאה: ' + e.message + '\n' + e.stack);
  }
}

function kolmagenGetCalls_() {
  var token = kolmagenGetToken();
  var resp = UrlFetchApp.fetch(
    KOLMAGEN_API_BASE + '/municipality/calls?page=1&limit=5000&sortBy=publishDate&sortOrder=desc',
    { method: 'get', headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json', 'Origin': 'https://app.kolmagen.co.il' }, muteHttpExceptions: true }
  );
  var code = resp.getResponseCode();
  var body = resp.getContentText();
  if (code !== 200) {
    Logger.log('kolmagenGetCalls_ HTTP ' + code + ' | body: ' + body.substring(0, 300));
    throw new Error('kolmagen API החזיר ' + code + ' — בדוק את הלוג');
  }
  if (body.trim().charAt(0) !== '[' && body.trim().charAt(0) !== '{') {
    Logger.log('תגובה לא צפויה (לא JSON): ' + body.substring(0, 300));
    throw new Error('התגובה מה-API אינה JSON — אולי הטוקן פג');
  }
  var raw = JSON.parse(body);
  return Array.isArray(raw) ? raw : (raw.calls || (raw.data && raw.data.calls) || raw.data || []);
}

function fmtDate_(d) {
  if (!d) return '';
  var dt = new Date(d);
  if (isNaN(dt.getTime())) return String(d);
  return Utilities.formatDate(dt, 'Asia/Jerusalem', 'yyyy-MM-dd');
}

// שלב א: סנכרון נתוני קולות קוראים (ללא הורדת קבצים) — מהיר
function syncFromKolmagen() {
  Logger.log('=== SYNC FROM KOLMAGEN (נתונים בלבד) ===');
  var calls = kolmagenGetCalls_();
  Logger.log('קולות קוראים: ' + calls.length);

  var ss    = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName('קולות קוראים') || ss.getSheets()[0];
  var rows  = sheet.getDataRange().getValues();
  var updated = 0, added = 0;

  calls.forEach(function(c) {
    var callNum     = String(c.call_number || '').trim();
    var name        = String(c.requestType || c.title || c.subject || '').trim();
    var ministry    = String(c.officePublisher || c.publisher || '').trim();
    var status      = String(c.status || '').trim();
    var supportLink = String(c.supportTestLink || '').trim();
    var categories  = Array.isArray(c.categories) ? c.categories.join(', ') : String(c.category || '').trim();
    var publishDate = c.publishDate || c.startDate || '';
    var deadline    = c.expiryDate  || c.endDate   || '';
    var kolmagenId  = String(c.id || '').trim();

    // המר סטטוס קול מגן לסטטוס פנימי
    var statusMap = { 'פורסם': 'חדש', 'פעיל': 'חדש', 'active': 'חדש', 'published': 'חדש',
                      'הוגש': 'הוגש', 'submitted': 'הוגש', 'נדחה': 'נדחה', 'closed': 'נדחה', 'סגור': 'נדחה' };
    status = statusMap[status] || 'חדש';

    // חלץ תקציב והשתתפות עצמית מה-description
    var description = String(c.description || '').trim();
    var financials = extractFinancialData(description);
    var budget   = financials.budget   || String(c.budget || '').trim();
    var matching = financials.matching || '';

    if (!callNum && !name) return;

    var found = -1;
    for (var r = 1; r < rows.length; r++) {
      if (callNum && String(rows[r][COL.CALL_NUMBER]).trim() === callNum) { found = r; break; }
      if (!callNum && name && String(rows[r][COL.NAME]).trim() === name)  { found = r; break; }
    }

    if (found === -1) {
      var newRow = new Array(16).fill('');
      newRow[COL.CALL_NUMBER]  = callNum;
      newRow[COL.NAME]         = name;
      newRow[COL.MINISTRY]     = ministry;
      newRow[COL.STATUS]       = status;
      newRow[COL.PUBLISH_DATE] = fmtDate_(publishDate);
      newRow[COL.DEADLINE]     = fmtDate_(deadline);
      newRow[COL.CATEGORIES]   = categories;
      newRow[COL.SUPPORT_LINK] = supportLink;
      newRow[COL.BUDGET]       = budget;
      newRow[COL.MATCHING]     = matching;
      newRow[COL.NOTES]        = kolmagenId ? 'kolmagen:' + kolmagenId : '';
      newRow[COL.DESCRIPTION]  = description;
      sheet.appendRow(newRow);
      rows.push(newRow);
      Logger.log('חדש: ' + callNum + ' | ' + name);
      added++;
    } else {
      var ri = found;
      var changed = false;
      function upd(col, val) {
        if (val && !String(rows[ri][col]).trim()) {
          sheet.getRange(ri+1, col+1).setValue(val);
          rows[ri][col] = val;
          changed = true;
        }
      }
      upd(COL.MINISTRY,     ministry);
      upd(COL.STATUS,       status);
      upd(COL.PUBLISH_DATE, fmtDate_(publishDate));
      upd(COL.DEADLINE,     fmtDate_(deadline));
      upd(COL.CATEGORIES,   categories);
      upd(COL.SUPPORT_LINK, supportLink);
      upd(COL.BUDGET,       budget);
      upd(COL.MATCHING,     matching);
      upd(COL.DESCRIPTION,  description);
      // שמור kolmagen ID בהערות אם לא קיים
      if (kolmagenId && String(rows[ri][COL.NOTES]).indexOf('kolmagen:') === -1) {
        var note = String(rows[ri][COL.NOTES]).trim();
        sheet.getRange(ri+1, COL.NOTES+1).setValue((note ? note + ' | ' : '') + 'kolmagen:' + kolmagenId);
        rows[ri][COL.NOTES] = note + 'kolmagen:' + kolmagenId;
        changed = true;
      }
      if (changed) Logger.log('עודכן: ' + callNum + ' | ' + name);
      updated++;
    }
  });

  Logger.log('סיום: ' + added + ' חדשים, ' + updated + ' עודכנו');
}

// שלב ב: הורדת קבצים מ-Firebase ל-Drive (הרץ אחרי syncFromKolmagen)
function downloadKolmagenFiles() {
  Logger.log('=== DOWNLOAD KOLMAGEN FILES ===');
  var calls = kolmagenGetCalls_();
  var ss    = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName('קולות קוראים') || ss.getSheets()[0];
  var rows  = sheet.getDataRange().getValues();
  var filesDownloaded = 0, skipped = 0;
  var startTime = new Date().getTime();

  calls.forEach(function(c) {
    // עצור אם נשאר פחות מ-60 שניות
    if (new Date().getTime() - startTime > 300000) {
      Logger.log('עצירה לפני timeout — הרץ שוב להמשך');
      return;
    }

    var allFiles = (c.criteriaDocuments || []).concat(c.requiredDocumentsFiles || []);
    if (allFiles.length === 0) return;

    var callNum = String(c.call_number || '').trim();
    var name    = String(c.requestType || c.title || '').trim();

    // מצא שורה בגיליון
    var found = -1;
    for (var r = 1; r < rows.length; r++) {
      if (callNum && String(rows[r][COL.CALL_NUMBER]).trim() === callNum) { found = r; break; }
      if (!callNum && name && String(rows[r][COL.NAME]).trim() === name)  { found = r; break; }
    }

    // קבל או צור תיקיית Drive
    var folderId = found !== -1 ? String(rows[found][COL.DRIVE_FOLDER] || '').trim() : '';
    if (!folderId) {
      var folderName = (callNum || name).replace(/[\/\\:*?"<>|]/g, '-');
      var driveFolder = getOrCreateFolder(folderName);
      folderId = driveFolder.getId();
      if (found !== -1) {
        sheet.getRange(found+1, COL.DRIVE_FOLDER+1).setValue(folderId);
        rows[found][COL.DRIVE_FOLDER] = folderId;
      }
    }

    var driveFolder = DriveApp.getFolderById(folderId);
    var existingFiles = {};
    var fi = driveFolder.getFiles();
    while (fi.hasNext()) { existingFiles[fi.next().getName()] = true; }

    allFiles.forEach(function(f) {
      if (!f.url || existingFiles[f.name]) { skipped++; return; }
      try {
        var blob = UrlFetchApp.fetch(f.url, { muteHttpExceptions: true }).getBlob();
        blob.setName(f.name);
        driveFolder.createFile(blob);
        filesDownloaded++;
        Logger.log('הורד: ' + f.name);
      } catch(err) {
        Logger.log('שגיאה: ' + f.name + ' — ' + err.message);
      }
    });
  });

  Logger.log('סיום: ' + filesDownloaded + ' קבצים הורדו, ' + skipped + ' כבר קיימים');
}

// גרסה ישנה — אל תשתמשי בה, היא גורמת לtimeout
function syncFromKolmagen_withFiles() {
  syncFromKolmagen();
  downloadKolmagenFiles();
}

function syncFromKolmagen_OLD_() {
  Logger.log('=== SYNC FROM KOLMAGEN ===');
  var token = kolmagenGetToken();
  Logger.log('התחברות הצליחה');

  var resp = UrlFetchApp.fetch(
    KOLMAGEN_API_BASE + '/municipality/calls?page=1&limit=5000&sortBy=publishDate&sortOrder=desc',
    {
      method: 'get',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json', 'Origin': 'https://app.kolmagen.co.il' },
      muteHttpExceptions: true
    }
  );

  var raw   = JSON.parse(resp.getContentText());
  var calls = Array.isArray(raw) ? raw : (raw.calls || (raw.data && raw.data.calls) || raw.data || []);
  Logger.log('קולות קוראים: ' + calls.length);

  var ss    = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName('קולות קוראים') || ss.getSheets()[0];
  var rows  = sheet.getDataRange().getValues();

  var updated = 0, added = 0, filesDownloaded = 0;

  calls.forEach(function(c) {
    var callNum     = String(c.call_number || '').trim();
    var name        = String(c.requestType || c.title || c.subject || '').trim();
    var ministry    = String(c.officePublisher || c.publisher || '').trim();
    var status      = String(c.status || '').trim();
    var budget      = String(c.budget || '').trim();
    var supportLink = String(c.supportTestLink || '').trim();
    var categories  = Array.isArray(c.categories) ? c.categories.join(', ') : String(c.category || '').trim();
    var publishDate = c.publishDate || c.startDate || '';
    var deadline    = c.expiryDate  || c.endDate   || '';

    if (!callNum && !name) return;

    // חפש שורה קיימת
    var found = -1;
    for (var r = 1; r < rows.length; r++) {
      if (callNum && String(rows[r][COL.CALL_NUMBER]).trim() === callNum) { found = r; break; }
      if (!callNum && name && String(rows[r][COL.NAME]).trim() === name)  { found = r; break; }
    }

    if (found === -1) {
      var newRow = new Array(15).fill('');
      newRow[COL.CALL_NUMBER]  = callNum;
      newRow[COL.NAME]         = name;
      newRow[COL.MINISTRY]     = ministry;
      newRow[COL.STATUS]       = status;
      newRow[COL.PUBLISH_DATE] = fmtDate_(publishDate);
      newRow[COL.DEADLINE]     = fmtDate_(deadline);
      newRow[COL.CATEGORIES]   = categories;
      newRow[COL.SUPPORT_LINK] = supportLink;
      newRow[COL.BUDGET]       = budget;
      sheet.appendRow(newRow);
      rows.push(newRow);
      Logger.log('חדש: ' + callNum + ' | ' + name);
      added++;
    } else {
      var ri = found;
      var changed = false;
      function upd(col, val) {
        if (val && !String(rows[ri][col]).trim()) {
          sheet.getRange(ri+1, col+1).setValue(val);
          rows[ri][col] = val;
          changed = true;
        }
      }
      upd(COL.MINISTRY,     ministry);
      upd(COL.STATUS,       status);
      upd(COL.PUBLISH_DATE, fmtDate_(publishDate));
      upd(COL.DEADLINE,     fmtDate_(deadline));
      upd(COL.CATEGORIES,   categories);
      upd(COL.SUPPORT_LINK, supportLink);
      upd(COL.BUDGET,       budget);
      if (changed) Logger.log('עודכן: ' + callNum + ' | ' + name);
      updated++;
    }

    // הורד קבצים ל-Drive
    var allFiles = (c.criteriaDocuments || []).concat(c.requiredDocumentsFiles || []);
    if (allFiles.length > 0) {
      var folderId = '';
      // מצא folderId בגיליון
      var sheetRow = found !== -1 ? rows[found] : rows[rows.length - 1];
      folderId = String(sheetRow[COL.DRIVE_FOLDER] || '').trim();
      if (!folderId) {
        var folderName = (callNum || name).replace(/[\/\\:*?"<>|]/g, '-');
        var folder = getOrCreateFolder(folderName);
        folderId = folder.getId();
        var rowIdx = found !== -1 ? found + 1 : sheet.getLastRow();
        sheet.getRange(rowIdx, COL.DRIVE_FOLDER + 1).setValue(folderId);
        if (found !== -1) rows[found][COL.DRIVE_FOLDER] = folderId;
      }

      var folder = DriveApp.getFolderById(folderId);
      var existingFiles = {};
      var fi = folder.getFiles();
      while (fi.hasNext()) { existingFiles[fi.next().getName()] = true; }

      allFiles.forEach(function(f) {
        if (!f.url || existingFiles[f.name]) return;
        try {
          var blob = UrlFetchApp.fetch(f.url, { muteHttpExceptions: true }).getBlob();
          blob.setName(f.name);
          folder.createFile(blob);
          filesDownloaded++;
          Logger.log('הורד: ' + f.name);
        } catch(err) {
          Logger.log('שגיאת הורדה: ' + f.name + ' — ' + err.message);
        }
      });
    }
  });

  Logger.log('סיום: ' + added + ' חדשים, ' + updated + ' עודכנו, ' + filesDownloaded + ' קבצים הורדו');
}

// ───────── DIAGNOSTICS ─────────

function diagnoseScan() {
  Logger.log('=== DIAGNOSE SCAN ===');
  var threads = GmailApp.search(GMAIL_QUERY, 0, 50);
  Logger.log('נמצאו ' + threads.length + ' threads');
  threads.forEach(function(t, ti) {
    t.getMessages().forEach(function(msg, mi) {
      var html  = msg.getBody();
      var plain = stripHtml(html);
      var cn    = extractCallNumber(plain);
      var name  = extractCallName(plain, msg.getSubject());
      var link  = extractSupportLink(html, plain);
      Logger.log('[' + ti + '.' + mi + '] מס\': ' + cn + ' | שם: ' + name + ' | קישור: ' + link);
    });
  });
}
