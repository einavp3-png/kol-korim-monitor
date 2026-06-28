// ============================================================
// Code.gs — גרסה 11 — מערכת קולות קוראים — קרני שומרון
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
  QUESTIONS_DATE:14
};

const HEADERS = [
  "מס' קול קורא", 'שם הקול קורא', 'משרד מפרסם', 'סטטוס',
  'תאריך פרסום', 'הגשה עד', 'קטגוריות',
  'קישור למבחן תמיכה', 'תיקיית Drive', 'מזהי מיילים', 'הערות',
  'תקציב (ש"ח)', 'השתתפות עצמית', 'אזור', 'מועד שאלות'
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
      questionsDate: formatCellDate(r[COL.QUESTIONS_DATE])
    });
  }
  return { calls: calls };
}

function getCallDetails(callNumber) {
  var data = getSheetData();
  for (var i = 0; i < data.calls.length; i++) {
    if (data.calls[i].callNumber === callNumber) return data.calls[i];
  }
  return null;
}

function formatCellDate(val) {
  if (!val) return '';
  if (val instanceof Date)
    return Utilities.formatDate(val, 'Asia/Jerusalem', 'dd/MM/yyyy');
  var s = String(val);
  // Convert YYYY-MM-DD to DD/MM/YYYY
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) {
    var p = s.slice(0,10).split('-');
    return p[2] + '/' + p[1] + '/' + p[0];
  }
  return s;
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

      // שמור קבצים מצורפים
      var attachments = msg.getAttachments();
      for (var a = 0; a < attachments.length; a++) {
        try { folder.createFile(attachments[a]); } catch(err) {
          Logger.log('שגיאת קובץ מצורף: ' + err);
        }
      }

      // הורד מסמכים מקישורים בגוף המייל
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

// הורדת מסמכים מקישורים בגוף המייל (נספחים, קריטריונים וכו')
function downloadLinkedDocuments(html, folder) {
  var docKeywords = ['נספח', 'קריטריונים', 'הוראות', 'טופס', 'מסמך', 'criteria', 'annex'];
  // מצא קישורים עם תיאור רלוונטי
  var linkPattern = /href=["']([^"']+\.(pdf|doc|docx|xls|xlsx))["'][^>]*>([^<]*(?:נספח|קריטריונים|הוראות|טופס|מסמך|criteria|annex)[^<]*)</gi;
  var matches;
  var downloaded = 0;
  while ((matches = linkPattern.exec(html)) !== null && downloaded < 10) {
    var url = matches[1];
    if (!/^https?:\/\//i.test(url)) continue;
    try {
      var resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
      if (resp.getResponseCode() === 200) {
        var blob = resp.getBlob();
        var fname = url.split('/').pop().split('?')[0] || ('document_' + downloaded + '.pdf');
        blob.setName(decodeURIComponent(fname));
        folder.createFile(blob);
        downloaded++;
        Logger.log('הורד: ' + fname);
      }
    } catch(err) {
      Logger.log('שגיאת הורדה מ-' + url + ': ' + err);
    }
  }
}

// ───────── GOV.IL SCRAPING ─────────

/**
 * חיפוש קול קורא באתר gov.il לפי מספר ועדכון תקציב + השתתפות עצמית
 * מחזיר { budget, matching, questionsDate, govPageUrl, pdfUrl } או null
 */
function fetchGovIlData(callNumber) {
  if (!callNumber) return null;

  // --- שלב 1: חיפוש ב-API של gov.il ---
  var searchResult = govIlSearch(callNumber);
  if (!searchResult) {
    Logger.log('fetchGovIlData: לא נמצא ב-gov.il עבור ' + callNumber);
    return null;
  }

  var result = {
    budget: '',
    matching: '',
    questionsDate: '',
    govPageUrl: searchResult.pageUrl || '',
    pdfUrl: ''
  };

  // --- שלב 2: עמוד הקול הקורא הספציפי ---
  if (searchResult.pageUrl) {
    var pageData = scrapeGovIlCallPage(searchResult.pageUrl);
    if (pageData) {
      result.budget        = pageData.budget        || result.budget;
      result.matching      = pageData.matching      || result.matching;
      result.questionsDate = pageData.questionsDate || result.questionsDate;
      result.pdfUrl        = pageData.pdfUrl        || result.pdfUrl;
    }
  }

  // --- שלב 3: נסה לפרסר PDF אם נמצא ---
  if (result.pdfUrl && (!result.budget || !result.matching)) {
    var pdfData = extractDataFromGovPdf(result.pdfUrl);
    if (pdfData) {
      result.budget        = result.budget   || pdfData.budget;
      result.matching      = result.matching || pdfData.matching;
      result.questionsDate = result.questionsDate || pdfData.questionsDate;
    }
  }

  Logger.log('fetchGovIlData תוצאה עבור ' + callNumber + ': ' + JSON.stringify(result));
  return result;
}

// חיפוש ב-API של gov.il
function govIlSearch(callNumber) {
  var encodedQ = encodeURIComponent(callNumber);

  // נסה קודם את ה-API המבוסס על elastic search של gov.il
  var apis = [
    'https://www.gov.il/api/search/govil-catalog-search?q=' + encodedQ +
      '&filters=%7B%22Type%22%3A%5B%22kolkore%22%5D%7D&from=0&size=5&language=he',
    'https://www.gov.il/api/search/govil-catalog-search?q=' + encodedQ +
      '&from=0&size=5&language=he',
    'https://www.gov.il/api/dynamiccollector/search?Type=kolkore&q=' + encodedQ
  ];

  var fetchOpts = {
    method: 'get',
    headers: {
      'Accept': 'application/json, text/plain, */*',
      'Accept-Language': 'he,en;q=0.9',
      'Referer': 'https://www.gov.il/he/Departments/DynamicCollectors/kolkore-list',
      'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
    },
    muteHttpExceptions: true,
    followRedirects: true
  };

  for (var a = 0; a < apis.length; a++) {
    try {
      var resp = UrlFetchApp.fetch(apis[a], fetchOpts);
      var code = resp.getResponseCode();
      Logger.log('govIlSearch API ' + a + ' → HTTP ' + code);
      if (code !== 200) continue;

      var text = resp.getContentText();
      var json = JSON.parse(text);

      // מבנה תוצאות: Results / hits / data
      var items = json.Results || json.hits || json.data || json.results || [];
      if (!Array.isArray(items)) {
        // אולי עטוף ב-hits.hits
        items = (json.hits && json.hits.hits) ? json.hits.hits : [];
      }
      if (!items.length) continue;

      // חפש את הפריט הכי מתאים לפי מספר קול קורא
      for (var i = 0; i < items.length; i++) {
        var item = items[i];
        var src  = item._source || item;
        var title   = String(src.Title || src.title || src.name || '');
        var urlName = String(src.UrlName || src.urlName || src.url || src.Url || '');
        var itemNum = String(src.CallNumber || src.callNumber || src.Number || src.number || '');

        // בדוק אם המספר תואם
        if (itemNum === callNumber || title.indexOf(callNumber) !== -1 || urlName.indexOf(callNumber.replace('/', '-')) !== -1) {
          var pageUrl = '';
          if (urlName) {
            if (/^https?:\/\//.test(urlName)) {
              pageUrl = urlName;
            } else {
              pageUrl = 'https://www.gov.il/he/Departments/DynamicCollectors/' + urlName;
            }
          }
          Logger.log('govIlSearch נמצא: ' + pageUrl);
          return { pageUrl: pageUrl, raw: src };
        }
      }

      // אם לא נמצאה התאמה מדויקת, קח את הראשון
      if (items.length > 0) {
        var first = items[0]._source || items[0];
        var urlN  = String(first.UrlName || first.urlName || first.url || '');
        var pgUrl = '';
        if (urlN) {
          pgUrl = /^https?:\/\//.test(urlN)
            ? urlN
            : 'https://www.gov.il/he/Departments/DynamicCollectors/' + urlN;
        }
        Logger.log('govIlSearch ראשון: ' + pgUrl);
        return { pageUrl: pgUrl, raw: first };
      }
    } catch(err) {
      Logger.log('govIlSearch שגיאה ב-API ' + a + ': ' + err);
    }
  }

  return null;
}

// סריקת עמוד קול קורא ב-gov.il לאיסוף נתונים
function scrapeGovIlCallPage(pageUrl) {
  if (!pageUrl) return null;
  try {
    var fetchOpts = {
      method: 'get',
      headers: {
        'Accept': 'text/html,application/xhtml+xml',
        'Accept-Language': 'he,en;q=0.9',
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
      },
      muteHttpExceptions: true,
      followRedirects: true
    };
    var resp = UrlFetchApp.fetch(pageUrl, fetchOpts);
    if (resp.getResponseCode() !== 200) return null;
    var html = resp.getContentText();

    var result = {};

    // חפש קישורי PDF בעמוד
    var pdfMatch = html.match(/href=["']([^"']*\.pdf[^"']*)["']/i);
    if (pdfMatch) {
      var pdfUrl = pdfMatch[1];
      if (!/^https?:\/\//.test(pdfUrl)) {
        pdfUrl = 'https://www.gov.il' + (pdfUrl.startsWith('/') ? '' : '/') + pdfUrl;
      }
      result.pdfUrl = pdfUrl;
    }

    // חלץ מהHTML נתונים אם קיימים
    var plainText = stripHtml(html);
    var budgetData = extractFinancialData(plainText);
    result.budget        = budgetData.budget;
    result.matching      = budgetData.matching;
    result.questionsDate = budgetData.questionsDate;

    return result;
  } catch(err) {
    Logger.log('scrapeGovIlCallPage שגיאה: ' + err);
    return null;
  }
}

// חלץ נתונים כספיים מ-PDF שהורד
function extractDataFromGovPdf(pdfUrl) {
  if (!pdfUrl) return null;
  try {
    var resp = UrlFetchApp.fetch(pdfUrl, {
      method: 'get',
      muteHttpExceptions: true,
      followRedirects: true,
      headers: {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
      }
    });
    if (resp.getResponseCode() !== 200) return null;
    var blob = resp.getBlob();

    // המר PDF ל-Google Doc לחילוץ טקסט
    var resource = { title: 'gov_temp_' + new Date().getTime(), mimeType: 'application/pdf' };
    var driveFile;
    try {
      driveFile = Drive.Files.insert(resource, blob, { convert: true });
    } catch(driveErr) {
      Logger.log('Drive.Files.insert שגיאה: ' + driveErr);
      return null;
    }

    var docText = '';
    try {
      var doc = DocumentApp.openById(driveFile.id);
      docText = doc.getBody().getText();
    } catch(docErr) {
      Logger.log('DocumentApp שגיאה: ' + docErr);
    }

    // מחק את הקובץ הזמני
    try { Drive.Files.remove(driveFile.id); } catch(e) {}

    if (!docText) return null;
    return extractFinancialData(docText);
  } catch(err) {
    Logger.log('extractDataFromGovPdf שגיאה: ' + err);
    return null;
  }
}

// חלץ נתונים כספיים מטקסט (HTML או PDF)
function extractFinancialData(text) {
  var result = { budget: '', matching: '', questionsDate: '' };

  // תקציב — דפוסים שונים
  var budgetPatterns = [
    /(?:סך\s+המענק|סכום\s+המענק|תקציב\s+כולל|היקף\s+התמיכה|סכום\s+התמיכה|סה"כ\s+תמיכה)[^\d\n]{0,30}([\d,\.]+)\s*(?:ש"ח|שקל|אלף\s*ש"ח|מיליון\s*ש"ח)?/,
    /(?:עד|עד\s+לסכום)[^\d\n]{0,20}([\d,\.]+)\s*ש"ח/,
    /([\d,\.]+)\s*ש"ח\s*(?:לכל|לפרויקט|למוסד|לרשות)/
  ];
  for (var b = 0; b < budgetPatterns.length; b++) {
    var bm = text.match(budgetPatterns[b]);
    if (bm) {
      result.budget = bm[1].replace(/,/g, '');
      break;
    }
  }

  // השתתפות עצמית
  var matchingPatterns = [
    /(?:השתתפות\s+עצמית|מימון\s+עצמי|החלק\s+העצמי|תרומה\s+עצמית)[^\d\n%]{0,40}(\d+(?:\.\d+)?)\s*%/,
    /(\d+(?:\.\d+)?)\s*%\s*(?:השתתפות\s+עצמית|מימון\s+עצמי)/,
    /(?:ממומן\s+בשיעור|שיעור\s+המימון)[^\d\n]{0,20}(\d+(?:\.\d+)?)\s*%/
  ];
  for (var m = 0; m < matchingPatterns.length; m++) {
    var mm = text.match(matchingPatterns[m]);
    if (mm) {
      result.matching = mm[1] + '%';
      break;
    }
  }

  // מועד שאלות
  var qPatterns = [
    /(?:הגשת\s+שאלות|מועד\s+שאלות|שאלות\s+הבהרה\s+עד)[^\d\n]{0,30}(\d{1,2})[\/\.\-](\d{1,2})[\/\.\-](\d{4})/,
    /(\d{1,2})[\/\.\-](\d{1,2})[\/\.\-](\d{4})[^\n]{0,30}(?:שאלות|הבהרה)/
  ];
  for (var q = 0; q < qPatterns.length; q++) {
    var qm = text.match(qPatterns[q]);
    if (qm) {
      var d = qm[1], mo = qm[2], y = qm[3];
      result.questionsDate = d.padStart(2,'0') + '/' + mo.padStart(2,'0') + '/' + y;
      break;
    }
  }

  return result;
}

/**
 * עדכון כל הקולות הקוראים בגיליון עם נתונים מ-gov.il
 * הרץ פעם אחת לאחר scanEmails
 */
function enrichAllCallsFromGovIl() {
  var ss    = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName('קולות קוראים');
  if (!sheet || sheet.getLastRow() <= 1) {
    Logger.log('אין נתונים לעדכון');
    return;
  }

  var data = sheet.getDataRange().getValues();
  var updated = 0;

  for (var i = 1; i < data.length; i++) {
    var row        = data[i];
    var callNumber = String(row[COL.CALL_NUMBER] || '').trim();
    var budget     = String(row[COL.BUDGET]   || '').trim();
    var matching   = String(row[COL.MATCHING] || '').trim();

    // אם יש כבר נתונים — דלג
    if (budget && matching) continue;
    // אם אין מספר קול קורא — דלג
    if (!callNumber) continue;

    Logger.log('מאתר נתוני gov.il עבור: ' + callNumber);
    var govData = fetchGovIlData(callNumber);
    if (!govData) continue;

    if (govData.budget && !budget) {
      sheet.getRange(i + 1, COL.BUDGET + 1).setValue(govData.budget);
    }
    if (govData.matching && !matching) {
      sheet.getRange(i + 1, COL.MATCHING + 1).setValue(govData.matching);
    }
    if (govData.questionsDate && !String(row[COL.QUESTIONS_DATE] || '').trim()) {
      sheet.getRange(i + 1, COL.QUESTIONS_DATE + 1).setValue(govData.questionsDate);
    }
    if (govData.govPageUrl && !String(row[COL.SUPPORT_LINK] || '').trim()) {
      sheet.getRange(i + 1, COL.SUPPORT_LINK + 1).setValue(govData.govPageUrl);
    }

    updated++;
    Utilities.sleep(1000); // נחכה שנייה בין בקשות
  }

  Logger.log('enrichAllCallsFromGovIl: עודכנו ' + updated + ' שורות');
  return updated;
}

/**
 * בדיקת gov.il API — הרץ לניסיון ידני
 */
function testGovIlForCallNumber() {
  var TEST_CALL = '1644/25'; // שנה לפי הצורך
  var result = fetchGovIlData(TEST_CALL);
  Logger.log('תוצאת בדיקה עבור ' + TEST_CALL + ':');
  Logger.log(JSON.stringify(result, null, 2));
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
  // חפש את הקישור למבחן תמיכה
  var marker = 'קישור למבחן תמיכה';
  var idx = html.indexOf(marker);
  if (idx !== -1) {
    // חפש href לפני ואחרי הסמן
    var segment = html.substring(Math.max(0, idx - 300), idx + 300);
    var m = segment.match(/href=["']([^"']+)["']/i);
    if (m) {
      var url = m[1];
      if (!/^https?:\/\//i.test(url)) url = 'https:' + url;
      return url.replace(/[,.\)]+$/, '');
    }
  }
  // Fallback: חפש בטקסט הפשוט
  var ptIdx = plainText.indexOf(marker);
  if (ptIdx !== -1) {
    var after = plainText.substring(ptIdx + marker.length, ptIdx + marker.length + 400);
    var m2 = after.match(/https?:\/\/[^\s\n]+/);
    if (m2) return m2[0].replace(/[,.\)]+$/, '');
  }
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
      result.push({
        id:   f.getId(),
        name: f.getName(),
        size: f.getSize(),
        url:  f.getDownloadUrl()
      });
    }
    return result;
  } catch(err) {
    return [];
  }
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
  Logger.log('גיליון אותחל בהצלחה');
}

function setupTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'scanEmails')
      ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger('scanEmails')
    .timeBased()
    .everyDays(1)
    .atHour(9)
    .nearMinute(0)
    .inTimezone('Asia/Jerusalem')
    .create();
  Logger.log('טריגר הוגדר: כל יום ב-09:00');
}

function resetProcessedIds() {
  var ss    = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName('קולות קוראים');
  if (!sheet || sheet.getLastRow() <= 1) return;
  sheet.getRange(2, COL.PROCESSED_IDS + 1, sheet.getLastRow() - 1, 1).clearContent();
  Logger.log('מזהי עיבוד נוקו');
}

// העלאת קובץ מ-base64 לתיקיית Drive
function uploadFileToDrive(folderId, fileName, base64Data, mimeType) {
  var folder = DriveApp.getFolderById(folderId);
  var decoded = Utilities.newBlob(Utilities.base64Decode(base64Data), mimeType || 'application/octet-stream', fileName);
  folder.createFile(decoded);
  return fileName;
}

// הורדת קובץ מ-URL לתיקיית Drive
function downloadUrlToDrive(folderId, url) {
  var folder = DriveApp.getFolderById(folderId);
  var resp   = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
  if (resp.getResponseCode() !== 200) throw new Error('HTTP ' + resp.getResponseCode());
  var blob   = resp.getBlob();
  var fname  = url.split('/').pop().split('?')[0] || 'downloaded_file';
  fname = decodeURIComponent(fname);
  blob.setName(fname);
  folder.createFile(blob);
  return fname;
}

// מחיקת קובץ מ-Drive
function deleteFileFromDrive(fileId) {
  DriveApp.getFileById(fileId).setTrashed(true);
  return true;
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
