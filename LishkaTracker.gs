/**
 * משימות לשכה: קובץ מאוחד להדבקה ב-Apps Script (נוצר אוטומטית מ-apps-script/*.gs, לא לערוך ידנית).
 * מקור: הריפו office-calendar-manager, תיקיית apps-script. לבנייה מחדש: node apps-script/build_bundle.js
 */

/* ======================= weekly_status.gs ======================= */

/**
 * עדכון סטטוס שבועי במייל: לשכת ראש המועצה, קרני שומרון.
 *
 * מה זה עושה:
 *   ראשון 08:00   כל אחראי מקבל מייל עם רשימה ממוספרת של המשימות הפתוחות שלו.
 *   כל 15 דקות    תשובות למיילים האלה נקראות, מפוענחות ומעדכנות את לשונית "משימות".
 *   שלישי 09:00   תזכורת אחת למי שעוד לא ענה.
 *   רביעי 09:00   דוח לעידו (ולמי שמסומן "מקבל דוח הסלמה"): באיחור, מעוכב, מי לא עדכן.
 *
 * נדרש באותו פרויקט Apps Script: reply_parser.gs (הפענוח), ids.gs (מזהים, onEdit/onOpen ודשבורד), logo.gs.
 * שמות שמסתיימים ב-_ הם פרטיים: Google לא מאפשרת להפעיל אותם מבחוץ, ולא כ-handler של טריגר.
 *
 * הגדרות (Project Settings -> Script Properties), כולן אופציונליות:
 *   TEST_MODE          "true" = כל המיילים יוצאים רק ל-TEST_EMAIL (ברירת מחדל: true עד שמכבים)
 *   TEST_EMAIL         לאן נשלח במצב בדיקה. חובה במצב בדיקה, וחייבת להיות כתובת אחרת מחשבון הלשכה
 *   ADMIN_EMAIL        מי מקבלת סיכום שליחה ו"לבדיקת הלשכה" (ברירת מחדל: החשבון שמריץ)
 *   ANTHROPIC_API_KEY  אם מוגדר, תשובות לא ברורות נשלחות גם לפענוח של Claude
 */

var WS_CFG = {
  SHEET_TASKS: 'משימות',
  SHEET_PEOPLE: 'אנשים',
  SHEET_LOG: 'יומן עדכונים',
  SHEET_SENT: 'מעקב שליחות',
  SENDER_NAME: 'לשכת ראש המועצה',
  TZ: 'Asia/Jerusalem',
  TAG_PREFIX: 'LSK',
  CLAUDE_MODEL: 'claude-haiku-5-5',
  COL: {
    id: 'מזהה', task: 'משימה', projectName: 'שם הפרויקט', owner: 'אחראי', status: 'סטטוס',
    done: 'בוצע', statusDetail: 'פירוט סטטוס', due: 'תאריך יעד', updated: 'עודכן',
    priority: 'עדיפות', category: 'סוג', forWho: 'עבור', opened: 'תאריך פתיחה', projectId: 'מזהה פרויקט',
    remind: 'תזכורת', remindNote: 'תזכורת-הנחיות', remindBy: 'תזכורת-מי', remindTo: 'תזכורת-למי'
  },
  PEOPLE_HEADERS: ['שם', 'מייל', 'מחלקה', 'מקבל דוח הסלמה', 'פעיל', 'מפתח'],
  KEY_HEADER: 'מפתח',  // מפתח אישי לקישור לאפליקציה. עמודה מוסתרת; לא לשתף
  LOG_HEADERS: ['זמן', 'מזהה משימה', 'משימה', 'שדה', 'ערך קודם', 'ערך חדש', 'מי עדכן', 'הטקסט המקורי', 'מצב'],
  SENT_HEADERS: ['תג', 'שבוע', 'שם', 'מייל', 'מזהי משימות', 'נשלח', 'ענה', 'תזכורת', 'הודעות שעובדו']
};

var WS_CLOSED = ['הושלם', 'בוטל'];
var WS_VALID_STATUSES = ['טרם החל', 'בבירור', 'בביצוע', 'מעוכב', 'הושלם', 'בוטל'];
// דשבורד הלשכה: עדיפות, סוג ועבור מי. ריק = רגיל / "לא סווג" / לשכה.
var WS_PRIORITIES = ['דחוף', 'גבוה', 'רגיל', 'נמוך'];
var WS_CATEGORIES = ['פגישה ותיאום', 'מעקב מול גורם', 'החלטה או אישור', 'פניית תושב', 'קולות קוראים ותב"רים', 'מסמך והכנה', 'ביצוע בשטח', 'אירוע ודוברות', 'אחר'];
var WS_FOR = ['יהונתן', 'שגיא', 'עידו', 'לשכה'];
var WS_ROLE_OFFICE = 'לשכה';
// תזכורת למשימה: למי נשלח המייל בבוקר של התאריך
var WS_REMIND_TO = ['קובע', 'אחראי', 'שניהם'];
var WS_REMIND_NOTE_MAX = 500;

/* ============================== נקודות כניסה ============================== */

/** מתקין את כל הטריגרים (פעם אחת). מוחק קודם טריגרים ישנים של הקובץ הזה בלבד. */
function wsInstallTriggers() {
  wsGuard_();
  // 'wsAddMenu_' נשאר ברשימה רק כדי לנקות טריגר ישן מגרסה קודמת. התפריט נבנה עכשיו ב-onOpen הפשוט (ids.gs).
  var mine = ['wsSendTaskReminders', 'wsSendWeeklyDigests', 'wsSendOfficeDigests', 'wsProcessReplies', 'wsSendReminders', 'wsSendEscalationReport', 'wsRefreshDashboards', 'wsAddMenu_', 'wsAddMenu'];
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (mine.indexOf(t.getHandlerFunction()) !== -1) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('wsSendWeeklyDigests').timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(8).inTimezone(WS_CFG.TZ).create();
  // חברי הלשכה: שני ורביעי ~08:30 (Google מריצה בטווח של כ-15 דקות סביב השעה)
  ScriptApp.newTrigger('wsSendOfficeDigests').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(8).nearMinute(30).inTimezone(WS_CFG.TZ).create();
  ScriptApp.newTrigger('wsSendOfficeDigests').timeBased().onWeekDay(ScriptApp.WeekDay.WEDNESDAY).atHour(8).nearMinute(30).inTimezone(WS_CFG.TZ).create();
  ScriptApp.newTrigger('wsProcessReplies').timeBased().everyMinutes(15).create();
  ScriptApp.newTrigger('wsSendReminders').timeBased().onWeekDay(ScriptApp.WeekDay.TUESDAY).atHour(9).inTimezone(WS_CFG.TZ).create();
  ScriptApp.newTrigger('wsSendEscalationReport').timeBased().onWeekDay(ScriptApp.WeekDay.WEDNESDAY).atHour(9).inTimezone(WS_CFG.TZ).create();
  ScriptApp.newTrigger('wsRefreshDashboards').timeBased().everyDays(1).atHour(8).inTimezone(WS_CFG.TZ).create();
  ScriptApp.newTrigger('wsSendTaskReminders').timeBased().everyDays(1).atHour(8).inTimezone(WS_CFG.TZ).create();
  ScriptApp.newTrigger('wsRefreshDashboards').timeBased().everyDays(1).atHour(17).inTimezone(WS_CFG.TZ).create();
  wsEnsureSheets_();
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty('TEST_MODE') === null) props.setProperty('TEST_MODE', 'true');
  wsToast_('הותקן. מצב בדיקה: ' + (wsIsTestMode_() ? 'פעיל, כל המיילים נשלחים רק אלייך' : 'כבוי'));
}

/** תפריט בגיליון. נקרא מ-onOpen הפשוט ב-ids.gs. בלי פעולות על נתונים, ולכן בלי wsGuard_. */
function wsAddMenu() {
  SpreadsheetApp.getUi().createMenu('📬 עדכוני סטטוס')
    .addItem('⚙️ התקנה ראשונה (או עיצוב מחדש)', 'wsSetupAll')
    .addSeparator()
    .addItem('📋 שלח עכשיו את מיילי המשימות לחברי הלשכה', 'wsSendOfficeDigests')
    .addItem('שלח עכשיו את המיילים השבועיים (מנהלים)', 'wsSendWeeklyDigests')
    .addItem('קרא תשובות עכשיו', 'wsProcessReplies')
    .addItem('שלח תזכורות עכשיו', 'wsSendReminders')
    .addItem('שלח דוח הסלמה עכשיו', 'wsSendEscalationReport')
    .addItem('🔔 שלח עכשיו את "לטיפול היום" (תזכורות ויעד היום)', 'wsSendTaskReminders')
    .addItem('רענן את הדשבורד עכשיו', 'wsRefreshDashboards')
    .addSeparator()
    .addItem('צור קישורים אישיים לאפליקציה (רק למי שחסר)', 'wsGenerateKeys')
    .addItem('החלף קישור אישי של אדם אחד', 'wsRotateKeyPrompt')
    .addItem('📲 שלח לכל חברי הלשכה את הקישור לאפליקציה', 'wsSendAppLinksToOfficePrompt')
    .addItem('📨 שלח לאדם את הקישור האישי שלו במייל', 'wsSendAppLinkPrompt')
    .addSeparator()
    .addItem('הפעל / כבה מצב בדיקה', 'wsToggleTestMode')
    .addItem('התקן מחדש את התזמונים', 'wsInstallTriggers')
    .addToUi();
}

function wsToggleTestMode() {
  wsGuard_();
  var props = PropertiesService.getScriptProperties();
  var next = wsIsTestMode_() ? 'false' : 'true';
  props.setProperty('TEST_MODE', next);
  wsToast_(next === 'true' ? 'מצב בדיקה פעיל: כל המיילים נשלחים רק אלייך' : 'מצב בדיקה כבוי: המיילים יוצאים לאנשים עצמם');
}

/** ראשון בבוקר: מייל שבועי למנהלים (כל מי שאינו בלשכה). */
function wsSendWeeklyDigests(e) {
  wsGuard_(e);
  return wsSendDigests_('managers');
}

/** שני ורביעי בבוקר: מייל "המשימות שלך" לחברי הלשכה. */
function wsSendOfficeDigests(e) {
  wsGuard_(e);
  return wsSendDigests_('office');
}

/**
 * שליחת מייל משימות פתוחות לקבוצה: 'office' (מחלקה/תפקיד "לשכה") או 'managers' (כל השאר).
 * מנהלים: פעם בשבוע (מפתח = שבוע). לשכה: פעם ביום (מפתח = "יום-yyyyMMdd"), כדי ששני ורביעי לא יחסמו זה את זה.
 * מחזיר את מספר המיילים שנשלחו.
 */
function wsSendDigests_(group) {
  var isOffice = group === 'office';
  wsEnsureSheets_();
  var today = wsToday_();
  var dayKey = Utilities.formatDate(today, WS_CFG.TZ, 'yyyyMMdd');
  var tagKey = isOffice ? dayKey : wsWeekKey_(today);
  var rowKey = isOffice ? 'יום-' + dayKey : tagKey;
  var people = wsReadPeople_();
  var tasks = wsReadTasks_().filter(wsIsOpen_);
  var sentSheet = wsSheet_(WS_CFG.SHEET_SENT);
  // שליחת בדיקה נרשמת תחת "בדיקה-<מפתח>": אפשר לשלוח בדיקות שוב ושוב, והן לא חוסמות את השליחה האמיתית
  // אחרי שמכבים את מצב הבדיקה (וגם לא נכנסות לתזכורות ולדוח ההסלמה, שמסננים לפי השבוע בלבד).
  var testMode = wsIsTestMode_();
  var sentKey = testMode ? 'בדיקה-' + rowKey : rowKey;
  // הגיליון הופך '20261129' למספר, ולכן כל השוואה של עמודת "שבוע" נעשית דרך String().
  var alreadySent = {};
  if (!testMode) wsRows_(sentSheet).forEach(function (r) { if (String(r['שבוע']) === rowKey) alreadySent[r['שם']] = true; });

  var byOwner = wsGroupByOwner_(tasks);
  // לשכה: גם מי שאין לו משימות משלו, אבל יש משימות שמבוצעות "עבורו" (יהונתן / שגיא / עידו)
  var names = Object.keys(byOwner);
  if (isOffice) Object.keys(people).forEach(function (n) { if (names.indexOf(n) === -1 && waIsOffice_(people[n])) names.push(n); });
  var sent = [], skipped = [];
  names.sort().forEach(function (owner) {
    if (alreadySent[owner]) return;  // לא שולחים פעמיים (למשל הרצה ידנית + טריגר)
    var person = people[owner];
    if (person && waIsOffice_(person) !== isOffice) return;  // כל קבוצה בלוח הזמנים שלה
    if (!person || !person.email) { if (!isOffice) skipped.push(owner + ' (אין מייל בלשונית "אנשים")'); return; }
    if (!person.active) return;
    var list = (byOwner[owner] || []).sort(wsByPriorityDue_);
    var forList = isOffice ? wsTasksForPerson_(tasks, owner) : [];
    if (!list.length && !forList.length) return;  // אין מה לשלוח
    // תג נפרד לבדיקה וללשכה, כדי שתג של מייל אחד לא יתנגש בתג של מייל אחר באותו תאריך
    var tag = WS_CFG.TAG_PREFIX + '-' + tagKey + '-' + wsShortHash_((testMode ? 'test:' : '') + (isOffice ? 'day:' : '') + person.email);
    var subject = isOffice
      ? 'המשימות שלך | ' + [list.length ? list.length + ' פתוחות' : '', forList.length ? forList.length + ' בטיפול עבורך' : ''].filter(String).join(' · ') + ' [' + tag + ']'
      : 'עדכון משימות שבועי | ' + list.length + ' משימות פתוחות [' + tag + ']';
    var url = wsPersonalUrl_(person);
    var html = wsBuildDigestHtml(owner, list, today, tag, false, url, isOffice ? 'המשימות שלך' : '', forList);
    var plain = (list.length ? wsBuildDigestPlain_(owner, list, today) : 'שלום ' + owner + ',') +
      (forList.length ? '\n\nבטיפול עבורך (' + forList.length + '):\n' + forList.map(function (t) {
        return '- ' + t.task + ' | ' + wsWhoPlain_(t) + ' | ' + (t.status || '') + (t.due ? ' | יעד ' + wsFmt_(t.due) : '');
      }).join('\n') : '') +
      (url ? '\n\nלאפליקציה: ' + url : '');
    wsSend_(person.email, subject, plain, html);
    sentSheet.appendRow([tag, sentKey, owner, person.email, list.map(function (t) { return t.id; }).join(','), new Date(), '', '', '']);
    sent.push(owner + ' (' + list.length + (forList.length ? ' + ' + forList.length + ' עבורו' : '') + ')');
  });

  wsNotifyAdmin_(isOffice ? 'סיכום שליחה: המשימות של חברי הלשכה' : 'סיכום שליחה שבועית',
    '<p><b>נשלח ל-' + sent.length + ':</b> ' + wsEsc_(sent.join(', ') || 'אף אחד') + '</p>' +
    (skipped.length ? '<p style="color:#b42318"><b>לא נשלח (חסר מייל):</b> ' + wsEsc_(skipped.join(', ')) +
      '<br>כדי לתקן: ממלאים מייל בלשונית "אנשים" ומריצים שוב "שלח עכשיו". מי שכבר קיבל לא יקבל שוב.</p>' : '') +
    (wsAppUrl_() ? '' : '<p style="color:#b42318"><b>המיילים יצאו בלי כפתור לאפליקציה:</b> לא הוגדרה כתובת האפליקציה. ' +
      'בעורך Apps Script: הגדרות הפרויקט ← מאפייני סקריפט ← APP_URL = הכתובת מ"ניהול פריסות" (מסתיימת ב-/exec).</p>') +
    (testMode ? '<p>⚠️ מצב בדיקה: כל המיילים נשלחו רק אלייך.</p>' : ''));
  return sent.length;
}

/** כל 15 דקות: קריאת תשובות ועדכון הגיליון. */
function wsProcessReplies(e) {
  wsGuard_(e);
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30 * 1000)) return;  // הרצה קודמת עוד רצה
  try {
    wsEnsureSheets_();
    var sentSheet = wsSheet_(WS_CFG.SHEET_SENT);
    var sentRows = wsRows_(sentSheet);
    if (!sentRows.length) return;
    var byTag = {};
    sentRows.forEach(function (r) { byTag[r['תג']] = r; });

    var me = Session.getEffectiveUser().getEmail().toLowerCase();
    var threads = GmailApp.search('subject:' + WS_CFG.TAG_PREFIX + ' newer_than:14d', 0, 100);
    var tasksById = null;  // נטען רק אם יש מה לעדכן
    var adminNotes = [];

    threads.forEach(function (thread) {
     try {
      var tagMatch = new RegExp(WS_CFG.TAG_PREFIX + '-\\d{8}-[0-9a-f]+').exec(thread.getFirstMessageSubject());
      if (!tagMatch || !byTag[tagMatch[0]]) return;
      var row = byTag[tagMatch[0]];
      var processed = String(row['הודעות שעובדו'] || '').split(',').filter(String);
      var taskIds = String(row['מזהי משימות']).split(',');

      thread.getMessages().forEach(function (msg) {
        if (processed.indexOf(msg.getId()) !== -1) return;
        var from = wsExtractEmail_(msg.getFrom());
        processed.push(msg.getId());
        if (from === me) return;  // ההודעות שלנו (המייל המקורי, תזכורות, אישורים)
        if (wsIsAutoMessage_(from, msg.getSubject())) return;  // החזרת דואר / הודעה אוטומטית: לא תשובה, ולא עונים לה (מונע לולאה)
        // במצב רגיל מקבלים תשובה רק מהאחראי עצמו; במצב בדיקה גם מכתובת הבדיקה
        if (!wsIsTestMode_() && from !== String(row['מייל']).toLowerCase()) {
          adminNotes.push('תשובה מכתובת לא מוכרת (' + from + ') לשרשור של ' + row['שם'] + ', לא עובדה.');
          return;
        }
        if (!tasksById) tasksById = wsTasksById_();
        var result = wsHandleReply_(msg.getPlainBody(), taskIds, tasksById, row['שם'], from);
        row['ענה'] = new Date();
        wsConfirmToSender_(msg, row['שם'], result, taskIds, tasksById);
        if (result.unclear.length) adminNotes.push(row['שם'] + ': לבדיקה – ' + result.unclear.map(function (u) {
          var t = u.index ? tasksById[taskIds[u.index - 1]] : null;
          return (t ? t.id + ' ' + t.task : 'תשובה כללית') + ' ("' + String(u.text || '').slice(0, 120) + '")';
        }).join('; '));
      });

      row['הודעות שעובדו'] = processed.join(',');
      wsWriteRow_(sentSheet, row);
     } catch (err) {
      // שרשור אחד שנכשל לא עוצר את השאר
      wsLog_([new Date(), '', '', '', '', '', 'מערכת', String(err && err.message || err), 'שגיאה בקריאת תשובה: ' + thread.getFirstMessageSubject()]);
      adminNotes.push('שגיאה בקריאת תשובה (' + thread.getFirstMessageSubject() + '): ' + (err && err.message || err));
     }
    });

    if (adminNotes.length) wsNotifyAdmin_('תשובות שדורשות בדיקה', '<ul><li>' + adminNotes.map(wsEsc_).join('</li><li>') + '</li></ul>');
  } finally {
    lock.releaseLock();
  }
}

/** שלישי: תזכורת אחת למי שלא ענה השבוע. */
function wsSendReminders(e) {
  wsGuard_(e);
  var weekKey = wsWeekKey_(wsToday_());
  var sentSheet = wsSheet_(WS_CFG.SHEET_SENT);
  var tasksById = wsTasksById_();
  var people = wsReadPeople_();
  wsRows_(sentSheet).forEach(function (row) {
    if (String(row['שבוע']) !== weekKey || row['ענה'] || row['תזכורת']) return;
    var list = String(row['מזהי משימות']).split(',').map(function (id) { return tasksById[id]; }).filter(Boolean);
    if (!list.some(wsIsOpen_)) return;  // הכול כבר נסגר בדרך אחרת
    var subject = 'תזכורת: עדכון משימות שבועי [' + row['תג'] + ']';
    var url = wsPersonalUrl_(people[row['שם']]);
    var html = wsBuildDigestHtml(row['שם'], list, wsToday_(), row['תג'], true, url);
    wsSend_(row['מייל'], subject, wsBuildDigestPlain_(row['שם'], list, wsToday_()) + (url ? '\n\nעדכון המשימות שלי: ' + url : ''), html);
    row['תזכורת'] = new Date();
    wsWriteRow_(sentSheet, row);
  });
}

/* ============================== תזכורות למשימות ============================== */

/** מוסיף את עמודות התזכורת ללשונית "משימות" אם חסרות (גיליון שנבנה לפני התזכורות). */
function wsEnsureRemindColumns_(sheet) {
  var c = WS_CFG.COL;
  if (!setupEnsureColumns_(sheet, [c.remind, c.remindNote, c.remindBy, c.remindTo])) return false;
  var col = wsHeaderMap_(sheet)[c.remind];
  sheet.getRange(2, col, Math.max(sheet.getMaxRows() - 1, 1), 1).setNumberFormat('dd.mm.yyyy');
  return true;
}

/** למי נשלחת תזכורת: מי שקבע, האחראים, או שניהם. שמות בלבד, בלי כפילות. */
function wsRemindRecipients_(t) {
  var to = t.remindTo || 'קובע', names = [];
  if (to !== 'אחראי' && t.remindBy) names.push(t.remindBy);
  if (to !== 'קובע') wsSplitOwners_(t.owner).forEach(function (n) { names.push(n); });
  return names.filter(function (n, i) { return n && names.indexOf(n) === i; });
}

/**
 * כל בוקר ב-08:00: מייל "🔔 לטיפול היום" לכל מי שיש לו משהו לטפל בו היום:
 *   🔔 תזכורת שהגיע זמנה (כולל מימים קודמים שעוד לא נשלחו, למשל שבת, שבה לא שולחים).
 *   📅 משימה שתאריך היעד שלה היום, לאחראים עליה: לסגור או לעדכן יעד.
 * כל פריט נשלח פעם אחת: הסימון נשמר ב-Script Properties לפי מזהה המשימה והתאריך.
 */
function wsSendTaskReminders(e) {
  wsGuard_(e);
  var today = wsToday_();
  if (today.getDay() === 6 && e && e.triggerUid) return 0;  // שבת: לא שולחים
  var props = PropertiesService.getScriptProperties();
  var readSent = function (k) { try { return JSON.parse(props.getProperty(k) || '{}') || {}; } catch (err) { return {}; } };
  var sentR = readSent('REMIND_SENT'), sentD = readSent('DUE_SENT');
  var iso = function (d) { return Utilities.formatDate(d, WS_CFG.TZ, 'yyyy-MM-dd'); };
  var people = wsReadPeople_();
  var tasks = wsReadTasks_();
  var valid = function (n) { return people[n] && people[n].active && people[n].email; };
  var byName = {}, problems = [];
  var add = function (n, t, kind) {
    var list = byName[n] = byName[n] || [];
    var it = list.filter(function (x) { return x.t === t; })[0];
    if (!it) { it = { t: t, remind: false, due: false }; list.push(it); }
    it[kind] = true;
  };
  var rems = tasks.filter(function (t) { return wsIsOpen_(t) && t.remind && t.remind <= today && sentR[t.id] !== iso(t.remind); });
  rems.forEach(function (t) {
    var ok = wsRemindRecipients_(t).filter(valid);
    // אף נמען תקין (למשל אחראי בלי מייל): לפחות מי שקבע
    if (!ok.length && t.remindBy && valid(t.remindBy)) ok = [t.remindBy];
    if (!ok.length) { problems.push(t.id + ' ' + t.task); return; }
    ok.forEach(function (n) { add(n, t, 'remind'); });
  });
  var dues = tasks.filter(function (t) { return wsIsOpen_(t) && t.due && t.due.getTime() === today.getTime() && sentD[t.id] !== iso(t.due); });
  dues.forEach(function (t) { wsSplitOwners_(t.owner).filter(valid).forEach(function (n) { add(n, t, 'due'); }); });
  Object.keys(byName).forEach(function (name) {
    var list = byName[name].sort(function (a, b) { return wsByPriorityDue_(a.t, b.t); });
    var url = wsPersonalUrl_(people[name]);
    wsSend_(people[name].email, '🔔 לטיפול היום (' + list.length + ')',
      wsBuildTaskReminderPlain_(name, list, today, url), wsBuildTaskReminderHtml(name, list, today, url));
    list.forEach(function (it) {
      var t = it.t;
      if (it.remind) wsLog_([new Date(), t.id, t.task, 'תזכורת', wsFmt_(t.remind), 'נשלח מייל ל' + name, 'מערכת', t.remindNote, 'תזכורת נשלחה']);
      if (it.due) wsLog_([new Date(), t.id, t.task, 'תאריך יעד', wsFmt_(t.due), 'נשלח מייל ל' + name, 'מערכת', '', 'היום תאריך היעד']);
    });
  });
  // שומרים סימון רק למה שעדיין רלוונטי, כדי שהרשימה לא תגדל לנצח
  var keepR = {}, keepD = {};
  tasks.forEach(function (t) {
    if (t.remind) { var k = iso(t.remind); if (sentR[t.id] === k || rems.indexOf(t) !== -1) keepR[t.id] = k; }
    if (t.due && t.due >= today) { var d = iso(t.due); if (sentD[t.id] === d || dues.indexOf(t) !== -1) keepD[t.id] = d; }
  });
  props.setProperty('REMIND_SENT', JSON.stringify(keepR));
  props.setProperty('DUE_SENT', JSON.stringify(keepD));
  if (problems.length) {
    wsNotifyAdmin_('תזכורות שלא נשלחו', '<p>לתזכורות האלה אין נמען עם מייל פעיל בלשונית "אנשים":</p><ul>' +
      problems.map(function (x) { return '<li>' + wsEsc_(x) + '</li>'; }).join('') + '</ul>');
  }
  return Object.keys(byName).length;
}

/** מייל "לטיפול היום". items: [{t, remind, due}]. פונקציה טהורה (רק מחרוזות), כך שאפשר לבדוק אותה מקומית. */
function wsBuildTaskReminderHtml(name, items, today, appUrl) {
  var c = WS_COLORS;
  var first = String(name).split(' ')[0];
  var rows = items.map(function (it) {
    var t = it.t, tags = [];
    if (it.due) tags.push('<span style="background:' + c.orangeBg + ';color:' + c.orange + ';font-weight:bold;padding:1px 8px;border-radius:10px">📅 היום תאריך היעד</span>');
    if (it.remind) {
      var from = t.remindBy && t.remindBy !== name ? 'תזכורת מ' + wsEsc_(t.remindBy.split(' ')[0]) : 'תזכורת שקבעת';
      tags.push('🔔 ' + from + (t.remind < today ? ' · נקבעה ל-' + wsFmt_(t.remind) : ''));
    }
    var meta = [t.projectName ? 'פרויקט: ' + wsEsc_(t.projectName) : '', t.status ? 'סטטוס: ' + wsEsc_(t.status) : ''].filter(String).join(' · ');
    return '<tr><td style="padding:14px 0;border-bottom:1px solid ' + c.line + '">' +
      '<div style="font-size:13px;color:' + c.muted + '">' + tags.join(' · ') + ' · ' + wsEsc_(t.id) + '</div>' +
      '<div style="font-weight:bold;margin-top:2px">' + wsPriorityBadge_(t.priority) + wsEsc_(t.task) + '</div>' +
      (it.remind && t.remindNote ? '<div style="background:' + c.orangeBg + ';border-right:4px solid ' + c.orange + ';border-radius:8px;padding:10px 12px;margin:8px 0;font-size:15px">' +
        '<b>מה לעשות:</b><br>' + wsEsc_(t.remindNote).replace(/\n/g, '<br>') + '</div>' : '') +
      (it.due ? '<div style="font-size:14px;margin:6px 0">הושלמה? מסמנים "בוצע". לא הספקת? מעדכנים יעד חדש.</div>' : '') +
      wsWhoLine_(t) +
      (meta ? '<div style="font-size:13px;color:' + c.muted + '">' + meta + '</div>' : '') +
      (t.statusDetail ? '<div style="font-size:13px;color:' + c.muted + '">עדכון אחרון: ' + wsEsc_(t.statusDetail) + '</div>' : '') +
      (it.due ? '' : '<div style="margin-top:4px">' + wsDueBadge_(t.due, today) + '</div>') + '</td></tr>';
  }).join('');
  var button = appUrl
    ? '<table role="presentation" cellpadding="0" cellspacing="0" style="margin:16px 0 4px"><tr><td style="background:' + c.navy + ';border-radius:12px">' +
      '<a href="' + wsEsc_(appUrl) + '" style="display:inline-block;padding:14px 28px;color:#ffffff;text-decoration:none;font-weight:bold;font-size:17px">פתיחה באפליקציה</a></td></tr></table>' +
      '<div style="font-size:14px;color:' + c.muted + '">באפליקציה הן מחכות בקובייה "🔔 לטיפול היום": ✓ בוצע, 📅 דחיית יעד, או 🔔 להקפיץ שוב.</div>'
    : '';
  return wsShell_('לטיפול היום',
    '<p style="margin:0 0 8px">שלום ' + wsEsc_(first) + ', ' + (items.length === 1 ? 'משימה אחת מחכה לך היום:' : items.length + ' משימות מחכות לך היום:') + '</p>' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" dir="rtl">' + rows + '</table>' + button,
    'נשלח אוטומטית מלשכת ראש המועצה');
}

function wsBuildTaskReminderPlain_(name, items, today, appUrl) {
  return 'שלום ' + String(name).split(' ')[0] + ',\n\nמשימות שמחכות לך היום:\n\n' + items.map(function (it) {
    var t = it.t;
    return '• ' + t.task + '\n  ' + wsWhoPlain_(t) + (it.due ? '\n  היום תאריך היעד: לסמן בוצע או לעדכן יעד' : '') +
      (it.remind && t.remindNote ? '\n  מה לעשות: ' + t.remindNote : '') + (it.remind && t.remindBy && t.remindBy !== name ? '\n  (תזכורת מ' + t.remindBy + ')' : '');
  }).join('\n') + (appUrl ? '\n\nפתיחה באפליקציה: ' + appUrl : '');
}

/** רביעי: דוח הסלמה למנכ"ל (ולכל מי שמסומן "מקבל דוח הסלמה = כן"). */
function wsSendEscalationReport(e) {
  wsGuard_(e);
  var today = wsToday_();
  var weekKey = wsWeekKey_(today);
  var people = wsReadPeople_();
  var open = wsReadTasks_().filter(wsIsOpen_);
  var overdue = open.filter(function (t) { return t.due && t.due < today; }).sort(wsByDue_);
  var delayed = open.filter(function (t) { return t.status === 'מעוכב' && !(t.due && t.due < today); });
  var noReply = wsRows_(wsSheet_(WS_CFG.SHEET_SENT)).filter(function (r) { return String(r['שבוע']) === weekKey && !r['ענה']; });
  var openByOwner = wsGroupByOwner_(open);

  var html = wsBuildEscalationHtml(today, open.length, overdue, delayed,
    noReply.map(function (r) { return { name: r['שם'], count: (openByOwner[r['שם']] || []).length }; }));
  var recipients = Object.keys(people).filter(function (n) { return people[n].escalation && people[n].email; })
    .map(function (n) { return people[n].email; });
  if (!recipients.length) {
    wsNotifyAdmin_('דוח הסלמה לא נשלח', '<p>אף אחד לא מסומן "מקבל דוח הסלמה = כן" בלשונית "אנשים".</p>');
    return;
  }
  var subject = 'תמונת מצב משימות | ' + overdue.length + ' באיחור, ' + delayed.length + ' מעוכבות, ' + noReply.length + ' לא עדכנו';
  wsSend_(recipients.join(','), subject, 'תמונת המצב מצורפת בגרסת HTML של המייל.', html);
}

/* ============================== פענוח ועדכון ============================== */

/** מפענח תשובה אחת ומעדכן את הגיליון. מחזיר את תוצאת הפענוח (אחרי AI אם הופעל). */
function wsHandleReply_(body, taskIds, tasksById, ownerName, ownerEmail) {
  var today = wsToday_();
  var result = wsParseReply(body, taskIds.length, today);

  // שכבה 2: Claude, רק אם יש מפתח ויש משהו לא ברור
  if (result.unclear.length && wsApiKey_()) {
    try {
      var ai = wsParseWithClaude_(body, taskIds.map(function (id) { return tasksById[id]; }), today);
      var aiByIndex = {};
      ai.forEach(function (a) { aiByIndex[a.index] = a; });
      var hasGeneralUnclear = result.unclear.some(function (u) { return u.index === null; });
      var stillUnclear = [];
      result.unclear.forEach(function (u) {
        if (u.index && aiByIndex[u.index]) result.updates.push(aiByIndex[u.index]);  // AI פתר משימה ממוספרת
        else if (u.index === null && ai.length) { /* תשובה כללית (בלי מספרים) - AI מטפל בה למטה */ }
        else stillUnclear.push(u);
      });
      if (hasGeneralUnclear) {
        // למשל "הכול בסדר, את הפרקט סיימנו": AI מזהה לאיזו משימה הכוונה
        ai.forEach(function (a) {
          if (!result.updates.some(function (x) { return x.index === a.index; })) result.updates.push(a);
        });
      }
      result.unclear = stillUnclear;
    } catch (e) {
      wsLog_([new Date(), '', '', '', '', '', ownerName, String(e), 'שגיאת AI, נשאר לבדיקה ידנית']);
    }
  }

  var sheet = wsSheet_(WS_CFG.SHEET_TASKS);
  var head = wsHeaderMap_(sheet);
  result.updates.forEach(function (u) {
    var task = tasksById[taskIds[u.index - 1]];
    if (!task) return;
    wsApplyTaskChanges_(sheet, head, task, u, today, ownerName);
  });
  // "לא מכיר/ה את המשימה": בקשת הבהרה אוטומטית ממי שפתח אותה (או ממי שהיא עבורו)
  result.clarify = [];
  result.unclear = result.unclear.filter(function (u) {
    var task = u.unknown && u.index ? tasksById[taskIds[u.index - 1]] : null;
    if (!task) return true;
    var to = wsRequestClarify_(task, ownerName, ownerEmail, u.text, today);
    if (!to) return true;
    result.clarify.push({ index: u.index, text: u.text, to: to });
    return false;
  });
  result.unclear.forEach(function (u) {
    var task = u.index ? tasksById[taskIds[u.index - 1]] : null;
    wsLog_([new Date(), task ? task.id : '', task ? task.task : '', '', '', '', ownerName, u.text, 'לבדיקת הלשכה: ' + u.reason]);
  });
  return result;
}

/**
 * כותב לגיליון עדכון אחד של משימה (סטטוס / יעד / הערה), מסנכרן "בוצע" ו"עודכן", ורושם ביומן.
 * משמש גם את פענוח התשובות במייל וגם את אפליקציית הנייד (webapp.gs).
 * u = { status?: string, dueDate?: 'yyyy-MM-dd', note?: string }. מחזיר את מספר השדות ששונו.
 */
function wsApplyTaskChanges_(sheet, head, task, u, today, who) {
  var changes = [];
  // מי שכתב עדכון במלל התחיל לטפל: "טרם החל" עובר אוטומטית ל"בביצוע" (אלא אם נבחר סטטוס במפורש)
  // "אין חדש" / "לא טופל עדיין" לא נחשב התחלת טיפול
  if (u.note && !u.status && (!task.status || task.status === 'טרם החל') && !wsIsNoProgress_(u.note)) u.status = 'בביצוע';
  if (u.status && u.status !== task.status) {
    changes.push([WS_CFG.COL.status, task.status, u.status]);
    // סקריפט לא מפעיל onEdit (ids.gs), אז מסנכרנים את "בוצע" כאן
    var doneVal = u.status === 'הושלם' ? 'כן' : (task.doneRaw === 'כן' ? 'לא' : task.doneRaw);
    if (doneVal !== task.doneRaw && head[WS_CFG.COL.done]) changes.push([WS_CFG.COL.done, task.doneRaw, doneVal]);
  }
  if (u.dueDate) {
    var p = u.dueDate.split('-');
    var nd = new Date(+p[0], +p[1] - 1, +p[2]);
    if (!task.due || task.due.getTime() !== nd.getTime()) changes.push([WS_CFG.COL.due, task.due ? wsFmt_(task.due) : '', nd]);
  }
  if (u.note) {
    var note = Utilities.formatDate(today, WS_CFG.TZ, 'dd.MM') + ': ' + u.note;
    changes.push([WS_CFG.COL.statusDetail, task.statusDetail, note]);
  }
  if (u.priority && u.priority !== task.priority) changes.push([WS_CFG.COL.priority, task.priority, u.priority]);
  if (u.category !== undefined && u.category !== task.category) changes.push([WS_CFG.COL.category, task.category, u.category]);
  if (u.forWho && u.forWho !== task.forWho) changes.push([WS_CFG.COL.forWho, task.forWho, u.forWho]);
  if (u.task && u.task !== task.task) changes.push([WS_CFG.COL.task, task.task, u.task]);
  if (u.owner !== undefined && u.owner !== (task.owner || '')) changes.push([WS_CFG.COL.owner, task.owner || '', u.owner]);
  if (u.projectId !== undefined && u.projectId !== task.projectId) {
    changes.push([WS_CFG.COL.projectId, task.projectId, u.projectId]);
    changes.push([WS_CFG.COL.projectName, task.projectName, u.projectName || '']);
  }
  // תזכורת: משימה שנסגרת לא צריכה לקפוץ יותר
  if (u.remind === undefined && u.status && WS_CLOSED.indexOf(u.status) !== -1 && task.remind) u.remind = '';
  if (u.remind !== undefined) {
    var rd = u.remind ? new Date(+u.remind.slice(0, 4), +u.remind.slice(5, 7) - 1, +u.remind.slice(8, 10)) : '';
    var rn = u.remind ? (u.remindNote || '') : '', rb = u.remind ? (u.remindBy || '') : '', rt = u.remind ? (u.remindTo || 'קובע') : '';
    var changedDate = (rd ? rd.getTime() : 0) !== (task.remind ? task.remind.getTime() : 0);
    if (changedDate) changes.push([WS_CFG.COL.remind, task.remind ? wsFmt_(task.remind) : '', rd]);
    if (rn !== task.remindNote) changes.push([WS_CFG.COL.remindNote, task.remindNote, rn]);
    // מי קבע ולמי נשלח: נכתבים בלי שורה נפרדת ביומן (הם חלק מאותה תזכורת)
    if (changedDate || rn !== task.remindNote || rt !== (task.remind ? task.remindTo : '')) {
      if (rb !== task.remindBy) changes.push([WS_CFG.COL.remindBy, task.remindBy, rb, true]);
      changes.push([WS_CFG.COL.remindTo, task.remind ? task.remindTo : '', rt, true]);
    }
  }
  if (!changes.length) return 0;
  changes.push([WS_CFG.COL.updated, task.updated ? wsFmt_(task.updated) : '', today]);
  changes.forEach(function (c) {
    if (!head[c[0]]) return;
    sheet.getRange(task.row, head[c[0]]).setValue(c[2]);
    if (c[0] !== WS_CFG.COL.updated && !c[3]) {
      wsLog_([new Date(), task.id, task.task, c[0], c[1], c[2] instanceof Date ? wsFmt_(c[2]) : c[2], who, u.note || '', 'עודכן']);
    }
  });
  // משקפים את השינוי באובייקט, למקרה שהוא נקרא שוב באותה הרצה
  if (u.status) { task.status = u.status; if (head[WS_CFG.COL.done]) task.doneRaw = u.status === 'הושלם' ? 'כן' : (task.doneRaw === 'כן' ? 'לא' : task.doneRaw); }
  if (u.dueDate) task.due = new Date(+u.dueDate.slice(0, 4), +u.dueDate.slice(5, 7) - 1, +u.dueDate.slice(8, 10));
  if (u.note) task.statusDetail = Utilities.formatDate(today, WS_CFG.TZ, 'dd.MM') + ': ' + u.note;
  if (u.priority) task.priority = u.priority;
  if (u.category !== undefined) task.category = u.category;
  if (u.forWho) task.forWho = u.forWho;
  if (u.owner !== undefined) task.owner = u.owner;
  if (u.task) task.task = u.task;
  if (u.projectId !== undefined) { task.projectId = u.projectId; task.projectName = u.projectName || ''; }
  if (u.remind !== undefined) {
    task.remind = u.remind ? new Date(+u.remind.slice(0, 4), +u.remind.slice(5, 7) - 1, +u.remind.slice(8, 10)) : null;
    task.remindNote = u.remind ? (u.remindNote || '') : '';
    task.remindBy = u.remind ? (u.remindBy || '') : '';
    task.remindTo = u.remind ? (u.remindTo || 'קובע') : 'קובע';
  }
  task.updated = today;
  return changes.length - 1;
}

/** שכבה 2: פענוח ב-Claude. מחזיר מערך עדכונים מאומתים באותו מבנה של wsParseReply. */
function wsParseWithClaude_(body, tasks, today) {
  var list = tasks.map(function (t, i) { return (i + 1) + '. ' + (t ? t.task : '(משימה לא נמצאה)'); }).join('\n');
  var prompt =
    'אחראי במועצה ענה למייל שבו קיבל רשימה ממוספרת של המשימות הפתוחות שלו.\n' +
    'התאריך היום: ' + Utilities.formatDate(today, WS_CFG.TZ, 'yyyy-MM-dd') + '.\n\n' +
    'הרשימה שנשלחה:\n' + list + '\n\n' +
    'התשובה (התעלם מציטוט של המייל המקורי אם יש):\n"""\n' + String(body).slice(0, 6000) + '\n"""\n\n' +
    'החזר JSON בלבד, בלי טקסט נוסף, במבנה: {"updates":[{"index":1,"status":"...","dueDate":"YYYY-MM-DD","note":"...","confident":true}]}\n' +
    'status הוא אחד מ: ' + WS_VALID_STATUSES.join(', ') + ', או null אם לא נאמר. dueDate רק אם נאמר יעד חדש, אחרת null.\n' +
    'note = מה שהאחראי כתב על המשימה, בקצרה ובמילים שלו. confident=false אם אינך בטוח. אל תנחש: משימה שלא הוזכרה לא נכללת.';
  var resp = wsFetchWithRetry_('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-api-key': wsApiKey_(), 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({ model: WS_CFG.CLAUDE_MODEL, max_tokens: 1024, messages: [{ role: 'user', content: prompt }] }),
    muteHttpExceptions: true
  });
  var text = JSON.parse(resp.getContentText()).content.map(function (c) { return c.text || ''; }).join('');
  var json = JSON.parse(text.slice(text.indexOf('{'), text.lastIndexOf('}') + 1));
  return (json.updates || []).filter(function (u) {
    return u && u.confident !== false && u.index >= 1 && u.index <= tasks.length &&
      (u.status === null || u.status === undefined || WS_VALID_STATUSES.indexOf(u.status) !== -1) &&
      (!u.dueDate || /^\d{4}-\d{2}-\d{2}$/.test(u.dueDate)) && (u.status || u.dueDate);
  }).map(function (u) {
    return { index: u.index, status: u.status || null, dueDate: u.dueDate || null, note: String(u.note || '').slice(0, 300) + ' (פוענח ע"י AI)' };
  });
}

/** קריאת רשת עם retry לשגיאות חולפות (רשת, 429, 5xx, 529), לפי מוסכמת הריפו. */
function wsFetchWithRetry_(url, options) {
  var delays = [2000, 5000, 15000];
  for (var attempt = 0; ; attempt++) {
    var resp = null, err = null;
    try { resp = UrlFetchApp.fetch(url, options); } catch (e) { err = e; }
    if (resp) {
      var code = resp.getResponseCode();
      if (code >= 200 && code < 300) return resp;
      var transient = code === 429 || code >= 500;
      if (!transient || attempt >= delays.length) throw new Error('שגיאה מ-API (' + code + '): ' + resp.getContentText().slice(0, 300));
    } else if (attempt >= delays.length) {
      throw new Error('שגיאת רשת אחרי ' + (attempt + 1) + ' ניסיונות: ' + err);
    }
    Utilities.sleep(delays[attempt]);
  }
}

/** אישור קצר לשולח: מה עודכן ומה לא הובן. */
function wsConfirmToSender_(msg, ownerName, result, taskIds, tasksById) {
  var html = wsBuildConfirmHtml(ownerName, result, taskIds || [], tasksById || {}, wsToday_());
  msg.reply('תודה! העדכון נקלט.', { htmlBody: html, name: WS_CFG.SENDER_NAME, inlineImages: wsLogoInline_() });
}

/** מייל האישור לתשובה: לכל שורה מזהה ושם המשימה. מה שלא הובן מופיע ראשון, עם מה שנכתב. פונקציה טהורה. */
function wsBuildConfirmHtml(ownerName, result, taskIds, tasksById, today) {
  var c = WS_COLORS;
  var label = function (index) {
    var t = index ? tasksById[taskIds[index - 1]] : null;
    return '<b>' + (index || '') + (t ? ' · ' + wsEsc_(t.id) + ' · ' + wsEsc_(t.task) : (index ? '' : 'חלק מהתשובה')) + '</b>';
  };
  var unclear = result.unclear.map(function (u) {
    return '<li style="margin-bottom:10px">' + label(u.index) +
      '<div style="font-size:14px">כתבת: "' + wsEsc_(String(u.text || '').slice(0, 300)) + '"</div>' +
      '<div style="font-size:13px;color:' + c.muted + '">למה לא עודכן: ' + wsEsc_(u.reason || 'לא זוהה סטטוס') + '</div></li>';
  });
  var parts = result.updates.map(function (u) {
    var bits = [];
    if (u.status) bits.push(u.status);
    if (u.dueDate) bits.push('יעד ' + u.dueDate.split('-').reverse().slice(0, 2).join('.'));
    if (u.note) bits.push('"מה קורה": ' + (u.note.length > 80 ? u.note.slice(0, 80) + '…' : u.note));
    return '<li style="margin-bottom:6px">' + label(u.index) + '<div style="font-size:14px;color:' + c.muted + '">' + wsEsc_(bits.join(' · ') || 'נרשם') + '</div></li>';
  });
  var clarify = (result.clarify || []).map(function (u) {
    return '<li style="margin-bottom:8px">' + label(u.index) +
      '<div style="font-size:14px">נשלחה בקשת הבהרה ל<b>' + wsEsc_(u.to) + '</b>. התשובה תגיע אלייך במייל, והמשימה עברה ל"בבירור".</div></li>';
  });
  var clarifyBox = clarify.length
    ? '<div style="background:#eef6fb;border-right:4px solid ' + c.accent + ';border-radius:8px;padding:12px 14px;margin:0 0 16px">' +
      '<div style="font-weight:bold;color:' + c.accent + ';margin-bottom:6px">❓ נשלחה בקשת הבהרה</div>' +
      '<ul style="margin:0;padding-inline-start:20px">' + clarify.join('') + '</ul></div>'
    : '';
  var unclearBox = unclear.length
    ? '<div style="background:' + c.orangeBg + ';border-right:4px solid ' + c.orange + ';border-radius:8px;padding:12px 14px;margin:0 0 16px">' +
      '<div style="font-weight:bold;color:' + c.orange + ';margin-bottom:6px">⚠️ ' + (unclear.length === 1 ? 'משימה אחת לא עודכנה' : unclear.length + ' משימות לא עודכנו') + '</div>' +
      '<ul style="margin:0;padding-inline-start:20px">' + unclear.join('') + '</ul>' +
      '<div style="font-size:13px;margin-top:6px">לעדכון: עונים שוב עם מספר ומילת סטטוס (בוצע · בטיפול · מחכה · בבירור · בוטל · יעד חדש), או מעדכנים באפליקציה.</div></div>'
    : '';
  return wsShell_('תודה, ' + wsEsc_(String(ownerName).split(' ')[0]) + '!',
    unclearBox + clarifyBox +
    (parts.length ? '<p style="margin:0 0 8px">עודכנו ' + parts.length + ' משימות:</p><ul style="margin:0 0 12px;padding-inline-start:20px">' + parts.join('') + '</ul>' : '') +
    (!parts.length && !unclear.length && !clarify.length ? '<p>קיבלנו את התשובה.</p>' : ''), null);
}

/* ============================== עיצוב המיילים ============================== */

var WS_COLORS = { navy: '#17663a', accent: '#0a86b5', bg: '#f4f6f9', card: '#ffffff', text: '#1d2939', muted: '#667085', line: '#e4e7ec', red: '#b42318', redBg: '#fef3f2', orange: '#b54708', orangeBg: '#fffaeb', green: '#067647' };

function wsShell_(title, inner, footer) {
  var c = WS_COLORS;
  return '<!doctype html><html dir="rtl" lang="he"><body style="margin:0;padding:0;background:' + c.bg + '">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:' + c.bg + ';padding:24px 12px" dir="rtl"><tr><td align="center">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:600px;font-family:Arial,\'Segoe UI\',sans-serif;color:' + c.text + ';direction:rtl;text-align:right">' +
    '<tr><td style="background:' + c.navy + ';color:#fff;padding:16px 20px;border-radius:12px 12px 0 0">' +
    '<table role="presentation" cellpadding="0" cellspacing="0" dir="rtl"><tr>' +
    '<td style="padding-left:14px;vertical-align:middle"><img src="cid:councilLogo" width="56" height="56" alt="מועצה מקומית קרני שומרון" style="display:block;border-radius:28px;background:#fff"></td>' +
    '<td style="vertical-align:middle;color:#fff;text-align:right">' +
    '<div style="font-size:13px;opacity:.85">מועצה מקומית קרני שומרון · לשכת ראש המועצה</div>' +
    '<div style="font-size:20px;font-weight:bold;margin-top:4px">' + title + '</div></td></tr></table></td></tr>' +
    '<tr><td style="background:' + c.card + ';padding:20px 24px;border:1px solid ' + c.line + ';border-top:0;border-radius:0 0 12px 12px;font-size:15px;line-height:1.6">' +
    inner + '</td></tr>' +
    (footer ? '<tr><td style="padding:12px 8px;font-size:12px;color:' + c.muted + ';text-align:center">' + footer + '</td></tr>' : '') +
    '</table></td></tr></table></body></html>';
}

/** מי פתח את המשימה: מתוך "מקור". "אפליקציה (שגיא הדרי)" → "שגיא הדרי"; אחר כמו שהוא ("וואטסאפ לשכה 3.11"). */
function wsOpenedBy_(t) {
  var src = String(t && t.source || '').trim();
  var m = /^אפליקציה\s*\((.+)\)\s*$/.exec(src);
  return m ? m[1].trim() : src;
}

/** שורת "מי" למשימה במייל: נפתחה ע"י · אחראי · עבור · נפתחה ב-. */
function wsWhoLine_(t, opts) {
  opts = opts || {};
  var c = WS_COLORS, b = function (x) { return '<b style="color:' + c.text + '">' + wsEsc_(x) + '</b>'; };
  var by = wsOpenedBy_(t);
  var parts = [
    by ? 'נפתחה ע"י: ' + b(by) : '',
    opts.noOwner ? '' : 'אחראי: ' + b(t.owner || 'טרם נקבע'),
    t.forWho && t.forWho !== 'לשכה' ? 'עבור: ' + b(t.forWho) : '',
    t.opened ? 'נפתחה ב-' + wsFmt_(t.opened) : ''
  ].filter(String);
  return parts.length ? '<div style="font-size:13px;color:' + c.muted + '">' + parts.join(' · ') + '</div>' : '';
}

function wsWhoPlain_(t) {
  var by = wsOpenedBy_(t);
  return [by ? 'נפתחה ע"י: ' + by : '', 'אחראי: ' + (t.owner || 'טרם נקבע'), t.forWho && t.forWho !== 'לשכה' ? 'עבור: ' + t.forWho : ''].filter(String).join(' | ');
}

/* ============================== בקשת הבהרה ("לא מכירה את המשימה") ============================== */

/**
 * למי שולחים בקשת הבהרה. פונקציה טהורה.
 * 1) מי שפתח את המשימה (מתוך "מקור"), אם הוא אדם פעיל עם מייל בלשונית "אנשים".
 * 2) אחרת: מי שהמשימה "עבורו" (יהונתן / שגיא / עידו) לפי שם פרטי. "לשכה" לא נחשב.
 * לא שולחים לשואל עצמו. מחזיר { name, person } או null.
 */
function wsClarifyTarget_(task, people, askerName) {
  var ok = function (n) { var p = people[n]; return p && p.active && p.email && n !== askerName; };
  var by = wsOpenedBy_(task);
  if (by && people[by]) return ok(by) ? { name: by, person: people[by] } : null;  // הפותח הוא אדם: רק אליו
  var fw = task.forWho;
  if (!fw || fw === 'לשכה') return null;
  if (people[fw]) return ok(fw) ? { name: fw, person: people[fw] } : null;  // אדם ששמו בדיוק "יהונתן"
  var names = Object.keys(people).filter(function (n) { return n.split(' ')[0] === fw && people[n].active && people[n].email; });
  return names.length === 1 && ok(names[0]) ? { name: names[0], person: people[names[0]] } : null;
}

/** מייל בקשת ההבהרה. פונקציה טהורה. */
function wsBuildClarifyHtml(targetName, askerName, task, text, appUrl, today) {
  var c = WS_COLORS;
  var button = appUrl
    ? '<table role="presentation" cellpadding="0" cellspacing="0" style="margin:14px 0 4px"><tr><td style="background:' + c.navy + ';border-radius:12px">' +
      '<a href="' + wsEsc_(appUrl) + '" style="display:inline-block;padding:12px 24px;color:#ffffff;text-decoration:none;font-weight:bold;font-size:16px">תיקון המשימה באפליקציה</a></td></tr></table>'
    : '';
  return wsShell_('בקשת הבהרה למשימה',
    '<p style="margin:0 0 12px">שלום ' + wsEsc_(String(targetName).split(' ')[0]) + ', ' + wsEsc_(askerName) + ' קיבל/ה את המשימה הזו ולא ברור במה מדובר. ' +
    (wsOpenedBy_(task) === targetName ? 'המשימה נפתחה על ידך.' : 'המשימה רשומה עבורך.') + '</p>' +
    '<div style="background:#fff;border:1px solid ' + c.line + ';border-radius:10px;padding:12px 14px;margin:0 0 12px">' +
    '<div style="font-weight:bold">' + wsEsc_(task.id) + ' · ' + wsEsc_(task.task) + '</div>' +
    wsWhoLine_(task) +
    (task.statusDetail ? '<div style="font-size:13px;color:' + c.muted + '">עדכון אחרון: ' + wsEsc_(task.statusDetail) + '</div>' : '') +
    '<div style="margin-top:4px">' + wsDueBadge_(task.due, today) + '</div></div>' +
    (text ? '<div style="background:' + c.orangeBg + ';border-right:4px solid ' + c.orange + ';border-radius:8px;padding:10px 14px;margin:0 0 12px">' +
      '<div style="font-size:13px;color:' + c.orange + ';font-weight:bold">' + wsEsc_(askerName) + ' כתב/ה:</div><div>"' + wsEsc_(String(text).slice(0, 500)) + '"</div></div>' : '') +
    '<p style="margin:0"><b>מה עושים?</b> משיבים על המייל הזה ומסבירים במה מדובר: התשובה תגיע ישירות ל' + wsEsc_(askerName) + '. ' +
    'אפשר גם לתקן את שם המשימה, הפירוט או האחראי באפליקציה.</p>' + button, null);
}

/**
 * שולח בקשת הבהרה ומעביר את המשימה ל"בבירור". מחזיר את שם הנמען, או null אם אין למי לשלוח.
 * לא שולח פעמיים על אותה משימה מאותו שואל (CLARIFY_SENT).
 */
function wsRequestClarify_(task, askerName, askerEmail, text, today, who) {
  var target = wsClarifyTarget_(task, wsReadPeople_(), askerName);
  if (!target) return null;
  var props = PropertiesService.getScriptProperties();
  var sent = {};
  try { sent = JSON.parse(props.getProperty('CLARIFY_SENT') || '{}') || {}; } catch (e) { sent = {}; }
  var key = task.id + '|' + askerName;
  if (!sent[key]) {
    var html = wsBuildClarifyHtml(target.name, askerName, task, text, wsPersonalUrl_(target.person), today);
    var plain = 'בקשת הבהרה: ' + task.id + ' ' + task.task + '\n' + askerName + ' כתב/ה: ' + (text || '') +
      '\nמשיבים על המייל הזה (התשובה תגיע ישירות ל' + askerName + ').';
    wsSend_(target.person.email, '❓ בקשת הבהרה: ' + task.id + ' · ' + String(task.task).slice(0, 60), plain, html,
      askerEmail ? { replyTo: askerEmail } : null);
    sent[key] = Utilities.formatDate(today, WS_CFG.TZ, 'yyyy-MM-dd');
    props.setProperty('CLARIFY_SENT', JSON.stringify(sent));
    wsLog_([new Date(), task.id, task.task, 'בקשת הבהרה', '', target.name, askerName, String(text || ''), 'נשלחה בקשת הבהרה']);
  }
  var sheet = wsSheet_(WS_CFG.SHEET_TASKS);
  wsApplyTaskChanges_(sheet, wsHeaderMap_(sheet), task,
    { status: WS_STATUS.CLARIFY, note: 'לא מוכרת ל' + askerName + ', ממתין להבהרה מ' + target.name }, today, who || askerName);
  return target.name;
}

/** תג "דחוף" / "גבוה" במייל. רגיל ונמוך בלי תג, כדי שהבולט יבלוט. */
function wsPriorityBadge_(p) {
  var c = WS_COLORS;
  if (p === 'דחוף') return '<span style="background:' + c.redBg + ';color:' + c.red + ';font-size:12px;font-weight:bold;padding:1px 8px;border-radius:10px;margin-left:6px">דחוף</span>';
  if (p === 'גבוה') return '<span style="background:' + c.orangeBg + ';color:' + c.orange + ';font-size:12px;font-weight:bold;padding:1px 8px;border-radius:10px;margin-left:6px">גבוה</span>';
  return '';
}

function wsDueBadge_(due, today) {
  var c = WS_COLORS;
  if (!due) return '<span style="color:' + c.muted + ';font-size:13px">בלי תאריך יעד</span>';
  var days = Math.round((due - today) / 86400000);
  var label = wsFmt_(due);
  if (days < 0) return '<span style="background:' + c.redBg + ';color:' + c.red + ';font-size:13px;font-weight:bold;padding:2px 8px;border-radius:10px">באיחור · ' + label + '</span>';
  if (days <= 7) return '<span style="background:' + c.orangeBg + ';color:' + c.orange + ';font-size:13px;font-weight:bold;padding:2px 8px;border-radius:10px">השבוע · ' + label + '</span>';
  return '<span style="color:' + c.muted + ';font-size:13px">יעד ' + label + '</span>';
}

/** המייל השבועי. פונקציה טהורה (רק מחרוזות), כך שאפשר לבדוק אותה מקומית. */
function wsBuildDigestHtml(ownerName, tasks, today, tag, isReminder, appUrl, title, forTasks) {
  var c = WS_COLORS;
  forTasks = forTasks || [];
  var first = String(ownerName).split(' ')[0];
  var rows = tasks.map(function (t, i) {
    var meta = [t.projectName ? 'פרויקט: ' + wsEsc_(t.projectName) : '', t.status ? 'סטטוס: ' + wsEsc_(t.status) : ''].filter(String).join(' · ');
    return '<tr><td style="padding:12px 0;border-bottom:1px solid ' + c.line + ';vertical-align:top;width:36px">' +
      '<div style="width:28px;height:28px;line-height:28px;border-radius:14px;background:' + c.accent + ';color:#fff;text-align:center;font-weight:bold;font-size:14px">' + (i + 1) + '</div></td>' +
      '<td style="padding:12px 8px 12px 0;border-bottom:1px solid ' + c.line + '">' +
      '<div style="font-weight:bold">' + wsPriorityBadge_(t.priority) + wsEsc_(t.task) + '</div>' +
      wsWhoLine_(t) +
      (meta ? '<div style="font-size:13px;color:' + c.muted + '">' + meta + '</div>' : '') +
      (t.statusDetail ? '<div style="font-size:13px;color:' + c.muted + '">עדכון אחרון: ' + wsEsc_(t.statusDetail) + '</div>' : '') +
      '<div style="margin-top:4px">' + wsDueBadge_(t.due, today) + '</div></td></tr>';
  }).join('');
  // כפתור לאפליקציה: מופיע רק כשהאפליקציה פרוסה ולאדם יש מפתח אישי
  var button = appUrl
    ? '<table role="presentation" cellpadding="0" cellspacing="0" style="margin:4px 0 16px"><tr><td style="background:' + c.navy + ';border-radius:12px">' +
      '<a href="' + wsEsc_(appUrl) + '" style="display:inline-block;padding:14px 28px;color:#ffffff;text-decoration:none;font-weight:bold;font-size:17px">עדכון המשימות שלי</a></td></tr></table>' +
      '<div style="font-size:14px;color:' + c.muted + ';margin:-8px 0 16px">לוחצים, מסמנים מה בוצע, וזהו. אפשר גם לענות על המייל.</div>'
    : '';
  var howTo = '<div style="background:' + c.bg + ';border-radius:10px;padding:14px 16px;margin-top:18px">' +
    '<div style="font-weight:bold;margin-bottom:6px">' + (appUrl ? 'מעדיפים לענות במייל? גם זה עובד' : 'איך מעדכנים? פשוט עונים על המייל הזה') + '</div>' +
    '<div>מספר המשימה ומה קורה איתה, במילים שלך. למשל:</div>' +
    '<div style="background:#fff;border:1px dashed ' + c.line + ';border-radius:8px;padding:8px 12px;margin:8px 0;direction:rtl;font-weight:bold;color:#1f3a5f">1 בוצע<br>2 מחכה לאישור מהגזברות<br>3 יעד חדש 20.12<br>4 דיברתי עם הקבלן, מתחיל ביום ראשון</div>' +
    '<div style="font-size:13px;color:' + c.muted + '">מילים שמשנות סטטוס: בוצע · בטיפול · מחכה / תקוע · בבירור · בוטל · יעד חדש. כל מלל אחר נשמר כעדכון "מה קורה?" במשימה.</div></div>';
  var intro = isReminder
    ? '<p style="margin:0 0 12px">שלום ' + wsEsc_(first) + ', עוד לא קיבלנו עדכון על המשימות האלה. דקה אחת של תשובה חוסכת לכולם שיחות טלפון 🙂</p>'
    : tasks.length
      ? '<p style="margin:0 0 12px">שלום ' + wsEsc_(first) + ', אלה המשימות הפתוחות שלך' + (title ? '' : ' השבוע') + ' (' + tasks.length + '):</p>'
      : '<p style="margin:0 0 12px">שלום ' + wsEsc_(first) + ', זה מצב המשימות שמבוצעות עבורך (' + forTasks.length + '):</p>';
  var mine = tasks.length ? '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" dir="rtl">' + rows + '</table>' + howTo : '';
  var btn = tasks.length ? button : (appUrl
    ? '<table role="presentation" cellpadding="0" cellspacing="0" style="margin:4px 0 16px"><tr><td style="background:' + c.navy + ';border-radius:12px">' +
      '<a href="' + wsEsc_(appUrl) + '" style="display:inline-block;padding:14px 28px;color:#ffffff;text-decoration:none;font-weight:bold;font-size:17px">פתיחת האפליקציה</a></td></tr></table>'
    : '');
  return wsShell_(isReminder ? 'תזכורת: עדכון משימות' : (title || 'עדכון משימות שבועי'), intro + btn + mine + wsBuildForYouHtml_(forTasks, today, !!tasks.length),
    'נשלח אוטומטית מלשכת ראש המועצה · ' + tag);
}

/** "בטיפול עבורך": משימות שמישהו אחר מבצע עבור האדם. לקריאה בלבד (לא ממוספר, לא נקלט בתשובה). */
function wsBuildForYouHtml_(forTasks, today, withHeading) {
  if (!forTasks || !forTasks.length) return '';
  var c = WS_COLORS;
  var stColor = function (s) { return s === 'מעוכב' ? c.red : s === 'בביצוע' ? c.green : c.muted; };
  var rows = forTasks.map(function (t) {
    return '<tr><td style="padding:10px 0;border-bottom:1px solid ' + c.line + '">' +
      '<div style="font-weight:bold">' + wsPriorityBadge_(t.priority) + wsEsc_(t.task) + '</div>' +
      wsWhoLine_(t) +
      '<div style="font-size:13px;color:' + c.muted + '"><span style="color:' + stColor(t.status) + ';font-weight:bold">' + wsEsc_(t.status || 'טרם החל') + '</span>' +
      (t.projectName ? ' · ' + wsEsc_(t.projectName) : '') + '</div>' +
      (t.statusDetail ? '<div style="font-size:13px;color:' + c.muted + '">מה קורה: ' + wsEsc_(t.statusDetail) + '</div>' : '') +
      '<div style="margin-top:4px">' + wsDueBadge_(t.due, today) + '</div></td></tr>';
  }).join('');
  return (withHeading ? '<div style="font-weight:bold;font-size:17px;margin:26px 0 4px;color:' + c.navy + '">👀 בטיפול עבורך (' + forTasks.length + ')</div>' : '') +
    '<div style="font-size:13px;color:' + c.muted + ';margin-bottom:6px">משימות שביקשת ומישהו אחר מטפל בהן. לעדכון מספיק לפנות לאחראי או ללשכה.</div>' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" dir="rtl">' + rows + '</table>';
}

function wsBuildDigestPlain_(ownerName, tasks, today) {
  return 'שלום ' + ownerName + ',\nהמשימות הפתוחות שלך:\n\n' + tasks.map(function (t, i) {
    return (i + 1) + '. ' + (t.priority === 'דחוף' || t.priority === 'גבוה' ? '[' + t.priority + '] ' : '') + t.task + (t.due ? ' (יעד ' + wsFmt_(t.due) + ')' : '') + '\n   ' + wsWhoPlain_(t);
  }).join('\n') + '\n\nכדי לעדכן, עונים על המייל: מספר המשימה ומה קורה איתה. למשל: "1 בוצע. 2 מחכה לגזברות. 3 יעד חדש 20.12. 4 דיברתי עם הקבלן, מתחיל ביום ראשון"';
}

/** דוח ההסלמה. פונקציה טהורה. */
function wsBuildEscalationHtml(today, openCount, overdue, delayed, noReply) {
  var c = WS_COLORS;
  var kpi = function (n, label, color) {
    return '<td style="width:25%;text-align:center;padding:10px 4px;background:' + c.bg + ';border-radius:10px">' +
      '<div style="font-size:26px;font-weight:bold;color:' + color + '">' + n + '</div><div style="font-size:12px;color:' + c.muted + '">' + label + '</div></td>';
  };
  var table = function (title, list) {
    if (!list.length) return '';
    return '<div style="font-weight:bold;margin:18px 0 6px">' + title + '</div>' +
      '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" dir="rtl" style="font-size:14px;border-collapse:collapse">' +
      '<tr style="color:' + c.muted + ';font-size:12px"><td style="padding:4px 0">משימה</td><td>אחראי</td><td>יעד</td></tr>' +
      list.map(function (t) {
        return '<tr><td style="padding:8px 0;border-top:1px solid ' + c.line + '">' + wsEsc_(t.task) +
          (t.statusDetail ? '<div style="font-size:12px;color:' + c.muted + '">' + wsEsc_(t.statusDetail) + '</div>' : '') + '</td>' +
          '<td style="border-top:1px solid ' + c.line + ';white-space:nowrap;padding-inline-start:8px">' + wsEsc_(t.owner || '-') + '</td>' +
          '<td style="border-top:1px solid ' + c.line + ';white-space:nowrap;padding-inline-start:8px">' + (t.due ? wsFmt_(t.due) : '-') + '</td></tr>';
      }).join('') + '</table>';
  };
  var noReplyHtml = noReply.length ? '<div style="font-weight:bold;margin:18px 0 6px">לא עדכנו השבוע</div><div>' +
    noReply.map(function (p) { return wsEsc_(p.name) + ' (' + p.count + ' פתוחות)'; }).join(' · ') + '</div>' : '';
  return wsShell_('תמונת מצב משימות',
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="6" dir="rtl"><tr>' +
    kpi(openCount, 'פתוחות', c.navy) + kpi(overdue.length, 'באיחור', c.red) + kpi(delayed.length, 'מעוכבות', c.orange) + kpi(noReply.length, 'לא עדכנו', c.muted) +
    '</tr></table>' +
    table('באיחור', overdue) + table('מעוכבות (עוד לא באיחור)', delayed) + noReplyHtml +
    (!overdue.length && !delayed.length && !noReply.length ? '<p style="color:' + c.green + ';font-weight:bold;margin-top:16px">אין חריגות השבוע 👏</p>' : ''),
    'נכון ל-' + wsFmt_(today) + ' · נשלח אוטומטית מלשכת ראש המועצה');
}

/* ============================== גיליון ונתונים ============================== */

function wsEnsureSheets_() {
  var ss = SpreadsheetApp.getActive();
  var make = function (name, headers, hidden) {
    var sh = ss.getSheetByName(name);
    if (sh) return sh;
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#e8eef6');
    sh.setFrozenRows(1);
    sh.setRightToLeft(true);
    if (hidden) sh.hideSheet();
    return sh;
  };
  var people = ss.getSheetByName(WS_CFG.SHEET_PEOPLE);
  if (!people) {
    people = make(WS_CFG.SHEET_PEOPLE, WS_CFG.PEOPLE_HEADERS);
    // ממלאים מראש את כל השמות שמופיעים בעמודת "אחראי", כך שנשאר רק להוסיף מיילים
    var names = {};
    wsReadTasks_().forEach(function (t) { wsSplitOwners_(t.owner).forEach(function (n) { names[n] = true; }); });
    var rows = Object.keys(names).sort().map(function (n) { return [n, '', '', 'לא', 'כן', '']; });
    if (rows.length) people.getRange(2, 1, rows.length, 6).setValues(rows);
    var yesNo = SpreadsheetApp.newDataValidation().requireValueInList(['כן', 'לא'], true).build();
    people.getRange('D2:E200').setDataValidation(yesNo);
  }
  wsEnsureKeyColumn_(people);
  make(WS_CFG.SHEET_LOG, WS_CFG.LOG_HEADERS);
  make(WS_CFG.SHEET_SENT, WS_CFG.SENT_HEADERS, true);
}

function wsSheet_(name) {
  var sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('לא נמצאה לשונית "' + name + '"');
  return sh;
}

/** מפה משם כותרת למספר עמודה (1-based). העמודות מאותרות לפי שם, לא לפי מיקום. */
function wsHeaderMap_(sheet) {
  var head = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var map = {};
  head.forEach(function (h, i) { if (h !== '' && !map[String(h).trim()]) map[String(h).trim()] = i + 1; });
  return map;
}

function wsRows_(sheet) {
  var last = sheet.getLastRow();
  if (last < 2) return [];
  var head = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  return sheet.getRange(2, 1, last - 1, head.length).getValues().map(function (r, i) {
    var o = { _row: i + 2 };
    head.forEach(function (h, j) { o[h] = r[j]; });
    return o;
  });
}

function wsWriteRow_(sheet, obj) {
  var head = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  sheet.getRange(obj._row, 1, 1, head.length).setValues([head.map(function (h) { return obj[h] === undefined ? '' : obj[h]; })]);
}

function wsReadTasks_() {
  var sheet = wsSheet_(WS_CFG.SHEET_TASKS);
  var col = WS_CFG.COL;
  var head = wsHeaderMap_(sheet);
  [col.id, col.task, col.owner, col.status].forEach(function (h) {
    if (!head[h]) throw new Error('חסרה עמודה "' + h + '" בלשונית "' + WS_CFG.SHEET_TASKS + '"');
  });
  var last = sheet.getLastRow();
  if (last < 2) return [];
  var values = sheet.getRange(2, 1, last - 1, sheet.getLastColumn()).getValues();
  var get = function (r, h) { return head[h] ? r[head[h] - 1] : ''; };
  return values.map(function (r, i) {
    return {
      row: i + 2,
      id: String(get(r, col.id)).trim(),
      task: String(get(r, col.task)).trim(),
      projectName: String(get(r, col.projectName) || '').trim(),
      owner: String(get(r, col.owner) || '').trim(),
      status: String(get(r, col.status) || '').trim(),
      doneRaw: String(get(r, col.done) || '').trim(),
      statusDetail: String(get(r, col.statusDetail) || '').trim(),
      due: wsToDate_(get(r, col.due)),
      updated: wsToDate_(get(r, col.updated)),
      priority: wsNormPriority_(get(r, col.priority)),
      category: WS_CATEGORIES.indexOf(String(get(r, col.category) || '').trim()) !== -1 ? String(get(r, col.category)).trim() : '',
      forWho: WS_FOR.indexOf(String(get(r, col.forWho) || '').trim()) !== -1 ? String(get(r, col.forWho)).trim() : 'לשכה',
      opened: wsToDate_(get(r, col.opened)),
      projectId: String(get(r, col.projectId) || '').trim(),
      fileCount: wsCount_(get(r, 'קבצים-מונה')),
      source: String(get(r, 'מקור') || '').trim(),
      remind: wsToDate_(get(r, col.remind)),
      remindNote: String(get(r, col.remindNote) || '').trim(),
      remindBy: String(get(r, col.remindBy) || '').trim(),
      remindTo: WS_REMIND_TO.indexOf(String(get(r, col.remindTo) || '').trim()) !== -1 ? String(get(r, col.remindTo)).trim() : 'קובע'
    };
  }).filter(function (t) { return t.id && t.task; });
}

function wsTasksById_() {
  var m = {};
  wsReadTasks_().forEach(function (t) { m[t.id] = t; });
  return m;
}

function wsReadPeople_() {
  var out = {};
  wsRows_(wsSheet_(WS_CFG.SHEET_PEOPLE)).forEach(function (r) {
    var name = String(r['שם'] || '').trim();
    if (!name) return;
    out[name] = {
      email: String(r['מייל'] || '').trim(),
      dept: r['מחלקה'],
      escalation: String(r['מקבל דוח הסלמה']).trim() === 'כן',
      active: String(r['פעיל']).trim() !== 'לא',
      key: String(r[WS_CFG.KEY_HEADER] || '').trim(),
      role: String(r['תפקיד'] || '').trim(),
      create: String(r['פתיחה'] || '').trim(),
      row: r._row
    };
  });
  return out;
}

function wsIsOpen_(t) {
  return t.task && WS_CLOSED.indexOf(t.status) === -1 && t.doneRaw !== 'כן';
}

/** "פיני, ידידה" / "פיני / ידידה" -> שני אחראים. */
function wsSplitOwners_(owner) {
  return String(owner || '').split(/\s*[,/]\s*/).map(function (s) { return s.trim(); }).filter(String);
}

function wsGroupByOwner_(tasks) {
  var g = {};
  tasks.forEach(function (t) {
    wsSplitOwners_(t.owner).forEach(function (o) { (g[o] = g[o] || []).push(t); });
  });
  return g;
}

/** משימות פתוחות שמבוצעות "עבור" האדם (לפי השם הפרטי: יהונתן / שגיא / עידו), כשהוא עצמו לא האחראי. */
function wsTasksForPerson_(tasks, name) {
  var first = String(name).trim().split(/\s+/)[0];
  if (first === 'לשכה' || WS_FOR.indexOf(first) === -1) return [];
  return tasks.filter(function (t) {
    return t.forWho === first && wsSplitOwners_(t.owner).indexOf(name) === -1;
  }).sort(wsByPriorityDue_);
}

function wsByDue_(a, b) {
  if (!a.due && !b.due) return 0;
  if (!a.due) return 1;
  if (!b.due) return -1;
  return a.due - b.due;
}

/** ריק או ערך לא מוכר = "רגיל". */
function wsNormPriority_(v) {
  v = String(v || '').trim();
  return WS_PRIORITIES.indexOf(v) !== -1 ? v : 'רגיל';
}

/** מיון ראשי לפי עדיפות (דחוף ראשון), ובתוך כל רמה לפי תאריך יעד. */
function wsByPriorityDue_(a, b) {
  var d = WS_PRIORITIES.indexOf(wsNormPriority_(a.priority)) - WS_PRIORITIES.indexOf(wsNormPriority_(b.priority));
  return d || wsByDue_(a, b);
}

/* ============================== עזרים ============================== */

/**
 * הגנה על נקודות הכניסה: אפליקציית הווב פרוסה "Anyone", ולכן כל פונקציה ציבורית בפרויקט
 * אפשר להפעיל מבחוץ דרך google.script.run. מותר רק: טריגר אמיתי של הפרויקט (מזוהה לפי triggerUid),
 * או משתמש מחובר שהוא מי שמריץ את הסקריפט (העורך עצמו / תפריט בגיליון).
 */
function wsGuard_(e) {
  if (e && e.triggerUid) {
    var uid = String(e.triggerUid);
    if (ScriptApp.getProjectTriggers().some(function (t) { return t.getUniqueId() === uid; })) return;
  }
  var active = String(Session.getActiveUser().getEmail() || '').toLowerCase();
  if (active && active === String(Session.getEffectiveUser().getEmail() || '').toLowerCase()) return;
  throw new Error('אין הרשאה להפעיל את הפעולה הזו.');
}

/** מוסיף עמודת "מפתח" מוסתרת ללשונית "אנשים" אם חסרה (לגיליונות שנוצרו לפני האפליקציה). */
function wsEnsureKeyColumn_(people) {
  var head = wsHeaderMap_(people);
  var col = head[WS_CFG.KEY_HEADER];
  if (!col) {
    col = people.getLastColumn() + 1;
    people.getRange(1, col).setValue(WS_CFG.KEY_HEADER).setFontWeight('bold').setBackground('#e8eef6');
  }
  try { people.hideColumns(col); } catch (err) { /* בגיליון מדומה בבדיקות */ }
  return col;
}

/** כתובת האפליקציה הפרוסה, או null אם עוד לא נפרסה. */
function wsAppUrl_() {
  // עדיפות לכתובת שהוגדרה ידנית (Script Property ‏APP_URL, הכתובת שמסתיימת ב-/exec מ"ניהול פריסות").
  // ScriptApp.getService().getUrl() מחזיר לפעמים את כתובת הבדיקה (/dev), שנפתחת רק לעורכי הסקריפט
  // המחוברים ל-Google. מנהל מחלקה שלוחץ עליה מקבל שגיאה, ולכן אף פעם לא שולחים כתובת /dev.
  // לא מנחשים כתובת: ScriptApp.getService().getUrl() החזיר בפועל כתובת של פריסה אחרת (ספרייה/בדיקה)
  // שנפתחת ב"לא ניתן לפתוח את הקובץ". רק כתובת שהוגדרה ידנית. בלי כתובת: מייל בלי כפתור + התראה בסיכום.
  // מקבלים גם "APP-URL" (מקף), טעות הקלדה טבעית.
  var props = PropertiesService.getScriptProperties();
  var manual = String(props.getProperty('APP_URL') || props.getProperty('APP-URL') || '').trim();
  return /^https:\/\/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]+\/exec$/.test(manual) ? manual : null;
}

/** קישור אישי לאפליקציה, או null (אין פריסה / אין מפתח) - ואז המייל נשלח בלי כפתור. */
function wsPersonalUrl_(person) {
  if (!person || !person.key) return null;
  var base = wsAppUrl_();
  return base ? base + '?k=' + encodeURIComponent(person.key) : null;
}

function wsLog_(row) { wsSheet_(WS_CFG.SHEET_LOG).appendRow(row); }

function wsIsTestMode_() {
  return PropertiesService.getScriptProperties().getProperty('TEST_MODE') !== 'false';
}

function wsApiKey_() {
  return PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
}

function wsAdminEmail_() {
  return PropertiesService.getScriptProperties().getProperty('ADMIN_EMAIL') || Session.getEffectiveUser().getEmail();
}

/** שליחה. במצב בדיקה הכול הולך ל-TEST_EMAIL, והנמען המקורי מופיע בנושא. */
function wsSend_(to, subject, plain, html, opts) {
  if (wsIsTestMode_()) {
    var testTo = PropertiesService.getScriptProperties().getProperty('TEST_EMAIL');
    // חייבת להיות כתובת אחרת מחשבון הלשכה: תשובות שמגיעות מהחשבון עצמו נחשבות "ההודעות שלנו" ולא מעובדות
    if (!testTo || testTo.toLowerCase() === Session.getEffectiveUser().getEmail().toLowerCase()) {
      throw new Error('מצב בדיקה: צריך להגדיר TEST_EMAIL (ב-Script Properties) לכתובת אחרת מחשבון הלשכה, למשל המייל של עינב במועצה.');
    }
    subject = '[בדיקה → ' + to + '] ' + subject;
    to = testTo;
  }
  var o = { htmlBody: html, name: WS_CFG.SENDER_NAME, inlineImages: wsLogoInline_() };
  if (opts && opts.replyTo) o.replyTo = opts.replyTo;
  GmailApp.sendEmail(to, subject, plain, o);
}

function wsNotifyAdmin_(title, innerHtml) {
  GmailApp.sendEmail(wsAdminEmail_(), 'עדכוני סטטוס: ' + title, title,
    { htmlBody: wsShell_(wsEsc_(title), innerHtml, null), name: WS_CFG.SENDER_NAME, inlineImages: wsLogoInline_() });
}

function wsToast_(msg) {
  try { SpreadsheetApp.getActive().toast(msg, 'עדכוני סטטוס', 8); } catch (e) { Logger.log(msg); }
}

function wsToday_() {
  var s = Utilities.formatDate(new Date(), WS_CFG.TZ, 'yyyy-MM-dd').split('-');
  return new Date(+s[0], +s[1] - 1, +s[2]);
}

/** מפתח השבוע = תאריך יום ראשון של השבוע הנוכחי, yyyyMMdd. */
function wsWeekKey_(today) {
  var sunday = new Date(today.getFullYear(), today.getMonth(), today.getDate() - today.getDay());
  return Utilities.formatDate(sunday, WS_CFG.TZ, 'yyyyMMdd');
}

function wsToDate_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v)) return new Date(v.getFullYear(), v.getMonth(), v.getDate());
  var s = String(v || '').trim();
  var m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(s) || null;
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  m = /^(\d{1,2})[./](\d{1,2})[./](\d{2,4})$/.exec(s);
  if (m) return new Date(m[3].length === 2 ? 2000 + +m[3] : +m[3], +m[2] - 1, +m[1]);
  return null;
}

function wsFmt_(d) {
  return ('0' + d.getDate()).slice(-2) + '.' + ('0' + (d.getMonth() + 1)).slice(-2) + '.' + d.getFullYear();
}

function wsEsc_(s) {
  return String(s === null || s === undefined ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** החזרת דואר או הודעה אוטומטית (לא תשובה של אדם). */
function wsIsAutoMessage_(from, subject) {
  if (/(^|[^a-z])(mailer-daemon|postmaster|no-?reply|do-?not-?reply|bounces?)([^a-z]|$)/i.test(String(from || ''))) return true;
  return /(Delivery Status Notification|Undeliver(ed|able)|Mail Delivery (Subsystem|Failed)|Returned mail|Automatic reply|Auto-?Reply|Out of Office|הודעה לא נמסרה|לא נמסר|מענה אוטומטי|תשובה אוטומטית)/i.test(String(subject || ''));
}

function wsExtractEmail_(from) {
  var m = /<([^>]+)>/.exec(from);
  return (m ? m[1] : from).trim().toLowerCase();
}

function wsShortHash_(s) {
  var h = 0;
  s = String(s).toLowerCase();
  for (var i = 0; i < s.length; i++) h = (h * 31 + s.charCodeAt(i)) >>> 0;
  return ('0000000' + h.toString(16)).slice(-8);
}

/** מונה קבצים מהגיליון. תא שעוצב בטעות כתאריך מגיע כ-Date (1 = 31.12.1899): ממירים חזרה למספר הימים. */
function wsCount_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return Math.max(0, Math.round((v.getTime() - Date.UTC(1899, 11, 30)) / 864e5));
  var n = Number(v);
  return n > 0 && n < 100000 ? Math.round(n) : 0;
}


/* ======================= reply_parser.gs ======================= */

/**
 * פענוח תשובות למייל העדכון השבועי: לוגיקה טהורה, בלי שום שירות של Google.
 * (כך אפשר לבדוק אותה מקומית ב-node: apps-script/tests/reply_parser.test.js)
 *
 * הקלט: גוף התשובה (טקסט), מספר המשימות שנשלחו, והתאריך של היום.
 * הפלט: { updates: [...], unclear: [...] }
 *   update  = { index, status, dueDate, note }   (status / dueDate יכולים להיות null)
 *   unclear = { index, text, reason }            (index יכול להיות null)
 */

var WS_STATUS = {
  NOT_STARTED: 'טרם החל',
  CLARIFY: 'בבירור',
  IN_PROGRESS: 'בביצוע',
  DELAYED: 'מעוכב',
  DONE: 'הושלם',
  CANCELLED: 'בוטל'
};

// מילות מפתח לכל סטטוס. הסדר חשוב רק להצגה; ההכרעה נעשית ב-wsClassifySegment_.
var WS_KEYWORDS = {
  DONE: ['בוצע', 'בוצעה', 'הושלם', 'הושלמה', 'סיימתי', 'סיימנו', 'הסתיים', 'הסתיימה', 'טופל', 'טופלה', 'נסגר', 'נסגרה', 'גמרתי', '✅', '✔'],
  CANCELLED: ['בוטל', 'בוטלה', 'לבטל', 'ירד מהפרק', 'ירדה מהפרק', 'לא רלוונטי', 'לא רלוונטית'],
  DELAYED: ['תקוע', 'תקועה', 'מעוכב', 'מעוכבת', 'מחכה', 'מחכים', 'ממתין', 'ממתינה', 'ממתינים', 'עיכוב', 'נתקע', 'נתקעה'],
  IN_PROGRESS: ['בטיפול', 'בביצוע', 'בעבודה', 'בתהליך', 'מתקדם', 'מתקדמת', 'עובד על', 'עובדת על', 'עובדים על', 'בוצע חלקית', 'חלקית'],
  CLARIFY: ['בבירור', 'בודק', 'בודקת', 'בודקים', 'לברר', 'מברר', 'מבררת']
};

var WS_NEGATIONS = ['לא', 'עוד לא', 'טרם', 'עדיין לא'];

/** "אין חדש", "לא טופל עדיין" וכדומה: עדכון בלי התקדמות. נשמר כהערה, לא משנה סטטוס, ולא מעביר "טרם החל" ל"בביצוע". */
var WS_NO_PROGRESS_RE = /^(?:עדיין\s+)?(?:אין\s+(?:חדש|חדשות|שינוי|התקדמות|עדכון)|לא\s+(?:טופל|טופלה|התחלתי|התחלנו|התחיל|התחילה|נעשה|זז)(?:\s+עדיין|\s+עוד)?|טרם\s+(?:טופל|טופלה|התחיל|התחילה|התחלתי|נעשה)|עדיין\s+לא\s+(?:טופל|טופלה|התחיל|התחילה|התחלתי|נעשה)|עוד\s+לא\s+(?:טופל|טופלה|התחיל|התחילה|התחלתי|נעשה)|כנ"ל|ללא\s+שינוי)$/;

function wsIsNoProgress_(note) {
  var t = String(note || '').replace(/[\s.,;:!?\-–—()]+$/g, '').replace(/^[\s.,;:!?\-–—()]+/, '').replace(/\s+/g, ' ').trim();
  return !!t && WS_NO_PROGRESS_RE.test(t);
}

/** חיתוך הציטוט של המייל המקורי, החתימה והשורות המצוטטות. */
function wsStripQuoted_(text) {
  if (!text) return '';
  // תמונות מוטמעות (חתימת Outlook / Gmail) מופיעות בטקסט כ-[cid:image001.png@...] או [image: ...]
  text = String(text).replace(/\[(?:cid:|image:)[^\]]*\]/gi, '');
  var lines = String(text).replace(/\r\n?/g, '\n').split('\n');
  var out = [];
  var cutters = [
    /^\s*[‎‏‪-‮]*\s*בתאריך\s.+(כתב|כתבה|מאת).*:?\s*[‎‏‪-‮]*\s*$/,
    /^\s*On\s.+wrote:\s*$/i,
    /^\s*-{2,}\s*(Original Message|הודעה מקורית|Forwarded message|הודעה שהועברה)/i,
    /^\s*(From|מאת)\s*:\s*\S+/,
    /^\s*_{5,}\s*$/,
    /^\s*(נשלח מה?-?\s*(iPhone|אייפון|Android|אנדרואיד|הנייד|Outlook)|Sent from my)/i,
    /^\s*עדכון משימות שבועי\s*\|/,  // הכותרת של המייל שלנו, אם הצוטט בלי סימן >
    /^\s*LSK-\d{8}-[0-9a-f]+/        // התג שלנו
  ];
  for (var i = 0; i < lines.length; i++) {
    var line = lines[i];
    var cut = false;
    for (var c = 0; c < cutters.length; c++) {
      if (cutters[c].test(line)) { cut = true; break; }
    }
    if (cut) break;
    if (/^\s*>/.test(line)) continue;  // שורה מצוטטת
    out.push(line);
  }
  return out.join('\n').trim();
}

/** המרת "15.12" / "15/12/26" / "15.12.2026" לתאריך ISO. שנה חסרה: השנה הקרובה שבה התאריך לא עבר מזמן. */
function wsParseDate_(str, today) {
  var m = /(\d{1,2})[./](\d{1,2})(?:[./](\d{2,4}))?/.exec(str);
  if (!m) return null;
  var d = parseInt(m[1], 10), mo = parseInt(m[2], 10);
  if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
  var y;
  if (m[3]) {
    y = parseInt(m[3], 10);
    if (y < 100) y += 2000;
  } else {
    y = today.getFullYear();
    var candidate = new Date(y, mo - 1, d);
    // תאריך שעבר לפני יותר מ-60 יום כנראה מתכוון לשנה הבאה (למשל "יעד חדש 10.1" בדצמבר)
    if (candidate.getTime() < today.getTime() - 60 * 24 * 3600 * 1000) y += 1;
  }
  var dt = new Date(y, mo - 1, d);
  if (dt.getMonth() !== mo - 1) return null;  // למשל 31.2
  return y + '-' + (mo < 10 ? '0' : '') + mo + '-' + (d < 10 ? '0' : '') + d;
}

function wsHasWord_(text, word) {
  // התאמה של מילה שלמה בעברית: לפני/אחרי - לא אות עברית/לטינית.
  var esc = word.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  var re = new RegExp('(^|[^\\u0590-\\u05FFA-Za-z])' + esc + '($|[^\\u0590-\\u05FFA-Za-z])');
  return re.test(text);
}

function wsFindKeyword_(text, list) {
  for (var i = 0; i < list.length; i++) {
    if (wsHasWord_(text, list[i])) return list[i];
  }
  return null;
}

function wsIsNegated_(text, word) {
  for (var i = 0; i < WS_NEGATIONS.length; i++) {
    if (wsHasWord_(text, WS_NEGATIONS[i] + ' ' + word)) return true;
  }
  return false;
}

/** סיווג קטע אחד (של משימה אחת). מחזיר {status, dueDate, note, reason}. reason != null = לא ברור. */
function wsClassifySegment_(seg, today) {
  var text = seg.replace(/\s+/g, ' ').trim();
  var result = { status: null, dueDate: null, note: text, reason: null };
  if (!text) { result.reason = 'אין טקסט אחרי המספר'; return result; }
  if (wsIsNoProgress_(text)) { result.noProgress = true; return result; }  // הערה בלבד, בלי סטטוס

  // יעד חדש
  var dueMatch = /(יעד(?:\s+חדש)?|דד-?ליין|נדח(?:ה|תה)?\s+ל-?|דוחה\s+ל-?)\s*:?\s*(?:ה-?|ל-?)?\s*(\d{1,2}[./]\d{1,2}(?:[./]\d{2,4})?)/.exec(text);
  if (dueMatch) {
    result.dueDate = wsParseDate_(dueMatch[2], today);
    if (!result.dueDate) { result.reason = 'תאריך יעד לא תקין: ' + dueMatch[2]; return result; }
  }

  var found = {};
  var keys = ['DONE', 'CANCELLED', 'DELAYED', 'IN_PROGRESS', 'CLARIFY'];
  for (var k = 0; k < keys.length; k++) {
    var w = wsFindKeyword_(text, WS_KEYWORDS[keys[k]]);
    if (w && !wsIsNegated_(text, w)) found[keys[k]] = w;
  }
  // "בוצע חלקית" = בביצוע, לא הושלם
  if (found.IN_PROGRESS && /חלקית/.test(found.IN_PROGRESS)) delete found.DONE;

  // שלילה של "בוצע" ("לא בוצע", "טרם בוצע") בלי סטטוס אחר = לא ברור
  var negatedDone = false;
  for (var d = 0; d < WS_KEYWORDS.DONE.length; d++) {
    if (wsHasWord_(text, WS_KEYWORDS.DONE[d]) && wsIsNegated_(text, WS_KEYWORDS.DONE[d])) negatedDone = true;
  }

  if (found.DONE && found.CANCELLED) { result.reason = 'גם "בוצע" וגם "בוטל"'; return result; }
  if ((found.DONE || found.CANCELLED) && (found.DELAYED || found.IN_PROGRESS)) {
    result.reason = 'סטטוסים סותרים (' + (found.DONE || found.CANCELLED) + ' / ' + (found.DELAYED || found.IN_PROGRESS) + ')';
    return result;
  }
  if (found.DONE) result.status = WS_STATUS.DONE;
  else if (found.CANCELLED) result.status = WS_STATUS.CANCELLED;
  else if (found.DELAYED) result.status = WS_STATUS.DELAYED;       // "בטיפול, מחכה לגזבר" = מעוכב
  else if (found.IN_PROGRESS) result.status = WS_STATUS.IN_PROGRESS;
  else if (found.CLARIFY) result.status = WS_STATUS.CLARIFY;

  // תשובה שהיא רק מילת הסטטוס ("בוצע", "יעד 15.12") לא נכתבת כהערה, כדי לא לדרוס פירוט קיים
  var rest = text;
  Object.keys(found).forEach(function (key) { rest = rest.split(found[key]).join(' '); });
  if (dueMatch) rest = rest.split(dueMatch[0]).join(' ');
  if (!rest.replace(/[\s.,;:!?\-–—✅✔()]+/g, '')) result.note = '';

  if (!result.status && !result.dueDate) {
    // בלי מילת סטטוס: מלל חופשי נכנס כעדכון "מה קורה?" (כמו באפליקציה), חוץ ממקרים שאי אפשר לפרש בבטחה
    if (negatedDone) result.reason = 'כתוב שלא בוצע, בלי סטטוס ברור';
    else if (/^(אחראי|אחראית|האחראי|האחראית|להעביר ל|תעבירו ל|מעביר ל|מעבירה ל)/.test(text)) result.reason = 'החלפת אחראי נעשית רק באפליקציה';
    else if (/^(לא מכיר|לא מכירה|לא מכירים|לא יודע|לא יודעת|לא יודעים|לא שלי|לא אצלי|לא קשור אלי)/.test(text)) { result.reason = 'כתוב שהמשימה לא מוכרת: צריך לברר מי פתח אותה ומי האחראי'; result.unknown = true; }
    else if (text.replace(/[\s.,;:!?\-–—()]+/g, '').length < 3) result.reason = 'לא זוהה סטטוס';
  }
  if (result.note.length > 1000) result.note = result.note.slice(0, 1000) + '…';
  return result;
}

/**
 * הפונקציה הראשית.
 * @param {string} body  גוף התשובה (plain text)
 * @param {number} taskCount  כמה משימות היו ברשימה הממוספרת
 * @param {Date} today
 */
function wsParseReply(body, taskCount, today) {
  today = today || new Date();
  var res = { updates: [], unclear: [] };
  var text = wsStripQuoted_(body);
  if (!text) { res.unclear.push({ index: null, text: '', reason: 'תשובה ריקה' }); return res; }

  // הגנה על תאריכים (15.12) כדי שהספרות שבהם לא ייחשבו מספר משימה
  var dates = [];
  var safe = text.replace(/\d{1,2}[./]\d{1,2}(?:[./]\d{2,4})?/g, function (m) {
    dates.push(m); return '\u0001' + (dates.length - 1) + '\u0002';
  });
  var restore = function (s) {
    return s.replace(/\u0001(\d+)\u0002/g, function (_, i) { return dates[parseInt(i, 10)]; });
  };

  // תחילת קטע: מספר בתחילת שורה או אחרי נקודה/נקודה-פסיק, אופציונלית "משימה"/"#", ואחריו מפריד ומילה.
  var re = /(^|\n|[.;!]\s+|\s{2,})\s*(?:משימה\s*|#)?(\d{1,3})\s*[-–—:.)]?\s+(?=[^\d\s\u0001])/g;
  var starts = [];
  var m;
  while ((m = re.exec(safe)) !== null) {
    var idx = parseInt(m[2], 10);
    starts.push({ index: idx, from: m.index + m[0].length, at: m.index + m[1].length });
  }

  if (!starts.length) {
    if (taskCount === 1) {
      var only = wsClassifySegment_(restore(safe), today);
      if (only.reason) res.unclear.push({ index: 1, text: restore(safe), reason: only.reason, unknown: !!only.unknown });
      else res.updates.push({ index: 1, status: only.status, dueDate: only.dueDate, note: only.note });
    } else {
      res.unclear.push({ index: null, text: restore(safe), reason: 'לא צוין מספר משימה' });
    }
    return res;
  }

  // טקסט לפני המספר הראשון ("שלום, הנה העדכון:") - מתעלמים אם הוא קצר
  var preface = restore(safe.slice(0, starts[0].at)).trim();
  if (preface.length > 120) res.unclear.push({ index: null, text: preface, reason: 'טקסט ארוך לפני המספר הראשון' });

  var seen = {};
  for (var i = 0; i < starts.length; i++) {
    var s = starts[i];
    var end = i + 1 < starts.length ? starts[i + 1].at : safe.length;
    var segText = restore(safe.slice(s.from, end)).replace(/^[\s.;,]+|[\s.;,]+$/g, '');
    if (s.index < 1 || s.index > taskCount) {
      res.unclear.push({ index: s.index, text: segText, reason: 'אין משימה במספר ' + s.index });
      continue;
    }
    if (seen[s.index]) {
      res.unclear.push({ index: s.index, text: segText, reason: 'המספר הופיע פעמיים' });
      continue;
    }
    seen[s.index] = true;
    var c = wsClassifySegment_(segText, today);
    if (c.reason) res.unclear.push({ index: s.index, text: segText, reason: c.reason, unknown: !!c.unknown });
    else res.updates.push({ index: s.index, status: c.status, dueDate: c.dueDate, note: c.note });
  }
  return res;
}


/* ======================= ids.gs ======================= */

/**
 * מזהים, תאריכים וסנכרון "בוצע" בגיליון "משימות לשכה", וצילום מצב ללשוניות הדשבורד (Looker Studio).
 * מחליף את auto-ids.gs הישן.
 *
 *   onEdit (טריגר פשוט, בלי הרשאות):
 *     משימות   – טקסט חדש בעמודת "משימה" בשורה בלי מזהה -> T-### הבא + "תאריך פתיחה".
 *                "בוצע" = כן -> סטטוס "הושלם". "בוצע" = לא אחרי "הושלם" -> "בביצוע".
 *                בחירת "מזהה פרויקט" -> "שם הפרויקט" מתמלא. כל עריכה בשורה -> "עודכן" = היום.
 *     פרויקטים – שם פרויקט חדש בשורה בלי מזהה -> P-### הבא.
 *   onOpen (טריגר פשוט): התפריט "📬 עדכוני סטטוס".
 *   wsRefreshDashboards (טריגר זמן 8:00 ו-17:00, ומהתפריט): מעתיק ל"דשבורד_משימות" ו"דשבורד_פרויקטים".
 *
 * כל העמודות מאותרות לפי שם הכותרת, לא לפי מיקום.
 */

var IDS_CFG = {
  SHEET_PROJECTS: 'פרויקטים',
  DASH_TASKS: 'דשבורד_משימות',
  DASH_PROJECTS: 'דשבורד_פרויקטים',
  COL_OPENED: 'תאריך פתיחה',
  COL_PROJECT_ID: 'מזהה פרויקט',
  COL_PROJECT_NAME_IN_PROJECTS: 'שם הפרויקט',
  // עמודות מהפרויקט שכל משימה "יורשת" בדשבורד, אם הן קיימות בלשונית "פרויקטים"
  INHERIT: [['סוג', 'סוג'], ['אגף', 'אגף'], ['משרד ממשלתי', 'משרד ממשלתי'], ['שכונה', 'שכונה'], ['אחראי', 'אחראי פרויקט']]
};

/* ============================== טריגרים פשוטים ============================== */

function onOpen(e) {
  wsAddMenu();
}

function onEdit(e) {
  // טריגר אמיתי מעביר Range אמיתי. קריאה מבחוץ (google.script.run) לא יכולה להעביר פונקציות, ולכן נעצרת כאן.
  if (!e || !e.range || typeof e.range.getSheet !== 'function') return;
  var sheet = e.range.getSheet();
  var name = sheet.getName();
  if (name === WS_CFG.SHEET_TASKS) idsOnTasksEdit_(sheet, e.range);
  else if (name === IDS_CFG.SHEET_PROJECTS) idsOnProjectsEdit_(sheet, e.range);
}

/* ============================== משימות ============================== */

function idsOnTasksEdit_(sheet, range) {
  var head = wsHeaderMap_(sheet);
  var col = WS_CFG.COL;
  if (!head[col.id] || !head[col.task]) return;
  var r0 = Math.max(range.getRow(), 2), r1 = range.getRow() + range.getNumRows() - 1;
  if (r1 < r0) return;
  var c0 = range.getColumn(), c1 = c0 + range.getNumColumns() - 1;
  var touched = function (h) { return head[h] && head[h] >= c0 && head[h] <= c1; };

  var width = sheet.getLastColumn();
  var rows = sheet.getRange(r0, 1, r1 - r0 + 1, width).getValues();
  var nextId = idsNextNumber_(sheet, head[col.id], 'T-');
  var today = wsToday_();
  var projects = touched(IDS_CFG.COL_PROJECT_ID) && head[col.projectName] ? idsProjectNames_() : null;

  rows.forEach(function (r) {
    var get = function (h) { return head[h] ? r[head[h] - 1] : ''; };
    var set = function (h, v) { if (head[h]) r[head[h] - 1] = v; };
    var task = String(get(col.task)).trim();
    if (!task) return;  // שורה ריקה או שנמחקה: לא נוגעים

    if (!String(get(col.id)).trim()) {
      set(col.id, 'T-' + ('00' + nextId++).slice(-3));
      if (!get(IDS_CFG.COL_OPENED)) set(IDS_CFG.COL_OPENED, today);
      if (!String(get(col.status)).trim()) set(col.status, 'טרם החל');
      if (!String(get(col.done)).trim()) set(col.done, 'לא');
    }
    if (touched(col.done)) {
      var done = String(get(col.done)).trim();
      if (done === 'כן') set(col.status, 'הושלם');
      else if (done === 'לא' && String(get(col.status)).trim() === 'הושלם') set(col.status, 'בביצוע');
    }
    if (touched(col.status)) {
      var st = String(get(col.status)).trim();
      if (st === 'הושלם') set(col.done, 'כן');
      else if (String(get(col.done)).trim() === 'כן' && st !== 'בוטל') set(col.done, 'לא');
    }
    // נכתב "פירוט סטטוס" במשימה שעוד "טרם החל" = מישהו התחיל לטפל -> "בביצוע"
    if (touched(col.statusDetail) && !touched(col.status) && String(get(col.statusDetail)).trim()) {
      var cur = String(get(col.status)).trim();
      if (!cur || cur === 'טרם החל') set(col.status, 'בביצוע');
    }
    if (projects) {
      var pid = String(get(IDS_CFG.COL_PROJECT_ID)).trim();
      set(col.projectName, pid ? (projects[pid] || '') : '');
    }
    set(col.updated, today);
  });
  sheet.getRange(r0, 1, rows.length, width).setValues(rows);
}

/* ============================== פרויקטים ============================== */

function idsOnProjectsEdit_(sheet, range) {
  var head = wsHeaderMap_(sheet);
  var cId = head[WS_CFG.COL.id], cName = head[IDS_CFG.COL_PROJECT_NAME_IN_PROJECTS];
  if (!cId || !cName) return;
  var r0 = Math.max(range.getRow(), 2), r1 = range.getRow() + range.getNumRows() - 1;
  if (r1 < r0) return;
  var ids = sheet.getRange(r0, cId, r1 - r0 + 1, 1).getValues();
  var names = sheet.getRange(r0, cName, r1 - r0 + 1, 1).getValues();
  var next = idsNextNumber_(sheet, cId, 'P-'), changed = false;
  for (var i = 0; i < ids.length; i++) {
    if (String(names[i][0]).trim() && !String(ids[i][0]).trim()) { ids[i][0] = 'P-' + ('00' + next++).slice(-3); changed = true; }
  }
  if (changed) sheet.getRange(r0, cId, ids.length, 1).setValues(ids);
}

/* ============================== דשבורד ============================== */

/** צילום מצב ללשוניות שמהן קורא Looker Studio. טריגר 8:00 ו-17:00, או מהתפריט. */
function wsRefreshDashboards(e) {
  wsGuard_(e);
  var ss = SpreadsheetApp.getActive();
  var today = wsToday_();
  var snap = new Date();
  var projSheet = ss.getSheetByName(IDS_CFG.SHEET_PROJECTS);
  var projects = projSheet ? wsRows_(projSheet) : [];
  var byId = {};
  projects.forEach(function (p) { var id = String(p[WS_CFG.COL.id] || '').trim(); if (id) byId[id] = p; });

  var taskSheet = wsSheet_(WS_CFG.SHEET_TASKS);
  var taskHead = taskSheet.getRange(1, 1, 1, taskSheet.getLastColumn()).getValues()[0].filter(String);
  var tasks = wsRows_(taskSheet).filter(function (t) { return String(t[WS_CFG.COL.task] || '').trim(); });
  var inherit = IDS_CFG.INHERIT.filter(function (pair) { return projects.length && pair[0] in projects[0]; });

  var dash = idsBuildTaskDashboard_(taskHead, tasks, byId, inherit, today, snap);
  idsWriteSheet_(ss, IDS_CFG.DASH_TASKS, dash);

  if (projSheet) {
    var projHead = projSheet.getRange(1, 1, 1, projSheet.getLastColumn()).getValues()[0].filter(String);
    idsWriteSheet_(ss, IDS_CFG.DASH_PROJECTS, idsBuildProjectDashboard_(projHead, projects, tasks, today, snap));
  }
  wsToast_('הדשבורד עודכן');
}

/** טהור (נבדק מקומית): שורות "דשבורד_משימות". */
function idsBuildTaskDashboard_(taskHead, tasks, byId, inherit, today, snap) {
  var col = WS_CFG.COL;
  var head = taskHead.slice();
  if (head.indexOf(col.projectName) === -1) head.push(col.projectName);
  inherit.forEach(function (pair) { if (head.indexOf(pair[1]) === -1) head.push(pair[1]); });
  head.push('באיחור', 'פתוחה', 'צילום מצב');
  var out = [head];
  tasks.forEach(function (t) {
    var p = byId[String(t[IDS_CFG.COL_PROJECT_ID] || '').trim()] || null;
    var open = idsIsOpenRow_(t);
    var due = wsToDate_(t[col.due]);
    var row = head.map(function (h) {
      if (h === 'באיחור') return open && due && due < today ? 'כן' : 'לא';
      if (h === 'פתוחה') return open ? 1 : 0;
      if (h === 'צילום מצב') return snap;
      if (h === col.projectName) return t[h] || (p ? p[IDS_CFG.COL_PROJECT_NAME_IN_PROJECTS] : '') || '';
      for (var i = 0; i < inherit.length; i++) if (inherit[i][1] === h && taskHead.indexOf(h) === -1) return p ? (p[inherit[i][0]] || '') : '';
      return t[h] === undefined ? '' : t[h];
    });
    out.push(row);
  });
  return out;
}

/** טהור (נבדק מקומית): שורות "דשבורד_פרויקטים". */
function idsBuildProjectDashboard_(projHead, projects, tasks, today, snap) {
  var head = projHead.concat(['משימות פתוחות', 'משימות באיחור', 'צילום מצב']);
  var counts = {};
  tasks.forEach(function (t) {
    var pid = String(t[IDS_CFG.COL_PROJECT_ID] || '').trim();
    if (!pid || !idsIsOpenRow_(t)) return;
    var c = counts[pid] = counts[pid] || { open: 0, late: 0 };
    c.open++;
    var due = wsToDate_(t[WS_CFG.COL.due]);
    if (due && due < today) c.late++;
  });
  var out = [head];
  projects.forEach(function (p) {
    var id = String(p[WS_CFG.COL.id] || '').trim();
    if (!id && !String(p[IDS_CFG.COL_PROJECT_NAME_IN_PROJECTS] || '').trim()) return;
    var c = counts[id] || { open: 0, late: 0 };
    out.push(projHead.map(function (h) { return p[h] === undefined ? '' : p[h]; }).concat([c.open, c.late, snap]));
  });
  return out;
}

/* ============================== עזרים ============================== */

function idsIsOpenRow_(t) {
  var st = String(t[WS_CFG.COL.status] || '').trim();
  return WS_CLOSED.indexOf(st) === -1 && String(t[WS_CFG.COL.done] || '').trim() !== 'כן';
}

/** המספר הבא אחרי המקסימום הקיים בעמודה (T-081 -> 82). */
function idsNextNumber_(sheet, idCol, prefix) {
  var last = sheet.getLastRow();
  var max = 0;
  if (last >= 2) {
    sheet.getRange(2, idCol, last - 1, 1).getValues().forEach(function (r) {
      var s = String(r[0]).trim();
      if (s.indexOf(prefix) === 0) { var n = parseInt(s.slice(prefix.length), 10); if (n > max) max = n; }
    });
  }
  return max + 1;
}

function idsProjectNames_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(IDS_CFG.SHEET_PROJECTS);
  var m = {};
  if (!sh) return m;
  wsRows_(sh).forEach(function (p) {
    var id = String(p[WS_CFG.COL.id] || '').trim();
    if (id) m[id] = String(p[IDS_CFG.COL_PROJECT_NAME_IN_PROJECTS] || '').trim();
  });
  return m;
}

function idsWriteSheet_(ss, name, rows) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clearContents();
  if (rows.length) sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  try { sh.setFrozenRows(1); sh.setRightToLeft(true); } catch (err) { /* גיליון מדומה */ }
}


/* ======================= webapp.gs ======================= */

/**
 * אפליקציית הנייד של משימות הלשכה: כל אחראי מעדכן את המשימות שלו דרך קישור אישי.
 *
 * איך זה עובד:
 *   - האפליקציה פרוסה כ-Web app: Execute as = חשבון הלשכה, Who has access = Anyone.
 *     כך מנהלי מחלקות נכנסים בלי חשבון Google ובלי סיסמה.
 *   - הזיהוי הוא לפי מפתח אישי (k) בקישור. המפתח שמור בעמודה המוסתרת "מפתח" בלשונית "אנשים".
 *   - בלי מפתח תקין לא רואים כלום. עם מפתח רואים ומעדכנים רק משימות שבהן האדם רשום כאחראי.
 *   - כל עדכון נכתב דרך wsApplyTaskChanges_ (weekly_status.gs), כולל סנכרון "בוצע"/"עודכן" ו"יומן עדכונים".
 *
 * תלוי ב: weekly_status.gs, logo.gs, index.html (באותו פרויקט).
 */

var WA_RECENT_DONE_DAYS = 14;   // משימות שהושלמו לאחרונה מוצגות עוד שבועיים
var WA_NOTE_MAX = 300;

/** נקודת הכניסה של האפליקציה. */
function doGet(e) {
  // ענף API: ?api=...&k=<מפתח> מחזיר JSON מ-waGetMyData במקום הדף. אותה הרשאה כמו הדף (המפתח האישי).
  if (e && e.parameter && e.parameter.api) {
    var out;
    try { out = { ok: true, data: waGetMyData(e.parameter.k) }; }
    catch (err) { out = { ok: false, error: String(err && err.message || err) }; }
    return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
  }
  // בקובץ המאוחד (dist/lishka-tasks.gs) הדף מגיע כמחרוזת WA_INDEX_HTML, כדי שתספיק הדבקה של קובץ אחד.
  var t = (typeof WA_INDEX_HTML !== 'undefined')
    ? HtmlService.createTemplate(WA_INDEX_HTML)
    : HtmlService.createTemplateFromFile('index');
  t.k = (e && e.parameter && e.parameter.k) ? String(e.parameter.k) : '';
  t.logo = WS_LOGO_PNG_B64;
  return t.evaluate()
    .setTitle('משימות לשכה')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

/**
 * API לפתיחת משימה: POST ‏?api=create&k=<מפתח>, גוף JSON עם השדות של טופס הפתיחה
 * (task, owner, priority, category, forWho, due, projectId). אותה הרשאה ואותן בדיקות כמו ב-waCreateTask.
 * מחזיר { ok: true, data: task } או { ok: false, error }.
 */
function doPost(e) {
  var out;
  if (e && e.parameter && e.parameter.api === 'create') {
    try {
      var raw = (e.postData && e.postData.contents) || '{}';
      if (raw.length > 20000) throw new Error('גוף הבקשה גדול מדי');
      var body = JSON.parse(raw) || {};
      var data = {};
      ['task', 'owner', 'priority', 'category', 'forWho', 'due', 'projectId'].forEach(function (f) {
        if (body[f] !== undefined && body[f] !== null) data[f] = body[f];
      });
      out = { ok: true, data: waCreateTask(e.parameter.k || '', data) };
    } catch (err) {
      out = { ok: false, error: String((err && err.message) || err) };
    }
  } else {
    out = { ok: false, error: 'API' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/**
 * הנתונים לדף. נקרא מהדף דרך google.script.run.
 *   תפקיד "לשכה" (עמודה "תפקיד" בלשונית "אנשים"): כל המשימות וכל הפרויקטים, mode = 'office' (דשבורד הלשכה).
 *   כל השאר: רק המשימות שבהן האדם רשום כאחראי, כמו קודם.
 * לשכה: פתוחות + כל מה שנסגר. אחרים: פתוחות + שהושלמו ב-14 הימים האחרונים. ממוינות לפי עדיפות ואז יעד.
 */
function waGetMyData(k) {
  var person = waPersonByKey_(k);
  var office = waIsOffice_(person);
  var today = wsToday_();
  var cutoff = new Date(today.getFullYear(), today.getMonth(), today.getDate() - WA_RECENT_DONE_DAYS);
  var tasks = wsReadTasks_().filter(function (t) {
    if (!office && !waIsOwner_(t, person.name)) return false;
    if (wsIsOpen_(t)) return true;
    if (office) return !!t.task;  // לשכה: כל המשימות שנסגרו (הושלם / בוטל), לקובייה "✅ נסגרו"
    if (t.status === 'בוטל') return false;
    return t.status === 'הושלם' || t.doneRaw === 'כן' ? (t.updated && t.updated >= cutoff) : false;
  }).sort(wsByPriorityDue_).map(waSerialize_);
  var out = {
    me: { name: person.name, first: person.name.split(' ')[0] },
    mode: office ? 'office' : 'owner',
    today: waIso_(today),
    statuses: WS_VALID_STATUSES,
    priorities: WS_PRIORITIES,
    tasks: tasks
  };
  var can = waCanCreate_(person);
  out.create = can;
  out.categories = WS_CATEGORIES;
  out.forList = WS_FOR;
  if (office) {
    out.projects = waReadProjects_();
    /* סינון לפי אחראי בדשבורד: צוות הלשכה, ושאר האנשים ("מנהלים"). גם מי שמסומן "פעיל = לא" נכלל, כי בפיילוט רוב המנהלים לא פעילים באפליקציה אבל יש להם משימות. */
    var all = wsReadPeople_();
    out.office = []; out.managers = [];
    Object.keys(all).forEach(function (n) { (waIsOffice_(all[n]) ? out.office : out.managers).push(n); });
    out.managers.sort(function (a, b) { return a.localeCompare(b, 'he'); });
  } else {
    var names = {};
    tasks.forEach(function (t) { if (t.projectName) names[t.projectName] = true; });
    out.projects = Object.keys(names).sort();
    // מי שמורשה לפתוח משימות צריך את רשימת הפרויקטים המלאה לבחירה
    if (can.task) out.projectList = waReadProjects_().map(function (p) { return { id: p.id, name: p.name, type: p.type }; });
  }
  if (can.task || can.project) {
    out.people = Object.keys(wsReadPeople_()).sort(function (a, b) { return a.localeCompare(b, 'he'); });
    out.lists = waReadLists_();
  }
  return out;
}

/**
 * פתיחת משימה חדשה מהאפליקציה. data = { task, owner?, projectId?, priority?, category?, forWho?, due?: 'yyyy-MM-dd' }.
 * מורשים: מחלקת "לשכה", או מי שבעמודה "פתיחה" בלשונית "אנשים" רשום "משימות" / "משימות ופרויקטים".
 * מזהה T-### הבא, תאריך פתיחה = היום, סטטוס "טרם החל", מקור "אפליקציה". מחזיר את המשימה החדשה.
 */
function waCreateTask(k, data) {
  var person = waPersonByKey_(k);
  if (!waCanCreate_(person).task) throw new Error('אין לך הרשאה לפתוח משימות חדשות. פנו ללשכה.');
  var v = waTaskValues_(data, wsReadPeople_(), waReadProjects_());
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20 * 1000)) throw new Error('המערכת עסוקה, נסו שוב בעוד רגע');
  try {
    var id = waWriteTask_(v, 'אפליקציה (' + person.name + ')', person.name + ' (אפליקציה)');
    var task = wsReadTasks_().filter(function (t) { return t.id === id; })[0];
    return waSerialize_(task);
  } finally {
    lock.releaseLock();
  }
}

/**
 * כמה משימות בבת אחת (למשל מטבלת המשימות של סיכום פגישה). לשכה בלבד.
 * rows = [{ task, owner, due, priority, category, forWho, projectId }], meta = { source }.
 * קודם בודקים את כל השורות, ורק אם כולן תקינות כותבים, כדי שלא יישאר חצי ייבוא.
 */
function waCreateTasks(k, rows, meta) {
  var person = waPersonByKey_(k);
  if (!waIsOffice_(person)) throw new Error('אין לך הרשאה לייבא משימות. פנו ללשכה.');
  if (!rows || !rows.length) throw new Error('לא נבחרו משימות');
  if (rows.length > 60) throw new Error('יותר מדי משימות בבת אחת (עד 60)');
  var source = String(meta && meta.source || '').replace(/\s+/g, ' ').trim().slice(0, 120) || 'סיכום פגישה';
  var people = wsReadPeople_(), projects = waReadProjects_();
  var vals = rows.map(function (r, i) {
    try { return waTaskValues_(r, people, projects); } catch (e) { throw new Error('שורה ' + (i + 1) + ': ' + e.message); }
  });
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30 * 1000)) throw new Error('המערכת עסוקה, נסו שוב בעוד רגע');
  try {
    var ids = vals.map(function (v) { return waWriteTask_(v, source, person.name + ' (ייבוא סיכום)'); });
    var all = wsReadTasks_();
    return ids.map(function (id) { return waSerialize_(all.filter(function (t) { return t.id === id; })[0]); });
  } finally {
    lock.releaseLock();
  }
}

/** בדיקת שדות של משימה חדשה. זורק שגיאה בעברית על שדה חסר או לא מוכר. */
function waTaskValues_(data, people, projects) {
  data = data || {};
  var text = String(data.task || '').replace(/\s+/g, ' ').trim().slice(0, 500);
  if (!text) throw new Error('חסר תיאור משימה');
  var owner = String(data.owner || '').trim();
  if (owner && !people[owner]) throw new Error('האחראי לא נמצא בלשונית "אנשים": ' + owner);
  var priority = data.priority ? String(data.priority) : 'רגיל';
  if (WS_PRIORITIES.indexOf(priority) === -1) throw new Error('עדיפות לא מוכרת');
  var category = String(data.category || '').trim();
  if (category && WS_CATEGORIES.indexOf(category) === -1) throw new Error('סוג לא מוכר');
  var forWho = data.forWho ? String(data.forWho) : 'לשכה';
  if (WS_FOR.indexOf(forWho) === -1) throw new Error('"עבור" לא מוכר');
  if (!data.due) throw new Error('חסר: תאריך יעד');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(data.due))) throw new Error('תאריך לא תקין');
  var p = String(data.due).split('-');
  var proj = null;
  if (data.projectId) {
    proj = projects.filter(function (x) { return x.id === String(data.projectId); })[0];
    if (!proj) throw new Error('הפרויקט לא נמצא');
  }
  return { text: text, owner: owner, priority: priority, category: category, forWho: forWho,
    due: new Date(+p[0], +p[1] - 1, +p[2]), proj: proj };
}

/** כתיבת שורת משימה + שורה ב"יומן עדכונים". מניח שהנעילה כבר תפוסה. מחזיר את המזהה החדש. */
function waWriteTask_(v, source, who) {
  var sheet = wsSheet_(WS_CFG.SHEET_TASKS);
  var head = wsHeaderMap_(sheet);
  var C = WS_CFG.COL;
  var id = 'T-' + ('00' + idsNextNumber_(sheet, head[C.id], 'T-')).slice(-3);
  var today = wsToday_();
  var vals = {};
  vals[C.id] = id; vals[C.task] = v.text; vals[C.owner] = v.owner; vals[C.status] = 'טרם החל'; vals[C.done] = 'לא';
  vals[C.due] = v.due; vals[C.opened] = today; vals[C.updated] = today;
  vals[C.priority] = v.priority; vals[C.category] = v.category; vals[C.forWho] = v.forWho;
  vals[C.projectId] = v.proj ? v.proj.id : ''; vals[C.projectName] = v.proj ? v.proj.name : '';
  vals['מקור'] = source;
  waAppendByHeader_(sheet, vals);
  wsLog_([new Date(), id, v.text, 'משימה חדשה', '', v.text, who, source, 'נפתחה']);
  return id;
}

/**
 * פתיחת פרויקט חדש. data = { name, type?, owner?, hood?, priority? }.
 * מורשים: מחלקת "לשכה", או "פתיחה" = "משימות ופרויקטים". מחזיר את הפרויקט החדש.
 */
function waCreateProject(k, data) {
  var person = waPersonByKey_(k);
  if (!waCanCreate_(person).project) throw new Error('אין לך הרשאה לפתוח פרויקטים חדשים. פנו ללשכה.');
  data = data || {};
  var v = waProjectValues_(data, null, waReadLists_());
  var missing = WA_PROJECT_REQUIRED.filter(function (f) { return !v[f]; }).map(function (f) { return WA_PROJECT_LABEL[f]; });
  if (missing.length) throw new Error('חסר: ' + missing.join(', '));

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20 * 1000)) throw new Error('המערכת עסוקה, נסו שוב בעוד רגע');
  try {
    var sheet = wsSheet_(IDS_CFG.SHEET_PROJECTS);
    var head = wsHeaderMap_(sheet);
    if (waReadProjects_().some(function (p) { return p.name === v.name; })) throw new Error('כבר יש פרויקט בשם הזה');
    var id = 'P-' + ('00' + idsNextNumber_(sheet, head[WS_CFG.COL.id], 'P-')).slice(-3);
    var vals = { 'מזהה': id };
    Object.keys(v).forEach(function (f) { vals[WA_PROJECT_COL[f]] = v[f]; });
    waAppendByHeader_(sheet, vals);
    wsLog_([new Date(), id, v.name, 'פרויקט חדש', '', v.name, person.name + ' (אפליקציה)', '', 'נפתח']);
    return waReadProjects_().filter(function (p) { return p.id === id; })[0];
  } finally {
    lock.releaseLock();
  }
}

/** שדות פרויקט שאפשר לפתוח ולערוך מהאפליקציה, ושמות העמודות שלהם בלשונית "פרויקטים". */
var WA_PROJECT_COL = {
  name: 'שם הפרויקט', type: 'סוג', dep: 'אגף', hood: 'שכונה', owner: 'אחראי', status: 'סטטוס',
  priority: 'עדיפות', gov: 'משרד ממשלתי', cost: 'עלות (₪)', notes: 'הערות'
};
var WA_PROJECT_LABEL = {
  name: 'שם הפרויקט', type: 'סוג', dep: 'אגף', hood: 'שכונה', owner: 'אחראי', status: 'סטטוס',
  priority: 'עדיפות', gov: 'משרד ממשלתי', cost: 'עלות', notes: 'הערות'
};
/** חובה בפתיחה, ואי אפשר לרוקן בעריכה. עלות, משרד ממשלתי, הערות ומימון אינם חובה. */
var WA_PROJECT_REQUIRED = ['name', 'type', 'dep', 'hood', 'owner', 'status', 'priority'];
var WA_PROJECT_STATUSES = ['טרם החל', 'בתכנון', 'רגולציה', 'בביצוע', 'מעוכב', 'הושלם', 'בוטל'];
/** עמודות המימון. "סה"כ מימון", "פער מול עלות" ו"מקורות מימון" מחושבים מהן בכל שמירה. */
var WA_FUND_COLS = ['מימון: משרד ממשלתי', 'מימון: מועצה', 'מימון: רמ"י', 'מימון: תרומות', 'מימון: מפעל הפיס',
  'מימון: היטלי השבחה', 'מימון: מלוות/הלוואות', 'מימון: אחר'];
var WA_FUND_NAME = { 'מימון: רמ"י': 'רשות מקרקעי ישראל' };

/** מספר כספי: '' נשאר ריק; "1,200,000 ₪" -> 1200000; טקסט אחר = שגיאה. */
function waMoney_(v, label) {
  if (v === '' || v === null || v === undefined) return '';
  if (typeof v === 'number') { if (v < 0 || !isFinite(v)) throw new Error(label + ': סכום לא תקין'); return v; }
  var t = String(v).replace(/[,\s₪]/g, '');
  if (!t) return '';
  if (!/^\d+(\.\d+)?$/.test(t)) throw new Error(label + ': צריך להיות מספר');
  return Number(t);
}

/**
 * מאמת ומנקה ערכי פרויקט. cur = הפרויקט הקיים בעריכה (ערך קיים שלא מהרשימות מותר אם לא שונה).
 * מחזיר רק את השדות שהגיעו ב-data.
 */
function waProjectValues_(data, cur, lists) {
  var out = {};
  var inList = function (f, list, msg) {
    if (out[f] && list.length && list.indexOf(out[f]) === -1 && !(cur && cur[f] === out[f])) throw new Error(msg);
  };
  Object.keys(WA_PROJECT_COL).forEach(function (f) {
    if (data[f] === undefined || data[f] === null) return;
    out[f] = f === 'cost' ? waMoney_(data[f], 'עלות') : String(data[f]).replace(/\s+/g, ' ').trim().slice(0, f === 'notes' ? 1000 : 200);
  });
  if (out.status === undefined && !cur) out.status = 'טרם החל';
  if (out.priority === undefined && !cur) out.priority = 'רגיל';
  inList('type', lists.projectTypes, 'סוג פרויקט לא מוכר');
  inList('dep', lists.deps, 'אגף לא מוכר');
  inList('hood', lists.hoods, 'שכונה לא מוכרת');
  inList('status', lists.projectStatuses, 'סטטוס פרויקט לא מוכר');
  if (out.priority && WS_PRIORITIES.indexOf(out.priority) === -1) throw new Error('עדיפות לא מוכרת');
  if (out.owner && !wsReadPeople_()[out.owner] && !(cur && cur.owner === out.owner)) throw new Error('האחראי לא נמצא בלשונית "אנשים"');
  return out;
}

/**
 * עריכת פרויקט (לשכה בלבד). change = { name?, type?, dep?, hood?, owner?, status?, priority?, gov?, cost?, notes?, fund?: {עמודה: סכום} }.
 * שינוי שם מעדכן גם את "שם הפרויקט" בכל המשימות שלו. כל שינוי נרשם ב"יומן עדכונים".
 */
function waUpdateProject(k, pid, change) {
  var person = waPersonByKey_(k);
  if (!waIsOffice_(person)) throw new Error('רק הלשכה יכולה לערוך פרויקטים');
  change = change || {};
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20 * 1000)) throw new Error('המערכת עסוקה, נסו שוב בעוד רגע');
  try {
    var all = waReadProjects_();
    var cur = all.filter(function (p) { return p.id === String(pid); })[0];
    if (!cur) throw new Error('הפרויקט לא נמצא');
    var v = waProjectValues_(change, cur, waReadLists_());
    WA_PROJECT_REQUIRED.forEach(function (f) { if (v[f] === '') throw new Error('אי אפשר להשאיר ריק: ' + WA_PROJECT_LABEL[f]); });
    if (v.name && v.name !== cur.name && all.some(function (p) { return p.id !== cur.id && p.name === v.name; })) throw new Error('כבר יש פרויקט בשם הזה');

    var sheet = wsSheet_(IDS_CFG.SHEET_PROJECTS), head = wsHeaderMap_(sheet), who = person.name + ' (אפליקציה)';
    var changes = [];
    Object.keys(v).forEach(function (f) {
      var old = cur[f] === undefined || cur[f] === null ? '' : cur[f];
      if (String(v[f]) !== String(old)) changes.push([WA_PROJECT_COL[f], old, v[f]]);
    });
    var fund = change.fund || {}, fundNew = {}, fundChanged = false;
    WA_FUND_COLS.forEach(function (h) {
      var old = cur.fund[h] === undefined ? '' : cur.fund[h];
      var nv = fund[h] === undefined ? old : waMoney_(fund[h], h.replace('מימון: ', 'מימון '));
      fundNew[h] = nv;
      if (String(nv) !== String(old)) { fundChanged = true; changes.push([h, old, nv]); }
    });
    if (!changes.length) return cur;
    if (fundChanged || v.cost !== undefined) {
      var cost = v.cost !== undefined ? v.cost : waMoney_(cur.cost, 'עלות');
      var srcs = WA_FUND_COLS.filter(function (h) { return fundNew[h] !== '' && fundNew[h] > 0; });
      var total = srcs.length ? srcs.reduce(function (a, h) { return a + fundNew[h]; }, 0) : '';
      var gap = total !== '' && cost !== '' ? cost - total : '';
      var names = srcs.map(function (h) { return WA_FUND_NAME[h] || h.replace('מימון: ', ''); }).join(' | ');
      [['סה"כ מימון', total], ['פער מול עלות', gap], ['מקורות מימון', names]].forEach(function (c) {
        var old = cur.fundCalc[c[0]] === undefined ? '' : cur.fundCalc[c[0]];
        if (head[c[0]] && String(old) !== String(c[1])) changes.push([c[0], old, c[1], true]);
      });
    }
    changes.forEach(function (c) {
      if (!head[c[0]]) return;
      sheet.getRange(cur.row, head[c[0]]).setValue(c[2]);
      if (!c[3]) wsLog_([new Date(), cur.id, v.name || cur.name, c[0], c[1], c[2], who, '', 'עודכן']);
    });
    if (v.name && v.name !== cur.name) {
      var ts = wsSheet_(WS_CFG.SHEET_TASKS), th = wsHeaderMap_(ts);
      if (th[WS_CFG.COL.projectName]) wsReadTasks_().forEach(function (t) {
        if (t.projectId === cur.id) ts.getRange(t.row, th[WS_CFG.COL.projectName]).setValue(v.name);
      });
    }
    return waReadProjects_().filter(function (p) { return p.id === cur.id; })[0];
  } finally {
    lock.releaseLock();
  }
}

/**
 * עדכון משימה אחת. change = { status?, due?: 'yyyy-MM-dd', note?, priority?, category?, forWho?, projectId?, owner?, task? }.
 *   אחראי על המשימה: status / due / note / priority.
 *   תפקיד "לשכה": כל משימה, וגם category / forWho / projectId / owner / task (ריק = ביטול שיוך / בלי אחראי).
 * מחזיר את המשימה אחרי העדכון.
 */
function waUpdateTask(k, taskId, change) {
  var person = waPersonByKey_(k);
  var office = waIsOffice_(person);
  change = change || {};
  var u = {};
  if (change.status !== undefined && change.status !== null && change.status !== '') {
    if (WS_VALID_STATUSES.indexOf(String(change.status)) === -1) throw new Error('סטטוס לא מוכר');
    u.status = String(change.status);
  }
  if (change.due) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(String(change.due))) throw new Error('תאריך לא תקין');
    u.dueDate = String(change.due);
  }
  if (change.note) {
    var note = String(change.note).replace(/\s+/g, ' ').trim().slice(0, WA_NOTE_MAX);
    if (note) u.note = note;
  }
  if (change.priority !== undefined && change.priority !== null && change.priority !== '') {
    if (WS_PRIORITIES.indexOf(String(change.priority)) === -1) throw new Error('עדיפות לא מוכרת');
    u.priority = String(change.priority);
  }
  var officeOnly = ['category', 'forWho', 'projectId', 'owner', 'task'].filter(function (f) { return change[f] !== undefined && change[f] !== null; });
  if (officeOnly.length && !office) throw new Error('רק הלשכה יכולה לשנות שם משימה, סוג, "עבור", אחראי או שיוך לפרויקט');
  if (change.task !== undefined && change.task !== null) {
    var newName = String(change.task).replace(/\s+/g, ' ').trim().slice(0, 500);
    if (!newName) throw new Error('שם המשימה לא יכול להיות ריק');
    u.task = newName;
  }
  if (change.owner !== undefined && change.owner !== null) {
    var own = String(change.owner).trim();
    if (own && !Object.prototype.hasOwnProperty.call(wsReadPeople_(), own)) throw new Error('האחראי לא נמצא בלשונית "אנשים"');
    u.owner = own;
  }
  if (change.category !== undefined && change.category !== null) {
    var cat = String(change.category).trim();
    if (cat && WS_CATEGORIES.indexOf(cat) === -1) throw new Error('סוג לא מוכר');
    u.category = cat;
  }
  if (change.forWho !== undefined && change.forWho !== null && change.forWho !== '') {
    if (WS_FOR.indexOf(String(change.forWho)) === -1) throw new Error('"עבור" לא מוכר');
    u.forWho = String(change.forWho);
  }
  if (change.projectId !== undefined && change.projectId !== null) {
    var pid = String(change.projectId).trim();
    if (pid) {
      var proj = waReadProjects_().filter(function (p) { return p.id === pid; })[0];
      if (!proj) throw new Error('הפרויקט לא נמצא');
      u.projectId = pid; u.projectName = proj.name;
    } else {
      u.projectId = ''; u.projectName = '';
    }
  }
  if (change.remind !== undefined && change.remind !== null) {
    var rd = String(change.remind).trim();
    if (rd) {
      if (!/^\d{4}-\d{2}-\d{2}$/.test(rd)) throw new Error('תאריך תזכורת לא תקין');
      var rdd = new Date(+rd.slice(0, 4), +rd.slice(5, 7) - 1, +rd.slice(8, 10)), td = wsToday_();
      if (rdd <= td) throw new Error('תאריך התזכורת צריך להיות מחר או אחר כך');
      if (rdd - td > 366 * 86400000) throw new Error('תאריך התזכורת רחוק מדי (עד שנה קדימה)');
    }
    u.remind = rd;
    u.remindNote = rd ? String(change.remindNote || '').replace(/\r/g, '').replace(/[ \t]+/g, ' ').replace(/\n{3,}/g, '\n\n').trim().slice(0, WS_REMIND_NOTE_MAX) : '';
    u.remindBy = rd ? person.name : '';
    // מנהל קובע תזכורת רק לעצמו. הלשכה בוחרת: לי / לאחראי / לשנינו
    var rt = office ? String(change.remindTo || 'קובע') : 'קובע';
    if (WS_REMIND_TO.indexOf(rt) === -1) throw new Error('נמען תזכורת לא מוכר');
    u.remindTo = rd ? rt : '';
  }
  if (!Object.keys(u).length) throw new Error('אין מה לעדכן');

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20 * 1000)) throw new Error('המערכת עסוקה, נסו שוב בעוד רגע');
  try {
    var task = wsReadTasks_().filter(function (t) { return t.id === String(taskId); })[0];
    if (!task || (!office && !waIsOwner_(task, person.name))) throw new Error('המשימה לא נמצאה ברשימה שלך');
    var sheet = wsSheet_(WS_CFG.SHEET_TASKS);
    if (u.remind !== undefined) {
      wsEnsureRemindColumns_(sheet);
      if (u.remind && u.remindTo !== 'קובע') {
        var ppl = wsReadPeople_();
        var owners = wsSplitOwners_(u.owner !== undefined ? u.owner : task.owner).filter(function (n) { return ppl[n] && ppl[n].active && ppl[n].email; });
        if (!owners.length) throw new Error('לאחראי על המשימה אין מייל פעיל בלשונית "אנשים", ולכן אי אפשר לשלוח לו תזכורת. בחרו "לי".');
      }
    }
    wsApplyTaskChanges_(sheet, wsHeaderMap_(sheet), task, u, wsToday_(), person.name + ' (אפליקציה)');
    return waSerialize_(task);
  } finally {
    lock.releaseLock();
  }
}

/**
 * "❓ לא מכיר/ה את המשימה": שולח בקשת הבהרה למי שפתח את המשימה (או למי שהיא עבורו), והמשימה עוברת ל"בבירור".
 * הרשאה כמו בעדכון: לשכה לכל משימה, אחר רק למשימה שלו. מחזיר { task, sentTo }.
 */
function waRequestClarify(k, taskId, text) {
  var person = waPersonByKey_(k);
  var office = waIsOffice_(person);
  var note = String(text || '').replace(/\s+/g, ' ').trim().slice(0, 500);
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20 * 1000)) throw new Error('המערכת עסוקה, נסו שוב בעוד רגע');
  try {
    var task = wsReadTasks_().filter(function (t) { return t.id === String(taskId); })[0];
    if (!task || (!office && !waIsOwner_(task, person.name))) throw new Error('המשימה לא נמצאה ברשימה שלך');
    var to = wsRequestClarify_(task, person.name, person.email, note, wsToday_(), person.name + ' (אפליקציה)');
    if (!to) throw new Error('לא נמצא למי לשלוח: המשימה לא נפתחה ע"י אדם אחר ואין לה "עבור". פנו ללשכה.');
    return { task: waSerialize_(task), sentTo: to };
  } finally {
    lock.releaseLock();
  }
}

/** היסטוריית משימה מתוך "יומן עדכונים": כל מה שנכתב ושונה בה, מהחדש לישן. רק למי שרשאי לראות את המשימה. */
function waTaskHistory(k, taskId) {
  var person = waPersonByKey_(k);
  var id = String(taskId || '');
  var task = wsReadTasks_().filter(function (t) { return t.id === id; })[0];
  if (!task || (!waIsOffice_(person) && !waIsOwner_(task, person.name))) throw new Error('המשימה לא נמצאה ברשימה שלך');
  var sh = wsSheet_(WS_CFG.SHEET_LOG);
  var n = sh.getLastRow();
  return n < 2 ? [] : waHistoryFromRows_(sh.getRange(2, 1, n - 1, 9).getValues(), id);
}

/**
 * פונקציה טהורה: שורות יומן ← אירועים. שורות של אותו רגע ואותו אדם מתאחדות לאירוע אחד.
 * אירוע = { at, who, note?, open?, unclear?, changes: [{field, from, to}] }
 */
function waHistoryFromRows_(rows, id) {
  var SKIP = { 'בוצע': 1, 'עודכן': 1, 'שם הפרויקט': 1 };
  var events = [], last = null;
  var fmtAt = function (v) {
    if (v instanceof Date) return Utilities.formatDate(v, WS_CFG.TZ, 'dd.MM.yy HH:mm');
    var m = /^(\d{1,2})[\/.](\d{1,2})[\/.]\d{2}(\d{2})\s+(\d{1,2}:\d{2})/.exec(String(v));
    return m ? ('0' + m[1]).slice(-2) + '.' + ('0' + m[2]).slice(-2) + '.' + m[3] + ' ' + m[4] : String(v);
  };
  var show = function (v) { return v instanceof Date ? Utilities.formatDate(v, WS_CFG.TZ, 'dd.MM.yyyy') : String(v === undefined || v === null ? '' : v); };
  rows.forEach(function (r) {
    if (String(r[1]).trim() !== id) return;
    var field = String(r[3] || ''), state = String(r[8] || '');
    if (SKIP[field]) return;
    var at = fmtAt(r[0]), who = String(r[6] || '');
    var ev = last && last.at === at && last.who === who ? last : null;
    if (!ev) { ev = { at: at, who: who, changes: [] }; events.push(ev); last = ev; }
    if (field === 'פירוט סטטוס') ev.note = show(r[5]).replace(/^\d{1,2}\.\d{1,2}:\s*/, '');
    else if (field === 'משימה חדשה') ev.open = true;
    else if (!field && /^לבדיקת הלשכה/.test(state)) ev.unclear = String(r[7] || '');
    else if (field) ev.changes.push({ field: field, from: show(r[4]), to: show(r[5]) });
  });
  return events.filter(function (e) { return e.note || e.open || e.unclear || e.changes.length; }).reverse().slice(0, 150);
}

/* ============================== מפתחות (מתפריט הגיליון) ============================== */

/** יוצר מפתח אישי לכל מי שאין לו. לא נוגע במפתחות קיימים. */
function wsGenerateKeys() {
  wsGuard_();
  wsEnsureSheets_();
  var sheet = wsSheet_(WS_CFG.SHEET_PEOPLE);
  var col = wsEnsureKeyColumn_(sheet);
  var made = 0;
  wsRows_(sheet).forEach(function (r) {
    if (!String(r['שם'] || '').trim() || String(r[WS_CFG.KEY_HEADER] || '').trim()) return;
    sheet.getRange(r._row, col).setValue(waNewKey_());
    made++;
  });
  wsToast_(made ? 'נוצרו ' + made + ' קישורים אישיים. הם יישלחו אוטומטית במייל השבועי.' : 'לכולם כבר יש קישור אישי.');
  return made;
}

/** מחליף את המפתח של אדם אחד (למשל אם הקישור הועבר למישהו אחר). הקישור הישן מפסיק לעבוד מיד. */
function wsRotateKey(name) {
  wsGuard_();
  var sheet = wsSheet_(WS_CFG.SHEET_PEOPLE);
  var col = wsEnsureKeyColumn_(sheet);
  var row = wsRows_(sheet).filter(function (r) { return String(r['שם'] || '').trim() === String(name).trim(); })[0];
  if (!row) throw new Error('לא נמצא "' + name + '" בלשונית "אנשים"');
  sheet.getRange(row._row, col).setValue(waNewKey_());
  return true;
}

function wsRotateKeyPrompt() {
  wsGuard_();
  var ui = SpreadsheetApp.getUi();
  var res = ui.prompt('החלפת קישור אישי', 'שם האדם בדיוק כמו בלשונית "אנשים":', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  var name = res.getResponseText().trim();
  try {
    wsRotateKey(name);
    ui.alert('הקישור של ' + name + ' הוחלף. הקישור הישן כבר לא עובד, והחדש יישלח במייל השבועי הבא.');
  } catch (err) {
    ui.alert(String(err.message || err));
  }
}

/**
 * שליחת הקישור האישי לאפליקציה במייל, לאדם עצמו בלבד (לכתובת שלו בלשונית "אנשים").
 * פעולה ידנית ומכוונת מהתפריט, ולכן היא לא מנותבת ל-TEST_EMAIL גם במצב בדיקה:
 * הקישור שקול לסיסמה, ולא נשלח לאף אחד אחר. ביומן נרשם שנשלח, בלי הקישור עצמו.
 */
function wsSendAppLink(name) {
  wsGuard_();
  name = String(name || '').trim();
  var p = wsReadPeople_()[name];
  if (!p) throw new Error('לא נמצא "' + name + '" בלשונית "אנשים" (השם צריך להיות בדיוק כמו שם)');
  if (!p.active) throw new Error(name + ' מסומן "פעיל = לא", ולכן הקישור לא יעבוד. קודם מסמנים "פעיל = כן".');
  if (!p.email) throw new Error('ל' + name + ' אין מייל בלשונית "אנשים"');
  if (!p.key) throw new Error('ל' + name + ' אין עדיין קישור אישי. הריצו "צור קישורים אישיים לאפליקציה".');
  var url = wsPersonalUrl_(p);
  if (!url) throw new Error('חסרה כתובת האפליקציה (APP_URL ב-Script Properties)');
  var first = name.split(' ')[0];
  GmailApp.sendEmail(p.email, 'הקישור האישי שלך לאפליקציית המשימות של הלשכה', wsBuildLinkPlain_(first, url),
    { htmlBody: wsBuildLinkHtml_(first, url), name: WS_CFG.SENDER_NAME, inlineImages: wsLogoInline_() });
  wsLog_([new Date(), '', name, 'קישור לאפליקציה', '', 'נשלח ל-' + p.email, 'תפריט הגיליון', '', 'קישור נשלח']);
  return p.email;
}

function wsSendAppLinkPrompt() {
  wsGuard_();
  var ui = SpreadsheetApp.getUi();
  var res = ui.prompt('שליחת קישור אישי לאפליקציה', 'שם האדם בדיוק כמו בלשונית "אנשים".\nכדאי לשלוח קודם לעצמך כדי לראות איך המייל נראה.', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  var name = res.getResponseText().trim();
  var p = wsReadPeople_()[name];
  if (p && p.email && ui.alert('אישור שליחה', 'לשלוח ל' + name + ' את הקישור האישי שלו לכתובת ' + p.email + '?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  try {
    ui.alert('נשלח ל-' + wsSendAppLink(name) + '.');
  } catch (err) {
    ui.alert(String(err.message || err));
  }
}

/** חברי הלשכה הפעילים (מחלקה או תפקיד "לשכה"), לפי סדר הלשונית "אנשים". */
function wsOfficeMembers_() {
  var people = wsReadPeople_();
  return Object.keys(people).filter(function (n) { return people[n].active && waIsOffice_(people[n]); })
    .sort(function (a, b) { return people[a].row - people[b].row; });
}

/** שולח לכל חבר לשכה פעיל את הקישור האישי שלו. כישלון אצל אחד לא עוצר את השאר. */
function wsSendAppLinksToOffice() {
  wsGuard_();
  var res = { sent: [], failed: [] };
  wsOfficeMembers_().forEach(function (name) {
    try { res.sent.push(name + ' (' + wsSendAppLink(name) + ')'); }
    catch (err) { res.failed.push(name + ': ' + String(err.message || err)); }
  });
  return res;
}

function wsSendAppLinksToOfficePrompt() {
  wsGuard_();
  var ui = SpreadsheetApp.getUi();
  var people = wsReadPeople_();
  var names = wsOfficeMembers_();
  if (!names.length) { ui.alert('לא נמצאו חברי לשכה פעילים בלשונית "אנשים" (מחלקה = לשכה, פעיל = כן).'); return; }
  var list = names.map(function (n) { return '• ' + n + ' – ' + (people[n].email || 'אין מייל'); }).join('\n');
  if (ui.alert('שליחת קישור אישי לכל חברי הלשכה', 'כל אחד יקבל רק את הקישור שלו, לכתובת שלו:\n\n' + list + '\n\nלשלוח עכשיו?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  var r = wsSendAppLinksToOffice();
  ui.alert('נשלח ל-' + r.sent.length + ' מתוך ' + names.length + ':\n' + r.sent.join('\n') +
    (r.failed.length ? '\n\nלא נשלח:\n' + r.failed.join('\n') : ''));
}

function wsBuildLinkHtml_(first, url) {
  var c = WS_COLORS;
  return wsShell_('האפליקציה של הלשכה',
    '<p style="margin:0 0 12px">שלום ' + wsEsc_(first) + ',</p>' +
    '<p style="margin:0 0 12px">זה הקישור האישי שלך לאפליקציית המשימות והפרויקטים של הלשכה. רואים בה את כל המשימות והפרויקטים, מעדכנים סטטוס בלחיצה, ופותחים משימה חדשה.</p>' +
    '<table role="presentation" cellpadding="0" cellspacing="0" style="margin:4px 0 16px"><tr><td style="background:' + c.navy + ';border-radius:12px">' +
    '<a href="' + wsEsc_(url) + '" style="display:inline-block;padding:14px 28px;color:#ffffff;text-decoration:none;font-weight:bold;font-size:17px">פתיחת האפליקציה</a></td></tr></table>' +
    '<div style="background:' + c.bg + ';border-radius:10px;padding:14px 16px;margin-top:8px">' +
    '<div style="font-weight:bold;margin-bottom:6px">📲 בטלפון:</div>' +
    '<div>פותחים את המייל הזה <b>בטלפון</b> ולוחצים על הכפתור. האפליקציה עצמה תראה לך, ב-3 צעדים עם תמונות, איך לשים אותה במסך הבית.</div>' +
    '<div style="margin-top:8px;color:' + c.muted + ';font-size:14px">במחשב: פותחים ושומרים כסימנייה.</div></div>' +
    '<p style="margin:16px 0 0;font-size:14px;color:' + c.muted + '">🔒 הקישור אישי ושקול לסיסמה: לא להעביר אותו לאף אחד. אם הוא הגיע למישהו אחר, פנו ללשכה ונחליף אותו.</p>',
    'נשלח מלשכת ראש המועצה');
}

function wsBuildLinkPlain_(first, url) {
  return 'שלום ' + first + ',\n\nזה הקישור האישי שלך לאפליקציית המשימות והפרויקטים של הלשכה:\n' + url +
    '\n\nפותחים את הקישור בטלפון, והאפליקציה תראה איך לשים אותה במסך הבית.' +
    '\n\nהקישור אישי ושקול לסיסמה: לא להעביר אותו לאף אחד.';
}

/* ============================== עזרים פנימיים ============================== */

function waNewKey_() {
  return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
}

/** מוצא אדם לפי מפתח. מפתח חסר / קצר / לא מוכר / אדם לא פעיל -> שגיאה עם הקוד KEY. */
function waPersonByKey_(k) {
  k = String(k || '').trim();
  if (k.length < 20) throw new Error('KEY');
  var people = wsReadPeople_();
  var names = Object.keys(people);
  for (var i = 0; i < names.length; i++) {
    var p = people[names[i]];
    if (p.key && p.key === k) {
      if (!p.active) throw new Error('KEY');
      return { name: names[i], email: p.email, role: p.role || '', dept: String(p.dept || '').trim(), create: p.create || '' };
    }
  }
  throw new Error('KEY');
}

/**
 * "לשכה" = מחלקה "לשכה" בלשונית "אנשים" (ראש המועצה, סגן, מנכ"ל, מנהלת הלשכה, המזכירה וכו'): רואים הכול.
 * תאימות לאחור: גם "תפקיד" = "לשכה" (כך זה הוגדר עד 3.12.2026).
 */
function waIsOffice_(person) {
  return !!person && (String(person.dept || '').trim() === WS_ROLE_OFFICE || String(person.role || '').trim() === WS_ROLE_OFFICE);
}

/** מי רשאי לפתוח מהאפליקציה: לשכה = הכול; אחרים לפי עמודה "פתיחה" ("משימות" / "משימות ופרויקטים"). */
function waCanCreate_(person) {
  if (waIsOffice_(person)) return { task: true, project: true };
  var c = String(person && person.create || '').trim();
  return { task: c === 'משימות' || c === 'משימות ופרויקטים', project: c === 'משימות ופרויקטים' };
}

/** רשימות בחירה מלשונית "רשימות" (סוג פרויקט, שכונה). עמודה חסרה = ברירת מחדל. */
function waReadLists_() {
  var out = { projectTypes: ['חומש', 'שוטף'], hoods: [], deps: [], projectStatuses: WA_PROJECT_STATUSES.slice() };
  var sh = SpreadsheetApp.getActive().getSheetByName('רשימות');
  if (!sh || sh.getLastRow() < 2) return out;
  var head = wsHeaderMap_(sh);
  var col = function (h) {
    if (!head[h]) return [];
    return sh.getRange(2, head[h], sh.getLastRow() - 1, 1).getValues()
      .map(function (r) { return String(r[0]).trim(); }).filter(String);
  };
  var types = col('סוג פרויקט');
  if (types.length) out.projectTypes = types;
  out.hoods = col('שכונה');
  out.deps = col('אגף');
  var st = col('סטטוס פרויקט');
  if (st.length) out.projectStatuses = st;
  return out;
}

/** מוסיף שורה בסוף הלשונית לפי שמות כותרות. כותרת שלא קיימת בלשונית = מדלגים. */
function waAppendByHeader_(sheet, vals) {
  var headRow = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var row = headRow.map(function (h) { var v = vals[String(h).trim()]; return v === undefined ? '' : v; });
  sheet.appendRow(row);
}

/** כל הפרויקטים, לדשבורד הלשכה. עמודות לפי שם כותרת; עמודה חסרה = ריק. */
function waReadProjects_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(IDS_CFG.SHEET_PROJECTS);
  if (!sh) return [];
  return wsRows_(sh).map(function (r) {
    var s = function (h) { return String(r[h] == null ? '' : r[h]).trim(); };
    return {
      id: s('מזהה'), name: s('שם הפרויקט'), type: s('סוג'), status: s('סטטוס'), owner: s('אחראי'),
      hood: s('שכונה'), dep: s('אגף'), gov: s('משרד ממשלתי'), cost: typeof r['עלות (₪)'] === 'number' ? r['עלות (₪)'] : s('עלות (₪)'),
      priority: wsNormPriority_(r['עדיפות']), notes: s('הערות'),
      fund: WA_FUND_COLS.reduce(function (o, h) { if (h in r) o[h] = typeof r[h] === 'number' ? r[h] : s(h); return o; }, {}),
      fundCalc: ['סה"כ מימון', 'פער מול עלות', 'מקורות מימון'].reduce(function (o, h) { if (h in r) o[h] = typeof r[h] === 'number' ? r[h] : s(h); return o; }, {}),
      row: r._row,
      fileCount: wsCount_(r['קבצים-מונה'])
    };
  }).filter(function (p) { return p.id && p.name; });
}

function waIsOwner_(task, name) {
  return wsSplitOwners_(task.owner).indexOf(name) !== -1;
}

function waIso_(d) {
  return d ? d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2) : '';
}

/** google.script.run לא מעביר אובייקטי Date, ולכן תאריכים יוצאים כמחרוזות. */
function waSerialize_(t) {
  var done = t.status === 'הושלם' || t.doneRaw === 'כן';
  return {
    id: t.id, task: t.task, projectName: t.projectName, status: done ? 'הושלם' : t.status,
    statusDetail: t.statusDetail, due: waIso_(t.due), updated: waIso_(t.updated), done: done,
    owner: t.owner, priority: t.priority || 'רגיל', category: t.category || '', forWho: t.forWho || 'לשכה',
    opened: waIso_(t.opened), projectId: t.projectId || '', fileCount: t.fileCount || 0, source: t.source || '',
    remind: waIso_(t.remind), remindNote: t.remindNote || '', remindBy: t.remindBy || '', remindTo: t.remind ? (t.remindTo || 'קובע') : ''
  };
}


/* ======================= files.gs ======================= */

/**
 * צירוף תמונות וקבצים למשימות ולפרויקטים, מתוך אפליקציית הנייד.
 *
 * אחסון: תיקייה "משימות לשכה - קבצים" ב-Drive של חשבון הלשכה (המזהה נשמר ב-Script Property FILES_ROOT_ID),
 *        ובתוכה תת-תיקייה לכל משימה או פרויקט, בשם המזהה (T-046, P-053). נוצרת בצירוף הראשון.
 * פרטיות: הקבצים לא משותפים עם אף אחד (אין setSharing). האפליקציה מציגה אותם דרך השרת, רק למי שמורשה.
 * הרשאות (לפי המפתח האישי, כמו בשאר האפליקציה):
 *   תפקיד "לשכה": צירוף, צפייה ומחיקה בכל משימה ופרויקט.
 *   אחראי: צירוף וצפייה רק במשימות שהוא אחראי עליהן. בלי פרויקטים ובלי מחיקה.
 * בגיליון: עמודה "קבצים" (קישור לתיקייה) ועמודה מוסתרת "קבצים-מונה" (מספר הקבצים, כדי לא לסרוק את Drive בכל טעינה).
 * מחיקה = העברה לסל המיחזור של Drive (setTrashed), כך שאפשר לשחזר.
 *
 * תלוי ב: weekly_status.gs, webapp.gs, ids.gs.
 */

var WF_CFG = {
  ROOT_NAME: 'משימות לשכה - קבצים',
  ROOT_PROP: 'FILES_ROOT_ID',
  COL_LINK: 'קבצים',
  COL_COUNT: 'קבצים-מונה',
  MAX_BYTES: 10 * 1024 * 1024,
  TYPES: ['image/jpeg', 'image/png', 'image/webp', 'image/heic', 'image/heif', 'application/pdf'],
  THUMB_MAX_BYTES: 3 * 1024 * 1024
};

/* ============================== נקודות כניסה (google.script.run) ============================== */

/** צירוף קובץ. file = { name, mimeType, dataBase64 }. מחזיר את הרשימה המעודכנת של היעד. */
function waUploadFile(k, targetId, file) {
  var person = waPersonByKey_(k);
  var target = wfResolveTarget_(person, targetId);
  file = file || {};
  var mime = String(file.mimeType || '').toLowerCase();
  if (WF_CFG.TYPES.indexOf(mime) === -1) throw new Error('TYPE');
  var b64 = String(file.dataBase64 || '').replace(/^data:[^,]*,/, '');
  if (!b64) throw new Error('EMPTY');
  if (b64.length > Math.ceil(WF_CFG.MAX_BYTES * 4 / 3) + 4) throw new Error('SIZE');
  var bytes = Utilities.base64Decode(b64);
  if (!bytes.length) throw new Error('EMPTY');
  if (bytes.length > WF_CFG.MAX_BYTES) throw new Error('SIZE');
  var name = wfCleanName_(file.name, mime);

  var folder = wfTargetFolder_(target.id, true);
  folder.createFile(Utilities.newBlob(bytes, mime, name));
  var who = person.name + ' (אפליקציה)';
  wfWithLock_(function () {
    wfUpdateSheet_(target, folder);
    wsLog_([new Date(), target.id, target.title, 'קבצים', '', name, who, '', 'צירוף קובץ']);
  });
  return waListFiles(k, target.id);
}

/** רשימת הקבצים של משימה או פרויקט. בפרויקט (לשכה): גם הקבצים של המשימות המשויכות אליו, עם taskId. */
function waListFiles(k, targetId) {
  var person = waPersonByKey_(k);
  var target = wfResolveTarget_(person, targetId);
  var out = wfFilesIn_(wfTargetFolder_(target.id, false), '');
  if (target.kind === 'project') {
    wsReadTasks_().filter(function (t) { return t.projectId === target.id; }).forEach(function (t) {
      out = out.concat(wfFilesIn_(wfTargetFolder_(t.id, false), t.id));
    });
  }
  return out.sort(function (a, b) { return b.created < a.created ? -1 : b.created > a.created ? 1 : 0; });
}

/**
 * תוכן של קובץ לתצוגה: { mimeType, dataBase64 }. opts.size = 'thumb' לתמונה ממוזערת.
 * ההרשאה נבדקת לפי התיקייה שבה הקובץ נמצא בפועל ב-Drive, לא לפי מה שהדף טוען.
 */
function waGetFile(k, fileId, opts) {
  var person = waPersonByKey_(k);
  var file = wfAuthorizedFile_(person, fileId);
  var thumb = opts && opts.size === 'thumb';
  var mime = file.getMimeType();
  var blob = null;
  if (thumb) {
    try { blob = file.getThumbnail(); } catch (e) { blob = null; }
    if (!blob && mime.indexOf('image/') === 0 && file.getSize() <= WF_CFG.THUMB_MAX_BYTES) blob = file.getBlob();
    if (!blob) return { mimeType: mime, dataBase64: '' };
  } else {
    blob = file.getBlob();
  }
  return { mimeType: blob.getContentType() || mime, dataBase64: Utilities.base64Encode(blob.getBytes()), name: file.getName() };
}

/** מחיקה (לסל המיחזור). לשכה בלבד. */
function waDeleteFile(k, fileId) {
  var person = waPersonByKey_(k);
  if (!waIsOffice_(person)) throw new Error('רק הלשכה יכולה למחוק קבצים');
  var file = wfAuthorizedFile_(person, fileId);
  var folderName = wfParentTargetFolder_(file).getName();
  var target = wfResolveTarget_(person, folderName);
  var name = file.getName();
  file.setTrashed(true);
  wfWithLock_(function () {
    wfUpdateSheet_(target, wfTargetFolder_(target.id, false));
    wsLog_([new Date(), target.id, target.title, 'קבצים', name, '', person.name + ' (אפליקציה)', '', 'מחיקת קובץ']);
  });
  return true;
}

/* ============================== עזרים פנימיים ============================== */

/** מזהה יעד (T-/P-) -> { kind, id, title, sheet, row }, אחרי בדיקת הרשאה. */
function wfResolveTarget_(person, targetId) {
  var id = String(targetId || '').trim();
  var office = waIsOffice_(person);
  if (/^T-\d+$/.test(id)) {
    var task = wsReadTasks_().filter(function (t) { return t.id === id; })[0];
    if (!task || (!office && !waIsOwner_(task, person.name))) throw new Error('המשימה לא נמצאה ברשימה שלך');
    return { kind: 'task', id: id, title: task.task, sheet: wsSheet_(WS_CFG.SHEET_TASKS), row: task.row };
  }
  if (/^P-\d+$/.test(id)) {
    if (!office) throw new Error('רק הלשכה יכולה לצרף קבצים לפרויקט');
    var sh = SpreadsheetApp.getActive().getSheetByName(IDS_CFG.SHEET_PROJECTS);
    var row = sh ? wsRows_(sh).filter(function (r) { return String(r['מזהה'] || '').trim() === id; })[0] : null;
    if (!row) throw new Error('הפרויקט לא נמצא');
    return { kind: 'project', id: id, title: String(row['שם הפרויקט'] || ''), sheet: sh, row: row._row };
  }
  throw new Error('יעד לא תקין');
}

/** תיקיית השורש. נוצרת אם חסרה (או אם נמחקה), והמזהה נשמר ב-Script Properties. */
function wfRoot_(create) {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty(WF_CFG.ROOT_PROP);
  if (id) {
    try {
      var f = DriveApp.getFolderById(id);
      if (!f.isTrashed()) return f;
    } catch (e) { /* נמחקה או אין גישה: ניצור חדשה */ }
  }
  if (!create) return null;
  var root = DriveApp.createFolder(WF_CFG.ROOT_NAME);
  props.setProperty(WF_CFG.ROOT_PROP, root.getId());
  return root;
}

/** תת-התיקייה של יעד אחד. create=false מחזיר null אם עוד אין. */
function wfTargetFolder_(targetId, create) {
  var root = wfRoot_(create);
  if (!root) return null;
  var it = root.getFoldersByName(targetId);
  while (it.hasNext()) {
    var f = it.next();
    if (!f.isTrashed()) return f;
  }
  return create ? root.createFolder(targetId) : null;
}

function wfFilesIn_(folder, taskId) {
  if (!folder) return [];
  var out = [];
  var it = folder.getFiles();
  while (it.hasNext()) {
    var f = it.next();
    if (f.isTrashed()) continue;
    out.push({ id: f.getId(), name: f.getName(), mimeType: f.getMimeType(), size: f.getSize(),
      created: waIso_(f.getDateCreated()), taskId: taskId || '' });
  }
  return out;
}

/** התיקייה (T-/P-) שבה הקובץ נמצא בפועל, ושהיא ישירות תחת תיקיית השורש שלנו. אחרת null. */
function wfParentTargetFolder_(file) {
  var root = wfRoot_(false);
  if (!root) return null;
  var rootId = root.getId();
  var parents = file.getParents();
  while (parents.hasNext()) {
    var p = parents.next();
    if (!/^[TP]-\d+$/.test(p.getName())) continue;
    var gp = p.getParents();
    while (gp.hasNext()) { if (gp.next().getId() === rootId) return p; }
  }
  return null;
}

/** הקובץ, רק אם הוא בתיקייה של יעד שהאדם מורשה אליו. אחרת שגיאה, בלי לרמוז אם הקובץ קיים. */
function wfAuthorizedFile_(person, fileId) {
  var file;
  try { file = DriveApp.getFileById(String(fileId || '')); } catch (e) { throw new Error('הקובץ לא נמצא'); }
  if (!file || file.isTrashed()) throw new Error('הקובץ לא נמצא');
  var folder = wfParentTargetFolder_(file);
  if (!folder) throw new Error('הקובץ לא נמצא');
  wfResolveTarget_(person, folder.getName());  // זורק אם אין הרשאה
  return file;
}

/** מעדכן בשורת היעד את הקישור לתיקייה ואת מונה הקבצים. */
function wfUpdateSheet_(target, folder) {
  var sh = target.sheet;
  var head = wsHeaderMap_(sh);
  if (!head[WF_CFG.COL_LINK] || !head[WF_CFG.COL_COUNT]) {
    setupEnsureColumns_(sh, [WF_CFG.COL_LINK, WF_CFG.COL_COUNT]);
    head = wsHeaderMap_(sh);
    try { sh.hideColumns(head[WF_CFG.COL_COUNT]); } catch (e) { /* גיליון מדומה */ }
  }
  var count = wfFilesIn_(folder, '').length;
  /* שורה חדשה יורשת לפעמים עיצוב תאריך מהשורה שמעליה, ואז 1 נשמר כ-31.12.1899. מכריחים עיצוב מספר. */
  var cell = sh.getRange(target.row, head[WF_CFG.COL_COUNT]);
  if (cell.setNumberFormat) cell.setNumberFormat('0');
  cell.setValue(count);
  sh.getRange(target.row, head[WF_CFG.COL_LINK]).setValue(folder && count ? folder.getUrl() : '');
}

function wfWithLock_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20 * 1000)) throw new Error('המערכת עסוקה, נסו שוב בעוד רגע');
  try { return fn(); } finally { lock.releaseLock(); }
}

/** שם קובץ נקי: בלי תווי נתיב ובקרה, עד 80 תווים, עם סיומת שמתאימה לסוג. */
function wfCleanName_(name, mime) {
  var ext = { 'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp', 'image/heic': 'heic', 'image/heif': 'heif', 'application/pdf': 'pdf' }[mime];
  var base = String(name || '').replace(/\.[A-Za-z0-9]{1,5}$/, '').replace(/[\\\/:*?"<>|\u0000-\u001f]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 80);
  if (!base) base = 'קובץ ' + Utilities.formatDate(new Date(), WS_CFG.TZ, 'dd.MM.yyyy HH-mm');
  return base + '.' + ext;
}


/* ======================= meeting.gs ======================= */

/**
 * משימות מסיכום פגישה: קריאת טבלת המשימות שבסוף הסיכום.
 * שתי דרכים: קובץ Word (נפתח כאן, בלי שירותים חיצוניים ובלי הרשאה חדשה),
 * או טבלה שהודבקה באפליקציה (הדפדפן הופך אותה לשורות ותאים ושולח לכאן).
 * בשתיהן ההתאמה לעמודות נעשית באותה פונקציה (mtMapTable_), כדי שהתוצאה תהיה זהה.
 * כאן רק קוראים ומציעים. הכתיבה לגיליון נעשית ב-waCreateTasks, אחרי אישור בכל שורה.
 */

var MT_HEAD = {
  task: ['משימה', 'משימות', 'פעולה', 'פעולות', 'נושא', 'תיאור', 'פירוט', 'החלטה', 'החלטות', 'מה'],
  owner: ['אחראי', 'אחראית', 'אחריות', 'באחריות', 'מבצע', 'גורם מטפל', 'גורם אחראי', 'מי', 'מטפל'],
  due: ['יעד', 'תאריך', 'מועד', 'לו"ז', 'לוז', 'לו״ז', 'עד מתי', 'דד ליין', 'תאריך יעד', 'מועד ביצוע'],
  notes: ['הערות', 'הערה', 'סטטוס', 'מחלקה', 'אגף']
};
var MT_MAX_BYTES = 10 * 1024 * 1024;

/** קובץ Word -> הצעות משימה. payload = { name, mimeType, dataBase64 }. לשכה בלבד. */
function waParseMeetingDoc(k, payload) {
  var person = waPersonByKey_(k);
  if (!waIsOffice_(person)) throw new Error('אין לך הרשאה לייבא משימות. פנו ללשכה.');
  payload = payload || {};
  if (!/\.docx$/i.test(String(payload.name || ''))) throw new Error('צריך קובץ Word (‎.docx). קובץ PDF או ‎.doc ישן: פתחו ב-Word והעתיקו את הטבלה.');
  var bytes = Utilities.base64Decode(String(payload.dataBase64 || ''));
  if (!bytes.length || bytes.length > MT_MAX_BYTES) throw new Error('הקובץ ריק או גדול מ-10MB');
  var parts = Utilities.unzip(Utilities.newBlob(bytes, 'application/zip', 'doc.zip'));
  var xml = '';
  for (var i = 0; i < parts.length; i++) if (parts[i].getName() === 'word/document.xml') xml = parts[i].getDataAsString('UTF-8');
  if (!xml) throw new Error('לא הצלחתי לקרוא את הקובץ. נסו להעתיק את הטבלה ולהדביק.');
  var doc = mtParseDocxXml_(xml);
  var res = mtMapTables_(doc.tables, wsToday_());
  res.title = doc.title; res.date = doc.date;
  return mtMatchOwners_(res);
}

/** טבלה שהודבקה -> הצעות משימה. לשכה בלבד. מקבל טבלה אחת (שורות של תאים) או כמה טבלאות (כשהודבק יותר מטבלה אחת). */
function waMapMeetingTable(k, tables) {
  var person = waPersonByKey_(k);
  if (!waIsOffice_(person)) throw new Error('אין לך הרשאה לייבא משימות. פנו ללשכה.');
  if (!tables || !tables.length) throw new Error('לא נמצאה טבלה בהדבקה');
  if (!Array.isArray(tables[0]) || !Array.isArray(tables[0][0])) tables = [tables];
  var clean = tables.slice(0, 10).map(function (rows) {
    return (rows || []).slice(0, 300).map(function (r) {
      return (Array.isArray(r) ? r : []).slice(0, 20).map(function (c) { return String(c == null ? '' : c).slice(0, 1000); });
    });
  });
  return mtMatchOwners_(mtMapTables_(clean, wsToday_()));
}

/* ============================== עזרים ============================== */

/** document.xml של Word -> { tables: [[[תא, ...], ...], ...], title, date }. */
function mtParseDocxXml_(xml) {
  var text = function (frag) {
    var out = '', re = /<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>|<w:tab\/>|<w:br\/>|<\/w:p>/g, m;
    while ((m = re.exec(frag))) out += m[1] !== undefined ? m[1] : m[0] === '<w:tab/>' ? ' ' : '\n';
    return out.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&')
      .replace(/[ \t]+/g, ' ').replace(/ *\n */g, '\n').replace(/\n+/g, '\n').trim();
  };
  var tables = [];
  var body = xml.replace(/<w:tbl>[\s\S]*?<\/w:tbl>/g, function (tbl) {
    var rows = [];
    (tbl.match(/<w:tr[ >][\s\S]*?<\/w:tr>/g) || []).forEach(function (tr) {
      rows.push((tr.match(/<w:tc>[\s\S]*?<\/w:tc>/g) || []).map(text));
    });
    tables.push(rows);
    return '';
  });
  var paras = text(body).split('\n').filter(function (p) { return p.trim(); }).slice(0, 15);
  var date = '';
  for (var i = 0; i < paras.length && !date; i++) {
    var m = /(\d{1,2})[./](\d{1,2})[./](\d{2,4})/.exec(paras[i]);
    if (m) date = mtIso_(+m[3] < 100 ? 2000 + +m[3] : +m[3], +m[2], +m[1]);
  }
  return { tables: tables, title: (paras[0] || '').slice(0, 100), date: date };
}

/** איזו עמודה היא מה, לפי שורת הכותרות. מחזיר null אם אין גם "משימה" וגם עוד שדה. */
function mtHeaderMap_(row) {
  var norm = function (s) { return String(s || '').replace(/[:*#\s]+/g, ' ').trim(); };
  var map = {};
  row.forEach(function (cell, i) {
    var c = norm(cell);
    if (!c || c.length > 30) return;
    Object.keys(MT_HEAD).forEach(function (f) {
      if (map[f] !== undefined) return;
      if (MT_HEAD[f].some(function (h) { return c === h || c.indexOf(h) === 0 || (h.length > 2 && c.indexOf(h) !== -1); })) map[f] = i;
    });
  });
  if (map.task === undefined || (map.owner === undefined && map.due === undefined)) return null;
  /* אותה עמודה לא יכולה להיות גם משימה וגם אחראי ("משימה ואחראי") */
  if (map.owner === map.task) delete map.owner;
  if (map.due === map.task) delete map.due;
  return map;
}

/** כל הטבלאות שיש להן כותרות של טבלת משימות -> { rows, headers, found }. */
function mtMapTables_(tables, today) {
  var out = [], headers = null;
  (tables || []).forEach(function (rows) {
    var h = null, start = 0;
    for (var i = 0; i < Math.min(3, rows.length) && !h; i++) { h = mtHeaderMap_(rows[i]); start = i + 1; }
    if (!h) return;
    headers = headers || h;
    rows.slice(start).forEach(function (r) {
      var cell = function (f) { return h[f] === undefined ? '' : String(r[h[f]] || '').replace(/\s+/g, ' ').trim(); };
      var task = cell('task');
      if (!task || /^\d+[.)]?$/.test(task)) return;
      var dueRaw = cell('due');
      out.push({ task: task.slice(0, 500), ownerRaw: cell('owner'), dueRaw: dueRaw, due: mtDate_(dueRaw, today), notes: cell('notes') });
    });
  });
  return { rows: out, found: !!headers };
}

/** "12.12", "12/12/26", "עד 12.12.2026" -> "2026-12-12". בלי שנה: השנה הנוכחית, ואם יצא יותר מחודשיים אחורה - השנה הבאה. */
function mtDate_(raw, today) {
  var m = /(\d{1,2})[./-](\d{1,2})(?:[./-](\d{2,4}))?/.exec(String(raw || ''));
  if (!m) return '';
  var d = +m[1], mo = +m[2], y = m[3] ? (+m[3] < 100 ? 2000 + +m[3] : +m[3]) : today.getFullYear();
  if (mo < 1 || mo > 12 || d < 1 || d > 31) return '';
  if (!m[3] && new Date(y, mo - 1, d) < new Date(today.getFullYear(), today.getMonth() - 2, today.getDate())) y++;
  return mtIso_(y, mo, d);
}
function mtIso_(y, m, d) { return y + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2); }

/** "תמי" / "תמי ועינב" / "תומר (הנדסה)" -> שם מלא מלשונית "אנשים", רק כשההתאמה חד-משמעית. אחרת ריק, והלשכה בוחרת. */
function mtMatchOwners_(res) {
  var names = Object.keys(wsReadPeople_());
  res.rows.forEach(function (r) { r.owner = mtMatchOwner_(r.ownerRaw, names); });
  return res;
}
function mtMatchOwner_(raw, names) {
  var parts = String(raw || '').split(/\s*(?:,|\/|\+|&| ו(?=[א-ת])|\n)\s*/).map(function (p) { return p.replace(/\(.*?\)/g, '').trim(); }).filter(String);
  for (var i = 0; i < parts.length; i++) {
    var p = parts[i];
    if (names.indexOf(p) !== -1) return p;
    var hit = names.filter(function (n) { return n.split(' ')[0] === p.split(' ')[0]; });
    if (hit.length === 1) return hit[0];
  }
  return '';
}


/* ======================= setup.gs ======================= */

/**
 * התקנה ראשונה של גיליון "משימות לשכה": פעולה אחת מהתפריט שעושה הכול.
 *
 *   1. אזור זמן ירושלים לגיליון.
 *   2. עיצוב: כותרות, רוחב עמודות, גלישת טקסט, עמודות תאריך.
 *   3. רשימות נפתחות (סטטוס, בוצע, מזהה פרויקט, אחראי, סוג וסטטוס פרויקט). אזהרה ולא חסימה.
 *   4. צבעים: שורה ירוקה כשבוצע, שורה אדומה כשתאריך היעד עבר והמשימה פתוחה.
 *   5. לשוניות המערכת ("יומן עדכונים", "מעקב שליחות"), קישורים אישיים, ותזמונים.
 *
 * אפשר להריץ שוב בלי נזק: לא מוחק נתונים, רק מעצב מחדש ומתקין מחדש את התזמונים.
 * תלוי ב: weekly_status.gs, ids.gs, webapp.gs.
 */

var SETUP_COLORS = { header: '#17663a', headerText: '#ffffff', done: '#e5f4e4', late: '#fbe8e4', lateText: '#b42318' };

function wsSetupAll() {
  wsGuard_();
  var ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(WS_CFG.TZ);

  // דשבורד הלשכה: עמודות חדשות נוספות בסוף, רק אם חסרות. לא נוגעים בנתונים קיימים.
  setupEnsureColumns_(ss.getSheetByName(WS_CFG.SHEET_TASKS), [WS_CFG.COL.priority, WS_CFG.COL.category, WS_CFG.COL.forWho]);
  setupEnsureColumns_(ss.getSheetByName(WS_CFG.SHEET_TASKS), [WS_CFG.COL.remind, WS_CFG.COL.remindNote, WS_CFG.COL.remindBy, WS_CFG.COL.remindTo]);
  setupEnsureColumns_(ss.getSheetByName(IDS_CFG.SHEET_PROJECTS), ['עדיפות']);
  setupEnsureColumns_(ss.getSheetByName(WS_CFG.SHEET_PEOPLE), ['תפקיד', 'פתיחה']);
  // צירוף קבצים (files.gs): קישור לתיקייה ב-Drive, ומונה מוסתר
  [ss.getSheetByName(WS_CFG.SHEET_TASKS), ss.getSheetByName(IDS_CFG.SHEET_PROJECTS)].forEach(function (sh) {
    if (!sh) return;
    setupEnsureColumns_(sh, ['קבצים', 'קבצים-מונה']);
    var hc = wsHeaderMap_(sh)['קבצים-מונה'];
    if (hc) { try { sh.hideColumns(hc); } catch (e) { /* גיליון מדומה */ } }
  });

  setupTasksSheet_(ss);
  setupProjectsSheet_(ss);
  setupSimpleSheet_(ss.getSheetByName(WS_CFG.SHEET_PEOPLE), [140, 230, 200, 120, 70]);
  setupSimpleSheet_(ss.getSheetByName('רשימות'), null);
  setupPeopleValidation_(ss);

  var stray = ss.getSheetByName('גיליון1') || ss.getSheetByName('Sheet1');
  if (stray && ss.getSheets().length > 1 && stray.getLastRow() === 0) ss.deleteSheet(stray);

  wsInstallTriggers();   // כולל wsEnsureSheets_ ומצב בדיקה פעיל כברירת מחדל
  wsGenerateKeys();
  wsRefreshDashboards();
  SpreadsheetApp.getUi().alert('ההתקנה הסתיימה',
    'הגיליון מעוצב, התזמונים מותקנים ומצב בדיקה פעיל: כל המיילים יגיעו רק אלייך.\n\n' +
    'השלב הבא: פריסה כאפליקציית ווב (ההוראות בקובץ README), ואז "שלח עכשיו את המיילים השבועיים" לבדיקה.',
    SpreadsheetApp.getUi().ButtonSet.OK);
}

/* ============================== לשונית משימות ============================== */

function setupTasksSheet_(ss) {
  var sh = ss.getSheetByName(WS_CFG.SHEET_TASKS);
  if (!sh) throw new Error('חסרה לשונית "' + WS_CFG.SHEET_TASKS + '"');
  var head = wsHeaderMap_(sh);
  var rows = Math.max(sh.getMaxRows() - 1, 1);
  setupHeader_(sh);

  var widths = { 'מזהה': 70, 'משימה': 360, 'מזהה פרויקט': 95, 'שם הפרויקט': 200, 'אחראי': 130, 'סטטוס': 95, 'בוצע': 60,
    'פירוט סטטוס': 240, 'תאריך יעד': 95, 'הערות': 220, 'מקור': 150, 'תאריך פתיחה': 95, 'עודכן': 95 };
  Object.keys(widths).forEach(function (h) { if (head[h]) sh.setColumnWidth(head[h], widths[h]); });
  ['משימה', 'פירוט סטטוס', 'הערות', 'שם הפרויקט'].forEach(function (h) {
    if (head[h]) sh.getRange(2, head[h], rows, 1).setWrap(true);
  });
  sh.getRange(2, 1, rows, sh.getMaxColumns()).setVerticalAlignment('top');

  ['תאריך יעד', 'תאריך פתיחה', 'עודכן', WS_CFG.COL.remind].forEach(function (h) { if (head[h]) setupDateColumn_(sh, head[h], rows); });

  setupList_(sh, head['סטטוס'], rows, WS_VALID_STATUSES);
  setupList_(sh, head[WS_CFG.COL.priority], rows, WS_PRIORITIES);
  setupList_(sh, head[WS_CFG.COL.category], rows, WS_CATEGORIES);
  setupList_(sh, head[WS_CFG.COL.forWho], rows, WS_FOR);
  ['עדיפות', 'סוג', 'עבור'].forEach(function (h) { if (head[h]) sh.setColumnWidth(head[h], h === 'סוג' ? 150 : 85); });
  setupList_(sh, head['בוצע'], rows, ['כן', 'לא']);
  var lists = ss.getSheetByName('רשימות');
  var projects = ss.getSheetByName(IDS_CFG.SHEET_PROJECTS);
  if (head['מזהה פרויקט'] && projects) setupRangeList_(sh, head['מזהה פרויקט'], rows, projects.getRange('A2:A'));
  if (head['אחראי']) setupRangeList_(sh, head['אחראי'], rows, ss.getSheetByName(WS_CFG.SHEET_PEOPLE).getRange('A2:A'));

  // צבעים לפי מצב השורה. הכלל הראשון קובע, ולכן "בוצע" לפני "באיחור".
  var last = String.fromCharCode(64 + Math.min(sh.getMaxColumns(), 26));
  var range = sh.getRange('A2:' + last + (rows + 1));
  var doneCol = setupColLetter_(head['בוצע']), statusCol = setupColLetter_(head['סטטוס']), dueCol = setupColLetter_(head['תאריך יעד']);
  // צבע לתא העדיפות קודם (הכלל הראשון קובע), ואחר כך צבע השורה
  var rules = setupPriorityRules_(sh, head[WS_CFG.COL.priority], rows).concat([
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$' + doneCol + '2="כן"').setBackground(SETUP_COLORS.done).setRanges([range]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND(ISNUMBER($' + dueCol + '2),$' + dueCol + '2<TODAY(),$' + doneCol + '2<>"כן",$' + statusCol + '2<>"בוטל")')
      .setBackground(SETUP_COLORS.late).setFontColor(SETUP_COLORS.lateText).setRanges([range]).build()
  ]);
  sh.setConditionalFormatRules(rules);
  if (lists) lists.hideSheet();
}

/* ============================== לשונית פרויקטים ============================== */

function setupProjectsSheet_(ss) {
  var sh = ss.getSheetByName(IDS_CFG.SHEET_PROJECTS);
  if (!sh) return;
  var head = wsHeaderMap_(sh);
  var rows = Math.max(sh.getMaxRows() - 1, 1);
  setupHeader_(sh);
  if (head['שם הפרויקט']) sh.setColumnWidth(head['שם הפרויקט'], 280);
  if (head['הערות']) sh.setColumnWidth(head['הערות'], 220);
  Object.keys(head).forEach(function (h) {
    if (h.indexOf('מימון') === 0 || h === 'עלות (₪)' || h === 'סה"כ מימון' || h === 'פער מול עלות') {
      sh.getRange(2, head[h], rows, 1).setNumberFormat('#,##0 ₪');
    }
  });
  var lists = ss.getSheetByName('רשימות');
  if (lists) {
    var lh = wsHeaderMap_(lists);
    var col = function (name) { return lh[name] ? lists.getRange(2, lh[name], lists.getMaxRows() - 1, 1) : null; };
    if (head['סוג'] && col('סוג פרויקט')) setupRangeList_(sh, head['סוג'], rows, col('סוג פרויקט'));
    if (head['סטטוס'] && col('סטטוס פרויקט')) setupRangeList_(sh, head['סטטוס'], rows, col('סטטוס פרויקט'));
    if (head['שכונה'] && col('שכונה')) setupRangeList_(sh, head['שכונה'], rows, col('שכונה'));
    if (head['אגף'] && col('אגף')) setupRangeList_(sh, head['אגף'], rows, col('אגף'));
  }
  if (head['אחראי']) setupRangeList_(sh, head['אחראי'], rows, ss.getSheetByName(WS_CFG.SHEET_PEOPLE).getRange('A2:A'));
  if (head['עדיפות']) {
    setupList_(sh, head['עדיפות'], rows, WS_PRIORITIES);
    sh.setConditionalFormatRules(setupPriorityRules_(sh, head['עדיפות'], rows));
  }
}

/* ============================== לשונית אנשים ============================== */

function setupPeopleValidation_(ss) {
  var sh = ss.getSheetByName(WS_CFG.SHEET_PEOPLE);
  if (!sh) return;
  var head = wsHeaderMap_(sh);
  var rows = Math.max(sh.getMaxRows() - 1, 1);
  setupList_(sh, head['מקבל דוח הסלמה'], rows, ['כן', 'לא']);
  setupList_(sh, head['פעיל'], rows, ['כן', 'לא']);
  // "תפקיד" = טקסט חופשי (שם התפקיד). הרשאת "לשכה" נקבעת לפי "מחלקה" = לשכה.
  if (head['תפקיד']) { try { sh.getRange(2, head['תפקיד'], rows, 1).clearDataValidations(); } catch (e) { /* גיליון מדומה */ } }
  if (head['פתיחה']) setupList_(sh, head['פתיחה'], rows, ['משימות', 'משימות ופרויקטים']);
}

/* ============================== עזרים ============================== */

/** מוסיף בסוף הלשונית כותרות שחסרות (בלי לגעת בעמודות קיימות). מחזיר כמה נוספו. */
function setupEnsureColumns_(sh, names) {
  if (!sh) return 0;
  var head = wsHeaderMap_(sh);
  var missing = names.filter(function (n) { return !head[n]; });
  if (!missing.length) return 0;
  var last = sh.getLastColumn();
  var need = last + missing.length - sh.getMaxColumns();
  if (need > 0) sh.insertColumnsAfter(sh.getMaxColumns(), need);
  sh.getRange(1, last + 1, 1, missing.length).setValues([missing]);
  return missing.length;
}

/** צבע לתא העדיפות בלבד: דחוף אדום בהיר, גבוה כתום בהיר. */
function setupPriorityRules_(sh, col, rows) {
  if (!col) return [];
  var r = sh.getRange(2, col, rows, 1);
  return [
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('דחוף').setBackground('#fbe8e4').setFontColor('#b42318').setBold(true).setRanges([r]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('גבוה').setBackground('#fdf0dc').setFontColor('#b54708').setBold(true).setRanges([r]).build()
  ];
}

function setupSimpleSheet_(sh, widths) {
  if (!sh) return;
  setupHeader_(sh);
  if (widths) widths.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
}

function setupHeader_(sh) {
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, sh.getMaxColumns())
    .setFontWeight('bold').setBackground(SETUP_COLORS.header).setFontColor(SETUP_COLORS.headerText)
    .setVerticalAlignment('middle').setWrap(true);
  sh.setRowHeight(1, 34);
}

/** עמודת תאריך: ממיר טקסט בפורמט 2026-11-30 לתאריך אמיתי ומציג dd.mm.yyyy. טקסט אחר ("עד סוף אוגוסט") נשאר. */
function setupDateColumn_(sh, col, rows) {
  var r = sh.getRange(2, col, rows, 1);
  var vals = r.getValues();
  var changed = false;
  for (var i = 0; i < vals.length; i++) {
    var m = typeof vals[i][0] === 'string' && vals[i][0].match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (m) { vals[i][0] = new Date(+m[1], +m[2] - 1, +m[3]); changed = true; }
  }
  if (changed) r.setValues(vals);
  r.setNumberFormat('dd.mm.yyyy');
}

function setupList_(sh, col, rows, values) {
  if (!col) return;
  sh.getRange(2, col, rows, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(values, true).setAllowInvalid(true).build());
}

function setupRangeList_(sh, col, rows, sourceRange) {
  if (!col || !sourceRange) return;
  sh.getRange(2, col, rows, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInRange(sourceRange, true).setAllowInvalid(true).build());
}

function setupColLetter_(n) {
  var s = '';
  while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}


/* ======================= logo.gs ======================= */

/**
 * הלוגו העגול של המועצה (96x96 PNG), מוטמע בכותרת המיילים כתמונה פנימית (cid:councilLogo).
 * מקור: assets/council-logo-round.png בריפו. לא לערוך ידנית.
 */
var WS_LOGO_PNG_B64 = 'iVBORw0KGgoAAAANSUhEUgAAAGAAAABgCAYAAADimHc4AAABCGlDQ1BJQ0MgUHJvZmlsZQAAeJxjYGA8wQAELAYMDLl5JUVB7k4KEZFRCuwPGBiBEAwSk4sLGHADoKpv1yBqL+viUYcLcKakFicD6Q9ArFIEtBxopAiQLZIOYWuA2EkQtg2IXV5SUAJkB4DYRSFBzkB2CpCtkY7ETkJiJxcUgdT3ANk2uTmlyQh3M/Ck5oUGA2kOIJZhKGYIYnBncAL5H6IkfxEDg8VXBgbmCQixpJkMDNtbGRgkbiHEVBYwMPC3MDBsO48QQ4RJQWJRIliIBYiZ0tIYGD4tZ2DgjWRgEL7AwMAVDQsIHG5TALvNnSEfCNMZchhSgSKeDHkMyQx6QJYRgwGDIYMZAKbWPz9HbOBQAAAyU0lEQVR42u29d3xUVf4+/pxz7tT0Su8dBARBEUEBRbHranBXBVGwgn3tBVBXd227llVBpNhNkKYCSklAQu8lhB4CCemTMply7z3n/f3jzgwJhKKriJ/f77xelwnJzJ1znncv9xzgrBrE0tLSRWYmaUQkhGD/8x2FYCAikZlJWlp6ugCInU0rZmcD6Onp4GlpgOBMKqr3Rw0J9zcZemXvlp3ax7dMTYxrGhfrSHU6bPF2h3ALwewAICXpui59gYBRWVUdLCmp8Bbm7ik9tHjhhnx4JhcCMMM35AyQisSECVls4sRBEmD0/0UCsLT0dJ6elgbOmDyKQELcVSPf6N2/b9v+7VrGX9AoNaZrUnxU80Yp8Y6kBBc0fno3Nwkor/CjuLQyWFHpO1xUUpOz91DF2pWrD65c8PnEjcDByvDiFZEYnpGBjOHDFQDC//HB0tNJCFEXyRubjH1u1h2fzVo/c+XGg0eKy/zUwJBEZBKRcZqXGfpMvVFc5qfsDQeLPv12/bcPPD9zFHBd06OqimP8+Ezt7NAKvxPw/Cju4qa7p185NWPdV+u3F1QEzePANqSUpimllFIqpRQpRac9lCJSSpGUUoXuESZehChBk2jdtsOeaenrvv7L6KlXAdAAgHMgPZ3E/xlCpKenC8Eja4l57OW598/Pyt1cUhGsi5kpJZmmaYH9ew2lFJmmVFKSGZISIiIqrQjSD5k7tzwy4duxAGIBQHCG9PR08acFfvz48ZyIwjzvevLVeQ9lrtq7X5f11Yop5e+J+UmlxJRS1VVXuiRaunLvgb+/MvcRAG4AICI+fvx4/icDP1ML/zzi4c9v+XH57hxD1uX2Pwj1k0iGlDJsZ8hQRD8u271z5LjP/tbQms7iQSzM9UkdH+s8Y+b678ur9PA6DSktljtbhyIKE8IgIiqv0mnazHXzE7s+3jUsDWdbHBEZaWnpESP7yIuzH1y/9XB1mOPNsxz4kxDCJCJauzXf++AL3z4SNtJpaWeZbTgqnkNTP/5q1WxvyJOUUppKKSIliZRR5zJDyzzLCWGpJpOIyBsgmvTlqnnAJY3PKpWUmUkaAPS64vULFy7ftT+sbkxTKlLyFCs0/xQSYZpShdXSgqzcvJ5D/3GRtfY/mAiZZIF/69ipt27aURiOoAzLwMqj4lyziWTRpyQP/Ztk4Sckq7JJKb2OwP8ZpMFaGxHRhm0FwVsemDaiLgZn3tyGvvjBF2Y+lldQFVH21mylBXz5IpKbLiX1czypLBupLM16XR5N5vo+ZBZ9FoL+z0GEOmtUBwur6IHnZz5RBwt2xsF/8tU548sqg9a8TFOF1YoiIvPgG6SWOYmWu4lWpBBlNyLKbmy9rkglWh5DKkuQuWssKWVaduLPQwRFRGZZpU6PvzznpTNKhLDOf/KVOeMra4yj+j7E+UREZuEnpDI5UXZqCPDk46/sVKLsJkSZIHPfUxb0p7IZZ6FdqKwxI0QIY/M7gm8ZnbHPpT9WbnG+YUY8TAs86T9IMrsp0YpEi9MbAj9yWZKhlrnIrFx+lhlmRUrJ0NWwZIbWbpRX6XTfs+lP/BrDzH+Jqzl48GBz+Nhpf31q7LC3EuPsppRKCB5K9JCy3lj8GbhRDDAHAHUqZQaAgUGCFU4K5YL/2DiHSIFIWfNiPHQxAAQiWb/YwzmTUonEWJv57IPDXk+75+PbBw8ebP4SF/W0Aoq0tHTx0YfXyN6X//P8N1+8eW7HNklMSiXqZtnAGAgAHXwFPFgIcNtpptcJYAJkVoE1HgkmXBHC/BHghwEP6h7UePPgCxSBSMJuiwVjvB7jWIEZY1IqFh/rVB3aN7lu7d6kxelTR+bfnJYucnIyTgkAOw3W5zRhAhi7MWHhsn9uvOLiTi2lVErUTS6HJqSkF2xDPzD9MMDsv6i+QWCgXj+DuzuFJIf/IeCXVGzCtj2TUVy2FgG9AgSCTbiRENsRndrcio6thh9HBKsqZ2GycFnu4SsHvdibKL2MTZjAMHGi+p9UUOagQZwxpj789O/Tr7i4U0sAZn3w6w51GmrnhAiAhUWczjTnSzDGsWXXB5iXeR325s+EXy8DYxycaTClH0Xla7B0zf34MXsUdKMqBD7VqT1zDsAcdknn5v+d8eAMxhhlDhrE/ycbkJ5OYvDgwea9T3817o7h/a8BYFKDgYfFCYxHg2zJAJm/QIUwgCSgxQD21Ig6O7OcL7B9z8fI3vwshHDAaU8EZ7ajsskEbFo0XM4U7D88B4tX3wuldBBRPSKEsDHvvGXAlfc+9dXDgwcPNkPFnV9uA8aPH8/Hjh1EU7+vbffWhFtmtWgSy6VUgnPeMDokwZiA8uWAV2UDIur0pIEJQNaCYvuBNRkNdgb1f1jteKpzsXj1vbDbosAYP87YhglBpOCwx6PEsxkOewIaJ58fuYfFNwxSKma3cdWsSeLg71bYMz5577JyAHzZsmX0i2wAEQnGmJzyzaqFo4f3u0IBkp/MaJMCGIfybgXbfDGY1bBwan3CbCCjFNQ1HTzlRksamDiDqkfg541PYse+qXDakkChBgrGrSWFllUPMqV0uF1NcPPQJbBp0cfZA6UgOYeY/NWqJffe2v+yMJanrYKs+i2Tfxs77aabr+p9BQDJ6OSiFJ4xj+4B1exhwCgF+MmCQwZwO6AXQSXfDJZyfWi1ZyrTa6kWKYM4UroaNuECoFCU7QPjgPQTilb4IBysHg8xQRDcAa/vEEortkQkqd7KGAkA5i3X9rn0lvun3sI5kydSRQ0RgKWlgYhaOe9I6/evuGg7KaUYOx29zCx9zlq/ANlkDCh4xLIHTAtdInRpABQoWAiZcBlYpw/AwM6w7rdeA3o5AsEyMGgQLsAew+HZHkTpRj/cjTUY1QpgFn8xzhD0KDDBIKWOmtqDDco4YwxKKR4XbaM7hl/4GlETd1paw7qVNxDtCsaYemj8v8dcOqBzOwCKMX6aPqE1U84EWKePodq/A2VLABnlgFEGGB7AqACMMihmh2rxNHj3ueBawml7xb+lBEQCLxDAANOnkNrHjdINPjiTNGguhkOLqmGPE4BiOPRTDQLlElwLxZ4nsXEhzOTQgZ3bjHv+3XsZYyozM1OcygYwIgJjPd1LV87KHXxhu2ZKKeL8RAQgWO/nDS4OYFBGKahiMZh3E2BWACIGiOoGJFwG5mwN1oBPfeYIwGBKH2YuuhS1vgJwZodwAZ7tQShJ0FwMlbsDaHVVPPbPqkJSdyfiOzkgA4Bu1uDKAV+iReMhEVtynFOulOKcs8xVe48M6X9HZ6Jsb0iTRISmnks53uJ+c9yL394+4Px2zQFIxrk4GcczxkAgS4UcS1eS4LYUoNHfrKsBz8mycH9E+oGBSEETbqQm9saemr1w2F0w/SbiO9lRkOmDM5EjWG4if2ENGl3gQnRLO4xaApgJt7MRUhLPPWr/GjSLlhQMOL9907HPPTqSMfbf8ZmZ2sTBg80GVdCEQYMkAG3Y4C4P2QRIStWgVg4bnaVrxmLb7o/AQotp0MUEWUCTGXoN/Yywwf3ja9zd2o4CC9klBgZwhoSuDpRu8kOvUWgyMAruZjYYtRKaZkNQr0KHVjfDaU+0uP8Ea2BWhMxsAjRscJcHAdhCGB9vA9LS0wVjjG64a8qQC3u37QqAOD+etOGocdeBr7Ar70tkb34eG3LeDPnP6gR2QTRghPkvt5r024bI4Tk3Su6Lnh0fQK2/GFwIKJ0hpo0d3AZENbHBmSwg/YCmOeAPliE1sTd6dX64XgxwwkjXwpAu6tu+0/WjPh7KGKO0Og1fkU+np6UBAK4bds7oxFgHWcaXNRg11tTmY/W2l+B0JMDlSMK67a9h/+HvTkKE38BlYSEv6RREUEpBKfULiGBJ7/ndn0PPTuPgD5TDML1QJiG1T7SlqkxAkY7aQBFSEnrh8v7TYLfFhrw2dsr7A1AJsQ66dli30XWxrkMAYpwziUa3p/bo0uxKApiUSpwgQEP25ucQCJaDMQ0EBU1zY/2Of8E0ayOp298OfAUwBtNTBFldHiKCqjcfpVTklXMOznm939FJiWbZMcYYBvR6FZf3n4bUxPMAIphmLRR0SKUjytUMfbs9i+sGzUFMVEuL0QhQJCPXib5HSiWIwM7t2uJyd8odjTlnMtxfxK20Q5YgAu6/+8Zh3Ts3i2GA5KJ+yiGsevIKFyCvYAGc9ngQSRAp2IQLnurdOFyyLGLcfjvO55B+L+jvl0I9fSWkv+ZomBriMM555HXdunXYtGlTvd+dOoZhoXkT2ja/FjcM+R7XDViAvuc8h3YtrsdV/ebgpqE/oU+3J6Bp7sj6GGPgTEQuxhhUA2kMLjhjDLJ7l2bRI+++6ioiC/OIFzRhwiCaOBEYcF6r6+0aIzTY/mX9ZteBL8C5qMfjlnpWKCpdi9ZNr/qNnEor0SX9tTBfHg77jhyAAP3JYcBrP0BExwMAKioq8Omnn6JNmzaw2+344osvYLfbccstt8Dj8aC0tBR33nknoqKi6qqESM4gotoi6shizvjoDmiSehGq43WkxJ0LUiqUI2IRvV9eexB7SlagOlCCBHdzdEwdiDhX47CDHjHOYZ/QrjG6sHfr6z8CpoYx1wBigjMJ9I9p0zJpIELqp34Pv+XrB3UPyqtyoAlXyB5YLqiwMzCDw+svDAv1iUEN6/NTkCicaVRkgPVIhepwGZhU4JQApfuhB2zQNA1btmzGihUrsH79ehiGgejoaBARpk6dCk3TEAwG0bdvX/Tr1+941RYObyJzAhgTkaqYYXhhmoHQ/y1fnzEOUwbxw45/YeWBT1FrVFjP2DAg1tEIl7S/G0M7P2LZwzpECBew2rdOuQi4LE5wVgUQ09LSM3jGcMgrbhtxXoe2jVMAqGO9HyvYYvAHy6EbNQA4hIPh8JJqxHdwQvoV7E1wElGniAGPpBtCur0uISj8vjpcZnMnAMOeBCp3A8IBHtcWiG2CLWu2Y83qNdi0dS2ExmG32xAVFQXDMAAAMTExAACHw4EZM2bghx9+QM+ePXHjjTeCAeBCwNy3CSyhMURik3pECHtI4eoYYxySTGiMw69X4ZPVd2Fn0SJEORIRbU+KBHW69GHOtgnI92zByPM/hF1zR4jAOWMAVMd2TZOG3XZzn4VfLF6Slp7BtQdS0lgGgIsvbD8gOd6JkPfDT5q+NwHhDAUpe6vRdGAcmI0Q7WpRR/yOLfMJKKUj6MuD0KJhdzY9DnhLj1q236+Xo7h6M4qqN6DcvxdeowS69IIVSTh4FGKj26LnZZ3Rq/8N2LejGitXZaO88ghiY2JBhHqekK7r2LlzJ2w2G26+6SYQYzDzdgIPDIRq1RF44yeIuOTjiBAJ2EDQhB1+oxqTV47EnrKfEetqDKlMKDKP6nomEOdqjE0Fc0FrFEb1mwyNO4CQkQegkuMdfMAFbQcs/AJLHkhJY9qgQZY6b9cy8YKQG8eOzTyEOdvlSIbTGYeKohJU5hgAGOI7O5B8ngs1JX40bdS/Xn4jLLbSrEHR3ndQfugz6P4DYMyNxOZ/Rase/wEXjhDHCwQMD/aWzseuom9xuGoFaoKlMK1cmOUtsLrWAdAEEB/VCB0vuh7jBqZh9ZJiLM78AU6nHeEA3jLEDDExMaiprkJhURGSo+ww3/ob7KgF27UJ+j9vhf2l7yCErZ5mtIyqAQYGb6AMU1aPwr7yVYhxJEEqoyE5h1QG4pyp2FgwG61398HQLg9DkQRnIoJtmxDWgwaBNE3jEoDWKCW2a7hEfqKw3WGPR0JUV3gbFcCscqJypx9NLmoEf1U1UhLPRbOUARb3Mw4iE4xpqClfgf0b74G/cieEFnJgqApFuydBSS/a9fkcFbW7sbVgBrYf+RweXz4Ys8C1awKOkKdMdcw+i8yJUOUtxgrPZMS4v8AlVz+Ljp3HYurU6ZBSh5ISQV0HEeBwuFBRVYs33noH48aORbu/PwuU7AL0Wmgx5wA2B0AKSkoLBM6hGwE4eAxqlQfvL7sJhbU7EG1PhFTmyWMRUtC4A5WBwuPaDwCgUXJMVwB2TXBdU5LgbDqqSWKCu3k4bj1Z9rBL29tx4PACpJ7vRukWBwyvCVtj4PxzngXndpCSIZHTUHboM+zfMAZQOmxOLeQ7W/exu20oP/gF4ppcj4z9L2JfaS5iXIDggJKAoQC7zbrXsRUqqt8agminldefu+E5XNjxL7h95GhMm5aOZi3aoFXr1mjaKAVxUTY4uA7T70HRzkUoYRJMpcDpaoGY+BZIKitEfHJT8JDzoUiifbcLoeIl3s26DkXeXETZEyDJPE0PmqBFyppHcwIAkJwY1czR6N6mweJJeRoBGDjogpaNUxLtJ9P/Ye+gVdPL0a7F9ThYMReOKBcCegUu6PB3NG98CUiZYFyDAlB88EPkr3sAQmNgmgDV4RrGBEjq0IOAt+Q7XNL9DXQpXY84kQIJA7WoQIF3PQ6WLIIRNOFyCKhj6q/hJXHGIaWBoAlEuYCDlVtx/QWxeDz6XtQU70Dl4e0oWrEZOYV7UOMpge43YBiAlCEPlANCA1zR0WjUsitanTMA5/S/Bh3OHYz9xmpkFDwJn68cLnv8aYNfVyUdo8oZANWkcZJ24ZAerbK+Qp4GAJ3aJ7dMDBngE6b26vT+XNznTSzZUo49NfPQIuEinNfxCZCSYFyD1GshX0hDdeMFoHMEWK2qx8GMCRhBCUd0Etqe8wjgawVj8TLEH9oIvaYQjGlISGiNFu0H4vxOd2KTLwM5BzPg1BgYZyH31ALelCb8hkJsTCzOaXIDmrFL4N9jYP4rb6Bgzyp4Skph6BbAms16FXYBzcHqGiorYjZ92LluLfZsWItGzTrioHs75m15CTbNCYctup6x/V8ysABUYpyTd22b0jIrHIilxMc0Cz8EfbKgkYU8Aqc9AcP6fol9Ta5Bn26PQLAoKGUCAR1y4q2wz1+ADknAPkhUdgSYEZI/JqAHJJLa3oDEpNE4kjULJRtfghE0wMXRaiQVbIfa8j1iklqi/5XPoFWPi7Fox6Pg0oRNs8EwDfgMheT4Rji/2R1IqumNw4u3YP7yf6Ho0G7LfXUADreAM4pHVB8RhXz6ulGqgFIStZVA975DMPTBZ7HOnIdVm2cg2plo1TQaLNL/muRfqAbAgZSE6GaRSDgx3pVy+jS0ynFcuNEo6Xw4HEkWd3CO6kM/wObeCX7XAMAnEaPvh0eVWpEzKRhBiRbnPg9W1QnbPxiDYFUxbFGAw6YB4coUAGZjAOfw+/Kx9bP70X7QA/jLZV9g3vYx8AZqEBeThIs63Yuoyt4o+mYJ5iy7DwWVlYhxAe5YazsIRcqKXk9QtWKhFEVttQmny4W/3Pc8ki/rhpl7XsCR0hzEuFJCXP/7NCnFxVmYawBgd9riT8eoUChfLoQdYEBScnPExzQBZ1ZdxxB7EXvLWDCWAOg18Jd8BFVRbGUoCWjT9w0E93LsnjkCwgHYYzSQNEHHiDeBAKnABYMzTmBv5gdo5fPg2msmYWfxfHSx34ht6Uuxdf5tGF0dRNcYYFqcAwEeTllTxHU+NkHGGAPjHAGfCVMHeg24Af1GjMEu2yp8v/ZuCAhEu1Msif4dh8vliI8QwGHjUSfrnSGQFSSFulJ8eiVKavYhemgyNgbmwLfFA930g3EbbCIKUZpCgiMZsa2fQbPWtUDVdsQmnwvP1iJs/exZuJIAbhNWLuYUyTiSJlzxNhxc8xVaMB2XXvsu3ry7Nw4VFOO2zglo27sZ4POhT14RZpUBUZqVyOIC0DRAszEILiJVz2DAhO5XaN+1LwbcMg5GZ8LsvS+hqCwX0c5kgOF3Bx8A7DbujhAgvOvIiYoWDIDHdxg5RUuQU7QUBVXbUO0vhklBqHBmEFau3hJ5BsY1OLQ4xLqbo2lsF7QLMDRqmoLuI16CZ8tclB/cAAXA5mInrqiF/WppwBVvw+G130I5OAaPfATfvvE8zA7nAqNGATwKLVdtx/WHiqExCX91BWrKj6C85CA8FQXw+U1IZtG7Vdtu6H/TA3D1SsXq4q+xc80SODU3Ylyplsr5ndsiw8GYELAfVxNuyIU6UrkTS3d/gJ3FS1AdKAbjAjbhhE1zwA7XKQISE1Xe3Sir2orN+V8iJroF2qT2R4+0h9GxwkT1mgwU5yyABMHuEvXihGP1tWkaAAf8W5diwNhH4f5oDvbxSrzk9WK/Pw+17Q2oTglwMjsSRAc0EwloTbHoUuFFcP9eVOXuQutu5yOxf0es98zGto0LwIgQ40wCkfqNvJxf6hCFCCAl6Q2pHs4EVuyfhsy9HyE5qiWiHIlH1RIRCPKU36JxJ2zCDQAwgzXYfmAmtvPZaJbSB/2uuhmdLhqBiqyPUZSbCeEAhE1YwVwEfIFgQCLK7kKXa5/Cji59MLLwWyyv3ooibyFg+OrnJ1ioSK4CABQ6NxmI928cj77wY9Ge/+L7rf+B1INwO+NBoYDrTA7OOQGAaVi5DM1qTlK+E33AJhyIsidYybRfwSVU58EGxjjcjgQADEWlm5BRvArNU/th8E33olv+Lchf+A9UlxyCI4ZH2l0CtRLNWvWC4+bX8LRvAz7f+IwFunBCCDu4w3nUuIIhaPoAM4A2Cb0wpvUNGBidhD1bX8Xcoh9BpOC2x4E5XRHV+UcNw0RthADBgF55Mu/H4pLfRjmGF27XouBgMSgu24TPStbinNY34rJ7JiPl5zk4sGIShAPQgxKtuwxB6c0TMGL768gv3QzhSgZzxFtuZoTxFaTuBZREh4QeGN36OgyMSsLhogX4bs/38Jt+C/iQT0/0x+/L5PcHKyMEqKwKlJzpCRCsoofdFg0HGHLyZmFf0TIMvfBxdO/6FXZ//Sjik2JRMfxlXLv2SVT7i2GLahLKQpIVCSsdSvcCwol+Kf1xe4srcK7djoNF8zE790f4pA9RtnhE2R0W8Dh7RlWVvzRCgJKK6kJTWRFagynx35MQIU52O5KgpIG5659Cbutrcc3dHyLK3RadNjyCat8ROF2pFuAkAcMLkEScuzmubHEdbkg9D01VFXYf+RYzS1dAVwaibHGIEc5IwfxsGGFsTQWUerwFEQLs2ufJr6gMIDXRyf+o57NUqC091tUIe/MXYHLpBlzZ7Tk83W4kXtzxHwR8RwDhhNuRhAtSB2BYynno7U6E9OZg+763saIqB2AcblssHCFVc7YAXz+Py3hFVQA5+0vzAUBjAFYs23ywqPQaPTWxqZ2I6PRaoX+fCUoy4XYkwjR9mLn+QVzVcSwy+r2BuQVZ6BrdDD2im0ALFOBg2SIs3bMWlXoF7JobUfaESGXtbN15L4QtP1JUbq5auvWglRcSDIHCD4+UVzxaAKANHSMC4eek+Bnr27f6imzCCbtw4/s9H6JL0ia8d8Ek7DyyGF9uuAdeoxoOWyzctjjEOxtH7Em4svZHD6tNRTuuay6MbVmlryBYPKlQcAbNNJVgjJklZd4dANqwY9ydoFmLmmAZwOjMijRZ/whuw+bixXjih564uuvTuKHnP7Hp8DwUVG2DT/ccjaDZ2bOPEmcCNcFyBM3a48rpAFBUXL0TgG5KJbSsLIvbD+R71gC4JhwohNspujYZCrvmtir8f4j7ZuWhpDJQGyxD+6R+eOji2Sj27kFhVQ4qavMRMGvqtAH88YMxBt30oX3yRfXadMLYHsgvXwMAWVlgCDeKXj5y0uBSj5+I6Kzaz+3Ee1r9uUYIU1nqCdAVt35wGRBqiAaIccZI0fmx2Ru+3te/d5tkKRWFn4K3jJo6bc9ISdNyt+qEbkITVpsIERgXUFJad2Ph7kMGzgWkaVo12VBbCaujjbgQIBXW8yySHuf8aK8REYGkrKfFwp+LFF9Cf2ecQUkFLgQYA6QpEe4GIVJgXICkFTtE2l0ZAxfitCWXgUfsQBjT7A37Kwb0uasdZ8sqFRHTAEZSkWCMVR/IL/+5f+82NwhhdUoczYaefis51xqeYN3HPARvOAfIbUff1OA6+WnY74buzeuoszrzq9v8x20NfU77DdWS9fj/voNl2cCyyhDmMtQbmsUA4Od1B+alXXPejXaNsV8WDVjvJlL4auLj8HkqoQe9kDqhy8BLcNmdD2JFxgyUHtyH3sNuwE+T30erHj2wc2UmNHssrhn3OFp0PQcfP3IPrrh7LErz92PptE8Rk+SENBTa9+2HS+8ch/RXnkR8o2aoOJKP4v2H0fvKKzB4xP2h/BtHdVkxPn3mgZAUMDTpeA6ueehpfPfOy4hLaYTLxzyK5d9MRUVhProNvBxLp0/BiFffhismDlMfH4OL0kZAKYmNP87F5aMfxty3JqJ1z/OwZ8NKGD6FIaPGoPugK07ruYBj0eGck24SW7n+4Ny6mHMAmDhxkGQMmPTJvPnbcgtqCBDq2H3MT6NiBgBVpUWY//50KCmhB6rx/l0PIT9nC/K2rMPyzyeDazYsmToNSz55B7GJqdi0YA6m/f0u6IEAFk2ahvxtm+BwxyAuJRUOdxSMYC0mP/Akti//CSV5e/HZU8/ACARA0osP7xmHA1vWgXEreQfGEZOcCnd8AoRNw+fPvIK1874GKYVPn3wMALBo0ts4uHUD3LFxmPvfaTi0cyukNPDDOxZh8rdvwqLJ74EJjnXffYPZr78ApzsG+dvX44N7bkbQXxvqezp9eJRURARta+7h2s8+njufMQvzYwEUADD161UZIStn/BIjI01rn599G1fT7cka1dZUEhHRbYmCNi+aR19PfIzu6xBFRESPnNuIvnvnZSIiynjtKRrXLYGqy0todAuNln05hQK1XjqUu4WIiKrLS+ivMRrtXJlJiz55hx7umWr9vqKMbksUtHbeN/W+31NSGJnTo72b0tcTHyNvZQXdEg2a9caLdF+HaFo99ysiIhrd0kELJ79Ffm813Zqg0a41P9Piae/RPW0dRET06o0D6KP7/0pERGvmfkm3J4Mqig6HjOov2lzKICL18VerZtXFup52HJ6RAQCYu3jblIrqIAPAf43baQQDUFKiurQYPm8luFAwgkF0vHAwhtz1MIgIpmEiUFsDUgqazRYxqqYuERUXj0WfvIsXh/SENE1sXDAHnJto17sfvBVlIGl1r0k9CC4IKlQ74ELAW1mBh7o1xc9fTw11uCnofh+i4hJwx5v/wrQnXkKPS6/EBdf9FaQUmnbogLwt66yatakQlZAIZZogZXVQGMEA9IA/VJ+wmnQjRp5+kWZgnuog+27h1k/qYl2vIpYxfLgMZSGWrL71op1XDe7aWSlSQpymsmMMhq6j7FAeGCNwIcC5AAPB763GwFtuRq+h11hFECUhhAbT0FGafygCIBGBlIIyDbhj4yA0DVuXfI/mXdvA5nBCD/hD3VRA2eE8BH0KtlA9AAD0gB9KAprDHvJ4FLimwespR+8r0nDpqJXIWb4aeds2oHX383De1Tdh9axvsCJ9OqShkNi4OUxDP1rUD7UoSqlQmp8HJRWE3VGvonXqEqSF4Yp1e3fPm3HvTyGMVYN+xYSsLAHAXJi18z1DggnBT0sGwo8GFezegU8eHQOHW0QaqCA4mNBASkEaeoQropNSkfXlFHz3/gxcePMdcLijoYgDQoBxDpvDAWka2L1mBc694gaACEpKOKJjUHroAF67YRCadWyB1j37RPQxZwzcdvSxVwLgjk3Aoqnv4eHuHZC3aTWK9x3Cd+++igNb1mPlzFnI25KLb//xItJeeAqumFgYwSC4Zo+sKzoxGTkrFmPKo8+gzzVXIzoh+QTPRjdsfIXgZEiwBZk57wMwQhifEFZGRAy4JDpz1Z7DRKRCW/ie1tADfirYs5MK9+aSoQdJSpMK9uSSr7oyvAstKSnpyP7d5PWUU0XRYcrbviW0y65J+Tlbye+toRlP3UtjWmgkTYMK9+RSbXUlKSWpuqyEig/uI93vo/2b11NNRWkkyFFSkqnrdGTfLvLXWLsmF+ftpeqyEqoqK6HDu3ZSwe4cOrwrhzxFhbRy9pf0wf130tbMhVTjKQ/ZEYOqy0up6MAeUlJSSf5+qiwpIq+nnPZuXE96wF9vE9FT2kULO7Uke3chcH6she0pZCe86dxDL8582LDsmnmmA+NVc76kr196nP7MI7zRq2ESjX1h5mN1sW2gNn+8FDDWwrEgc9H2YYM6tzn5dgV1nqCprcGUh0aioqAC93wwGbnZmVj4yZcYNuY2JDZtgTmvv47oBDukacIRlYjrHn0ajdt1xDt3XAu704U2556PndlLwZgNbXr3xU1PvYzty37Ct6+9iW4De2HwnWPx8bgxaNqxHa579AVMeeguNOnYEVePexqfPDwasSlJGP2fGXC4XAAYqkqLMOWRUTACQfztpbfx40dvoeTAISS3aoE7/vUBfv5mGlamz0R0ghOkCNHJTXHTU+PhionFR/f/Dco0wIQI7QMkMOCWWzEgbVRkvadQy4pzzuZn5uZfPeT2rkTrA8wKr+qpn4ZCPcrIAGfssP+z9NVPX9inbXpctF2dzpdKw0DO8h9RuNcPX5UHBbnbsG7Zz+gxsCdISWz4cRkSUgEjAAS9QNmhXDw0/XvsWrUcQS+wYf6PsLsBMwBkz8lCy67dQQSsy1wOTVRi6D2PIjd7OYr2bEK/G2/Fhu+z0OvKAMoO5WHl7Ex0G9ABdqcFJuMMRtCPbYt/RNAHXPeYB7tWZaFgZwF8PqDrwMHwHCnApp9WID7V+s7aakD3eTDy9UnYlrkEoWfyoEIP9+csX4S2vfuhabvOVlrkBDxJROCcqyqvoU3/ZuUzjG3wZWRkCDSwg1WDdxg+nEmlSHz54Z0Z6d+tXwxAEDF5akeIwRUTh6gYAa5psDvdiBECpq6j/00j8UHudryxbh/u+eAjRCcKlOXvhysmBhfceAuCAYGrH3oI/9lShB5Dh8CmCRTt2wWbw4EoIaA5nYhLaYzG7ZpAKRPeygq4Ym1IbdMB1WXF4FygRbdzwRiPuKaMC0QnxsAdZ4crOgbPfbcK5wy5AHabhvJDB3DNg8/i/Z3b8Ma6fbj5hRfgitZwZG8u3HEJeH3NbvxjxRa8tXEf/p4xD1GJGjgHaj3l9fqmGiYAkwC0b+atz8yYNPorpUgMHz68QfxOmOyYMGECERFr3uvJB/r0aL2lV7em9rpJuhOLngz54FZ1SkkJZRhwRkWjeaduVqzQ5yIA1vs0mx1Odwx0Q8IVHYe45EaISUyBaUpIaVg+upSQugGb3YHYlCYoP3QEa2Z/gcoKAw53FCqLCmAqieTmrepF5SQlaipq4KsCpGkisUkLuGJiIQ1rT7uouHhExcUDANqeewGkYYJzAVMP4tOn7sWRvYcwcVE2YhNT4K0wkdQiDqmt2kUKVQ1qAQsjbNxRGHj17e8eICI2YcKEE1LrhHp94sSJKiMDvGDzG3smf77iaX+QhBBc/qqaQGiLASMQACmFoK82wj+KCFIa1sYWpuWmag57yK3kEUMV5urEpi2h+xn2rP4ZF14/FMPufwKFu3PAGUdyizYRSQSAmORGGDdtJh7/5ms07djlaLxRR1Xofh9IWQEbARCahpryUuxenYXC3L3we6uxa9Uy+L1Akw5dEZfS+IQ2gIggBJf+IIkPp2c9d3DDa7kZGeATT7J15UnTfcOHM5mZmakNHjz43R5dm15x/4gBVzHGzFN9rm5LodA0S1eGupIZ52BCQAjNSgWHy56aBmd0LPZuWoP9GzbBbmcQdju44OBCi6SKG7Vpj4CP0PGiQTjvyhux+ad52LhwDqLcCk07nxP5XgBwuNzoe9VNAIDygoOY/fpElObtg9OtHW3mCs2JawKch+bEGBzuKOhRPpCUyM/ZDCY0tO7ZJyJZTNMaIoBkjGlTv17x45Q3b3vbwo6dtJvtlEAOzspSRMQZu3JUm5b/3jjsks7Nj9+4tWF7EPT5UG2aCNZ666sp00RNhQnTNEFKwV9bA49pQrPZsGrmdGz4eTsSooBO/QahLP8AaqQJf001AKDPtcOx4IP/IGv6bCyaMjvUvQf0u/lStO/dz2qprDM1Uw+CC4HiA3vx+Sv/QWIc4PfhuDmZuo4av4naqspwAg3CplBxpAC7VmZBlyba9Ox7Qt8xhIlYkLWzcNyoN+4gIsYmTDhl+92pOXniRDU8p5vgbGHpc68MSmucErf83K5N+InsAecCwiYQ9NXi4lvHoGmnPmjVvbO1oV8oF9+obQc88vl0CJsGuysKl495BJ0vugZd+/dDwFuD+Mad0ebcLujSfzCKGjfDs59PR0IT6xmStj374sUfV2HXymxwLgEIxCQ3Qu8rr4dmsx+NwEONOEIIMC7QomtPvDjrSzBG0AMmWnfvAZCC0KwH6dr36Y8nP5+G+EbJEJottOmHABcCf3vpHQT9fnQfclXEuDeg92lTTqH5zKuzh3P2XfHw4RkCGRN/uyJ6eEPq4fdOuS3/SHW9bevDJcwaTznd295FNzDQlqXzf4NgRp6otHeSD8nwUXq/+ntLD+fRqMagNBfowNb1p7WNff6RGrrpno/vqIvVbz7Ckdx9z6Y/ETqeqs729USGHqStmQto7fezqKq8JJIekNIk/cg+UtKMnBHgy11D/p2rIxvfSyJSpnX4Q92jHJSUZBpGJN0cTluYhk6mHiQpJUlppSKOA6e8gKrff4D0gt1WKsTQSZommYZh5duL86w5hU/ZC31P0O+jzYu/pw0L51BtlYekaZAZDBxH/Hrb1z/z1dMninZ/YyJYWxc//vKclyprzPoHOBxfJCAiokDOCvL8JZa8M563AA76qPK+7lTz1ctU9d79VP3SXyi4d6NFRE8RVU9+nHxLP6fQAUYnLcJL0yAZPHoAqF64h8zKYpK1lVT52l+p8loH+TO/jBAuDHhgw0LyjO1FMuAjktKaax0GOe0DHLwmPTbx21frYvO7d12E949+/OU5Lx09wsQigjRNkqZpcUtosTUfP05VtzYmz4gWFCzYTb75H5HnzvZkGgEyvR6qfnMkeYYnU2BHNikjSL7FM8gzoiVVPX8lmbVVx6gUZR2RUltF/pxs8tzXnSof6EnB/ZtJKUWeu7uQ/+cMqkn/J3kXfkxVd3chPSeblJLkmXgD6SFCVz09hGrevadhVaWUtY4wkXU/1WZ+SUoaIfBNRURmeaVOj7806x8hD+hXHWHya/aIJ8aYJCLtrRduePGFN+Y+lX+kWgjBIaVSXIiIexnebMlc8S20ERNhu/o+BL//AGbJIbif/gKq/AiCi6bD9fgMiO4XQ5/1FpQegK37JYievAN0ZB8Cs948ukuWsroz/N+9B+/YXtDnvgvXiJfAiaD/OBX+BZPAHE6QsIERQbhjocwgtC79EVgwCdi9FiK1FZTfC3V4F7Q+wwDG4Mv6AtUvXg3vpEdgFOeFnvQH/PM/gjKCCP40FeaqudZ6DEMJIZB/pEY8//qsZ9968S/PEZEW2pr4FwdJv1ZkiDFmZhJpgxl7vcIz7ciT918+pfc5Te2wzlPWmJKA0KCvmAmAwTFkBKAHYORth+OcgSAA3gnXQu1aC2PhFEAasKU9Cd/kx2Au+Qy2YaMBhwvMFiq4kAKEDWbZYRhz3werKQcHoHW/GHpKC6hgLeSObLgemQJj3QKwhEbQv30LrtGvg3Q/AnPeheu+d8BjEmEU7gUHg9y+HEbTTqDaGojmnWCu+wG+3NWIeXsVAj9NhfH1q7D1GQZ9yRdw/30GGOOmsHFt445C4/X3FtzzzaQx0zMt8M/w800NGObzLvvngIVZuXkhDWkYRMqsraTKu9pT7bz3jsuje3+eSTVfTCTTW0m+ee9TIHs2eTO/oKr/jKHAxkVU/eLV5J32DEkjEDr61BL/2llvU9UTl5Bv/XzyjO5Innu7Uc2UJ8isKiXTX0OKiGreHEmVd7al6smPkT93DRkVhRTYkmkZ/x+nUuV93alqVBuqvAJU9fZdR+1H2WGqvKs9+XNXUfXYXlT99BCqeu8+qnz3/kiNfH5mbn6voa9dfEYM7i91UYFLGn+cvvG7muIjZL57B1Xc1d6s/EcaSVOv4x6GDvsJHn9ytl64t47hPV4vKyKqevZy8i2abpG5soTMypLj3NCat0dR1V3tqXrSI1T137GRP9XO+jdVjGxFgdXzSN+3mfzL00nWVhKZOpFpkL53I1X+I41ql6eT5+khVDWmI1Xc3tykqgKq9RN99OnPPwCXNf1dXc1fO+oe5jluwrxH13w2zUvr5oUPa2643TFsXMMeSF3vSYU8kzqHvJkBL1W+fpsFWl23U8qj9yGiwO51VPnw+VT1yk1kVlvVLqNoP3nu7kJ6fk7DsQMR1a6aS8F9m8ioOEI1a36Q3uGxJi3/lNbvrqgd98yXj1uB5ll4mGdd0xA+zjbhr0u6zVh8cEF5dQRYwzRPUVxTJz9RTylJptdzPAEbck91f707+X+aTtWv/TWkIfWjBK7z+dDpzhF1U7Q+m6amr/0xocf4c0KeDgf+BIc71xXP2x+YdtuCzF27DHUGD3Su48srM0gG+cm/IoOqJlwXAl6e6EBn62Q6STQ/M3f3iAmZIxpa059iHHOkedRjE+c8tnTl3rz/+Ujz031zRJoU6aqaArWHqWb+ZJK6/2jke8yR5oYkWpK95+BjE2f/HUB0iOvZn+5I87ojPT29bs4u7pEJsx/8YcnObaWeYP2oPhTM/V6SocIBnCkVSTLDhzUTEZV6dPp+6c7tD4//9iEA8VbjLkN6+lmr63959Dx+fKZWJ0usXT/642s/+WZt+roth6qC9R0faR1/bp3EbWkr9Ytya5ZpUCSlVKF7mCH1EpG/oEm0bsuhqo+/WjPzurumXAfAFjayIXXD8H9vEBs/PlMTou7a0prd+8zM0dO/XT975Ya84uJyf4M2NQRgvUtKadYB99jruKROcbmfstfnlUybuX7OfU+ljwFubH60HZ6FgD+zZ8b/UVRmaenpPD0tDZwxeTR+75p4xYjHe190XouL2rZMOr9xakzX5MSoZo1TE21JiU5opzlbk4DyigCKSiqMsoragiOlNTv351Wszd6Ql/3T5//eAORUREqdRGJ4RgYyhg9XwJl/wJKdHVKRJSZMGKQEZ+qYpng7Gj3cdOilXVq2b5XUMiU5pll8rCPV5bDF2x2a29ryRUFKrutB0+cPGpWeKn9pqcdXsHd/cf7ipTvzUfx+AYDIZiScAVIRnzAhi1st4ozw/4+jxEhLTxeZmaQRkaivqn7dEIKBiERmJmnW83B0Vun2/wejvmXbLe5GIAAAAABJRU5ErkJggg==';

function wsLogoInline_() {
  return { councilLogo: Utilities.newBlob(Utilities.base64Decode(WS_LOGO_PNG_B64), 'image/png', 'council-logo.png') };
}


/* ======================= index.html ======================= */

function waGenerateReport(k) {
  var person = waPersonByKey_(k);
  if (!person) throw new Error('מפתח לא תקין');
  var ss = SpreadsheetApp.getActive();
  var shT = ss.getSheetByName(WS_CFG.SHEET_TASKS);
  if (!shT) throw new Error('גיליון משימות לא נמצא');
  var col = WS_CFG.COL;
  var head = wsHeaderMap_(shT);
  var lastRow = shT.getLastRow();
  if (lastRow < 2) return { html: '<p>אין נתונים</p>', csv: '' };
  var values = shT.getRange(2, 1, lastRow - 1, shT.getLastColumn()).getValues();
  var get = function(r, h) { return head[h] ? r[head[h] - 1] : ''; };
  var byProj = {}, order = [];
  values.forEach(function(row) {
    var pn = get(row, col.projectName).toString().trim();
    if (!pn) return;
    if (!byProj[pn]) { byProj[pn] = []; order.push(pn); }
    byProj[pn].push({
      id: get(row, col.id).toString(),
      title: get(row, col.task).toString(),
      status: get(row, col.status).toString(),
      owner: get(row, col.owner).toString(),
      project: pn
    });
  });
  if (!order.length) return { html: '<p>לא נמצאו פרויקטים</p>', csv: '' };
  var now = Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'dd/MM/yyyy HH:mm');
  var html = '<p style="color:#5f6368;font-size:.85rem">\u05e2\u05d5\u05d3\u05db\u05df: ' + now + '</p>';
  var csvRows = ['"פרויקט","משימה","אחראי","סטטוס"'];
  order.forEach(function(pn) {
    var tasks = byProj[pn];
    var done = tasks.filter(function(t) { return t.status === 'הושלם' || t.status === 'בוצע'; }).length;
    html += '<div class="rpt-proj">' + pn + ' \u2014 ' + tasks.length + ' \u05de\u05e9\u05d9\u05de\u05d5\u05ea, ' + done + ' \u05d4\u05d5\u05e9\u05dc\u05de\u05d5</div>';
    tasks.forEach(function(t) {
      var isDone = t.status === 'הושלם' || t.status === 'בוצע';
      var esc = t.id.replace(/"/g, '&quot;');
      html += '<div class="rpt-task ' + (isDone ? 'rpt-done' : 'rpt-open') + '">';
      html += (isDone ? '\u2705' : '\u25fb') + ' ';
      if (t.id) {
        html += '<span class="rpt-link" data-id="' + esc + '" onclick="closeAndOpenTask(this.getAttribute(\'data-id\'))" title="\u05dc\u05d7\u05e5 \u05dc\u05e4\u05ea\u05d9\u05d7\u05ea \u05d4\u05de\u05e9\u05d9\u05de\u05d4">' + t.title + '</span>';
      } else {
        html += t.title;
      }
      if (t.owner) html += ' <span style="color:#9aa0a6">\u2014 ' + t.owner + '</span>';
      html += ' <span style="font-size:.8rem">(' + t.status + ')</span></div>';
      var q = function(s) { return '"' + s.replace(/"/g, '""') + '"'; };
      csvRows.push([q(t.project), q(t.title), q(t.owner), q(t.status)].join(','));
    });
  });
  return { html: html, csv: csvRows.join('\n') };
}


var WA_INDEX_HTML = "<!DOCTYPE html>\n<html lang=\"he\" dir=\"rtl\">\n<head>\n<base target=\"_top\">\n<meta charset=\"utf-8\">\n<meta name=\"viewport\" content=\"width=device-width, initial-scale=1, viewport-fit=cover\">\n<meta name=\"theme-color\" content=\"#17663a\">\n<link rel=\"preconnect\" href=\"https://fonts.googleapis.com\">\n<link href=\"https://fonts.googleapis.com/css2?family=Heebo:wght@400;500;700;800&display=swap\" rel=\"stylesheet\">\n<style>\n:root{color-scheme:light dark;--bg:light-dark(#ffffff,#0f1712);--panel:light-dark(#f3f7f2,#17221b);--card:light-dark(#ffffff,#1b2820);--ink:light-dark(#14231a,#e9f1ea);--mute:light-dark(#5b6b60,#9fb2a5);--line:light-dark(#dfe7de,#2a3a30);--g:light-dark(#17663a,#5cc483);--g2:light-dark(#e3f1e6,#1f3a28);--sky:light-dark(#0a86b5,#5cc3e8);--sky2:light-dark(#e2f2f9,#163140);--red:light-dark(#d2452f,#ff8a73);--red2:light-dark(#fbe8e4,#3a1f1a);--amb:light-dark(#b86e00,#ffbe55);--amb2:light-dark(#fdf0dc,#3a2c14);--gold:light-dark(#8a6a00,#f0cc5a);--gold2:light-dark(#fbf3d6,#352d12)}\n*{box-sizing:border-box;min-width:0}\nhtml,body{background:var(--panel);margin:0}\nbody{color:var(--ink);font:16px/1.5 Heebo,Arial,sans-serif;direction:rtl;overflow-x:clip}\nbutton,input,textarea{font:inherit;color:inherit}\n.app{background:var(--bg);max-width:480px;margin:0 auto;min-height:100svh;padding:0 0 40px}\n@media(min-width:520px){.app{margin:24px auto;min-height:0;border-radius:28px;box-shadow:0 12px 40px -18px rgba(20,60,35,.35)}}\n.top{position:sticky;top:0;z-index:4;background:var(--bg);display:flex;align-items:center;gap:12px;padding:calc(16px + env(safe-area-inset-top,0px)) max(18px,env(safe-area-inset-right,0px)) 8px max(18px,env(safe-area-inset-left,0px))}\n.top img{width:52px;height:52px;border-radius:50%;box-shadow:0 1px 4px rgba(0,0,0,.12);flex:none}\n.top .org{font-size:14px;color:var(--mute);line-height:1.3}\n.top .org b{display:block;color:var(--ink);font-size:15px}\n.scr{padding:4px 18px 0}\nh1{font-size:30px;line-height:1.1;letter-spacing:-.02em;margin:10px 0 4px;font-weight:800}\n.sub{color:var(--mute);margin:0 0 14px;font-size:15px}\n.stats{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:8px;margin-bottom:14px}\n.stat{border-radius:16px;padding:10px 12px;background:var(--g2)}\n.stat b{display:block;font-size:26px;line-height:1.1;font-weight:800;font-variant-numeric:tabular-nums}\n.stat span{font-size:13px;color:var(--mute)}\n.stat.r{background:var(--red2)}.stat.r b{color:var(--red)}\n.stat.a{background:var(--amb2)}.stat.a b{color:var(--amb)}\n.chips{display:flex;gap:8px;overflow-x:auto;padding-bottom:4px;margin-bottom:12px;scrollbar-width:none}\n.osels{display:grid;grid-template-columns:1fr 1fr;gap:8px;margin:10px 0 6px}.osel.none{grid-column:1/-1}\n.osel{border:1.5px solid var(--line);background:var(--card);border-radius:12px;padding:10px 12px;font:inherit;font-size:15px;text-align:right;cursor:pointer;min-height:44px;color:var(--ink)}\n.osel.on{border-color:var(--g);background:var(--g2);font-weight:600}\n.otags{margin-bottom:6px}.otag{background:var(--g2);border-color:var(--g)}\n.olist{display:grid;gap:6px;max-height:60vh;overflow:auto;margin-bottom:10px}\n.orow2{display:flex;align-items:center;gap:10px;border:1.5px solid var(--line);border-radius:12px;padding:10px 12px;cursor:pointer;font-size:16px}\n.orow2 input{width:20px;height:20px;flex:none;accent-color:var(--g)}.orow2 span{flex:1}.orow2 b{font-weight:600;color:var(--g)}\n.opk{display:block;font-size:13px;color:var(--mute);margin:10px 2px 4px}\n.orow2.zero{opacity:.6}.orow2.zero b{color:var(--mute)}\n.sub.fl{margin:14px 0 6px;font-size:13px}.chip .cn{font-weight:500;opacity:.7;margin-inline-start:2px}\n.chip{flex:none;border:1px solid var(--line);background:var(--card);border-radius:999px;padding:8px 14px;font-size:14px;cursor:pointer;min-height:40px}\n.chip[aria-pressed=true]{background:var(--g);border-color:var(--g);color:#fff}\n.list{display:grid;gap:10px}\n.card{background:var(--card);border:1px solid var(--line);border-radius:18px;padding:14px;display:grid;grid-template-columns:minmax(0,1fr) auto;gap:10px;align-items:start;transition:transform .35s,opacity .35s}\n.card.late{border-inline-start:5px solid var(--red)}\n.card.soon{border-inline-start:5px solid var(--amb)}\n.card.gone{transform:translateX(-30px);opacity:0}\n.card.done{opacity:.75}\n.body{background:none;border:0;padding:0;text-align:right;cursor:pointer;display:block;width:100%}\n.hd{display:flex;gap:12px;align-items:flex-start;justify-content:space-between}\n.hd .body{flex:1 1 0;width:auto;min-width:0}\n.pjh{flex:0 0 38%;max-width:38%;border:0;background:none;padding:0;margin:0;font:inherit;color:var(--sky);font-weight:800;font-size:15px;line-height:1.3;text-align:left;overflow-wrap:break-word;word-break:normal}\nbutton.pjh{cursor:pointer}button.pjh:hover{text-decoration:underline}\n.t{font-weight:500;line-height:1.35;overflow-wrap:anywhere}\n.card.done .t{text-decoration:line-through;color:var(--mute)}\n.meta{display:flex;flex-wrap:wrap;gap:6px;margin-top:8px;font-size:13px}\n.pill{border-radius:999px;padding:2px 10px;background:var(--panel);color:var(--mute);white-space:nowrap;max-width:100%;overflow:hidden;text-overflow:ellipsis}\n.pill.p{background:var(--sky2);color:var(--sky)}\n.pill.s{border:1px dashed var(--line);background:none}\nbutton.pill.own{border:0;font:inherit;cursor:pointer}\n.pjf{display:block;width:100%;margin-top:4px;text-align:right;border:1.5px solid var(--line);border-radius:12px;padding:10px 12px;background:var(--card);font:inherit;font-size:16px;color:var(--sky);cursor:pointer}\n.pill.r{background:var(--red2);color:var(--red)}\n.pill.a{background:var(--amb2);color:var(--amb)}\n.det{font-size:13px;color:var(--mute);margin-top:6px;overflow-wrap:anywhere}\n.ok{width:44px;height:44px;border-radius:50%;border:2px solid var(--g);background:none;cursor:pointer;display:grid;place-items:center;color:var(--g);flex:none}\n.ok svg{width:22px;height:22px;opacity:.35}\n.ok:hover svg,.ok:focus-visible svg{opacity:1}\n.card.done .ok,.ok.on{background:var(--g);color:#fff}.card.done .ok svg,.ok.on svg{opacity:1}\n.ok.on{animation:pop .35s}\n@keyframes pop{0%{transform:scale(.6)}60%{transform:scale(1.15)}100%{transform:scale(1)}}\n.empty,.msg{text-align:center;color:var(--mute);padding:48px 16px}\n.empty b,.msg b{display:block;font-size:20px;color:var(--ink);margin-bottom:6px}\n.msg .big{max-width:260px;margin:18px auto 0}\n.skel{height:86px;border-radius:18px;background:linear-gradient(90deg,var(--panel),var(--line),var(--panel));background-size:200% 100%;animation:sh 1.2s infinite}\n@keyframes sh{to{background-position:-200% 0}}\ndetails{margin-top:18px}\nsummary{cursor:pointer;color:var(--mute);font-size:15px;padding:10px 0;min-height:44px}\n.toast{position:fixed;inset-inline:0;bottom:calc(20px + env(safe-area-inset-bottom,0px));margin-inline:auto;width:max-content;max-width:calc(100% - 32px);background:var(--ink);color:var(--bg);border-radius:14px;padding:12px 16px;display:flex;gap:14px;align-items:center;font-size:15px;z-index:9}\n.toast button{background:none;border:0;font-weight:700;cursor:pointer;color:light-dark(#8fd9ff,#0a86b5);min-height:36px}\n.toast.err{background:var(--red)}\n.sheet{position:fixed;inset:0;background:rgba(10,25,15,.45);display:grid;align-items:end;justify-items:center;z-index:10}\n.sheet>form{background:var(--bg);width:100%;max-width:480px;border-radius:22px 22px 0 0;padding:18px 18px calc(18px + env(safe-area-inset-bottom,0px));display:grid;gap:10px;max-height:92svh;overflow:auto}\n.sheet h2{font-size:18px;margin:0}\n.opts{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:8px}\n.opt{border:1px solid var(--line);background:var(--card);border-radius:14px;padding:11px;font-size:15px;cursor:pointer;min-height:44px}\n.opt[aria-pressed=true]{background:var(--g);border-color:var(--g);color:#fff;font-weight:700}\nlabel.f,div.f{display:grid;gap:4px;font-size:14px;color:var(--mute)}\n.f input,.f textarea{width:100%;border:1.5px solid var(--line);border-radius:12px;padding:10px 12px;background:var(--card);font-size:16px;color:var(--ink)}\n.f textarea{min-height:76px;resize:vertical}\n.big{width:100%;border:0;border-radius:16px;padding:14px;font-size:17px;font-weight:700;background:var(--g);color:#fff;cursor:pointer;min-height:48px}\n.big.sec{background:var(--panel);color:var(--ink)}\n.big[disabled]{opacity:.6}\n:focus-visible{outline:2px solid var(--sky);outline-offset:2px}\n.foot{text-align:center;font-size:13px;color:var(--mute);padding:24px 18px 0}\n/* עדיפות (שתי התצוגות) */\n.pill.pr{cursor:pointer;font-weight:700;border:0;font-size:13px;min-height:24px}\n.pr-urgent{background:var(--red2);color:var(--red)}.pr-high{background:var(--amb2);color:var(--amb)}.pr-normal{background:var(--g2);color:var(--g)}.pr-low{background:var(--panel);color:var(--mute)}\n.pill.cat0{background:none;border:1px dashed var(--line)}\n/* דשבורד הלשכה */\n.office .app{padding-bottom:84px}\n.tiles{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:10px}\n.tile{border:0;border-radius:18px;padding:12px 14px;text-align:right;cursor:pointer;background:var(--panel);display:grid;gap:2px;align-content:start;min-height:86px;color:var(--ink)}\n.tile b{font-size:30px;line-height:1;font-weight:800;font-variant-numeric:tabular-nums}\n.tile span{font-size:14px;color:var(--mute)}\n.tile[aria-pressed=true]{outline:2.5px solid var(--g);outline-offset:2px}\n.tile.urg{background:var(--red2)}.tile.urg b{color:var(--red)}\n.tile.late{background:var(--amb2)}.tile.late b{color:var(--amb)}\n.tile.kol{background:var(--gold2)}.tile.kol b{color:var(--gold)}\n.tile.all{grid-column:1/-1;min-height:0;grid-template-columns:auto 1fr;align-items:center;gap:12px}.tile.all span{font-size:16px;color:var(--ink);font-weight:600}\n.tile.meet{grid-column:1/-1;background:var(--g2)}.tile.meet b{color:var(--g)}\n.who3{display:flex;gap:6px;margin-top:8px;flex-wrap:wrap}\n.who3 button{border:0;background:var(--card);border-radius:999px;padding:6px 12px;font-size:14px;cursor:pointer;min-height:36px}\n.who3 button b{font-size:14px;color:var(--g);margin-inline-start:4px}\n.who3 button[aria-pressed=true]{background:var(--g);color:#fff}.who3 button[aria-pressed=true] b{color:#fff}\n.lh{display:flex;justify-content:space-between;align-items:baseline;gap:8px;margin-top:18px}\n.lh h2{margin:0;font-size:18px}.lh span{font-size:14px;color:var(--mute)}\n.card.p-urgent{border-inline-start:5px solid var(--red)}.card.p-high{border-inline-start:5px solid var(--amb)}\n.pill.pj{background:var(--sky2);color:var(--sky);cursor:pointer;border:0;font-size:13px}\n.pill.addp{background:none;border:1px dashed var(--sky);color:var(--sky);cursor:pointer;font-size:13px}\n.pill.lt{background:var(--red2);color:var(--red)}\n.age{font-size:12px;color:var(--mute);margin-top:6px}.age.old{color:var(--amb);font-weight:500}\n.nav{position:fixed;inset-inline:0;bottom:0;margin-inline:auto;max-width:480px;background:var(--bg);border-top:1px solid var(--line);display:grid;grid-template-columns:repeat(2,minmax(0,1fr));padding:8px 8px calc(8px + env(safe-area-inset-bottom,0px));z-index:5}\n.nav button{background:none;border:0;display:grid;justify-items:center;gap:2px;font-size:13px;color:var(--mute);cursor:pointer;padding:6px 0;min-height:48px}\n.nav svg{width:24px;height:24px}.nav button[aria-current=true]{color:var(--g);font-weight:700}\n.search{width:100%;border:1.5px solid var(--line);border-radius:14px;padding:11px 14px;background:var(--card);font-size:16px;color:var(--ink)}\n.prj{background:var(--card);border:1px solid var(--line);border-radius:16px;padding:12px 14px;cursor:pointer;display:grid;gap:6px;text-align:right;width:100%;color:var(--ink)}\n.row{display:flex;justify-content:space-between;gap:8px;font-size:13px;color:var(--mute);flex-wrap:wrap}\n.bar{height:8px;border-radius:9px;background:var(--panel);overflow:hidden}.bar i{display:block;height:100%;background:var(--g);border-radius:9px}\n.back{background:none;border:0;color:var(--sky);cursor:pointer;padding:4px 0;font-size:15px;min-height:40px}\n.facts{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:8px;margin:12px 0}\n.facts div{background:var(--panel);border-radius:12px;padding:8px 12px;font-size:13px;color:var(--mute)}\n.facts b{display:block;color:var(--ink);font-size:15px;font-weight:500;overflow-wrap:anywhere}\n.f select{width:100%;border:1.5px solid var(--line);border-radius:12px;padding:10px 12px;background:var(--card);font-size:16px;color:var(--ink)}\n.picks{display:grid;gap:8px;max-height:50svh;overflow:auto}\n.picks .opt{text-align:right}\n/* קבצים מצורפים */\n.pill.clip{border:0;cursor:pointer;font-size:13px;min-height:24px}\n.pill.clip.has{background:var(--sky2);color:var(--sky);font-weight:700}\n.gal{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:8px}\n.th{aspect-ratio:1/1;border:0;border-radius:12px;background:var(--panel);overflow:hidden;position:relative;padding:0;cursor:pointer;display:grid;place-items:center;color:var(--mute);font-size:12px}\n.th img{width:100%;height:100%;object-fit:cover;display:block}\n.th .tg{position:absolute;bottom:4px;inset-inline-start:4px;background:rgba(0,0,0,.62);color:#fff;font-size:11px;border-radius:6px;padding:0 6px;line-height:18px;direction:ltr;unicode-bidi:isolate}\n.docs{display:grid;gap:6px;margin-top:8px}\n.doc{display:flex;gap:10px;align-items:center;border:1px solid var(--line);background:var(--card);border-radius:12px;padding:10px 12px;cursor:pointer;text-align:right;min-height:44px;width:100%;color:var(--ink)}\n.doc span{flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}\n.doc small{color:var(--mute);flex:none}\n.upst{font-size:14px;color:var(--sky);min-height:1.4em}\n.upst.err{color:var(--red)}\n.viewer img{max-width:100%;max-height:68svh;border-radius:12px;display:block;margin:0 auto;background:var(--panel)}\n.viewer .vn{font-size:13px;color:var(--mute);overflow-wrap:anywhere}\n.confirm{background:var(--red2);border-radius:14px;padding:12px;display:grid;gap:8px}\n.big.danger{background:var(--red)}\n.pfiles{margin-top:8px}\n/* פתיחת משימה / פרויקט */\n.fab{position:fixed;bottom:calc(20px + env(safe-area-inset-bottom,0px));inset-inline-end:max(18px,calc(50% - 222px));width:58px;height:58px;border-radius:50%;border:0;background:var(--g);color:#fff;font-size:32px;line-height:1;cursor:pointer;box-shadow:0 8px 22px -6px rgba(23,102,58,.55);z-index:6;display:grid;place-items:center}\n.office .fab{bottom:calc(84px + env(safe-area-inset-bottom,0px))}\n.newp{display:grid;gap:6px}\n.chosen{display:flex;gap:8px;align-items:center;background:var(--sky2);color:var(--sky);border-radius:12px;padding:10px 12px;font-weight:700}\n.chosen span{flex:1;min-width:0;overflow-wrap:anywhere}\n.chosen button{background:none;border:0;color:inherit;font-size:18px;cursor:pointer;min-width:36px;min-height:36px}\n[hidden]{display:none!important}\n.req{color:var(--red)}\n.tile.nodue b{color:var(--amb)}\n.tile.cls b{color:var(--grn,#067647)}\n.pill.nd{background:var(--amb2,#fff4e0);color:var(--amb,#b45309);font-weight:700}\n/* תזכורת: 🔔 */\n.pill.rm{background:var(--sky2);color:var(--sky);cursor:pointer;border:0}\n.pill.rm.on{background:var(--amb);color:#fff;font-weight:700}\n.tile.rem{background:var(--sky2)}.tile.rem b{color:var(--sky)}\n.card.rmd,.otbl tr.rmd td{background:color-mix(in srgb,var(--amb2) 55%,var(--card))}\n.rmb{margin-top:8px;border-inline-start:4px solid var(--amb);background:var(--amb2);border-radius:10px;padding:8px 10px;font-size:14px}\n.rmb .rmn{overflow-wrap:anywhere;color:var(--ink)}.rmb small{display:block;color:var(--mute);font-size:12px;margin-top:2px}\n.rma{display:flex;gap:6px;flex-wrap:wrap;margin-top:6px}.rma button{border:1px solid var(--amb);background:var(--card);color:var(--amb);font-weight:700;cursor:pointer;font-size:13px}\n.rmf{border:1px solid var(--line);border-radius:14px;padding:10px 12px 12px;margin:4px 0;display:grid;gap:8px;min-width:0}\n.rmf legend{font-weight:700;padding:0 4px}\n.rmf .chips{flex-wrap:wrap}.rmf .now{font-size:14px;color:var(--ink);background:var(--sky2);border-radius:10px;padding:6px 10px;display:flex;gap:8px;align-items:center;justify-content:space-between;flex-wrap:wrap}\n.rmf .now button{border:0;background:none;color:var(--red);font-weight:700;cursor:pointer;font-size:13px}\n.f.need input{border-color:var(--amb,#b45309);background:var(--amb2,#fff4e0)}\n.need small{display:block;color:var(--amb,#b45309);font-size:13px}\n.pick2{display:block;font-size:13px;color:var(--mute);font-weight:400;margin-top:2px}\n.att{display:grid;gap:6px;margin-top:6px}\n.att .fi{display:flex;align-items:center;gap:8px;border:1.5px solid var(--line);border-radius:12px;padding:6px 10px;background:var(--card);font-size:14px}\n.att .fi img{width:40px;height:40px;object-fit:cover;border-radius:8px;flex:none}\n.att .fi span{flex:1;min-width:0;overflow-wrap:anywhere}\n.att .fi button{background:none;border:0;color:var(--mute);font-size:18px;min-width:36px;min-height:36px;cursor:pointer}\n.attb{display:grid;place-items:center;border:1.5px dashed var(--line);border-radius:12px;padding:12px;color:var(--sky);font-weight:700;cursor:pointer;position:relative;text-align:center}\n.attb input{position:absolute;width:1px;height:1px;opacity:0}\n.ferr{color:var(--red);font-size:14px;min-height:1.2em}\n/* תזכורת לשדות חובה שחסרים בפרויקט ישן */\n.pjmiss{background:#fdf1df;color:#8a5a00;border-radius:10px;padding:8px 12px;font-size:14px;margin-bottom:4px}\ndetails.fund{border:1.5px solid var(--line);border-radius:12px;padding:8px 12px}\ndetails.fund summary{cursor:pointer;font-weight:500;padding:4px 0}\ndetails.fund .f{margin-top:8px}\n.addt{margin-top:10px}\nbody.hasfab .app{padding-bottom:110px}body.hasfab.office .app{padding-bottom:170px}\n\n/* ---------- תצוגות לפי רוחב: נייד / טאבלט / מחשב ---------- */\n.dnav{display:none}\n.tq{border:1.5px solid var(--line);border-radius:12px;padding:8px 12px;background:var(--panel);font-size:15px;color:var(--ink);flex:0 1 300px;width:300px}\n.newb{border:0;background:var(--g);color:#fff;font-weight:700;border-radius:12px;padding:9px 16px;white-space:nowrap;cursor:pointer;min-height:40px}\n.tabs{display:flex;gap:4px}\n.tabs button{border:0;background:none;padding:8px 14px;border-radius:10px;color:var(--mute);font-weight:500;cursor:pointer;min-height:40px}\n.tabs button[aria-current=true]{background:var(--g2);color:var(--g);font-weight:700}\n/* טבלת משימות (מחשב) */\n.tbl{overflow-x:auto;border:1px solid var(--line);border-radius:14px;background:var(--card)}\n.otbl{width:100%;border-collapse:collapse;font-size:14px}\n.otbl th{font-size:12px;color:var(--mute);font-weight:500;text-align:right;padding:8px 10px;background:var(--panel);white-space:nowrap}\n.srt{border:0;background:none;font:inherit;color:inherit;cursor:pointer;padding:2px 0}.srt[aria-pressed=true]{color:var(--g);font-weight:700}\n.otbl td{padding:8px 10px;border-top:1px solid var(--line);vertical-align:middle}\n.otbl tr[data-row]{cursor:pointer}.otbl tr[data-row]:hover td{background:var(--panel)}\n.otbl tr.p-urgent td:first-child{box-shadow:inset -4px 0 var(--red)}.otbl tr.p-high td:first-child{box-shadow:inset -4px 0 var(--amb)}\n.otbl td.tc{min-width:240px}\n.otbl td.tc .body{font-weight:500;line-height:1.35}\n.otbl td.tc small{display:block;color:var(--mute);font-size:12px;margin-top:2px}\n.otbl td.tc .det{margin-top:2px;font-size:12px}\n.otbl .pill{font-size:12px}\n.otbl .pill.pj{max-width:200px}\n.otbl .ok{width:36px;height:36px}.otbl .ok svg{width:18px;height:18px}\n.otbl tr.done td{opacity:.6}.otbl tr.done .body{text-decoration:line-through}\n.otbl tr.gone{opacity:0;transition:opacity .3s}\n.otbl .nb{color:var(--mute)}\n/* נייד: קוביות כפס נגלל, ידית בחלון, כפתור שמירה קבוע */\n@media(max-width:759px){\n.top{flex-wrap:wrap;row-gap:8px}\n.dnav{display:flex;flex-basis:100%}.dnav .tabs,.dnav .newb{display:none}.dnav .end{flex:1;display:flex}\n.dnav .tq{flex:1;width:100%;font-size:16px}\n.top{padding-top:calc(10px + env(safe-area-inset-top,0px));padding-bottom:8px;border-bottom:1px solid var(--line)}\n.top img{width:38px;height:38px}\n.tiles{display:flex;overflow-x:auto;gap:8px;margin-inline:-18px;padding:2px 18px 6px;scroll-snap-type:x proximity;scroll-padding-inline:18px;scrollbar-width:none}\n.tile{flex:none;min-height:0;padding:8px 12px;min-width:104px;scroll-snap-align:start}\n.tile b{font-size:22px}.tile span{font-size:12px;white-space:nowrap}\n.tile.all{grid-template-columns:none;gap:2px;background:var(--g2)}.tile.all b{color:var(--g)}.tile.all span{font-size:12px}\n.tile.meet .who3{flex-wrap:nowrap;margin-top:4px;gap:4px}\n.tile.meet .who3 button{min-height:30px;padding:3px 9px;font-size:12px}.tile.meet .who3 button b{font-size:12px}\n.sheet>form::before{content:\"\";justify-self:center;width:42px;height:5px;border-radius:9px;background:var(--line);margin:-6px 0 0}\n}\n.sheet>form>button[type=submit]{position:sticky;bottom:0;z-index:1;box-shadow:0 0 0 10px var(--bg)}\n/* טאבלט ומעלה: ניווט למעלה, בלי ניווט תחתון וכפתור צף, חלונות כפאנל צד */\n@media(min-width:760px){\n.app{max-width:1000px;margin:0 auto;min-height:100svh;border-radius:0;box-shadow:none}\n.top{border-bottom:1px solid var(--line);padding:10px 22px}\n.top img{width:42px;height:42px}\n.dnav{display:flex;align-items:center;gap:12px;flex:1;min-width:0}\n.dnav .tabs{margin-inline-start:12px}.dnav .end{margin-inline-start:auto;display:flex;gap:10px;align-items:center}\n.nav,.fab{display:none!important}\n.office .app,body.hasfab .app,body.hasfab.office .app{padding-bottom:28px}\n.scr{padding:18px 22px 0}\n.tiles{grid-template-columns:repeat(4,minmax(0,1fr))}\n.tile.meet{grid-column:span 2}\n.omain .list,.plist{grid-template-columns:repeat(2,minmax(0,1fr))}\n.sheet{justify-items:end;align-items:stretch;background:rgba(10,25,15,.22)}\n.sheet>form{max-width:460px;height:100%;max-height:none;border-radius:0;align-content:start;padding:22px;box-shadow:12px 0 40px -18px rgba(0,0,0,.35)}\n}\n/* מחשב: שני טורים, קוביות בצד, טבלה באמצע */\n@media(min-width:1100px){\n.app{max-width:1440px}\n.olay,.pjlay{display:grid;grid-template-columns:300px minmax(0,1fr);gap:24px;align-items:start}\n.oside,.pjside{position:sticky;top:84px;max-height:calc(100svh - 100px);overflow:auto;padding-bottom:12px}\n/* סרגל הצד: שתי קוביות בשורה, קומפקטיות, כדי שכל הסרגל ייכנס במסך. \"כל המשימות\" ו\"פגישות\" ברוחב מלא. */\n.oside .tiles{grid-template-columns:repeat(2,minmax(0,1fr));gap:6px}\n.oside .tile{display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:2px 6px;min-height:0;padding:7px 10px;border-radius:14px}\n.oside .tile span{order:-1;font-size:13px;line-height:1.25;flex:1 1 0;min-width:0}.oside .tile b{font-size:19px}\n.oside .tile.all,.oside .tile.meet{grid-column:1/-1}.oside .tile.all span{font-size:14px}.oside .tile .who3{flex-basis:100%;margin-top:4px;display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:4px}.oside .tile .who3 b{font-size:13px;margin-inline-start:3px}.oside .tile .who3 button{min-height:28px;padding:3px 4px;font-size:13px;white-space:nowrap}\n.oside .ownbox{margin:8px 0 10px}.oside .ownbox .sub.fl{margin-top:0}\n.oside .stats{grid-template-columns:repeat(3,minmax(0,1fr))}\n.oside .chips{flex-wrap:wrap;overflow:visible}\n.omain .list{grid-template-columns:repeat(2,minmax(0,1fr))}\n.plist{grid-template-columns:repeat(3,minmax(0,1fr))}\n.pjside .facts{grid-template-columns:repeat(2,minmax(0,1fr))}\n.omain .lh:first-child,.pjmain .lh:first-child{margin-top:0}\n.pjmain .big{width:auto;padding:10px 22px;font-size:15px;min-height:42px}\n}\n/* משימות מסיכום פגישה */\n.opts .opt[data-mk=m]{grid-column:1/-1}\n.upl{display:flex;align-items:center;justify-content:center;cursor:pointer}\n.or{display:flex;align-items:center;gap:10px;color:var(--mute);font-size:14px}.or::before,.or::after{content:\"\";flex:1;height:1px;background:var(--line)}\n.paste{min-height:84px;border:2px dashed var(--line);border-radius:14px;padding:14px;display:grid;place-items:center;text-align:center;color:var(--mute);cursor:text;outline:none}\n.paste:empty::before{content:attr(data-ph)}.paste:focus{border-color:var(--sky);background:var(--sky2)}\n.ferr.info{color:var(--sky)}\n.mrow{border:1.5px solid var(--line);border-radius:14px;padding:10px;display:grid;gap:8px;background:var(--card)}\n.mrow.off{opacity:.55}.mrow.off .mgrid,.mrow.off .mpj{display:none}\n.mchk{display:grid;grid-template-columns:28px 1fr;gap:8px;align-items:start}\n.mchk input{width:22px;height:22px;margin-top:8px;accent-color:var(--g)}\n.mchk textarea{width:100%;border:1.5px solid var(--line);border-radius:10px;padding:8px 10px;font:inherit;font-size:16px;background:var(--card);color:var(--ink);resize:vertical}\n.mbulk{border:1.5px dashed var(--line);border-radius:14px;padding:10px;margin:6px 0}.mbulk .pjf{margin-top:0}\n.yn{display:grid;grid-template-columns:1fr 1fr;gap:8px;margin-top:6px}.yn .opt{margin:0;text-align:center}#mt-pj{margin-top:8px}\n.mpj{display:flex;flex-wrap:wrap;gap:6px;align-items:center;font-size:13px;color:var(--mute)}.mpj .chip{min-height:34px;padding:4px 10px;font-size:13px;color:var(--sky);max-width:100%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}\n.lnk{border:0;background:none;color:var(--sky);font:inherit;text-decoration:underline;cursor:pointer;padding:0 4px}\n.mgrid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:8px}\n.ms{display:grid;gap:3px;font-size:13px;color:var(--mute);min-width:0}\n.ms select,.ms input{width:100%;min-width:0;border:1.5px solid var(--line);border-radius:10px;padding:8px;font:inherit;font-size:15px;background:var(--card);color:var(--ink);min-height:40px}\n.ms .pjf{min-height:40px;font-size:14px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}\n.ms.warn{color:var(--amb)}.ms.warn select,.ms.warn input{border-color:var(--amb);background:var(--amb2)}\n.ms small{font-size:12px}\n.mwarn{font-size:13px;color:var(--amb);background:var(--amb2);border-radius:8px;padding:6px 10px}\n.wtxt{color:var(--amb)}\n.age .src,.age.src{color:var(--mute)}\n@media(min-width:760px){.sheet>form.wide{max-width:min(900px,100%)}.mgrid{grid-template-columns:repeat(3,minmax(0,1fr))}}\n/* הוספה למסך הבית (טלפון בלבד) */\n.inst{display:none;margin:10px 18px 0;padding:12px 14px;border-radius:16px;background:var(--sky2);color:var(--ink);align-items:center;gap:10px}\n.inst.on{display:flex}.inst p{margin:0;flex:1;font-size:15px;line-height:1.35}.inst p b{display:block}\n.inst .go{border:0;border-radius:12px;background:var(--sky);color:#fff;font:inherit;font-weight:700;padding:10px 14px;min-height:44px;cursor:pointer}\n.inst .x{border:0;background:none;color:var(--mute);font-size:22px;min-width:40px;min-height:44px;cursor:pointer}\n.steps{list-style:none;margin:0;padding:0;display:grid;gap:12px;counter-reset:st}\n.steps li{display:grid;grid-template-columns:40px 1fr;gap:12px;align-items:center;font-size:17px;line-height:1.4;counter-increment:st}\n.steps li::before{content:counter(st);display:grid;place-items:center;width:40px;height:40px;border-radius:50%;background:var(--g);color:#fff;font-weight:800;font-size:19px}\n.steps .ic{display:inline-flex;vertical-align:middle;align-items:center;justify-content:center;min-width:30px;height:30px;padding:0 6px;border-radius:8px;border:1.5px solid var(--line);background:var(--panel);margin-inline:3px;font-weight:700}\n.steps .ic svg{width:20px;height:20px}\n.sheet .hint{color:var(--mute);font-size:14px;margin:4px 0}\n.hist{background:var(--panel);border:1px solid var(--line);border-radius:14px;padding:10px 12px;display:grid;gap:8px}\n.hist>b{font-size:14px}\n.hev{border-inline-start:3px solid var(--line);padding-inline-start:10px;display:grid;gap:2px}\n.hev.n{border-color:var(--g)}.hev.u{border-color:var(--amb)}\n.hev .hw{font-size:12px;color:var(--mute)}\n.hev .hn{font-size:14px;white-space:pre-wrap;overflow-wrap:anywhere}\n.hev .hc{font-size:13px;color:var(--mute);overflow-wrap:anywhere}\n.hist .unk{margin:4px 0 8px;padding:10px 12px;border-radius:12px;background:#eef6fb}.hmore{justify-self:start;background:none;border:0;color:var(--sky);font:inherit;font-size:14px;padding:2px 0;cursor:pointer}\n.steps small{display:block;color:var(--mute);font-size:14px}\n.devsw{display:flex;gap:8px;margin:2px 0 4px}.devsw button{flex:1;border:1.5px solid var(--line);background:var(--card);color:var(--ink);border-radius:12px;min-height:40px;font:inherit;cursor:pointer}\n.devsw button[aria-pressed=true]{border-color:var(--g);background:var(--g2);font-weight:700}\n@media(min-width:760px){.inst{display:none!important}}\n@media(prefers-reduced-motion:reduce){*{transition:none!important;animation:none!important}}\n\n#rptModal{display:none;position:fixed;top:0;left:0;width:100%;height:100%;background:rgba(0,0,0,.55);z-index:999;overflow:auto}\n#rptBox{background:#fff;margin:5% auto;padding:24px;max-width:700px;border-radius:8px;position:relative;direction:rtl;max-height:80vh;overflow-y:auto}\n#rptBox h2{margin:0 0 12px;font-size:1.1rem;color:#1a73e8}\n.close-rpt{position:absolute;top:12px;left:16px;cursor:pointer;font-size:1.3rem;background:none;border:none;color:#666}\n.rpt-proj{font-weight:bold;background:#e8f0fe;padding:4px 8px;margin:12px 0 4px;border-radius:4px}\n.rpt-task{padding:2px 16px;font-size:.92rem}\n.rpt-done{color:#188038}\n.rpt-open{color:#5f6368}\n\n.rpt-link{cursor:pointer;text-decoration:underline;color:#1a73e8}\n.rpt-link:hover{color:#174ea6}\n.rpt-actions{display:flex;gap:8px;margin-bottom:12px;flex-wrap:wrap}\n.rpt-actions button{padding:6px 14px;border:none;border-radius:4px;cursor:pointer;font-size:.9rem}\n@media print{body>*:not(#rptModal){display:none!important}#rptModal{position:static;background:none;overflow:visible}#rptBox{box-shadow:none;margin:0;max-height:none;padding:0}.close-rpt,.rpt-actions{display:none!important}}\n</style>\n</head>\n<body data-k=\"<?= k ?>\">\n<main class=\"app\">\n  <header class=\"top\">\n    <img alt=\"מועצה מקומית קרני שומרון\" src=\"data:image/png;base64,<?= logo ?>\">\n    <div class=\"org\"><b>לשכת ראש המועצה</b>מועצה מקומית קרני שומרון</div>\n    <div class=\"dnav\" id=\"dnav\"></div>\n  </header>\n  <div class=\"inst\" id=\"inst\" role=\"region\" aria-label=\"הוספת האפליקציה למסך הבית\"></div>\n  <section class=\"scr\" id=\"scr\" aria-live=\"polite\">\n    <h1>רגע, טוען...</h1>\n    <div class=\"list\"><div class=\"skel\"></div><div class=\"skel\"></div><div class=\"skel\"></div></div>\n  </section>\n  <p class=\"foot\">שאלות? פנו ללשכת ראש המועצה.</p>\n</main>\n<script>\n(function () {\nvar K = document.body.getAttribute('data-k') || '';\nvar S = { data: null, f: 'all', v: 'tasks', cp: 'month', tile: null, who: [], forF: [], own: [], nocat: false, prj: null, q: '', pf: 'all', sort: '', tq: '', df: 'all' };\n/** מחשב (1100px ומעלה): משימות בטבלה. מתחת: כרטיסים. */\nvar DESK = window.matchMedia ? window.matchMedia('(min-width:1100px)') : { matches: false };\nfunction isDesk() { return DESK.matches; }\nvar WIDE = window.matchMedia ? window.matchMedia('(min-width:760px)') : { matches: false };\nvar $ = function (id) { return document.getElementById(id); };\nvar esc = function (s) { return String(s == null ? '' : s).replace(/[&<>\"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '\"': '&quot;', \"'\": '&#39;' }[c]; }); };\nvar ICK = '<svg viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"3\" stroke-linecap=\"round\" stroke-linejoin=\"round\" aria-hidden=\"true\"><path d=\"M5 12.5l4.5 4.5L19 7.5\"/></svg>';\nvar PR = ['דחוף', 'גבוה', 'רגיל', 'נמוך'];\nvar PRC = { 'דחוף': 'urgent', 'גבוה': 'high', 'רגיל': 'normal', 'נמוך': 'low' };\nvar PRL = { 'דחוף': '🔴 דחוף', 'גבוה': '🟠 גבוה', 'רגיל': '🟢 רגיל', 'נמוך': '⚪ נמוך' };\nvar CATI = { 'פגישה ותיאום': '📅', 'מעקב מול גורם': '🔎', 'החלטה או אישור': '✍️', 'פניית תושב': '🏠', 'קולות קוראים ותב\"רים': '💰', 'מסמך והכנה': '📄', 'ביצוע בשטח': '🏗️', 'אירוע ודוברות': '🎉', 'אחר': '🗂️' };\n\nfunction day(iso) { if (!iso) return null; var p = iso.split('-'); return new Date(+p[0], +p[1] - 1, +p[2]); }\nfunction days(t) { var d = day(t.due), n = day(S.data.today); return d ? Math.round((d - n) / 864e5) : null; }\nfunction fmt(iso) { var d = day(iso); return d.getDate() + '.' + (d.getMonth() + 1); }\nfunction isOpen(t) { return !t.done && t.status !== 'בוטל'; }\nfunction isLate(t) { var n = days(t); return isOpen(t) && n !== null && n < 0; }\nfunction prRank(t) { var i = PR.indexOf(t.priority); return i === -1 ? 2 : i; }\nfunction byPr(a, b) {\n  var r = (todayItem(b) ? 1 : 0) - (todayItem(a) ? 1 : 0); if (r) return r;\n  var d = prRank(a) - prRank(b); if (d) return d;\n  var x = days(a), y = days(b); return (x === null ? 9999 : x) - (y === null ? 9999 : y);\n}\nfunction prPill(t) { var p = t.priority || 'רגיל'; return '<button class=\"pill pr pr-' + PRC[p] + '\" data-pr=\"' + esc(t.id) + '\" aria-label=\"עדיפות: ' + p + ', לחיצה לשינוי\">' + PRL[p] + '</button>'; }\nfunction dueBadge(t) {\n  var n = days(t);\n  if (n === null) return t.done ? '' : noDue();\n  if (t.done) return '<span class=\"pill\">' + fmt(t.due) + '</span>';\n  if (n < 0) return '<span class=\"pill r\">באיחור ' + (-n) + ' ימים</span>';\n  if (n === 0) return '<span class=\"pill a\">היום</span>';\n  if (n <= 7) return '<span class=\"pill a\">עד ' + fmt(t.due) + '</span>';\n  return '<span class=\"pill\">עד ' + fmt(t.due) + '</span>';\n}\nfunction cls(t) { var n = days(t); return t.done ? 'done' : n !== null && n < 0 ? 'late' : n !== null && n <= 7 ? 'soon' : ''; }\n/** חיפוש חופשי: כל מילה צריכה להופיע באחד השדות. מילה בצורת תאריך (12.12 או 12/12) מתאימה לתאריך היעד בדיוק. */\nfunction taskProject(t) { var id = t.projectId; return id ? allProjects().filter(function (p) { return p.id === id; })[0] || null : null; }\nfunction matchTask(t, q) {\n  var p = taskProject(t);\n  var hay = [t.task, t.id, t.owner, p ? p.name : t.projectName, p ? p.hood : '', t.forWho, t.category, t.statusDetail, t.status, t.source, t.remindNote].join(' ').toLowerCase();\n  return q.toLowerCase().split(/\\s+/).filter(Boolean).every(function (w) {\n    var d = w.replace(/\\//g, '.').match(/^(\\d{1,2})\\.(\\d{1,2})(?:\\.(\\d{2,4}))?$/);\n    if (d) {\n      if (!t.due) return false;\n      var x = t.due.split('-');\n      return +x[2] === +d[1] && +x[1] === +d[2] && (!d[3] || x[0].slice(-d[3].length) === d[3]);\n    }\n    return hay.indexOf(w) !== -1;\n  });\n}\n/** סינון לפי תאריך יעד: היום, השבוע (0-7 ימים), באיחור, בלי יעד. */\n/* באיחור ובלי יעד הן קוביות בראש המסך, ולכן לא חוזרות כאן. */\nvar DF = [['all', 'כל התאריכים'], ['today', 'היום'], ['week', 'השבוע']];\nfunction dateOk(t, f) {\n  var n = days(t);\n  if (f === 'today') return n === 0;\n  if (f === 'week') return n !== null && n >= 0 && n <= 7;\n  if (f === 'late') return isLate(t);\n  if (f === 'nod') return !t.due;\n  return true;\n}\n/** מאיפה נכנסה המשימה: אייקון לפי תחילת הערך בעמודה \"מקור\". */\nvar SRCI = [[/^וו?ואטסאפ|^ווצאפ|^whatsapp/i, '💬'], [/^סיכום|^פגישה|^ישיבה/, '📄'], [/^לוח/, '🖊️'], [/^אפליקציה/, '📱'], [/^מייל|^דוא\"ל|^email/i, '✉️'], [/^מעקב|^ייבוא|^אקסל/, '🗂️']];\nfunction srcLabel(t) {\n  var v = String(t.source || '').trim();\n  if (!v) return '🗂️ הוקלדה בגיליון';\n  for (var i = 0; i < SRCI.length; i++) if (SRCI[i][0].test(v)) return SRCI[i][1] + ' ' + v;\n  return '📥 ' + v;\n}\nfunction noDue() { return '<span class=\"pill nd\" title=\"למשימה הזו אין תאריך יעד. כדאי להשלים.\">📆 חסר יעד</span>'; }\n/* ---------- תזכורות: \"להקפיץ שוב\" בתאריך ---------- */\nfunction remDue(t) { return isOpen(t) && !!t.remind && t.remind <= S.data.today; }\n/** היום תאריך היעד: לסגור או לדחות. */\nfunction dueToday(t) { return isOpen(t) && days(t) === 0; }\n/** קוביית \"לטיפול היום\": תזכורת שהגיע זמנה, או יעד של היום. */\nfunction todayItem(t) { return remDue(t) || dueToday(t); }\n/** בכרטיס שהיעד שלו היום: סגירה או דחיית יעד. */\nfunction dueBox(t) {\n  if (!dueToday(t)) return '';\n  return '<div class=\"rmb\"><div class=\"rmn\">📅 היום תאריך היעד</div><small>הושלמה? מסמנים בוצע. לא הספקת? דוחים יעד.</small>' +\n    '<div class=\"rma\"><button class=\"pill\" data-ok=\"' + esc(t.id) + '\">✓ בוצע</button><button class=\"pill\" data-postpone=\"' + esc(t.id) + '\">📅 דחיית יעד</button></div></div>';\n}\n/** דחיית יעד מהירה. */\nfunction dueSheet(t) {\n  var el = document.createElement('div'); el.className = 'sheet';\n  el.innerHTML = '<form novalidate><h2>📅 דחיית יעד</h2><div class=\"det\" style=\"margin:0 0 4px\">' + esc(t.task) + '</div>' +\n    '<div class=\"chips\" role=\"group\" aria-label=\"יעד חדש\">' + REMQ.map(function (q) { var d = remDate(q[0]);\n      return '<button type=\"button\" class=\"chip\" data-dq=\"' + d + '\" aria-pressed=\"false\">' + q[1] + ' · ' + fmt(d) + '</button>'; }).join('') + '</div>' +\n    '<label class=\"f\">או תאריך אחר<input type=\"date\" id=\"dq-d\" min=\"' + isoAdd(1) + '\"></label>' +\n    '<label class=\"f\">מה קורה? (לא חובה)<textarea id=\"dq-n\" maxlength=\"300\" placeholder=\"למשל: מחכים לחתימה של הגזבר\"></textarea></label>' +\n    '<button class=\"big\" type=\"submit\">שמירה</button><button class=\"big sec\" type=\"button\" data-close>סגירה</button></form>';\n  document.body.appendChild(el);\n  el.addEventListener('click', function (e) {\n    var b = e.target.closest('[data-dq]');\n    if (b) { $('dq-d').value = b.getAttribute('data-dq'); el.querySelectorAll('[data-dq]').forEach(function (x) { x.setAttribute('aria-pressed', x === b); }); return; }\n    if (e.target === el || e.target.hasAttribute('data-close')) el.remove();\n  });\n  el.querySelector('form').addEventListener('submit', function (e) {\n    e.preventDefault();\n    var d = $('dq-d').value, n = $('dq-n').value.trim();\n    if (!d) { toast('בחרו יעד חדש', null, true); return; }\n    if (d < isoAdd(1)) { toast('היעד החדש צריך להיות מחר או אחר כך', null, true); return; }\n    var ch = { due: d }; if (n) ch.note = n;\n    el.remove();\n    save(t, ch, 'היעד עודכן ל־' + fmt(d), false);\n  });\n  setTimeout(function () { var b = el.querySelector('[data-dq]'); if (b) b.focus(); }, 30);\n}\nfunction isoOf(d) { return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2); }\n/** עוד n ימים; שבת עוברת לראשון (המייל לא נשלח בשבת). */\nfunction remDate(n) { var d = day(S.data.today); d.setDate(d.getDate() + n); if (d.getDay() === 6) d.setDate(d.getDate() + 1); return isoOf(d); }\nvar REMQ = [[1, 'מחר'], [2, 'בעוד יומיים'], [7, 'בעוד שבוע'], [14, 'בעוד שבועיים']];\nvar REMTO = { 'קובע': 'לי', 'אחראי': 'לאחראי', 'שניהם': 'לשנינו' };\nfunction remPill(t) {\n  if (!isOpen(t) || !t.remind) return '';\n  return '<button class=\"pill rm' + (remDue(t) ? ' on' : '') + '\" data-rem=\"' + esc(t.id) + '\" aria-label=\"תזכורת ' + fmt(t.remind) + ', לחיצה לשינוי\">🔔 ' + (remDue(t) ? 'לטיפול היום' : fmt(t.remind)) + '</button>';\n}\n/** בכרטיס שהגיע זמנו: ההנחיות, ממי, ושתי פעולות. */\nfunction remBox(t) {\n  if (!remDue(t)) return '';\n  var from = t.remindBy && t.remindBy !== S.data.me.name ? 'תזכורת מ' + t.remindBy.split(' ')[0] : 'תזכורת שקבעת';\n  return '<div class=\"rmb\">' + (t.remindNote ? '<div class=\"rmn\">🔔 ' + esc(t.remindNote).replace(/\\n/g, '<br>') + '</div>' : '') +\n    '<small>' + esc(from) + (t.remind < S.data.today ? ' · נקבעה ל־' + fmt(t.remind) : '') + '</small>' +\n    '<div class=\"rma\"><button class=\"pill\" data-remdone=\"' + esc(t.id) + '\">✓ טיפלתי</button><button class=\"pill\" data-rem=\"' + esc(t.id) + '\">🔔 שוב</button></div></div>';\n}\n/** שדות התזכורת (במסך העדכון ובחלון \"🔔 שוב\"). */\nfunction remHtml(t) {\n  var office = S.data.mode === 'office', due = remDue(t), to = t.remind ? (t.remindTo || 'קובע') : 'קובע';\n  var own = ownersOf(t)[0], ownFirst = own ? own.split(' ')[0] : '';\n  var tos = office && own && own !== S.data.me.name ? ['קובע', 'אחראי', 'שניהם'] : [];\n  return '<fieldset class=\"rmf\"><legend>🔔 להקפיץ שוב בתאריך (לא חובה)</legend>' +\n    (t.remind ? '<div class=\"now\" data-rmnow>' + (due ? 'הגיע זמן התזכורת. בחרו תאריך חדש, או בטלו.' : 'נקבעה ל־' + fmt(t.remind) + (t.remindTo && t.remindTo !== 'קובע' ? ' · ' + REMTO[t.remindTo] : '')) +\n      '<button type=\"button\" data-rmclear>ביטול התזכורת</button></div>' : '') +\n    '<div class=\"chips\" role=\"group\" aria-label=\"מתי להקפיץ\">' + REMQ.map(function (q) { var d = remDate(q[0]);\n      return '<button type=\"button\" class=\"chip\" data-rq=\"' + d + '\" aria-pressed=\"' + (!due && t.remind === d) + '\">' + q[1] + ' · ' + fmt(d) + '</button>'; }).join('') + '</div>' +\n    '<label class=\"f\">או תאריך אחר<input type=\"date\" data-rmd min=\"' + isoAdd(1) + '\" value=\"' + (due ? '' : esc(t.remind || '')) + '\"></label>' +\n    '<label class=\"f\">הנחיות (יופיעו גם במייל)<textarea data-rmn maxlength=\"500\" rows=\"2\" placeholder=\"למשל: להתקשר לקבלן ולוודא שמגיע ביום ראשון\">' + esc(t.remindNote || '') + '</textarea></label>' +\n    (tos.length ? '<div class=\"f\">למי לשלוח את התזכורת<div class=\"opts\" role=\"group\" aria-label=\"למי לשלוח\">' + tos.map(function (k) {\n      return '<button type=\"button\" class=\"opt\" data-rt=\"' + k + '\" aria-pressed=\"' + (to === k) + '\">' + (k === 'קובע' ? 'לי' : k === 'אחראי' ? 'ל' + esc(ownFirst) : 'לשנינו') + '</button>'; }).join('') + '</div></div>' : '') +\n    '</fieldset>';\n}\nfunction remBind(el, t) {\n  var to = t.remind ? (t.remindTo || 'קובע') : 'קובע', cleared = false;\n  var q = function (s) { return el.querySelector(s); };\n  el.addEventListener('click', function (e) {\n    var b;\n    if ((b = e.target.closest('[data-rq]'))) {\n      q('[data-rmd]').value = b.getAttribute('data-rq'); cleared = false;\n      el.querySelectorAll('[data-rq]').forEach(function (x) { x.setAttribute('aria-pressed', x === b); }); return;\n    }\n    if ((b = e.target.closest('[data-rt]'))) { to = b.getAttribute('data-rt'); el.querySelectorAll('[data-rt]').forEach(function (x) { x.setAttribute('aria-pressed', x === b); }); return; }\n    if (e.target.closest('[data-rmclear]')) {\n      cleared = true; q('[data-rmd]').value = ''; q('[data-rmn]').value = '';\n      el.querySelectorAll('[data-rq]').forEach(function (x) { x.setAttribute('aria-pressed', false); });\n      q('[data-rmnow]').textContent = 'התזכורת תבוטל בשמירה';\n    }\n  });\n  el.addEventListener('input', function (e) { if (e.target.matches('[data-rmd]')) el.querySelectorAll('[data-rq]').forEach(function (x) { x.setAttribute('aria-pressed', x.getAttribute('data-rq') === e.target.value); }); });\n  /** null = אין שינוי; {err} = לא תקין; אחרת השינוי לשליחה. */\n  return function () {\n    var d = q('[data-rmd]').value, n = q('[data-rmn]').value.trim();\n    if (!d) {\n      if (cleared && t.remind) return { remind: '' };\n      if (n && n !== (t.remindNote || '')) return { err: 'בחרו מתי להקפיץ את המשימה' };\n      return null;\n    }\n    if (d < isoAdd(1)) return { err: 'תאריך התזכורת צריך להיות מחר או אחר כך' };\n    if (d === t.remind && n === (t.remindNote || '') && to === (t.remindTo || 'קובע')) return null;\n    return { remind: d, remindNote: n, remindTo: to };\n  };\n}\nfunction remSheet(t) {\n  var el = document.createElement('div'); el.className = 'sheet';\n  el.innerHTML = '<form novalidate><h2>🔔 להקפיץ שוב</h2><div class=\"det\" style=\"margin:0 0 4px\">' + esc(t.task) + '</div>' + remHtml(t) +\n    '<button class=\"big\" type=\"submit\">שמירה</button><button class=\"big sec\" type=\"button\" data-close>סגירה</button></form>';\n  document.body.appendChild(el);\n  var get = remBind(el, t);\n  el.addEventListener('click', function (e) { if (e.target === el || e.target.hasAttribute('data-close')) el.remove(); });\n  el.querySelector('form').addEventListener('submit', function (e) {\n    e.preventDefault();\n    var rc = get();\n    if (rc && rc.err) { toast(rc.err, null, true); return; }\n    el.remove();\n    if (rc) save(t, rc, rc.remind ? 'המשימה תקפוץ ב־' + fmt(rc.remind) : 'התזכורת בוטלה', false);\n  });\n  setTimeout(function () { var b = el.querySelector('[data-rq]'); if (b) b.focus(); }, 30);\n}\nfunction okBtn(t) { return '<button class=\"ok\" data-ok=\"' + esc(t.id) + '\" aria-label=\"' + (t.done ? 'ביטול הסימון כבוצע' : 'סימון כבוצע') + '\">' + ICK + '</button>'; }\n\n/* ---------- תצוגת אחראי (מנהל) ---------- */\nfunction card(t) {\n  return '<article class=\"card ' + cls(t) + (todayItem(t) ? ' rmd' : '') + '\"><div>' +\n    '<div class=\"hd\"><button class=\"body\" data-edit=\"' + esc(t.id) + '\" aria-label=\"עדכון: ' + esc(t.task) + '\"><div class=\"t\">' + esc(t.task) + '</div></button>' +\n    (t.projectName ? '<span class=\"pjh\">' + esc(t.projectName) + '</span>' : '') + '</div>' +\n    '<div class=\"meta\">' + prPill(t) +\n    '<span class=\"pill s\">' + esc(t.status || 'טרם החל') + '</span>' + dueBadge(t) + remPill(t) + clipBtn(t.id, t.fileCount) + '</div>' +\n    (t.statusDetail ? '<div class=\"det\">' + esc(t.statusDetail) + '</div>' : '') + remBox(t) + dueBox(t) +\n    '<div class=\"age src\">' + esc(srcLabel(t)) + '</div></div>' + okBtn(t) + '</article>';\n}\nfunction renderOwner() {\n  var D = S.data, open = D.tasks.filter(isOpen);\n  var done = D.tasks.filter(function (t) { return t.done; });\n  var late = open.filter(isLate);\n  var week = open.filter(function (t) { var n = days(t); return n !== null && n >= 0 && n <= 7; });\n  var nod = open.filter(function (t) { return !t.due; });\n  var rem = open.filter(todayItem);\n  var tq = S.tq.trim();\n  var F = (tq ? open.filter(function (t) { return matchTask(t, tq); }) : { all: open, today: open.filter(function (t) { return days(t) === 0; }), late: late, week: week, nod: nod, rem: rem }[S.f]).slice().sort(byPr);\n  var h = new Date().getHours(), greet = h < 12 ? 'בוקר טוב' : h < 17 ? 'צהריים טובים' : 'ערב טוב';\n  $('scr').innerHTML = '<div class=\"olay\"><aside class=\"oside\"><h1>' + greet + ', ' + esc(D.me.first) + '</h1>' +\n    '<p class=\"sub\">' + (open.length ? 'יש לך ' + open.length + ' משימות פתוחות. לחיצה על משימה לעדכון.' : 'אין לך משימות פתוחות') + '</p>' +\n    '<div class=\"stats\"><div class=\"stat r\"><b>' + late.length + '</b><span>באיחור</span></div><div class=\"stat a\"><b>' + week.length + '</b><span>השבוע</span></div><div class=\"stat\"><b>' + done.length + '</b><span>הושלמו</span></div></div>' +\n    (open.length ? '<div class=\"chips\" role=\"group\" aria-label=\"סינון\">' + [['all', 'הכול']].concat(rem.length ? [['rem', '🔔 לטיפול היום (' + rem.length + ')']] : []).concat([['today', 'היום'], ['week', 'השבוע'], ['late', 'באיחור'], ['nod', 'בלי יעד']]).map(function (c) {\n      return '<button class=\"chip\" data-f=\"' + c[0] + '\" aria-pressed=\"' + (S.f === c[0]) + '\">' + c[1] + '</button>'; }).join('') + '</div>' : '') +\n    '</aside><section class=\"omain\">' + (tq ? '<div class=\"lh\"><h2>חיפוש: ' + esc(tq) + '</h2><span>' + F.length + '</span></div>' : '') +\n    '<div class=\"list\">' + (F.map(card).join('') || '<div class=\"empty\"><b>' + (tq ? 'לא נמצאו משימות' : 'הכול נקי כאן') + '</b>' + (tq ? 'נסו מילה אחרת, שם פרויקט או תאריך כמו 12.12' : open.length ? 'אין משימות בסינון הזה' : 'תודה! אין כרגע משימות פתוחות על שמך') + '</div>') + '</div>' +\n    (done.length ? '<details><summary>הושלמו לאחרונה (' + done.length + ')</summary><div class=\"list\">' + done.map(card).join('') + '</div></details>' : '') +\n    '</section></div>';\n}\n\n/* ---------- דשבורד הלשכה ---------- */\nvar TILES = [\n  ['urgent', 'urg', '🔴 דחוף', function (t) { return isOpen(t) && t.priority === 'דחוף'; }],\n  ['remind', 'rem', '🔔 לטיפול היום', todayItem],\n  ['late', 'late', '⏰ באיחור', isLate],\n  ['meet', 'meet', '📅 פגישות לתיאום', function (t) { return isOpen(t) && t.category === 'פגישה ותיאום'; }],\n  ['fol', '', '🔎 מעקבים', function (t) { return isOpen(t) && t.category === 'מעקב מול גורם'; }],\n  ['dec', '', '✍️ ממתין להחלטה', function (t) { return isOpen(t) && t.category === 'החלטה או אישור'; }],\n  ['res', '', '🏠 פניות תושבים', function (t) { return isOpen(t) && t.category === 'פניית תושב'; }],\n  ['kol', 'kol', '💰 קולות קוראים ותב\"רים', function (t) { return isOpen(t) && t.category === 'קולות קוראים ותב\"רים'; }],\n  ['nodue', 'nodue', '📆 בלי יעד', function (t) { return isOpen(t) && !t.due; }],\n  ['closed', 'cls', '✅ נסגרו', function (t) { return !isOpen(t); }]\n];\n/* תקופת \"נסגרו\": לפי \"עודכן\" (תאריך הסגירה). */\nvar CP = [['week', 'השבוע'], ['month', 'החודש'], ['all', 'הכול']];\nfunction closedIn(t, cp) {\n  if (cp === 'all') return true;\n  var u = day(t.updated); if (!u) return false;\n  return (day(S.data.today) - u) / 864e5 <= (cp === 'week' ? 7 : 31);\n}\nfunction byClosed(a, b) { return String(b.updated || '').localeCompare(String(a.updated || '')); }\nfunction closedLabel(t) { return t.status === 'בוטל' ? 'בוטלה' + (t.updated ? ' ב־' + fmt(t.updated) : '') : 'נסגרה' + (t.updated ? ' ב־' + fmt(t.updated) : ''); }\nfunction tileDef(k) { return TILES.filter(function (x) { return x[0] === k; })[0]; }\nfunction proj(id) { return (S.data.projects || []).filter(function (p) { return p.id === id; })[0]; }\nfunction catPill(t) { return t.category ? '<span class=\"pill\">' + (CATI[t.category] || '') + ' ' + esc(t.category) + '</span>' : '<span class=\"pill cat0\">לא סווג</span>'; }\n/** כפתור האחראי. בלשכה: רשימה מהירה לבחירה (כמו \"+ שיוך\" לפרויקט). אצל מנהל: מסך העדכון. */\nfunction ownPill(t, card) {\n  var office = S.data.mode === 'office', none = !t.owner;\n  var txt = none ? (office ? '+ אחראי' : 'אין אחראי') : (card ? 'אחראי: ' : '') + esc(t.owner);\n  return '<button class=\"pill own' + (none && office ? ' nd' : '') + '\" ' + (office ? 'data-ownp' : 'data-edit') + '=\"' + esc(t.id) + '\" aria-label=\"' + (none ? 'שיבוץ אחראי' : 'החלפת אחראי') + '\">' + txt + (card && !none ? ' ✎' : '') + '</button>';\n}\nfunction ocard(t) {\n  var n = days(t), o = day(t.opened), age = o ? Math.round((day(S.data.today) - o) / 864e5) : null, p = t.projectId && proj(t.projectId);\n  return '<article class=\"card p-' + PRC[t.priority || 'רגיל'] + (t.done ? ' done' : '') + (todayItem(t) ? ' rmd' : '') + '\"><div>' +\n    '<div class=\"hd\"><button class=\"body\" data-edit=\"' + esc(t.id) + '\" aria-label=\"עדכון: ' + esc(t.task) + '\"><div class=\"t\">' + esc(t.task) + '</div></button>' +\n    (p ? '<button class=\"pjh\" data-p=\"' + esc(p.id) + '\" aria-label=\"פרויקט: ' + esc(p.name) + '\">' + esc(p.name) + '</button>' : '') + '</div>' +\n    '<div class=\"meta\">' + prPill(t) + catPill(t) +\n    (t.forWho && t.forWho !== 'לשכה' ? '<span class=\"pill\">עבור ' + esc(t.forWho) + '</span>' : '') +\n    ownPill(t, true) +\n    (n !== null ? '<span class=\"pill' + (isLate(t) ? ' lt' : '') + '\">' + (isLate(t) ? 'באיחור · ' : 'עד ') + fmt(t.due) + '</span>' : isOpen(t) ? noDue() : '') +\n    remPill(t) + (p ? '' : '<button class=\"pill addp\" data-addp=\"' + esc(t.id) + '\">+ שיוך לפרויקט</button>') + clipBtn(t.id, t.fileCount) + '</div>' +\n    (t.statusDetail ? '<div class=\"det\">' + esc(t.statusDetail) + '</div>' : '') + remBox(t) + dueBox(t) +\n    '<div class=\"age' + (age >= 21 && isOpen(t) ? ' old' : '') + '\"><span class=\"src\">' + esc(srcLabel(t)) + '</span>' + (o ? ' · נפתחה ב־' + fmt(t.opened) + (isOpen(t) ? ' · לפני ' + age + ' ימים' : '') : '') + (isOpen(t) ? '' : ' · <b>' + closedLabel(t) + '</b>') + '</div>' +\n    '</div>' + okBtn(t) + '</article>';\n}\n/** שורת משימה בטבלה (מחשב). אותם כפתורים כמו בכרטיס, כך שכל הלחיצות עובדות אותו דבר. */\nfunction orow(t) {\n  var o = day(t.opened), age = o ? Math.round((day(S.data.today) - o) / 864e5) : null, p = t.projectId && proj(t.projectId);\n  var sub = [t.category ? (CATI[t.category] || '') + ' ' + t.category : 'לא סווג', t.forWho && t.forWho !== 'לשכה' ? 'עבור ' + t.forWho : '', srcLabel(t), isOpen(t) ? (age !== null ? 'נפתחה לפני ' + age + ' ימים' : '') : closedLabel(t)].filter(Boolean).join(' · ');\n  return '<tr data-row=\"' + esc(t.id) + '\" class=\"p-' + PRC[t.priority || 'רגיל'] + (t.done ? ' done' : '') + (todayItem(t) ? ' rmd' : '') + '\">' +\n    '<td>' + prPill(t) + '</td>' +\n    '<td class=\"tc\"><button class=\"body\" data-edit=\"' + esc(t.id) + '\">' + esc(t.task) + '</button>' + (t.remind && !remDue(t) ? ' ' + remPill(t) : '') + '<small>' + esc(sub) + '</small>' +\n      (t.statusDetail ? '<div class=\"det\">' + esc(t.statusDetail) + '</div>' : '') + remBox(t) + dueBox(t) + '</td>' +\n    '<td>' + (p ? '<button class=\"pill pj\" data-p=\"' + esc(p.id) + '\" title=\"' + esc(p.name) + '\">' + esc(p.name) + '</button>' : '<button class=\"pill addp\" data-addp=\"' + esc(t.id) + '\">+ שיוך</button>') + '</td>' +\n    '<td>' + ownPill(t, false) + '</td>' +\n    '<td>' + (t.due ? '<span class=\"pill' + (isLate(t) ? ' lt' : '') + '\">' + (isLate(t) ? 'באיחור · ' : 'עד ') + fmt(t.due) + '</span>' : isOpen(t) ? noDue() : '<span class=\"nb\">—</span>') + '</td>' +\n    '<td>' + clipBtn(t.id, t.fileCount) + '</td><td>' + okBtn(t) + '</td></tr>';\n}\nvar SORTS = { due: 'יעד', owner: 'אחראי', pj: 'פרויקט' };\nfunction sortRows(L) {\n  if (!S.sort) return L;\n  var key = { due: function (t) { return t.due || '9999'; }, owner: function (t) { return t.owner || 'תתת'; }, pj: function (t) { var p = t.projectId && proj(t.projectId); return p ? p.name : 'תתת'; } }[S.sort];\n  return L.slice().sort(function (a, b) { return key(a).localeCompare(key(b), 'he') || byPr(a, b); });\n}\nfunction th(k, label) { return '<th><button class=\"srt\" data-sort=\"' + k + '\" aria-pressed=\"' + (S.sort === k) + '\">' + label + (S.sort === k ? ' ▾' : '') + '</button></th>'; }\n/** רשימת משימות: טבלה במחשב, כרטיסים בנייד ובטאבלט. */\nfunction taskList(L, empty) {\n  if (!L.length) return '<div class=\"empty\"><b>' + (empty || 'אין כאן משימות') + '</b></div>';\n  if (!isDesk()) return '<div class=\"list\">' + L.map(ocard).join('') + '</div>';\n  return '<div class=\"tbl\"><table class=\"otbl\"><thead><tr>' + th('', 'עדיפות') + '<th>משימה</th>' + th('pj', 'פרויקט') + th('owner', 'אחראי') + th('due', 'יעד') + '<th>קבצים</th><th>בוצע</th></tr></thead><tbody>' +\n    sortRows(L).map(orow).join('') + '</tbody></table></div>';\n}\nfunction officeTasks() {\n  var T = S.data.tasks, open = T.filter(isOpen);\n  /* הקוביות סופרות לפי הסינונים שנבחרו (אדם, עבור, תאריך), כך שבחירת אדם הופכת אותן לפילוח של המשימות שלו. */\n  var F = function (t) { return passFilters(t) && (S.df === 'all' || dateOk(t, S.df)); };\n  var meetFor = function (w) { return open.filter(function (t) { return t.category === 'פגישה ותיאום' && t.forWho === w && F(t); }).length; };\n  var who = S.own.length ? ' של ' + S.own.map(function (n) { return n ? shortName(n, (S.data.office || []).concat(S.data.managers || [])) : 'בלי אחראי'; }).join(', ') : '';\n  var allTile = '<button class=\"tile all\" data-tile=\"\" aria-pressed=\"' + !S.tile + '\"><b>' + open.filter(F).length + '</b><span>📋 כל המשימות' + esc(who) + '</span></button>';\n  var tiles = TILES.map(function (x) {\n    var n = x[0] === 'closed' ? T.filter(x[3]).filter(passFilters).length : T.filter(x[3]).filter(F).length;\n    if (x[0] === 'meet') return '<div class=\"tile meet\" role=\"button\" tabindex=\"0\" data-tile=\"meet\" aria-pressed=\"' + (S.tile === 'meet') + '\"><b>' + n + '</b><span>' + x[2] + '</span><div class=\"who3\">' +\n      ['יהונתן', 'שגיא', 'עידו', 'לשכה'].map(function (w) { return '<button data-who=\"' + w + '\" aria-pressed=\"' + (S.tile === 'meet' && S.who.indexOf(w) !== -1) + '\">' + w + '<b>' + meetFor(w) + '</b></button>'; }).join('') + '</div></div>';\n    return '<button class=\"tile ' + x[1] + '\" data-tile=\"' + x[0] + '\" aria-pressed=\"' + (S.tile === x[0]) + '\"><b>' + n + '</b><span>' + x[2] + '</span></button>';\n  }).join('');\n  var L = S.tile ? T.filter(tileDef(S.tile)[3]) : open;\n  if (S.tile === 'meet' && S.who.length) L = L.filter(function (t) { return S.who.indexOf(t.forWho) !== -1; });\n  L = L.filter(passFilters);\n  var isCl = S.tile === 'closed';\n  if (isCl) L = L.filter(function (t) { return closedIn(t, S.cp); });\n  else if (S.df !== 'all') L = L.filter(function (t) { return dateOk(t, S.df); });\n  var tq = S.tq.trim();\n  if (tq) L = (isCl ? T.filter(function (t) { return !isOpen(t); }) : open).filter(function (t) { return matchTask(t, tq); });\n  L = L.slice().sort(isCl ? byClosed : byPr);\n  var title = tq ? 'חיפוש: ' + esc(tq) : (S.tile ? tileDef(S.tile)[2] + (S.tile === 'meet' && S.who.length ? ' · ' + S.who.join(', ') : '') : 'כל המשימות הפתוחות') + (S.tile === 'closed' ? ' · ' + CP.filter(function (x) { return x[0] === S.cp; })[0][1] : S.df !== 'all' ? ' · ' + DF.filter(function (x) { return x[0] === S.df; })[0][1] : '') + (tq ? '' : filterTitle());\n  var h = new Date().getHours(), greet = h < 12 ? 'בוקר טוב' : h < 17 ? 'צהריים טובים' : 'ערב טוב';\n  return '<div class=\"olay\"><aside class=\"oside\"><h1>' + greet + ', ' + esc(S.data.me.first) + '</h1><p class=\"sub\">' + open.length + ' משימות פתוחות · ' + T.filter(isLate).length + ' באיחור</p>' +\n    /* מחשב: \"כל המשימות\", מתחתיה סינון האחראים, ואחריהם שאר הקוביות. נייד: כל הקוביות בפס אחד. */\n    (isDesk() ? '<div class=\"tiles\">' + allTile + '</div><div class=\"ownbox\">' + ownChips(true) + '</div><div class=\"tiles\">' + tiles + '</div>' : '<div class=\"tiles\">' + allTile + tiles + '</div>') +\n    (isDesk() ? '<div class=\"sub fl\">עבור מי</div>' + forChips() + '<div class=\"sub fl\">תאריך יעד</div>' + dateChips() + '</aside><section class=\"omain\">'\n      : '</aside><section class=\"omain\">' + (tq ? '' : ownChips(false) + forChips() + dateChips())) +\n    (isCl ? '<div class=\"chips\" role=\"group\" aria-label=\"תקופת סגירה\">' + CP.map(function (c) {\n      return '<button class=\"chip\" data-cp=\"' + c[0] + '\" aria-pressed=\"' + (S.cp === c[0]) + '\">' + c[1] + '</button>'; }).join('') + '</div>' : '') +\n    '<div class=\"lh\"><h2>' + title + '</h2><span>' + L.length + (isDesk() ? ' · לחיצה על שורה ' + (isCl ? 'לפתיחה מחדש' : 'לעדכון') : '') + '</span></div>' +\n    taskList(L, tq ? 'לא נמצאו משימות. נסו מילה אחרת, שם פרויקט או תאריך כמו 12.12' : '') + '</section></div>';\n}\nfunction dateChips() {\n  return '<div class=\"chips\" role=\"group\" aria-label=\"סינון לפי תאריך יעד\">' + DF.map(function (c) {\n    return '<button class=\"chip\" data-df=\"' + c[0] + '\" aria-pressed=\"' + (S.df === c[0]) + '\">' + c[1] + '</button>'; }).join('') + '</div>';\n}\nfunction forChips() {\n  return '<div class=\"chips\" role=\"group\" aria-label=\"סינון לפי עבור מי\">' + [['all', 'הכול'], ['יהונתן', 'עבור יהונתן'], ['שגיא', 'עבור שגיא'], ['עידו', 'עבור עידו'], ['לשכה', 'לשכה']].map(function (c) {\n      return '<button class=\"chip\" data-for=\"' + c[0] + '\" aria-pressed=\"' + (c[0] === 'all' ? !S.forF.length : S.forF.indexOf(c[0]) !== -1) + '\">' + c[1] + '</button>'; }).join('') +\n    '<button class=\"chip\" data-nocat aria-pressed=\"' + S.nocat + '\">לא סווג</button></div>';\n}\n/* ---------- סינון לפי אחראי (בחירה מרובה) ---------- */\nfunction ownersOf(t) { return String(t.owner || '').split(/\\s*(?:,|\\/|\\+|&| ו(?=[א-ת]))\\s*/).map(function (x) { return x.trim(); }).filter(String); }\nfunction passFilters(t) {\n  if (S.own.length) {\n    var os = ownersOf(t);\n    if (!S.own.some(function (n) { return n === '' ? !os.length : os.indexOf(n) !== -1; })) return false;\n  }\n  if (S.forF.length && S.forF.indexOf(t.forWho) === -1) return false;\n  if (S.nocat && t.category) return false;\n  return true;\n}\nfunction shortName(n, all) {\n  var f = n.split(' ')[0];\n  return all.filter(function (x) { return x.split(' ')[0] === f; }).length > 1 ? n : f;\n}\n/** סינון לפי אחראי: שתי רשימות נפתחות (צוות הלשכה / מנהלים) עם בחירה מרובה, והנבחרים מוצגים כתגיות עם ✕. */\nfunction ownCount(n) {\n  return S.data.tasks.filter(function (t) { return isOpen(t) && (n === '' ? !ownersOf(t).length : ownersOf(t).indexOf(n) !== -1); }).length;\n}\nfunction ownGroup(g) { var D = S.data; return g === 'office' ? (D.office || []) : (D.managers || []); }\nfunction ownChips(desk) {\n  var lbl = function (g, txt) {\n    var n = ownGroup(g).filter(function (x) { return S.own.indexOf(x) !== -1; }).length;\n    return '<button class=\"osel' + (n ? ' on' : '') + '\" data-ownl=\"' + g + '\">' + txt + (n ? ' · ' + n + ' נבחרו' : '') + ' ▾</button>';\n  };\n  var tags = S.own.map(function (n) {\n    return '<button class=\"chip otag\" data-own=\"' + esc(n) + '\" aria-label=\"הסרת ' + esc(n || 'בלי אחראי') + ' מהסינון\">' + esc(n || 'בלי אחראי') + ' ✕</button>'; }).join('');\n  return (desk ? '<div class=\"sub fl\">אחראי</div>' : '') +\n    '<div class=\"osels\">' + lbl('office', '👥 צוות הלשכה') + lbl('mgr', '🏢 מנהלים') +\n    '<button class=\"osel none' + (S.own.indexOf('') !== -1 ? ' on' : '') + '\" data-ownnone aria-pressed=\"' + (S.own.indexOf('') !== -1) + '\">🚫 בלי אחראי · ' + ownCount('') + '</button></div>' +\n    (tags ? '<div class=\"chips otags\">' + tags + '<button class=\"chip\" data-own=\"*\">ניקוי</button></div>' : '<div class=\"det ohint\">בוחרים אדם ← רואים את כל המשימות שלו. לחיצה על קובייה מצמצמת.</div>');\n}\nfunction ownSheet(g) {\n  var all = (S.data.office || []).concat(S.data.managers || []);\n  var L = ownGroup(g).map(function (n) { return { n: n, c: ownCount(n) }; });\n  if (g === 'mgr') L.sort(function (a, b) { return (b.c > 0) - (a.c > 0) || a.n.localeCompare(b.n, 'he'); });\n  var el = document.createElement('div'); el.className = 'sheet';\n  var draw = function () {\n    return L.map(function (x) {\n      var on = S.own.indexOf(x.n) !== -1;\n      return '<label class=\"orow2' + (x.c ? '' : ' zero') + '\"><input type=\"checkbox\" data-ownc=\"' + esc(x.n) + '\"' + (on ? ' checked' : '') + '>' +\n        '<span>' + esc(x.n || 'בלי אחראי') + '</span><b>' + x.c + '</b></label>'; }).join('');\n  };\n  el.innerHTML = '<form novalidate><h2>' + (g === 'office' ? '👥 צוות הלשכה' : '🏢 מנהלים') + '</h2>' +\n    '<div class=\"det\" style=\"margin:0 0 6px\">אפשר לסמן כמה. המספר = משימות פתוחות.</div><div class=\"olist\">' + draw() + '</div>' +\n    '<button class=\"big\" type=\"button\" data-close>הצגת המשימות</button></form>';\n  document.body.appendChild(el);\n  el.addEventListener('change', function (e) {\n    var n = e.target.getAttribute('data-ownc'); if (n === null) return;\n    var i = S.own.indexOf(n); if (e.target.checked && i === -1) S.own.push(n); if (!e.target.checked && i !== -1) S.own.splice(i, 1);\n    S.tile = null; S.who = [];\n    saveFilters(); render();\n  });\n  el.addEventListener('click', function (e) { if (e.target === el || e.target.hasAttribute('data-close')) el.remove(); });\n  el.querySelector('form').addEventListener('submit', function (e) { e.preventDefault(); el.remove(); });\n}\n/** בחירת אחראי מהירה מתוך השורה: חיפוש, Enter = הראשון, צוות הלשכה ואז מנהלים. שומר ב-save הקיים. */\nfunction ownerPick(t) {\n  if (!t) return;\n  var D = S.data, cur = t.owner || '';\n  var off = D.office || [], mgr = (D.managers || []).slice().sort(function (a, b) { return (ownCount(b) > 0) - (ownCount(a) > 0) || a.localeCompare(b, 'he'); });\n  var el = document.createElement('div'); el.className = 'sheet';\n  var row = function (n) {\n    var c = ownCount(n);\n    return '<button type=\"button\" class=\"orow2' + (c ? '' : ' zero') + '\" data-opick=\"' + esc(n) + '\"' + (n === cur ? ' aria-pressed=\"true\" style=\"border-color:var(--g)\"' : '') + '>' +\n      '<span>' + esc(n) + (n === cur ? ' ✓' : '') + '</span><b>' + c + '</b></button>';\n  };\n  var draw = function (q) {\n    var f = function (L) { return L.filter(function (n) { return !q || n.indexOf(q) !== -1; }); };\n    var a = f(off), b = f(mgr);\n    return (a.length ? '<span class=\"opk\">👥 צוות הלשכה</span>' + a.map(row).join('') : '') +\n      (b.length ? '<span class=\"opk\">🏢 מנהלים</span>' + b.map(row).join('') : '') +\n      (a.length || b.length ? '' : '<div class=\"empty\">לא נמצא בלשונית \"אנשים\"</div>');\n  };\n  el.innerHTML = '<form novalidate><h2>' + (cur ? 'החלפת אחראי' : 'שיבוץ אחראי') + '</h2><div class=\"det\" style=\"margin:0 0 4px\">' + esc(t.task) + '</div>' +\n    '<input class=\"search\" id=\"oq\" type=\"search\" placeholder=\"חיפוש שם\" aria-label=\"חיפוש אחראי\">' +\n    (cur ? '<button type=\"button\" class=\"opt\" data-opick=\"\" style=\"margin-top:8px\">בלי אחראי</button>' : '') +\n    '<div class=\"olist\" id=\"ol\" style=\"margin-top:8px\">' + draw('') + '</div>' +\n    '<button class=\"big sec\" type=\"button\" data-close>סגירה</button></form>';\n  document.body.appendChild(el);\n  var oq = el.querySelector('#oq');\n  oq.addEventListener('input', function (e) { el.querySelector('#ol').innerHTML = draw(e.target.value.trim()); });\n  oq.addEventListener('keydown', function (e) {\n    if (e.key !== 'Enter') return; e.preventDefault();\n    var first = el.querySelector('#ol [data-opick]'); if (first) first.click();\n  });\n  if (WIDE.matches) setTimeout(function () { oq.focus(); }, 30);\n  el.addEventListener('click', function (e) {\n    var b = e.target.closest('[data-opick]');\n    if (b) {\n      el.remove(); var n = b.getAttribute('data-opick');\n      if (n !== cur) save(t, { owner: n }, n ? 'אחראי: ' + n : 'הוסר האחראי', false);\n      return;\n    }\n    if (e.target === el || e.target.hasAttribute('data-close')) el.remove();\n  });\n  el.querySelector('form').addEventListener('submit', function (e) { e.preventDefault(); });\n}\nfunction filterTitle() {\n  var parts = [];\n  if (S.own.length) parts.push('אחראי: ' + S.own.map(function (n) { return n || 'בלי אחראי'; }).join(', '));\n  if (S.forF.length) parts.push('עבור: ' + S.forF.join(', '));\n  if (S.nocat) parts.push('לא סווג');\n  return parts.length ? ' · ' + esc(parts.join(' · ')) + ' <button class=\"lnk\" data-clearf>נקה סינון</button>' : '';\n}\nvar FKEY = 'lishka-filters';\nfunction saveFilters() { lsSet(FKEY, JSON.stringify({ own: S.own, forF: S.forF, nocat: S.nocat, df: S.df })); }\nfunction loadFilters() {\n  try { var f = JSON.parse(lsGet(FKEY) || '{}');\n    if (Array.isArray(f.own)) S.own = f.own.map(String); if (Array.isArray(f.forF)) S.forF = f.forF.map(String);\n    S.nocat = !!f.nocat; if (DF.some(function (x) { return x[0] === f.df; })) S.df = f.df;\n  } catch (e) { /* בלי זיכרון */ }\n}\nfunction toggle(arr, v) { var i = arr.indexOf(v); if (i === -1) arr.push(v); else arr.splice(i, 1); }\nfunction pstats(id) {\n  var ts = S.data.tasks.filter(function (t) { return t.projectId === id; });\n  return { ts: ts, open: ts.filter(isOpen).length, late: ts.filter(isLate).length, done: ts.filter(function (t) { return t.done; }).length };\n}\nfunction officeProjects() {\n  if (S.prj && proj(S.prj)) return officeProject();\n  var q = S.q.trim(), P = S.data.projects || [];\n  var L = P.map(function (p) { var s = pstats(p.id); s.p = p; return s; }).filter(function (x) {\n    var p = x.p;\n    if (q && ![p.name, p.hood, p.owner].some(function (v) { return String(v || '').indexOf(q) !== -1; })) return false;\n    return S.pf === 'all' || (S.pf === 'khomesh' && p.type === 'חומש') || (S.pf === 'shotef' && p.type === 'שוטף') || (S.pf === 'open' && x.open) || (S.pf === 'late' && x.late);\n  });\n  L.sort(function (a, b) { return b.late - a.late || b.open - a.open || PR.indexOf(a.p.priority) - PR.indexOf(b.p.priority) || a.p.id.localeCompare(b.p.id); });\n  return '<h1>פרויקטים</h1><p class=\"sub\">' + P.length + ' פרויקטים · ' + P.filter(function (p) { return pstats(p.id).open; }).length + ' עם משימות פתוחות</p>' +\n    '<input class=\"search\" id=\"q\" placeholder=\"חיפוש לפי שם, שכונה או אחראי\" value=\"' + esc(S.q) + '\" aria-label=\"חיפוש פרויקט\">' +\n    '<div class=\"chips\" style=\"margin-top:10px\">' + [['all', 'הכול'], ['open', 'עם משימות פתוחות'], ['late', 'עם משימות באיחור'], ['khomesh', 'חומש'], ['shotef', 'שוטף']].map(function (c) {\n      return '<button class=\"chip\" data-pf=\"' + c[0] + '\" aria-pressed=\"' + (S.pf === c[0]) + '\">' + c[1] + '</button>'; }).join('') + '</div>' +\n    '<div class=\"list plist\">' + (L.slice(0, 80).map(function (x) {\n      var p = x.p;\n      return '<button class=\"prj\" data-p=\"' + esc(p.id) + '\"><b style=\"font-weight:500\">' + esc(p.name) + '</b>' +\n        '<div class=\"row\"><span>' + esc([p.type, p.status, p.hood].filter(Boolean).join(' · ')) + '</span><span>' +\n        (x.ts.length ? x.open + ' פתוחות' + (x.late ? ' · <b style=\"color:var(--red)\">' + x.late + ' באיחור</b>' : '') : 'אין משימות') + '</span></div>' +\n        (x.ts.length ? '<div class=\"bar\"><i style=\"width:' + (x.done / x.ts.length * 100) + '%\"></i></div>' : '') + '</button>';\n    }).join('') || '<div class=\"empty\"><b>לא נמצאו פרויקטים</b></div>') + '</div>';\n}\nfunction officeProject() {\n  var p = proj(S.prj), s = pstats(p.id);\n  var op = s.ts.filter(isOpen).sort(byPr), cl = s.ts.filter(function (t) { return !isOpen(t); });\n  var cost = money(p.cost) || 'לא צוין', fc = p.fundCalc || {};\n  return '<div class=\"pjlay\"><aside class=\"pjside\"><button class=\"back\" id=\"bk\">→ כל הפרויקטים</button><h1 style=\"font-size:24px\">' + esc(p.name) + '</h1>' +\n    '<button class=\"big sec\" type=\"button\" data-pedit=\"' + esc(p.id) + '\" style=\"margin-top:8px\">✎ עריכת פרטי הפרויקט</button>' +\n    '<div class=\"facts\"><div>סטטוס<b>' + esc(p.status || 'לא צוין') + '</b></div><div>אחראי<b>' + esc(p.owner || 'לא צוין') + '</b></div>' +\n    '<div>סוג<b>' + esc(p.type || 'לא צוין') + '</b></div><div>שכונה<b>' + esc(p.hood || 'לא צוין') + '</b></div>' +\n    '<div>אגף<b>' + esc(p.dep || 'לא צוין') + '</b></div><div>משרד ממשלתי<b>' + esc(p.gov || 'לא צוין') + '</b></div>' +\n    '<div>עלות<b>' + esc(cost) + '</b></div><div>עדיפות<b>' + esc(p.priority || 'רגיל') + '</b></div>' +\n    (money(fc['סה\"כ מימון']) ? '<div>סה\"כ מימון<b>' + esc(money(fc['סה\"כ מימון'])) + '</b></div><div>פער מול עלות<b>' + esc(money(fc['פער מול עלות']) || '—') + '</b></div>' : '') +\n    (fc['מקורות מימון'] ? '<div style=\"grid-column:1/-1\">מקורות מימון<b>' + esc(fc['מקורות מימון']) + '</b></div>' : '') +\n    (p.notes ? '<div style=\"grid-column:1/-1\">הערות<b>' + esc(p.notes) + '</b></div>' : '') + '</div>' +\n    (s.ts.length ? '<div class=\"row\"><span>' + s.done + ' מתוך ' + s.ts.length + ' משימות הושלמו</span><span>' + Math.round(s.done / s.ts.length * 100) + '%</span></div>' +\n      '<div class=\"bar\" style=\"margin:6px 0 4px\"><i style=\"width:' + (s.done / s.ts.length * 100) + '%\"></i></div>' : '') +\n    '</aside><section class=\"pjmain\">' +\n    (s.ts.length ? '<div class=\"lh\"><h2>משימות פתוחות</h2><span>' + op.length + '</span></div><div style=\"margin-top:8px\">' + taskList(op, 'אין משימות פתוחות') + '</div>' +\n      (cl.length ? '<details><summary>' + (S.data.mode === 'office' ? 'נסגרו' : 'הושלמו לאחרונה') + ' (' + cl.length + ')</summary>' + taskList(cl.slice().sort(byClosed)) + '</details>' : '')\n      : '<div class=\"empty\"><b>עוד אין משימות בפרויקט</b>אפשר לשייך משימה קיימת דרך \"+ שיוך לפרויקט\"</div>') +\n    (S.data.create && S.data.create.task ? '<button class=\"big addt\" type=\"button\" data-newtask=\"' + esc(p.id) + '\">➕ משימה חדשה בפרויקט</button>' : '') +\n    '<div class=\"lh\"><h2>📎 קבצים</h2><span id=\"pfc\"></span></div>' +\n    '<div class=\"pfiles\" id=\"pfiles\"><div class=\"upst\">טוען קבצים...</div></div>' +\n    '<button class=\"big sec\" type=\"button\" data-files=\"' + esc(p.id) + '\" style=\"margin-top:10px\">📎 צירוף קובץ לפרויקט</button></section></div>';\n}\nfunction renderOffice() {\n  $('scr').innerHTML = S.v === 'tasks' ? officeTasks() : officeProjects();\n  if (S.v === 'prj' && S.prj && $('pfiles')) inlineFiles(S.prj);\n  var nav = $('nav');\n  if (!nav) {\n    nav = document.createElement('nav'); nav.id = 'nav'; nav.className = 'nav'; nav.setAttribute('aria-label', 'ניווט');\n    nav.innerHTML = '<button data-v=\"tasks\"><svg viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\" aria-hidden=\"true\"><rect x=\"3\" y=\"3\" width=\"7\" height=\"7\" rx=\"2\"/><rect x=\"14\" y=\"3\" width=\"7\" height=\"7\" rx=\"2\"/><rect x=\"3\" y=\"14\" width=\"7\" height=\"7\" rx=\"2\"/><rect x=\"14\" y=\"14\" width=\"7\" height=\"7\" rx=\"2\"/></svg>משימות</button>' +\n      '<button data-v=\"prj\"><svg viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\" stroke-linejoin=\"round\" aria-hidden=\"true\"><path d=\"M3 7l9-4 9 4-9 4-9-4zM3 12l9 4 9-4M3 17l9 4 9-4\"/></svg>פרויקטים</button>';\n    document.body.appendChild(nav);\n    document.body.classList.add('office');\n  }\n  nav.querySelectorAll('button').forEach(function (b) { b.setAttribute('aria-current', b.getAttribute('data-v') === S.v); });\n}\n\n/** ניווט עליון (טאבלט ומחשב): לשוניות, חיפוש משימה וכפתור \"חדש\". נבנה פעם אחת, כדי שהחיפוש לא יאבד פוקוס. */\nfunction topNav() {\n  var n = $('dnav'); if (!n) return;\n  var office = S.data.mode === 'office', c = S.data.create || {};\n  if (!n.getAttribute('data-ready')) {\n    n.setAttribute('data-ready', '1');\n    n.innerHTML = (office ? '<div class=\"tabs\" role=\"tablist\"><button data-v=\"tasks\">משימות</button><button data-v=\"prj\">פרויקטים</button></div>' : '') +\n      '<div class=\"end\"><input class=\"tq\" id=\"tq\" type=\"search\" placeholder=\"🔍 חיפוש: משימה, אחראי, פרויקט, תאריך\" aria-label=\"חיפוש משימה לפי שם, אחראי, פרויקט, סוג, עבור מי או תאריך יעד\">' +\n      (c.task || c.project ? '<button class=\"newb\" type=\"button\" data-new>➕ חדש</button>' : '') + (office ? '<button class=\"newb\" id=\"rptbtn\" type=\"button\" onclick=\"doReport()\" style=\"background:#0a7a9e;margin-right:4px\">דוח סטטוס</button>' : '') + '</div>';\n  }\n  n.querySelectorAll('[data-v]').forEach(function (b) { b.setAttribute('aria-current', b.getAttribute('data-v') === S.v); });\n}\nfunction render() {\n  if (S.data.mode === 'office') renderOffice(); else renderOwner();\n  topNav();\n  installBanner();\n  var c = S.data.create || {};\n  if ((c.task || c.project) && !$('fab')) {\n    var f = document.createElement('button');\n    f.id = 'fab'; f.className = 'fab'; f.type = 'button'; f.setAttribute('aria-label', 'פתיחת משימה או פרויקט חדשים'); f.textContent = '+';\n    document.body.appendChild(f); document.body.classList.add('hasfab');\n  }\n}\n\n/* ---------- פתיחת משימה / פרויקט ---------- */\nfunction allProjects() { return S.data.mode === 'office' ? (S.data.projects || []) : (S.data.projectList || []); }\nfunction createErr(e) {\n  var m = String(e && e.message || e || '');\n  if (m.indexOf('KEY') !== -1) return 'הקישור כבר לא תקף. פנו ללשכה.';\n  if (/חסר|לא נמצא|לא מוכר|לא תקין|הרשאה|כבר יש|עסוקה/.test(m)) return m;\n  return 'לא נשמר. בדקו חיבור ונסו שוב.';\n}\nfunction newMenu() {\n  var c = S.data.create || {};\n  if (c.task && !c.project) { newTaskSheet(S.v === 'prj' ? S.prj : null); return; }\n  if (c.project && !c.task) { newProjectSheet(); return; }\n  var el = document.createElement('div'); el.className = 'sheet';\n  el.innerHTML = '<form novalidate><h2>מה לפתוח?</h2><div class=\"opts\">' +\n    '<button type=\"button\" class=\"opt\" data-mk=\"t\">📝 משימה חדשה</button><button type=\"button\" class=\"opt\" data-mk=\"p\">📁 פרויקט חדש</button>' +\n    (S.data.mode === 'office' ? '<button type=\"button\" class=\"opt\" data-mk=\"m\">📄 משימות מסיכום פגישה</button>' : '') + '</div>' +\n    '<button class=\"big sec\" type=\"button\" data-close>סגירה</button></form>';\n  document.body.appendChild(el);\n  el.addEventListener('click', function (e) {\n    var b = e.target.closest('[data-mk]');\n    if (b) { el.remove(); var mk = b.getAttribute('data-mk'); if (mk === 't') newTaskSheet(S.v === 'prj' ? S.prj : null); else if (mk === 'm') meetingSheet(); else newProjectSheet(); return; }\n    if (e.target === el || e.target.hasAttribute('data-close')) el.remove();\n  });\n  el.querySelector('form').addEventListener('submit', function (e) { e.preventDefault(); });\n}\n/* ---------- משימות מסיכום פגישה (לשכה) ----------\n * שלב 1: קובץ Word או הדבקת הטבלה. השרת מוצא את טבלת המשימות ומתאים עמודות ואחראים (meeting.gs).\n * שלב 2: שורה לכל משימה, עם ☑ ותיקון שדות. רק מה שמסומן נכתב, בבת אחת (waCreateTasks). */\nfunction isoAdd(n) { var d = day(S.data.today); d.setDate(d.getDate() + n); return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2); }\n/** יעד מוצע כשאין בסיכום: דחוף מחר, גבוה עד חמישי הקרוב, רגיל עוד שבועיים, נמוך עוד חודש. */\nfunction suggestDue(pr) {\n  if (pr === 'דחוף') return isoAdd(1);\n  if (pr === 'גבוה') { var w = day(S.data.today).getDay(), n = (4 - w + 7) % 7; return isoAdd(n < 2 ? n + 7 : n); }\n  return isoAdd(pr === 'נמוך' ? 30 : 14);\n}\nfunction words(s) { return String(s || '').replace(/[^֐-׿a-z0-9 ]+/gi, ' ').split(/\\s+/).filter(function (w) { return w.length > 2; }); }\n/** משימה פתוחה דומה: לפחות 2 מילים משותפות, ורוב המילים של הקצרה מביניהן. */\nfunction similar(a, b) {\n  var A = words(a), B = words(b); if (A.length < 2 || B.length < 2) return false;\n  var same = A.filter(function (w) { return B.indexOf(w) !== -1; }).length;\n  return same >= 2 && same / Math.min(A.length, B.length) >= 0.75;\n}\nfunction findDup(text) {\n  return S.data.tasks.filter(isOpen).filter(function (t) { return similar(text, t.task); })[0] || null;\n}\n/** טבלאות HTML מהדבקה (Word מדביק טבלה אמיתית) -> מערך טבלאות של שורות ותאים. */\nfunction pastedTables(html, text) {\n  var out = [];\n  if (html) {\n    var doc = new DOMParser().parseFromString(html, 'text/html');\n    doc.querySelectorAll('table').forEach(function (tb) {\n      var rows = [];\n      tb.querySelectorAll('tr').forEach(function (tr) {\n        rows.push(Array.prototype.map.call(tr.querySelectorAll('td,th'), function (c) {\n          var ps = c.querySelectorAll('p');\n          return (ps.length ? Array.prototype.map.call(ps, function (p) { return p.textContent; }).join(' ') : c.textContent).replace(/\\s+/g, ' ').trim();\n        }));\n      });\n      if (rows.length) out.push(rows);\n    });\n  }\n  if (!out.length && /\\t/.test(text || '')) out.push(text.split(/\\r?\\n/).map(function (l) { return l.split('\\t'); }));\n  return out;\n}\nfunction meetingSheet() {\n  var el = document.createElement('div'); el.className = 'sheet';\n  el.innerHTML = '<form novalidate><h2>📄 משימות מסיכום פגישה</h2>' +\n    '<div class=\"det\" style=\"margin:0 0 4px\">מעלים את קובץ ה-Word של הסיכום, או מעתיקים מ-Word את טבלת המשימות ומדביקים. בשלב הבא בוחרים מה להכניס.</div>' +\n    '<label class=\"f\">שם הפגישה<input id=\"mt-name\" maxlength=\"80\" placeholder=\"למשל: ישיבת מתנ&quot;ס\"></label>' +\n    '<label class=\"f\">תאריך הפגישה<input type=\"date\" id=\"mt-date\" value=\"' + esc(S.data.today) + '\"></label>' +\n    '<div class=\"f\"><span>כל המשימות בסיכום שייכות לאותו פרויקט?</span><div class=\"yn\">' +\n      '<button type=\"button\" class=\"opt\" data-one=\"no\" aria-pressed=\"true\">לא, כל משימה לפרויקט שלה</button>' +\n      '<button type=\"button\" class=\"opt\" data-one=\"yes\" aria-pressed=\"false\">כן, לפרויקט אחד</button></div>' +\n      '<button type=\"button\" class=\"pjf\" id=\"mt-pj\" hidden>בחירת הפרויקט ▾</button></div>' +\n    '<label class=\"big upl\" for=\"mt-file\">📎 העלאת קובץ Word</label><input type=\"file\" id=\"mt-file\" accept=\".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document\" hidden>' +\n    '<div class=\"or\"><span>או</span></div>' +\n    '<div class=\"paste\" id=\"mt-paste\" contenteditable=\"true\" role=\"textbox\" aria-label=\"הדבקת טבלת המשימות\" data-ph=\"📋 לחצו כאן והדביקו את טבלת המשימות\"></div>' +\n    '<div class=\"ferr\" id=\"mt-err\" role=\"alert\"></div>' +\n    '<button class=\"big sec\" type=\"button\" data-close>ביטול</button></form>';\n  document.body.appendChild(el);\n  var err = $('mt-err'), busy = false, one = false, onePid = '';\n  var pjLbl = function () { var p = onePid && proj(onePid); $('mt-pj').textContent = p ? '📁 ' + p.name + ' · החלפה' : 'בחירת הפרויקט ▾'; };\n  /* \"כן\" בלי פרויקט: לא מתחילים לקרוא, כדי שלא יגיעו למסך הבדיקה בלי השיוך שהתכוונו אליו */\n  var ready = function () { if (one && !onePid) { err.textContent = 'בחרו את הפרויקט, או סמנו \"לא\".'; return false; } return true; };\n  var wait = function (msg) { busy = !!msg; err.className = 'ferr' + (msg ? ' info' : ''); err.textContent = msg || ''; };\n  var fail = function (e) { wait(''); err.textContent = createErr(e); };\n  var got = function (res) {\n    wait('');\n    if (!res.rows.length) { err.textContent = res.found ? 'הטבלה נמצאה, אבל אין בה משימות.' : 'לא מצאתי טבלת משימות. צריך טבלה עם כותרות כמו \"משימה\" ו\"אחראי\".'; return; }\n    var name = $('mt-name').value.trim() || res.title || '', date = res.date || $('mt-date').value;\n    el.remove(); reviewSheet(res.rows, name, date, one ? onePid : '');\n  };\n  $('mt-file').addEventListener('change', function () {\n    var f = this.files[0]; this.value = '';\n    if (!f || busy || !ready()) return;\n    if (!/\\.docx$/i.test(f.name)) { err.textContent = 'צריך קובץ Word (‎.docx). ל-PDF: פותחים, מעתיקים את הטבלה ומדביקים כאן.'; return; }\n    if (f.size > 10 * 1024 * 1024) { err.textContent = 'הקובץ גדול מ-10MB'; return; }\n    wait('קורא את הקובץ...');\n    var r = new FileReader();\n    r.onload = function () { google.script.run.withSuccessHandler(got).withFailureHandler(fail).waParseMeetingDoc(K, { name: f.name, mimeType: f.type, dataBase64: String(r.result).split(',')[1] }); };\n    r.onerror = function () { fail('לא נקרא'); };\n    r.readAsDataURL(f);\n  });\n  $('mt-paste').addEventListener('paste', function (e) {\n    e.preventDefault();\n    if (busy || !ready()) return;\n    var cd = e.clipboardData || window.clipboardData;\n    var tables = pastedTables(cd.getData('text/html'), cd.getData('text/plain'));\n    if (!tables.length) { err.textContent = 'לא זוהתה טבלה. ב-Word מסמנים את הטבלה עצמה, מעתיקים ומדביקים כאן.'; return; }\n    wait('מחפש את המשימות...');\n    google.script.run.withSuccessHandler(got).withFailureHandler(fail).waMapMeetingTable(K, tables);\n  });\n  $('mt-paste').addEventListener('input', function () { this.textContent = ''; });\n  el.addEventListener('click', function (e) {\n    var o = e.target.closest('[data-one]');\n    if (o) {\n      one = o.getAttribute('data-one') === 'yes'; err.textContent = '';\n      el.querySelectorAll('[data-one]').forEach(function (b) { b.setAttribute('aria-pressed', String(b === o)); });\n      $('mt-pj').hidden = !one; pjLbl();\n      if (one && !onePid) projectPick({ task: 'כל המשימות בסיכום' }, function (v) { onePid = v; pjLbl(); });\n      return;\n    }\n    if (e.target.closest('#mt-pj')) { projectPick({ task: 'כל המשימות בסיכום' }, function (v) { onePid = v; err.textContent = ''; pjLbl(); }, onePid); return; }\n    if (e.target === el || e.target.hasAttribute('data-close')) el.remove();\n  });\n  el.querySelector('form').addEventListener('submit', function (e) { e.preventDefault(); });\n}\nfunction optsHtml(opts, cur) {\n  return opts.map(function (o) { return '<option value=\"' + esc(o[0]) + '\"' + (o[0] === cur ? ' selected' : '') + '>' + esc(o[1]) + '</option>'; }).join('');\n}\nfunction reviewSheet(rows, name, date, onePid) {\n  var D = S.data;\n  var R = rows.map(function (r, i) {\n    var pr = /דחוף/.test(r.notes || '') ? 'דחוף' : 'רגיל', dup = findDup(r.task), dupRow = -1;\n    for (var j = 0; j < i && !dup && dupRow < 0; j++) if (similar(r.task, rows[j].task)) dupRow = j;\n    return { on: !dup && dupRow < 0, dupRow: dupRow, task: r.task, owner: r.owner || '', ownerRaw: r.ownerRaw || '', due: r.due || suggestDue(pr), sug: !r.due,\n      priority: pr, category: '', forWho: 'לשכה', pid: onePid || '', dup: dup };\n  });\n  var people = [['', 'בלי אחראי']].concat((D.people || []).map(function (n) { return [n, n]; }));\n  var cats = [['', 'לא סווג']].concat((D.categories || []).map(function (c) { return [c, (CATI[c] || '') + ' ' + c]; }));\n  var el = document.createElement('div'); el.className = 'sheet';\n  /* U = פרויקטים שכבר נבחרו בפגישה הזו (לצ'יפים בכל שורה). allPid = \"כל המשימות לפרויקט אחד\" (התשובה \"כן\" במסך הקודם). */\n  var U = [], allPid = onePid || '';\n  var use = function (pid) { if (pid && U.indexOf(pid) === -1) U.push(pid); };\n  var rowHtml = function (r, i) {\n    var p = r.pid && proj(r.pid), miss = !r.owner && r.ownerRaw;\n    var chips = U.filter(function (id) { return id !== r.pid && proj(id); }).slice(-5).map(function (id) {\n      return '<button type=\"button\" class=\"chip\" data-pjc=\"' + esc(id) + '\">📁 ' + esc(proj(id).name) + '</button>'; }).join('');\n    return '<div class=\"mrow' + (r.on ? '' : ' off') + '\" data-i=\"' + i + '\">' +\n      '<label class=\"mchk\"><input type=\"checkbox\" data-f=\"on\"' + (r.on ? ' checked' : '') + ' aria-label=\"להכניס את המשימה\"><textarea data-f=\"task\" rows=\"2\" maxlength=\"500\" aria-label=\"המשימה\">' + esc(r.task) + '</textarea></label>' +\n      (r.dup ? '<div class=\"mwarn\">⚠ אולי כפול: ' + esc(r.dup.id) + ' \"' + esc(r.dup.task.slice(0, 60)) + '\"</div>' : '') +\n      (r.dupRow >= 0 ? '<div class=\"mwarn\">⚠ כפול לשורה ' + (r.dupRow + 1) + ' בסיכום הזה</div>' : '') +\n      '<div class=\"mgrid\">' +\n      '<label class=\"ms' + (miss ? ' warn' : '') + '\">אחראי' + (miss ? ' <small>בסיכום: \"' + esc(r.ownerRaw) + '\"</small>' : '') + '<select data-f=\"owner\">' + optsHtml(people, r.owner) + '</select></label>' +\n      '<label class=\"ms' + (r.sug ? ' warn' : '') + '\">יעד' + (r.sug ? ' <small>מוצע</small>' : '') + '<input type=\"date\" data-f=\"due\" value=\"' + esc(r.due) + '\"></label>' +\n      '<label class=\"ms\">עדיפות<select data-f=\"priority\">' + optsHtml(PR.map(function (x) { return [x, PRL[x]]; }), r.priority) + '</select></label>' +\n      '<label class=\"ms\">סוג<select data-f=\"category\">' + optsHtml(cats, r.category) + '</select></label>' +\n      '<label class=\"ms\">עבור<select data-f=\"forWho\">' + optsHtml((D.forList || ['לשכה']).map(function (w) { return [w, w]; }), r.forWho) + '</select></label>' +\n      '<div class=\"ms\">פרויקט<button type=\"button\" class=\"pjf\" data-pj>' + (p ? '📁 ' + esc(p.name) : 'בחירה ▾') + '</button></div></div>' +\n      (chips ? '<div class=\"mpj\"><span>מהפגישה:</span>' + chips + '</div>' : '') + '</div>';\n  };\n  var count = function () { return R.filter(function (r) { return r.on; }).length; };\n  var pjSum = function () {\n    var by = {}, none = 0;\n    R.forEach(function (r) { if (!r.on) return; if (r.pid && proj(r.pid)) by[r.pid] = (by[r.pid] || 0) + 1; else none++; });\n    var parts = Object.keys(by).map(function (id) { return by[id] + ' ב' + proj(id).name; });\n    if (none) parts.push(none + ' בלי פרויקט');\n    return parts.length ? '📁 שיוך: ' + parts.join(', ') : '';\n  };\n  var summary = function () {\n    var dups = R.filter(function (r) { return r.dup || r.dupRow >= 0; }).length, warn = R.filter(function (r) { return r.on && ((!r.owner && r.ownerRaw) || r.sug); }).length;\n    return 'סמנו מה להכניס ובדקו את השדות. ' + (warn ? '<b class=\"wtxt\">' + warn + ' שדות בכתום</b> כדאי לבדוק. ' : '') + (dups ? dups + ' שנראות כפולות לא מסומנות.' : '');\n  };\n  var draw = function () {\n    el.innerHTML = '<form novalidate class=\"wide\"><h2>📄 נמצאו ' + R.length + ' משימות</h2>' +\n      '<label class=\"f\">מקור (נכתב בכל משימה)<input id=\"mr-src\" maxlength=\"100\" value=\"' + esc('סיכום פגישה ' + (name ? name + ' ' : '') + (date ? fmt(date) : '')) + '\"></label>' +\n      (allPid && proj(allPid) ? '<div class=\"mbulk\"><b>📁 כל המשימות: ' + esc(proj(allPid).name) + '</b> <button type=\"button\" class=\"lnk\" data-pjall>החלפה</button>' +\n          '<div class=\"det\">משימה ששייכת לפרויקט אחר: בוחרים לה פרויקט בשורה שלה.</div></div>'\n        : '<div class=\"det\">בוחרים פרויקט בכל שורה. פרויקט שנבחר פעם אחת יופיע כקיצור בשאר השורות.</div>') +\n      '<div class=\"det\" id=\"mr-sum\">' + summary() + '</div>' +\n      R.map(rowHtml).join('') + '<div class=\"det\" id=\"mr-pjs\">' + esc(pjSum()) + '</div><div class=\"ferr\" id=\"mr-err\" role=\"alert\"></div>' +\n      '<button class=\"big\" type=\"submit\"' + (count() ? '' : ' disabled') + '>הוספת ' + count() + ' משימות</button><button class=\"big sec\" type=\"button\" data-close>ביטול</button></form>';\n  };\n  draw(); document.body.appendChild(el);\n  var src = function () { return $('mr-src').value; };\n  var keep = function (fn) { var v = src(), y = el.querySelector('form').scrollTop; fn(); $('mr-src').value = v; el.querySelector('form').scrollTop = y; };\n  el.addEventListener('change', function (e) {\n    var row = e.target.closest('[data-i]'), f = e.target.getAttribute('data-f'); if (!row || !f) return;\n    var r = R[+row.getAttribute('data-i')];\n    if (f === 'on') { r.on = e.target.checked; keep(draw); return; }\n    r[f] = e.target.value;\n    /* תאריך: בלי לצייר מחדש. הדפדפן שולח change באמצע ההקלדה (אחרי \"3\" מתוך \"31\"), וציור מחדש היה מוחק את הפוקוס והספרות הבאות הולכות לאיבוד. */\n    if (f === 'due') {\n      r.sug = false;\n      var lb = e.target.closest('label'); lb.classList.remove('warn'); var sm = lb.querySelector('small'); if (sm) sm.remove();\n      $('mr-sum').innerHTML = summary(); return;\n    }\n    if (f === 'priority' && r.sug) r.due = suggestDue(r.priority);\n    if (f === 'owner' || f === 'priority') keep(draw);\n  });\n  el.addEventListener('input', function (e) {\n    var row = e.target.closest('[data-i]'); if (row && e.target.getAttribute('data-f') === 'task') R[+row.getAttribute('data-i')].task = e.target.value;\n  });\n  el.addEventListener('click', function (e) {\n    var b = e.target.closest('[data-pj]');\n    if (b) { var r = R[+b.closest('[data-i]').getAttribute('data-i')]; projectPick({ task: r.task }, function (v) { r.pid = v; r.man = true; use(v); keep(draw); }, r.pid); return; }\n    var c = e.target.closest('[data-pjc]');\n    if (c) { var rc = R[+c.closest('[data-i]').getAttribute('data-i')]; rc.pid = c.getAttribute('data-pjc'); rc.man = true; keep(draw); return; }\n    if (e.target.closest('[data-pjall]')) {\n      projectPick({ task: 'כל המשימות (חוץ ממה שבחרתם לו פרויקט אחר)' }, function (v) {\n        if (!v) return;\n        R.forEach(function (r) { if (!r.man) r.pid = v; });\n        allPid = v; keep(draw);\n      }, allPid);\n      return;\n    }\n    if (e.target === el || e.target.hasAttribute('data-close')) el.remove();\n  });\n  /* Enter בשדה (תאריך, מקור) שולח טופס בדפדפן = \"הוספת כל המשימות\" בלי שהתכוונו. כאן מוסיפים רק בלחיצה על הכפתור. */\n  el.addEventListener('keydown', function (e) {\n    if (e.key === 'Enter' && e.target.tagName === 'INPUT') e.preventDefault();\n  });\n  el.addEventListener('submit', function (e) {\n    e.preventDefault();\n    if (e.submitter && e.submitter.type !== 'submit') return;\n    var sel = R.filter(function (r) { return r.on; }), err = $('mr-err');\n    var bad = sel.filter(function (r) { return !r.task.trim() || !r.due; })[0];\n    if (bad) { err.textContent = 'בכל משימה מסומנת צריך תיאור ותאריך יעד.'; return; }\n    var btn = el.querySelector('[type=submit]'); btn.disabled = true; btn.textContent = 'מוסיף...'; err.textContent = '';\n    var data = sel.map(function (r) { return { task: r.task.trim(), owner: r.owner, due: r.due, priority: r.priority, category: r.category, forWho: r.forWho, projectId: r.pid }; });\n    google.script.run.withSuccessHandler(function (out) {\n      out.forEach(function (t) { D.tasks.push(t); });\n      el.remove(); render();\n      toast('נוספו ' + out.length + ' משימות' + (out.length ? ': ' + out[0].id + (out.length > 1 ? ' עד ' + out[out.length - 1].id : '') : ''));\n    }).withFailureHandler(function (er) { btn.disabled = false; btn.textContent = 'הוספת ' + sel.length + ' משימות'; err.textContent = createErr(er); })\n      .waCreateTasks(K, data, { source: src() });\n  });\n}\n\n/** צירוף קבצים בטופס פתיחה: הקבצים מוכנים (תמונה מוקטנת) כבר בבחירה, ועולים אחרי שהמשימה/הפרויקט נוצרו ויש מזהה. */\nfunction attachBox(el, pre) {\n  var Q = [], busy = 0, box = el.querySelector('#' + pre + '-att'), err = el.querySelector('#' + pre + '-err');\n  var draw = function () {\n    box.innerHTML = Q.map(function (f, i) {\n      var img = /^image\\//.test(f.p.mimeType) ? '<img alt=\"\" src=\"data:' + f.p.mimeType + ';base64,' + f.p.dataBase64 + '\">' : '📄';\n      return '<div class=\"fi\">' + img + '<span>' + esc(f.p.name) + '</span><button type=\"button\" data-rmf=\"' + i + '\" aria-label=\"הסרת ' + esc(f.p.name) + '\">✕</button></div>';\n    }).join('') + (busy ? '<div class=\"upst\">מכין ' + busy + ' קבצים...</div>' : '');\n  };\n  el.querySelector('#' + pre + '-fin').addEventListener('change', function (e) {\n    var files = [].slice.call(e.target.files || []); e.target.value = '';\n    files.forEach(function (f) {\n      busy++; draw();\n      prepFile(f, function (payload, er) { busy--; if (payload) Q.push({ p: payload }); else err.textContent = f.name + ': ' + upErr(er); draw(); });\n    });\n  });\n  el.addEventListener('click', function (e) { var b = e.target.closest('[data-rmf]'); if (b) { Q.splice(+b.getAttribute('data-rmf'), 1); draw(); } });\n  return { list: function () { return Q.map(function (f) { return f.p; }); }, busy: function () { return busy > 0; } };\n}\nfunction attachHtml(pre) {\n  return '<div class=\"f\" id=\"' + pre + '-ab\"><span>קבצים (לא חובה)</span><label class=\"attb\">📎 צירוף תמונה או PDF' +\n    '<input type=\"file\" id=\"' + pre + '-fin\" accept=\"image/*,application/pdf\" multiple></label><div class=\"att\" id=\"' + pre + '-att\"></div></div>';\n}\n/** העלאה אחד-אחד אחרי היצירה. progress(i, n) לפני כל קובץ; done(okN, lastErr) בסוף. */\nfunction uploadAll(targetId, list, progress, done) {\n  var i = 0, okN = 0, lastErr = '';\n  var next = function () {\n    if (i >= list.length) { done(okN, lastErr); return; }\n    var f = list[i++];\n    progress(i, list.length);\n    google.script.run.withSuccessHandler(function (files) { okN++; FC[targetId] = files || []; setCount(targetId, FC[targetId]); next(); })\n      .withFailureHandler(function (er) { lastErr = upErr(er); next(); }).waUploadFile(K, targetId, f);\n  };\n  next();\n}\nfunction afterUpload(kind, id, n, okN, lastErr) {\n  if (!n) { toast('נפתח' + (kind === 'task' ? 'ה משימה ' : ' פרויקט ') + id); return; }\n  if (okN === n) { toast('נפתח' + (kind === 'task' ? 'ה משימה ' : ' פרויקט ') + id + (n === 1 ? ' עם קובץ מצורף' : ' עם ' + n + ' קבצים')); return; }\n  toast((kind === 'task' ? 'המשימה ' : 'הפרויקט ') + id + ' נפתח' + (kind === 'task' ? 'ה' : '') + ', אבל ' + (n - okN === 1 ? 'קובץ אחד לא עלה' : (n - okN) + ' קבצים לא עלו') + ': ' + lastErr + ' אפשר לצרף שוב דרך 📎.', null, true);\n}\nfunction newTaskSheet(presetPid) {\n  var office = S.data.mode === 'office', D = S.data;\n  var pid = presetPid && allProjects().some(function (p) { return p.id === presetPid; }) ? presetPid : '';\n  var people = [['', office ? 'בלי אחראי כרגע' : 'בלי אחראי']].concat((D.people || []).map(function (n) { return [n, n]; }));\n  var el = document.createElement('div'); el.className = 'sheet';\n  el.innerHTML = '<form novalidate><h2>📝 משימה חדשה</h2><div class=\"det\" style=\"margin:0 0 4px\">שדות עם <b class=\"req\">*</b> הם חובה</div>' +\n    '<label class=\"f\"><span>מה צריך לעשות? <b class=\"req\">*</b></span><textarea id=\"nt-t\" maxlength=\"500\" placeholder=\"למשל: לבדוק מול הגזבר את תקציב הגן בנווה מנחם\"></textarea></label>' +\n    '<div class=\"mwarn\" id=\"nt-dup\" role=\"status\" hidden></div>' +\n    '<label class=\"f\">' + req('תאריך יעד') + '<input type=\"date\" id=\"nt-due\" required></label>' +\n    sel('nt-o', 'אחראי', people, office ? '' : D.me.name) +\n    '<div class=\"f\">פרויקט (לא חובה)<button type=\"button\" class=\"pjf\" id=\"nt-pj\"></button></div>' +\n    sel('nt-pr', 'עדיפות', PR.map(function (p) { return [p, PRL[p]]; }), 'רגיל') +\n    sel('nt-cat', 'סוג', [['', 'לא סווג']].concat((D.categories || []).map(function (c) { return [c, (CATI[c] || '') + ' ' + c]; })), '') +\n    sel('nt-for', 'עבור', (D.forList || ['לשכה']).map(function (w) { return [w, w]; }), 'לשכה') +\n    attachHtml('nt') + '<div class=\"det\" id=\"nt-nofile\" hidden>אפשר לצרף קבצים רק למשימה שאתם אחראים עליה.</div>' +\n    '<div class=\"ferr\" id=\"nt-err\" role=\"alert\"></div>' +\n    '<button class=\"big\" type=\"submit\">פתיחת המשימה</button><button class=\"big sec\" type=\"button\" data-close>ביטול</button></form>';\n  document.body.appendChild(el);\n  var att = attachBox(el, 'nt');\n  var mine = function (owner) { return office || (owner && owner.split(/\\s*[,/]\\s*/).indexOf(D.me.name) !== -1); };\n  /* מנהל יכול לצרף רק למשימה שעל שמו (כך גם השרת בודק), אז לאחרים מסתירים את הצירוף. */\n  var syncAtt = function () { var ok = mine($('nt-o').value); $('nt-ab').hidden = !ok; $('nt-nofile').hidden = ok; };\n  $('nt-o').addEventListener('change', syncAtt); syncAtt();\n  var dupT = 0;\n  el.querySelector('form').addEventListener('input', function (e) {\n    if (e.target.id === 'nt-t' || e.target.id === 'nt-due') $('nt-err').textContent = '';\n    if (e.target.id !== 'nt-t') return;\n    clearTimeout(dupT);\n    dupT = setTimeout(function () {\n      var d = findDup($('nt-t').value), box = $('nt-dup'); if (!box) return;\n      box.hidden = !d;\n      box.innerHTML = d ? '⚠ דומה למשימה פתוחה ' + esc(d.id) + ': \"' + esc(d.task.slice(0, 70)) + '\" <button type=\"button\" class=\"lnk\" data-dupopen=\"' + esc(d.id) + '\">פתיחה</button>' : '';\n    }, 300);\n  });\n  var pjLabel = function () {\n    var p = pid && allProjects().filter(function (x) { return x.id === pid; })[0];\n    $('nt-pj').textContent = p ? '📁 ' + p.name + ' · החלפה' : 'בחירת פרויקט מהרשימה ▾';\n  };\n  pjLabel();\n  el.addEventListener('click', function (e) {\n    if (e.target.closest('#nt-pj')) { projectPick({ task: $('nt-t').value.trim() }, function (v) { pid = v; pjLabel(); }, pid); return; }\n    var dq = e.target.closest('[data-dupopen]');\n    if (dq) { e.stopPropagation(); el.remove(); editSheet(find(dq.getAttribute('data-dupopen'))); return; }\n    if (e.target === el || e.target.hasAttribute('data-close')) el.remove();\n  });\n  var form = el.querySelector('form');\n  form.addEventListener('submit', function (e) {\n    e.preventDefault();\n    var text = $('nt-t').value.trim(), due = $('nt-due').value, err = el.querySelector('#nt-err');\n    if (!text) { err.textContent = 'כתבו מה צריך לעשות.'; $('nt-t').focus(); return; }\n    if (!due) { err.textContent = 'חסר: תאריך יעד'; $('nt-due').focus(); return; }\n    if (att.busy()) { err.textContent = 'רגע, הקבצים עוד מוכנים...'; return; }\n    var owner = $('nt-o').value, files = mine(owner) ? att.list() : [];\n    var data = { task: text, owner: owner, priority: $('nt-pr').value, category: $('nt-cat').value, forWho: $('nt-for').value, due: due, projectId: pid };\n    var btn = form.querySelector('[type=submit]'); btn.disabled = true; btn.textContent = 'פותח...'; err.textContent = '';\n    google.script.run.withSuccessHandler(function (t) {\n      if (mine(t.owner)) D.tasks.push(t);\n      render();\n      uploadAll(t.id, files, function (i, n) { btn.textContent = 'מעלה קובץ ' + i + ' מתוך ' + n + '...'; }, function (okN, lastErr) {\n        el.remove(); render(); afterUpload('task', t.id, files.length, okN, lastErr);\n      });\n    }).withFailureHandler(function (er) { btn.disabled = false; btn.textContent = 'פתיחת המשימה'; err.textContent = createErr(er); }).waCreateTask(K, data);\n  });\n  setTimeout(function () { $('nt-t').focus(); }, 30);\n}\n/** תווית שדה, עם כוכבית לשדה חובה. */\nfunction req(label) { return '<span>' + label + ' <b class=\"req\">*</b></span>'; }\n/** אפשרויות מרשימה. ערך קיים שלא ברשימה נשמר כאפשרות (כמו היום). empty = תווית לבחירה ריקה, או null בלי. */\nfunction listOpts(list, cur, empty) {\n  var o = empty !== null ? [['', empty]] : [];\n  if (cur && list.indexOf(cur) === -1) o.push([cur, cur + ' (כמו היום)']);\n  return o.concat(list.map(function (x) { return [x, x]; }));\n}\nfunction lists() {\n  var L = S.data.lists || {};\n  return { projectTypes: L.projectTypes || ['חומש', 'שוטף'], hoods: L.hoods || [], deps: L.deps || [],\n    projectStatuses: L.projectStatuses || ['טרם החל', 'בתכנון', 'רגולציה', 'בביצוע', 'מעוכב', 'הושלם', 'בוטל'] };\n}\nfunction fieldOrText(id, label, list, cur, empty) {\n  return list.length ? sel(id, label, listOpts(list, cur, empty), cur || '')\n    : '<label class=\"f\">' + label + '<input id=\"' + id + '\" maxlength=\"200\" value=\"' + esc(cur || '') + '\"></label>';\n}\n/** שדות החובה של פרויקט (גם בפתיחה וגם בעריכה). */\nvar PJ_REQ = [['n', 'שם הפרויקט'], ['t', 'סוג'], ['d', 'אגף'], ['h', 'שכונה'], ['o', 'אחראי'], ['s', 'סטטוס'], ['pr', 'עדיפות']];\nfunction pjMissing(pre) {\n  return PJ_REQ.filter(function (f) { var e = $(pre + f[0]); return e && !e.value.trim(); }).map(function (f) { return f[1]; });\n}\nfunction newProjectSheet() {\n  var D = S.data, L = lists();\n  var el = document.createElement('div'); el.className = 'sheet';\n  el.innerHTML = '<form novalidate><h2>📁 פרויקט חדש</h2><div class=\"det\" style=\"margin:0 0 4px\">שדות עם <b class=\"req\">*</b> הם חובה</div>' +\n    '<label class=\"f\">' + req('שם הפרויקט') + '<input id=\"np-n\" maxlength=\"200\" placeholder=\"למשל: מועדון נוער נווה מנחם\"></label>' +\n    sel('np-t', req('סוג'), L.projectTypes.map(function (t) { return [t, t]; }), L.projectTypes.indexOf('שוטף') !== -1 ? 'שוטף' : L.projectTypes[0]) +\n    fieldOrText('np-d', req('אגף'), L.deps, '', 'בחרו אגף') +\n    fieldOrText('np-h', req('שכונה'), L.hoods, '', 'בחרו שכונה') +\n    sel('np-o', req('אחראי'), [['', 'בחרו אחראי']].concat((D.people || []).map(function (n) { return [n, n]; })), '') +\n    sel('np-s', req('סטטוס'), L.projectStatuses.map(function (x) { return [x, x]; }), 'טרם החל') +\n    sel('np-pr', req('עדיפות'), PR.map(function (p) { return [p, PRL[p]]; }), 'רגיל') +\n    '<label class=\"f\">משרד ממשלתי (לא חובה)<input id=\"np-g\" maxlength=\"200\"></label>' +\n    '<label class=\"f\">עלות ב-₪ (לא חובה)<input id=\"np-c\" inputmode=\"numeric\" placeholder=\"למשל: 1,200,000\"></label>' +\n    (D.mode === 'office' ? attachHtml('np') : '') +\n    '<div class=\"ferr\" id=\"np-err\" role=\"alert\"></div>' +\n    '<button class=\"big\" type=\"submit\">פתיחת הפרויקט</button><button class=\"big sec\" type=\"button\" data-close>ביטול</button></form>';\n  document.body.appendChild(el);\n  el.addEventListener('click', function (e) { if (e.target === el || e.target.hasAttribute('data-close')) el.remove(); });\n  var att = D.mode === 'office' ? attachBox(el, 'np') : null;\n  var form = el.querySelector('form');\n  form.addEventListener('submit', function (e) {\n    e.preventDefault();\n    var err = el.querySelector('#np-err'), miss = pjMissing('np-');\n    if (miss.length) { err.textContent = 'חסר: ' + miss.join(', '); return; }\n    if (att && att.busy()) { err.textContent = 'רגע, הקבצים עוד מוכנים...'; return; }\n    var files = att ? att.list() : [];\n    var data = { name: $('np-n').value.trim(), type: $('np-t').value, dep: $('np-d').value.trim(), hood: $('np-h').value.trim(), owner: $('np-o').value,\n      status: $('np-s').value, priority: $('np-pr').value, gov: $('np-g').value.trim(), cost: $('np-c').value.trim() };\n    var btn = form.querySelector('[type=submit]'); btn.disabled = true; btn.textContent = 'פותח...'; err.textContent = '';\n    google.script.run.withSuccessHandler(function (p) {\n      if (D.mode === 'office') { D.projects.push(p); S.v = 'prj'; S.prj = p.id; window.scrollTo(0, 0); }\n      else if (D.projectList) D.projectList.push({ id: p.id, name: p.name, type: p.type });\n      uploadAll(p.id, files, function (i, n) { btn.textContent = 'מעלה קובץ ' + i + ' מתוך ' + n + '...'; }, function (okN, lastErr) {\n        el.remove(); render(); afterUpload('project', p.id, files.length, okN, lastErr);\n      });\n    }).withFailureHandler(function (er) { btn.disabled = false; btn.textContent = 'פתיחת הפרויקט'; err.textContent = createErr(er); }).waCreateProject(K, data);\n  });\n  setTimeout(function () { $('np-n').focus(); }, 30);\n}\n\nfunction numFmt(v) { return v === '' || v == null ? '' : isNaN(+v) ? String(v) : Number(v).toLocaleString('en-US'); }\nfunction money(v) { return v !== '' && v != null && !isNaN(+v) ? Number(v).toLocaleString('he-IL') + ' ₪' : (v || ''); }\n/** עריכת פרויקט (לשכה): כל הפרטים, כולל מימון. נשלח רק מה שהשתנה; השרת מחשב סה\"כ ופער. */\nfunction projectEditSheet(p) {\n  var D = S.data, L = lists(), F = p.fund || {}, FK = Object.keys(F);\n  var el = document.createElement('div'); el.className = 'sheet';\n  el.innerHTML = '<form novalidate><h2>✎ עריכת פרויקט</h2><div class=\"det\" style=\"margin:0 0 4px\">' + esc(p.id) + ' · שדות עם <b class=\"req\">*</b> הם חובה</div>' +\n    (function () { var m = [['type', 'סוג'], ['dep', 'אגף'], ['hood', 'שכונה'], ['owner', 'אחראי'], ['status', 'סטטוס']].filter(function (f) { return !p[f[0]]; }).map(function (f) { return f[1]; });\n      return m.length ? '<div class=\"pjmiss\">חסרים בפרויקט: ' + esc(m.join(', ')) + '</div>' : ''; })() +\n    '<label class=\"f\">' + req('שם הפרויקט') + '<textarea id=\"pe-n\" maxlength=\"200\" rows=\"2\">' + esc(p.name) + '</textarea></label>' +\n    sel('pe-t', req('סוג'), listOpts(L.projectTypes, p.type, null), p.type) +\n    fieldOrText('pe-d', req('אגף'), L.deps, p.dep, 'בחרו אגף') +\n    fieldOrText('pe-h', req('שכונה'), L.hoods, p.hood, 'בחרו שכונה') +\n    sel('pe-o', req('אחראי'), listOpts(D.people || [], p.owner, 'בחרו אחראי'), p.owner || '') +\n    sel('pe-s', req('סטטוס'), listOpts(L.projectStatuses, p.status, 'בחרו סטטוס'), p.status || '') +\n    sel('pe-pr', req('עדיפות'), PR.map(function (x) { return [x, PRL[x]]; }), p.priority || 'רגיל') +\n    '<label class=\"f\">משרד ממשלתי<input id=\"pe-g\" maxlength=\"200\" value=\"' + esc(p.gov || '') + '\"></label>' +\n    '<label class=\"f\">עלות ב-₪<input id=\"pe-c\" inputmode=\"numeric\" value=\"' + esc(numFmt(p.cost)) + '\"></label>' +\n    (FK.length ? '<details class=\"fund\"><summary>💰 מימון' + (p.fundCalc && p.fundCalc['סה\"כ מימון'] !== '' && p.fundCalc['סה\"כ מימון'] != null ? ' · סה\"כ ' + esc(money(p.fundCalc['סה\"כ מימון'])) : '') + '</summary>' +\n      FK.map(function (h, i) { return '<label class=\"f\">' + esc(h.replace('מימון: ', '')) + '<input data-fund=\"' + esc(h) + '\" id=\"pe-f' + i + '\" inputmode=\"numeric\" value=\"' + esc(numFmt(F[h])) + '\"></label>'; }).join('') +\n      '<div class=\"det\">\"סה\"כ מימון\", \"פער מול עלות\" ו\"מקורות מימון\" מתעדכנים אוטומטית בשמירה.</div></details>' : '') +\n    '<label class=\"f\">הערות<textarea id=\"pe-x\" maxlength=\"1000\">' + esc(p.notes || '') + '</textarea></label>' +\n    '<div class=\"ferr\" id=\"pe-err\" role=\"alert\"></div>' +\n    '<button class=\"big\" type=\"submit\">שמירה</button><button class=\"big sec\" type=\"button\" data-close>סגירה</button></form>';\n  document.body.appendChild(el);\n  el.addEventListener('click', function (e) { if (e.target === el || e.target.hasAttribute('data-close')) el.remove(); });\n  var form = el.querySelector('form');\n  form.addEventListener('submit', function (e) {\n    e.preventDefault();\n    var err = el.querySelector('#pe-err'), PK = { n: 'name', t: 'type', d: 'dep', h: 'hood', o: 'owner', s: 'status', pr: 'priority' };\n    var cleared = PJ_REQ.filter(function (f) { return p[PK[f[0]]] && !$('pe-' + f[0]).value.trim(); }).map(function (f) { return f[1]; });\n    if (cleared.length) { err.textContent = 'אי אפשר להשאיר ריק: ' + cleared.join(', '); return; }\n    var norm = function (v) { return String(v == null ? '' : v).replace(/\\s+/g, ' ').trim(); };\n    var num = function (v) { return norm(v).replace(/[,₪\\s]/g, ''); };\n    var change = {}, map = { name: 'pe-n', type: 'pe-t', dep: 'pe-d', hood: 'pe-h', owner: 'pe-o', status: 'pe-s', priority: 'pe-pr', gov: 'pe-g', notes: 'pe-x' };\n    Object.keys(map).forEach(function (f) { var v = norm($(map[f]).value); if (v !== norm(p[f] || (f === 'priority' ? 'רגיל' : ''))) change[f] = v; });\n    if (num($('pe-c').value) !== num(p.cost)) change.cost = $('pe-c').value.trim();\n    var fund = {};\n    el.querySelectorAll('[data-fund]').forEach(function (i) { var h = i.getAttribute('data-fund'); if (num(i.value) !== num(F[h])) fund[h] = i.value.trim(); });\n    if (Object.keys(fund).length) change.fund = fund;\n    if (!Object.keys(change).length) { el.remove(); return; }\n    var btn = form.querySelector('[type=submit]'); btn.disabled = true; btn.textContent = 'שומר...'; err.textContent = '';\n    google.script.run.withSuccessHandler(function (np) {\n      el.remove();\n      var i = D.projects.indexOf(p); if (i !== -1) D.projects[i] = np;\n      if (np.name !== p.name) D.tasks.forEach(function (t) { if (t.projectId === p.id) t.projectName = np.name; });\n      render(); toast('הפרויקט עודכן');\n    }).withFailureHandler(function (er) {\n      btn.disabled = false; btn.textContent = 'שמירה';\n      var m = String(er && er.message || ''); err.textContent = m.indexOf('KEY') !== -1 ? 'הקישור כבר לא תקף. פנו ללשכה.' : (m || 'לא נשמר. בדקו חיבור ונסו שוב.');\n    }).waUpdateProject(K, p.id, change);\n  });\n  setTimeout(function () { $('pe-n').focus(); }, 30);\n}\n\nfunction find(id) { return S.data.tasks.filter(function (t) { return t.id === id; })[0]; }\nvar toastT;\n/* ---------- הוספה למסך הבית ----------\n * אפליקציית Apps Script רצה בתוך מסגרת של Google, ולכן אין \"התקנה בלחיצה\". מה שכן: באנר בטלפון בלבד,\n * עם 3 צעדים מצוירים לפי סוג הטלפון. \"הוספתי\" נזכר במכשיר (localStorage, אם זמין); \"אחר כך\" רק עד הפתיחה הבאה. */\nvar INST_KEY = 'lishka-inst-done';\nvar SHARE_IC = '<span class=\"ic\" aria-label=\"כפתור שיתוף\"><svg viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\" stroke-linecap=\"round\" stroke-linejoin=\"round\" aria-hidden=\"true\"><path d=\"M12 3v12M7.5 7.5L12 3l4.5 4.5\"/><path d=\"M5 11v8a2 2 0 002 2h10a2 2 0 002-2v-8\"/></svg></span>';\nfunction lsGet(k) { try { return window.localStorage.getItem(k); } catch (e) { return null; } }\nfunction lsSet(k, v) { try { window.localStorage.setItem(k, v); } catch (e) { /* גלישה פרטית: פשוט לא נזכר */ } }\nfunction phoneOS() {\n  var u = navigator.userAgent || '';\n  if (/iPhone|iPad|iPod/.test(u) || (/Macintosh/.test(u) && navigator.maxTouchPoints > 1)) return 'ios';\n  if (/Android/.test(u)) return 'android';\n  return '';\n}\nfunction installSteps(os) {\n  if (os === 'ios') return '<ol class=\"steps\">' +\n    '<li><span>אם הדף נפתח בתוך אפליקציית המייל: לחצו על <span class=\"ic\">🧭</span> או \"פתיחה ב-Safari\".<small>אם כבר רואים את Safari, מדלגים.</small></span></li>' +\n    '<li><span>לוחצים על כפתור השיתוף ' + SHARE_IC + '<small>בתחתית המסך. אם לא רואים אותו: קודם <span class=\"ic\">⋯</span> ואז \"שיתוף\".</small></span></li>' +\n    '<li><span>גוללים מעט למטה ובוחרים <b>\"הוספה למסך הבית\"</b>, ואז <b>\"הוסף\"</b>.<small>זהו. האייקון מופיע במסך הבית, ופותחים ממנו בכל פעם.</small></span></li></ol>';\n  return '<ol class=\"steps\">' +\n    '<li><span>אם הדף נפתח בתוך אפליקציית המייל: לחצו על <span class=\"ic\">⋮</span> ואז \"פתיחה ב-Chrome\".<small>אם כבר רואים את Chrome, מדלגים.</small></span></li>' +\n    '<li><span>לוחצים על <span class=\"ic\">⋮</span> (שלוש נקודות למעלה).</span></li>' +\n    '<li><span>בוחרים <b>\"הוספה למסך הבית\"</b>, ואז <b>\"הוספה\"</b>.<small>זהו. האייקון מופיע במסך הבית, ופותחים ממנו בכל פעם.</small></span></li></ol>';\n}\nfunction installSheet() {\n  var os = phoneOS() || 'android';\n  var el = document.createElement('div'); el.className = 'sheet';\n  var draw = function () {\n    el.innerHTML = '<form novalidate><h2>📲 האפליקציה במסך הבית</h2>' +\n      '<div class=\"devsw\" role=\"group\" aria-label=\"סוג הטלפון\"><button type=\"button\" data-os=\"ios\" aria-pressed=\"' + (os === 'ios') + '\">אייפון</button><button type=\"button\" data-os=\"android\" aria-pressed=\"' + (os === 'android') + '\">אנדרואיד</button></div>' +\n      installSteps(os) +\n      '<p class=\"hint\">🔒 הקישור אישי שלכם. לא להעביר אותו לאחרים.</p>' +\n      '<button class=\"big\" type=\"button\" data-done>הוספתי ✓</button><button class=\"big sec\" type=\"button\" data-close>אחר כך</button></form>';\n  };\n  draw(); document.body.appendChild(el);\n  el.addEventListener('click', function (e) {\n    var b = e.target.closest('[data-os]');\n    if (b) { os = b.getAttribute('data-os'); draw(); return; }\n    if (e.target.hasAttribute('data-done')) { lsSet(INST_KEY, '1'); el.remove(); var bn = $('inst'); if (bn) bn.classList.remove('on'); toast('מעולה! מעכשיו פותחים מהאייקון במסך הבית.'); return; }\n    if (e.target === el || e.target.hasAttribute('data-close')) el.remove();\n  });\n}\nfunction installBanner() {\n  var bn = $('inst'); if (!bn || bn.getAttribute('data-ready')) return;\n  bn.setAttribute('data-ready', '1');\n  if (!phoneOS() || lsGet(INST_KEY)) return;\n  bn.innerHTML = '<span aria-hidden=\"true\" style=\"font-size:26px\">📲</span><p><b>שימו את האפליקציה במסך הבית</b>3 צעדים, פעם אחת, ופותחים בלחיצה.</p>' +\n    '<button class=\"go\" type=\"button\" data-inst>איך?</button><button class=\"x\" type=\"button\" data-later aria-label=\"לא עכשיו\">✕</button>';\n  bn.classList.add('on');\n  bn.addEventListener('click', function (e) {\n    if (e.target.closest('[data-inst]')) installSheet();\n    else if (e.target.closest('[data-later]')) bn.classList.remove('on');\n  });\n}\n\nfunction toast(msg, undo, err) {\n  var old = document.querySelector('.toast'); if (old) old.remove();\n  var el = document.createElement('div'); el.className = 'toast' + (err ? ' err' : ''); el.setAttribute('role', 'status');\n  el.innerHTML = '<span>' + esc(msg) + '</span>' + (undo ? '<button type=\"button\">ביטול</button>' : '');\n  if (S.data && S.data.mode === 'office') el.style.bottom = 'calc(84px + env(safe-area-inset-bottom,0px))';\n  document.body.appendChild(el);\n  if (undo) el.querySelector('button').onclick = function () { el.remove(); undo(); };\n  clearTimeout(toastT); toastT = setTimeout(function () { el.remove(); }, err ? 6000 : 4500);\n}\n\n/** עדכון אופטימי: משנים מקומית, שולחים, ומחזירים אחורה אם נכשל. */\nfunction save(t, change, okMsg, undoable) {\n  var before = JSON.parse(JSON.stringify(t));\n  if (change.status) { t.status = change.status; t.done = change.status === 'הושלם'; }\n  if (change.due) t.due = change.due;\n  if (change.note) t.statusDetail = change.note;\n  if (change.priority) t.priority = change.priority;\n  if (change.category !== undefined) t.category = change.category;\n  if (change.forWho) t.forWho = change.forWho;\n  if (change.owner !== undefined) t.owner = change.owner;\n  if (change.task) t.task = change.task;\n  if (change.projectId !== undefined) { t.projectId = change.projectId; var pp = proj(change.projectId); t.projectName = pp ? pp.name : ''; }\n  if (change.remind !== undefined) {\n    t.remind = change.remind; t.remindNote = change.remind ? change.remindNote || '' : '';\n    t.remindTo = change.remind ? change.remindTo || 'קובע' : ''; t.remindBy = change.remind ? S.data.me.name : '';\n  }\n  if (change.status === 'הושלם' || change.status === 'בוטל') t.remind = '';\n  render();\n  google.script.run\n    .withSuccessHandler(function (fresh) { Object.assign(t, fresh); render(); })\n    .withFailureHandler(function (e) {\n      Object.assign(t, before); render();\n      var m = String(e && e.message || '');\n      toast(m.indexOf('KEY') !== -1 ? 'הקישור כבר לא תקף. פנו ללשכה.' : m.indexOf('רק הלשכה') !== -1 || m.indexOf('תזכורת') !== -1 ? m : 'לא נשמר. בדקו חיבור ונסו שוב.', null, true);\n    })\n    .waUpdateTask(K, t.id, change);\n  toast(okMsg, undoable ? function () { save(t, { status: before.status || 'טרם החל' }, 'הסימון בוטל', false); } : null);\n}\n\nfunction sel(id, label, opts, cur) {\n  return '<label class=\"f\">' + label + '<select id=\"' + id + '\">' + opts.map(function (o) {\n    return '<option value=\"' + esc(o[0]) + '\"' + (o[0] === cur ? ' selected' : '') + '>' + esc(o[1]) + '</option>'; }).join('') + '</select></label>';\n}\n/** אפשרויות \"אחראי\": מהלשונית \"אנשים\". ערך קיים שאינו ברשימה (למשל שני אחראים) נשמר כאפשרות ראשונה. */\nfunction ownerOpts(cur) {\n  var names = S.data.people || [], o = [['', 'בלי אחראי']];\n  if (cur && names.indexOf(cur) === -1) o.push([cur, cur + ' (כמו היום)']);\n  return o.concat(names.map(function (n) { return [n, n]; }));\n}\n/** למי תישלח בקשת הבהרה (\"לא מכיר/ה את המשימה\"): מי שפתח אותה, אחרת מי שהיא עבורו. אותו כלל כמו בשרת (wsClarifyTarget_). */\nfunction clarifyTarget(t) {\n  var m = /^אפליקציה\\s*\\((.+)\\)\\s*$/.exec(String(t.source || '').trim());\n  var me = S.data.me.name, people = S.data.people;\n  if (m) {\n    var by = m[1].trim();\n    if (!people || people.indexOf(by) !== -1) return by !== me ? by : null;\n  }\n  if (!t.forWho || t.forWho === 'לשכה') return null;\n  if (!people) return t.forWho;\n  if (people.indexOf(t.forWho) !== -1) return t.forWho !== me ? t.forWho : null;\n  var hits = people.filter(function (n) { return n.split(' ')[0] === t.forWho; });\n  return hits.length === 1 && hits[0] !== me ? hits[0] : null;\n}\nfunction editSheet(t) {\n  var office = S.data.mode === 'office';\n  var el = document.createElement('div'); el.className = 'sheet';\n  var pick = t.status;\n  el.innerHTML = '<form novalidate><h2>עדכון משימה</h2><div class=\"age src\" style=\"margin:-6px 0 2px\">נכנסה מ: ' + esc(srcLabel(t)) + (t.opened ? ' · נפתחה ב־' + fmt(t.opened) : '') + '</div>' + (office ? '<label class=\"f\">שם המשימה<textarea id=\"ed-task\" maxlength=\"500\" rows=\"2\">' + esc(t.task) + '</textarea></label>' : '<div class=\"det\" style=\"margin:0 0 4px\">' + esc(t.task) + '</div>') +\n    '<div class=\"opts\" role=\"group\" aria-label=\"מצב\">' + S.data.statuses.filter(function (s) { return s !== 'בוטל' || office; }).map(function (s) {\n      return '<button type=\"button\" class=\"opt\" data-st=\"' + esc(s) + '\" aria-pressed=\"' + (s === pick) + '\">' + esc(s) + '</button>'; }).join('') + '</div>' +\n    sel('ed-pr', 'עדיפות', PR.map(function (p) { return [p, PRL[p]]; }), t.priority || 'רגיל') +\n    (office ? sel('ed-cat', 'סוג', [['', 'לא סווג']].concat(S.data.categories.map(function (c) { return [c, (CATI[c] || '') + ' ' + c]; })), t.category || '') +\n      sel('ed-for', 'עבור', S.data.forList.map(function (w) { return [w, w]; }), t.forWho || 'לשכה') +\n      sel('ed-own', 'אחראי', ownerOpts(t.owner), t.owner || '') +\n      '<div class=\"f\">פרויקט<button type=\"button\" class=\"pjf\" id=\"ed-pj\"></button></div>' : '') +\n    (!t.due && office ? '<label class=\"f need\">תאריך יעד<small>📆 למשימה אין תאריך יעד. כדאי להשלים.</small><input type=\"date\" id=\"ed-due\"></label>'\n      : '<label class=\"f\">תאריך יעד<input type=\"date\" id=\"ed-due\" value=\"' + esc(t.due) + '\"></label>') +\n    '<div class=\"hist\" id=\"ed-hist\" aria-live=\"polite\"><b>📜 מה נכתב עד כה</b><div class=\"hw\">טוען את ההיסטוריה…</div></div>' +\n    '<label class=\"f\">מה קורה? (לא חובה)<textarea id=\"ed-note\" maxlength=\"300\" placeholder=\"למשל: מחכה לאישור תקציב מהגזברות\"></textarea></label>' +\n    remHtml(t) + attachHtml('ed') + (t.fileCount ? '<button type=\"button\" class=\"hmore\" data-edfiles>📎 צפייה ב' + (t.fileCount === 1 ? 'קובץ המצורף' : '-' + t.fileCount + ' הקבצים המצורפים') + '</button>' : '') +\n    (clarifyTarget(t) ? '<button type=\"button\" class=\"hmore\" data-unk aria-expanded=\"false\">❓ לא מכיר/ה את המשימה?</button>' +\n      '<div class=\"unk\" id=\"ed-unk\" hidden><label class=\"f\">מה לא ברור? (לא חובה)<textarea id=\"ed-unkt\" maxlength=\"500\" placeholder=\"למשל: לא ברור באיזה שער מדובר ומי ביקש\"></textarea></label>' +\n      '<button type=\"button\" class=\"big sec\" data-unksend>שליחת בקשת הבהרה ל' + esc(clarifyTarget(t)) + '</button>' +\n      '<div class=\"age\">המשימה תעבור ל\"בבירור\", והתשובה תגיע אלייך במייל.</div></div>' : '') +\n    '<button class=\"big\" type=\"submit\">שמירה</button><button class=\"big sec\" type=\"button\" data-close>סגירה</button></form>';\n  document.body.appendChild(el);\n  var form = el.querySelector('form');\n  var att = attachBox(el, 'ed');\n  var remGet = remBind(el, t);\n  var pid = t.projectId || '';\n  var pjLabel = function () { var p = pid && proj(pid); if ($('ed-pj')) $('ed-pj').textContent = (p ? p.name : (pid || 'ללא פרויקט')) + ' · החלפה'; };\n  pjLabel();\n  el.addEventListener('click', function (e) {\n    if (e.target.closest('#ed-pj')) { projectPick(t, function (v) { pid = v; pjLabel(); }, pid); return; }\n    if (e.target.closest('[data-edfiles]')) { filesSheet(t.id); return; }\n    var ub = e.target.closest('[data-unk]');\n    if (ub) { var box = $('ed-unk'); box.hidden = !box.hidden; ub.setAttribute('aria-expanded', !box.hidden); if (!box.hidden) $('ed-unkt').focus(); return; }\n    if (e.target.closest('[data-unksend]')) { var ut = $('ed-unkt') ? $('ed-unkt').value.trim() : ''; el.remove(); requestClarify(t, ut); return; }\n    var b = e.target.closest('[data-st]');\n    if (b) { pick = b.getAttribute('data-st'); el.querySelectorAll('[data-st]').forEach(function (x) { x.setAttribute('aria-pressed', x === b); }); return; }\n    if (e.target === el || e.target.hasAttribute('data-close')) el.remove();\n  });\n  form.addEventListener('submit', function (e) {\n    e.preventDefault();\n    var change = {}, due = $('ed-due').value, note = $('ed-note').value.trim(), pr = $('ed-pr').value;\n    if (pick && pick !== t.status) change.status = pick;\n    if (due && due !== t.due) change.due = due;\n    if (note) change.note = note;\n    if (pr !== (t.priority || 'רגיל')) change.priority = pr;\n    if (office) {\n      var c = $('ed-cat').value, w = $('ed-for').value;\n      if (c !== (t.category || '')) change.category = c;\n      if (w !== (t.forWho || 'לשכה')) change.forWho = w;\n      var nm = $('ed-task').value.replace(/\\s+/g, ' ').trim();\n      if (nm && nm !== t.task) change.task = nm;\n      if (pid !== (t.projectId || '')) change.projectId = pid;\n      var ow = $('ed-own').value;\n      if (ow !== (t.owner || '')) change.owner = ow;\n    }\n    var rc = remGet();\n    if (rc && rc.err) { toast(rc.err, null, true); return; }\n    if (rc && change.status !== 'הושלם' && change.status !== 'בוטל') Object.assign(change, rc);\n    if (att.busy()) { toast('רגע, הקבצים עוד בהכנה'); return; }\n    var files = att.list();\n    el.remove();\n    if (Object.keys(change).length) save(t, change, change.status === 'הושלם' ? 'כל הכבוד! המשימה הושלמה' : rc && rc.remind ? 'נשמר. המשימה תקפוץ ב־' + fmt(rc.remind) : 'העדכון נשמר', change.status === 'הושלם' && !files.length);\n    if (!files.length) return;\n    uploadAll(t.id, files, function (i, n) { toast('מעלה קובץ ' + i + ' מתוך ' + n + '...'); }, function (okN, lastErr) {\n      render();\n      if (okN === files.length) toast(okN === 1 ? 'הקובץ צורף למשימה' : okN + ' קבצים צורפו למשימה');\n      else toast((files.length - okN === 1 ? 'קובץ אחד לא עלה' : (files.length - okN) + ' קבצים לא עלו') + ': ' + lastErr + ' אפשר לנסות שוב דרך 📎.', null, true);\n    });\n  });\n  loadHistory(t, $('ed-hist'));\n  setTimeout(function () { var b = el.querySelector('[aria-pressed=true]') || el.querySelector('.opt'); if (b) b.focus(); }, 30);\n}\n\n/** שולח בקשת הבהרה. עדכון אופטימי ל\"בבירור\", וחזרה אחורה אם נכשל. */\nfunction requestClarify(t, text) {\n  var before = JSON.parse(JSON.stringify(t));\n  t.status = 'בבירור'; render();\n  toast('שולח בקשת הבהרה...');\n  google.script.run\n    .withSuccessHandler(function (r) { Object.assign(t, r.task); render(); toast('נשלחה בקשת הבהרה ל' + r.sentTo + '. התשובה תגיע אלייך במייל.'); })\n    .withFailureHandler(function (e) {\n      Object.assign(t, before); render();\n      var m = String(e && e.message || '');\n      toast(m.indexOf('KEY') !== -1 ? 'הקישור כבר לא תקף. פנו ללשכה.' : m.indexOf('לא נמצא') !== -1 ? m : 'הבקשה לא נשלחה. בדקו חיבור ונסו שוב.', null, true);\n    })\n    .waRequestClarify(K, t.id, text);\n}\n\n/** היסטוריית המשימה (מ\"יומן עדכונים\") בתוך מסך העדכון: 4 אחרונים, ו\"הצגת הכול\". */\nfunction loadHistory(t, box) {\n  if (!box) return;\n  var head = '<b>📜 מה נכתב עד כה</b>';\n  var draw = function (evs, all) {\n    if (!box.isConnected) return;\n    var hasNote = evs.some(function (e) { return e.note; });\n    var extra = !hasNote && t.statusDetail ? '<div class=\"hev n\"><div class=\"hw\">פירוט קיים</div><div class=\"hn\">' + esc(t.statusDetail) + '</div></div>' : '';\n    if (!evs.length && !extra) { box.innerHTML = head + '<div class=\"hw\">עוד לא נכתבו עדכונים במשימה הזו.</div>'; return; }\n    var L = all ? evs : evs.slice(0, 4);\n    box.innerHTML = head + L.map(function (e) {\n      var ch = e.changes.map(function (c) { return esc(c.field) + ': ' + esc(c.from || '—') + ' ← ' + esc(c.to || '—'); }).join(' · ');\n      return '<div class=\"hev' + (e.note ? ' n' : '') + (e.unclear ? ' u' : '') + '\"><div class=\"hw\"><bdi dir=\"ltr\">' + esc(e.at) + '</bdi> · ' + esc(e.who) + '</div>' +\n        (e.open ? '<div class=\"hc\">המשימה נפתחה</div>' : '') +\n        (e.note ? '<div class=\"hn\">' + esc(e.note) + '</div>' : '') +\n        (ch ? '<div class=\"hc\">' + ch + '</div>' : '') +\n        (e.unclear ? '<div class=\"hc\">תשובת מייל שלא הובנה: ' + esc(e.unclear) + '</div>' : '') + '</div>';\n    }).join('') + (all || evs.length <= 4 ? extra : '') +\n      (!all && evs.length > 4 ? '<button type=\"button\" class=\"hmore\">הצגת כל ההיסטוריה (' + evs.length + ')</button>' : '');\n    var more = box.querySelector('.hmore');\n    if (more) more.addEventListener('click', function () { draw(evs, true); });\n  };\n  google.script.run.withSuccessHandler(function (evs) { draw(evs || [], false); })\n    .withFailureHandler(function () { if (box.isConnected) box.innerHTML = head + '<div class=\"hw\">לא הצלחנו לטעון את ההיסטוריה' + (t.statusDetail ? '. עדכון אחרון: ' + esc(t.statusDetail) : '') + '</div>'; })\n    .waTaskHistory(K, t.id);\n}\n\n/** בחירת עדיפות: בלשכה מחליפים בלחיצה (דחוף ← גבוה ← רגיל ← נמוך), אצל מנהל נפתחת בחירה. */\nfunction priorityPick(t) {\n  if (S.data.mode === 'office') {\n    var next = PR[(prRank(t) + 1) % PR.length];\n    save(t, { priority: next }, 'עדיפות: ' + PRL[next], false);\n    return;\n  }\n  var el = document.createElement('div'); el.className = 'sheet';\n  el.innerHTML = '<form novalidate><h2>עדיפות</h2><div class=\"det\" style=\"margin:0 0 4px\">' + esc(t.task) + '</div><div class=\"opts\">' +\n    PR.map(function (p) { return '<button type=\"button\" class=\"opt\" data-setpr=\"' + p + '\" aria-pressed=\"' + (p === (t.priority || 'רגיל')) + '\">' + PRL[p] + '</button>'; }).join('') +\n    '</div><button class=\"big sec\" type=\"button\" data-close>סגירה</button></form>';\n  document.body.appendChild(el);\n  el.addEventListener('click', function (e) {\n    var b = e.target.closest('[data-setpr]');\n    if (b) { el.remove(); var p = b.getAttribute('data-setpr'); if (p !== (t.priority || 'רגיל')) save(t, { priority: p }, 'עדיפות: ' + PRL[p], false); return; }\n    if (e.target === el || e.target.hasAttribute('data-close')) el.remove();\n  });\n}\n\n/** בחירת פרויקט: כל הפרויקטים לפי א\"ב, והחיפוש רק מצמצם. בלי onPick: שומר מיד (שיוך מהכרטיס). עם onPick: מחזיר את הבחירה ('' = ללא פרויקט). */\nfunction projectPick(t, onPick, cur) {\n  var all = allProjects().slice().sort(function (a, b) { return String(a.name).localeCompare(String(b.name), 'he'); });\n  var el = document.createElement('div'); el.className = 'sheet';\n  var draw = function (q) {\n    var L = all.filter(function (p) { return !q || [p.name, p.hood, p.id, p.owner].join(' ').indexOf(q) !== -1; });\n    return '<div class=\"det\" style=\"margin:0\">' + (q ? L.length + ' מתוך ' + all.length + ' פרויקטים' : all.length + ' פרויקטים') + '</div>' + (L.map(function (p) {\n      var sub = [p.type, p.hood, p.status].filter(Boolean).join(' · ');\n      return '<button type=\"button\" class=\"opt\" data-pick=\"' + esc(p.id) + '\"' + (p.id === cur ? ' aria-pressed=\"true\"' : '') + '>' + esc(p.name) +\n        (sub ? '<span class=\"pick2\">' + esc(sub) + '</span>' : '') + '</button>'; }).join('') || '<div class=\"empty\">לא נמצא פרויקט כזה</div>');\n  };\n  el.innerHTML = '<form novalidate><h2>' + (onPick ? 'בחירת פרויקט' : 'שיוך לפרויקט') + '</h2>' + (t && t.task ? '<div class=\"det\" style=\"margin:0 0 4px\">' + esc(t.task) + '</div>' : '') +\n    '<input class=\"search\" id=\"pq\" type=\"search\" placeholder=\"סינון לפי שם, שכונה או אחראי\" aria-label=\"סינון פרויקטים\">' +\n    (onPick && cur ? '<button type=\"button\" class=\"opt\" data-pick=\"\" style=\"margin-top:8px\">ללא פרויקט (ביטול השיוך)</button>' : '') +\n    '<div class=\"picks\" id=\"pl\">' + draw('') + '</div>' +\n    '<button class=\"big sec\" type=\"button\" data-close>סגירה</button></form>';\n  document.body.appendChild(el);\n  var pq = el.querySelector('#pq');\n  pq.addEventListener('input', function (e) { el.querySelector('#pl').innerHTML = draw(e.target.value.trim()); });\n  /* Enter = התוצאה הראשונה. מחשב וטאבלט: הסמן כבר בחיפוש. בטלפון לא, כי המקלדת מכסה את הרשימה. */\n  pq.addEventListener('keydown', function (e) {\n    if (e.key !== 'Enter') return; e.preventDefault();\n    var first = el.querySelector('#pl [data-pick]'); if (first) first.click();\n  });\n  if (WIDE.matches) setTimeout(function () { pq.focus(); }, 30);\n  el.addEventListener('click', function (e) {\n    var b = e.target.closest('[data-pick]');\n    if (b) {\n      el.remove(); var id = b.getAttribute('data-pick'), p = all.filter(function (x) { return x.id === id; })[0];\n      if (onPick) onPick(p ? p.id : ''); else if (p) save(t, { projectId: p.id }, 'שויכה ל' + p.name, false);\n      return;\n    }\n    if (e.target === el || e.target.hasAttribute('data-close')) el.remove();\n  });\n  el.querySelector('form').addEventListener('submit', function (e) { e.preventDefault(); });\n}\n\n/* ---------- קבצים מצורפים ---------- */\nvar MAX_BYTES = 10 * 1024 * 1024;\nvar FC = {};      // targetId -> רשימת קבצים (מטמון)\nvar THUMB = {};   // fileId -> data URL של תמונה ממוזערת ('' = אין)\nfunction clipBtn(id, n) {\n  n = n || 0;\n  return '<button class=\"pill clip' + (n ? ' has' : '') + '\" data-files=\"' + esc(id) + '\" aria-label=\"קבצים מצורפים: ' + n + '\">📎 ' + n + '</button>';\n}\nfunction isImg(f) { return /^image\\//.test(f.mimeType); }\nfunction kb(n) { return n >= 1048576 ? (n / 1048576).toFixed(1) + 'MB' : Math.max(1, Math.round(n / 1024)) + 'KB'; }\nfunction galHtml(list) {\n  var imgs = list.filter(isImg), docs = list.filter(function (f) { return !isImg(f); });\n  if (!list.length) return '<div class=\"det\" style=\"margin:4px 0\">עוד אין קבצים.</div>';\n  return (imgs.length ? '<div class=\"gal\">' + imgs.map(function (f) {\n      var src = THUMB[f.id];\n      return '<button type=\"button\" class=\"th\" data-view=\"' + esc(f.id) + '\" aria-label=\"' + esc(f.name) + '\">' +\n        (src ? '<img alt=\"\" src=\"' + src + '\">' : '<span data-thumb=\"' + esc(f.id) + '\">טוען...</span>') +\n        (f.taskId ? '<span class=\"tg\">' + esc(f.taskId) + '</span>' : '') + '</button>';\n    }).join('') + '</div>' : '') +\n    (docs.length ? '<div class=\"docs\">' + docs.map(function (f) {\n      return '<button type=\"button\" class=\"doc\" data-view=\"' + esc(f.id) + '\">📄<span>' + esc(f.name) + '</span><small>' + (f.taskId ? '<bdi>' + esc(f.taskId) + '</bdi> · ' : '') + kb(f.size) + '</small></button>';\n    }).join('') + '</div>' : '');\n}\n/** טעינה עצלה של תמונות ממוזערות, אחת אחרי השנייה, לתוך מה שמוצג כרגע במסך. */\nfunction loadThumbs(root) {\n  var next = root.querySelector('[data-thumb]');\n  if (!next) return;\n  var id = next.getAttribute('data-thumb');\n  next.removeAttribute('data-thumb');\n  google.script.run.withSuccessHandler(function (r) {\n    THUMB[id] = r && r.dataBase64 ? 'data:' + r.mimeType + ';base64,' + r.dataBase64 : '';\n    document.querySelectorAll('.th[data-view=\"' + id + '\"]').forEach(function (b) {\n      var sp = b.querySelector('span:not(.tg)');\n      if (sp) sp.outerHTML = THUMB[id] ? '<img alt=\"\" src=\"' + THUMB[id] + '\">' : '<span>תמונה</span>';\n    });\n    loadThumbs(root);\n  }).withFailureHandler(function () { next.textContent = 'תמונה'; loadThumbs(root); }).waGetFile(K, id, { size: 'thumb' });\n}\nfunction setCount(targetId, list) {\n  var own = list.filter(function (f) { return !f.taskId; }).length;\n  var t = find(targetId); if (t) t.fileCount = own;\n  var p = proj(targetId); if (p) p.fileCount = own;\n}\nfunction listFiles(targetId, cb) {\n  google.script.run.withSuccessHandler(function (list) { FC[targetId] = list || []; setCount(targetId, FC[targetId]); cb(FC[targetId]); })\n    .withFailureHandler(function (e) { cb(null, e); }).waListFiles(K, targetId);\n}\nfunction inlineFiles(pid) {\n  var box = $('pfiles');\n  var draw = function (list) {\n    if (!$('pfiles') || S.prj !== pid) return;\n    $('pfiles').innerHTML = galHtml(list); $('pfc').textContent = list.length || '';\n    loadThumbs($('pfiles'));\n  };\n  if (FC[pid]) draw(FC[pid]);\n  listFiles(pid, function (list) { if (list) draw(list); else if ($('pfiles')) $('pfiles').innerHTML = '<div class=\"upst err\">לא הצלחתי לטעון את הקבצים.</div>'; });\n}\nfunction upErr(e) {\n  var m = String(e && e.message || e || '');\n  if (m.indexOf('TYPE') !== -1) return 'אפשר לצרף רק תמונות או PDF.';\n  if (m.indexOf('SIZE') !== -1) return 'הקובץ גדול מדי (עד 10MB).';\n  if (m.indexOf('KEY') !== -1) return 'הקישור כבר לא תקף. פנו ללשכה.';\n  if (m.indexOf('רק הלשכה') !== -1 || m.indexOf('לא נמצא') !== -1) return m;\n  return 'ההעלאה לא הצליחה. בדקו חיבור ונסו שוב.';\n}\n/** תמונה: הקטנה ל-1600 פיקסלים בצלע הארוכה, JPEG באיכות 0.82. PDF (או תמונה שהדפדפן לא יודע לפתוח, כמו HEIC) עולה כמו שהוא. */\nfunction prepFile(file, cb) {\n  var asIs = function () {\n    if (file.size > MAX_BYTES) { cb(null, 'SIZE'); return; }\n    var r = new FileReader();\n    r.onload = function () { cb({ name: file.name, mimeType: file.type || 'application/octet-stream', dataBase64: String(r.result).split(',')[1] || '' }); };\n    r.onerror = function () { cb(null, 'READ'); };\n    r.readAsDataURL(file);\n  };\n  if (!/^image\\/(jpeg|png|webp)$/.test(file.type)) { asIs(); return; }\n  var url = URL.createObjectURL(file), img = new Image();\n  img.onload = function () {\n    var s = Math.min(1, 1600 / Math.max(img.naturalWidth, img.naturalHeight));\n    var c = document.createElement('canvas');\n    c.width = Math.round(img.naturalWidth * s); c.height = Math.round(img.naturalHeight * s);\n    var x = c.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height); x.drawImage(img, 0, 0, c.width, c.height);\n    URL.revokeObjectURL(url);\n    var data = c.toDataURL('image/jpeg', 0.82).split(',')[1];\n    if (data.length * 3 / 4 > MAX_BYTES) { cb(null, 'SIZE'); return; }\n    cb({ name: file.name.replace(/\\.[^.]+$/, '') + '.jpg', mimeType: 'image/jpeg', dataBase64: data });\n  };\n  img.onerror = function () { URL.revokeObjectURL(url); asIs(); };\n  img.src = url;\n}\nfunction filesSheet(targetId) {\n  var t = find(targetId), p = proj(targetId);\n  var title = t ? t.task : p ? p.name : targetId;\n  var office = S.data.mode === 'office';\n  var el = document.createElement('div'); el.className = 'sheet';\n  el.innerHTML = '<form novalidate><h2>📎 קבצים</h2><div class=\"det\" style=\"margin:0 0 4px\">' + esc(title) + '</div>' +\n    '<div id=\"fgal\"><div class=\"upst\">טוען...</div></div>' +\n    '<div class=\"upst\" id=\"fst\" role=\"status\"></div>' +\n    '<label class=\"big\" style=\"display:grid;place-items:center;text-align:center\">📷 צילום או בחירת תמונה / PDF' +\n    '<input type=\"file\" id=\"fin\" accept=\"image/*,application/pdf\" multiple style=\"position:absolute;width:1px;height:1px;opacity:0\"></label>' +\n    '<button class=\"big sec\" type=\"button\" data-close>סגירה</button></form>';\n  document.body.appendChild(el);\n  var gal = el.querySelector('#fgal'), st = el.querySelector('#fst');\n  var draw = function (list) { gal.innerHTML = galHtml(list); loadThumbs(gal); };\n  var refreshCard = function () { render(); };\n  if (FC[targetId]) draw(FC[targetId]);\n  listFiles(targetId, function (list) { if (list) draw(list); else gal.innerHTML = '<div class=\"upst err\">לא הצלחתי לטעון את הקבצים.</div>'; });\n  el.addEventListener('click', function (e) {\n    var b = e.target.closest('[data-view]');\n    if (b) { viewFile(b.getAttribute('data-view'), targetId, function (list) { if (list) { draw(list); refreshCard(); } }); return; }\n    if (e.target === el || e.target.hasAttribute('data-close')) el.remove();\n  });\n  el.querySelector('form').addEventListener('submit', function (e) { e.preventDefault(); });\n  el.querySelector('#fin').addEventListener('change', function (e) {\n    var files = [].slice.call(e.target.files || []); e.target.value = '';\n    if (!files.length) return;\n    var i = 0, okN = 0;\n    var next = function () {\n      if (i >= files.length) {\n        st.className = 'upst'; st.textContent = okN ? (okN === 1 ? 'הקובץ צורף.' : okN + ' קבצים צורפו.') : st.textContent;\n        return;\n      }\n      var f = files[i++];\n      st.className = 'upst'; st.textContent = 'מעלה' + (files.length > 1 ? ' ' + i + ' מתוך ' + files.length : '') + '...';\n      prepFile(f, function (payload, err) {\n        if (!payload) { st.className = 'upst err'; st.textContent = upErr(err); next(); return; }\n        google.script.run.withSuccessHandler(function (list) {\n          okN++; FC[targetId] = list || []; setCount(targetId, FC[targetId]); draw(FC[targetId]); refreshCard(); next();\n        }).withFailureHandler(function (er) { st.className = 'upst err'; st.textContent = upErr(er); next(); })\n          .waUploadFile(K, targetId, payload);\n      });\n    };\n    next();\n  });\n}\n/** תצוגה מוגדלת. לשכה יכולה גם למחוק, עם אישור בתוך הדף. onChange(list) נקרא אחרי מחיקה. */\nfunction viewFile(fileId, targetId, onChange) {\n  var office = S.data.mode === 'office';\n  var f = (FC[targetId] || []).filter(function (x) { return x.id === fileId; })[0] || { name: '', mimeType: '' };\n  var el = document.createElement('div'); el.className = 'sheet';\n  el.innerHTML = '<form novalidate class=\"viewer\"><h2>' + (isImg(f) ? 'תמונה' : 'קובץ') + '</h2><div class=\"vn\">' + esc(f.name) + (f.taskId ? ' · ' + esc(f.taskId) : '') + '</div>' +\n    '<div id=\"vbody\"><div class=\"upst\">טוען...</div></div>' +\n    (office ? '<div id=\"vdel\"><button class=\"big sec\" type=\"button\" data-askdel>🗑️ מחיקה</button></div>' : '') +\n    '<button class=\"big sec\" type=\"button\" data-close>סגירה</button></form>';\n  document.body.appendChild(el);\n  var body = el.querySelector('#vbody');\n  google.script.run.withSuccessHandler(function (r) {\n    if (!r || !r.dataBase64) { body.innerHTML = '<div class=\"upst err\">לא הצלחתי לפתוח את הקובץ.</div>'; return; }\n    if (/^image\\//.test(r.mimeType)) { body.innerHTML = '<img alt=\"' + esc(f.name) + '\" src=\"data:' + r.mimeType + ';base64,' + r.dataBase64 + '\">'; return; }\n    var bin = atob(r.dataBase64), arr = new Uint8Array(bin.length);\n    for (var i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);\n    var url = URL.createObjectURL(new Blob([arr], { type: r.mimeType }));\n    body.innerHTML = '<a class=\"big\" style=\"display:grid;place-items:center;text-decoration:none\" target=\"_blank\" rel=\"noopener\" download=\"' + esc(r.name || f.name) + '\" href=\"' + url + '\">📄 פתיחת הקובץ</a>';\n  }).withFailureHandler(function (e) { body.innerHTML = '<div class=\"upst err\">' + esc(upErr(e)) + '</div>'; }).waGetFile(K, fileId, {});\n  el.addEventListener('click', function (e) {\n    if (e.target.hasAttribute('data-askdel')) {\n      el.querySelector('#vdel').innerHTML = '<div class=\"confirm\"><b>למחוק את הקובץ?</b><span class=\"det\" style=\"margin:0\">הקובץ יעבור לסל המיחזור של Drive, ואפשר יהיה לשחזר אותו משם.</span>' +\n        '<button class=\"big danger\" type=\"button\" data-dodel>כן, למחוק</button><button class=\"big sec\" type=\"button\" data-nodel>ביטול</button></div>';\n      return;\n    }\n    if (e.target.hasAttribute('data-nodel')) { el.querySelector('#vdel').innerHTML = '<button class=\"big sec\" type=\"button\" data-askdel>🗑️ מחיקה</button>'; return; }\n    if (e.target.hasAttribute('data-dodel')) {\n      e.target.disabled = true; e.target.textContent = 'מוחק...';\n      google.script.run.withSuccessHandler(function () {\n        el.remove();\n        listFiles(targetId, function (list) { if (onChange) onChange(list); render(); });\n        toast('הקובץ נמחק');\n      }).withFailureHandler(function (er) { el.remove(); toast(upErr(er), null, true); }).waDeleteFile(K, fileId);\n      return;\n    }\n    if (e.target === el || e.target.hasAttribute('data-close')) el.remove();\n  });\n  el.querySelector('form').addEventListener('submit', function (e) { e.preventDefault(); });\n}\n\ndocument.addEventListener('click', function (e) {\n  if (e.target.closest('.sheet')) return;\n  var b;\n  if ((b = e.target.closest('[data-who]'))) { var w = b.getAttribute('data-who'); if (S.tile !== 'meet') S.who = []; S.tile = 'meet'; toggle(S.who, w); render(); return; }\n  if ((b = e.target.closest('[data-cp]'))) { S.cp = b.getAttribute('data-cp'); render(); return; }\n  if ((b = e.target.closest('[data-tile]'))) { var k = b.getAttribute('data-tile') || null; S.tile = S.tile === k && !S.who.length ? null : k; S.who = []; render(); return; }\n  if ((b = e.target.closest('[data-own]'))) { var o = b.getAttribute('data-own'); if (o === '*') S.own = []; else toggle(S.own, o); S.tile = null; S.who = []; saveFilters(); render(); return; }\n  if (e.target.closest('[data-ownnone]')) { toggle(S.own, ''); S.tile = null; S.who = []; saveFilters(); render(); return; }\n  if ((b = e.target.closest('[data-ownl]'))) { ownSheet(b.getAttribute('data-ownl')); return; }\n  if ((b = e.target.closest('[data-nocat]'))) { S.nocat = !S.nocat; saveFilters(); render(); return; }\n  if ((b = e.target.closest('[data-clearf]'))) { S.own = []; S.forF = []; S.nocat = false; S.df = 'all'; saveFilters(); render(); return; }\n  if ((b = e.target.closest('[data-v]'))) { S.v = b.getAttribute('data-v'); S.prj = null; render(); window.scrollTo(0, 0); return; }\n  if ((b = e.target.closest('[data-for]'))) { var fw = b.getAttribute('data-for'); if (fw === 'all') S.forF = []; else toggle(S.forF, fw); saveFilters(); render(); return; }\n  if ((b = e.target.closest('[data-df]'))) { S.df = b.getAttribute('data-df'); saveFilters(); render(); return; }\n  if ((b = e.target.closest('[data-pf]'))) { S.pf = b.getAttribute('data-pf'); render(); return; }\n  if ((b = e.target.closest('[data-p]'))) { S.v = 'prj'; S.prj = b.getAttribute('data-p'); render(); window.scrollTo(0, 0); return; }\n  if (e.target.closest('#fab') || e.target.closest('[data-new]')) { newMenu(); return; }\n  if ((b = e.target.closest('[data-sort]'))) { var sk = b.getAttribute('data-sort'); S.sort = S.sort === sk ? '' : sk; render(); return; }\n  if ((b = e.target.closest('[data-pedit]'))) { projectEditSheet(proj(b.getAttribute('data-pedit'))); return; }\n  if ((b = e.target.closest('[data-newtask]'))) { newTaskSheet(b.getAttribute('data-newtask')); return; }\n  if ((b = e.target.closest('[data-ownp]'))) { ownerPick(find(b.getAttribute('data-ownp'))); return; }\n  if ((b = e.target.closest('[data-addp]'))) { projectPick(find(b.getAttribute('data-addp'))); return; }\n  if ((b = e.target.closest('[data-files]'))) { filesSheet(b.getAttribute('data-files')); return; }\n  if ((b = e.target.closest('[data-view]')) && b.closest('#pfiles')) { viewFile(b.getAttribute('data-view'), S.prj); return; }\n  if ((b = e.target.closest('[data-remdone]'))) {\n    var tr = find(b.getAttribute('data-remdone'));\n    save(tr, { remind: '' }, 'התזכורת נסגרה. כתבו מה קרה', false);\n    editSheet(tr); setTimeout(function () { var n = $('ed-note'); if (n) n.focus(); }, 60);\n    return;\n  }\n  if ((b = e.target.closest('[data-postpone]'))) { dueSheet(find(b.getAttribute('data-postpone'))); return; }\n  if ((b = e.target.closest('[data-rem]'))) { remSheet(find(b.getAttribute('data-rem'))); return; }\n  if ((b = e.target.closest('[data-pr]'))) { priorityPick(find(b.getAttribute('data-pr'))); return; }\n  if ((b = e.target.closest('[data-f]'))) { S.f = b.getAttribute('data-f'); render(); return; }\n  if ((b = e.target.closest('[data-ok]'))) {\n    var t = find(b.getAttribute('data-ok'));\n    if (t.done) { save(t, { status: 'בביצוע' }, 'המשימה נפתחה מחדש', false); return; }\n    b.classList.add('on');\n    var c = b.closest('.card,tr');\n    setTimeout(function () { c.classList.add('gone'); setTimeout(function () { save(t, { status: 'הושלם' }, 'כל הכבוד! המשימה הושלמה', true); }, 280); }, 350);\n    return;\n  }\n  if ((b = e.target.closest('[data-edit]')) || (b = e.target.closest('tr[data-row]'))) { editSheet(find(b.getAttribute('data-edit') || b.getAttribute('data-row'))); return; }\n  if (e.target.id === 'bk') { S.prj = null; render(); return; }\n  if (e.target.id === 'retry') load();\n});\ndocument.addEventListener('keydown', function (e) {\n  if (e.key === 'Escape') { var sh = document.querySelectorAll('.sheet'); if (sh.length) { sh[sh.length - 1].remove(); return; } }\n  if ((e.key === 'Enter' || e.key === ' ') && e.target.matches && e.target.matches('.tile[role=button]')) { e.preventDefault(); e.target.click(); }\n});\ndocument.addEventListener('input', function (e) {\n  if (e.target.id === 'tq') { S.tq = e.target.value; if (S.data.mode === 'office') { S.v = 'tasks'; S.prj = null; } render(); return; }\n  if (e.target.id === 'q') { S.q = e.target.value; var pos = e.target.selectionStart; render(); var q = $('q'); q.focus(); q.setSelectionRange(pos, pos); }\n});\n\nfunction fail(e) {\n  var bad = String(e && e.message || '').indexOf('KEY') !== -1;\n  $('scr').innerHTML = '<div class=\"msg\"><b>' + (bad ? 'הקישור לא תקין' : 'משהו השתבש בטעינה') + '</b>' +\n    (bad ? 'ייתכן שהקישור הוחלף או הועתק חלקית. פנו ללשכת ראש המועצה ונשלח לכם קישור חדש.'\n         : 'בדקו את החיבור לאינטרנט ונסו שוב.<button class=\"big\" id=\"retry\" type=\"button\">לנסות שוב</button>') + '</div>';\n}\nfunction load() {\n  if (!K) { fail({ message: 'KEY' }); return; }\n  google.script.run.withSuccessHandler(function (d) { S.data = d; if (d.mode === 'office') loadFilters(); render(); }).withFailureHandler(fail).waGetMyData(K);\n  if (DESK.addEventListener) DESK.addEventListener('change', function () { if (S.data) render(); });\n}\n\nwindow.closeAndOpenTask=function(id){document.getElementById(\'rptModal\').style.display=\'none\';var t=find(id);if(!t)return;editSheet(t);var sheets=document.querySelectorAll(\'.sheet\');var sh=sheets[sheets.length-1];if(sh){var h2=sh.querySelector(\'h2\');var bb=document.createElement(\'button\');bb.type=\'button\';bb.textContent=\'\u2190 \u05d7\u05d6\u05e8\u05d4 \u05dc\u05d3\u05d5\u05d7 \u05d4\u05e1\u05d8\u05d8\u05d5\u05e1\';bb.style.cssText=\'background:#e8f0fe;color:#1a73e8;border:1px solid #c5cae9;border-radius:4px;padding:4px 14px;cursor:pointer;font-size:.85rem;margin-bottom:10px;display:block\';bb.onclick=function(){var cl=sh.querySelector(\'[data-close]\');if(cl)cl.click();else if(sh.parentNode)sh.parentNode.removeChild(sh);document.getElementById(\'rptModal\').style.display=\'block\';};if(h2&&h2.parentNode)h2.parentNode.insertBefore(bb,h2);else sh.insertBefore(bb,sh.firstChild);}};\nsetInterval(function(){if(S.data){load();}},5*60*1000);load();\n})();\n\nfunction doReport(){var btn=document.getElementById(\'rptbtn\');if(btn){btn.disabled=true;btn.textContent=\'...\';};var key=document.body.getAttribute(\'data-k\')||\'\';;google.script.run.withSuccessHandler(function(res){if(btn){btn.disabled=false;btn.textContent=\'דוח סטטוס\';}var h=typeof res===\'object\'&&res?(res.html||\'\'):(typeof res===\'string\'?res:\'\');var c=typeof res===\'object\'&&res?(res.csv||\'\'):\'\';;window._rptHtml=h;window._rptCsv=c;document.getElementById(\'rptContent\').innerHTML=h||(\'<p>לא נמצאו פרויקטים</p>\');document.getElementById(\'rptModal\').style.display=\'block\';}).withFailureHandler(function(e){if(btn){btn.disabled=false;btn.textContent=\'דוח סטטוס\';}alert(\'שגיאה: \'+(e.message||e));}).waGenerateReport(key);}function rptPrint(){var h=window._rptHtml||\'\';if(!h){alert(\'אין נתונים\');return;}var w=window.open(\'\',\'_blank\');if(!w){alert(\'אנא אפשר חלונות קופצים\');return;}w.document.write(\'<!DOCTYPE html><html dir=rtl><head><meta charset=UTF-8><style>body{font-family:Arial,sans-serif;direction:rtl;padding:20px;max-width:800px;margin:0 auto}.rpt-proj{font-weight:bold;background:#e8f0fe;padding:6px 10px;margin:16px 0 6px;border-radius:4px}.rpt-task{padding:3px 18px;font-size:.93rem}.rpt-done{color:#188038}.rpt-link{text-decoration:none;color:inherit}</style></head><body>\'+h+\'</body></html>\');w.document.close();setTimeout(function(){w.print();},400);}function rptExcel(){var c=window._rptCsv||\'\';if(!c){alert(\'אין נתונים לייצוא\');return;}var a=document.createElement(\'a\');a.href=\'data:text/csv;charset=utf-8,%EF%BB%BF\'+encodeURIComponent(c);a.setAttribute(\'download\',\'\u05d3\u05d5\u05d7_\u05e1\u05d8\u05d8\u05d5\u05e1.csv\');document.body.appendChild(a);a.click();setTimeout(function(){document.body.removeChild(a);},100);}\n</script>\n\n<div id=\"rptModal\" onclick=\"if(event.target===this)this.style.display=\'none\'\"><div id=\"rptBox\"><button class=\"close-rpt\" onclick=\"document.getElementById(\'rptModal\').style.display=\'none\'\">×</button><h2 style=\"margin:0 0 8px;font-size:1.1rem;color:#1a73e8\">דוח סטטוס פרויקטים</h2><div id=\"rptContent\"></div><div class=\"rpt-actions\"><button onclick=\"rptPrint()\" style=\"background:#1a73e8;color:#fff\">🖨 הדפס PDF</button><button onclick=\"rptExcel()\" style=\"background:#188038;color:#fff\">📊 ייצא Excel</button></div></div></div>\n</body>\n</html>\n";