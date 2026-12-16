/**
 * שרת השאלון — Google Apps Script
 * מקבל טפסים מהאתר, שומר את הקבצים בדרייב ושולח מייל מסודר עם כל הפרטים.
 * אם אותה משפחה (לפי ת.ז. הבעל) שולחת שוב — נשלח מייל "עדכון" עם סימון של מה שהשתנה.
 */

/* ===== הגדרות ===== */
const EMAIL_TO = '';                      // לאיזה מייל לשלוח. ריק = המייל של חשבון הגוגל שלך
const ROOT_FOLDER = 'שאלונים שהתקבלו';     // שם התיקייה בדרייב
const MAX_ATTACH_MB = 20;                 // מעל זה — הקבצים לא מצורפים למייל, רק קישור לדרייב
/* =================== */

const LOG = 'הגשות';
// עמודות: תאריך אחרון | הבעל | ת.ז. בעל | האישה | ת.ז. אישה | מס׳ שליחות | תיקייה | סיכום אחרון
const C = { date: 1, husband: 2, hTz: 3, wife: 4, wTz: 5, count: 6, folder: 7, summary: 8 };

function setup() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(LOG);
  if (!sh) sh = ss.insertSheet(LOG, 0);
  sh.getRange(1, 1, 1, 8).setValues([['תאריך אחרון', 'הבעל', 'ת.ז. בעל', 'האישה', 'ת.ז. אישה', 'מס׳ שליחות', 'תיקייה בדרייב', 'סיכום אחרון']])
    .setFontWeight('bold').setBackground('#0e6b6b').setFontColor('#fff');
  sh.setFrozenRows(1);
  sh.setRightToLeft(true);
  sh.hideColumns(C.summary);
  // בקשת הרשאות למייל ולדרייב
  DriveApp.getRootFolder();
  MailApp.getRemainingDailyQuota();
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_({ ok: true, service: 'sheelon' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const d = JSON.parse(e.postData.contents);
    const hTz = String(d.hTz || '').replace(/\D/g, '');
    if (!/^\d{9}$/.test(hTz)) return json_({ ok: false, error: 'חסר מספר זהות' });
    if (!d.summary || String(d.summary).length > 20000) return json_({ ok: false, error: 'נתונים לא תקינים' });

    lock.waitLock(30000);
    const ss = SpreadsheetApp.getActive();
    let sh = ss.getSheetByName(LOG);
    if (!sh) { setup(); sh = ss.getSheetByName(LOG); }

    // האם המשפחה כבר שלחה בעבר?
    let row = 0, prev = null;
    const n = sh.getLastRow();
    if (n > 1) {
      const ids = sh.getRange(2, C.hTz, n - 1, 1).getDisplayValues();
      for (let i = 0; i < ids.length; i++) if (ids[i][0].replace(/\D/g, '') === hTz) { row = i + 2; break; }
    }
    if (row) prev = sh.getRange(row, 1, 1, 8).getValues()[0];
    const isUpdate = !!prev;

    const stamp = Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'yyyy-MM-dd HH:mm');
    const title = (d.husband || 'ללא שם') + (d.wife ? ' ו' + d.wife : '');

    // תיקייה אחת לכל משפחה
    let folder;
    if (isUpdate && prev[C.folder - 1]) {
      try { folder = DriveApp.getFolderById(String(prev[C.folder - 1]).match(/folders\/([\w-]+)/)[1]); } catch (x) { folder = null; }
    }
    if (!folder) folder = getFolder_(DriveApp.getRootFolder(), ROOT_FOLDER).createFolder(title + ' — ' + hTz);

    const blobs = [];
    let size = 0;
    (d.files || []).forEach(f => {
      const clean = String(f.doc || 'מסמך').replace(/[\\/:*?"<>|]/g, ' ').slice(0, 60);
      const blob = Utilities.newBlob(Utilities.base64Decode(f.data), f.type, stamp.replace(':', '-') + ' — ' + clean + ' — ' + f.name);
      folder.createFile(blob);
      size += blob.getBytes().length;
      blobs.push(blob);
    });
    folder.createFile('סיכום ' + stamp.replace(':', '-') + '.txt', d.summary, MimeType.PLAIN_TEXT);

    const attach = size <= MAX_ATTACH_MB * 1024 * 1024;
    const count = isUpdate ? (Number(prev[C.count - 1]) || 1) + 1 : 1;
    MailApp.sendEmail({
      to: EMAIL_TO || Session.getEffectiveUser().getEmail(),
      subject: (isUpdate ? '🔄 עדכון שאלון (שליחה ' + count + ') — ' : 'שאלון חדש — ') + title,
      htmlBody: emailHtml_(d.summary, isUpdate ? String(prev[C.summary - 1] || '') : null, stamp, folder.getUrl(), blobs.length, attach, count),
      attachments: attach ? blobs : [],
      name: 'שאלון ומסמכים'
    });

    const vals = [[stamp, d.husband || '', "'" + hTz, d.wife || '', "'" + String(d.wTz || ''), count, folder.getUrl(), String(d.summary).slice(0, 45000)]];
    if (row) sh.getRange(row, 1, 1, 8).setValues(vals);
    else sh.appendRow(vals[0]);
    return json_({ ok: true, update: isUpdate });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: 'שגיאת שרת' });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function getFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function esc_(s) {
  return String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
}

// מסמך שנשלח קודם = אותו מסמך, לא שינוי
function norm_(v) {
  v = String(v == null ? '' : v);
  if (/^(מצורף|נשלח קודם)/.test(v)) return 'files:' + (v.match(/\d+/g) || []).reduce((a, b) => a + Number(b), 0) + v.replace(/^[^·]*/, '');
  return v;
}

// "מפתח: ערך" -> מפה, כדי להשוות לשליחה הקודמת
function toMap_(summary) {
  const m = {};
  String(summary || '').split('\n').slice(1).forEach(l => { const i = l.indexOf(': '); if (i > 0) m[l.slice(0, i)] = l.slice(i + 2); });
  return m;
}

function emailHtml_(summary, prevSummary, stamp, folderUrl, nFiles, attached, count) {
  const old = prevSummary != null ? toMap_(prevSummary) : null;
  const lines = String(summary || '').split('\n');
  let changes = 0;
  let rows = '';
  lines.slice(1).forEach(l => {
    if (!l.trim()) return;
    const i = l.indexOf(': ');
    if (i < 0) {
      rows += '<tr><td colspan="2" style="background:#eef5f4;padding:10px 12px;font-weight:bold;color:#0a4f50">' + esc_(l.replace(/:$/, '')) + '</td></tr>';
      return;
    }
    const k = l.slice(0, i), v = l.slice(i + 2);
    const changed = old && norm_(old[k]) !== norm_(v);
    if (changed) changes++;
    const col = /^חסר/.test(v) ? '#c4533f' : (/^(מצורף|נשלח קודם)/.test(v) ? '#2f9e6a' : '#14313a');
    rows += '<tr style="' + (changed ? 'background:#fff6dc' : '') + '"><td style="padding:8px 12px;border-top:1px solid #e3eeed;width:45%;color:#5d7580">' + esc_(k) +
      '</td><td style="padding:8px 12px;border-top:1px solid #e3eeed;font-weight:bold;color:' + col + '">' + esc_(v) +
      (changed ? '<div style="font-weight:normal;font-size:12px;color:#6b4800">✏️ עודכן' + (old[k] ? ' · היה: ' + esc_(old[k]) : ' · חדש') + '</div>' : '') + '</td></tr>';
  });
  let html = '<div dir="rtl" style="font-family:Arial,sans-serif;font-size:15px;color:#14313a;max-width:640px">';
  html += '<div style="background:' + (old ? '#a06a00' : '#0e6b6b') + ';color:#fff;padding:16px 20px;border-radius:12px 12px 0 0">' +
    '<div style="font-size:20px;font-weight:bold">' + (old ? 'עדכון לשאלון (שליחה מס׳ ' + count + ')' : 'שאלון חדש התקבל') + '</div>' +
    '<div style="opacity:.85">' + esc_(stamp) + '</div></div>';
  if (old) html += '<div style="background:#fff6dc;padding:10px 14px;border:1px solid #f0d99a">' +
    (changes ? 'השורות שהשתנו מאז השליחה הקודמת מסומנות בצהוב (' + changes + ').' : 'לא השתנו פרטים — נוספו רק קבצים.') + '</div>';
  html += '<table style="width:100%;border-collapse:collapse;background:#fff;border:1px solid #d3e2e1">' + rows + '</table>';
  html += '<p style="margin-top:16px">📎 ' + (nFiles ? nFiles + ' קבצים ' + (old ? 'חדשים ' : '') + (attached ? 'מצורפים למייל וגם שמורים' : '(גדולים מדי לצירוף) שמורים') : 'אין קבצים חדשים בשליחה זו. כל הקבצים שמורים') +
    ' בדרייב: <a href="' + folderUrl + '">פתיחת תיקיית המשפחה</a></p></div>';
  return html;
}
