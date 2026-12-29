// TEDxNIA Youth signups: saves name, school and email to a Google Sheet and sends an automatic confirmation email.
// The email is sent from the Google account that deploys this script (Deploy > "Execute as: Me").
// Setup: new Google Sheet > Extensions > Apps Script > paste this > run "authorize" once > Deploy > New deployment > Web app
// (Execute as: Me, Who has access: Anyone). Copy the Web app URL into ENDPOINT in index.html.

var SHEET_NAME = 'Subscribers';
var ALLOWED_DOMAINS = [];  // optional: e.g. ['yourschool.edu.qa']. If filled in, only these email domains can sign up.
var REPLY_TO = '';         // optional: replies to the confirmation email go here, e.g. 'team@example.com'

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var p = e.parameter || {};
    if (p.company) return out('ok');                        // hidden field: only bots fill it in
    var email = String(p.email || '').trim().toLowerCase();
    var name = clean(p.name), school = clean(p.school);
    if (name.length < 2 || school.length < 2) return out('invalid');
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || /^[=+\-@]/.test(email)) return out('invalid');
    if (ALLOWED_DOMAINS.length && ALLOWED_DOMAINS.indexOf(email.split('@')[1]) < 0) return out('domain');

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) sh.appendRow(['Date', 'Name', 'School', 'Email', 'Language', 'Confirmation email']);

    var existing = sh.getRange(2, 4, Math.max(sh.getLastRow() - 1, 1), 1).getValues().flat();
    if (existing.indexOf(email) > -1) return out('exists');

    var lang = p.lang === 'ar' ? 'ar' : 'en';
    sh.appendRow([new Date(), name, school, email, lang, '']);
    var row = sh.getLastRow();
    try {
      var opts = {
        to: email,
        name: 'TEDxNIA Youth',
        subject: lang === 'ar' ? 'تم تسجيلك في قائمة TEDxNIA Youth' : 'You are on the TEDxNIA Youth list',
        htmlBody: body(name, lang)
      };
      if (REPLY_TO) opts.replyTo = REPLY_TO;
      MailApp.sendEmail(opts);
      sh.getRange(row, 6).setValue('sent');
    } catch (err) {
      sh.getRange(row, 6).setValue('failed');
    }
    return out('ok');
  } catch (err) {
    return out('error');
  } finally {
    lock.releaseLock();
  }
}

function body(name, lang) {
  var n = esc(name), box = 'font-family:Arial,sans-serif;max-width:480px;margin:auto;padding:24px;border-top:6px solid #E62B1E';
  var head = '<h2 style="margin:0 0 12px"><span style="color:#E62B1E">TEDx</span>NIA Youth</h2>';
  if (lang === 'ar') {
    return '<div dir="rtl" style="' + box + ';text-align:right">' + head +
      '<p>مرحبًا ' + n + '، شكرًا لانضمامك إلى قائمتنا. سنراسلك بأخبار المتحدثين والمكان والتسجيل لحدثنا يوم <b>السبت 27 مارس 2027</b> في أكاديمية نيوتن الدولية بلوسيل، قطر.</p>' +
      '<p>نراسلك فقط بأخبار TEDxNIA Youth. لإيقاف الرسائل، ردّ بكلمة «إلغاء الاشتراك».</p>' +
      '<p style="color:#777;font-size:12px">يُقام حدث TEDx المستقل هذا برخصة من TED.</p></div>';
  }
  return '<div style="' + box + '">' + head +
    '<p>Hi ' + n + ', thanks for joining our list. We will email you about speakers, the venue and registration for our event on <b>Saturday, 27 March 2027</b> at Newton International Academy, Lusail, Qatar.</p>' +
    '<p>We only email you about TEDxNIA Youth. To stop receiving emails, reply with the word "unsubscribe".</p>' +
    '<p style="color:#777;font-size:12px">This independent TEDx event is operated under license from TED.</p></div>';
}

// Stops spreadsheet formulas and trims long entries.
function clean(s) {
  s = String(s || '').replace(/\s+/g, ' ').trim().slice(0, 100);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
function esc(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
function out(text) { return ContentService.createTextOutput(text); }

// Run this once from the Apps Script editor (select "authorize" > Run) to grant permission to send email.
// The log also shows how many emails you can still send today.
function authorize() {
  SpreadsheetApp.getActiveSpreadsheet();
  Logger.log('Emails you can still send today: ' + MailApp.getRemainingDailyQuota());
}
