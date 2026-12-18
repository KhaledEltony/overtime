/**
 * UAC — تسجيل الدوام الإضافي · Apps Script Web App · v4
 * ================================================================
 * إيه الجديد في v4:
 *  • idempotency كامل: كل سجل بيتكتب مرة واحدة بالـid، وأي إعادة إرسال بتحدّث نفس السطر مش بتضيف سطر جديد.
 *  • تاب «سجل الأخطاء»: كل خطأ بيتسجل بسطر (الوقت، العملية، الرسالة، جزء من البيانات).
 *  • تنبيه: عند فشل أي صف بيتبعت إيميل لـ ALERT_EMAIL (بحد أقصى إيميل كل 10 دقايق لحد ما الدنيا تهدى).
 *  • نسخ احتياطي سحابي: action:"backup" بيعمل نسخة في فولدر على Drive ويرجّع تاريخها وعدد السجلات.
 *  • تغيير PIN للأمين: action:"user.pin".
 *  • فحص يومي (Trigger): يتأكد من الأعمدة، ينضّف النسخ القديمة، ويسجل أي مشكلة.
 *
 * ================================================================
 * خطوات التفعيل (مرة واحدة):
 * 1) افتح الشيت ← Extensions ← Apps Script.
 * 2) الصق الكود ده كله في ملف Code.gs (امسح اللي فيه الأول).
 * 3) غيّر الثلاثة دول فوق: SHEET_ID (من لينك الشيت بين /d/ و /edit)، ALERT_EMAIL (إيميلك)،
 *    و BACKUP_FOLDER لو عايز اسم تاني لفولدر النسخ (هيتعمل أوتوماتيك).
 * 4) Deploy ← New deployment ← نوع Web app:
 *      Execute as: Me      |      Who has access: Anyone
 *    ← Deploy ← انسخ رابط الـ/exec.
 * 5) افتح صفحة التطبيق ← الإعدادات ← الصق الرابط في «رابط التجميع» (مرة واحدة على كل جهاز).
 * 6) من Apps Script: اختار الدالة installTriggers ← Run (مرة واحدة) — بتعمل فحص يومي الساعة 3 الفجر.
 * 7) اختبر: من الصفحة سجّل مسودة، ثم افتح الشيت — لازم تلاقي سطر جديد وعمود «الحالة» = مسودة.
 * 8) للترحيل: من الصفحة زرار «ترحيل» — العمود بيتغير لـ«مُرحّل» ووقت الترحيل واسم اللي رحّل بيتكتبوا.
 *
 * ملاحظة أمان: الأرقام السرية بتتخزن في تاب «الأمناء» جوه الشيت (مش في الكود ولا في أي ملف عام)،
 * والدخول بيتبعت كـSHA-256(كود|PIN|وقت) — الـPIN نفسه مابيمشيش في الشبكة.
 */

var SHEET_ID      = "PUT_YOUR_SPREADSHEET_ID_HERE";
var ALERT_EMAIL   = "PUT_YOUR_EMAIL_HERE";
var SHEET_NAME    = "التسجيل";
var USERS_NAME    = "الأمناء";
var ERRORS_NAME   = "سجل الأخطاء";
var BACKUP_FOLDER = "UAC-Overtime-Backups";
var KEEP_BACKUPS  = 30;          // عدد النسخ اللي بتتحفظ
var WINDOW_MS     = 120000;      // صلاحية هاش الدخول: دقيقتين
var ALERT_GAP_MS  = 600000;      // إيميل تنبيه واحد كل 10 دقايق بالكتير

var HEAD  = ["id","التاريخ","اليوم","الكود","الاسم","الوظيفة","الجنسية","الوردية",
             "دخول","خروج","الساعات","الإضافي","ملاحظة","الحالة","وقت الترحيل","رحّله",
             "سجّله","كود الأمين","الجهاز","وقت التسجيل"];
var UHEAD = ["الكود","الاسم","الرقم السري","الصلاحية","نشط"];
var EHEAD = ["الوقت","العملية","الرسالة","تفاصيل"];

var C_ID=1, C_DATE=2, C_DAY=3, C_CODE=4, C_NAME=5, C_JOB=6, C_NAT=7, C_SHIFT=8, C_IN=9, C_OUT=10,
    C_HOURS=11, C_OT=12, C_NOTE=13, C_STATUS=14, C_TAT=15, C_TBY=16, C_BYNAME=17, C_BY=18, C_DEV=19, C_TS=20;

/* ================= أدوات عامة ================= */
function ss_(){ return SpreadsheetApp.openById(SHEET_ID); }

function sheet_(name, head){
  var sh = ss_().getSheetByName(name) || ss_().insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.appendRow(head);
    sh.setRightToLeft(true);
    sh.getRange(1,1,1,head.length).setFontWeight("bold");
    sh.setFrozenRows(1);
  }
  return sh;
}

function hex_(bytes){
  var s = "";
  for (var i = 0; i < bytes.length; i++) {
    var b = (bytes[i] < 0 ? bytes[i] + 256 : bytes[i]).toString(16);
    s += (b.length === 1 ? "0" : "") + b;
  }
  return s;
}
function pad_(n){ return (n < 10 ? "0" : "") + n; }
function fmtDate_(v){
  if (v instanceof Date) return v.getFullYear() + "-" + pad_(v.getMonth()+1) + "-" + pad_(v.getDate());
  return String(v || "");
}
function fmtTime_(v){
  if (v instanceof Date) return pad_(v.getHours()) + ":" + pad_(v.getMinutes());
  return String(v || "");
}
function out_(o, cb){
  var payload = JSON.stringify(o);
  if (cb) return ContentService.createTextOutput(cb + "(" + payload + ");").setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(payload).setMimeType(ContentService.MimeType.JSON);
}

/* ================= سجل الأخطاء + التنبيه ================= */
function logError_(op, err, details){
  try {
    var sh = sheet_(ERRORS_NAME, EHEAD);
    sh.appendRow([new Date(), String(op || ""), String(err && err.message ? err.message : err || ""),
                  String(details || "").slice(0, 480)]);
  } catch(e){}
  alert_(op, err, details);
}
function alert_(op, err, details){
  try {
    if (!ALERT_EMAIL || ALERT_EMAIL.indexOf("@") < 0) return;
    var props = PropertiesService.getScriptProperties();
    var last = Number(props.getProperty("lastAlert") || 0);
    if (Date.now() - last < ALERT_GAP_MS) return;      // مانع تكرار الإيميلات
    props.setProperty("lastAlert", String(Date.now()));
    MailApp.sendEmail({
      to: ALERT_EMAIL,
      subject: "⚠️ خطأ في تطبيق الإضافي — " + String(op || ""),
      body: "العملية: " + String(op || "") + "\nالرسالة: " + String(err && err.message ? err.message : err) +
            "\nالتفاصيل: " + String(details || "").slice(0, 400) +
            "\n\nالوقت: " + new Date().toString() +
            "\nسجل الأخطاء الكامل في تاب «" + ERRORS_NAME + "» جوه الشيت."
    });
  } catch(e){}
}

/* ================= الأمناء ================= */
function usersRows_(){
  var sh = sheet_(USERS_NAME, UHEAD);
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow()-1, UHEAD.length).getValues();
}
function findUser_(code){
  var rows = usersRows_();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === String(code).trim())
      return { row:i+2, code:String(rows[i][0]).trim(), name:String(rows[i][1]),
               pin:String(rows[i][2]), role:String(rows[i][3] || "keeper"),
               active:rows[i][4] !== false && String(rows[i][4]) !== "FALSE" };
  }
  return null;
}
function tokenFor_(code){
  var t = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperty("tok:" + t, String(code));
  return t;
}
function userByToken_(token){
  if (!token) return null;
  var code = PropertiesService.getScriptProperties().getProperty("tok:" + token);
  return code ? findUser_(code) : null;
}
function adminByToken_(token){
  var u = userByToken_(token);
  return (u && u.role === "admin" && u.active) ? u : null;
}

/* ================= الدخول ================= */
function login_(code, ts, hash){
  var u = findUser_(code);
  if (!u) return { ok:false, error:"no_user" };
  if (!u.active) return { ok:false, error:"inactive" };
  if (Math.abs(Date.now() - Number(ts)) > WINDOW_MS) return { ok:false, error:"expired" };
  var expect = hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(code) + "|" + u.pin + "|" + String(ts)));
  if (expect !== String(hash || "").toLowerCase()) return { ok:false, error:"bad_pin" };
  return { ok:true, name:u.name, role:u.role, token:tokenFor_(code) };
}

/* ================= إدارة الأمناء (أدمن) ================= */
function users_(token){
  if (!adminByToken_(token)) return { ok:false, error:"forbidden" };
  return { ok:true, rows: usersRows_().map(function(r){
    return { code:String(r[0]), name:String(r[1]), role:String(r[3] || "keeper"), active:(r[4] !== false && String(r[4]) !== "FALSE") };
  }) };
}
function userAdd_(p){
  if (!adminByToken_(p.token)) return { ok:false, error:"forbidden" };
  var code = String(p.code || "").trim(), name = String(p.name || "").trim(), pin = String(p.pin || "").trim();
  if (!code || !name || !pin) return { ok:false, error:"missing" };
  if (findUser_(code)) return { ok:false, error:"exists" };
  sheet_(USERS_NAME, UHEAD).appendRow([code, name, pin, (p.role === "admin" ? "admin" : "keeper"), true]);
  return { ok:true };
}
function userSet_(p){
  if (!adminByToken_(p.token)) return { ok:false, error:"forbidden" };
  var u = findUser_(p.code);
  if (!u) return { ok:false, error:"no_user" };
  sheet_(USERS_NAME, UHEAD).getRange(u.row, 5).setValue(String(p.active) === "1");
  return { ok:true };
}
function userPin_(p){
  if (!adminByToken_(p.token)) return { ok:false, error:"forbidden" };
  var u = findUser_(p.code);
  if (!u) return { ok:false, error:"no_user" };
  var pin = String(p.pin || "").trim();
  if (!/^\d{3,8}$/.test(pin)) return { ok:false, error:"bad_pin" };
  sheet_(USERS_NAME, UHEAD).getRange(u.row, 3).setValue(pin);
  return { ok:true };
}
function userDel_(p){
  if (!adminByToken_(p.token)) return { ok:false, error:"forbidden" };
  var u = findUser_(p.code);
  if (!u) return { ok:false, error:"no_user" };
  sheet_(USERS_NAME, UHEAD).deleteRow(u.row);
  return { ok:true };
}

/* ================= التسجيلات ================= */
function rowById_(sh, id){
  if (!id || sh.getLastRow() < 2) return 0;
  var ids = sh.getRange(2, C_ID, sh.getLastRow()-1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}
function allRows_(sh){
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow()-1, HEAD.length).getValues();
}
function rowOut_(r){
  return { id:String(r[0]), date:fmtDate_(r[1]), day:String(r[2]), code:r[3], name:String(r[4]), job:String(r[5]),
           nat:String(r[6]), shift:String(r[7]), in:fmtTime_(r[8]), out:fmtTime_(r[9]),
           hours:Number(r[10])||0, ot:Number(r[11])||0, note:String(r[12]),
           status:(String(r[13]) === "مُرحّل" ? "sent" : "draft"),
           tAt:(r[14] ? new Date(r[14]).getTime() : 0), tBy:String(r[15] || ""),
           byName:String(r[16]), by:String(r[17]), dev:String(r[18]),
           ts:(r[19] ? new Date(r[19]).getTime() : 0) };
}
function pull_(token){
  var u = userByToken_(token);
  if (!u) return { ok:false, error:"forbidden" };
  var sh = sheet_(SHEET_NAME, HEAD);
  var rows = allRows_(sh).filter(function(r){
    return u.role === "admin" ? true : String(r[C_BY-1]) === String(u.code);
  }).map(rowOut_);
  return { ok:true, rows:rows };
}
function rows_(token){
  if (!adminByToken_(token)) return { ok:false, error:"forbidden" };
  return { ok:true, rows: allRows_(sheet_(SHEET_NAME, HEAD)).map(rowOut_) };
}

/* ترحيل دفعة أو فتحها */
function status_(p){
  var u = userByToken_(p.token);
  if (!u) return { ok:false, error:"forbidden" };
  var sh = sheet_(SHEET_NAME, HEAD);
  var ids = String(p.ids || "").split(",").map(function(x){ return x.trim(); }).filter(Boolean);
  if (!ids.length) return { ok:false, error:"no_ids" };
  var sent = String(p.status) === "sent", rows = allRows_(sh), n = 0;
  for (var i = 0; i < rows.length; i++) {
    if (ids.indexOf(String(rows[i][C_ID-1])) < 0) continue;
    if (u.role !== "admin" && String(rows[i][C_BY-1]) !== String(u.code)) continue;
    var rng = sh.getRange(i + 2, C_STATUS, 1, 3);
    if (sent) rng.setValues([["مُرحّل", new Date(Number(p.tAt) || Date.now()), u.name]]);
    else      rng.setValues([["مسودة", "", ""]]);
    n++;
  }
  return { ok:true, changed:n };
}

/* ================= النسخ الاحتياطي السحابي ================= */
function backupFolder_(){
  var it = DriveApp.getFoldersByName(BACKUP_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(BACKUP_FOLDER);
}
function backup_(token){
  var u = userByToken_(token);
  if (!u) return { ok:false, error:"forbidden" };
  var folder = backupFolder_(), stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd-HHmm");
  var n = 0;
  if (u.role === "admin") {
    var copy = DriveApp.getFileById(SHEET_ID).makeCopy("UAC-overtime-backup-" + stamp, folder);
    n = Math.max(0, sheet_(SHEET_NAME, HEAD).getLastRow() - 1);
    PropertiesService.getScriptProperties().setProperty("lastBk", String(Date.now()));
    return { ok:true, at:Date.now(), rows:n, file:copy.getName(), url:copy.getUrl() };
  }
  /* الأمين: نسخة JSON بسجلاته هو */
  var sh = sheet_(SHEET_NAME, HEAD);
  var mine = allRows_(sh).filter(function(r){ return String(r[C_BY-1]) === String(u.code); }).map(rowOut_);
  folder.createFile("UAC-drafts-" + u.code + "-" + stamp + ".json", JSON.stringify(mine, null, 2), MimeType.PLAIN_TEXT);
  PropertiesService.getScriptProperties().setProperty("lastBk", String(Date.now()));
  return { ok:true, at:Date.now(), rows:mine.length };
}

/* ================= POST: حفظ/تحديث سجل (idempotent) ================= */
function doPost(e){
  var op = "post.record";
  try {
    var d = JSON.parse(e.postData.contents);
    var sh = sheet_(SHEET_NAME, HEAD);
    var st = (String(d.status) === "sent" || d.sent === true) ? "مُرحّل" : "مسودة";
    var day = "";
    try { day = ["الأحد","الاثنين","الثلاثاء","الأربعاء","الخميس","الجمعة","السبت"][new Date(d.date + "T00:00:00").getDay()]; } catch(err){}

    var row = rowById_(sh, d.id);
    if (row) {
      /* نفس الـid = تحديث نفس السطر. لو السجل مُرحّل بالفعل في الشيت، الحالة ماترجعش مسودة بالغلط */
      var curStatus = String(sh.getRange(row, C_STATUS).getValue() || "");
      if (curStatus === "مُرحّل" && st !== "مُرحّل") st = "مُرحّل";
      sh.getRange(row, C_DATE, 1, C_TS).setValues([[ d.date || "", day, d.code || "", d.name || "", d.job || "",
        d.nat || "", d.shift || "", d.in || "", d.out || "", d.hours || 0, d.ot || 0, d.note || "",
        st,
        (st === "مُرحّل" ? (d.tAt ? new Date(Number(d.tAt)) : new Date()) : ""),
        (st === "مُرحّل" ? (d.tBy || d.byName || "") : ""),
        d.byName || "", d.by || "", d.dev || "", (d.ts ? new Date(d.ts) : new Date()) ]]);
      return out_({ ok:true, updated:true });
    }

    sh.appendRow([ d.id || "", d.date || "", day, d.code || "", d.name || "", d.job || "", d.nat || "",
                   d.shift || "", d.in || "", d.out || "", d.hours || 0, d.ot || 0, d.note || "",
                   st,
                   (st === "مُرحّل" ? (d.tAt ? new Date(Number(d.tAt)) : new Date()) : ""),
                   (st === "مُرحّل" ? (d.tBy || d.byName || "") : ""),
                   d.byName || "", d.by || "", d.dev || "", (d.ts ? new Date(d.ts) : new Date()) ]);
    return out_({ ok:true });
  } catch(err) {
    logError_(op, err, (e && e.postData && e.postData.contents || "").slice(0, 400));
    return out_({ ok:false, error:String(err) });
  }
}

/* ================= GET ================= */
function doGet(e){
  var p = (e && e.parameter) || {}, r, a = p.action || "";
  try {
    if (a === "login")         r = login_(p.code, p.ts, p.h);
    else if (a === "users")    r = users_(p.token);
    else if (a === "user.add") r = userAdd_(p);
    else if (a === "user.set") r = userSet_(p);
    else if (a === "user.pin") r = userPin_(p);
    else if (a === "user.del") r = userDel_(p);
    else if (a === "pull")     r = pull_(p.token);
    else if (a === "rows")     r = rows_(p.token);
    else if (a === "status")   r = status_(p);
    else if (a === "backup")   r = backup_(p.token);
    else if (a === "health")   r = health_();
    else                       r = { ok:false, error:"unknown_action" };
  } catch(err) {
    logError_("get." + a, err, JSON.stringify(p).slice(0, 300));
    r = { ok:false, error:String(err) };
  }
  return out_(r, p.callback);
}

/* ================= فحص يومي + Trigger ================= */
function health_(){
  var sh = sheet_(SHEET_NAME, HEAD);
  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  var missing = HEAD.filter(function(h){ return head.indexOf(h) < 0; });
  if (missing.length) logError_("health.headers", "أعمدة ناقصة: " + missing.join(", "), "");
  return { ok:true, rows: Math.max(0, sh.getLastRow() - 1), missing:missing };
}
function pruneBackups_(){
  var folder = backupFolder_(), files = folder.getFiles(), all = [];
  while (files.hasNext()) all.push(files.next());
  all.sort(function(a, b){ return b.getDateCreated().getTime() - a.getDateCreated().getTime(); });
  for (var i = KEEP_BACKUPS; i < all.length; i++) { try { all[i].setTrashed(true); } catch(e){} }
  return all.length;
}
function dailyCheck(){
  try {
    health_();
    pruneBackups_();
    PropertiesService.getScriptProperties().setProperty("lastCheck", String(Date.now()));
  } catch(err) { logError_("dailyCheck", err, ""); }
}
/* شغّلها مرة واحدة من محرر Apps Script: بتعمل فحص يومي الساعة 3 الفجر */
function installTriggers(){
  var all = ScriptApp.getProjectTriggers();
  for (var i = 0; i < all.length; i++) {
    if (all[i].getHandlerFunction() === "dailyCheck") ScriptApp.deleteTrigger(all[i]);
  }
  ScriptApp.newTrigger("dailyCheck").timeBased().atHour(3).everyDays(1).create();
  return "تم — فحص يومي الساعة 3 الفجر";
}
