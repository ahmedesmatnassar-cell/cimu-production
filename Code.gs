// النسخة 3.3 (قفل الشهر 26-25، إجازة مرضي، غياب، منع تعارض الحالات، كاش الإعدادات). بعد اللصق: نشر > إدارة عمليات النشر > تعديل > إصدار جديد. شغّل مرة واحدة: setupMonthClose ثم buildAttendance.
// (النسخة 2 القديمة) - استبدل بها الكود القديم كله في Apps Script ثم: نشر > إدارة عمليات النشر > تعديل > إصدار جديد
// ايميل التنبيهات: اكتب هنا أي ايميل (جوجل أو غيره). لأكتر من ايميل افصل بينهم بفاصلة. لو سبته فاضي هيروح لايميل حسابك.
// كلمة مرور الإعدادات في التطبيق: اكتبها هنا (لازم تتحدد وإلا الإعدادات متقفلة)
const ADMIN_PASS = "9219";
const ALERT_EMAIL = "Ahmed.esmat@sectors-construction.com";
const TAB = "يومية PWA", CFG = "القوائم", REP = "تقارير", IDCOL = 13;
const HEAD = ["وقت الإرسال","التاريخ","القسم","المشرف","كود العامل","اسم العامل","المكان","المشروع","البند","وصف العمل","ساعات العمل","ساعات السهرة","معرّف الإرسال","المُرسِل","معرّف الجهاز","الجهاز","آخر تعديل"];
const PROJECTS = ["SPA","Mazzej-2","NXT","ICR-7","ICR-6","ICR-5","MCS","Factory"];
const SEED = {
 "النجارة":["عبد الظاهر محمد",[[754,"محمود علي السيد عبد القادر عرفة"],[816,"وجيه إسماعيل حفنى سلطان"],[8025,"محمد فايز صابر جمعة"]]],
 "الماكينات":["عبد الظاهر محمد",[[713,"عبد الظاهر محمد جمعة عبد الله (مشرف)"],[736,"بدير حسني أحمد بنداري"],[742,"أحمد متولي عبد القادر الطنطاوي"]]],
 "الدهانات":["عماد جمعة",[[763,"عماد جمعة حسين رمضان (مشرف)"],[722,"محمود محمد أحمد عبد المقصود"],[8012,"ناصر عويس شفيق محمد"],[8018,"مدبولي محمد مدبولي شافعي"]]],
 "التركيبات":["محمد بيومي",[[759,"محمد بيومي سعد بيومي (مشرف)"],[817,"طارق سيد محمود موسى"],[818,"سلامه سلامه محمد عبد الجليل"],[887,"محمد عبد الرحمن احمد محمد الأسود"],[8022,"اسلام احمد محمد احمد"],[8024,"عبد الله محمد راشد علي منصور"],[8027,"ايمن عابدين حسن عبد اللاه"]]]
};
const SUPCODES = [713,759,763];
const txt = s => ContentService.createTextOutput(s);
const json = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const ss = () => SpreadsheetApp.getActiveSpreadsheet();
const ds = d => d instanceof Date ? Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd") : String(d).slice(0, 10).replace(/\//g, "-");
// يقرا آخر WIN صف بس (أسرع لما الشيت يكبر). off = رقم أول صف اتقرا فعلاً في الشيت.
const WIN = 4000;
// ===== v3.3: حالات عدم الحضور + فترة الشهر 26 -> 25 =====
const OFF = ["أجازة", "اجازة مرضي", "غياب"];          // مكان العمل اللي مفيهوش شغل (من غير مشروع/ساعات)
const isOff_ = l => OFF.indexOf(String(l)) > -1;
const MON = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
// الفترة اللي فيها التاريخ ref (yyyy-mm-dd): من 26 للشهر اللي قبله لحد 25. الاسم باسم شهر النهاية: 26-10 لـ 25-11 = "Nov 2026"
function periodOf_(ref) {
  const p = String(ref).slice(0, 10).split("-").map(Number); let y = p[0], m = p[1];
  if (p[2] >= 26) { m++; if (m > 12) { m = 1; y++; } }
  let py = y, pm = m - 1; if (pm < 1) { pm = 12; py--; }
  const z = n => ("0" + n).slice(-2);
  return { from: py + "-" + z(pm) + "-26", to: y + "-" + z(m) + "-25", name: MON[m - 1] + " " + y };
}
function dayBefore_(d) { const p = d.split("-").map(Number), t = new Date(Date.UTC(p[0], p[1] - 1, p[2] - 1)); return t.getUTCFullYear() + "-" + ("0" + (t.getUTCMonth() + 1)).slice(-2) + "-" + ("0" + t.getUTCDate()).slice(-2); }

function rows_(sh, cols, n) { const last = sh.getLastRow(); if (last < 2) return { v: [], off: 2 }; const start = Math.max(2, last - (n || WIN) + 1); return { v: sh.getRange(start, 1, last - start + 1, cols).getValues(), off: start }; }
// يوم الإجازة الأسبوعية من ورقة الحضور (خلية D2) بنفس ترقيم WEEKDAY: 1=الأحد ... 6=الجمعة، 7=السبت
function weeklyOff_() { const s = ss().getSheetByName("الحضور"), v = s ? Number(s.getRange("D2").getValue()) : 6; return v >= 1 && v <= 7 ? v : 6; }
function weekday_() { return (Number(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "u")) % 7) + 1; }

function tab_() {
  let sh = ss().getSheetByName(TAB);
  if (!sh) { sh = ss().insertSheet(TAB); sh.appendRow(HEAD); sh.setFrozenRows(1); sh.setRightToLeft(true); }
  else if (sh.getRange(1, 14).getValue() === "" || sh.getRange(1, 17).getValue() === "") sh.getRange(1, 14, 1, 4).setValues([HEAD.slice(13)]);
  return sh;
}
function sums_(all, skip) { const m = {}; all.forEach((r, i) => { if (i === skip) return; const k = ds(r[1]) + "|" + r[4]; m[k] = (m[k] || 0) + Number(r[10] || 0); }); return m; }
function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const b = JSON.parse(e.postData.contents);
    if (b.action === "auth") return txt(!ADMIN_PASS ? "unset" : (b.pass === ADMIN_PASS ? "ok" : "no"));
    const admin = !!ADMIN_PASS && b.pass === ADMIN_PASS;
    if (b.action === "cfg_save") { if (!admin) return txt("no"); const seen = {}; let dc = null; Object.keys(b.cfg.depts).forEach(d => b.cfg.depts[d].workers.forEach(w => { if (seen[w[0]]) dc = w[0]; seen[w[0]] = 1; })); if (dc !== null) return txt("dupcode:" + dc); saveCfg_(b.cfg); return txt("ok"); }
    if (b.action === "dash") { if (!admin) return txt("no"); return json(dash_()); }
    const sh = tab_(), last = sh.getLastRow(), W_ = rows_(sh, 13), all = W_.v, off = W_.off;
    const ids = all.map(r => String(r[12]));
    if (b.action === "del") {
      for (let i = ids.length - 1; i >= 0; i--) if (ids[i] === String(b.id)) sh.deleteRow(i + off);
      return txt("ok");
    }
    if (b.action === "edit") {
      const pos = []; ids.forEach((x, i) => { if (x === String(b.id)) pos.push(i); });
      const i0 = pos[b.k]; if (i0 === undefined) return txt("nf");
      const r0 = all[i0], f = b.f, isoff = isOff_(f.l), m = sums_(all, i0);
      const h1 = isoff ? 0 : Number(f.a || 0), h2 = isoff ? 0 : Number(f.b || 0), key = ds(r0[1]) + "|" + r0[4];
      if (h1 < 0 || (m[key] || 0) + h1 > 8) return txt("over:" + r0[5]);
      const others = all.filter((r, i) => i !== i0 && ds(r[1]) + "|" + r[4] === key);
      if (others.length && (isoff || others.some(r => isOff_(r[6])))) return txt("conflict:" + r0[5]);
      sh.getRange(i0 + off, 7, 1, 6).setValues([[f.l, isoff ? "" : f.p, isoff ? "" : f.i, isoff ? "" : f.d, h1, h2]]);
      sh.getRange(i0 + off, 17).setValue(new Date());
      return txt("ok");
    }
    if (ids.indexOf(String(b.id)) !== -1) return txt("dup");
    const today = ds(new Date()), lim = ds(new Date(Date.now() - 3 * 864e5));
    if (b.records.some(r => r.date > today || (r.date < lim && !admin))) return txt("date");
    const ex = {}; all.forEach(r => { const k = ds(r[1]) + "|" + r[4], o = ex[k] = ex[k] || { off: 0 }; if (isOff_(r[6])) o.off++; });
    const clash = []; b.records.forEach(r => { const o = ex[r.date + "|" + r.code]; if (o && (isOff_(r.loc) || o.off) && clash.indexOf(r.worker) < 0) clash.push(r.worker); });
    if (clash.length) return txt("conflict:" + clash.join("، "));
    const tot = sums_(all, -1);
    b.records.forEach(r => { const k = r.date + "|" + r.code; tot[k] = (tot[k] || 0) + Number(r.h1 || 0); });
    const over = []; b.records.forEach(r => { if (tot[r.date + "|" + r.code] > 8 && over.indexOf(r.worker) < 0) over.push(r.worker); });
    if (over.length) return txt("over:" + over.join("، "));
    const now = new Date();
    const out = b.records.map(r => { const p = r.date.split("-"); return [now, new Date(+p[0], +p[1] - 1, +p[2]), r.dept, r.supervisor, r.code, r.worker, r.loc, r.project, r.item, r.desc, r.h1, r.h2, b.id, r.submitter || "", r.devId || "", r.device || ""]; });
    sh.getRange(last + 1, 1, out.length, out[0].length).setValues(out);
    sh.getRange(last + 1, 2, out.length, 1).setNumberFormat("yyyy-mm-dd");
    return txt("ok");
  } finally { lock.releaseLock(); }
}
function doGet(e) {
  const a = (e.parameter || {}).action;
  if (a === "cfg") return json(cfg_());
  if (a === "hist") return json(hist_(e.parameter.dept));
  return txt("ok");
}
function cfgSheet_() {
  let sh = ss().getSheetByName(CFG);
  if (!sh) {
    sh = ss().insertSheet(CFG);
    const rows = [["القسم","الكود","الاسم","مشرف؟ (نعم)","اسم مشرف القسم","","المشاريع"]];
    Object.keys(SEED).forEach(d => SEED[d][1].forEach(w => rows.push([d, w[0], w[1], SUPCODES.indexOf(w[0]) > -1 ? "نعم" : "", SEED[d][0]])));
    sh.getRange(1, 1, rows.length, 5).setValues(rows.map(r => r.slice(0, 5)));
    sh.getRange(1, 7, PROJECTS.length + 1, 1).setValues([["المشاريع"]].concat(PROJECTS.map(p => [p])));
    sh.setFrozenRows(1); sh.setRightToLeft(true);
  }
  return sh;
}
function saveCfg_(c) {
  const sh = cfgSheet_(); sh.clearContents();
  const rows = [["القسم","الكود","الاسم","مشرف؟ (نعم)","اسم مشرف القسم"]];
  Object.keys(c.depts).forEach(d => c.depts[d].workers.forEach(w => rows.push([d, w[0], w[1], (c.sups || []).indexOf(w[0]) > -1 ? "نعم" : "", c.depts[d].sup || ""])));
  sh.getRange(1, 1, rows.length, 5).setValues(rows);
  sh.getRange(1, 7, c.projects.length + 1, 1).setValues([["المشاريع"]].concat(c.projects.map(p => [p])));
  try { CacheService.getScriptCache().remove("cfg"); } catch (e) {}
}
function cfg_() {   // مخزّنة 10 دقايق في الكاش (أسرع بكتير)، وبتتمسح لما الإعدادات تتحفظ
  try { const k = CacheService.getScriptCache().get("cfg"); if (k) return JSON.parse(k); } catch (e) {}
  const v = cfgSheet_().getDataRange().getValues().slice(1), depts = {}, sups = [], proj = [];
  v.forEach(r => {
    if (r[0] && r[1] !== "" && r[2]) {
      (depts[r[0]] = depts[r[0]] || { sup: r[4] || "", workers: [] }).workers.push([Number(r[1]), String(r[2])]);
      if (String(r[3]).trim() === "نعم") sups.push(Number(r[1]));
    }
    if (r[6]) proj.push(String(r[6]));
  });
  const out = { depts: depts, sups: sups, projects: proj };
  try { CacheService.getScriptCache().put("cfg", JSON.stringify(out), 600); } catch (e) {}
  return out;
}
function hist_(dept) {
  const sh = tab_(), last = sh.getLastRow(); if (last < 2) return [];
  const tz = Session.getScriptTimeZone(), v = rows_(sh, 16).v, lim = ds(new Date(Date.now() - 14 * 864e5)), g = {};
  v.forEach(r => {
    const d = ds(r[1]); if (r[2] !== dept || d < lim) return;
    const id = String(r[12]);
    const o = g[id] = g[id] || { id: id, date: d, t: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, "HH:mm") : "", by: r[13], dv: r[15], n: 0, h1: 0, h2: 0, codes: [], rows: [] };
    const a = Number(r[10] || 0), b = Number(r[11] || 0);
    o.n++; o.h1 += a; o.h2 += b; if (o.codes.indexOf(r[4]) < 0) o.codes.push(r[4]);
    o.rows.push({ c: r[4], w: r[5], l: r[6], p: r[7], i: r[8], d: r[9], a: a, b: b });
  });
  return Object.keys(g).map(k => g[k]).sort((x, y) => x.date < y.date ? 1 : x.date > y.date ? -1 : (x.t < y.t ? 1 : -1));
}
function dash_() {
  const sh = tab_(), c = cfg_(), today = ds(new Date()), P0 = periodOf_(today);
  const v = rows_(sh, 12).v, seen = {}, P = {}, L = {}, S = {}, A = {};
  v.forEach(r => {
    const d = ds(r[1]), code = r[4], loc = r[6];
    if (d === today) { const o = seen[code] = seen[code] || { h: 0, st: "" }; o.h += Number(r[10] || 0) + Number(r[11] || 0); o.st = !isOff_(loc) ? "ok" : (o.st === "ok" ? "ok" : loc === "اجازة مرضي" ? "sick" : loc === "غياب" ? "absent" : "leave"); }
    if (d >= P0.from && d <= P0.to) {
      if (loc === "أجازة") (L[code] = L[code] || { w: r[5], days: {} }).days[d] = 1;
      else if (loc === "اجازة مرضي") (S[code] = S[code] || { w: r[5], days: {} }).days[d] = 1;
      else if (loc === "غياب") (A[code] = A[code] || { w: r[5], days: {} }).days[d] = 1;
      else if (r[7]) { const o = P[r[7]] = P[r[7]] || { p: r[7], a: 0, b: 0 }; o.a += Number(r[10] || 0); o.b += Number(r[11] || 0); }
    }
  });
  const t = []; Object.keys(c.depts).forEach(d => c.depts[d].workers.forEach(w => { const s = seen[w[0]]; t.push({ d: d, w: w[1], s: !s ? "none" : s.st, h: s ? s.h : 0 }); }));
  const cnt = M => Object.keys(M).map(k => ({ w: M[k].w, n: Object.keys(M[k].days).length })).sort((x, y) => y.n - x.n);
  return { date: today, period: P0, today: t, projects: Object.keys(P).map(k => P[k]).sort((x, y) => y.a - x.a), leaves: cnt(L), sick: cnt(S), absent: cnt(A) };
}
function backupNow() {
  const it = DriveApp.getFoldersByName("CIMU-Backups"), folder = it.hasNext() ? it.next() : DriveApp.createFolder("CIMU-Backups");
  DriveApp.getFileById(ss().getId()).makeCopy("CIMU-Backup " + ds(new Date()), folder);
  const files = [], fi = folder.getFiles(); while (fi.hasNext()) files.push(fi.next());
  files.sort((a, b) => b.getDateCreated() - a.getDateCreated()); files.slice(14).forEach(f => f.setTrashed(true));
}
function setupBackup() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === "backupNow").forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("backupNow").timeBased().everyDays(1).atHour(2).create();
  SpreadsheetApp.getUi().alert("تم. نسخة احتياطية يومياً الساعة 2 صباحاً في مجلد CIMU-Backups (بيحتفظ بآخر 14 نسخة).");
}
// ===== قفل الشهر: بينسخ أيام الفترة (26 -> 25) لصفحة باسم الشهر (مثلا Nov 2026) وبعد ما يتأكد من العدد بيمسحها من الصفحة الحالية =====
function closeMonth_(to) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    try { backupNow(); } catch (e) {}               // نسخة احتياطية قبل أي مسح
    const sh = tab_(), last = sh.getLastRow(); if (last < 2) return "مفيش بيانات";
    const data = sh.getRange(2, 1, last - 1, HEAD.length).getValues(), keep = [], groups = {};
    data.forEach(r => { const d = ds(r[1]); if (d <= to) { const p = periodOf_(d); (groups[p.name] = groups[p.name] || []).push(r); } else keep.push(r); });
    const names = Object.keys(groups); if (!names.length) return "مفيش أيام تتقفل";
    names.forEach(n => {
      let t = ss().getSheetByName(n);
      if (!t) { t = ss().insertSheet(n); t.appendRow(HEAD); t.setFrozenRows(1); t.setRightToLeft(true); }
      const before = t.getLastRow(), g = groups[n];
      t.getRange(before + 1, 1, g.length, HEAD.length).setValues(g); t.getRange(before + 1, 2, g.length, 1).setNumberFormat("yyyy-mm-dd");
      SpreadsheetApp.flush();
      if (t.getLastRow() - before !== g.length) throw new Error("فشل التحقق من نسخ " + n + " ولم يتم مسح أي شيء");
    });
    sh.getRange(2, 1, last - 1, HEAD.length).clearContent();   // بعد التأكد بس
    if (keep.length) { sh.getRange(2, 1, keep.length, HEAD.length).setValues(keep); sh.getRange(2, 2, keep.length, 1).setNumberFormat("yyyy-mm-dd"); }
    return names.map(n => n + ": " + groups[n].length + " صف").join(" | ");
  } finally { lock.releaseLock(); }
}
function monthEnd() {            // بيتشغل أوتوماتيك يوم 26 الساعة 6 صباحاً
  const y = ds(new Date(Date.now() - 864e5)), p = periodOf_(y), to = y >= p.to ? p.to : dayBefore_(p.from);
  const res = closeMonth_(to), pp = periodOf_(to);
  try { reportFor_(pp); } catch (e) {}
  return res;
}
function closeMonthNow() {      // من قايمة CIMU
  const ui = SpreadsheetApp.getUi(), y = ds(new Date()), p = periodOf_(y), to = y > p.to ? p.to : dayBefore_(p.from);
  if (ui.alert("قفل الفترة لحد " + to + " ونقلها لصفحة " + periodOf_(to).name + " ومسحها من الصفحة الحالية؟", ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  ui.alert(closeMonth_(to));
}
function setupMonthClose() {
  ScriptApp.getProjectTriggers().filter(t => ["monthEnd", "monthlyReport"].indexOf(t.getHandlerFunction()) > -1).forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("monthEnd").timeBased().onMonthDay(26).atHour(6).create();
  SpreadsheetApp.getUi().alert("تم. يوم 26 كل شهر الساعة 6 صباحاً الفترة بتتقفل وتتنقل لصفحة باسم الشهر، ويوصلك تقرير بالإيميل.");
}
function setupMonthly() { setupMonthClose(); }
function reportFor_(p) {         // تقرير فترة مقفولة من صفحتها
  const t = ss().getSheetByName(p.name); if (!t || t.getLastRow() < 2) return;
  const W = {};
  t.getRange(2, 1, t.getLastRow() - 1, 12).getValues().forEach(r => {
    const d = ds(r[1]); if (d < p.from || d > p.to) return;
    const o = W[r[4]] = W[r[4]] || { n: r[5], dp: r[2], w: {}, l: {}, s: {}, a: {}, h: 0, e: 0 };
    if (r[6] === "أجازة") o.l[d] = 1; else if (r[6] === "اجازة مرضي") o.s[d] = 1; else if (r[6] === "غياب") o.a[d] = 1; else { o.w[d] = 1; o.h += Number(r[10] || 0); o.e += Number(r[11] || 0); }
  });
  const c = cfg_(), rows = [["القسم", "الكود", "الاسم", "أيام الحضور", "أيام الأجازة", "أيام المرضي", "أيام الغياب", "ساعات العمل", "ساعات السهرة"]], known = {}, n_ = x => Object.keys(x).length;
  Object.keys(c.depts).forEach(d => c.depts[d].workers.forEach(w => { known[w[0]] = 1; const o = W[w[0]] || { w: {}, l: {}, s: {}, a: {}, h: 0, e: 0 }; rows.push([d, w[0], w[1], n_(o.w), n_(o.l), n_(o.s), n_(o.a), o.h, o.e]); }));
  Object.keys(W).forEach(k => { if (!known[k]) { const o = W[k]; rows.push([o.dp || "-", k, (o.n || "") + " (غير مدرج بالقائمة)", n_(o.w), n_(o.l), n_(o.s), n_(o.a), o.h, o.e]); } });
  const csv = "\uFEFF" + rows.map(r => r.map(x => '"' + String(x).replace(/"/g, '""') + '"').join(",")).join("\n");
  const html = "<div dir='rtl'><h3>تقرير " + p.name + " (" + p.from + " إلى " + p.to + ")</h3><table border='1' cellpadding='4' style='border-collapse:collapse'>" + rows.map((r, i) => "<tr>" + r.map(x => (i ? "<td>" : "<th>") + x + (i ? "</td>" : "</th>")).join("") + "</tr>").join("") + "</table></div>";
  MailApp.sendEmail({ to: ALERT_EMAIL.trim() || Session.getEffectiveUser().getEmail(), subject: "تقرير " + p.name, htmlBody: html, attachments: [Utilities.newBlob(csv, "text/csv", "report-" + p.name.replace(" ", "-") + ".csv")] });
}
function monthlyReport() {      // من القايمة: تقرير آخر فترة مقفولة
  const y = ds(new Date()), p = periodOf_(y); reportFor_(periodOf_(dayBefore_(p.from)));
}
function buildAttendance() {
  tab_(); cfgSheet_();
  const sh = ss().getSheetByName("الحضور") || ss().insertSheet("الحضور");
  sh.clear(); sh.setRightToLeft(true);
  const T = "'" + TAB + "'!", N = 60, R0 = 6, C = n => { let s = "", x = n; while (x > 0) { const m = (x - 1) % 26; s = String.fromCharCode(65 + m) + s; x = Math.floor((x - 1) / 26); } return s; };
  sh.getRange("A1:A3").setValues([["بداية الفترة (اكتب يوم 26 من أي شهر)"], ["يوم الإجازة الأسبوعية (1=الأحد ... 6=الجمعة، 7=السبت)"], ["بداية العمل بالنظام (قبلها لا يُحسب غياب)"]]);
  sh.getRange("D1").setFormula("=IF(DAY(TODAY())>=26,DATE(YEAR(TODAY()),MONTH(TODAY()),26),DATE(YEAR(TODAY()),MONTH(TODAY())-1,26))");
  sh.getRange("G1:G2").setValues([["نهاية الفترة"], ["اسم صفحة الأرشيف"]]);
  sh.getRange("H1").setFormula("=EDATE($D$1,1)-1").setNumberFormat("yyyy-mm-dd");
  sh.getRange("H2").setFormula('=INDEX({"Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"},MONTH($H$1))&" "&YEAR($H$1)'); sh.getRange("D2").setValue(6);
  sh.getRange("D3").setFormula("=IF(COUNT($AQ$6:$AQ)=0,TODAY(),MIN($AQ$6:$AQ))");
  sh.getRange("D1").setNumberFormat("yyyy-mm-dd"); sh.getRange("D3").setNumberFormat("yyyy-mm-dd");
  sh.getRange("A5:C5").setValues([["القسم", "الكود", "الاسم"]]);
  sh.getRange(5, 35, 1, 7).setValues([["أيام الحضور", "أيام الأجازة", "أيام الغياب", "ساعات العمل", "ساعات السهرة", "أول يوم مسجّل", "أيام المرضي"]]);
  // أعمدة مساعدة مخفية (AP:AR): بتسحب صفوف الشهر المختار بس، فالحضور مايبطأش لما اليومية تكبر
  sh.getRange("AQ5:BA5").setValues([["تاريخ", "", "", "كود", "", "مكان", "", "", "", "ساعات", "سهرة"]]);
  // بيسحب صفوف الفترة المختارة من الصفحة الحالية + صفحة الأرشيف بتاعتها (لو الفترة اتقفلت)
  sh.getRange("AQ6").setFormula('=IFERROR(FILTER({' + T + '$B$2:$L;IFERROR(INDIRECT("\'"&$H$2&"\'!B2:L"),{"","","","","","","","","","",""})},{' + T + '$B$2:$B;IFERROR(INDIRECT("\'"&$H$2&"\'!B2:B"),"")}>=$D$1,{' + T + '$B$2:$B;IFERROR(INDIRECT("\'"&$H$2&"\'!B2:B"),"")}<=$H$1),{"","","","","","","","","","",""})');
  const RD = '$AQ$6:$AQ', RC = '$AT$6:$AT', RL = '$AV$6:$AV', RK = '$AZ$6:$AZ', RE = '$BA$6:$BA';
  const f4 = [], f5 = [];
  for (let n = 1; n <= 31; n++) { const col = C(n + 3); f5.push('=IF($D$1+' + (n - 1) + '<=$H$1,$D$1+' + (n - 1) + ',"")'); f4.push('=IF(' + col + '5="","",TEXT(' + col + '5,"ddd"))'); }
  sh.getRange(4, 4, 1, 31).setFormulas([f4]); sh.getRange(5, 4, 1, 31).setFormulas([f5]).setNumberFormat("d");
  const F = [];
  for (let i = 0; i < N; i++) {
    const r = R0 + i, k = i + 2, st = '$AN' + r, row = ['=IF(\'' + CFG + '\'!C' + k + '="","",\'' + CFG + '\'!A' + k + ')', '=IF(\'' + CFG + '\'!C' + k + '="","",\'' + CFG + '\'!B' + k + ')', '=IF(\'' + CFG + '\'!C' + k + '="","",\'' + CFG + '\'!C' + k + ')'];
    for (let n = 1; n <= 31; n++) {
      const L = C(n + 3) + '$5';
      const cf = lc => 'COUNTIFS(' + RC + ',$B' + r + ',' + RD + ',' + L + ',' + RL + ',' + lc + ')';
      row.push('=IF(OR($B' + r + '="",' + L + '=""),"",IF(COUNTIFS(' + RC + ',$B' + r + ',' + RD + ',' + L + ',' + RL + ',"<>أجازة",' + RL + ',"<>اجازة مرضي",' + RL + ',"<>غياب")>0,"✔",IF(' + cf('"أجازة"') + '>0,"أ",IF(' + cf('"اجازة مرضي"') + '>0,"م",IF(' + cf('"غياب"') + '>0,"غ",IF(OR(' + L + '>TODAY(),' + L + '<' + st + '),"",IF(WEEKDAY(' + L + ')=$D$2,"ج","غ")))))))');
    }
    const rg = 'D' + r + ':AH' + r, sm = col => '=IF($B' + r + '="","",SUMIFS(' + col + ',' + RC + ',$B' + r + '))';
    row.push('=IF($B' + r + '="","",COUNTIF(' + rg + ',"✔"))', '=IF($B' + r + '="","",COUNTIF(' + rg + ',"أ"))', '=IF($B' + r + '="","",COUNTIF(' + rg + ',"غ"))', sm(RK), sm(RE));
    // أول يوم مسجّل للعامل في الفترة: الغياب بيتحسب من أول يوم اتسجل له فيه شغل أو أجازة. لو ماله سجل بيتحسب من أول سجل في الفترة (D3).
    row.push('=IF($B' + r + '="","",IF(COUNTIF(' + RC + ',$B' + r + ')=0,$D$3,MINIFS(' + RD + ',' + RC + ',$B' + r + ')))');
    row.push('=IF($B' + r + '="","",COUNTIF(' + rg + ',"م"))');
    F.push(row);
  }
  sh.getRange(R0, 1, N, 41).setFormulas(F);
  sh.getRange(R0, 40, N, 1).setNumberFormat("yyyy-mm-dd");
  const rng = sh.getRange(R0, 4, N, 31), mk = (t, c) => SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(t).setBackground(c).setRanges([rng]).build();
  sh.setConditionalFormatRules([mk("✔", "#c6efce"), mk("غ", "#ffc7ce"), mk("أ", "#ffeb9c"), mk("ج", "#d9d9d9"), mk("م", "#bdd7ee")]);
  sh.setColumnWidths(4, 31, 30); sh.setColumnWidth(3, 200); sh.setColumnWidth(40, 95); sh.setFrozenRows(5); sh.setFrozenColumns(3);
  sh.getRange("A5:AO5").setFontWeight("bold"); sh.getRange("D4:AH4").setHorizontalAlignment("center"); sh.getRange(R0, 4, N, 31).setHorizontalAlignment("center");
  sh.hideColumns(42, 12);
  SpreadsheetApp.getUi().alert("تم إنشاء ورقة الحضور. ✔ حضور | أ أجازة | م مرضي | غ غياب | ج إجازة أسبوعية. الفترة من 26 لـ 25؛ غيّر D1 (يوم 26) لأي فترة، والفترات المقفولة بتتقرا من صفحة اسمها (مثلا Nov 2026).");
}
// ===== قايمة CIMU في الشيت =====
function onOpen() {
  SpreadsheetApp.getUi().createMenu("CIMU").addItem("إنشاء/تحديث التقارير", "buildReports").addItem("تشغيل تنبيه يومي 5 مساءً", "setupDailyReminder").addItem("فحص المتأخرين الآن", "checkMissing").addItem("إنشاء/تحديث ورقة الحضور والغياب", "buildAttendance").addItem("تشغيل نسخ احتياطي يومي", "setupBackup").addItem("نسخة احتياطية الآن", "backupNow").addItem("تشغيل قفل الشهر أوتوماتيك يوم 26", "setupMonthClose").addItem("قفل الشهر الآن", "closeMonthNow").addItem("إرسال تقرير آخر فترة مقفولة", "monthlyReport").addToUi();
}
function buildReports() {
  tab_(); let sh = ss().getSheetByName(REP) || ss().insertSheet(REP);
  sh.clear(); sh.setRightToLeft(true);
  sh.getRange("A1:B2").setValues([["من تاريخ", ""], ["إلى تاريخ", ""]]);
  sh.getRange("B1").setFormula("=IF(DAY(TODAY())>=26,DATE(YEAR(TODAY()),MONTH(TODAY()),26),DATE(YEAR(TODAY()),MONTH(TODAY())-1,26))"); sh.getRange("B2").setFormula("=TODAY()");
  sh.getRange("B1:B2").setNumberFormat("yyyy-mm-dd");
  const R = "'" + TAB + "'!A:M", W = "\" where B >= date '\"&TEXT($B$1,\"yyyy-mm-dd\")&\"' and B <= date '\"&TEXT($B$2,\"yyyy-mm-dd\")&\"'";
  const q = (sel, extra, grp, lab) => '=QUERY(' + R + ',"select ' + sel + ' where ' + extra + ' and B >= date \'"&TEXT($B$1,"yyyy-mm-dd")&"\' and B <= date \'"&TEXT($B$2,"yyyy-mm-dd")&"\' group by ' + grp + ' label ' + lab + '",1)';
  const L = "sum(K) 'ساعات العمل', sum(L) 'ساعات السهرة'";
  sh.getRange("A4").setFormula(q("F, sum(K), sum(L)", "F is not null", "F", L));
  sh.getRange("E4").setFormula(q("H, sum(K), sum(L)", "H is not null", "H", L));
  sh.getRange("I4").setFormula(q("I, sum(K), sum(L)", "I is not null", "I", L));
  sh.getRange("M4").setFormula(q("F, count(F)", "G = 'أجازة'", "F", "count(F) 'أيام الأجازة'"));
  sh.getRange("Q4").setFormula(q("F, count(F)", "G = 'اجازة مرضي'", "F", "count(F) 'أيام المرضي'"));
  sh.getRange("U4").setFormula(q("F, count(F)", "G = 'غياب'", "F", "count(F) 'أيام الغياب'"));
  sh.getRange("Q3").setValue("المرضي"); sh.getRange("U3").setValue("الغياب");
  sh.getRange("A3").setValue("ساعات كل عامل"); sh.getRange("E3").setValue("ساعات كل مشروع"); sh.getRange("I3").setValue("ساعات كل بند"); sh.getRange("M3").setValue("الأجازات");
  sh.getRange("A3:U3").setFontWeight("bold"); sh.setActiveSelection("A1");
}
function checkMissing(e) {
  if (e && weekday_() === weeklyOff_()) return; // التشغيل التلقائي مايبعتش في يوم الإجازة الأسبوعية؛ التشغيل اليدوي من قايمة CIMU بيشتغل عادي
  const sh = tab_(), today = ds(new Date()), seen = {};
  rows_(sh, 5).v.forEach(r => { if (ds(r[1]) === today) seen[r[4]] = 1; });
  const miss = {}; let n = 0;
  const c = cfg_(); Object.keys(c.depts).forEach(d => c.depts[d].workers.forEach(w => { if (!seen[w[0]]) { (miss[d] = miss[d] || []).push(w[1]); n++; } }));
  if (!n) return;
  const body = Object.keys(miss).map(d => d + ": " + miss[d].join("، ")).join("\n");
  MailApp.sendEmail(ALERT_EMAIL.trim() || Session.getEffectiveUser().getEmail(), "يومية " + today + " - لم تُسجَّل (" + n + ")", body);
}
function setupDailyReminder() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === "checkMissing").forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("checkMissing").timeBased().everyDays(1).atHour(17).create();
  SpreadsheetApp.getUi().alert("تم. هيوصلك إيميل كل يوم الساعة 5 مساءً بالعمال اللي لم تُسجَّل ليهم يومية.");
}
