/**
 * إضاء | سحب بيانات تيك توك يومياً إلى Google Sheets
 * ضع هذا الكود في: Extensions ← Apps Script داخل شيت قاعدة البيانات.
 * عدّل الإعدادات الأربعة تحت ثم شغّل الدالة setup مرة وحدة.
 */
const CONFIG = {
  CLIENT_KEY: 'ضع_Client_Key_من_TikTok_Developers',
  CLIENT_SECRET: 'ضع_Client_Secret',
  REDIRECT_URI: 'ضع_رابط_Web_App_اللي_ينتهي_بـ_/exec',
  DASHBOARD_KEY: '7227005'   // نفس كلمة مرور الداشبورد؛ تحمي البيانات من أي أحد ثاني
};
const TZ = 'Asia/Riyadh';
const SCOPES = 'user.info.basic,user.info.stats,video.list';
const MAPS = {"daily": {"التاريخ": "date", "إجمالي المتابعين": "followers", "متابعون جدد": "newf", "المشاهدات": "views", "اللايكات": "likes", "التعليقات": "comments", "المشاركات": "shares", "الحفظ": "saves", "زيارات الملف الشخصي": "profile"}, "videos": {"رقم الفيديو": "id", "العنوان أو الفكرة": "title", "رابط الفيديو": "url", "رابط الصورة المصغرة": "thumb", "تاريخ النشر": "date", "وقت النشر": "time", "المدة (ثانية)": "dur", "نوع المحتوى": "type", "الموضوع": "topic", "نوع الهوك": "hook", "نص الهوك": "hooktext", "الوصف": "desc", "الهاشتاقات": "tags", "المشاهدات": "views", "اللايكات": "likes", "التعليقات": "comments", "المشاركات": "shares", "الحفظ": "saves", "متوسط وقت المشاهدة (ث)": "avgw", "نسبة الإكمال": "comp", "الاحتفاظ بعد 3 ثوانٍ": "ret3", "وصلوا لمنتصف الفيديو": "mid", "من For You": "fyp", "من Following": "fol", "من Profile": "prof", "من Search": "srch", "من Other": "oth", "وصل للاكسبلور": "explore", "متابعون جدد من الفيديو": "newf", "استفسارات عملاء": "leads"}, "retention": {"رقم الفيديو": "id", "الثانية": "sec", "نسبة المشاهدين": "pct"}, "trends": {"رقم": "id", "اسم الترند": "name", "رابط الفيديو الأصلي": "url", "الهاشتاقات المرتبطة": "tags", "تاريخ الرصد": "date", "الانتشار في السعودية (0-100)": "spread", "معدل النمو الأسبوعي": "growth", "تصنيف الترند": "cat", "الملاءمة للمشروع (0-100)": "fit", "التقييم": "rating", "القرار": "decision", "طريقة التطبيق على المشروع": "idea", "فكرة الفيديو": "video", "الهوك المقترح": "hook", "السيناريو المختصر": "script", "الربط بخدمات المشروع": "service"}};
const SH = { daily: 'الحساب_اليومي', videos: 'الفيديوهات', retention: 'منحنى_الاحتفاظ', trends: 'الترندات', settings: 'الإعدادات', snap: '_لقطات' };

/* ================= القائمة والإعداد ================= */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('إضاء')
    .addItem('تحديث بيانات تيك توك الآن', 'dailyUpdate')
    .addItem('رابط ربط حساب تيك توك', 'showConnectLink')
    .addSeparator()
    .addItem('مسح بيانات العيّنة', 'clearSample')
    .addToUi();
}

function setup() {
  const p = PropertiesService.getScriptProperties();
  p.setProperties({ CLIENT_KEY: CONFIG.CLIENT_KEY, CLIENT_SECRET: CONFIG.CLIENT_SECRET, REDIRECT_URI: CONFIG.REDIRECT_URI, DASHBOARD_KEY: String(CONFIG.DASHBOARD_KEY) });
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'dailyUpdate').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('dailyUpdate').timeBased().atHour(6).nearMinute(15).everyDays(1).inTimezone(TZ).create();
  snapSheet_();
  Logger.log('تم الإعداد. التحديث يشتغل يومياً الساعة 6 صباحاً بتوقيت الرياض.');
}

function showConnectLink() {
  const url = authUrl_();
  const html = HtmlService.createHtmlOutput('<div dir="rtl" style="font-family:Tahoma;padding:10px">افتح الرابط وسجّل دخول بحساب تيك توك حق إضاء:<br><br><a target="_blank" href="' + url + '">ربط حساب تيك توك</a></div>').setWidth(360).setHeight(140);
  SpreadsheetApp.getUi().showModalDialog(html, 'ربط تيك توك');
}

function clearSample() {
  const ss = SpreadsheetApp.getActive();
  [SH.daily, SH.videos, SH.retention].forEach(n => { const s = ss.getSheetByName(n); if (s && s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, s.getLastColumn()).clearContent(); });
  const snap = ss.getSheetByName(SH.snap); if (snap && snap.getLastRow() > 1) snap.getRange(2, 1, snap.getLastRow() - 1, snap.getLastColumn()).clearContent();
}

/* ================= OAuth تيك توك ================= */
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function authUrl_() {
  const state = Utilities.getUuid();
  CacheService.getScriptCache().put('oauth_state', state, 1800);
  return 'https://www.tiktok.com/v2/auth/authorize/?client_key=' + encodeURIComponent(prop_('CLIENT_KEY')) +
    '&scope=' + encodeURIComponent(SCOPES) + '&response_type=code&redirect_uri=' + encodeURIComponent(prop_('REDIRECT_URI')) + '&state=' + state;
}
function tokenRequest_(payload) {
  const r = UrlFetchApp.fetch('https://open.tiktokapis.com/v2/oauth/token/', {
    method: 'post', contentType: 'application/x-www-form-urlencoded', muteHttpExceptions: true,
    payload: Object.assign({ client_key: prop_('CLIENT_KEY'), client_secret: prop_('CLIENT_SECRET') }, payload)
  });
  const j = JSON.parse(r.getContentText());
  if (!j.access_token) throw new Error('TikTok token error: ' + r.getContentText());
  const p = PropertiesService.getScriptProperties();
  p.setProperty('ACCESS_TOKEN', j.access_token);
  p.setProperty('ACCESS_EXP', String(Date.now() + (j.expires_in - 300) * 1000));
  if (j.refresh_token) p.setProperty('REFRESH_TOKEN', j.refresh_token);
  return j.access_token;
}
function token_() {
  const t = prop_('ACCESS_TOKEN'), exp = +prop_('ACCESS_EXP') || 0;
  if (t && Date.now() < exp) return t;
  const rt = prop_('REFRESH_TOKEN');
  if (!rt) throw new Error('حساب تيك توك غير مربوط. من قائمة إضاء اختر «رابط ربط حساب تيك توك».');
  return tokenRequest_({ grant_type: 'refresh_token', refresh_token: rt });
}
function api_(path, method, body) {
  const opt = { method: method || 'get', muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + token_() } };
  if (body) { opt.contentType = 'application/json'; opt.payload = JSON.stringify(body); }
  const r = UrlFetchApp.fetch('https://open.tiktokapis.com' + path, opt);
  const j = JSON.parse(r.getContentText());
  if (j.error && j.error.code && j.error.code !== 'ok') throw new Error('TikTok API: ' + j.error.code + ' ' + j.error.message);
  return j.data;
}

/* ================= السحب اليومي ================= */
function dailyUpdate() {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const user = api_('/v2/user/info/?fields=open_id,display_name,follower_count,following_count,likes_count,video_count').user;
    const fields = 'id,title,video_description,create_time,duration,cover_image_url,share_url,view_count,like_count,comment_count,share_count';
    let videos = [], cursor = null, guard = 0;
    do {
      const body = { max_count: 20 }; if (cursor) body.cursor = cursor;
      const d = api_('/v2/video/list/?fields=' + fields, 'post', body);
      videos = videos.concat(d.videos || []); cursor = d.cursor; if (!d.has_more) break;
    } while (++guard < 50);

    upsertVideos_(videos);

    // تاريخ اليوم اللي تمثله الأرقام: قبل 12 الظهر نسجلها لأمس
    const now = new Date();
    const day = Utilities.formatDate(new Date(now.getTime() - (+Utilities.formatDate(now, TZ, 'H') < 12 ? 864e5 : 0)), TZ, 'yyyy-MM-dd');
    const tot = { followers: user.follower_count, views: 0, likes: 0, comments: 0, shares: 0, vcount: videos.length };
    videos.forEach(v => { tot.views += v.view_count || 0; tot.likes += v.like_count || 0; tot.comments += v.comment_count || 0; tot.shares += v.share_count || 0; });
    const prev = writeSnap_(day, tot);
    const diff = k => prev ? Math.max(0, tot[k] - prev[k]) : '';
    upsertDaily_(day, [tot.followers, prev ? tot.followers - prev.followers : '', diff('views'), diff('likes'), diff('comments'), diff('shares')]);
    PropertiesService.getScriptProperties().setProperty('LAST_UPDATE', Utilities.formatDate(now, TZ, 'yyyy-MM-dd HH:mm'));
    return { ok: true, day: day, videos: videos.length, followers: tot.followers };
  } finally { lock.releaseLock(); }
}

function snapSheet_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(SH.snap);
  if (!s) { s = ss.insertSheet(SH.snap); s.appendRow(['التاريخ', 'المتابعين', 'مجموع المشاهدات', 'مجموع اللايكات', 'مجموع التعليقات', 'مجموع المشاركات', 'عدد الفيديوهات']); s.hideSheet(); }
  return s;
}
function writeSnap_(day, t) {
  const s = snapSheet_(), vals = s.getDataRange().getValues().slice(1);
  const key = r => r[0] instanceof Date ? Utilities.formatDate(r[0], TZ, 'yyyy-MM-dd') : String(r[0]);
  let prev = null, rowIdx = -1;
  vals.forEach((r, i) => { const k = key(r); if (k === day) rowIdx = i + 2; else if (k < day && (!prev || k > prev.day)) prev = { day: k, followers: +r[1], views: +r[2], likes: +r[3], comments: +r[4], shares: +r[5] }; });
  const row = ["'" + day, t.followers, t.views, t.likes, t.comments, t.shares, t.vcount];
  if (rowIdx > 0) s.getRange(rowIdx, 1, 1, row.length).setValues([row]); else s.appendRow(row);
  return prev;
}
function upsertDaily_(day, vals) {
  const s = SpreadsheetApp.getActive().getSheetByName(SH.daily);
  const dates = s.getLastRow() > 1 ? s.getRange(2, 1, s.getLastRow() - 1, 1).getValues().map(r => r[0] instanceof Date ? Utilities.formatDate(r[0], TZ, 'yyyy-MM-dd') : String(r[0])) : [];
  let row = dates.indexOf(day) + 2;
  if (row < 2) row = s.getLastRow() + 1;
  s.getRange(row, 1).setValue(new Date(day + 'T12:00:00')).setNumberFormat('yyyy-mm-dd');
  s.getRange(row, 2, 1, vals.length).setValues([vals]);
  s.getRange(row, 10).setFormula('=IFERROR((E' + row + '+F' + row + '+G' + row + '+H' + row + ')/D' + row + ',0)').setNumberFormat('0.0%');
  s.getRange(row, 11).setFormula('=IFERROR(C' + row + '/D' + row + ',0)').setNumberFormat('0.00%');
}
function upsertVideos_(videos) {
  const s = SpreadsheetApp.getActive().getSheetByName(SH.videos);
  const high = +(SpreadsheetApp.getActive().getSheetByName(SH.settings).getRange('B2').getValue()) || 10000;
  const last = s.getLastRow();
  const ids = last > 1 ? s.getRange(2, 1, last - 1, 1).getDisplayValues().map(r => r[0].replace(/^'/, '')) : [];
  const data = last > 1 ? s.getRange(2, 1, last - 1, 28).getValues() : [];
  videos.forEach(v => {
    const id = String(v.id), dt = new Date(v.create_time * 1000);
    let i = ids.indexOf(id), r;
    if (i < 0) { r = s.getLastRow() + 1; ids.push(id); data.push(new Array(28).fill('')); i = data.length - 1; }
    else r = i + 2;
    const cur = data[i], desc = v.video_description || '';
    const tags = (desc.match(/#[^\s#]+/g) || []).join(' ');
    const set = (col, val, onlyIfBlank) => { if (onlyIfBlank && cur[col - 1] !== '' && cur[col - 1] != null) return; s.getRange(r, col).setValue(val); };
    set(1, "'" + id);
    set(2, v.title || desc.replace(/#[^\s#]+/g, '').trim().slice(0, 80) || 'فيديو ' + id.slice(-5), true);
    set(3, v.share_url || ('https://www.tiktok.com/@edaa.analytics/video/' + id));
    set(4, v.cover_image_url || '');
    set(5, new Date(Utilities.formatDate(dt, TZ, 'yyyy-MM-dd') + 'T12:00:00')); s.getRange(r, 5).setNumberFormat('yyyy-mm-dd');
    set(6, "'" + Utilities.formatDate(dt, TZ, 'HH:mm'));
    set(7, v.duration || '');
    set(12, desc, true);
    set(13, tags, true);
    s.getRange(r, 14, 1, 4).setValues([[v.view_count || 0, v.like_count || 0, v.comment_count || 0, v.share_count || 0]]);
    // تقدير مبدئي للاكسبلور (عدّله يدوياً لو تبي): عالي المشاهدات = نعم
    if (cur[27] === '' || cur[27] == null) { const age = (Date.now() - dt.getTime()) / 864e5; if ((v.view_count || 0) >= high) s.getRange(r, 28).setValue('نعم'); else if (age > 3) s.getRange(r, 28).setValue('لا'); }
    s.getRange(r, 31).setFormula('=IFERROR((O' + r + '+P' + r + '+Q' + r + '+R' + r + ')/N' + r + ',0)').setNumberFormat('0.0%');
    s.getRange(r, 32).setFormula("=IF(N" + r + ">='الإعدادات'!$B$2,\"عالية\",IF(N" + r + "<='الإعدادات'!$B$3,\"منخفضة\",\"متوسطة\"))");
    s.getRange(r, 33).setFormula('=TEXT(E' + r + ',"yyyy-mm")');
  });
}

/* ================= Web App: بيانات الداشبورد + ربط تيك توك ================= */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.code) {                       // رجوع من تيك توك بعد الموافقة
    const ok = p.state && p.state === CacheService.getScriptCache().get('oauth_state');
    if (!ok) return html_('انتهت صلاحية الرابط. ارجع للشيت واطلب رابط ربط جديد.');
    tokenRequest_({ grant_type: 'authorization_code', code: p.code, redirect_uri: prop_('REDIRECT_URI') });
    try { dailyUpdate(); } catch (err) { return html_('تم الربط ✅ لكن السحب الأول فشل: ' + err.message); }
    return html_('تم ربط حساب تيك توك وسحب البيانات ✅ تقدر تقفل الصفحة.');
  }
  if (String(p.key || '') !== String(prop_('DASHBOARD_KEY'))) return json_({ error: 'unauthorized' });
  if (p.action === 'connect') return html_('<a target="_top" href="' + authUrl_() + '">اضغط هنا لربط حساب تيك توك</a>');
  if (p.action === 'refresh') { try { return json_(dailyUpdate()); } catch (err) { return json_({ error: err.message }); } }
  if (p.action === 'decide') {
    const s = SpreadsheetApp.getActive().getSheetByName(SH.trends), ids = s.getRange(2, 1, Math.max(1, s.getLastRow() - 1), 1).getDisplayValues().map(r => r[0]);
    const i = ids.indexOf(String(p.id)); if (i >= 0) s.getRange(i + 2, 11).setValue(p.d || '');
    return json_({ ok: i >= 0 });
  }
  return json_(readAll_());
}
function html_(m) { return HtmlService.createHtmlOutput('<div dir="rtl" style="font-family:Tahoma;font-size:18px;padding:30px;text-align:center">' + m + '</div>'); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function readAll_() {
  const ss = SpreadsheetApp.getActive();
  const read = (name, map) => {
    const s = ss.getSheetByName(name); if (!s || s.getLastRow() < 2) return [];
    const v = s.getDataRange().getValues(), h = v[0].map(x => String(x).trim());
    return v.slice(1).filter(r => r[0] !== '' && r[0] != null).map(r => {
      const o = {};
      h.forEach((hh, j) => { const k = map[hh]; if (!k) return; let x = r[j];
        if (x instanceof Date) x = (k === 'time') ? Utilities.formatDate(x, TZ, 'HH:mm') : Utilities.formatDate(x, TZ, 'yyyy-MM-dd');
        o[k] = x; });
      return o;
    });
  };
  const st = ss.getSheetByName(SH.settings).getDataRange().getValues();
  const g = l => { const r = st.find(x => String(x[0]).indexOf(l) >= 0); return r ? r[1] : ''; };
  return {
    daily: read(SH.daily, MAPS.daily), videos: read(SH.videos, MAPS.videos), retention: read(SH.retention, MAPS.retention), trends: read(SH.trends, MAPS.trends),
    settings: { high: +g('العالية') || 10000, low: +g('المنخفضة') || 2000, goal: +g('هدف') || 0, account: g('اسم الحساب') },
    sample: false, updated: prop_('LAST_UPDATE') || ''
  };
}
