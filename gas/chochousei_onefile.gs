/**
 * ちょちょうせい（1ファイル版）
 * このファイルの正本は GitHub chochousei/chochousei の gas/chochousei_onefile.gs です。
 * doPost と API_FUNCS_ を消すと参加者ページが動かなくなります。
 * このファイルの中身を Apps Script エディタの「コード.gs」にまるごと貼り付けるだけで動きます。
 * 画面（HTML）もこのファイル末尾の FILES_ に入っています。
 */

/**
 * 日程調整ツール（Google Apps Script Webアプリ）
 *
 * データ保存先 : スクリプト所有者のGoogleスプレッドシート（setup() が自動作成）
 * カレンダー   : スクリプト所有者のGoogleカレンダー（予定の読み取り・作成）
 * URL
 *   参加者用 : <WebアプリURL>?e=<調整ID>       … グループLINEに貼るURL（ログイン不要）
 *   幹事用   : <WebアプリURL>                  … メールアドレスでログインして使う（全員共通のURL）
 *   管理者用 : <WebアプリURL>?admin=<管理キー>   … スクリプト所有者用（ログインの代わり）
 *
 * ログインした人は、自分が作った調整だけを見られます。
 * 所有者以外が決めた予定は、所有者の「ちょちょうせい」カレンダーに作られ、作成者と参加者に招待が届きます。
 */

const TZ = 'Asia/Tokyo';
/** 参加者用ページ（GitHub Pages）。Chromeで複数のGoogleアカウントにログイン中の人でも開ける。空にすると Apps Script のURLを使う */
const PARTICIPANT_URL = 'https://chochousei.github.io/chochousei/';
function participantUrl_(id) { return (PARTICIPANT_URL || ScriptApp.getService().getUrl()) + '?e=' + id; }
const PROPS = PropertiesService.getScriptProperties();
const DEFAULT_SETTINGS = {
  zoomPresets: [],          // [{id, name, url, note}]
  defaultZoomId: '',
  defaultDuration: 60,
  calendarIds: [],          // 空なら既定のカレンダーのみ
  targetCalendarId: '',     // 決定した予定の登録先（空なら既定）
  dayStartHour: 8,
  dayEndHour: 24
};

/* ========== 初期設定（エディタから1回だけ実行） ========== */

function setup() {
  let id = PROPS.getProperty('SHEET_ID');
  if (!id) {
    id = SpreadsheetApp.create('ちょちょうせい データ').getId();
    PROPS.setProperty('SHEET_ID', id);
  }
  const ss = SpreadsheetApp.openById(id);
  sheet_(ss, 'events', ['id', 'title', 'status', 'createdAt', 'updatedAt', 'data']);
  sheet_(ss, 'responses', ['eventId', 'respId', 'name', 'updatedAt', 'data']);
  sheet_(ss, 'sessions', ['token', 'email', 'createdAt']);
  const first = ss.getSheetByName('シート1') || ss.getSheetByName('Sheet1');
  if (first && ss.getSheets().length > 2) ss.deleteSheet(first);

  let key = PROPS.getProperty('ADMIN_KEY');
  if (!key) {
    key = Utilities.getUuid().replace(/-/g, '').slice(0, 20);
    PROPS.setProperty('ADMIN_KEY', key);
  }
  if (!PROPS.getProperty('SETTINGS')) PROPS.setProperty('SETTINGS', JSON.stringify(DEFAULT_SETTINGS));
  CalendarApp.getDefaultCalendar(); // カレンダー権限の承認を促す
  MailApp.getRemainingDailyQuota();  // ログイン用メール送信の権限の承認を促す

  const url = ScriptApp.getService().getUrl();
  Logger.log('データ用スプレッドシート: ' + ss.getUrl());
  Logger.log('管理キー: ' + key);
  Logger.log('所有者のメールアドレス: ' + ownerEmail_() + '（このアドレスでログインできます）');
  Logger.log(url ? ('ログイン用URL（全員共通）: ' + url) : '※まだデプロイされていません');
  Logger.log(url ? ('管理者用URL（ログイン不要・自分専用）: ' + url + '?admin=' + key)
                 : '※デプロイ後のURLの末尾に ?admin=' + key + ' を付けると、ログインせずに開けます');
}

/** 管理キーを作り直す（URLが漏れたとき用） */
function resetAdminKey() {
  PROPS.deleteProperty('ADMIN_KEY');
  setup();
}

/* ========== Webアプリ入口 ========== */

function doGet(e) {
  const p = (e && e.parameter) || {};
  const t = HtmlService.createTemplate(FILES_.index);
  const boot = {
    eventId: p.e || '',
    admin: p.admin || '',
    loginToken: p.login || '',
    baseUrl: ScriptApp.getService().getUrl(),
    participantBase: PARTICIPANT_URL || ScriptApp.getService().getUrl()
  };
  t.boot = JSON.stringify(boot).replace(/</g, '\\u003c');
  let title = 'ちょちょうせい';
  if (boot.eventId) {
    const ev = findEvent_(boot.eventId);
    if (ev) title = ev.title + ' | ちょちょうせい';
  }
  return t.evaluate()
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ========== GitHub Pages の参加者ページ用の受け口（消さないこと） ==========
 * chochousei.github.io の画面は、この doPost を通してデータを読み書きする。
 * これが無いと、参加者用リンクが「通信に失敗しました」になる。
 */
const API_FUNCS_ = { api_getEvent: api_getEvent, api_submitResponse: api_submitResponse, api_deleteResponse: api_deleteResponse, api_adminInit: api_adminInit, api_adminGetEvent: api_adminGetEvent, api_adminSaveEvent: api_adminSaveEvent, api_adminDeleteEvent: api_adminDeleteEvent, api_adminGetBusy: api_adminGetBusy, api_adminFinalize: api_adminFinalize, api_adminUndecide: api_adminUndecide, api_adminSaveSettings: api_adminSaveSettings, api_adminSaveAccess: api_adminSaveAccess, api_requestLogin: api_requestLogin, api_completeLogin: api_completeLogin, api_logout: api_logout };

function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const fn = API_FUNCS_[req.fn];
    if (!fn) throw new Error('この操作には対応していません。管理画面は Apps Script のURLから開いてください。');
    out = { ok: true, result: fn.apply(null, req.args || []) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err).replace(/^Exception: /, '') };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function include(name) {
  return FILES_[name];
}

/* ========== 参加者向けAPI（ログイン不要） ========== */

function api_getEvent(eventId) {
  const ev = findEvent_(eventId);
  if (!ev) throw new Error('この日程調整は見つかりませんでした。URLを確認してください。');
  return {
    event: publicEvent_(ev),
    responses: listResponses_(eventId),
    members: membersForSeries_(ev.seriesId, eventId),
    emailHints: emailHints_(ev.seriesId)
  };
}

function api_submitResponse(eventId, resp) {
  const ev = findEvent_(eventId);
  if (!ev) throw new Error('この日程調整は見つかりませんでした。');
  const name = String(resp.name || '').trim().slice(0, 40);
  if (!name) throw new Error('名前を入力してください。');
  const validIds = {};
  ev.slots.forEach(function (s) { validIds[s.id] = true; });
  const answers = {};
  Object.keys(resp.answers || {}).forEach(function (k) {
    const v = resp.answers[k];
    if (validIds[k] && (v === 'o' || v === 't' || v === 'x')) answers[k] = v;
  });
  let email = String(resp.email || '').trim().toLowerCase().slice(0, 120);
  if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('メールアドレスの形式が正しくありません。');
  if (!email && !resp.clearEmail) email = emailsForSeries_(ev.seriesId)[name] || '';
  const data = { name: name, answers: answers, comment: String(resp.comment || '').slice(0, 300), email: email };

  return withLock_(function () {
    const sh = db_().getSheetByName('responses');
    const rows = sh.getDataRange().getValues();
    let respId = resp.respId || '';
    let rowIndex = -1;
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][0] !== eventId) continue;
      // respId が一致する行を更新。無ければ同名の行を上書き（別端末から修正したとき用）
      if ((respId && rows[i][1] === respId) || (!respId && rows[i][2] === name)) { rowIndex = i; respId = rows[i][1]; break; }
    }
    if (!respId) respId = Utilities.getUuid().slice(0, 12);
    const now = new Date().toISOString();
    const row = [eventId, respId, name, now, JSON.stringify(data)];
    if (rowIndex >= 0) sh.getRange(rowIndex + 1, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
    return { respId: respId, responses: listResponses_(eventId), emailHints: emailHints_(ev.seriesId) };
  });
}

function api_deleteResponse(eventId, respId) {
  return withLock_(function () {
    const sh = db_().getSheetByName('responses');
    const rows = sh.getDataRange().getValues();
    for (let i = rows.length - 1; i >= 1; i--) {
      if (rows[i][0] === eventId && rows[i][1] === respId) sh.deleteRow(i + 1);
    }
    return { responses: listResponses_(eventId) };
  });
}

/* ========== 幹事向けAPI（管理キー必須） ========== */

function api_adminInit(key) {
  const user = auth_(key);
  const events = listEvents_().filter(function (ev) { return canSee_(user, ev); });
  const counts = {};
  const allResp = db_().getSheetByName('responses').getDataRange().getValues().slice(1);
  allResp.forEach(function (r) { counts[r[0]] = (counts[r[0]] || 0) + 1; });
  let calendars = [];
  if (user.isOwner) try {
    calendars = CalendarApp.getAllCalendars().map(function (c) {
      return { id: c.getId(), name: c.getName(), primary: c.getId() === CalendarApp.getDefaultCalendar().getId(), owned: c.isOwnedByMe() };
    });
  } catch (err) { calendars = []; }
  return {
    events: events.map(function (ev) {
      return {
        id: ev.id, title: ev.title, status: ev.status, createdAt: ev.createdAt,
        slots: ev.slots, durationMin: ev.durationMin, decidedSlotId: ev.decidedSlotId || '',
        seriesId: ev.seriesId, responseCount: counts[ev.id] || 0, deadline: ev.deadline || ''
      };
    }),
    settings: settings_(user),
    calendars: calendars,
    frequentTimes: frequentTimes_(events),
    me: { email: user.email, isOwner: user.isOwner },
    ownerEmail: ownerEmail_(),
    access: user.isOwner ? access_() : null,
    busyAvailable: user.isOwner || !!safeCal_(user.email)
  };
}

function api_adminGetEvent(key, eventId) {
  const user = auth_(key);
  const ev = ownEvent_(user, eventId);
  return { event: ev, responses: listResponses_(eventId, true), members: membersForSeries_(ev.seriesId, eventId), seriesEmails: emailsForSeries_(ev.seriesId) };
}

function api_adminSaveEvent(key, input) {
  const user = auth_(key);
  const title = String(input.title || '').trim();
  if (!title) throw new Error('タイトルを入力してください。');
  const slots = (input.slots || []).map(function (s) {
    return { id: s.id || Utilities.getUuid().slice(0, 8), start: Number(s.start), end: Number(s.end) };
  }).filter(function (s) { return s.start && s.end > s.start; })
    .sort(function (a, b) { return a.start - b.start; });
  if (!slots.length) throw new Error('候補日時を1つ以上追加してください。');
  if (slots.length > 200) throw new Error('候補は200件までです。');

  return withLock_(function () {
    const sh = db_().getSheetByName('events');
    const now = new Date().toISOString();
    let ev = input.id ? ownEvent_(user, input.id) : null;
    const isNew = !ev;
    if (isNew) {
      ev = { id: newId_(), createdAt: now, status: 'open', seriesId: input.seriesId || '', decidedSlotId: '', calendarEventId: '', ownerEmail: user.email };
      if (!ev.seriesId) ev.seriesId = ev.id;
    }
    ev.title = title.slice(0, 80);
    ev.memo = String(input.memo || '').slice(0, 1000);
    ev.durationMin = Number(input.durationMin) || 60;
    ev.zoomId = input.zoomId || '';
    ev.zoomUrl = String(input.zoomUrl || '');
    ev.deadline = input.deadline || '';
    ev.slots = slots;
    ev.updatedAt = now;
    writeEvent_(sh, ev, isNew);
    return { event: ev };
  });
}

function api_adminDeleteEvent(key, eventId) {
  const user = auth_(key);
  ownEvent_(user, eventId);
  return withLock_(function () {
    const ss = db_();
    deleteRows_(ss.getSheetByName('events'), function (r) { return r[0] === eventId; });
    deleteRows_(ss.getSheetByName('responses'), function (r) { return r[0] === eventId; });
    return true;
  });
}

/** 期間内の自分の予定（候補入力時に「埋まっている時間」を表示する用） */
function api_adminGetBusy(key, startMs, endMs) {
  const user = auth_(key);
  const span = endMs - startMs;
  if (!(span > 0) || span > 120 * 86400000) throw new Error('期間が不正です');
  let ids;
  if (user.isOwner) {
    const s = settings_(user);
    ids = s.calendarIds && s.calendarIds.length ? s.calendarIds : [CalendarApp.getDefaultCalendar().getId()];
  } else {
    // 本人が自分のカレンダーを所有者に共有している場合だけ読める
    ids = safeCal_(user.email) ? [user.email] : [];
  }
  const out = [];
  ids.forEach(function (id) {
    const cal = CalendarApp.getCalendarById(id);
    if (!cal) return;
    cal.getEvents(new Date(startMs), new Date(endMs)).forEach(function (e) {
      if (e.getMyStatus && e.getMyStatus() === CalendarApp.GuestStatus.NO) return;
      if (e.getTransparency && String(e.getTransparency()) === 'TRANSPARENT') return;
      out.push({
        start: e.getStartTime().getTime(), end: e.getEndTime().getTime(),
        title: e.getTitle() || '(予定あり)', allDay: e.isAllDayEvent(), calendar: cal.getName()
      });
    });
  });
  return out;
}

/** 日程を決定 → Googleカレンダーに予定を作成（Zoom URL入り） */
function api_adminFinalize(key, eventId, slotId, opts) {
  const user = auth_(key);
  opts = opts || {};
  return withLock_(function () {
    const sh = db_().getSheetByName('events');
    const ev = ownEvent_(user, eventId);
    const slot = ev.slots.filter(function (s) { return s.id === slotId; })[0];
    if (!slot) throw new Error('候補が見つかりません');

    if (ev.calendarEventId) removeCalendarEvent_(ev); // 決定し直しの場合は前の予定を消す

    const s = settings_(user);
    const zoom = (s.zoomPresets || []).filter(function (z) { return z.id === opts.zoomId; })[0];
    const zoomUrl = zoom ? zoom.url : String(opts.zoomUrl || '');
    const zoomNote = zoom ? (zoom.note || '') : '';
    let cal;
    if (user.isOwner) {
      const calId = opts.calendarId || s.targetCalendarId || CalendarApp.getDefaultCalendar().getId();
      cal = CalendarApp.getCalendarById(calId) || CalendarApp.getDefaultCalendar();
    } else {
      cal = sharedCalendar_(); // 所有者の「ちょちょうせい」カレンダー。作成者と参加者を招待する
    }

    const lines = [];
    if (zoomUrl) { lines.push('■ Zoom'); lines.push(zoomUrl); if (zoomNote) lines.push(zoomNote); lines.push(''); }
    if (ev.memo) { lines.push('■ メモ'); lines.push(ev.memo); lines.push(''); }
    const responses = listResponses_(eventId);
    const ok = responses.filter(function (r) { return r.answers[slotId] === 'o'; }).map(function (r) { return r.name; });
    const maybe = responses.filter(function (r) { return r.answers[slotId] === 't'; }).map(function (r) { return r.name; });
    if (ok.length) lines.push('参加: ' + ok.join('、'));
    if (maybe.length) lines.push('未定: ' + maybe.join('、'));
    lines.push('');
    lines.push('日程調整ページ: ' + participantUrl_(ev.id));

    const options = { description: lines.join('\n'), location: zoomUrl || '' };
    const guestSet = {};
    String(opts.guests || '').split(/[\s,、;]+/).forEach(function (g) { if (/@/.test(g)) guestSet[g.toLowerCase()] = true; });
    if (opts.inviteResponders !== false) {
      const known = emailsForSeries_(ev.seriesId);
      listResponses_(eventId, true).forEach(function (r) {
        const a = r.answers[slotId];
        const em = r.email || known[r.name];
        if (em && (a === 'o' || a === 't')) guestSet[em] = true;
      });
    }
    if (!user.isOwner) guestSet[user.email] = true;
    const guests = Object.keys(guestSet);
    if (guests.length) { options.guests = guests.join(','); options.sendInvites = !!opts.sendInvites || !user.isOwner; }
    const ce = cal.createEvent(ev.title, new Date(slot.start), new Date(slot.end), options);
    if (opts.reminderMin !== '' && opts.reminderMin != null) {
      ce.removeAllReminders();
      ce.addPopupReminder(Number(opts.reminderMin));
    }

    ev.status = 'decided';
    ev.decidedSlotId = slotId;
    ev.calendarEventId = ce.getId();
    ev.calendarId = cal.getId();
    ev.decidedZoomUrl = zoomUrl;
    ev.decidedZoomNote = zoomNote;
    ev.invitedCount = guests.length;
    ev.updatedAt = new Date().toISOString();
    writeEvent_(sh, ev, false);
    return { event: ev, calendarLink: calendarLink_(ce.getId(), cal.getId()), invited: guests.length };
  });
}

/** 決定を取り消す（カレンダーの予定も削除） */
function api_adminUndecide(key, eventId) {
  const user = auth_(key);
  return withLock_(function () {
    const sh = db_().getSheetByName('events');
    const ev = ownEvent_(user, eventId);
    if (ev.calendarEventId) removeCalendarEvent_(ev);
    ev.status = 'open';
    ev.decidedSlotId = '';
    ev.calendarEventId = '';
    ev.updatedAt = new Date().toISOString();
    writeEvent_(sh, ev, false);
    return { event: ev };
  });
}

function api_adminSaveSettings(key, input) {
  const user = auth_(key);
  const cur = settings_(user);
  const next = Object.assign({}, cur, {
    zoomPresets: (input.zoomPresets || []).map(function (z) {
      return { id: z.id || Utilities.getUuid().slice(0, 8), name: String(z.name || 'Zoom').slice(0, 40), url: String(z.url || '').trim(), note: String(z.note || '').slice(0, 200) };
    }).filter(function (z) { return z.url; }),
    defaultZoomId: input.defaultZoomId || '',
    defaultDuration: Number(input.defaultDuration) || 60,
    calendarIds: user.isOwner ? (input.calendarIds || []) : [],
    targetCalendarId: user.isOwner ? (input.targetCalendarId || '') : '',
    dayStartHour: clamp_(Number(input.dayStartHour), 0, 23, 8),
    dayEndHour: clamp_(Number(input.dayEndHour), 1, 24, 24)
  });
  if (next.dayEndHour <= next.dayStartHour) next.dayEndHour = Math.min(24, next.dayStartHour + 1);
  PROPS.setProperty(settingsKey_(user), JSON.stringify(next));
  return next;
}

/** ログインできる人の設定（所有者のみ） */
function api_adminSaveAccess(key, input) {
  const user = auth_(key);
  if (!user.isOwner) throw new Error('この操作は管理者だけができます。');
  const emails = {};
  (input.emails || []).forEach(function (e) {
    e = String(e || '').trim().toLowerCase();
    if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e)) emails[e] = true;
  });
  const next = { mode: input.mode === 'anyone' ? 'anyone' : 'list', emails: Object.keys(emails).sort() };
  PROPS.setProperty('ACCESS', JSON.stringify(next));
  return next;
}

/* ========== ログイン（メールのリンクで本人確認） ========== */

function api_requestLogin(email) {
  email = String(email || '').trim().toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('メールアドレスの形式が正しくありません。');
  if (!isAllowed_(email)) throw new Error('このメールアドレスはまだ使えるように設定されていません。ツールの管理者に、アドレスの追加を頼んでください。');
  const cache = CacheService.getScriptCache();
  if (cache.get('lr:' + email)) throw new Error('ログイン用のメールを送ったばかりです。1分ほど待ってから、もう一度お試しください。');
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  cache.put('lt:' + token, email, 15 * 60);
  cache.put('lr:' + email, '1', 60);
  const link = ScriptApp.getService().getUrl() + '?login=' + token;
  MailApp.sendEmail({
    to: email,
    subject: 'ちょちょうせい ログイン用リンク',
    name: 'ちょちょうせい',
    body: '下のリンクを開くと、ちょちょうせいにログインできます（15分間有効）。\n\n' + link +
      '\n\n心当たりがない場合は、このメールを無視してください。',
    htmlBody: '<p>下のボタンを押すと、ちょちょうせいにログインできます（15分間有効）。</p>' +
      '<p><a href="' + link + '" style="display:inline-block;padding:12px 20px;background:#2d4bb3;color:#fff;border-radius:8px;text-decoration:none;font-weight:bold">ちょちょうせいにログイン</a></p>' +
      '<p style="color:#666;font-size:12px">心当たりがない場合は、このメールを無視してください。</p>'
  });
  return { sent: true };
}

function api_completeLogin(loginToken) {
  const cache = CacheService.getScriptCache();
  const email = cache.get('lt:' + loginToken);
  if (!email) throw new Error('ログイン用リンクの有効期限が切れています。もう一度メールアドレスを入力してください。');
  cache.remove('lt:' + loginToken);
  if (!isAllowed_(email)) throw new Error('このメールアドレスは使えません。');
  const session = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  withLock_(function () { sheet_(db_(), 'sessions', ['token', 'email', 'createdAt']).appendRow([session, email, new Date().toISOString()]); });
  return { session: session, email: email };
}

function api_logout(session) {
  if (!session) return true;
  CacheService.getScriptCache().remove('ss:' + session);
  return withLock_(function () {
    deleteRows_(db_().getSheetByName('sessions'), function (r) { return r[0] === session; });
    return true;
  });
}

/* ========== 内部処理 ========== */

function db_() {
  const id = PROPS.getProperty('SHEET_ID');
  if (!id) throw new Error('初期設定がまだです。スクリプトエディタで setup を実行してください。');
  return SpreadsheetApp.openById(id);
}

function sheet_(ss, name, header) {
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(header); sh.setFrozenRows(1); }
  return sh;
}

/** 管理キーまたはログイン中のセッションから、使っている人を特定する */
function auth_(key) {
  const owner = ownerEmail_();
  const k = PROPS.getProperty('ADMIN_KEY');
  if (key && k && key === k) return { email: owner, isOwner: true };
  const email = sessionEmail_(key);
  if (!email || !isAllowed_(email)) throw new Error('ログインが切れました。もう一度ログインしてください。');
  return { email: email, isOwner: email === owner };
}

function sessionEmail_(session) {
  if (!session || String(session).length < 40) return '';
  const cache = CacheService.getScriptCache();
  const hit = cache.get('ss:' + session);
  if (hit) return hit;
  const sh = db_().getSheetByName('sessions');
  if (!sh) return '';
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === session) { cache.put('ss:' + session, rows[i][1], 21600); return rows[i][1]; }
  }
  return '';
}

function ownerEmail_() {
  return String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
}

function access_() {
  try { return Object.assign({ mode: 'list', emails: [] }, JSON.parse(PROPS.getProperty('ACCESS') || '{}')); }
  catch (e) { return { mode: 'list', emails: [] }; }
}

function isAllowed_(email) {
  if (email === ownerEmail_()) return true;
  const a = access_();
  return a.mode === 'anyone' || a.emails.indexOf(email) >= 0;
}

/** 見られる調整：自分が作ったものだけ（所有者は、ログイン機能を入れる前に作ったものも含む） */
function canSee_(user, ev) {
  if (!ev) return false;
  if (!ev.ownerEmail) return user.isOwner;
  return ev.ownerEmail === user.email;
}

function ownEvent_(user, eventId) {
  const ev = findEvent_(eventId);
  if (!canSee_(user, ev)) throw new Error('この日程調整は見つかりませんでした。');
  return ev;
}

/** 所有者以外が決めた予定を入れる「ちょちょうせい」カレンダー */
function sharedCalendar_() {
  const id = PROPS.getProperty('SHARED_CAL_ID');
  let cal = id ? CalendarApp.getCalendarById(id) : null;
  if (!cal) {
    cal = CalendarApp.createCalendar('ちょちょうせい', { summary: 'ちょちょうせいで決まった、ほかの人の予定', timeZone: TZ });
    PROPS.setProperty('SHARED_CAL_ID', cal.getId());
  }
  return cal;
}

function safeCal_(id) {
  try { return CalendarApp.getCalendarById(id); } catch (e) { return null; }
}

function settingsKey_(user) {
  return user && !user.isOwner ? 'SETTINGS:' + user.email : 'SETTINGS';
}

function settings_(user) {
  try { return Object.assign({}, DEFAULT_SETTINGS, JSON.parse(PROPS.getProperty(settingsKey_(user)) || '{}')); }
  catch (e) { return Object.assign({}, DEFAULT_SETTINGS); }
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function newId_() {
  const chars = 'abcdefghjkmnpqrstuvwxyz23456789';
  let s = '';
  for (let i = 0; i < 10; i++) s += chars[Math.floor(Math.random() * chars.length)];
  return s;
}

function listEvents_() {
  const rows = db_().getSheetByName('events').getDataRange().getValues().slice(1);
  return rows.map(function (r) { try { return JSON.parse(r[5]); } catch (e) { return null; } })
    .filter(Boolean)
    .sort(function (a, b) { return a.createdAt < b.createdAt ? 1 : -1; });
}

function findEvent_(id) {
  if (!id) return null;
  const rows = db_().getSheetByName('events').getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === id) { try { return JSON.parse(rows[i][5]); } catch (e) { return null; } }
  }
  return null;
}

function writeEvent_(sh, ev, isNew) {
  const row = [ev.id, ev.title, ev.status, ev.createdAt, ev.updatedAt, JSON.stringify(ev)];
  if (isNew) { sh.appendRow(row); return; }
  const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (let i = 1; i < ids.length; i++) {
    if (ids[i][0] === ev.id) { sh.getRange(i + 1, 1, 1, row.length).setValues([row]); return; }
  }
  sh.appendRow(row);
}

function deleteRows_(sh, pred) {
  const rows = sh.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) if (pred(rows[i])) sh.deleteRow(i + 1);
}

function listResponses_(eventId, withEmail) {
  const rows = db_().getSheetByName('responses').getDataRange().getValues().slice(1);
  return rows.filter(function (r) { return r[0] === eventId; }).map(function (r) {
    let d = {};
    try { d = JSON.parse(r[4]); } catch (e) {}
    const o = { respId: r[1], name: d.name || r[2], answers: d.answers || {}, comment: d.comment || '', updatedAt: r[3], hasEmail: !!d.email };
    if (withEmail) o.email = d.email || '';
    return o;
  });
}

/** 同じシリーズ（「これを元に作成」で繋がった調整）の過去の回答者名 */
function membersForSeries_(seriesId, excludeEventId) {
  if (!seriesId) return [];
  const evIds = {};
  listEvents_().forEach(function (ev) { if (ev.seriesId === seriesId) evIds[ev.id] = true; });
  const seen = {};
  const out = [];
  const rows = db_().getSheetByName('responses').getDataRange().getValues().slice(1);
  rows.forEach(function (r) {
    const n = String(r[2] || '').trim();
    if (evIds[r[0]] && n && !seen[n]) { seen[n] = true; out.push(n); }
  });
  return out;
}

/** 同じシリーズで登録されたメールアドレス（名前→アドレス、新しいものを優先） */
function emailsForSeries_(seriesId) {
  const out = {};
  if (!seriesId) return out;
  const evIds = {};
  listEvents_().forEach(function (ev) { if (ev.seriesId === seriesId) evIds[ev.id] = true; });
  const rows = db_().getSheetByName('responses').getDataRange().getValues().slice(1)
    .filter(function (r) { return evIds[r[0]]; })
    .sort(function (a, b) { return String(a[3]) < String(b[3]) ? -1 : 1; });
  rows.forEach(function (r) {
    try { const d = JSON.parse(r[4]); if (d.email) out[String(r[2]).trim()] = d.email; } catch (e) {}
  });
  return out;
}

/** 参加者画面用：メール登録済みの名前と伏せ字アドレス */
function emailHints_(seriesId) {
  const all = emailsForSeries_(seriesId);
  const out = {};
  Object.keys(all).forEach(function (n) { out[n] = maskEmail_(all[n]); });
  return out;
}
function maskEmail_(e) {
  const p = e.split('@');
  return p[0].slice(0, 2) + '***@' + p[1];
}

/** 過去に決定した時刻・候補に使った時刻の頻度（候補入力のおすすめ時刻用） */
function frequentTimes_(events) {
  const score = {};
  events.forEach(function (ev) {
    (ev.slots || []).forEach(function (s) {
      const hm = Utilities.formatDate(new Date(s.start), TZ, 'HH:mm');
      score[hm] = (score[hm] || 0) + (s.id === ev.decidedSlotId ? 3 : 1);
    });
  });
  return Object.keys(score).sort(function (a, b) { return score[b] - score[a]; }).slice(0, 6);
}

function publicEvent_(ev) {
  const owner = ownerEmail_();
  const s = settings_({ email: ev.ownerEmail || owner, isOwner: !ev.ownerEmail || ev.ownerEmail === owner });
  const zoom = (s.zoomPresets || []).filter(function (z) { return z.id === ev.zoomId; })[0];
  return {
    id: ev.id, title: ev.title, memo: ev.memo, durationMin: ev.durationMin, slots: ev.slots,
    status: ev.status, decidedSlotId: ev.decidedSlotId || '', deadline: ev.deadline || '',
    zoomUrl: ev.status === 'decided' ? (ev.decidedZoomUrl || '') : '',
    zoomNote: ev.status === 'decided' ? (ev.decidedZoomNote || '') : '',
    hasZoom: !!(zoom || ev.zoomUrl)
  };
}

function removeCalendarEvent_(ev) {
  try {
    const cal = CalendarApp.getCalendarById(ev.calendarId) || CalendarApp.getDefaultCalendar();
    const ce = cal.getEventById(ev.calendarEventId);
    if (ce) ce.deleteEvent();
  } catch (e) { /* 既に手動で削除済みなど */ }
}

function calendarLink_(eventId, calId) {
  const eid = Utilities.base64Encode(eventId.split('@')[0] + ' ' + calId).replace(/=+$/, '');
  return 'https://www.google.com/calendar/event?eid=' + eid;
}

function clamp_(n, lo, hi, d) { return isNaN(n) ? d : Math.max(lo, Math.min(hi, n)); }


/* ===== 画面（自動生成：編集は元ファイルで） ===== */
const FILES_ = {
  index: "<!DOCTYPE html>\n<html lang=\"ja\">\n<head>\n  <base target=\"_top\">\n  <meta charset=\"utf-8\">\n  <link rel=\"preconnect\" href=\"https://fonts.googleapis.com\">\n  <link rel=\"preconnect\" href=\"https://fonts.gstatic.com\" crossorigin>\n  <link rel=\"stylesheet\" href=\"https://fonts.googleapis.com/css2?family=Noto+Sans+JP:wght@400;500;700&family=Zen+Kaku+Gothic+New:wght@700;900&family=JetBrains+Mono:wght@500&display=swap\">\n  <?!= include('styles') ?>\n</head>\n<body>\n  <div id=\"app\"><div class=\"boot\">読み込み中…</div></div>\n  <div id=\"modal-root\"></div>\n  <div id=\"toast\" role=\"status\" aria-live=\"polite\"></div>\n  <script>window.BOOT = <?!= boot ?>;</script>\n  <?!= include('app') ?>\n</body>\n</html>\n",
  styles: "<style>\n/* 方眼の手帳のような落ち着いた画面。藍の差し色、○△×は意味色で区別 */\n:root {\n  --bg: #f5f6f8;\n  --surface: #ffffff;\n  --surface-2: #eef0f4;\n  --ink: #18202e;\n  --ink-2: #5a6273;\n  --line: #dde1e8;\n  --accent: #2d4bb3;\n  --accent-ink: #ffffff;\n  --accent-soft: #e6ebfa;\n  --ok: #138a5a;\n  --ok-soft: #dcf3e8;\n  --maybe: #b7791f;\n  --maybe-soft: #fbf0d9;\n  --ng: #8b93a3;\n  --ng-soft: #eceef2;\n  --busy: #c7ccd6;\n  --danger: #c2372e;\n  --best: #fff6c9;\n  --font-display: \"Zen Kaku Gothic New\", \"Hiragino Sans\", \"Yu Gothic\", sans-serif;\n  --font-body: \"Noto Sans JP\", \"Hiragino Sans\", \"Yu Gothic\", \"Meiryo\", sans-serif;\n  --font-num: \"JetBrains Mono\", ui-monospace, \"SFMono-Regular\", Menlo, monospace;\n  --r: 10px;\n  color-scheme: light;\n}\n@media (prefers-color-scheme: dark) {\n  :root:not([data-theme=\"light\"]) {\n    --bg: #11151c; --surface: #191f29; --surface-2: #222a36; --ink: #e8ebf1; --ink-2: #9aa3b4;\n    --line: #2d3644; --accent: #7d9bff; --accent-ink: #0d1220; --accent-soft: #232f52;\n    --ok: #4cc58f; --ok-soft: #173a2b; --maybe: #e2a94b; --maybe-soft: #3b2f17; --ng: #7d8697; --ng-soft: #252c37;\n    --busy: #3a4352; --danger: #ef6b62; --best: #3a3418; color-scheme: dark;\n  }\n}\n:root[data-theme=\"dark\"] {\n  --bg: #11151c; --surface: #191f29; --surface-2: #222a36; --ink: #e8ebf1; --ink-2: #9aa3b4;\n  --line: #2d3644; --accent: #7d9bff; --accent-ink: #0d1220; --accent-soft: #232f52;\n  --ok: #4cc58f; --ok-soft: #173a2b; --maybe: #e2a94b; --maybe-soft: #3b2f17; --ng: #7d8697; --ng-soft: #252c37;\n  --busy: #3a4352; --danger: #ef6b62; --best: #3a3418; color-scheme: dark;\n}\n\n* { box-sizing: border-box; }\nhtml, body { margin: 0; }\nbody {\n  background: var(--bg); color: var(--ink);\n  font: 15px/1.6 var(--font-body);\n  -webkit-text-size-adjust: 100%;\n}\n[hidden] { display: none !important; }\nbutton, input, select, textarea { font: inherit; color: inherit; }\na { color: var(--accent); }\n:focus-visible { outline: 2px solid var(--accent); outline-offset: 2px; }\n\n.wrap {\n  max-width: 760px; margin: 0 auto;\n  padding-block: 0 120px;\n  padding-left: max(16px, env(safe-area-inset-left, 0px));\n  padding-right: max(16px, env(safe-area-inset-right, 0px));\n}\n.boot { padding: 40px; text-align: center; color: var(--ink-2); }\n\n/* ヘッダー */\n.topbar {\n  display: flex; align-items: center; gap: 12px; padding-block: 14px;\n  border-bottom: 1px solid var(--line); margin-bottom: 18px;\n}\n.brand { font-family: var(--font-display); font-weight: 900; font-size: 17px; letter-spacing: .02em; display: flex; align-items: center; gap: 8px; }\n.brand-mark { display: inline-grid; grid-template-columns: repeat(3, 7px); gap: 2px; }\n.brand-mark i { width: 7px; height: 7px; border-radius: 2px; background: var(--line); }\n.brand-mark i.on { background: var(--accent); }\n.topbar .spacer { flex: 1; }\n\nh1, h2, h3 { font-family: var(--font-display); font-weight: 700; line-height: 1.35; text-wrap: balance; margin: 0; }\nh1 { font-size: 24px; }\nh2 { font-size: 18px; }\nh3 { font-size: 15px; }\n.muted { color: var(--ink-2); }\n.small { font-size: 13px; }\n.num { font-family: var(--font-num); font-variant-numeric: tabular-nums; }\n.stack { display: flex; flex-direction: column; gap: 14px; }\n.row { display: flex; gap: 8px; flex-wrap: wrap; align-items: center; }\nlabel.row { flex-wrap: nowrap; align-items: flex-start; cursor: pointer; }\nlabel.row > input { flex: none; margin-top: 5px; }\n.section { display: flex; flex-direction: column; gap: 12px; margin-top: 26px; }\n.section-head { display: flex; align-items: baseline; gap: 10px; flex-wrap: wrap; }\n.section-head .spacer { flex: 1; }\n.label { font-size: 12px; font-weight: 700; letter-spacing: .06em; color: var(--ink-2); }\n\n.panel { background: var(--surface); border: 1px solid var(--line); border-radius: var(--r); padding: 16px; }\n.panel.flush { padding: 0; overflow: hidden; }\n\n/* ボタン */\n.btn {\n  display: inline-flex; align-items: center; justify-content: center; gap: 6px;\n  min-height: 40px; padding: 0 14px; border-radius: 8px; border: 1px solid var(--line);\n  background: var(--surface); cursor: pointer; font-weight: 500; text-decoration: none; color: var(--ink);\n  white-space: nowrap;\n}\n.btn:hover { background: var(--surface-2); }\n.btn.primary { background: var(--accent); border-color: var(--accent); color: var(--accent-ink); font-weight: 700; }\n.btn.primary:hover { filter: brightness(1.08); }\n.btn.line { background: #06c755; border-color: #06c755; color: #fff; font-weight: 700; }\n.btn.ghost { border-color: transparent; background: transparent; }\n.btn.ghost:hover { background: var(--surface-2); }\n.btn.danger { color: var(--danger); }\n.btn.sm { min-height: 32px; padding: 0 10px; font-size: 13px; }\n.btn.block { width: 100%; }\n.btn[disabled] { opacity: .5; cursor: not-allowed; }\n\n/* フォーム */\n.field { display: flex; flex-direction: column; gap: 6px; }\n.field > span { font-size: 13px; font-weight: 700; color: var(--ink-2); }\n.input, select.input, textarea.input {\n  width: 100%; min-height: 42px; padding: 8px 12px; border: 1px solid var(--line); border-radius: 8px;\n  background: var(--surface); outline: none;\n}\n.input:focus { border-color: var(--accent); box-shadow: 0 0 0 3px var(--accent-soft); }\ntextarea.input { min-height: 80px; resize: vertical; line-height: 1.6; }\n.grid2 { display: grid; grid-template-columns: 1fr 1fr; gap: 12px; }\n@media (max-width: 520px) { .grid2 { grid-template-columns: 1fr; } }\n\n.chips { display: flex; flex-wrap: wrap; gap: 6px; }\n.chip {\n  min-height: 34px; padding: 0 12px; border-radius: 999px; border: 1px solid var(--line);\n  background: var(--surface); cursor: pointer; font-size: 14px; display: inline-flex; align-items: center; gap: 4px;\n}\n.chip.on { background: var(--accent); border-color: var(--accent); color: var(--accent-ink); font-weight: 700; }\n.chip.dim { opacity: .55; }\n\n.tabs { display: flex; gap: 4px; background: var(--surface-2); padding: 4px; border-radius: 10px; }\n.tab { flex: 1; min-height: 36px; border: 0; border-radius: 7px; background: transparent; cursor: pointer; font-weight: 500; font-size: 14px; color: var(--ink-2); }\n.tab.on { background: var(--surface); color: var(--ink); font-weight: 700; box-shadow: 0 1px 2px rgba(0,0,0,.08); }\n\n.pill { display: inline-flex; align-items: center; height: 22px; padding: 0 8px; border-radius: 999px; font-size: 12px; font-weight: 700; }\n.pill.open { background: var(--accent-soft); color: var(--accent); }\n.pill.decided { background: var(--ok-soft); color: var(--ok); }\n.pill.warn { background: var(--maybe-soft); color: var(--maybe); }\n\n/* 一覧 */\n.list { display: flex; flex-direction: column; }\n.item { display: flex; gap: 12px; align-items: center; padding: 14px 16px; border-top: 1px solid var(--line); }\n.item:first-child { border-top: 0; }\n.item .body { flex: 1; min-width: 0; }\n.item .title { font-weight: 700; overflow-wrap: anywhere; }\n.item .meta { font-size: 13px; color: var(--ink-2); display: flex; gap: 10px; flex-wrap: wrap; }\n.item.clickable { cursor: pointer; }\n.item.clickable:hover { background: var(--surface-2); }\n.empty { padding: 28px 16px; text-align: center; color: var(--ink-2); }\n\n/* ===== 週グリッド（候補入力） ===== */\n.wk-nav { display: flex; align-items: center; gap: 6px; flex-wrap: wrap; }\n.wk-nav .range { font-weight: 700; min-width: 0; flex: 1; text-align: center; }\n.wk-scroll { overflow: auto; max-height: 520px; border: 1px solid var(--line); border-radius: var(--r); background: var(--surface); }\n.wk { display: grid; grid-template-columns: 38px repeat(7, minmax(40px, 1fr)); min-width: 320px; position: relative; }\n.wk-head { position: sticky; top: 0; z-index: 3; background: var(--surface); border-bottom: 1px solid var(--line); text-align: center; padding: 6px 0 4px; font-size: 12px; line-height: 1.3; }\n.wk-head b { display: block; font-size: 15px; font-family: var(--font-num); }\n.wk-head.sat { color: #2f6fd6; } .wk-head.sun { color: var(--danger); }\n.wk-head.today b { color: var(--accent-ink); background: var(--accent); border-radius: 6px; margin: 0 6px; }\n.wk-allday { grid-column: 2 / -1; display: none; }\n.wk-times { position: relative; }\n.wk-time { height: var(--cell); font-size: 10.5px; color: var(--ink-2); text-align: right; padding-right: 4px; transform: translateY(-7px); font-family: var(--font-num); }\n.wk-day { position: relative; border-left: 1px solid var(--line); }\n.wk-cell { height: var(--cell); border-top: 1px solid transparent; cursor: pointer; touch-action: pan-x pan-y; }\n.wk-cell.hour { border-top-color: var(--line); }\n.wk-cell.half { border-top: 1px dashed color-mix(in srgb, var(--line) 60%, transparent); }\n.wk-cell:hover { background: var(--accent-soft); }\n.wk-cell.past { background: repeating-linear-gradient(45deg, transparent 0 4px, var(--surface-2) 4px 6px); cursor: not-allowed; }\n.wk-busy {\n  position: absolute; left: 2px; right: 2px; border-radius: 4px; pointer-events: none;\n  background: var(--busy); opacity: .75; font-size: 10px; line-height: 1.25; padding: 2px 3px; overflow: hidden; color: var(--ink);\n}\n.wk-busy.allday { position: static; display: block; margin: 0 2px 2px; opacity: .9; }\n.wk-slot {\n  position: absolute; left: 3px; right: 3px; border-radius: 5px; background: var(--accent); color: var(--accent-ink);\n  font-size: 11px; line-height: 1.2; padding: 2px 4px; cursor: pointer; z-index: 2; overflow: hidden;\n  box-shadow: 0 1px 3px rgba(0,0,0,.18); font-family: var(--font-num); font-weight: 500;\n}\n.wk-slot.conflict { background: repeating-linear-gradient(135deg, var(--accent) 0 6px, color-mix(in srgb, var(--accent) 70%, var(--danger)) 6px 12px); }\n.wk-slot:hover::after { content: \"×\"; position: absolute; right: 4px; top: 1px; font-size: 13px; }\n.wk-alldays { display: contents; }\n.legend { display: flex; gap: 14px; flex-wrap: wrap; font-size: 12px; color: var(--ink-2); }\n.legend i { display: inline-block; width: 12px; height: 12px; border-radius: 3px; vertical-align: -2px; margin-right: 4px; }\n\n/* ミニ月カレンダー */\n.mcal { display: grid; grid-template-columns: repeat(7, 1fr); gap: 4px; }\n.mcal .dow { text-align: center; font-size: 12px; color: var(--ink-2); padding-bottom: 2px; }\n.mcal .d {\n  aspect-ratio: 1 / 1; max-width: 100%; border: 1px solid var(--line); background: var(--surface); border-radius: 8px;\n  cursor: pointer; font-family: var(--font-num); font-size: 14px; display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 2px;\n}\n.mcal .d small { font-size: 9px; color: var(--ink-2); font-family: var(--font-body); }\n.mcal .d.sat { color: #2f6fd6; } .mcal .d.sun { color: var(--danger); }\n.mcal .d.on { background: var(--accent); color: var(--accent-ink); border-color: var(--accent); }\n.mcal .d.on small { color: var(--accent-ink); }\n.mcal .d[disabled] { opacity: .3; cursor: default; }\n.mcal .d.blank { visibility: hidden; }\n.mcal .d.today { box-shadow: inset 0 0 0 2px var(--accent); }\n\n/* 選択済み候補 */\n.picked-day { display: grid; grid-template-columns: 92px 1fr; gap: 8px; padding: 8px 0; border-top: 1px solid var(--line); align-items: start; }\n.picked-day:first-child { border-top: 0; }\n.picked-day .d { font-weight: 700; font-size: 14px; padding-top: 5px; }\n.slot-chip {\n  display: inline-flex; align-items: center; gap: 6px; min-height: 32px; padding: 0 4px 0 10px; border-radius: 8px;\n  background: var(--accent-soft); color: var(--ink); font-family: var(--font-num); font-size: 13px;\n}\n.slot-chip.conflict { background: var(--maybe-soft); }\n.slot-chip button { border: 0; background: transparent; width: 26px; height: 26px; border-radius: 6px; cursor: pointer; color: var(--ink-2); font-size: 16px; line-height: 1; }\n.slot-chip button:hover { background: rgba(0,0,0,.08); }\n\n/* ===== 回答 ===== */\n.ans-list { display: flex; flex-direction: column; }\n.ans-row { display: grid; grid-template-columns: 1fr auto; gap: 10px; align-items: center; padding: 10px 14px; border-top: 1px solid var(--line); }\n.ans-row:first-child { border-top: 0; }\n.ans-row .when { font-weight: 700; font-size: 15px; }\n.ans-row .when .num { font-weight: 500; }\n.ans-row .tally { font-size: 12px; color: var(--ink-2); }\n.ans-row.best { background: var(--best); }\n.seg { display: inline-flex; border: 1px solid var(--line); border-radius: 10px; overflow: hidden; }\n.seg button {\n  width: 48px; height: 44px; border: 0; background: var(--surface); cursor: pointer; font-size: 20px; line-height: 1; color: var(--ng);\n  border-left: 1px solid var(--line);\n}\n.seg button:first-child { border-left: 0; }\n.seg button.o.on { background: var(--ok); color: #fff; }\n.seg button.t.on { background: var(--maybe); color: #fff; }\n.seg button.x.on { background: var(--ng); color: #fff; }\n\n.mark-o { color: var(--ok); font-weight: 700; }\n.mark-t { color: var(--maybe); font-weight: 700; }\n.mark-x { color: var(--ng); }\n\n.tbl-wrap { overflow-x: auto; border: 1px solid var(--line); border-radius: var(--r); background: var(--surface); }\ntable.tbl { border-collapse: collapse; width: 100%; font-size: 14px; }\n.tbl th, .tbl td { padding: 8px 10px; border-bottom: 1px solid var(--line); text-align: center; white-space: nowrap; }\n.tbl thead th { background: var(--surface-2); font-size: 12px; font-weight: 700; position: sticky; top: 0; }\n.tbl th.slot { text-align: left; position: sticky; left: 0; background: var(--surface); z-index: 1; font-weight: 700; }\n.tbl thead th.slot { background: var(--surface-2); z-index: 2; }\n.tbl tr.best td, .tbl tr.best th.slot { background: var(--best); }\n.tbl tr.decided td, .tbl tr.decided th.slot { background: var(--ok-soft); }\n.tbl .name-h { cursor: pointer; text-decoration: underline dotted; text-underline-offset: 3px; }\n.tbl .score { font-family: var(--font-num); font-variant-numeric: tabular-nums; }\n.tbl td.act { padding: 4px 8px; }\n\n.banner { border-radius: var(--r); padding: 16px; display: flex; flex-direction: column; gap: 8px; }\n.banner.ok { background: var(--ok-soft); border: 1px solid color-mix(in srgb, var(--ok) 35%, transparent); }\n.banner .big { font-family: var(--font-display); font-size: 20px; font-weight: 900; }\n\n.copybox { display: flex; gap: 6px; }\n.copybox input { flex: 1; min-width: 0; font-family: var(--font-num); font-size: 13px; }\n\n/* 下部固定バー */\n.dock {\n  position: fixed; left: 0; right: 0; bottom: 0; z-index: 20;\n  background: color-mix(in srgb, var(--surface) 92%, transparent); backdrop-filter: blur(8px);\n  border-top: 1px solid var(--line);\n  padding-top: 10px; padding-bottom: calc(10px + env(safe-area-inset-bottom, 0px));\n  padding-left: max(16px, env(safe-area-inset-left, 0px)); padding-right: max(16px, env(safe-area-inset-right, 0px));\n}\n.dock .inner { max-width: 760px; margin: 0 auto; display: flex; gap: 8px; align-items: center; }\n.dock .inner .info { flex: 1; min-width: 0; font-size: 13px; color: var(--ink-2); }\n\n/* モーダル */\n.modal-bg { position: fixed; inset: 0; background: rgba(10,14,22,.45); z-index: 50; display: flex; align-items: flex-end; justify-content: center; }\n@media (min-width: 640px) { .modal-bg { align-items: center; } }\n.modal {\n  background: var(--surface); width: 100%; max-width: 520px; max-height: 92vh; overflow: auto;\n  border-radius: 16px 16px 0 0; padding: 20px max(18px, env(safe-area-inset-left, 0px)) calc(20px + env(safe-area-inset-bottom, 0px));\n  display: flex; flex-direction: column; gap: 14px;\n}\n@media (min-width: 640px) { .modal { border-radius: 16px; } }\n.modal .actions { display: flex; gap: 8px; justify-content: flex-end; flex-wrap: wrap; }\n\n#toast {\n  position: fixed; left: 50%; bottom: calc(90px + env(safe-area-inset-bottom, 0px)); transform: translateX(-50%) translateY(20px);\n  background: var(--ink); color: var(--bg); padding: 10px 16px; border-radius: 10px; font-size: 14px; z-index: 60;\n  opacity: 0; pointer-events: none; transition: opacity .2s, transform .2s; max-width: calc(100% - 32px);\n}\n#toast.show { opacity: 1; transform: translateX(-50%) translateY(0); }\n#toast.err { background: var(--danger); color: #fff; }\n\n.busy-overlay { position: fixed; inset: 0; z-index: 70; background: rgba(10,14,22,.15); display: flex; align-items: center; justify-content: center; }\n.spinner { width: 34px; height: 34px; border: 3px solid var(--surface); border-top-color: var(--accent); border-radius: 50%; animation: spin .8s linear infinite; }\n@keyframes spin { to { transform: rotate(360deg); } }\n@media (prefers-reduced-motion: reduce) { .spinner { animation-duration: 3s; } #toast { transition: none; } }\n\npre.share { white-space: pre-wrap; background: var(--surface-2); border-radius: 8px; padding: 12px; margin: 0; font: 14px/1.6 var(--font-body); overflow-wrap: anywhere; }\n.hint { font-size: 13px; color: var(--ink-2); background: var(--surface-2); border-radius: 8px; padding: 10px 12px; }\n</style>\n",
  app: "<script>\n(function () {\n'use strict';\n\n/* ================= 共通ユーティリティ ================= */\nvar B = window.BOOT || {};\nvar CRED = B.admin || store('session') || '';\nvar JST = 9 * 3600000, DAY = 86400000;\nvar WD = ['日', '月', '火', '水', '木', '金', '土'];\nvar app = document.getElementById('app');\nvar modalRoot = document.getElementById('modal-root');\n\nfunction h(tag, attrs) {\n  var el = document.createElement(tag);\n  if (attrs) Object.keys(attrs).forEach(function (k) {\n    var v = attrs[k];\n    if (v == null || v === false) return;\n    if (k === 'class') el.className = v;\n    else if (k === 'text') el.textContent = v;\n    else if (k === 'html') el.innerHTML = v;\n    else if (k === 'style') el.style.cssText = v;\n    else if (k.slice(0, 2) === 'on') el.addEventListener(k.slice(2), v);\n    else if (v === true) el.setAttribute(k, '');\n    else el.setAttribute(k, v);\n  });\n  for (var i = 2; i < arguments.length; i++) append(el, arguments[i]);\n  return el;\n}\nfunction append(el, c) {\n  if (c == null || c === false) return;\n  if (Array.isArray(c)) { c.forEach(function (x) { append(el, x); }); return; }\n  el.appendChild(typeof c === 'string' || typeof c === 'number' ? document.createTextNode(String(c)) : c);\n}\nfunction clear(el) { while (el.firstChild) el.removeChild(el.firstChild); }\n\nfunction call(fn) {\n  var args = Array.prototype.slice.call(arguments, 1);\n  return new Promise(function (resolve, reject) {\n    var r = google.script.run.withSuccessHandler(resolve).withFailureHandler(function (e) {\n      reject(e && e.message ? new Error(e.message.replace(/^Exception: /, '')) : e);\n    });\n    r[fn].apply(r, args);\n  });\n}\n\nvar busyCount = 0, busyEl = null;\nfunction withBusy(p) {\n  busyCount++;\n  if (!busyEl) { busyEl = h('div', { class: 'busy-overlay' }, h('div', { class: 'spinner' })); document.body.appendChild(busyEl); }\n  return p.then(function (v) { done(); return v; }, function (e) { done(); throw e; });\n  function done() { if (--busyCount <= 0 && busyEl) { busyEl.remove(); busyEl = null; busyCount = 0; } }\n}\n\nvar toastTimer;\nfunction toast(msg, isErr) {\n  var t = document.getElementById('toast');\n  t.textContent = msg; t.className = 'show' + (isErr ? ' err' : '');\n  clearTimeout(toastTimer); toastTimer = setTimeout(function () { t.className = ''; }, isErr ? 4500 : 2200);\n}\nfunction fail(e) {\n  var msg = (e && e.message) || String(e);\n  if (/ログインが切れました/.test(msg) && !B.admin) { store('session', ''); CRED = ''; renderLogin(msg); return; }\n  toast(msg, true);\n}\n\nfunction store(k, v) { try { if (v === undefined) return JSON.parse(localStorage.getItem(k)); localStorage.setItem(k, JSON.stringify(v)); } catch (e) { return null; } }\n\n/* --- 日時（常に日本時間で扱う） --- */\nfunction parts(ms) { var d = new Date(ms + JST); return { y: d.getUTCFullYear(), m: d.getUTCMonth(), d: d.getUTCDate(), w: d.getUTCDay(), hh: d.getUTCHours(), mm: d.getUTCMinutes() }; }\nfunction mk(y, m, d, hh, mm) { return Date.UTC(y, m, d, hh || 0, mm || 0) - JST; }\nfunction dayStart(ms) { var p = parts(ms); return mk(p.y, p.m, p.d); }\nfunction weekSunday(ms) { return dayStart(ms) - parts(ms).w * DAY; }\nfunction pad(n) { return (n < 10 ? '0' : '') + n; }\nfunction hm(ms) { var p = parts(ms); return pad(p.hh) + ':' + pad(p.mm); }\nfunction hmEnd(s) { return dayStart(s.end) !== dayStart(s.start) && s.end === dayStart(s.end) ? '24:00' : hm(s.end); }\nfunction md(ms) { var p = parts(ms); return (p.m + 1) + '/' + p.d + '(' + WD[p.w] + ')'; }\nfunction fmtSlot(s) {\n  var endP = parts(s.end), sameDay = dayStart(s.start) === dayStart(s.end - 1);\n  return md(s.start) + ' ' + hm(s.start) + '–' + (sameDay ? (endP.hh === 0 && endP.mm === 0 ? '24:00' : hm(s.end)) : md(s.end) + ' ' + hm(s.end));\n}\nfunction fmtDeadline(dstr) { if (!dstr) return ''; var a = dstr.split('-'); var ms = mk(+a[0], +a[1] - 1, +a[2]); return md(ms); }\nfunction uid() { return Math.random().toString(36).slice(2, 10); }\nfunction now() { return Date.now(); }\n\nfunction eventUrl(id) { return (B.participantBase || B.baseUrl || location.href.split('?')[0]) + '?e=' + id; }\nfunction lineShareUrl(text) { return 'https://line.me/R/share?text=' + encodeURIComponent(text); }\nfunction gcalTemplateUrl(title, s, details, location) {\n  function z(ms) { return new Date(ms).toISOString().replace(/[-:]/g, '').replace(/\\.\\d{3}/, ''); }\n  return 'https://calendar.google.com/calendar/render?action=TEMPLATE&text=' + encodeURIComponent(title) +\n    '&dates=' + z(s.start) + '/' + z(s.end) + '&details=' + encodeURIComponent(details || '') + '&location=' + encodeURIComponent(location || '');\n}\nfunction copyText(text, input) {\n  var ok = function () { toast('コピーしました'); };\n  try {\n    navigator.clipboard.writeText(text).then(ok, fallback);\n  } catch (e) { fallback(); }\n  function fallback() {\n    var el = input || h('textarea', { style: 'position:fixed;left:-999px' }, text);\n    if (!input) document.body.appendChild(el);\n    el.select(); try { document.execCommand('copy'); ok(); } catch (e) { toast('長押しでコピーしてください'); }\n    if (!input) el.remove();\n  }\n}\n\n/* --- 集計 --- */\nfunction tally(slots, responses) {\n  var res = {};\n  slots.forEach(function (s) { res[s.id] = { o: 0, t: 0, x: 0, score: 0 }; });\n  responses.forEach(function (r) {\n    slots.forEach(function (s) {\n      var a = r.answers[s.id]; if (!a) return;\n      res[s.id][a]++; res[s.id].score += a === 'o' ? 2 : a === 't' ? 1 : 0;\n    });\n  });\n  var max = 0;\n  slots.forEach(function (s) { max = Math.max(max, res[s.id].score); });\n  slots.forEach(function (s) { res[s.id].best = max > 0 && res[s.id].score === max; });\n  return res;\n}\n\n/* ================= 画面共通パーツ ================= */\nfunction topbar(right) {\n  return h('div', { class: 'topbar' },\n    h('div', { class: 'brand' },\n      h('span', { class: 'brand-mark', 'aria-hidden': 'true' }, [0,1,2,3,4,5,6,7,8].map(function (i) { return h('i', { class: [1,3,4,8].indexOf(i) >= 0 ? 'on' : '' }); })),\n      'ちょちょうせい'),\n    h('div', { class: 'spacer' }), right || null);\n}\n\nfunction openModal(build) {\n  var bg = h('div', { class: 'modal-bg', onclick: function (e) { if (e.target === bg) close(); } });\n  var box = h('div', { class: 'modal', role: 'dialog', 'aria-modal': 'true' });\n  bg.appendChild(box);\n  function close() { bg.remove(); document.removeEventListener('keydown', esc); }\n  function esc(e) { if (e.key === 'Escape') close(); }\n  document.addEventListener('keydown', esc);\n  build(box, close);\n  modalRoot.appendChild(bg);\n  var f = box.querySelector('input,select,textarea,button'); if (f) f.focus();\n  return close;\n}\n\nfunction shareBlock(text, opts) {\n  opts = opts || {};\n  var pre = h('pre', { class: 'share' }, text);\n  return h('div', { class: 'stack' },\n    pre,\n    h('div', { class: 'row' },\n      h('a', { class: 'btn line', href: lineShareUrl(text), target: '_blank', rel: 'noopener' }, 'LINEで送る'),\n      h('button', { class: 'btn', onclick: function () { copyText(text); } }, '文面をコピー'),\n      opts.extra || null),\n    h('div', { class: 'small muted' }, '「LINEで送る」でトーク一覧が開くので、送り先のグループを選んでください。PCでうまく開かないときは文面をコピーして貼り付けてください。'));\n}\n\nfunction shareTextInvite(ev) {\n  var lines = ['【日程調整】' + ev.title, '都合のよい日時に ○△× を入れてください🙏'];\n  if (ev.deadline) lines.push('回答締切：' + fmtDeadline(ev.deadline));\n  lines.push('', eventUrl(ev.id));\n  return lines.join('\\n');\n}\nfunction shareTextDecided(ev, slot, zoomUrl, zoomNote) {\n  var lines = ['【日程決定】' + ev.title, '📅 ' + fmtSlot(slot)];\n  if (zoomUrl) { lines.push('💻 Zoom：' + zoomUrl); if (zoomNote) lines.push(zoomNote); }\n  lines.push('', 'カレンダーへの追加はこちら', eventUrl(ev.id));\n  return lines.join('\\n');\n}\n\n/* 回答表（行＝候補、列＝人） */\nfunction resultTable(ev, responses, opts) {\n  opts = opts || {};\n  var t = tally(ev.slots, responses);\n  var head = h('tr', null, h('th', { class: 'slot' }, '候補日時'), h('th', null, '○'), h('th', null, '△'), h('th', null, '×'),\n    opts.onDecide ? h('th', null, '') : null,\n    responses.map(function (r) {\n      return h('th', { class: opts.onName ? 'name-h' : '', title: r.comment || '', onclick: opts.onName ? function () { opts.onName(r); } : null }, r.name,\n        opts.onDecide && (r.email || (opts.seriesEmails || {})[r.name]) ? h('span', { title: 'カレンダー招待できます', style: 'margin-left:3px;color:var(--ok)' }, '✉') : null);\n    }));\n  var body = ev.slots.map(function (s) {\n    var c = t[s.id];\n    var cls = ev.decidedSlotId === s.id ? 'decided' : (c.best && ev.status !== 'decided' ? 'best' : '');\n    return h('tr', { class: cls },\n      h('th', { class: 'slot' }, fmtSlot(s)),\n      h('td', { class: 'score mark-o' }, c.o), h('td', { class: 'score mark-t' }, c.t), h('td', { class: 'score mark-x' }, c.x),\n      opts.onDecide ? h('td', { class: 'act' },\n        ev.decidedSlotId === s.id ? h('span', { class: 'pill decided' }, '決定') :\n        h('button', { class: 'btn sm' + (c.best ? ' primary' : ''), onclick: function () { opts.onDecide(s); } }, 'これに決定')) : null,\n      responses.map(function (r) {\n        var a = r.answers[s.id];\n        return h('td', { class: a ? 'mark-' + a : 'muted' }, a === 'o' ? '○' : a === 't' ? '△' : a === 'x' ? '×' : '–');\n      }));\n  });\n  var comments = responses.filter(function (r) { return r.comment; });\n  return h('div', { class: 'stack' },\n    h('div', { class: 'tbl-wrap' }, h('table', { class: 'tbl' }, h('thead', null, head), h('tbody', null, body))),\n    comments.length ? h('div', { class: 'panel stack', style: 'gap:6px' },\n      h('div', { class: 'label' }, 'コメント'),\n      comments.map(function (r) { return h('div', { class: 'small' }, h('b', null, r.name + '：'), r.comment); })) : null);\n}\n\n/* ================= 参加者画面 ================= */\nvar P = { ev: null, responses: [], members: [], me: null, emailHints: {} };\n\nfunction loadParticipant() {\n  return call('api_getEvent', B.eventId).then(function (d) {\n    P.ev = d.event; P.responses = d.responses; P.members = d.members; P.emailHints = d.emailHints || {};\n    var mine = store('resp:' + P.ev.id);\n    var existing = mine && P.responses.filter(function (r) { return r.respId === mine; })[0];\n    P.me = existing ? cloneResp(existing) : { respId: '', name: store('myname') || '', answers: {}, comment: '', email: store('myemail') || '' };\n    renderParticipant();\n  });\n}\nfunction cloneResp(r) { return { respId: r.respId, name: r.name, answers: Object.assign({}, r.answers), comment: r.comment || '', email: '' }; }\n\nfunction renderParticipant() {\n  var ev = P.ev, me = P.me;\n  var keepY = window.scrollY;\n  clear(app);\n  var t = tally(ev.slots, P.responses);\n  var decidedSlot = ev.slots.filter(function (s) { return s.id === ev.decidedSlotId; })[0];\n  var wrap = h('div', { class: 'wrap' }, topbar());\n\n  wrap.appendChild(h('div', { class: 'stack' },\n    h('h1', null, ev.title),\n    h('div', { class: 'row small muted' },\n      h('span', null, '所要 ' + ev.durationMin + '分'),\n      ev.deadline ? h('span', null, '回答締切 ' + fmtDeadline(ev.deadline)) : null,\n      h('span', null, P.responses.length + '人が回答'),\n      ev.hasZoom ? h('span', null, 'オンライン（Zoom）') : null),\n    ev.memo ? h('div', { class: 'panel small', style: 'white-space:pre-wrap' }, ev.memo) : null));\n\n  if (decidedSlot) {\n    var details = (ev.zoomUrl ? 'Zoom: ' + ev.zoomUrl + '\\n' + (ev.zoomNote || '') + '\\n' : '') + eventUrl(ev.id);\n    wrap.appendChild(h('div', { class: 'section' }, h('div', { class: 'banner ok' },\n      h('div', { class: 'label' }, '日程が決まりました'),\n      h('div', { class: 'big' }, fmtSlot(decidedSlot)),\n      h('div', { class: 'small muted' }, 'Gmailアドレスを登録した人のGoogleカレンダーには、自動で予定が入っています。'),\n      ev.zoomUrl ? h('div', { class: 'small' }, 'Zoom：', h('a', { href: ev.zoomUrl, target: '_blank', rel: 'noopener' }, ev.zoomUrl), ev.zoomNote ? h('div', null, ev.zoomNote) : null) : null,\n      h('div', { class: 'row' },\n        h('a', { class: 'btn primary', href: gcalTemplateUrl(ev.title, decidedSlot, details, ev.zoomUrl), target: '_blank', rel: 'noopener' }, 'Googleカレンダーに追加'),\n        ev.zoomUrl ? h('button', { class: 'btn', onclick: function () { copyText(ev.zoomUrl); } }, 'ZoomのURLをコピー') : null))));\n  }\n\n  // 回答フォーム\n  var nameInput = h('input', { id: 'name', class: 'input', placeholder: '例：山田', value: me.name, maxlength: '40', autocomplete: 'nickname',\n    oninput: function () { me.name = nameInput.value; }, onchange: function () { renderParticipant(); } });\n  var answered = {};\n  P.responses.forEach(function (r) { answered[r.name] = r; });\n  var memberChips = P.members.length ? h('div', { class: 'chips' }, P.members.map(function (n) {\n    return h('button', { class: 'chip' + (answered[n] ? ' dim' : ''), type: 'button', title: answered[n] ? '回答済み（タップで修正）' : '',\n      onclick: function () {\n        if (answered[n]) { P.me = cloneResp(answered[n]); renderParticipant(); scrollToForm(); return; }\n        me.name = n; renderParticipant();\n      } }, n + (answered[n] ? ' ✓' : ''));\n  })) : null;\n\n  var rows = ev.slots.map(function (s) {\n    var c = t[s.id];\n    var seg = h('div', { class: 'seg', role: 'group', 'aria-label': fmtSlot(s) });\n    [['o', '○', '参加できる'], ['t', '△', '未定'], ['x', '×', '参加できない']].forEach(function (b) {\n      seg.appendChild(h('button', { type: 'button', class: b[0] + (me.answers[s.id] === b[0] ? ' on' : ''), 'aria-label': b[2], 'aria-pressed': me.answers[s.id] === b[0] ? 'true' : 'false',\n        onclick: function () { me.answers[s.id] = b[0]; renderParticipant(); } }, b[1]));\n    });\n    return h('div', { class: 'ans-row' + (c.best && !decidedSlot ? ' best' : '') },\n      h('div', null,\n        h('div', { class: 'when' }, md(s.start) + ' ', h('span', { class: 'num' }, hm(s.start) + '–' + hmEnd(s))),\n        h('div', { class: 'tally' }, h('span', { class: 'mark-o' }, '○' + c.o), '　', h('span', { class: 'mark-t' }, '△' + c.t), '　', h('span', { class: 'mark-x' }, '×' + c.x), c.best && !decidedSlot ? '　いま一番多い' : '')),\n      seg);\n  });\n  var filled = ev.slots.filter(function (s) { return me.answers[s.id]; }).length;\n\n  var form = h('div', { class: 'section', id: 'form' },\n    h('div', { class: 'section-head' }, h('h2', null, me.respId ? me.name + ' さんの回答を修正' : '回答する'),\n      h('div', { class: 'spacer' }),\n      me.respId ? h('button', { class: 'btn sm ghost', onclick: function () { P.me = { respId: '', name: '', answers: {}, comment: '' }; renderParticipant(); } }, '別の人として回答') : null),\n    h('label', { class: 'field' }, h('span', null, 'お名前'), nameInput),\n    memberChips,\n    emailField(me),\n    h('div', { class: 'row' }, h('span', { class: 'small muted' }, 'まとめて：'),\n      h('button', { class: 'btn sm', onclick: function () { ev.slots.forEach(function (s) { me.answers[s.id] = 'o'; }); renderParticipant(); } }, 'すべて○'),\n      h('button', { class: 'btn sm', onclick: function () { ev.slots.forEach(function (s) { if (!me.answers[s.id]) me.answers[s.id] = 'x'; }); renderParticipant(); } }, '残りを×'),\n      h('button', { class: 'btn sm ghost', onclick: function () { me.answers = {}; renderParticipant(); } }, 'クリア')),\n    h('div', { class: 'panel flush' }, h('div', { class: 'ans-list' }, rows)),\n    h('label', { class: 'field' }, h('span', null, 'コメント（任意）'),\n      h('textarea', { id: 'comment', class: 'input', rows: '2', maxlength: '300', placeholder: '例：20時以降なら参加できます', oninput: function (e) { me.comment = e.target.value; } }, me.comment)),\n    me.respId ? h('div', null, h('button', { class: 'btn sm danger ghost', onclick: function () {\n      confirmBox('回答を削除しますか？', '削除', function () {\n        withBusy(call('api_deleteResponse', ev.id, me.respId)).then(function (d) {\n          P.responses = d.responses; store('resp:' + ev.id, ''); P.me = { respId: '', name: '', answers: {}, comment: '' }; renderParticipant(); toast('削除しました');\n        }, fail);\n      });\n    } }, 'この回答を削除')) : null);\n  wrap.appendChild(form);\n\n  wrap.appendChild(h('div', { class: 'section' },\n    h('div', { class: 'section-head' }, h('h2', null, 'みんなの回答'), h('span', { class: 'small muted' }, '名前をタップするとその人の回答を修正できます')),\n    P.responses.length ? resultTable(ev, P.responses, { onName: function (r) { P.me = cloneResp(r); renderParticipant(); scrollToForm(); } })\n      : h('div', { class: 'panel empty' }, 'まだ回答はありません。最初の回答をどうぞ。')));\n\n  app.appendChild(wrap);\n  app.appendChild(h('div', { class: 'dock' }, h('div', { class: 'inner' },\n    h('div', { class: 'info' }, filled + ' / ' + ev.slots.length + ' 件 入力済み'),\n    h('button', { class: 'btn primary', onclick: submitResponse }, me.respId ? '回答を更新' : '回答を送信'))));\n  window.scrollTo(0, keepY);\n}\nfunction emailField(me) {\n  var hint = P.emailHints[(me.name || '').trim()];\n  var input = h('input', { id: 'email', class: 'input', type: 'email', inputmode: 'email', autocomplete: 'email', value: me.email || '',\n    placeholder: hint ? '登録済み：' + hint + '（変えるときだけ入力）' : '例：yamada@gmail.com',\n    oninput: function (e) { me.email = e.target.value.trim(); } });\n  return h('div', { class: 'field' },\n    h('span', null, 'Gmailアドレス（任意）'),\n    input,\n    h('div', { class: 'small muted' }, hint\n      ? '✓ ' + me.name + ' さんはカレンダー招待の登録済みです。日程が決まると自動でGoogleカレンダーに入ります。'\n      : '入力しておくと、日程が決まったときにあなたのGoogleカレンダーへ自動で予定が入ります（Zoomのリンク付き）。アドレスは幹事にだけ表示され、次回からは入力不要です。'));\n}\nfunction scrollToForm() { var f = document.getElementById('form'); if (f) f.scrollIntoView({ behavior: 'smooth', block: 'start' }); }\n\nfunction submitResponse() {\n  var me = P.me, ev = P.ev;\n  me.name = (me.name || '').trim();\n  if (!me.name) { toast('お名前を入力してください', true); document.getElementById('name').focus(); return; }\n  var missing = ev.slots.filter(function (s) { return !me.answers[s.id]; }).length;\n  var go = function () {\n    withBusy(call('api_submitResponse', ev.id, me)).then(function (d) {\n      store('resp:' + ev.id, d.respId); store('myname', me.name); if (me.email) store('myemail', me.email);\n      P.responses = d.responses; P.emailHints = d.emailHints || P.emailHints;\n      P.me = cloneResp(d.responses.filter(function (r) { return r.respId === d.respId; })[0] || me);\n      renderParticipant(); toast('回答を保存しました');\n    }, fail);\n  };\n  if (missing) confirmBox('未入力の候補が ' + missing + ' 件あります。このまま送信しますか？（未入力は「–」になります）', '送信する', go);\n  else go();\n}\n\nfunction confirmBox(msg, okLabel, onOk, danger) {\n  openModal(function (box, close) {\n    append(box, [h('div', null, msg), h('div', { class: 'actions' },\n      h('button', { class: 'btn', onclick: close }, 'キャンセル'),\n      h('button', { class: 'btn ' + (danger ? 'danger' : 'primary'), onclick: function () { close(); onOk(); } }, okLabel))]);\n  });\n}\n\n/* ================= 幹事画面 ================= */\nvar A = { init: null, busy: {}, busyLoaded: {} };\n\nfunction loadAdmin() {\n  return call('api_adminInit', CRED).then(function (d) { A.init = d; });\n}\nfunction adminBar() {\n  var me = A.init && A.init.me;\n  return topbar(h('div', { class: 'row', style: 'gap:4px' },\n    h('button', { class: 'btn sm ghost', onclick: function () { go('home'); } }, '一覧'),\n    h('button', { class: 'btn sm ghost', onclick: function () { go('settings'); } }, '設定'),\n    me && !B.admin ? h('button', { class: 'btn sm ghost', title: me.email, onclick: logout }, 'ログアウト') : null));\n}\nfunction logout() {\n  confirmBox((A.init.me.email) + ' からログアウトしますか？', 'ログアウト', function () {\n    var s = CRED;\n    store('session', ''); CRED = '';\n    call('api_logout', s).catch(function () {});\n    renderLogin();\n  });\n}\n\n/* ---- ログイン ---- */\nfunction renderLogin(notice) {\n  clear(app);\n  var email = h('input', { id: 'loginEmail', class: 'input', type: 'email', inputmode: 'email', autocomplete: 'email', placeholder: '例：yamada@gmail.com', value: store('loginEmail') || '' });\n  var box = h('div', { class: 'panel stack' });\n  function send() {\n    var v = email.value.trim();\n    if (!v) { toast('メールアドレスを入力してください', true); email.focus(); return; }\n    store('loginEmail', v);\n    withBusy(call('api_requestLogin', v)).then(function (r) {\n      if (r && r.demoLoginToken) return completeLogin(r.demoLoginToken);\n      clear(box);\n      append(box, [\n        h('h2', null, 'メールを送りました'),\n        h('div', null, h('b', null, v), ' に、ログイン用のリンクを送りました。メールを開いて「ちょちょうせいにログイン」を押してください。'),\n        h('div', { class: 'small muted' }, 'リンクの有効期限は15分です。届かないときは、迷惑メールのフォルダも確認してください。'),\n        h('div', { class: 'row' }, h('button', { class: 'btn', onclick: function () { renderLogin(); } }, 'メールアドレスを入れ直す'))]);\n    }, fail);\n  }\n  email.addEventListener('keydown', function (e) { if (e.key === 'Enter') send(); });\n  append(box, [\n    h('h1', null, 'ログイン'),\n    h('div', { class: 'small muted' }, '日程調整を作るには、メールアドレスでログインします。届いたメールのリンクを押すとログインできます。パスワードはいりません。'),\n    notice ? h('div', { class: 'hint' }, notice) : null,\n    h('label', { class: 'field' }, h('span', null, 'メールアドレス'), email),\n    h('button', { class: 'btn primary block', onclick: send }, 'ログイン用のメールを送る'),\n    h('div', { class: 'small muted' }, '日程調整に回答するだけなら、ログインはいりません。グループLINEで届いたURLを開いてください。')]);\n  app.appendChild(h('div', { class: 'wrap' }, topbar(), h('div', { style: 'max-width:460px;margin:24px auto 0' }, box)));\n}\nfunction completeLogin(token) {\n  return withBusy(call('api_completeLogin', token)).then(function (r) {\n    store('session', r.session); CRED = r.session;\n    toast(r.email + ' でログインしました');\n    return withBusy(loadAdmin()).then(renderHome);\n  }).catch(function (e) { renderLogin((e && e.message) || String(e)); });\n}\nfunction go(view, arg) {\n  window.scrollTo(0, 0);\n  if (view === 'home') return withBusy(loadAdmin()).then(renderHome, fail);\n  if (view === 'settings') return renderSettings();\n  if (view === 'event') return withBusy(call('api_adminGetEvent', CRED, arg)).then(renderAdminEvent, fail);\n  if (view === 'edit') return renderEditor(arg);\n}\n\n/* ---- 一覧 ---- */\nfunction renderHome() {\n  clear(app);\n  var d = A.init;\n  var wrap = h('div', { class: 'wrap' }, adminBar());\n  wrap.appendChild(h('div', { class: 'section-head' }, h('h1', null, '日程調整'), h('div', { class: 'spacer' }),\n    h('button', { class: 'btn primary', onclick: function () { go('edit', newDraft()); } }, '＋ 新しく作る')));\n\n  if (!d.settings.zoomPresets.length) {\n    wrap.appendChild(h('div', { class: 'section' }, h('div', { class: 'hint' }, 'まず「設定」でいつも使うZoomのURLを登録しておくと、作成と決定がワンタップになります。 ',\n      h('button', { class: 'btn sm', onclick: function () { go('settings'); } }, 'Zoomを登録'))));\n  }\n\n  var open = d.events.filter(function (e) { return e.status !== 'decided'; });\n  var done = d.events.filter(function (e) { return e.status === 'decided'; });\n  [['受付中', open], ['決定済み・過去の調整', done]].forEach(function (g) {\n    wrap.appendChild(h('div', { class: 'section' }, h('h2', null, g[0] + '（' + g[1].length + '）'),\n      g[1].length ? h('div', { class: 'panel flush list' }, g[1].map(eventItem)) : h('div', { class: 'panel empty' }, g[0] === '受付中' ? '受付中の調整はありません' : 'まだありません')));\n  });\n  app.appendChild(wrap);\n}\nfunction eventItem(e) {\n  var decided = e.slots.filter(function (s) { return s.id === e.decidedSlotId; })[0];\n  var first = e.slots[0], last = e.slots[e.slots.length - 1];\n  return h('div', { class: 'item' },\n    h('div', { class: 'body clickable', style: 'cursor:pointer', onclick: function () { go('event', e.id); } },\n      h('div', { class: 'row', style: 'gap:8px' }, h('span', { class: 'pill ' + (decided ? 'decided' : 'open') }, decided ? '決定' : '受付中'), h('span', { class: 'title' }, e.title)),\n      h('div', { class: 'meta' },\n        decided ? h('span', null, fmtSlot(decided)) : h('span', null, '候補 ' + e.slots.length + '件（' + md(first.start) + (e.slots.length > 1 ? '〜' + md(last.start) : '') + '）'),\n        h('span', null, '回答 ' + e.responseCount + '人'))),\n    h('button', { class: 'btn sm', title: 'この調整を元に次回分を作る', onclick: function () { reuseDialog(e); } }, '次回分を作る'));\n}\n\n/* ---- 過去の調整から作る ---- */\nfunction bumpTitle(t) {\n  var m = t.match(/第(\\d+)回/);\n  if (m) return t.replace(/第\\d+回/, '第' + (+m[1] + 1) + '回');\n  m = t.match(/^(.*?)(\\d+)(\\D*)$/);\n  if (m && +m[2] < 1000) return m[1] + (+m[2] + 1) + m[3];\n  return t;\n}\nfunction nthWeekdayShift(ms) { // 翌月の同じ「第N◯曜日」\n  var p = parts(ms), nth = Math.floor((p.d - 1) / 7);\n  var y = p.m === 11 ? p.y + 1 : p.y, m = (p.m + 1) % 12;\n  var first = parts(mk(y, m, 1)).w;\n  var d = 1 + ((p.w - first + 7) % 7) + nth * 7;\n  if (d > new Date(Date.UTC(y, m + 1, 0)).getUTCDate()) d -= 7;\n  return mk(y, m, d, p.hh, p.mm);\n}\nfunction reuseDialog(e) {\n  withBusy(call('api_adminGetEvent', CRED, e.id)).then(function (full) {\n    var ev = full.event;\n    openModal(function (box, close) {\n      var opts = [\n        ['w1', '1週間後'], ['w2', '2週間後'], ['w4', '4週間後'], ['month', '翌月の同じ週・曜日'], ['none', '候補はコピーしない']\n      ];\n      var span = ev.slots[ev.slots.length - 1].start - ev.slots[0].start;\n      var pick = span > 7 * DAY ? 'month' : 'w1';\n      if (ev.status === 'decided') pick = ev.slots.length ? pick : 'none';\n      var onlyDecided = false;\n      var preview = h('div', { class: 'small muted' });\n      function shifted() {\n        var base = onlyDecided && ev.decidedSlotId ? ev.slots.filter(function (s) { return s.id === ev.decidedSlotId; }) : ev.slots;\n        if (pick === 'none') return [];\n        return base.map(function (s) {\n          var st = pick === 'month' ? nthWeekdayShift(s.start) : s.start + ({ w1: 7, w2: 14, w4: 28 })[pick] * DAY;\n          return { id: uid(), start: st, end: st + (s.end - s.start) };\n        }).filter(function (s) { return s.start > now(); }).sort(function (a, b) { return a.start - b.start; });\n      }\n      function upd() {\n        var list = shifted();\n        preview.textContent = list.length ? '新しい候補：' + list.slice(0, 6).map(function (s) { return md(s.start) + ' ' + hm(s.start); }).join('、') + (list.length > 6 ? ' ほか' + (list.length - 6) + '件' : '') : '候補なしで作成します（あとから追加できます）';\n        chipBox.querySelectorAll('.chip').forEach(function (c) { c.classList.toggle('on', c.dataset.k === pick); });\n      }\n      var chipBox = h('div', { class: 'chips' }, opts.map(function (o) { return h('button', { class: 'chip', 'data-k': o[0], onclick: function () { pick = o[0]; upd(); } }, o[1]); }));\n      append(box, [\n        h('h2', null, '「' + ev.title + '」を元に作成'),\n        h('div', { class: 'small muted' }, 'タイトル・所要時間・Zoom・メモと、回答してくれたメンバーの名前を引き継ぎます。'),\n        h('div', { class: 'label' }, '候補日時をずらしてコピー'), chipBox,\n        ev.decidedSlotId ? h('label', { class: 'row small' }, h('input', { type: 'checkbox', onchange: function (x) { onlyDecided = x.target.checked; upd(); } }), '前回決まった日時だけをコピー') : null,\n        preview,\n        h('div', { class: 'actions' }, h('button', { class: 'btn', onclick: close }, 'キャンセル'),\n          h('button', { class: 'btn primary', onclick: function () {\n            close();\n            go('edit', { id: '', seriesId: ev.seriesId || ev.id, title: bumpTitle(ev.title), memo: ev.memo || '', durationMin: ev.durationMin, zoomId: ev.zoomId || '', zoomUrl: ev.zoomUrl || '', deadline: '', slots: shifted(), from: ev.title });\n          } }, '編集画面へ'))\n      ]);\n      upd();\n    });\n  }, fail);\n}\n\nfunction newDraft() {\n  var s = A.init.settings;\n  return { id: '', seriesId: '', title: '', memo: '', durationMin: s.defaultDuration || 60, zoomId: s.defaultZoomId || '', zoomUrl: '', deadline: '', slots: [] };\n}\n\n/* ---- 作成・編集 ---- */\nvar E = null; // 編集中の状態\nfunction renderEditor(draft) {\n  E = { d: draft, tab: store('editorTab') || 'week', weekStart: weekSunday(draft.slots.length ? Math.max(draft.slots[0].start, now()) : now()), month: null, pickDates: {}, pickTimes: {} };\n  var mp = parts(E.weekStart); E.month = { y: mp.y, m: mp.m };\n  (A.init.frequentTimes || []).slice(0, 2).forEach(function (t) { E.pickTimes[t] = true; });\n  drawEditor();\n  ensureBusy(E.weekStart, E.weekStart + 7 * DAY);\n  if (draft.slots.length) ensureBusy(draft.slots[0].start, draft.slots[draft.slots.length - 1].end);\n}\n\nfunction drawEditor() {\n  var d = E.d, s = A.init.settings;\n  var y = window.scrollY;\n  var ae = document.activeElement, focusId = ae && ae.id, sel = null;\n  try { sel = focusId && ae.selectionStart != null ? [ae.selectionStart, ae.selectionEnd] : null; } catch (e) {}\n  clear(app);\n  var wrap = h('div', { class: 'wrap' }, adminBar());\n  wrap.appendChild(h('div', { class: 'stack' },\n    h('h1', null, d.id ? '日程調整を編集' : '新しい日程調整'),\n    d.from ? h('div', { class: 'small muted' }, '「' + d.from + '」を元に作成中') : null));\n\n  // 基本情報\n  var zoomSel = h('select', { id: 'zoom', class: 'input', onchange: function (e) { d.zoomId = e.target.value === '__custom' ? '' : e.target.value; d.zoomCustom = e.target.value === '__custom'; drawEditor(); } },\n    h('option', { value: '' }, 'なし（対面など）'),\n    s.zoomPresets.map(function (z) { return h('option', { value: z.id, selected: d.zoomId === z.id }, z.name); }),\n    h('option', { value: '__custom', selected: !d.zoomId && (d.zoomCustom || !!d.zoomUrl) }, 'その他のURLを入力'));\n  var durChips = h('div', { class: 'chips' }, [30, 60, 90, 120, 180].map(function (m) {\n    return h('button', { class: 'chip' + (d.durationMin === m ? ' on' : ''), onclick: function () { setDuration(m); } }, m < 60 ? m + '分' : (m / 60) + '時間');\n  }), h('input', { id: 'dur', class: 'input', type: 'number', min: '10', max: '1440', step: '10', value: d.durationMin, style: 'width:90px;min-height:34px', 'aria-label': '所要時間（分）',\n    onchange: function (e) { var v = +e.target.value; if (v >= 10) setDuration(v); } }), h('span', { class: 'small muted' }, '分'));\n\n  wrap.appendChild(h('div', { class: 'section panel stack' },\n    h('label', { class: 'field' }, h('span', null, 'タイトル'), h('input', { id: 'title', class: 'input', value: d.title, placeholder: '例：第5回 定例ミーティング', maxlength: '80', oninput: function (e) { d.title = e.target.value; } })),\n    h('div', { class: 'field' }, h('span', null, '所要時間'), durChips),\n    h('div', { class: 'grid2' },\n      h('label', { class: 'field' }, h('span', null, 'Zoom'), zoomSel),\n      h('label', { class: 'field' }, h('span', null, '回答締切（任意）'), h('input', { id: 'deadline', class: 'input', type: 'date', value: d.deadline, onchange: function (e) { d.deadline = e.target.value; } }))),\n    (!d.zoomId && (d.zoomCustom || d.zoomUrl)) ? h('label', { class: 'field' }, h('span', null, 'ZoomのURL'), h('input', { id: 'zoomurl', class: 'input', value: d.zoomUrl, placeholder: 'https://zoom.us/j/...', oninput: function (e) { d.zoomUrl = e.target.value; } })) : null,\n    h('label', { class: 'field' }, h('span', null, 'メモ（参加者に表示）'), h('textarea', { id: 'memo', class: 'input', rows: '2', placeholder: '議題や持ち物など', oninput: function (e) { d.memo = e.target.value; } }, d.memo))));\n\n  // 候補入力\n  var tabs = [['week', 'カレンダー'], ['bulk', '日付×時刻'], ['text', '文章から']];\n  var panel = h('div', { class: 'stack' });\n  wrap.appendChild(h('div', { class: 'section' },\n    h('div', { class: 'section-head' }, h('h2', null, '候補日時'), h('span', { class: 'small muted' }, A.init.busyAvailable ? 'グレーはあなたのGoogleカレンダーの予定です' : '自分の予定をグレーで表示するには「設定」をご覧ください')),\n    h('div', { class: 'tabs', role: 'tablist' }, tabs.map(function (t) {\n      return h('button', { class: 'tab' + (E.tab === t[0] ? ' on' : ''), role: 'tab', 'aria-selected': E.tab === t[0] ? 'true' : 'false', onclick: function () { E.tab = t[0]; store('editorTab', t[0]); drawEditor(); } }, t[1]);\n    })),\n    panel));\n  if (E.tab === 'week') drawWeek(panel);\n  else if (E.tab === 'bulk') drawBulk(panel);\n  else drawText(panel);\n\n  wrap.appendChild(h('div', { class: 'section' },\n    h('div', { class: 'section-head' }, h('h2', null, '追加した候補（' + d.slots.length + '件）'), h('div', { class: 'spacer' }),\n      d.slots.length ? h('button', { class: 'btn sm ghost danger', onclick: function () { confirmBox('候補をすべて消しますか？', 'すべて消す', function () { d.slots = []; drawEditor(); }, true); } }, 'すべて消す') : null),\n    pickedList()));\n\n  app.appendChild(wrap);\n  app.appendChild(h('div', { class: 'dock' }, h('div', { class: 'inner' },\n    h('div', { class: 'info' }, '候補 ' + d.slots.length + '件'),\n    h('button', { class: 'btn', onclick: function () { d.id ? go('event', d.id) : go('home'); } }, 'やめる'),\n    h('button', { class: 'btn primary', onclick: saveEvent }, d.id ? '保存' : '作成してLINEで共有'))));\n  window.scrollTo(0, y);\n  if (focusId) { var f = document.getElementById(focusId); if (f) { f.focus({ preventScroll: true }); try { if (sel) f.setSelectionRange(sel[0], sel[1]); } catch (e) {} } }\n}\n\nfunction setDuration(m) {\n  E.d.durationMin = m;\n  E.d.slots.forEach(function (s) { s.end = s.start + m * 60000; });\n  drawEditor();\n}\nfunction hasSlot(start) { return E.d.slots.some(function (s) { return s.start === start; }); }\nfunction addSlot(start, end) {\n  if (start < now() || hasSlot(start)) return false;\n  E.d.slots.push({ id: uid(), start: start, end: end || start + E.d.durationMin * 60000 });\n  E.d.slots.sort(function (a, b) { return a.start - b.start; });\n  return true;\n}\nfunction removeSlot(start) { E.d.slots = E.d.slots.filter(function (s) { return s.start !== start; }); }\n\n/* Googleカレンダーの予定（埋まっている時間） */\nfunction ensureBusy(from, to) {\n  var days = [];\n  for (var t = dayStart(from); t < to; t += DAY) if (!A.busyLoaded[t]) days.push(t);\n  if (!days.length) return;\n  var s = days[0], e = days[days.length - 1] + DAY;\n  if (e - s > 120 * DAY) e = s + 120 * DAY;\n  days.forEach(function (dd) { A.busyLoaded[dd] = 'loading'; });\n  call('api_adminGetBusy', CRED, s, e).then(function (list) {\n    days.forEach(function (dd) { A.busyLoaded[dd] = true; A.busy[dd] = []; });\n    list.forEach(function (b) {\n      for (var t = dayStart(b.start); t < b.end; t += DAY) { if (A.busy[t]) A.busy[t].push(b); }\n    });\n    if (E && document.querySelector('.wk, .picked')) drawEditor();\n  }, function (err) { days.forEach(function (dd) { delete A.busyLoaded[dd]; }); fail(err); });\n}\nfunction conflicts(s) {\n  var list = A.busy[dayStart(s.start)] || [];\n  return list.filter(function (b) { return !b.allDay && b.start < s.end && b.end > s.start; });\n}\n\n/* ---- タブ1：週グリッド ---- */\nvar paint = null;\nfunction drawWeek(panel) {\n  var st = A.init.settings, cellH = 22, step = 30;\n  var startH = st.dayStartHour, endH = st.dayEndHour;\n  var ws = E.weekStart, today = dayStart(now());\n  var p0 = parts(ws), p6 = parts(ws + 6 * DAY);\n\n  var nav = h('div', { class: 'wk-nav' },\n    h('button', { class: 'btn sm', 'aria-label': '前の週', onclick: function () { moveWeek(-7); } }, '‹ 前'),\n    h('button', { class: 'btn sm', onclick: function () { E.weekStart = weekSunday(today); ensureBusy(E.weekStart, E.weekStart + 7 * DAY); drawEditor(); } }, '今日'),\n    h('div', { class: 'range num' }, (p0.m + 1) + '/' + p0.d + ' – ' + (p6.m + 1) + '/' + p6.d),\n    h('button', { class: 'btn sm', 'aria-label': '次の週', onclick: function () { moveWeek(7); } }, '次 ›'));\n\n  var grid = h('div', { class: 'wk', style: '--cell:' + cellH + 'px' });\n  grid.appendChild(h('div', { class: 'wk-head' }, ''));\n  for (var i = 0; i < 7; i++) {\n    var dms = ws + i * DAY, dp = parts(dms);\n    grid.appendChild(h('div', { class: 'wk-head' + (dp.w === 6 ? ' sat' : dp.w === 0 ? ' sun' : '') + (dms === today ? ' today' : '') },\n      WD[dp.w], h('b', null, dp.d)));\n  }\n  // 終日予定の行\n  var anyAllDay = false;\n  var allRow = [h('div', { class: 'wk-time', style: 'height:auto;transform:none;font-size:10px;padding-top:2px' }, '終日')];\n  for (i = 0; i < 7; i++) {\n    var ad = (A.busy[ws + i * DAY] || []).filter(function (b) { return b.allDay; });\n    if (ad.length) anyAllDay = true;\n    allRow.push(h('div', { class: 'wk-day', style: 'padding-top:2px' }, ad.map(function (b) { return h('div', { class: 'wk-busy allday', title: b.title }, b.title); })));\n  }\n  if (anyAllDay) allRow.forEach(function (n) { grid.appendChild(n); });\n\n  var times = h('div', { class: 'wk-times' });\n  for (var m = startH * 60; m < endH * 60; m += step) times.appendChild(h('div', { class: 'wk-time' }, m % 60 === 0 ? (m / 60) + ':00' : ''));\n  grid.appendChild(times);\n\n  for (i = 0; i < 7; i++) {\n    (function (dms) {\n      var col = h('div', { class: 'wk-day' });\n      for (var m = startH * 60; m < endH * 60; m += step) {\n        (function (t) {\n          var past = t < now();\n          var cell = h('div', { class: 'wk-cell ' + ((t - dms) % 3600000 === 0 ? 'hour' : 'half') + (past ? ' past' : ''), 'data-t': t });\n          if (!past) {\n            cell.addEventListener('pointerdown', function (e) {\n              if (e.pointerType !== 'mouse') return;\n              e.preventDefault();\n              paint = { add: true };\n              if (addSlot(t)) redrawSoon();\n            });\n            cell.addEventListener('pointerenter', function () { if (paint && addSlot(t)) redrawSoon(); });\n            cell.addEventListener('click', function (e) { if (lastPointer === 'mouse') return; if (addSlot(t)) drawEditor(); });\n          }\n          col.appendChild(cell);\n        })(dms + m * 60000);\n      }\n      var top0 = dms + startH * 3600000, bottom = dms + endH * 3600000;\n      function y(t) { return Math.max(0, (t - top0) / (step * 60000) * cellH); }\n      (A.busy[dms] || []).forEach(function (b) {\n        if (b.allDay || b.end <= top0 || b.start >= bottom) return;\n        var s = Math.max(b.start, top0), e = Math.min(b.end, bottom);\n        col.appendChild(h('div', { class: 'wk-busy', style: 'top:' + y(s) + 'px;height:' + Math.max(10, y(e) - y(s) - 1) + 'px', title: b.title }, b.title));\n      });\n      E.d.slots.forEach(function (s) {\n        if (dayStart(s.start) !== dms) return;\n        var e = Math.min(s.end, bottom);\n        var c = conflicts(s).length;\n        col.appendChild(h('div', { class: 'wk-slot' + (c ? ' conflict' : ''), style: 'top:' + y(s.start) + 'px;height:' + Math.max(14, y(e) - y(s.start) - 1) + 'px',\n          title: (c ? '予定と重なっています。' : '') + 'クリックで削除',\n          onpointerdown: function (ev) { ev.stopPropagation(); },\n          onclick: function () { removeSlot(s.start); drawEditor(); } }, hm(s.start)));\n      });\n      grid.appendChild(col);\n    })(ws + i * DAY);\n  }\n\n  var scroller = h('div', { class: 'wk-scroll' }, grid);\n  append(panel, [nav, scroller,\n    h('div', { class: 'legend' },\n      h('span', null, h('i', { style: 'background:var(--accent)' }), '候補（タップで削除）'),\n      h('span', null, h('i', { style: 'background:var(--busy)' }), 'カレンダーの予定'),\n      h('span', null, 'マスをタップで ' + E.d.durationMin + '分の候補を追加。PCはドラッグで連続追加'))]);\n  // 初回は 9時付近までスクロール\n  requestAnimationFrame(function () {\n    var key = 'wkScroll';\n    var target = E[key] != null ? E[key] : Math.max(0, (Math.max(startH, 9) - startH) * 2 * cellH - 4);\n    scroller.scrollTop = target;\n    scroller.addEventListener('scroll', function () { E[key] = scroller.scrollTop; });\n  });\n}\nvar lastPointer = 'mouse';\ndocument.addEventListener('pointerdown', function (e) { lastPointer = e.pointerType; }, true);\ndocument.addEventListener('pointerup', function () { if (paint) { paint = null; drawEditor(); } });\nvar redrawTimer;\nfunction redrawSoon() {\n  // ドラッグ中は再描画せず、マスに印だけ付ける（pointerupで描画）\n  clearTimeout(redrawTimer);\n  document.querySelectorAll('.wk-cell').forEach(function (c) { if (hasSlot(+c.dataset.t)) c.style.background = 'var(--accent-soft)'; });\n}\nfunction moveWeek(n) {\n  E.weekStart += n * DAY;\n  ensureBusy(E.weekStart, E.weekStart + 7 * DAY);\n  drawEditor();\n}\n\n/* ---- タブ2：日付×時刻 ---- */\nfunction drawBulk(panel) {\n  var mo = E.month, today = dayStart(now());\n  var first = mk(mo.y, mo.m, 1), fw = parts(first).w;\n  var daysIn = new Date(Date.UTC(mo.y, mo.m + 1, 0)).getUTCDate();\n  var cal = h('div', { class: 'mcal' }, WD.map(function (w, i) { return h('div', { class: 'dow', style: i === 0 ? 'color:var(--danger)' : i === 6 ? 'color:#2f6fd6' : '' }, w); }));\n  for (var i = 0; i < fw; i++) cal.appendChild(h('div', { class: 'd blank' }));\n  for (var d = 1; d <= daysIn; d++) {\n    (function (dms) {\n      var w = parts(dms).w, n = E.d.slots.filter(function (s) { return dayStart(s.start) === dms; }).length;\n      cal.appendChild(h('button', { class: 'd' + (w === 6 ? ' sat' : w === 0 ? ' sun' : '') + (E.pickDates[dms] ? ' on' : '') + (dms === today ? ' today' : ''), disabled: dms < today,\n        'aria-pressed': E.pickDates[dms] ? 'true' : 'false',\n        onclick: function () { if (E.pickDates[dms]) delete E.pickDates[dms]; else E.pickDates[dms] = true; drawEditor(); } },\n        parts(dms).d, n ? h('small', null, n + '件') : null));\n    })(mk(mo.y, mo.m, d));\n  }\n  function quick(label, pred) {\n    return h('button', { class: 'btn sm', onclick: function () {\n      for (var d = 1; d <= daysIn; d++) { var t = mk(mo.y, mo.m, d); if (t >= today && pred(parts(t).w)) E.pickDates[t] = true; }\n      drawEditor();\n    } }, label);\n  }\n  var times = {};\n  (A.init.frequentTimes || []).forEach(function (t) { times[t] = 'よく使う'; });\n  ['10:00', '13:00', '15:00', '19:00', '20:00', '21:00'].forEach(function (t) { if (!times[t]) times[t] = ''; });\n  Object.keys(E.pickTimes).forEach(function (t) { if (!(t in times)) times[t] = ''; });\n  var timeList = Object.keys(times).sort();\n  var custom = h('input', { id: 'customtime', class: 'input', type: 'time', step: '900', style: 'width:120px;min-height:34px' });\n  var nDates = Object.keys(E.pickDates).length, nTimes = Object.keys(E.pickTimes).length;\n\n  append(panel, [\n    h('div', { class: 'panel stack' },\n      h('div', { class: 'wk-nav' },\n        h('button', { class: 'btn sm', onclick: function () { shiftMonth(-1); } }, '‹'),\n        h('div', { class: 'range' }, mo.y + '年 ' + (mo.m + 1) + '月'),\n        h('button', { class: 'btn sm', onclick: function () { shiftMonth(1); } }, '›')),\n      h('div', { class: 'label' }, '① 日付をタップして選ぶ（複数可）'),\n      cal,\n      h('div', { class: 'row' }, quick('平日をすべて', function (w) { return w >= 1 && w <= 5; }), quick('土日をすべて', function (w) { return w === 0 || w === 6; }),\n        ['月', '火', '水', '木', '金'].map(function (n, i) { return quick('毎' + n, function (w) { return w === i + 1; }); }),\n        h('button', { class: 'btn sm ghost', onclick: function () { E.pickDates = {}; drawEditor(); } }, '選択解除'))),\n    h('div', { class: 'panel stack' },\n      h('div', { class: 'label' }, '② 開始時刻を選ぶ（複数可）'),\n      h('div', { class: 'chips' }, timeList.map(function (t) {\n        return h('button', { class: 'chip' + (E.pickTimes[t] ? ' on' : ''), title: times[t], onclick: function () { if (E.pickTimes[t]) delete E.pickTimes[t]; else E.pickTimes[t] = true; drawEditor(); } },\n          h('span', { class: 'num' }, t), times[t] ? h('small', { style: 'font-size:10px;opacity:.8' }, '★') : null);\n      })),\n      h('div', { class: 'row' }, custom, h('button', { class: 'btn sm', onclick: function () { if (custom.value) { E.pickTimes[custom.value] = true; drawEditor(); } } }, '時刻を追加'),\n        A.init.frequentTimes && A.init.frequentTimes.length ? h('span', { class: 'small muted' }, '★＝過去によく使った時刻') : null)),\n    h('button', { class: 'btn primary block', disabled: !(nDates && nTimes), onclick: function () {\n      var added = 0;\n      Object.keys(E.pickDates).forEach(function (dms) {\n        Object.keys(E.pickTimes).forEach(function (t) { var a = t.split(':'); if (addSlot(+dms + (+a[0] * 60 + +a[1]) * 60000)) added++; });\n      });\n      var ks = Object.keys(E.pickDates).map(Number).sort();\n      if (ks.length) ensureBusy(ks[0], ks[ks.length - 1] + DAY);\n      E.pickDates = {};\n      toast(added + '件の候補を追加しました');\n      drawEditor();\n    } }, nDates && nTimes ? nDates + '日 × ' + nTimes + '時刻 ＝ ' + (nDates * nTimes) + '件を追加' : '日付と時刻を選んでください')\n  ]);\n}\nfunction shiftMonth(n) { var m = E.month.m + n; E.month = { y: E.month.y + Math.floor(m / 12), m: ((m % 12) + 12) % 12 }; drawEditor(); }\n\n/* ---- タブ3：文章から ---- */\nfunction parseText(text) {\n  var out = [], today = dayStart(now()), tp = parts(now());\n  text.split(/\\n/).forEach(function (line) {\n    var L = line.replace(/[０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); })\n      .replace(/[：]/g, ':').replace(/[／]/g, '/').replace(/[〜～ー－−—]/g, '-');\n    var dm = L.match(/(?:(\\d{4})[\\/\\-.年])?(\\d{1,2})[\\/\\-.月](\\d{1,2})日?/);\n    if (!dm) return;\n    var y = dm[1] ? +dm[1] : tp.y, mo = +dm[2] - 1, d = +dm[3];\n    if (mo > 11 || d > 31) return;\n    var base = mk(y, mo, d);\n    if (!dm[1] && base < today - 30 * DAY) base = mk(y + 1, mo, d);\n    var rest = L.slice(dm.index + dm[0].length);\n    var re = /(\\d{1,2})(?::(\\d{2})|時(半|\\d{1,2}分)?)\\s*(?:-\\s*(\\d{1,2})(?::(\\d{2})|時(半|\\d{1,2}分)?)?)?/g, m, found = false;\n    while ((m = re.exec(rest))) {\n      var sh = +m[1], sm = m[2] ? +m[2] : m[3] === '半' ? 30 : m[3] ? parseInt(m[3], 10) : 0;\n      if (sh > 29 || sm > 59) continue;\n      var start = base + (sh * 60 + sm) * 60000, end = 0;\n      if (m[4]) { var eh = +m[4], em = m[5] ? +m[5] : m[6] === '半' ? 30 : m[6] ? parseInt(m[6], 10) : 0; end = base + (eh * 60 + em) * 60000; if (end <= start) end = 0; }\n      out.push({ start: start, end: end }); found = true;\n    }\n    if (!found) out.push({ start: base + 19 * 3600000, end: 0, guessed: true });\n  });\n  return out;\n}\nfunction drawText(panel) {\n  var ta = h('textarea', { id: 'paste', class: 'input', rows: '6', placeholder: '例）\\n11/18(水) 19:00\\n11/20 20時〜21時半\\n11月25日 10:00, 14:00' }, E.textDraft || '');\n  var prev = h('div', { class: 'small' });\n  function update() {\n    E.textDraft = ta.value;\n    var list = parseText(ta.value);\n    clear(prev);\n    if (!ta.value.trim()) return;\n    append(prev, list.length ? [h('div', { class: 'label' }, '読み取り結果（' + list.length + '件）'),\n      h('div', { class: 'chips', style: 'margin-top:6px' }, list.map(function (s) {\n        return h('span', { class: 'slot-chip' + (s.guessed ? ' conflict' : '') }, md(s.start) + ' ' + hm(s.start) + (s.end ? '–' + hm(s.end) : '') + (s.guessed ? '（時刻なし→19:00）' : ''));\n      }))] : h('span', { class: 'muted' }, '日付が読み取れませんでした（例：11/18 19:00）'));\n  }\n  ta.addEventListener('input', update);\n  append(panel, [h('div', { class: 'small muted' }, 'LINEやメモの候補をそのまま貼り付けてください。1行に複数の時刻も書けます。時刻に範囲（19:00-21:00）があればその長さで、なければ所要時間で作ります。'),\n    ta, prev,\n    h('button', { class: 'btn primary block', onclick: function () {\n      var list = parseText(ta.value), n = 0;\n      list.forEach(function (s) { if (addSlot(s.start, s.end || null)) n++; });\n      if (list.length) ensureBusy(list[0].start, list[list.length - 1].start + DAY);\n      toast(n + '件の候補を追加しました' + (list.length - n ? '（過去・重複の' + (list.length - n) + '件は除外）' : ''));\n      E.textDraft = ''; drawEditor();\n    } }, '候補に追加')]);\n  update();\n}\n\n/* ---- 追加済み候補の一覧 ---- */\nfunction pickedList() {\n  var slots = E.d.slots;\n  if (!slots.length) return h('div', { class: 'panel empty picked' }, '上のカレンダーや日付選択から候補を追加してください');\n  var groups = [], cur = null;\n  slots.forEach(function (s) { var k = dayStart(s.start); if (!cur || cur.k !== k) { cur = { k: k, list: [] }; groups.push(cur); } cur.list.push(s); });\n  return h('div', { class: 'panel picked' }, groups.map(function (g) {\n    return h('div', { class: 'picked-day' }, h('div', { class: 'd' }, md(g.k)),\n      h('div', { class: 'chips' }, g.list.map(function (s) {\n        var c = conflicts(s);\n        return h('span', { class: 'slot-chip' + (c.length ? ' conflict' : ''), title: c.length ? '予定と重複：' + c.map(function (b) { return b.title; }).join('、') : '' },\n          hm(s.start) + '–' + hmEnd(s), c.length ? h('span', { class: 'small', style: 'color:var(--maybe)' }, '予定あり') : null,\n          h('button', { 'aria-label': '削除', onclick: function () { removeSlot(s.start); drawEditor(); } }, '×'));\n      })));\n  }));\n}\n\nfunction saveEvent() {\n  var d = E.d;\n  if (!d.title.trim()) { toast('タイトルを入力してください', true); document.getElementById('title').focus(); return; }\n  if (!d.slots.length) { toast('候補日時を1つ以上追加してください', true); return; }\n  var isNew = !d.id;\n  withBusy(call('api_adminSaveEvent', CRED, d)).then(function (r) {\n    return withBusy(call('api_adminGetEvent', CRED, r.event.id)).then(function (full) {\n      renderAdminEvent(full);\n      if (isNew) openShare(full.event);\n      else toast('保存しました');\n    });\n  }, fail);\n}\n\nfunction openShare(ev) {\n  openModal(function (box, close) {\n    append(box, [h('h2', null, 'グループLINEに送りましょう'), shareBlock(shareTextInvite(ev)),\n      h('div', { class: 'actions' }, h('button', { class: 'btn', onclick: close }, '閉じる'))]);\n  });\n}\n\n/* ---- 幹事：調整の詳細 ---- */\nfunction renderAdminEvent(full) {\n  var ev = full.event, responses = full.responses, members = full.members;\n  clear(app);\n  var decided = ev.slots.filter(function (s) { return s.id === ev.decidedSlotId; })[0];\n  var url = eventUrl(ev.id);\n  var urlInput = h('input', { class: 'input', readonly: true, value: url, onfocus: function (e) { e.target.select(); } });\n  var answeredNames = {}; responses.forEach(function (r) { answeredNames[r.name] = true; });\n  var notYet = members.filter(function (n) { return !answeredNames[n]; });\n\n  var wrap = h('div', { class: 'wrap' }, adminBar(),\n    h('div', { class: 'stack' },\n      h('div', { class: 'row' }, h('span', { class: 'pill ' + (decided ? 'decided' : 'open') }, decided ? '決定' : '受付中'),\n        h('span', { class: 'small muted' }, '回答 ' + responses.length + '人' + (ev.deadline ? '・締切 ' + fmtDeadline(ev.deadline) : ''))),\n      h('h1', null, ev.title),\n      h('div', { class: 'row' },\n        h('button', { class: 'btn sm', onclick: function () { go('edit', JSON.parse(JSON.stringify(ev))); } }, '編集'),\n        h('button', { class: 'btn sm', onclick: function () { reuseDialog(ev); } }, '次回分を作る'),\n        h('a', { class: 'btn sm', href: url, target: '_blank', rel: 'noopener' }, '参加者画面を開く'),\n        h('button', { class: 'btn sm ghost danger', onclick: function () {\n          confirmBox('「' + ev.title + '」と回答をすべて削除します。' + (decided ? '（カレンダーの予定は残ります）' : ''), '削除する', function () {\n            withBusy(call('api_adminDeleteEvent', CRED, ev.id)).then(function () { toast('削除しました'); go('home'); }, fail);\n          }, true);\n        } }, '削除'))));\n\n  if (decided) {\n    wrap.appendChild(h('div', { class: 'section' }, h('div', { class: 'banner ok' },\n      h('div', { class: 'label' }, '決定・Googleカレンダー登録済み'),\n      h('div', { class: 'big' }, fmtSlot(decided)),\n      ev.decidedZoomUrl ? h('div', { class: 'small' }, 'Zoom：' + ev.decidedZoomUrl) : null,\n      h('div', { class: 'row' },\n        h('button', { class: 'btn line', onclick: function () { openModal(function (box, close) { append(box, [h('h2', null, '決定のお知らせ'), shareBlock(shareTextDecided(ev, decided, ev.decidedZoomUrl, ev.decidedZoomNote)), h('div', { class: 'actions' }, h('button', { class: 'btn', onclick: close }, '閉じる'))]); }); } }, '決定をLINEで知らせる'),\n        h('button', { class: 'btn ghost', onclick: function () {\n          confirmBox('決定を取り消し、Googleカレンダーの予定も削除します。よろしいですか？', '取り消す', function () {\n            withBusy(call('api_adminUndecide', CRED, ev.id)).then(function () { toast('決定を取り消しました'); go('event', ev.id); }, fail);\n          }, true);\n        } }, '決定を取り消す')))));\n  } else {\n    wrap.appendChild(h('div', { class: 'section panel stack' },\n      h('div', { class: 'label' }, '参加者用URL（グループLINEに貼る）'),\n      h('div', { class: 'copybox' }, urlInput, h('button', { class: 'btn', onclick: function () { copyText(url, urlInput); } }, 'コピー')),\n      h('div', { class: 'row' },\n        h('button', { class: 'btn line', onclick: function () { openShare(ev); } }, 'LINEで共有'),\n        h('button', { class: 'btn', onclick: function () {\n          var lines = ['【リマインド】' + ev.title, 'まだの方は回答をお願いします🙏'];\n          if (notYet.length) lines.push('（未回答：' + notYet.map(function (n) { return n + 'さん'; }).join('、') + '）');\n          if (ev.deadline) lines.push('締切：' + fmtDeadline(ev.deadline));\n          lines.push('', url);\n          openModal(function (box, close) { append(box, [h('h2', null, 'リマインド'), shareBlock(lines.join('\\n')), h('div', { class: 'actions' }, h('button', { class: 'btn', onclick: close }, '閉じる'))]); });\n        } }, 'リマインド文を作る')),\n      notYet.length ? h('div', { class: 'small muted' }, '前回までのメンバーで未回答：' + notYet.join('、')) : null));\n  }\n\n  wrap.appendChild(h('div', { class: 'section' },\n    h('div', { class: 'section-head' }, h('h2', null, '回答状況'), h('span', { class: 'small muted' }, '黄色＝いちばん都合が合う候補')),\n    h('div', { class: 'small muted' }, '✉＝Gmailアドレス登録済み（決定すると自動でカレンダーに招待されます）'),\n    resultTable(ev, responses, { seriesEmails: full.seriesEmails, onDecide: function (s) { finalizeDialog(ev, s, responses, full.seriesEmails || {}); } })));\n  app.appendChild(wrap);\n}\n\nfunction finalizeDialog(ev, slot, responses, seriesEmails) {\n  var st = A.init.settings;\n  var cals = (A.init.calendars || []).filter(function (c) { return c.owned; });\n  openModal(function (box, close) {\n    var zoomId = ev.zoomId || '', zoomUrl = ev.zoomUrl || '';\n    var zoomSel = h('select', { id: 'fz', class: 'input', onchange: function (e) { zoomId = e.target.value === '__custom' ? '' : e.target.value; customWrap.hidden = e.target.value !== '__custom'; } },\n      h('option', { value: '' }, 'なし'),\n      st.zoomPresets.map(function (z) { return h('option', { value: z.id, selected: zoomId === z.id }, z.name + '（' + z.url.replace(/^https?:\\/\\//, '').slice(0, 28) + '…）'); }),\n      h('option', { value: '__custom', selected: !zoomId && !!zoomUrl }, 'その他のURL'));\n    var customInput = h('input', { id: 'fzu', class: 'input', value: zoomUrl, placeholder: 'https://zoom.us/j/...', oninput: function (e) { zoomUrl = e.target.value; } });\n    var customWrap = h('label', { class: 'field', hidden: !(!zoomId && zoomUrl) }, h('span', null, 'ZoomのURL'), customInput);\n    var calSel = h('select', { id: 'fc', class: 'input' }, cals.map(function (c) { return h('option', { value: c.id, selected: (st.targetCalendarId ? st.targetCalendarId === c.id : c.primary) }, c.name); }));\n    var guests = h('textarea', { id: 'fg', class: 'input', rows: '2', placeholder: 'メールアドレス（カンマ区切り）' });\n    var invite = h('input', { type: 'checkbox', id: 'fi', checked: true });\n    var going = responses.filter(function (r) { var a = r.answers[slot.id]; return a === 'o' || a === 't'; });\n    var withMail = going.filter(function (r) { return r.email || seriesEmails[r.name]; });\n    var noMail = going.filter(function (r) { return !(r.email || seriesEmails[r.name]); });\n    var autoInv = h('input', { type: 'checkbox', id: 'fa', checked: withMail.length > 0 });\n    var remind = h('select', { id: 'fr', class: 'input' }, [['', 'カレンダーの既定'], ['10', '10分前'], ['30', '30分前'], ['60', '1時間前'], ['1440', '前日']].map(function (o) { return h('option', { value: o[0] }, o[1]); }));\n    var ok = responses.filter(function (r) { return r.answers[slot.id] === 'o'; }).map(function (r) { return r.name; });\n    var ng = responses.filter(function (r) { return r.answers[slot.id] !== 'o' && r.answers[slot.id] !== 't'; }).map(function (r) { return r.name; });\n    append(box, [\n      h('h2', null, 'この日時で決定'),\n      h('div', { class: 'banner ok' }, h('div', { class: 'big' }, fmtSlot(slot)),\n        h('div', { class: 'small' }, '○ ' + (ok.join('、') || 'なし')), ng.length ? h('div', { class: 'small muted' }, '×・未回答 ' + ng.join('、')) : null),\n      h('label', { class: 'field' }, h('span', null, 'Zoom（予定の場所と説明に入ります）'), zoomSel), customWrap,\n      cals.length > 1 ? h('label', { class: 'field' }, h('span', null, '登録するカレンダー'), calSel) : null,\n      !A.init.me.isOwner ? h('div', { class: 'hint' }, 'あなた（' + A.init.me.email + '）と参加者に、Googleカレンダーの招待が届きます。') : null,\n      h('label', { class: 'field' }, h('span', null, '通知'), remind),\n      h('div', { class: 'panel stack', style: 'gap:8px' },\n        h('label', { class: 'row', style: 'font-weight:700' }, autoInv, '○・△の人をGoogleカレンダーに招待（' + withMail.length + '人）'),\n        withMail.length ? h('div', { class: 'small' }, withMail.map(function (r) { return r.name; }).join('、')) : h('div', { class: 'small muted' }, 'Gmailアドレスを登録した○・△の人はいません'),\n        noMail.length ? h('div', { class: 'small muted' }, 'アドレス未登録（招待されません）：' + noMail.map(function (r) { return r.name; }).join('、')) : null,\n        h('label', { class: 'row small' }, invite, '招待メールも送る（相手の設定によらず確実に届きます）'),\n        h('details', null, h('summary', { class: 'small', style: 'cursor:pointer' }, 'ほかのアドレスも招待する'), h('div', { style: 'margin-top:8px' }, guests))),\n      h('div', { class: 'actions' }, h('button', { class: 'btn', onclick: close }, 'キャンセル'),\n        h('button', { class: 'btn primary', onclick: function () {\n          var opts = { zoomId: zoomId, zoomUrl: zoomId ? '' : zoomUrl, calendarId: cals.length ? calSel.value : '', guests: guests.value, sendInvites: invite.checked, inviteResponders: autoInv.checked, reminderMin: remind.value };\n          withBusy(call('api_adminFinalize', CRED, ev.id, slot.id, opts)).then(function (r) {\n            close();\n            var e2 = r.event;\n            return withBusy(call('api_adminGetEvent', CRED, ev.id)).then(function (full) {\n              renderAdminEvent(full);\n              openModal(function (box2, close2) {\n                append(box2, [h('h2', null, 'Googleカレンダーに登録しました'),\n                  h('div', { class: 'small' }, r.invited ? r.invited + '人をカレンダーに招待しました。 ' : '', h('a', { href: r.calendarLink, target: '_blank', rel: 'noopener' }, 'カレンダーで予定を開く')),\n                  h('div', { class: 'label' }, 'グループLINEに決定を知らせる'),\n                  shareBlock(shareTextDecided(e2, slot, e2.decidedZoomUrl, e2.decidedZoomNote)),\n                  h('div', { class: 'actions' }, h('button', { class: 'btn', onclick: close2 }, '閉じる'))]);\n              });\n            });\n          }).catch(fail);\n        } }, '決定してカレンダーに登録'))\n    ]);\n  });\n}\n\n/* ---- 設定 ---- */\nfunction renderSettings() {\n  var st = JSON.parse(JSON.stringify(A.init.settings));\n  var cals = A.init.calendars || [];\n  clear(app);\n  var wrap = h('div', { class: 'wrap' }, adminBar(), h('h1', null, '設定'));\n  var zl = h('div', { class: 'stack' });\n  function drawZoom() {\n    clear(zl);\n    st.zoomPresets.forEach(function (z, i) {\n      zl.appendChild(h('div', { class: 'panel stack', style: 'gap:10px' },\n        h('div', { class: 'grid2' },\n          h('label', { class: 'field' }, h('span', null, '名前'), h('input', { id: 'zn' + i, class: 'input', value: z.name, placeholder: '例：個人ミーティングルーム', oninput: function (e) { z.name = e.target.value; } })),\n          h('label', { class: 'field' }, h('span', null, 'URL'), h('input', { id: 'zu' + i, class: 'input', value: z.url, placeholder: 'https://zoom.us/j/...', oninput: function (e) { z.url = e.target.value; } }))),\n        h('label', { class: 'field' }, h('span', null, '補足（ミーティングID・パスコードなど）'), h('input', { id: 'zt' + i, class: 'input', value: z.note || '', oninput: function (e) { z.note = e.target.value; } })),\n        h('div', { class: 'row' },\n          h('label', { class: 'row small' }, h('input', { type: 'radio', name: 'defz', checked: st.defaultZoomId === z.id, onchange: function () { st.defaultZoomId = z.id; } }), '新規作成時の既定にする'),\n          h('div', { class: 'spacer', style: 'flex:1' }),\n          h('button', { class: 'btn sm ghost danger', onclick: function () { st.zoomPresets.splice(i, 1); drawZoom(); } }, '削除'))));\n    });\n    zl.appendChild(h('button', { class: 'btn', onclick: function () { st.zoomPresets.push({ id: uid(), name: 'Zoom ' + (st.zoomPresets.length + 1), url: '', note: '' }); if (!st.defaultZoomId) st.defaultZoomId = st.zoomPresets[0].id; drawZoom(); } }, '＋ ZoomのURLを追加'));\n  }\n  drawZoom();\n  var sel = {}; (st.calendarIds.length ? st.calendarIds : cals.filter(function (c) { return c.primary; }).map(function (c) { return c.id; })).forEach(function (id) { sel[id] = true; });\n  wrap.appendChild(h('div', { class: 'section' }, h('h2', null, 'よく使うZoom'), h('div', { class: 'small muted' }, '日程の決定時に、この中から選んだURLが予定に入ります。'), zl));\n  var me = A.init.me;\n  if (!me.isOwner) wrap.appendChild(h('div', { class: 'section panel stack' },\n    h('h2', null, 'Googleカレンダー'),\n    h('div', { class: 'small' }, '日程を決めると、あなた（' + me.email + '）と参加者のGoogleカレンダーに招待が届き、予定が入ります。'),\n    h('div', { class: 'small muted' }, '候補を選ぶときに自分の予定をグレーで表示したい場合は、Googleカレンダーの「設定と共有」→「特定のユーザーまたはグループと共有する」で ' + A.init.ownerEmail + ' を追加し、権限を「予定の表示（時間枠のみ）」以上にしてください。'),\n    h('div', { class: 'small' }, A.init.busyAvailable ? '✓ あなたの予定を表示できています' : 'いまは表示されていません')));\n  if (me.isOwner) wrap.appendChild(h('div', { class: 'section panel stack' },\n    h('h2', null, 'Googleカレンダー'),\n    h('div', { class: 'field' }, h('span', null, '候補入力のときに「埋まっている時間」として表示するカレンダー'),\n      cals.map(function (c) { return h('label', { class: 'row small' }, h('input', { type: 'checkbox', checked: !!sel[c.id], onchange: function (e) { if (e.target.checked) sel[c.id] = true; else delete sel[c.id]; } }), c.name + (c.primary ? '（メイン）' : '')); })),\n    h('label', { class: 'field' }, h('span', null, '決定した予定の登録先'),\n      h('select', { id: 'tc', class: 'input', onchange: function (e) { st.targetCalendarId = e.target.value; } },\n        cals.filter(function (c) { return c.owned; }).map(function (c) { return h('option', { value: c.id, selected: st.targetCalendarId ? st.targetCalendarId === c.id : c.primary }, c.name); })))));\n  if (me.isOwner) wrap.appendChild(accessPanel());\n  wrap.appendChild(h('div', { class: 'section panel stack' },\n    h('h2', null, '候補入力'),\n    h('div', { class: 'grid2' },\n      h('label', { class: 'field' }, h('span', null, '既定の所要時間（分）'), h('input', { id: 'dd', class: 'input', type: 'number', min: '10', step: '10', value: st.defaultDuration, onchange: function (e) { st.defaultDuration = +e.target.value; } })),\n      h('label', { class: 'field' }, h('span', null, 'カレンダーの表示時間帯'),\n        h('div', { class: 'row' },\n          h('input', { id: 'sh', class: 'input', type: 'number', min: '0', max: '23', value: st.dayStartHour, style: 'width:80px', onchange: function (e) { st.dayStartHour = +e.target.value; } }), '時〜',\n          h('input', { id: 'eh', class: 'input', type: 'number', min: '1', max: '24', value: st.dayEndHour, style: 'width:80px', onchange: function (e) { st.dayEndHour = +e.target.value; } }), '時')))));\n  app.appendChild(wrap);\n  app.appendChild(h('div', { class: 'dock' }, h('div', { class: 'inner' }, h('div', { class: 'info' }), h('button', { class: 'btn', onclick: function () { go('home'); } }, '戻る'),\n    h('button', { class: 'btn primary', onclick: function () {\n      st.calendarIds = Object.keys(sel);\n      var saveAccess = me.isOwner && A.collectAccess ? call('api_adminSaveAccess', CRED, A.collectAccess()) : Promise.resolve(null);\n      withBusy(Promise.all([call('api_adminSaveSettings', CRED, st), saveAccess])).then(function (r) {\n        A.init.settings = r[0]; if (r[1]) A.init.access = r[1]; A.busy = {}; A.busyLoaded = {}; toast('保存しました'); go('home');\n      }, fail);\n    } }, '保存'))));\n}\n\nfunction accessPanel() {\n  var ac = JSON.parse(JSON.stringify(A.init.access || { mode: 'list', emails: [] }));\n  var ta = h('textarea', { id: 'acEmails', class: 'input', rows: '4', placeholder: '1行に1つずつ\\n例：tanaka@gmail.com' }, ac.emails.join('\\n'));\n  var loginUrl = B.baseUrl || location.href.split('?')[0];\n  var urlInput = h('input', { class: 'input', readonly: true, value: loginUrl, onfocus: function (e) { e.target.select(); } });\n  A.collectAccess = collect;\n  return h('div', { class: 'section panel stack' },\n    h('h2', null, 'ログインして使える人'),\n    h('div', { class: 'small muted' }, 'ここに登録した人は、下のURLを開いてメールアドレスでログインすると、自分の日程調整を作れます。ほかの人の調整やあなたのカレンダーは見えません。決まった予定は、あなたの「ちょちょうせい」カレンダーに作られ、作った人と参加者に招待が届きます。'),\n    h('div', { class: 'label' }, 'ログイン用URL（作る人に渡す）'),\n    h('div', { class: 'copybox' }, urlInput, h('button', { class: 'btn', onclick: function () { copyText(loginUrl, urlInput); } }, 'コピー')),\n    h('label', { class: 'row small' }, h('input', { type: 'radio', name: 'acmode', checked: ac.mode !== 'anyone', onchange: function () { ac.mode = 'list'; } }), '登録したメールアドレスの人だけ（おすすめ）'),\n    h('label', { class: 'row small' }, h('input', { type: 'radio', name: 'acmode', checked: ac.mode === 'anyone', onchange: function () { ac.mode = 'anyone'; } }), 'URLを知っている人なら誰でも'),\n    h('label', { class: 'field' }, h('span', null, '使える人のメールアドレス'), ta),\n    h('div', { class: 'small muted' }, '下の「保存」で、ほかの設定と一緒に保存されます。'));\n  function collect() { ac.emails = ta.value.split(/[\\s,、;]+/).filter(Boolean); return ac; }\n}\n\n/* ================= 起動 ================= */\nfunction showError(e) {\n  clear(app);\n  app.appendChild(h('div', { class: 'wrap' }, topbar(), h('div', { class: 'panel empty' }, (e && e.message) || String(e))));\n}\nif (B.eventId && !B.admin) {\n  withBusy(loadParticipant()).catch(showError);\n} else if (B.loginToken && !B.admin) {\n  completeLogin(B.loginToken);\n} else if (CRED) {\n  withBusy(loadAdmin()).then(function () {\n    if (B.eventId) go('event', B.eventId); else renderHome();\n  }).catch(function (e) {\n    if (!B.admin) { store('session', ''); CRED = ''; renderLogin((e && e.message) || String(e)); } else showError(e);\n  });\n} else {\n  renderLogin();\n}\n})();\n</script>\n"
};
