/**
 * 우리집 가계부 · 구글 시트 저장소
 *
 * 하는 일
 *  1) 갤럭시의 MacroDroid가 카드 결제/입금 알림을 보내면 → 금액·내용·카드를 뽑아 '내역' 시트에 한 줄 추가
 *  2) 가계부 앱(웹앱)이 내역을 읽고, 분류를 붙이고, 직접 입력한 내역을 저장
 *
 * 처음 한 번: 위쪽 함수 선택에서 setup 을 고르고 ▶실행 → 실행 로그에 나오는 '열쇠'를 적어두기
 * 그 다음: 배포 → 새 배포 → 웹 앱 (실행: 나, 액세스: 모든 사용자) → 나오는 URL을 앱 설정에 넣기
 */

var SHEET = '내역', RULES = '규칙', CATS = '분류', CARDS = '카드', SKIP = '무시', PREFS = '설정', FAMILY = '가족';
var FAMILY_HEAD = ['이름', '열쇠', '장부', '권한', '만든 날'];
var HEAD = ['id', '시각', '유형', '금액', '내용', '카드', '분류', '메모', '원문', '입력', '장부', '묶음'];  // 묶음: 한 결제를 물건별로 나눈 줄들이 같은 값
var KEEP_RAW = true; // 알림 원문도 저장 (인식이 잘 되는지 확인용). 안정되면 false 로 바꿔도 됨
var DEFAULT_BOOK = '생활비';
var DEFAULT_CATS = {
  '지출': ['식재료', '외식', '배달음식', '생필품', '남편 점심', '교통', '주유비', '차량유지비', '공과금', '렌트/월세',
          '구독', '의료', '교육', '쇼핑', '경조사', '여행', '기타'],
  '저축': ['청약저축', '적금', '펀드', '기타적금'],
  '입금': ['남편 월급', '내 월급', '이체', '부수입', '캐시백·환급', '기타수입']
};
// 알림 속 카드 표시 → 이름, 장부. 왼쪽 글자가 카드 표시에 들어 있으면 적용 (위에서부터)
// 내 카드 번호 일부는 공개 코드에 적지 말고, 앱의 더보기 → 카드와 장부에서 추가하세요 (시트 '카드' 탭에 저장돼요)
var DEFAULT_CARDS = [
  ['카뱅', '카뱅 생활비', '생활비']
];
var DEFAULT_RULES = [
  ['캐시백', '캐시백·환급']
];

/* ───────── 처음 한 번 실행 ───────── */
function setup() {
  var ss = SpreadsheetApp.getActive();
  var main = sheet_(SHEET, HEAD);
  if (main.getRange(1, HEAD.length).getValue() !== '묶음') main.getRange(1, HEAD.length).setValue('묶음');   // 예전 시트에 칸 추가
  sheet_(SKIP, ['시각', '앱', '내용']);
  sheet_(PREFS, ['항목', '값']);
  sheet_(FAMILY, FAMILY_HEAD);
  fill_(sheet_(RULES, ['포함', '분류']), DEFAULT_RULES);
  fill_(sheet_(CARDS, ['포함', '이름', '장부']), DEFAULT_CARDS);
  var rows = [];
  Object.keys(DEFAULT_CATS).forEach(function (t) { DEFAULT_CATS[t].forEach(function (n) { rows.push([t, n]); }); });
  fill_(sheet_(CATS, ['유형', '이름']), rows);
  var p = PropertiesService.getScriptProperties();
  var key = p.getProperty('TOKEN');
  if (!key) { key = newKey_(); p.setProperty('TOKEN', key); }
  var first = ss.getSheetByName('Sheet1') || ss.getSheetByName('시트1');
  if (first && first.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(first);
  DriveApp.getRootFolder();   // 캡처 글자 읽기에 쓰는 드라이브 권한을 미리 받아둠
  Logger.log('열쇠: ' + key);
  return key;
}

function newKey_() { return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 32); }   // 128비트

/* 열쇠가 새어 나갔다 싶으면(폰 분실 등) 함수 목록에서 resetKey 를 골라 ▶실행.
 * 예전 주인 열쇠는 바로 못 쓰게 되고, 새 열쇠가 실행 로그에 나와요 → 내 폰 앱에서 연결 끊기 후 새 열쇠로 다시 연결.
 * 가족 연결은 각자 열쇠라서 그대로예요 (가족 쪽이 걱정되면 앱의 가족 연동에서 그 사람만 연결 끊기). */
function resetKey() {
  var key = newKey_();
  PropertiesService.getScriptProperties().setProperty('TOKEN', key);
  Logger.log('새 열쇠: ' + key);
  return key;
}

function sheet_(name, head) {
  var ss = SpreadsheetApp.getActive(), s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(head); s.setFrozenRows(1); }
  return s;
}
function fill_(s, rows) {
  if (s.getLastRow() < 2 && rows.length) s.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
}
function table_(name, head) {
  var s = sheet_(name, head), n = s.getLastRow();
  return n > 1 ? s.getRange(2, 1, n - 1, head.length).getValues().filter(function (w) { return String(w[0]).trim(); }) : [];
}
function replace_(name, head, rows) {
  var s = sheet_(name, head);
  if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, head.length).clearContent();
  if (rows.length) s.getRange(2, 1, rows.length, head.length).setValues(rows);
}

/* ───────── 열쇠 확인 ─────────
 * 주인 열쇠(TOKEN): 전부. 가족 열쇠('가족' 시트): 정해 둔 장부만 보고, 권한이 '편집'이면 그 장부에만 쓰기.
 * 범위 밖 내역은 서버에서 아예 내보내지 않아요.
 */
function auth_(token) {
  token = String(token || '');
  if (!token) return null;
  var key = PropertiesService.getScriptProperties().getProperty('TOKEN');
  if (key && token === key) return { role: 'owner', edit: true };
  var m = null;
  table_(FAMILY, FAMILY_HEAD).forEach(function (w) {
    if (String(w[1]) === token) m = { role: 'member', name: String(w[0]), books: books_(w[2]), edit: String(w[3]) === '편집' };
  });
  return m;
}
function books_(v) { return String(v || '').split(',').map(function (x) { return x.trim(); }).filter(String); }
function sees_(who, book) { return who.role === 'owner' || who.books.indexOf(String(book || DEFAULT_BOOK)) >= 0; }
function me_(who) { return who.role === 'owner' ? { role: 'owner', edit: true } : { role: 'member', name: who.name, books: who.books, edit: who.edit }; }

function family_(r) {
  var rows = table_(FAMILY, FAMILY_HEAD);
  var list = function () {
    return { ok: true, members: table_(FAMILY, FAMILY_HEAD).map(function (w) {
      return { name: String(w[0]), key: String(w[1]), books: books_(w[2]), edit: String(w[3]) === '편집', since: w[4] ? new Date(w[4]).toISOString() : '' };
    }) };
  };
  var idx = -1;
  rows.forEach(function (w, i) { if (String(w[1]) === String(r.key || '')) idx = i; });
  if (r.op === 'add') {
    if (!r.name) return { ok: false, error: '이름을 적어 주세요' };
    var k = 'f' + newKey_();
    rows.push([String(r.name), k, books_((r.books || []).join(',')).join(','), r.edit ? '편집' : '보기', new Date()]);
    replace_(FAMILY, FAMILY_HEAD, rows);
    var res = list(); res.key = k; return res;
  }
  if (r.op === 'update' && idx >= 0) {
    if (r.name) rows[idx][0] = String(r.name);
    if (r.books) rows[idx][2] = books_(r.books.join(',')).join(',');
    if (r.edit != null) rows[idx][3] = r.edit ? '편집' : '보기';
    replace_(FAMILY, FAMILY_HEAD, rows);
  }
  if (r.op === 'remove' && idx >= 0) { rows.splice(idx, 1); replace_(FAMILY, FAMILY_HEAD, rows); }
  return list();
}

/* ───────── 들어오는 요청 ───────── */
function doGet(e) { return handle_(e); }
function doPost(e) { return handle_(e); }

function handle_(e) {
  var req = {};
  try {
    if (e.postData && e.postData.contents && /^\s*\{/.test(e.postData.contents)) req = JSON.parse(e.postData.contents);
  } catch (err) {}
  var q = e.parameter || {};
  Object.keys(q).forEach(function (k) { if (req[k] === undefined) req[k] = q[k]; });

  var who = auth_(req.token);
  if (!who) return out_({ ok: false, error: '열쇠가 맞지 않아요' });
  if (req.action === 'ocr') {                 // 글자 읽기는 시간이 걸려서 잠금 밖에서
    try { return out_(ocr_(req)); } catch (err) { return out_({ ok: false, error: String(err.message || err) }); }
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var a = req.action || 'ingest';
    if (a === 'ping') return out_({ ok: true, me: me_(who) });
    if (a === 'list') return out_(list_(req.month, who));
    if (a === 'save') return out_(save_(req.item, req.remember, who));
    if (a === 'del') return out_(del_(req.id, who));
    if (who.role !== 'owner') return out_({ ok: false, error: '이 기능은 가계부 주인만 쓸 수 있어요' });
    if (a === 'ingest') return out_(ingest_(req));
    if (a === 'config') return out_(setConfig_(req));
    if (a === 'family') return out_(family_(req));
    return out_({ ok: false, error: '모르는 요청: ' + a });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ───────── 알림 → 내역 ───────── */
function ingest_(r) {
  var app = String(r.app || ''), title = String(r.title || ''), text = String(r.text || '');
  var p = parseNotice(app, title, text, new Date());
  if (!p) {
    sheet_(SKIP, ['시각', '앱', '내용']).appendRow([new Date(), app, (title + ' / ' + text).slice(0, 100)]);
    return { ok: true, skipped: true };
  }
  var info = cardInfo_(p.card);
  var s = sheet_(SHEET, HEAD), last = s.getLastRow();
  var rows = last > 1 ? s.getRange(Math.max(2, last - 40), 1, Math.min(41, last - 1), HEAD.length).getValues() : [];

  // 같은 결제 알림이 두 번 오면 한 번만
  for (var i = rows.length - 1; i >= 0; i--) {
    var w = rows[i];
    if (w[2] === p.type && Number(w[3]) === p.amount && w[5] === info.name && String(w[4]) === p.merchant &&
        Math.abs(p.when - new Date(w[1])) < 3 * 60 * 1000) return { ok: true, duplicate: true };
  }

  var cat = matchRule_(p.merchant + ' ' + p.raw);
  if (p.type === '취소' && !cat) {          // 취소는 원래 결제의 분류를 따라감
    for (var j = rows.length - 1; j >= 0; j--) {
      if (rows[j][2] === '지출' && Number(rows[j][3]) === p.amount && rows[j][5] === info.name) { cat = rows[j][6]; break; }
    }
  }
  var id = Utilities.getUuid().slice(0, 8);
  s.appendRow([id, p.when, p.type, p.amount, p.merchant, info.name, cat || '', '', KEEP_RAW ? p.raw : '', '자동', info.book, '']);
  return { ok: true, id: id, parsed: p, card: info, category: cat || '' };
}

/**
 * 알림 글자에서 유형·금액·내용·카드·시각을 뽑기. 결제/입금이 아니면 null.
 *
 * 카카오뱅크  제목 "출금 11,500원"   내용 "입출금통장(0000) → 쿠팡"
 *             제목 "입금 586원"      내용 "프렌즈 체크카드 캐시백 → 입출금통장(0000)"
 * 하나카드    제목 "(결제) 27,000원" 내용 "파스타집 / 체크(일시불,1*2*) / 12.11 13:00"
 */
function parseNotice(app, title, text, now) {
  title = String(title || '').replace(/\s+/g, ' ').trim();
  text = String(text || '').replace(/\[Web발신\]/g, ' ').replace(/\s+/g, ' ').trim();
  now = now || new Date();
  var raw = (title + ' / ' + text).trim();
  if (/광고\)/.test(title) || /^광고/.test(title)) return null;

  // 카카오뱅크: 제목이 "입금 0원" / "출금 0원" 인 것만 (캐시백 안내 같은 다른 알림은 같은 돈이라 무시)
  var k = title.match(/^(입금|출금)(취소)?\s*([\d,]+)\s*원$/);
  if (k) {
    var parts = text.split(/\s*(?:→|->)\s*/);
    var isIn = k[1] === '입금';
    var acct = (text.match(/\((\d{4})\)/) || [])[1] || '';
    var type = isIn ? '입금' : '지출';
    if (k[2]) type = isIn ? '지출' : '취소';
    return {
      type: type,
      amount: num_(k[3]),
      merchant: ((isIn ? parts[0] : (parts[1] || parts[0])) || '').replace(/\(\d{4}\)$/, '').trim().slice(0, 40),
      card: '카뱅' + (acct ? ' ' + acct : ''),
      when: now, raw: raw
    };
  }
  if (/카카오\s*뱅크/.test(app)) return null;

  // 하나카드(하나Pay): "(결제) 0원" / "(취소) 0원"
  var h = title.match(/^\(([^)]*(?:결제|승인|취소)[^)]*)\)\s*([\d,]+)\s*원/);
  if (h) {
    var seg = text.split(/\s*\/\s*/);
    var mask = (text.match(/\([^()]*,\s*([0-9*]{3,})\s*\)/) || text.match(/\(([0-9*]{4,})\)/) || [])[1] || '';
    return {
      type: /취소/.test(h[1]) ? '취소' : '지출',
      amount: num_(h[2]),
      merchant: (seg[0] || '').slice(0, 40),
      card: '하나' + (mask ? ' ' + mask : ''),
      when: timeIn_(text, now), raw: raw
    };
  }

  return parseGeneric_(app, title, text, now);
}

function num_(s) { return Number(String(s).replace(/,/g, '')); }

// "12.11 13:00" 또는 "12/11 13:00" → 날짜. 없으면 받은 시각
function timeIn_(s, now) {
  var m = s.match(/(\d{1,2})[./](\d{1,2})\s+(\d{1,2}):(\d{2})/);
  if (!m) return now;
  var d = new Date(now.getFullYear(), +m[1] - 1, +m[2], +m[3], +m[4]);
  if (d - now > 7 * 864e5) d.setFullYear(d.getFullYear() - 1);   // 1월에 받은 12월 결제
  return d;
}

// 그 밖의 문자·알림 (예: 카드 승인 문자). 대략적으로 읽음
function parseGeneric_(app, title, text, now) {
  var raw = (title + ' ' + text).trim(), all = app + ' ' + raw;
  var type = null;
  if (/취소/.test(raw)) type = '취소';
  else if (/승인|결제|사용/.test(raw) && !/입금/.test(raw)) type = '지출';
  else if (/입금/.test(raw)) type = '입금';
  else if (/출금|이체/.test(raw)) type = '지출';
  if (!type) return null;
  if (/한도|명세서|청구|결제\s*예정|이벤트|혜택|리워드|캐시백|광고/.test(raw) && !/승인/.test(raw)) return null;

  var amount = 0, m, re = /(누적|잔액|한도|총|이용가능|남은)?[^\d\s]{0,3}\s?(\d{1,3}(?:,\d{3})+|\d+)\s*원/g;
  while ((m = re.exec(raw))) { if (!m[1]) { amount = num_(m[2]); break; } }
  if (!amount) return null;
  var brand = /카카오\s*뱅크|카뱅/.test(all) ? '카뱅' : /하나/.test(all) ? '하나' : (app || '기타');
  var no = (raw.match(/\((\d{4})\)/) || raw.match(/[*＊](\d{4})(?!\d)/) || [])[1] || '';
  return { type: type, amount: amount, merchant: merchantOf_(raw), card: brand + (no ? ' ' + no : ''), when: timeIn_(raw, now), raw: raw };
}

function merchantOf_(raw) {
  var tokens = raw.split(' '), t = -1;
  tokens.forEach(function (k, i) { if (t < 0 && /^\d{1,2}:\d{2}/.test(k)) t = i; });
  var pick = function (list) {
    var o = [];
    for (var i = 0; i < list.length; i++) {
      if (/^(누적|잔액|한도|이용가능|남은)/.test(list[i])) break;
      if (!isNoise_(list[i])) o.push(list[i]);
    }
    return o.join(' ');
  };
  var name = t >= 0 ? pick(tokens.slice(t + 1)) : '';
  return (name || pick(tokens)).slice(0, 40);
}

function isNoise_(k) {
  return k
    .replace(/\d{1,3}(,\d{3})+원?|\d+원/g, '')
    .replace(/\d{1,2}[\/.-]\d{1,2}([\/.-]\d{2,4})?/g, '')
    .replace(/\d{1,2}:\d{2}(:\d{2})?/g, '')
    .replace(/\(\d{4}\)|[*＊]\d{4}/g, '')
    .replace(/[가-힣A-Z][*＊]+[가-힣A-Z]?님?/g, '')
    .replace(/카카오\s*뱅크|카카오뱅크|카뱅|하나카드|하나|체크카드|신용카드|체크|신용|카드|승인|취소|일시불|할부|\d*개월|결제|사용|국내|해외|금액|입금|출금|이체|KRW|원|님|안내|알림|내역|[\[\]():·,|/-]/g, '')
    .trim() === '';
}

function matchRule_(hay) {
  var rules = table_(RULES, ['포함', '분류']);
  for (var i = 0; i < rules.length; i++) {
    var inc = String(rules[i][0]).trim();
    if (inc && hay.indexOf(inc) >= 0) return String(rules[i][1]);
  }
  return '';
}

// 알림의 카드 표시("하나 1*2*", "카뱅 0000") → { name, book }
function cardInfo_(card) {
  var list = table_(CARDS, ['포함', '이름', '장부']);
  for (var i = 0; i < list.length; i++) {
    var inc = String(list[i][0]).trim();
    if (inc && card.indexOf(inc) >= 0) return { name: String(list[i][1] || card), book: String(list[i][2] || DEFAULT_BOOK) };
  }
  return { name: card, book: DEFAULT_BOOK };
}

/* ───────── 캡처 사진 → 글자 (구글 드라이브 글자 인식) ─────────
 * Apps Script 왼쪽 '서비스 +' 에서 Drive API 를 추가해야 해요.
 * 사진을 잠깐 구글 문서로 바꿔 글자를 읽고, 바로 지워요 (사진은 시트나 드라이브에 남지 않아요).
 */
function ocr_(r) {
  if (!r.image) return { ok: false, error: '사진이 없어요' };
  if (typeof Drive === 'undefined') throw new Error('Apps Script의 서비스(+)에서 Drive API를 추가해 주세요');
  var blob = Utilities.newBlob(Utilities.base64Decode(r.image), r.mime || 'image/jpeg', 'gagyebu-ocr.jpg');
  var id;
  if (Drive.Files.create) {   // Drive API v3
    id = Drive.Files.create({ name: 'gagyebu-ocr', mimeType: 'application/vnd.google-apps.document' }, blob, { ocrLanguage: 'ko' }).id;
  } else {                    // Drive API v2
    id = Drive.Files.insert({ title: 'gagyebu-ocr', mimeType: 'application/vnd.google-apps.document' }, blob, { ocr: true, ocrLanguage: 'ko' }).id;
  }
  try {
    return { ok: true, text: DocumentApp.openById(id).getBody().getText() };
  } finally {
    try { Drive.Files.remove(id); }   // 읽고 나면 휴지통도 거치지 않고 바로 지워요
    catch (e) { DriveApp.getFileById(id).setTrashed(true); }
  }
}

/* ───────── 앱이 쓰는 기능 ───────── */
function list_(month, who) {
  who = who || { role: 'owner', edit: true };
  var s = sheet_(SHEET, HEAD), n = s.getLastRow();
  var rows = n > 1 ? s.getRange(2, 1, n - 1, HEAD.length).getValues() : [];
  var tz = Session.getScriptTimeZone(), items = [];
  rows.forEach(function (w) {
    if (!w[0]) return;
    var d = new Date(w[1]);
    if (month && Utilities.formatDate(d, tz, 'yyyy-MM') !== month) return;
    items.push({ id: String(w[0]), time: d.toISOString(), type: String(w[2]), amount: Number(w[3]), merchant: String(w[4]),
      card: String(w[5]), category: String(w[6]), memo: String(w[7]), raw: String(w[8]), source: String(w[9]),
      book: String(w[10] || DEFAULT_BOOK), group: String(w[11] || '') });
  });
  var own = who.role === 'owner';
  if (!own) items = items.filter(function (x) { return sees_(who, x.book); }).map(function (x) { x.raw = ''; return x; });
  var cats = { '지출': [], '입금': [], '저축': [] };
  table_(CATS, ['유형', '이름']).forEach(function (w) { if (cats[w[0]] && w[1]) cats[w[0]].push(String(w[1])); });
  var prefs = {};
  table_(PREFS, ['항목', '값']).forEach(function (w) {
    var k = String(w[0]), b = k.split(':')[1];
    if (own || (b && sees_(who, b))) prefs[k] = w[1];
  });
  return {
    ok: true, items: items, cats: cats, me: me_(who), prefs: prefs,
    rules: own ? table_(RULES, ['포함', '분류']).map(function (w) { return { match: String(w[0]), category: String(w[1]) }; }) : [],
    cards: table_(CARDS, ['포함', '이름', '장부']).map(function (w) { return { match: String(w[0]), name: String(w[1]), book: String(w[2] || DEFAULT_BOOK) }; })
      .filter(function (c) { return sees_(who, c.book); })
  };
}

function findRow_(s, id) {
  var n = s.getLastRow();
  if (n < 2) return -1;
  var ids = s.getRange(2, 1, n - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

function save_(it, remember, who) {
  who = who || { role: 'owner', edit: true };
  if (!it) return { ok: false, error: '내용이 없어요' };
  if (!who.edit) return { ok: false, error: '보기만 할 수 있는 연결이에요' };
  var s = sheet_(SHEET, HEAD);
  var row = it.id ? findRow_(s, it.id) : -1;
  if (who.role !== 'owner') {
    if (row > 0 && !sees_(who, s.getRange(row, 11).getValue())) return { ok: false, error: '함께 보는 장부의 내역이 아니에요' };
    if (row < 0 && !it.book) it.book = who.books[0];
    if (it.book != null && !sees_(who, it.book)) return { ok: false, error: '함께 보는 장부에만 쓸 수 있어요' };
    remember = false;
  }
  var time = it.time ? new Date(it.time) : new Date();
  var pick = function (v, old) { return v != null ? v : old; };
  if (row > 0) {
    var o = s.getRange(row, 1, 1, HEAD.length).getValues()[0];
    s.getRange(row, 1, 1, HEAD.length).setValues([[o[0], time, pick(it.type, o[2]), Number(it.amount) || o[3], pick(it.merchant, o[4]),
      pick(it.card, o[5]), pick(it.category, o[6]), pick(it.memo, o[7]), o[8], o[9], pick(it.book, o[10]) || DEFAULT_BOOK, pick(it.group, o[11]) || '']]);
  } else {
    it.id = Utilities.getUuid().slice(0, 8);
    s.appendRow([it.id, time, it.type || '지출', Number(it.amount) || 0, it.merchant || '', it.card || '', it.category || '',
      it.memo || '', '', '직접', it.book || DEFAULT_BOOK, it.group || '']);
  }
  if (remember && it.merchant && it.category) {   // "이 내용은 앞으로 이 분류로"
    var list = table_(RULES, ['포함', '분류']), hit = -1;
    list.forEach(function (x, i) { if (String(x[0]) === it.merchant) hit = i; });
    if (hit >= 0) list[hit][1] = it.category; else list.push([it.merchant, it.category]);
    replace_(RULES, ['포함', '분류'], list);
  }
  return { ok: true, id: it.id };
}

function del_(id, who) {
  who = who || { role: 'owner', edit: true };
  if (!who.edit) return { ok: false, error: '보기만 할 수 있는 연결이에요' };
  var s = sheet_(SHEET, HEAD), row = findRow_(s, id);
  if (row > 0 && !sees_(who, s.getRange(row, 11).getValue())) return { ok: false, error: '함께 보는 장부의 내역이 아니에요' };
  if (row > 0) s.deleteRow(row);
  return { ok: true };
}

function setConfig_(r) {
  if (r.cats) {
    var rows = [];
    Object.keys(r.cats).forEach(function (t) { (r.cats[t] || []).forEach(function (n) { if (n) rows.push([t, n]); }); });
    replace_(CATS, ['유형', '이름'], rows);
  }
  if (r.rules) replace_(RULES, ['포함', '분류'], r.rules.filter(function (x) { return x.match; }).map(function (x) { return [x.match, x.category]; }));
  if (r.prefs) {   // 예: { '예산:생활비': 2000000 }
    var cur = {};
    table_(PREFS, ['항목', '값']).forEach(function (w) { cur[String(w[0])] = w[1]; });
    Object.keys(r.prefs).forEach(function (k) { if (r.prefs[k] === '' || r.prefs[k] == null) delete cur[k]; else cur[k] = r.prefs[k]; });
    replace_(PREFS, ['항목', '값'], Object.keys(cur).map(function (k) { return [k, cur[k]]; }));
  }
  if (r.cards) replace_(CARDS, ['포함', '이름', '장부'], r.cards.filter(function (x) { return x.match; }).map(function (x) { return [x.match, x.name || x.match, x.book || DEFAULT_BOOK]; }));
  return { ok: true };
}

/* ───────── 예전 가계부 기록 가져오기 (한 번만) ─────────
 * 예전 가계부 스프레드시트 주소를 아래 OLD_SHEET 에 붙여넣고, 함수 목록에서 importOld 를 골라 ▶실행.
 * 예전 '생활비' 탭(id, date, type, memo, category, amount)을 새 '내역'으로 옮겨요. 두 번 실행해도 중복되지 않아요.
 */
var OLD_SHEET = '';   // 예: 'https://docs.google.com/spreadsheets/d/…/edit'

function importOld() {
  if (!OLD_SHEET) throw new Error('OLD_SHEET 에 예전 스프레드시트 주소를 넣어 주세요');
  var old = SpreadsheetApp.openByUrl(OLD_SHEET).getSheetByName('생활비');
  if (!old) throw new Error("예전 시트에 '생활비' 탭이 없어요");
  var v = old.getDataRange().getValues(), h = v.shift().map(String);
  var c = function (n) { return h.indexOf(n); };
  var s = sheet_(SHEET, HEAD), n = s.getLastRow();
  var seen = {};
  if (n > 1) s.getRange(2, 9, n - 1, 1).getValues().forEach(function (w) { seen[String(w[0])] = 1; });
  var tz = Session.getScriptTimeZone(), rows = [];
  v.forEach(function (w) {
    var oid = String(w[c('id')]), amt = Number(w[c('amount')]);
    if (!oid || !amt || seen['예전:' + oid]) return;
    var d = w[c('date')] instanceof Date ? w[c('date')] : new Date(String(w[c('date')]) + 'T12:00:00');
    if (isNaN(d)) return;
    d = new Date(Utilities.formatDate(d, tz, "yyyy-MM-dd'T'12:00:00"));
    var t = String(w[c('type')]);
    rows.push([Utilities.getUuid().slice(0, 8), d, t === 'in' ? '입금' : '지출', amt, String(w[c('memo')] || ''), '',
      String(w[c('category')] || ''), '', '예전:' + oid, '예전', DEFAULT_BOOK, '']);
  });
  if (rows.length) s.getRange(s.getLastRow() + 1, 1, rows.length, HEAD.length).setValues(rows);
  // 예전 분류 이름을 새 분류 목록에 합치기
  var cats = table_(CATS, ['유형', '이름']), have = {};
  cats.forEach(function (w) { have[w[0] + '|' + w[1]] = 1; });
  v.forEach(function (w) {
    var t = String(w[c('type')]), k = t === 'in' ? '입금' : t === 'saving' ? '저축' : '지출', name = String(w[c('category')] || '');
    if (name && !have[k + '|' + name]) { cats.push([k, name]); have[k + '|' + name] = 1; }
  });
  replace_(CATS, ['유형', '이름'], cats);
  Logger.log(rows.length + '건 가져왔어요');
}
