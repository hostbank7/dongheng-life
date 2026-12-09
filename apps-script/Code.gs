/**
 * 문화예술인동행라이프 — 회원가입·상담문의 접수 서버 (Google Apps Script)
 *
 * 하는 일
 *  1) 홈페이지의 무료 회원가입 / 상담 신청 내용을 이 구글 시트에 저장합니다.
 *  2) 새 접수가 오면 알림 메일을 보냅니다.
 *  3) 관리자 페이지(/admin/)에서 비밀번호로 목록을 보고 상태·메모를 바꿀 수 있게 합니다.
 *
 * 설치 방법은 apps-script/설치방법.md 를 보세요.
 * 비밀번호와 알림 메일 주소는 코드에 남기지 않고 "스크립트 속성"에 저장됩니다.
 */

var SHEETS = {
  join:    { name: '회원가입', headers: ['접수일시', '이름', '연락처', '이메일', '상태', '메모'] },
  contact: { name: '상담문의', headers: ['접수일시', '이름', '연락처', '문의유형', '문의내용', '상태', '메모'] }
};
var STATUSES = ['신규', '연락중', '처리완료'];

/* ───────── 처음 한 번만 실행 ─────────
 * 1) 아래 두 줄의 따옴표 안을 바꾸고
 * 2) 위쪽 메뉴에서 함수 "setup"을 고른 뒤 [실행]을 누르세요. (권한 허용 창이 뜨면 허용)
 * 3) 실행이 끝나면 비밀번호 줄을 다시 '여기에_관리자_비밀번호'로 되돌려 두세요.
 */
function setup() {
  var ADMIN_PASSWORD = '여기에_관리자_비밀번호';   // 관리자 페이지 비밀번호 (8자 이상)
  var NOTIFY_EMAIL   = 'adhlife70@gmail.com';     // 새 접수 알림을 받을 메일 주소

  var props = PropertiesService.getScriptProperties();
  if (ADMIN_PASSWORD.indexOf('여기에') !== 0) {
    if (ADMIN_PASSWORD.length < 8) throw new Error('비밀번호는 8자 이상으로 정해 주세요.');
    props.setProperty('ADMIN_PASSWORD', ADMIN_PASSWORD);
  } else if (!props.getProperty('ADMIN_PASSWORD')) {
    throw new Error('setup 함수 안의 ADMIN_PASSWORD 를 원하는 비밀번호로 바꾼 뒤 다시 실행해 주세요.');
  }
  props.setProperty('NOTIFY_EMAIL', NOTIFY_EMAIL);
  sheet_('join');
  sheet_('contact');
  MailApp.getRemainingDailyQuota(); // 메일 보내기 권한 확인용
  Logger.log('설정 완료. 이제 [배포] → [새 배포] → 웹 앱 으로 배포하세요.');
}

/* 홈페이지·관리자 페이지에서 오는 모든 요청 */
function doPost(e) {
  var d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad_request' }); }

  if (d.action === 'list' || d.action === 'update') return admin_(d);

  if (d.website) return out_({ ok: true });            // 스팸 방지용 숨김 칸이 채워지면 무시
  var type = d.type;
  if (!SHEETS[type]) return out_({ ok: false, error: 'bad_type' });
  if (!d.name || !d.phone) return out_({ ok: false, error: 'missing' });

  var row = type === 'join'
    ? [new Date(), clean_(d.name), clean_(d.phone), clean_(d.email), '신규', '']
    : [new Date(), clean_(d.name), clean_(d.phone), clean_(d.kind), clean_(d.message), '신규', ''];

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { sheet_(type).appendRow(row); } finally { lock.releaseLock(); }

  try { notify_(type, d); } catch (err) { /* 메일 실패해도 접수는 저장됨 */ }
  return out_({ ok: true });
}

function doGet() {
  return out_({ ok: true, service: '문화예술인동행라이프 접수 서버' });
}

/* ───────── 관리자 기능 ───────── */
function admin_(d) {
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get('fails') || 0);
  if (fails >= 10) return out_({ ok: false, error: 'locked' });   // 10번 틀리면 10분간 잠금

  var pw = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  if (!pw) return out_({ ok: false, error: 'no_password' });
  if (String(d.key || '') !== pw) {
    cache.put('fails', String(fails + 1), 600);
    return out_({ ok: false, error: 'wrong_password' });
  }

  if (d.action === 'list') {
    return out_({ ok: true, join: rows_('join'), contact: rows_('contact'), statuses: STATUSES });
  }

  // update: 상태·메모 바꾸기
  if (!SHEETS[d.type]) return out_({ ok: false, error: 'bad_type' });
  var sh = sheet_(d.type), headers = SHEETS[d.type].headers;
  var r = Number(d.row);
  if (!(r >= 2 && r <= sh.getLastRow())) return out_({ ok: false, error: 'bad_row' });
  if (d.status !== undefined) {
    if (STATUSES.indexOf(d.status) < 0) return out_({ ok: false, error: 'bad_status' });
    sh.getRange(r, headers.indexOf('상태') + 1).setValue(d.status);
  }
  if (d.memo !== undefined) sh.getRange(r, headers.indexOf('메모') + 1).setValue(clean_(d.memo));
  return out_({ ok: true });
}

function rows_(type) {
  var sh = sheet_(type), n = sh.getLastRow() - 1, headers = SHEETS[type].headers;
  if (n < 1) return [];
  var values = sh.getRange(2, 1, n, headers.length).getValues();
  return values.map(function (v, i) {
    var o = { row: i + 2 };
    headers.forEach(function (h, j) {
      o[h] = v[j] instanceof Date
        ? Utilities.formatDate(v[j], 'Asia/Seoul', 'yyyy-MM-dd HH:mm')
        : String(v[j]);
    });
    return o;
  }).reverse(); // 최신 접수가 위로
}

/* ───────── 도우미 ───────── */
function sheet_(type) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var conf = SHEETS[type];
  var sh = ss.getSheetByName(conf.name);
  if (!sh) {
    sh = ss.insertSheet(conf.name);
    sh.appendRow(conf.headers);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, conf.headers.length).setFontWeight('bold');
  }
  return sh;
}

function clean_(s) {
  s = String(s == null ? '' : s).slice(0, 2000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;   // 시트 수식으로 실행되지 않게
}

function notify_(type, d) {
  var to = PropertiesService.getScriptProperties().getProperty('NOTIFY_EMAIL');
  if (!to) return;
  var title = type === 'join' ? '[무료 회원가입] ' + d.name : '[상담 신청] ' + (d.kind || '') + ' · ' + d.name;
  var body = type === 'join'
    ? '새 회원가입이 접수되었습니다.\n\n이름: ' + d.name + '\n연락처: ' + d.phone + '\n이메일: ' + (d.email || '')
    : '새 상담 신청이 접수되었습니다.\n\n이름: ' + d.name + '\n연락처: ' + d.phone + '\n문의 유형: ' + (d.kind || '') + '\n문의 내용:\n' + (d.message || '');
  MailApp.sendEmail(to, title, body + '\n\n관리자 페이지: https://www.adhlife.co.kr/admin/');
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
