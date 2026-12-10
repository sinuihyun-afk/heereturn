/**
 * 워크밸리 앱 회원 명단 받기 (Google Apps Script) · 5판: 회원가입 / 로그인 / 공개 업장 카드 / 가게 주소(지도) / 간편 업장 등록
 *
 * 처음 설치
 *  1. 회원 명단 Google 시트에서 [확장 프로그램 > Apps Script]를 엽니다.
 *  2. 원래 있던 코드를 모두 지우고 이 파일 내용을 그대로 붙여 넣은 뒤 저장합니다.
 *  3. [배포 > 새 배포 > 유형: 웹 앱] · 실행: 나 · 액세스: 모든 사용자 로 배포합니다.
 *  4. 나오는 웹 앱 URL(…/exec)을 app.html 의 APP.sheetUrl 에 붙여 넣습니다.
 *
 * 이미 배포한 뒤 이 코드로 바꿀 때 (주소는 그대로 유지)
 *  [배포 > 배포 관리 > 연필(수정) > 버전: 새 버전 > 배포]
 *  ※ "새 배포"를 누르면 주소가 바뀌니 꼭 "배포 관리"에서 새 버전으로 올려 주세요.
 *
 * 이 시트는 회원 개인정보가 담기므로 링크 공유를 켜지 말고, Google 계정에 2단계 인증을 써 주세요.
 *
 * 3판에서 바뀐 점
 *  - 「카드 공개」 칸이 R열에 생깁니다. 회원이 앱에서 공개를 고른 경우에만 '공개'가 적혀요.
 *  - 앱이 …/exec?action=cards 로 공개를 고른 회원의 업장 카드만 받아 갑니다.
 *    (업장 이름 · 업종 · 지역 · 소개 · 드릴 수 있는 것 · 찾는 것만. 이름 · 회원번호 · 비밀번호는 내보내지 않아요)
 *  - 운영진이 시트에서 '공개' 글자를 지우면 그 카드는 5분 안에 앱에서 사라져요.
 *
 * 4판에서 바뀐 점
 *  - 「가게 주소」 칸이 S열에 생깁니다 (선택 입력). 카드 공개를 고른 회원의 주소만 앱 지도에 표시돼요.
 *
 * 5판에서 바뀐 점
 *  - 가입 없이 상호 · 업종 · 지역 · 주소만 넣는 「간편 업장 등록」을 받습니다. T열 「등록 방식」에 '간편 등록'으로 표시돼요.
 *  - 간편 등록을 바로 지도에 띄울지는 아래 QUICK_STATUS 로 정해요.
 *      '공개' = 등록 즉시 앱에 표시 (지금 설정)   ·   '대기' = 운영진이 R열을 '공개'로 바꿔야 표시
 *  - 이상한 등록은 R열의 '공개'를 지우면 5분 안에 앱에서 내려가요.
 */

const QUICK_STATUS = '공개';      // 간편 업장 등록을 '공개'(바로 표시) 또는 '대기'(운영진 확인 후 표시)
const QUICK_LIMIT = 40;           // 10분 동안 받을 수 있는 간편 등록 최대 건수 (장난 등록 막기)
const TOKEN = 'workvalley-2026';   // app.html 의 APP.sheetToken 과 같아야 합니다
const SHEET_NAME = '회원명단';
const HEADERS = ['가입일시', '회원번호', '이름(호칭)', '업장 이름', '업종', '지역', '한 줄 소개', '드릴 수 있는 것', '찾는 것',
                 '만14세 이상', '이용약관', '개인정보 수집·이용', '운영정책', '동의 일시', '약관 버전', '최근 수정', '인증 키(암호화)', '카드 공개', '가게 주소', '등록 방식'];
const COL = { joined: 1, id: 2, name: 3, biz: 4, sector: 5, region: 6, intro: 7, offer: 8, want: 9, agreedAt: 14, version: 15, key: 17, share: 18, addr: 19, kind: 20 };
const CARDS_CACHE = 'cards_v5';
const CARDS_MAX = 500;
const MAX_FAIL = 5;          // 간편 비밀번호 연속 실패 허용 횟수
const LOCK_SEC = 600;        // 잠금 시간(초)

function doPost(e) {
  let data = {};
  try { data = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { return reply_({ ok: false, error: 'bad' }); }
  if (data.token !== TOKEN) return reply_({ ok: false, error: 'token' });
  if (data.action === 'login') return login_(data);

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const id = String(data.id || '');
    if (!/^m_[0-9a-f]{16}$/.test(id)) return reply_({ ok: false, error: 'id' });
    const key = String(data.key || '');
    const sheet = sheet_();
    const rows = values_(sheet);
    const at = rows.findIndex(r => r[COL.id - 1] === id);     // 0부터 · 실제 행 번호는 at + 2
    const stored = at >= 0 ? String(rows[at][COL.key - 1] || '') : '';
    const keyOk = !stored || stored === key;                  // 인증 키가 있는 회원은 키가 맞아야 함

    if (data.action === 'withdraw') {                          // 탈퇴: 해당 회원 행을 바로 삭제
      if (at >= 0) { if (!keyOk) return reply_({ ok: false, error: 'auth' }); sheet.deleteRow(at + 2); clearCards_(); }
      return reply_({ ok: true });
    }
    if (data.action === 'quick') return quick_(data, sheet, rows, at, keyOk, key, stored);
    if (data.action !== 'join' && data.action !== 'update') return reply_({ ok: false, error: 'action' });
    if (at >= 0 && !keyOk) return reply_({ ok: false, error: 'auth' });

    const p = data.profile || {};
    const a = data.agreed || {};
    if (!clean_(p.name) || !clean_(p.biz) || !a.age || !a.terms || !a.privacy) return reply_({ ok: false, error: 'required' });
    if (key && !/^[0-9a-f]{64}$/.test(key)) return reply_({ ok: false, error: 'key' });
    const nextKey = /^[0-9a-f]{64}$/.test(String(data.newKey || '')) ? String(data.newKey) : '';   // 간편 등록 → 정식 가입으로 바꿀 때 새 인증 키

    const now = new Date();
    const row = [at >= 0 ? rows[at][COL.joined - 1] : now, id, clean_(p.name), clean_(p.biz), clean_(p.sector), clean_(p.region), clean_(p.intro),
                 clean_(p.offer), clean_(p.want), yes_(a.age), yes_(a.terms), yes_(a.privacy), yes_(a.policy),
                 clean_(a.at), clean_(a.version), now, nextKey || stored || key, p.share === true ? '공개' : '', clean_(p.address), '회원가입'];
    if (at >= 0) sheet.getRange(at + 2, 1, 1, row.length).setValues([row]);
    else sheet.appendRow(row);
    clearCards_();
    return reply_({ ok: true });
  } catch (err) {
    return reply_({ ok: false, error: 'server' });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/* 간편 업장 등록: 이름 · 비밀번호 없이 업장 정보만 받아 바로 공개(또는 대기)합니다.
   같은 휴대폰에서 고치거나 내릴 수 있도록 앱이 만든 인증 키를 함께 저장해요. */
function quick_(data, sheet, rows, at, keyOk, key, stored) {
  const p = data.profile || {}, a = data.agreed || {};
  if (at >= 0 && !keyOk) return reply_({ ok: false, error: 'auth' });
  if (at >= 0 && String(rows[at][COL.kind - 1] || '') === '회원가입') return reply_({ ok: false, error: 'member' });
  if (!clean_(p.biz) || !clean_(p.region) || !a.card || !a.age) return reply_({ ok: false, error: 'required' });
  if (!/^[0-9a-f]{64}$/.test(key)) return reply_({ ok: false, error: 'key' });
  if (at < 0) {
    const cache = CacheService.getScriptCache();
    const n = Number(cache.get('quick_count') || 0);
    if (n >= QUICK_LIMIT) return reply_({ ok: false, error: 'busy' });
    cache.put('quick_count', String(n + 1), 600);
  }
  const now = new Date();
  const status = at >= 0 ? String(rows[at][COL.share - 1] || '') : QUICK_STATUS;   // 운영진이 바꾼 상태(지운 경우 포함)는 그대로 유지
  const row = [at >= 0 ? rows[at][COL.joined - 1] : now, String(data.id), '', clean_(p.biz), clean_(p.sector), clean_(p.region), clean_(p.intro),
               clean_(p.offer), clean_(p.want), yes_(a.age), '', '', '', clean_(a.at), '간편등록 ' + clean_(a.version), now, stored || key,
               status, clean_(p.address), '간편 등록'];
  if (at >= 0) sheet.getRange(at + 2, 1, 1, row.length).setValues([row]);
  else sheet.appendRow(row);
  clearCards_();
  return reply_({ ok: true, status: status });
}

/* 로그인: 이름 + 업장 이름으로 찾고, 간편 비밀번호로 확인 */
function login_(data) {
  const name = norm_(data.name), biz = norm_(data.biz), pin = String(data.pin || '');
  if (!name || !biz || !/^\d{4,6}$/.test(pin)) return reply_({ ok: false, error: 'notfound' });
  const cache = CacheService.getScriptCache();
  const failKey = 'fail_' + Utilities.base64EncodeWebSafe(name + '|' + biz).slice(0, 200);
  const fails = Number(cache.get(failKey) || 0);
  if (fails >= MAX_FAIL) return reply_({ ok: false, error: 'locked' });

  const rows = values_(sheet_());
  const found = rows.filter(r => norm_(r[COL.name - 1]) === name && norm_(r[COL.biz - 1]) === biz);
  if (!found.length) return reply_({ ok: false, error: 'notfound' });
  const withKey = found.filter(r => String(r[COL.key - 1] || ''));
  if (!withKey.length) return reply_({ ok: false, error: 'nokey' });

  const hit = withKey.find(r => sha256_(r[COL.id - 1] + ':' + pin) === String(r[COL.key - 1]));
  if (!hit) {
    cache.put(failKey, String(fails + 1), LOCK_SEC);
    return reply_({ ok: false, error: fails + 1 >= MAX_FAIL ? 'locked' : 'wrong' });
  }
  cache.remove(failKey);
  const g = (c) => String(hit[c - 1] == null ? '' : hit[c - 1]).replace(/^'/, '');
  return reply_({ ok: true, id: g(COL.id), agreedAt: g(COL.agreedAt), version: g(COL.version),
    profile: { name: g(COL.name), biz: g(COL.biz), sector: g(COL.sector), region: g(COL.region), intro: g(COL.intro), offer: g(COL.offer), want: g(COL.want), share: g(COL.share) === '공개', address: g(COL.addr) } });
}

/* 주소 확인 + 공개 업장 카드 내려주기 (…/exec?action=cards) */
function doGet(e) {
  const action = e && e.parameter && e.parameter.action;
  if (action === 'cards') return cards_();
  return reply_({ ok: true, service: 'workvalley-members', version: 5 });
}

/* 카드 공개를 고른 회원의 업장 카드만 내보냅니다. 이름 · 회원번호 · 인증 키는 절대 넣지 않아요. */
function cards_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get(CARDS_CACHE);
  if (hit) return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON);
  const g = (r, c) => String(r[c - 1] == null ? '' : r[c - 1]).replace(/^'/, '');
  const cards = values_(sheet_())
    .filter(r => g(r, COL.share) === '공개' && g(r, COL.biz))
    .sort((a, b) => new Date(b[COL.joined - 1]) - new Date(a[COL.joined - 1]))
    .slice(0, CARDS_MAX)
    .map(r => ({ pid: sha256_('card:' + g(r, COL.id)).slice(0, 16), biz: g(r, COL.biz), sector: g(r, COL.sector), region: g(r, COL.region),
                 intro: g(r, COL.intro), offer: g(r, COL.offer), want: g(r, COL.want), address: g(r, COL.addr) }));
  const out = JSON.stringify({ ok: true, at: new Date().toISOString(), cards: cards });
  try { cache.put(CARDS_CACHE, out, 300); } catch (err) {}
  return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON);
}
function clearCards_() { try { CacheService.getScriptCache().remove(CARDS_CACHE); } catch (e) {} }

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) sh.appendRow(HEADERS);
  if (sh.getRange(1, COL.kind).getValue() !== HEADERS[COL.kind - 1]) sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#E8F3FF');
  return sh;
}
function values_(sh) {
  const n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, HEADERS.length).getValues() : [];
}

/* 글자 수 제한 + 시트 수식 실행 막기 (=, +, -, @ 로 시작하는 값) */
function clean_(v) {
  const s = String(v == null ? '' : v).replace(/[\u0000-\u001F]/g, ' ').trim().slice(0, 120);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
function norm_(v) { return String(v == null ? '' : v).replace(/^'/, '').replace(/\s+/g, '').toLowerCase().slice(0, 120); }
function yes_(v) { return v ? '동의' : ''; }
function sha256_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8)
    .map(b => ((b + 256) % 256).toString(16).padStart(2, '0')).join('');
}

function reply_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
