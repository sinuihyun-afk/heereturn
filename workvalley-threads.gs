/**
 * 워크밸리 스레드 자동 게시
 * - 소식판 시트(「스레드」 탭)에서 상태가 '승인'인 글을 위에서부터 하나씩 스레드에 올립니다.
 * - 올린 뒤 상태를 '게시됨'으로 바꾸고 게시 시각과 링크를 적어 둡니다.
 *
 * 처음 한 번만 할 일
 * 1) 프로젝트 설정(톱니바퀴) → 스크립트 속성에 두 개 추가
 *    THREADS_TOKEN      : 메타 개발자 화면에서 만든 스레드 액세스 토큰
 *    THREADS_APP_SECRET : 메타 앱의 「Threads 앱 시크릿 코드」 (토큰을 60일짜리로 바꿀 때 한 번 씀)
 * 2) 위 함수 선택 칸에서 setup 을 골라 실행 → 권한 허용
 *    (계정 확인 + 자동 게시 + 토큰 자동 연장이 한 번에 설정됩니다)
 */

const TAB = '스레드';
const API = 'https://graph.threads.net/v1.0';
// 매일 이 시각마다 승인된 글을 1개씩 올립니다 (오전 8시 ~ 오후 10시, 매시간 = 하루 15개)
// 줄이고 싶으면 숫자만 지우면 됩니다. 예: [8, 10, 12, 14, 16, 18, 20, 22]
const POST_HOURS = [8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22];
const COL = { date: 1, type: 2, text: 3, status: 4, postedAt: 5, link: 6, memo: 7 };

function props_() { return PropertiesService.getScriptProperties(); }
function token_() {
  const t = props_().getProperty('THREADS_TOKEN');
  if (!t) throw new Error('스크립트 속성에 THREADS_TOKEN 이 없습니다.');
  return t;
}

function call_(method, path, params) {
  const url = API + path;
  const opt = { method, muteHttpExceptions: true };
  const q = Object.assign({ access_token: token_() }, params || {});
  let full = url;
  if (method === 'get') full += '?' + Object.keys(q).map(k => k + '=' + encodeURIComponent(q[k])).join('&');
  else opt.payload = q;
  const res = UrlFetchApp.fetch(full, opt);
  const body = JSON.parse(res.getContentText() || '{}');
  if (res.getResponseCode() >= 300 || body.error) throw new Error((body.error && body.error.message) || res.getContentText());
  return body;
}

/** 처음 한 번 실행: 계정 확인 + 자동 실행 설정 */
function setup() {
  const secret = props_().getProperty('THREADS_APP_SECRET');
  if (secret) {   // 1시간짜리 토큰이면 60일짜리로 교환 (이미 60일짜리면 그대로 둠)
    const r = UrlFetchApp.fetch('https://graph.threads.net/access_token?grant_type=th_exchange_token&client_secret=' + encodeURIComponent(secret) + '&access_token=' + encodeURIComponent(token_()), { muteHttpExceptions: true });
    const b = JSON.parse(r.getContentText() || '{}');
    if (b.access_token) props_().setProperty('THREADS_TOKEN', b.access_token);
  }
  const me = call_('get', '/me', { fields: 'id,username' });
  props_().setProperty('THREADS_USER_ID', me.id);
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('postNext').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('refreshToken').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(4).inTimezone('Asia/Seoul').create();
  Logger.log('연결 완료: @' + me.username + ' / 매일 ' + POST_HOURS.join('시, ') + '시에 승인된 글 1개씩 게시');
}

/** 승인된 글 하나 올리기 (자동 실행) */
function postNext(force) {
  const now = new Date();
  const slot = Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd HH');
  const hour = Number(Utilities.formatDate(now, 'Asia/Seoul', 'H'));
  if (force !== true) {
    if (POST_HOURS.indexOf(hour) < 0) return;                 // 정해진 시각이 아니면 쉼
    if (props_().getProperty('LAST_SLOT') === slot) return;   // 이 시각에 이미 올렸으면 쉼
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(TAB);
    const rows = sh.getDataRange().getValues();
    for (let r = 1; r < rows.length; r++) {
      if (String(rows[r][COL.status - 1]).trim() !== '승인') continue;
      const text = String(rows[r][COL.text - 1]).trim();
      const row = r + 1;
      if (!text) continue;
      if (text.length > 500) { mark_(sh, row, '실패', '', '500자를 넘어서 올리지 않았어요'); return; }
      try {
        const uid = props_().getProperty('THREADS_USER_ID') || 'me';
        const box = call_('post', '/' + uid + '/threads', { media_type: 'TEXT', text });
        Utilities.sleep(5000);
        const pub = call_('post', '/' + uid + '/threads_publish', { creation_id: box.id });
        const link = permalink_(pub.id);
        mark_(sh, row, '게시됨', link, link ? '' : '링크는 스레드 프로필에서 확인 (글 ID ' + pub.id + ')');
        props_().setProperty('LAST_SLOT', slot);
      } catch (e) {
        mark_(sh, row, '실패', '', String(e.message || e).slice(0, 200));
      }
      return; // 한 번에 하나만
    }
  } finally { lock.releaseLock(); }
}

/** 올라간 글의 주소 가져오기 (바로 안 나오면 몇 초 기다렸다 다시) */
function permalink_(id) {
  for (let i = 0; i < 4; i++) {
    try {
      const r = call_('get', '/' + id, { fields: 'permalink' });
      if (r.permalink) return r.permalink;
    } catch (e) { Logger.log('링크 가져오기 재시도: ' + (e.message || e)); }
    Utilities.sleep(3000);
  }
  return '';
}

/** 이미 올라갔는데 링크 칸이 빈 글들의 링크 채우기 (한 번 실행) */
function fillMissingLinks() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB);
  const posts = call_('get', '/' + (props_().getProperty('THREADS_USER_ID') || 'me') + '/threads', { fields: 'text,permalink', limit: 50 }).data || [];
  const rows = sh.getDataRange().getValues();
  for (let r = 1; r < rows.length; r++) {
    if (String(rows[r][COL.status - 1]).trim() !== '게시됨' || rows[r][COL.link - 1]) continue;
    const text = String(rows[r][COL.text - 1]).trim();
    const hit = posts.find(p => String(p.text || '').trim() === text);
    if (hit && hit.permalink) { sh.getRange(r + 1, COL.link).setValue(hit.permalink); sh.getRange(r + 1, COL.memo).setValue(''); }
  }
}

function mark_(sh, row, status, link, memo) {
  sh.getRange(row, COL.status).setValue(status);
  sh.getRange(row, COL.postedAt).setValue(Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'));
  if (link) sh.getRange(row, COL.link).setValue(link);
  if (memo) sh.getRange(row, COL.memo).setValue(memo);
}

/** 장기 토큰(60일) 자동 연장 — 매주 월요일 새벽 */
function refreshToken() {
  const res = UrlFetchApp.fetch('https://graph.threads.net/refresh_access_token?grant_type=th_refresh_token&access_token=' + encodeURIComponent(token_()), { muteHttpExceptions: true });
  const body = JSON.parse(res.getContentText() || '{}');
  if (body.access_token) props_().setProperty('THREADS_TOKEN', body.access_token);
  else Logger.log('토큰 연장 실패: ' + res.getContentText());
}

/** 지금 바로 하나 올려 보기 (시험용, 시각과 상관없이 동작) */
function testPostNow() { postNext(true); }
