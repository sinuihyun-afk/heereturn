/**
 * 워크밸리 스레드 자동 게시
 * - 소식판 시트(「스레드」 탭)의 글을 위에서부터 하나씩 스레드에 올립니다.
 * - 올린 뒤 상태를 '게시됨'으로 바꾸고 게시 시각과 링크를 적어 둡니다.
 * - 올리기 싫은 글은 D열을 '보류'로 바꾸면 건너뜁니다.
 */

const TAB = '스레드';
const API = 'https://graph.threads.net/v1.0';
// 매일 이 시각마다 글을 1개씩 올립니다 (오전 8시 ~ 오후 10시, 매시간 = 하루 15개)
const POST_HOURS = [8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22];
// true: '대기' 글도 위에서부터 자동으로 올립니다 (승인 없이). 직접 검토하고 싶으면 false 로 바꾸세요.
const AUTO_APPROVE = true;
// 글에 넣어도 되는 주소 (이 밖의 주소나 '#'이 들어간 글은 올리지 않고 '보류'로 바꿉니다)
const ALLOWED_LINKS = [
  'https://sinuihyun-afk.github.io/heereturn/samples/',
  'https://sinuihyun-afk.github.io/heereturn/check/',
  'https://sinuihyun-afk.github.io/heereturn/join/',
  'https://sinuihyun-afk.github.io/heereturn/news.html',
  'https://sinuihyun-afk.github.io/heereturn/videos.html'
];
// 이미지는 이 폴더 안의 주소만 허용 (H열에 주소를 적으면 글과 함께 올라가요. 여러 장이면 줄바꿈/쉼표로 구분, 최대 10장)
const IMAGE_BASE = 'https://sinuihyun-afk.github.io/heereturn/threads-img/';
const COL = { date: 1, type: 2, text: 3, status: 4, postedAt: 5, link: 6, memo: 7, image: 8 };

function props_() { return PropertiesService.getScriptProperties(); }
function token_() {
  const t = props_().getProperty('THREADS_TOKEN');
  if (!t) throw new Error('스크립트 속성에 THREADS_TOKEN 이 없습니다.');
  return t;
}

function call_(method, path, params) {
  const url = API + path;
  const opt = { method: method, muteHttpExceptions: true };
  const q = Object.assign({ access_token: token_() }, params || {});
  let full = url;
  if (method === 'get') full += '?' + Object.keys(q).map(function (k) { return k + '=' + encodeURIComponent(q[k]); }).join('&');
  else opt.payload = q;
  const res = UrlFetchApp.fetch(full, opt);
  const body = JSON.parse(res.getContentText() || '{}');
  if (res.getResponseCode() >= 300 || body.error) throw new Error((body.error && body.error.message) || res.getContentText());
  return body;
}

/** 처음 한 번 실행: 계정 확인 + 자동 실행 설정 */
function setup() {
  const secret = props_().getProperty('THREADS_APP_SECRET');
  if (secret) {
    const r = UrlFetchApp.fetch('https://graph.threads.net/access_token?grant_type=th_exchange_token&client_secret=' + encodeURIComponent(secret) + '&access_token=' + encodeURIComponent(token_()), { muteHttpExceptions: true });
    const b = JSON.parse(r.getContentText() || '{}');
    if (b.access_token) props_().setProperty('THREADS_TOKEN', b.access_token);
  }
  const me = call_('get', '/me', { fields: 'id,username' });
  props_().setProperty('THREADS_USER_ID', me.id);
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('postNext').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('refreshToken').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(4).inTimezone('Asia/Seoul').create();
  Logger.log('연결 완료: @' + me.username + ' / 매일 ' + POST_HOURS.join('시, ') + '시에 글 1개씩 게시');
}

/** 글 하나 올리기 (자동 실행) */
function postNext(force) {
  const now = new Date();
  const slot = Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd HH');
  const hour = Number(Utilities.formatDate(now, 'Asia/Seoul', 'H'));
  if (force !== true) {
    if (POST_HOURS.indexOf(hour) < 0) return;
    if (props_().getProperty('LAST_SLOT') === slot) return;
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(TAB);
    const rows = sh.getDataRange().getValues();
    for (let r = 1; r < rows.length; r++) {
      const status = String(rows[r][COL.status - 1]).trim();
      if (!(status === '승인' || (AUTO_APPROVE && status === '대기'))) continue;
      const text = String(rows[r][COL.text - 1]).trim();
      const row = r + 1;
      if (!text) continue;
      const problem = check_(text) || checkImages_(images_(rows[r][COL.image - 1]));
      if (problem) { sh.getRange(row, COL.status).setValue('보류'); sh.getRange(row, COL.memo).setValue(problem); continue; }
      try {
        const uid = props_().getProperty('THREADS_USER_ID') || 'me';
        const images = images_(rows[r][COL.image - 1]);
        const box = container_(uid, text, images);
        const pub = call_('post', '/' + uid + '/threads_publish', { creation_id: box.id });
        const link = permalink_(pub.id);
        mark_(sh, row, '게시됨', link, link ? '' : '링크는 스레드 프로필에서 확인 (글 ID ' + pub.id + ')');
        props_().setProperty('LAST_SLOT', slot);
      } catch (e) {
        mark_(sh, row, '실패', '', String(e.message || e).slice(0, 200));
      }
      return;
    }
  } finally { lock.releaseLock(); }
}

/** H열 값에서 이미지 주소 목록 만들기 */
function images_(v) {
  return String(v || '').split(/[\s,]+/).filter(function (x) { return x; }).slice(0, 10);
}

function checkImages_(list) {
  for (let i = 0; i < list.length; i++) {
    if (list[i].indexOf(IMAGE_BASE) !== 0) return '허용되지 않은 이미지 주소라 올리지 않았어요: ' + list[i];
  }
  return '';
}

/** 글(텍스트/이미지/여러 장) 게시 준비물 만들기. 준비가 끝날 때까지 기다렸다가 돌려줌 */
function container_(uid, text, images) {
  if (images.length === 0) {
    const t = call_('post', '/' + uid + '/threads', { media_type: 'TEXT', text: text });
    Utilities.sleep(5000);
    return t;
  }
  if (images.length === 1) {
    const one = call_('post', '/' + uid + '/threads', { media_type: 'IMAGE', image_url: images[0], text: text });
    waitReady_(one.id);
    return one;
  }
  const kids = images.map(function (u) {
    const k = call_('post', '/' + uid + '/threads', { media_type: 'IMAGE', image_url: u, is_carousel_item: 'true' });
    waitReady_(k.id);
    return k.id;
  });
  const car = call_('post', '/' + uid + '/threads', { media_type: 'CAROUSEL', children: kids.join(','), text: text });
  waitReady_(car.id);
  return car;
}

function waitReady_(id) {
  for (let i = 0; i < 12; i++) {
    Utilities.sleep(4000);
    const r = call_('get', '/' + id, { fields: 'status,error_message' });
    if (r.status === 'FINISHED') return;
    if (r.status === 'ERROR' || r.status === 'EXPIRED') throw new Error('이미지 준비 실패: ' + (r.error_message || r.status));
  }
  throw new Error('이미지 준비 시간 초과');
}

/** 올리기 전에 검사: 문제가 있으면 이유를, 없으면 빈 글자를 돌려줌 */
function check_(text) {
  if (text.length > 500) return '500자를 넘어서 올리지 않았어요';
  if (text.indexOf('#') >= 0) return "'#'이 있어서 올리지 않았어요 (스레드가 해시태그로 바꿔 링크가 깨짐)";
  const urls = text.match(/(https?:\/\/)?[a-z0-9.-]+\.[a-z]{2,}\/[^\s]*/gi) || [];
  for (let i = 0; i < urls.length; i++) {
    let u = urls[i];
    if (u.indexOf('http') !== 0) u = 'https://' + u;
    if (ALLOWED_LINKS.indexOf(u) < 0) return '허용되지 않은 주소라 올리지 않았어요: ' + urls[i];
  }
  return '';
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

/** 이미 올라갔는데 링크 칸이 빈 글들의 링크 채우기 */
function fillMissingLinks() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB);
  const res = call_('get', '/' + (props_().getProperty('THREADS_USER_ID') || 'me') + '/threads', { fields: 'text,permalink', limit: 50 });
  const posts = res.data || [];
  const rows = sh.getDataRange().getValues();
  for (let r = 1; r < rows.length; r++) {
    if (String(rows[r][COL.status - 1]).trim() !== '게시됨' || rows[r][COL.link - 1]) continue;
    const text = String(rows[r][COL.text - 1]).trim();
    for (let i = 0; i < posts.length; i++) {
      if (String(posts[i].text || '').trim() === text && posts[i].permalink) {
        sh.getRange(r + 1, COL.link).setValue(posts[i].permalink);
        sh.getRange(r + 1, COL.memo).setValue('');
        break;
      }
    }
  }
}

function mark_(sh, row, status, link, memo) {
  sh.getRange(row, COL.status).setValue(status);
  sh.getRange(row, COL.postedAt).setValue(Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'));
  if (link) sh.getRange(row, COL.link).setValue(link);
  if (memo) sh.getRange(row, COL.memo).setValue(memo);
}

/** 장기 토큰(60일) 자동 연장 - 매주 월요일 새벽 */
function refreshToken() {
  const res = UrlFetchApp.fetch('https://graph.threads.net/refresh_access_token?grant_type=th_refresh_token&access_token=' + encodeURIComponent(token_()), { muteHttpExceptions: true });
  const body = JSON.parse(res.getContentText() || '{}');
  if (body.access_token) props_().setProperty('THREADS_TOKEN', body.access_token);
  else Logger.log('토큰 연장 실패: ' + res.getContentText());
}

/** 지금 바로 하나 올려 보기 (시험용) */
function testPostNow() { postNext(true); }
