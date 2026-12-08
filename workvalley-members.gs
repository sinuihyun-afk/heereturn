/**
 * 워크밸리 앱 회원 명단 받기 (Google Apps Script)
 *
 * 1. 회원 명단으로 쓸 새 Google 시트를 만들고, 메뉴 [확장 프로그램 > Apps Script]를 엽니다.
 * 2. 원래 있던 코드를 모두 지우고 이 파일 내용을 그대로 붙여 넣은 뒤 저장합니다.
 * 3. 아래 TOKEN 값을 원하는 글자로 바꾸고, app.html 의 APP.sheetToken 도 똑같이 맞춥니다.
 * 4. [배포 > 새 배포 > 유형: 웹 앱]
 *      다음 사용자 인증 정보로 실행: 나
 *      액세스 권한이 있는 사용자: 모든 사용자
 *    로 배포하고, 나오는 "웹 앱 URL"(…/exec)을 app.html 의 APP.sheetUrl 에 붙여 넣습니다.
 * 5. 코드를 고친 뒤에는 [배포 > 배포 관리 > 수정 > 버전: 새 버전]으로 다시 배포해야 반영됩니다.
 *
 * 이 시트는 회원 개인정보가 담기므로 링크 공유를 켜지 말고, Google 계정에 2단계 인증을 써 주세요.
 */

const TOKEN = 'workvalley-2026';   // app.html 의 APP.sheetToken 과 같아야 합니다
const SHEET_NAME = '회원명단';
const HEADERS = ['가입일시', '회원번호', '이름(호칭)', '업장 이름', '업종', '지역', '한 줄 소개', '드릴 수 있는 것', '찾는 것',
                 '만14세 이상', '이용약관', '개인정보 수집·이용', '운영정책', '동의 일시', '약관 버전', '최근 수정'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (data.token !== TOKEN) return reply_({ ok: false, error: 'token' });

    const id = String(data.id || '');
    if (!/^m_[0-9a-f]{16}$/.test(id)) return reply_({ ok: false, error: 'id' });

    const sheet = sheet_();
    const ids = sheet.getLastRow() > 1 ? sheet.getRange(2, 2, sheet.getLastRow() - 1, 1).getValues().map(r => r[0]) : [];
    const at = ids.indexOf(id);            // 0부터 · 실제 행 번호는 at + 2

    if (data.action === 'withdraw') {      // 탈퇴: 해당 회원 행을 바로 삭제
      if (at >= 0) sheet.deleteRow(at + 2);
      return reply_({ ok: true });
    }
    if (data.action !== 'join' && data.action !== 'update') return reply_({ ok: false, error: 'action' });

    const p = data.profile || {};
    const a = data.agreed || {};
    if (!clean_(p.name) || !clean_(p.biz) || !a.age || !a.terms || !a.privacy) return reply_({ ok: false, error: 'required' });

    const now = new Date();
    const joinedAt = at >= 0 ? sheet.getRange(at + 2, 1).getValue() : now;
    const row = [joinedAt, id, clean_(p.name), clean_(p.biz), clean_(p.sector), clean_(p.region), clean_(p.intro),
                 clean_(p.offer), clean_(p.want), yes_(a.age), yes_(a.terms), yes_(a.privacy), yes_(a.policy),
                 clean_(a.at), clean_(a.version), now];

    if (at >= 0) sheet.getRange(at + 2, 1, 1, row.length).setValues([row]);
    else sheet.appendRow(row);
    return reply_({ ok: true });
  } catch (err) {
    return reply_({ ok: false, error: 'server' });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/* 주소가 잘 배포됐는지 브라우저로 확인할 때 */
function doGet() {
  return reply_({ ok: true, service: 'workvalley-members' });
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#E8F3FF');
  }
  return sh;
}

/* 글자 수 제한 + 시트 수식 실행 막기 (=, +, -, @ 로 시작하는 값) */
function clean_(v) {
  const s = String(v == null ? '' : v).replace(/[\u0000-\u001F]/g, ' ').trim().slice(0, 120);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
function yes_(v) { return v ? '동의' : ''; }

function reply_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
