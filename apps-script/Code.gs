/**
 * 설천중학교 O/X 문제 — 구글 시트 백엔드
 *
 * 쓰는 법
 * 1. 새 구글 시트를 만들고 [확장 프로그램] → [Apps Script]를 눌러요.
 * 2. 이 코드를 통째로 붙여 넣고, 아래 SECRET_KEY 글을 나만 아는 글로 바꿔요.
 * 3. [배포] → [새 배포] → 유형 '웹 앱'
 *      - 실행 사용자: 나
 *      - 액세스 권한: 모든 사용자
 *    로 배포하고, 나오는 웹앱 주소(…/exec)를 복사해요.
 *    처음 배포할 때 '액세스 승인' 창이 뜨면 내 계정을 고르고 [고급] → [이동] → [허용]을 눌러요.
 *    코드를 고친 뒤에는 [배포] → [배포 관리] → 연필 → 버전 '새 버전' → [배포]를 해야 바뀐 코드가 돌아가요.
 *    웹앱 주소를 브라우저에 열어 "배포 성공!" 글이 보이면 준비 끝이에요.
 * 4. 게임의 [교사 메뉴 → 설정 → 구글 시트 연결]에 주소와 비밀 열쇠를 넣고 [연결하고 시험하기]를 눌러요.
 *
 * 시트 탭
 *  - 내문제 : 종류 · 단원 · 문제 · 보기1~4 · 정답 · 해설 · 저장 시각  (시트에서 직접 고쳐도 돼요)
 *  - 결과   : 문제마다 학생 한 명이 한 줄 (시각 · 방 · 판 · 문제 번호 · 종류 · 문제 · 정답 · 이름 · 고른 답 · 결과)
 */
const SECRET_KEY = '여기에-비밀-열쇠를-적으세요';

const BANK_SHEET = '내문제';
const RESULT_SHEET = '결과';
const BANK_HEAD = ['종류', '단원', '문제', '보기1', '보기2', '보기3', '보기4', '정답', '해설', '저장 시각'];
const RESULT_HEAD = ['시각', '방', '판', '문제 번호', '종류', '문제', '정답', '이름', '고른 답', '결과'];
const LABEL = {O: 'O', X: 'X', '1': '①', '2': '②', '3': '③', '4': '④'};

// 웹앱 주소를 브라우저에 그대로 열어 보면 이 글이 보여야 배포가 잘 된 거예요
function doGet() {
  return out_({ok: true, name: book_().getName(), msg: 'O/X 문제 백엔드가 켜져 있어요. 이 글이 보이면 배포 성공!'});
}

// 시트에서 연 Apps Script면 그 시트를, 따로 만든 Apps Script면 새 시트를 한 번 만들어 계속 써요
function book_() {
  const active = SpreadsheetApp.getActive();
  if (active) return active;
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('BOOK_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const ss = SpreadsheetApp.create('설천중학교 O/X 문제 기록');
  props.setProperty('BOOK_ID', ss.getId());
  return ss;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!SECRET_KEY || req.key !== SECRET_KEY) return out_({ok: false, error: '비밀 열쇠가 맞지 않아요. Code.gs 맨 위 SECRET_KEY 글과 똑같이 넣고, 코드를 고쳤다면 새 버전으로 다시 배포해 주세요'});
    lock.waitLock(10000);
    switch (req.action) {
      case 'ping': return out_({ok: true, name: book_().getName(),
        bank: Math.max(0, sheet_(BANK_SHEET, BANK_HEAD).getLastRow() - 1),
        results: Math.max(0, sheet_(RESULT_SHEET, RESULT_HEAD).getLastRow() - 1)});
      case 'bankList': return out_({ok: true, bank: bankList_()});
      case 'bankSave': return out_({ok: true, count: bankSave_(req.bank || [])});
      case 'resultAdd': return out_({ok: true, count: resultAdd_(req.room, req.result)});
      default: return out_({ok: false, error: '모르는 요청이에요: ' + req.action});
    }
  } catch (err) {
    return out_({ok: false, error: String(err && err.message || err)});
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_(name, head) {
  const ss = book_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#fde68a');
    sh.setFrozenRows(1);
  }
  return sh;
}

// 수식으로 읽히지 않게 맨 앞이 = + - @ 이면 작은따옴표를 붙여요
function safe_(v) {
  v = String(v == null ? '' : v);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function bankList_() {
  const sh = sheet_(BANK_SHEET, BANK_HEAD);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, BANK_HEAD.length).getDisplayValues().map(function (r) {
    const q = String(r[2]).trim();
    if (!q) return null;
    const isMc = /4|지선다|mc/i.test(r[0]);
    const u = String(r[1]).trim(), e = String(r[8]).trim();
    let a = String(r[7]).trim();
    if (isMc) {
      a = a.replace(/①/, '1').replace(/②/, '2').replace(/③/, '3').replace(/④/, '4').replace(/[^1-4]/g, '');
      const o = [r[3], r[4], r[5], r[6]].map(function (x) { return String(x).trim(); });
      if (!/^[1-4]$/.test(a) || o.some(function (x) { return !x; })) return null;
      return {t: 'mc', q: q, o: o, a: a, e: e, u: u};
    }
    return {q: q, a: a.toUpperCase() === 'X' ? 'X' : 'O', e: e, u: u};
  }).filter(Boolean);
}

function bankSave_(bank) {
  const sh = sheet_(BANK_SHEET, BANK_HEAD);
  const now = new Date();
  const rows = bank.filter(function (it) { return it && it.q; }).map(function (it) {
    const mc = it.t === 'mc', o = mc ? (it.o || []) : [];
    return [mc ? '4지선다' : 'O/X', safe_(it.u), safe_(it.q), safe_(o[0]), safe_(o[1]), safe_(o[2]), safe_(o[3]),
      mc ? String(it.a) : String(it.a).toUpperCase(), safe_(it.e), now];
  });
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, BANK_HEAD.length).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, BANK_HEAD.length).setValues(rows);
  return rows.length;
}

function resultAdd_(room, r) {
  if (!r || !r.rows) return 0;
  const sh = sheet_(RESULT_SHEET, RESULT_HEAD);
  const when = new Date(r.at || Date.now());
  const q = r.t === 'mc' ? r.q + ' [' + (r.opts || []).map(function (o, i) { return (i + 1) + ') ' + o; }).join(' ') + ']' : r.q;
  const rows = Object.keys(r.rows).map(function (name) {
    const x = r.rows[name];
    return [when, safe_(room), r.game, r.round, r.t === 'mc' ? '4지선다' : 'O/X', safe_(q), LABEL[r.answer] || r.answer,
      safe_(name), LABEL[x.pick] || x.pick || '', x.res];
  });
  if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, RESULT_HEAD.length).setValues(rows);
  return rows.length;
}
