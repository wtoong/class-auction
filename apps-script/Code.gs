/**
 * 🔨 우리 반 비공개 경매 — Google Apps Script
 * ------------------------------------------------------------------
 * 설치: 구글 시트 → 확장 프로그램 → Apps Script 에
 *       이 파일(Code.gs)과 Index.html 을 붙여 넣고,
 *       시트 메뉴 [🔨 경매 → ① 처음 설정하기] 를 실행하세요.
 *
 * 경매 규칙
 *  ■ 상품 1개
 *    - 가장 높은 금액을 쓴 사람이 낙찰, 값은 2등 금액 (혼자면 최소 가격)
 *    - 1등이 동점이면 동점자끼리 한 번 더 비공개 입찰 (최소 = 동점 금액)
 *      · 재입찰을 안 낸 사람은 처음 금액 그대로로 봄
 *      · 재입찰도 동점이면 가위바위보 (선생님이 승자 선택), 값은 그 금액
 *  ■ 같은 상품 N개
 *    - 상위 N명 낙찰, 모두 (N+1)등 금액. 입찰자가 N명 이하면 모두 최소 가격
 *    - 경계에서 동점이면 재입찰 없이 바로 가위바위보, 값은 그 동점 금액
 *  ■ 공통
 *    - 입찰 금액은 최소 가격 이상, 내 잔액 이하. 상품마다 한 번만 낼 수 있음
 *    - 결과는 선생님이 [확정] 할 때 잔액에서 빠짐. 아이들에게는 낙찰자·낙찰가만 공개
 */

var SH = { SET: '설정', STU: '학생', ITEM: '상품', BID: '입찰기록', RES: '낙찰결과' };
var S_NONE = '미등록', S_PEND = '확인대기', S_OK = '승인';
var I_WAIT = '대기', I_BID = '입찰중', I_REV = '결과확인중', I_DONE = '낙찰', I_FAIL = '유찰', I_OFF = '비활성';
var CLASS_SIZE = 26;
var GRACE_MS = 1500;   // 마감 직전에 보낸 쪽지가 전송 중일 때만 받아 주는 여유
var CACHE_SEC = 20;
var STU_MAX_FAIL = 5, STU_LOCK_SEC = 300;   // 학생: PIN 5번 틀리면 5분 잠김
var T_MAX_FAIL = 10, T_LOCK_SEC = 600;      // 선생님: 비밀번호 10번 틀리면 10분 잠김

/* =====================================================================
 * 시트 메뉴
 * ===================================================================== */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('🔨 경매')
    .addItem('① 처음 설정하기', 'setupSheets')
    .addItem('웹 주소 보기', 'showUrls')
    .addItem('빈 PIN 채우기', 'fillPins')
    .addItem('사진 올리기 권한 허용 (처음 한 번)', 'allowPhotoUpload')
    .addSeparator()
    .addItem('새 경매 준비 (기록 보관 후 비우기)', 'newAuction')
    .addToUi();
  try { applyStudentHints_(); } catch (e) {}
  try { ensureItemPhotoHeader_(); } catch (e) {}
}

/** [상품] 탭 F열에 '사진' 머리글이 없으면 붙임 (예전에 만든 시트용) */
function ensureItemPhotoHeader_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.ITEM);
  if (!sh) return;
  var f1 = sh.getRange(1, 6);
  if (String(f1.getValue()).trim() === '') {
    f1.setValue('사진');
    f1.setFontWeight('bold');
    f1.setBackground('#fff3c4');
  }
  f1.setNote('선택. 선생님 화면의 [📷 사진] 버튼으로 올리면 자동으로 채워져요.\n직접 적을 때는 https:// 로 시작하는 사진 주소나, GitHub images 폴더에 올린 파일 이름(예: hand-cream.jpg)을 적어요.');
}

/** 메뉴에서 한 번 실행하면 사진을 구글 드라이브에 저장할 권한을 허용하게 됨 */
function allowPhotoUpload() {
  photoFolder_();
  SpreadsheetApp.getUi().alert('사진 올리기 준비 완료! 이제 선생님 화면에서 [📷 사진]을 쓸 수 있어요.\n(Apps Script에서 [배포 → 배포 관리 → 새 버전]도 꼭 해 주세요)');
}
/** 사진을 드라이브에 저장하고 화면에 쓸 주소를 돌려줌 */
function savePhoto_(name, dataUrl) {
  var m = /^data:image\/(jpeg|png|webp);base64,(.+)$/.exec(String(dataUrl || ''));
  if (!m) throw new Error('사진 파일만 올릴 수 있어요.');
  if (m[2].length > 4000000) throw new Error('사진이 너무 커요.');
  var blob = Utilities.newBlob(Utilities.base64Decode(m[2]), 'image/' + m[1], name + '.' + (m[1] === 'jpeg' ? 'jpg' : m[1]));
  var file;
  try { file = photoFolder_().createFile(blob); }
  catch (e) { throw new Error('사진 저장 권한이 없어요. 시트 메뉴 [🔨 경매 → 사진 올리기 권한 허용]을 먼저 눌러 주세요.'); }
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); }
  catch (e) { throw new Error('사진을 공개 링크로 바꾸지 못했어요. 학교 계정이면 개인 Gmail 계정으로 써 주세요.'); }
  return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1000';
}
/** 상품 입력값 확인. selfId = 수정 중인 상품 (이름 중복 검사에서 제외) */
function checkItemInput_(a, selfId) {
  var name = String(a.name || '').replace(/\s+/g, ' ').trim().replace(/^[='+]+/, '').trim();
  if (!name) throw new Error('상품 이름을 적어 주세요.');
  if (name.length > 40) throw new Error('상품 이름은 40자까지 적을 수 있어요.');
  var count = parseAmount_(a.count), min = parseAmount_(a.min);
  if (count < 1 || count > 100) throw new Error('개수는 1~100 사이로 적어 주세요.');
  var dup = readItems_().some(function (x) {
    return x.id !== selfId && x.name === name && (x.status === I_WAIT || x.status === I_OFF);
  });
  if (dup) throw new Error('같은 이름의 상품이 이미 있어요. 목록을 확인해 주세요.');
  return { name: name, count: count, min: min };
}
function photoFolder_() {
  var name = '우리 반 경매 사진';
  var it = DriveApp.getFoldersByName(name);
  return it.hasNext() ? it.next() : DriveApp.createFolder(name);
}

/** [학생] 탭: 이름이 필수라는 걸 머리글·메모·색으로 보여 줌 */
function applyStudentHints_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.STU);
  if (!sh) return;
  var b1 = sh.getRange(1, 2);
  b1.setValue('이름 (필수)');
  b1.setNote('이름을 적은 번호만 경매에 들어올 수 있어요.\n안 쓰는 번호는 줄을 지우거나 비워 두세요.');
  sh.getRange(1, 3).setNote('학생이 들어올 때 쓰는 숫자 4개예요. 비우고 [🔨 경매 → 빈 PIN 채우기]를 누르면 새로 만들어져요.');
  var rng = sh.getRange('B2:B300');
  var rule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND($A2<>"",TRIM($B2)="")')
    .setBackground('#ffd8a8')
    .setRanges([rng])
    .build();
  var others = sh.getConditionalFormatRules().filter(function (r) {
    return !r.getRanges().some(function (x) { return x.getA1Notation() === 'B2:B300'; });
  });
  sh.setConditionalFormatRules(others.concat([rule]));
}

/** 선생님이 시트를 직접 고치면 화면에 바로 반영되도록 캐시를 비움 */
function onEdit() { clearCache_(); }

function setupSheets() {
  var ss = SpreadsheetApp.getActive();
  var ui = SpreadsheetApp.getUi();

  var set = ensureSheet_(ss, SH.SET, ['항목', '값', '설명']);
  if (set.getLastRow() < 2) {
    var res = ui.prompt('선생님 비밀번호 정하기',
      '선생님 화면에 들어갈 때 쓸 비밀번호를 적어 주세요.\n(나중에 [설정] 탭에서 바꿀 수 있어요)', ui.ButtonSet.OK);
    var pw = String(res.getResponseText() || '').trim() || '1234';
    set.getRange(2, 1, 3, 3).setValues([
      ['선생님 비밀번호', pw, '선생님 화면 입장용'],
      ['화폐 단위', '원', '예: 원, 냥, 코인'],
      ['기본 입찰 시간(초)', 90, '상품 하나에 쪽지를 내는 시간']
    ]);
  }

  var stu = ensureSheet_(ss, SH.STU, ['번호', '이름', 'PIN', '신고 금액', '잔액', '상태']);
  stu.getRange(2, 3, 200, 1).setNumberFormat('@');
  if (stu.getLastRow() < 2) {
    var used = {}, rows = [];
    for (var i = 1; i <= CLASS_SIZE; i++) rows.push([i, '', newPin_(used), '', 0, S_NONE]);
    stu.getRange(2, 1, rows.length, 6).setValues(rows);
  }

  var item = ensureSheet_(ss, SH.ITEM, ['상품명', '개수', '최소 가격', '상태', '결과', '사진']);
  if (item.getLastRow() < 2) {
    item.getRange(2, 1, 2, 5).setValues([
      ['연필 세트', 3, 30, I_WAIT, ''],
      ['간식 쿠폰', 1, 50, I_WAIT, '']
    ]);
  }
  ensureItemPhotoHeader_();

  applyStudentHints_();
  ensureSheet_(ss, SH.BID, ['시각', '상품행', '상품명', '라운드', '학생번호', '이름', '금액']);
  ensureSheet_(ss, SH.RES, ['시각', '상품행', '상품명', '학생번호', '이름', '낙찰가', '지불 완료']);

  ['Sheet1', '시트1'].forEach(function (n) {
    var s = ss.getSheetByName(n);
    if (s && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
  });

  if (!PropertiesService.getScriptProperties().getProperty('STATE')) setState_({ phase: 'IDLE' });
  clearCache_();
  ui.alert('설정 완료!',
    '1) [학생] 탭에 아이들 이름을 적고 (주황색 칸 = 이름이 빠진 번호)\n2) [상품] 탭에 상품을 적은 뒤\n3) 오른쪽 위 [배포 → 새 배포 → 웹 앱] 으로 배포해 주세요.',
    ui.ButtonSet.OK);
}

function showUrls() {
  var ui = SpreadsheetApp.getUi();
  var url = ScriptApp.getService().getUrl();
  if (!url) { ui.alert('아직 배포하지 않았어요. Apps Script 화면 오른쪽 위 [배포 → 새 배포 → 웹 앱]을 먼저 해 주세요.'); return; }
  ui.alert('웹 주소',
    '학생용 (태블릿)\n' + url + '\n\n선생님용\n' + url + '?page=teacher\n\n전광판 (TV·칠판)\n' + url + '?page=board',
    ui.ButtonSet.OK);
}

function fillPins() {
  var sh = sheet_(SH.STU), n = sh.getLastRow();
  if (n < 2) return;
  var rng = sh.getRange(2, 3, n - 1, 1), v = rng.getValues(), used = {};
  v.forEach(function (r) { if (pinStr_(r[0])) used[pinStr_(r[0])] = true; });
  v = v.map(function (r) { return [pinStr_(r[0]) || newPin_(used)]; });
  rng.setNumberFormat('@');
  rng.setValues(v);
  clearCache_();
  SpreadsheetApp.getUi().alert('비어 있던 PIN을 채웠어요.');
}

function newAuction() {
  var ui = SpreadsheetApp.getUi();
  var ok = ui.alert('새 경매 준비',
    '· 지난 낙찰 결과는 새 탭으로 보관하고\n· 입찰기록·낙찰결과를 비우고\n· 모든 학생을 [미등록]·잔액 0 으로 되돌립니다.\n  (다음 경매 때 실물 화폐를 다시 확인해요)\n· 상품은 모두 [대기]로 바뀝니다. (비활성 상품은 그대로)\n\n진행할까요?',
    ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  withLock_(function () {
    var ss = SpreadsheetApp.getActive();
    var res = sheet_(SH.RES);
    if (res.getLastRow() > 1) {
      var copy = res.copyTo(ss);
      copy.setName('기록 ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH-mm-ss'));
    }
    clearBody_(res);
    clearBody_(sheet_(SH.BID));
    var stu = sheet_(SH.STU), n = stu.getLastRow();
    if (n > 1) {
      var blank = [];
      for (var i = 0; i < n - 1; i++) blank.push(['', 0, S_NONE]);
      stu.getRange(2, 4, n - 1, 3).setValues(blank);
    }
    var it = sheet_(SH.ITEM), m = it.getLastRow();
    if (m > 1) {
      var w = it.getRange(2, 4, m - 1, 1).getValues().map(function (r) {
        return [String(r[0]).trim() === I_OFF ? I_OFF : I_WAIT, ''];
      });
      it.getRange(2, 4, m - 1, 2).setValues(w);
    }
    commit_({ phase: 'IDLE' });
  });
  ui.alert('준비 완료! 선생님 화면에서 [등록 시작]을 누르면 돼요.');
}

/* =====================================================================
 * 웹 앱 진입
 * ===================================================================== */
function doGet(e) {
  var p = (e && e.parameter && e.parameter.page) || '';
  var t = HtmlService.createTemplateFromFile('Index');
  t.page = (p === 'teacher' || p === 'board') ? p : 'student';
  t.baseUrl = ScriptApp.getService().getUrl() || '';
  return t.evaluate()
    .setTitle('우리 반 비공개 경매')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * GitHub Pages 등 바깥 화면에서 부르는 창구.
 * 요청: POST (Content-Type: text/plain) 본문 {"fn": "studentView", "args": [...]}
 * 응답: {"ok": true, "data": ...} 또는 {"ok": false, "error": "..."}
 */
function doPost(e) {
  var API = {
    studentLogin: studentLogin, studentView: studentView, studentRegister: studentRegister, studentBid: studentBid,
    teacherLogin: teacherLogin, teacherView: teacherView, teacherAction: teacherAction, boardView: boardView
  };
  var out;
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var fn = API.hasOwnProperty(req.fn) ? API[req.fn] : null;
    if (!fn) throw new Error('알 수 없는 요청이에요.');
    out = { ok: true, data: fn.apply(null, Array.isArray(req.args) ? req.args : []) };
  } catch (err) {
    out = { ok: false, error: (err && err.message) ? err.message : String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* =====================================================================
 * 학생 API
 * ===================================================================== */
function studentLogin(no, pin) {
  var me = authStudent_(no, pin, true);
  return { no: me.no, name: me.name };
}

function studentView(no, pin) {
  var st = tick_();
  var me = authStudent_(no, pin, false);
  var set = cSettings_();
  var v = {
    now: Date.now(), unit: set.unit, phase: st.phase,
    me: { no: me.no, name: me.name, status: me.status, declared: me.declared, balance: me.balance },
    results: publicResults_()
  };
  v.last = lastResult_(st, v.results);
  v.catalog = catalog_();
  if (st.phase === 'BIDDING' || st.phase === 'REVIEW') {
    var item = cItem_(st.itemId);
    v.item = { id: item.id, name: item.name, count: item.count, min: item.min, photo: item.photo };
    v.round = st.round;
  }
  if (st.phase === 'BIDDING') {
    v.deadline = st.deadline;
    var mine = cCurBids_(st).filter(function (b) { return b.no === me.no; })[0];
    v.mySubmitted = mine ? mine.amount : null;
    if (st.round === 2) {
      v.isCandidate = (st.candidates || []).some(function (c) { return c.no === me.no; });
      v.minBid = v.isCandidate ? st.tieAmount : null;   // 동점이 아닌 친구에게는 동점 금액을 숨김
    } else {
      v.isCandidate = true;
      v.minBid = v.item.min;
    }
  }
  return v;
}

function studentRegister(no, pin, amount) {
  withLock_(function () {
    var st = getState_(true);
    if (st.phase !== 'REG') throw new Error('지금은 화폐 등록 시간이 아니에요.');
    var me = authStudent_(no, pin, true);
    if (me.status !== S_NONE) throw new Error('이미 등록했어요. 고칠 게 있으면 선생님께 말해 주세요.');
    var a = parseAmount_(amount);
    var sh = sheet_(SH.STU);
    sh.getRange(me.row, 4).setValue(a);
    sh.getRange(me.row, 6).setValue(S_PEND);
    clearCache_();
  });
  return studentView(no, pin);
}

function studentBid(no, pin, amount) {
  withLock_(function () {
    var st = getState_(true);
    if (st.phase !== 'BIDDING') throw new Error('지금은 쪽지를 낼 수 있는 시간이 아니에요.');
    if (Date.now() > st.deadline + GRACE_MS) throw new Error('시간이 끝났어요. 이번 쪽지는 받을 수 없어요.');
    var me = authStudent_(no, pin, true);
    if (me.status !== S_OK) throw new Error('화폐 등록이 확인되지 않아서 참여할 수 없어요.');
    var unit = cSettings_().unit;
    var item = findItem_(st.itemId), min = item.min;
    if (st.round === 2) {
      var isCand = (st.candidates || []).some(function (c) { return c.no === me.no; });
      if (!isCand) throw new Error('이번 재입찰은 동점인 친구들만 낼 수 있어요.');
      min = st.tieAmount;
    }
    var a = parseAmount_(amount);
    if (a < min) throw new Error('최소 ' + min + unit + ' 이상 적어야 해요.');
    if (a > me.balance) throw new Error('내 화폐(' + me.balance + unit + ')보다 많이 적을 수 없어요.');
    var already = readBids_(st.itemId, st.round).some(function (b) { return b.no === me.no; });
    if (already) throw new Error('이미 쪽지를 냈어요.');
    sheet_(SH.BID).appendRow([new Date(), item.id, item.name, st.round, me.no, me.name, a]);
    clearCache_();
  });
  return studentView(no, pin);
}

/* =====================================================================
 * 선생님 API
 * ===================================================================== */
function teacherLogin(pw) { checkPw_(pw); return true; }

function teacherView(pw) {
  checkPw_(pw);
  var st = tick_();
  var set = cSettings_();
  var students = cStudents_(), items = cItems_();
  var v = {
    now: Date.now(), unit: set.unit, seconds: set.seconds, phase: st.phase,
    url: ScriptApp.getService().getUrl() || '',
    students: students.map(function (s) {
      return { no: s.no, name: s.name, pin: s.pin, declared: s.declared, balance: s.balance, status: s.status };
    }),
    items: items,
    results: cResults_(),
    round: st.round || null,
    deadline: st.deadline || null,
    tieAmount: st.tieAmount || null,
    candidates: st.candidates || null,
    unnamed: rows_(SH.STU, 2).filter(function (r) { return r[0] !== '' && String(r[1]).trim() === ''; })
      .map(function (r) { return toInt_(r[0]); })
  };
  if ((st.phase === 'BIDDING' || st.phase === 'REVIEW') && st.itemId) v.item = cItem_(st.itemId);
  if (st.phase === 'BIDDING') {
    v.submitted = cCurBids_(st).length;
    v.eligible = st.round === 2 ? (st.candidates || []).length
      : students.filter(function (s) { return s.status === S_OK && s.balance >= v.item.min; }).length;
  }
  if (st.phase === 'REVIEW') v.proposal = st.proposal;
  return v;
}

function teacherAction(pw, action, a) {
  checkPw_(pw);
  a = a || {};
  tick_();
  withLock_(function () {
    var st = getState_(true);
    var set = readSettings_();
    switch (action) {

      case 'openReg':
        if (st.phase !== 'IDLE') throw new Error('이미 등록을 시작했어요.');
        commit_({ phase: 'REG' });
        break;

      case 'closeReg':
        if (st.phase !== 'REG') throw new Error('등록 중이 아니에요.');
        commit_({ phase: 'READY' });
        break;

      case 'approve': {
        var s = findStudent_(a.no);
        var amt = parseAmount_(a.amount);
        var sh = sheet_(SH.STU);
        if (s.declared === null) sh.getRange(s.row, 4).setValue(amt);
        sh.getRange(s.row, 5).setValue(amt);
        sh.getRange(s.row, 6).setValue(S_OK);
        clearCache_();
        break;
      }

      case 'resetStudent': {
        var r = findStudent_(a.no);
        sheet_(SH.STU).getRange(r.row, 4, 1, 3).setValues([['', 0, S_NONE]]);
        clearCache_();
        break;
      }

      case 'startItem': {
        if (st.phase === 'REG') throw new Error('먼저 [등록 마감]을 눌러 주세요.');
        if (st.phase !== 'READY') throw new Error('지금 진행 중인 상품을 먼저 끝내 주세요.');
        var item = findItem_(toInt_(a.itemId));
        if (item.status !== I_WAIT) throw new Error('이미 경매한 상품이에요.');
        var sec = clamp_(toInt_(a.seconds) || set.seconds, 10, 900);
        setItemStatus_(item.id, I_BID, '');
        commit_({ phase: 'BIDDING', itemId: item.id, round: 1, deadline: Date.now() + sec * 1000, startedAt: Date.now() });
        break;
      }

      case 'closeNow':
        if (st.phase !== 'BIDDING') throw new Error('입찰 중이 아니에요.');
        st.deadline = Date.now();
        closeBidding_(st);
        break;

      case 'startRebid': {
        if (st.phase !== 'REVIEW' || !st.proposal || st.proposal.type !== 'REBID') throw new Error('재입찰할 상황이 아니에요.');
        var sec2 = clamp_(toInt_(a.seconds) || set.seconds, 10, 900);
        setItemStatus_(st.itemId, I_BID, '');
        commit_({
          phase: 'BIDDING', itemId: st.itemId, round: 2,
          candidates: st.proposal.tied, tieAmount: st.proposal.tieAmount,
          deadline: Date.now() + sec2 * 1000, startedAt: Date.now()
        });
        break;
      }

      case 'confirm':
        confirm_(st, a, set.unit);
        break;

      case 'cancelItem':
        if (st.phase !== 'BIDDING' && st.phase !== 'REVIEW') throw new Error('진행 중인 상품이 없어요.');
        deleteRowsWhere_(sheet_(SH.BID), 2, st.itemId);
        setItemStatus_(st.itemId, I_WAIT, '');
        commit_({ phase: 'READY' });
        break;

      case 'undoResult': {
        if (st.phase !== 'READY') throw new Error('진행 중인 경매를 먼저 끝내 주세요.');
        var it = findItem_(toInt_(a.itemId));
        if (it.status !== I_DONE && it.status !== I_FAIL) throw new Error('되돌릴 결과가 없어요.');
        var res = readResults_().filter(function (x) { return x.itemId === it.id; });
        var byNo = {};
        readStudents_().forEach(function (s) { byNo[s.no] = s; });
        var stuSh = sheet_(SH.STU);
        res.forEach(function (x) {
          var s = byNo[x.no];
          if (s) { s.balance += x.price; stuSh.getRange(s.row, 5).setValue(s.balance); }
        });
        deleteRowsWhere_(sheet_(SH.RES), 2, it.id);
        deleteRowsWhere_(sheet_(SH.BID), 2, it.id);
        setItemStatus_(it.id, I_WAIT, '');
        clearCache_();
        break;
      }

      case 'addItem': {
        var ni = checkItemInput_(a, 0);
        var nurl = a.dataUrl ? savePhoto_(ni.name, a.dataUrl) : '';   // 사진이 실패하면 상품도 추가하지 않음
        ensureItemPhotoHeader_();
        var ish = sheet_(SH.ITEM), nr = ish.getLastRow() + 1;
        if (nr > ish.getMaxRows()) ish.insertRowAfter(ish.getMaxRows());
        ish.getRange(nr, 1).setNumberFormat('@');
        ish.getRange(nr, 1, 1, 6).setValues([[ni.name, ni.count, ni.min, I_WAIT, '', nurl]]);
        clearCache_();
        break;
      }

      case 'editItem': {
        var ei = findItem_(toInt_(a.itemId));
        if (ei.status !== I_WAIT && ei.status !== I_OFF) throw new Error('[대기]나 [비활성] 상품만 고칠 수 있어요.');
        var ev = checkItemInput_(a, ei.id);
        var eurl = a.dataUrl ? savePhoto_(ev.name, a.dataUrl) : '';
        var esh = sheet_(SH.ITEM);
        esh.getRange(ei.id, 1).setNumberFormat('@');
        esh.getRange(ei.id, 1, 1, 3).setValues([[ev.name, ev.count, ev.min]]);
        if (eurl) esh.getRange(ei.id, 6).setValue(eurl);
        clearCache_();
        break;
      }

      case 'disableItem': {
        var di = findItem_(toInt_(a.itemId));
        if (di.status !== I_WAIT) throw new Error('[대기] 상품만 비활성화할 수 있어요.');
        setItemStatus_(di.id, I_OFF, '');
        clearCache_();
        break;
      }

      case 'enableItem': {
        var oi = findItem_(toInt_(a.itemId));
        if (oi.status !== I_OFF) throw new Error('비활성 상품이 아니에요.');
        setItemStatus_(oi.id, I_WAIT, '');
        clearCache_();
        break;
      }

      case 'uploadPhoto': {
        var target = findItem_(toInt_(a.itemId));
        var url = savePhoto_(target.name, a.dataUrl);
        ensureItemPhotoHeader_();
        sheet_(SH.ITEM).getRange(target.id, 6).setValue(url);
        clearCache_();
        break;
      }

      case 'clearPhoto': {
        var t2 = findItem_(toInt_(a.itemId));
        sheet_(SH.ITEM).getRange(t2.id, 6).setValue('');
        clearCache_();
        break;
      }

      case 'togglePaid': {
        var row = toInt_(a.row);
        var rs = sheet_(SH.RES);
        if (row < 2 || row > rs.getLastRow()) throw new Error('결과를 찾지 못했어요. 새로고침해 주세요.');
        var cell = rs.getRange(row, 7);
        cell.setValue(cell.getValue() !== true);
        clearCache_();
        break;
      }

      default:
        throw new Error('알 수 없는 동작: ' + action);
    }
  });
  return teacherView(pw);
}

/* =====================================================================
 * 전광판 API (로그인 없음, 금액 정보 없음)
 * ===================================================================== */
function boardView() {
  var st = tick_();
  var set = cSettings_();
  var students = cStudents_();
  var v = {
    now: Date.now(), unit: set.unit, phase: st.phase,
    url: ScriptApp.getService().getUrl() || '',
    results: publicResults_(),
    counts: {
      ok: students.filter(function (s) { return s.status === S_OK; }).length,
      pending: students.filter(function (s) { return s.status === S_PEND; }).length,
      total: students.length
    }
  };
  v.last = lastResult_(st, v.results);
  v.catalog = catalog_();
  if ((st.phase === 'BIDDING' || st.phase === 'REVIEW') && st.itemId) {
    var item = cItem_(st.itemId);
    v.item = { name: item.name, count: item.count, min: item.min, photo: item.photo };
    v.round = st.round;
  }
  if (st.phase === 'BIDDING') {
    v.deadline = st.deadline;
    v.submitted = cCurBids_(st).length;
    v.eligible = st.round === 2 ? (st.candidates || []).length
      : students.filter(function (s) { return s.status === S_OK && s.balance >= v.item.min; }).length;
  }
  return v;
}

/* =====================================================================
 * 경매 규칙 계산 (순수 함수)
 *  bids: [{no, name, amount}]  — 이번 라운드에 낸 쪽지 (한 사람 1장)
 *  반환 type: NONE(유찰) | WIN(바로 낙찰) | REBID(1개 상품 1등 동점) | RPS(가위바위보)
 * ===================================================================== */
function computeOutcome_(bids, count, min, round, tieAmount, candidates) {
  var list = bids.map(function (b) { return { no: b.no, name: b.name, amount: b.amount }; });
  if (round === 2) {
    (candidates || []).forEach(function (c) {
      var has = list.some(function (b) { return b.no === c.no; });
      if (!has) list.push({ no: c.no, name: c.name, amount: tieAmount, auto: true });
    });
    count = 1;
  }
  list.sort(function (a, b) { return (b.amount - a.amount) || (a.no - b.no); });
  var pick = function (arr) { return arr.map(function (b) { return { no: b.no, name: b.name }; }); };

  if (!list.length) return { type: 'NONE', ranking: list };

  if (list.length <= count) {
    return { type: 'WIN', winners: pick(list), price: min, basis: 'min', unsold: count - list.length, ranking: list };
  }

  var kth = list[count - 1].amount, next = list[count].amount;
  if (kth > next) {
    return { type: 'WIN', winners: pick(list.slice(0, count)), price: next, basis: 'next', unsold: 0, ranking: list };
  }

  var sure = list.filter(function (b) { return b.amount > kth; });
  var tied = list.filter(function (b) { return b.amount === kth; });
  if (count === 1 && round === 1) {
    return { type: 'REBID', tied: pick(tied), tieAmount: kth, ranking: list };
  }
  return { type: 'RPS', sure: pick(sure), tied: pick(tied), slots: count - sure.length, price: kth, ranking: list };
}

/* =====================================================================
 * 내부 동작
 * ===================================================================== */
function tick_() {
  var st = getState_();
  if (st.phase === 'BIDDING' && Date.now() > st.deadline + GRACE_MS) {
    withLock_(function () {
      var s = getState_(true);
      if (s.phase === 'BIDDING' && Date.now() > s.deadline + GRACE_MS) closeBidding_(s);
    });
    st = getState_();
  }
  return st;
}

function closeBidding_(s) {
  var item = findItem_(s.itemId);
  var bids = readBids_(s.itemId, s.round);
  s.proposal = computeOutcome_(bids, item.count, item.min, s.round, s.tieAmount, s.candidates);
  s.phase = 'REVIEW';
  setItemStatus_(item.id, I_REV, '');
  commit_(s);
}

function confirm_(st, a, unit) {
  if (st.phase !== 'REVIEW' || !st.proposal) throw new Error('확정할 결과가 없어요.');
  var p = st.proposal, item = findItem_(st.itemId);
  var winners = [], price = 0, unsold = 0;

  if (p.type === 'NONE') {
    setItemStatus_(item.id, I_FAIL, '입찰자 없음');
    commit_({ phase: 'READY', lastItemId: item.id });
    return;
  }
  if (p.type === 'REBID') throw new Error('1등이 동점이에요. [재입찰 시작]을 먼저 눌러 주세요.');

  if (p.type === 'WIN') {
    winners = p.winners.map(function (w) { return w.no; });
    price = p.price;
    unsold = p.unsold || 0;
  } else if (p.type === 'RPS') {
    var chosen = (a.chosen || []).map(toInt_);
    var tiedNos = p.tied.map(function (t) { return t.no; });
    var uniq = chosen.filter(function (n, i) { return chosen.indexOf(n) === i && tiedNos.indexOf(n) >= 0; });
    if (uniq.length !== p.slots) throw new Error('가위바위보에서 이긴 친구를 ' + p.slots + '명 골라 주세요.');
    winners = p.sure.map(function (w) { return w.no; }).concat(uniq);
    price = p.price;
  }

  var byNo = {};
  readStudents_().forEach(function (s) { byNo[s.no] = s; });
  var short = winners.filter(function (n) { return !byNo[n] || byNo[n].balance < price; });
  if (short.length) {
    throw new Error(short.map(function (n) { return byNo[n] ? byNo[n].name : n + '번'; }).join(', ') +
      ' 의 잔액이 낙찰가보다 적어요. [학생] 탭의 잔액을 확인해 주세요.');
  }

  var stuSh = sheet_(SH.STU), resSh = sheet_(SH.RES), now = new Date();
  winners.forEach(function (n) {
    var s = byNo[n];
    stuSh.getRange(s.row, 5).setValue(s.balance - price);
    resSh.appendRow([now, item.id, item.name, s.no, s.name, price, false]);
    resSh.getRange(resSh.getLastRow(), 7).insertCheckboxes();
  });
  var names = winners.map(function (n) { return byNo[n].name; }).join(', ');
  var text = names + ' · ' + (winners.length > 1 ? '각 ' : '') + price + unit + (unsold ? ' · ' + unsold + '개 유찰' : '');
  setItemStatus_(item.id, I_DONE, text);
  commit_({ phase: 'READY', lastItemId: item.id });   // 다음 상품 전까지 낙찰 발표 화면에 보여 줄 상품
}

/* ---------- 상태 (스크립트 속성 + 캐시) ---------- */
function getState_(fresh) {
  var c = CacheService.getScriptCache();
  if (!fresh) {
    var s = c.get('state');
    if (s) return JSON.parse(s);
  }
  var p = PropertiesService.getScriptProperties().getProperty('STATE');
  var st = p ? JSON.parse(p) : { phase: 'IDLE' };
  try { c.put('state', JSON.stringify(st), 600); } catch (e) {}
  return st;
}
function setState_(st) {
  var s = JSON.stringify(st);
  PropertiesService.getScriptProperties().setProperty('STATE', s);
  try { CacheService.getScriptCache().put('state', s, 600); } catch (e) {}
}
function commit_(st) { setState_(st); clearCache_(); }

/* ---------- 캐시 (아이들 태블릿이 자주 물어봐도 시트를 덜 읽도록) ---------- */
function cached_(key, fn) {
  var c = CacheService.getScriptCache();
  var s = c.get(key);
  if (s) return JSON.parse(s);
  var v = fn();
  try { c.put(key, JSON.stringify(v), CACHE_SEC); } catch (e) {}
  return v;
}
function bidKey_(st) { return 'bids_' + st.itemId + '_' + st.round + '_' + st.startedAt; }
function clearCache_() {
  var keys = ['settings', 'students', 'items', 'results'];
  var st = getState_();
  if (st.itemId) keys.push(bidKey_(st));
  CacheService.getScriptCache().removeAll(keys);
}
function cSettings_() { return cached_('settings', readSettings_); }
function cStudents_() { return cached_('students', readStudents_); }
function cItems_() { return cached_('items', readItems_); }
function cResults_() { return cached_('results', readResults_); }
function cItem_(id) {
  var it = cItems_().filter(function (x) { return x.id === id; })[0];
  return it || findItem_(id);
}
function cCurBids_(st) {
  return cached_(bidKey_(st), function () { return readBids_(st.itemId, st.round); });
}

/** 아이들에게 보여 줄 상품 목록: 최소 가격이 낮은 것부터, 비활성 제외 */
function catalog_() {
  return cItems_().filter(function (it) { return it.status !== I_OFF; })
    .map(function (it) { return { id: it.id, name: it.name, count: it.count, min: it.min, photo: it.photo, status: it.status }; })
    .sort(function (a, b) { return (a.min - b.min) || (a.id - b.id); });
}
/** 방금 확정한 상품의 결과 (되돌리면 사라짐) */
function lastResult_(st, results) {
  if (st.phase !== 'READY' || !st.lastItemId) return null;
  return results.filter(function (r) { return r.id === st.lastItemId; })[0] || null;
}
function publicResults_() {
  var res = cResults_(), out = [];
  cItems_().forEach(function (it) {
    if (it.status === I_DONE) {
      var w = res.filter(function (r) { return r.itemId === it.id; });
      out.push({
        id: it.id, item: it.name, count: it.count, photo: it.photo,
        winners: w.map(function (r) { return { no: r.no, name: r.name }; }),
        price: w.length ? w[0].price : 0,
        unsold: Math.max(0, it.count - w.length)
      });
    } else if (it.status === I_FAIL) {
      out.push({ id: it.id, item: it.name, count: it.count, photo: it.photo, winners: [], price: 0, unsold: it.count, fail: true });
    }
  });
  return out;
}

/* ---------- 시트 읽기 ---------- */
function sheet_(name) {
  var sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('[' + name + '] 탭이 없어요. 시트 메뉴 [🔨 경매 → ① 처음 설정하기]를 먼저 실행해 주세요.');
  return sh;
}
function rows_(name, ncol) {
  var sh = sheet_(name), n = sh.getLastRow();
  return n < 2 ? [] : sh.getRange(2, 1, n - 1, ncol).getValues();
}
function readSettings_() {
  var o = { pw: '1234', unit: '원', seconds: 90 };
  rows_(SH.SET, 2).forEach(function (r) {
    var k = String(r[0]).trim();
    if (k === '선생님 비밀번호') o.pw = String(r[1]).trim();
    else if (k === '화폐 단위') o.unit = String(r[1]).trim() || '원';
    else if (k === '기본 입찰 시간(초)') o.seconds = toInt_(r[1]) || 90;
  });
  return o;
}
function readStudents_() {
  var out = [];
  rows_(SH.STU, 6).forEach(function (r, i) {
    if (r[0] === '' || String(r[1]).trim() === '') return;
    out.push({
      row: i + 2, no: toInt_(r[0]), name: String(r[1]).trim(), pin: pinStr_(r[2]),
      declared: r[3] === '' ? null : toInt_(r[3]),
      balance: toInt_(r[4]),
      status: String(r[5] || '').trim() || S_NONE
    });
  });
  return out;
}
function readItems_() {
  var out = [];
  rows_(SH.ITEM, 6).forEach(function (r, i) {
    if (String(r[0]).trim() === '') return;
    out.push({
      id: i + 2, name: String(r[0]).trim(),
      count: Math.max(1, toInt_(r[1]) || 1),
      min: Math.max(0, toInt_(r[2])),
      status: String(r[3] || '').trim() || I_WAIT,
      result: String(r[4] || ''),
      photo: isCellImage_(r[5]) ? '' : String(r[5] || '').trim(),
      badPhoto: isCellImage_(r[5])
    });
  });
  return out;
}
/** 셀 안에 그림을 직접 넣은 경우 (주소를 알 수 없어서 화면에 못 보여 줌) */
function isCellImage_(x) {
  return String(x) === 'CellImage' || !!(x && typeof x === 'object' && !(x instanceof Date));
}
function readBids_(itemId, round) {
  var out = [];
  rows_(SH.BID, 7).forEach(function (r, i) {
    if (toInt_(r[1]) === itemId && (round == null || toInt_(r[3]) === round)) {
      out.push({ row: i + 2, round: toInt_(r[3]), no: toInt_(r[4]), name: String(r[5]), amount: toInt_(r[6]) });
    }
  });
  return out;
}
function readResults_() {
  var out = [];
  rows_(SH.RES, 7).forEach(function (r, i) {
    if (!toInt_(r[1])) return;
    out.push({
      row: i + 2, time: (r[0] instanceof Date) ? r[0].getTime() : 0,
      itemId: toInt_(r[1]), item: String(r[2]), no: toInt_(r[3]), name: String(r[4]),
      price: toInt_(r[5]), paid: r[6] === true
    });
  });
  return out;
}

/* ---------- 시트 쓰기 ---------- */
function ensureSheet_(ss, name, headers) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    var h = sh.getRange(1, 1, 1, headers.length);
    h.setValues([headers]);
    h.setFontWeight('bold');
    h.setBackground('#fff3c4');
    sh.setFrozenRows(1);
  }
  return sh;
}
function setItemStatus_(id, status, result) {
  sheet_(SH.ITEM).getRange(id, 4, 1, 2).setValues([[status, result]]);
}
function deleteRowsWhere_(sh, col, value) {
  var n = sh.getLastRow();
  if (n < 2) return;
  var v = sh.getRange(2, col, n - 1, 1).getValues();
  for (var i = v.length - 1; i >= 0; i--) {
    if (toInt_(v[i][0]) === value) safeDeleteRow_(sh, i + 2);
  }
}
function safeDeleteRow_(sh, row) {
  if (sh.getMaxRows() <= 2) sh.insertRowAfter(sh.getMaxRows());
  sh.deleteRow(row);
}
function clearBody_(sh) {
  var n = sh.getLastRow();
  if (n < 2) return;
  if (sh.getMaxRows() <= n) sh.insertRowAfter(n);
  sh.deleteRows(2, n - 1);
}

/* ---------- 확인 도우미 ---------- */
function authStudent_(no, pin, fresh) {
  var n = toInt_(no), p = pinStr_(pin);
  var key = 'stu_' + n;
  var fails = checkLock_(key, STU_MAX_FAIL);
  var list = fresh ? readStudents_() : cStudents_();
  for (var i = 0; i < list.length; i++) {
    if (list[i].no === n && list[i].pin && list[i].pin === p) {
      if (fails) clearFail_(key);
      return list[i];
    }
  }
  var unnamed = rows_(SH.STU, 2).some(function (r) { return r[0] !== '' && toInt_(r[0]) === n && String(r[1]).trim() === ''; });
  if (unnamed) throw new Error(n + '번은 아직 이름이 등록되지 않았어요. 선생님께 말해 주세요.');
  addFail_(key, STU_LOCK_SEC);
  throw new Error('번호나 PIN이 맞지 않아요. 다시 확인해 주세요.');
}
function checkPw_(pw) {
  var fails = checkLock_('teacher', T_MAX_FAIL);
  if (String(pw || '') !== cSettings_().pw) {
    addFail_('teacher', T_LOCK_SEC);
    throw new Error('비밀번호가 맞지 않아요.');
  }
  if (fails) clearFail_('teacher');
}

/* ---------- 틀린 횟수 제한 (PIN·비밀번호 무작정 대입 막기) ---------- */
function checkLock_(key, max) {
  var n = Number(CacheService.getScriptCache().get('fail_' + key) || 0);
  if (n >= max) throw new Error('너무 많이 틀렸어요. 잠시 뒤(최대 10분)에 다시 해 주세요.');
  return n;
}
function addFail_(key, sec) {
  var c = CacheService.getScriptCache();
  var n = Number(c.get('fail_' + key) || 0) + 1;
  c.put('fail_' + key, String(n), sec);
}
function clearFail_(key) { CacheService.getScriptCache().remove('fail_' + key); }
function findStudent_(no) {
  var n = toInt_(no);
  var s = readStudents_().filter(function (x) { return x.no === n; })[0];
  if (!s) throw new Error(n + '번 학생을 찾지 못했어요.');
  return s;
}
function findItem_(id) {
  var it = readItems_().filter(function (x) { return x.id === id; })[0];
  if (!it) throw new Error('상품을 찾지 못했어요. [상품] 탭을 확인해 주세요.');
  return it;
}
function parseAmount_(x) {
  var s = String(x == null ? '' : x).replace(/[,\s]/g, '');
  if (!/^\d+$/.test(s)) throw new Error('0 이상의 숫자만 적어 주세요.');
  var n = Number(s);
  if (n > 100000000) throw new Error('숫자가 너무 커요.');
  return n;
}
function toInt_(v) {
  var n = Number(v);
  return isFinite(n) ? Math.floor(n) : 0;
}
function clamp_(n, lo, hi) { return Math.max(lo, Math.min(hi, n)); }
function pinStr_(p) {
  var s = String(p == null ? '' : p).trim();
  if (!s) return '';
  while (s.length < 4) s = '0' + s;
  return s;
}
function newPin_(used) {
  var p;
  do { p = String(Math.floor(Math.random() * 10000)); while (p.length < 4) p = '0' + p; } while (used[p]);
  used[p] = true;
  return p;
}
function withLock_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) throw new Error('사람이 많아요. 잠시 후 다시 눌러 주세요.');
  try { return fn(); } finally { lock.releaseLock(); }
}
