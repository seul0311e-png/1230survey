/**
 * 학교 축제 만족도 설문: 응답을 구글 시트에 저장하는 코드
 *
 * 쓰는 법
 * 1. 시트에서 [확장 프로그램 > Apps Script]를 열고 이 코드를 모두 붙여 넣은 뒤 저장합니다.
 * 2. 위쪽 함수 목록에서 setup을 고르고 [실행]을 눌러 권한을 승인합니다.
 * 3. [배포 > 새 배포 > 웹 앱] (실행 사용자: 나 / 액세스: 모든 사용자)
 * 4. 받은 주소를 index.html의 ENDPOINT 따옴표 안에 붙여 넣습니다.
 *
 * 코드를 고쳤다면 [배포 > 배포 관리 > 수정(연필) > 새 버전]으로 다시 배포해야 반영됩니다.
 */

const SHEET_NAME = '응답';

// 보기 글자는 index.html과 똑같아야 합니다.
const Q1_OPTIONS = ['공연·무대', '부스 운영', '전시·작품 출품', '진행·준비 도우미', '관람·체험', '기타'];

// 5번 문항: [보기, 시트 열 이름]
const Q5_OPTIONS = [
  ['프로그램 종류 부족', 'Q5_프로그램부족'],
  ['시간 부족', 'Q5_시간부족'],
  ['긴 대기 줄', 'Q5_대기줄'],
  ['장소가 좁거나 붐빔', 'Q5_장소혼잡'],
  ['안내 부족', 'Q5_안내부족'],
  ['음향·시설 불편', 'Q5_음향시설'],
  ['아쉬운 점 없음', 'Q5_없음'],
  ['기타', 'Q5_기타']
];
const Q5_MAX = 2;

const HEADERS = ['제출시각', 'Q1_참여방식', 'Q1_기타내용', 'Q2_만족도', 'Q3_프로그램', 'Q4_안내진행', 'Q5_아쉬운점']
  .concat(Q5_OPTIONS.map(function (o) { return o[1]; }))
  .concat(['Q5_기타내용', 'Q6_기억순간', 'Q7_바라는점']);

/** 처음 한 번 실행: '응답' 탭과 1행 제목을 만듭니다. 이미 쌓인 응답은 지우지 않습니다. */
function setup() {
  SpreadsheetApp.getActiveSpreadsheet().setSpreadsheetTimeZone('Asia/Seoul');
  getSheet_();
  console.log("준비 완료! 시트에서 '응답' 탭을 확인해 주세요.");
}

/** 설문 화면이 보낸 응답을 받아 한 줄 추가합니다. */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const data = JSON.parse(e.postData.contents);
    const row = makeRow_(data);

    // 여러 명이 동시에 내도 한 명씩 차례로 저장합니다.
    lock.waitLock(30000);

    // 같은 응답이 다시 오면 두 번 저장하지 않습니다.
    const cache = CacheService.getScriptCache();
    const key = 'sent_' + String(data.id || '').slice(0, 60);
    if (data.id && cache.get(key)) return reply_({ ok: true });

    getSheet_().appendRow(row);
    SpreadsheetApp.flush();
    if (data.id) cache.put(key, '1', 21600);
    return reply_({ ok: true });
  } catch (err) {
    console.error(err);
    return reply_({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

/** 웹 앱 주소를 브라우저에서 열었을 때 연결을 확인하는 안내입니다. */
function doGet() {
  return ContentService.createTextOutput('설문 저장 주소가 잘 작동하고 있습니다. 이 주소를 index.html의 ENDPOINT에 붙여 넣으세요.');
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sheet.getRange('A2:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/** 응답이 올바른지 확인하고 시트 한 줄로 바꿉니다. */
function makeRow_(d) {
  if (Q1_OPTIONS.indexOf(d.q1) < 0) throw new Error('1번 답이 올바르지 않습니다.');
  ['q2', 'q3', 'q4'].forEach(function (k) {
    if ([1, 2, 3, 4, 5].indexOf(d[k]) < 0) throw new Error(k + ' 점수가 올바르지 않습니다.');
  });

  const names = Q5_OPTIONS.map(function (o) { return o[0]; });
  const q5 = Array.isArray(d.q5) ? d.q5 : [];
  const valid = q5.length >= 1 && q5.length <= Q5_MAX &&
    q5.every(function (v, i) { return names.indexOf(v) >= 0 && q5.indexOf(v) === i; }) &&
    !(q5.length > 1 && q5.indexOf('아쉬운 점 없음') >= 0);
  if (!valid) throw new Error('5번 답이 올바르지 않습니다.');

  return [new Date(), d.q1, d.q1 === '기타' ? safe_(d.q1Etc, 100) : '', d.q2, d.q3, d.q4, q5.join(', ')]
    .concat(names.map(function (n) { return q5.indexOf(n) >= 0 ? 1 : 0; }))
    .concat([q5.indexOf('기타') >= 0 ? safe_(d.q5Etc, 100) : '', safe_(d.q6, 500), safe_(d.q7, 500)]);
}

/**
 * 직접 쓴 글을 안전하게 바꿉니다.
 * =, +, -, @로 시작하면 수식으로, 숫자로 시작하면 날짜로 바뀔 수 있어
 * 맨 앞에 작은따옴표를 붙여 글자로 저장합니다. (시트 화면에는 따옴표가 보이지 않습니다)
 */
function safe_(value, max) {
  const text = String(value == null ? '' : value).trim().slice(0, max);
  return /^[=+\-@0-9]/.test(text) ? "'" + text : text;
}

function reply_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
