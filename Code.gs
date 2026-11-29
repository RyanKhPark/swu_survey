/**
 * @OnlyCurrentDoc
 * (이 스크립트가 연결된 스프레드시트 하나에만 접근하도록 권한을 제한합니다.)
 *
 * AI 사용 설문: 응답을 받아 구글 스프레드시트에 기록합니다.
 *
 * 사용 방법
 *  1. 응답을 받을 스프레드시트에서 확장 프로그램 → Apps Script를 열고 이 코드를 붙여넣습니다.
 *  2. 위쪽 함수 목록에서 setup을 골라 한 번 실행합니다. (권한 승인 필요)
 *     "응답" 시트와 "집계" 시트가 만들어집니다.
 *  3. 배포 → 새 배포 → 유형: 웹 앱
 *     실행 계정: 나 / 액세스 권한: 모든 사용자
 *  4. 발급된 웹 앱 주소(…/exec)를 index.html의 CONFIG.ENDPOINT에 넣습니다.
 *
 * 코드를 고친 뒤에는 배포 → 배포 관리 → 수정 → 버전: 새 버전으로 다시 배포해야 반영됩니다.
 */

var SHEET_NAME = '응답';
var SUMMARY_NAME = '집계';

var HEADERS = [
  '제출 시각', '사용 AI', '사용 AI 기타', '유료 여부', '사용 목적', '사용 목적 기타',
  '바이브 코딩 단계', '사용 환경', '개선하고 싶은 점', '만들어보고 싶은 것'
];

var NONE = '사용하지 않음';
var OTHER = '기타';

/* 허용하는 보기. index.html의 보기 value와 같아야 합니다. */
var ALLOWED = {
  ai: ['ChatGPT', 'Claude', 'Gemini', 'Grok', 'Genspark', 'Perplexity', 'Copilot', OTHER],
  paid: ['무료', '유료'],
  purpose: ['검색', '이메일', '과제', '이미지 생성', '번역', '자동화', OTHER],
  env: ['Windows', 'Mac', '모바일']
};

var VIBE_LABELS = [
  '1 무엇인지 전혀 모른다',
  '2 들어는 봤지만 시도한 적 없다',
  '3 시도해서 결과물을 내봤다',
  '4 간단한 홈페이지를 만들었다',
  '5 간단한 앱을 만들었다',
  '6 소프트웨어를 만들어 운용하고 있다'
];

var MAX_OTHER = 30;
var MAX_TEXT = 100;
var MAX_BODY = 5000;

/* ---------- 웹 앱 ---------- */

function doPost(e) {
  try {
    var body = e && e.postData && e.postData.contents;
    if (!body || body.length > MAX_BODY) throw new Error('잘못된 요청입니다.');

    var data = JSON.parse(body);

    // 사람에게 보이지 않는 입력란이 채워져 있으면 자동 제출로 보고 기록하지 않습니다.
    if (data.website) return json_({ ok: true });

    var row = buildRow_(data);

    var lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      getResponseSheet_().appendRow(row);
    } finally {
      lock.releaseLock();
    }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

/* 브라우저에서 웹 앱 주소를 열었을 때 배포가 되었는지 확인하는 용도입니다. */
function doGet() {
  return ContentService.createTextOutput('설문 수집 주소가 정상 동작 중입니다.');
}

/* ---------- 검증 ---------- */

function buildRow_(data) {
  var ai = pickMany_(data.ai, ALLOWED.ai.concat([NONE]));
  var noAI = ai.indexOf(NONE) !== -1;
  if (noAI) ai = [NONE];
  if (ai.length === 0) throw new Error('1번 문항의 답이 없습니다.');

  var paid = '';
  var purpose = [];
  var env = [];
  if (!noAI) {
    paid = pickOne_(data.paid, ALLOWED.paid, '2번');
    purpose = pickMany_(data.purpose, ALLOWED.purpose);
    if (purpose.length === 0) throw new Error('3번 문항의 답이 없습니다.');
    env = pickMany_(data.env, ALLOWED.env);
    if (env.length === 0) throw new Error('5번 문항의 답이 없습니다.');
  }

  var vibe = Number(data.vibe);
  if ([1, 2, 3, 4, 5, 6].indexOf(vibe) === -1) throw new Error('4번 문항의 답이 없습니다.');

  return [
    new Date(),
    ai.join(', '),
    ai.indexOf(OTHER) !== -1 ? cleanText_(data.aiOther, MAX_OTHER) : '',
    paid,
    purpose.join(', '),
    purpose.indexOf(OTHER) !== -1 ? cleanText_(data.purposeOther, MAX_OTHER) : '',
    vibe,
    env.join(', '),
    cleanText_(data.improve, MAX_TEXT),
    cleanText_(data.make, MAX_TEXT)
  ];
}

/* 허용 목록에 있는 값만, 목록 순서대로, 중복 없이 남깁니다. */
function pickMany_(values, allowed) {
  if (!Array.isArray(values)) return [];
  return allowed.filter(function (item) { return values.indexOf(item) !== -1; });
}

function pickOne_(value, allowed, label) {
  if (allowed.indexOf(value) === -1) throw new Error(label + ' 문항의 답이 없습니다.');
  return value;
}

/* 자유 입력: 줄바꿈과 제어 문자를 지우고, 길이를 자르고, 수식으로 실행되지 않게 합니다. */
function cleanText_(value, max) {
  if (typeof value !== 'string') return '';
  var text = value.replace(/[\u0000-\u001F\u007F]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, max);
  if (/^[=+\-@]/.test(text)) text = "'" + text;
  return text;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- 시트 ---------- */

function getResponseSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME, 0);
    writeHeaders_(sheet);
  }
  return sheet;
}

function writeHeaders_(sheet) {
  sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
  sheet.setFrozenRows(1);
  sheet.getRange('A2:A').setNumberFormat('yyyy-mm-dd hh:mm');
}

/**
 * 처음 한 번 실행하세요. "응답" 시트의 제목 행과 "집계" 시트를 만듭니다.
 * 다시 실행해도 이미 쌓인 응답은 지워지지 않고, "집계" 시트만 새로 만들어집니다.
 */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME, 0);
  writeHeaders_(sheet);

  var summary = ss.getSheetByName(SUMMARY_NAME);
  if (summary) ss.deleteSheet(summary);
  summary = ss.insertSheet(SUMMARY_NAME);

  var src = "'" + SHEET_NAME + "'!";
  var rows = [['문항', '보기', '응답 수']];
  var blank = ['', '', ''];

  function contains(col, word) { return '=COUNTIF(' + src + col + '2:' + col + ',"*' + word + '*")'; }
  function equals(col, word) { return '=COUNTIF(' + src + col + '2:' + col + ',"' + word + '")'; }

  rows.push(['전체', '응답 수', '=COUNTA(' + src + 'A2:A)']);
  rows.push(blank);

  ALLOWED.ai.concat([NONE]).forEach(function (name, i) {
    rows.push([i === 0 ? '1. 사용하는 AI (복수 선택)' : '', name, contains('B', name)]);
  });
  rows.push(blank);

  ALLOWED.paid.forEach(function (name, i) {
    rows.push([i === 0 ? '2. 유료 여부' : '', name, equals('D', name)]);
  });
  rows.push(blank);

  ALLOWED.purpose.forEach(function (name, i) {
    rows.push([i === 0 ? '3. 사용 목적 (복수 선택)' : '', name, contains('E', name)]);
  });
  rows.push(blank);

  VIBE_LABELS.forEach(function (name, i) {
    rows.push([i === 0 ? '4. 바이브 코딩 단계' : '', name, '=COUNTIF(' + src + 'G2:G,' + (i + 1) + ')']);
  });
  rows.push(['', '평균 단계', '=IFERROR(ROUND(AVERAGE(' + src + 'G2:G),2),"")']);
  rows.push(blank);

  ALLOWED.env.forEach(function (name, i) {
    rows.push([i === 0 ? '5. 사용 환경 (복수 선택)' : '', name, contains('H', name)]);
  });
  rows.push(blank);

  rows.push(['6. 개선하고 싶은 점', '답한 사람 수', '=COUNTA(' + src + 'I2:I)']);
  rows.push(['7. 만들어보고 싶은 것', '답한 사람 수', '=COUNTA(' + src + 'J2:J)']);

  summary.getRange(1, 1, rows.length, 3).setValues(rows);
  summary.getRange(1, 1, 1, 3).setFontWeight('bold');
  summary.getRange(1, 1, rows.length, 1).setFontWeight('bold');
  summary.setFrozenRows(1);
  summary.setColumnWidth(1, 220);
  summary.setColumnWidth(2, 260);
}
