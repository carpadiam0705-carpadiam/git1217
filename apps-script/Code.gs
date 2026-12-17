/**
 * 대전 탐험 여권 - 앱스 스크립트
 *
 * [1단계] 구글 시트 만들기
 *   - setupSheets() 를 한 번 실행하면 '장소'·'문제'·'결과' 탭이 만들어집니다.
 *   - 시트 시간대를 서울(Asia/Seoul)로 맞춥니다.
 *   - 시트에 없는 예시 장소·문제(SampleData.gs)만 채웁니다. (이미 적은 줄은 고치지 않아요)
 *
 * [2단계] 화면 띄우기
 *   - doGet() 이 배포 주소로 들어온 학생에게 index.html 화면을 보여줍니다.
 *   - 화면 파일: index.html(구조) · style.html(디자인) · script.html(동작)
 */

// ===== 설정값 =====
var TIME_ZONE = 'Asia/Seoul';
var SHEET_PLACES = '장소';
var SHEET_QUESTIONS = '문제';
var SHEET_RESULTS = '결과';

var PLACE_HEADERS = ['장소ID', '장소이름', '짧은이름', '구분', '구', '소개', '지도X', '지도Y', '이름표', '사용'];
var QUESTION_HEADERS = ['장소ID', '장소이름', '순서', '문제', '정답', '학습자료', '학습자료사진', '문제사진', '사용', '힌트'];
var RESULT_HEADERS = ['시각', '이름', '장소이름', '문제순서', '회차', '학생답', '정답여부'];
var GU_LIST = ['동구', '중구', '서구', '유성구', '대덕구'];

// 예시 장소·문제는 SampleData.gs 에 있습니다. (SAMPLE_PLACES, SAMPLE_QUESTIONS)

// ===== [2단계] 웹 앱 화면 =====
/** 학생이 배포 주소로 들어오면 화면(index.html)을 보여줍니다. */
function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('대전 탐험 여권')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** index.html 안에서 style.html, script.html 내용을 끼워 넣을 때 씁니다. */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * [2단계 확인용] 화면에서 불러 연결 상태를 보여줍니다.
 * - 서울 시각이 맞게 나오는지
 * - 시트의 '문제' 탭, '결과' 탭을 찾을 수 있는지
 */
function getConnectionCheck() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var questions = ss.getSheetByName(SHEET_QUESTIONS);
  var results = ss.getSheetByName(SHEET_RESULTS);
  return {
    now: Utilities.formatDate(new Date(), TIME_ZONE, 'yyyy-MM-dd HH:mm:ss'),
    questionCount: questions ? Math.max(questions.getLastRow() - 1, 0) : -1,
    hasResultSheet: !!results
  };
}

// ===== 시트 메뉴 =====
/** 시트를 열 때 위쪽에 '대전 탐험 여권' 메뉴를 만듭니다. */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('대전 탐험 여권')
    .addItem('시트 초기 설정', 'setupSheets')
    .addItem('빠진 예시 장소·문제 채우기', 'addMissingSamples')
    .addToUi();
}

// ===== 1단계: 시트 초기 설정 =====
/** '장소'·'문제'·'결과' 탭을 만들고 모양을 다듬습니다. 여러 번 실행해도 안전합니다. */
function setupSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(TIME_ZONE);

  setupPlaceSheet_(ss);
  setupQuestionSheet_(ss);
  setupResultSheet_(ss);
  removeEmptyDefaultSheet_(ss);

  // 빈 탭이면 예시를 채우고, 이미 있는 내용은 그대로 둡니다.
  var added = addMissingSamples_(ss);

  ss.getSheetByName(SHEET_PLACES).activate();
  var message = '장소·문제·결과 탭을 정리했어요. 새로 넣은 예시: 장소 ' + added.places + '곳, 문제 ' + added.questions + '개';
  ss.toast(message, '시트 초기 설정 완료', 8);
  Logger.log(message);
}

/**
 * 시트 메뉴 '빠진 예시 장소·문제 채우기'.
 * 장소ID(장소) 또는 장소ID+순서(문제)가 시트에 없는 예시만 아래에 덧붙입니다.
 * 이미 있는 줄은 고치지 않아요. (선생님이 고친 내용은 그대로)
 */
function addMissingSamples() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  setupPlaceSheet_(ss);
  setupQuestionSheet_(ss);
  var added = addMissingSamples_(ss);
  var message = '새로 넣은 예시: 장소 ' + added.places + '곳, 문제 ' + added.questions + '개 (이미 있던 줄은 그대로 두었어요)';
  ss.toast(message, '예시 채우기 완료', 8);
  Logger.log(message);
}

function addMissingSamples_(ss) {
  var places = ss.getSheetByName(SHEET_PLACES);
  var questions = ss.getSheetByName(SHEET_QUESTIONS);

  var placeKeys = readKeys_(places, function (r) { return String(r[0]).trim(); });
  var newPlaces = SAMPLE_PLACES.filter(function (r) { return !placeKeys[r[0]]; });
  appendRows_(places, newPlaces, PLACE_HEADERS.length);

  var questionKeys = readKeys_(questions, function (r) { return String(r[0]).trim() + '#' + Number(r[2]); });
  var newQuestions = SAMPLE_QUESTIONS.filter(function (r) { return !questionKeys[r[0] + '#' + r[2]]; });
  appendRows_(questions, newQuestions, QUESTION_HEADERS.length);

  // 예전에 만든 문제 줄에 힌트 칸이 비어 있으면 예시 힌트를 채워 줍니다. (선생님이 쓴 힌트는 그대로)
  fillMissingHints_(questions);

  return { places: newPlaces.length, questions: newQuestions.length };
}

/** 힌트(J열)가 빈 문제 줄에 예시 힌트를 넣습니다. 장소ID+순서로 짝을 찾아요. */
function fillMissingHints_(sheet) {
  var last = sheet.getLastRow();
  if (last < 2) return;
  var hintCol = QUESTION_HEADERS.indexOf('힌트') + 1;
  var sample = {};
  SAMPLE_QUESTIONS.forEach(function (r) { sample[r[0] + '#' + r[2]] = r[hintCol - 1]; });
  var rows = sheet.getRange(2, 1, last - 1, hintCol).getValues();
  var hints = rows.map(function (r) {
    var now = String(r[hintCol - 1] || '').trim();
    return [now || sample[String(r[0]).trim() + '#' + Number(r[2])] || ''];
  });
  sheet.getRange(2, hintCol, hints.length, 1).setValues(hints);
}

function readKeys_(sheet, keyOf) {
  var keys = {};
  var last = sheet.getLastRow();
  if (last < 2) return keys;
  sheet.getRange(2, 1, last - 1, sheet.getLastColumn()).getValues().forEach(function (r) {
    keys[keyOf(r)] = true;
  });
  return keys;
}

function appendRows_(sheet, rows, width) {
  if (!rows.length) return;
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, width).setValues(rows);
}

/** '장소' 탭 설정. 지도에 보일 장소와 축제 목록입니다. */
function setupPlaceSheet_(ss) {
  var sheet = getOrCreateSheet_(ss, SHEET_PLACES, 0);
  writeHeaders_(sheet, PLACE_HEADERS, '#CDEFE8');
  var rows = sheet.getMaxRows() - 1;

  function listRule(values, help) {
    return SpreadsheetApp.newDataValidation().requireValueInList(values, true)
      .setAllowInvalid(false).setHelpText(help).build();
  }
  sheet.getRange(2, 4, rows, 1).setDataValidation(listRule(['장소', '축제'], '장소 또는 축제'));
  sheet.getRange(2, 5, rows, 1).setDataValidation(listRule(GU_LIST, '대전의 5개 구 중 하나'));
  sheet.getRange(2, 9, rows, 1).setDataValidation(listRule(['위', '아래', '왼쪽', '오른쪽'], '점에서 이름표를 어느 쪽에 둘지 (겹치면 바꿔 보세요)'));
  sheet.getRange(2, 10, rows, 1).setDataValidation(listRule(['O', 'X'], 'O면 지도에 보임, X면 숨김'));
  var xyRule = SpreadsheetApp.newDataValidation().requireNumberBetween(0, 640)
    .setAllowInvalid(false).setHelpText('지도 위 실제 위치 (가로 0~640, 세로 0~640)').build();
  sheet.getRange(2, 7, rows, 2).setDataValidation(xyRule);

  var widths = [100, 170, 130, 60, 70, 420, 60, 60, 70, 50];
  for (var i = 0; i < widths.length; i++) sheet.setColumnWidth(i + 1, widths[i]);
  sheet.getRange('F:F').setWrap(true);
  sheet.getRange('D:E').setHorizontalAlignment('center');
  sheet.getRange('G:J').setHorizontalAlignment('center');
  sheet.getRange(1, 1, sheet.getMaxRows(), PLACE_HEADERS.length).setVerticalAlignment('top');
}

/** '문제' 탭 설정. */
function setupQuestionSheet_(ss) {
  var sheet = getOrCreateSheet_(ss, SHEET_QUESTIONS, 1);
  writeHeaders_(sheet, QUESTION_HEADERS, '#FFE7B3');

  // 정답 칸은 글자 그대로 보관 (숫자·날짜로 바뀌지 않게)
  sheet.getRange('E:E').setNumberFormat('@');

  // 사용 칸은 O / X 중에서 고르기
  var useRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['O', 'X'], true)
    .setAllowInvalid(false)
    .setHelpText('O면 출제, X면 숨김')
    .build();
  sheet.getRange(2, 9, sheet.getMaxRows() - 1, 1).setDataValidation(useRule);

  // 순서 칸은 1 이상의 정수
  var orderRule = SpreadsheetApp.newDataValidation()
    .requireNumberGreaterThanOrEqualTo(1)
    .setAllowInvalid(false)
    .setHelpText('장소 안에서 문제 순서 (1, 2, 3 …)')
    .build();
  sheet.getRange(2, 3, sheet.getMaxRows() - 1, 1).setDataValidation(orderRule);

  // 보기 좋게: 열 너비와 줄바꿈
  var widths = [90, 140, 60, 360, 200, 420, 160, 160, 60, 360];
  for (var i = 0; i < widths.length; i++) {
    sheet.setColumnWidth(i + 1, widths[i]);
  }
  sheet.getRange('D:D').setWrap(true);
  sheet.getRange('F:F').setWrap(true);
  sheet.getRange('J:J').setWrap(true); // 힌트: 한 번 틀리면 보여 주는 결정적 힌트
  sheet.getRange('C:C').setHorizontalAlignment('center');
  sheet.getRange('I:I').setHorizontalAlignment('center');
  sheet.getRange(1, 1, sheet.getMaxRows(), QUESTION_HEADERS.length).setVerticalAlignment('top');
}

/** '결과' 탭 설정. 학생 답이 자동으로 쌓이는 곳입니다. */
function setupResultSheet_(ss) {
  var sheet = getOrCreateSheet_(ss, SHEET_RESULTS, 2);
  writeHeaders_(sheet, RESULT_HEADERS, '#D6EFD8');

  sheet.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  sheet.getRange('F:F').setNumberFormat('@'); // 학생답은 글자 그대로

  var widths = [160, 100, 140, 80, 60, 200, 80];
  for (var i = 0; i < widths.length; i++) {
    sheet.setColumnWidth(i + 1, widths[i]);
  }
  sheet.getRange('D:E').setHorizontalAlignment('center');
  sheet.getRange('G:G').setHorizontalAlignment('center');

  // 정답여부 O는 초록, X는 주황
  var range = sheet.getRange('G2:G');
  var rules = [
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('O').setBackground('#D6EFD8').setRanges([range]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('X').setBackground('#FFE0C2').setRanges([range]).build()
  ];
  sheet.setConditionalFormatRules(rules);

  // 필터: 이름·장소별로 보기 쉽게 (이미 있으면 그대로)
  if (!sheet.getFilter()) {
    sheet.getRange(1, 1, sheet.getMaxRows(), RESULT_HEADERS.length).createFilter();
  }

  // 실수로 고치지 않도록 경고 표시 (선생님이 고치려 하면 한 번 물어봄)
  if (sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET).length === 0) {
    sheet.protect()
      .setDescription('자동 기록 탭입니다. 보기만 해 주세요.')
      .setWarningOnly(true);
  }
}

// ===== 도우미 함수 =====
function getOrCreateSheet_(ss, name, index) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name, index);
  }
  return sheet;
}

function writeHeaders_(sheet, headers, color) {
  sheet.getRange(1, 1, 1, headers.length)
    .setValues([headers])
    .setFontWeight('bold')
    .setBackground(color)
    .setHorizontalAlignment('center');
  sheet.setFrozenRows(1);
}

/** 처음 만든 시트에 있는 빈 '시트1'(Sheet1)을 지웁니다. 내용이 있으면 그대로 둡니다. */
function removeEmptyDefaultSheet_(ss) {
  ['시트1', 'Sheet1'].forEach(function (name) {
    var sheet = ss.getSheetByName(name);
    if (sheet && sheet.getLastRow() === 0 && ss.getSheets().length > 1) {
      ss.deleteSheet(sheet);
    }
  });
}
