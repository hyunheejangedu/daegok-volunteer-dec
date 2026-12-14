/**
 * 12월 늘봄 봉사자 시간표 — JSON API (읽기 전용)
 *
 * 원본 시트: '26 봉사자 시간표'
 *   https://docs.google.com/spreadsheets/d/1V-UMLUG1V8qkBkBwLkHefYySL2eFHUOWhumHGX_K09A/edit
 *
 * 사용
 *   GET …/exec              → 봉사자 4명 전부
 *   GET …/exec?name=백승모   → 해당 1명
 *
 * 응답
 *   { ok, month, volunteers:[…], updatedAt,
 *     data: [ { name, month, weeks:[[cell|null …5], …], list:[{date, day, content} …] } ] }
 *
 * 화면은 GitHub Pages의 정적 페이지(documents/volunteer-timetable-web/index.html)가
 * 이 주소를 fetch()로 불러 달력으로 그립니다. 시트를 고치면 새로고침만으로 반영됩니다.
 */

var SPREADSHEET_ID = '1V-UMLUG1V8qkBkBwLkHefYySL2eFHUOWhumHGX_K09A';
var TARGET_MONTH = '12월';
var ALLOWED_VOLUNTEERS = ['백승모', '이희행', '김수현', '신영교'];

function doGet(e) {
  try {
    var params = (e && e.parameter) || {};
    var name = String(params.name || '').trim();

    if (name && ALLOWED_VOLUNTEERS.indexOf(name) === -1) {
      return json_({ ok: false, message: '등록된 봉사자 이름이 아닙니다.' });
    }

    var targets = name ? [name] : ALLOWED_VOLUNTEERS;
    var data = targets.map(function (n) { return readOne_(n); });

    return json_({
      ok: true,
      month: TARGET_MONTH,
      volunteers: ALLOWED_VOLUNTEERS,
      updatedAt: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'),
      data: data
    });
  } catch (err) {
    return json_({
      ok: false,
      message: '시간표를 읽는 중 문제가 생겼습니다: ' + (err && err.message ? err.message : err)
    });
  }
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ------------------------------------------------------------------ */
/* 한 사람의 12월 시간표 읽기                                            */
/* ------------------------------------------------------------------ */

function readOne_(name) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    return { name: name, ok: false, message: name + ' 님 시트 탭을 찾을 수 없습니다.' };
  }

  var values = sheet.getDataRange().getDisplayValues();
  var days = ['월', '화', '수', '목', '금'];

  // 1) '12월' 제목 행 찾기 (여러 개면 가장 아래)
  var titleRow = -1;
  for (var r = 0; r < values.length; r++) {
    if (values[r].join(' ').indexOf(TARGET_MONTH) !== -1) titleRow = r;
  }
  if (titleRow === -1) {
    return { name: name, ok: false, message: name + ' 님 탭에서 12월 시간표를 찾지 못했습니다.' };
  }

  // 2) 요일 헤더('월'~'금') 시작 열 찾기 (이희행 님은 B열부터 시작)
  var headerRow = -1;
  var startCol = -1;
  for (var hr = titleRow + 1; hr < Math.min(titleRow + 4, values.length); hr++) {
    for (var c = 0; c < values[hr].length; c++) {
      if (String(values[hr][c]).trim() === '월') {
        headerRow = hr;
        startCol = c;
        break;
      }
    }
    if (headerRow !== -1) break;
  }
  if (headerRow === -1 || startCol === -1) {
    return { name: name, ok: false, message: '요일 헤더(월~금)를 찾지 못했습니다.' };
  }

  // 3) 날짜 행 + 시간표 행을 2행씩 짝지어 읽기
  var weeks = [];
  var list = [];

  for (var row = headerRow + 1; row < values.length; row += 2) {
    var dateRow = values[row] || [];
    var bodyRow = values[row + 1] || [];
    var weekItems = [];
    var hasDateInRow = false;

    for (var d = 0; d < 5; d++) {
      var col = startCol + d;
      var rawDate = String(dateRow[col] || '').replace(/\.0$/, '').trim();
      var rawBody = String(bodyRow[col] || '').trim();

      if (/^\d{1,2}$/.test(rawDate)) {
        hasDateInRow = true;
        var item = { date: Number(rawDate), day: days[d], content: rawBody };
        weekItems.push(item);
        list.push(item);
      } else {
        weekItems.push(null);
      }
    }
    if (hasDateInRow) weeks.push(weekItems);
  }

  return { name: name, ok: true, month: TARGET_MONTH, weeks: weeks, list: list };
}
