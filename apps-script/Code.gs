// 봉사자 시간표 웹 앱 — JSON 연동 API
// 원본 프로젝트(봉사자 인앱)의 함수를 그대로 두고 doGet/doPost JSON 엔드포인트만 더했습니다.
// 화면은 GitHub Pages의 정적 페이지가 fetch()로 이 API를 부릅니다.
const SHEET_ID = "1I449ppS-trqpgzAEBy3a_D39Z7XQGspKyxRA4QtRLR8";

/* ---------------- JSON 엔드포인트 ---------------- */

// GET …/exec?fn=getTexts
// GET …/exec?fn=getSchedule&name=백승모
function doGet(e) {
  const p = (e && e.parameter) || {};
  const fn = String(p.fn || "").trim();
  if (!fn) {
    return json_({ ok: true, api: "봉사자 시간표 연동 API",
      functions: ["getTexts", "getSchedule", "getAllSchedules", "addVolunteer", "deleteVolunteer",
        "verifyPin", "saveSchedule", "saveText", "renameVolunteer"] });
  }
  try {
    if (fn === "getSchedule") return json_(getSchedule(p.name || ""));
    if (fn === "getTexts") return json_(getTexts());
    return json_({ error: "알 수 없는 요청입니다: " + fn });
  } catch (err) {
    return json_({ error: String((err && err.message) || err) });
  }
}

// POST …/exec  body(JSON): { fn, args: [...] }
function doPost(e) {
  let body;
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
  } catch (err) {
    return json_({ error: "요청을 읽지 못했습니다." });
  }
  const fn = String(body.fn || "");
  const args = Array.isArray(body.args) ? body.args : [];
  try {
    if (fn === "verifyPin") return json_(verifyPin(args[0]));
    if (fn === "saveSchedule") return json_(saveSchedule(args[0], args[1], args[2], args[3], args[4]));
    if (fn === "saveText") return json_(saveText(args[0], args[1], args[2]));
    if (fn === "renameVolunteer") return json_(renameVolunteer(args[0], args[1], args[2]));
    if (fn === "getAllSchedules") return json_(getAllSchedules(args[0]));
    if (fn === "addVolunteer") return json_(addVolunteer(args[0], args[1]));
    if (fn === "deleteVolunteer") return json_(deleteVolunteer(args[0], args[1]));
    return json_({ error: "알 수 없는 요청입니다: " + fn });
  } catch (err) {
    return json_({ error: String((err && err.message) || err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- 원본과 같은 읽기 ---------------- */

// 이름과 같은 탭을 읽어 그 사람의 일정만 돌려줍니다. 없으면 null.
function getSchedule(name) {
  const wanted = String(name).trim().normalize("NFC");
  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheets()
    .find(s => s.getName().trim().normalize("NFC") === wanted);
  if (!sheet) return null;
  const days = parseSheet(sheet.getDataRange().getDisplayValues());
  return days;
}

// 날짜 줄 바로 아래 줄을 그 날짜의 일정으로 읽습니다.
function monthOf(rows) {
  const m = String((rows[0] || [])[0] || "").match(/(\d{1,2})\s*월/);
  return m && m[1] >= 1 && m[1] <= 12 ? Number(m[1]) : 12;
}
function lastDayOf(month) {
  return new Date(month >= 9 ? 2026 : 2027, month, 0).getDate();
}

// out[0]에는 몇 월 시간표인지 담습니다.
function parseSheet(rows) {
  const month = monthOf(rows), last = lastDayOf(month);
  const out = { 0: { month: month } };
  for (let r = 0; r + 1 < rows.length; r++) {
    const dates = rows[r].slice(0, 5).map(v => /^\d{1,2}$/.test(String(v).trim()) ? Number(v) : null);
    if (!dates.some(d => d)) continue;
    const lastWeek = dates.includes(last);
    dates.forEach((d, i) => {
      // 마지막 날이 있는 주의 날짜 없는 금요일 칸은 (마지막 날 + 1)번으로 읽습니다.
      if (!d && lastWeek && i === 4 && String(rows[r + 1][i] || "").trim() === "휴일") out[last + 1] = { hol: 1 };
      if (!d || d > last) return;
      const text = String(rows[r + 1][i] || "").split("\n").map(x => x.trim())
        .filter(x => x && !x.startsWith("대기장소")).join(" ");
      if (text === "휴일") { out[d] = { hol: 1 }; return; }
      if (!text || /^x$/i.test(text)) return;
      const time = text.match(/\d{1,2}:\d{2}\s*~\s*\d{1,2}:\d{2}/);
      const place = (time ? text.replace(time[0], "") : "").trim()
        .replace(/^\((.*)\)$/, "$1").replace(/수업\s*-\s*/, "수업 · ");
      out[d] = { t: time ? time[0].replace(/\s/g, "") : text, p: place };
    });
  }
  return out;
}

/* ---------------- 관리자: 전체 조회 · 추가 · 삭제 ---------------- */

// 탭 이름을 비교하기 좋게 다듬습니다.
function sheetKey_(name) {
  return String(name || "").trim().normalize("NFC");
}

// 시간표 탭인지(날짜 줄이 있는지) 확인합니다.
function hasDateRow_(rows) {
  for (let r = 0; r + 1 < rows.length; r++) {
    const dates = rows[r].slice(0, 5).map(v => /^\d{1,2}$/.test(String(v).trim()) ? Number(v) : null);
    if (dates.filter(d => d).length >= 2) return true;
  }
  return false;
}

// 모든 시간표 탭을 읽어 { volunteers: [이름], schedules: { 이름: 일정 } } 으로 돌려줍니다.
function readAll_(ss) {
  const volunteers = [], schedules = {};
  ss.getSheets().forEach(sh => {
    const rows = sh.getDataRange().getDisplayValues();
    if (!hasDateRow_(rows)) return;
    const name = sheetKey_(sh.getName());
    schedules[name] = parseSheet(rows);
    volunteers.push(name);
  });
  return { volunteers: volunteers, schedules: schedules };
}

// 관리자 모드: 봉사자 전원의 시간표를 한 번에 돌려줍니다.
function getAllSchedules(pin) {
  const denied = checkPin(pin);
  if (denied) return { error: denied };
  return readAll_(SpreadsheetApp.openById(SHEET_ID));
}

// 새 봉사자 이름을 검사합니다.
function cleanName_(name) {
  const next = String(name || "").replace(/\s/g, "").replace(/님$/, "").normalize("NFC").slice(0, 20);
  if (!next) return { error: "이름을 입력해 주세요." };
  if (/[\[\]\*\?:\/\\']/.test(next)) return { error: "이름에 쓸 수 없는 글자가 있습니다. ( [ ] * ? : / \\ ' )" };
  return { name: next };
}

// 관리자 모드: 봉사자 추가 — 기존 봉사자 탭 하나를 복사해 새 이름의 탭을 만듭니다.
// 일정 칸은 모두 비우고 '휴일'만 남깁니다. 수식은 값으로 고정해 다른 탭을 따라가지 않게 합니다.
function addVolunteer(name, pin) {
  const denied = checkPin(pin);
  if (denied) return { error: denied };
  const checked = cleanName_(name);
  if (checked.error) return { error: checked.error };
  const next = checked.name;

  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheets = ss.getSheets();
  if (sheets.some(s => sheetKey_(s.getName()) === next)) return { error: "‘" + next + "’ 이름의 탭이 이미 있습니다." };

  // 복사할 원본: 날짜 줄이 있는 첫 봉사자 탭
  let tpl = null, tplRows = null;
  for (const s of sheets) {
    const rows = s.getDataRange().getDisplayValues();
    if (hasDateRow_(rows)) { tpl = s; tplRows = rows; break; }
  }
  if (!tpl) return { error: "복사할 봉사자 시트가 없습니다. 시트를 하나 만든 뒤 다시 시도해 주세요." };

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = tpl.copyTo(ss);
    sheet.setName(next);

    // 제목: "{이름} 님  12월"
    sheet.getRange(1, 1).setValue(next + " 님  " + monthOf(tplRows) + "월");

    // 복사된 수식이 다른 탭을 따라가지 않도록 모두 값으로 고정
    const pinned = sheet.getDataRange();
    const formulas = pinned.getFormulas(), shown = pinned.getDisplayValues();
    for (let i = 0; i < formulas.length; i++) {
      for (let j = 0; j < formulas[i].length; j++) {
        if (formulas[i][j]) sheet.getRange(i + 1, j + 1).setValue(shown[i][j]);
      }
    }

    // 일정 칸 비우기 — '휴일'만 남깁니다.
    const rows = sheet.getDataRange().getDisplayValues();
    for (let r = 0; r + 1 < rows.length; r++) {
      const dates = rows[r].slice(0, 5).map(v => /^\d{1,2}$/.test(String(v).trim()) ? Number(v) : null);
      if (!dates.some(d => d)) continue;
      for (let c = 0; c < 5; c++) {
        const text = String(rows[r + 1][c] || "");
        if (!text.trim()) continue;
        const cell = sheet.getRange(r + 2, c + 1);
        if (text.split("\n").some(x => x.trim() === "휴일")) cell.setValue("휴일");
        else cell.clearContent();
      }
    }

    SpreadsheetApp.flush();
    return readAll_(ss);
  } finally {
    lock.releaseLock();
  }
}

// 관리자 모드: 봉사자 삭제 — 이름과 같은 탭을 지웁니다. (탭이 하나뿐이면 삭제 불가)
function deleteVolunteer(name, pin) {
  const denied = checkPin(pin);
  if (denied) return { error: denied };
  const checked = cleanName_(name);
  const wanted = checked.error ? sheetKey_(name) : checked.name;

  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheets = ss.getSheets();
  const sheet = sheets.find(s => sheetKey_(s.getName()) === wanted);
  if (!sheet) return { error: "시트에서 ‘" + wanted + "’ 탭을 찾지 못했습니다." };
  if (sheets.length <= 1) return { error: "시트가 하나뿐이라 삭제할 수 없습니다." };

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    ss.deleteSheet(sheet);
    SpreadsheetApp.flush();
    return readAll_(ss);
  } finally {
    lock.releaseLock();
  }
}

/* ---------------- 원본과 같은 저장 ---------------- */

// 화면에서 수정한 일정을 시트에 저장합니다.
// 비밀번호는 프로젝트 설정 > 스크립트 속성의 EDIT_PIN 값입니다.
function saveSchedule(name, day, time, place, pin) {
  const denied = checkPin(pin);
  if (denied) return { error: denied };

  time = String(time).replace(/\s/g, "");
  place = String(place).replace(/[\r\n]+/g, " ").trim().slice(0, 40);
  if (time && time !== "휴일" && !/^\d{1,2}:\d{2}~\d{1,2}:\d{2}$/.test(time)) return { error: "시간은 1:40~3:20 처럼 입력해 주세요." };
  if (!time && place) return { error: "시간을 함께 입력해 주세요." };

  const wanted = String(name).trim().normalize("NFC");
  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheets()
    .find(s => s.getName().trim().normalize("NFC") === wanted);
  if (!sheet) return { error: "시트에서 이름 탭을 찾지 못했습니다." };

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const rows = sheet.getDataRange().getDisplayValues();
    for (let r = 0; r < rows.length; r++) {
      const dates = rows[r].slice(0, 5).map(v => /^\d{1,2}$/.test(String(v).trim()) ? Number(v) : null);
      const col = dates.indexOf(Number(day));
      const last = lastDayOf(monthOf(rows));
      if (col < 0 && !(Number(day) === last + 1 && dates.includes(last))) continue;
      const cell = sheet.getRange(r + 2, (col < 0 ? 4 : col) + 1);
      detachLinks(sheet, r + 2, (col < 0 ? 4 : col) + 1);
      const keep = cell.getDisplayValue().split("\n").filter(x => x.trim().startsWith("대기장소"));
      const lines = time ? [time] : [];
      if (place && time !== "휴일") lines.push("(" + place.replace(" · ", "-") + ")");
      cell.setValue(lines.concat(time && time !== "휴일" ? keep : []).join("\n"));
      SpreadsheetApp.flush();
      return { days: parseSheet(sheet.getDataRange().getDisplayValues()) };
    }
    return { error: "시트에서 해당 날짜를 찾지 못했습니다." };
  } finally {
    lock.releaseLock();
  }
}

// 다른 탭의 칸이 이 칸을 수식(예: =이희행!E10)으로 따라오고 있으면,
// 고치기 전에 그 칸들을 현재 값으로 고정해서 같이 바뀌지 않게 합니다.
function detachLinks(sheet, row, col) {
  const esc = s => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  let letter = "", n = col;
  while (n > 0) { letter = String.fromCharCode(65 + (n - 1) % 26) + letter; n = Math.floor((n - 1) / 26); }
  const name = sheet.getName();
  const ref = new RegExp("(?:^|[^A-Za-z0-9_])(?:'" + esc(name.replace(/'/g, "''")) + "'|" + esc(name) + ")!\\$?" + letter + "\\$?" + row + "(?![0-9])");
  SpreadsheetApp.openById(SHEET_ID).getSheets().forEach(other => {
    if (other.getSheetId() === sheet.getSheetId()) return;
    const range = other.getDataRange();
    const formulas = range.getFormulas(), shown = range.getDisplayValues();
    formulas.forEach((fr, i) => fr.forEach((f, j) => {
      if (f && ref.test(f)) other.getRange(range.getRow() + i, range.getColumn() + j).setValue(shown[i][j]);
    }));
  });
}

// 수정 모드를 켜기 전에 암호가 맞는지 먼저 확인합니다.
function verifyPin(pin) {
  const denied = checkPin(pin);
  return denied ? { error: denied } : { ok: 1 };
}

function checkPin(pin) {
  const saved = PropertiesService.getScriptProperties().getProperty("EDIT_PIN");
  if (!saved) return "수정 비밀번호가 아직 설정되지 않았습니다.";
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get("fails") || 0);
  if (fails >= 10) return "비밀번호를 여러 번 틀렸습니다. 10분 뒤에 다시 해 주세요.";
  if (String(pin) !== saved.trim()) {
    cache.put("fails", String(fails + 1), 600);
    return "비밀번호가 맞지 않습니다.";
  }
  return null;
}

// 화면의 제목, 안내 문구, 버튼 이름 등은 스크립트 속성에 TEXT_ 로 저장합니다.
function getTexts() {
  const all = PropertiesService.getScriptProperties().getProperties();
  const out = {};
  Object.keys(all).forEach(k => { if (k.startsWith("TEXT_")) out[k.slice(5)] = all[k]; });
  return out;
}

function saveText(key, value, pin) {
  const denied = checkPin(pin);
  if (denied) return { error: denied };
  if (!/^[a-z0-9]{1,12}$/.test(key)) return { error: "수정할 수 없는 항목입니다." };
  const props = PropertiesService.getScriptProperties();
  const text = String(value).trim().slice(0, 100);
  if (text) props.setProperty("TEXT_" + key, text);
  else props.deleteProperty("TEXT_" + key); // 비우면 원래 문구로 돌아갑니다.
  return { texts: getTexts() };
}

// 이름을 바꾸면 시트의 탭 이름과 첫 줄 제목이 함께 바뀝니다.
function renameVolunteer(oldName, newName, pin) {
  const denied = checkPin(pin);
  if (denied) return { error: denied };
  const next = String(newName).replace(/\s/g, "").normalize("NFC").slice(0, 20);
  if (!next || /[\[\]*?:/\\']/.test(next)) return { error: "사용할 수 없는 이름입니다." };
  const sheets = SpreadsheetApp.openById(SHEET_ID).getSheets();
  const find = n => sheets.find(s => s.getName().trim().normalize("NFC") === n);
  const sheet = find(String(oldName));
  if (!sheet) return { error: "시트에서 이름 탭을 찾지 못했습니다." };
  if (find(next)) return { error: "같은 이름의 탭이 이미 있습니다." };
  sheet.setName(next);
  const title = sheet.getRange(1, 1);
  title.setValue(title.getDisplayValue().replace(String(oldName), next));
  return { name: next };
}
