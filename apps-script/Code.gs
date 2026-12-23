// 봉사자 시간표 웹 앱 — JSON 연동 API
// 원본 프로젝트(봉사자 인앱)의 함수를 그대로 두고 doGet/doPost JSON 엔드포인트만 더했습니다.
// 화면은 GitHub Pages의 정적 페이지가 fetch()로 이 API를 부릅니다.
const SHEET_ID = "1I449ppS-trqpgzAEBy3a_D39Z7XQGspKyxRA4QtRLR8";
// 12월 외의 달(2027년 1월·2월 …) 일정을 담는 탭 이름과 머리줄
const MONTH_TAB = "월별일정";
const MONTH_HEADER = ["연월", "봉사자", "일", "시간", "장소"];

/* ---------------- JSON 엔드포인트 ---------------- */

// GET …/exec?fn=getTexts
// GET …/exec?fn=getSchedule&name=백승모
function doGet(e) {
  const p = (e && e.parameter) || {};
  const fn = String(p.fn || "").trim();
  if (!fn) {
    return json_({ ok: true, api: "봉사자 시간표 연동 API",
      functions: ["getTexts", "getSchedule", "getAllSchedules", "addVolunteer", "deleteVolunteer",
        "verifyPin", "verifyEditPin", "saveSchedule", "saveBatch", "saveText", "renameVolunteer"] });
  }
  try {
    if (fn === "getSchedule") return json_(getSchedule(p.name || "", p.ym || ""));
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
    if (fn === "verifyEditPin") return json_(verifyEditPin(args[0]));
    if (fn === "saveSchedule") return json_(saveSchedule(args[0], args[1], args[2], args[3], args[4], args[5]));
    if (fn === "saveBatch") return json_(saveBatch(args[0], args[1], args[2]));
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
//   ym을 주면 그 달의 일정만 돌려줍니다. (예: ?fn=getSchedule&name=백승모&ym=2027-01)
//   ym이 없거나 그 사람 탭이 담고 있는 달(12월)이면 예전과 똑같은 12월 일정에
//   월별일정 탭에 저장된 다른 달 일정을 extraMonths 로 함께 담아 돌려줍니다.
function getSchedule(name, ym) {
  const wanted = String(name).trim().normalize("NFC");
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheets().find(s => s.getName().trim().normalize("NFC") === wanted);
  if (!sheet) return null;
  const rows = sheet.getDataRange().getDisplayValues();
  const base = baseYmOf_(rows);
  const others = monthDaysOf_(ss, wanted);
  delete others[base];
  const asked = String(ym || "").trim();
  if (isYm_(asked) && asked !== base) {
    const p = parseYm_(asked);
    return others[asked] || { 0: { year: p.y, month: p.m } };
  }
  const days = parseSheet(rows);
  days.extraMonths = others;
  return days;
}

/* ---------------- 여러 달(월별일정) 지원 ----------------
   봉사자 탭(이희행·신영교·백승모·김수현·최경선)은 2026년 12월 시간표 그대로 둡니다.
   2027년 1월·2월처럼 다른 달 일정은 같은 스프레드시트의 `월별일정` 탭에
   (연월 · 봉사자 · 일 · 시간 · 장소) 한 줄씩 저장합니다.
   이 탭에는 1~31 날짜 줄이 없으므로 readAll_/hasDateRow_ 가 봉사자 탭으로 잘못 읽지 않습니다. */

function pad2_(n) { return (n < 10 ? "0" : "") + n; }
// 탭의 첫 줄에서 읽은 달 → 연월 글자 (9~12월은 2026년, 1~8월은 2027년)
function ymOfMonth_(month) { return (month >= 9 ? 2026 : 2027) + "-" + pad2_(month); }
function isYm_(v) {
  const m = String(v || "").trim().match(/^(\d{4})-(\d{1,2})$/);
  return !!(m && Number(m[2]) >= 1 && Number(m[2]) <= 12);
}
function parseYm_(v) {
  const m = String(v || "").trim().match(/^(\d{4})-(\d{1,2})$/);
  return m ? { y: Number(m[1]), m: Number(m[2]) } : null;
}
function baseYmOf_(rows) { return ymOfMonth_(monthOf(rows)); }

// 월별일정 탭 — 없으면 만듭니다(머리줄 연월·봉사자·일·시간·장소).
function monthSheet_(ss, create) {
  let sh = ss.getSheets().find(s => s.getName().trim() === MONTH_TAB);
  if (!sh && create) {
    sh = ss.insertSheet(MONTH_TAB);
    sh.getRange(1, 1, 1, MONTH_HEADER.length).setValues([MONTH_HEADER]).setFontWeight("bold");
    sh.setFrozenRows(1);
  }
  return sh || null;
}

// 월별일정 탭의 줄 → [{ ym, name, day, t, p }]
function monthRows_(ss) {
  const sh = monthSheet_(ss, false);
  if (!sh) return [];
  const rows = sh.getDataRange().getDisplayValues();
  const out = [];
  for (let i = 1; i < rows.length; i++) {
    const ym = String(rows[i][0] || "").trim();
    const name = String(rows[i][1] || "").trim().normalize("NFC");
    const day = Number(String(rows[i][2] || "").trim());
    if (!isYm_(ym) || !name || !day) continue;
    out.push({ ym: ym, name: name, day: day,
      t: String(rows[i][3] || "").trim(), p: String(rows[i][4] || "").trim() });
  }
  return out;
}

// 한 사람의 다른 달 일정 → { "2027-01": { 0:{year,month}, 4:{t,p}, … } }
function monthDaysOf_(ss, name) {
  const out = {};
  monthRows_(ss).forEach(r => {
    if (r.name !== name) return;
    const p = parseYm_(r.ym);
    if (!out[r.ym]) out[r.ym] = { 0: { year: p.y, month: p.m } };
    if (r.t || r.p) out[r.ym][r.day] = { t: r.t, p: r.p };
  });
  return out;
}

// 모든 사람의 다른 달 일정 → { "2027-01": { 이름: { 0:{…}, 4:{t,p}, … } } }
function monthsMap_(ss) {
  const out = {};
  monthRows_(ss).forEach(r => {
    const p = parseYm_(r.ym);
    const byName = out[r.ym] || (out[r.ym] = {});
    const days = byName[r.name] || (byName[r.name] = { 0: { year: p.y, month: p.m } });
    if (r.t || r.p) days[r.day] = { t: r.t, p: r.p };
  });
  return out;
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
  const denied = checkViewPin(pin);
  if (denied) return { error: denied };
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const all = readAll_(ss);
  all.months = monthsMap_(ss);   // 12월 외의 달(월별일정 탭) 일정
  return all;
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
  const denied = checkEditPin(pin);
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
  const denied = checkEditPin(pin);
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
// 편집 비밀번호는 프로젝트 설정 > 스크립트 속성의 ADMIN_EDIT_PIN 값입니다.
// (열람용 공유 암호 EDIT_PIN 으로는 쓰기 API가 한 건도 통과하지 못합니다.)
//   ym(연월)이 없거나 그 사람 탭이 담고 있는 달(12월)이면 기존처럼 그 탭의 칸에 씁니다.
//   ym이 2027-01 등 다른 달이면 `월별일정` 탭에 한 줄로 저장합니다.
function saveSchedule(name, day, time, place, pin, ym) {
  const denied = checkEditPin(pin);
  if (denied) return { error: denied };

  time = String(time).replace(/\s/g, "");
  place = String(place).replace(/[\r\n]+/g, " ").trim().slice(0, 40);
  if (time && time !== "휴일" && !/^\d{1,2}:\d{2}~\d{1,2}:\d{2}$/.test(time)) return { error: "시간은 1:40~3:20 처럼 입력해 주세요." };
  if (!time && place) return { error: "시간을 함께 입력해 주세요." };

  const wanted = String(name).trim().normalize("NFC");
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheets()
    .find(s => s.getName().trim().normalize("NFC") === wanted);
  if (!sheet) return { error: "시트에서 이름 탭을 찾지 못했습니다." };

  // 12월이 아닌 달 — 월별일정 탭에 저장합니다.
  const base = baseYmOf_(sheet.getDataRange().getDisplayValues());
  const asked = String(ym || "").trim();
  const target = isYm_(asked) ? asked : base;
  if (target !== base) return saveMonth_(ss, wanted, target, Number(day), time, place);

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
      return { name: wanted, ym: base, days: parseSheet(sheet.getDataRange().getDisplayValues()) };
    }
    return { error: "시트에서 해당 날짜를 찾지 못했습니다." };
  } finally {
    lock.releaseLock();
  }
}

// 12월 외의 달 — 월별일정 탭에서 (연월, 봉사자, 일) 줄을 찾아 고치거나 지웁니다.
// 시간이 비어 있으면(!time) 그 날 줄을 지웁니다.
function saveMonth_(ss, name, ym, day, time, place) {
  if (!(day >= 1 && day <= 31)) return { error: "날짜를 확인해 주세요." };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = monthSheet_(ss, true);
    const rows = sh.getDataRange().getDisplayValues();
    let hit = -1;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || "").trim() === ym &&
          String(rows[i][1] || "").trim().normalize("NFC") === name &&
          Number(String(rows[i][2] || "").trim()) === day) { hit = i + 1; break; }
    }
    if (!time) {
      if (hit > 0) sh.deleteRow(hit);
    } else if (hit > 0) {
      sh.getRange(hit, 1, 1, 5).setValues([[ym, name, day, time, place || ""]]);
    } else {
      sh.appendRow([ym, name, day, time, place || ""]);
    }
    SpreadsheetApp.flush();
    const p = parseYm_(ym);
    const mine = monthDaysOf_(ss, name);
    return { name: name, ym: ym,
      days: mine[ym] || { 0: { year: p.y, month: p.m } } };
  } finally {
    lock.releaseLock();
  }
}

/* ---------------- 일괄 저장 (블럭 붙여넣기 · 채우기 손잡이) ----------------
   items: [{name, day, time, place}, …] — 한 번의 요청으로 여러 칸을 저장합니다.
   암호 확인 1회 · 잠금 1회 · 시트 열기/읽기 1회로 처리해, 칸마다 saveSchedule을 부르던 때보다
   훨씬 빠릅니다. ym이 그 사람 탭의 달(2026-12)이면 탭 칸에, 다른 달이면 `월별일정` 탭에 반영합니다.
   시간이 빈 항목(!time)은 그 날 일정을 지웁니다.
   돌려주는 값: { ok:1, ym, schedules:{이름:그 달 일정}, months:{연월:{이름:일정}} }
   → 화면은 이 값으로 바로 다시 그려서 따로 읽지 않습니다. */
function saveBatch(items, pin, ym) {
  const denied = checkEditPin(pin);
  if (denied) return { error: denied };
  if (!Array.isArray(items) || !items.length) return { error: "저장할 일정이 없습니다." };

  // 값 검사를 먼저 한 번에 합니다(한 항목이라도 틀리면 아무것도 쓰지 않음).
  const clean = [];
  for (let i = 0; i < items.length; i++) {
    const it = items[i] || {};
    const name = String(it.name || "").trim().normalize("NFC");
    const day = Number(it.day);
    const time = String(it.time == null ? "" : it.time).replace(/\s/g, "");
    const place = String(it.place == null ? "" : it.place).replace(/[\r\n]+/g, " ").trim().slice(0, 40);
    if (!name) return { error: "봉사자 이름이 없습니다." };
    if (!(day >= 1 && day <= 31)) return { error: "날짜를 확인해 주세요." };
    if (time && time !== "휴일" && !/^\d{1,2}:\d{2}~\d{1,2}:\d{2}$/.test(time)) return { error: "시간은 1:40~3:20 처럼 입력해 주세요." };
    if (!time && place) return { error: "시간을 함께 입력해 주세요." };
    clean.push({ name: name, day: day, time: time, place: place });
  }

  const asked = String(ym || "").trim();
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const findSheet = n => ss.getSheets().find(s => s.getName().trim().normalize("NFC") === n);
    const first = findSheet(clean[0].name);
    if (!first) return { error: "시트에서 이름 탭을 찾지 못했습니다." };
    const base = baseYmOf_(first.getDataRange().getDisplayValues());
    const target = isYm_(asked) ? asked : base;

    if (target === base) {
      // 그 달 탭 — 봉사자별로 시트를 한 번만 열어 그 사람 항목을 모두 반영하고 마지막에 한 번 flush.
      const byName = {};
      clean.forEach(it => { (byName[it.name] = byName[it.name] || []).push(it); });
      const out = {};
      Object.keys(byName).forEach(name => {
        const sheet = findSheet(name);
        if (!sheet) throw new Error("시트에서 '" + name + "' 탭을 찾지 못했습니다.");
        const rows = sheet.getDataRange().getDisplayValues();
        const last = lastDayOf(monthOf(rows));
        const changes = [];
        byName[name].forEach(it => {
          for (let r = 0; r + 1 < rows.length; r++) {
            const dates = rows[r].slice(0, 5).map(v => /^\d{1,2}$/.test(String(v).trim()) ? Number(v) : null);
            const col = dates.indexOf(it.day);
            if (col < 0 && !(it.day === last + 1 && dates.includes(last))) continue;
            const c = (col < 0 ? 4 : col) + 1;
            const keep = String(rows[r + 1][c - 1] || "").split("\n").filter(x => x.trim().startsWith("대기장소"));
            const lines = it.time ? [it.time] : [];
            if (it.place && it.time !== "휴일") lines.push("(" + it.place.replace(" · ", "-") + ")");
            const text = lines.concat(it.time && it.time !== "휴일" ? keep : []).join("\n");
            changes.push({ row: r + 2, col: c, text: text });
            rows[r + 1][c - 1] = text;   // 같은 배치 안에서 또 고칠 때 이어지도록 메모리에도 반영
            break;
          }
        });
        if (changes.length) {
          detachLinksMany_(sheet, changes);
          changes.forEach(ch => sheet.getRange(ch.row, ch.col).setValue(ch.text));
        }
        out[name] = parseSheet(rows);
      });
      SpreadsheetApp.flush();
      return { ok: 1, ym: base, schedules: out, months: {} };
    }

    // 다른 달 — `월별일정` 탭을 한 번만 열어 메모리에서 고치고 마지막에 한 번에 씁니다.
    const sh = monthSheet_(ss, true);
    const lastRow = sh.getLastRow();
    const raw = lastRow > 1 ? sh.getRange(2, 1, lastRow - 1, 5).getDisplayValues() : [];
    const map = new Map();
    raw.forEach(r => {
      const y = String(r[0] || "").trim(), n = String(r[1] || "").trim().normalize("NFC");
      const d = Number(String(r[2] || "").trim());
      if (!isYm_(y) || !n || !(d >= 1 && d <= 31)) return;   // 빈 줄·잘못된 줄은 버림
      map.set(y + "|" + n + "|" + d, [y, n, d, String(r[3] || "").trim(), String(r[4] || "").trim()]);
    });
    clean.forEach(it => {
      const key = target + "|" + it.name + "|" + it.day;
      if (!it.time) { map.delete(key); return; }
      map.set(key, [target, it.name, it.day, it.time, it.place || ""]);
    });
    const next = Array.from(map.values());
    if (lastRow > 1) sh.getRange(2, 1, lastRow - 1, 5).clearContent();
    if (next.length) sh.getRange(2, 1, next.length, 5).setValues(next);
    SpreadsheetApp.flush();
    const p = parseYm_(target);
    const byName = {};
    next.forEach(r => {
      if (r[0] !== target) return;
      const days = byName[r[1]] || (byName[r[1]] = { 0: { year: p.y, month: p.m } });
      if (r[3] || r[4]) days[r[2]] = { t: r[3], p: r[4] };
    });
    clean.forEach(it => { if (!byName[it.name]) byName[it.name] = { 0: { year: p.y, month: p.m } }; });
    const months = {};
    months[target] = byName;
    return { ok: 1, ym: target, schedules: {}, months: months };
  } catch (err) {
    return { error: String((err && err.message) || err) };
  } finally {
    lock.releaseLock();
  }
}

// 여러 칸을 한 번에 고정합니다 — 다른 탭이 이 칸들을 수식(예: =이희행!E10)으로 따라올 때,
// 고치기 전 값으로 고정해 같이 바뀌지 않게 합니다. 다른 탭은 한 번만 읽습니다.
function detachLinksMany_(sheet, cells) {
  const esc = s => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const letter = col => { let s = "", n = col; while (n > 0) { s = String.fromCharCode(65 + (n - 1) % 26) + s; n = Math.floor((n - 1) / 26); } return s; };
  const name = sheet.getName();
  const namePat = "(?:'" + esc(name.replace(/'/g, "''")) + "'|" + esc(name) + ")";
  const tests = cells.map(ch => new RegExp("(?:^|[^A-Za-z0-9_])" + namePat + "!\\$?" + letter(ch.col) + "\\$?" + ch.row + "(?![0-9])"));
  SpreadsheetApp.openById(SHEET_ID).getSheets().forEach(other => {
    if (other.getSheetId() === sheet.getSheetId()) return;
    const range = other.getDataRange();
    const formulas = range.getFormulas(), shown = range.getDisplayValues();
    formulas.forEach((fr, i) => fr.forEach((f, j) => {
      if (f && tests.some(t => t.test(f))) other.getRange(range.getRow() + i, range.getColumn() + j).setValue(shown[i][j]);
    }));
  });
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

/* ---------------- 암호 두 가지 (2026-12-23 분리) ----------------
   · 열람(관리자 로그인) 암호 — 스크립트 속성 EDIT_PIN (기존 공유 암호).
     verifyPin · getAllSchedules 같은 읽기만 통과합니다. 쓰기 API는 절대 통과하지 않습니다.
   · 편집 전용 암호 — 스크립트 속성 ADMIN_EDIT_PIN.
     verifyEditPin 으로 확인하고, 시트를 바꾸는 모든 쓰기 API가 이 값으로만 통과합니다.
   실패 횟수 잠금은 열람("fails")·편집("fails_edit")을 따로 셉니다. */

// 관리자 로그인(열람) — EDIT_PIN 확인.
function verifyPin(pin) {
  const denied = checkViewPin(pin);
  return denied ? { error: denied } : { ok: 1 };
}

// 편집 모드 들어가기 전 편집 전용 암호 확인 — ADMIN_EDIT_PIN 확인.
function verifyEditPin(pin) {
  const denied = checkEditPin(pin);
  return denied ? { error: denied } : { ok: 1 };
}

// 열람(관리자 로그인) 암호 확인.
function checkViewPin(pin) {
  return checkPin_(pin, "EDIT_PIN", "fails");
}

// 편집 전용 암호 확인 — 시트를 바꾸는 모든 쓰기 API가 이것만 씁니다.
function checkEditPin(pin) {
  return checkPin_(pin, "ADMIN_EDIT_PIN", "fails_edit");
}

function checkPin_(pin, propName, failKey) {
  const saved = PropertiesService.getScriptProperties().getProperty(propName);
  if (!saved) return "비밀번호가 아직 설정되지 않았습니다.";
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get(failKey) || 0);
  if (fails >= 10) return "비밀번호를 여러 번 틀렸습니다. 10분 뒤에 다시 해 주세요.";
  if (String(pin) !== saved.trim()) {
    cache.put(failKey, String(fails + 1), 600);
    return "비밀번호가 맞지 않습니다.";
  }
  cache.remove(failKey);   // 맞았으면 실패 횟수를 지워, 조금 전 오타가 잠금으로 남지 않게 합니다.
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
  const denied = checkEditPin(pin);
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
  const denied = checkEditPin(pin);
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
