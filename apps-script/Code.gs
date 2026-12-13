/**
 * 3-3 조사 - 구글 시트 저장용 Apps Script
 *
 * 메뉴 조사 (index.html)
 * - "응답" 시트: 학번마다 한 줄 (같은 학번이 다시 제출하면 마지막 제출로 덮어씀)
 * - "기록" 시트: 모든 제출을 시간순으로 전부 남김 (확인용)
 *
 * 날짜 조사 (date.html, type: "date")
 * - "날짜" 시트: 학번마다 한 줄 (마지막 제출로 덮어씀)
 * - "날짜기록" 시트: 모든 제출 기록
 *
 * 독서 활동 기록지 (reading.html, type: "reading")
 * - "독서" 시트: 학번 + 책 제목마다 한 줄 (같은 책을 다시 내면 덮어씀, 다른 책은 새 줄)
 * - "독서기록" 시트: 모든 제출 기록
 */

const MENU_HEADERS = ["학번", "이름", "파", "치킨 브랜드", "치킨 메뉴", "뼈/순살", "음료", "엽떡 메뉴", "엽떡 맵기", "제출 시각", "제출 횟수"];

// 날짜 조사 후보일 (date.html 의 DATES 와 같아야 함)
const DATES = ["12/15(화)", "12/16(수)", "12/18(금)", "12/21(월)", "12/22(화)", "12/23(수)", "12/24(목)"];
const DATE_HEADERS = ["학번", "이름"].concat(DATES, ["가장 좋은 날", "가능한 날 수", "특이사항", "제출 시각", "제출 횟수"]);

const READING_HEADERS = ["학번", "이름", "반", "번", "책 제목", "저자", "핵심 개념 중 주목한 부분", "관심 분야·전공과의 연결", "추가 탐구 활동·사고의 변화", "제출 시각", "제출 횟수"];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const id = String(d.id || "").replace(/\D/g, "");
    const name = String(d.name || "").trim();
    if (!/^\d{5}$/.test(id) || !name) return json({ ok: false, error: "학번/이름 오류" });

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const now = new Date();

    if (d.type === "reading") {
      const t = (v, n) => safe(String(v || "").trim().slice(0, n));
      const title = t(d.title, 100);
      if (!title) return json({ ok: false, error: "책 제목 없음" });
      const row = [id, name, Number(id.slice(1, 3)), Number(id.slice(3, 5)), title, t(d.author, 60),
        t(d.focus, 2000), t(d.link, 2000), t(d.further, 2000), now];
      upsert(ss, "독서", "독서기록", READING_HEADERS, id, row, 4); // 학번 + 책 제목(5번째 칸)으로 구분
    } else if (d.type === "date") {
      const avail = d.avail || {};
      const marks = DATES.map(k => avail[k] === "가능" ? "⭕" : (avail[k] === "불가" ? "❌" : ""));
      const okCount = marks.filter(m => m === "⭕").length;
      const row = [id, name].concat(marks, [d.best || "", okCount, String(d.note || "").slice(0, 300), now]);
      upsert(ss, "날짜", "날짜기록", DATE_HEADERS, id, row);
    } else {
      const row = [id, name, d.party || "", d.brand || "", d.flavor || "", d.bone || "", d.drink || "", d.yMenu || "", d.ySpicy || "", now];
      upsert(ss, "응답", "기록", MENU_HEADERS, id, row);
    }
    return json({ ok: true });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// 기록 시트에 한 줄 추가 + 응답 시트에서 같은 학번 줄을 덮어쓰거나 새로 추가
// extraKey: 학번 외에 같은 줄인지 판단할 칸 번호(0부터). 없으면 학번만으로 판단
function upsert(ss, sheetName, logName, headers, id, row, extraKey) {
  const sheet = getSheet(ss, sheetName, headers);
  const log = getSheet(ss, logName, headers);
  log.appendRow(row);

  const width = headers.length; // 마지막 칸은 제출 횟수
  const last = sheet.getLastRow();
  let target = -1;
  if (last > 1) {
    const vals = sheet.getRange(2, 1, last - 1, width).getDisplayValues();
    const norm = v => String(v).replace(/\s+/g, "").replace(/^'/, "");
    for (let i = 0; i < vals.length; i++) {
      if (vals[i][0] !== id) continue;
      if (extraKey != null && norm(vals[i][extraKey]) !== norm(row[extraKey])) continue;
      target = i + 2; break;
    }
  }
  if (target > 0) {
    const count = Number(sheet.getRange(target, width).getValue()) || 1;
    sheet.getRange(target, 1, 1, width).setValues([row.concat([count + 1])]);
  } else {
    target = last + 1;
    sheet.getRange(target, 1).setNumberFormat("@");
    sheet.getRange(target, 1, 1, width).setValues([row.concat([1])]);
  }
}

function doGet() {
  return json({ ok: true, msg: "3-3 조사 서버 작동 중", version: 3 });
}

function getSheet(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
    sh.getRange("A:A").setNumberFormat("@");
    sh.setFrozenRows(1);
  }
  return sh;
}

// =, +, -, @ 로 시작하는 글이 수식으로 바뀌지 않게
function safe(s) {
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
