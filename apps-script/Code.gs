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
 */

const MENU_HEADERS = ["학번", "이름", "파", "치킨 브랜드", "치킨 메뉴", "뼈/순살", "음료", "엽떡 메뉴", "엽떡 맵기", "제출 시각", "제출 횟수"];

// 날짜 조사 후보일 (date.html 의 DATES 와 같아야 함)
const DATES = ["12/15(화)", "12/16(수)", "12/18(금)", "12/21(월)", "12/22(화)", "12/23(수)", "12/24(목)"];
const DATE_HEADERS = ["학번", "이름"].concat(DATES, ["가장 좋은 날", "가능한 날 수", "특이사항", "제출 시각", "제출 횟수"]);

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

    if (d.type === "date") {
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
function upsert(ss, sheetName, logName, headers, id, row) {
  const sheet = getSheet(ss, sheetName, headers);
  const log = getSheet(ss, logName, headers);
  log.appendRow(row);

  const width = headers.length; // 마지막 칸은 제출 횟수
  const last = sheet.getLastRow();
  let target = -1;
  if (last > 1) {
    const ids = sheet.getRange(2, 1, last - 1, 1).getDisplayValues();
    for (let i = 0; i < ids.length; i++) if (ids[i][0] === id) { target = i + 2; break; }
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
  return json({ ok: true, msg: "3-3 조사 서버 작동 중", version: 2 });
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

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
