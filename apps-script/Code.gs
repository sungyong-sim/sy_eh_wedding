// 구글 시트 > 확장 프로그램 > Apps Script 에 붙여넣기
// 첫 번째 시트(방명록) 열: id | name | msg | pwHash | date | hidden
// 참석여부 시트는 첫 제출 때 자동 생성
const SHEET = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];

function hash(pw) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(pw || "")));
}
function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  const rows = SHEET.getDataRange().getValues().slice(1);
  const list = rows
    .filter(r => r[0] && !r[5]) // hidden 칸에 값이 있으면 숨김
    .map(r => ({ id: String(r[0]), name: r[1], msg: r[2], date: r[4] }))
    .reverse();
  return out(list);
}

function doPost(e) {
  const b = JSON.parse(e.postData.contents);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    if (b.action === "add") {
      const name = String(b.name || "").slice(0, 20).trim();
      const msg = String(b.msg || "").slice(0, 300).trim();
      if (!name || !msg) return out({ ok: false });
      const date = Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy.MM.dd");
      SHEET.appendRow([Utilities.getUuid(), name, msg, hash(b.pw), date, ""]);
      return out({ ok: true });
    }
    if (b.action === "rsvp") {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const sh = ss.getSheetByName("참석여부") || ss.insertSheet("참석여부");
      if (sh.getLastRow() === 0) sh.appendRow(["제출시각", "구분", "성함", "참석", "인원", "식사"]);
      const name = String(b.name || "").slice(0, 20).trim();
      if (!name) return out({ ok: false });
      const at = Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy.MM.dd HH:mm");
      sh.appendRow([at, String(b.side || ""), name, String(b.attend || ""), Number(b.count) || 0, String(b.meal || "")]);
      return out({ ok: true });
    }
    if (b.action === "delete") {
      const data = SHEET.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]) === String(b.id)) {
          if (!b.pw || data[i][3] !== hash(b.pw)) return out({ ok: false });
          SHEET.deleteRow(i + 1);
          return out({ ok: true });
        }
      }
    }
    return out({ ok: false });
  } finally { lock.releaseLock(); }
}
