// 구글 시트 > 확장 프로그램 > Apps Script 에 붙여넣기
// 첫 번째 시트(방명록) 열: id | name | msg | pwHash | date | hidden
// 참석여부 시트는 첫 제출 때 자동 생성
// 하객사진·하트 시트와 드라이브 "하객 사진" 폴더는 setup() 을 한 번 실행하면 생성
const SHEET = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];

function hash(pw) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(pw || "")));
}
function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  if (e && e.parameter && e.parameter.type === "snaps") return out(snapList(String(e.parameter.voter || "")));
  const rows = SHEET.getDataRange().getValues().slice(1);
  const list = rows
    .filter(r => r[0] && !r[5]) // hidden 칸에 값이 있으면 숨김
    .map(r => ({ id: String(r[0]), name: r[1], msg: r[2], date: r[4] }))
    .reverse();
  return out(list);
}

function doPost(e) {
  const b = JSON.parse(e.postData.contents);
  // 사진·하트는 한꺼번에 몰릴 수 있어 아래 잠금을 쓰지 않음 (한 줄 추가만 하므로 안전)
  if (b.action === "snap") return out(snapAdd(b));
  if (b.action === "heart") return out(snapHeart(b));
  if (b.action === "snapDelete") return out(snapDelete(b));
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
      if (sh.getLastRow() === 0) sh.appendRow(["제출시각", "구분", "성함", "참석", "인원"]);
      const name = String(b.name || "").slice(0, 20).trim();
      if (!name) return out({ ok: false });
      const at = Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy.MM.dd HH:mm");
      sh.appendRow([at, String(b.side || ""), name, String(b.attend || ""), Number(b.count) || 0]);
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

/* ── 하객 사진 이벤트 (Guest Snap) ──
   하객사진 시트: id | 파일ID | 이름 | 전화 뒷자리 | 올린 시각 | 숨김 | 선정 | 기기
     - 숨김 칸에 아무 글자나 쓰면 페이지에서 사라짐
     - 선정 칸에 아무 글자나 쓰면(예: 1등) 하트 마감 뒤 청첩장에 당첨자로 발표됨
   하트 시트: 사진id | 기기 | 하트(1 누름, 0 취소) | 시각. 사진·기기마다 마지막 줄만 유효 */
const SNAP = {
  uploadUntil: new Date("2027-04-11T00:00:00+09:00"),
  heartUntil: new Date("2027-04-12T00:00:00+09:00"),
  folder: "하객 사진",
  perDevice: 30,          // 기기 하나가 올릴 수 있는 사진 수
  maxBytes: 8 * 1024 * 1024
};
const SNAP_HEAD = ["id", "파일ID", "이름", "전화 뒷자리", "올린 시각", "숨김", "선정", "기기"];
const HEART_HEAD = ["사진id", "기기", "하트", "시각"];
const VOTER = /^v[a-z0-9]{16,40}$/;

// 처음 한 번 직접 실행: 드라이브 권한 허용 + 시트·폴더 만들기
function setup() {
  snapSheet("하객사진", SNAP_HEAD);
  snapSheet("하트", HEART_HEAD);
  Logger.log("준비 완료. 사진이 모이는 폴더: " + snapFolder().getUrl());
}

function snapSheet(name, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const found = ss.getSheetByName(name);
  if (found) return found;
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const again = ss.getSheetByName(name);
    if (again) return again;
    const sh = ss.insertSheet(name, ss.getNumSheets()); // 첫 시트는 방명록이므로 맨 뒤에 추가
    sh.appendRow(head);
    SpreadsheetApp.flush();
    return sh;
  } finally { lock.releaseLock(); }
}

function snapFolder() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty("SNAP_FOLDER");
  if (id) return DriveApp.getFolderById(id);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const again = props.getProperty("SNAP_FOLDER");
    if (again) return DriveApp.getFolderById(again);
    const f = DriveApp.createFolder(SNAP.folder);
    props.setProperty("SNAP_FOLDER", f.getId());
    return f;
  } finally { lock.releaseLock(); }
}

// 앞에 ' 를 붙여 시트가 수식이나 숫자로 바꾸지 않게 함 (0123, =A1 등)
function asText(v) { return "'" + v; }

function snapList(voter) {
  const state = {}; // 사진id → { 기기: 하트 여부 }
  snapSheet("하트", HEART_HEAD).getDataRange().getValues().slice(1)
    .forEach(r => { (state[r[0]] = state[r[0]] || {})[r[1]] = Number(r[2]) === 1; });
  const closed = new Date() >= SNAP.heartUntil;
  const snaps = snapSheet("하객사진", SNAP_HEAD).getDataRange().getValues().slice(1)
    .filter(r => r[0] && r[5] === "")
    .map(r => {
      const h = state[r[0]] || {};
      // 전화 뒷자리와 기기 값은 절대 내려보내지 않음
      return { id: String(r[0]), file: String(r[1]), name: String(r[2]).replace(/^'/, ""), likes: Object.keys(h).filter(k => h[k]).length,
        liked: !!h[voter], mine: !!voter && r[7] === voter, win: closed && r[6] !== "" };
    });
  return { ok: true, snaps: snaps }; // 올린 순서대로
}

function snapAdd(b) {
  if (new Date() >= SNAP.uploadUntil) return { ok: false, why: "closed" };
  const name = String(b.name || "").slice(0, 20).trim();
  const phone = String(b.phone || "");
  const voter = String(b.voter || "");
  const data = String(b.data || "");
  if (!name || !/^\d{4}$/.test(phone) || !VOTER.test(voter)) return { ok: false, why: "input" };
  if (!data || data.length > SNAP.maxBytes * 4 / 3) return { ok: false, why: "size" };
  const bytes = Utilities.base64Decode(data);
  if ((bytes[0] & 255) !== 0xff || (bytes[1] & 255) !== 0xd8) return { ok: false, why: "type" }; // JPEG 만
  const sh = snapSheet("하객사진", SNAP_HEAD);
  const count = sh.getDataRange().getValues().filter(r => r[7] === voter).length;
  if (count >= SNAP.perDevice) return { ok: false, why: "many" };
  const at = new Date();
  const label = Utilities.formatDate(at, "Asia/Seoul", "MMdd_HHmmss") + "_" + name.replace(/[\\/:*?"<>|]/g, "") + ".jpg";
  const file = snapFolder().createFile(Utilities.newBlob(bytes, "image/jpeg", label));
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const id = Utilities.getUuid();
    sh.appendRow([id, file.getId(), asText(name), asText(phone), at, "", "", voter]);
    return { ok: true, id: id };
  } catch (err) { file.setTrashed(true); throw err; }
}

function snapHeart(b) {
  if (new Date() >= SNAP.heartUntil) return { ok: false, why: "closed" };
  if (!VOTER.test(String(b.voter || "")) || !/^[0-9a-f-]{36}$/.test(String(b.id || ""))) return { ok: false, why: "input" };
  snapSheet("하트", HEART_HEAD).appendRow([b.id, b.voter, b.on ? 1 : 0, new Date()]);
  return { ok: true };
}

// 올린 기기에서만 자기 사진을 지울 수 있음
function snapDelete(b) {
  const sh = snapSheet("하객사진", SNAP_HEAD);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) !== String(b.id)) continue;
    if (!VOTER.test(String(b.voter || "")) || rows[i][7] !== b.voter) return { ok: false, why: "owner" };
    sh.getRange(i + 1, 6).setValue("본인 삭제"); // 줄은 지우지 않으므로 다른 줄 번호가 밀리지 않음
    DriveApp.getFileById(rows[i][1]).setTrashed(true);
    return { ok: true };
  }
  return { ok: false, why: "none" };
}
