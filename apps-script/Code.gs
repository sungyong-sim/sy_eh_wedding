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
  if (e && e.parameter && e.parameter.type === "snaps") return out(snapList(e.parameter));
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
  perDevice: 20,          // 한 사람(기기)이 올릴 수 있는 사진 수. index.html 의 UP_TOTAL 과 같게
  maxBytes: 8 * 1024 * 1024,
  page: 40,               // 모아보기에서 한 번에 내려보내는 사진 수
  fresh: 15               // 목록을 다시 계산하는 간격(초). 숨김·선정도 이만큼 늦게 반영될 수 있음
};
const SNAP_HEAD = ["id", "파일ID", "이름", "전화 뒷자리", "올린 시각", "숨김", "선정", "기기"];
const HEART_HEAD = ["사진id", "기기", "하트", "시각"];
const VOTER = /^v[a-z0-9]{16,40}$/;
const UUID = /^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$/;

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

// 시트 전체를 읽어 공개용 목록을 만듦. 한 줄 = [id, 파일ID, 이름, 하트 수, 선정]
// 전화 뒷자리와 기기 값은 절대 넣지 않음
function snapBuild() {
  const last = {}; // 사진id → { 기기: 하트 여부 }
  snapSheet("하트", HEART_HEAD).getDataRange().getValues().slice(1)
    .forEach(r => { (last[r[0]] = last[r[0]] || {})[r[1]] = Number(r[2]) === 1; });
  return snapSheet("하객사진", SNAP_HEAD).getDataRange().getValues().slice(1)
    .filter(r => r[0] && r[5] === "")
    .map(r => {
      const h = last[r[0]] || {};
      return [String(r[0]), String(r[1]), String(r[2]).replace(/^'/, ""), Object.keys(h).filter(k => h[k]).length, r[6] !== "" ? 1 : 0];
    });
}

// 수백 명이 함께 열어도 시트를 매번 읽지 않도록 캐시에 나눠 담아 같이 씀
function snapRows() {
  const cache = CacheService.getScriptCache();
  const read = () => {
    const meta = JSON.parse(cache.get("snap") || "null");
    if (!meta) return null;
    const keys = Array.from({ length: meta.n }, (_, i) => meta.v + "_" + i), got = cache.getAll(keys);
    return keys.every(k => got[k] !== undefined && got[k] !== null) ? { at: meta.at, rows: JSON.parse(keys.map(k => got[k]).join("")) } : null;
  };
  const old = read();
  if (old && Date.now() - old.at < SNAP.fresh * 1000) return old.rows;
  // 한 명만 새로 계산하고, 그동안 다른 사람은 직전 목록을 받음
  const lock = LockService.getScriptLock(), mine = lock.tryLock(old ? 0 : 8000);
  if (!mine && old) return old.rows;
  try {
    const again = old ? null : read();
    if (again) return again.rows;
    const rows = snapBuild(), text = JSON.stringify(rows), v = "snap" + Date.now(), put = {};
    let n = 0;
    for (let i = 0; i < text.length; i += 30000) put[v + "_" + n++] = text.slice(i, i + 30000); // 칸마다 100KB 제한
    try { cache.putAll(put, 600); cache.put("snap", JSON.stringify({ at: Date.now(), v: v, n: n }), 590); } catch (err) { /* 캐시가 안 돼도 목록은 보냄 */ }
    return rows;
  } finally { if (mine) lock.releaseLock(); }
}

// ?type=snaps&sort=heart|new&from=0  또는  &ids=사진id,사진id (내 사진)
function snapList(q) {
  const closed = new Date() >= SNAP.heartUntil;
  let rows = snapRows().map((r, i) => ({ r: r, i: i })); // i 가 클수록 나중에 올린 사진
  const total = rows.length, best = rows.reduce((m, x) => Math.max(m, x.r[3]), 0);
  const win = closed ? rows.filter(x => x.r[4]).map(x => x.r[2]) : [];
  if (q.ids !== undefined) { const want = String(q.ids).split(",").slice(0, 60); rows = rows.filter(x => want.indexOf(x.r[0]) >= 0); }
  rows.sort((a, b) => (q.sort === "new" || q.ids !== undefined ? 0 : b.r[3] - a.r[3]) || b.i - a.i);
  const from = Math.max(0, Number(q.from) || 0), size = q.ids !== undefined ? 60 : SNAP.page;
  return { ok: true, total: total, best: best, win: win, more: from + size < rows.length,
    snaps: rows.slice(from, from + size).map(x => ({ id: x.r[0], file: x.r[1], name: x.r[2], likes: x.r[3] })) };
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
  // 응답이 끊겨 같은 사진을 다시 보낸 경우에는 새로 저장하지 않고 앞의 결과를 돌려줌
  const id = String(b.id || "");
  if (!UUID.test(id)) return { ok: false, why: "input" };
  const same = () => sh.getDataRange().getValues().find(r => r[0] === id);
  const rows = sh.getDataRange().getValues(), dup = rows.find(r => r[0] === id);
  if (dup) return dup[7] === voter ? { ok: true, id: id, file: String(dup[1]) } : { ok: false, why: "input" };
  if (rows.filter(r => r[7] === voter && r[5] !== "본인 삭제").length >= SNAP.perDevice) return { ok: false, why: "many" };
  const at = new Date();
  const label = Utilities.formatDate(at, "Asia/Seoul", "MMdd_HHmmss") + "_" + name.replace(/[\\/:*?"<>|]/g, "") + ".jpg";
  const file = snapFolder().createFile(Utilities.newBlob(bytes, "image/jpeg", label));
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const dup2 = same(); // 저장하는 사이에 같은 사진이 먼저 들어왔으면 이 파일은 버림
    if (dup2) { file.setTrashed(true); return { ok: true, id: id, file: String(dup2[1]) }; }
    sh.appendRow([id, file.getId(), asText(name), asText(phone), at, "", "", voter]);
    return { ok: true, id: id, file: file.getId() };
  } catch (err) { file.setTrashed(true); throw err; }
}

function snapHeart(b) {
  if (new Date() >= SNAP.heartUntil) return { ok: false, why: "closed" };
  if (!VOTER.test(String(b.voter || "")) || !UUID.test(String(b.id || ""))) return { ok: false, why: "input" };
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
    CacheService.getScriptCache().remove("snap");
    return { ok: true };
  }
  return { ok: false, why: "none" };
}
