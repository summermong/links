// yoyooni.home 링크 관리 서버 (구글 시트 > 확장 프로그램 > Apps Script 에 붙여넣기)
// 배포: 배포 > 새 배포 > 웹 앱, 실행 사용자 "나", 액세스 "모든 사용자"

const ADMIN_PASSWORD = "여기에_비밀번호"; // 실제 값은 Apps Script 에만 넣고 레포에는 올리지 않음
const LINKS_SHEET = "링크";
const SETTINGS_SHEET = "설정";
const LINK_COLS = ["section", "title", "desc", "url", "image", "show"];
const IMAGE_FOLDER = "yoyooni 링크 이미지";

function doGet() {
  return json({ ok: true, ...readAll() });
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.password !== ADMIN_PASSWORD) return json({ ok: false, error: "비밀번호가 맞지 않아요" });

    switch (body.action) {
      case "load":
        return json({ ok: true, ...readAll() });
      case "saveLinks":
        withLock(() => writeLinks(body.links || []));
        return json({ ok: true, ...readAll() });
      case "saveSettings":
        withLock(() => writeSettings(body.settings || {}));
        return json({ ok: true, ...readAll() });
      case "upload":
        return json({ ok: true, url: upload(body.name, body.mimeType, body.data) });
      case "preview":
        return json({ ok: true, ...preview(body.url) });
      default:
        return json({ ok: false, error: "알 수 없는 요청이에요" });
    }
  } catch (err) {
    return json({ ok: false, error: String(err && err.message || err) });
  }
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function withLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { fn(); } finally { lock.releaseLock(); }
}

function sheet(name) {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
}

function readAll() {
  const ls = sheet(LINKS_SHEET).getDataRange().getDisplayValues();
  const head = ls.shift().map((h) => String(h).trim().toLowerCase());
  const links = ls
    .filter((r) => r.some((v) => String(v).trim()))
    .map((r) => Object.fromEntries(LINK_COLS.map((c) => [c, String(r[head.indexOf(c)] ?? "").trim()])));

  const ss = sheet(SETTINGS_SHEET).getDataRange().getDisplayValues();
  ss.shift();
  const settings = {};
  ss.forEach((r) => { if (String(r[0]).trim()) settings[String(r[0]).trim()] = String(r[1] ?? "").trim(); });
  return { links, settings };
}

function writeLinks(links) {
  const sh = sheet(LINKS_SHEET);
  const rows = links
    .filter((l) => l && (l.url || l.title))
    .map((l) => LINK_COLS.map((c) => String(l[c] ?? "").trim()));
  const last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, LINK_COLS.length).clearContent();
  sh.getRange(1, 1, 1, LINK_COLS.length).setValues([LINK_COLS]);
  if (rows.length) {
    const range = sh.getRange(2, 1, rows.length, LINK_COLS.length);
    range.setNumberFormat("@"); // "#FFF" 나 숫자처럼 보이는 값이 바뀌지 않게
    range.setValues(rows);
  }
}

function writeSettings(settings) {
  const sh = sheet(SETTINGS_SHEET);
  const data = sh.getDataRange().getValues();
  Object.keys(settings).forEach((key) => {
    const value = String(settings[key] ?? "").trim();
    const i = data.findIndex((r, idx) => idx > 0 && String(r[0]).trim() === key);
    if (i > 0) {
      sh.getRange(i + 1, 2).setNumberFormat("@").setValue(value);
    } else {
      sh.appendRow([key, value, ""]);
      data.push([key, value, ""]);
    }
  });
}

function upload(name, mimeType, base64) {
  if (!/^image\//.test(mimeType || "")) throw new Error("이미지 파일만 올릴 수 있어요");
  const folders = DriveApp.getFoldersByName(IMAGE_FOLDER);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(IMAGE_FOLDER);
  const blob = Utilities.newBlob(Utilities.base64Decode(base64), mimeType, name || "image");
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return "https://drive.google.com/thumbnail?id=" + file.getId() + "&sz=w1200";
}

// 링크의 대표 이미지·제목 가져오기 (사이트가 막으면 빈 값)
function preview(url) {
  const result = { title: "", image: "" };
  if (!/^https?:\/\//.test(url || "")) return result;
  let html = fetchHtml(url);
  // 오늘의집 단축 링크(ozip.me)는 중간 페이지라 실제 상품 페이지를 한 번 더 연다
  const goods = html.match(/store\.ohou\.se(?:%2F|\/)goods(?:%2F|\/)(\d+)/);
  if (goods) html = fetchHtml("https://store.ohou.se/goods/" + goods[1]) || html;

  const meta = (prop) => {
    const re1 = new RegExp('<meta[^>]+(?:property|name)=["\']' + prop + '["\'][^>]*content=["\']([^"\']+)', "i");
    const re2 = new RegExp('<meta[^>]+content=["\']([^"\']+)["\'][^>]*(?:property|name)=["\']' + prop + '["\']', "i");
    const m = html.match(re1) || html.match(re2);
    return m ? decode(m[1]) : "";
  };
  const image = meta("og:image");
  const title = meta("og:title");
  const blocked = /airbridge\.io|error\/logo|Access denied|오늘의집 - 라이프스타일/i;
  if (image && !blocked.test(image)) result.image = image.replace(/^\/\//, "https://");
  if (title && !blocked.test(title)) result.title = title.replace(/\s*[-|]\s*(쿠팡|오늘의집).*$/, "");
  return result;
}

function fetchHtml(url) {
  try {
    const res = UrlFetchApp.fetch(url, {
      followRedirects: true,
      muteHttpExceptions: true,
      headers: { "User-Agent": "Mozilla/5.0 (iPhone; CPU iPhone OS 17_0 like Mac OS X) AppleWebKit/605.1.15 Mobile/15E148", "Accept-Language": "ko-KR,ko" },
    });
    return res.getResponseCode() < 400 ? res.getContentText() : "";
  } catch (e) {
    return "";
  }
}

function decode(s) {
  return s.replace(/&amp;/g, "&").replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&lt;/g, "<").replace(/&gt;/g, ">");
}
