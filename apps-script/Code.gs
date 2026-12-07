/**
 * 링크 허브 - 동기화 서버 (Google Apps Script)
 *
 * GitHub Pages의 링크 허브 사이트가 이 스크립트를 API로 불러서
 * 이 스크립트가 연결된 구글 시트('links', 'categories' 탭)에 링크를 저장합니다.
 * 그래서 PC, 폰 어디서 열어도 같은 목록이 보입니다.
 *
 * 설치 방법은 apps-script/README.md 를 보세요.
 */

const SHEET_LINKS = 'links';
const SHEET_CATS = 'categories';
const HEADERS = [
  'id', 'name', 'url', 'type', 'category', 'tags', 'description',
  'pinned', 'clicks', 'status', 'createdAt', 'updatedAt', 'lastOpenedAt'
];
// 업무 기준 기본 카테고리 (사이트의 관리 화면에서 언제든 수정 가능)
const DEFAULT_CATEGORIES = [
  '보고·리포트', '업무 관리', '데이터·DB', '양식·템플릿',
  '자동화·도구', '참고자료', '기타'
];

/* ───────────── API 진입점 ───────────── */

// 사이트가 호출할 수 있는 함수 목록
const API = {
  getData: function () { return getData(); },
  inspectUrl: function (url, excludeId) { return inspectUrl(url, excludeId); },
  saveLink: function (link) { return saveLink(link); },
  deleteLinks: function (ids) { return deleteLinks(ids); },
  setPinned: function (id, pinned) { return setPinned(id, pinned); },
  setStatus: function (ids, status) { return setStatus(ids, status); },
  bulkSetCategory: function (ids, category) { return bulkSetCategory(ids, category); },
  recordOpen: function (id) { return recordOpen(id); },
  saveCategories: function (list, renames) { return saveCategories(list, renames); },
  importData: function (obj) { return importData(obj); }
};

/** 요청 형식: POST body(text) = {"key": "...", "fn": "saveLink", "args": [...]} */
function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const key = PropertiesService.getScriptProperties().getProperty('API_KEY');
    if (!key || req.key !== key) throw new Error('UNAUTHORIZED');
    if (!API.hasOwnProperty(req.fn)) throw new Error('알 수 없는 요청이에요: ' + req.fn);
    ensureSheets_();
    out = { ok: true, data: API[req.fn].apply(null, req.args || []) };
  } catch (err) {
    out = { ok: false, error: err.message || String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** 브라우저로 주소를 열면 동작 여부만 알려줍니다 (데이터는 보여주지 않음) */
function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true, app: 'link-hub' }))
    .setMimeType(ContentService.MimeType.JSON);
}

/** 처음 한 번 실행: 시트 탭을 만들고, 사이트 연결에 쓸 비밀 키를 만듭니다. */
function setup() {
  ensureSheets_();
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('API_KEY');
  if (!key) {
    key = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 32);
    props.setProperty('API_KEY', key);
  }
  Logger.log('준비 완료! 아래 비밀 키를 사이트의 [관리 > 기기 동기화]에 붙여넣으세요.');
  Logger.log('비밀 키: ' + key);
}

/** 비밀 키가 노출됐을 때 실행: 새 키로 바꿉니다 (모든 기기에서 다시 연결 필요). */
function resetKey() {
  PropertiesService.getScriptProperties().deleteProperty('API_KEY');
  setup();
}

/* ───────────── 클라이언트에서 호출하는 함수 ───────────── */

function getData() {
  return { links: readLinks_(), categories: readCategories_(), sheetUrl: ss_().getUrl() };
}

/** URL을 분석해 유형, 추천 이름, 중복 여부를 돌려줍니다. */
function inspectUrl(url, excludeId) {
  url = String(url || '').trim();
  if (!isValidUrl_(url)) return { valid: false };
  const type = detectType_(url);
  return {
    valid: true,
    type: type,
    title: fetchTitle_(url, type),
    duplicate: findDuplicate_(url, excludeId)
  };
}

/** 링크 저장 (id가 있으면 수정, 없으면 새로 등록) */
function saveLink(link) {
  return withLock_(function () {
    const url = String(link.url || '').trim();
    const name = String(link.name || '').trim();
    if (!isValidUrl_(url)) throw new Error('올바른 URL이 아닙니다. http:// 또는 https:// 로 시작해야 해요.');
    if (!name) throw new Error('이름을 입력해 주세요.');

    const dup = findDuplicate_(url, link.id);
    if (dup && !link.force) {
      throw new Error('이미 "' + dup.name + '"(으)로 등록된 주소예요.');
    }

    const sh = linksSheet_();
    const now = new Date();
    const fields = {
      name: name,
      url: url,
      type: detectType_(url),
      category: String(link.category || '기타'),
      tags: normalizeTags_(link.tags),
      description: String(link.description || '').trim(),
      updatedAt: now
    };

    if (link.id) {
      const row = findRow_(link.id);
      if (!row) throw new Error('수정할 링크를 찾지 못했어요.');
      setFields_(sh, row, fields);
    } else {
      const rec = Object.assign({
        id: Utilities.getUuid().slice(0, 8),
        pinned: false, clicks: 0, status: 'active',
        createdAt: now, lastOpenedAt: ''
      }, fields);
      sh.appendRow(HEADERS.map(function (h) { return rec[h] === undefined ? '' : rec[h]; }));
    }
    return getData();
  });
}

function deleteLinks(ids) {
  return withLock_(function () {
    const sh = linksSheet_();
    const rows = ids.map(findRow_).filter(Boolean).sort(function (a, b) { return b - a; });
    rows.forEach(function (r) { sh.deleteRow(r); });
    return getData();
  });
}

function setPinned(id, pinned) {
  return updateOne_(id, { pinned: !!pinned });
}

/** status: 'active' | 'archived' */
function setStatus(ids, status) {
  return withLock_(function () {
    const sh = linksSheet_();
    ids.forEach(function (id) {
      const row = findRow_(id);
      if (row) setFields_(sh, row, { status: status, updatedAt: new Date() });
    });
    return getData();
  });
}

function bulkSetCategory(ids, category) {
  return withLock_(function () {
    const sh = linksSheet_();
    ids.forEach(function (id) {
      const row = findRow_(id);
      if (row) setFields_(sh, row, { category: category, updatedAt: new Date() });
    });
    return getData();
  });
}

/** '열기'를 누를 때 사용 횟수를 기록 (화면은 기다리지 않음) */
function recordOpen(id) {
  withLock_(function () {
    const sh = linksSheet_();
    const row = findRow_(id);
    if (!row) return;
    const col = HEADERS.indexOf('clicks') + 1;
    const cur = Number(sh.getRange(row, col).getValue()) || 0;
    setFields_(sh, row, { clicks: cur + 1, lastOpenedAt: new Date() });
  });
  return true;
}

/** 카테고리 목록 저장. renames: {이전이름: 새이름} 이면 링크의 카테고리도 함께 바꿉니다. */
function saveCategories(list, renames) {
  return withLock_(function () {
    const clean = [];
    list.forEach(function (c) {
      c = String(c || '').trim();
      if (c && clean.indexOf(c) < 0) clean.push(c);
    });
    if (!clean.length) throw new Error('카테고리는 최소 1개 있어야 해요.');

    const sh = catsSheet_();
    sh.clearContents();
    sh.getRange(1, 1, 1, 2).setValues([['name', 'order']]);
    sh.getRange(2, 1, clean.length, 2).setValues(clean.map(function (c, i) { return [c, i + 1]; }));

    renames = renames || {};
    const oldNames = Object.keys(renames);
    if (oldNames.length) {
      const lsh = linksSheet_();
      const last = lsh.getLastRow();
      if (last > 1) {
        const col = HEADERS.indexOf('category') + 1;
        const range = lsh.getRange(2, col, last - 1, 1);
        const vals = range.getValues().map(function (r) {
          return [renames[r[0]] !== undefined ? renames[r[0]] : r[0]];
        });
        range.setValues(vals);
      }
    }
    return getData();
  });
}

/** 백업 파일이나 다른 기기의 링크를 합칩니다. 같은 주소는 건너뜁니다. */
function importData(obj) {
  if (!obj || !Array.isArray(obj.links)) throw new Error('링크 허브 백업 형식이 아니에요.');
  return withLock_(function () {
    const sh = linksSheet_();
    const cats = readCategories_();
    const keys = {};
    readLinks_().forEach(function (l) { keys[urlKey_(String(l.url))] = true; });
    let added = 0, skipped = 0;
    const rows = [];
    (obj.categories || []).forEach(function (c) { c = String(c).trim(); if (c && cats.indexOf(c) < 0) cats.push(c); });
    obj.links.forEach(function (raw) {
      const url = String(raw.url || '').trim();
      if (!isValidUrl_(url) || keys[urlKey_(url)]) { skipped++; return; }
      keys[urlKey_(url)] = true;
      const now = new Date();
      const cat = String(raw.category || '기타');
      if (cats.indexOf(cat) < 0) cats.push(cat);
      const rec = {
        id: Utilities.getUuid().slice(0, 8), name: String(raw.name || url), url: url, type: detectType_(url),
        category: cat, tags: normalizeTags_(raw.tags), description: String(raw.description || ''),
        pinned: !!raw.pinned, clicks: Number(raw.clicks) || 0, status: raw.status === 'archived' ? 'archived' : 'active',
        createdAt: raw.createdAt ? new Date(raw.createdAt) : now, updatedAt: now,
        lastOpenedAt: raw.lastOpenedAt ? new Date(raw.lastOpenedAt) : ''
      };
      rows.push(HEADERS.map(function (h) { return rec[h] === undefined ? '' : rec[h]; }));
      added++;
    });
    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, HEADERS.length).setValues(rows);
    const cs = catsSheet_();
    cs.clearContents();
    cs.getRange(1, 1, 1, 2).setValues([['name', 'order']]);
    cs.getRange(2, 1, cats.length, 2).setValues(cats.map(function (c, i) { return [c, i + 1]; }));
    const data = getData();
    data.importResult = { added: added, skipped: skipped };
    return data;
  });
}

/* ───────────── 내부 도우미 ───────────── */

function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

function ensureSheets_() {
  const ss = ss_();
  if (!ss) throw new Error('연결된 스프레드시트가 없어요. 구글 시트에서 [확장 프로그램 > Apps Script]로 만들어 주세요.');
  let sh = ss.getSheetByName(SHEET_LINKS);
  if (!sh) {
    sh = ss.insertSheet(SHEET_LINKS);
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  let cs = ss.getSheetByName(SHEET_CATS);
  if (!cs) {
    cs = ss.insertSheet(SHEET_CATS);
    cs.getRange(1, 1, 1, 2).setValues([['name', 'order']]).setFontWeight('bold');
    cs.getRange(2, 1, DEFAULT_CATEGORIES.length, 2)
      .setValues(DEFAULT_CATEGORIES.map(function (c, i) { return [c, i + 1]; }));
    cs.setFrozenRows(1);
  }
}

function linksSheet_() { return ss_().getSheetByName(SHEET_LINKS); }
function catsSheet_() { return ss_().getSheetByName(SHEET_CATS); }

function readLinks_() {
  const sh = linksSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const values = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  return values.filter(function (r) { return r[0]; }).map(function (r) {
    const o = {};
    HEADERS.forEach(function (h, i) {
      let v = r[i];
      if (v instanceof Date) v = v.toISOString(); // Date는 클라이언트로 넘길 수 없어 문자열로
      o[h] = v;
    });
    o.id = String(o.id);
    o.pinned = o.pinned === true || o.pinned === 'TRUE';
    o.clicks = Number(o.clicks) || 0;
    o.status = o.status || 'active';
    return o;
  });
}

function readCategories_() {
  const sh = catsSheet_();
  const last = sh.getLastRow();
  if (last < 2) return DEFAULT_CATEGORIES.slice();
  return sh.getRange(2, 1, last - 1, 2).getValues()
    .filter(function (r) { return r[0]; })
    .sort(function (a, b) { return (Number(a[1]) || 0) - (Number(b[1]) || 0); })
    .map(function (r) { return String(r[0]); });
}

function findRow_(id) {
  const sh = linksSheet_();
  const last = sh.getLastRow();
  if (last < 2) return null;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) return i + 2;
  }
  return null;
}

function setFields_(sh, row, fields) {
  Object.keys(fields).forEach(function (k) {
    const col = HEADERS.indexOf(k) + 1;
    if (col > 0) sh.getRange(row, col).setValue(fields[k]);
  });
}

function updateOne_(id, fields) {
  return withLock_(function () {
    const row = findRow_(id);
    if (!row) throw new Error('링크를 찾지 못했어요.');
    setFields_(linksSheet_(), row, fields);
    return getData();
  });
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function isValidUrl_(url) {
  return /^https?:\/\/[^\s]+\.[^\s]+/i.test(url) || /^https?:\/\/localhost/i.test(url);
}

function normalizeTags_(tags) {
  const arr = Array.isArray(tags) ? tags : String(tags || '').split(/[,#]/);
  const out = [];
  arr.forEach(function (t) {
    t = String(t).trim();
    if (t && out.indexOf(t) < 0) out.push(t);
  });
  return out.join(', ');
}

/** URL로 유형 판별 */
function detectType_(url) {
  const u = url.toLowerCase();
  if (u.indexOf('docs.google.com/spreadsheets') >= 0) return 'sheet';
  if (u.indexOf('docs.google.com/document') >= 0) return 'doc';
  if (u.indexOf('docs.google.com/presentation') >= 0) return 'slide';
  if (u.indexOf('docs.google.com/forms') >= 0 || u.indexOf('forms.gle') >= 0) return 'form';
  if (u.indexOf('drive.google.com') >= 0 && u.indexOf('/folders/') >= 0) return 'folder';
  if (u.indexOf('drive.google.com') >= 0) return 'drive';
  if (u.indexOf('script.google.com') >= 0 || u.indexOf('script.googleusercontent.com') >= 0) return 'webapp';
  if (u.indexOf('lookerstudio.google.com') >= 0 || u.indexOf('datastudio.google.com') >= 0) return 'report';
  return 'site';
}

/** Drive 파일/폴더 ID 추출 */
function extractDriveId_(url) {
  let m = url.match(/\/d\/(?:e\/)?([a-zA-Z0-9_-]{15,})/) ||
          url.match(/\/folders\/([a-zA-Z0-9_-]{15,})/) ||
          url.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
  return m ? m[1] : null;
}

/** 중복 비교용 키: Drive는 파일 ID, 그 외는 정리한 URL */
function urlKey_(url) {
  const t = detectType_(url);
  if (['sheet', 'doc', 'slide', 'form', 'folder', 'drive'].indexOf(t) >= 0) {
    const id = extractDriveId_(url);
    if (id) return 'drive:' + id;
  }
  return url.trim().toLowerCase()
    .replace(/^https?:\/\//, '').replace(/^www\./, '')
    .replace(/#.*$/, '').replace(/\/+$/, '');
}

function findDuplicate_(url, excludeId) {
  const key = urlKey_(url);
  const links = readLinks_();
  for (let i = 0; i < links.length; i++) {
    if (excludeId && links[i].id === String(excludeId)) continue;
    if (urlKey_(String(links[i].url)) === key) {
      return { id: links[i].id, name: links[i].name };
    }
  }
  return null;
}

/** 추천 이름 가져오기: Drive는 파일명, 일반 사이트는 <title> */
function fetchTitle_(url, type) {
  try {
    if (['sheet', 'doc', 'slide', 'form', 'drive'].indexOf(type) >= 0) {
      const id = extractDriveId_(url);
      if (id) return DriveApp.getFileById(id).getName();
    }
    if (type === 'folder') {
      const id = extractDriveId_(url);
      if (id) return DriveApp.getFolderById(id).getName();
    }
    if (type === 'site') {
      const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
      if (res.getResponseCode() < 400) {
        const m = res.getContentText().match(/<title[^>]*>([^<]{1,200})<\/title>/i);
        if (m) return m[1].replace(/\s+/g, ' ').trim();
      }
    }
  } catch (e) {
    // 권한이 없거나 사내망 주소라 접근 못 하는 경우: 이름은 직접 입력
  }
  return '';
}
