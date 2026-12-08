/**
 * 피스팀 링크 모음 — 구글 시트 + Apps Script 웹앱
 *
 * 처음 한 번만:
 *  1) 이 시트에서 [확장 프로그램] → [Apps Script] 열기
 *  2) Code.gs 에 이 코드 전체 붙여넣기, [+] → HTML 파일 'Index' 를 만들어 Index.html 붙여넣기
 *  3) 위쪽 함수 목록에서 setup 선택 → [실행] → 권한 허용
 *  4) [배포] → [새 배포] → 유형 '웹 앱'
 *       - 다음 사용자로 실행: 나
 *       - 액세스 권한: 모든 사용자
 *     → 나온 웹 앱 주소(…/exec)를 팀에 공유
 *  코드를 고친 뒤에는 [배포] → [배포 관리] → 연필 → 버전 '새 버전' → 배포 (주소는 그대로)
 */

const CATS = 'categories';
const LINKS = 'links';
const CAT_COLS = ['id', 'name', 'order', 'pinned', 'archived'];
const LINK_COLS = ['id', 'cat', 'title', 'url', 'note', 'order', 'fileId', 'fname', 'size', 'mime'];
const MAX_BYTES = 20 * 1024 * 1024;
const FOLDER_NAME = '피스팀 링크 모음 파일';

/* ---------- 웹앱 ---------- */
function doGet(e) {
  // 링크 모음은 Netlify 페이지에서만 열어요. (목록·파일은 비밀번호가 있어야 doPost로 받을 수 있어요)
  return HtmlService.createHtmlOutput(
    '<p style="font-family:sans-serif;font-size:16px;padding:24px">링크 모음은 <a href="https://fialinks.netlify.app" target="_top">fialinks.netlify.app</a> 에서 열어 주세요.</p>'
  ).setTitle('피스팀 링크 모음');
}


const API_FNS = { saveLink, uploadFile, replaceFile, deleteLink, saveCat, deleteCat, moveCat, reorderLinks, archiveCat, reorderCats };

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.fn === 'ping') return json_({ ok: true }); // 비밀번호 입력하는 동안 미리 깨우기
    if (!checkPw_(body.pw)) return json_({ ok: false, code: 'pw', error: '비밀번호가 맞지 않아요.' });
    if (body.fn === 'getAll') return allJson_();
    if (body.fn === 'fileOpen') return json_({ ok: true, data: fileData_(String((body.args || [])[0] || '')) });
    if (body.fn === 'changePw') return json_({ ok: true, data: changePw_(body.pw, (body.args || [])[0]) });
    const fn = API_FNS[body.fn];
    if (!fn) throw new Error('알 수 없는 요청이에요.');
    return json_({ ok: true, data: fn.apply(null, body.args || []) });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

// 목록을 캐시에 담아 두고 바로 돌려줌 (시트를 매번 읽지 않음)
function allJson_() {
  const c = CacheService.getScriptCache();
  const hit = c.get('ALL_JSON');
  const text = hit || JSON.stringify({ ok: true, data: getAll() });
  if (!hit && text.length < 90000) { try { c.put('ALL_JSON', text, 21600); } catch (e) {} }
  return ContentService.createTextOutput(text).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- 비밀번호 ---------- */
// 초기 비밀번호 0210. Apps Script [프로젝트 설정 → 스크립트 속성]의 PASSWORD 로도 바꿀 수 있어요.
const DEFAULT_PW = '0210';
function currentPw_() { return PropertiesService.getScriptProperties().getProperty('PASSWORD') || DEFAULT_PW; }
function checkPw_(pw) { return typeof pw === 'string' && pw.length > 0 && pw === currentPw_(); }
function changePw_(oldPw, newPw) {
  if (!checkPw_(oldPw)) throw new Error('지금 비밀번호가 맞지 않아요.');
  const n = String(newPw || '').trim();
  if (n.length < 4 || n.length > 40) throw new Error('새 비밀번호는 4~40자로 정해 주세요.');
  PropertiesService.getScriptProperties().setProperty('PASSWORD', n);
  return true;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// 목록에 있는 HTML 파일 내용을 돌려줌 (Netlify 페이지에서 새 탭으로 열 때)
function fileData_(fileId) {
  const row = rows_(LINKS, LINK_COLS).find(r => r.fileId === fileId);
  if (!row) throw new Error('파일을 찾을 수 없어요.');
  const blob = DriveApp.getFileById(fileId).getBlob();
  return { name: String(row.fname || ''), mime: blob.getContentType(), b64: Utilities.base64Encode(blob.getBytes()) };
}

/* ---------- 처음 설정 ---------- */
function setup() {
  const ss = ss_();
  const c = sheet_(CATS, CAT_COLS);
  const l = sheet_(LINKS, LINK_COLS);
  if (c.getLastRow() < 2) {
    c.getRange(2, 1, 3, 5).setValues([
      ['base', '피스팀 기본 링크', 0, true, false],
      ['jgc', '중고청 집회', 1, false, false],
      ['xmas', '크리스마스', 2, false, false],
    ]);
  }
  if (l.getLastRow() < 2) {
    const S = 'https://docs.google.com/spreadsheets/d/';
    const seed = [
      ['b1', 'base', '피스팀 출퇴근 대시보드', 'https://claude.ai/artifact/HWGn7pnoSaMvLF7ZCif5VT', 'Claude 로그인 필요', 1],
      ['b2', 'base', '피아워십 집회 보드', 'https://claude.ai/artifact/8JCSWWZmZXQY5t3hADQRD6', '연간 집회 일정 · TF · 체크리스트', 2],
      ['b3', 'base', '피스팀 출퇴근 기록 2026', S + '19jbMmqpyRtGIoU3kF72xNwo6ZtpGAG56bTV1MIaG1Vw/edit', '', 3],
      ['b4', 'base', '피아워십 연간캘린더', S + '1SogU72PFIExp5uz9sjfcpYF1woO2aYggnxOnu6k0HgI/edit', '', 4],
      ['b5', 'base', '피아워십 임무 분담 관리 시트', S + '1wBSepby9D8HQvfrU_d78zrUSXiqFQwQpRQoDx4Sp0h8/edit', '', 5],
      ['b6', 'base', '피아워십 가사 변환기', 'https://claude.ai/artifact/VkxeYAum6iwJ8d1qwQMcPr', 'Claude 로그인 필요', 6],
      ['j1', 'jgc', '11/28 금융고 집회 서포터즈 참석인원 취합', S + '12IzIn9ISk1As2HIKALI6WpKX9_DpgN6-x0JOLahdM8g/edit', '', 1],
      ['j2', 'jgc', '26 피아x연연예 수능집회 큐시트 및 업무분장', S + '1SN5MjcvwLzrwyAsXui3g8f_Tv7_qfeWCots749hXBQ4/edit', '', 2],
      ['x1', 'xmas', '크리스마스 파티 자리배정', S + '1EHkdTNZwLXUnkq9ffRNf35OWX6P6daLwSkfA52_sJqg/edit', '작년(25) 자료', 1],
      ['x2', 'xmas', 'FIA 크리스마스 파티 포틀럭 신청', S + '157mCyLnsnPq7Eb8OW2ajKNjAc-cLWzcQJJ6LvR-ffVA/edit', '작년(25) 자료', 2],
    ].map(r => r.concat(['', '', '', '']));
    l.getRange(2, 1, seed.length, LINK_COLS.length).setValues(seed);
  }
  folder_();
  Logger.log('설정 완료. 이제 [배포] → [새 배포] → 웹 앱으로 배포하세요.');
}

/* ---------- 화면에서 부르는 함수 ---------- */
function getAll() {
  return {
    cats: rows_(CATS, CAT_COLS).map(r => ({ id: String(r.id), name: String(r.name), order: Number(r.order) || 0, pinned: isTrue_(r.pinned), archived: isTrue_(r.archived) })),
    links: rows_(LINKS, LINK_COLS).map(r => ({
      id: String(r.id), cat: String(r.cat), title: String(r.title), url: String(r.url), note: String(r.note),
      order: Number(r.order) || 0, fileId: String(r.fileId || ''), fname: String(r.fname || ''), size: Number(r.size) || 0, mime: String(r.mime || ''),
    })),
    appUrl: appUrl_(),
  };
}

function saveLink(o) {
  return locked_(() => {
    const title = clip_(o.title, 80);
    if (!title) throw new Error('제목을 입력해 주세요.');
    const cat = resolveCat_(o);
    const old = o.id ? find_(LINKS, LINK_COLS, o.id) : null;
    let url = String(o.url || '').trim();
    if (old && old.obj.fileId) url = old.obj.url;
    else {
      if (url && !/^https?:\/\//i.test(url)) url = 'https://' + url;
      url = url.replace(/^http:\/\//i, 'https://');
      if (!/^https:\/\/\S+$/i.test(url)) throw new Error('주소가 올바르지 않아요.');
    }
    const obj = Object.assign({}, old ? old.obj : { id: newId_(o.id), order: Date.now(), fileId: '', fname: '', size: '', mime: '' },
      { cat, title, url, note: clip_(o.note, 140) });
    write_(LINKS, LINK_COLS, obj, old && old.row);
    return getAll();
  });
}

function makeFile_(o) {
  const bytes = Utilities.base64Decode(String(o.b64 || ''));
  if (!bytes.length) throw new Error('빈 파일이에요.');
  if (bytes.length > MAX_BYTES) throw new Error('20MB 이하 파일만 올릴 수 있어요.');
  const name = clip_(o.name, 120) || 'file';
  const file = folder_().createFile(Utilities.newBlob(bytes, String(o.mime || 'application/octet-stream'), name));
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { /* 도메인 정책상 막혀 있으면 무시 */ }
  return { file, name, bytes };
}

function uploadFile(o) {
  const { file, name, bytes } = makeFile_(o);
  return locked_(() => {
    const cat = resolveCat_(o);
    const obj = { id: newId_(o.id), cat, title: clip_(o.title, 80) || name, url: file.getUrl(), note: clip_(o.note, 140),
      order: Date.now(), fileId: file.getId(), fname: name, size: bytes.length, mime: String(o.mime || '') };
    write_(LINKS, LINK_COLS, obj, null);
    return getAll();
  });
}

// 이미 올린 파일을 새 파일로 교체 (제목·메모·위치는 유지, 예전 파일은 드라이브 휴지통으로)
function replaceFile(o) {
  const before = find_(LINKS, LINK_COLS, o.id);
  if (!before || !before.obj.fileId) throw new Error('교체할 파일을 찾을 수 없어요. 새로고침해 주세요.');
  const { file, name, bytes } = makeFile_(o);
  return locked_(() => {
    delete MEMO[LINKS];
    const cur = find_(LINKS, LINK_COLS, o.id);
    if (!cur) { try { file.setTrashed(true); } catch (e) {} throw new Error('그 사이에 항목이 삭제됐어요.'); }
    const oldFileId = String(cur.obj.fileId || '');
    const obj = Object.assign({}, cur.obj, {
      cat: resolveCat_(o), title: clip_(o.title, 80) || name, note: clip_(o.note, 140),
      url: file.getUrl(), fileId: file.getId(), fname: name, size: bytes.length, mime: String(o.mime || ''),
    });
    write_(LINKS, LINK_COLS, obj, cur.row);
    if (oldFileId && oldFileId !== file.getId()) { try { DriveApp.getFileById(oldFileId).setTrashed(true); } catch (e) {} }
    return getAll();
  });
}

function deleteLink(id) {
  return locked_(() => {
    const f = find_(LINKS, LINK_COLS, id);
    if (f) {
      del_(LINKS, LINK_COLS, f.row);
      if (f.obj.fileId) { try { DriveApp.getFileById(f.obj.fileId).setTrashed(true); } catch (e) {} }
    }
    return getAll();
  });
}

// 끌어서 옮긴 링크 순서 저장: groups = [{cat, ids:[...]}]
function reorderLinks(groups) {
  return locked_(() => {
    const sh = sheet_(LINKS, LINK_COLS);
    const rows = rows_(LINKS, LINK_COLS);
    const byId = {};
    rows.forEach(r => { byId[String(r.id)] = r; });
    const catIds = rows_(CATS, CAT_COLS).map(c => String(c.id));
    const cCol = LINK_COLS.indexOf('cat') + 1, oCol = LINK_COLS.indexOf('order') + 1;
    const last = sh.getLastRow();
    if (last < 2) return getAll();
    const cats = sh.getRange(2, cCol, last - 1, 1).getValues();
    const ords = sh.getRange(2, oCol, last - 1, 1).getValues();
    (groups || []).forEach(g => {
      const cat = String(g.cat);
      if (catIds.indexOf(cat) < 0) return;
      (g.ids || []).forEach((id, i) => {
        const r = byId[String(id)];
        if (!r) return;
        cats[r._row - 2][0] = cat;
        ords[r._row - 2][0] = i + 1;
      });
    });
    sh.getRange(2, cCol, last - 1, 1).setValues(cats);
    sh.getRange(2, oCol, last - 1, 1).setValues(ords);
    delete MEMO[LINKS];
    return getAll();
  });
}

// 카테고리를 '지난 집회'로 모아두기 / 꺼내기
function archiveCat(id, flag) {
  return locked_(() => {
    const c = find_(CATS, CAT_COLS, id);
    if (!c) throw new Error('카테고리를 찾을 수 없어요. 새로고침해 주세요.');
    if (isTrue_(c.obj.pinned)) throw new Error('기본 링크는 모아둘 수 없어요.');
    const max = rows_(CATS, CAT_COLS).reduce((m, r) => Math.max(m, Number(r.order) || 0), 0);
    write_(CATS, CAT_COLS, Object.assign({}, c.obj, { archived: !!flag, order: max + 1 }), c.row);
    return getAll();
  });
}

// 끌어서 바꾼 카테고리 순서 저장
function reorderCats(ids) {
  return locked_(() => {
    const sh = sheet_(CATS, CAT_COLS);
    const rows = rows_(CATS, CAT_COLS);
    const last = sh.getLastRow();
    if (last < 2) return getAll();
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
    const oCol = head.indexOf('order') + 1;
    const ords = sh.getRange(2, oCol, last - 1, 1).getValues();
    (ids || []).forEach((id, i) => {
      const r = rows.find(x => String(x.id) === String(id));
      if (r && !isTrue_(r.pinned)) ords[r._row - 2][0] = i + 1;
    });
    sh.getRange(2, oCol, last - 1, 1).setValues(ords);
    delete MEMO[CATS];
    return getAll();
  });
}

function saveCat(o) {
  return locked_(() => {
    const name = clip_(o.name, 40);
    if (!name) throw new Error('카테고리 이름을 입력해 주세요.');
    const old = o.id ? find_(CATS, CAT_COLS, o.id) : null;
    if (old) write_(CATS, CAT_COLS, Object.assign({}, old.obj, { name }), old.row);
    else addCat_(name, o.id);
    return getAll();
  });
}

function deleteCat(id) {
  return locked_(() => {
    const c = find_(CATS, CAT_COLS, id);
    if (!c) return getAll();
    if (isTrue_(c.obj.pinned)) throw new Error('기본 링크 카테고리는 지울 수 없어요.');
    const all = rows_(LINKS, LINK_COLS).filter(r => String(r.cat) === String(id)).sort((a, b) => b._row - a._row);
    all.forEach(r => { del_(LINKS, LINK_COLS, r._row); if (r.fileId) { try { DriveApp.getFileById(r.fileId).setTrashed(true); } catch (e) {} } });
    del_(CATS, CAT_COLS, c.row);
    return getAll();
  });
}

function moveCat(id, dir) {
  return locked_(() => {
    const rest = rows_(CATS, CAT_COLS).filter(r => !isTrue_(r.pinned))
      .sort((a, b) => (Number(a.order) || 0) - (Number(b.order) || 0));
    const i = rest.findIndex(r => String(r.id) === String(id)), j = i + (dir < 0 ? -1 : 1);
    if (i >= 0 && j >= 0 && j < rest.length) {
      const s = sheet_(CATS, CAT_COLS), col = CAT_COLS.indexOf('order') + 1;
      const a = Number(rest[i].order) || 0, b = Number(rest[j].order) || 0;
      s.getRange(rest[i]._row, col).setValue(b === a ? a + (dir < 0 ? -1 : 1) : b);
      s.getRange(rest[j]._row, col).setValue(a);
      delete MEMO[CATS];
    }
    return getAll();
  });
}

/* ---------- 내부 도우미 ---------- */
function appUrl_() {
  const c = CacheService.getScriptCache();
  let u = c.get('APP_URL');
  if (!u) { u = ScriptApp.getService().getUrl() || ''; if (u) c.put('APP_URL', u, 21600); }
  return u;
}

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

const HDR_OK = {};
function sheet_(name, cols) {
  let s = ss_().getSheetByName(name);
  if (!s) {
    s = ss_().insertSheet(name);
    s.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold');
    s.setFrozenRows(1);
  } else if (!HDR_OK[name]) {
    // 새로 생긴 칸(예: archived)이 시트 머리줄에 없으면 끝에 추가
    const n = Math.max(1, s.getLastColumn());
    const head = s.getRange(1, 1, 1, n).getValues()[0].map(String);
    const miss = cols.filter(c => head.indexOf(c) < 0);
    if (miss.length) s.getRange(1, n + 1, 1, miss.length).setValues([miss]).setFontWeight('bold');
  }
  HDR_OK[name] = true;
  return s;
}

function isTrue_(v) { return v === true || String(v).toUpperCase() === 'TRUE'; }

const MEMO = {};
function rows_(name, cols) {
  if (MEMO[name]) return MEMO[name];
  const v = sheet_(name, cols).getDataRange().getValues();
  const head = v.shift() || [];
  const out = [];
  v.forEach((r, i) => {
    if (r[0] === '' || r[0] === null) return;
    const o = { _row: i + 2 };
    head.forEach((k, j) => { o[k] = r[j] instanceof Date ? r[j].toISOString() : r[j]; });
    out.push(o);
  });
  MEMO[name] = out;
  return out;
}

function del_(name, cols, row) { delete MEMO[name]; sheet_(name, cols).deleteRow(row); }

function find_(name, cols, id) {
  const r = rows_(name, cols).find(x => String(x.id) === String(id));
  return r ? { row: r._row, obj: r } : null;
}

function write_(name, cols, obj, row) {
  delete MEMO[name];
  const s = sheet_(name, cols);
  const head = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(String);
  const vals = [head.map(k => (k ? safe_(obj[k]) : ''))];
  if (row) s.getRange(row, 1, 1, head.length).setValues(vals);
  else s.getRange(s.getLastRow() + 1, 1, 1, head.length).setValues(vals);
}

function addCat_(name, wantId) {
  const max = rows_(CATS, CAT_COLS).reduce((m, r) => Math.max(m, Number(r.order) || 0), 0);
  const id = wantId && /^[A-Za-z0-9_-]{4,40}$/.test(String(wantId)) && !find_(CATS, CAT_COLS, wantId) ? String(wantId) : 'c' + Utilities.getUuid().slice(0, 8);
  write_(CATS, CAT_COLS, { id, name, order: max + 1, pinned: false, archived: false }, null);
  return id;
}

function resolveCat_(o) {
  if (o.newCat) { const n = clip_(o.newCat, 40); if (!n) throw new Error('새 카테고리 이름을 입력해 주세요.'); return addCat_(n, o.newCatId); }
  if (!find_(CATS, CAT_COLS, o.cat)) throw new Error('카테고리를 찾을 수 없어요. 새로고침해 주세요.');
  return String(o.cat);
}

function newId_(want) {
  const w = String(want || '');
  if (/^[A-Za-z0-9_-]{4,40}$/.test(w) && !find_(LINKS, LINK_COLS, w)) return w;
  return Utilities.getUuid().slice(0, 12);
}

function clip_(v, n) { return String(v == null ? '' : v).trim().slice(0, n); }

// 시트에 수식으로 들어가지 않도록
function safe_(v) {
  if (v === undefined || v === null) return '';
  if (typeof v === 'string' && /^[=+@]/.test(v)) return "'" + v;
  return v;
}

function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { return fn(); } finally {
    try { CacheService.getScriptCache().remove('ALL_JSON'); } catch (e) {}
    lock.releaseLock();
  }
}

// 시트를 직접 고쳤을 때 메뉴에서 실행하면 캐시를 비움
function clearCache() { CacheService.getScriptCache().remove('ALL_JSON'); }

function onOpen() {
  SpreadsheetApp.getUi().createMenu('링크 모음').addItem('캐시 비우기 (시트를 직접 고친 뒤)', 'clearCache').addToUi();
}

function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}
