/**
 * 피아워십 연간 캘린더 (Google Apps Script 웹앱)
 * 이 스프레드시트의 '집회목록', '집회체크리스트', '업무템플릿' 탭을 읽고 씁니다.
 * 붙여넣는 곳: 시트 메뉴 확장 프로그램 → Apps Script
 * 배포: [배포] → [배포 관리] → 연필 → 액세스 권한 '모든 사용자', 버전 '새 버전' → 배포 (주소는 그대로)
 *   Netlify 페이지가 로그인 없이 이 주소를 부르기 때문에 액세스 권한이 '모든 사용자'여야 해요.
 */
const TAB_EV = '집회목록';
const TAB_CK = '집회체크리스트';
const TAB_TP = '업무템플릿';
const TAB_DU = '업무분장';
const TAB_ST = '간사목록';

/* 집회목록 열 (1부터): A ID, B 집회명, C 유형, D 시작일, E 종료일, F~K 진행자, L 영상 수, M 홍보물 수, N 메모, O 진행률, P 완료/전체 */
/* 집회목록 Q(17): 자동생성 업무 수 (숨김) */
/* 집회체크리스트 열: A 업무ID, B 집회ID, C 단계, D 업무, E 담당, F 마감일, G 완료, H 메모, I 설명, J 자동생성 원본(숨김) */
/* 업무템플릿 열: A 적용 유형, B 단계, C 업무, D 설명, E 담당 역할, F 기준일(D±일) */

/* Netlify 페이지(fiaoffice.netlify.app/calendar/)에서 부르는 API
   - GET  ?action=all            → 집회·체크리스트·템플릿 전체
   - POST {fn, args}  (text/plain) → 아래 API_FNS 함수 실행 */
const API_FNS = { setDone, saveTask, deleteTask, generateChecklist, saveEvent, addCommonTask, setDutyOwners, saveDuty, deleteDuty, deleteEvent, setDutyOrder };

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const fn = API_FNS[body.fn];
    if (!fn) throw new Error('알 수 없는 요청이에요.');
    const data = fn.apply(null, body.args || []);
    clearCache_();
    return json_({ ok: true, data: data });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err).replace(/^Exception:\s*/, '') });
  }
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'all') {
    try {
      let text = p.fresh ? null : cachedJson_();
      if (!text) {
        const gen = cacheGen_();
        text = JSON.stringify({ ok: true, data: getData() });
        if (cacheGen_() === gen) putCache_(text); // 읽는 도중에 저장이 있었으면 캐시에 넣지 않음
      }
      return ContentService.createTextOutput(text).setMimeType(ContentService.MimeType.JSON);
    }
    catch (err) { return json_({ ok: false, error: String(err && err.message || err) }); }
  }
  // 예전 주소(…/exec)로 열면 기존 화면도 그대로 보여 줌
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('피아워십 연간 캘린더')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function values_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh || sh.getLastRow() < 1) return [];
  return sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getDisplayValues();
}

/* 시트에서 집회목록을 고치면 자동 실행 (설치 필요 없음) */
function onEdit(e) {
  try {
    if (e && e.range && e.range.getSheet().getName() === TAB_EV && e.range.getLastRow() > 1) autoSetup_();
  } catch (err) { console.log(err); }
  clearCache_();
}

/* ---------- 빠른 응답용 캐시 ----------
   시트를 매번 읽지 않고 60초 동안 결과를 저장해 둠.
   페이지에서 저장하거나 시트를 직접 고치면 바로 지움. */
const CACHE_SEC = 60, CACHE_PART = 90000;
function clearCache_() {
  try {
    const c = CacheService.getScriptCache();
    const n = parseInt(c.get('data_n') || '0', 10);
    const keys = ['data_n']; for (let i = 0; i < n; i++) keys.push('data_' + i);
    c.removeAll(keys);
    c.put('gen', String(Date.now()) + Math.random(), 21600); // 저장할 때마다 세대 번호를 바꿔, 저장 전에 읽은 내용이 캐시에 들어가지 않게
  } catch (err) { console.log(err); }
}
function cacheGen_() { try { return CacheService.getScriptCache().get('gen') || ''; } catch (err) { return ''; } }
function cachedJson_() {
  try {
    const c = CacheService.getScriptCache();
    const n = parseInt(c.get('data_n') || '0', 10);
    if (!n) return null;
    const keys = []; for (let i = 0; i < n; i++) keys.push('data_' + i);
    const got = c.getAll(keys);
    let out = '';
    for (const k of keys) { if (got[k] == null) return null; out += got[k]; }
    return out;
  } catch (err) { return null; }
}
function putCache_(text) {
  try {
    const parts = {};
    let n = 0;
    for (let i = 0; i < text.length; i += CACHE_PART) parts['data_' + (n++)] = text.slice(i, i + CACHE_PART);
    if (n > 60) return; // 너무 크면 저장하지 않음
    parts['data_n'] = String(n);
    CacheService.getScriptCache().putAll(parts, CACHE_SEC);
  } catch (err) { console.log(err); }
}

/* 화면이 30초마다 호출 */
function getData() {
  const ck = ss_().getSheetByName(TAB_CK);
  let done = [];
  if (ck && ck.getLastRow() > 1) {
    done = ck.getRange(2, 7, ck.getLastRow() - 1, 1).getValues()
      .map(r => r[0] === true || String(r[0]).toUpperCase() === 'TRUE');
  }
  return { ev: values_(TAB_EV), ck: values_(TAB_CK), done: done, tp: values_(TAB_TP), du: values_(TAB_DU), st: values_(TAB_ST), at: Date.now(), url: ss_().getUrl() };
}

/* ---------- helpers ---------- */
function toDate_(s) {
  if (!s) return '';
  if (Object.prototype.toString.call(s) === '[object Date]') return isNaN(s) ? '' : new Date(s.getFullYear(), s.getMonth(), s.getDate());
  const m = String(s).match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  return m ? new Date(+m[1], +m[2] - 1, +m[3]) : '';
}
function fmt_(d) { return d ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd') : ''; }
function sig_(phase, title, who, dueStr, desc) { return [phase, title, who, dueStr, desc].join('|'); }
function ids_(sh) {
  return sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().map(r => r[0]) : [];
}
function findRow_(sh, id) {
  const i = ids_(sh).indexOf(id);
  return i < 0 ? -1 : i + 2;
}
function withLock_(fn) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  try { return fn(); } finally { SpreadsheetApp.flush(); lock.releaseLock(); }
}
function nextNum_(ids, re) {
  let max = 0;
  ids.forEach(id => { const m = String(id).match(re); if (m) max = Math.max(max, parseInt(m[1], 10)); });
  return max + 1;
}
/* 체크박스만 있는 빈 행은 무시하고, 업무ID(A열)가 있는 마지막 행 다음부터 추가 */
function lastIdRow_(sh) {
  const n = sh.getLastRow();
  if (n < 2) return 1;
  const a = sh.getRange(1, 1, n, 1).getDisplayValues();
  for (let i = n - 1; i >= 0; i--) if (a[i][0]) return i + 1;
  return 1;
}
function appendTasks_(sh, rows) {
  const start = lastIdRow_(sh) + 1;
  const need = start + rows.length - 1 - sh.getMaxRows();
  if (need > 0) sh.insertRowsAfter(sh.getMaxRows(), need + 50);
  const w = rows[0].length;
  if (sh.getMaxColumns() < w) sh.insertColumnsAfter(sh.getMaxColumns(), w - sh.getMaxColumns());
  sh.getRange(start, 1, rows.length, w).setValues(rows);
  sh.getRange(start, 6, rows.length, 1).setNumberFormat('yyyy-mm-dd');
  sh.getRange(start, 7, rows.length, 1).insertCheckboxes();
}

/* ---------- 체크리스트 ---------- */
function setDone(id, done) {
  return withLock_(() => {
    const sh = ss_().getSheetByName(TAB_CK);
    const r = findRow_(sh, id);
    if (r < 0) throw new Error('업무를 찾지 못했어요. 시트에서 지워졌을 수 있어요.');
    sh.getRange(r, 7).setValue(!!done);
    return true;
  });
}

/* t = {id?, ev, phase, title, who, due, memo, desc} */
function saveTask(t) {
  return withLock_(() => {
    const sh = ss_().getSheetByName(TAB_CK);
    if (t.id) {
      const r = findRow_(sh, t.id);
      if (r < 0) throw new Error('업무를 찾지 못했어요. 시트에서 지워졌을 수 있어요.');
      const rg = sh.getRange(r, 3, 1, 7), cur = rg.getValues()[0];
      rg.setValues([[t.phase, t.title, t.who, toDate_(t.due), cur[4], t.memo, t.desc]]);
      return t.id;
    }
    const id = t.ev + '-' + String(nextNum_(ids_(sh), new RegExp('^' + t.ev + '-(\\d+)$'))).padStart(2, '0');
    appendTasks_(sh, [[id, t.ev, t.phase, t.title, t.who, toDate_(t.due), false, t.memo, t.desc]]);
    return id;
  });
}

/* 모든 집회 공통 업무 추가: 업무템플릿(공통)에 넣고, 체크리스트가 있는 모든 집회에도 추가
   t = {phase, title, desc, role, off} */
function addCommonTask(t) {
  return withLock_(() => {
    const ss = ss_();
    const off = parseInt(t.off || '0', 10) || 0;
    ss.getSheetByName(TAB_TP).appendRow(['공통', t.phase, t.title, t.desc || '', t.role || '기획', off]);
    const ck = ss.getSheetByName(TAB_CK);
    const ids = ids_(ck);
    const evWith = ck.getLastRow() > 1 ? ck.getRange(2, 2, ck.getLastRow() - 1, 1).getDisplayValues().map(r => r[0]) : [];
    const evSh = ss.getSheetByName(TAB_EV);
    const evs = evSh.getLastRow() > 1 ? evSh.getRange(2, 1, evSh.getLastRow() - 1, 17).getDisplayValues() : [];
    const rows = [];
    evs.forEach(e => {
      if (!e[0] || evWith.indexOf(e[0]) < 0) return; // 체크리스트 없는 집회는 나중에 템플릿으로 만들 때 포함됨
      const start = toDate_(e[3]), end = toDate_(e[4]) || start;
      const base = off <= 0 ? start : end;
      let due = '';
      if (base) { due = new Date(base); due.setDate(due.getDate() + off); }
      const role = { '기획': e[5], '디자인': e[7], '영상': e[9] };
      const n = nextNum_(ids, new RegExp('^' + e[0] + '-(\\d+)$'));
      const id = e[0] + '-' + String(n).padStart(2, '0');
      ids.push(id);
      const who = role[t.role] || e[5] || '';
      rows.push([id, e[0], t.phase, t.title, who, due, false, '', t.desc || '', sig_(t.phase, t.title, who, fmt_(due), t.desc || '')]);
      const cnt = parseInt(e[16] || '', 10);
      if (!isNaN(cnt)) evSh.getRange(evs.indexOf(e) + 2, 17).setValue(cnt + 1);
    });
    if (rows.length) appendTasks_(ck, rows);
    return rows.length;
  });
}

function deleteTask(id) {
  return withLock_(() => {
    const sh = ss_().getSheetByName(TAB_CK);
    const r = findRow_(sh, id);
    if (r < 0) throw new Error('업무를 찾지 못했어요.');
    sh.deleteRow(r);
    return true;
  });
}

/* 템플릿으로 체크리스트 생성: '공통' + 집회 유형과 같은 항목 */
function generateChecklist(evId) {
  return withLock_(() => generate_(evId));
}

function hasChecklist_(ck, evId) {
  return ck.getLastRow() > 1 && ck.getRange(2, 2, ck.getLastRow() - 1, 1).getDisplayValues().some(r => r[0] === evId);
}

/* 잠금 없이 실행되는 내부 함수 (호출하는 쪽에서 잠금) */
function generate_(evId) {
  const ss = ss_();
  const ck = ss.getSheetByName(TAB_CK);
  if (hasChecklist_(ck, evId)) throw new Error('이 집회에는 이미 체크리스트가 있어요.');
  const evSh = ss.getSheetByName(TAB_EV);
  const r = findRow_(evSh, evId);
  if (r < 0) throw new Error('집회를 찾지 못했어요.');
  const e = evSh.getRange(r, 1, 1, 14).getDisplayValues()[0];
  const raw = evSh.getRange(r, 4, 1, 2).getValues()[0];
  const type = e[2], start = toDate_(raw[0]) || toDate_(e[3]), end = toDate_(raw[1]) || toDate_(e[4]) || start;
  const role = { '기획': e[5], '디자인': e[7], '영상': e[9] };
  const tpl = values_(TAB_TP).slice(1).filter(x => x[2] && (x[0] === '공통' || !x[0] || x[0] === type));
  if (!tpl.length) throw new Error('업무템플릿 탭에 이 유형에 맞는 업무가 없어요.');
  const rows = tpl.map((t, i) => {
    const off = parseInt(t[5] || '0', 10) || 0;
    const base = off <= 0 ? start : end;
    let due = '';
    if (base) { due = new Date(base); due.setDate(due.getDate() + off); }
    const who = role[t[4]] || e[5] || '', phase = t[1] || '기획';
    return [evId + '-' + String(i + 1).padStart(2, '0'), evId, phase, t[2], who, due, false, '', t[3], sig_(phase, t[2], who, fmt_(due), t[3])];
  });
  appendTasks_(ck, rows);
  evSh.getRange(r, 17).setValue(rows.length);
  return rows.length;
}

/* 자동 생성된 그대로인지 확인: 완료 체크, 메모, 내용 수정, 업무 추가/삭제가 하나라도 있으면 true */
function isModified_(evId) {
  const ss = ss_(), ck = ss.getSheetByName(TAB_CK), evSh = ss.getSheetByName(TAB_EV);
  const r = findRow_(evSh, evId);
  const count = r > 0 ? parseInt(evSh.getRange(r, 17).getDisplayValue(), 10) : NaN;
  if (ck.getLastRow() < 2) return false;
  const n = ck.getLastRow() - 1, w = Math.max(10, ck.getLastColumn());
  const disp = ck.getRange(2, 1, n, w).getDisplayValues(), done = ck.getRange(2, 7, n, 1).getValues();
  let k = 0;
  for (let i = 0; i < n; i++) {
    const x = disp[i];
    if (x[1] !== evId) continue;
    k++;
    if (done[i][0] === true || x[7] || !x[9] || x[9] !== sig_(x[2], x[3], x[4], x[5], x[8])) return true;
  }
  if (k === 0) return false;
  return isNaN(count) || count !== k;
}

function deleteEventTasks_(evId) {
  const ck = ss_().getSheetByName(TAB_CK);
  if (ck.getLastRow() < 2) return;
  const b = ck.getRange(2, 2, ck.getLastRow() - 1, 1).getDisplayValues();
  for (let i = b.length - 1; i >= 0; i--) {
    if (b[i][0] !== evId) continue;
    let j = i;
    while (j - 1 >= 0 && b[j - 1][0] === evId) j--;
    ck.deleteRows(j + 2, i - j + 1);
    i = j;
  }
}

/* 집회목록에서 집회명·유형·시작일이 채워졌는데 체크리스트가 없는 집회를 자동으로 셋팅
   - 집회ID가 비어 있으면 새 ID를 붙이고, 진행률 수식도 채움 */
function autoSetup_() {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(5000)) return 0;
  let made = 0;
  try {
    const ss = ss_();
    const evSh = ss.getSheetByName(TAB_EV), ck = ss.getSheetByName(TAB_CK);
    if (!evSh || !ck || evSh.getLastRow() < 2) return 0;
    const n = evSh.getLastRow() - 1;
    const disp = evSh.getRange(2, 1, n, 16).getDisplayValues();
    const raw = evSh.getRange(2, 4, n, 1).getValues();
    const ids = disp.map(r => r[0]);
    const evWith = ck.getLastRow() > 1 ? new Set(ck.getRange(2, 2, ck.getLastRow() - 1, 1).getDisplayValues().map(r => r[0])) : new Set();
    disp.forEach((r, i) => {
      const row = i + 2;
      if (!r[1] || !r[2] || !toDate_(raw[i][0])) return; // 집회명·유형·시작일이 다 있어야 시작
      let id = r[0];
      if (!id) {
        id = 'E' + String(nextNum_(ids, /^E(\d+)$/)).padStart(2, '0');
        ids[i] = id;
        evSh.getRange(row, 1).setValue(id);
      }
      if (!r[14] && !r[15]) setProgressFormulas_(evSh, row);
      if (!evWith.has(id)) { SpreadsheetApp.flush(); made += generate_(id); evWith.add(id); }
    });
  } finally { SpreadsheetApp.flush(); lock.releaseLock(); }
  return made;
}

function setProgressFormulas_(sh, row) {
  const k = 'A' + row, B = TAB_CK + '!B:B', G = TAB_CK + '!G:G';
  const fO = '=IF(COUNTIF(' + B + ',' + k + ')=0,0,COUNTIFS(' + B + ',' + k + ',' + G + ',TRUE)/COUNTIF(' + B + ',' + k + '))';
  const fP = '=COUNTIFS(' + B + ',' + k + ',' + G + ',TRUE)&" / "&COUNTIF(' + B + ',' + k + ')';
  sh.getRange(row, 15, 1, 2).setFormulas([[fO, fP]]);
  sh.getRange(row, 15).setNumberFormat('0%');
}

/* ---------- 집회 ---------- */
/* v = {id?, name, type, start, end, pm, ps, dm, ds, vm, vs, videos, promos, memo} */
function saveEvent(v) {
  return withLock_(() => {
    const sh = ss_().getSheetByName(TAB_EV);
    const num = x => (x === '' || x == null) ? '' : Number(x);
    const vals = [v.name, v.type, toDate_(v.start), toDate_(v.end || v.start), v.pm, v.ps, v.dm, v.ds, v.vm, v.vs, num(v.videos), num(v.promos), v.memo];
    if (v.id) {
      const r = findRow_(sh, v.id);
      if (r < 0) throw new Error('집회를 찾지 못했어요. 시트에서 지워졌을 수 있어요.');
      const oldType = sh.getRange(r, 3).getDisplayValue();
      const ck = ss_().getSheetByName(TAB_CK);
      const typeChanged = v.type !== oldType && hasChecklist_(ck, v.id);
      if (typeChanged && !v.force && isModified_(v.id)) return { id: v.id, needConfirm: true };
      sh.getRange(r, 2, 1, 13).setValues([vals]);
      if (typeChanged) {
        deleteEventTasks_(v.id);
        SpreadsheetApp.flush();
        const n = toDate_(v.start) ? generate_(v.id) : 0;
        return { id: v.id, regenerated: n };
      }
      return { id: v.id };
    }
    const id = 'E' + String(nextNum_(ids_(sh), /^E(\d+)$/)).padStart(2, '0');
    const row = sh.getLastRow() + 1;
    sh.getRange(row, 1, 1, 14).setValues([[id].concat(vals)]);
    sh.getRange(row, 4, 1, 2).setNumberFormat('yyyy-mm-dd');
    setProgressFormulas_(sh, row);
    SpreadsheetApp.flush();
    const n = (v.type && toDate_(v.start)) ? generate_(id) : 0;
    return { id: id, regenerated: n };
  });
}


/* ---------- 업무분장 ----------
   업무분장 탭: A 업무ID, B 분야, C 카테고리, D 업무, E 설명, F 주기, G 요일, H 마감시간, I 소요시간, J 담당(쉼표), K 메모, L 출처 */
function dutySheet_() {
  const sh = ss_().getSheetByName(TAB_DU);
  if (!sh) throw new Error("'업무분장' 탭을 찾지 못했어요.");
  return sh;
}
function cleanOwners_(owners) {
  const list = Array.isArray(owners) ? owners : String(owners || '').split(',');
  const out = [];
  list.map(x => String(x).trim()).filter(Boolean).forEach(x => { if (out.indexOf(x) < 0) out.push(x); });
  return out.join(', ');
}
/* 드래그앤드롭: 담당자만 바꿈 */
function setDutyOwners(id, owners) {
  return withLock_(() => {
    const sh = dutySheet_(), r = findRow_(sh, id);
    if (r < 0) throw new Error('업무를 찾지 못했어요. 시트에서 지워졌을 수 있어요.');
    sh.getRange(r, 10).setValue(cleanOwners_(owners));
    return true;
  });
}
/* 추가 / 수정 */
function saveDuty(d) {
  d = d || {};
  if (!String(d.title || '').trim()) throw new Error('업무 이름을 적어 주세요.');
  return withLock_(() => {
    const sh = dutySheet_();
    const row = [d.field || '', d.cat || '', String(d.title).trim(), d.desc || '', d.cycle || '', d.day || '', d.time || '', d.dur || '', cleanOwners_(d.owners), d.memo || ''];
    let r = d.id ? findRow_(sh, d.id) : -1, id = d.id;
    if (r < 0) {
      const ids = ids_(sh);
      let n = 0; ids.forEach(x => { const m = /^D(\d+)$/.exec(x); if (m) n = Math.max(n, +m[1]); });
      id = 'D' + String(n + 1).padStart(3, '0');
      let last = ids.length - 1; while (last >= 0 && !ids[last]) last--;
      r = last + 3;
      if (r > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 20);
      sh.getRange(r, 1).setValue(id);
      sh.getRange(r, 12).setValue(d.source || '페이지에서 추가');
    }
    sh.getRange(r, 8, 1, 2).setNumberFormat('@');
    sh.getRange(r, 2, 1, 10).setValues([row]);
    if (d.grp !== undefined) { if (sh.getRange(1, 14).getValue() === '') sh.getRange(1, 14).setValue('구분'); sh.getRange(r, 14).setValue(d.grp || ''); }
    if (d.subs !== undefined) { if (sh.getRange(1, 15).getValue() === '') sh.getRange(1, 15).setValue('하위업무'); sh.getRange(r, 15).setValue(String(d.subs || '')); }
    return id;
  });
}
function deleteDuty(id) {
  return withLock_(() => {
    const sh = dutySheet_(), r = findRow_(sh, id);
    if (r > 0) sh.deleteRow(r);
    return true;
  });
}

/* 집회 삭제: 집회목록 행 + 그 집회의 체크리스트 업무 모두 */
function deleteEvent(id) {
  if (!id) throw new Error('집회 ID가 없어요.');
  return withLock_(() => {
    const ev = ss_().getSheetByName(TAB_EV), r = findRow_(ev, id);
    if (r < 0) throw new Error('집회를 찾지 못했어요. 이미 지워졌을 수 있어요.');
    deleteEventTasks_(id);
    ev.deleteRow(r);
    return true;
  });
}

/* 업무분장 순서 (M열): [[업무ID, 순서], ...] */
function setDutyOrder(pairs) {
  return withLock_(() => {
    const sh = dutySheet_(), n = sh.getLastRow() - 1;
    if (n < 1) return 0;
    if (sh.getRange(1, 13).getValue() === '') sh.getRange(1, 13).setValue('순서');
    const ids = sh.getRange(2, 1, n, 1).getDisplayValues().map(r => r[0]);
    const rng = sh.getRange(2, 13, n, 1), vals = rng.getValues();
    let c = 0;
    (pairs || []).forEach(([id, ord]) => { const i = ids.indexOf(id); if (i >= 0) { vals[i][0] = ord; c++; } });
    rng.setValues(vals);
    return c;
  });
}
