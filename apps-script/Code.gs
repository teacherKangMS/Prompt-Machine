/**
 * PROMPT//MACHINE 관제실 백엔드 (Google Apps Script) v2
 * - 프롬프트_머신 시트에 붙어 있는 Apps Script 프로젝트에 새 파일로 추가해서 쓴다.
 * - 처음 한 번: 아래 PASSCODE를 바꾸고 setupMachine 실행 → 웹 앱으로 배포.
 * - 코드를 고친 뒤에는 배포 → 배포 관리 → 수정 → 새 버전으로 다시 배포.
 */

const PASSCODE = '1234';          // ← 대시보드에서 쓸 관리 암호로 바꾸세요 (setupMachine 실행 때 저장됨)
const TZ = 'Asia/Seoul';
const VERSION = '2.0';

const TAB = { field: '분야', pkg: '패키지', log: '실행기록', set: '설정', req: '요청' };
const SET_HEAD = ['머신모드', '현재상태', '현재작업', '작업시작', '마지막실행', '회차개수'];
const REQ_HEAD = ['요청ID', '요청일시', '분야ID', '분야', '개수', '상태', '처리일시', '결과ID'];
const PKG_HEAD = ['ID', '생성일시', '분야', '세부주제', '제목', '요약설명', '구현방식', '클로드용프롬프트',
  '프로젝트지침', '스킬', '커넥터도구', '설명서', '품질점수', '실행방식', '상태'];

/* ---------- 1회 설정 ---------- */
function setupMachine() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(TAB.set);
  if (!s) {
    s = ss.insertSheet(TAB.set);
    s.getRange(1, 1, 1, SET_HEAD.length).setValues([SET_HEAD]);
    s.getRange(2, 1, 1, SET_HEAD.length).setValues([['정지', '대기', '', '', '', 1]]);
  }
  let r = ss.getSheetByName(TAB.req);
  if (!r) {
    r = ss.insertSheet(TAB.req);
    r.getRange(1, 1, 1, REQ_HEAD.length).setValues([REQ_HEAD]);
  }
  [s, r].forEach(sh => {
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight('bold').setBackground('#1D1D1F').setFontColor('#FFFFFF');
    sh.getRange('A2:D').setNumberFormat('@');   // 날짜 자동 변환 막기
  });
  r.getRange('F2:H').setNumberFormat('@');
  s.getRange('E2').setNumberFormat('@');
  PropertiesService.getScriptProperties().setProperty('PASS', String(PASSCODE));
  SpreadsheetApp.flush();
  Logger.log('설정 완료: 「설정」, 「요청」 탭을 확인하세요.');
}

/** 암호만 바꾸고 싶을 때: PASSCODE 값을 고치고 이 함수만 실행 */
function changePasscode() {
  PropertiesService.getScriptProperties().setProperty('PASS', String(PASSCODE));
  Logger.log('관리 암호를 바꿨어요.');
}

/* ---------- 웹 앱: 읽기 ---------- */
function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    if (p.action === 'package') return json_(Object.assign({ ok: true }, { pkg: getPackage_(p.id) }));
    if (p.action === 'packages') return json_(Object.assign({ ok: true }, listPackages_(p.q, p.field, p.limit)));
    return json_(Object.assign({ ok: true }, state_()));
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

/* ---------- 웹 앱: 쓰기 ---------- */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const pass = PropertiesService.getScriptProperties().getProperty('PASS') || PASSCODE;
    if (String(b.pass) !== String(pass)) return json_({ ok: false, error: '관리 암호가 맞지 않아요' });
    if (b.action === 'ping') return json_({ ok: true, version: VERSION });
    lock.waitLock(10000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    switch (b.action) {
      case 'setMode':
        if (['자동', '정지'].indexOf(b.mode) < 0) throw new Error('모드 값이 올바르지 않아요');
        mustSheet_(ss, TAB.set).getRange('A2').setValue(b.mode);
        break;

      case 'setBatch': {
        const n = Math.max(1, Math.min(3, parseInt(b.batch, 10) || 1));
        mustSheet_(ss, TAB.set).getRange('F2').setValue(n);
        break;
      }

      case 'resetStatus':
        mustSheet_(ss, TAB.set).getRange('B2:D2').setValues([['대기', '', '']]);
        break;

      case 'setActive': {
        const f = mustSheet_(ss, TAB.field);
        const i = findRow_(f, 1, b.fieldId);
        if (i < 0) throw new Error('분야를 찾을 수 없어요');
        f.getRange(i, 5).setValue(b.active === 'Y' ? 'Y' : 'N');
        break;
      }

      case 'addField': {
        const name = String(b.name || '').trim();
        const topics = String(b.topics || '').split(/[;,\n]/).map(t => t.trim()).filter(Boolean).join(';');
        const target = String(b.target || '').trim() || '교직원';
        if (!name || !topics) throw new Error('분야 이름과 세부주제를 입력해 주세요');
        const f = mustSheet_(ss, TAB.field);
        const ids = f.getLastRow() >= 2 ? f.getRange(2, 1, f.getLastRow() - 1, 1).getValues().map(r => String(r[0])) : [];
        if (f.getLastRow() >= 2 && f.getRange(2, 2, f.getLastRow() - 1, 1).getValues().some(r => String(r[0]) === name))
          throw new Error('같은 이름의 분야가 이미 있어요');
        const max = ids.reduce((m, id) => Math.max(m, parseInt(id.replace(/\D/g, ''), 10) || 0), 0);
        const id = 'F' + String(max + 1).padStart(2, '0');
        f.appendRow([id, name, topics, target, 'Y', 0, '', '']);
        break;
      }

      case 'enqueue': {
        const f = mustSheet_(ss, TAB.field);
        const i = findRow_(f, 1, b.fieldId);
        if (i < 0) throw new Error('분야를 찾을 수 없어요');
        const hit = f.getRange(i, 1, 1, 2).getValues()[0];
        const n = Math.max(1, Math.min(3, parseInt(b.count, 10) || 1));
        const now = new Date();
        const id = 'R-' + Utilities.formatDate(now, TZ, 'yyMMdd-HHmmss');
        mustSheet_(ss, TAB.req).appendRow([id, fmt_(now), String(hit[0]), String(hit[1]), n, '대기', '', '']);
        break;
      }

      case 'cancel': {
        const q = mustSheet_(ss, TAB.req);
        const i = findRow_(q, 1, b.reqId);
        if (i > 0 && String(q.getRange(i, 6).getValue()) === '대기') q.getRange(i, 6).setValue('취소');
        break;
      }

      case 'setPkgState': {
        if (['생성됨', '사용함', '폐기'].indexOf(b.state) < 0) throw new Error('상태 값이 올바르지 않아요');
        const p = mustSheet_(ss, TAB.pkg);
        const i = findRow_(p, 1, b.id);
        if (i < 0) throw new Error('패키지를 찾을 수 없어요');
        p.getRange(i, 15).setValue(b.state);
        SpreadsheetApp.flush();
        return json_({ ok: true, pkg: getPackage_(b.id) });
      }

      default:
        throw new Error('알 수 없는 요청이에요');
    }
    SpreadsheetApp.flush();
    return json_(Object.assign({ ok: true }, state_()));
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/* ---------- 상태 모으기 ---------- */
function state_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const now = new Date();
  const today = Utilities.formatDate(now, TZ, 'yyyy-MM-dd');

  const setSh = ss.getSheetByName(TAB.set);
  const sv = setSh ? setSh.getRange(2, 1, 1, 6).getValues()[0] : ['정지', '대기', '', '', '', 1];
  const settings = { mode: String(sv[0] || '정지'), status: String(sv[1] || '대기'), task: String(sv[2] || ''),
    started: fmt_(sv[3]), lastRun: fmt_(sv[4]), batch: parseInt(sv[5], 10) || 1, ready: !!setSh };

  const fields = rows_(ss.getSheetByName(TAB.field), 8).map(r => ({
    id: String(r[0]), name: String(r[1]), topics: String(r[2]), target: String(r[3]),
    active: String(r[4] || 'N').toUpperCase(), count: parseInt(r[5], 10) || 0, last: fmt_(r[6]), recent: String(r[7] || '')
  })).filter(f => f.id);

  const queue = rows_(ss.getSheetByName(TAB.req), 8).slice(-40).map(r => ({
    id: String(r[0]), time: fmt_(r[1]), fieldId: String(r[2]), field: String(r[3]),
    count: parseInt(r[4], 10) || 1, status: String(r[5] || '대기'), done: fmt_(r[6]), result: String(r[7] || '')
  })).filter(q => q.id && q.status !== '취소');

  const logs = rows_(ss.getSheetByName(TAB.log), 8).slice(-20).reverse().map(r => ({
    time: fmt_(r[0]), mode: String(r[1]), req: r[2], ok: r[3], fields: String(r[4]),
    titles: String(r[5]), avg: r[6], error: String(r[7] || '없음')
  }));

  // 패키지: 긴 글 칸은 읽지 않고 요약용 칸만
  const days = [];
  for (let d = 6; d >= 0; d--) days.push(Utilities.formatDate(new Date(now.getTime() - d * 864e5), TZ, 'yyyy-MM-dd'));
  const daily = days.map(d => ({ date: d, count: 0 }));
  let recent = [], todayCount = 0, todaySum = 0, todayN = 0, total = 0;
  const pkg = ss.getSheetByName(TAB.pkg);
  if (pkg && pkg.getLastRow() >= 2) {
    total = pkg.getLastRow() - 1;
    const meta = pkg.getRange(2, 1, total, 5).getValues();
    const tail = pkg.getRange(2, 13, total, 3).getValues();
    for (let i = 0; i < total; i++) {
      const t = fmt_(meta[i][1]), day = t.slice(0, 10);
      const k = days.indexOf(day); if (k >= 0) daily[k].count++;
      if (day === today) {
        todayCount++;
        const sc = parseFloat(tail[i][0]);
        if (!isNaN(sc)) { todaySum += sc; todayN++; }
      }
    }
    for (let i = total - 1; i >= Math.max(0, total - 12); i--) recent.push(metaRow_(meta[i], tail[i]));
  }

  return {
    version: VERSION, now: fmt_(now), sheetUrl: ss.getUrl(),
    settings, fields, queue, logs, recent, daily,
    today: { count: todayCount, avg: todayN ? Math.round(todaySum / todayN * 10) / 10 : 0 },
    totals: { packages: total }
  };
}

function listPackages_(q, field, limit) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const pkg = ss.getSheetByName(TAB.pkg);
  const out = [];
  if (!pkg || pkg.getLastRow() < 2) return { items: out, total: 0 };
  const total = pkg.getLastRow() - 1;
  const meta = pkg.getRange(2, 1, total, 5).getValues();
  const tail = pkg.getRange(2, 13, total, 3).getValues();
  const kw = String(q || '').trim().toLowerCase();
  const n = Math.max(1, Math.min(200, parseInt(limit, 10) || 60));
  for (let i = total - 1; i >= 0 && out.length < n; i--) {
    const m = metaRow_(meta[i], tail[i]);
    if (field && m.field !== field) continue;
    if (kw && (m.title + ' ' + m.topic + ' ' + m.field + ' ' + m.id).toLowerCase().indexOf(kw) < 0) continue;
    out.push(m);
  }
  return { items: out, total: total };
}

function getPackage_(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const pkg = mustSheet_(ss, TAB.pkg);
  const i = findRow_(pkg, 1, id);
  if (i < 0) throw new Error('패키지를 찾을 수 없어요');
  const v = pkg.getRange(i, 1, 1, 15).getValues()[0];
  const o = {};
  PKG_HEAD.forEach((h, k) => o[h] = k === 1 ? fmt_(v[k]) : (v[k] === '' ? '' : String(v[k])));
  return o;
}

/* ---------- 도우미 ---------- */
function metaRow_(m, t) {
  return { id: String(m[0]), time: fmt_(m[1]), field: String(m[2]), topic: String(m[3]), title: String(m[4]),
    score: t[0], via: String(t[1] || ''), state: String(t[2] || '') };
}
function findRow_(sh, col, key) {
  if (!sh || sh.getLastRow() < 2) return -1;
  const vals = sh.getRange(2, col, sh.getLastRow() - 1, 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) if (String(vals[i][0]) === String(key)) return i + 2;
  return -1;
}
function rows_(sh, cols) {
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, cols).getValues();
}
function mustSheet_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh) throw new Error('「' + name + '」 탭이 없어요. setupMachine을 먼저 실행하세요.');
  return sh;
}
function fmt_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm');
  return String(v);
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
