/**
 * PROMPT//MACHINE 관제실 백엔드 (Google Apps Script)
 * - 프롬프트_머신 시트에 붙어 있는 Apps Script 프로젝트에 새 파일로 추가해서 쓴다.
 * - 처음 한 번: 아래 PASSCODE를 바꾸고 setupMachine 실행 → 웹 앱으로 배포.
 */

const PASSCODE = '1234';          // ← 대시보드에서 쓸 관리 암호로 바꾸세요 (setupMachine 실행 때 저장됨)
const TZ = 'Asia/Seoul';

const TAB = { field: '분야', pkg: '패키지', log: '실행기록', set: '설정', req: '요청' };
const SET_HEAD = ['머신모드', '현재상태', '현재작업', '작업시작', '마지막실행', '회차개수'];
const REQ_HEAD = ['요청ID', '요청일시', '분야ID', '분야', '개수', '상태', '처리일시', '결과ID'];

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
    sh.getRange('A:Z').setNumberFormat('@');   // 날짜·숫자 자동 변환 막기 (글자 그대로 저장)
  });
  s.getRange('F2').setNumberFormat('0');
  r.getRange('E2:E').setNumberFormat('0');
  PropertiesService.getScriptProperties().setProperty('PASS', String(PASSCODE));
  SpreadsheetApp.flush();
  Logger.log('설정 완료: 「설정」, 「요청」 탭을 확인하세요.');
}

/* ---------- 웹 앱 ---------- */
function doGet(e) {
  try {
    return json_(Object.assign({ ok: true }, state_()));
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const pass = PropertiesService.getScriptProperties().getProperty('PASS') || PASSCODE;
    if (String(b.pass) !== String(pass)) return json_({ ok: false, error: '관리 암호가 맞지 않아요' });
    lock.waitLock(10000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const set = mustSheet_(ss, TAB.set);

    switch (b.action) {
      case 'setMode':
        if (['자동', '정지'].indexOf(b.mode) < 0) throw new Error('모드 값이 올바르지 않아요');
        set.getRange('A2').setValue(b.mode);
        break;
      case 'setBatch': {
        const n = Math.max(1, Math.min(3, parseInt(b.batch, 10) || 1));
        set.getRange('F2').setValue(n);
        break;
      }
      case 'setActive': {
        const f = mustSheet_(ss, TAB.field);
        const ids = f.getRange(2, 1, Math.max(1, f.getLastRow() - 1), 1).getValues().map(r => String(r[0]));
        const i = ids.indexOf(String(b.fieldId));
        if (i < 0) throw new Error('분야를 찾을 수 없어요');
        f.getRange(i + 2, 5).setValue(b.active === 'Y' ? 'Y' : 'N');
        break;
      }
      case 'enqueue': {
        const f = mustSheet_(ss, TAB.field);
        const rows = f.getRange(2, 1, Math.max(1, f.getLastRow() - 1), 2).getValues();
        const hit = rows.find(r => String(r[0]) === String(b.fieldId));
        if (!hit) throw new Error('분야를 찾을 수 없어요');
        const n = Math.max(1, Math.min(3, parseInt(b.count, 10) || 1));
        const now = new Date();
        const id = 'R-' + Utilities.formatDate(now, TZ, 'yyMMdd-HHmmss');
        mustSheet_(ss, TAB.req).appendRow([id, fmt_(now), String(hit[0]), String(hit[1]), n, '대기', '', '']);
        break;
      }
      case 'cancel': {
        const q = mustSheet_(ss, TAB.req);
        const last = q.getLastRow();
        if (last >= 2) {
          const vals = q.getRange(2, 1, last - 1, 6).getValues();
          for (let i = 0; i < vals.length; i++) {
            if (String(vals[i][0]) === String(b.reqId) && String(vals[i][5]) === '대기') {
              q.getRange(i + 2, 6).setValue('취소');
              break;
            }
          }
        }
        break;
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
  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');

  // 설정
  const setSh = ss.getSheetByName(TAB.set);
  const sv = setSh ? setSh.getRange(2, 1, 1, 6).getValues()[0] : ['정지', '대기', '', '', '', 1];
  const settings = { mode: String(sv[0] || '정지'), status: String(sv[1] || '대기'), task: String(sv[2] || ''),
    started: fmt_(sv[3]), lastRun: fmt_(sv[4]), batch: parseInt(sv[5], 10) || 1 };

  // 분야
  const fields = rows_(ss.getSheetByName(TAB.field), 8).map(r => ({
    id: String(r[0]), name: String(r[1]), topics: String(r[2]), target: String(r[3]),
    active: String(r[4] || 'N').toUpperCase(), count: parseInt(r[5], 10) || 0, last: fmt_(r[6]), recent: String(r[7] || '')
  })).filter(f => f.id);

  // 요청 (최근 30개 중 미완료 + 오늘 완료)
  const queue = rows_(ss.getSheetByName(TAB.req), 8).slice(-30).map(r => ({
    id: String(r[0]), time: fmt_(r[1]), fieldId: String(r[2]), field: String(r[3]),
    count: parseInt(r[4], 10) || 1, status: String(r[5] || '대기')
  })).filter(q => q.id && q.status !== '취소');

  // 실행기록 (최근 15개, 최신 먼저)
  const logs = rows_(ss.getSheetByName(TAB.log), 8).slice(-15).reverse().map(r => ({
    time: fmt_(r[0]), mode: String(r[1]), req: r[2], ok: r[3], fields: String(r[4]),
    titles: String(r[5]), avg: r[6], error: String(r[7] || '없음')
  }));

  // 패키지: 긴 글 칸은 읽지 않고 요약용 칸만
  const pkg = ss.getSheetByName(TAB.pkg);
  let recent = [], todayCount = 0, todaySum = 0, todayN = 0, total = 0;
  if (pkg && pkg.getLastRow() >= 2) {
    const last = pkg.getLastRow();
    total = last - 1;
    const meta = pkg.getRange(2, 1, total, 5).getValues();          // ID, 생성일시, 분야, 세부주제, 제목
    const tail = pkg.getRange(2, 13, total, 3).getValues();         // 품질점수, 실행방식, 상태
    for (let i = 0; i < total; i++) {
      if (fmt_(meta[i][1]).indexOf(today) === 0) {
        todayCount++;
        const sc = parseFloat(tail[i][0]);
        if (!isNaN(sc)) { todaySum += sc; todayN++; }
      }
    }
    for (let i = total - 1; i >= Math.max(0, total - 12); i--) {
      recent.push({ id: String(meta[i][0]), time: fmt_(meta[i][1]), field: String(meta[i][2]), topic: String(meta[i][3]),
        title: String(meta[i][4]), score: tail[i][0], state: String(tail[i][2] || '') });
    }
  }

  return {
    now: fmt_(new Date()),
    sheetUrl: ss.getUrl(),
    settings, fields, queue, logs, recent,
    today: { count: todayCount, avg: todayN ? Math.round(todaySum / todayN * 10) / 10 : 0 },
    totals: { packages: total }
  };
}

/* ---------- 도우미 ---------- */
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
