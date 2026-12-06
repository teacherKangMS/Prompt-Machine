/**
 * PROMPT//MACHINE v2.5 추가 기능
 * - 결과물: 선생님 손에 남는 결과물 형태(학습지, PPT, 영상 대본, 웹페이지 등) 한 줄
 * - 미리보기: 패키지마다 가짜 자료로 첫 요청을 돌렸을 때 나올 결과물을 「미리보기」 칸에 저장
 * - 추천 컬렉션: 심사 8점 이상이거나 선생님이 「사용함」으로 표시한 패키지만 모아 보기
 * - 자동 간격: 틱(20분마다)이 와도 자동 생성은 시간당 1회만. 대기 요청과 AUTO 버튼 직후는 바로 실행
 * - Code.gs(Pass.gs)·Learn.gs 에서 아래 함수를 부른다.
 */

const PLUS = {
  cols: ['결과물', '미리보기', '정리', '정리이유'],
  gapMin: 60,          // 자동 생성 간격(분). 스크립트 속성 AUTO_GAP 으로 바꿀 수 있음
  graceMin: 5,         // 틱 시각이 조금 어긋나도 돌도록 여유
  forceMin: 15,        // AUTO를 누른 뒤 이 시간 안의 틱은 간격과 관계없이 실행
  pick: 8              // 추천 컬렉션 기준 심사점수
};

/* 패키지 탭 오른쪽에 추가 칸을 보장하고 {이름: 열번호} 를 돌려준다 */
function plusCols_(p) {
  const lastCol = Math.max(p.getLastColumn(), 15);
  const head = p.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
  const map = {};
  let next = lastCol + 1;
  PLUS.cols.forEach(h => {
    const k = head.indexOf(h);
    if (k < 0) { p.getRange(1, next).setValue(h).setFontWeight('bold'); map[h] = next++; }
    else map[h] = k + 1;
  });
  return map;
}

/* 저장·개정 때 미리보기 같은 추가 칸을 쓴다(값이 있을 때만) */
function plusWrite_(p, row, v) {
  if (!v) return;
  const C = plusCols_(p);
  PLUS.cols.forEach(h => {
    if (v[h] !== undefined && String(v[h]).trim() !== '') p.getRange(row, C[h]).setNumberFormat('@').setValue(String(v[h]));
  });
}

/* 패키지 한 건을 읽을 때 추가 칸을 붙인다 */
function plusRead_(p, row, o) {
  const w = p.getLastColumn(), head = p.getRange(1, 1, 1, w).getValues()[0].map(String), vals = p.getRange(row, 1, 1, w).getValues()[0];
  PLUS.cols.forEach(h => { const k = head.indexOf(h); o[h] = k >= 0 ? String(vals[k] === undefined ? '' : vals[k]) : ''; });
  return o;
}

/* ---------- 자동 간격 ---------- */
function plusGap_() {
  const v = parseInt(PropertiesService.getScriptProperties().getProperty('AUTO_GAP') || '', 10);
  return v > 0 ? v : PLUS.gapMin;
}
function plusTime_(v) {
  if (!v) return null;
  if (Object.prototype.toString.call(v) === '[object Date]') return v;
  const m = String(v).match(/^(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})/);
  return m ? new Date(`${m[1]}-${m[2]}-${m[3]}T${m[4]}:${m[5]}:00+09:00`) : null;
}
/** state 결과에 붙일 자동 실행 판단. sv = 설정 2행 [머신모드, 현재상태, 현재작업, 작업시작, 마지막실행, 회차개수] */
function plusAuto_(sv) {
  const gap = plusGap_();
  const props = PropertiesService.getScriptProperties();
  const force = parseInt(props.getProperty('FORCE_AT') || '0', 10);
  const forced = force && Date.now() - force < PLUS.forceMin * 60000;
  const base = plusTime_(sv[3]) || plusTime_(sv[4]);       // 지난 실행이 시작한 시각(없으면 끝난 시각)
  const next = base ? new Date(base.getTime() + (gap - PLUS.graceMin) * 60000) : null;
  const ok = !!forced || !next || Date.now() >= next.getTime();
  return { 자동가능: ok, 자동간격분: gap, 다음자동: next && !forced ? fmt_(new Date(base.getTime() + gap * 60000)) : '지금',
    안내: ok ? '이번 틱에 자동 생성 가능' : '자동 생성 간격이 아직 안 됨: 대기 요청이 없으면 이번 틱은 쉰다' };
}
function plusForce_() { PropertiesService.getScriptProperties().setProperty('FORCE_AT', String(Date.now())); }
function plusUnforce_() { PropertiesService.getScriptProperties().deleteProperty('FORCE_AT'); }

/* ---------- 추천 컬렉션 ---------- */
function collection_(limit) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const p = ss.getSheetByName(TAB.pkg);
  if (!p || p.getLastRow() < 2) return { items: [], total: 0 };
  const w = p.getLastColumn(), n = p.getLastRow() - 1;
  const head = p.getRange(1, 1, 1, w).getValues()[0].map(String);
  const rows = p.getRange(2, 1, n, w).getValues();
  const k = name => head.indexOf(name);
  const kj = k('심사점수'), ks = k('상태'), kr = k('개정차수'), kv = k('미리보기'), ko = k('결과물');
  const out = [];
  rows.forEach(r => {
    const st = String(r[ks] || ''), js = kj >= 0 && r[kj] !== '' ? parseFloat(r[kj]) : NaN;
    if (st === '폐기') return;
    if (!(st === '사용함' || (!isNaN(js) && js >= PLUS.pick))) return;
    out.push({ id: String(r[0]), time: fmt_(r[1]), field: String(r[2]), topic: String(r[3]), title: String(r[4]),
      sum: String(r[5] || ''), judge: isNaN(js) ? '' : js, state: st, rev: kr >= 0 ? (parseInt(r[kr], 10) || 0) : 0,
      preview: kv >= 0 && String(r[kv] || '').trim() !== '', output: ko >= 0 ? String(r[ko] || '') : '', via: String(r[13] || ''), score: isNaN(js) ? '' : js });
  });
  out.sort((a, b) => (b.state === '사용함') - (a.state === '사용함') || (+b.judge || 0) - (+a.judge || 0) || (a.time < b.time ? 1 : -1));
  const m = Math.max(1, Math.min(200, parseInt(limit, 10) || 60));
  return { items: out.slice(0, m), total: out.length, 기준: `심사 ${PLUS.pick}점 이상 또는 「사용함」` };
}

/* ---------- 현황판(board.html) 목록: 최신순, 카드에 필요한 칸만 ---------- */
function board_(limit) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const p = ss.getSheetByName(TAB.pkg);
  if (!p || p.getLastRow() < 2) return { items: [], total: 0 };
  const w = p.getLastColumn(), n = p.getLastRow() - 1;
  const head = p.getRange(1, 1, 1, w).getValues()[0].map(String);
  const m = Math.max(1, Math.min(300, parseInt(limit, 10) || 150));
  const start = Math.max(2, p.getLastRow() - m + 1);
  const rows = p.getRange(start, 1, p.getLastRow() - start + 1, w).getValues();
  const k = name => head.indexOf(name);
  const kj = k('심사점수'), ks = k('상태'), kv = k('미리보기'), ko = k('결과물'), kt = k('결과유형'), kr = k('개정차수'), kg = k('정리'), kw = k('정리이유');
  const items = rows.filter(r => String(r[0])).reverse().map(r => {
    const js = kj >= 0 && r[kj] !== '' ? parseFloat(r[kj]) : NaN;
    return { id: String(r[0]), time: fmt_(r[1]), field: String(r[2]), topic: String(r[3]), title: String(r[4]),
      sum: String(r[5] || ''), output: ko >= 0 ? String(r[ko] || '') : '', type: kt >= 0 ? String(r[kt] || '') : '',
      judge: isNaN(js) ? '' : js, self: String(r[12] || ''), via: String(r[13] || ''), state: String(r[ks] || ''),
      rev: kr >= 0 ? (parseInt(r[kr], 10) || 0) : 0, preview: kv >= 0 && String(r[kv] || '').trim() !== '',
      triage: kg >= 0 ? String(r[kg] || '') : '', why: kw >= 0 ? String(r[kw] || '') : '' };
  });
  return { items: items, total: n };
}

/* ---------- 정리 제안: 예전 패키지를 지금 기준으로 다시 보고 「정리」 칸에 표시 (상태는 바꾸지 않음) ----------
 * {op:'triage', items:[{ID, 정리:'강력 삭제 권유|삭제 고려|유지', 이유, 결과물}]}
 * 결과물 칸은 비어 있을 때만 채운다. 실제 폐기는 선생님이 「폐기」를 눌러서 한다. */
function plusTriage_(ss, r) {
  const p = mustSheet_(ss, TAB.pkg);
  const C = plusCols_(p);
  const ids = p.getRange(2, 1, Math.max(1, p.getLastRow() - 1), 1).getValues().map(x => String(x[0]));
  const out = { 반영: 0, 없음: [] };
  (r.items || []).forEach(it => {
    const i = ids.indexOf(String(it.ID));
    if (i < 0) { out.없음.push(it.ID); return; }
    const row = i + 2;
    p.getRange(row, C['정리']).setNumberFormat('@').setValue(String(it.정리 || ''));
    p.getRange(row, C['정리이유']).setNumberFormat('@').setValue(String(it.이유 || ''));
    if (it.결과물 && !String(p.getRange(row, C['결과물']).getValue()).trim()) p.getRange(row, C['결과물']).setNumberFormat('@').setValue(String(it.결과물));
    out.반영++;
  });
  return out;
}
