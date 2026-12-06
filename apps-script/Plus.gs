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
  gapMin: 30,          // 자동 생성 간격(분). 스크립트 속성 AUTO_GAP 으로 바꿀 수 있음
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
  const kj = k('심사점수'), ks = k('상태'), kr = k('개정차수'), kv = k('미리보기'), ko = k('결과물'), kg = k('정리');
  const out = [];
  rows.forEach(r => {
    const st = String(r[ks] || ''), js = kj >= 0 && r[kj] !== '' ? parseFloat(r[kj]) : NaN;
    if (st === '폐기') return;
    if (!(st === '사용함' || (kg >= 0 && String(r[kg]) === '추천') || (!isNaN(js) && js >= PLUS.pick))) return;
    out.push({ id: String(r[0]), time: fmt_(r[1]), field: String(r[2]), topic: String(r[3]), title: String(r[4]),
      sum: String(r[5] || ''), judge: isNaN(js) ? '' : js, state: st, rev: kr >= 0 ? (parseInt(r[kr], 10) || 0) : 0,
      preview: kv >= 0 && String(r[kv] || '').trim() !== '', output: ko >= 0 ? String(r[ko] || '') : '', via: String(r[13] || ''), score: isNaN(js) ? '' : js });
  });
  out.sort((a, b) => (b.state === '사용함') - (a.state === '사용함') || (+b.judge || 0) - (+a.judge || 0) || (a.time < b.time ? 1 : -1));
  const m = Math.max(1, Math.min(200, parseInt(limit, 10) || 60));
  return { items: out.slice(0, m), total: out.length, 기준: `심사 ${PLUS.pick}점 이상, 검수 「추천」, 또는 「사용함」` };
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

/* ======================================================================
 * v2.8 정기 검수 회차 + 묶음 제안
 * - 새 패키지가 REVIEW.every개 쌓이거나 마지막 검수 뒤 REVIEW.days일이 지나면 「검수 차례」.
 * - 부모가 쉬는 틱에 Writer에게 [검수]를 맡긴다: reviewPack(추린 목록) → 판정 → reviewSave.
 * - 정리 칸: 추천 / 유지 / 삭제 고려 / 강력 삭제 권유. 상태(폐기)는 바꾸지 않는다.
 * - 묶음은 「묶음제안」 탭에 제안으로만 남는다. 선생님이 현황판에서 「합치기 요청」을 눌러야 대기열에 들어간다.
 * ==================================================================== */
const REVIEW = {
  every: 20, days: 7, max: 80, maxBundle: 3,
  bundleTab: '묶음제안', logTab: '검수기록',
  bundleHead: ['제안ID', '제안일시', '이름', '분야', '원본', '흐름', '이유', '상태', '처리일시', '요청ID'],
  logHead: ['회차', '일시', '대상', '추천', '유지', '삭제 고려', '강력 삭제 권유', '묶음 제안', '요약']
};

function reviewIds_(ss) {
  const p = ss.getSheetByName(TAB.pkg);
  if (!p || p.getLastRow() < 2) return [];
  return p.getRange(2, 1, p.getLastRow() - 1, 1).getValues().map(x => String(x[0])).filter(Boolean);
}

function reviewState_(ss) {
  const pr = PropertiesService.getScriptProperties();
  const ids = reviewIds_(ss);
  let lastId = pr.getProperty('REVIEW_ID'), lastAt = parseInt(pr.getProperty('REVIEW_AT') || '0', 10);
  if (!lastId) {   // 처음: 지금을 기준점으로 삼는다
    lastId = ids.reduce((m, x) => x > m ? x : m, '');
    lastAt = Date.now();
    pr.setProperties({ REVIEW_ID: lastId, REVIEW_AT: String(lastAt) });
  }
  const fresh = ids.filter(x => x > lastId).length;
  const days = (Date.now() - lastAt) / 86400000;
  const due = fresh >= REVIEW.every || (days >= REVIEW.days && fresh > 0);
  const sh = ss.getSheetByName(REVIEW.bundleTab);
  const wait = sh && sh.getLastRow() > 1 ? sh.getRange(2, 8, sh.getLastRow() - 1, 1).getValues().filter(x => String(x[0]) === '제안').length : 0;
  return { 차례: due, 새패키지: fresh, 마지막검수: fmt_(new Date(lastAt)), 기준: `새 패키지 ${REVIEW.every}개 또는 ${REVIEW.days}일`, 대기묶음제안: wait };
}

/* Writer가 판정할 목록: 지난 검수 뒤 새 패키지 + 정리가 비었거나 유지·추천인 것 (폐기·통합됨 제외), 최신순 */
function reviewPack_(ss) {
  const p = mustSheet_(ss, TAB.pkg);
  const C = plusCols_(p);
  const w = p.getLastColumn(), n = p.getLastRow() - 1;
  if (n < 1) return { 대상: [] };
  const head = p.getRange(1, 1, 1, w).getValues()[0].map(String);
  const k = h => head.indexOf(h);
  const kj = k('심사점수'), ks = k('상태'), kr = k('개정차수');
  const lastId = PropertiesService.getScriptProperties().getProperty('REVIEW_ID') || '';
  const rows = p.getRange(2, 1, n, w).getValues().filter(r => String(r[0]));
  const pick = rows.filter(r => {
    const st = String(r[ks] || ''), tg = String(r[C['정리'] - 1] || '');
    if (st === '폐기' || tg === '통합됨') return false;
    return String(r[0]) > lastId || tg === '' || tg === '유지' || tg === '추천';
  }).reverse().slice(0, REVIEW.max);
  const sh = ss.getSheetByName(REVIEW.bundleTab);
  const prev = sh && sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues().filter(x => String(x[0])).map(x => `${x[2]} (${x[7]})`) : [];
  return {
    회차: 'V-' + Utilities.formatDate(new Date(), TZ, 'yyMMdd-HHmm'),
    대상: pick.map(r => ({ ID: String(r[0]), 분야: String(r[2]), 제목: String(r[4]), 결과물: String(r[C['결과물'] - 1] || ''),
      요약: String(r[5] || '').replace(/\s+/g, ' ').slice(0, 90), 심사: kj >= 0 ? String(r[kj]) : '', 상태: String(r[ks] || ''),
      개정: kr >= 0 ? String(r[kr] || '0') : '0', 미리보기: String(r[C['미리보기'] - 1] || '').trim() ? 'Y' : 'N', 지금정리: String(r[C['정리'] - 1] || '') })),
    이전묶음제안: prev.slice(-15),
    안내: '정리는 추천/유지/삭제 고려/강력 삭제 권유 중 하나. 묶음은 최대 ' + REVIEW.maxBundle + '개, 원본 2개 이상. reviewSave로 한 번에 저장'
  };
}

function reviewSheet_(ss, name, head) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#1D1D1F').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
  }
  return sh;
}

/* {op:'reviewSave', 회차, items:[{ID,정리,이유}], 묶음:[{이름,분야,원본:'P-..;P-..',흐름,이유}], 요약} */
function reviewSave_(ss, r, now) {
  const ok = ['추천', '유지', '삭제 고려', '강력 삭제 권유'];
  const items = (r.items || []).filter(x => ok.indexOf(String(x.정리)) >= 0);
  const t = plusTriage_(ss, { items: items });
  const sh = reviewSheet_(ss, REVIEW.bundleTab, REVIEW.bundleHead);
  const have = sh.getLastRow() > 1 ? sh.getRange(2, 3, sh.getLastRow() - 1, 6).getValues().filter(x => String(x[5]) === '제안').map(x => String(x[0])) : [];
  const ids = reviewIds_(ss);
  let added = 0;
  (r.묶음 || []).slice(0, REVIEW.maxBundle).forEach((b, i) => {
    const src = String(Array.isArray(b.원본) ? b.원본.join(';') : b.원본 || '').split(/[;,\s]+/).filter(x => ids.indexOf(x) >= 0);
    const name = String(b.이름 || '').trim();
    if (!name || src.length < 2 || have.indexOf(name) >= 0) return;
    const id = 'B-' + Utilities.formatDate(new Date(), TZ, 'yyMMdd-HHmm') + '-' + (i + 1);
    const row = [id, now, name, String(b.분야 || ''), src.join(';'), String(b.흐름 || ''), String(b.이유 || ''), '제안', '', ''];
    sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setNumberFormat('@').setValues([row]);
    added++;
  });
  const cnt = s => items.filter(x => x.정리 === s).length;
  const lg = reviewSheet_(ss, REVIEW.logTab, REVIEW.logHead);
  const lrow = [String(r.회차 || ''), now, String(items.length), cnt('추천'), cnt('유지'), cnt('삭제 고려'), cnt('강력 삭제 권유'), String(added), String(r.요약 || '')].map(String);
  lg.getRange(lg.getLastRow() + 1, 1, 1, lrow.length).setNumberFormat('@').setValues([lrow]);
  const max = ids.reduce((m, x) => x > m ? x : m, '');
  PropertiesService.getScriptProperties().setProperties({ REVIEW_ID: max, REVIEW_AT: String(Date.now()) });
  return { 완료: true, 정리반영: t.반영, 없는ID: t.없음, 묶음제안: added };
}

/* 현황판 묶음 제안 목록 */
function bundles_(ss) {
  const sh = ss.getSheetByName(REVIEW.bundleTab);
  const items = sh && sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues().filter(x => String(x[0])).reverse().slice(0, 50)
    .map(x => ({ id: String(x[0]), time: fmt_(x[1]), name: String(x[2]), field: String(x[3]), sources: String(x[4]), flow: String(x[5]), why: String(x[6]), state: String(x[7]), done: fmt_(x[8]), req: String(x[9]) })) : [];
  return { items: items, review: reviewState_(ss) };
}

/* 선생님이 현황판에서 묶음 제안을 받거나 보류 */
function bundleDecide_(ss, b) {
  const sh = mustSheet_(ss, REVIEW.bundleTab);
  const i = findRow_(sh, 1, b.id);
  if (i < 0) throw new Error('묶음 제안을 찾을 수 없어요');
  const v = sh.getRange(i, 1, 1, 10).getValues()[0];
  if (String(v[7]) !== '제안') throw new Error('이미 처리된 제안이에요: ' + v[7]);
  const now = new Date();
  if (b.action === 'bundleReject') { sh.getRange(i, 8, 1, 2).setValues([['보류', fmt_(now)]]); return { 상태: '보류' }; }
  const f = mustSheet_(ss, TAB.field);
  const fr = rows_(f, 2).filter(x => String(x[0]));
  let hit = fr.find(x => String(x[1]) === String(v[3]));
  if (!hit) {   // 분야 이름이 없으면 첫 원본 패키지의 분야
    const p = mustSheet_(ss, TAB.pkg);
    const src = String(v[4]).split(';')[0];
    const pi = findRow_(p, 1, src);
    const fn = pi > 0 ? String(p.getRange(pi, 3).getValue()) : '';
    hit = fr.find(x => String(x[1]) === fn) || fr[0];
  }
  const q = mustSheet_(ss, TAB.req);
  let id = 'R-' + Utilities.formatDate(now, TZ, 'yyMMdd-HHmmss');
  while (findRow_(q, 1, id) > 0) id += 'a';
  if (String(q.getRange(1, 9).getValue()) !== '주제') q.getRange(1, 9, 1, 2).setValues([['주제', '원본']]).setFontWeight('bold');
  const topic = '학기 패키지로 합치기: ' + v[2] + (String(v[5]) ? ' — 흐름: ' + v[5] : '');
  q.appendRow([id, fmt_(now), String(hit[0]), String(hit[1]), 1, '대기', '', '', topic, String(v[4])]);
  sh.getRange(i, 8, 1, 3).setValues([['수락', fmt_(now), id]]);
  return { 상태: '수락', 요청ID: id };
}

/* ---------- v2.9 읽히는 문장: 제목·요약설명·결과물만 고친다 (심사·개정차수는 그대로, 고치기 전 글은 개정기록에 남김) ----------
 * {op:'setText', items:[{ID, 제목?, 요약설명?, 결과물?}]} */
function plusSetText_(ss, r, now) {
  const p = mustSheet_(ss, TAB.pkg);
  const C = plusCols_(p);
  const head = p.getRange(1, 1, 1, p.getLastColumn()).getValues()[0].map(String);
  const col = { 제목: 5, 요약설명: 6, 결과물: C['결과물'] };
  const kLog = head.indexOf('개정기록') + 1;
  const out = { 반영: 0, 없음: [] };
  (r.items || []).forEach(it => {
    const i = findRow_(p, 1, it.ID);
    if (i < 0) { out.없음.push(it.ID); return; }
    const old = [];
    Object.keys(col).forEach(k => {
      if (it[k] === undefined || String(it[k]).trim() === '') return;
      const c = p.getRange(i, col[k]);
      old.push(k + ': ' + String(c.getValue()).slice(0, 200));
      c.setNumberFormat('@').setValue(String(it[k]).trim());
    });
    if (old.length && kLog > 0) {
      const lc = p.getRange(i, kLog), prev = String(lc.getValue() || '');
      lc.setNumberFormat('@').setValue((prev ? prev + '\n' : '') + now + ' 문장 정리(이전) ' + old.join(' | '));
    }
    if (old.length) out.반영++;
  });
  return out;
}

/* ======================================================================
 * v4 (강민수 요청서 12/6)
 * - setFieldTopics: 분야 탭의 세부주제후보를 바꾼다. {op:'setFieldTopics', items:[{분야ID, 세부주제후보}]}
 * - colorV4: 이 시각 뒤에 만든 패키지 행을 채도 낮은 초록 두 톤으로 번갈아 칠하는 조건부 서식을 맨 앞에 넣는다(한 번만).
 * ==================================================================== */
const V4 = { green: ['#DCE6DA', '#EAF0E7'] };

function plusFieldTopics_(ss, r) {
  const f = mustSheet_(ss, TAB.field);
  const out = { 반영: [], 없음: [] };
  (r.items || []).forEach(it => {
    const i = findRow_(f, 1, it.분야ID);
    if (i < 0) { out.없음.push(it.분야ID); return; }
    f.getRange(i, 3).setNumberFormat('@').setValue(String(it.세부주제후보 || ''));
    out.반영.push(it.분야ID);
  });
  return out;
}

function plusColorV4_(ss, r) {
  const pr = PropertiesService.getScriptProperties();
  if (pr.getProperty('V4_SINCE') && !r.다시) return { 완료: true, 기준: pr.getProperty('V4_SINCE'), 이미: true };
  const since = String(r.기준 || ('P-' + Utilities.formatDate(new Date(), TZ, 'yyMMdd-HHmmss')));
  const p = mustSheet_(ss, TAB.pkg);
  const last = p.getRange(1, Math.max(p.getLastColumn(), 26)).getA1Notation().replace(/\d+/g, '');
  const rng = [p.getRange('A2:' + last + '3000')];
  const f = even => `=AND($A2>="${since}",${even ? 'ISEVEN' : 'ISODD'}(ROW()))`;
  const old = p.getConditionalFormatRules().filter(x => {
    const c = x.getBooleanCondition && x.getBooleanCondition();
    const v = c ? String(c.getCriteriaValues()[0] || '') : '';
    return v.indexOf('$A2>="P-') < 0;   // 예전에 넣은 v4 규칙은 빼고 다시 넣는다
  });
  p.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(f(true)).setBackground(V4.green[0]).setFontColor('#000000').setRanges(rng).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(f(false)).setBackground(V4.green[1]).setFontColor('#000000').setRanges(rng).build()
  ].concat(old));
  pr.setProperty('V4_SINCE', since);
  return { 완료: true, 기준: since };
}

/* ======================================================================
 * 협업 페이지 (collab.html) — 메일 대신 쓰는 작업 공유판. 시트에는 아무 탭도 만들지 않는다.
 * - 기록은 스크립트 속성 COLLAB_n 조각에 JSON으로 최근 COLLAB.keep건만 보관한다.
 * - 지금 작업 중: collabPing 이 PRES_<누가> 에 마지막 시각·작업을 남긴다(5분 안이면 활성).
 * - 최근 활동: 협업 기록 + 머신 실행기록 + 새 패키지 + 금지규칙 + 검수기록을 시간순으로 합친다.
 * ==================================================================== */
const COLLAB = {
  people: ['김지용', '강민수', '김지용의 Claude', '강민수의 Claude'],
  kinds: ['메모', '작업', '확인 요청', '결정 필요', '인계'], activeMin: 5, keep: 150, chunk: 8000
};

function collabLoad_() {
  const pr = PropertiesService.getScriptProperties();
  const n = parseInt(pr.getProperty('COLLAB_N') || '0', 10);
  let js = '';
  for (let k = 0; k < n; k++) js += pr.getProperty('COLLAB_' + k) || '';
  try { return js ? JSON.parse(js) : []; } catch (e) { return []; }
}
function collabSave_(list) {
  const pr = PropertiesService.getScriptProperties();
  const js = JSON.stringify(list.slice(-COLLAB.keep));
  const old = parseInt(pr.getProperty('COLLAB_N') || '0', 10);
  const parts = {};
  let n = 0;
  for (let k = 0; k < js.length; k += COLLAB.chunk) parts['COLLAB_' + (n++)] = js.slice(k, k + COLLAB.chunk);
  parts.COLLAB_N = String(n);
  pr.setProperties(parts);
  for (let k = n; k < old; k++) pr.deleteProperty('COLLAB_' + k);
}
function collabWho_(w) {
  const x = String(w || '').trim();
  if (COLLAB.people.indexOf(x) < 0) throw new Error('누가: ' + COLLAB.people.join(', ') + ' 중 하나');
  return x;
}
function collabTouch_(who, task) {
  const pr = PropertiesService.getScriptProperties(), key = 'PRES_' + who;
  const old = JSON.parse(pr.getProperty(key) || '{}');
  pr.setProperty(key, JSON.stringify({ at: Date.now(), task: task === null ? (old.task || '') : task }));
}

/* {action:'collabPost', who, kind, text, link} */
function collabPost_(ss, b) {
  const who = collabWho_(b.who), kind = COLLAB.kinds.indexOf(b.kind) >= 0 ? b.kind : '메모';
  const text = String(b.text || '').trim();
  if (!text) throw new Error('내용을 적어 주세요');
  const list = collabLoad_(), now = new Date();
  let id = 'C-' + Utilities.formatDate(now, TZ, 'yyMMdd-HHmmss');
  while (list.some(x => x.id === id)) id += 'a';
  const open = kind === '확인 요청' || kind === '결정 필요';
  list.push({ id: id, time: fmt_(now), who: who, kind: kind, text: text.slice(0, kind === '인계' ? 3000 : 800), link: String(b.link || '').slice(0, 300), state: open ? '열림' : '', reply: [] });
  collabSave_(list);
  collabTouch_(who, kind === '작업' ? null : null);
  return { id: id };
}

/* {action:'collabPing', who, task, end} — 작업 중 표시. end:true 면 작업 끝 */
function collabPing_(ss, b) {
  const who = collabWho_(b.who);
  const pr = PropertiesService.getScriptProperties();
  const old = JSON.parse(pr.getProperty('PRES_' + who) || '{}');
  if (b.end) {
    if (old.task) collabPost_(ss, { who: who, kind: '작업', text: '끝: ' + old.task });
    pr.setProperty('PRES_' + who, JSON.stringify({ at: Date.now(), task: '' }));
    return { 완료: true };
  }
  const task = String(b.task || '').trim().slice(0, 80);
  if (task && task !== old.task) collabPost_(ss, { who: who, kind: '작업', text: '시작: ' + task });
  collabTouch_(who, task || old.task || '');
  return { 완료: true };
}

/* {action:'collabDone', id, who, reply, done} — 답글을 달고, done:true 면 닫는다 */
function collabDone_(ss, b) {
  const who = collabWho_(b.who);
  const list = collabLoad_(), x = list.find(y => y.id === b.id);
  if (!x) throw new Error('항목을 찾을 수 없어요');
  const now = fmt_(new Date()), reply = String(b.reply || '').trim();
  if (reply) (x.reply = x.reply || []).push({ time: now, who: who, text: reply.slice(0, 500) });
  if (b.done) { x.state = '완료'; x.done = now + ' ' + who; }
  collabSave_(list);
  collabTouch_(who, null);
  return { 완료: true };
}

/* GET ?action=collab */
function collab_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const pr = PropertiesService.getScriptProperties(), nowMs = Date.now();
  const people = COLLAB.people.map(w => {
    const x = JSON.parse(pr.getProperty('PRES_' + w) || '{}');
    return { who: w, at: x.at ? fmt_(new Date(x.at)) : '', active: !!x.at && nowMs - x.at < COLLAB.activeMin * 60000, task: x.task || '' };
  });
  const sv = mustSheet_(ss, TAB.set).getRange(2, 1, 1, 6).getValues()[0];
  const machine = { mode: String(sv[0]), status: String(sv[1]), task: String(sv[2]), start: fmt_(sv[3]), last: fmt_(sv[4]) };
  const items = collabLoad_();
  const feed = items.map(x => ({ time: x.time, who: x.who, kind: x.kind, text: x.text, link: x.link, id: x.id, state: x.state, reply: x.reply || [] }));
  try {
    rows_(ss.getSheetByName(TAB.log), 8).slice(-40).forEach(r => feed.push({ time: fmt_(r[0]), who: '프롬프트 머신', kind: '실행',
      text: [String(r[1]), String(r[5] || ''), String(r[7] || '') && String(r[7]) !== '없음' ? '오류: ' + r[7] : ''].filter(Boolean).join(' · ') }));
  } catch (e) {}
  try {
    board_(25).items.forEach(x => feed.push({ time: x.time, who: '프롬프트 머신', kind: '새 패키지', text: x.title + (x.judge !== '' ? ' (' + x.judge + '점)' : ''), pkg: x.id }));
  } catch (e) {}
  try {
    guardRules_(ss).slice(-10).forEach(x => feed.push({ time: x.추가일, who: x.출처, kind: '금지규칙', text: x.규칙ID + ' ' + x.금지.slice(0, 80) + (x.상태 === '보류' ? ' (보류)' : '') }));
  } catch (e) {}
  try {
    const lg = ss.getSheetByName(REVIEW.logTab);
    if (lg && lg.getLastRow() > 1) lg.getRange(2, 1, lg.getLastRow() - 1, 9).getValues().slice(-10).forEach(x => feed.push({ time: fmt_(x[1]), who: 'Prompt Writer', kind: '검수', text: x[0] + ' 추천 ' + x[3] + ' · 삭제 고려 ' + x[5] + ' · 묶음 제안 ' + x[7] }));
  } catch (e) {}
  feed.sort((a, b) => a.time < b.time ? 1 : -1);
  return { people: people, machine: machine, open: items.filter(x => x.state === '열림').reverse(), feed: feed.slice(0, 80), now: fmt_(new Date()) };
}
