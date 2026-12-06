/**
 * PROMPT//MACHINE 자체 학습 루프 (v2.3)
 * - 심사(judge): 다른 모델(Prompt Writer·Claude)이 엄격 채점 → 패키지 탭 오른쪽 칸에 기록
 * - 학습노트: 분야·결과유형별 평균 심사점수와 판정(권장/보통/주의/제외/재시험), 교훈 목록을 자동 집계
 * - 개정(revise): 점수가 낮은 패키지를 고쳐 같은 행에 덮어쓰고, 이전 판은 「개정이력」 탭에 보관
 * - Code.gs(Pass.gs)의 agent_ 에서 모르는 op는 learnAgent_ 로 넘어온다.
 */

const LEARN = {
  since: 'P-261206-074927',        // 이 ID부터가 현재 지침(v3) 결과물. 이전 행은 통계에 넣지 않는다(개정되면 포함)
  tab: '학습노트', hist: '개정이력',
  cols: ['심사점수', '감점사유', '결과유형', '교훈', '심사일시', '개정차수', '개정기록'],
  types: ['문서 생성형', '분석·보고형', '학생 대화형', '자동화 흐름형'],
  maxRevise: 2,                    // 한 패키지 최대 개정 횟수
  reviseBelow: 8,                  // 심사점수가 이 값 미만이면 개정 후보(7점도 다듬어 8점 이상으로)
  minN: 3, exclude: 5.5, caution: 6.5, good: 8,
  retestDays: 30,
  revisePaused: true,              // v4: 새 글이 괜찮아질 때까지 개정을 멈춘다(선생님 확인 후 false)
  lessonsN: 3                      // v4: learn 에 싣는 교훈 수
};

/* 패키지 탭 오른쪽에 학습 칸을 보장하고 {이름: 열번호} 를 돌려준다 */
function learnCols_(p) {
  const lastCol = Math.max(p.getLastColumn(), 16);
  const head = p.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
  const map = {};
  let next = lastCol + 1;
  LEARN.cols.forEach(h => {
    let k = head.indexOf(h);
    if (k < 0) {
      p.getRange(1, next).setValue(h).setFontWeight('bold');
      map[h] = next++;
    } else map[h] = k + 1;
  });
  return map;
}

function learnAgent_(ss, r, now, nv) {
  const p = mustSheet_(ss, TAB.pkg);
  const C = learnCols_(p);
  switch (r.op) {

    /* 엄격 심사 결과 기록 */
    case 'judge': {
      const i = findRow_(p, 1, r.ID);
      if (i < 0) throw new Error('패키지를 찾을 수 없어요: ' + r.ID);
      let sc = parseFloat(r.심사점수);
      if (isNaN(sc)) throw new Error('심사점수는 0~10 숫자여야 해요');
      sc = Math.max(0, Math.min(10, Math.round(sc * 10) / 10));
      const type = LEARN.types.indexOf(String(r.결과유형 || '')) >= 0 ? String(r.결과유형) : String(r.결과유형 || '');
      [['심사점수', String(sc)], ['감점사유', nv(r.감점사유)], ['결과유형', type], ['교훈', nv(r.교훈)], ['심사일시', now]]
        .forEach(([h, v]) => p.getRange(i, C[h]).setNumberFormat('@').setValue(v));
      SpreadsheetApp.flush();
      const note = learnRebuild_(ss);
      return { 완료: true, ID: r.ID, 심사점수: sc, 개정필요: sc < LEARN.reviseBelow, 학습노트갱신: note.rows };
    }

    /* 생성 전에 읽는 학습 요약 */
    case 'learn': {
      const L = learnCompute_(ss);
      return {
        규칙: '금지규칙은 지침과 같은 무게로 따른다(출처가 선생님 지적인 규칙이 가장 우선). 커넥터는 커넥터목록에서 업무에 맞는 것을 고른다. 판정이 "제외"인 분야·결과유형 조합은 고르지 않는다. "주의"는 교훈을 반영할 때만 고른다. "재시험"은 한 번 다시 시도해도 된다. 교훈은 이번 생성에 반드시 반영한다.',
        판정: L.table.filter(x => x.판정 !== '보통' || x.횟수 >= LEARN.minN).slice(0, 30),
        자주나온감점: L.tags.slice(0, 8),
        교훈: L.lessons.slice(0, LEARN.lessonsN),
        잘된점: L.goods.slice(0, 2),
        심사대기: L.unjudged, 개정후보: L.reviseCount,
        ...(typeof guardForLearn_ === 'function' ? guardForLearn_(ss) : {})   // 금지규칙·커넥터목록 (Guard.gs)
      };
    }

    /* 이번 회차 유지보수 대상 하나: 심사 → 개정 순 */
    case 'nextWork': {
      const rows = learnRows_(p, C);
      const live = rows.filter(x => x.state !== '폐기');
      const newUnjudged = live.filter(x => x.era && x.score === null);
      if (newUnjudged.length) { const x = newUnjudged[0]; return { 종류: '심사', ID: x.id, 제목: x.title }; }
      const rev = live.filter(x => x.era && x.score !== null && x.score < LEARN.reviseBelow && x.rev < LEARN.maxRevise)
        .sort((a, b) => a.score - b.score);
      if (LEARN.revisePaused) return { 종류: '없음', 안내: '개정은 잠시 멈춤(v4). 심사만 한다' };
      if (rev.length) { const x = rev[0]; return { 종류: '개정', ID: x.id, 제목: x.title, 심사점수: x.score, 감점사유: x.tags, 교훈: x.lesson, 개정차수: x.rev }; }
      const old = live.filter(x => !x.era && x.rev === 0);
      if (old.length) { const x = old[0]; return { 종류: '개정', ID: x.id, 제목: x.title, 심사점수: x.score, 감점사유: x.tags || '이전 지침(v3 이전) 결과물: 규모·현장성 미달', 교훈: '', 개정차수: 0, 이전지침: true }; }
      return { 종류: '없음' };
    }

    /* 개정본 저장: 이전 판 백업 → 같은 행 덮어쓰기 → 재심사 대기 */
    case 'revisePackage': {
      const i = findRow_(p, 1, r.ID);
      if (i < 0) throw new Error('패키지를 찾을 수 없어요: ' + r.ID);
      const width = Math.max(p.getLastColumn(), C['개정기록']);
      const old = p.getRange(i, 1, 1, width).getValues()[0];
      const h = learnHist_(ss);
      const snap = {}; PKG_HEAD.forEach((k, j) => snap[k] = String(old[j] === undefined ? '' : old[j]));
      let js = JSON.stringify(snap); if (js.length > 49000) js = js.slice(0, 49000);
      const revNo = (parseInt(old[C['개정차수'] - 1], 10) || 0) + 1;
      h.getRange(h.getLastRow() + 1, 1, 1, 6).setNumberFormat('@')
        .setValues([[String(r.ID), now, String(revNo - 1), String(old[C['심사점수'] - 1] || ''), String(old[C['감점사유'] - 1] || ''), js]]);
      const v = r.패키지 || {};
      const keep = { ID: 1, 생성일시: 1, 상태: 1 };
      PKG_HEAD.forEach((k, j) => { if (!keep[k] && v[k] !== undefined && String(v[k]).trim() !== '') p.getRange(i, j + 1).setNumberFormat('@').setValue(String(v[k])); });
      plusWrite_(p, i, v);   // 미리보기 (Plus.gs)
      const log = String(old[C['개정기록'] - 1] || '');
      const line = now + ' r' + revNo + ': ' + nv(r.개정요약 || '개정');
      [['개정차수', String(revNo)], ['개정기록', (log ? log + '\n' : '') + line], ['심사점수', ''], ['감점사유', ''], ['교훈', ''], ['심사일시', '']]
        .forEach(([k, val]) => p.getRange(i, C[k]).setNumberFormat('@').setValue(val));
      SpreadsheetApp.flush();
      return { 완료: true, ID: r.ID, 개정차수: revNo, 다음: '같은 ID로 심사를 다시 받는다' };
    }

    case 'learnRebuild':
      return learnRebuild_(ss);

    default:
      return guardAgent_(ss, r, now, nv);   // 금지규칙·커넥터 (Guard.gs)
  }
}

/* 패키지 행을 학습용으로 읽기 (긴 글 칸은 읽지 않음) */
function learnRows_(p, C) {
  const n = p.getLastRow() - 1;
  if (n < 1) return [];
  const meta = p.getRange(2, 1, n, 5).getValues();
  const st = p.getRange(2, 15, n, 1).getValues();
  const first = Math.min.apply(null, LEARN.cols.map(h => C[h]));
  const last = Math.max.apply(null, LEARN.cols.map(h => C[h]));
  const ext = p.getRange(2, first, n, last - first + 1).getValues();
  const g = (row, h) => row[C[h] - first];
  return meta.map((m, k) => {
    const e = ext[k], s = String(g(e, '심사점수'));
    const rev = parseInt(g(e, '개정차수'), 10) || 0;
    const id = String(m[0]);
    return { id, time: fmt_(m[1]), field: String(m[2]), topic: String(m[3]), title: String(m[4]), state: String(st[k][0] || ''),
      score: s === '' || isNaN(parseFloat(s)) ? null : parseFloat(s), tags: String(g(e, '감점사유') || ''),
      type: String(g(e, '결과유형') || ''), lesson: String(g(e, '교훈') || ''), judged: fmt_(g(e, '심사일시')),
      rev, era: id >= LEARN.since || rev > 0 };
  }).filter(x => x.id);
}

function learnCompute_(ss) {
  const p = mustSheet_(ss, TAB.pkg);
  const C = learnCols_(p);
  const rows = learnRows_(p, C);
  const eff = x => x.state === '사용함' ? Math.max(9, x.score || 0) : x.state === '폐기' ? 2 : x.score;
  const used = rows.filter(x => x.era && (x.score !== null || x.state === '사용함' || x.state === '폐기'));
  const groups = {};
  const add = (key, kind, x) => {
    const g = groups[key] || (groups[key] = { 구분: kind, 항목: key, 횟수: 0, 합: 0, 사용함: 0, 폐기: 0, 마지막: '' });
    g.횟수++; g.합 += eff(x); if (x.state === '사용함') g.사용함++; if (x.state === '폐기') g.폐기++;
    if ((x.judged || x.time) > g.마지막) g.마지막 = x.judged || x.time;
  };
  used.forEach(x => {
    add(x.field, '분야', x);
    if (x.type) { add(x.type, '결과유형', x); add(x.field + ' × ' + x.type, '분야×유형', x); }
  });
  const nowMs = Date.now();
  const table = Object.keys(groups).map(k => {
    const g = groups[k], avg = Math.round(g.합 / g.횟수 * 10) / 10;
    let v = '보통';
    // 분야·결과유형 단독은 '주의'까지만(분야는 선생님이 정한 범주라 통째로 빼지 않음). '제외'는 분야×유형 조합에만.
    if (g.횟수 >= LEARN.minN && avg < LEARN.exclude) v = g.구분 === '분야×유형' ? '제외' : '주의';
    else if (avg < LEARN.caution) v = '주의';
    else if (g.횟수 >= LEARN.minN && avg >= LEARN.good) v = '권장';
    if (v === '제외') { const t = Date.parse(String(g.마지막).replace(' ', 'T') + ':00+09:00'); if (!isNaN(t) && nowMs - t > LEARN.retestDays * 864e5) v = '재시험'; }
    return { 구분: g.구분, 항목: g.항목, 횟수: g.횟수, 평균: avg, 사용함: g.사용함, 폐기: g.폐기, 판정: v, 마지막: g.마지막 };
  }).sort((a, b) => a.평균 - b.평균);
  const tagCount = {};
  used.forEach(x => x.tags.split(/[;；,]/).map(t => t.trim()).filter(Boolean).forEach(t => tagCount[t] = (tagCount[t] || 0) + 1));
  const tags = Object.keys(tagCount).map(t => ({ 감점: t, 횟수: tagCount[t] })).sort((a, b) => b.횟수 - a.횟수);
  const byTime = used.slice().sort((a, b) => (b.judged || b.time) < (a.judged || a.time) ? -1 : 1);
  const lessons = byTime.filter(x => x.lesson && eff(x) < LEARN.good).map(x => `[${x.field}/${x.type || '-'} ${eff(x)}점] ${x.lesson}`);
  const goods = byTime.filter(x => x.lesson && eff(x) >= LEARN.good).map(x => `[${x.field}/${x.type || '-'} ${eff(x)}점] ${x.title}: ${x.lesson}`);
  const live = rows.filter(x => x.state !== '폐기');
  return { table, tags, lessons, goods,
    unjudged: live.filter(x => x.era && x.score === null).length,
    reviseCount: live.filter(x => (x.era && x.score !== null && x.score < LEARN.reviseBelow && x.rev < LEARN.maxRevise) || (!x.era && x.rev === 0)).length,
    judgedN: used.length, avg: used.length ? Math.round(used.reduce((s, x) => s + eff(x), 0) / used.length * 10) / 10 : null };
}

/* 개정된 예전 행(v3 이전 ID)도 새 데이터 색(금빛 2톤)으로 칠하는 조건부 서식을 한 번 추가 */
function learnColor_(p, C) {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('LEARN_COLOR') === '1') return;
  const col = p.getRange(1, C['개정차수']).getA1Notation().replace(/\d+/g, '');
  const rng = [p.getRange('A2:' + col + '1000')];
  const f = (even) => `=AND($A2<"${LEARN.since}",$${col}2<>"",${even ? 'ISEVEN' : 'ISODD'}(ROW()))`;
  const rules = [
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(f(true)).setBackground('#EDE3CC').setRanges(rng).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(f(false)).setBackground('#F5EEDD').setFontColor('#000000').setRanges(rng).build()
  ].concat(p.getConditionalFormatRules());
  p.setConditionalFormatRules(rules);
  props.setProperty('LEARN_COLOR', '1');
}

/* 「학습노트」 탭을 통째로 다시 쓴다 (사람이 보는 용도, 에이전트는 op learn 으로 읽음) */
function learnRebuild_(ss) {
  try { const p = mustSheet_(ss, TAB.pkg); learnColor_(p, learnCols_(p)); } catch (e) { Logger.log('색 규칙: ' + e); }
  const L = learnCompute_(ss);
  let sh = ss.getSheetByName(LEARN.tab);
  if (!sh) sh = ss.insertSheet(LEARN.tab);
  sh.clear();
  const out = [];
  out.push(['학습노트 (자동 집계)', '갱신: ' + fmt_(new Date()), '심사된 패키지 ' + L.judgedN + '개 · 평균 ' + (L.avg === null ? '-' : L.avg) + '점', '심사대기 ' + L.unjudged, '개정후보 ' + L.reviseCount, '', '', '']);
  out.push(['', '', '', '', '', '', '', '']);
  out.push(['구분', '항목', '횟수', '평균 심사점수', '사용함', '폐기', '판정', '마지막']);
  L.table.forEach(x => out.push([x.구분, x.항목, x.횟수, x.평균, x.사용함, x.폐기, x.판정, x.마지막]));
  out.push(['', '', '', '', '', '', '', '']);
  out.push(['자주 나온 감점', '횟수', '', '', '', '', '', '']);
  L.tags.slice(0, 15).forEach(t => out.push([t.감점, t.횟수, '', '', '', '', '', '']));
  out.push(['', '', '', '', '', '', '', '']);
  out.push(['교훈 (점수 낮은 패키지에서)', '', '', '', '', '', '', '']);
  L.lessons.slice(0, 20).forEach(t => out.push([t, '', '', '', '', '', '', '']));
  out.push(['', '', '', '', '', '', '', '']);
  out.push(['잘된 점 (8점 이상)', '', '', '', '', '', '', '']);
  L.goods.slice(0, 10).forEach(t => out.push([t, '', '', '', '', '', '', '']));
  const rg = sh.getRange(1, 1, out.length, 8);
  rg.setNumberFormat('@'); rg.setValues(out.map(r => r.map(String)));
  sh.getRange(1, 1, 1, 8).setFontWeight('bold');
  sh.getRange(3, 1, 1, 8).setFontWeight('bold').setBackground('#1D1D1F').setFontColor('#FFFFFF');
  sh.setColumnWidth(1, 360); sh.setColumnWidth(2, 220);
  const vr = sh.getRange(4, 7, Math.max(1, L.table.length), 1);
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('제외').setBackground('#F8D7DA').setRanges([vr]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('주의').setBackground('#FFF3CD').setRanges([vr]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('권장').setBackground('#D4EDDA').setRanges([vr]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('재시험').setBackground('#DDE7F5').setRanges([vr]).build()
  ]);
  return { rows: out.length, 심사수: L.judgedN, 평균: L.avg };
}

function learnHist_(ss) {
  let h = ss.getSheetByName(LEARN.hist);
  if (!h) {
    h = ss.insertSheet(LEARN.hist);
    h.getRange(1, 1, 1, 6).setValues([['ID', '백업일시', '개정차수(이전)', '이전 심사점수', '이전 감점사유', '이전 판 전체(JSON)']]).setFontWeight('bold');
    h.setFrozenRows(1);
  }
  return h;
}

/** 편집기에서 한 번 실행: 칸·탭 만들기와 첫 집계 */
function setupLearning() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  learnCols_(mustSheet_(ss, TAB.pkg));
  learnHist_(ss);
  Logger.log(JSON.stringify(learnRebuild_(ss)));
}
