/**
 * PROMPT//MACHINE 「한눈에」 탭 (v2.5)
 * - 시트 맨 앞에 요약 숫자 · 분야별 현황 · 패키지 목록(짧게)을 한 화면에 보여 준다.
 * - 패키지 저장·개정·심사·상태 변경 때 자동으로 다시 그린다. 손으로 고칠 필요 없음.
 * - 처음 한 번 또는 표가 꼬였을 때: refreshOverview 실행.
 */

const OV = { tab: '한눈에', pick: 8, maxRows: 400 };

function refreshOverview() { refreshOverview_(SpreadsheetApp.getActiveSpreadsheet()); }

function refreshOverview_(ss) {
  const p = ss.getSheetByName(TAB.pkg);
  if (!p) return;
  let o = ss.getSheetByName(OV.tab);
  if (!o) { o = ss.insertSheet(OV.tab, 0); }
  const w = p.getLastColumn(), n = Math.max(0, p.getLastRow() - 1);
  const head = p.getRange(1, 1, 1, w).getValues()[0].map(String);
  const rows = n ? p.getRange(2, 1, n, w).getValues() : [];
  const k = h => head.indexOf(h);
  const K = { id: 0, time: 1, field: 2, topic: 3, title: 4, sum: 5, conn: k('커넥터도구'), state: k('상태'), judge: k('심사점수'),
    tags: k('감점사유'), rev: k('개정차수'), prev: k('미리보기'), out: k('결과물'), tri: k('정리') };
  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const num = v => { const x = parseFloat(v); return isNaN(x) ? null : x; };
  const live = rows.filter(r => String(r[0]) && String(r[K.state]) !== '폐기');
  const judged = live.filter(r => K.judge >= 0 && num(r[K.judge]) !== null);
  const avg = a => a.length ? Math.round(a.reduce((s, r) => s + num(r[K.judge]), 0) / a.length * 10) / 10 : '-';
  const isPick = r => String(r[K.state]) === '사용함' || (K.tri >= 0 && String(r[K.tri]) === '추천') || (K.judge >= 0 && num(r[K.judge]) >= OV.pick);
  const rulesSh = ss.getSheetByName('금지규칙');
  const activeRules = rulesSh && rulesSh.getLastRow() > 1 ? rulesSh.getRange(2, 9, rulesSh.getLastRow() - 1, 1).getValues().filter(x => String(x[0]) === '활성').length : 0;

  const out = [];
  out.push(['PROMPT//MACHINE 한눈에', '', '', '', '', '', '', '', '']);
  out.push([`마지막 갱신 ${fmt_(new Date())} · 패키지가 저장·심사·개정될 때 자동으로 다시 그려져요. 내용 전체는 「패키지」 탭이나 대시보드에서 보세요.`, '', '', '', '', '', '', '', '']);
  out.push(['', '', '', '', '', '', '', '', '']);
  out.push(['전체 패키지', '오늘 만든 것', '심사 끝난 것', '평균 심사점수', '★ 추천', '사용함', '폐기', '적용 중 금지규칙', '정리 제안(강력/고려/유지)']);
  out.push([live.length, rows.filter(r => fmt_(r[K.time]).slice(0, 10) === today).length, judged.length, avg(judged),
    live.filter(isPick).length, live.filter(r => String(r[K.state]) === '사용함').length, rows.length - live.length, activeRules,
    K.tri >= 0 ? ['강력 삭제 권유', '삭제 고려', '유지'].map(t => live.filter(r => String(r[K.tri]) === t).length).join(' / ') : '-']);
  out.push(['', '', '', '', '', '', '', '', '']);
  out.push(['분야별 현황', '', '', '', '', '', '', '', '']);
  out.push(['분야', '패키지 수', '평균 심사점수', '★ 추천', '자주 나온 감점', '', '', '', '']);
  const fields = {};
  live.forEach(r => { const f = String(r[K.field]) || '(없음)'; (fields[f] = fields[f] || []).push(r); });
  const fieldNames = Object.keys(fields).sort((a, b) => fields[b].length - fields[a].length);
  fieldNames.forEach(f => {
    const a = fields[f], j = a.filter(r => K.judge >= 0 && num(r[K.judge]) !== null);
    const tc = {};
    a.forEach(r => String(K.tags >= 0 ? r[K.tags] : '').split(/[;,]/).map(t => t.trim()).filter(Boolean).forEach(t => tc[t] = (tc[t] || 0) + 1));
    const top = Object.keys(tc).sort((x, y) => tc[y] - tc[x]).slice(0, 3).map(t => `${t} ${tc[t]}`).join(', ');
    out.push([f, a.length, avg(j), a.filter(isPick).length, top || '-', '', '', '', '']);
  });
  out.push(['', '', '', '', '', '', '', '', '']);
  const listTop = out.length + 1;
  out.push(['패키지 목록 (최신순)', '', '', '', '', '', '', '', '']);
  out.push(['', '제목', '결과물', '분야', '한 줄 요약', '심사', '상태', '정리 제안', 'ID · 만든 날']);
  const firstSentence = t => { const s = String(t || '').replace(/\s+/g, ' ').trim(); const m = s.match(/^.{8,}?[.다요]\s/); return (m ? m[0] : s).slice(0, 90); };
  rows.slice().reverse().filter(r => String(r[0])).slice(0, OV.maxRows).forEach(r => {
    const st = String(r[K.state]), js = K.judge >= 0 ? num(r[K.judge]) : null;
    out.push([isPick(r) && st !== '폐기' ? '★' : '', String(r[K.title]), K.out >= 0 ? String(r[K.out] || '') : '', String(r[K.field]), firstSentence(r[K.sum]),
      js === null ? '심사 전' : js, st, K.tri >= 0 ? String(r[K.tri] || '') : '', `${r[K.id]} · ${fmt_(r[K.time]).slice(5, 10)}`]);
  });

  o.clear(); o.clearConditionalFormatRules && o.clearConditionalFormatRules();
  o.getRange(1, 1, out.length, 9).setValues(out);
  // 모양
  o.setHiddenGridlines && o.setHiddenGridlines(true);
  o.getRange(1, 1).setFontSize(16).setFontWeight('bold');
  o.getRange(2, 1).setFontColor('#777777').setFontSize(9);
  o.getRange(4, 1, 1, 9).setFontColor('#666666').setFontSize(9).setHorizontalAlignment('center');
  o.getRange(5, 1, 1, 9).setFontSize(18).setFontWeight('bold').setHorizontalAlignment('center').setBackground('#F3F6FB');
  o.getRange(7, 1).setFontWeight('bold').setFontSize(12);
  o.getRange(8, 1, 1, 5).setFontWeight('bold').setBackground('#1D1D1F').setFontColor('#FFFFFF');
  if (fieldNames.length) o.getRange(9, 1, fieldNames.length, 5).setBackground('#FAFAFA');
  o.getRange(listTop, 1).setFontWeight('bold').setFontSize(12);
  o.getRange(listTop + 1, 1, 1, 9).setFontWeight('bold').setBackground('#1D1D1F').setFontColor('#FFFFFF');
  const body = out.length - listTop - 1;
  if (body > 0) {
    const r0 = listTop + 2;
    o.getRange(r0, 1, body, 9).setVerticalAlignment('top').setFontSize(10);
    o.getRange(r0, 5, body, 1).setWrap(true);
    o.getRange(r0, 1, body, 1).setFontColor('#C99700').setHorizontalAlignment('center');
    o.getRange(r0, 6, body, 1).setHorizontalAlignment('center');
    const sc = o.getRange(r0, 6, body, 1), stt = o.getRange(r0, 7, body, 1);
    o.setConditionalFormatRules([
      SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThanOrEqualTo(8).setBackground('#D9F2E3').setRanges([sc]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(6).setBackground('#FBE3E3').setRanges([sc]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('강력 삭제 권유').setFontColor('#C0392B').setBold(true).setRanges([o.getRange(r0, 8, body, 1)]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('삭제 고려').setFontColor('#B9770E').setRanges([o.getRange(r0, 8, body, 1)]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('유지').setFontColor('#1A7F37').setRanges([o.getRange(r0, 8, body, 1)]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('사용함').setFontColor('#1A7F37').setRanges([stt]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('폐기').setFontColor('#B0B0B0').setRanges([o.getRange(r0, 1, body, 9)]).build()
    ]);
  }
  [30, 280, 140, 120, 400, 60, 70, 100, 150].forEach((wd, i) => o.setColumnWidth(i + 1, wd));
  o.setFrozenRows(0);
}

/* 저장·심사·개정·상태 변경 뒤에 부른다. 실패해도 본 작업에는 영향 없음 */
function overviewSafe_(ss) { try { refreshOverview_(ss); } catch (e) { Logger.log('한눈에 갱신 실패: ' + e); } }
