/**
 * PROMPT//MACHINE 현장 적합성 가드 (v2.4)
 * - 「금지규칙」 탭: 학교 현장에 안 맞는 것을 규칙으로 쌓는다. 선생님 지적이 AI 판단보다 우선.
 * - 「커넥터」 탭: Claude에서 실제로 쓸 수 있는 커넥터와 학교 업무 장면. 패키지의 커넥터도구 칸이 Drive만 반복하지 않게 한다.
 * - Learn.gs 의 learnAgent_ 에서 모르는 op는 guardAgent_ 로 넘어온다.
 * - 대시보드 「현장 부적합」 버튼은 doPost action 'fieldUnfit' → guardAddRule_ 로 들어온다.
 */

const GUARD = {
  rules: '금지규칙', conn: '커넥터',
  ruleHead: ['규칙ID', '금지 내용', '왜 현장에 안 맞는지', '근거 패키지', '출처', '심각도', '추가일', '위반 횟수', '상태'],
  connHead: ['커넥터', '학교 업무 장면', '학교 계정 현실', '안전 범위', '연결 방법', '확인일'],
  teacher: '선생님 지적'
};

function guardSheet_(ss, name, head) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#1D1D1F').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
    sh.getRange('A2:' + String.fromCharCode(64 + head.length) + '1000').setNumberFormat('@');
  }
  return sh;
}

function guardRules_(ss) {
  const sh = guardSheet_(ss, GUARD.rules, GUARD.ruleHead);
  return rows_(sh, GUARD.ruleHead.length).map((r, k) => ({
    row: k + 2, 규칙ID: String(r[0]), 금지: String(r[1]), 이유: String(r[2]), 근거: String(r[3]), 출처: String(r[4]),
    심각도: String(r[5] || '보통'), 추가일: fmt_(r[6]), 위반: parseInt(r[7], 10) || 0, 상태: String(r[8] || '활성')
  })).filter(x => x.규칙ID);
}

/* 활성 규칙: 높음 먼저, 그다음 선생님 지적, 위반 많은 순 */
function guardActive_(ss, limit) {
  const pri = x => (x.심각도 === '높음' ? 0 : 2) + (x.출처 === GUARD.teacher ? 0 : 1);
  return guardRules_(ss).filter(x => x.상태 === '활성')
    .sort((a, b) => pri(a) - pri(b) || b.위반 - a.위반)
    .slice(0, limit || 50)
    .map(x => ({ 규칙ID: x.규칙ID, 심각도: x.심각도, 금지: x.금지, 이유: x.이유 }));
}

function guardAddRule_(ss, r, now) {
  const sh = guardSheet_(ss, GUARD.rules, GUARD.ruleHead);
  const text = String(r.금지 || r.금지내용 || '').trim();
  if (!text) throw new Error('금지 내용을 한 문장으로 적어 주세요');
  const norm = s => s.replace(/\s+/g, '').toLowerCase();
  const all = guardRules_(ss);
  const dup = all.find(x => norm(x.금지) === norm(text));
  const src = String(r.출처 || '심사관 발견');
  const sev = r.심각도 === '높음' || src === GUARD.teacher && r.심각도 !== '보통' ? '높음' : '보통';
  if (dup) {
    // 같은 규칙이 이미 있으면 근거만 덧붙이고, 선생님 지적이면 활성·높음으로 올린다
    const base = String(dup.근거 || '');
    const add = String(r.근거 || '');
    if (add && base.indexOf(add) < 0) sh.getRange(dup.row, 4).setValue(base ? base + ' / ' + add : add);
    if (src === GUARD.teacher) sh.getRange(dup.row, 5, 1, 1).setValue(GUARD.teacher), sh.getRange(dup.row, 6).setValue(sev), sh.getRange(dup.row, 9).setValue('활성');
    return { 완료: true, 규칙ID: dup.규칙ID, 중복: true };
  }
  const max = all.reduce((m, x) => Math.max(m, parseInt(x.규칙ID.replace(/\D/g, ''), 10) || 0), 0);
  const id = 'R-' + String(max + 1).padStart(3, '0');
  // 선생님 지적과 보통 규칙은 바로 활성, 심사관이 제안한 높음 규칙은 선생님 확인 전까지 보류
  const state = ['활성', '보류'].indexOf(r.상태) >= 0 ? r.상태 : (src === GUARD.teacher || sev === '보통' ? '활성' : '보류');
  const row = [id, text, String(r.이유 || ''), String(r.근거 || ''), src, sev, now, '0', state];
  sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setNumberFormat('@').setValues([row]);
  return { 완료: true, 규칙ID: id, 상태: state, 심각도: sev };
}

function guardAgent_(ss, r, now, nv) {
  switch (r.op) {
    case 'rules':
      return r.전체 ? { 규칙: guardRules_(ss).map(x => { delete x.row; return x; }) } : { 활성규칙: guardActive_(ss, r.개수 || 50) };

    case 'addRule':
      return guardAddRule_(ss, r, now);

    case 'ruleHit': {
      const sh = guardSheet_(ss, GUARD.rules, GUARD.ruleHead);
      const ids = String(r.규칙ID || '').split(/[;,\s/]+/).filter(Boolean);
      const all = guardRules_(ss);
      const hit = [];
      ids.forEach(id => { const x = all.find(y => y.규칙ID === id); if (x) { sh.getRange(x.row, 8).setValue(String(x.위반 + 1)); hit.push(id); } });
      return { 완료: true, 기록: hit };
    }

    case 'setRule': {
      const sh = guardSheet_(ss, GUARD.rules, GUARD.ruleHead);
      const x = guardRules_(ss).find(y => y.규칙ID === String(r.규칙ID));
      if (!x) throw new Error('규칙ID를 찾을 수 없어요: ' + r.규칙ID);
      if (r.상태) { if (['활성', '보류'].indexOf(r.상태) < 0) throw new Error('상태는 활성 또는 보류'); sh.getRange(x.row, 9).setValue(r.상태); }
      if (r.심각도) { if (['높음', '보통'].indexOf(r.심각도) < 0) throw new Error('심각도는 높음 또는 보통'); sh.getRange(x.row, 6).setValue(r.심각도); }
      return { 완료: true, 규칙ID: x.규칙ID };
    }

    case 'connectors': {
      const sh = guardSheet_(ss, GUARD.conn, GUARD.connHead);
      return { 커넥터: rows_(sh, GUARD.connHead.length).filter(x => String(x[0])).map(x => ({
        커넥터: String(x[0]), 장면: String(x[1]), 계정: String(x[2]), 안전: String(x[3]), 연결: String(x[4]) })) };
    }

    case 'guardSeed':
      return guardSeed_(ss, now);

    default:
      throw new Error('알 수 없는 op: ' + r.op);
  }
}

/* learn 결과에 붙일 요약: 활성 규칙 15개 + 커넥터 이름·장면 */
function guardForLearn_(ss) {
  let rules = [], conns = [];
  try { rules = guardActive_(ss, 15).filter(x => x.심각도 === '높음'); } catch (e) {}   // v4: 높음만
  try {
    const sh = ss.getSheetByName(GUARD.conn);
    if (sh) conns = rows_(sh, 4).filter(x => String(x[0])).map(x => String(x[0]) + ': ' + String(x[1]) + (x[3] ? ' (주의: ' + String(x[3]) + ')' : ''));
  } catch (e) {}
  return { 금지규칙: rules, 커넥터목록: conns };
}

/* 처음 한 번: 탭을 만들고 비어 있으면 첫 규칙과 커넥터를 넣는다 (다시 불러도 중복으로 넣지 않음) */
function guardSeed_(ss, now) {
  const rs = guardSheet_(ss, GUARD.rules, GUARD.ruleHead);
  const cs = guardSheet_(ss, GUARD.conn, GUARD.connHead);
  const out = { 규칙추가: 0, 커넥터추가: 0 };
  if (rs.getLastRow() < 2) {
    const T = GUARD.teacher;
    [
      ['"○분을 쓴다·○분 걸린다" 같은 작업 시간 문장과, 지어낸 장면·특정 교사의 하루를 서술하는 문장을 쓰지 않는다', '교사는 업무 설명이 필요하지 소설 같은 장면 묘사가 필요하지 않고, 시간 수치는 근거 없이 지어낸 것이라 신뢰를 떨어뜨린다', T, '높음'],
      ['빈 양식·빈 대조표·빈 채점지만 주거나, 수식 한 줄, 5분짜리 종이 퀴즈·짝짓기 카드로 끝나는 결과물을 만들지 않는다', '교사가 직접 채워야 할 빈 틀만 주면 Claude를 쓸 이유가 없고, 너무 작은 결과물은 패키지로 정리할 가치가 없다', T, '높음'],
      ['학교에서 쓰지 않는 개발·회계식 용어(재생, 개체코드, 원행, 사건번호 등)를 쓰지 않는다', '교사·학생·학부모가 읽는 글이라 학교에서 실제로 쓰는 말이어야 바로 이해된다', T, '높음'],
      ['모든 패키지가 ①~⑤ 단계, 지식 파일 3개, 같은 설명서 골격을 복제하지 않는다. 업무에 맞는 구성으로 만든다', '같은 틀이 반복되면 업무별 차이가 사라지고 읽는 사람이 지친다', T, '높음'],
      ['"확인 필요·단정하지 않는다·교사가 승인한다" 같은 안전 문구를 단계마다 반복하지 않는다. 꼭 필요한 곳에 한 번만 쓴다', '같은 경고가 반복되면 정작 중요한 주의사항이 묻힌다', '인계서(12/6)', '보통'],
      ['학생·학부모에게 나가는 글을 길고 딱딱하게 쓰지 않는다. 짧고 쉬운 말로, 받는 사람이 할 일이 먼저 보이게 쓴다', '가정통신문·학생 안내는 한 번 훑어보고 끝나는 글이라 길고 딱딱하면 읽히지 않는다', '인계서(12/6)', '보통'],
      ['커넥터도구 칸에 업무와 상관없이 Google Drive만 쓰지 않는다. 「커넥터」 탭에서 업무에 가장 맞는 것을 고른다', '디자인은 Canva, 기록은 Notion, 일정은 Calendar처럼 업무에 맞는 도구가 있는데 Drive만 반복하면 활용 범위가 좁아진다', '인계서(12/6)', '보통'],
      ['학생 실명·학번·연락처를 기호(A, B 또는 1번, 2번)로 바꾸지 않은 채 Claude나 외부 커넥터에 넣는 흐름을 만들지 않는다. 기호로 바꿔 넣는 방법을 안내하고 그 상태로 자료를 활용한다', '학생 개인정보는 기호로 바꾸면 안전하게 활용할 수 있지만, 실명 그대로 외부 서비스에 넣으면 개인정보 보호 지침에 어긋난다', '기본 원칙', '높음']
    ].forEach(x => { guardAddRule_(ss, { 금지: x[0], 이유: x[1], 출처: x[2], 심각도: x[3], 상태: '활성' }, now); out.규칙추가++; });
  }
  if (cs.getLastRow() < 2) {
    const d = now.slice(0, 10);
    const rows = [
      ['Claude 기본 기능(문서·슬라이드·시트·디자인 아티팩트, 웹 검색, 파일 생성)', '안내문·보고서 초안, 수업 슬라이드, 명단 없는 집계표, 수업 자료 디자인, 최신 지침 검색', '모든 유료 Claude 계정', '학생 이름은 기호로 바꿔 넣기', '별도 연결 없음'],
      ['Google Drive', '학교 공유 드라이브의 공문·계획서·작년 자료 찾아 읽기, 결과물 올리기', '구글 워크스페이스 학교 계정이면 바로, M365 학교는 해당 없음', '학생 명단·성적 파일은 읽히지 않게 폴더 구분', '커넥터 디렉터리'],
      ['Gmail', '학부모·업체 회신 메일 초안, 받은 메일 요약', '학교 구글 계정 또는 개인 계정', '보내기 전 사람이 확인, 학생 정보 담긴 메일 제외', '커넥터 디렉터리'],
      ['Google Calendar', '학사일정·행사·상담 일정 정리와 등록', '학교 구글 계정', '학생 개인 상담 일정은 이름 없이', '커넥터 디렉터리'],
      ['Microsoft 365 (Outlook·OneDrive·SharePoint·Teams)', '교육청·학교 M365 계정의 메일, 공유 문서, 팀즈 공지', '교육청 M365 계정을 쓰는 학교', '조직 관리자 허용이 필요할 수 있음', '커넥터 디렉터리'],
      ['Notion', '학급·부서 위키, 회의록, 업무 인수인계 문서 정리', '개인·팀 계정(무료 가능)', '학생 실명 대신 기호로 기록', '커넥터 디렉터리'],
      ['Canva', '가정통신문·포스터·카드뉴스·수업 PPT 디자인, 템플릿 자동 채우기', '교사용 Canva 교육 계정(무료)', '학생 실명·사진 넣지 않기', '커넥터 디렉터리'],
      ['Adobe (Express·Photoshop 등)', '행사 포스터, 홍보 이미지, 영상 크기 바꾸기', 'Adobe Express 교육용 계정', '저작권 있는 이미지 주의', '커넥터 디렉터리'],
      ['Gamma', '수업·연수 발표자료 초안, PDF·PPTX 내보내기', '개인 계정', '학생 정보 없이', '커넥터 디렉터리'],
      ['Miro', '모둠 브레인스토밍 보드, 수업 흐름도, 마인드맵', '개인·교육용 계정', '학생 이름 대신 모둠 번호', '커넥터 디렉터리'],
      ['Padlet', '학급 게시판, 모둠 결과 모으기, 수업 질문판', '학교·개인 계정', '학생 게시물 공개 범위 확인', '커넥터 디렉터리'],
      ['Kahoot! · Mentimeter · Quizlet', '단원 복습 퀴즈, 실시간 투표, 낱말 카드 만들기', '교사 계정, 학생 기기 필요', '학생 실명 대신 별칭', '커넥터 디렉터리'],
      ['Jotform', '행사 신청서, 수요조사, 만족도 설문 만들기와 결과 분석', '개인 계정', '수집 항목 최소화, 개인정보 수집 동의 필요', '커넥터 디렉터리'],
      ['Whimsical · Mermaid Chart', '업무 절차 흐름도, 조직도, 마인드맵 그리기', '개인 계정', '-', '커넥터 디렉터리'],
      ['Unsplash', '수업 자료·안내문에 쓸 무료 사진 찾기', '계정 불필요', '출처 표기', '커넥터 디렉터리'],
      ['Descript', '수업 영상·안내 영상 자막·편집', '개인 계정(유료 기능 있음)', '학생 얼굴 나오는 영상 제외', '커넥터 디렉터리'],
      ['Higgsfield', '행사 홍보용 짧은 영상, 수업 도입 이미지 생성', '개인 계정, 유료 크레딧', '실존 인물·학생 사진 쓰지 않기', '사용자 지정 커넥터(URL: mcp.higgsfield.ai/mcp)']
    ].map(x => x.concat([d]));
    cs.getRange(2, 1, rows.length, GUARD.connHead.length).setNumberFormat('@').setValues(rows);
    cs.setColumnWidth(1, 260); cs.setColumnWidth(2, 360);
    out.커넥터추가 = rows.length;
  }
  return out;
}

/** 편집기에서 한 번 실행해도 됨 (웹 앱 op guardSeed 와 같음) */
function setupGuard() {
  Logger.log(JSON.stringify(guardSeed_(SpreadsheetApp.getActiveSpreadsheet(), fmt_(new Date()))));
}
