// 실행: node Flow/tests/run.test.js
// PASS  : 지금 코드가 기대대로 동작
// FAIL  : 회귀 — 고쳐야 함 (종료 코드 1)
// TODO  : 다음 단계에서 고칠 문제가 지금 재현됨 (예상된 실패)
// FIXED : TODO 였는데 통과함 → todo 표시를 지우세요
const assert = require('assert');
const { FakeSheet, fakeThread, loadFlow, lastLlmBody } = require('./harness');
const F = require('./fixtures');

const tests = [];
const test = (name, fn) => tests.push({ name, fn });
const todo = (stage, name, fn) => tests.push({ name, fn, todo: stage });

// 진행 메일용 기본 LLM 응답
const llm = (over) => Object.assign({
  시험번호: 'TTA-26-00001', 메일유형: '기타', 요약: '패치 일정 안내', 열갱신: [], 상태변경: null,
  할일: [], 확신도: '높음', 불확실한이유: null,
}, over || {});

// 3행 = TTA-26-00001 (진행 중)
const progressRow = (over) => Object.assign({ 시험번호: 'TTA-26-00001', 상태: '진행' }, over || {});

function setup({ dry, live, master, initThreads, gsThreads, llmResponse, props }) {
  const ss = F.makeSpreadsheet(live ? F.LIVE_ID : F.COPY_ID, master);
  const p = Object.assign({ GEMINI_API_KEY: 'test-key' }, props || {});
  if (!live) p.SPREADSHEET_ID = F.COPY_ID;
  if (dry) p.DRY_RUN = 'true';
  const flow = loadFlow({ props: p, spreadsheets: { [F.LIVE_ID]: ss, [F.COPY_ID]: ss }, initThreads, gsThreads, llmResponse });
  return { flow, ss, master: ss.getSheetByName('마스터'), log: ss.getSheetByName('처리로그'), queue: ss.getSheetByName('확인 큐') };
}
const simRows = ss => (ss.getSheetByName('시뮬레이션') ? ss.getSheetByName('시뮬레이션').data.slice(1) : []);
// 시뮬레이션 행 → 객체
const simObjs = ss => simRows(ss).map(r => ({ 메시지ID: r[1], 시험번호: r[2], 탭: r[3], 행: r[4], 열: r[5], 기존값: r[6], 새값: r[7], 사유: r[8] }));

// =========================================================================
// 0단계: 순수 함수 (지금 동작 고정)
// =========================================================================
test('parseInitiationEmail: 착수 메일에서 상담자·날짜·WD·시험원 추출', () => {
  const flow = loadFlow();
  const m = F.MAIL.init1;
  const r = flow.parseInitiationEmail(m.from, m.body, new Date(m.date));
  assert.deepStrictEqual({ ...r }, {
    상담자: '김상담', 시험시작일: '2026-11-10', WD: '20', 시험원: '이시험\n박시험', 상태: '접수',
  });
});

test('parseBasicInfo: 제목에서 기업명, 발신자·서명에서 담당자 3줄 (이름 직급 / 메일 / 전화 가림)', () => {
  const flow = loadFlow();
  const m = F.MAIL.progress1;
  const r = flow.parseBasicInfo(m.subject, m.from, m.body);
  assert.strictEqual(r['기업명'], '가나다소프트');
  assert.strictEqual(r['담당자'], '홍길동 선임연구원\nhong@ganada.example\n***-****-****');
});

test('maskSensitiveData: 하이픈 휴대폰 번호와 IP 를 가림', () => {
  const flow = loadFlow();
  assert.strictEqual(flow.maskSensitiveData('전화 010-1234-5678, 서버 10.0.12.34'), '전화 ***-****-****, 서버 ***.***.***.***');
});

test('normalizeHeader / getColumnMap: 괄호 앞부분만 키로 사용', () => {
  const flow = loadFlow();
  assert.strictEqual(flow.normalizeHeader('담당자 (고객사 연락처/직함)'), '담당자');
  assert.strictEqual(flow.normalizeHeader('  시험번호 '), '시험번호');
  const map = flow.getColumnMap(F.makeMaster(), 1);
  assert.strictEqual(map['담당자'], F.col('담당자'));
  assert.strictEqual(map['담당자 (고객사 연락처/직함)'], undefined);
});

// =========================================================================
// 0단계: SPREADSHEET_ID · DRY_RUN
// =========================================================================
test('SPREADSHEET_ID 속성이 있으면 그 시트를 엽니다', () => {
  const live = F.makeSpreadsheet(F.LIVE_ID);
  const copy = F.makeSpreadsheet(F.COPY_ID);
  const flow = loadFlow({ props: { SPREADSHEET_ID: F.COPY_ID }, spreadsheets: { [F.LIVE_ID]: live, [F.COPY_ID]: copy },
                          initThreads: [fakeThread('t1', [F.MAIL.init1])] });
  const liveBefore = live.getSheetByName('마스터').snapshot();
  flow.runInitiationCheck();
  assert.strictEqual(live.getSheetByName('마스터').snapshot(), liveBefore, '실제 시트가 바뀌면 안 됨');
  assert.notStrictEqual(copy.getSheetByName('마스터').getLastRow(), 2, '사본에 새 행이 생겨야 함');
});

test('속성이 없으면 Config 의 시트 ID 를 씁니다', () => {
  const flow = loadFlow();
  assert.strictEqual(flow.getSpreadsheetId(), F.LIVE_ID);
  assert.strictEqual(flow.isDryRun(), false);
});

test('INIT_SEARCH_QUERY 속성으로 착수 메일 검색어를 바꿀 수 있습니다 (지난 메일 재처리용)', () => {
  const q = 'subject:"GS 시험 인증 시작 안내" newer_than:60d';
  const { flow } = setup({ dry: true, props: { INIT_SEARCH_QUERY: q } });
  flow.runInitiationCheck();
  assert.deepStrictEqual(flow.searches, [q]);
});

test('DRY_RUN 착수: 마스터·처리로그는 그대로, 시뮬레이션 탭을 만들고 쓰려던 칸을 기록', () => {
  const { flow, ss, master, log } = setup({ dry: true, initThreads: [fakeThread('t1', [F.MAIL.init1])] });
  const mBefore = master.snapshot(), lBefore = log.snapshot();
  flow.runInitiationCheck();
  assert.strictEqual(master.snapshot(), mBefore);
  assert.strictEqual(log.snapshot(), lBefore);
  assert.deepStrictEqual(ss.inserted, ['시뮬레이션']);
  assert.deepStrictEqual(ss.getSheetByName('시뮬레이션').data[0], [...flow.SIM_HEADERS]);
  const recs = simObjs(ss);
  const byCol = Object.fromEntries(recs.filter(r => r.탭 === '마스터').map(r => [r.열, r]));
  assert.strictEqual(byCol['상담자'].새값, '김상담');
  assert.strictEqual(byCol['시험시작일'].새값, '2026-11-10');
  assert.strictEqual(byCol['상태'].행, '3');
  assert.ok(recs.some(r => r.탭 === '처리로그' && r.사유.includes('기록하지 않음')));
});

test('DRY_RUN 인데 실제 시트이고 시뮬레이션 탭이 없으면 아무것도 하지 않음', () => {
  const { flow, ss, master } = setup({ dry: true, live: true, initThreads: [fakeThread('t1', [F.MAIL.init1])] });
  const before = master.snapshot();
  flow.runInitiationCheck();
  assert.strictEqual(master.snapshot(), before);
  assert.deepStrictEqual(ss.inserted, []);
  assert.ok(flow.logs.some(l => l.startsWith('오류: DRY_RUN')));
});

test('DRY_RUN 진행: 마스터·확인 큐·처리로그 그대로, GitHub 호출 없음, LLM 응답 기록', () => {
  const { flow, ss, master, log, queue } = setup({
    dry: true, props: { GITHUB_TOKEN: 'x' },
    master: F.makeMaster({ rows: [progressRow()] }),
    gsThreads: [fakeThread('th1', [F.MAIL.progress1])],
    llmResponse: llm({ 열갱신: [{ 열: '패치', 값: '2026-11-20' }] }),
  });
  const snap = [master.snapshot(), log.snapshot(), queue.snapshot()];
  flow.runProgressCheck();
  assert.deepStrictEqual([master.snapshot(), log.snapshot(), queue.snapshot()], snap);
  assert.ok(!flow.fetches.some(f => f.url.includes('api.github.com')), 'DRY_RUN 에서 GitHub 호출 금지');
  const recs = simObjs(ss);
  const patch = recs.find(r => r.열 === '패치');
  assert.ok(patch && patch.새값 === '2026-11-20' && patch.행 === '3' && patch.사유 === 'LLM: 열갱신');
  assert.ok(recs.some(r => r.열 === '진행상황' && r.새값 === '[11/06] 패치 일정 안내'));
  assert.ok(recs.some(r => r.열 === '기업명' && r.새값 === '가나다소프트' && r.사유 === 'STEP A: 빈칸 채움'));
  assert.ok(recs.some(r => r.탭 === 'LLM' && r.새값.includes('"열갱신"')));
});

test('DRY_RUN 진행: 시트에 행이 없는 시험번호는 확인 큐·처리로그(행없음)에 쓰려던 것을 기록하고 LLM 을 부르지 않음', () => {
  // 1단계(v1.8): 예전에는 메모만 남기고 조용히 건너뛰었음 → 이제 행없음으로 기록
  const { flow, ss } = setup({ dry: true, gsThreads: [fakeThread('th9', [F.MAIL.noRow])], llmResponse: llm() });
  flow.runProgressCheck();
  assert.strictEqual(flow.fetches.length, 0);
  assert.ok(simObjs(ss).some(r => r.탭 === '할 일' && r.새값.includes('마스터에 행 추가: TTA-26-09999')));
  assert.ok(!simObjs(ss).some(r => r.탭 === '확인 큐'), '확인 큐에는 쓰지 않음');
  assert.ok(simObjs(ss).some(r => r.탭 === '처리로그' && r.새값.startsWith('행없음')));
});

test('DRY_RUN 은 같은 실행 안에서 앞 메일이 "쓴 셈 친" 값을 다음 메일이 읽음 (실제 실행과 같은 판단)', () => {
  const run = dry => {
    const s = setup({
      dry, master: F.makeMaster({ rows: [progressRow()] }),
      gsThreads: [fakeThread('th1', [F.MAIL.progress1, F.MAIL.progress2])],
      llmResponse: p => (p.contents[0].parts[0].text.includes('패치는')
        ? llm({ 열갱신: [{ 열: '패치', 값: '2026-11-20' }] })
        : llm({ 요약: '일정 문의', 열갱신: [{ 열: '패치', 값: '2026-11-21' }] })),
    });
    s.flow.runProgressCheck();
    return s;
  };
  const real = run(false);
  assert.strictEqual(real.queue.getLastRow(), 2, '실제 실행: 둘째 메일은 패치 충돌로 확인 큐 (머리글 + 1행)');
  const dry = run(true);
  const recs = simObjs(dry.ss);
  assert.strictEqual(recs.filter(r => r.열 === '기업명').length, 1, 'STEP A 는 한 번만');
  assert.ok(recs.some(r => r.탭 === '확인 큐' && r.사유.includes('[패치] 덮어쓰기 충돌')), 'DRY 에서도 둘째 메일은 확인 큐');
});

test('실제 모드(DRY_RUN 끔)는 예전처럼 마스터·처리로그에 씀', () => {
  const { flow, ss, master, log } = setup({
    master: F.makeMaster({ rows: [progressRow()] }),
    gsThreads: [fakeThread('th1', [F.MAIL.progress1])],
    llmResponse: llm({ 열갱신: [{ 열: '패치', 값: '2026-11-20' }] }),
  });
  flow.runProgressCheck();
  assert.strictEqual(master.get(3, F.col('패치')), '2026-11-20');
  assert.strictEqual(master.get(3, F.col('진행상황')), '[11/06] 패치 일정 안내');
  assert.strictEqual(log.get(2, 3), 'LLM: 시트 반영 완료 — 일정 1개 반영 (TTA-26-00001)');
  assert.strictEqual(ss.getSheetByName('시뮬레이션'), null);
});

// =========================================================================
// 1단계 (C1~C4) — v1.3 에서 고침
// =========================================================================
test('[C1] 착수 메일 2건 → F열 수식이 978행까지 있어도 3행·4행에 들어감', () => {
  const { flow, master } = setup({
    master: F.makeMaster({ formulaTo: 978 }),
    initThreads: [fakeThread('t1', [F.MAIL.init1]), fakeThread('t2', [F.MAIL.init2])],
  });
  flow.runInitiationCheck();
  assert.strictEqual(master.get(3, F.col('상담자')), '김상담', `3행이 비어 있음 (실제로는 ${master.getLastRow() - 1}행 근처에 씀)`);
  assert.strictEqual(master.get(4, F.col('상담자')), '최상담');
});

test('[C1] 시험번호가 빈 착수 행(3행) 다음 착수 메일은 4행에 들어가고 3행을 덮지 않음', () => {
  const { flow, master } = setup({
    master: F.makeMaster({ formulaTo: 978, rows: [{ 상담자: '김상담', 시험안내일: '2026-11-04', 상태: '접수' }] }),
    initThreads: [fakeThread('t2', [F.MAIL.init2])],
  });
  flow.runInitiationCheck();
  assert.strictEqual(master.get(3, F.col('상담자')), '김상담');
  assert.strictEqual(master.get(4, F.col('상담자')), '최상담');
});

test('[C2] getRowDataAsObject 키도 normalizeHeader 를 거침 (LLM 프롬프트의 키 = colMap 키)', () => {
  const flow = loadFlow();
  const master = F.makeMaster({ rows: [progressRow({ 담당자: '홍길동' })] });
  const obj = flow.getRowDataAsObject(master, 3, master.data[0]);
  assert.strictEqual(obj['담당자'], '홍길동');
});

test('[C2·C3] 담당자가 채워진 행에 LLM 이 담당자를 제안해도 덮어쓰지 않음', () => {
  const { flow, master } = setup({
    master: F.makeMaster({ rows: [progressRow({ 담당자: '홍길동\nhong@ganada.example' })] }),
    gsThreads: [fakeThread('th1', [F.MAIL.progress1])],
    llmResponse: llm({ 열갱신: [{ 열: '담당자', 값: '***-****-****' }] }),
  });
  flow.runProgressCheck();
  assert.strictEqual(master.get(3, F.col('담당자')), '홍길동\nhong@ganada.example');
});

test('[C3] ALLOWED_COLUMNS 에 담당자·진행상황이 없음', () => {
  const flow = loadFlow();
  assert.ok(!flow.ALLOWED_COLUMNS.includes('담당자'));
  assert.ok(!flow.ALLOWED_COLUMNS.includes('진행상황'));
});

test('[C3] LLM 이 허용 목록 밖의 열(잔여일자 수식 열·진행상황)을 제안하면 쓰지 않음', () => {
  const { flow, master } = setup({
    master: F.makeMaster({ rows: [progressRow()] }),
    gsThreads: [fakeThread('th1', [F.MAIL.progress1])],
    llmResponse: llm({ 열갱신: [{ 열: '잔여일자', 값: '0' }, { 열: '진행상황', 값: '덮어쓰기' }] }),
  });
  flow.runProgressCheck();
  assert.strictEqual(master.get(3, F.col('잔여일자')), '');
  assert.strictEqual(master.get(3, F.col('진행상황')), '[11/06] 패치 일정 안내');
});

test('[C3] 허용값이 아닌 상태변경(예: "완료")은 쓰지 않음', () => {
  const { flow, master } = setup({
    master: F.makeMaster({ rows: [progressRow()] }),
    gsThreads: [fakeThread('th1', [F.MAIL.progress1])],
    llmResponse: llm({ 상태변경: '완료' }),
  });
  flow.runProgressCheck();
  assert.strictEqual(master.get(3, F.col('상태')), '진행');
});

F.QUOTE_CASES.forEach(c => {
  test(`[C4] cleanEmailBody: ${c.name}`, () => {
    const flow = loadFlow();
    assert.strictEqual(flow.cleanEmailBody(c.body), c.expected);
  });
});

test('[C4] LLM 에 보내는 본문에서 인용문이 잘려 있음', () => {
  const quoted = Object.assign({}, F.MAIL.progress1, {
    body: '패치 일정 공유드립니다.\n\n-----Original Message-----\nFrom: 시험원\n이전 메일 1차결함 2026-10-01\n',
  });
  const { flow } = setup({ master: F.makeMaster({ rows: [progressRow()] }), gsThreads: [fakeThread('th1', [quoted])], llmResponse: llm() });
  flow.runProgressCheck();
  assert.ok(!lastLlmBody(flow).includes('이전 메일'));
});

test('[C4] 자르고 나서 본문이 거의 비면 LLM 을 부르지 않고 사유를 남김', () => {
  const empty = Object.assign({}, F.MAIL.progress1, { body: '\n\n-----Original Message-----\nFrom: 시험원\n이전 메일\n' });
  const { flow, log } = setup({ master: F.makeMaster({ rows: [progressRow()] }), gsThreads: [fakeThread('th1', [empty])], llmResponse: llm() });
  flow.runProgressCheck();
  assert.strictEqual(flow.fetches.length, 0);
  assert.ok(String(log.get(2, 3)).includes('본문'));
});

// v1.1 에 적혀 있었지만 호출되지 않던 것 — v1.3 에서 연결
test('[마스킹] LLM 에 보내는 본문의 점으로 쓴 전화번호도 가림', () => {
  const { flow } = setup({ master: F.makeMaster({ rows: [progressRow()] }), gsThreads: [fakeThread('th1', [F.MAIL.progress1])], llmResponse: llm() });
  flow.runProgressCheck();
  assert.ok(!lastLlmBody(flow).includes('010.1234.5678'));
});

test('[날짜] getRowDataAsObject 가 Date 를 yyyy-MM-dd(Asia/Seoul) 로 바꿈', () => {
  const flow = loadFlow();
  const master = F.makeMaster({ rows: [progressRow({ 시험시작일: F.kstDate('2026-11-10') })] });
  const obj = flow.getRowDataAsObject(master, 3, master.data[0]);
  assert.strictEqual(obj['시험시작일'], '2026-11-10');
});

// =========================================================================
// 1단계에서 추가한 확인
// =========================================================================
test('[C1] F열 수식이 빈 행에도 값(숫자·오류)을 보여도 3행에 들어가고, F열 수식 칸은 건드리지 않음', () => {
  const master = F.makeMaster({ formulaTo: 978 });
  for (let r = 2; r <= 978; r++) master.set(r, F.col('잔여일자'), r === 3 ? 10 : '#VALUE!');
  const { flow } = setup({ master, initThreads: [fakeThread('t1', [F.MAIL.init1])] });
  flow.runInitiationCheck();
  assert.strictEqual(master.get(3, F.col('상담자')), '김상담');
  assert.strictEqual(master.get(3, F.col('잔여일자')), 10, 'F열에 "" 를 덮어쓰면 안 됨');
});

test('[C1] findNewRowIndex: 수식 열 무시, 데이터 시작 행(3) 아래로만', () => {
  const flow = loadFlow();
  const v = [['h1', 'h2'], ['예시', ''], ['', 5], ['', 7]];
  assert.strictEqual(flow.findNewRowIndex(v, [2], 3), 3);
  assert.strictEqual(flow.findNewRowIndex(v, [], 3), 5);
  assert.strictEqual(flow.findNewRowIndex([['h']], [], 3), 3);
});

test('[C1] DRY_RUN 에서도 착수 메일 2건이 3행·4행으로 기록됨', () => {
  const { flow, ss, master } = setup({
    dry: true, master: F.makeMaster({ formulaTo: 978 }),
    initThreads: [fakeThread('t1', [F.MAIL.init1]), fakeThread('t2', [F.MAIL.init2])],
  });
  const before = master.snapshot();
  flow.runInitiationCheck();
  assert.strictEqual(master.snapshot(), before);
  const rows = simObjs(ss).filter(r => r.열 === '상담자').map(r => [r.행, r.새값]);
  assert.deepStrictEqual(rows, [['3', '김상담'], ['4', '최상담']]);
});

test('[C2] 착수 메일: 괄호가 붙은 헤더(예: "시험시작일 (예정)")에도 값이 들어감', () => {
  const master = F.makeMaster();
  master.set(1, F.col('시험시작일'), '시험시작일 (예정)');
  const { flow } = setup({ master, initThreads: [fakeThread('t1', [F.MAIL.init1])] });
  flow.runInitiationCheck();
  assert.strictEqual(master.get(3, F.col('시험시작일')), '2026-11-10');
});

test('[C2·C3] checkLlmUpdates: 괄호 붙은 열 이름 정규화, 형식·허용값·충돌 검사', () => {
  const flow = loadFlow();
  const colMap = flow.getColumnMap(F.makeMaster(), 1);
  const row = { 상태: '진행', 시험종료일: '2026-12-01', 패치: null, '1차결함': null };
  const r = JSON.parse(JSON.stringify(flow.checkLlmUpdates({
    열갱신: [
      { 열: '패치 (예정일)', 값: '2026-11-20' },   // 정규화 → 반영
      { 열: '1차결함', 값: '11월 3일' },           // 날짜 형식 아님 → 확인 큐
      { 열: '시험종료일', 값: '2026-12-05' },      // 기존값과 다름 → 확인 큐
      { 열: '담당자', 값: '***-****-****' },       // 허용되지 않은 열 → 무시
      { 열: '시험번호', 값: 'TTA-26-99999' },      // 허용되지 않은 열 → 무시
    ],
    상태변경: '진행',                              // 이미 같은 상태 → 건너뜀
  }, row, colMap)));
  assert.deepStrictEqual(r.updates.map(u => [u.colName, u.value]), [['패치', '2026-11-20']]);
  assert.strictEqual(r.queueReasons.length, 2);
  assert.ok(r.queueReasons[0].includes('1차결함') && r.queueReasons[1].includes('시험종료일'));
  assert.deepStrictEqual(r.ignored.map(i => i.colName), ['담당자', '시험번호']);
});

test('[C3] 허용 상태값으로의 변경은 반영됨 (진행 → 종료)', () => {
  const { flow, master } = setup({
    master: F.makeMaster({ rows: [progressRow()] }),
    gsThreads: [fakeThread('th1', [F.MAIL.progress1])],
    llmResponse: llm({ 상태변경: '종료' }),
  });
  flow.runProgressCheck();
  assert.strictEqual(master.get(3, F.col('상태')), '종료');
});

[
  { name: 'Gmail 한국어가 두 줄로 꺾인 경우', body: '네 알겠습니다.\n\n2026년 11월 5일 (목) 오후 3:00, 홍길동 <a@b.example>님이\n작성:\n> 이전', expected: '네 알겠습니다.' },
  { name: 'Outlook 한국어 머리말 묶음 (보낸 사람/보낸 날짜)', body: '수정본 첨부합니다.\n\n보낸 사람: 이시험 <t@tta.example>\n보낸 날짜: 2026년 11월 4일 화요일 오전 10:00\n받는 사람: 홍길동\n제목: 1차 결함\n\n이전 본문', expected: '수정본 첨부합니다.' },
  { name: '줄 맨 앞 ">" 인용', body: '좋습니다.\n> 11/20 패치 가능할까요?', expected: '좋습니다.' },
  { name: '본문 중 "보낸 사람:" 한 줄만 있으면 자르지 않음', body: '보낸 사람: 홍길동 (담당자)\n패치는 11/20 입니다.', expected: '보낸 사람: 홍길동 (담당자)\n패치는 11/20 입니다.' },
].forEach(c => test(`[C4] cleanEmailBody: ${c.name}`, () => {
  assert.strictEqual(loadFlow().cleanEmailBody(c.body), c.expected);
}));

test('[C4] STEP A 도 인용문을 자른 본문으로 파싱 (인용된 시험원 서명을 담당자 직급으로 읽지 않음)', () => {
  const reply = Object.assign({}, F.MAIL.progress1, {
    from: 'hong@ganada.example',
    body: '패치 일정 공유드립니다.\n\n-----Original Message-----\nFrom: 이시험\n이시험 선임\n',
  });
  const { flow, master } = setup({ master: F.makeMaster({ rows: [progressRow()] }), gsThreads: [fakeThread('th1', [reply])], llmResponse: llm() });
  flow.runProgressCheck();
  assert.ok(!String(master.get(3, F.col('담당자'))).includes('선임'));
});

test('[마스킹] 여러 전화번호 형식과 IP 를 가림', () => {
  const flow = loadFlow();
  const s = flow.maskSensitiveData('a 010-1234-5678 b 010.1234.5678 c 01012345678 d 02-123-4567 e +82 10-1234-5678 f 192.168.0.10 g 2026-11-20');
  assert.ok(!/\d{4}[-.\s]?\d{4}\b/.test(s.replace('2026-11-20', '')), s);
  assert.ok(s.includes('2026-11-20'), '날짜는 가리면 안 됨: ' + s);
});

// =========================================================================
// 2단계 (A1~A8)
// =========================================================================
// 같은 사본(ss)으로 진행 메일 처리를 한 번 더 돌림 (재시도·재실행 확인용)
function progressRun(ss, { gsThreads, llmResponse, props, dry }) {
  const p = Object.assign({ GEMINI_API_KEY: 'k', SPREADSHEET_ID: F.COPY_ID }, props || {});
  if (dry) p.DRY_RUN = 'true';
  const flow = loadFlow({ props: p, spreadsheets: { [F.COPY_ID]: ss }, gsThreads, llmResponse });
  flow.runProgressCheck();
  return flow;
}
const logRows = log => log.data.slice(1).filter(r => r[0]).map(r => ({ id: r[0], 결과: r[2], 상태: r[3], 시도: r[4] }));
// 확인 큐 계약 (B2) — 머리글을 바꾸면 이 테스트도 바뀌어야 합니다
const QUEUE_COLS = ['ID', '생성시각', '시험번호', '메시지ID', '메일 링크', '열', '기존값', '제안값', '사유', 'LLM 원문', '처리', '처리시각'];
const queueRows = q => q.data.slice(1).filter(r => r.some(v => v !== ''))
  .map(r => Object.fromEntries(QUEUE_COLS.map((h, i) => [h, r[i] === undefined ? '' : r[i]])));

test('[A1] 같은 날짜는 충돌이 아님 (시트의 Date 와 LLM 의 문자열 비교)', () => {
  const { flow, master, queue, log } = setup({
    master: F.makeMaster({ rows: [progressRow({ 패치: F.kstDate('2026-11-20') })] }),
    gsThreads: [fakeThread('th1', [F.MAIL.progress1])],
    llmResponse: llm({ 열갱신: [{ 열: '패치', 값: '2026-11-20' }, { 열: '시험종료일', 값: '2026-12-10' }] }),
  });
  flow.runProgressCheck();
  assert.strictEqual(queueRows(queue).length, 0);
  assert.strictEqual(master.get(3, F.col('시험종료일')), '2026-12-10');
  assert.strictEqual(logRows(log)[0].상태, '완료');
});

test('[A1] 충돌한 열만 확인 큐로, 나머지 열과 요약은 반영', () => {
  const { flow, master, queue, log } = setup({
    master: F.makeMaster({ rows: [progressRow({ 패치: '2026-11-18' })] }),
    gsThreads: [fakeThread('th1', [F.MAIL.progress1])],
    llmResponse: llm({ 열갱신: [{ 열: '패치', 값: '2026-11-20' }, { 열: '시험종료일', 값: '2026-12-10' }] }),
  });
  flow.runProgressCheck();
  assert.strictEqual(master.get(3, F.col('패치')), '2026-11-18', '충돌 열은 그대로');
  assert.strictEqual(master.get(3, F.col('시험종료일')), '2026-12-10', '충돌 없는 열은 반영');
  assert.strictEqual(master.get(3, F.col('진행상황')), '[11/06] 패치 일정 안내');
  const q = queueRows(queue);
  assert.strictEqual(q.length, 1);
  assert.strictEqual(q[0].열, '패치');
  assert.strictEqual(q[0].기존값, '2026-11-18');
  assert.strictEqual(q[0].제안값, '2026-11-20');
  assert.ok(q[0].사유.includes('덮어쓰기 충돌'));
  assert.strictEqual(logRows(log)[0].상태, '확인대기');
});

test('[A1] 확신도 낮음이면 아무것도 반영하지 않고 확인 큐', () => {
  const { flow, master, queue } = setup({
    master: F.makeMaster({ rows: [progressRow()] }),
    gsThreads: [fakeThread('th1', [F.MAIL.progress1])],
    llmResponse: llm({ 확신도: '낮음', 불확실한이유: '날짜가 두 개', 열갱신: [{ 열: '패치', 값: '2026-11-20' }] }),
  });
  flow.runProgressCheck();
  assert.strictEqual(master.get(3, F.col('패치')), '');
  assert.strictEqual(master.get(3, F.col('진행상황')), '');
  const q = queueRows(queue);
  assert.deepStrictEqual(q.map(r => [r.열, r.제안값]), [['패치', '2026-11-20']]);
  assert.ok(q[0].사유.includes('확신도 낮음: 날짜가 두 개'));
});

test('[A2] classifyGeminiResponse: 실패 종류 구분', () => {
  const flow = loadFlow();
  const ok = JSON.stringify({ candidates: [{ content: { parts: [{ text: '{"요약":"a"}' }] }, finishReason: 'STOP' }] });
  const kind = (c, t) => { const r = flow.classifyGeminiResponse(c, t); return r.ok ? 'ok' : r.kind; };
  assert.strictEqual(kind(200, ok), 'ok');
  assert.strictEqual(kind(429, '{}'), 'transient');
  assert.strictEqual(kind(503, '<html>'), 'transient');
  assert.strictEqual(kind(400, '{"error":{"message":"bad schema"}}'), 'fatal');
  assert.strictEqual(kind(403, '{"error":{"message":"key"}}'), 'fatal');
  assert.strictEqual(kind(200, '<html>'), 'parse');
  assert.strictEqual(kind(200, JSON.stringify({ candidates: [{ content: { parts: [{ text: '{깨짐' }] } }] })), 'parse');
  assert.strictEqual(kind(200, JSON.stringify({ candidates: [{ finishReason: 'SAFETY' }] })), 'blocked');
  assert.strictEqual(kind(200, JSON.stringify({ promptFeedback: { blockReason: 'OTHER' } })), 'blocked');
});

test('[A2] 일시 오류는 같은 처리로그 행에서 3회까지 다시 시도한 뒤 포기', () => {
  const ss = F.makeSpreadsheet(F.COPY_ID, F.makeMaster({ rows: [progressRow()] }));
  const log = ss.getSheetByName('처리로그');
  const run = () => progressRun(ss, { gsThreads: [fakeThread('th1', [F.MAIL.progress1])], llmResponse: { __status: 503 } });
  run();
  assert.deepStrictEqual(logRows(log).map(r => [r.상태, r.시도]), [['재시도대기', 1]]);
  run();
  assert.deepStrictEqual(logRows(log).map(r => [r.상태, r.시도]), [['재시도대기', 2]]);
  run();
  assert.deepStrictEqual(logRows(log).map(r => [r.상태, r.시도]), [['포기', 3]]);
  const f = run();
  assert.strictEqual(f.fetches.length, 0, '포기한 메일은 다시 부르지 않음');
  assert.deepStrictEqual([log.get(1, 4), log.get(1, 5)], ['상태', '시도횟수'], 'D1·E1 헤더');
});

test('[실환경] 503 이면 같은 실행 안에서 3초 뒤 한 번 더 부르고, 성공하면 완료', () => {
  const ss = F.makeSpreadsheet(F.COPY_ID, F.makeMaster({ rows: [progressRow()] }));
  const log = ss.getSheetByName('처리로그');
  let n = 0;
  const f = progressRun(ss, { gsThreads: [fakeThread('th1', [F.MAIL.progress1])], llmResponse: () => (++n === 1 ? { __status: 503 } : llm()) });
  assert.strictEqual(f.fetches.length, 2, '한 번 더 부름');
  assert.ok(f.fetches[0].url.includes('/models/gemini-3.5-flash-lite:'), '기본 모델');
  assert.ok(f.fetches[1].url.includes('/models/gemini-flash-lite-latest:'), '두 번째는 대체 모델');
  assert.deepStrictEqual(f.sleeps, [3000]);
  assert.deepStrictEqual(logRows(log).map(r => [r.상태, r.시도]), [['완료', 1]], '안쪽 재시도는 시도횟수를 늘리지 않음');
});

test('[실환경] 두 번 다 503 이면 재시도대기(시도 1), 4xx 는 다시 부르지 않음', () => {
  const ss = F.makeSpreadsheet(F.COPY_ID, F.makeMaster({ rows: [progressRow()] }));
  const log = ss.getSheetByName('처리로그');
  const f = progressRun(ss, { gsThreads: [fakeThread('th1', [F.MAIL.progress1])], llmResponse: { __status: 503 } });
  assert.strictEqual(f.fetches.length, 2);
  assert.deepStrictEqual(logRows(log).map(r => [r.상태, r.시도]), [['재시도대기', 1]]);
  const ss2 = F.makeSpreadsheet(F.COPY_ID, F.makeMaster({ rows: [progressRow()] }));
  const f2 = progressRun(ss2, { gsThreads: [fakeThread('th1', [F.MAIL.progress1])], llmResponse: { __status: 400 } });
  assert.strictEqual(f2.fetches.length, 1, '키·모델 오류는 한 번만');
});

test('[실환경] 남은 실행 시간이 2분 미만이면 LLM 을 부르지 않고 처리로그 없이 다음 실행으로', () => {
  const ss = F.makeSpreadsheet(F.COPY_ID, F.makeMaster({ rows: [progressRow()] }));
  const log = ss.getSheetByName('처리로그');
  const flow = loadFlow({ props: { GEMINI_API_KEY: 'k', SPREADSHEET_ID: F.COPY_ID }, spreadsheets: { [F.COPY_ID]: ss },
    gsThreads: [fakeThread('th1', [F.MAIL.progress1])], llmResponse: llm() });
  flow.CONFIG.TIME_BUDGET_MS = 60000; // 시작부터 1분만 남음
  flow.runProgressCheck();
  assert.strictEqual(flow.fetches.length, 0);
  assert.strictEqual(logRows(log).length, 0);
  assert.ok(flow.logs.some(l => l.includes('다음 실행으로 미룹니다')));
});

test('[실환경] 처리로그 A1~C1 이 비어 있으면 계약 이름을 적고, 다른 글이면 그대로 두고 계속', () => {
  const ss = F.makeSpreadsheet(F.COPY_ID, F.makeMaster({ rows: [progressRow()] }));
  const log = ss.getSheetByName('처리로그');
  log.set(1, 2, '');            // B1 비움 (실제 시트 모양)
  log.set(1, 3, '처리 결과');   // C1 다른 글
  const f = progressRun(ss, { gsThreads: [fakeThread('th1', [F.MAIL.progress1])], llmResponse: llm() });
  assert.strictEqual(log.get(1, 2), '처리 시각');
  assert.strictEqual(log.get(1, 3), '처리 결과', '다른 글은 그대로');
  assert.ok(f.logs.some(l => l.includes('C1')));
  assert.strictEqual(logRows(log).length, 1, '실행은 계속');
});

test('[실환경] 메일 링크 계정: MAIL_ACCOUNT 속성이 우선, 이메일 모양이 아니면 /u/0', () => {
  const flow = loadFlow({ props: { MAIL_ACCOUNT: 'Other@Example.com' } });
  assert.strictEqual(flow.mailThreadLink('t1', flow.mailAccount()), 'https://mail.google.com/mail/u/other@example.com/#all/t1');
  assert.strictEqual(flow.mailThreadLink('t1', 'not-an-email'), 'https://mail.google.com/mail/u/0/#all/t1');
  assert.strictEqual(flow.mailThreadLink('t1', ''), 'https://mail.google.com/mail/u/0/#all/t1');
});

test('[A2] 재시도 중 성공하면 같은 행이 완료로 바뀜', () => {
  const ss = F.makeSpreadsheet(F.COPY_ID, F.makeMaster({ rows: [progressRow()] }));
  const log = ss.getSheetByName('처리로그');
  progressRun(ss, { gsThreads: [fakeThread('th1', [F.MAIL.progress1])], llmResponse: { __raw: '{깨진 JSON' } });
  assert.strictEqual(logRows(log)[0].상태, '재시도대기');
  progressRun(ss, { gsThreads: [fakeThread('th1', [F.MAIL.progress1])], llmResponse: llm() });
  assert.deepStrictEqual(logRows(log).map(r => [r.상태, r.시도]), [['완료', 2]]);
});

test('[A2] 안전 차단은 바로 포기', () => {
  const ss = F.makeSpreadsheet(F.COPY_ID, F.makeMaster({ rows: [progressRow()] }));
  progressRun(ss, { gsThreads: [fakeThread('th1', [F.MAIL.progress1])], llmResponse: { __finish: 'SAFETY' } });
  assert.deepStrictEqual(logRows(ss.getSheetByName('처리로그')).map(r => [r.상태, r.시도]), [['포기', 1]]);
});

test('[A2] 키·모델 오류(4xx)는 처리로그 없이 실행을 멈춤 (다른 메일도 버리지 않음)', () => {
  const ss = F.makeSpreadsheet(F.COPY_ID, F.makeMaster({ rows: [progressRow()] }));
  const f = progressRun(ss, { gsThreads: [fakeThread('th1', [F.MAIL.progress1]), fakeThread('th2', [F.MAIL.progress2])], llmResponse: { __status: 403 } });
  assert.strictEqual(f.fetches.length, 1);
  assert.strictEqual(logRows(ss.getSheetByName('처리로그')).length, 0);
  assert.ok(f.logs.some(l => l.includes('실행을 멈춥니다')));
});

test('[A2] 상태 열이 빈 예전 처리로그 행은 완료로 봄', () => {
  const ss = F.makeSpreadsheet(F.COPY_ID, F.makeMaster({ rows: [progressRow()] }));
  ss.getSheetByName('처리로그').appendRow(['prog-1', '2026-11-01', 'LLM: 시트 반영 완료']);
  const f = progressRun(ss, { gsThreads: [fakeThread('th1', [F.MAIL.progress1])], llmResponse: llm() });
  assert.strictEqual(f.fetches.length, 0);
});

test('[A2] 처리로그 D1 에 다른 값이 있으면 멈춤 / DRY_RUN 은 헤더를 쓰지 않음', () => {
  const ss = F.makeSpreadsheet(F.COPY_ID, F.makeMaster({ rows: [progressRow()] }));
  ss.getSheetByName('처리로그').set(1, 4, '비고');
  const f = progressRun(ss, { gsThreads: [fakeThread('th1', [F.MAIL.progress1])], llmResponse: llm() });
  assert.strictEqual(f.fetches.length, 0);
  assert.ok(f.logs.some(l => l.includes("D1 에 '상태' 대신 '비고'")));
  const ss2 = F.makeSpreadsheet(F.COPY_ID, F.makeMaster({ rows: [progressRow()] }));
  progressRun(ss2, { dry: true, gsThreads: [fakeThread('th1', [F.MAIL.progress1])], llmResponse: llm() });
  assert.strictEqual(ss2.getSheetByName('처리로그').get(1, 4), '');
});

const noNumber = (over) => Object.assign({}, F.MAIL.progress1, { id: 'prog-x', subject: 'Re: 패치 일정 문의' }, over || {});

test('[A3] 제목에 없으면 같은 스레드의 다른 메일 제목에서 찾음', () => {
  const { flow, master } = setup({
    master: F.makeMaster({ rows: [progressRow()] }),
    gsThreads: [fakeThread('th1', [Object.assign({}, F.MAIL.progress2, { id: 'first' }), noNumber()])],
    llmResponse: llm({ 열갱신: [{ 열: '패치', 값: '2026-11-20' }] }),
  });
  flow.runProgressCheck();
  assert.strictEqual(master.get(3, F.col('패치')), '2026-11-20');
});

test('[A3] 스레드에도 없으면 발신 도메인을 담당자 메일 도메인과 맞춤', () => {
  const { flow, master } = setup({
    master: F.makeMaster({ rows: [progressRow({ 담당자: '홍길동\nhong@ganada.example' }), { 시험번호: 'TTA-26-00002', 상태: '진행', 담당자: 'x@other.example' }] }),
    gsThreads: [fakeThread('th1', [noNumber({ from: '김부장 <kim@ganada.example>' })])],
    llmResponse: llm({ 열갱신: [{ 열: '패치', 값: '2026-11-20' }] }),
  });
  flow.runProgressCheck();
  assert.strictEqual(master.get(3, F.col('패치')), '2026-11-20');
});

test('[A3] 내가 보낸 메일은 받는 사람 도메인으로 맞춤', () => {
  const { flow, master } = setup({
    master: F.makeMaster({ rows: [progressRow({ 담당자: 'hong@ganada.example' })] }),
    gsThreads: [fakeThread('th1', [noNumber({ from: `나 <${F.MY_EMAIL}>`, to: '홍길동 <hong@ganada.example>' })])],
    llmResponse: llm({ 열갱신: [{ 열: '패치', 값: '2026-11-20' }] }),
  });
  flow.runProgressCheck();
  assert.strictEqual(master.get(3, F.col('패치')), '2026-11-20');
});

test('[A3] 후보가 없거나(공용 메일) 여러 개면 할 일(시험번호 확인) + 확인대기, 확인 큐에는 넣지 않음, 다시 처리하지 않음', () => {
  const ss = F.makeSpreadsheet(F.COPY_ID, F.makeMaster({ rows: [
    progressRow({ 담당자: 'a@ganada.example' }), { 시험번호: 'TTA-26-00002', 상태: '진행', 담당자: 'b@ganada.example' },
    { 시험번호: 'TTA-25-00003', 상태: '종료', 담당자: 'c@ganada.example' },
    { 시험번호: 'TTA-26-00004', 상태: '진행', 담당자: '개인메일 업체 x@gmail.com' }] }));  // 공용 도메인은 맞추지 않음
  const threads = [
    fakeThread('th1', [noNumber({ id: 'm-gmail', from: '개인 <someone@gmail.com>' })]),
    fakeThread('th2', [noNumber({ id: 'm-multi', from: 'd@ganada.example' })]),
  ];
  progressRun(ss, { gsThreads: threads, llmResponse: llm() });
  // 2026-11-09: 시험번호 행은 확인 큐에서 적용할 수 없으므로 할 일로 알린다
  const queue = ss.getSheetByName('확인 큐');
  assert.strictEqual(queue ? queueRows(queue).length : 0, 0);
  const t = todoRows(ss.getSheetByName('할 일'));
  assert.strictEqual(t.length, 2);
  assert.ok(t[0].시험번호 === '' && t[0].내용.startsWith('시험번호 확인:') && t[0].내용.includes('후보 없음'));
  assert.ok(t[1].내용.includes('여러 개') && t[1].내용.includes('TTA-26-00001, TTA-26-00002'));
  assert.ok(t.every(r => r.상태 === '신규'));
  assert.deepStrictEqual(logRows(ss.getSheetByName('처리로그')).map(r => r.상태), ['확인대기', '확인대기']);
  const f = progressRun(ss, { gsThreads: threads, llmResponse: llm() });
  assert.strictEqual(todoRows(ss.getSheetByName('할 일')).length, 2, '두 번째 실행에서 다시 올리지 않음');
  assert.strictEqual(f.fetches.length, 0);
});

test('[A4] 내가 보낸 메일이면 담당자는 비워 두고, 제목의 기업명만 채움', () => {
  const { flow, master } = setup({
    master: F.makeMaster({ rows: [progressRow()] }),
    gsThreads: [fakeThread('th1', [Object.assign({}, F.MAIL.progress1, { from: `이시험 <${F.MY_EMAIL.toUpperCase()}>` })])],
    llmResponse: llm(),
  });
  flow.runProgressCheck();
  assert.strictEqual(master.get(3, F.col('담당자')), '');
  assert.strictEqual(master.get(3, F.col('기업명')), '가나다소프트');
});

test('[A5] 이름에 정규식 특수문자가 있어도 멈추지 않음', () => {
  const flow = loadFlow();
  const r = flow.parseBasicInfo('[GS] TTA-26-00001 가나다', '"(주)홍길동 [영업*]" <h@ganada.example>', '(주)홍길동 [영업*] 팀장\n');
  assert.strictEqual(r['담당자'].split('\n')[0], '(주)홍길동 [영업*] 팀장');
});

test('[A6] 년도는 시험번호에서 (TTA-25-… → 2025), 없으면 빈칸', () => {
  const flow = loadFlow();
  assert.strictEqual(flow.parseBasicInfo('[GS] TTA-25-00010 가나다', 'a <a@b.example>', '').년도, 2025);
  assert.strictEqual(flow.parseBasicInfo('문의', 'a <a@b.example>', '', 'TTA-24-00001').년도, 2024);
  assert.strictEqual(flow.parseBasicInfo('문의', 'a <a@b.example>', '').년도, '');
});

test('[A7] 프롬프트: 메일유형 후보, 허용 열과 그 현재 값만, responseSchema', () => {
  const { flow } = setup({
    master: F.makeMaster({ rows: [progressRow({ 담당자: '홍길동\nhong@ganada.example', 시험시작일: F.kstDate('2026-11-10') })] }),
    gsThreads: [fakeThread('th1', [F.MAIL.progress1])], llmResponse: llm(),
  });
  flow.runProgressCheck();
  const payload = JSON.parse(flow.fetches[0].options.payload);
  const sys = payload.systemInstruction.parts[0].text;
  assert.ok(sys.includes('착수, 1차결함, 2차결함'));
  assert.ok(sys.includes('"시험시작일":"2026-11-10"'));
  assert.ok(!sys.includes('hong@ganada.example') && !sys.includes('담당자'), '허용 열이 아닌 값은 보내지 않음');
  const schema = payload.generationConfig.responseSchema;
  assert.strictEqual(schema.type, 'OBJECT');
  assert.ok(schema.properties['열갱신'].items.properties['열'].enum.includes('패치'));
  assert.ok(!schema.properties['열갱신'].items.properties['열'].enum.includes('상태'));
});

test('[A8] 날짜 순서가 어긋난 열만 확인 큐로', () => {
  const { flow, master, queue } = setup({
    master: F.makeMaster({ rows: [progressRow({ 시험시작일: F.kstDate('2026-11-10'), 시험종료일: '2026-12-10' })] }),
    gsThreads: [fakeThread('th1', [F.MAIL.progress1])],
    llmResponse: llm({ 열갱신: [
      { 열: '1차결함', 값: '2026-11-05' },   // 시작일보다 앞 → 확인 큐
      { 열: '패치', 값: '2026-12-20' },      // 종료일보다 뒤 → 확인 큐
      { 열: '2차결함', 값: '2026-11-25' },   // 문제 없음 → 반영
    ] }),
  });
  flow.runProgressCheck();
  assert.strictEqual(master.get(3, F.col('1차결함')), '');
  assert.strictEqual(master.get(3, F.col('패치')), '');
  assert.strictEqual(master.get(3, F.col('2차결함')), '2026-11-25');
  const q = queueRows(queue);
  assert.deepStrictEqual(q.map(r => r.열), ['1차결함', '패치']);
  assert.ok(q.every(r => r.사유.includes('날짜 순서 어긋남')));
});

test('normalizeYmd: 여러 날짜 표기 → yyyy-MM-dd, 없는 날짜는 null', () => {
  const flow = loadFlow();
  assert.strictEqual(flow.normalizeYmd('2026.11.5'), '2026-11-05');
  assert.strictEqual(flow.normalizeYmd('2026/11/05'), '2026-11-05');
  assert.strictEqual(flow.normalizeYmd('2026. 11. 5.'), '2026-11-05');
  assert.strictEqual(flow.normalizeYmd(F.kstDate('2026-11-05')), '2026-11-05');
  assert.strictEqual(flow.normalizeYmd('2026-02-30'), null);
  assert.strictEqual(flow.normalizeYmd('11월 5일'), null);
});

// =========================================================================
// 3단계 (B1~B4)
// =========================================================================
const TODO_COLS = ['ID', '시험번호', '내용', '기한', '출처 메시지ID', '생성시각', '상태'];
const todoRows = t => (t ? t.data.slice(1).filter(r => r.some(v => v !== ''))
  .map(r => Object.fromEntries(TODO_COLS.map((h, i) => [h, r[i] === undefined ? '' : r[i]]))) : []);
const todos = [{ 내용: '패치본 수령 후 재시험', 기한: '2026.11.21' }, { 내용: '결함리포트 회신 확인', 기한: null }];

test('[B1] LLM 할일 → 할 일 탭 (없으면 만들고 머리글·상태 드롭다운), GitHub 는 부르지 않음', () => {
  const { flow, ss } = setup({
    props: { GITHUB_TOKEN: 'x' },
    master: F.makeMaster({ rows: [progressRow()] }),
    gsThreads: [fakeThread('th1', [F.MAIL.progress1])],
    llmResponse: llm({ 할일: todos }),
  });
  flow.runProgressCheck();
  const t = ss.getSheetByName('할 일');
  assert.deepStrictEqual(t.data[0], TODO_COLS);
  assert.deepStrictEqual([...t.validations[0].rule.list], ['신규', '반영', '무시']);
  assert.deepStrictEqual(todoRows(t).map(r => [r.ID, r.시험번호, r.내용, r.기한, r['출처 메시지ID'], r.상태]), [
    ['T-prog-1-1', 'TTA-26-00001', '패치본 수령 후 재시험', '2026-11-21', 'prog-1', '신규'],
    ['T-prog-1-2', 'TTA-26-00001', '결함리포트 회신 확인', '', 'prog-1', '신규'],
  ]);
  assert.ok(!flow.fetches.some(f => f.url.includes('api.github.com')));
});

test('[B1] 같은 시험번호·내용·기한의 할 일은 다시 넣지 않음 (다음 실행·다른 메일이어도)', () => {
  const ss = F.makeSpreadsheet(F.COPY_ID, F.makeMaster({ rows: [progressRow()] }));
  progressRun(ss, { gsThreads: [fakeThread('th1', [F.MAIL.progress1])], llmResponse: llm({ 할일: todos }) });
  progressRun(ss, { gsThreads: [fakeThread('th1', [F.MAIL.progress1, F.MAIL.progress2])],
                    llmResponse: llm({ 할일: [{ 내용: '패치본 수령 후 재시험', 기한: '2026-11-21' }, { 내용: '새 할 일', 기한: '2026-11-30' }] }) });
  assert.deepStrictEqual(todoRows(ss.getSheetByName('할 일')).map(r => r.내용), ['패치본 수령 후 재시험', '결함리포트 회신 확인', '새 할 일']);
});

test('[B1] 확신도가 낮아도 할 일은 넣음(마스터 변경이 아님) / DRY_RUN 은 할 일 탭을 만들지 않고 기록만', () => {
  const low = setup({ master: F.makeMaster({ rows: [progressRow()] }), gsThreads: [fakeThread('th1', [F.MAIL.progress1])],
                      llmResponse: llm({ 확신도: '낮음', 할일: todos }) });
  low.flow.runProgressCheck();
  assert.strictEqual(todoRows(low.ss.getSheetByName('할 일')).length, 2);
  const dry = setup({ dry: true, master: F.makeMaster({ rows: [progressRow()] }), gsThreads: [fakeThread('th1', [F.MAIL.progress1])],
                      llmResponse: llm({ 할일: todos }) });
  dry.flow.runProgressCheck();
  assert.strictEqual(dry.ss.getSheetByName('할 일'), null);
  assert.strictEqual(simObjs(dry.ss).filter(r => r.탭 === '할 일').length, 2);
});

test('[B1] 확신도 낮음 + 바꿀 값 없음 → 확인 큐 행을 만들지 않고 메일 확인 할 일, 처리로그는 완료', () => {
  const { ss, flow } = setup({ master: F.makeMaster({ rows: [progressRow()] }), gsThreads: [fakeThread('th1', [F.MAIL.progress1])],
    llmResponse: llm({ 확신도: '낮음', 불확실한이유: '날짜가 없음', 열갱신: [], 할일: [], 요약: '방문 일정 조율 안내' }) });
  flow.runProgressCheck();
  const queue = ss.getSheetByName('확인 큐');
  assert.strictEqual(queue ? queueRows(queue).length : 0, 0, '결정할 것이 없으면 확인 큐에 넣지 않음');
  const t = todoRows(ss.getSheetByName('할 일'));
  assert.strictEqual(t.length, 1);
  assert.strictEqual(t[0].내용, '메일 확인: 방문 일정 조율 안내 (확신도 낮음: 날짜가 없음)');
  assert.strictEqual(t[0].시험번호, 'TTA-26-00001');
  assert.deepStrictEqual(logRows(ss.getSheetByName('처리로그')).map(r => r.상태), ['완료']);
  // 할 일이 있으면 그 할 일만 넣고 '메일 확인'은 넣지 않음
  const withTodo = setup({ master: F.makeMaster({ rows: [progressRow()] }), gsThreads: [fakeThread('th1', [F.MAIL.progress1])],
    llmResponse: llm({ 확신도: '낮음', 불확실한이유: '날짜가 없음', 열갱신: [], 할일: [{ 내용: '방문 가능 일시 회신', 기한: null }] }) });
  withTodo.flow.runProgressCheck();
  assert.deepStrictEqual(todoRows(withTodo.ss.getSheetByName('할 일')).map(r => r.내용), ['방문 가능 일시 회신']);
});

test('[B2] 확인 큐: 머리글·처리 드롭다운, 변경 1건당 1행, 보관함도 열리는 #all 링크', () => {
  const { flow, queue } = setup({
    master: F.makeMaster({ rows: [progressRow({ 패치: '2026-11-18', 시험종료일: '2026-12-01' })] }),
    gsThreads: [fakeThread('th1', [F.MAIL.progress1])],
    llmResponse: llm({ 열갱신: [{ 열: '패치', 값: '2026-11-20' }, { 열: '시험종료일', 값: '2026-12-05' }] }),
  });
  flow.runProgressCheck();
  assert.deepStrictEqual(queue.data[0], QUEUE_COLS);
  assert.deepStrictEqual([...queue.validations[0].rule.list], ['대기', '적용', '무시']);
  const q = queueRows(queue);
  assert.deepStrictEqual(q.map(r => [r.ID, r.열, r.처리]), [['Q-prog-1-1', '패치', '대기'], ['Q-prog-1-2', '시험종료일', '대기']]);
  // 2026-11-07: 계정이 여러 개인 브라우저에서도 맞는 계정으로 열리게 MY_EMAIL 을 넣음
  assert.strictEqual(q[0]['메일 링크'], `https://mail.google.com/mail/u/${F.MY_EMAIL}/#all/th1`);
  assert.ok(q[0]['LLM 원문'].includes('"열갱신"'));
});

test('[B2] 예전 형식 확인 큐는 "확인 큐 (v1)" 로 보관하고 새로 만듦', () => {
  const old = new FakeSheet('확인 큐', [['TTA-26-00001', 'https://mail…', '[패치] 덮어쓰기 충돌', '{}', '대기']]);
  const ss = F.makeSpreadsheet(F.COPY_ID, F.makeMaster({ rows: [progressRow()] }));
  ss.sheets['확인 큐'] = old; old.ss = ss;
  progressRun(ss, { gsThreads: [], llmResponse: llm() });
  assert.strictEqual(ss.getSheetByName('확인 큐 (v1)').get(1, 3), '[패치] 덮어쓰기 충돌', '예전 행 보존');
  assert.deepStrictEqual(ss.getSheetByName('확인 큐').data[0], QUEUE_COLS);
});

test('[B2] 확인 큐 머리글이 일부만 다르면 실행을 멈춤', () => {
  const ss = F.makeSpreadsheet(F.COPY_ID, F.makeMaster({ rows: [progressRow()] }));
  ss.getSheetByName('확인 큐').getRange(1, 1, 1, 12).setValues([QUEUE_COLS.map((h, i) => (i === 5 ? '컬럼' : h))]);
  const f = progressRun(ss, { gsThreads: [fakeThread('th1', [F.MAIL.progress1])], llmResponse: llm() });
  assert.strictEqual(f.fetches.length, 0);
  assert.ok(f.logs.some(l => l.includes("'확인 큐' 탭의 머리글이 다릅니다")));
});

// 충돌 1건이 든 확인 큐를 만든 사본
function queueWithConflict() {
  const ss = F.makeSpreadsheet(F.COPY_ID, F.makeMaster({ rows: [progressRow({ 패치: '2026-11-18' })] }));
  progressRun(ss, { gsThreads: [fakeThread('th1', [F.MAIL.progress1])], llmResponse: llm({ 열갱신: [{ 열: '패치', 값: '2026-11-20' }] }) });
  return ss;
}
const qcol = name => QUEUE_COLS.indexOf(name) + 1;

test('[B2] 처리=적용 → 다음 실행 시작 때 마스터에 반영하고 처리시각 기록', () => {
  const ss = queueWithConflict();
  const queue = ss.getSheetByName('확인 큐'), master = ss.getSheetByName('마스터');
  queue.set(2, qcol('처리'), '적용');
  progressRun(ss, { gsThreads: [], llmResponse: llm() });
  assert.strictEqual(master.get(3, F.col('패치')), '2026-11-20');
  assert.ok(/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$/.test(queue.get(2, qcol('처리시각'))));
});

test('[B2] 사람이 제안값을 고쳐서 적용해도 검사 후 반영 (2026.11.21 → 2026-11-21)', () => {
  const ss = queueWithConflict();
  const queue = ss.getSheetByName('확인 큐');
  queue.set(2, qcol('제안값'), '2026.11.21');
  queue.set(2, qcol('처리'), '적용');
  progressRun(ss, { gsThreads: [], llmResponse: llm() });
  assert.strictEqual(ss.getSheetByName('마스터').get(3, F.col('패치')), '2026-11-21');
});

test('[B2] 그사이 마스터 값이 바뀌었으면 적용하지 않고 대기로 되돌림', () => {
  const ss = queueWithConflict();
  const queue = ss.getSheetByName('확인 큐'), master = ss.getSheetByName('마스터');
  master.set(3, F.col('패치'), '2026-11-25');
  queue.set(2, qcol('처리'), '적용');
  progressRun(ss, { gsThreads: [], llmResponse: llm() });
  assert.strictEqual(master.get(3, F.col('패치')), '2026-11-25');
  assert.strictEqual(queue.get(2, qcol('처리')), '대기');
  assert.strictEqual(queue.get(2, qcol('처리시각')), '');
  assert.ok(queue.get(2, qcol('사유')).includes('적용 안 함') && queue.get(2, qcol('사유')).includes('마스터 값이 바뀜'));
});

test('[B2] 처리=무시 → 처리시각만 기록 / 시험번호 행은 자동 적용하지 않음', () => {
  const ss = queueWithConflict();
  const queue = ss.getSheetByName('확인 큐');
  queue.set(2, qcol('처리'), '무시');
  queue.appendRow(['Q-x-1', '', '', 'x', '', '시험번호', '', 'TTA-26-00001', '시험번호 없음', '{}', '적용', '']);
  progressRun(ss, { gsThreads: [], llmResponse: llm() });
  assert.strictEqual(ss.getSheetByName('마스터').get(3, F.col('패치')), '2026-11-18');
  assert.notStrictEqual(queue.get(2, qcol('처리시각')), '');
  assert.strictEqual(queue.get(3, qcol('처리')), '대기');
  assert.ok(queue.get(3, qcol('사유')).includes('직접 처리하세요'));
});

test('[B2] onQueueEdit: 확인 큐를 고치면 바로 반영, 다른 탭 편집은 무시 / 트리거 설치는 한 번만', () => {
  const ss = queueWithConflict();
  ss.getSheetByName('확인 큐').set(2, qcol('처리'), '적용');
  const flow = loadFlow({ props: { SPREADSHEET_ID: F.COPY_ID }, spreadsheets: { [F.COPY_ID]: ss } });
  flow.onQueueEdit({ range: { getSheet: () => ss.getSheetByName('마스터') } });
  assert.strictEqual(ss.getSheetByName('마스터').get(3, F.col('패치')), '2026-11-18');
  flow.onQueueEdit({ range: { getSheet: () => ss.getSheetByName('확인 큐') } });
  assert.strictEqual(ss.getSheetByName('마스터').get(3, F.col('패치')), '2026-11-20');
  flow.installQueueEditTrigger();
  flow.installQueueEditTrigger();
  assert.strictEqual(flow.triggers.length, 1);
  assert.strictEqual(flow.triggers[0].id, F.COPY_ID);
});

// [F-02] ATDT 가 API 로 쓴 결정: onEdit 없이 매시간 실행 시작 때 반영 (계약 4장)
test('[F-02] ATDT 가 제안값을 문자열 2026-11-20 으로 고친 뒤 적용 → 고친 값이 반영됨', () => {
  const ss = queueWithConflict();
  const queue = ss.getSheetByName('확인 큐');
  queue.set(2, qcol('제안값'), '2026-11-23');   // ATDT 가 먼저 쓴 값
  queue.set(2, qcol('제안값'), '2026-11-20');   // ATDT 가 다시 고친 값 (문자열)
  queue.set(2, qcol('처리'), '적용');
  progressRun(ss, { gsThreads: [], llmResponse: llm() });
  assert.strictEqual(ss.getSheetByName('마스터').get(3, F.col('패치')), '2026-11-20');
  assert.ok(/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$/.test(queue.get(2, qcol('처리시각'))));
});

test('[F-02] 시트가 제안값을 Date(KST 자정)로 바꿔 저장해도 적용됨', () => {
  const ss = queueWithConflict();
  const queue = ss.getSheetByName('확인 큐');
  queue.set(2, qcol('제안값'), F.kstDate('2026-11-21'));   // 시트가 날짜 값으로 저장한 모습
  queue.set(2, qcol('처리'), '적용');
  progressRun(ss, { gsThreads: [], llmResponse: llm() });
  assert.strictEqual(ss.getSheetByName('마스터').get(3, F.col('패치')), '2026-11-21');
  assert.ok(/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$/.test(queue.get(2, qcol('처리시각'))));
});

test('[F-02] 적용 거절 사유는 계약 형식 "<이전 사유> / 적용 안 함(<시각>): <까닭>" 이고 처리는 대기로 돌아감', () => {
  const ss = queueWithConflict();
  const queue = ss.getSheetByName('확인 큐'), master = ss.getSheetByName('마스터');
  const before = queue.get(2, qcol('사유'));
  master.set(3, F.col('패치'), '2026-11-25');
  queue.set(2, qcol('처리'), '적용');
  progressRun(ss, { gsThreads: [], llmResponse: llm() });
  const reason = String(queue.get(2, qcol('사유')));
  assert.ok(reason.startsWith(before + ' / 적용 안 함('), reason);
  assert.ok(/^ \/ 적용 안 함\(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}\): .+$/.test(reason.slice(before.length)), reason);
  assert.strictEqual(queue.get(2, qcol('처리')), '대기');
  assert.strictEqual(master.get(3, F.col('패치')), '2026-11-25');
});

test('[B2] DRY_RUN 은 확인 큐 결정을 반영하지 않고 기록만', () => {
  const ss = queueWithConflict();
  const queue = ss.getSheetByName('확인 큐');
  queue.set(2, qcol('처리'), '적용');
  const before = [ss.getSheetByName('마스터').snapshot(), queue.snapshot()];
  progressRun(ss, { dry: true, gsThreads: [], llmResponse: llm() });
  assert.deepStrictEqual([ss.getSheetByName('마스터').snapshot(), queue.snapshot()], before);
  assert.ok(simObjs(ss).some(r => r.탭 === '마스터' && r.열 === '패치' && r.새값 === '2026-11-20' && r.사유.includes('확인 큐 적용')));
});

test('[B3] 다른 실행이 잠금을 잡고 있으면 아무것도 하지 않음', () => {
  const ss = F.makeSpreadsheet(F.COPY_ID, F.makeMaster({ rows: [progressRow()] }));
  const flow = loadFlow({ props: { GEMINI_API_KEY: 'k', SPREADSHEET_ID: F.COPY_ID }, spreadsheets: { [F.COPY_ID]: ss },
                          gsThreads: [fakeThread('th1', [F.MAIL.progress1])], llmResponse: llm(), lockBusy: true });
  flow.runProgressCheck();
  flow.runInitiationCheck();
  assert.strictEqual(flow.fetches.length, 0);
  assert.strictEqual(logRows(ss.getSheetByName('처리로그')).length, 0);
  assert.ok(flow.logs.some(l => l.includes('다른 실행이 진행 중')));
});

test('[B3] 시간이 다 되면 남은 메일은 처리로그 없이 다음 실행으로', () => {
  const ss = F.makeSpreadsheet(F.COPY_ID, F.makeMaster({ rows: [progressRow()] }));
  const flow = loadFlow({ props: { GEMINI_API_KEY: 'k', SPREADSHEET_ID: F.COPY_ID }, spreadsheets: { [F.COPY_ID]: ss },
                          gsThreads: [fakeThread('th1', [F.MAIL.progress1])], initThreads: [fakeThread('t1', [F.MAIL.init1])], llmResponse: llm() });
  flow.CONFIG.TIME_BUDGET_MS = -1;
  flow.runProgressCheck();
  flow.runInitiationCheck();
  assert.strictEqual(flow.fetches.length, 0);
  assert.strictEqual(logRows(ss.getSheetByName('처리로그')).length, 0);
  assert.strictEqual(ss.getSheetByName('마스터').get(4, F.col('상담자')), '');
});

test('[B4] API 키는 URL 이 아니라 x-goog-api-key 헤더로', () => {
  const { flow } = setup({ master: F.makeMaster({ rows: [progressRow()] }), gsThreads: [fakeThread('th1', [F.MAIL.progress1])], llmResponse: llm() });
  flow.runProgressCheck();
  const f = flow.fetches[0];
  assert.ok(!f.url.includes('key='), f.url);
  assert.strictEqual(f.options.headers['x-goog-api-key'], 'test-key');
});

// =========================================================================
// 5단계 D2: 실제 메일 형식
// =========================================================================
const realRow = (over) => Object.assign({ 시험번호: 'TTA-26-00002', 상태: '진행', 시험시작일: F.kstDate('2026-11-08') }, over || {});
const realLlm = () => llm({
  시험번호: 'TTA-26-00002', 메일유형: '일정변경', 요약: '결함리포트·패치 일정 확정 회신',
  열갱신: [{ 열: '1차결함', 값: '2026-11-27' }, { 열: '2차결함', 값: '2026-12-11' }, { 열: '패치', 값: '2026-12-23' }, { 열: '3차결함', 값: '2026-12-30' }],
});

test('[D2] 실제 메일: 인용문 절삭이 일정 4줄과 업체 서명을 남김', () => {
  const body = loadFlow().cleanEmailBody(F.REAL_MAIL.schedule.body);
  ['2026-11-27', '2026-12-11', '2026-12-23', '2026-12-30', 'usagi@chiikawa.example'].forEach(s => assert.ok(body.includes(s), s));
  assert.ok(!body.includes(String.fromCharCode(13)), 'CR 이 남음');
});

test('[D2] 실제 메일: 제목에서 시험번호·기업명, LLM 본문에서 전화번호를 가림', () => {
  const flow = loadFlow();
  const m = F.REAL_MAIL.schedule;
  assert.deepStrictEqual(Array.from(flow.extractTestNumbers([m.subject])), ['TTA-26-00002']);
  assert.strictEqual(flow.parseBasicInfo(m.subject, m.from, m.body)['기업명'], '주식회사 치이카와');
  const masked = flow.maskSensitiveData(flow.cleanEmailBody(m.body));
  assert.ok(!masked.includes('010-3333-4444') && !masked.includes('010-1111-2222'), masked);
});

test('[D2] 실제 메일(내가 보냄): 일정 4개 반영, 담당자·기업명은 건드리지 않음, 처리로그 완료', () => {
  const { flow, master, log } = setup({
    master: F.makeMaster({ rows: [realRow()] }),
    gsThreads: [fakeThread('th-real', [F.REAL_MAIL.schedule])],
    llmResponse: realLlm(),
  });
  flow.runProgressCheck();
  const sent = lastLlmBody(flow);
  assert.ok(sent.includes('2026-12-30') && !sent.includes('010-3333-4444'), 'LLM 에 보낸 본문');
  assert.strictEqual(master.get(3, F.col('1차결함')), '2026-11-27');
  assert.strictEqual(master.get(3, F.col('2차결함')), '2026-12-11');
  assert.strictEqual(master.get(3, F.col('패치')), '2026-12-23');
  assert.strictEqual(master.get(3, F.col('3차결함')), '2026-12-30');
  assert.strictEqual(master.get(3, F.col('진행상황')), '[10/30] 결함리포트·패치 일정 확정 회신');
  assert.strictEqual(master.get(3, F.col('담당자')), '');
  assert.strictEqual(log.get(2, 4), '완료');
});

test('[D2] 같은 메일을 업체가 보냈다면: 담당자 3줄(서명의 긴 직급)·기업명·년도를 채움', () => {
  const vendor = Object.assign({}, F.REAL_MAIL.schedule, { id: 'real-1v', from: '우사기 <usagi@chiikawa.example>' });
  const { flow, master } = setup({
    master: F.makeMaster({ rows: [realRow()] }),
    gsThreads: [fakeThread('th-real', [vendor])],
    llmResponse: realLlm(),
  });
  flow.runProgressCheck();
  assert.strictEqual(master.get(3, F.col('담당자')), ['우사기 수석연구원', 'usagi@chiikawa.example', '***-****-****'].join(String.fromCharCode(10)));
  assert.strictEqual(master.get(3, F.col('기업명')), '주식회사 치이카와');
  assert.strictEqual(String(master.get(3, F.col('년도'))), '2026');
});

// =========================================================================
// 5단계 D1: 실제 헤더 (fixtures.js 의 MASTER_HEADERS = 실제 시트 1행)
// =========================================================================
test('[D1] 실제 마스터 헤더에는 Flow 가 쓰는 열이 모두 있음', () => {
  const { flow, master } = setup({});
  const map = flow.getColumnMap(master, 1);
  assert.strictEqual(JSON.stringify(flow.findMissingColumns(map, flow.requiredMasterColumns())), '[]');
  assert.strictEqual(map['진행상황'], 41, 'AO열');
  assert.strictEqual(map['잔여일자'], 6, 'F열');
  assert.strictEqual(map['시험종료일'], 19, 'S열 (F열 수식이 보는 열)');
});

test('[D1] 열이 없으면 실행 로그에 남기고, 시험번호 열이 없으면 진행 메일 처리를 멈춤', () => {
  const master = F.makeMaster({ rows: [progressRow()] });
  master.set(1, F.col('1차결함'), '1차 결함');            // 이름이 달라진 경우
  const a = setup({ master, gsThreads: [fakeThread('th1', [F.MAIL.progress1])], llmResponse: llm() });
  a.flow.runProgressCheck();
  assert.ok(a.flow.logs.some(l => l.includes('없는 열: 1차결함')), a.flow.logs.join('\n'));
  assert.strictEqual(a.flow.fetches.length, 1, '다른 열은 그대로 처리');

  const m2 = F.makeMaster({ rows: [progressRow()] });
  m2.set(1, F.col('시험번호'), '번호2');
  const b = setup({ master: m2, gsThreads: [fakeThread('th1', [F.MAIL.progress1])], llmResponse: llm() });
  b.flow.runProgressCheck();
  assert.strictEqual(b.flow.fetches.length, 0);
  assert.ok(b.flow.logs.some(l => l.includes("'시험번호' 열이 없어")));
});

// =========================================================================
// 1단계 (v1.8): 행없음 · 내부 메일 · 테스트 메일 제외 (조용한 건너뛰기 제거)
// =========================================================================
const NO_ROW_REASON = '행없음: 마스터에 TTA-26-09999 행이 없음';
const noRowSheet = () => F.makeSpreadsheet(F.COPY_ID, F.makeMaster({ rows: [progressRow()] }));

test('[행없음] 행 없는 메일: 할 일 1행(시험번호 칸 채움, 상태 신규) + 처리로그 행없음, 확인 큐 0행, LLM 은 부르지 않음', () => {
  const ss = noRowSheet();
  const f = progressRun(ss, { gsThreads: [fakeThread('th9', [F.MAIL.noRow])], llmResponse: llm() });
  assert.strictEqual(f.fetches.length, 0);
  assert.strictEqual(queueRows(ss.getSheetByName('확인 큐')).length, 0, '확인 큐는 적용할 수 없는 행이므로 넣지 않음');
  const t = todoRows(ss.getSheetByName('할 일'));
  assert.strictEqual(t.length, 1);
  assert.strictEqual(t[0].시험번호, 'TTA-26-09999');
  assert.strictEqual(t[0].내용, "마스터에 행 추가: TTA-26-09999 — '[GS] TTA-26-09999 없는회사, 문의' 메일");
  assert.strictEqual(t[0].상태, '신규');
  const lr = logRows(ss.getSheetByName('처리로그'));
  assert.deepStrictEqual(lr.map(r => [r.id, r.결과, r.상태]), [['prog-9', NO_ROW_REASON, '행없음']]);
});

test('[행없음] 이미 행없음인 메일이 또 행이 없으면 할 일·처리로그에 다시 쓰지 않음', () => {
  const ss = noRowSheet();
  const threads = [fakeThread('th9', [F.MAIL.noRow])];
  progressRun(ss, { gsThreads: threads, llmResponse: llm() });
  const f = progressRun(ss, { gsThreads: threads, llmResponse: llm() });
  assert.strictEqual(todoRows(ss.getSheetByName('할 일')).length, 1);
  assert.strictEqual(queueRows(ss.getSheetByName('확인 큐')).length, 0);
  assert.strictEqual(logRows(ss.getSheetByName('처리로그')).length, 1);
  assert.strictEqual(f.fetches.length, 0);
});

test('[행없음] 나중에 행이 생기면 정상 처리하고, 같은 처리로그 행이 행없음 → 완료 로 바뀜', () => {
  const ss = noRowSheet();
  const threads = [fakeThread('th9', [F.MAIL.noRow])];
  progressRun(ss, { gsThreads: threads, llmResponse: llm() });
  // 시험번호 TTA-26-09999 행을 4행에 추가 (사람이 시트에 적은 것)
  const master = ss.getSheetByName('마스터');
  master.set(4, F.col('시험번호'), 'TTA-26-09999');
  master.set(4, F.col('상태'), '진행');
  progressRun(ss, { gsThreads: threads, llmResponse: llm() });
  const lr = logRows(ss.getSheetByName('처리로그'));
  assert.strictEqual(lr.length, 1, '같은 행을 고쳤으므로 로그 행은 하나');
  assert.strictEqual(lr[0].상태, '완료');
  assert.strictEqual(todoRows(ss.getSheetByName('할 일')).length, 1, '할 일 행은 지우지 않음');
  assert.strictEqual(queueRows(ss.getSheetByName('확인 큐')).length, 0);
});

test('[내부] @tta.or.kr 동료 메일은 담당자를 채우지 않고(기업명은 제목에서), LLM 에는 업체 메일로 보냄', () => {
  const { flow, master } = setup({
    master: F.makeMaster({ rows: [progressRow()] }),
    gsThreads: [fakeThread('th1', [Object.assign({}, F.MAIL.progress1, { from: '동료 <colleague@tta.or.kr>' })])],
    llmResponse: llm(),
  });
  flow.runProgressCheck();
  assert.strictEqual(master.get(3, F.col('담당자')), '');
  assert.strictEqual(master.get(3, F.col('기업명')), '가나다소프트');
  // 시스템 프롬프트(systemInstruction) 안에 있으므로 전체 payload 에서 찾습니다
  const payload = flow.fetches.filter(x => x.url.includes('generativelanguage')).pop().options.payload;
  assert.ok(payload.includes('발신자 구분: 업체'), 'callGeminiAPI 에는 isMyEmail 그대로(내부 메일도 업체로)');
});

test('[제외] TTA-26-99001 테스트 메일: LLM·시트 반영 없이 처리로그 제외 한 번, 다음 실행에서는 건너뜀', () => {
  const testMail = { id: 'prog-t1', subject: '[GS] TTA-26-99001 테스트회사, 문의', from: '시험 <test@ganada.example>',
                     date: '2026-11-06T16:00:00+09:00', body: '테스트 메일입니다.\n' };
  const ss = noRowSheet();
  const threads = [fakeThread('th-t', [testMail])];
  const f1 = progressRun(ss, { gsThreads: threads, llmResponse: llm() });
  assert.strictEqual(f1.fetches.length, 0);
  assert.deepStrictEqual(logRows(ss.getSheetByName('처리로그')).map(r => [r.id, r.결과, r.상태]),
                         [['prog-t1', '테스트 메일 제외: TTA-26-99001', '제외']]);
  assert.strictEqual(queueRows(ss.getSheetByName('확인 큐')).length, 0);
  const f2 = progressRun(ss, { gsThreads: threads, llmResponse: llm() });
  assert.strictEqual(f2.fetches.length, 0);
  assert.strictEqual(logRows(ss.getSheetByName('처리로그')).length, 1);
});

// =========================================================================
// 2단계 (v1.9): 시험시작 안내 메일 · 기업명 후보 · runAll
// =========================================================================
const startMail = (id, subject, opts) => Object.assign({
  id, subject, from: '동료 <colleague@tta.or.kr>', date: '2026-11-20T09:00:00+09:00', body: '시험 일정 안내드립니다.\n',
}, opts || {});
// 착수 행 같은 행(시험번호 빈칸) 을 만드는 마스터 (rows 는 makeMaster 의 rows 와 같은 모양)
const masterWith = (rows, extra) => F.makeMaster(Object.assign({ rows }, extra || {}));

test('[v1.9] isTestStartNotice: 시험 시작 안내 + 시험번호만 true, Re:/Fwd: 와 번호 없는 착수 제목은 false', () => {
  const f = loadFlow();
  assert.ok(f.isTestStartNotice('[TTA] TTA-26-00102 ㈜라마바연구소, GS시험 시작 안내'));
  assert.ok(f.isTestStartNotice('[TTA] TTA-26-00105 파하산업 ㈜, R&D 검증 시험 시작 안내'));
  assert.ok(f.isTestStartNotice('[TTA] TTA-26-00106 (주)거너더케어 - V&V 시험 시작 안내'));
  assert.ok(!f.isTestStartNotice('Re: [TTA] TTA-26-00102 ㈜라마바연구소, GS시험 시작 안내'));
  assert.ok(!f.isTestStartNotice('RE: [TTA] TTA-26-00102 ㈜라마바연구소, GS시험 시작 안내'));
  assert.ok(!f.isTestStartNotice('GS 시험 인증 시작 안내'));
  assert.ok(!f.isTestStartNotice('[GS] TTA-26-00001 가나다소프트, 1차 결함리포트 회신'));
});

test('[v1.9] parseCompanyFromStartSubject: 시험번호 뒤 ~ 첫 , 또는 " - " 앞', () => {
  const f = loadFlow();
  assert.strictEqual(f.parseCompanyFromStartSubject('[TTA] TTA-26-00102 ㈜라마바연구소, GS시험 시작 안내', 'TTA-26-00102'), '㈜라마바연구소');
  assert.strictEqual(f.parseCompanyFromStartSubject('[TTA] TTA-26-00105 파하산업 ㈜, R&D 검증 시험 시작 안내', 'TTA-26-00105'), '파하산업 ㈜');
  assert.strictEqual(f.parseCompanyFromStartSubject('[TTA] TTA-26-00106 (주)거너더케어 - V&V 시험 시작 안내', 'TTA-26-00106'), '(주)거너더케어');
});

test('[v1.9] normalizeCompanyName: ㈜·(주)·주식회사·공백·쉼표 제거 + 소문자', () => {
  const f = loadFlow();
  assert.strictEqual(f.normalizeCompanyName('파하산업 ㈜'), f.normalizeCompanyName('파하산업'));
  assert.strictEqual(f.normalizeCompanyName('(주)거너더케어'), f.normalizeCompanyName('거너더케어'));
  assert.strictEqual(f.normalizeCompanyName('( 주 ) Salus, 케어'), 'salus케어');
  assert.strictEqual(f.normalizeCompanyName('주식회사 라마바'), '라마바');
});

test('[v1.9] 착수 행 1개가 기업명과 맞으면 그 행 시험번호 칸에 번호를 채우고 일정 반영 (새 행 없음)', () => {
  const ss = F.makeSpreadsheet(F.COPY_ID, masterWith([{ 기업명: '㈜라마바연구소', 상태: '접수' }]));
  progressRun(ss, { gsThreads: [fakeThread('s1', [startMail('start-1', '[TTA] TTA-26-00102 ㈜라마바연구소, GS시험 시작 안내')])],
                    llmResponse: llm({ 열갱신: [{ 열: '패치', 값: '2026-11-25' }] }) });
  const m = ss.getSheetByName('마스터');
  assert.strictEqual(m.get(3, F.col('시험번호')), 'TTA-26-00102');
  assert.strictEqual(m.get(3, F.col('기업명')), '㈜라마바연구소');
  assert.strictEqual(m.get(3, F.col('패치')), '2026-11-25', '일정 반영');
  assert.strictEqual(m.getLastRow(), 3, '새 행을 만들지 않음');
  assert.deepStrictEqual(logRows(ss.getSheetByName('처리로그')).map(r => [r.id, r.상태]), [['start-1', '완료']]);
});

test('[v1.9] 착수 행이 없으면 새 행: 시험번호·기업명(제목)·년도만, F열 수식 칸은 건드리지 않음', () => {
  const ss = F.makeSpreadsheet(F.COPY_ID, masterWith([], { formulaTo: 978 }));
  progressRun(ss, { gsThreads: [fakeThread('s2', [startMail('start-2', '[TTA] TTA-26-00105 파하산업 ㈜, R&D 검증 시험 시작 안내')])],
                    llmResponse: llm() });
  const m = ss.getSheetByName('마스터');
  assert.strictEqual(m.get(3, F.col('시험번호')), 'TTA-26-00105');
  assert.strictEqual(m.get(3, F.col('기업명')), '파하산업 ㈜');
  assert.strictEqual(m.get(3, F.col('년도')), 2026);
  assert.strictEqual(m.get(3, F.col('잔여일자')), '', '수식 칸은 쓰지 않음');
  assert.strictEqual(m.get(3, F.col('담당자')), '', '다른 칸은 비움');
  assert.strictEqual(m.get(3, F.col('구분')), '');
});

test('[v1.9] 기업명이 맞는 착수 행이 2개면 자동으로 하지 않고 행없음 + 할 일에 후보 행 번호', () => {
  const ss = F.makeSpreadsheet(F.COPY_ID, masterWith([{ 기업명: '㈜라마바연구소', 상태: '접수' }, { 기업명: '라마바연구소', 상태: '접수' }]));
  progressRun(ss, { gsThreads: [fakeThread('s3', [startMail('start-3', '[TTA] TTA-26-00102 ㈜라마바연구소, GS시험 시작 안내')])],
                    llmResponse: llm() });
  const m = ss.getSheetByName('마스터');
  assert.strictEqual(m.get(3, F.col('시험번호')), '');
  assert.strictEqual(m.get(4, F.col('시험번호')), '');
  const t = todoRows(ss.getSheetByName('할 일'));
  assert.strictEqual(t.length, 1);
  assert.ok(t[0].내용.includes('(후보: 3행 ㈜라마바연구소, 4행 라마바연구소)'), t[0].내용);
  assert.deepStrictEqual(logRows(ss.getSheetByName('처리로그')).map(r => r.상태), ['행없음']);
});

test('[v1.9] 시험시작 메일이 아닌 행없음 메일: 기업명이 제목에 든 행을 할 일에 후보로만 표시, 번호는 채우지 않음', () => {
  const rows = [{ 시험번호: 'TTA-26-00777', 상태: '진행', 기업명: '서어저뱅크' }];
  const ss = F.makeSpreadsheet(F.COPY_ID, masterWith(rows));
  const mail = startMail('w-1', '[TTA] TTA-26-00108 서어저뱅크 V&V 자료 송부드립니다.', { from: '서어저 <w@seojeo.example>', body: '자료 보냅니다.\n' });
  progressRun(ss, { gsThreads: [fakeThread('w1', [mail])], llmResponse: llm() });
  const t = todoRows(ss.getSheetByName('할 일'));
  assert.ok(t.length === 1 && t[0].내용.includes('(후보: 3행 서어저뱅크)'), t[0] && t[0].내용);
  assert.strictEqual(ss.getSheetByName('마스터').get(3, F.col('시험번호')), 'TTA-26-00777', '번호를 바꾸지 않음');
});

test('[v1.9] 제목에 기업명이 없으면 후보 없이 행없음 할 일', () => {
  const ss = F.makeSpreadsheet(F.COPY_ID, masterWith([{ 시험번호: 'TTA-26-00777', 상태: '진행', 기업명: '서어저뱅크' }]));
  const mail = startMail('w-2', '[GS] TTA-26-00108 문의드립니다', { from: '누군가 <a@b.example>', body: '문의드립니다.\n' });
  progressRun(ss, { gsThreads: [fakeThread('w2', [mail])], llmResponse: llm() });
  const t = todoRows(ss.getSheetByName('할 일'));
  assert.strictEqual(t.length, 1);
  assert.ok(!t[0].내용.includes('후보'), t[0].내용);
});

test('[v1.9] runAll: 착수 → 확인 큐 결정 반영 → 진행 순서로 한 번씩 (runInitiationCheck·runProgressCheck 도 같은 흐름)', () => {
  const { flow } = setup({ master: F.makeMaster({ rows: [progressRow()] }), gsThreads: [fakeThread('th9', [F.MAIL.noRow])], llmResponse: llm() });
  const order = [];
  ['processInitiationEmails', 'applyQueueDecisions', 'processGSLabelEmails'].forEach(n => {
    const orig = flow[n];
    flow[n] = (...a) => { order.push(n); return orig(...a); };
  });
  flow.runAll();
  assert.deepStrictEqual(order, ['processInitiationEmails', 'applyQueueDecisions', 'processGSLabelEmails']);
  order.length = 0;
  flow.runProgressCheck();
  assert.deepStrictEqual(order, ['processInitiationEmails', 'applyQueueDecisions', 'processGSLabelEmails']);
});

test('[v1.9] 같은 실행: 착수 메일로 처리한 메일은 GS 라벨 쪽에서 다시 처리하지 않음 (처리로그 상태 공유)', () => {
  const { flow, ss } = setup({
    master: F.makeMaster({ rows: [] }),
    initThreads: [fakeThread('i1', [F.MAIL.init1])],
    gsThreads: [fakeThread('i1', [F.MAIL.init1])],
    llmResponse: llm(),
  });
  flow.runAll();
  assert.strictEqual(logRows(ss.getSheetByName('처리로그')).filter(r => r.id === 'init-1').length, 1);
  assert.strictEqual(todoRows(ss.getSheetByName('할 일')).length, 0);
  assert.strictEqual(flow.fetches.length, 0);
});

// =========================================================================
// 4단계: SHEET_CONTRACT.md 의 탭 표가 코드의 머리글·허용값과 맞는지
// =========================================================================
const CONTRACT = require('fs').readFileSync(require('path').join(__dirname, '..', 'SHEET_CONTRACT.md'), 'utf8');
// '## N. `탭`' 절 안의 '| A | `이름` |' 행 → 이름 목록
function contractColumns(tab) {
  const sections = CONTRACT.split(/\n(?=## )/);
  const sec = sections.find(s => s.startsWith(`## `) && s.split('\n')[0].includes('`' + tab + '`'));
  assert.ok(sec, `SHEET_CONTRACT.md 에 '${tab}' 절이 없음`);
  return sec.split('\n').map(l => l.match(/^\| ([A-Z]{1,2}) \| `([^`]+)` \|/)).filter(Boolean).map(m => m[2]);
}

test('[계약] 확인 큐·할 일·처리로그·시뮬레이션 열 목록이 코드와 같음', () => {
  const { flow } = setup({});
  assert.strictEqual(JSON.stringify(contractColumns('확인 큐')), JSON.stringify(flow.QUEUE_HEADERS));
  assert.strictEqual(JSON.stringify(contractColumns('할 일')), JSON.stringify(flow.TODO_HEADERS));
  assert.strictEqual(JSON.stringify(contractColumns('처리로그')), JSON.stringify(flow.LOG_HEADERS));
  assert.strictEqual(JSON.stringify(contractColumns('시뮬레이션')), JSON.stringify(flow.SIM_HEADERS));
});

test('[계약] 마스터 A~AO 키가 실제 헤더와 같고, Flow 가 쓰는 열은 쓰는 쪽에 Flow 로 적혀 있음', () => {
  const { flow } = setup({});
  assert.strictEqual(JSON.stringify(contractColumns('마스터')), JSON.stringify(F.MASTER_HEADERS.map(h => flow.normalizeHeader(h))));
  const sec = CONTRACT.split(/\n(?=## )/).find(s => s.split('\n')[0].includes('`마스터`'));
  const writers = {};
  sec.split('\n').forEach(l => { const m = l.match(/^\| [A-Z]{1,2} \| `([^`]+)` \| ([^|]+) \|/); if (m) writers[m[1]] = m[2]; });
  flow.requiredMasterColumns().filter(c => c !== '시험번호').forEach(c => assert.ok(/Flow/.test(writers[c] || ''), `${c}: ${writers[c]}`));
});

test('[계약] 허용값·LLM 허용 열이 문서에 그대로 적혀 있음', () => {
  const { flow } = setup({});
  const inline = list => list.map(v => '`' + v + '`').join('·');
  assert.ok(CONTRACT.includes(inline(flow.QUEUE_DECISIONS)), '확인 큐 처리 값');
  assert.ok(CONTRACT.includes(inline(flow.TODO_STATUSES)), '할 일 상태 값');
  assert.ok(CONTRACT.includes(inline(flow.VALID_STATUSES)), '마스터 상태 값');
  assert.ok(CONTRACT.includes(inline(Object.values(flow.LOG_STATUS))), '처리로그 상태 값');
  assert.ok(CONTRACT.includes(inline(flow.ALLOWED_COLUMNS)), 'LLM 허용 열');
  [flow.CONFIG.MASTER_SHEET_NAME, flow.CONFIG.LOG_SHEET_NAME, flow.CONFIG.QUEUE_SHEET_NAME,
   flow.CONFIG.TODO_SHEET_NAME, flow.CONFIG.SIM_SHEET_NAME].forEach(n => assert.ok(CONTRACT.includes('| `' + n + '` |'), `탭 목록에 ${n}`));
});

test('[계약] contract.json 이 코드와 같음', () => {
  const { buildContract, serializeContract, OUT_PATH } = require('./export-contract');
  const expected = serializeContract(buildContract());
  // 줄바꿈만 다른 경우(Windows autocrlf 로 받은 CRLF 파일)는 같은 것으로 봅니다
  const actual = require('fs').readFileSync(OUT_PATH, 'utf8').replace(/\r\n/g, '\n');
  assert.ok(actual === expected, 'contract.json 이 코드와 다릅니다. node Flow/tests/export-contract.js 로 다시 만드세요');
});

// =========================================================================
// 3단계 v2.0: 일정을 문장에서 읽기 · 누락 알림 · 접속 정보 가림
// =========================================================================
const SCHED_0101 = { 시험시작일: '2026-12-16', '1차결함': '2026-12-22', '2차결함': '2026-12-28', 패치: '2026-12-30', 시험종료일: '2027-01-05' };
const readSchedule = (body, over) => {
  const m = Object.assign({}, F.REAL_MAIL.notice0101, over);
  const r = loadFlow().parseScheduleDates(body === undefined ? m.body : body, new Date(m.date), m.subject);
  return JSON.parse(JSON.stringify(r));
};
const datesOf = r => Object.assign({}, ...r.dates.map(d => ({ [d.colName]: d.value })));
const row0101 = over => Object.assign({ 시험번호: 'TTA-26-00101', 상태: '진행', 시험시작일: F.kstDate('2026-12-16') }, over || {});
const run0101 = ({ body, llmResponse, row, from, subject }) => {
  const mail = Object.assign({}, F.REAL_MAIL.notice0101, body === undefined ? {} : { body }, from ? { from } : {}, subject ? { subject } : {});
  const s = setup({ master: F.makeMaster({ rows: [row0101(row)] }), gsThreads: [fakeThread('th', [mail])], llmResponse: llmResponse || llm() });
  s.flow.runAll();
  s.at = name => { const v = s.master.get(3, F.col(name)); return v ? s.flow.normalizeYmd(v) : ''; };
  s.todos = () => todoRows(s.ss.getSheetByName('할 일'));
  s.queues = () => queueRows(s.ss.getSheetByName('확인 큐'));
  return s;
};

test('[v2.0] 실제 일정 안내 2건: 5개 날짜를 모두 읽고, 12월 메일의 01/05 는 다음 해', () => {
  assert.deepStrictEqual(datesOf(readSchedule()), SCHED_0101);
  const m = F.REAL_MAIL.notice0102;
  assert.deepStrictEqual(datesOf(readSchedule(m.body, m)),
    { 시험시작일: '2026-12-04', '1차결함': '2026-12-14', '2차결함': '2026-12-17', 패치: '2026-12-22', 시험종료일: '2026-12-28' });
});

test('[v2.0] 띄어쓰기·전각·기호·순서·오타가 달라도 같은 날짜로 읽음', () => {
  const variants = {
    '띄어쓰기 섞임': '12 / 16 ( 수 ) ~ 01/ 05(화)  13 WD 동안\n-12/22 (화):1 차 결함 리포트발송\n - 12/28(월)  :  2차결함리포트 발송\n-12 /30(수):패 치',
    '전각 문자': '１２／１６（수）～０１／０５（화）　１３ＷＤ 동안\n・１２／２２（화）：１차 결함리포트 발송\n・１２／２８（월）：２차 결함리포트 발송\n・１２／３０（수）：패치',
    '월·일 표기': '시험 기간: 12월 16일(수) ~ 1월 5일(화)\n1) 12월 22일 : 1차 결함리포트\n2) 12월 28일 : 2차 결함리포트\n3) 12월 30일 : 패치',
    '항목이 앞': '12/16~1/5 (13WD)\n1차 결함리포트 발송 - 12/22(화)\n2차 결함리포트 발송 - 12/28(월)\n패치 - 12/30(수)',
    '번호 목록에 붙은 날짜': '12/16(수)-01/05(화) 13WD\n1.12/22(화) 1차 결함리포트\n2.12/28(월) 2차 결함리포트\n3.12/30(수) 패치',
    '점 표기 + 요일': '12.16(수)~1.5(화) 13WD\n12.22(화) 1차 결함리포트\n12.28(월) 2차 결함리포트\n12.30(수) 패치',
    '년도 있음': '2026-12-16 ~ 2027-01-05 13WD\n2026.12.22 1차 결함리포트\n2026.12.28 2차 결함리포트\n2026.12.30 패치',
    "오타 '결합리포트'·보이지 않는 글자": '12/16(수)~01/05(화) 13WD\n\u200B12/22(화) : 1차 결합리포트 발송\n12/28(월) : 2차 결\u00AD함리포트 발송\n12/30(수) : 패치',
  };
  variants['띄어쓰기만 있고 기호 없음'] = '12/16~1/5 13WD\n12/22 1차 결함리포트\n12/28 2차 결함리포트\n12/30 패치';
  variants['숫자 사이가 벌어짐'] = '1 2/16(수)~0 1/0 5(화) 13WD\n12/2 2(화) : 1차 결함리포트\n12/ 2 8 (월) : 2 차 결함리포트\n1 2/3 0(수) : 패치';
  variants['한 줄에 쉼표로'] = '12/16(수)부터 ~ 01/05(화)까지 13WD 동안\n12/22(화) : 1차 결함리포트 발송, 12/28(월) : 2차 결함리포트 발송, 12/30(수) : 패치';
  Object.keys(variants).forEach(k => assert.deepStrictEqual(datesOf(readSchedule(variants[k])), SCHED_0101, k));
});

test('[v2.0] 애매한 줄은 추측하지 않음: 날짜 2개, 회신 기한, 버전 번호, 한 줄짜리', () => {
  const r = readSchedule('12/16(수)~01/05(화) 13WD\n1차 결함리포트 12/22 → 12/24 로 변경\n2차 결함리포트 회신은 12/29까지 부탁드립니다\n패치 버전 1.2 설치');
  assert.deepStrictEqual(datesOf(r), { 시험시작일: '2026-12-16', 시험종료일: '2027-01-05' });
  assert.strictEqual(r.lines.length, 3, '날짜가 있는 줄은 누락 검사용으로 남김');
  assert.deepStrictEqual(datesOf(readSchedule('패치는 12/30(수)에 진행합니다', { subject: 'Re: 문의' })), {});
});

test('[v2.0] 건수·버전·시험과 무관한 기간은 일정으로 읽지 않음', () => {
  const r = readSchedule('패치 v1.12/30\n1차 결함 3/4건 조치\n2차 결함 1/2건\n데이터 11/10~11/17 확인', { subject: 'Re: 문의' });
  assert.deepStrictEqual([r.notice, r.dates.length, r.lines.length], [false, 0, 0]);
});

test('[v2.0] 표처럼 항목과 날짜가 다른 줄이면 확정하지 않고, Gemini 도 못 읽으면 할 일로 알림', () => {
  const body = '12/16(수)~01/05(화) 13WD\n1차 결함리포트\n12/22(화)\n패치\n12/30(수)';
  assert.deepStrictEqual(datesOf(readSchedule(body)), { 시험시작일: '2026-12-16', 시험종료일: '2027-01-05' });
  const missed = run0101({ body });
  assert.ok(missed.todos()[0].내용.includes('1차 결함리포트 12/22') && missed.todos()[0].내용.includes('패치 12/30'), missed.todos()[0].내용);
  const read = run0101({ body, llmResponse: llm({ 열갱신: [{ 열: '1차결함', 값: '2026-12-22' }, { 열: '패치', 값: '2026-12-30' }] }) });
  assert.strictEqual(read.at('1차결함'), '2026-12-22');
  assert.strictEqual(read.todos().length, 0);
});

test('[v2.0] 요일이 틀리거나 같은 항목에 날짜가 둘이면 확정하지 않고 suspects', () => {
  const r = readSchedule('12/16(수)~01/05(화) 13WD\n12/22(목) : 1차 결함리포트\n12/28(월) : 2차 결함리포트\n12/29(화) : 2차 결함리포트');
  assert.deepStrictEqual(r.suspects.map(s => s.colName), ['1차결함', '2차결함']);
  assert.ok(r.suspects[0].reason.includes('요일') && r.suspects[1].reason.includes('2026-12-28, 2026-12-29'));
});

test('[v2.0] 가나다조경 재현: Gemini 가 일정을 하나도 안 내도 4개가 시트에 들어가고 로그에 개수를 남김', () => {
  const s = run0101({});
  Object.keys(SCHED_0101).forEach(k => assert.strictEqual(s.at(k), SCHED_0101[k], k));
  assert.strictEqual(s.log.get(2, 3), 'LLM: 시트 반영 완료 — 일정 4개 반영, 1개는 이미 같음 (TTA-26-00101)');
  assert.strictEqual(s.todos().length, 0);
});

test('[v2.1] 일정 묶음에서 요일까지 맞은 날짜는 Gemini 가 다른 날짜를 내도 그대로 반영', () => {
  const s = run0101({ llmResponse: llm({ 열갱신: [{ 열: '패치', 값: '2026-12-31' }] }) });
  assert.strictEqual(s.at('패치'), '2026-12-30');
  assert.strictEqual(s.queues().length, 0);
});

test('[v2.0] 요일이 없는 날짜는 Gemini 가 낸 날짜와 다르면 그 열만 확인 큐', () => {
  const s = run0101({ body: F.REAL_MAIL.notice0101.body.replace('12/30(수)', '12/30'), llmResponse: llm({ 열갱신: [{ 열: '패치', 값: '2026-12-31' }, { 열: '1차결함', 값: '2026-12-22' }] }) });
  assert.strictEqual(s.at('패치'), '');
  assert.strictEqual(s.at('1차결함'), '2026-12-22');
  const q = s.queues();
  assert.deepStrictEqual(q.map(r => [r.열, r.제안값, r.사유]), [['패치', '2026-12-30', '메일 문장은 2026-12-30, Gemini 는 2026-12-31']]);
});

test('[v2.0] 시트에 다른 날짜가 있으면 덮어쓰지 않고 확인 큐 (일정 변경)', () => {
  const s = run0101({ row: { 패치: F.kstDate('2026-12-29') } });
  assert.strictEqual(s.at('패치'), '2026-12-29');
  assert.ok(s.queues().some(r => r.열 === '패치' && r.사유.includes('덮어쓰기 충돌')));
});

test('[v2.0] 확신도 낮음이어도 문장에서 읽은 일정은 반영, 메일 확인 할 일은 만들지 않음', () => {
  const s = run0101({ llmResponse: llm({ 확신도: '낮음', 불확실한이유: '모호함' }) });
  assert.strictEqual(s.at('시험종료일'), '2027-01-05');
  assert.strictEqual(s.todos().length, 0);
  assert.ok(s.log.get(2, 3).includes('일정 4개 반영'), s.log.get(2, 3));
});

test('[v2.0] Gemini 가 503 이어도 일정은 바로 반영하고 재시도대기, 다시 돌아도 중복 없음', () => {
  const s = run0101({ llmResponse: { __status: 503 } });
  assert.strictEqual(s.log.get(2, 4), '재시도대기', s.log.get(2, 3));
  assert.strictEqual(s.at('패치'), '2026-12-30');
  s.flow.runAll();
  s.flow.runAll();
  assert.strictEqual(s.log.get(2, 4), '포기');
  assert.strictEqual(s.queues().length + s.todos().length, 0);
});

test('[v2.0] 규칙도 Gemini 도 못 읽은 일정 줄은 할 일에 그 줄을 남김', () => {
  const s = run0101({ body: '12/16(수)~01/05(화) 13WD 동안\n- 12/22, 12/23 중 하루 : 1차 결함리포트 발송\n- 12/30(수) : 패치' });
  assert.strictEqual(s.at('1차결함'), '');
  assert.strictEqual(s.at('패치'), '2026-12-30');
  const t = s.todos();
  assert.strictEqual(t.length, 1);
  assert.ok(t[0].내용.startsWith('일정 확인:') && t[0].내용.includes('12/23 중 하루'), t[0].내용);
  assert.ok(s.log.get(2, 3).includes('못 읽은 일정 1건'), s.log.get(2, 3));
});

test('[v2.0] 제목은 일정 안내인데 날짜를 하나도 못 읽으면 할 일로 알림', () => {
  const s = run0101({ body: '일정은 첨부한 표를 참고해 주시기 바랍니다.' });
  assert.strictEqual(s.todos().length, 1);
  assert.ok(s.todos()[0].내용.startsWith('일정 확인:'));
});

test('[v2.0] 업체가 보낸 일정은 바로 반영하지 않고 누락 검사에만 씀', () => {
  const s = run0101({ from: '김고객 <customer1@vendor1.example>', subject: 'Re: [TTA] TTA-26-00101 가나다조경 주식회사, GS시험 일정 안내' });
  assert.strictEqual(s.at('패치'), '');
  assert.ok(s.todos().some(t => t.내용.startsWith('일정 확인:')));
});

test('[v2.0] 시험 시작 안내 문장: "12월 15일(화)부터 총 13일 동안" → 시험시작일', () => {
  const r = readSchedule('귀사가 신청하신 GS시험이 12월 15일(화)부터 총 13일 동안 진행될 예정입니다.', { date: '2026-11-24T09:30:00+09:00' });
  assert.deepStrictEqual(datesOf(r), { 시험시작일: '2026-12-15' });
});

test('[v2.0] 접속 정보 가림: 비밀번호·계정·코드·링크 토큰을 지우고 일정은 남김', () => {
  const flow = loadFlow();
  const secrets = ['Fake1!aa', 'Fake2#bb', 'Fake3$cc', 'fakeuser', 'LIC-FAKE-0001', 'tok3nvalue', 'Fake4%dd', 'Fake5&ee'];
  const body = ['서버 id : root / fakeuser', '서버 pw : Fake1!aa', '임시 계정 비밀번호 Fake2#bb', '<접속 계정: ID fakeuser / PW Fake3$cc>',
    '회원가입 시험용 라이선스 코드 LIC-FAKE-0001', '시험 URL https://test.example/?share=tok3nvalue', '비밀번호:', 'Fake4%dd', 'ID/PW: fakeuser / Fake5&ee',
    '- 12/30(수) : 패치', '비밀번호 변경 부탁드립니다.', '계정 정보는 12/4까지 전달 부탁드립니다.'].join('\r\n');
  const masked = flow.maskSensitiveData(body);
  secrets.forEach(s => assert.ok(!masked.includes(s), `${s} 가 남음:\n${masked}`));
  ['- 12/30(수) : 패치', '비밀번호 변경 부탁드립니다.', '계정 정보는 12/4까지 전달', 'https://test.example/'].forEach(s => assert.ok(masked.includes(s), `${s} 가 없어짐:\n${masked}`));
});

test('[v2.0] 담당자: 이스케이프된 따옴표 이름의 \\ 를 지움', () => {
  const r = loadFlow().parseBasicInfo('RE: [TTA] TTA-26-00107 ㈜러머버아이티, 회신', '"\\"김담당\\"" <a@x.example>', '김담당 책임', 'TTA-26-00107');
  assert.strictEqual(r['담당자'], '김담당 책임\na@x.example');
});

// =========================================================================
// 3단계 v2.1: 단계별 메일(일정 → 1차 → 2차 → 패치)로 바뀌는 일정. 실제 메일 형식
// =========================================================================
// 같은 시트에 메일을 한 통씩(또는 여러 통) 차례로 받는 상황. 시트·처리로그·일정이력이 이어집니다
const flowOf = (testNumber, row) => {
  const master = F.makeMaster({ rows: [Object.assign({ 시험번호: testNumber, 상태: '진행' }, row || {})] });
  const ss = F.makeSpreadsheet(F.COPY_ID, master);
  const o = { ss, master, reply: llm(), all: [] };
  o.receive = (...mails) => {
    o.all = mails.map(m => fakeThread('th-' + m.id, [m])).concat(o.all);   // GS 라벨은 최근 스레드가 먼저
    o.flow = loadFlow({ props: { GEMINI_API_KEY: 'k', SPREADSHEET_ID: F.COPY_ID }, spreadsheets: { [F.COPY_ID]: ss }, gsThreads: o.all, llmResponse: o.reply });
    o.flow.runAll();
    return o;
  };
  o.dates = () => Object.fromEntries(['시험시작일', '1차결함', '2차결함', '3차결함', '패치', '시험종료일']
    .map(c => [c, master.get(3, F.col(c))]).filter(([, v]) => v).map(([c, v]) => [c, o.flow.normalizeYmd(v)]));
  o.type = (c, v) => master.set(3, F.col(c), F.kstDate(v));
  o.queues = () => queueRows(ss.getSheetByName('확인 큐'));
  o.todos = () => todoRows(ss.getSheetByName('할 일')).map(t => t.내용);
  o.history = () => ss.getSheetByName('일정이력').data.slice(1).filter(r => r[1]).map(r => ({ 열: r[2], 이전: r[3], 새: r[4], 구분: r[5] }));
  o.log = id => logRows(ss.getSheetByName('처리로그')).filter(r => r.id === id).pop();
  return o;
};
const M = F.REAL_MAIL;
const later = (mail, id, date, from, to) => Object.assign({}, mail, { id, date, body: mail.body.replace(from, to) });

test('[v2.1] 00101 실제 흐름: 시작 → 일정 → 1차 송부. 시작일 변경 반영, 방화벽 문장의 12/23 은 패치로 읽지 않음', () => {
  const o = flowOf('TTA-26-00101').receive(M.start0101);
  assert.deepStrictEqual(o.dates(), { 시험시작일: '2026-12-15' });
  o.receive(M.notice0101);
  assert.deepStrictEqual(o.dates(), SCHED_0101, '시작일 12/15 → 12/16');
  o.receive(M.first0101);
  assert.deepStrictEqual(o.dates(), SCHED_0101);
  assert.deepStrictEqual([o.queues().length, o.todos().length], [0, 0]);
  assert.ok(o.history().some(h => h.열 === '1차결함' && h.구분 === '발송' && h.새 === '2026-12-22'));
});

test('[v2.1] 1차 메일에서 2차·패치가 바뀌면 시트를 새 예정으로 바꾸고 이전 값을 이력에 남김', () => {
  const o = flowOf('TTA-26-00101').receive(M.notice0101);
  const moved = Object.assign({}, M.first0101, { date: '2026-12-23T16:00:00+09:00',
    body: M.first0101.body.replace('12/28(월)', '12/29(화)').replace('12/30(수)', '12/31(목)') });
  o.receive(moved);
  assert.deepStrictEqual(o.dates(), Object.assign({}, SCHED_0101, { '1차결함': '2026-12-23', '2차결함': '2026-12-29', 패치: '2026-12-31' }));
  assert.strictEqual(o.queues().length, 0);
  assert.ok(o.history().some(h => h.열 === '패치' && h.이전 === '2026-12-30' && h.새 === '2026-12-31'));
});

test('[v2.1] 2차 메일처럼 패치 한 줄만 있어도 읽음', () => {
  const r = readSchedule(M.second0103.body, M.second0103);
  assert.deepStrictEqual(datesOf(r), { '2차결함': '2026-11-25', 패치: '2026-11-30' });
});

test('[v2.1] 00102 실제 흐름: "12/22 또는 12/23" 은 시트를 두고 할 일로, 업체가 고른 날은 확인 큐로', () => {
  const o = flowOf('TTA-26-00102').receive(M.notice0102).receive(M.first0102).receive(M.second0102);
  assert.strictEqual(o.dates().패치, '2026-12-22', '정해지기 전에는 그대로');
  assert.strictEqual(o.dates()['2차결함'], '2026-12-18', '예정 12/17 → 실제 발송일');
  assert.deepStrictEqual(o.todos(), [`패치 날짜 확정 필요: 2026-12-22 또는 2026-12-23 — '${M.second0102.subject}' 메일`]);
  o.reply = llm({ 열갱신: [{ 열: '패치', 값: '2026-12-23' }] });
  o.receive(M.patchReply0102);
  assert.deepStrictEqual(o.queues().map(q => [q.열, q.제안값]), [['패치', '2026-12-23']]);
});

test('[v2.1] 업체의 패치일 회신을 Gemini 가 놓치면 할 일로 알림', () => {
  const o = flowOf('TTA-26-00102').receive(M.notice0102).receive(M.patchReply0102);
  assert.ok(o.todos().some(t => t.startsWith('일정 확인:') && t.includes('12월 23일')), o.todos().join());
});

test('[v2.1] 00103 실제 흐름: 3차까지 있는 일정, 같은 회차를 두 번 보내면 처음 발송일을 지키고 확인 큐', () => {
  const o = flowOf('TTA-26-00103').receive(M.first0103);
  assert.deepStrictEqual(o.dates(), { '1차결함': '2026-11-24', '2차결함': '2026-11-25', '3차결함': '2026-11-26', 패치: '2026-11-30' });
  o.receive(M.second0103).receive(M.again0103);
  assert.strictEqual(o.dates()['2차결함'], '2026-11-25');
  assert.deepStrictEqual(o.queues().map(q => [q.열, q.제안값]), [['2차결함', '2026-11-26']]);
});

test('[v2.1] 00104 실제 흐름: Re: 메일로 알린 일정 변경도 반영', () => {
  const o = flowOf('TTA-26-00104').receive(M.first0104).receive(M.changed0104);
  assert.deepStrictEqual(o.dates(), { '1차결함': '2026-10-07', '2차결함': '2026-10-16', 패치: '2026-10-23' });
  assert.ok(o.todos()[0].startsWith('2차결함 날짜 확정 필요: 2026-10-19 또는 2026-10-20'));
});

test('[v2.1] 다른 시험원 형식: "결함리포트 발송: (1차) 4/13(월), (2차) 4/16(목)", 패치 가능 기간은 확정하지 않음', () => {
  const r = readSchedule(M.april.body, M.april);
  assert.deepStrictEqual(datesOf(r), { 시험시작일: '2026-04-08', '1차결함': '2026-04-13', '2차결함': '2026-04-16', 시험종료일: '2026-04-24' });
  assert.ok(r.lines.some(l => l.text.includes('패치 가능 기간')));
});

test('[v2.1] 여러 통을 한 번에, 최근 메일부터 읽어도 결과가 같음 (옛 메일이 새 일정을 되돌리지 않음)', () => {
  const moved = later(M.first0101, 'real-0101-1b', '2026-12-22T16:37:00+09:00', '12/30(수)', '12/31(목)');
  const oneByOne = flowOf('TTA-26-00101').receive(M.start0101).receive(M.notice0101).receive(moved);
  const atOnce = flowOf('TTA-26-00101').receive(moved, M.notice0101, M.start0101);
  assert.strictEqual(oneByOne.dates().패치, '2026-12-31');
  assert.deepStrictEqual(atOnce.dates(), oneByOne.dates());
  assert.strictEqual(atOnce.queues().length, 0);
});

test('[v2.1] 사람이 고친 값은 덮어쓰지 않고 확인 큐. 적용하면 그다음 변경은 바로 반영', () => {
  const o = flowOf('TTA-26-00101').receive(M.notice0101);
  o.type('패치', '2027-01-04');
  o.receive(M.first0101);
  assert.strictEqual(o.dates().패치, '2027-01-04');
  const q = o.queues();
  assert.deepStrictEqual(q.map(r => [r.열, r.제안값]), [['패치', '2026-12-30']]);
  assert.ok(q[0].사유.includes('사람이 고친 값'), q[0].사유);
  o.ss.getSheetByName('확인 큐').set(2, 11, '적용');
  const second = { id: 's2', subject: '[TTA] TTA-26-00101 가나다조경 주식회사, 2차 결함리포트 송부', from: M.first0101.from, date: '2026-12-28T17:00:00+09:00',
    body: '2차 결함리포트를 송부드립니다.\n[시험일정(예정)]\n- 12/31(목) : 패치\n- 이후~ : 회귀 시험' };
  o.receive(second);
  assert.strictEqual(o.dates().패치, '2026-12-31');
  assert.strictEqual(o.queues().length, 1, '새 확인 큐 없음');
});

test('[v2.1] 손으로 미리 적은 값이 메일과 같으면 그 뒤 변경도 바로 반영', () => {
  const o = flowOf('TTA-26-00101', { 패치: F.kstDate('2026-12-30') }).receive(M.notice0101);
  o.receive(later(M.first0101, 'x1', M.first0101.date, '12/30(수)', '12/31(목)'));
  assert.strictEqual(o.dates().패치, '2026-12-31');
});

test('[v2.1] 전달(Fwd) 메일에 든 옛 일정은 시트를 바꾸지 않음', () => {
  const o = flowOf('TTA-26-00101').receive(M.notice0101);
  const fwd = { id: 'fwd', subject: 'Fwd: [TTA] TTA-26-00101 가나다조경 주식회사, 1차 결함리포트 송부', from: M.first0101.from, date: '2026-12-24T10:00:00+09:00',
    body: '참고 바랍니다.\n\n---------- Forwarded message ---------\n' + M.first0101.body.replace('12/30(수)', '12/29(화)') };
  o.receive(fwd);
  assert.deepStrictEqual(o.dates(), SCHED_0101);
});

test('[v2.1] 회신의 인용문에 든 옛 일정은 읽지 않음', () => {
  const o = flowOf('TTA-26-00101').receive(M.notice0101);
  o.receive({ id: 're', subject: 'Re: [TTA] TTA-26-00101 가나다조경 주식회사, GS시험 일정 안내', from: M.first0101.from, date: '2026-12-24T10:00:00+09:00',
    body: '확인했습니다. 감사합니다.\n\n2026년 12월 18일 (금) 오전 9:00, 업체 <a@b.example>님이 작성:\n> [시험일정(예정)]\n> - 12/29(화) : 패치' });
  assert.deepStrictEqual(o.dates(), SCHED_0101);
});

test('[v2.1] 제목과 본문의 회차가 다르면 확인 큐', () => {
  const r = readSchedule('귀사의 제품에 대한 2차 결함리포트를 송부드립니다.', { subject: '[TTA] 결함리포트 송부 - 3차', date: '2026-07-15T10:00:00+09:00' });
  assert.deepStrictEqual(r.suspects.map(s => [s.colName, s.value]), [['3차결함', '2026-07-15']]);
});

test('[v2.1] DRY_RUN 이면 일정이력 탭을 만들지도 쓰지도 않음', () => {
  const { ss } = setup({ dry: true, master: F.makeMaster({ rows: [row0101()] }), gsThreads: [fakeThread('t', [M.notice0101])], llmResponse: llm() });
  const flow = loadFlow({ props: { GEMINI_API_KEY: 'k', SPREADSHEET_ID: F.COPY_ID, DRY_RUN: 'true' }, spreadsheets: { [F.COPY_ID]: ss }, gsThreads: [fakeThread('t', [M.notice0101])], llmResponse: llm() });
  flow.runAll();
  assert.strictEqual(ss.getSheetByName('일정이력'), null);
  assert.ok(simObjs(ss).some(r => r.탭 === '일정이력'));
});

// =========================================================================
// v2.2: 일정 말고 다른 칸, 할 일 기한
// =========================================================================
const FULL = F.REAL_MAIL.full;
// 착수 → 시작 안내 → 일정 안내 → 업체 회신 → 1차 송부. o.row() = 3행에서 값이 있는 칸 전부
const fullFlow = (rows) => {
  const master = F.makeMaster({ rows: rows || [] }), ss = F.makeSpreadsheet(F.COPY_ID, master);
  const o = { ss, master, init: [], gs: [], reply: llm({ 요약: null }) };
  o.run = () => {
    o.flow = loadFlow({ props: { GEMINI_API_KEY: 'k', SPREADSHEET_ID: F.COPY_ID }, spreadsheets: { [F.COPY_ID]: ss }, initThreads: o.init, gsThreads: o.gs, llmResponse: o.reply });
    o.flow.runAll();
    return o;
  };
  o.start = m => { o.init.push(fakeThread('i', [m])); return o.run(); };
  o.receive = (m, todos) => { o.reply = llm({ 요약: null, 할일: todos || [] }); o.gs.unshift(fakeThread('t-' + m.id, [m])); return o.run(); };
  o.row = r => Object.fromEntries(F.MASTER_HEADERS.map((h, i) => [h.split('(')[0].trim(), master.get(r || 3, i + 1)]).filter(([, v]) => v !== '')
    .map(([k, v]) => [k, o.flow.normalizeYmd(v) || String(v)]));
  o.todos = () => (ss.getSheetByName('할 일').data.slice(1)).map(t => [t[2], o.flow.normalizeYmd(t[3]) || '', t[6]].join('|'));
  o.queues = () => queueRows(ss.getSheetByName('확인 큐'));
  return o;
};

test('[v2.2] 착수부터 1차 송부까지: 마스터 행의 모든 칸이 메일과 같고, 확인 큐·다른 행은 없음', () => {
  const o = fullFlow().start(FULL.init);
  assert.deepStrictEqual(o.row(), { 상태: '접수', 상담자: '박상담', 시험원: '이시험\n김시험', WD: '10', 시험시작일: '2026-12-01', 시험종료일: '2026-12-14', 제품명: '모바일 알림 시스템 v1.0' });
  o.receive(FULL.start);
  assert.deepStrictEqual(o.row(), { 상태: '접수', 상담자: '박상담', 시험원: '이시험\n정시험\n김시험', WD: '10', 시험시작일: '2026-12-01', 시험종료일: '2026-12-14', 제품명: '모바일 알림 시스템 v1.0',
    년도: '2026', 시험번호: 'TTA-26-00109', 기업명: '㈜하늘바다소프트' });
  o.receive(FULL.notice).receive(FULL.reply).receive(FULL.first);
  assert.deepStrictEqual(o.row(), { 상태: '접수', 상담자: '박상담', 시험원: '이시험\n정시험\n김시험', WD: '11', 시험시작일: '2026-12-02', 시험종료일: '2026-12-16', 제품명: '모바일 알림 시스템 v1.0',
    년도: '2026', 시험번호: 'TTA-26-00109', 기업명: '㈜하늘바다소프트', 시험안내일: '2026-12-01', 담당자: '홍길동\nskysea@naver.example\n***-****-****',
    '1차결함': '2026-12-03', '2차결함': '2026-12-09', 패치: '2026-12-11' });
  assert.deepStrictEqual(o.row(4), {});
  assert.strictEqual(o.queues().length, 0);
});

test('[v2.2] 시험안내일은 처음 "GS시험 일정 안내" 를 보낸 날. 회신·패치 일정 안내·착수·시작 안내로는 정하지 않음', () => {
  const flow = loadFlow(), d = new Date('2026-12-17T16:29:00+09:00');
  const at = s => flow.parseMasterFacts('본문', d, s)['시험안내일'];
  assert.strictEqual(at('[TTA] TTA-26-00101 가나다, GS시험 일정 안내'), '2026-12-17');
  assert.strictEqual(at('[TTA] TTA-26-00101 가나다 GS시험 일정 안내'), '2026-12-17');
  ['Re: [TTA] TTA-26-00101 가나다, GS시험 일정 안내', 'Fwd: [TTA] TTA-26-00101 가나다, GS시험 일정 안내', '[TTA] TTA-26-00101 가나다, 패치 일정 안내',
    '[TTA] TTA-26-00101 가나다, GS시험 시작 안내', '[TTA] GS 시험 인증 시작 안내'].forEach(s => assert.strictEqual(at(s), undefined, s));
  const o = fullFlow().receive(FULL.start).receive(FULL.notice);
  o.receive(Object.assign({}, FULL.notice, { id: 'again', date: '2026-12-05T10:00:00+09:00' }));
  assert.strictEqual(o.row()['시험안내일'], '2026-12-01');
});

test('[v2.2] 사람이 넣은 WD·시험원·제품명·담당자는 덮어쓰지 않고, 다르면 할 일로 알림', () => {
  const o = fullFlow([{ 시험번호: 'TTA-26-00109', 상태: '진행', 기업명: '하늘바다', WD: 99, 시험원: '최사람', 제품명: '사람이 적은 제품', 담당자: '사람이 적은 담당자', 시험안내일: F.kstDate('2026-11-30') }]);
  o.receive(FULL.start).receive(FULL.notice).receive(FULL.reply);
  const r = o.row();
  assert.deepStrictEqual([r.기업명, r.WD, r.시험원, r.제품명, r.담당자, r.시험안내일], ['하늘바다', '99', '최사람', '사람이 적은 제품', '사람이 적은 담당자', '2026-11-30']);
  assert.ok(o.todos().some(t => t.startsWith('WD 확인: 시트 99WD / 메일 11WD')), o.todos().join('\n'));
  assert.ok(o.todos().some(t => t.startsWith('시험원 확인: 시트 최사람')), o.todos().join('\n'));
});

test('[v2.2] 한 메일에서 할 일을 여러 번 넣어도 ID 가 겹치지 않음 (시트에 이미 있는 ID 포함)', () => {
  const flow = loadFlow(), used = new Set(['T-m1-1']);
  const ids = ['가', '나', '다'].map(c => flow.buildTodoRows([{ 내용: c, 기한: null }], 'TTA-26-00001', 'm1', 'now', used)[0][0]);
  assert.deepStrictEqual(ids, ['T-m1-2', 'T-m1-3', 'T-m1-4']);
  const sheet = { getLastRow: () => 2, getRange: (r, c, n, w) => ({ getValues: () => [['T-m2-1', 'TTA-26-00001', '가', '', 'm2', '', '신규'].slice(c - 1, c - 1 + w)] }) };
  const keys = flow.readTodoKeys(sheet);
  assert.strictEqual(flow.buildTodoRows([{ 내용: '가', 기한: null }], 'TTA-26-00001', 'm2', 'now', keys).length, 0);
  assert.strictEqual(flow.buildTodoRows([{ 내용: '나', 기한: null }], 'TTA-26-00001', 'm2', 'now', keys)[0][0], 'T-m2-2');
});

// ---- v2.3: 시험번호를 사람이 직접 넣는 흐름, 번호 없는 업체 메일 ----
const NUM_COL = F.MASTER_HEADERS.indexOf('시험번호') + 1;
const vendor = o => Object.assign({ id: 'v1', subject: '제품 설치 일정 문의', from: '홍길동 <hong@skysea.example>', to: F.MY_EMAIL, date: '2026-12-03T09:00:00+09:00', body: '안녕하세요.\n설치 일정 문의드립니다.' }, o);

test('[v2.3] 착수 행에 번호를 직접 넣어도 이후 메일의 변경이 반영됨 (자동으로 채운 때와 같은 결과)', () => {
  const auto = fullFlow().start(FULL.init).receive(FULL.start).receive(FULL.notice);
  const typed = fullFlow().start(FULL.init);
  typed.master.set(3, NUM_COL, 'tta-26-00109');
  typed.receive(FULL.start).receive(FULL.notice);
  assert.deepStrictEqual(Object.assign(typed.row(), { 시험번호: 'TTA-26-00109' }), auto.row());
  assert.strictEqual(typed.queues().length + typed.todos().length, 0);
});

test('[v2.3] 일정 안내가 온 뒤에 번호를 넣으면: 밀린 메일이 반영되고 "마스터에 행 추가" 할 일이 닫힘', () => {
  const o = fullFlow().start(FULL.init).receive(FULL.notice);
  assert.ok(o.todos()[0].startsWith('마스터에 행 추가: TTA-26-00109') && o.todos()[0].endsWith('신규'));
  o.master.set(3, NUM_COL, 'TTA-26-00109');
  o.run();
  const r = o.row();
  assert.deepStrictEqual([r.시험시작일, r.시험종료일, r.WD, r.시험안내일], ['2026-12-02', '2026-12-16', '11', '2026-12-01']);
  assert.deepStrictEqual(o.todos().map(t => t.split('|').pop()), ['무시']);
  assert.strictEqual(o.queues().length, 0);
});

test('[v2.3] 번호를 넣으면서 사람이 고친 칸은 메일이 덮어쓰지 않음', () => {
  const o = fullFlow().start(FULL.init);
  o.master.set(3, NUM_COL, 'TTA-26-00109');
  o.master.set(3, F.MASTER_HEADERS.indexOf('시험원') + 1, '최사람');
  o.receive(FULL.start).receive(FULL.notice);
  assert.strictEqual(o.row().시험원, '최사람');
  assert.strictEqual(o.row().WD, '11');
});

test('[v2.3] 시작일·WD 가 같은 착수 행이 둘이고 하나만 번호가 있으면 시험원으로 가리고, 못 가리면 연결하지 않음', () => {
  const mk = tester => { const flow = loadFlow(), rec = [];
    const h = flow.openScheduleHistory(F.makeSpreadsheet(F.COPY_ID, F.makeMaster({ rows: [] })), { dryRun: false, appendRow: (s, r) => rec.push(r) });
    const base = { mailDate: new Date('2026-11-16T10:00:00+09:00'), kind: '메일', testNumber: '착수:aBc', msgId: 'aBc' };
    [['시험시작일', '2026-12-01'], ['WD', '10WD'], ['시험원', '김시험']].forEach(([colName, value]) => h.record(Object.assign({ colName, value }, base)));
    const rows = [{ 시험번호: 'TTA-26-00109', 시험시작일: '2026-12-01', WD: 10, 시험원: tester, 상태: '접수' }, { 시험번호: '', 시험시작일: '2026-12-01', WD: 10, 시험원: '김시험', 상태: '접수' }];
    return [h.adoptAll(rows), h.adoptAll([Object.assign({}, rows[0], { 시험원: '김시험' })]), h.adoptAll([rows[0]]), h.testOfMail('aBc')]; };
  assert.deepStrictEqual(mk('이시험'), [0, 1, 0, 'TTA-26-00109']);
  assert.deepStrictEqual(mk('김시험'), [0, 1, 0, 'TTA-26-00109']);
});

test('[v2.3] 번호 없는 업체 메일: 인용문의 번호, 내가 보냈던 주소(naver 포함), 회사 이름으로 찾음', () => {
  const rows = [{ 시험번호: 'TTA-26-00109', 상태: '진행', 기업명: '㈜하늘바다소프트' }, { 시험번호: 'TTA-26-00110', 상태: '진행', 기업명: '가나다' }];
  const found = (...mails) => { const o = fullFlow(rows); mails.forEach(m => o.receive(m)); return [o.row(3), o.row(4)].map(r => !!r.진행상황 || !!r.담당자); };
  assert.deepStrictEqual(found(vendor({ body: '확인했습니다.\n\n-----Original Message-----\nFrom: 나\nSubject: [TTA] TTA-26-00109 일정' })), [true, false]);
  assert.deepStrictEqual(found(Object.assign({}, FULL.notice, { to: 'skysea@naver.com' }), vendor({ from: 'skysea@naver.com' })), [true, false]);
  assert.deepStrictEqual(found(vendor({ subject: '[하늘바다소프트] 제품 설치 및 설명', from: 'a@naver.com' })), [true, false]);
  assert.deepStrictEqual(found(vendor({ body: '안녕하세요. 주식회사 하늘바다소프트 홍길동입니다.\n문의드립니다.', from: 'a@naver.com' })), [true, false]);
  assert.deepStrictEqual(found(vendor({ from: 'a@naver.com' })), [false, false]);
});

test('[v2.3] 같은 업체의 시험이 둘이거나 번호 없는 새 행이 있으면 고르지 않음', () => {
  const flow = loadFlow(), colMap = { 시험번호: 1, 상태: 2, 기업명: 3, 담당자: 4 };
  const find = (rows, over) => flow.resolveTestNumber(Object.assign({ subject: '[가나다] 문의', from: 'kim@ganada.example', to: '', body: '문의', colMap, masterValues: [[], []].concat(rows) }, over));
  const A = ['TTA-26-00001', '진행', '㈜가나다', 'kim@ganada.example'], B = ['TTA-26-00002', '진행', '가나다', 'lee@ganada.example'];
  assert.strictEqual(find([A]).testNumber, 'TTA-26-00001');
  assert.strictEqual(find([A, B]).testNumber, 'TTA-26-00001');                                      // 보낸 사람이 한쪽 담당자
  assert.deepStrictEqual(Array.from(find([A, B], { from: 'new@ganada.example' }).candidates), ['TTA-26-00001', 'TTA-26-00002']);
  assert.strictEqual(find([A, B], { from: 'new@ganada.example', body: 'TTA-26-00002 문의' }).testNumber, 'TTA-26-00002');
  assert.strictEqual(find([A, ['', '접수', '가나다', '']]).testNumber, null);
  assert.strictEqual(find([A, ['TTA-26-00002', '종료', '가나다', '']]).testNumber, 'TTA-26-00001');
  assert.strictEqual(find([A], { subject: '문의', from: 'x@other.example', body: 'TTA-26-99999 와 관련하여' }).testNumber, null);  // 마스터에 없는 번호
});

test('[v2.3] 못 찾은 업체 메일은 다시 찾고, 찾으면 "시험번호 확인" 할 일이 닫힘. 그 전에는 다시 쌓이지 않음', () => {
  const o = fullFlow([{ 상태: '접수', 기업명: '하늘바다소프트' }]).receive(vendor({ subject: '[하늘바다소프트] 제품 설치' }));
  o.run();
  assert.deepStrictEqual(o.todos().map(t => t.split('|').pop()), ['신규']);
  assert.strictEqual(o.ss.getSheetByName('처리로그').data.filter(r => r[0] === 'v1').length, 1);
  o.master.set(3, NUM_COL, 'TTA-26-00109');
  o.run();
  assert.ok(o.row().담당자.includes('hong@skysea.example'));
  assert.deepStrictEqual(o.todos().map(t => t.split('|').pop()), ['무시']);
  assert.strictEqual(o.ss.getSheetByName('처리로그').data.filter(r => r[0] === 'v1').length, 1);
  assert.ok(o.ss.getSheetByName('처리로그').data.find(r => r[0] === 'v1')[3] === '완료');
});

test('[v2.3] 시험안내일: 결함리포트·패치 일정이 적힌 "시험 시작 안내" 도 인정. 시작일만 있으면 아님', () => {
  const flow = loadFlow(), d = new Date('2026-12-17T16:29:00+09:00');
  const at = (s, b) => flow.parseMasterFacts(b, d, s)['시험안내일'];
  const plan = '12/21(월)~01/05(화) 11WD\n[시험일정(예정)]\n- 12/24(목) : 1차 결함리포트 발송\n- 12/30(수) : 패치';
  assert.strictEqual(at('[TTA] TTA-26-00101 가나다, GS시험 시작 안내', plan), '2026-12-17');
  assert.strictEqual(at('[TTA] TTA-26-00101 가나다, GS시험 시작 안내', 'GS시험이 12월 21일(월)부터 총 11일 동안 진행될 예정입니다.'), undefined);
  assert.strictEqual(at('[TTA] GS 시험 인증 시작 안내 - TTA-26-00101, 가나다', plan), undefined);
  assert.strictEqual(at('Re: [TTA] TTA-26-00101 가나다, GS시험 시작 안내', plan), undefined);
  assert.strictEqual(at('[TTA] TTA-26-00101 가나다, 1차 결함리포트 송부', plan), undefined);
});

test('[v2.3] "WD 확인" 할 일은 시트를 메일 값으로 고치면 닫힘', () => {
  const o = fullFlow([{ 시험번호: 'TTA-26-00109', 상태: '진행', 기업명: '하늘바다소프트', WD: 99 }]).receive(FULL.notice);
  assert.ok(o.todos()[0].startsWith('WD 확인') && o.todos()[0].endsWith('신규'));
  o.master.set(3, F.MASTER_HEADERS.indexOf('WD') + 1, 11);
  o.run();
  assert.ok(o.todos()[0].endsWith('무시'));
});

test('[v2.2] 메일에서 온 WD 를 사람이 고치면 다음 메일이 되돌리지 않음', () => {
  const o = fullFlow().receive(FULL.start);
  o.master.set(3, F.col('WD'), 12);
  o.receive(FULL.notice);
  assert.strictEqual(o.row().WD, '12');
});

test('[v2.2] 업체 메일의 WD·제품명·시험원은 쓰지 않음', () => {
  const o = fullFlow([{ 시험번호: 'TTA-26-00109', 상태: '진행' }]);
  o.receive(Object.assign({}, FULL.start, { id: 'v', subject: 'Re: ' + FULL.start.subject, from: '홍길동 <h@skysea.example>' }));
  assert.deepStrictEqual([o.row().WD, o.row().시험원], [undefined, undefined]);
});

test('[v2.2] 착수 행 찾기: 같은 시작일·WD 가 두 행이거나 시험원이 겹치지 않으면 새 행', () => {
  const two = fullFlow().start(FULL.init).start(Object.assign({}, FULL.init, { id: 'full-0b' })).receive(FULL.start);
  assert.strictEqual(two.row(5).시험번호, 'TTA-26-00109');
  assert.strictEqual(two.row(3).시험번호, undefined);
  const other = fullFlow().start(Object.assign({}, FULL.init, { body: FULL.init.body.replace('이시험', '남시험').replace('김시험', '북시험') })).receive(FULL.start);
  assert.strictEqual(other.row(3).시험번호, undefined);
  assert.strictEqual(other.row(4).시험번호, 'TTA-26-00109');
});

test('[v2.2] 예전 착수 형식: 시작일 줄의 WD, 한 줄에 이어 쓴 시험원, 본문의 기업명', () => {
  const r = loadFlow().parseInitiationEmail('최상담 책임 <c@tta.or.kr>', '안녕하십니까. 유선상 안내 드린대로 주식회사 가나다에서 신청하신 GS시험이 2026년 11월 10일(화)에 착수됩니다.\n' +
    '시험 담당자는 다음과 같습니다. 이시험 책임연구원(PL), a@tta.or.kr, 010-1111-2222 김시험 전임연구원, b@tta.or.kr, 010-3333-4444\n시 작 일 : 2026년 11월 10일(화) , 50WD',
    new Date('2026-10-30T10:00:00+09:00'), '[TTA] GS 시험 인증 시작 안내');
  assert.deepStrictEqual({ ...r }, { 상담자: '최상담', 시험시작일: '2026-11-10', WD: '50', 시험원: '이시험\n김시험', 상태: '접수', 기업명: '주식회사 가나다' });
  assert.strictEqual(loadFlow().parseCompanyFromInitiation('[TTA] GS 시험 인증 시작 안내 - 주식회사 가나다', ''), '주식회사 가나다');
});

test('[v2.2] 담당자: 회사 이름·메일 주소로 보낸 메일은 본문의 이름, 받는 사람을 부른 직급은 쓰지 않음', () => {
  const who = (from, body) => loadFlow().parseBasicInfo('Re: [TTA] TTA-26-00109 ㈜하늘바다소프트, 문의', from, body).담당자;
  assert.strictEqual(who('하늘바다소프트 <a@v.example>', '안녕하세요.\n㈜하늘바다소프트 홍길동입니다.\n회신드립니다.'), '홍길동\na@v.example');
  assert.strictEqual(who('a@v.example', '안녕하세요, 김시험 책임님.\n확인 요청입니다.\n홍길동 드림'), '홍길동\na@v.example');
  assert.strictEqual(who('a@v.example', '안녕하세요, 김시험 책임님.\n확인 요청입니다.'), 'a@v.example');
  assert.strictEqual(who('홍길동 <a@v.example>', '수신: TTA 최시험 책임님\n안녕하세요.'), '홍길동\na@v.example');
});

test('[v2.2] 일정이 바뀌면 할 일 기한도 바뀌고, 겹치거나 이미 보낸 항목은 무시. 다른 할 일은 그대로', () => {
  const o = fullFlow().receive(FULL.start).receive(FULL.notice, [{ 내용: '1차 결함리포트 발송', 기한: '2026-12-04' }, { 내용: '2차 결함리포트 발송', 기한: '2026-12-08' },
    { 내용: '패치 진행', 기한: '2026-12-10' }, { 내용: '12/10(목) 패치 뒤 확인', 기한: '2026-12-10' }, { 내용: '회귀 시험 대응', 기한: '2026-12-16' }, { 내용: '보안 패치용 방화벽 개방', 기한: '2026-12-07' }, { 내용: '매뉴얼 제출', 기한: '2026-12-10' }]);
  const done = o.ss.getSheetByName('할 일'); done.set(4 + 1, 7, '반영');
  o.receive(FULL.first, [{ 내용: '2차 결함리포트 발송', 기한: '2026-12-09' }]);
  assert.deepStrictEqual(o.todos(), ['1차 결함리포트 발송|2026-12-04|무시', '2차 결함리포트 발송|2026-12-08|무시', '패치 진행|2026-12-11|신규', '12/10(목) 패치 뒤 확인|2026-12-10|반영',
    '회귀 시험 대응|2026-12-16|신규', '보안 패치용 방화벽 개방|2026-12-07|신규', '매뉴얼 제출|2026-12-10|신규', '2차 결함리포트 발송|2026-12-09|신규']);
});

test('[v2.2] 할 일 내용에 적힌 날짜도 함께 바뀜 / 날짜 확정 필요는 정해지면 무시', () => {
  const flow = loadFlow(), j = x => JSON.parse(JSON.stringify(x));
  assert.strictEqual(flow.replaceDateText('12/30(수) 패치, 12월 30일(수), 2026-12-30, 112/30', '2026-12-30', '2027-01-04'), '01/04(월) 패치, 1월 4일(월), 2027-01-04, 112/30');
  const t = { row: 2, content: "패치 날짜 확정 필요: 2027-01-05 또는 2027-01-06 — 'x' 메일", due: '2027-01-05', status: '신규', createdAt: 1000 };
  const h = at => ({ 패치: { value: '2027-01-06', at, kind: '예정', seen: ['2027-01-04', '2027-01-06'] } });
  assert.deepStrictEqual(j(flow.planTodoUpdates([t], h(2000), { 패치: '2027-01-06' })), [{ row: 2, status: '무시' }]);
  assert.deepStrictEqual(j(flow.planTodoUpdates([t], h(500), { 패치: '2027-01-04' })), []);
});

let pass = 0, fail = 0, todoFail = 0, fixed = 0;
for (const t of tests) {
  let err = null;
  try { t.fn(); } catch (e) { err = e; }
  const label = t.todo ? `[${t.todo}] ${t.name}` : t.name;
  if (!t.todo && !err) { pass++; console.log(`PASS  ${label}`); }
  else if (!t.todo && err) { fail++; console.log(`FAIL  ${label}\n      ${String(err.message).split('\n').join('\n      ')}`); }
  else if (t.todo && err) { todoFail++; console.log(`TODO  ${label}\n      ↳ ${String(err.message).split('\n')[0]}`); }
  else { fixed++; console.log(`FIXED ${label}  ← todo 표시를 지우세요`); }
}
console.log(`\n합계: PASS ${pass} · FAIL ${fail} · TODO(예상된 실패) ${todoFail} · FIXED ${fixed}`);
process.exit(fail > 0 ? 1 : 0);
