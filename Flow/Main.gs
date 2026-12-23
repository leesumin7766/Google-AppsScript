// [실행 1번] 착수 메일 → 확인 큐 결정 반영 → GS 라벨 진행 메일 (2단계 v1.9)
// 잠금 한 번 안에서 순서대로 한 번씩 돕니다. 처리로그 상태는 한 번 읽어 세 단계가 같이 씁니다.
// 트리거는 `runAll` 하나로 바꿔도 되고, 예전 이름(runInitiationCheck·runProgressCheck)을 그대로 써도 됩니다. 둘 다 여기로 옵니다.
function runAll() {
  withScriptLock('Flow 실행', () => {
    const deadline = createDeadline();
    const ss = SpreadsheetApp.openById(getSpreadsheetId());
    const masterSheet = ss.getSheetByName(CONFIG.MASTER_SHEET_NAME);
    const logSheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);

    if (!masterSheet || !logSheet) {
      Logger.log('오류: 마스터 또는 처리로그 시트를 찾을 수 없습니다.');
      return;
    }

    const writer = createWriter(ss);
    if (!writer) return;
    if (!ensureLogHeaders(logSheet, writer.dryRun)) return;

    const headers = getHeaders(masterSheet, CONFIG.HEADER_ROW);
    const colMap = getColumnMap(masterSheet, CONFIG.HEADER_ROW);
    // D1: 없는 열은 로그로만 남깁니다. 시험번호 열이 없으면 진행 메일은 멈춥니다 (착수 메일은 시험번호가 없어도 됨)
    const progressOk = checkMasterColumns(colMap);

    // 처리로그 상태를 한 번 읽어 두 단계가 같이 씁니다 (착수 단계는 자기가 쓴 메시지를 여기에 추가)
    const logState = getLogState(logSheet);

    const history = openScheduleHistory(ss, writer);   // v2.1: 값이 어느 메일에서 왔는지 (v2.2: 착수 메일도 남김)
    if (!history) return;

    // 1) 착수 메일: 새 행 생성 (Initiation.gs)
    Logger.log('🚀 [착수 메일 감지] 시작');
    processInitiationEmails(masterSheet, logSheet, headers, logState, writer, deadline, history);

    // 2) 진행 메일: 확인 큐 결정 반영 → GS 라벨 처리
    if (!progressOk) {
      Logger.log("오류: 마스터 1행에 '시험번호' 열이 없어 진행 메일을 처리할 수 없습니다. 실행을 멈춥니다.");
      return;
    }
    const queueSheet = ensureQueueSheet(ss, writer.dryRun);
    const todoSheet = ensureTodoSheet(ss, writer.dryRun);
    if (!queueSheet || !todoSheet) return;

    // v2.3: 사람이 시험번호를 넣은 착수 행을 착수 메일 기록과 연결
    linkInitiationRows(masterSheet, headers, writer, history);

    // B2: 사람·ATDT 가 확인 큐에서 정한 것을 먼저 반영 (onEdit 를 놓친 것 포함)
    applyQueueDecisions(queueSheet, masterSheet, colMap, writer, ss, history);

    Logger.log('🚀 [진행 메일(GS 라벨) 처리] 시작');
    processGSLabelEmails(masterSheet, logSheet, queueSheet, todoSheet, colMap, headers, logState, writer, deadline, history);
    syncTodoDates(todoSheet, masterSheet, headers, colMap, writer, history);   // v2.2: 바뀐 일정에 맞춰 할 일 기한 정리
  });
}

// [트리거 1] 매일 오전 7시 — 예전 이름을 남기고 runAll 을 부릅니다 (기존 트리거가 그대로 동작)
function runInitiationCheck() {
  runAll();
}

// [트리거 2] 매 1시간마다 — 예전 이름을 남기고 runAll 을 부릅니다
function runProgressCheck() {
  runAll();
}

// B3: 두 트리거가 동시에 돌지 않게 합니다. 다른 실행이 끝나기를 30초까지 기다립니다.
function withScriptLock(name, fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30 * 1000)) {
    Logger.log(`⏳ ${name}: 다른 실행이 진행 중이라 이번에는 건너뜁니다.`);
    return;
  }
  try {
    fn();
  } finally {
    lock.releaseLock();
  }
}

// B3: 실행 시간 제한 (Apps Script 한도 6분 — 5분이 지나면 남은 메일은 다음 주기에)
function createDeadline(budgetMs) {
  const end = Date.now() + (budgetMs || CONFIG.TIME_BUDGET_MS);
  return { expired: () => Date.now() > end, remainingMs: () => end - Date.now() };
}
