// GS 라벨 진행 메일 처리 로직 (시험번호 매칭, LLM 일정 추출, 시트 갱신, 확인 큐, 할 일)
// logState: getLogState() 결과. '재시도대기'·'행없음' 인 메일만 다시 처리합니다.
function processGSLabelEmails(masterSheet, logSheet, queueSheet, todoSheet, colMap, headers, logState, writer, deadline, history) {
  const label = GmailApp.getUserLabelByName(CONFIG.LABEL_NAME);
  if (!label) {
    Logger.log(`⚠️ 알림: '${CONFIG.LABEL_NAME}' 라벨이 존재하지 않습니다.`);
    return;
  }

  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    Logger.log('오류: 스크립트 속성에 GEMINI_API_KEY가 없습니다.');
    return;
  }

  const threads = label.getThreads(0, Number(getSetting('GS_THREAD_LIMIT', CONFIG.GS_THREAD_LIMIT)));
  if (threads.length === 0) {
    Logger.log(`ℹ️ [알림]: '${CONFIG.LABEL_NAME}' 라벨이 지정된 메일이 0건입니다.`);
    return;
  }

  let newProcessedCount = 0; // 신규 처리 메일 카운터
  const todoKeys = readTodoKeys(todoSheet); // B1: 같은 할 일을 다시 넣지 않도록
  // v2.3: 시험번호가 정해진 메일을 주고받은 업체 주소. 번호 없는 메일이 있을 때만 한 번 만듭니다
  let book = null;
  const addressBook = () => (book = book || buildAddressBook([].concat(...threads.map(t => t.getMessages())).map(m => {
    const inSubject = extractTestNumbers([m.getSubject()]);
    return { testNumber: inSubject.length === 1 ? inSubject[0] : (inSubject.length ? '' : history.testOfMail(m.getId())), from: m.getFrom(), to: [m.getTo(), m.getCc()].join(', ') };
  })));
  const nowText = () => Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');

  threadLoop:
  for (const thread of threads) {
    const messages = thread.getMessages();
    const threadId = thread.getId();
    const threadSubjects = messages.map(m => m.getSubject());

    for (const msg of messages) {
      const msgId = msg.getId();
      // 1. 이미 처리된 메일이면 스킵 (재시도대기·행없음·시험번호 없음 은 다시 처리)
      const prev = logState[msgId];
      if (prev && !isRetryableStatus(prev.status) && !prev.noNumber) continue;
      const prevAttempts = prev ? prev.attempts : 0;
      const logRow = prev ? prev.row : undefined;

      // B3: 시간이 다 되면 처리로그 없이 끝냅니다 (다음 실행에서 이어서 처리)
      if (deadline && deadline.expired()) {
        Logger.log('⏱️ 실행 시간 5분이 지나 남은 메일은 다음 실행에서 처리합니다.');
        break threadLoop;
      }

      const subject = msg.getSubject();
      const sender = msg.getFrom();
      const date = msg.getDate();
      const body = msg.getPlainBody();
      const senderEmails = extractEmails(sender);
      const isMyEmail = senderEmails.includes(CONFIG.MY_EMAIL.toLowerCase());
      // 1단계(v1.8): 내부 메일 = 내 주소 또는 내부 도메인(동료 @tta.or.kr). STEP A 건너뜀·시험번호 찾기(받는 사람 쪽)에 씀
      const isInternal = isMyEmail || senderEmails.some(e => CONFIG.INTERNAL_DOMAINS.includes(emailDomain(e)));

      // B2: 확인 큐에 변경 1건당 1행
      const writeQueue = (testNumber, items, llmRaw, fallbackReason) => {
        buildQueueRows({ now: nowText(), testNumber, msgId, threadId, items, llmRaw, fallbackReason, account: mailAccount() }).forEach(row =>
          writer.appendRow(queueSheet, row, { msgId: msgId, testNumber: testNumber, reason: `확인 큐: [${row[5]}] ${row[8]}` }));
      };

      // 2. 시험번호 찾기 (A3, v2.3): 제목 → 같은 스레드 → 본문 → 메일 주소 → 도메인 → 회사 이름
      const resolved = resolveTestNumber({
        subject: subject,
        threadSubjects: threadSubjects,
        threadLinked: messages.map(m => history.testOfMail(m.getId())),
        body: body,
        addressBook: addressBook,
        from: sender,
        to: [msg.getTo ? msg.getTo() : '', msg.getCc ? msg.getCc() : ''].join(', '),
        isMyEmail: isInternal,
        masterValues: () => writer.getAllValues(masterSheet, headers.length),
        colMap: colMap,
      });

      if (!resolved.testNumber) {
        if (prev && prev.noNumber) continue;   // 이미 할 일로 알림. 다음 실행에서 다시 찾습니다
        const candidates = (resolved.candidates || []).length ? ` (후보: ${resolved.candidates.join(', ')})` : '';
        const reason = `시험번호 없음: ${resolved.reason}${candidates}`;
        // 2026-11-09: 시험번호 행은 확인 큐에서 적용할 수 없어(마스터의 어느 칸을 바꾸는 결정이 아님) 할 일로 알립니다
        const todo = { 내용: `시험번호 확인: '${subject}' 메일 — ${reason}`, 기한: null };
        buildTodoRows([todo], '', msgId, nowText(), todoKeys).forEach(row =>
          writer.appendRow(todoSheet, row, { msgId: msgId, testNumber: '', reason: '할 일 추가: 시험번호 확인' }));
        writer.log(logSheet, msgId, date, `할 일로 전송: ${reason}`, '', { status: LOG_STATUS.QUEUED, row: logRow });
        continue;
      }

      const testNumber = resolved.testNumber;
      if (resolved.source !== '제목') {
        Logger.log(`🔎 시험번호 ${testNumber} 를 ${resolved.source} 에서 찾았습니다. (메일 ID: ${msgId})`);
        writer.note({ msgId: msgId, testNumber: testNumber, reason: '시험번호 찾기 (A3)' }, CONFIG.MASTER_SHEET_NAME,
                    `${resolved.source} 에서 찾음`);
      }

      // 1단계(v1.8): 테스트용 시험번호(TTA-26-99xxx)는 LLM·시트 반영 없이 '제외' 로 한 번만 남깁니다
      if (CONFIG.EXCLUDE_TEST_NUMBER_REGEX.test(testNumber)) {
        writer.log(logSheet, msgId, date, `테스트 메일 제외: ${testNumber}`, testNumber, { status: LOG_STATUS.EXCLUDED, row: logRow });
        continue;
      }

      let rowIndex = findRowByTestNumber(masterSheet, colMap['시험번호'], testNumber, CONFIG.DATA_START_ROW);

      // 2단계(v1.9): 시험시작 안내 메일(시험번호 O, 행 X)이면 착수 행에 번호를 채우거나 새 행을 만듭니다.
      //   착수 행과 기업명이 같은 행이 1개 → 그 행의 시험번호 칸에 씀 / 0개 → 새 행 (기업명·년도·시험번호만) / 2개 이상 → 자동 반영 안 함(행없음)
      const startCompany = isTestStartNotice(subject) ? parseCompanyFromStartSubject(subject, testNumber) : null;
      let startCandidates = [];
      if (!rowIndex && startCompany !== null) {
        const masterVals = writer.getAllValues(masterSheet, headers.length);
        startCandidates = findStartRowCandidates(masterVals, colMap, startCompany, CONFIG.DATA_START_ROW);
        // v2.2: 착수 메일에 기업명이 없었으면 시험시작일·WD·시험원으로 착수 행을 찾음 (한 행일 때만)
        if (!startCandidates.length) {
          const startBody = cleanEmailBody(body), start = parseScheduleDates(startBody, date, subject).dates.find(d => d.colName === '시험시작일');
          const bySchedule = findStartRowsBySchedule(masterVals, colMap, Object.assign(parseMasterFacts(startBody, date, subject), { 시험시작일: start && start.value }), CONFIG.DATA_START_ROW);
          if (bySchedule.length === 1) startCandidates = bySchedule;
        }
        const ctx = { msgId: msgId, testNumber: testNumber };
        if (startCandidates.length === 1) {
          rowIndex = startCandidates[0].row;
          writer.setCell(masterSheet, rowIndex, colMap['시험번호'], testNumber,
                         Object.assign({ colName: '시험번호', reason: '시험시작 안내: 착수 행에 시험번호 채움' }, ctx));
          linkInitiationRows(masterSheet, headers, writer, history);
          Logger.log(`🔎 시험시작 안내: ${rowIndex}행(착수 행)에 ${testNumber} 를 채웠습니다. (메일 ID: ${msgId})`);
        } else if (startCandidates.length === 0 && startCompany && colMap['기업명'] && colMap['년도']) {
          // C1 규칙: 수식 열을 뺀 모든 열 기준으로 새 행 위치를 정하고, 쓰기 전에 비었는지 다시 확인
          const skipCols = getFormulaColumnIndexes(headers);
          const newRow = findNewRowIndex(masterVals, skipCols, CONFIG.DATA_START_ROW);
          if (rowHasData(writer.getRowValues(masterSheet, newRow, headers.length), skipCols)) {
            Logger.log(`⚠️ 시험시작 메일 보류: ${newRow}행이 비어 있지 않습니다. 다음 주기에 다시 확인합니다. (메일 ID: ${msgId})`);
            continue;
          }
          writer.setCell(masterSheet, newRow, colMap['시험번호'], testNumber,
                         Object.assign({ colName: '시험번호', reason: '시험시작 안내: 새 행' }, ctx));
          writer.setCell(masterSheet, newRow, colMap['기업명'], startCompany,
                         Object.assign({ colName: '기업명', reason: '시험시작 안내: 새 행 (제목의 기업명)' }, ctx));
          writer.setCell(masterSheet, newRow, colMap['년도'], yearFromTestNumber(testNumber),
                         Object.assign({ colName: '년도', reason: '시험시작 안내: 새 행 (시험번호의 년도)' }, ctx));
          rowIndex = newRow;
          Logger.log(`🆕 시험시작 안내: ${newRow}행에 ${testNumber} 새 행을 만들었습니다. (메일 ID: ${msgId})`);
        }
      }

      // 3. 시트에 등록된 시험번호 행이 없으면 LLM 을 부르지 않고 '행없음' 으로 남깁니다 (1단계 v1.8: 조용히 버리지 않음)
      if (!rowIndex) {
        // 이미 행없음 으로 남긴 메일이면 할 일·처리로그에 다시 쓰지 않고 넘어갑니다 (행이 생기면 그때 처리)
        if (prev && prev.status === LOG_STATUS.NO_ROW) {
          Logger.log(`⏳ [행없음]: '${testNumber}' 행이 아직 없습니다. 다음 주기에 다시 봅니다. (메일 ID: ${msgId})`);
          continue;
        }
        const reason = `행없음: 마스터에 ${testNumber} 행이 없음`;
        // 2단계(v1.9): 기업명이 맞는 후보 행을 할 일에 표시만 합니다 (자동 반영 안 함)
        const hintRows = startCompany !== null ? startCandidates
          : findCompanyCandidates(writer.getAllValues(masterSheet, headers.length), colMap, subject, CONFIG.DATA_START_ROW);
        const hint = hintRows.length ? ` (후보: ${hintRows.map(c => `${c.row}행 ${c.name}`).join(', ')})` : '';
        // 시험번호 문제는 확인 큐가 아니라 할 일로 (d0c081b 규칙: 확인 큐는 마스터에 적용할 수 있는 변경만)
        buildTodoRows([{ 내용: `마스터에 행 추가: ${testNumber} — '${subject}' 메일${hint}`, 기한: null }], testNumber, msgId, nowText(), todoKeys)
          .forEach(row => writer.appendRow(todoSheet, row, { msgId: msgId, testNumber: testNumber, reason: '할 일 추가: 행없음' }));
        writer.log(logSheet, msgId, date, reason, testNumber, { status: LOG_STATUS.NO_ROW, row: logRow });
        continue;
      }

      newProcessedCount++; // 유효한 신규 메일 감지
      if (prev && (prev.noNumber || prev.status === LOG_STATUS.NO_ROW)) closeLookupTodos(todoSheet, writer, msgId, testNumber);

      // C4: 이전 메일 인용문을 자른 본문만 씁니다 (인용된 남의 서명·날짜를 잘못 읽지 않게)
      const cleanBody = cleanEmailBody(body);

      // ----------------------------------------------------
      // [STEP A] 정형 데이터 파싱 기입 (년도, 기업명, 담당자)
      // A4: 내가 보낸 메일이면 건너뜁니다 (내 이름·서명을 담당자로 넣지 않게)
      // ----------------------------------------------------
      if (isInternal) {
        writer.note({ msgId: msgId, testNumber: testNumber, reason: 'A4' }, CONFIG.MASTER_SHEET_NAME, '내부 메일(나·동료) — STEP A 건너뜀');
        // v2.2: 담당자는 업체 메일에서만. 년도·기업명은 시험번호와 제목에서 나오므로 내부 메일로도 빈칸을 채움
        const fromSubject = { 년도: yearFromTestNumber(testNumber),
                              기업명: /^(re|fwd?|전달)\s*:/i.test(subject.trim()) ? '' : parseCompanyFromStartSubject(subject, testNumber) };
        ['년도', '기업명'].forEach(c => {
          if (!colMap[c] || !fromSubject[c] || String(writer.getCellValue(masterSheet, rowIndex, colMap[c])).trim() !== '') return;
          writer.setCell(masterSheet, rowIndex, colMap[c], fromSubject[c], { msgId: msgId, testNumber: testNumber, colName: c, reason: '내부 메일 제목: 빈칸 채움' });
        });
      } else {
        const parsedInfo = parseBasicInfo(subject, sender, cleanBody, testNumber);
        ['년도', '기업명', '담당자'].forEach(headerName => {
          const colIndex = colMap[headerName];
          const value = parsedInfo[headerName];
          if (!colIndex || value === '' || value === null || value === undefined) return;
          const cellValue = writer.getCellValue(masterSheet, rowIndex, colIndex);
          if (!cellValue || cellValue.toString().trim() === "") {
            writer.setCell(masterSheet, rowIndex, colIndex, value,
                           { msgId: msgId, testNumber: testNumber, colName: headerName, reason: 'STEP A: 빈칸 채움' });
          }
        });
      }

      // ----------------------------------------------------
      // [STEP B] LLM을 통한 비정형 데이터(일정, 요약) 기입
      // ----------------------------------------------------
      // C4: 자르고 나서 본문이 거의 비면 LLM 을 부르지 않습니다
      if (isBodyNearlyEmpty(cleanBody)) {
        writer.log(logSheet, msgId, date, `LLM 생략: 인용문을 자르니 본문이 비어 있음 (${testNumber})`, testNumber, { row: logRow });
        continue;
      }

      const maskedBody = maskSensitiveData(cleanBody);
      const currentRowData = getRowDataAsObject(masterSheet, rowIndex, headers, writer);

      // v2.0: 일정 안내는 문장에서 먼저 읽습니다. 바로 반영하는 것은 내부(TTA) 메일뿐이고, 업체 메일은 누락 검사에만 씁니다
      const schedule = parseScheduleDates(cleanBody, date, subject);
      // v2.1: 전달(Fwd) 메일의 본문은 옛 일정일 수 있어 바로 반영하지 않습니다
      const trusted = isInternal && !isForwardedMail(subject, cleanBody) ? schedule : null;
      if (!isInternal && !schedule.notice && schedule.promises.length) {   // 업체가 정한 패치일 한 줄도 빠지면 알림
        schedule.notice = true;
        schedule.lines = schedule.promises;
      }
      const checkOpts = { history: history.of(testNumber), mailAt: Math.floor(date.getTime() / 1000) * 1000 };
      const remember = (colName, value, kind) => history.record({ testNumber, colName, before: currentRowData[colName], value, kind,
                                                                  mailDate: date, msgId, subject });
      // v2.2: TTA 메일에 적힌 시험안내일·WD·시험원·제품명. Gemini 를 부르기 전에 넣습니다
      const facts = trusted ? parseMasterFacts(cleanBody, date, subject) : {};
      const factTodos = [];
      FACT_COLUMNS.filter(c => facts[c] !== undefined && colMap[c]).forEach(c => {
        const now = factText(c, currentRowData[c]), next = factText(c, facts[c]), known = checkOpts.history[c];
        if (known && known.at > checkOpts.mailAt) return;                    // 더 나중 메일의 값이 있음
        if (now !== next) {
          if (now && c === '시험안내일') return;                              // 처음 안내한 날을 유지
          if (now && !(known && known.value === now)) {                      // 사람이 넣은 값은 덮어쓰지 않음
            factTodos.push({ 내용: `${c} 확인: 시트 ${now} / 메일 ${next} — '${subject}' 메일`, 기한: null });
            return;
          }
          writer.setCell(masterSheet, rowIndex, colMap[c], facts[c], { msgId: msgId, testNumber: testNumber, colName: c, reason: '규칙: TTA 메일에 적힌 값' });
        }
        remember(c, next, '메일');
      });
      buildTodoRows(factTodos, testNumber, msgId, nowText(), todoKeys)
        .forEach(row => writer.appendRow(todoSheet, row, { msgId: msgId, testNumber: testNumber, reason: '할 일 추가: 사람이 넣은 값과 다름' }));
      const applyUpdates = updates => updates.forEach(u => {
        writer.setCell(masterSheet, rowIndex, colMap[u.colName], u.value,
                       { msgId: msgId, testNumber: testNumber, colName: u.colName, reason: u.reason });
        if (LLM_DATE_COLUMNS.includes(u.colName)) remember(u.colName, u.value, u.kind || 'Gemini');
      });
      // "12/22 또는 12/23 : 패치" 처럼 정해지지 않은 일정 → 할 일 (시트의 값은 그대로)
      const reportUndecided = () => {
        const items = (trusted ? trusted.undecided : []).filter(u => !(checkOpts.history[u.colName] && checkOpts.history[u.colName].at > checkOpts.mailAt));
        buildTodoRows(items.map(u => ({ 내용: `${u.colName} 날짜 확정 필요: ${u.values.join(' 또는 ')} — '${subject}' 메일`, 기한: u.values[0] })),
                      testNumber, msgId, nowText(), todoKeys)
          .forEach(row => writer.appendRow(todoSheet, row, { msgId: msgId, testNumber: testNumber, reason: '할 일 추가: 정해지지 않은 일정' }));
        return items.length;
      };
      // 아무도 못 읽은 일정 줄은 할 일로 알립니다 (조용히 빠지지 않게). 반환: 못 읽은 줄 수
      const reportUnread = check => {
        const unread = findUnreadSchedule(schedule, check, currentRowData);
        if (!unread.length) return 0;
        const quoted = unread.filter(Boolean).map(t => `"${maskSensitiveData(t).slice(0, 80)}"`).join(', ');
        buildTodoRows([{ 내용: `일정 확인: '${subject}' 메일의 일정을 읽지 못함${quoted ? ' — ' + quoted : ''}`, 기한: null }],
                      testNumber, msgId, nowText(), todoKeys)
          .forEach(row => writer.appendRow(todoSheet, row, { msgId: msgId, testNumber: testNumber, reason: '할 일 추가: 못 읽은 일정' }));
        return unread.length;
      };

      // 실환경(2026-11-07): Gemini 한 번이 몇 분 걸릴 수 있어, 남은 시간이 적으면 부르지 않고 다음 실행으로 넘깁니다(처리로그 없음)
      if (deadline && deadline.remainingMs && deadline.remainingMs() < CONFIG.LLM_MIN_REMAINING_MS) {
        Logger.log('⏱️ 남은 실행 시간이 적어 LLM 호출을 다음 실행으로 미룹니다.');
        break threadLoop;
      }
      const res = callGeminiAPI(apiKey, maskedBody, isMyEmail, date, subject, testNumber, currentRowData);
      const attempts = prevAttempts + 1;

      if (!res.ok) {
        // A2: 키·모델·스키마 문제는 모든 메일에 같으므로 처리로그를 남기지 않고 실행을 멈춥니다
        if (res.kind === 'fatal') {
          Logger.log(`오류: Gemini 호출 불가 (${res.message}). 실행을 멈춥니다. 처리로그는 남기지 않습니다.`);
          writer.note({ msgId: msgId, testNumber: testNumber, reason: 'LLM 호출 불가 — 실행 중단' }, 'LLM', res.message);
          break threadLoop;
        }
        const giveUp = res.kind === 'blocked' || attempts >= CONFIG.LLM_MAX_ATTEMPTS;
        // v2.0: Gemini 가 실패해도 문장에서 읽은 일정은 반영합니다. 확인 큐·못 읽은 일정 알림은 중복되지 않게 포기할 때 한 번만
        const ruleCheck = checkLlmUpdates({}, currentRowData, colMap, trusted, checkOpts);
        applyUpdates(ruleCheck.updates);
        ruleCheck.confirmed.forEach(r => remember(r.colName, r.value, r.kind));
        if (giveUp) {
          if (ruleCheck.queued.length) writeQueue(testNumber, ruleCheck.queued, '');
          reportUnread(ruleCheck);
          reportUndecided();
        }
        const byRule = ruleCheck.updates.length ? `, 일정 ${ruleCheck.updates.length}개는 문장에서 읽어 반영` : '';
        writer.log(logSheet, msgId, date, `LLM 실패(${res.kind}): ${res.message} — ${attempts}/${CONFIG.LLM_MAX_ATTEMPTS}${byRule} (${testNumber})`, testNumber,
                   { status: giveUp ? LOG_STATUS.GIVE_UP : LOG_STATUS.RETRY, attempts: attempts, row: logRow });
        continue;
      }
      const llmResult = res.data;

      writer.note({ msgId: msgId, testNumber: testNumber, reason: 'LLM 응답 원문 (검토용)' }, 'LLM', JSON.stringify(llmResult));

      // C2·C3·A1·A8: 허용 열·상태 허용값·날짜 형식·같은 날짜·덮어쓰기 충돌·날짜 순서를 코드로 검사
      const check = checkLlmUpdates(llmResult, currentRowData, colMap, trusted, checkOpts);
      check.confirmed.forEach(r => remember(r.colName, r.value, r.kind));
      check.ignored.forEach(i => {
        Logger.log(`LLM 제안 무시 (${testNumber}) [${i.colName}] ${i.value}: ${i.reason}`);
        writer.note({ msgId: msgId, testNumber: testNumber, reason: `LLM 제안 무시: ${i.reason}` }, CONFIG.MASTER_SHEET_NAME,
                    `[${i.colName}] ${i.value}`);
      });

      const unreadCount = reportUnread(check);
      const undecidedCount = reportUndecided();
      const unreadText = (check.stale ? `, 옛 일정 ${check.stale}개 건너뜀` : '') + (unreadCount ? `, 못 읽은 일정 ${unreadCount}건 → 할 일` : '') +
        (undecidedCount ? `, 미정 일정 ${undecidedCount}건 → 할 일` : '');

      // 확신도가 낮으면 LLM 이 낸 값은 반영하지 않고 확인 큐로 보냅니다 (원칙 1). 문장에서 읽은 일정(rule)은 반영합니다 (v2.0)
      // 2026-11-09: 할 일은 마스터 변경이 아니므로 확신도와 관계없이 넣습니다. 바꿀 값이 없으면 확인 큐 행을 만들지 않고
      //             (결정할 것이 없음) 할 일이 하나도 없을 때 '메일 확인' 할 일을 넣어 사람이 알게 합니다
      if (llmResult.확신도 === "낮음") {
        const why = `확신도 낮음: ${llmResult.불확실한이유}`;
        const ruled = check.updates.filter(u => u.rule);
        applyUpdates(ruled);
        const items = check.updates.filter(u => !u.rule).map(u => ({ colName: u.colName, current: currentRowData[u.colName], value: u.value, reason: why }))
          .concat(check.queued.map(q => Object.assign({}, q, { reason: `${why} / ${q.reason}` })));
        if (items.length) writeQueue(testNumber, items, llmResult, why);
        let todoRows = buildTodoRows(llmResult.할일, testNumber, msgId, nowText(), todoKeys);
        if (!items.length && !todoRows.length && !ruled.length && !unreadCount && !undecidedCount) {
          const about = llmResult.요약 ? String(llmResult.요약).trim() : `'${subject}' 메일`;
          todoRows = buildTodoRows([{ 내용: `메일 확인: ${about} (${why})`, 기한: null }], testNumber, msgId, nowText(), todoKeys);
        }
        todoRows.forEach(row => writer.appendRow(todoSheet, row, { msgId: msgId, testNumber: testNumber, reason: '할 일 추가' }));
        const done = (ruled.length ? `일정 ${ruled.length}개 반영, ` : '') + (items.length ? `확인 큐 ${items.length}건` : '바꿀 값 없음') + unreadText;
        writer.log(logSheet, msgId, date, `LLM: 확신도 낮음 → ${done}, 할 일 ${todoRows.length}건 (${testNumber})`, testNumber,
                   { status: items.length ? LOG_STATUS.QUEUED : LOG_STATUS.DONE, attempts: attempts, row: logRow });
        continue;
      }

      // A1: 충돌이 없는 열은 반영하고, 충돌한 열만 확인 큐로 보냅니다
      applyUpdates(check.updates);
      const dateCount = check.updates.filter(u => u.colName !== '상태').length;

      // 진행상황 추가 기입
      if (llmResult.요약 && colMap['진행상황']) {
        const oldProgress = writer.getCellValue(masterSheet, rowIndex, colMap['진행상황']);
        const mmdd = Utilities.formatDate(date, "Asia/Seoul", "MM/dd");
        const newLine = `[${mmdd}] ${llmResult.요약}`;
        writer.setCell(masterSheet, rowIndex, colMap['진행상황'], oldProgress ? oldProgress + "\n" + newLine : newLine,
                       { msgId: msgId, testNumber: testNumber, colName: '진행상황', reason: '요약 덧붙임' });
      }

      // B1: LLM 이 뽑은 할 일 → `할 일` 탭 (같은 시험번호·내용·기한이면 넣지 않음)
      buildTodoRows(llmResult.할일, testNumber, msgId, nowText(), todoKeys).forEach(row =>
        writer.appendRow(todoSheet, row, { msgId: msgId, testNumber: testNumber, reason: '할 일 추가' }));

      if (check.queued.length > 0) {
        writeQueue(testNumber, check.queued, llmResult);
        writer.log(logSheet, msgId, date, `LLM: ${check.updates.length}개 열 반영, ${check.queued.length}개 열 확인 큐${unreadText} (${testNumber})`, testNumber,
                   { status: LOG_STATUS.QUEUED, attempts: attempts, row: logRow });
      } else {
        writer.log(logSheet, msgId, date, `LLM: 시트 반영 완료 — 일정 ${dateCount}개 반영${check.same ? `, ${check.same}개는 이미 같음` : ''}${unreadText} (${testNumber})`, testNumber,
                   { status: LOG_STATUS.DONE, attempts: attempts, row: logRow });
      }
    }
  }

  // 반복 종료 후 결과 요약 로그 출력
  if (newProcessedCount === 0) {
    Logger.log('ℹ️ [진행 메일 탐색 완료]: 처리할 새로운 메일이 없습니다. (모두 이미 처리됨)');
  } else {
    Logger.log(`✅ [진행 메일 처리 완료]: 총 ${newProcessedCount}건의 신규 메일을 처리했습니다.`);
  }
}
