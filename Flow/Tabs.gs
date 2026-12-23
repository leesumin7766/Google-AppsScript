// 3단계 B1·B2: `확인 큐`·`할 일` 탭 준비, 확인 큐 결정(적용/무시) 반영
const QUEUE_HEADERS = ['ID', '생성시각', '시험번호', '메시지ID', '메일 링크', '열', '기존값', '제안값', '사유', 'LLM 원문', '처리', '처리시각'];
const QUEUE_DECISIONS = ['대기', '적용', '무시'];
const TODO_HEADERS = ['ID', '시험번호', '내용', '기한', '출처 메시지ID', '생성시각', '상태'];
const TODO_STATUSES = ['신규', '반영', '무시'];
const HISTORY_HEADERS = ['기록시각', '시험번호', '열', '이전값', '새값', '구분', '메일 날짜', '메시지ID', '메일 제목'];
const CELL_TEXT_LIMIT = 45000; // 셀 한 칸 한도(50000자)보다 조금 작게

// DRY_RUN 에서 탭이 아직 없을 때 쓰는 빈 탭 (읽기만 되고 아무것도 없음)
function virtualSheet(name) {
  return {
    isVirtual: true,
    getName: () => name,
    getLastRow: () => 1,
    getLastColumn: () => 0,
  };
}

// 탭이 없으면 만들고, 비어 있으면 머리글·드롭다운을 넣습니다. DRY_RUN 이면 바꾸지 않습니다.
// 머리글이 다르면: 확인 큐가 예전 형식이면 '확인 큐 (v1)' 로 이름을 바꿔 보관하고 새로 만듭니다.
// 반환: 탭 (DRY_RUN 이고 없으면 virtualSheet), 멈춰야 하면 null
function ensureTabWithHeaders(ss, name, headers, dropdown, dryRun, archiveOldFormat) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    if (dryRun) return virtualSheet(name);
    sheet = ss.insertSheet(name);
    writeHeaders(sheet, headers, dropdown);
    Logger.log(`'${name}' 탭을 만들었습니다.`);
    return sheet;
  }
  if (sheet.getLastRow() === 0) {
    if (!dryRun) writeHeaders(sheet, headers, dropdown);
    return sheet;
  }
  const have = sheet.getRange(1, 1, 1, headers.length).getValues()[0].map(v => String(v).trim());
  if (have.join('|') === headers.join('|')) return sheet;

  if (archiveOldFormat && have[0] !== headers[0]) {
    if (dryRun) {
      Logger.log(`DRY_RUN: '${name}' 이 예전 형식입니다. 실제 실행 때는 '${name} (v1)' 로 보관하고 새로 만듭니다.`);
      return virtualSheet(name);
    }
    let archiveName = `${name} (v1)`;
    if (ss.getSheetByName(archiveName)) archiveName = `${name} (v1 ${Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd-HHmmss')})`;
    sheet.setName(archiveName);
    const fresh = ss.insertSheet(name);
    writeHeaders(fresh, headers, dropdown);
    Logger.log(`예전 형식의 '${name}' 을 '${archiveName}' 로 보관하고 새 '${name}' 을 만들었습니다.`);
    return fresh;
  }
  Logger.log(`오류: '${name}' 탭의 머리글이 다릅니다. 기대: ${headers.join(', ')} / 현재: ${have.join(', ')}. 실행을 멈춥니다.`);
  return null;
}

// dropdown: { header, values } — 그 열 2행부터 드롭다운
function writeHeaders(sheet, headers, dropdown) {
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.setFrozenRows(1);
  if (dropdown) {
    const col = headers.indexOf(dropdown.header) + 1;
    const rule = SpreadsheetApp.newDataValidation().requireValueInList(dropdown.values, true).setAllowInvalid(false).build();
    sheet.getRange(2, col, Math.max(sheet.getMaxRows() - 1, 1), 1).setDataValidation(rule);
  }
}

function ensureQueueSheet(ss, dryRun) {
  return ensureTabWithHeaders(ss, CONFIG.QUEUE_SHEET_NAME, QUEUE_HEADERS, { header: '처리', values: QUEUE_DECISIONS }, dryRun, true);
}

function ensureTodoSheet(ss, dryRun) {
  return ensureTabWithHeaders(ss, CONFIG.TODO_SHEET_NAME, TODO_HEADERS, { header: '상태', values: TODO_STATUSES }, dryRun, false);
}

// ---------------------------------------------------------------------------
// 일정이력 (v2.1): 마스터의 일정 열이 마지막으로 어느 메일에서 정해졌는지 남깁니다. 아래에 덧붙이기만 합니다.
//   이 기록과 마스터 값이 같으면 "메일에서 온 값" → 새 메일이 바꿀 수 있음. 다르면 사람이 고친 값 → 확인 큐
//   구분: 예정 / 발송(결함리포트를 실제로 보낸 날) / Gemini
//         메일(v2.2: 시험안내일·WD·시험원·제품명)
// 반환: { of(시험번호) → { 열: { value, at, kind, seen: [그 열에 있었던 값] } }, record(...) }, 머리글이 다르면 null
// ---------------------------------------------------------------------------
function openScheduleHistory(ss, writer) {
  const sheet = ensureTabWithHeaders(ss, CONFIG.HISTORY_SHEET_NAME, HISTORY_HEADERS, null, writer.dryRun, false);
  if (!sheet) return null;
  const byTest = {}, testOfMail = {};   // testOfMail: 메시지ID → 시험번호
  const linkMail = (msgId, testNumber) => { if (msgId && !String(testNumber).startsWith('착수:')) testOfMail[msgId] = String(testNumber).trim().toUpperCase(); };
  const slot = t => (byTest[String(t).trim().toUpperCase()] = byTest[String(t).trim().toUpperCase()] || {});
  if (!sheet.isVirtual && sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, HISTORY_HEADERS.length).getValues().forEach(r => {
      const at = kstTimeMs(r[6]), value = historyValue(r[4]);
      if (!r[1] || !value || !at) return;
      const cols = slot(r[1]);
      linkMail(String(r[7]), r[1]);
      const seen = (cols[r[2]] ? cols[r[2]].seen : []).concat(historyValue(r[3]), value).filter(Boolean);
      if (!cols[r[2]] || at >= cols[r[2]].at) cols[r[2]] = { value, at, kind: String(r[5]), seen, msgId: String(r[7]) };
      else cols[r[2]].seen = seen;
    });
  }
  const text = d => Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
  const api = {
    of: testNumber => slot(testNumber),
    testOfMail: msgId => testOfMail[msgId] || '',
    // 착수 행에 시험번호가 붙으면(시작 안내 메일 또는 사람이 직접 입력, v2.3) 착수 기록을 그 시험번호로 옮김.
    // 착수 메일에서 온 그대로인 값만 옮기고, 사람이 고친 값은 옮기지 않음. 어느 행의 착수 메일인지 하나로 정해질 때만.
    // rows: 마스터의 행 [{ 시험번호, 시험시작일, … }] (시험번호가 빈 행도 포함)
    adoptAll: rows => {
      let linked = 0;
      Object.keys(byTest).filter(k => k.startsWith('착수:') && !Object.values(byTest[k]).some(h => testOfMail[h.msgId])).forEach(k => {
        const from = byTest[k], same = (row, c) => !from[c] || from[c].value === factText(c, row[c]);
        if (!from['시험시작일']) return;
        let hits = rows.filter(row => same(row, '시험시작일') && same(row, 'WD') && !isClosedStatus(row['상태']));
        if (hits.length > 1) hits = hits.filter(row => same(row, '시험원') && same(row, '제품명'));
        const testNumber = hits.length === 1 ? String(hits[0]['시험번호'] || '').trim().toUpperCase() : '';
        if (!testNumber) return;
        const have = slot(testNumber);
        Object.keys(from).filter(c => same(hits[0], c) && !have[c]).forEach(c => {
          const h = from[c];
          api.record({ testNumber, colName: c, before: '', value: h.value, kind: h.kind, mailDate: new Date(h.at), msgId: h.msgId, subject: '착수 메일' });
        });
        linked++;
      });
      if (linked) Logger.log(`착수 메일 ${linked}건의 기록을 시험번호에 연결했습니다.`);
      return linked;
    },
    // e: { testNumber, colName, before, value, kind, mailDate, msgId, subject }
    record: e => {
      const cols = slot(e.testNumber), at = Math.floor(e.mailDate.getTime() / 1000) * 1000, last = cols[e.colName];
      if (last && last.value === e.value && last.kind === e.kind && last.at >= at) return;   // 재시도로 같은 기록이 쌓이지 않게
      linkMail(e.msgId, e.testNumber);
      cols[e.colName] = { value: e.value, at, kind: e.kind, msgId: e.msgId, seen: (last ? last.seen : []).concat(historyValue(e.before), e.value).filter(Boolean) };
      writer.appendRow(sheet, [text(new Date()), e.testNumber, e.colName, toQueueCell(e.before), e.value, e.kind, text(e.mailDate), e.msgId, e.subject || ''],
                       { msgId: e.msgId, testNumber: e.testNumber, reason: `일정이력: [${e.colName}] ${e.kind}` });
    },
  };
  return api;
}

function historyValue(v) {
  return normalizeYmd(v) || String(v === null || v === undefined ? '' : v).trim();
}

// 시트의 시각(Date 또는 'yyyy-MM-dd HH:mm:ss', 서울 시각) → ms. 읽을 수 없으면 0
function kstTimeMs(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return v.getTime() || 0;
  const m = String(v || '').match(/^(\d{4}-\d{2}-\d{2})[ T](\d{1,2}):(\d{2}):(\d{2})/);
  return m ? new Date(`${m[1]}T${m[2].padStart(2, '0')}:${m[3]}:${m[4]}+09:00`).getTime() : 0;
}

// 처리로그의 `처리 시각` 은 메일을 받은 시각입니다. 확인 큐를 적용할 때 그 메일의 날짜를 찾는 데 씁니다
function mailDateFromLog(ss, msgId) {
  const logSheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
  if (!logSheet || logSheet.getLastRow() < 2) return null;
  const hit = logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 2).getValues().reverse().find(r => String(r[0]) === String(msgId));
  const ms = hit ? kstTimeMs(hit[1]) : 0;
  return ms ? new Date(ms) : null;
}

function clipText(s) {
  s = String(s === null || s === undefined ? '' : s);
  return s.length > CELL_TEXT_LIMIT ? s.slice(0, CELL_TEXT_LIMIT) + ' …(잘림)' : s;
}

// ---------------------------------------------------------------------------
// 메일 링크: 한 브라우저에 구글 계정이 여러 개면 /u/0 은 다른 계정일 수 있어 계정 이메일을 넣습니다 (2026-11-07 실환경).
// account 가 이메일 모양이 아니면 예전처럼 /u/0.
// ---------------------------------------------------------------------------
function mailThreadLink(threadId, account) {
  const acct = /^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$/.test(String(account || '')) ? String(account).toLowerCase() : '0';
  return `https://mail.google.com/mail/u/${acct}/#all/${threadId}`;
}

// 메일 링크에 넣을 계정: 스크립트 속성 MAIL_ACCOUNT, 없으면 CONFIG.MY_EMAIL
function mailAccount() {
  return getSetting('MAIL_ACCOUNT', CONFIG.MY_EMAIL);
}

// ---------------------------------------------------------------------------
// 확인 큐 행 (B2): 변경 1건당 1행. 순수 함수.
// items: [{ colName, current, value, reason }]
// ---------------------------------------------------------------------------
function buildQueueRows(opts) {
  const now = opts.now;
  const link = mailThreadLink(opts.threadId, opts.account);   // 보관함 메일도 열림
  const raw = clipText(typeof opts.llmRaw === 'string' ? opts.llmRaw : JSON.stringify(opts.llmRaw, null, 2));
  const items = opts.items.length ? opts.items : [{ colName: '', current: '', value: '', reason: opts.fallbackReason || '' }];
  return items.map((it, i) => [
    `Q-${opts.msgId}-${i + 1}`, now, opts.testNumber || '', opts.msgId, link,
    it.colName || '', toQueueCell(it.current), toQueueCell(it.value), it.reason || '', raw, '대기', '',
  ]);
}

function toQueueCell(v) {
  if (v === null || v === undefined) return '';
  const ymd = Object.prototype.toString.call(v) === '[object Date]' ? normalizeYmd(v) : null;
  return ymd || v;
}

// ---------------------------------------------------------------------------
// 할 일 (B1): LLM 의 `할일` → `할 일` 탭. 같은 시험번호·내용·기한이면 넣지 않습니다. 순수 함수.
// existingKeys: Set('시험번호|내용|기한' 과 이미 쓴 ID). 한 메일에서 여러 번 불러도 ID 가 겹치지 않습니다
// ---------------------------------------------------------------------------
function buildTodoRows(todos, testNumber, msgId, now, existingKeys) {
  const rows = [];
  (Array.isArray(todos) ? todos : []).forEach(t => {
    const content = t && t.내용 ? String(t.내용).trim() : '';
    if (!content) return;
    const due = normalizeYmd(t.기한) || '';
    const key = todoKey(testNumber, content, due);
    if (existingKeys.has(key)) return;
    existingKeys.add(key);
    let n = 1;
    while (existingKeys.has(`T-${msgId}-${n}`)) n++;
    existingKeys.add(`T-${msgId}-${n}`);
    rows.push([`T-${msgId}-${n}`, testNumber, content, due, msgId, now, '신규']);
  });
  return rows;
}

// ---------------------------------------------------------------------------
// 일정이 바뀌면 할 일의 기한도 맞춥니다 (v2.2). `신규` 인 행만 봅니다.
//   기한이 그 일정 열의 예전 값이고 마스터 값이 지금은 다르면 → 기한(과 내용에 적힌 그 날짜)을 마스터 값으로
//   옮긴 뒤 같은 할 일이 이미 있거나, 결함리포트를 이미 보냈거나, 날짜가 정해진 "날짜 확정 필요" 면 → 상태 `무시`
// ---------------------------------------------------------------------------
// 순수 함수. rows: [{ row, content, due, status, createdAt }] (시험 1건), hist: history.of(시험번호), master: { 열: 'yyyy-MM-dd' }
// 반환: [{ row, due, content } 또는 { row, status: '무시' }]
function planTodoUpdates(rows, hist, master) {
  const open = rows.filter(t => t.status === '신규');
  const plan = [];
  const taken = open.slice();
  open.forEach(t => {
    const close = () => { plan.push({ row: t.row, status: '무시' }); taken.splice(taken.indexOf(t), 1); };
    const s = compactLine(t.content);
    const undecided = s.match(/^([123]차결함|패치|시험시작일|시험종료일)날짜확정필요/);
    if (undecided) {
      const h = hist[undecided[1]];
      if (h && t.createdAt && h.at > t.createdAt) close();
      return;
    }
    const sent = s.match(/^([123])차결[함합]리포트(?:발송|송부)(?:예정|준비|진행)?$/);
    if (sent && hist[`${sent[1]}차결함`] && hist[`${sent[1]}차결함`].kind === '발송') { close(); return; }

    const cols = scheduleColumnsIn(s).concat(/회귀시험/.test(s) ? ['시험종료일'] : []);
    const col = t.due ? cols.find(c => hist[c] && hist[c].seen.includes(t.due)) : null;
    if (!col || !master[col] || master[col] === t.due) return;
    const content = replaceDateText(t.content, t.due, master[col]);
    const same = taken.some(o => o !== t && o.due === master[col] && compactLine(o.content) === compactLine(content));
    if (same) { close(); return; }
    plan.push({ row: t.row, due: master[col], content });
    t.due = master[col]; t.content = content;
  });
  return plan;
}

// 내용에 적힌 날짜 바꾸기: 2026-12-30 · 12/30(수) · 12월 30일(수)
function replaceDateText(text, from, to) {
  const [, fm, fd] = from.split('-').map(Number), [, tm, td] = to.split('-').map(Number);
  const day = '일월화수목금토'[new Date(`${to}T00:00:00Z`).getUTCDay()];
  const pad = n => String(n).padStart(2, '0');
  return String(text).split(from).join(to)
    .replace(new RegExp(`(^|\\D)0?${fm}/0?${fd}(?!\\d)(\\s*\\([월화수목금토일]\\))?`, 'g'), (m, a, w) => `${a}${pad(tm)}/${pad(td)}${w ? `(${day})` : ''}`)
    .replace(new RegExp(`(^|\\D)0?${fm}월\\s*0?${fd}일(\\s*\\([월화수목금토일]\\))?`, 'g'), (m, a, w) => `${a}${tm}월 ${td}일${w ? `(${day})` : ''}`);
}

function syncTodoDates(todoSheet, masterSheet, headers, colMap, writer, history) {
  if (todoSheet.isVirtual || todoSheet.getLastRow() < 2) return 0;
  const T = {}; TODO_HEADERS.forEach((h, i) => { T[h] = i; });
  const byTest = {};
  writer.getAllValues(todoSheet, TODO_HEADERS.length).slice(1).forEach((r, i) => {
    const testNumber = String(r[T['시험번호']]).trim().toUpperCase();
    if (!testNumber || r[T['상태']] !== '신규') return;
    (byTest[testNumber] = byTest[testNumber] || []).push({ row: i + 2, content: String(r[T['내용']]), due: normalizeYmd(r[T['기한']]) || '',
                                                           status: '신규', createdAt: kstTimeMs(r[T['생성시각']]) });
  });
  let changed = 0;
  Object.keys(byTest).forEach(testNumber => {
    const hist = history.of(testNumber);
    const row = findRowByTestNumber(masterSheet, colMap['시험번호'], testNumber, CONFIG.DATA_START_ROW);
    if (!row) return;
    const now = getRowDataAsObject(masterSheet, row, headers, writer), master = {};
    LLM_DATE_COLUMNS.forEach(c => { master[c] = normalizeYmd(now[c]); });
    // v2.3: "WD 확인: 시트 … / 메일 …" 은 시트 값이 메일 값과 같아지면 닫음
    const settled = t => { const m = t.content.match(/^(\S+) 확인: 시트 [\s\S]* \/ 메일 ([\s\S]*?) — '/); return m && FACT_COLUMNS.includes(m[1]) && factText(m[1], now[m[1]]) === m[2]; };
    const done = byTest[testNumber].filter(settled);
    done.map(t => ({ row: t.row, status: '무시' })).concat(planTodoUpdates(byTest[testNumber].filter(t => !done.includes(t)), hist, master)).forEach(p => {
      const put = (h, v) => writer.setCell(todoSheet, p.row, T[h] + 1, v, { msgId: '', testNumber, colName: h, reason: '할 일: 바뀐 일정에 맞춤' });
      if (p.status) put('상태', p.status);
      else { put('기한', p.due); put('내용', p.content); }
      changed++;
    });
  });
  if (changed) Logger.log(`할 일 ${changed}건을 바뀐 일정에 맞췄습니다.`);
  return changed;
}

// v2.3: 시험을 못 찾았던 메일(시험번호 확인·마스터에 행 추가)이 처리되면 그 할 일을 닫음. `신규` 인 행만
function closeLookupTodos(todoSheet, writer, msgId, testNumber) {
  if (todoSheet.isVirtual || todoSheet.getLastRow() < 2) return;
  const T = {}; TODO_HEADERS.forEach((h, i) => { T[h] = i; });
  writer.getAllValues(todoSheet, TODO_HEADERS.length).forEach((r, i) => {
    if (i === 0 || String(r[T['출처 메시지ID']]) !== msgId || r[T['상태']] !== '신규' || !/^(시험번호 확인|마스터에 행 추가):/.test(String(r[T['내용']]))) return;
    writer.setCell(todoSheet, i + 1, T['상태'] + 1, '무시', { msgId, testNumber, colName: '상태', reason: '할 일: 시험을 찾아 메일을 처리함' });
  });
}

function todoKey(testNumber, content, due) {
  return [String(testNumber || '').trim().toUpperCase(), String(content || '').trim(), normalizeYmd(due) || ''].join('|');
}

function readTodoKeys(todoSheet) {
  const keys = new Set();
  if (todoSheet.isVirtual || todoSheet.getLastRow() < 2) return keys;
  todoSheet.getRange(2, 1, todoSheet.getLastRow() - 1, 4).getValues()
    .forEach(r => { if (r[0]) keys.add(String(r[0])); if (r[2]) keys.add(todoKey(r[1], r[2], r[3])); });
  return keys;
}

// ---------------------------------------------------------------------------
// 확인 큐 결정 반영 (B2)
// `처리` 가 적용/무시 이고 `처리시각` 이 빈 행을 처리합니다. 사람이 시트에서 바꾸면 onEdit 트리거가,
// 다른 프로그램(ATDT)이 바꾸면 매시간 실행(runProgressCheck) 시작 때 처리합니다.
// 적용: 마스터의 현재 값이 `기존값` 과 같을 때만 `제안값` 을 씁니다 (그사이 사람이 고쳤으면 덮어쓰지 않음).
// ---------------------------------------------------------------------------
function applyQueueDecisions(queueSheet, masterSheet, colMap, writer, ss, history) {
  if (queueSheet.isVirtual || queueSheet.getLastRow() < 2) return { applied: 0, ignored: 0, refused: 0 };
  const C = {}; QUEUE_HEADERS.forEach((h, i) => { C[h] = i; });
  const values = queueSheet.getRange(2, 1, queueSheet.getLastRow() - 1, QUEUE_HEADERS.length).getValues();
  const now = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
  const result = { applied: 0, ignored: 0, refused: 0 };

  values.forEach((r, i) => {
    const row = i + 2;
    const decision = String(r[C['처리']]).trim();
    if (r[C['처리시각']] !== '' || (decision !== '적용' && decision !== '무시')) return;
    const ctx = { msgId: r[C['메시지ID']], testNumber: r[C['시험번호']], colName: '처리시각', reason: `확인 큐 ${decision}` };

    if (decision === '무시') {
      writer.setCell(queueSheet, row, C['처리시각'] + 1, now, ctx);
      result.ignored++;
      return;
    }
    const refuse = (why) => {
      writer.setCell(queueSheet, row, C['처리'] + 1, '대기', Object.assign({}, ctx, { colName: '처리' }));
      writer.setCell(queueSheet, row, C['사유'] + 1, `${r[C['사유']]} / 적용 안 함(${now}): ${why}`, Object.assign({}, ctx, { colName: '사유' }));
      result.refused++;
    };

    const check = checkQueueApply(r[C['열']], r[C['기존값']], r[C['제안값']]);
    if (!check.ok) return refuse(check.reason);
    const testNumber = String(r[C['시험번호']]).trim();
    const masterRow = testNumber ? findRowByTestNumber(masterSheet, colMap['시험번호'], testNumber, CONFIG.DATA_START_ROW) : null;
    if (!masterRow) return refuse(`마스터에 ${testNumber || '시험번호'} 행이 없음`);
    if (!colMap[check.colName]) return refuse(`마스터에 '${check.colName}' 열이 없음`);
    const nowValue = writer.getCellValue(masterSheet, masterRow, colMap[check.colName]);
    if (!sameCellValue(nowValue, r[C['기존값']])) return refuse(`마스터 값이 바뀜 (현재: ${toQueueCell(nowValue) || '빈칸'})`);

    writer.setCell(masterSheet, masterRow, colMap[check.colName], check.value,
                   Object.assign({}, ctx, { colName: check.colName, reason: `확인 큐 적용 (${r[C['ID']]})` }));
    // v2.1: 사람이 받아들인 값도 메일에서 온 값으로 남겨, 다음 메일의 일정 변경이 다시 확인 큐로 오지 않게 합니다
    if (history && LLM_DATE_COLUMNS.includes(check.colName)) {
      const mailDate = mailDateFromLog(ss, r[C['메시지ID']]) || new Date(kstTimeMs(r[C['생성시각']]) || Date.now());
      history.record({ testNumber, colName: check.colName, before: nowValue, value: check.value, mailDate, msgId: r[C['메시지ID']],
                       kind: /실제 발송일/.test(String(r[C['사유']])) ? '발송' : '예정', subject: `확인 큐 적용 (${r[C['ID']]})` });
    }
    writer.setCell(queueSheet, row, C['처리시각'] + 1, now, ctx);
    result.applied++;
  });
  if (result.applied + result.ignored + result.refused > 0) {
    Logger.log(`확인 큐 결정 반영: 적용 ${result.applied} · 무시 ${result.ignored} · 적용 안 함 ${result.refused}`);
  }
  return result;
}

// 순수 함수: 확인 큐 한 행을 마스터에 적용해도 되는지 (사람이 제안값을 고쳤을 수도 있으니 다시 검사)
function checkQueueApply(colName, current, value) {
  const col = normalizeHeader(colName || '');
  if (!ALLOWED_COLUMNS.includes(col)) return { ok: false, reason: `'${col || '(열 없음)'}' 은 자동 적용할 수 없는 항목 — 직접 처리하세요` };
  const v = String(value === null || value === undefined ? '' : value).trim();
  if (col === '상태') {
    if (!VALID_STATUSES.includes(v)) return { ok: false, reason: `상태 허용값이 아님: ${v}` };
    return { ok: true, colName: col, value: v };
  }
  const ymd = normalizeYmd(value);
  if (!ymd) return { ok: false, reason: `날짜 형식(yyyy-MM-dd) 아님: ${v}` };
  return { ok: true, colName: col, value: ymd };
}

function sameCellValue(a, b) {
  const blank = x => x === null || x === undefined || String(x).trim() === '';
  if (blank(a) && blank(b)) return true;
  const da = normalizeYmd(a), db = normalizeYmd(b);
  if (da || db) return da === db;
  return String(a).trim() === String(b).trim();
}

// [트리거 3] 확인 큐 `처리` 를 바꾸면 바로 반영 (설치형 onEdit — installQueueEditTrigger 로 한 번 설치)
function onQueueEdit(e) {
  if (e && e.range && e.range.getSheet().getName() !== CONFIG.QUEUE_SHEET_NAME) return;
  withScriptLock('확인 큐 반영', () => {
    const ss = SpreadsheetApp.openById(getSpreadsheetId());
    const writer = createWriter(ss);
    if (!writer) return;
    if (writer.dryRun) { Logger.log('DRY_RUN: 확인 큐 결정은 반영하지 않습니다.'); return; }
    const queueSheet = ss.getSheetByName(CONFIG.QUEUE_SHEET_NAME);
    const masterSheet = ss.getSheetByName(CONFIG.MASTER_SHEET_NAME);
    if (!queueSheet || !masterSheet) return;
    const history = openScheduleHistory(ss, writer);
    if (!history) return;
    applyQueueDecisions(queueSheet, masterSheet, getColumnMap(masterSheet, CONFIG.HEADER_ROW), writer, ss, history);
  });
}

// 사람이 편집기에서 한 번 실행: 대상 시트에 onQueueEdit 트리거를 설치합니다 (이미 있으면 그대로).
function installQueueEditTrigger() {
  const exists = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'onQueueEdit');
  if (exists) { Logger.log('onQueueEdit 트리거가 이미 있습니다.'); return; }
  ScriptApp.newTrigger('onQueueEdit').forSpreadsheet(getSpreadsheetId()).onEdit().create();
  Logger.log(`onQueueEdit 트리거를 설치했습니다 (시트: ${getSpreadsheetId()}).`);
}
