const MASKED_PHONE = '***-****-****';
// 직급 후보. 긴 것을 앞에 둡니다 (같은 위치에서는 앞쪽 후보부터 맞춰 봄)
const TITLE_WORDS = '수석연구원|책임연구원|전임연구원|선임연구원|팀장|과장|대리|사원|책임|선임|수석|연구원|매니저|이사|대표|부장|차장';

// 1. 기존 진행 건의 기본 정보(년도, 기업명, 담당자) 파싱
// testNumber 를 주면 그 번호로, 없으면 제목의 번호로 년도를 정합니다 (A6: TTA-26-00001 → 2026)
function parseBasicInfo(subject, sender, body, testNumber) {
  const year = yearFromTestNumber(testNumber || (String(subject || '').match(CONFIG.TEST_NUM_REGEX) || [''])[0]);
  let company = "";
  const companyMatch = subject.match(/[a-zA-Z]+-\d{2}-\d+\s+([^,\[\]]+)/);
  if (companyMatch) company = companyMatch[1].trim(); 

  // 발신자 이름 및 이메일 추출
  let name = String(sender || '').trim();
  let email = "";
  const senderMatch = sender.match(/(.*?)\s*<(.+?)>/);
  if (senderMatch) {
    name = senderMatch[1].replace(/["'\\]/g, "").trim();   // 따옴표를 이스케이프한 이름(\"홍길동\")의 \ 도 지움
    email = senderMatch[2].trim();
  }
  // v2.2: 발신자 이름이 메일 주소나 회사 이름이면 본문에서 사람 이름을 찾습니다 ("가나다연구소 홍길동입니다", "홍길동 드림")
  if (name.includes('@')) { email = email || name; name = ''; }
  if (!/^[가-힣]{2,4}$/.test(name)) name = findPersonName(body, [company, name]) || name;

  // 연락처: 번호는 시트에 남기지 않고 자리만 표시합니다 (D2: 마스터 2행과 같은 ***-****-****)
  let phone = "";
  const phoneMatch = body.match(/(010|02|0[3-9]{1,2})[-.\s]?\d{3,4}[-.\s]?\d{4}|\*{3}[-_]\*{4}[-_]\*{4}/);
  if (phoneMatch) {
    phone = MASKED_PHONE;
  }

  // 직급 추출 (수석연구원, 책임연구원 등 복합 직급 우선 탐색)
  let title = "";
  // A5: 이름에 특수문자가 있어도 정규식이 깨지지 않게 이스케이프
  // D2: 본문에 여러 번 나오면 가장 긴 직급 (예: 인사말 "우사기 수석입니다" + 서명 "우사기 수석연구원" → 수석연구원)
  const titleRegex = new RegExp(escapeRegExp(name) + "\\s*(" + TITLE_WORDS + ")", "gi");
  const titles = [];
  let tm;
  while (name && (tm = titleRegex.exec(body)) !== null) titles.push(tm[1]);
  if (titles.length) {
    title = titles.sort((a, b) => b.length - a.length)[0];
  } else {
    // 발신자 이름과 붙어있지 않고 서명 등에 단독 기재된 경우 대비
    // v2.2: "최시험 책임님" 처럼 받는 사람을 부르는 말은 발신자의 직급이 아님. 이름을 알면 다른 사람의 직급을 붙이지 않음
    const altTitleMatch = name && /^[가-힣]{2,4}$/.test(name) ? null
      : body.match(new RegExp("([가-힣]{2,4})\\s+(" + TITLE_WORDS + ")(?!\\s*님|[가-힣])"));
    if (altTitleMatch) {
      if (!name) name = altTitleMatch[1];
      title = altTitleMatch[2];
    }
  }

  // 본문에 별도 기재된 이메일이 있다면 우선 보강
  const bodyEmailMatch = body.match(/이메일\s*:\s*([a-zA-Z0-9._-]+@[a-zA-Z0-9._-]+\.[a-zA-Z0-9._-]+)/i);
  if (bodyEmailMatch && (email.includes("tta.or.kr") || !email)) {
    email = bodyEmailMatch[1];
  }

  // D2: 마스터 2행과 같은 3줄 — "이름 직급" / 메일 / 전화번호(가림)
  const managerLines = [];
  const nameLine = [name, title].filter(Boolean).join(' ');
  if (nameLine) managerLines.push(nameLine);
  if (email) managerLines.push(email);
  if (phone) managerLines.push(phone);

  const managerInfo = managerLines.join("\n");

  return { '년도': year, '기업명': company, '담당자': managerInfo };
}

// 업체 메일 본문에서 보낸 사람 이름. 회사 이름 뒤의 "○○○입니다" 또는 맺음말 "○○○ 드림" 만 봅니다. 없으면 '' (순수 함수)
function findPersonName(body, companies) {
  const names = companies.map(normalizeCompanyName).filter(n => n.length >= 2);
  const isCompany = n => names.some(c => c.includes(n));
  const lines = String(body || '').split(/\r?\n/).map(l => l.trim()).filter(Boolean);
  for (const l of lines.slice(0, 5)) {
    const m = l.match(new RegExp('^(.*?)\\s([가-힣]{2,4})\\s*(?:' + TITLE_WORDS + ')?\\s*입니다'));
    if (m && names.some(c => normalizeCompanyName(m[1]).includes(c)) && !isCompany(m[2])) return m[2];
  }
  for (const l of lines) {
    const m = l.match(/^([가-힣]{2,4})\s*(?:드림|올림|배상)\.?$/);
    if (m && !isCompany(m[1])) return m[1];
  }
  return '';
}

// A6: 시험번호의 두 자리 년도 → 4자리 (시험번호가 없으면 빈칸)
function yearFromTestNumber(testNumber) {
  const m = String(testNumber || '').match(/-(\d{2})-/);
  return m ? 2000 + Number(m[1]) : '';
}

// 2. 신규 착수 메일 내용 파싱
// v2.2: 시험안내일은 여기서 정하지 않습니다 (시험안내일 = "GS시험 일정 안내" 메일을 보낸 날, parseMasterFacts)
function parseInitiationEmail(sender, body, date, subject) {
  body = String(body || '').replace(/\*/g, '');   // 굵은 글씨는 텍스트 본문에 *로 남음
  // 상담자: 한글과 공백만 남긴 후 첫 번째 단어(이름)만 추출 (직급, 센터 등 제거)
  let rawCounselor = sender.split('<')[0].replace(/[^가-힣\s]/g, "").trim();
  let counselor = rawCounselor.split(/\s+/)[0]; 
  
  // 시험시작일 및 WD 추출
  let startDate = "";
  let wd = "";
  const startMatch = body.match(/시\s*작\s*일\s*:\s*(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일.*?(\d+)\s*WD/);
  
  if (startMatch) {
    startDate = `${startMatch[1]}-${startMatch[2].padStart(2, '0')}-${startMatch[3].padStart(2, '0')}`;
    wd = startMatch[4];
  } else {
    const altMatch = body.match(/(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일/);
    if (altMatch) startDate = `${altMatch[1]}-${altMatch[2].padStart(2, '0')}-${altMatch[3].padStart(2, '0')}`;
  }

  // 시험원 추출: "최시험 책임연구원(PL), 메일, 전화" 목록이 있으면 그것만, 없으면 이름+직급
  let testers = parseTesters(body);
  if (!testers.length) {
    const testerRegex = /([가-힣]{2,4})\s*(책임|전임|선임|수석)/g;
    let match;
    while ((match = testerRegex.exec(body)) !== null) {
      if (!counselor.includes(match[1]) && !testers.includes(match[1])) testers.push(match[1]);
    }
  }

  const end = parseScheduleDates(body, date, subject).dates.find(d => d.colName === '시험종료일');
  const out = {
    '상담자': counselor,
    '시험시작일': startDate,
    'WD': wd || parseWorkingDays(body, date),
    '시험원': testers.join('\n'), 
    '상태': '접수'
  };
  const company = parseCompanyFromInitiation(subject, body), product = parseProductName(body);
  if (company) out['기업명'] = company;
  if (product) out['제품명'] = product;
  if (end) out['시험종료일'] = end.value;
  return out;
}

// 착수 메일의 기업명: 제목 "… 시작 안내 - 주식회사 가나다" 또는 본문 "안내 드린대로 주식회사 가나다에서 신청하신". 없으면 ''
function parseCompanyFromInitiation(subject, body) {
  const tail = (String(subject || '').split(/시작\s*안내/)[1] || '').replace(CONFIG.TEST_NUM_REGEX, '').replace(/^[\s\-_:,[\]]+|[\s\]]+$/g, '');
  if (tail) return tail.split(/[,\]]/)[0].trim();
  const m = String(body || '').match(/안내\s*드린\s*대로\s*([^\n,.]{2,30}?)에서\s*신청하신/);
  return m && !/^귀사/.test(m[1].trim()) ? m[1].trim() : '';
}

// ---------------------------------------------------------------------------
// 일정 말고 TTA 메일에 적힌 마스터 값 (v2.2). 순수 함수. 적혀 있지 않으면 그 키가 없습니다.
//   시험안내일: 업체에 시험 일정을 안내한 날 (isScheduleNoticeMail) / WD: 기간·시작일 줄의 WD / 시험원: [시험담당자] 목록 / 제품명: "귀사의 '○○ v1.0' GS 시험이"
// ---------------------------------------------------------------------------
const FACT_COLUMNS = ['시험안내일', 'WD', '시험원', '제품명'];
function parseMasterFacts(body, mailDate, subject) {
  const out = {};
  if (isScheduleNoticeMail(subject, body, mailDate)) out['시험안내일'] = kstYmd(mailDate);
  const wd = parseWorkingDays(body, mailDate), testers = parseTesters(body), product = parseProductName(body);
  if (wd) out['WD'] = Number(wd);
  if (testers.length) out['시험원'] = testers.join('\n');
  if (product) out['제품명'] = product;
  return out;
}

// "GS시험 일정 안내", 또는 결함리포트·패치 일정이 함께 적힌 "시험 시작 안내" (v2.3). 회신·전달, "인증 시작 안내"(착수), "패치 일정 안내" 는 아님
function isScheduleNoticeMail(subject, body, mailDate) {
  const s = compactLine(subject);
  if (/^(re|fwd?|전달)\s*:/i.test(String(subject || '').trim())) return false;
  if (/GS시험일정안내/i.test(s)) return true;
  return /시험시작안내/.test(s) && parseScheduleDates(body, mailDate, subject).dates.some(d => /^[123]차결함$|^패치$/.test(d.colName));
}

// "12/16(수)~01/05(화) 13WD" · "12월 15일(화)부터 총 13일 동안" · "시작일 : 2026년 10월 7일(수) , 25WD". 서로 다른 값이 있으면 '' (추측하지 않음)
function parseWorkingDays(body, mailDate) {
  const found = [];
  String(body || '').split(/\r?\n/).forEach(line => {
    const s = compactLine(line);
    if (/연장|추가|기존|당초/.test(s) || !findScheduleDates(s, mailDate).length) return;
    const m = s.match(/부터총?(\d{1,3})(?:일|WD)(?:동안|간)/i) || (/~|부터|시작일|시험기간/.test(s) ? s.match(/(?:^|\D)(\d{1,3})WD/i) : null);
    if (m && Number(m[1]) > 0 && !found.includes(String(Number(m[1])))) found.push(String(Number(m[1])));
  });
  return found.length === 1 ? found[0] : '';
}

// "- 최시험 책임(PL), 010-…, 메일" · "이시험 전임연구원, 메일, 전화". 이름만, 적힌 순서대로
function parseTesters(body) {
  const out = [];
  const re = /([가-힣]{2,4})\s*(?:책임|전임|선임|수석)(?:연구원)?\s*(?:\(\s*PL\s*\))?\s*,\s*(?=[\d*]{2,3}[-*.]|[A-Za-z0-9._%+-]+@)/g;
  let m;
  while ((m = re.exec(String(body || '').replace(/\*(?!\*)/g, ''))) !== null) if (!out.includes(m[1])) out.push(m[1]);
  return out;
}

function parseProductName(body) {
  const m = String(body || '').replace(/\*/g, '').match(/귀사의\s*['"‘“「『]\s*([^'"’”」』\n]{2,80}?)\s*['"’”」』]\s*(?:에\s*대한\s*|의\s*)?GS\s*시험/);
  return m ? m[1] : '';
}

// 같은 값인지 비교하고 일정이력에 남길 글자. WD 는 "13WD"(숫자만 쓰면 시트가 날짜로 바꿀 수 있음), 시험원은 순서와 관계없이
function factText(colName, v) {
  if (v === null || v === undefined || String(v).trim() === '') return '';
  if (colName === 'WD') return `${String(v).trim().replace(/\s*WD$/i, '')}WD`;
  if (colName === '시험원') return String(v).split(/[\n,]/).map(s => s.trim()).filter(Boolean).sort().join(', ');
  return normalizeYmd(v) || String(v).trim();
}

// 4번 패치: 전화번호 마스킹 (PII 보호)
function maskPhoneNumber(text) {
  if (!text) return text;
  // 010.1234.5678, 021234567, 010-1234-5678 등 다양한 형태 마스킹 처리
  return text.replace(/\b0\d{1,2}[-.\s)]?\d{3,4}[-.\s]?\d{4}\b/g, '***-****-****');
}

// 1번 패치 (1단계 C4 에서 다시 작성): 회신 메일의 이전 대화(인용문) 절삭
// 줄 단위로 보다가 인용 머리말이 나온 줄부터 끝까지 자릅니다.
//   - "-----Original Message-----" / "-----원본 메시지-----"
//   - Gmail: "… <a@b>님이 작성:" (두 줄로 꺾여도 인식), "On … wrote:"
//   - Outlook: "From:/보낸 사람:" 다음 4줄 안에 "Sent:/Date:/To:/보낸 날짜:/받는 사람:" 이 있는 머리말 묶음
//   - 줄 맨 앞의 ">" 인용
// "Forwarded message" / "전달된 메일" 표시 아래는 전달된 본문이므로 자르지 않습니다.
function cleanEmailBody(body) {
  if (!body) return "";
  const lines = String(body).replace(/\r\n?/g, '\n').split('\n');
  const FORWARD = /^-{3,}\s*(Forwarded message|전달된 메일|전달된 메시지)\s*-{3,}\s*$/i;
  const ORIGINAL = /^-{3,}\s*(Original Message|원본 메시지)\s*-{3,}\s*$/i;
  const HEADER_FROM = /^(From|보낸 사람|보낸사람|보내는 사람)\s*:/i;
  const HEADER_NEXT = /^(Sent|Date|To|Subject|보낸 날짜|받는 사람|날짜|제목)\s*:/i;

  let cut = lines.length;
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i].trim();
    const prev = i > 0 ? lines[i - 1].trim() : '';
    if (FORWARD.test(line)) break;
    if (ORIGINAL.test(line)) { cut = i; break; }
    if (/님이 작성:$/.test(line)) { cut = i; break; }
    if (/^작성:$/.test(line) && /님이$/.test(prev)) { cut = i - 1; break; }
    if (/^On .+ wrote:$/.test(line)) { cut = i; break; }
    if (/wrote:$/.test(line) && /^On /.test(prev)) { cut = i - 1; break; }
    if (HEADER_FROM.test(line) && lines.slice(i + 1, i + 5).some(l => HEADER_NEXT.test(l.trim()))) { cut = i; break; }
    if (/^>/.test(line)) { cut = i; break; }
  }
  return lines.slice(0, cut).join('\n').trim();
}

// 전달 메일인지 (제목이 Fwd/FW 이거나 본문에 전달 구분선이 있음)
function isForwardedMail(subject, cleanBody) {
  return /^(fwd?|전달)\s*:/i.test(String(subject || '').trim()) ||
    /^-{3,}\s*(Forwarded message|전달된 메일|전달된 메시지)\s*-{3,}\s*$/im.test(String(cleanBody || ''));
}

// 인용문을 자른 본문이 거의 비었는지 (공백을 뺀 글자가 5자 미만)
function isBodyNearlyEmpty(text) {
  return String(text || '').replace(/\s/g, '').length < 5;
}

// ---------------------------------------------------------------------------
// 일정 읽기 (3단계 v2.0·v2.1). 순수 함수.
//   띄어쓰기·전각 문자·기호가 달라도 읽도록 줄에서 공백을 모두 지운 뒤 "항목 1개 + 날짜 1개" 인 줄만 확정합니다.
//   애매한 줄은 추측하지 않고 lines 에만 남깁니다 → Gemini 도 못 읽으면 할 일로 알림 (findUnreadSchedule)
// ---------------------------------------------------------------------------
const SCHEDULE_DATE_SRC = '(?:(20\\d{2})[-./년])?(\\d{1,2})([-./월])(\\d{1,2})(?![\\d/]|건|개|명|회|%)일?(?:\\(?([월화수목금토일])(?:요일)?\\))?';
// 일정이 아니라 회신 기한·예전 일정·접속 안내일 수 있는 말
const SCHEDULE_AMBIGUOUS = /회신|까지|요청|기존|당초|변경전|이전일정|취소|조치|완료|관련|방화벽|중하루|가능기간|가능일/;
const SCHEDULE_BLOCK_TITLE = /^[^가-힣A-Za-z0-9]*(?:변경된?|전체)?시험일정(?:\(?(?:예정|변경|안)\)?)?[^가-힣A-Za-z0-9]*$/;

// 메일 1통의 일정. TTA 메일은 "[시험일정(예정)]" 아래에 항목을 적으므로, 이 묶음이 있으면 항목은 묶음 안에서만 읽습니다.
// 반환: {
//   notice   : 일정을 알리는 메일로 보임 (묶음이 있거나, 기간이 있거나, 항목+날짜 줄이 2개 이상이거나, 제목이 일정 안내)
//   dates    : [{ colName, value, kind: '예정'|'발송', sure }]  sure = 묶음 안에서 요일까지 맞은 날짜 (Gemini 가 달라도 이 값을 씀)
//   suspects : [{ colName, value, kind, reason }]   undecided: [{ colName, values }]  "12/22(화) 또는 12/23(수): 패치"
//   lines    : [{ text, dates }]  누락 검사용         promises : 업체가 "패치는 12월 23일에 진행하겠습니다" 처럼 쓴 줄
// }
function parseScheduleDates(body, mailDate, subject) {
  const found = [], undecided = [], lines = [], promises = [];
  const block = scheduleBlock(body, mailDate);
  let itemLines = 0, hasPeriod = false;

  const readLine = ({ text: raw, joined }, inBlock) => {
    const s = compactLine(raw);
    const dates = findScheduleDates(s, mailDate);
    if (!dates.length) return;
    const line = { text: raw.trim(), dates: dates.map(d => d.value) };
    const between = dates.length === 2 ? s.slice(dates[0].end, dates[1].start) : '';

    // 시험 기간: 12/16(수)~01/05(화) 13WD
    if (/^(부터)?[~\-](총)?$/.test(between) && /\dWD|시험기간|시험.*진행/i.test(s) &&
        !SCHEDULE_AMBIGUOUS.test(s.replace(/까지/g, '')) && dates[0].value <= dates[1].value) {
      hasPeriod = true;
      found.push(Object.assign({ colName: '시험시작일' }, dates[0]), Object.assign({ colName: '시험종료일' }, dates[1]));
      lines.push(line);
      return;
    }
    // 시험 시작: 12월 15일(화)부터 총 13일 동안
    if (dates.length === 1 && /시험/.test(s) && /^부터(총)?\d+(일|WD)/i.test(s.slice(dates[0].end))) {
      hasPeriod = true;
      found.push(Object.assign({ colName: '시험시작일' }, dates[0]));
      lines.push(line);
      return;
    }
    if (block && !inBlock) return;   // 묶음 밖의 "패치 관련 12/23 방화벽 개방" 같은 문장은 일정이 아님

    const cols = scheduleColumnsIn(s);
    if (!cols.length) return;
    itemLines++;
    if (!joined && cols.length === 1 && dates.length === 2 && /^(또는|혹은|이나|or)$/i.test(between)) {
      undecided.push({ colName: cols[0], values: line.dates });
      return;
    }
    lines.push(line);
    if (joined || cols.length !== 1 || dates.length !== 1 || SCHEDULE_AMBIGUOUS.test(s)) return;
    if (cols[0] === '패치' && /진행|하겠|예정|희망|가능/.test(s)) promises.push(line);
    found.push(Object.assign({ colName: cols[0], sure: inBlock && dates[0].hasWeekday }, dates[0]));
  };
  splitScheduleLines(body, mailDate).forEach(l => readLine(l, false));
  if (block) splitScheduleLines(block, mailDate).forEach(l => {
    // 기간 줄이 묶음 안에 있으면 위에서 이미 읽음
    if (!lines.some(x => x.text === l.text.trim())) readLine(l, true);
  });

  const isReply = /^(re|fwd?)\s*:/i.test(String(subject || '').trim());
  const titleNotice = !isReply && /일정안내/.test(compactLine(subject));
  const out = { notice: !!block || hasPeriod || itemLines >= 2 || titleNotice, dates: [], suspects: [], undecided: [], lines, promises };

  // 한 줄짜리는 맥락을 알 수 없어 확정하지 않음 (Gemini 에 맡김). 묶음 안이면 한 줄이어도 확정 (2차 결함리포트 메일은 패치 한 줄뿐)
  if (block || hasPeriod || itemLines >= 2) {
    out.undecided = undecided;
    LLM_DATE_COLUMNS.forEach(colName => {
      const hits = found.filter(f => f.colName === colName);
      if (!hits.length) return;
      const values = hits.map(h => h.value).filter((v, i, a) => a.indexOf(v) === i);
      if (values.length > 1) out.suspects.push({ colName, value: values[0], kind: '예정', reason: `메일에 날짜가 여러 개: ${values.join(', ')}` });
      else if (hits.some(h => !h.weekdayOk)) out.suspects.push({ colName, value: values[0], kind: '예정', reason: '메일의 날짜 표기나 요일이 맞지 않음' });
      else out.dates.push({ colName, value: values[0], kind: '예정', sure: hits.some(h => h.sure) });
    });
  }

  // "1차 결함리포트 송부" 메일: 보낸 날이 실제 발송일
  const sent = isReply ? null : sentReportRound(subject, body);
  if (sent) {
    const colName = `${sent.round}차결함`;
    const item = { colName, value: kstYmd(mailDate), kind: '발송', sure: true };
    out.dates = out.dates.filter(d => d.colName !== colName);
    out.suspects = out.suspects.filter(d => d.colName !== colName);
    if (sent.mismatch) out.suspects.push(Object.assign(item, { reason: `제목은 ${sent.round}차, 본문은 ${sent.mismatch}차 결함리포트` }));
    else out.dates.push(item);
  }
  return out;
}

// "[시험일정(예정)]" 다음 줄부터 "이후~ : 회귀 시험" 까지. 없으면 ''
function scheduleBlock(body, mailDate) {
  const all = String(body || '').split(/\r?\n/);
  const at = all.findIndex(l => SCHEDULE_BLOCK_TITLE.test(compactLine(l)));
  if (at < 0) return '';
  const picked = [];
  for (const l of all.slice(at + 1)) {
    const s = compactLine(l);
    if (!s) continue;
    if (/이후/.test(s) || s.length > 60) break;
    if (!findScheduleDates(s, mailDate).length && !scheduleColumnsIn(s).length) break;
    picked.push(l);
  }
  return picked.join('\n') || ' ';
}

// 결함리포트 송부 메일의 회차. "…, 1차 결함리포트 송부" · "[TTA] 결함리포트 송부 - 2차". 본문의 회차가 다르면 mismatch
function sentReportRound(subject, body) {
  const s = compactLine(subject);
  const m = s.match(/([123])차결[함합]리포트(?:송부|발송)/) || s.match(/결[함합]리포트(?:송부|발송)-?([123])차/);
  if (!m) return null;
  const b = compactLine(String(body || '').replace(/\r?\n/g, ' ')).match(/([123])차(?:\([^)]*\))?결[함합]리포트를?(?:송부|발송)/);
  return { round: m[1], mismatch: b && b[1] !== m[1] ? b[1] : null };
}

function kstYmd(date) {
  return new Date(date.getTime() + 9 * 60 * 60 * 1000).toISOString().slice(0, 10);
}

// 본문을 일정 줄로 나눕니다. 쉼표로 이어 쓴 일정은 따로, 표처럼 항목과 날짜가 다른 줄에 있으면 합쳐서(joined) 봅니다.
// joined 는 짝이 틀릴 수 있어 확정하지 않고 누락 검사에만 씁니다.
function splitScheduleLines(body, mailDate) {
  const parts = [];
  String(body || '').split('\n').forEach(line => {
    // "결함리포트 발송: (1차) 4/13(월), (2차) 4/16(목)" → 쉼표로 나눈 뒤에도 결함리포트 회차임을 알게
    const t = /결\s*[함합]\s*리포트/.test(line) ? line.replace(/\(\s*([123])\s*차\s*\)/g, '$1차 결함 ') : line;
    t.split(/[,;]|(?<=[다요])\.\s+/).forEach(p => { if (compactLine(p)) parts.push(p); });
  });
  const kind = t => {
    const s = compactLine(t);
    if (s.length > 25) return '';
    const dates = findScheduleDates(s, mailDate);
    if (!dates.length) return scheduleColumnsIn(s).length ? 'col' : '';
    return dates.length === 1 && s.length - (dates[0].end - dates[0].start) <= 2 ? 'date' : '';   // 날짜만 있는 줄
  };
  const out = [];
  for (let i = 0; i < parts.length; i++) {
    const a = kind(parts[i]), b = i + 1 < parts.length ? kind(parts[i + 1]) : '';
    if (a && b && a !== b) out.push({ text: `${parts[i].trim()} ${parts[++i].trim()}`, joined: true });
    else out.push({ text: parts[i], joined: false });
  }
  return out;
}

// 전각 → 반각, 보이지 않는 글자·공백 제거, 물결표·줄표 통일. 숫자 사이의 공백은 한 칸 남깁니다 ("12/22 1차" 가 "12/221차" 로 붙지 않게)
function compactLine(text) {
  return String(text || '').normalize('NFKC')
    .replace(/\*/g, '')   // 굵은 글씨: "*12월 15일(화)*부터 총 13일"
    .replace(/[\u00AD\u200B-\u200F\u2060\uFEFF]/g, '')
    .replace(/\s+/g, (sp, i, all) => (/\d/.test(all[i - 1] || '') && /\d/.test(all[i + sp.length] || '') ? ' ' : ''))
    .replace(/[\u223C\u301C\u02DC]/g, '~')
    .replace(/[\u2010-\u2015\u2212]/g, '-')
    // 벌어진 숫자 붙이기: "12/2 8(월)" → 12/28, "1 2/28" → 12/28. "12/2 1차"·"12/2 9시" 는 그대로
    .replace(/(^|[^\d])(\d) (\d)(?=[\/월]\d)/g, '$1$2$3')
    .replace(/([\/월]\d) (\d)(?!\d|차|시|:\d\d)/g, '$1$2')
    .replace(/([\/월]\d{2})(?=\d{1,2}WD)/gi, '$1 ');
}

// 공백을 지운 줄에서 날짜 찾기. 년도가 없으면 메일 날짜에 가장 가까운 해 (12월 메일의 01/05 → 다음 해)
function findScheduleDates(s, mailDate) {
  const re = new RegExp(SCHEDULE_DATE_SRC, 'g');
  const out = [];
  let m;
  while ((m = re.exec(s)) !== null) {
    const [, year, mm, sep, dd, weekday] = m;
    // 년도도 요일도 없는 "1.2"·"3-4" 는 목차·버전 번호일 수 있어 날짜로 보지 않음
    if (!year && !weekday && (sep === '.' || sep === '-')) { re.lastIndex = m.index + 1; continue; }   // "1.12/22" 의 12/22 를 이어서 찾음
    if (m.index > 0 && /[\d.]/.test(s[m.index - 1])) {
      // 앞이 숫자로 이어지면 (예: v1.12/3) 날짜로 보지 않음. "1.12/22" 같은 목록 번호는 허용
      if (!/(^|[^\d.v])\d{1,2}\.$/i.test(s.slice(0, m.index))) continue;
    }
    const value = year ? normalizeYmd(`${year}-${mm}-${dd}`) : nearestYmd(Number(mm), Number(dd), mailDate);
    if (!value) continue;
    // 요일이 다르거나, 날짜 뒤에 숫자 하나가 떨어져 있으면 ("12월 2일 8") 확실하지 않은 날짜 → 확인 큐
    const looseDigit = !weekday && /^ ?\d(?!\d|차|시|:\d\d)/.test(s.slice(re.lastIndex));
    const weekdayOk = !looseDigit && (!weekday || '일월화수목금토'[new Date(`${value}T00:00:00Z`).getUTCDay()] === weekday);
    out.push({ value, weekdayOk, hasWeekday: !!weekday, start: m.index, end: re.lastIndex });
  }
  return out;
}

function nearestYmd(month, day, mailDate) {
  const base = mailDate.getTime();
  const y = mailDate.getUTCFullYear();
  const c = [y - 1, y, y + 1].map(yy => normalizeYmd(`${yy}-${month}-${day}`)).filter(Boolean)
    .sort((a, b) => Math.abs(new Date(`${a}T00:00:00Z`).getTime() - base) - Math.abs(new Date(`${b}T00:00:00Z`).getTime() - base));
  return c[0] || null;
}

// 공백을 지운 줄에 나온 일정 열. '결합' 은 자주 나는 오타
function scheduleColumnsIn(s) {
  const cols = [];
  const re = /([123])차(?:결[함합]|리포트)/g;
  let m;
  while ((m = re.exec(s)) !== null) if (!cols.includes(`${m[1]}차결함`)) cols.push(`${m[1]}차결함`);
  if (/패치/.test(s)) cols.push('패치');
  if (/시험시작일|시험개시일/.test(s)) cols.push('시험시작일');
  if (/시험종료일?/.test(s)) cols.push('시험종료일');
  return cols;
}

// 일정 줄 가운데 날짜가 반영(또는 확인 큐·시트의 기존 값)에 하나라도 없는 줄. 일정 안내인데 읽은 줄이 없으면 빈 줄 1개
function findUnreadSchedule(schedule, check, currentRowData) {
  if (!schedule.notice) return [];
  const known = check.updates.concat(check.queued).map(u => u.value).concat(check.handled || [])
    .concat(LLM_DATE_COLUMNS.map(c => normalizeYmd(currentRowData[c]))).filter(Boolean);
  if (!schedule.lines.length && schedule.undecided.length) return [];
  if (!schedule.lines.length) return check.updates.concat(check.queued).some(u => LLM_DATE_COLUMNS.includes(u.colName)) ? [] : [''];
  return schedule.lines.filter(l => l.dates.some(d => !known.includes(d))).map(l => l.text);
}

// ---------------------------------------------------------------------------
// 시험시작 안내 메일 (2단계 v1.9). 순수 함수.
//   "[TTA] TTA-26-00102 ㈜라마바연구소, GS시험 시작 안내" 같은 제목: 시험번호가 처음 나오는 메일이라 착수 행과 맞춥니다.
// ---------------------------------------------------------------------------
// Re:/Fwd:/RE:/FW: 가 아니고, "시험 시작 안내" 를 포함하고, 시험번호가 있으면 true
function isTestStartNotice(subject) {
  const s = String(subject || '').trim();
  if (/^(Re|Fwd|FW|FWD)\s*:/i.test(s)) return false;
  return /시험\s*시작\s*안내/.test(s) && CONFIG.TEST_NUM_REGEX.test(s);
}

// 시험번호 뒤부터 첫 `,` 또는 ` - ` 앞까지가 기업명
//   "[TTA] TTA-26-00105 파하산업 ㈜, R&D 검증 시험 시작 안내" → "파하산업 ㈜"
function parseCompanyFromStartSubject(subject, testNumber) {
  const s = String(subject || '');
  if (!testNumber) return '';
  const m = s.match(new RegExp(escapeRegExp(testNumber), 'i'));
  if (!m) return '';
  const rest = s.slice(m.index + m[0].length);
  return rest.split(/,|\s-\s|\s+GS\s*시험/)[0].trim();
}

// 기업명 비교용: ㈜ · (주) · 주식회사 · 공백 · 쉼표 를 빼고 소문자로 (순수 함수)
function normalizeCompanyName(name) {
  return String(name || '')
    .replace(/㈜|\(\s*주\s*\)|（\s*주\s*）|주식회사/g, '')
    .replace(/[\s,]/g, '')
    .toLowerCase();
}
