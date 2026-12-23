// 테스트용 고정 데이터.
// ⚠️ 메일 본문은 코드의 정규식에 맞춰 만든 **가상 예시**입니다. 실제 메일에서 뽑은 익명화 본문으로
//    바꾸거나 추가해 주세요 (이름·회사·주소·번호는 가짜로 바꿔서).
// 마스터 헤더: 실제 시트 1행 (A~AO, 2026-11-06 받음).
const { FakeSheet, FakeSpreadsheet } = require('./harness');

const CONFIG_SRC = require('fs').readFileSync(require('path').join(__dirname, '..', 'Config.gs'), 'utf8');
const LIVE_ID = CONFIG_SRC.match(/SPREADSHEET_ID: '([^']+)'/)[1]; // Config.gs 의 값을 그대로 씀
const MY_EMAIL = CONFIG_SRC.match(/MY_EMAIL: '([^']+)'/)[1];
const COPY_ID = 'COPY-SHEET-ID';

const MASTER_HEADERS = [
  '구분', '년도', '번호', '시험번호', '상태', '잔여일자', '기업명', '제품명', '배정', '담당자 (고객사 연락처/직함)',
  '상담자', '시험원', 'WD', '신청일', '계약일', '시험안내일', '환경구성일', '시험시작일', '시험종료일', '시험중단일',
  '시험재개일', '기능 리스트 검토', '기능 리스트 회신', '설치일', '1차결함', '2차결함', '3차결함', '패치', '진행증 요청', '종료일 변경제출',
  '진행증 도착', '장비반출 안내', '장비반출', '결과 온/오프', '결과확인 발송일', '합격서 발송일 (의뢰)', '명세 발송일 (입금확인)', '저작권 확인서 제출일', 'ICM 등록일', '현장시험',
  '진행상황 (비고 및 메모)',
];
const col = name => MASTER_HEADERS.findIndex(h => h.split('(')[0].trim() === name) + 1;

// KST 자정 Date (시트에서 날짜 칸을 읽으면 이런 Date 가 나옵니다)
const kstDate = ymd => new Date(`${ymd}T00:00:00+09:00`);

// opts.formulaTo: F열(잔여일자)에 수식 결과가 이 행까지 차 있다고 가정 (실제 시트는 978행)
// opts.rows: 3행부터 넣을 행 객체 목록 { 헤더키: 값 }
function makeMaster(opts) {
  opts = opts || {};
  const rows = [MASTER_HEADERS.slice()];
  rows.push(exampleRow()); // 2행 = 예시 데이터 (실제 시트 2행과 같은 모양)
  (opts.rows || []).forEach(obj => {
    const r = MASTER_HEADERS.map(() => '');
    Object.keys(obj).forEach(k => { r[col(k) - 1] = obj[k]; });
    rows.push(r);
  });
  const sheet = new FakeSheet('마스터', rows);
  // 수식 칸: 값은 "" 로 보이지만 getLastRow() 에는 잡힙니다 (실제 시트와 같음)
  if (opts.formulaTo) for (let r = 2; r <= opts.formulaTo; r++) sheet.markFormula(r, col('잔여일자'));
  return sheet;
}

// 실제 시트 2행 (예시). 시험번호가 TTA-26-00001 이므로 테스트의 진행 건과 겹치지 않게 예시 번호만 바꿉니다.
function exampleRow() {
  const r = MASTER_HEADERS.map(() => '');
  const set = (k, v) => { r[col(k) - 1] = v; };
  set('구분', 'GS'); set('년도', 2026); set('번호', '예시'); set('시험번호', 'TTA-00-00000'); set('잔여일자', 55);
  set('기업명', '주식회사 홍길동'); set('제품명', '홍길동 솔루션 v1.0');
  set('담당자', '김고객 팀장(개발본부)\nkim@honggildong.example\n***-****-****');
  set('상담자', '김시험'); set('시험원', '홍길동'); set('WD', 50);
  set('시험안내일', kstDate('2026-10-30')); set('시험시작일', kstDate('2026-11-08')); set('시험종료일', kstDate('2026-12-31'));
  set('설치일', kstDate('2026-11-09')); set('1차결함', kstDate('2026-11-26')); set('2차결함', kstDate('2026-12-10')); set('패치', kstDate('2026-12-22'));
  return r;
}

function makeSpreadsheet(id, master, extra) {
  const sheets = [
    master || makeMaster(),
    new FakeSheet('처리로그', [['메시지ID', '처리 시각', '결과']]),
    new FakeSheet('확인 큐', []),
  ].concat(extra || []);
  return new FakeSpreadsheet(id, sheets);
}

const MAIL = {
  init1: {
    id: 'init-1', subject: 'GS 시험 인증 시작 안내', from: '김상담 책임 <counsel@tta.or.kr>',
    date: '2026-11-05T09:00:00+09:00',
    body: '안녕하세요. GS 인증 시험 시작을 안내드립니다.\n\n시작일: 2026년 11월 10일 (월), 기간 20 WD\n\n시험원: 이시험 선임, 박시험 책임\n',
  },
  init2: {
    id: 'init-2', subject: 'GS 시험 인증 시작 안내', from: '최상담 수석 <counsel2@tta.or.kr>',
    date: '2026-11-05T10:00:00+09:00',
    body: '시작일: 2026년 11월 17일 (월), 기간 15 WD\n시험원: 정시험 전임\n',
  },
  progress1: {
    id: 'prog-1', subject: '[GS] TTA-26-00001 가나다소프트, 1차 결함리포트 회신', from: '홍길동 <hong@ganada.example>',
    date: '2026-11-06T14:00:00+09:00',
    body: '안녕하세요. 가나다소프트 홍길동입니다.\n1차 결함 조치 후 패치는 2026년 11월 20일에 전달드리겠습니다.\n\n홍길동 선임연구원\n연락처: 010.1234.5678\n',
  },
  progress2: {
    id: 'prog-2', subject: 'Re: [GS] TTA-26-00001 가나다소프트, 일정 문의', from: '홍길동 <hong@ganada.example>',
    date: '2026-11-06T15:00:00+09:00',
    body: '종료 일정은 추후 공유드리겠습니다.\n',
  },
  noRow: {
    id: 'prog-9', subject: '[GS] TTA-26-09999 없는회사, 문의', from: '누군가 <a@b.example>',
    date: '2026-11-06T16:00:00+09:00', body: '문의드립니다.\n',
  },
};

// 인용문 절삭 케이스 (C4). expected = 1단계 이후 기대값
const QUOTE_CASES = [
  { name: 'Gmail 한국어 "…님이 작성:"', body: '확인했습니다.\n\n2026년 11월 5일 (목) 오후 3:00, 홍길동 <a@b.example>님이 작성:\n> 이전 내용 1차결함 2026-11-01', expected: '확인했습니다.' },
  { name: 'Outlook "-----원본 메시지-----"', body: '패치 보냈습니다.\n\n-----원본 메시지-----\n보내는 사람: x\n시험종료일 2026-12-01', expected: '패치 보냈습니다.' },
  { name: '영문 "From:" 헤더', body: 'Patch sent.\n\nFrom: Kim <k@x.example>\nSent: Monday\nold text', expected: 'Patch sent.' },
  { name: '"Forwarded message" 아래는 자르지 않음', body: '참고 바랍니다.\n\n---------- Forwarded message ---------\nFrom: 업체 <c@x.example>\n시작일: 2026년 11월 10일', expected: '참고 바랍니다.\n\n---------- Forwarded message ---------\nFrom: 업체 <c@x.example>\n시작일: 2026년 11월 10일' },
  { name: '본문 중간의 ">" 는 인용 아님', body: '응답시간 기준은 > 3초 입니다. 패치는 11/20 예정입니다.', expected: '응답시간 기준은 > 3초 입니다. 패치는 11/20 예정입니다.' },
  { name: '본문 첫 줄 "On 11/10 …" 은 인용 아님', body: 'On 11/10 we will deliver the patch.\nThanks\n\nOn Tue, Nov 4, 2026 Kim wrote:\n> old', expected: 'On 11/10 we will deliver the patch.\nThanks' },
];

// 실제 메일 형식 (D2). 업체명·시험번호·이름·연락처는 모두 가짜입니다. 본문은 getPlainBody() 처럼 CRLF 그대로입니다.
const REAL_MAIL = {
  schedule: {
    id: 'real-1',
    subject: "RE: [TTA] TTA-26-00002 주식회사 치이카와, GS시험 일정 회신 및 결함 대응 계획",
    from: "­김시험 전임 시험센터 <tester1@tta.or.kr>",
    to: "­김시험 전임 시험센터 <tester1@tta.or.kr>",
    date: "2026-10-30T16:56:47+09:00",
    body: "안녕하세요. 주식회사 치이카와 개발팀 우사기 수석입니다.\r\n\r\n당사 '치이카와 보안 관제 솔루션 v2.0'의 GS인증 시험과 관련하여, 유선 협의드린 결함 리포트 발행 및 패치 일정을 다음과 같이\r\n확정하여 회신드립니다.\r\n\r\n1. 1차 결함리포트 발송일: 2026-11-27\r\n2. 2차 결함리포트 발송일: 2026-12-11\r\n3. 패치 버전 제출일: 2026-12-23\r\n4. 3차 결함리포트 발송일: 2026-12-30\r\n\r\n해당 일정에 맞추어 결함 분석 및 수정 패치 제출을 차질 없이 진행하겠습니다.\r\n감사합니다.\r\n\r\n---\r\n우사기 수석연구원 / 주식회사 치이카와\r\n연락처: 010-3333-4444\r\n이메일: usagi@chiikawa.example\r\n\r\n-------------------------------------------------------------------------\r\n-----------------------\r\n*한국정보통신기술협회(TTA)*\r\n시험센터\r\n\r\n김시험 전임\r\n\r\n(00000) 서울시 가나구 다라로 1\r\n\r\nMobile : 010-1111-2222                   Email : tester1@tta.or.kr\r\n-------------------------------------------------------------------------\r\n-----------------------\r\n",
  },
};

// 일정 안내 메일 형식 (v2.0). 업체명·시험번호·이름·주소는 모두 가짜. 서명과 인용문은 뺐습니다
REAL_MAIL.notice0101 = {
  id: 'real-0101', subject: '[TTA] TTA-26-00101 가나다조경 주식회사, GS시험 일정 안내',
  from: '\u00AD김시험 전임 시험센터 <tester1@tta.or.kr>', to: 'customer1@vendor1.example', date: '2026-12-17T16:29:06+09:00',
  body: ['안녕하세요.', '한국정보통신기술협회 시험센터 김시험입니다.', '', '귀사에서 신청하신 GS시험에 대해',
    '12/16(수)~01/05(화) 13WD 동안 진행될 예정입니다.', '시험일정은 아래와 같으니 업무에 참고하시기 바랍니다.', '',
    '[시험일정(예정)]', '- 12/22(화) : 1차 결함리포트 발송', '- 12/28(월) : 2차 결함리포트 발송', '- 12/30(수) : 패치', '- 이후~ : 회귀 시험', '',
    '시험 진행 정도에 따라 일정은 변경될 수 있으며, 패치는 해당일 오전 9시부터 오후 6시까지입니다.', '감사합니다.', '김시험 드림.'].join('\r\n'),
};
REAL_MAIL.notice0102 = {
  id: 'real-0102', subject: '[TTA] TTA-26-00102 ㈜라마바연구소, GS시험 일정 안내',
  from: '\u00AD이시험 책임 시험센터 <tester2@tta.or.kr>', to: 'customer2@vendor2.example', date: '2026-12-07T14:20:10+09:00',
  body: ['안녕하세요.', '귀사에서 신청하신 GS시험에 대해', '12/04(금)~12/28(월) 16WD 동안 진행될 예정입니다.', '',
    '[시험일정(예정)]', '- 12/14(월) : 1차 결함리포트 발송', '- 12/17(목) : 2차 결함리포트 발송', '- 12/22(화) : 패치', '- 이후~ : 회귀 시험'].join('\r\n'),
};

// 단계별 메일 (v2.1, 2026-12-22 실제 메일의 형식. 업체명·시험번호·이름·주소는 모두 가짜)
const sentBody = (round, items, extra) => ['안녕하세요.', `귀사에서 신청하신 GS시험인증에 대하여 ${round}차\u00A0결함리포트를 송부드립니다.`, '',
  '송부해드린\u00A0결함리포트를 검토하신 후\u00A0패치일(9시~18시)에 패치를 진행해주시기 바랍니다.', '', '[시험일정(예정)]']
  .concat(items, ['- 이후~ : 회귀 시험', ''], extra || [], ['감사합니다.']).join('\r\n');
const TTA_ME = '김시험 전임 시험센터 <tester1@tta.or.kr>', TTA_PL = '이시험 책임 시험센터 <tester2@tta.or.kr>';
Object.assign(REAL_MAIL, {
  start0101: { id: 'real-0101-0', subject: '[TTA] TTA-26-00101 가나다조경 주식회사, GS시험 시작 안내', from: TTA_PL, date: '2026-11-24T09:30:00+09:00',
    body: '안녕하세요.\r\n귀사가 신청하신 GS시험이 12월 15일(화)부터 총 13일 동안 진행될 예정입니다.\r\n관련하여 시험 담당자 및 시험 관련 안내 드립니다.' },
  first0101: { id: 'real-0101-1', subject: 'TTA-26-00101 ㈜가나다조경, 1차 결함리포트 송부', from: TTA_ME, date: '2026-12-22T16:37:00+09:00',
    body: sentBody(1, ['- 12/28(월) : 2차 결함리포트 발송', '- 12/30(수) : 패치'], ['보안성 결함 패치 관련하여 12/23(수) 1일간 원격 접속을 위한 방화벽을 개방하겠습니다.']) },
  first0102: { id: 'real-0102-1', subject: '[TTA] TTA-26-00102 ㈜라마바연구소, 1차 결함리포트 송부', from: TTA_PL, date: '2026-12-14T17:52:00+09:00',
    body: sentBody(1, ['- 12/17(목) : 2차 결함리포트 발송', '- 12/22(화) : 패치']) },
  second0102: { id: 'real-0102-2', subject: '[TTA] TTA-26-00102 ㈜라마바연구소, 2차 결함리포트 송부', from: TTA_PL, date: '2026-12-18T17:30:00+09:00',
    body: sentBody(2, ['- 12/22(화) 또는 12/23(수): 패치']) },
  patchReply0102: { id: 'real-0102-3', subject: 'RE: [TTA] TTA-26-00102 ㈜라마바연구소, 2차 결함리포트 송부', from: '라마바연구소 <customer2@vendor2.example>', date: '2026-12-21T09:27:00+09:00',
    body: '보내주신 2차 결함리포트 확인했습니다. 패치는 12월 23일(수) 오전 9시부터 오후 6시 사이에 진행하겠습니다.' },
  first0103: { id: 'real-0103-1', subject: '[TTA] TTA-26-00103 (주)사아자아이티, 1차 결함리포트 송부', from: TTA_ME, date: '2026-11-24T17:02:00+09:00',
    body: sentBody(1, ['- 11/25(수) : 2차 결함리포트', '- 11/26(목) : 3차 결함리포트', '- 11/30(월) : 패치']) },
  second0103: { id: 'real-0103-2', subject: '[TTA] TTA-26-00103 (주)사아자아이티, 2차 결함리포트 송부', from: TTA_ME, date: '2026-11-25T17:00:00+09:00',
    body: sentBody(2, ['- 11/30(월) : 패치']) },
  again0103: { id: 'real-0103-3', subject: '[TTA] TTA-26-00103 (주)사아자아이티, 2차 결함리포트 송부', from: TTA_ME, date: '2026-11-26T16:07:00+09:00',
    body: sentBody(2, ['- 11/30(월) : 패치']) },
  changed0104: { id: 'real-0104-c', subject: 'Re: [TTA] TTA-26-00104 ㈜ 차카타소프트, 1차 결함리포트 송부', from: TTA_PL, date: '2026-10-16T11:11:00+09:00',
    body: '현재 기능 확인 진행 중이라 결함 리포트 발송 및 패치 일정을 조정하고자 합니다.\r\n변경된 전체적인 시험 일정(예정)은 아래 내용을 참고 부탁드립니다.\r\n\r\n[시험일정(예정)]\r\n- 10/19(월) 또는 10/20(화) : 2차 결함리포트 발송\r\n- 10/23(금) : 패치\r\n- 이후~ : 회귀 시험' },
  first0104: { id: 'real-0104-1', subject: '[TTA] TTA-26-00104 ㈜ 차카타소프트, 1차 결함리포트 송부', from: TTA_PL, date: '2026-10-07T17:37:00+09:00',
    body: sentBody(1, ['- 10/16(금) : 2차 결함리포트 발송', '- 10/21(수) : 패치']) },
  april: { id: 'real-april', subject: '[TTA] GS인증 일정 안내 및 희망 패치일 문의', from: '박시험 전임 <tester3@tta.or.kr>', date: '2026-04-08T15:32:00+09:00',
    body: '아래와 같이 예상 시험일정을 안내드리오니 업무에 참고하시기 바랍니다.\r\n시험기간: 2026/4/8 ~ 2026/4/24, 총 13WD\r\n결함리포트 발송: (1차) 4/13(월), (2차) 4/16(목) [상황에 따라 변동가능]\r\n원활한 회귀시험 진행을 위해 시험종료 4일 전까지만(패치 가능 기간: 4/20, 4/21 중 하루) 패치를 받고 있습니다.' },
});

// 착수부터 종료까지 한 건 (v2.2, 2026-12-23 실제 메일의 형식. 값은 모두 가짜). 굵은 글씨는 getPlainBody() 처럼 *로 감쌈
const NL = a => a.join('\r\n');
REAL_MAIL.full = {
  init: { id: 'full-0', subject: '[TTA] GS 시험 인증 시작 안내', from: '\u00AD박상담 전임 시험센터 <tester3@tta.or.kr>', date: '2026-11-16T10:00:00+09:00',
    body: NL(['안녕하세요.', '한국정보통신기술협회 박상담입니다.', '', "귀사의 *'모바일 알림 시스템 v1.0'* GS 시험이 *2026년 12월 1일(화)*부터 진행될 예정입니다.",
      '시험 기간은 *12/1 ~ 12/14 (10WD)* 이며, 시험 담당자 및 시험 관련 안내드립니다.', '', '[시험담당자]',
      '- 이시험 책임연구원(PL), 010-1111-2222, tester2@tta.or.kr', '- 김시험 전임연구원, 010-3333-4444, tester1@tta.or.kr', '',
      '- 현장시험 예정 기간: 시험기간 중 1~2일', '- 작성일은 시험 시작일인 12/1으로 작성', '박상담 드림']) },
  start: { id: 'full-1', subject: '[TTA] TTA-26-00109 ㈜하늘바다소프트, GS시험 시작 안내', from: TTA_PL, date: '2026-11-24T09:30:00+09:00',
    body: NL(['안녕하세요.', '한국정보통신기술협회 시험센터 이시험입니다.', '', '귀사가 신청하신 GS시험이 *12월 1일(화)*부터 총 *10일* 동안 진행될 예정입니다.',
      '관련하여 시험 담당자 및 시험 관련 안내 드립니다.', '', '[시험담당자]', '- 이시험 책임(PL), 010-1111-2222, tester2@tta.or.kr',
      '- 정시험 전임, 010-5555-6666, tester4@tta.or.kr', '- 김시험 전임, 010-3333-4444, tester1@tta.or.kr', '', '이시험 책임']) },
  notice: { id: 'full-2', subject: '[TTA] TTA-26-00109 ㈜하늘바다소프트, GS시험 일정 안내', from: TTA_ME, date: '2026-12-01T17:39:00+09:00',
    body: NL(['귀사에서 신청하신 GS시험에 대해', '*12/02(수)~12/16(수) 11WD* 동안 진행될 예정입니다.', '', '[시험일정(예정)]', '- 12/04(금) : 1차 결함리포트 발송',
      '- 12/08(화) : 2차 결함리포트 발송', '- 12/10(목) : 패치', '- 이후~ : 회귀 시험', '', '김시험 전임']) },
  reply: { id: 'full-3', subject: 'Re: [TTA] TTA-26-00109 ㈜하늘바다소프트, GS시험 일정 안내', from: 'skysea@naver.example <skysea@naver.example>', to: TTA_ME, date: '2026-12-02T09:00:00+09:00',
    body: NL(['안녕하세요, 김시험 책임님.', '하늘바다소프트 홍길동입니다.', '일정 확인했습니다. 연락처 010-7777-8888', '', '홍길동 드림']) },
  first: { id: 'full-4', subject: '[TTA] TTA-26-00109 ㈜하늘바다소프트, 1차 결함리포트 송부', from: TTA_ME, date: '2026-12-03T17:00:00+09:00',
    body: sentBody(1, ['- 12/09(수) : 2차 결함리포트 발송', '- 12/11(금) : 패치']) },
};

module.exports = { LIVE_ID, MY_EMAIL, COPY_ID, MASTER_HEADERS, col, kstDate, makeMaster, makeSpreadsheet, MAIL, QUOTE_CASES, REAL_MAIL };
