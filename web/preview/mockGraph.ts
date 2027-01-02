import { DEFAULT_CONFIG } from '../../src/webparts/reportSorter/services/config';
import { buildPlanBook } from '../../src/webparts/reportSorter/services/ttBook';
import { demoDouble } from '../../src/webparts/reportSorter/services/ttDemo';
import { fakeCaAi } from '../../src/webparts/reportSorter/services/caDemo';
import { fakeCopilot } from '../../src/webparts/reportSorter/services/ttAiDemo';
import { TtSolver } from '../../src/webparts/reportSorter/services/ttSolve';
import { createLogWorkbook, loadExcelJS, loadWorkbook, sheetToRows } from '../../src/webparts/reportSorter/services/excelSplit';
import { colName, rangeStart } from '../../src/webparts/reportSorter/services/enrollment';
import { STUDENT_FILE_NAME as STUDENT_FILE, TEACHER_FILE_NAME as TEACHER_FILE } from '../../src/webparts/reportSorter/services/config';

const TEACHERS = ['김하늘', '이바다', '박구름', '정새봄', '한여름', '오가을', '윤겨울', '최가상', '서나래', '문다온'];
const STUDENTS = ['홍길동', '김나상', '이서연', '박지호', '최하은', '정도윤', '강서준', '조하린', '윤지우', '장다상'];

/** ?tt=1이면 관리자 전용 기능이 열리게 기본 관리자 계정으로 */
const MY_MAIL = (typeof location !== 'undefined' && new URLSearchParams(location.search).get('tt') === '1' && DEFAULT_CONFIG.feedbackEmail) || 'me@school.kr';
const ME = { id: 'u-me', displayName: '최가상(교육정보부)', mail: MY_MAIL, userPrincipalName: MY_MAIL };

/** ?seat=1: 자리 배치 미리보기(3-2반 27명, 지어낸 이름과 그림 얼굴, 내 OneDrive는 메모리) */
const SEAT_DEMO = typeof location !== 'undefined' && new URLSearchParams(location.search).get('seat') === '1';
/** ?tt=1: 시간표 짜기 미리보기(지어낸 60명·30개 반의 시간표). */
const TT_DEMO = typeof location !== 'undefined' && new URLSearchParams(location.search).get('tt') === '1';
/** 반 배정 미리보기도 가짜 원드라이브에 저장한다 */
const CA_DEMO = typeof location !== 'undefined' && new URLSearchParams(location.search).get('feature') === 'classAssign';
let ttBook: Promise<ArrayBuffer> | undefined;
const ttScheduleXlsx = async (): Promise<ArrayBuffer> => {
  let s = new TtSolver(demoDouble(), 6000, 2);
  // 다 들어간 것이 나올 때까지(컴퓨터 빠르기에 따라 한두 시간이 남기도 함)
  for (let seed = 3; seed < 9; seed++) {
    let r = s.step(500);
    while (!r.done) r = s.step(500);
    if (!r.miss) break;
    s = new TtSolver(demoDouble(), 6000, seed);
  }
  return buildPlanBook(demoDouble(), s.plan(), '지어낸 시간표');
};
const SEAT_NAMES = ['강이루', '고아람', '남다솜', '노을찬', '도하늘', '마루온', '차은호', '문가람', '민새솔', '박한결', '배다온', '서이든', '소예찬', '송아름', '신해솔', '안도담', '양하람', '여울찬', '오새벽', '한가온', '유하늘', '윤슬기', '은가비', '이든솔', '정한울', '채우리', '하도윤'];
const drive: { [path: string]: { id: string; eTag: string; text: string } } = {};
let driveN = 0;
async function facePng(n: number): Promise<Response> {
  const tone = [['#dfe4f7', '#8f98c9'], ['#e4f1ea', '#86b69c'], ['#fbeadd', '#d0a27d'], ['#f3e4f1', '#b98bb3'], ['#e2f0f5', '#83aebf']][n % 5];
  const cv = document.createElement('canvas');
  cv.width = 355;
  cv.height = 473;
  const g = cv.getContext('2d')!;
  g.fillStyle = tone[0];
  g.fillRect(0, 0, 355, 473);
  g.fillStyle = tone[1];
  g.beginPath();
  g.arc(178, 180, 82, 0, 7);
  g.fill();
  g.beginPath();
  g.ellipse(178, 473, 150, 170, 0, 0, 7);
  g.fill();
  return new Response(await new Promise<Blob | null>((ok) => cv.toBlob(ok, 'image/jpeg')), { status: 200, headers: { 'Content-Type': 'application/octet-stream' } });
}
async function seatRoute(u: string, method: string, raw: unknown): Promise<Response | undefined> {
  if (!SEAT_DEMO && !TT_DEMO && !CA_DEMO) return undefined;
  if (/^\/me\/drive/.test(u)) return json({ id: 'od1' });
  const item = (p: string): Response => json({ id: drive[p].id, name: p.split('/').pop(), eTag: drive[p].eTag, file: {}, parentReference: { driveId: 'od1' } });
  const put = async (p: string): Promise<Response> => {
    drive[p] = { id: drive[p] ? drive[p].id : `od-${++driveN}`, eTag: `"${++driveN}"`, text: await new Response(raw as BodyInit).text() };
    return item(p);
  };
  const byPath = /^\/drives\/od1\/root:\/([^:?]+)(:\/content)?/.exec(u);
  if (byPath) return method === 'PUT' ? put(byPath[1]) : !drive[byPath[1]] ? json({ error: { code: 'itemNotFound', message: 'x' } }, 404) : byPath[2] ? new Response(drive[byPath[1]].text) : item(byPath[1]);
  const byId = /^\/drives\/od1\/items\/(od-\d+)(\/content)?/.exec(u);
  if (byId) {
    const p = Object.keys(drive).filter((k) => drive[k].id === byId[1])[0];
    return method === 'PUT' ? put(p) : byId[2] ? new Response(drive[p].text, { headers: { 'Content-Type': 'application/octet-stream' } }) : item(p);
  }
  if (/02\. 학생 사진[^/]*\/\d{4}(\?|$)/.test(u)) return json({ id: 'photos', name: /(\d{4})(\?|$)/.exec(u)![1], folder: { childCount: 26 } });
  if (/\/items\/photos\/children/.test(u)) return json({ value: SEAT_NAMES.slice(0, 26).map((n, i) => ({ id: `pho-${i + 1}`, name: `302${i < 9 ? '0' : ''}${i + 1}_${n}.jpg`, file: {} })) });
  const ph = /\/items\/pho-(\d+)\/content/.exec(u);
  return ph ? facePng(Number(ph[1])) : undefined;
}

/** 내 설정 파일: 이 창에서만 기억한다(새로 고쳐도 남음). ?mine={...}은 처음 값, ?set={...}은 앱 설정에 얹을 값 */
async function myFile(u: string, method: string, raw: unknown, q: URLSearchParams): Promise<Response | undefined> {
  if (!/사용자 설정\/[^:/]+\.json|\/items\/mine~set/.test(u)) return undefined;
  const KEY = 'preview-mine';
  const now = (): string => sessionStorage.getItem(KEY) || q.get('mine') || '{}';
  const item = (): Response => json({ id: 'mine~set', name: 'me.json', eTag: `"${now().length}-${now()}"`.replace(/[^\x20-\x7e]/g, '.'), size: new TextEncoder().encode(now()).byteLength, file: {}, parentReference: { driveId: 'd1', path: '/drive/root:/00. 앱 설정(테스트)/사용자 설정' } });
  if (method === 'PUT') {
    sessionStorage.setItem(KEY, await new Response(raw as BodyInit).text());
    return item();
  }
  if (method !== 'GET') return json({});
  return /content/.test(u) ? new Response(now(), { headers: { 'Content-Type': 'application/octet-stream' } }) : item();
}

/** 가짜 학생 통합 자료(반·담임·학생·수강 시트, 앱이 읽는 지금 모양) */
export async function rosterXlsx(): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  wb.addWorksheet('작성 방법').addRow(['미리 보기용 가짜 자료입니다.']);
  const h = wb.addWorksheet('반·담임');
  h.addRow(['학년', '반', '담임', '담임 이메일']);
  let t = 0;
  for (let g = 1; g <= 3; g++) for (let c = 1; c <= 3; c++) h.addRow([g, c, TEACHERS[t % TEACHERS.length], t === 7 ? ME.mail : `t${t++}@school.kr`]);
  const s = wb.addWorksheet('학생');
  s.addRow(['학번', '학년', '반', '번호', '이름', 'MS 계정', '센스쿨 계정', '동아리', '비고']);
  for (let g = 1; g <= 3; g++)
    for (let c = 1; c <= 3; c++)
      for (let n = 1; n <= (g === 3 && c === 2 && SEAT_DEMO ? SEAT_NAMES.length : 10); n++) {
        const id = `${g}0${c}${n < 10 ? '0' : ''}${n}`;
        const club = g === 3 && c === 2 ? (n % 2 ? '과학탐구반' : '방송반') : '';
        s.addRow([id, g, c, n, g === 3 && c === 2 && SEAT_DEMO ? SEAT_NAMES[n - 1] : STUDENTS[(n + c) % STUDENTS.length], `26_${id}@school.kr`, n % 3 ? `sen${id}` : '', club, '']);
      }
  // 3학년 수강(나이스 학생편성현황 모양, 우리 반 미리 보기용): 공통 문학 + B블록 화작/언매
  const en = wb.addWorksheet('수강');
  en.addRow(['계열/학년/학과', '반', '번호', '성명', '개설과목(학점)', '개설강의실']);
  for (let n = 1; n <= 10; n++) {
    const name = STUDENTS[(n + 2) % STUDENTS.length];
    en.addRow([3, 2, n, name, '문학(2)', '302']);
    en.addRow([3, 2, n, name, n % 2 ? '화작(1)' : '언매(1)', n % 2 ? 'B1' : 'B2']);
  }
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}

/** 시간표 격자 시트 하나(교사 또는 학급) */
function gridSheet(wb: import('exceljs').Workbook, name: string, first: '교사' | '학급', rows: { who: string; cells: string[] }[]): void {
  const s = wb.addWorksheet(name);
  const days = ['월', '화', '수', '목', '금'];
  const head: string[] = [first];
  const sub: string[] = [''];
  days.forEach((d) => {
    for (let p = 1; p <= 7; p++) {
      head.push(p === 1 ? d : '');
      sub.push(`${p}교시`);
    }
  });
  s.addRow(head);
  s.addRow(sub);
  rows.forEach((r) => s.addRow([r.who].concat(r.cells)));
}

/** 가짜 선생님 통합 자료(담당 수업 + 교사·학급 시간표 격자): 3-2반 */
async function scheduleXlsx(): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  wb.addWorksheet('작성 방법').addRow(['미리 보기용 가짜 자료입니다.']);
  const co = wb.addWorksheet('담당 수업');
  co.addRow(['학년도', 2026]);
  co.addRow(['학기', 2]);
  co.addRow([]);
  co.addRow(['학년', '블록', '이동반', '과목명', '약칭', '교사', '수강 인원', '비고', '확인', '개설강의실', '개설과목', '표시 과목']);
  co.addRow([3, '공통', 2, '문학', '문학', '김하늘', '', '', '', '302', '문학(2)', '']);
  co.addRow([3, 'B', 1, '화법과 작문', '화작', '이바다', '', '', '', 'B1', '화작(1)', '']);
  co.addRow([3, 'B', 2, '언어와 매체', '언매', '박구름', '', '', '', 'B2', '언매(1)', '']);
  const subj = ['문학 김하늘', 'B', '수학 정새봄', '영어 한여름', '체육 오가을', '물리 윤겨울', '진로 서나래'];
  const cells: string[] = [];
  for (let d = 0; d < 5; d++) for (let p = 0; p < 7; p++) cells.push(subj[(p + d) % subj.length]);
  gridSheet(wb, '교사 시간표', '교사', [{ who: '김하늘', cells: cells.map((c) => (c.indexOf('김하늘') >= 0 ? '302 문학' : '')) }]);
  gridSheet(wb, '학급 시간표', '학급', [{ who: '3-2', cells }]);
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}

/** 가짜 학생 상세(3-2) */
async function detailXlsx(): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  const s = wb.addWorksheet('학생');
  s.addRow(['학년', '반', '번호', '이름', '학번', '계정', '생년월일', '학생 전화', '보호자 전화', '비고']);
  for (let n = 1; n <= 10; n++)
    s.addRow([3, 2, n, STUDENTS[(n + 2) % STUDENTS.length], `302${n < 10 ? '0' : ''}${n}`, `26_302${n < 10 ? '0' : ''}${n}@school.kr`, `2008.12.${10 + n}.`, `010-1234-56${10 + n}`, `010-9876-54${10 + n}`, n === 3 ? '천식 있음' : '']);
  const c = wb.addWorksheet('상담');
  c.addRow(['날짜', '학번', '이름', '구분', '내용', '적은 사람']);
  c.addRow(['2026-12-01', '30201', STUDENTS[3], '진로', '대학 진학 상담', '최가상']);
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}

async function clubXlsx(): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  const s = wb.addWorksheet('동아리');
  s.addRow(['학번', '이름', '동아리명', '지도 교사', '지도 교사 이메일']);
  for (let n = 1; n <= 10; n++) s.addRow([`302${n < 10 ? '0' : ''}${n}`, STUDENTS[(n + 2) % STUDENTS.length], n % 2 ? '과학탐구반' : '방송반', n % 2 ? '윤겨울' : '서나래', '']);
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}

const bin = (b: ArrayBuffer): Response => new Response(b, { status: 200, headers: { 'Content-Type': 'application/octet-stream' } });

/** 가짜 참여기록: 활동 셋, 몇 명은 '미제출(활동 참여)' */
async function logXlsx(code: string): Promise<ArrayBuffer> {
  const g = Number(code[0]);
  const c = Number(code.slice(1));
  const rows: (string | number)[][] = [];
  const acts = ['과학 탐구 보고서', '독서 감상문', '진로 체험 소감문'];
  for (let n = 1; n <= 10; n++) {
    const id = `${g}0${c}${n < 10 ? '0' : ''}${n}`;
    const name = STUDENTS[(n + c) % STUDENTS.length];
    acts.forEach((a, i) => {
      if ((n + i) % 4 === 0) return; // 기록 없음
      const miss = (n + i) % 5 === 0;
      rows.push([id, name, a, '2026-12-08 10:00', '김하늘', miss ? '' : `${id}_${a}.hwp`, miss ? '' : 'https://example.com/f', '', '', '', miss ? '미제출(활동 참여)' : '제출']);
    });
  }
  return createLogWorkbook(`${code} 참여기록`, rows);
}

const json = (v: unknown, status = 200): Response =>
  new Response(JSON.stringify(v), { status, headers: { 'Content-Type': 'application/json' } });

const SETTINGS = {
  ...(SEAT_DEMO ? { features: { myclass: { mode: 'all' } } } : {}),
  admins: [{ name: '최가상', email: ME.mail }],
  training: {
    depts: { d1: { id: 'd1', name: '연구부' }, d2: { id: 'd2', name: '교육정보부' }, d3: { id: 'd3', name: '교무부' } },
    managers: { d1: [{ name: '최가상', email: ME.mail }], d2: [{ name: '김하늘', email: 't0@school.kr' }] }
  },
  notice: { text: '12월 15일(월)까지 2학기 활동 보고서를 올려 주세요.', tone: 'info' },
  neis: { key: 'preview-key' },
  academicSync: { mailbox: 'calendar@school.kr', calendarName: '일정' },
  // 부서 공간 미리보기
  deptGroups: [
    { id: 'dgyomu', name: '교무부', people: [{ name: '김하늘', email: 't0@school.kr' }, { name: '정새봄', email: 't3@school.kr' }, { name: '최가상', email: ME.mail }] },
    { id: 'dinfo', name: '교육정보부', people: [{ name: '박구름', email: 't2@school.kr' }, { name: '최가상', email: ME.mail }] }
  ],
  deptSpaces: { dgyomu: { on: true, icon: '📘', managers: [{ name: '최가상', email: ME.mail }], opens: ['ttMake'] }, dinfo: { on: true, icon: '💻' } }
};

/** 새 학년도 체크리스트·부서 공간 미리보기: 기록 파일을 메모리에 저장했다 돌려준다 */
const MEMORY: { [name: string]: string } = {
  // 부서 공간에 기능을 등록해 둔 부서(담당자용 기능은 위 deptSpaces의 opens)
  '부서 공간/dgyomu.json': JSON.stringify({
    v: 1,
    notices: [{ id: 'n1', title: '2월 시간표 짜기 일정', body: '2월 둘째 주까지 과목별 시수를 알려 주세요.', by: '최가상', email: ME.mail, at: '2026-12-22T01:00:00.000Z' }],
    duties: [
      { id: 'r1', name: '김하늘', email: 't0@school.kr', work: '시간표' },
      { id: 'r2', name: '정새봄', email: 't3@school.kr', work: '수업 변경 안내' }
    ],
    links: ['ttMake', 'rooms', 'lookup']
  })
};
/** 저장할 때마다 바뀌는 판 번호 */
let deptTag = 0;
function memoryFile(u: string, method: string, raw: unknown): Response | undefined {
  // 저장하기 전에 판(eTag)과 함께 읽는 길: 파일 항목 → 항목 번호로 내용
  const item = /부서 공간\/([a-z0-9]+)\.json(?!:\/content)/.exec(decodeURIComponent(u));
  const byId = /\/items\/dept~([a-z0-9]+)\/content/.exec(u);
  const id = item ? item[1] : byId ? byId[1] : '';
  const kept = id ? MEMORY[`부서 공간/${id}.json`] : undefined;
  const text = (): string => (typeof raw === 'string' ? raw : raw instanceof ArrayBuffer ? new TextDecoder().decode(raw) : ArrayBuffer.isView(raw) ? new TextDecoder().decode(raw as Uint8Array) : '');
  const itemJson = (t: string): Response => json({ id: `dept~${id}`, name: `${id}.json`, size: new TextEncoder().encode(t).byteLength, eTag: `${++deptTag}` });
  if (method === 'PUT' && byId) {
    MEMORY[`부서 공간/${id}.json`] = text();
    return itemJson(text());
  }
  if (method === 'GET' && kept !== undefined) {
    return item ? itemJson(kept) : new Response(new TextEncoder().encode(kept), { status: 200, headers: { 'Content-Type': 'application/octet-stream' } });
  }
  const m = /(새 학년도 체크리스트[^:/]*\.json|부서 공간\/[a-z0-9]+\.json):\/content/.exec(decodeURIComponent(u));
  if (!m) return undefined;
  if (method === 'PUT') {
    MEMORY[m[1]] = text();
    return json({ id: m[1], name: m[1] });
  }
  if (MEMORY[m[1]] === undefined) return json({ error: { code: 'itemNotFound', message: 'not found' } }, 404);
  return new Response(MEMORY[m[1]], { status: 200, headers: { 'Content-Type': 'application/octet-stream' } });
}

/** 학사력 일정 넣기 미리보기: 학사력 계정의 지금 일정 몇 개 */
function calendarRoute(u: string, method: string): Response | undefined {
  if (/\/calendars\?/.test(u) && method === 'GET') return json({ value: [{ id: 'cal1', name: '일정', isDefaultCalendar: true, canEdit: true }, { id: 'cal2', name: '생일', canEdit: false }] });
  if (/\/calendarView\?/.test(u))
    return json({
      value: [
        { id: 'e1', subject: '입학식', isAllDay: true, start: { dateTime: '2027-03-02T00:00:00' }, end: { dateTime: '2027-03-03T00:00:00' } },
        { id: 'e2', subject: '2027학년도 1학기 중간고사', isAllDay: true, start: { dateTime: '2027-04-27T00:00:00' }, end: { dateTime: '2027-05-01T00:00:00' } }
      ]
    });
  if (/학사력 넣기 기록\.json:\/content/.test(u))
    return json({ batches: [{ id: 'b0', at: '2026-12-09T05:10:00Z', by: '최가상', source: 'excel', target: 'calendar@school.kr', base: '/users/calendar%40school.kr/calendar', events: [{ id: 'x1', start: '2027-03-10', end: '2027-03-10', name: '학부모 총회' }] }] });
  if (/\/events/.test(u) && method === 'POST') return json({ id: `ev-${Math.random().toString(36).slice(2)}` });
  return undefined;
}

/** 연수증 제출 미리보기: 연수 셋, 몇 분은 냄 */
const USERS = TEACHERS.map((n, i) => ({
  id: i === 7 ? ME.id : `u${i}`,
  displayName: `${n}(${['교무부', '연구부', '교육정보부'][i % 3]})`,
  mail: i === 7 ? ME.mail : `t${i}@school.kr`,
  userPrincipalName: i === 7 ? ME.mail : `t${i}@school.kr`,
  department: ['교무부', '연구부', '교육정보부'][i % 3],
  jobTitle: i === 1 ? '부장' : '교사',
  businessPhones: [`${200 + i}`],
  officeLocation: ['본관 1층 교무실', '본관 2층 연구실', '별관 정보실'][i % 3],
  accountEnabled: true,
  usageLocation: 'KR',
  assignedLicenses: [{ skuId: 'sku-f', disabledPlans: [] }],
  licenseAssignmentStates: [{ skuId: 'sku-f', assignedByGroup: null, state: 'Active', disabledPlans: [] }]
}));
/** 계정 정보 바꾸기 기록 미리보기(1.76.0) */
const ACCT_HISTORY = {
  runs: [
    {
      at: '2026-12-09T06:10:00Z', by: '최가상', byMail: ME.mail, status: 'done',
      items: [
        { userId: 'u0', mail: 't0@school.kr', name: USERS[0].displayName, before: { department: '교무부', jobTitle: '교사', businessPhones: '200', officeLocation: '본관 1층 교무실' }, after: { department: '연구부' }, result: 'ok' },
        { userId: 'u2', mail: 't2@school.kr', name: USERS[2].displayName, before: { department: '교육정보부', jobTitle: '교사', businessPhones: '202', officeLocation: '별관 정보실' }, after: { businessPhones: '' }, result: 'fail', error: 'Microsoft 365가 값을 받지 않았습니다. 글자 수나 모양을 확인해 주세요.' }
      ]
    }
  ]
};
const day = (n: number): string => {
  const d = new Date();
  d.setDate(d.getDate() + n);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
};
const TRAININGS = [
  { id: 'tr-1', deptId: 'd1', deptName: '연구부', no: 1, title: '교원 성인지 감수성 연수', required: true, start: day(-10), end: day(3), target: 'all', desc: '중앙교육연수원에서 1시간 온라인 연수를 듣고 이수증을 올려 주세요.', link: 'https://example.com', remindDates: [day(2)] },
  { id: 'tr-2', deptId: 'd1', deptName: '연구부', no: 2, title: '수업나눔 연수', required: false, end: day(20), target: 'all' },
  { id: 'tr-3', deptId: 'd2', deptName: '교육정보부', no: 1, title: '개인정보보호 연수', required: true, end: day(-1), target: 'all' }
].map((t) => ({ year: new Date().getMonth() + 1 >= 3 ? new Date().getFullYear() : new Date().getFullYear() - 1, by: '최가상', byEmail: ME.mail, at: '2026-12-01T00:00:00Z', folderId: 'cert', folderUrl: 'https://example.com', ...t }));
const SUBS: { [id: string]: string[] } = { 'tr-1': ['t0@school.kr', 't1@school.kr', 't2@school.kr'], 'tr-2': [ME.mail], 'tr-3': ['t3@school.kr'] };
const fileItem = (id: string, name: string, at = '2026-12-08T01:00:00Z'): unknown => ({ id, name, webUrl: 'https://example.com', lastModifiedDateTime: at, file: { mimeType: 'x' } });

function trainingRoute(u: string): Response | undefined {
  if (u.indexOf('/groups?') === 0) return json({ value: [{ id: 'g1' }] });
  if (u.indexOf('/groups/g1/transitiveMembers') === 0) return json({ value: USERS });
  const year = /\/items\/[^/:]+:\/연수\/(\d{4})학년도(\?|$)/.exec(u);
  if (year) return json({ id: 'tr-year', name: `${year[1]}학년도`, webUrl: 'https://example.com', folder: { childCount: 3 } });
  if (/\/items\/[^/:]+:\/연수(\?|$)/.test(u)) return json({ id: 'tr-root', name: '연수', webUrl: 'https://example.com', folder: { childCount: 1 } });
  if (u.indexOf('/items/tr-root/children') >= 0) return json({ value: [{ id: 'tr-year', name: `${TRAININGS[0].year}학년도`, folder: { childCount: 3 } }] });
  if (u.indexOf('/items/tr-year/children') >= 0) return json({ value: TRAININGS.map((t) => ({ id: t.id, name: t.id, folder: { childCount: 1 } })) });
  const kids = /\/items\/(tr-\d)\/children/.exec(u);
  if (kids)
    return json({
      value: [fileItem(`${kids[1]}-meta`, '연수.json')].concat(
        (SUBS[kids[1]] || []).map((e, i) => fileItem(`${kids[1]}-s${i}`, `제출 ${e}.json`)),
        kids[1] === 'tr-1' ? [fileItem('tr-1-ok', '확인 t0@school.kr.json', '2026-12-09T01:00:00Z')] : []
      )
    });
  const meta = /\/items\/(tr-\d)-meta\/content/.exec(u);
  if (meta) return json(TRAININGS.find((t) => t.id === meta[1]));
  return undefined;
}

/** 세특 부탁 미리보기(1.72.0): 3-2반 전학 학생 두 건, 나(최가상)도 한 건 받음 */
const ASKS = [
  {
    id: '20261210-090000-30204-demo', at: '2026-12-10T00:00:00Z', grade: 3, cls: 2, student: { id: '30204', name: STUDENTS[6] }, kind: '전학', date: day(5), due: day(4),
    from: { name: '최가상', email: ME.mail },
    to: [
      { name: '최가상', email: ME.mail, subjects: ['정보'] },
      { name: '김하늘', email: 't0@school.kr', subjects: ['문학'] },
      { name: '이바다', email: 't1@school.kr', subjects: ['화법과 작문'] },
      { name: '윤겨울', email: 't6@school.kr', subjects: ['과학탐구반(동아리)'] }
    ]
  },
  {
    id: '20261203-100000-30207-demo', at: '2026-12-03T01:00:00Z', grade: 3, cls: 2, student: { id: '30207', name: STUDENTS[9] }, kind: '전출', date: day(-5), due: day(-1),
    from: { name: '최가상', email: ME.mail },
    to: [
      { name: '김하늘', email: 't0@school.kr', subjects: ['문학'] },
      { name: '박구름', email: 't2@school.kr', subjects: ['언어와 매체'] }
    ]
  }
];
const ASK_DONE: { [id: string]: string[] } = { '20261210-090000-30204-demo': ['t0@school.kr'], '20261203-100000-30207-demo': ['t0@school.kr'] };
function askRoute(u: string): Response | undefined {
  if (/\/items\/[^/:]+:\/우리 반\/세특 부탁(\?|$)/.test(u)) return json({ id: 'ask-dir', name: '세특 부탁', webUrl: 'https://example.com', folder: { childCount: 3 } });
  if (u.indexOf('/items/ask-dir/children') >= 0) {
    const v: unknown[] = [];
    ASKS.forEach((a, i) => {
      v.push(fileItem(`ask-m${i}`, `${a.id}.json`));
      a.to.forEach((t, k) => v.push(fileItem(`ask-r${i}-${k}`, `${a.id} 받음 ${t.email}.json`)));
      (ASK_DONE[a.id] || []).forEach((e, k) => v.push(fileItem(`ask-d${i}-${k}`, `${a.id} 완료 ${e}.json`, '2026-12-09T03:00:00Z')));
    });
    return json({ value: v });
  }
  const m = /\/items\/ask-m(\d)\/content/.exec(u);
  if (m) return json(ASKS[+m[1]]);
  const r = /\/items\/ask-r(\d)-(\d)\/content/.exec(u);
  if (r) {
    const a = ASKS[+r[1]];
    const t = a.to[+r[2]];
    return json({ id: a.id, grade: a.grade, cls: a.cls, student: a.student, kind: a.kind, date: a.date, due: a.due, from: a.from, subjects: t.subjects });
  }
  if (/\/items\/[^/:]+:\/우리 반\/세특 부탁\/.+ 완료 /.test(u)) return json({ error: { code: 'itemNotFound', message: 'x' } }, 404);
  if (/\/items\/[^/:]+:\/우리 반\/세특 부탁\/.+\.json/.test(u)) return json({ id: 'ask-x', name: 'x.json', webUrl: '' });
  return undefined;
}

/** 새 학년도 바꾸기 미리보기: 명단 엑셀을 엑셀 온라인 API처럼 흉내(시트 값만) */
let book: { [sheet: string]: string[][] } | undefined;
async function wbModel(roster: ArrayBuffer): Promise<{ [sheet: string]: string[][] }> {
  if (!book) {
    const wb = await loadWorkbook('r.xlsx', roster);
    book = {};
    wb.worksheets.forEach((w) => (book![w.name] = sheetToRows(w)));
    // 학적변동 계정 탭 미리보기(1.89.0): 올해 학적변동 시트
    book['2026학년도 학적변동'] = [
      [],
      ['', '구분', '학번', '성명', '생년월일', '전', '현', '전출일자(자퇴일자)', '전입일자', '세부사유', '나이스 처리여부', '담임교사'],
      ['', '전입', '20211', '신입생', '', '서울고', '대진고', '', '2026.06.01.', '거주지 이전', '', ''],
      ['', '전출', '10101', '이서연', '', '대진고', '부산고', '2026.05.20.', '', '거주지 이전', '', ''],
      ['', '휴학', '30105', '강서준', '', '', '', '2026.05.02.', '', '질병', '', ''],
      ['', '자퇴', '10204', '강서준', '', '', '', '2026.03.20.', '', '개인 사유', '', '']
    ];
  }
  return book;
}
async function workbook(u: string, method: string, roster: ArrayBuffer, body: unknown): Promise<Response | undefined> {
  if (/\/workbook\/worksheets\?/.test(u) && u.indexOf('/drives/') === 0) return json({ value: Object.keys(await wbModel(roster)).map((name) => ({ id: name, name })) });
  const m = /\/workbook\/worksheets\/([^/]+)\/(.*)$/.exec(u.split('?')[0]);
  if (!m) return undefined;
  const sheet = decodeURIComponent(m[1]).replace(/''/g, "'");
  const rest = m[2];
  const b = await wbModel(roster);
  const rows = b[sheet];
  if (!rows) return json({ error: { code: 'ItemNotFound', message: 'no sheet' } }, 404);
  if (/^protection/.test(rest)) return json({ protected: false });
  if (/^usedRange/.test(rest)) {
    const w = Math.max(1, ...rows.map((r) => r.length));
    const vals = rows.map((r) => Array.from({ length: w }, (_, i) => r[i] || ''));
    return json({ address: `${sheet}!A1:${colName(w - 1)}${Math.max(1, rows.length)}`, values: vals, formulas: vals });
  }
  const ra = /^range\(address='([A-Z]+\d+):([A-Z]+\d+)'\)(\/clear)?$/.exec(rest);
  if (ra) {
    const a = rangeStart(ra[1]);
    const z = rangeStart(ra[2]);
    for (let r = a.row; r <= z.row; r++)
      for (let c = a.col; c <= z.col; c++) {
        while (rows.length < r) rows.push([]);
        const row = rows[r - 1];
        while (row.length <= c) row.push('');
        if (ra[3]) row[c] = '';
        else if (method === 'PATCH') {
          const v = (body as { values: unknown[][] }).values[r - a.row][c - a.col];
          row[c] = String(v === undefined || v === null ? '' : v).replace(/^'/, '');
        }
      }
    while (rows.length && !rows[rows.length - 1].some((v) => v)) rows.pop();
    return json({});
  }
  return undefined;
}


/** 학생 계정 미리보기에서 바꾼 주소(PATCH)를 기억해 다시 읽을 때 보여 줌 */
const SA_UPN: { [id: string]: string } = {};
export function studentAccountWrite(u: string, method: string, body: unknown): void {
  const m = /^\/users\/(s\d{5})$/.exec(u);
  const b = body as { userPrincipalName?: string } | undefined;
  if (method === 'PATCH' && m && b && b.userPrincipalName) SA_UPN[m[1]] = b.userPrincipalName;
}
/** 학생 계정(M365) 미리보기: 학생 계정·반 그룹·라이선스 */
function studentAccountRoute(u: string): Response | undefined {
  const pad = (n: number): string => (n < 10 ? `0${n}` : String(n));
  const one = /^\/users\/(s(\d{5}))\?/.exec(u);
  if (one) {
    const upn = SA_UPN[one[1]] || `26_${one[2]}@school.kr`;
    return json({ id: one[1], userPrincipalName: upn, mail: upn, displayName: '학생', proxyAddresses: SA_UPN[one[1]] ? [`SMTP:${upn}`, `smtp:26_${one[2]}@school.kr`] : [] });
  }
  if (u.indexOf('/users?') === 0 && u.indexOf('proxyAddresses') > 0) {
    const v: unknown[] = [];
    for (let g = 1; g <= 3; g++)
      for (let c = 1; c <= 3; c++)
        for (let n = 1; n <= 10; n++) {
          const id = `${g}${pad(c)}${pad(n)}`;
          v.push({ id: `s${id}`, userPrincipalName: `26_${id}@school.kr`, displayName: STUDENTS[(n + c) % STUDENTS.length], accountEnabled: !(g === 1 && c === 2 && n === 4), usageLocation: 'KR', assignedLicenses: n === 9 ? [] : [{ skuId: 'sku-s' }] });
        }
    return json({ value: v });
  }
  if (u.indexOf('/groups?') === 0 && u.indexOf('groupTypes') > 0) {
    const v: unknown[] = [];
    // 2학년은 110@ 모양 메일 그룹(배포 목록)으로(1.87.0 미리보기: 명령 파일)
    for (let g = 1; g <= 3; g++)
      for (let c = 1; c <= 3; c++)
        v.push(g === 2 ? { id: `cg${g}${c}`, displayName: `${g}0${c}`, mail: `${g}0${c}@school.kr`, securityEnabled: false, mailEnabled: true, groupTypes: [] } : { id: `cg${g}${c}`, displayName: `${g}학년 ${c}반`, securityEnabled: true, mailEnabled: false, groupTypes: [] });
    v.push({ id: 'cg11b', displayName: '1-1 학부모 안내', mailEnabled: true, securityEnabled: false, groupTypes: [] });
    // 선생님 그룹(1.86.0 미리보기)
    v.push({ id: 'tg1', displayName: '교직원', mail: 'staff@school.kr', securityEnabled: false, mailEnabled: true, groupTypes: ['Unified'], resourceProvisioningOptions: ['Team'] });
    v.push({ id: 'tg2', displayName: '1학년부', securityEnabled: true, mailEnabled: false, groupTypes: [] });
    v.push({ id: 'tg3', displayName: '정보부 담당', securityEnabled: true, mailEnabled: false, groupTypes: [] });
    v.push({ id: 'tg4', displayName: '전체 교직원(자동)', securityEnabled: true, mailEnabled: false, groupTypes: ['DynamicMembership'], membershipRule: 'user.jobTitle -ne null' });
    return json({ value: v });
  }
  const mo = /^\/users\/([^/]+)\/memberOf/.exec(u);
  if (mo) {
    const i = Number(mo[1].replace(/\D/g, '')) || 0;
    const v = [{ id: 'tg1' }, { id: 'tg4' }].concat(i % 2 ? [{ id: 'tg2' }] : [{ id: 'tg3' }]);
    return json({ value: v });
  }
  const m = /^\/groups\/cg(\d)(\d)b?\/members/.exec(u);
  if (m) {
    const g = Number(m[1]);
    const c = Number(m[2]);
    const v: unknown[] = [{ id: 'teacher', userPrincipalName: 't0@school.kr', displayName: '김하늘' }];
    for (let n = 1; n <= 10; n++) v.push({ id: `s${g}${pad(c)}${pad(n)}`, userPrincipalName: `26_${g}${pad(c)}${pad(n)}@school.kr`, displayName: STUDENTS[(n + c) % STUDENTS.length] });
    return json({ value: v });
  }
  if (u.indexOf('/subscribedSkus') === 0)
    return json({ value: [
      { skuId: 'sku-f', skuPartNumber: 'STANDARDWOFFPACK_FACULTY', consumedUnits: 80, prepaidUnits: { enabled: 500 }, capabilityStatus: 'Enabled' },
      { skuId: 'sku-s', skuPartNumber: 'STANDARDWOFFPACK_STUDENT', consumedUnits: 900, prepaidUnits: { enabled: 5000 }, capabilityStatus: 'Enabled' }
    ] });
  return undefined;
}

/** M365 간편 관리센터 미리보기: 교직원·학생 몇 명, 그룹, 관리자 */
function m365Route(u: string): Response | undefined {
  if (u.indexOf('/users?') === 0 && u.indexOf('licenseAssignmentStates') > 0) {
    const t = (id: string, name: string, dept: string, extra: object = {}): object => ({
      id,
      displayName: name,
      userPrincipalName: `${id}@school.kr`,
      mail: `${id}@school.kr`,
      department: dept,
      jobTitle: '교사',
      businessPhones: ['032-000-0000'],
      accountEnabled: true,
      usageLocation: 'KR',
      assignedLicenses: [{ skuId: 'sku-f' }],
      licenseAssignmentStates: [{ skuId: 'sku-f', assignedByGroup: null }],
      ...extra
    });
    return json({
      value: [
        t('u-me', '최가상', '정보부', { userPrincipalName: 'me@school.kr', mail: 'me@school.kr' }),
        t('kim', '김하늘', '교무부'),
        t('lee', '이바다', '연구부', { jobTitle: '부장' }),
        t('park', '박구름', '정보부', { assignedLicenses: [{ skuId: 'sku-f' }], licenseAssignmentStates: [{ skuId: 'sku-f', assignedByGroup: 'tg' }] }),
        t('choi', '최별', '행정실', { onPremisesSyncEnabled: true }),
        t('han', '한솔', '교무부', { accountEnabled: false }),
        t('adm', '정관리', '정보부'),
        t('newbie', '오새봄', '', { usageLocation: null, assignedLicenses: [], licenseAssignmentStates: [] }),
        { id: 's10101', displayName: '강민준', userPrincipalName: '26_10101@school.kr', accountEnabled: true, usageLocation: 'KR', assignedLicenses: [{ skuId: 'sku-s' }] },
        { id: 's30105', displayName: '강서준', userPrincipalName: '26_30105@school.kr', accountEnabled: true, usageLocation: 'KR', assignedLicenses: [{ skuId: 'sku-s' }] },
        { id: 's10204', displayName: '강서준', userPrincipalName: '26_10204@school.kr', accountEnabled: false, usageLocation: 'KR', assignedLicenses: [] }
      ]
    });
  }
  if (u.indexOf('/groups?') === 0 && u.indexOf('isAssignableToRole') > 0)
    return json({
      value: [
        { id: 'tg', displayName: '교직원', mail: 'teachers@school.kr', securityEnabled: true, mailEnabled: false, groupTypes: [] },
        { id: 'info', displayName: '정보부', mail: 'info@school.kr', groupTypes: ['Unified'], mailEnabled: true, securityEnabled: false, resourceProvisioningOptions: ['Team'] },
        { id: 'dl', displayName: '전체 교사 메일', mail: 'all@school.kr', mailEnabled: true, securityEnabled: false, groupTypes: [] },
        { id: 'dyn', displayName: '모든 학생(자동)', groupTypes: ['DynamicMembership'], membershipRule: 'x', securityEnabled: true },
        { id: 'roleg', displayName: '관리자 그룹', securityEnabled: true, mailEnabled: false, groupTypes: [], isAssignableToRole: true },
        { id: 'c202', displayName: '2-2반', mail: '202@school.kr', mailEnabled: true, securityEnabled: false, groupTypes: [] },
        { id: 'c101', displayName: '1학년 1반', mail: '101@school.kr', groupTypes: ['Unified'], mailEnabled: true, securityEnabled: false }
      ]
    });
  const gm = /^\/groups\/(tg|info|dl|roleg)\/(members|owners)/.exec(u);
  if (gm) return json({ value: gm[2] === 'owners' ? [{ id: 'u-me' }] : gm[1] === 'info' ? [{ id: 'u-me' }, { id: 'park' }, { id: 'adm' }] : [{ id: 'u-me' }, { id: 'kim' }, { id: 'lee' }, { id: 'park' }] });
  if (/^\/users\/[^/]+\/manager/.test(u)) return /users\/kim\//.test(u) ? json({ id: 'lee', displayName: '이바다' }) : json({ error: { code: 'Request_ResourceNotFound', message: 'x' } }, 404);
  if (/^\/directoryRoles\/[^/]+\/members/.test(u)) return json({ value: [{ '@odata.type': '#microsoft.graph.user', id: 'adm' }, { '@odata.type': '#microsoft.graph.user', id: 'u-me' }] });
  if (u.indexOf('/directoryRoles') === 0) return json({ value: [{ id: 'r-ga', displayName: 'Global Administrator', roleTemplateId: '62e90394-69f5-4237-9190-012177145e10' }] });
  if (u.indexOf('/roleManagement/directory/roleEligibilitySchedules') === 0) return json({ value: [] });
  return undefined;
}

/** 흉내 코파일럿. ?copilot=nolic(라이선스 없음) 403 403lic 429 long(답이 끊김) bad(엉뚱한 답) */
async function copilotRoute(u: string, mode: string, raw: unknown): Promise<Response | undefined> {
  if (/^\/me\/licenseDetails/.test(u)) return json({ value: mode === '403' ? [{ skuPartNumber: 'Microsoft_365_Copilot', servicePlans: [] }] : [{ skuPartNumber: 'STANDARDWOFFPACK_FACULTY', servicePlans: [] }] });
  if (!/^\/copilot\//.test(u)) return undefined;
  if (mode.slice(0, 3) === '403') return json({ error: { code: 'Forbidden', message: '{"error":{"code":"Unauthorized","message":"Required scopes = [Sites.Read.All, Mail.Read]"}}' } }, 403);
  if (mode === '429') return json({ error: { code: 'TooManyRequests', message: 'Too many requests' } }, 400);
  if (/conversations$/.test(u)) return json({ id: 'conv' });
  await new Promise((r) => setTimeout(r, 700));
  const text = JSON.parse(String(raw)).message.text as string;
  const ban = mode === 'ok' ? fakeCaAi(text) : undefined;
  const answer = ban !== undefined ? ban :
    mode === 'nolic'
      ? "Sorry, it looks like you don't have a valid license to use this feature. Please check with your administrator. {\"error\":{\"code\":\"Unauthorized\",\"innerError\":{\"request-id\":\"0000\"}}}"
      : mode === 'bad'
        ? '죄송합니다. 무엇을 도와드릴까요?'
        : mode === 'long'
          ? fakeCopilot(text).split('\n').slice(0, 30).join('\n')
          : fakeCopilot(text);
  return json({ messages: [{ text }, { text: answer }] });
}

export async function route(url: string, method: string, roster: ArrayBuffer, q: URLSearchParams, rawBody?: unknown): Promise<Response> {
  const u = decodeURIComponent(url.replace(/^https:\/\/graph\.microsoft\.com\/(v1\.0|beta)/, ''));
  if (q.get('log')) console.log('URL ' + u);
  await new Promise((r) => setTimeout(r, 30));
  if (q.get('fail') === 'all') return json({ error: { code: 'accessDenied', message: 'Access denied' } }, 403);
  const ai = await copilotRoute(u, q.get('copilot') || 'ok', rawBody);
  if (ai) return ai;
  const mine = await myFile(u, method, rawBody, q);
  if (mine) return mine;
  const seat = await seatRoute(u, method, rawBody);
  if (seat) return seat;
  const memo = memoryFile(u, method, rawBody);
  if (memo) return memo;
  const body = typeof rawBody === 'string' ? JSON.parse(rawBody) : undefined;
  const wbr = await workbook(u, method, roster, body);
  if (wbr) return wbr;
  if (method !== 'GET') studentAccountWrite(u, method, body);
  const cr = calendarRoute(u, method);
  if (cr) return cr;
  const tr = method === 'GET' ? m365Route(u) || studentAccountRoute(u) || trainingRoute(u) || askRoute(u) : undefined;
  if (tr) return tr;
  if (method !== 'GET') return json({ id: 'x', name: q.get('fail') === 'write' ? '' : '보관본.xlsx', webUrl: 'https://example.com' });
  if (u.indexOf('/me?') === 0 || u === '/me') return json(ME);
  if (u.indexOf('/users?') === 0) return json({ value: USERS });
  if (u.indexOf('계정 정보 바꾸기 기록.json') >= 0 && /content/.test(u)) return json(ACCT_HISTORY);
  if (/^\/sites\/[^/]+:/.test(u)) return json({ id: 'site1' });
  if (/^\/sites\/site1\/drive/.test(u)) return json({ id: 'd1' });
  if (u.indexOf('/shares/') === 0) return json({ id: 'f-parent', webUrl: 'https://example.com/f', parentReference: { driveId: 'd1' } });
  if (u.indexOf('편의 기능 설정.json:/content') >= 0) return json({ ...SETTINGS, ...JSON.parse(q.get('set') || '{}') });
  if (u.indexOf('/items/f-parent:/') === 0 && u.indexOf('/content') < 0)
    return json({ id: 'f-settings', name: '00. 앱 설정', webUrl: 'https://example.com/s', folder: { childCount: 1 } });
  if (/학생 상세 3-2\.xlsx/.test(u)) return /:\/content/.test(u) ? bin(await detailXlsx()) : json({ id: 'det', name: '학생 상세 3-2.xlsx', webUrl: 'https://example.com/d', eTag: '"1"' });
  if (/동아리 편성\.xlsx/.test(u)) return /:\/content/.test(u) ? bin(await clubXlsx()) : json({ id: 'club', name: '동아리 편성.xlsx', webUrl: 'https://example.com/c' });
  if (/\/items\/det\/content/.test(u)) return bin(await detailXlsx());
  if (/\/items\/club\/content/.test(u)) return bin(await clubXlsx());
  // 두 통합 자료(학생·선생님): 기본 위치 파일 내용과 항목
  if (/선생님 통합 자료\.xlsx:\/content/.test(u) || /\/items\/sched-item\/content/.test(u)) return bin(await (TT_DEMO ? (ttBook = ttBook || ttScheduleXlsx()) : scheduleXlsx()));
  if (/학생 통합 자료\.xlsx:\/content/.test(u) || /\/items\/roster-item\/content/.test(u)) return new Response(roster, { status: 200, headers: { 'Content-Type': 'application/octet-stream' } });
  if (/\/root:\/.*대진고 학생 통합 자료\.xlsx$/.test(u.split('?')[0])) return json({ id: 'roster-item', name: STUDENT_FILE, webUrl: 'https://example.com/roster' });
  if (/\/root:\/.*대진고 선생님 통합 자료\.xlsx$/.test(u.split('?')[0])) return json({ id: 'sched-item', name: TEACHER_FILE, webUrl: 'https://example.com/sched' });
  const itm = /\/items\/(roster-item|sched-item)(\?|$)/.exec(u);
  if (itm)
    return json({ id: itm[1], name: itm[1] === 'roster-item' ? STUDENT_FILE : TEACHER_FILE, webUrl: 'https://example.com/f', eTag: '"1"', parentReference: { id: 'p1', driveId: 'd1' } });
  if (/명단|계정|roster/.test(u) && !/\.json/.test(u) && /:\/content/.test(u)) return new Response(roster, { status: 200, headers: { 'Content-Type': 'application/octet-stream' } });
  const logM = /(\d{3}) 참여기록\.xlsx/.exec(u);
  if (logM) return json({ id: `log-${logM[1]}`, name: `${logM[1]} 참여기록.xlsx`, webUrl: 'https://example.com/log' });
  const logC = /\/items\/log-(\d{3})\/content/.exec(u);
  if (logC) return new Response(await logXlsx(logC[1]), { status: 200, headers: { 'Content-Type': 'application/octet-stream' } });
  if (/\/content/.test(u)) return json({ error: { code: 'itemNotFound', message: 'not found' } }, 404);
  if (/\/root:\//.test(u) || /\/items\/[^/]+:\//.test(u)) return json({ error: { code: 'itemNotFound', message: 'not found' } }, 404);
  return json({ value: [] });
}

/** NEIS 학사일정 가짜 응답(2027학년도 앞부분) */
export function neisSchedule(): Response {
  const r = (ymd: string, name: string, sub = '해당없음', g = ['Y', 'Y', 'Y']): unknown => ({
    AA_YMD: ymd,
    EVENT_NM: name,
    SBTR_DD_SC_NM: sub,
    ONE_GRADE_EVENT_YN: g[0],
    TW_GRADE_EVENT_YN: g[1],
    THREE_GRADE_EVENT_YN: g[2]
  });
  const row = [
    r('20270301', '삼일절', '공휴일'),
    r('20270302', '입학식'),
    r('20270302', '1학기 개학'),
    r('20270306', '토요휴업일', '휴업일'),
    r('20270324', '전국연합학력평가', '해당없음', ['Y', 'Y', 'Y']),
    r('20270427', '1학기 중간고사'),
    r('20270428', '1학기 중간고사'),
    r('20270429', '1학기 중간고사'),
    r('20270430', '1학기 중간고사'),
    r('20270505', '어린이날', '공휴일'),
    r('20270506', '재량휴업일', '휴업일'),
    r('20270604', '전국연합학력평가', '해당없음', ['N', 'N', 'Y']),
    r('20270726', '여름방학', '휴업일'),
    r('20270727', '여름방학', '휴업일'),
    r('20270728', '여름방학', '휴업일')
  ];
  return new Response(JSON.stringify({ SchoolSchedule: [{ head: [{ list_total_count: row.length }, { RESULT: { CODE: 'INFO-000' } }] }, { row }] }), {
    status: 200,
    headers: { 'Content-Type': 'application/json' }
  });
}
