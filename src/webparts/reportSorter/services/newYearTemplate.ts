import { loadExcelJS } from './excelSplit';
import { CLUB_LIST_HEADERS, CLUB_MEMBER_HEADERS, DETAIL_HEADERS, NY_LABEL, NyKind, detectKind, fieldOfHeader, isPiiHeader } from './newYear';
import { CLUB_LIST_SHEET, CLUB_MEMBER_SHEET, DETAIL_SHEET } from './myClass';
import { FORMAL_NAME_EXAMPLE, FORMAL_NAME_HOWTO } from './studentName';

/**
 * 새 학년도 바꾸기에 올릴 빈 엑셀 양식. 머리글은 앱이 알아보는 이름(newYear.ts detectKind)과 같게 만든다.
 * 시트 이름은 통합 자료와 같게(반·담임·학생·담당 수업·수강). 지금 통합 자료의 머리글을 받으면 그것을 쓴다(열이 그대로 옮겨지게).
 */
export type NyTemplateKind = NyKind | 'schedule';

export const TEMPLATE_KINDS: NyTemplateKind[] = ['homeroom', 'student', 'course', 'enroll', 'clubList', 'club', 'schedule'];

export const DEFAULT_HEADERS: Record<NyKind, string[]> = {
  homeroom: ['학년', '반', '담임', '담임 이메일'],
  // '지난 학번'·'지난 계정'은 고르는 열: 새 학년도로 바꿀 때 같은 학생을 찾는 데만 쓰고 통합 자료에는 넣지 않는다(검토 7회차 H11).
  // 모두 비워 두면 이름과 지난 학년으로 찾고, 한 명이라도 적으면 빈 학생은 새로 온 학생으로 본다(검토 8회차 I2)
  student: ['학번', '학년', '반', '번호', '이름', 'MS 계정', '센스쿨 계정', '동아리', '비고', '생년월일', '학생 전화', '보호자 전화', '지난 학번', '지난 계정'],
  course: ['학년', '블록', '이동반', '과목명', '약칭', '교사', '수강 인원', '비고', '확인', '개설강의실', '개설과목', '표시 과목'],
  enroll: ['학년도', '학기', '계열/학년/학과', '반', '번호', '성명', '편제명', '개설과목(학점)', '개설강의실'],
  clubList: CLUB_LIST_HEADERS,
  club: CLUB_MEMBER_HEADERS
};

/** 시트 이름(통합 자료와 같은 이름. 엑셀 시트 이름은 31자, 괄호·대괄호 일부 못 씀) */
const SHEET: Record<NyKind, string> = {
  homeroom: '반·담임',
  student: '학생',
  course: '담당 수업',
  enroll: '수강',
  clubList: '동아리 목록',
  club: '학생 동아리 편성'
};

/** 양식 안 설명 시트 이름(올릴 때 이 시트는 자료로 보지 않음) */
export const HELP_SHEET = '작성 방법';

const DAYS = ['월', '화', '수', '목', '금'];
const PERIODS = 7;

const SAME_NAME = '같은 이름 선생님이 있으면 앱과 같게 괄호로 구분해 적습니다(예: 김영수(국어)).';
const COMMON = [
  "머리글(색칠된 줄)의 이름은 바꾸거나 지우지 않습니다. 앱은 머리글 이름으로 칸을 알아봅니다.",
  '다른 파일에서 복사할 때는 수식 말고 값으로 붙여넣기(붙여넣기 옵션 › 값) 합니다.',
  '정렬할 때는 머리글 줄은 빼고 그 아래 줄만 골라 정렬합니다.'
];

const HELP: Record<NyTemplateKind, string[]> = {
  homeroom: [
    '한 줄에 한 반씩 적습니다. 학년은 1~3, 반은 숫자만 적습니다(예: 1, 2).',
    '담임 이메일에는 선생님의 학교 메일 주소(@가 들어간 주소)를 적습니다. 같은 이름 선생님이 있어도 이메일로 구분됩니다.',
    "담임이 아직 정해지지 않은 반은 '미정'으로 적으면 그 반만 빼고 바꿉니다.",
    "지금 학생 통합 자료의 '반·담임' 시트를 따라 만든 양식이면 그 시트에 있던 다른 열(교실 등)도 적은 그대로 옮겨집니다. 지금 시트의 줄을 통째로 복사해 붙일 때는 열 순서가 같은지 먼저 확인합니다."
  ],
  student: [
    '한 줄에 학생 한 명씩 적습니다. 학년·반·번호는 숫자만 적습니다. 학번은 5자리 글자(예: 10101)로 적습니다.',
    'MS 계정: 학년도 뒤 두 자리_지금 학번@daejin.sen.hs.kr 형식(예: 2026학년도에는 모든 학년이 26_로 시작, 학년 전환 때 바뀝니다). 학생 Microsoft 365 계정 메일입니다. 아직 계정이 없는 학생은 비워 둡니다. 같은 계정이 두 번 나오면 바꾸기가 막힙니다.',
    "센스쿨 계정: 학기 초에 받은 센스쿨 아이디. 아직 없으면 비워 둡니다. 비밀번호는 적지 않습니다. 비워 두면 지금 학생 시트의 값을 같은 학생에게 이어받습니다. 같은 학년도는 학번과 이름, 새 학년도는 '지난 학번'·'지난 계정' 열, 똑같은 MS 계정, 이름과 지난 학년(한 명뿐일 때) 순서로 찾고, 확실하지 않으면 비웁니다. 미리 보기의 '비워짐' 수를 확인하고, 비워진 학생은 3월에 학번·센스쿨 계정 파일로 채웁니다. 지우려면 '지움'이라고 적습니다.",
    "지난 학번·지난 계정(적지 않아도 됨): 지난해 학번이나 MS 계정을 적으면 센스쿨 계정을 정확히 이어받습니다. 같은 학년도 명단을 다시 올릴 때(번호가 바뀐 확정 명단 등)는 지금 '학생' 시트의 학번을 적습니다. 모두 비워 두면 이름과 지난 학년으로 찾고, 한 명이라도 적으면 빈 학생은 새로 온 학생으로 봅니다. 이 두 열은 학생 통합 자료에 저장되지 않습니다.",
    "동아리는 정해지면 적습니다(3월 말 등). 아직 정하지 않았으면 비워 둡니다. 두 동아리면 쉼표로 이어 적습니다(예: 축구부, 과학반). 나중에 동아리를 채워 같은 파일을 다시 올리면 그대로 바뀝니다. 같은 학년도 명단을 다시 올릴 때 비워 두면 지금 동아리를 지우지 않습니다.",
    "생년월일·학생 전화·보호자 전화는 적어도 됩니다. 담임 선생님의 '우리 반' 화면용 학생 정보 파일(앱 설정 폴더, 선생님들이 열람)에만 저장되고, 학생 통합 자료와 설정 파일에는 저장되지 않습니다. 없으면 비워 둡니다.",
    '전출·자퇴한 학생은 넣지 않습니다.',
    `비고(정식 이름): ${FORMAL_NAME_HOWTO}`,
    '비고·메모 같은 열에 적은 내용은 학생 통합 자료에 그대로 저장되어 다른 선생님도 볼 수 있습니다. 건강·가정 사정 같은 민감한 내용은 적지 않습니다.',
    '이 파일에는 학생 개인정보가 들어갑니다. 올린 뒤에는 내 컴퓨터의 파일을 지우고, 메신저·메일로 주고받지 않습니다.'
  ],
  course: [
    "맨 윗줄 '학년도'·'학기' 옆 칸이 맞는지 확인합니다(1학기는 1, 2학기는 2). 앱은 이 칸으로 어느 학기 수업인지 압니다. 이 줄은 지우거나 옮기지 않습니다.",
    '한 줄에 이동반(수업) 하나씩 적습니다. 블록은 A~H처럼 선택과목 묶음 이름입니다.',
    "개설강의실은 '수강' 시트의 '개설강의실'과 같은 이름이어야 학생이 수업에 연결됩니다.",
    `교사 칸에는 선생님 이름을 적습니다. ${SAME_NAME}`,
    "담당 수업은 선생님 통합 자료에, 수강은 학생 통합 자료에 들어갑니다. 수업은 '담당 수업'과 '수강'을 함께 올려야 바뀝니다."
  ],
  enroll: [
    '나이스에서 내려받은 학생편성현황 엑셀을 그대로 올려도 됩니다. 이 양식은 직접 만들 때만 씁니다.',
    '한 줄에 학생 한 명의 수업 하나씩 적습니다(한 학생이 여러 줄).',
    `성명은 나이스에 적힌 그대로 둡니다. 외국 이름 학생처럼 학생 시트 이름과 다르면 '학생' 시트 비고에 '${FORMAL_NAME_EXAMPLE}'처럼 정식 이름을 적어 두면 같은 학생으로 연결됩니다.`,
    "개설강의실은 '담당 수업'의 '개설강의실'과 같은 이름이어야 합니다. 이동반이 아직 정해지지 않았으면 개설강의실을 비워 둡니다(그 줄은 정해질 때까지 수업에 연결되지 않습니다).",
    "수업은 '담당 수업'과 '수강'을 함께 올려야 바뀝니다."
  ],
  clubList: [
    '학기 초에 동아리가 정해지면 한 줄에 동아리 하나씩 적습니다.',
    `담당 교사가 두 분이면 쉼표로 나눠 적습니다(예: 김가, 이나). ${SAME_NAME}`,
    '담당 교사 이메일은 비워 두어도 됩니다. 학교 계정에 같은 이름 선생님이 한 분이면 앱이 채웁니다. 두 분이면 쉼표 순서대로 적습니다.',
    '수업 위치에는 동아리 활동 교실을 적습니다(예: 과학실, 302호).',
    "학생은 '학생 동아리 편성' 양식에 적습니다. 학생 쪽 동아리명은 이 목록의 동아리명과 같게 적어야 담당 교사·수업 위치가 붙습니다.",
    '동아리 목록은 앱 설정 폴더에 따로 저장되고 모든 선생님이 볼 수 있습니다.'
  ],
  club: [
    '한 줄에 학생 한 명씩 적습니다. 학번은 5자리(예: 10101)입니다. 두 동아리에 든 학생은 두 줄로 적습니다.',
    "동아리명은 '동아리 목록'에 적은 이름과 같게 적습니다. 담당 교사·수업 위치는 동아리 목록에서 저절로 붙으므로 여기에는 적지 않습니다.",
    '동아리 목록을 함께 올리지 않으면 지금 동아리 목록을 그대로 씁니다.',
    "학생 동아리 편성은 학생 통합 자료 '학생' 시트의 '동아리' 칸에 들어가고 모든 선생님이 볼 수 있습니다. '학생' 시트를 올릴 때 동아리 칸을 채워도 됩니다. 전화번호 같은 개인정보는 적지 않습니다."
  ],
  schedule: [
    "'교사 시간표' 시트는 선생님마다 한 줄, '학급 시간표' 시트는 반마다 한 줄입니다(예: 1-1).",
    `교사 시트 칸에는 '강의실 과목'(예: 209 국어)을 적습니다. 학급 시트 칸에는 과목을 적습니다. 수업이 없으면 비워 둡니다. ${SAME_NAME}`,
    '요일·교시 머리글 두 줄은 지우거나 옮기지 않습니다. 요일 이름은 그 요일 1교시 칸에만 있으면 됩니다(칸을 합치지 않아도 됩니다). 다른 파일에서 복사할 때는 값으로 붙여넣기 합니다.',
    '8교시가 있으면 요일마다 7교시 열 바로 뒤에 새 열을 넣고 머리글에 8교시라고 적습니다(맨 오른쪽 끝에만 붙이면 금요일 8교시로 읽힙니다).',
    "올리면 선생님 통합 자료의 '교사 시간표'·'학급 시간표' 시트만 이 내용으로 바뀝니다. '담당 수업'·'선생님' 같은 다른 시트는 그대로 남습니다."
  ]
};

export function templateFileName(kind: NyTemplateKind, year: number): string {
  return `${year}학년도 ${NY_LABEL[kind]} 양식.xlsx`;
}

/** 양식에 옮기지 않는 열: 앱의 개인정보 판정 + 양식에서 더 조심할 낱말(확인자 2회차) */
const TEMPLATE_PII = ['birth', 'address', '보호자', '부모', '학부모', '우편', '거주', '성별', '건강', '알레르기', '종교', '다문화', '수급', '성적', '특이', '상담', '장애', '가정'];
const keyOf = (h: string): string => String(h || '').replace(/[\s_·.()]/g, '').toLowerCase();
export function templatePii(h: string): boolean {
  const n = keyOf(h);
  return isPiiHeader(h) || TEMPLATE_PII.some((w) => n.indexOf(w) >= 0);
}
/** 학생 양식에 옮겨도 되는 지금 명단 열(허용 목록) */
const STUDENT_EXTRA = ['학번', '비고', '메모', '학적', '학적상태', '상태', '동아리'];
/** 담임 양식에 옮기면 다른 종류로 잘못 알아보는 열 */
const HOMEROOM_SKIP = ['name', 'id', 'email', 'club', 'clubTeacher', 'clubTeacherEmail', 'clubPlace', 'num'];

/**
 * 담임·학생 양식 머리글: 지금 명단 시트의 열 순서를 그대로 쓰고(지금 줄을 복사해 붙여도 맞게),
 * 양식에 꼭 있어야 할 열 중 없는 것만 뒤에 붙인다. 개인정보 열은 옮기지 않는다.
 * 만든 머리글이 다른 종류로 읽히면 기본 머리글을 쓴다.
 */
export function mergeHeaderInfo(kind: 'homeroom' | 'student', current: string[] | undefined): { header: string[]; dropped: string[] } {
  const base = DEFAULT_HEADERS[kind];
  const out: string[] = [];
  const dropped: string[] = [];
  const fields: string[] = [];
  const keys: string[] = [];
  const add = (h: string): void => {
    const f = fieldOfHeader(h);
    if (keys.indexOf(keyOf(h)) >= 0 || (f && fields.indexOf(f) >= 0)) return;
    out.push(h);
    keys.push(keyOf(h));
    if (f) fields.push(f);
  };
  (current || []).forEach((x) => {
    const h0 = String(x || '').trim();
    if (!h0) return;
    const f = fieldOfHeader(h0);
    // 담임 시트의 '이메일' 열은 그 자리에 '담임 이메일'로(지금 순서 유지)
    const h = kind === 'homeroom' && f === 'email' ? '담임 이메일' : h0;
    if (templatePii(h) || keyOf(h) === '개설강의실') {
      dropped.push(h0);
      return;
    }
    if (kind === 'student') {
      const isBase = base.some((b) => !!f && fieldOfHeader(b) === f) || base.map(keyOf).indexOf(keyOf(h)) >= 0;
      if (!isBase && f !== 'id' && STUDENT_EXTRA.indexOf(keyOf(h)) < 0) {
        dropped.push(h0);
        return;
      }
    } else if (f && f !== 'email' && HOMEROOM_SKIP.indexOf(f) >= 0) {
      dropped.push(h0);
      return;
    }
    add(h);
  });
  base.forEach(add);
  // 지금 시트에 센스쿨 계정 열이 없어 뒤에 붙었으면 MS 계정 열 바로 뒤로 옮긴다(양식 열 순서와 같게)
  if (kind === 'student') {
    const si = out.findIndex((h) => fieldOfHeader(h) === 'sen');
    const ei = out.findIndex((h) => fieldOfHeader(h) === 'email');
    if (si > ei + 1 && ei >= 0 && !(current || []).some((h) => fieldOfHeader(String(h || '')) === 'sen')) out.splice(ei + 1, 0, out.splice(si, 1)[0]);
  }
  return detectKind([out]) === kind ? { header: out, dropped: dropped.filter((d) => out.indexOf(d) < 0) } : { header: base.slice(), dropped: [] };
}

export function mergeHeader(kind: 'homeroom' | 'student', current: string[] | undefined): string[] {
  return mergeHeaderInfo(kind, current).header;
}

/** 이동반 편성 양식의 학기 기본값: 바꿀 학년도가 올해이고 7월 이후이거나, 지난 학년도(1~2월)면 2학기 */
export function defaultSemester(year: number, now: Date = new Date()): number {
  const y = now.getFullYear();
  if (year < y) return 2;
  return year === y && now.getMonth() >= 6 ? 2 : 1;
}

/** 머리글을 앱이 쓰는 모양으로: 빈 칸·중복 제거 */
function cleanHeader(h: string[] | undefined): string[] | undefined {
  if (!h) return undefined;
  const out: string[] = [];
  h.forEach((x) => {
    const v = String(x || '').trim();
    if (v && out.indexOf(v) < 0) out.push(v);
  });
  return out.length ? out : undefined;
}

/** 양식에 넣을 시트들(이름·줄). 테스트하기 쉽게 엑셀 만들기와 나눔 */
export function templateSheets(kind: NyTemplateKind, year: number, header?: string[], semester: number = 1): { name: string; rows: string[][]; headRow: number }[] {
  if (kind === 'schedule') {
    const head = (first: string): string[] => {
      const r = [first];
      DAYS.forEach((d) => {
        r.push(d);
        for (let p = 1; p < PERIODS; p++) r.push('');
      });
      return r;
    };
    const sub = ['', ...DAYS.reduce<string[]>((a) => a.concat(Array.from({ length: PERIODS }, (_, i) => `${i + 1}교시`)), [])];
    return [
      { name: '교사 시간표', rows: [head('교사'), sub], headRow: 2 },
      { name: '학급 시간표', rows: [head('학급'), sub], headRow: 2 }
    ];
  }
  if (kind === 'homeroom' || kind === 'student') return [{ name: SHEET[kind], rows: [mergeHeader(kind, cleanHeader(header))], headRow: 1 }];
  const h = cleanHeader((header || []).filter((x) => !templatePii(String(x || '')))) || DEFAULT_HEADERS[kind];
  if (kind === 'course') return [{ name: SHEET.course, rows: [['학년도', String(year), '학기', String(semester === 2 ? 2 : 1)], h], headRow: 2 }];
  return [{ name: SHEET[kind], rows: [h], headRow: 1 }];
}

/** 빈 양식 엑셀(작성 방법 시트 포함). 모든 칸을 글자 서식으로 두어 학번·전화번호 앞 0이 지워지지 않게 한다 */
export async function buildTemplate(kind: NyTemplateKind, year: number, header?: string[], semester: number = 1): Promise<ArrayBuffer> {
  return writeTemplate(
    templateSheets(kind, year, header, semester),
    kind === 'schedule',
    `${year}학년도 ${NY_LABEL[kind]} 양식`,
    HELP[kind].concat(kind === 'schedule' ? [] : COMMON),
    "다 적었으면 ⚙️ 관리 › 새 학년도 바꾸기에 올립니다. 이 '작성 방법' 시트는 지우지 않아도 됩니다."
  );
}

/**
 * 관리 › 새 학년도·학생 자료 › 학기 중 다시 올리기 양식(1.72.1 → 1.77.0 한 파일로).
 * 시트 '학생'(학생 정보)·'수강'(선택 과목, 학생편성현황 모양)·'학생 동아리'·'동아리 목록'(2.3.0). 쓰는 시트만 채우면 되고, 적은 학생·동아리만 더하거나 고친다.
 */
export const MID_SHEETS = { detail: DETAIL_SHEET, enroll: '수강', club: CLUB_MEMBER_SHEET, clubList: CLUB_LIST_SHEET, sen: '센스쿨 계정' };
/** 학기 중 다시 올리기 '센스쿨 계정' 시트 머리글(학번·센스쿨 계정 두 칸) */
export const SEN_HEADERS = ['학번', '센스쿨 계정'];
const MID_HELP = [
  '전입생이 오거나 몇몇 학생 정보가 바뀌었을 때 그 학생만 적어 올립니다. 파일에 없는 학생은 그대로 두고 빠지지 않습니다.',
  "쓰는 시트만 채웁니다. 예: 전입생 한 명이면 '학생'에 한 줄, '수강'에 그 학생 수업 수만큼, '학생 동아리'에 한 줄.",
  "학생: 한 줄에 학생 한 명. 학년·반·번호는 숫자만(또는 학번 5자리, 예: 10101). 생년월일은 2009.03.03.처럼 적습니다. 비워 둔 칸은 지금 값을 그대로 둡니다(지우지 않음).",
  "수강: 한 줄에 학생 한 명의 수업 하나(한 학생이 여러 줄). 개설강의실은 선생님 통합 자료 '담당 수업'의 '개설강의실'과 같은 이름이어야 수업 선생님과 연결됩니다. 올린 학생의 수강은 이 줄들로 통째로 바뀝니다(그 학생의 빠진 수업도 지워짐). 나이스 학생편성현황에서 그 학생 줄만 복사해 붙여도 됩니다.",
  `수강 성명이 외국 정식 이름처럼 학생 통합 자료 '학생' 시트 이름과 다르면, '학생' 시트 비고에 '${FORMAL_NAME_EXAMPLE}'처럼 적어 두면 같은 학생으로 연결됩니다(이 양식의 '학생' 시트 비고가 아니라 학생 통합 자료의 '학생' 시트입니다).`,
  "학생 동아리: 한 줄에 학생 한 명(두 동아리면 두 줄). 동아리명은 동아리 목록과 같은 이름으로 적습니다. 담당 교사·수업 위치는 동아리 목록에서 붙습니다. 올린 학생의 동아리만 바뀝니다.",
  "동아리 목록: 새 동아리가 생기거나 담당 교사·수업 위치가 바뀐 동아리만 적습니다. 적은 동아리만 더하거나 고치고, 비워 둔 칸은 지금 값을 그대로 둡니다. 담당 교사 이메일은 비워 두면 앱이 학교 계정에서 찾아 채웁니다.",
  "센스쿨 계정: 학기 초에 센스쿨 아이디를 받으면 학번·센스쿨 계정 두 칸만 적습니다. 학생 통합 자료 '학생' 시트의 센스쿨 계정 칸만 바뀝니다. 비워 둔 칸은 지금 값을 그대로 두고, 지우려면 '지움'이라고 적습니다. 비밀번호는 적지 않습니다.",
  '담임이 앱에서 적은 전화·비고·상담 기록과 명단 상태는 그대로 남습니다.',
  `${SAME_NAME}`,
  '이 파일에는 학생 개인정보가 들어갑니다. 올린 뒤에는 내 컴퓨터의 파일을 지우고, 메신저·메일로 주고받지 않습니다.'
];
export function midYearTemplateFileName(year: number): string {
  return `${year}학년도 학기 중 다시 올리기 양식.xlsx`;
}
/** enrollHeader: 지금 학생 통합 자료 '수강' 머리글(있으면 그 열 순서로, 개인정보 열 뺌) */
export function midYearTemplateSheets(enrollHeader?: string[]): { name: string; rows: string[][]; headRow: number }[] {
  const eh = cleanHeader((enrollHeader || []).filter((x) => !templatePii(String(x || ''))));
  const enroll = eh && detectKind([eh]) === 'enroll' ? eh : DEFAULT_HEADERS.enroll;
  return [
    { name: MID_SHEETS.detail, rows: [DETAIL_HEADERS.slice()], headRow: 1 },
    { name: MID_SHEETS.enroll, rows: [enroll.slice()], headRow: 1 },
    { name: MID_SHEETS.club, rows: [CLUB_MEMBER_HEADERS.slice()], headRow: 1 },
    { name: MID_SHEETS.clubList, rows: [CLUB_LIST_HEADERS.slice()], headRow: 1 },
    { name: MID_SHEETS.sen, rows: [SEN_HEADERS.slice()], headRow: 1 }
  ];
}
export async function buildMidYearTemplate(year: number, enrollHeader?: string[]): Promise<ArrayBuffer> {
  return writeTemplate(
    midYearTemplateSheets(enrollHeader),
    false,
    `${year}학년도 학기 중 다시 올리기 양식`,
    MID_HELP.concat(COMMON),
    "다 적었으면 ⚙️ 관리 › 새 학년도·학생 자료 › 학기 중 다시 올리기에 올립니다. 이 '작성 방법' 시트는 지우지 않아도 됩니다."
  );
}

export async function writeTemplate(sheets: { name: string; rows: string[][]; headRow: number }[], grid: boolean, title: string, lines: string[], footer: string): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  for (const s of sheets) {
    const ws = wb.addWorksheet(s.name);
    const width = Math.max(...s.rows.map((r) => r.length));
    for (let c = 1; c <= width; c++) {
      const col = ws.getColumn(c);
      col.numFmt = '@';
      const longest = Math.max(...s.rows.map((r) => String(r[c - 1] || '').length));
      col.width = grid ? (c === 1 ? 12 : 10) : Math.max(10, Math.min(30, longest * 2 + 4));
    }
    s.rows.forEach((r) => ws.addRow(r));
    for (let r = 1; r <= s.headRow; r++) {
      const row = ws.getRow(r);
      row.font = { bold: true };
      row.eachCell((cell) => {
        if (String(cell.value || '') !== '') cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEDE9FE' } };
      });
    }
    ws.views = [{ state: 'frozen', ySplit: s.headRow, xSplit: grid ? 1 : 0 }];
    // 작성 방법 시트가 맨 뒤라 놓치기 쉬워 첫 칸에 메모로 알린다(디자이너 1회차)
    ws.getCell(1, 1).note = "적는 방법은 아래쪽 '작성 방법' 시트를 보세요.";
  }
  const help = wb.addWorksheet(HELP_SHEET);
  help.getColumn(1).width = 100;
  help.addRow([title]).font = { bold: true, size: 13 };
  help.addRow([]);
  lines.forEach((t, i) => help.addRow([`${i + 1}. ${t}`]));
  help.addRow([]);
  help.addRow([footer]);
  help.eachRow((row) => {
    row.alignment = { wrapText: true, vertical: 'top' };
    const len = String(row.getCell(1).value || '').length;
    if (len > 45) row.height = 16 * Math.ceil(len / 45);
  });
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}
