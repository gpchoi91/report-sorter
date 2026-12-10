import { loadExcelJS } from './excelSplit';
import { CLUB_HEADERS, NY_LABEL, NyKind, fieldOfHeader, isPiiHeader } from './newYear';

/**
 * 새 학년도 바꾸기에 올릴 빈 엑셀 양식. 머리글은 앱이 알아보는 이름(newYear.ts detectKind)과 같게 만든다.
 * 이동반 편성·학생편성현황은 지금 명단 엑셀의 머리글을 받으면 그것을 쓴다(열이 그대로 옮겨지게).
 */
export type NyTemplateKind = NyKind | 'schedule';

export const TEMPLATE_KINDS: NyTemplateKind[] = ['homeroom', 'student', 'course', 'enroll', 'club', 'schedule'];

export const DEFAULT_HEADERS: Record<NyKind, string[]> = {
  homeroom: ['학년', '반', '담임', '담임 이메일'],
  student: ['학년', '반', '번호', '이름', '계정', '생년월일', '학생 전화', '보호자 전화'],
  course: ['학년', '블록', '이동반', '과목', '개설강의실', '교사'],
  enroll: ['학년도', '학기', '학년', '반', '번호', '성명', '개설과목', '개설강의실'],
  club: CLUB_HEADERS
};

/** 시트 이름(엑셀 시트 이름은 31자, 괄호·대괄호 일부 못 씀) */
const SHEET: Record<NyKind, string> = {
  homeroom: '담임 명단',
  student: '학생 명단',
  course: '이동반 편성',
  enroll: '학생편성현황',
  club: '동아리 명단'
};

/** 양식 안 설명 시트 이름(올릴 때 이 시트는 자료로 보지 않음) */
export const HELP_SHEET = '작성 방법';

const DAYS = ['월', '화', '수', '목', '금'];
const PERIODS = 7;

const SAME_NAME = '같은 이름 선생님이 있으면 앱과 같게 괄호로 구분해 적습니다(예: 김영수(국어)).';
const COMMON = [
  "머리글(색칠된 줄)의 이름은 바꾸거나 지우지 마세요. 앱은 머리글 이름으로 칸을 알아봅니다.",
  '다른 파일에서 복사할 때는 수식 말고 값으로 붙여넣기(붙여넣기 옵션 › 값) 해 주세요.',
  '정렬할 때는 머리글 줄은 빼고 그 아래 줄만 골라 정렬합니다.'
];

const HELP: Record<NyTemplateKind, string[]> = {
  homeroom: [
    '한 줄에 한 반씩 적습니다. 학년은 1~3, 반은 숫자만 적습니다(예: 1, 2).',
    '담임 이메일은 선생님의 학교 메일 주소(@가 들어간 주소)를 적어 주세요. 같은 이름 선생님이 있어도 이메일로 구분됩니다.',
    "담임이 아직 정해지지 않은 반은 '미정'으로 적으면 그 반만 빼고 바꿉니다.",
    '담임 이메일 오른쪽에 다른 열이 있으면 지금 명단 엑셀에 있던 열입니다. 적은 내용이 그대로 옮겨지고, 필요 없으면 비워 두면 됩니다.'
  ],
  student: [
    '한 줄에 학생 한 명씩 적습니다. 학년·반·번호는 숫자만 적습니다.',
    '계정은 학생 Microsoft 365 계정 메일입니다. 같은 계정이 두 번 나오면 바꾸기가 막힙니다.',
    "생년월일·학생 전화·보호자 전화는 적어도 됩니다. 담임 선생님의 '우리 반' 화면(그 반 담임과 관리자만 열람)에만 저장되고, 학교 명단 엑셀과 설정 파일에는 저장되지 않습니다. 없으면 비워 두세요.",
    '전출·자퇴한 학생은 넣지 마세요.',
    '이 파일에는 학생 개인정보가 들어갑니다. 올린 뒤에는 내 컴퓨터의 파일을 지우고, 메신저·메일로 주고받지 마세요.'
  ],
  course: [
    "맨 윗줄 '학년도'·'학기' 옆 칸을 확인합니다(1학기는 1, 2학기는 2). 앱은 이 칸으로 어느 학기 수업인지 압니다.",
    '한 줄에 이동반(수업) 하나씩 적습니다. 블록은 A~H처럼 선택과목 묶음 이름입니다.',
    "개설강의실은 학생편성현황의 '개설강의실'과 같은 이름이어야 학생이 수업에 연결됩니다.",
    `교사 칸에는 선생님 이름을 적습니다. ${SAME_NAME}`,
    '맨 윗줄(학년도·학기)은 지우거나 옮기지 마세요.'
  ],
  enroll: [
    '나이스에서 내려받은 학생편성현황 엑셀을 그대로 올려도 됩니다. 이 양식은 직접 만들 때만 쓰세요.',
    '한 줄에 학생 한 명의 수업 하나씩 적습니다(한 학생이 여러 줄).',
    "개설강의실은 이동반 편성의 '개설강의실'과 같은 이름이어야 합니다.",
    '수업은 이동반 편성과 학생편성현황 두 파일을 함께 올려야 바뀝니다.'
  ],
  club: [
    '한 줄에 학생 한 명씩 적습니다. 학번은 5자리(예: 10101)입니다.',
    `지도 교사가 두 분이면 쉼표로 나눠 적습니다(예: 김가, 이나). ${SAME_NAME}`,
    '동아리 명단은 앱 설정 폴더에 따로 저장되고 모든 선생님이 볼 수 있습니다. 전화번호 같은 개인정보는 적지 마세요.'
  ],
  schedule: [
    "'교사' 시트는 선생님마다 한 줄, '학급' 시트는 반마다 한 줄입니다(예: 1-1).",
    `칸에는 교사 시트는 '강의실 과목'(예: 209 국어), 학급 시트는 과목을 적습니다. 수업이 없으면 비워 둡니다. ${SAME_NAME}`,
    '요일·교시 머리글 두 줄은 지우거나 옮기지 마세요. 요일 이름은 그 요일 1교시 칸에만 있으면 됩니다(칸을 합치지 않아도 됩니다).',
    '8교시가 있으면 요일마다 7교시 열 바로 뒤에 열을 끼워 넣고 머리글에 8교시를 적습니다. 맨 오른쪽 끝에만 붙이면 금요일 8교시로 읽힙니다.',
    "올리면 시간표 엑셀 파일 전체가 이 파일 내용으로 바뀝니다(교사·학급 시트 말고 다른 시트는 빠짐)."
  ]
};

export function templateFileName(kind: NyTemplateKind, year: number): string {
  return `${year}학년도 ${NY_LABEL[kind]} 양식.xlsx`;
}

/** 지금 명단 엑셀 머리글 중 양식에 없는 열(개인정보 열 제외)을 기본 머리글 뒤에 붙인다(그 열이 비워지지 않게) */
export function mergeHeader(kind: 'homeroom' | 'student', current: string[] | undefined): string[] {
  const base = DEFAULT_HEADERS[kind].slice();
  const key = (h: string): string => String(h || '').replace(/\s/g, '');
  const fields = base.map(fieldOfHeader);
  const names = base.map(key);
  (current || []).forEach((x) => {
    const h = String(x || '').trim();
    if (!h || isPiiHeader(h)) return;
    const f = fieldOfHeader(h);
    if (names.indexOf(key(h)) >= 0) return;
    if (f && (fields.indexOf(f) >= 0 || (kind === 'homeroom' && f === 'email'))) return;
    base.push(h);
    names.push(key(h));
    if (f) fields.push(f);
  });
  return base;
}

/** 이동반 편성 양식의 학기 기본값: 바꿀 학년도가 올해이고 7월 이후면 2학기 */
export function defaultSemester(year: number, now: Date = new Date()): number {
  return year === now.getFullYear() && now.getMonth() >= 6 ? 2 : 1;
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
      { name: '교사', rows: [head('교사'), sub], headRow: 2 },
      { name: '학급', rows: [head('학급'), sub], headRow: 2 }
    ];
  }
  if (kind === 'homeroom' || kind === 'student') return [{ name: SHEET[kind], rows: [mergeHeader(kind, cleanHeader(header))], headRow: 1 }];
  const h = cleanHeader(header) || DEFAULT_HEADERS[kind];
  if (kind === 'course') return [{ name: SHEET.course, rows: [['학년도', String(year), '학기', String(semester === 2 ? 2 : 1)], h], headRow: 2 }];
  return [{ name: SHEET[kind], rows: [h], headRow: 1 }];
}

/** 빈 양식 엑셀(작성 방법 시트 포함). 모든 칸을 글자 서식으로 두어 학번·전화번호 앞 0이 지워지지 않게 한다 */
export async function buildTemplate(kind: NyTemplateKind, year: number, header?: string[], semester: number = 1): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  for (const s of templateSheets(kind, year, header, semester)) {
    const ws = wb.addWorksheet(s.name);
    const width = Math.max(...s.rows.map((r) => r.length));
    for (let c = 1; c <= width; c++) {
      const col = ws.getColumn(c);
      col.numFmt = '@';
      const longest = Math.max(...s.rows.map((r) => String(r[c - 1] || '').length));
      col.width = kind === 'schedule' ? (c === 1 ? 12 : 10) : Math.max(10, Math.min(30, longest * 2 + 4));
    }
    s.rows.forEach((r) => ws.addRow(r));
    for (let r = 1; r <= s.headRow; r++) {
      const row = ws.getRow(r);
      row.font = { bold: true };
      row.eachCell((cell) => {
        if (String(cell.value || '') !== '') cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEDE9FE' } };
      });
    }
    ws.views = [{ state: 'frozen', ySplit: s.headRow, xSplit: kind === 'schedule' ? 1 : 0 }];
    // 작성 방법 시트가 맨 뒤라 놓치기 쉬워 첫 칸에 메모로 알린다(디자이너 1회차)
    ws.getCell(1, 1).note = "적는 방법은 아래쪽 '작성 방법' 시트를 보세요.";
  }
  const help = wb.addWorksheet(HELP_SHEET);
  help.getColumn(1).width = 100;
  help.addRow([`${year}학년도 ${NY_LABEL[kind]} 양식`]).font = { bold: true, size: 13 };
  help.addRow([]);
  HELP[kind].concat(COMMON).forEach((t, i) => help.addRow([`${i + 1}. ${t}`]));
  help.addRow([]);
  help.addRow(["다 적었으면 ⚙️ 관리 › 새 학년도 바꾸기에 올리세요. 머리글(첫 줄) 이름은 바꾸지 마세요. 이 '작성 방법' 시트는 지우지 않아도 됩니다."]);
  help.eachRow((row) => {
    row.alignment = { wrapText: true, vertical: 'top' };
    const len = String(row.getCell(1).value || '').length;
    if (len > 50) row.height = 16 * Math.ceil(len / 50);
  });
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}
