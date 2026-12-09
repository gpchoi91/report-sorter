/**
 * 파일 이름·경로·셀 텍스트에서 학생(학년·반·번호)을 찾아내는 순수 함수 모음.
 * 브라우저/SharePoint에 의존하지 않으므로 단위 테스트 대상이다.
 */

export interface IStudentRef {
  grade: number;   // 학년 1~3
  cls: number;     // 반 1~20
  num: number;     // 번호 1~99
}

export interface IStudent extends IStudentRef {
  name: string;
  email?: string;
}

export interface IHomeroom {
  grade: number;
  cls: number;
  teacherName: string;
  teacherEmail?: string;
}

export const MAX_CLASS = 20;

/** 5자리 학번 10415 형태 */
export function toStudentId(s: IStudentRef): string {
  return `${s.grade}${pad2(s.cls)}${pad2(s.num)}`;
}

/** 학년반 3자리 104 형태 (10반 이상이면 110) */
export function toClassCode(grade: number, cls: number): string {
  return `${grade}${pad2(cls)}`;
}

export function classKey(grade: number, cls: number): string {
  return `${grade}-${cls}`;
}

export function pad2(n: number): string {
  return n < 10 ? `0${n}` : String(n);
}

function valid(grade: number, cls: number, num: number): boolean {
  return grade >= 1 && grade <= 3 && cls >= 1 && cls <= MAX_CLASS && num >= 1 && num <= 99;
}

// 전각 숫자·각종 공백·구분자 정리
function normalize(text: string): string {
  return text
    .normalize('NFC')
    .replace(/[０-９]/g, (d) => String.fromCharCode(d.charCodeAt(0) - 0xfee0))
    .replace(/[ 　]/g, ' ');
}

/**
 * 텍스트에서 학생 참조를 모두 찾는다. 순서대로 반환, 중복 제거.
 * 인식 형식:
 *  - 1학년 4반 15번 / 1학년4반15번 / 1학년 4반 15 (공백·생략 허용)
 *  - 1-4-15, 1_4_15, 1.4.15 (구분자 - _ . 공백)
 *  - 5자리 학번 10415 (앞뒤가 숫자가 아닐 때만. 26_10415@... 처럼 접두가 붙어도 인식)
 */
export function findStudentRefs(raw: string): IStudentRef[] {
  const text = normalize(raw);
  const found: IStudentRef[] = [];
  const seen = new Set<string>();
  const push = (g: number, c: number, n: number): void => {
    if (!valid(g, c, n)) return;
    const k = `${g}-${c}-${n}`;
    if (seen.has(k)) return;
    seen.add(k);
    found.push({ grade: g, cls: c, num: n });
  };

  // 1) 한글 표기: 1학년 4반 15번
  // '2학년 3반 2차 보고서', '3반 2조'처럼 숫자에 바로 붙은 차·회·조…는 학생 번호로 보지 않는다
  // (띄어 쓴 '15 장미영', '7 조민수'는 번호 + 이름)
  const kor = /([1-3])\s*학년\s*(\d{1,2})\s*반\s*(\d{1,2})(?!\d)(?!(?:차|회|조|모둠|팀|기|주|장|단원|학기|교시|쪽|페이지|부))\s*번?/g;
  let m: RegExpExecArray | null;
  while ((m = kor.exec(text)) !== null) push(+m[1], +m[2], +m[3]);

  // 2) 구분자 표기: 1-4-15 (앞뒤 숫자 금지, 날짜 2026-12-05 같은 4자리 연도는 제외됨)
  const sep = /(?<!\d)([1-3])[-_. ](\d{1,2})[-_. ](\d{1,2})(?!\d)/g;
  while ((m = sep.exec(text)) !== null) push(+m[1], +m[2], +m[3]);

  // 3) 5자리 학번
  const five = /(?<!\d)([1-3])(\d{2})(\d{2})(?!\d)/g;
  while ((m = five.exec(text)) !== null) push(+m[1], +m[2], +m[3]);

  return found;
}

/** 첫 번째로 찾은 학생 참조 */
export function findStudentRef(text: string): IStudentRef | undefined {
  return findStudentRefs(text)[0];
}

/**
 * "1학년 4반", "1-4반", "104반" 처럼 반만 적힌 경우(시트 이름·폴더 이름 등).
 */
export function findClassOnly(raw: string): { grade: number; cls: number } | undefined {
  const text = normalize(raw);
  let m = /([1-3])\s*학년\s*(\d{1,2})\s*반/.exec(text);
  if (m) return checkClass(+m[1], +m[2]);
  m = /(?<!\d)([1-3])\s*-\s*(\d{1,2})\s*반/.exec(text);
  if (m) return checkClass(+m[1], +m[2]);
  m = /(?<!\d)([1-3])(\d{2})\s*반/.exec(text);
  if (m) return checkClass(+m[1], +m[2]);
  return undefined;
}

function checkClass(g: number, c: number): { grade: number; cls: number } | undefined {
  return g >= 1 && g <= 3 && c >= 1 && c <= MAX_CLASS ? { grade: g, cls: c } : undefined;
}

/** 명단에서 이름이 텍스트에 포함된 학생을 찾는다(정확히 1명일 때만 반환). */
export function findStudentByName(text: string, roster: IStudent[]): IStudent | undefined {
  const t = normalize(text);
  // 긴 이름부터 비교해 '이진'이 '이진우'에 걸리는 문제를 줄인다
  const hits = roster.filter((s) => s.name.length >= 2 && t.indexOf(s.name) >= 0);
  if (hits.length === 0) return undefined;
  const maxLen = Math.max(...hits.map((h) => h.name.length));
  const best = hits.filter((h) => h.name.length === maxLen);
  return best.length === 1 ? best[0] : undefined;
}

export interface IClassifyResult {
  grade?: number;
  cls?: number;
  student?: IStudent | IStudentRef;
  /** 어떤 근거로 판단했는지(미리보기 표시용) */
  reason: 'id' | 'name' | 'class' | 'none' | 'ambiguous';
}

/**
 * 파일 경로(zip 내부 폴더 포함)로 반을 판별한다.
 * 여러 학생 참조가 있고 반이 서로 다르면 'ambiguous'.
 */
export function classifyPath(path: string, roster: IStudent[]): IClassifyResult {
  const refs = findStudentRefs(path);
  if (refs.length > 0) {
    const classes = new Set(refs.map((r) => classKey(r.grade, r.cls)));
    if (classes.size > 1) return { reason: 'ambiguous' };
    const r = refs[0];
    const st = roster.find((s) => s.grade === r.grade && s.cls === r.cls && s.num === r.num);
    return { grade: r.grade, cls: r.cls, student: st || r, reason: 'id' };
  }
  const byName = findStudentByName(path, roster);
  if (byName) return { grade: byName.grade, cls: byName.cls, student: byName, reason: 'name' };
  const c = findClassOnly(path);
  if (c) return { grade: c.grade, cls: c.cls, reason: 'class' };
  return { reason: 'none' };
}

/** 학년도: 3월~12월은 그 해, 1~2월은 전년도 */
export function currentSchoolYear(now: Date = new Date()): number {
  const y = now.getFullYear();
  return now.getMonth() + 1 >= 3 ? y : y - 1;
}

/** SharePoint 폴더/파일 이름에 쓸 수 없는 문자 제거. 너무 길면 줄이되 확장자는 남긴다 */
export function sanitizeName(name: string, max: number = 120): string {
  const clean = (name || '')
    .normalize('NFC')
    // eslint-disable-next-line no-control-regex
    .replace(/["*:<>?/\\|\u0000-\u001f]/g, ' ')
    .replace(/\s+/g, ' ')
    .replace(/^[\s.~]+|[\s.]+$/g, '');
  if (clean.length <= max) return clean;
  const dot = clean.lastIndexOf('.');
  const ext = dot > 0 && clean.length - dot <= 8 ? clean.slice(dot) : '';
  return clean.slice(0, max - ext.length).replace(/[\s.]+$/, '') + ext;
}

/** 학년반 폴더 이름: 104(최기쁨) */
export function classFolderName(h: IHomeroom): string {
  return `${toClassCode(h.grade, h.cls)}(${sanitizeName(h.teacherName)})`;
}

export function yearFolderName(year: number): string {
  return `${year}학년도`;
}

/** Teams 표시 이름 뒤에 붙은 부서·계정 표기를 뗀다: "최기쁨(교육정보부/홈페이지, 3501)" → "최기쁨" */
export function shortName(displayName: string): string {
  const n = (displayName || '').replace(/\s*[([{（].*$/, '').trim();
  return n || (displayName || '').trim();
}
