import { maskName } from './studentName';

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
  /** MS 계정(학교 Microsoft 365 주소, 학생 시트 'MS 계정'·예전 '계정' 칸) */
  email?: string;
  /** 센스쿨(SEN스쿨) 계정 아이디(학생 시트 '센스쿨 계정' 칸, 받기 전이면 없음). 비밀번호는 어디에도 두지 않는다 */
  senAccount?: string;
  /** 학생 통합 자료 '학생' 시트의 동아리 칸(여러 개면 ', '로 이음, 정하기 전이면 없음) */
  club?: string;
  /** 학생 시트 비고 칸의 '정식 이름: …' 값(외국 이름 등, 없으면 비움). 이름 비교에만 쓰고 화면에는 name을 보인다(studentName.ts) */
  formalName?: string;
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

/** 질문·양식에 적어 둔 예시('(예: 1학년 1반 1번 홍길동)', '예) 10101'). 닫는 괄호나 칸 끝까지 */
const EXAMPLE = /(?<![가-힣A-Za-z])(?:(?:예시?|ex)\s*[:：)\]>]|예를 들(?:어|면))[^)|\n]*/gi;

/** 예시를 뺀 글: 예시로 적힌 학생·반은 그 자료의 학생·반이 아니다(R7B-2) */
export function withoutExample(text: string): string {
  return text.replace(EXAMPLE, ' ');
}

/**
 * 'N반' 뒤 숫자가 학생 번호가 아니게 하는 말(정규식 글, 숫자 바로 뒤): 2차·3모둠·12월·25명·1인 1역·3분·1박 2일·2번째·3D·12.24·12/24·1번~10번.
 * 명·인은 성이기도 해서 뒤에 한글이 둘 이상 이어지면('15명가온') 번호로 본다(R7B-1)
 */
export const NOT_NUMBER =
  '(?:차|회|조|모둠|팀|기|주|장|단원|학기|교시|쪽|페이지|부|월|일(?!기)|분(?!석)|번째|[명인](?![가-힣]{2})|명(?:에게|이서|으로)|박\\s*\\d|D(?![A-Za-z])' +
  '|\\.\\d|\\/\\d{1,2}(?=$|[\\s가-힣(])|\\s*번?\\s*[~∼]\\s*\\d|-\\d{1,2}\\s*번)';
const KOREAN_ID = `([1-3])\\s*학년\\s*(\\d{1,2})\\s*반\\s*(\\d{1,2})(?!\\d)(?!${NOT_NUMBER})\\s*번?`;

/**
 * 텍스트에서 학생 참조를 모두 찾는다. 순서대로 반환, 중복 제거. 예시로 적은 학생은 보지 않는다.
 * 인식 형식:
 *  - 1학년 4반 15번 / 1학년4반15번 / 1학년 4반 15 (공백·생략 허용)
 *  - 1-4-15, 1_4_15, 1.4.15 (구분자 - _ . 공백. 점은 시각·버전 모양이면 제외)
 *  - 5자리 학번 10415 (앞뒤가 숫자가 아닐 때만. 26_10415@... 처럼 접두가 붙어도 인식)
 */
export function findStudentRefs(raw: string, weakOut?: Set<string>): IStudentRef[] {
  const text = withoutExample(normalize(raw));
  const found: IStudentRef[] = [];
  const seen = new Set<string>();
  /** weak: 띄어쓰기 구분('1 2 3')·5자리 숫자(금액 30520 등)처럼 학번이 아닐 수도 있는 모양(U-10) */
  const push = (g: number, c: number, n: number, weak?: boolean): void => {
    if (!valid(g, c, n)) return;
    const k = `${g}-${c}-${n}`;
    if (seen.has(k)) return;
    seen.add(k);
    if (weak && weakOut) weakOut.add(k);
    found.push({ grade: g, cls: c, num: n });
  };

  // 1) 한글 표기: 1학년 4반 15번
  // '2학년 3반 2차 보고서', '3반 2조'처럼 숫자에 바로 붙은 차·회·조…(NOT_NUMBER)는 학생 번호로 보지 않는다
  // (띄어 쓴 '15 장미영', '7 조민수'는 번호 + 이름)
  // eslint-disable-next-line @rushstack/security/no-unsafe-regexp -- 코드에 박은 상수
  const kor = new RegExp(KOREAN_ID, 'g');
  let m: RegExpExecArray | null;
  while ((m = kor.exec(text)) !== null) push(+m[1], +m[2], +m[3]);

  // 2) 구분자 표기: 1-4-15 (앞뒤 숫자 금지, 날짜 2026-12-05 같은 4자리 연도는 제외됨)
  const sep = /(?<!\d)([1-3])[-_ ](\d{1,2})[-_ ](\d{1,2})(?!\d)/g;
  while ((m = sep.exec(text)) !== null) push(+m[1], +m[2], +m[3], m[0].indexOf(' ') >= 0);
  // 점 표기 1.4.15: 시각('오후 1.05.33')·버전('v1.2.3', '1.2.3.4')과 헷갈리므로 그런 모양은 뺀다
  const dot = /(?<![\dA-Za-z.])(?<!(?:오전|오후|AM|PM|am|pm)\s?)([1-3])\.(\d{1,2})\.(\d{1,2})(?!\d)(?!\.\d)(?!\s?(?:AM|PM|am|pm))/g;
  while ((m = dot.exec(text)) !== null) push(+m[1], +m[2], +m[3]);

  // 3) 5자리 학번
  const five = /(?<!\d)([1-3])(\d{2})(\d{2})(?!\d)/g;
  while ((m = five.exec(text)) !== null) {
    // 파일·폴더 이름 맨 앞('10120 홍길동.hwp')이나 Forms 계정 모양('26_10415@...')이면 학번으로 믿는다(명단에 없으면 id-unknown 확인 표시).
    // 그 밖의 자리('견적 30520원', '보고서 20513')는 금액·번호일 수 있어 명단에 있을 때만 학생으로 본다(U-10)
    const before = text.slice(0, m.index);
    const after = text.slice(m.index + m[0].length);
    const atStart = /(^|[\/\\])\s*$/.test(before);
    const unit = /^(원|만|천|개|명|점|쪽|%|건|회|번째|km|kg|m\b)/.test(after);
    push(+m[1], +m[2], +m[3], unit || !(atStart || after.charAt(0) === '@'));
  }

  return found;
}

/**
 * 엑셀 표를 붙여 넣은 글에서 맨 앞 '연번' 칸의 숫자를 뺀다(머리글 줄의 첫 칸이 연번·순번일 때, 그 아래 줄들).
 * '1 1 4 15'(연번 학년 반 번호)를 1학년 1반 4번으로 읽지 않게(R5F-2)
 */
export function dropSerial(text: string): string {
  let on = false;
  return String(text || '')
    .split(/\r?\n/)
    .map((l) => {
      if (/^\s*(연번|순번|순|no\.?)[\t ]+\S/i.test(l)) on = true;
      else if (/^\s*(학년|학번|반|번호|이름|성명)[\t ]+\S/.test(l) && !/\d/.test(l)) on = false;
      // 탭은 하나만 뺀다(바로 뒤 빈칸의 자리를 지킴)
      return on ? l.replace(/^ *\d{1,3}\.?(?: *\t| +)(?=[\t ]*\S)/, '') : l;
    })
    .join('\n');
}

/** 첫 번째로 찾은 학생 참조 */
export function findStudentRef(text: string): IStudentRef | undefined {
  return findStudentRefs(text)[0];
}

/**
 * "1학년 4반", "1-4반", "104반" 처럼 반만 적힌 경우(시트 이름·폴더 이름 등).
 */
export function findClassOnly(raw: string): { grade: number; cls: number } | undefined {
  const text = withoutExample(normalize(raw));
  let m = /([1-3])\s*학년\s*(\d{1,2})\s*반/.exec(text);
  if (m) return checkClass(+m[1], +m[2]);
  m = /(?:([1-3])\s*학년\s*)?(?<!\d)([1-3])\s*-\s*(\d{1,2})\s*반/.exec(text);
  // '2학년 1-3반'은 1학년 3반이 아니라 2학년 1~3반
  if (m) return m[1] && m[1] !== m[2] ? undefined : checkClass(+m[2], +m[3]);
  m = /(?<!\d)([1-3])(\d{2})\s*반/.exec(text);
  if (m) return checkClass(+m[1], +m[2]);
  return undefined;
}

/** 글에 적힌 반을 모두(겹치지 않게). '2학년 1반~3반'·'2학년 1반, 2반'처럼 학년 없이 이어 적은 반도 센다 */
export function findClasses(raw: string): { grade: number; cls: number }[] {
  const text = withoutExample(normalize(raw));
  const out: { grade: number; cls: number }[] = [];
  const push = (g: number, c: number): void => {
    const k = checkClass(g, c);
    if (k && !out.some((x) => x.grade === g && x.cls === c)) out.push(k);
  };
  let m: RegExpExecArray | null;
  const kor = /([1-3])\s*학년\s*(\d{1,2})\s*반((?:[\s,·ㆍ~∼&+와과및-]{1,4}\d{1,2}\s*반(?!장))*)/g;
  while ((m = kor.exec(text)) !== null) {
    const g = +m[1];
    push(g, +m[2]);
    (m[3].match(/\d{1,2}/g) || []).forEach((c) => push(g, +c));
  }
  const dash = /(?:([1-3])\s*학년\s*)?(?<!\d)([1-3])\s*-\s*(\d{1,2})\s*반/g;
  while ((m = dash.exec(text)) !== null) {
    if (m[1] && m[1] !== m[2]) {
      push(+m[1], +m[2]);
      push(+m[1], +m[3]);
    } else push(+m[2], +m[3]);
  }
  const three = /(?<!\d)([1-3])(\d{2})\s*반/g;
  while ((m = three.exec(text)) !== null) push(+m[1], +m[2]);
  return out;
}

function checkClass(g: number, c: number): { grade: number; cls: number } | undefined {
  return g >= 1 && g <= 3 && c >= 1 && c <= MAX_CLASS ? { grade: g, cls: c } : undefined;
}

const HANGUL = /[가-힣]/;

/**
 * 이름 일치 강도. 3글자 이상 이름이 들어 있거나 글 전체가 그 이름이면 'strong'.
 * 2글자 이름('하늘', '이진')은 다른 낱말의 일부일 수 있어, 앞뒤가 한글이 아닐 때만 'weak'로 본다
 * ('이진법'처럼 한글 낱말 속에 묻힌 것은 일치로 보지 않는다).
 */
function nameMatch(t: string, name: string): 'strong' | 'weak' | undefined {
  if (!name || name.length < 2) return undefined;
  if (t.trim() === name) return 'strong';
  if (name.length >= 3) return t.indexOf(name) >= 0 ? 'strong' : undefined;
  for (let i = t.indexOf(name); i >= 0; i = t.indexOf(name, i + 1)) {
    const before = i > 0 ? t.charAt(i - 1) : '';
    const after = t.charAt(i + name.length);
    if (!HANGUL.test(before) && !HANGUL.test(after)) return 'weak';
  }
  return undefined;
}

/**
 * 글을 영문(악센트 글자 포함) 낱말과 숫자 낱말로 나눈다(한글·띄어쓰기·밑줄·하이픈·점 등은 모두 낱말 경계, 소문자).
 * 영문과 숫자 사이도 나눈다('testname2' → 'testname', '2', 10회차 R10C-1)
 */
function latinWords(t: string): string[] {
  return t.toLowerCase().match(/[a-z\u00c0-\u024f]+|[0-9]+/g) || [];
}

/** 붙여 쓴 한 낱말로만 맞은 여러 낱말 정식 이름이 이보다 짧으면 흔한 낱말('make', 'mali', 'anna')일 수 있어 확인을 묻는다 */
const JOINED_SURE = 7;

/**
 * 학생 시트 비고의 정식 이름(외국 이름 등)이 글에 들어 있는지(8회차 A, 9회차 R9C-1, 10회차 R10C-1).
 * 한글 이름은 학생 시트 이름과 같은 규칙. 영문 이름은 낱말 단위로만 본다: 글의 낱말 몇 개가 차례로 정식 이름 낱말을
 * 하나 이상씩 붙인 것과 같을 때만('MAPLE TESTNAME', 'maple_testname', 'MapleTestname', 'ZoeQuill Bramble', 'MAPLE TESTNAME2차').
 * 다른 낱말 속에 든 글자('drama lines'의 'ma li', 'Carolina'의 'lina')는 일치로 보지 않는다. 영문은 붙인 길이 4글자 이상일 때만.
 * 여러 낱말 정식 이름이 글의 한 낱말로만 맞았거나 한 낱말 정식 이름인데, 그 길이가 7글자 미만이면 흔한 영어 낱말일 수 있어 'weak'(확인 필요)
 */
function formalMatch(t: string, formal: string | undefined): 'strong' | 'weak' | undefined {
  if (!formal) return undefined;
  if (HANGUL.test(formal)) return nameMatch(t, formal.replace(/\s/g, ''));
  const parts = latinWords(formal);
  const joined = parts.join('');
  if (joined.length < 4) return undefined;
  const words = latinWords(t);
  let weak = false;
  for (let i = 0; i < words.length; i++) {
    // i번째 낱말부터 정식 이름 낱말(p번째부터)을 붙인 것과 하나씩 맞춰 본다
    let p = 0;
    let j = i;
    while (j < words.length && p < parts.length) {
      let q = p;
      let acc = '';
      while (q < parts.length && acc.length < words[j].length) acc += parts[q++];
      if (acc !== words[j]) break;
      p = q;
      j++;
    }
    if (p < parts.length) continue;
    // 한 낱말 정식 이름('ANNA')도 7글자 미만이면 흔한 낱말·책 이름('Anna Karenina')일 수 있어 확인을 묻는다(11회차 R11C-8)
    if (j - i > 1 || joined.length >= JOINED_SURE) return 'strong';
    weak = true;
  }
  return weak ? 'weak' : undefined;
}

/** 이 학생 이름(학생 시트 이름 또는 정식 이름)이 글에 있는지 */
function studentInText(t: string, s: IStudent): boolean {
  return !!nameMatch(t, s.name) || !!formalMatch(t, s.formalName);
}

const sameRef = (a: IStudentRef, b: IStudentRef): boolean => a.grade === b.grade && a.cls === b.cls && a.num === b.num;

/**
 * 명단에서 이름이 텍스트에 들어 있는 학생을 찾는다(정확히 1명일 때만). weak: 2글자 이름이라 확인이 필요함. 정식 이름도 본다.
 * - 학생 시트 이름끼리는 긴 이름이 이긴다('이진'이 '이진우'에 걸리는 문제).
 * - 정식 이름으로만 걸린 학생은 길이로 이기지 않는다: 학생 시트 이름으로 걸린 다른 학생이 있으면 모호(undefined)로 두어 손으로 고르게 한다.
 *   한글 정식 이름이 다른 학생의 학생 시트 이름과 같은 경우도 어느 학생인지 알 수 없으므로 모호(R9C-7, 학생 시트를 읽을 때 따로 알림).
 * - 정식 이름으로만 걸린 학생이 둘 이상이어도 모호
 */
export function matchStudentByName(text: string, roster: IStudent[]): { student: IStudent; weak: boolean } | undefined {
  const t = withoutExample(normalize(text));
  const byName: { s: IStudent; k: 'strong' | 'weak' }[] = [];
  const byFormal: { s: IStudent; k: 'strong' | 'weak' }[] = [];
  roster.forEach((s) => {
    const k = nameMatch(t, s.name);
    if (k) {
      byName.push({ s, k });
      return;
    }
    const f = formalMatch(t, s.formalName);
    if (f) byFormal.push({ s, k: f });
  });
  const formalOnly = byFormal.filter((h) => !byName.some((n) => sameRef(n.s, h.s)));
  let best: { s: IStudent; k: 'strong' | 'weak' }[] = [];
  if (byName.length) {
    const maxLen = Math.max(...byName.map((h) => h.s.name.length));
    best = byName.filter((h) => h.s.name.length === maxLen);
  }
  if (formalOnly.length) {
    if (best.length || formalOnly.length > 1) return undefined;
    best = formalOnly;
  }
  return best.length === 1 ? { student: best[0].s, weak: best[0].k === 'weak' } : undefined;
}

/** 명단에서 이름이 텍스트에 포함된 학생을 찾는다(정확히 1명이고 확실할 때만 반환). */
export function findStudentByName(text: string, roster: IStudent[]): IStudent | undefined {
  const m = matchStudentByName(text, roster);
  return m && !m.weak ? m.student : undefined;
}

export interface IClassifyResult {
  grade?: number;
  cls?: number;
  /** 첫 학생(예전 호환) */
  student?: IStudent | IStudentRef;
  /** 파일에 적힌 학생 모두(모둠 보고서는 여럿) */
  students?: (IStudent | IStudentRef)[];
  /**
   * 어떤 근거로 판단했는지(미리보기 표시용)
   * - name-weak: 2글자 이름이나 짧은(7글자 미만) 영문 정식 이름으로만 찾음(낱말일 수 있어 확인 필요)
   * - id-unknown: 학번은 읽었지만 계정 명단에 없음(전학·오타)
   * - id-dup: 계정 명단에 같은 학번이 둘 이상(전학생 행이 남음 등)
   * - conflict: 학번과 이름이 서로 다른 학생을 가리킴(반을 정하지 않음)
   */
  reason: 'id' | 'name' | 'class' | 'none' | 'ambiguous' | 'name-weak' | 'id-unknown' | 'id-dup' | 'conflict';
  /** 학번으로 반을 정했지만 경로에 다른 학생의 짧은(2글자) 이름도 낱말로 있음 — 반은 학번대로, 참고로만 보인다 */
  weakOther?: IStudent;
}

/** 학번으로 명단을 찾는다. 같은 학번이 둘 이상이면 이름을 정하지 않는다(dup) */
export function lookupStudent(roster: IStudent[], r: IStudentRef): { student: IStudent | IStudentRef; known: boolean; dup: boolean } {
  const list = roster.filter((s) => s.grade === r.grade && s.cls === r.cls && s.num === r.num);
  if (list.length === 1) return { student: list[0], known: true, dup: false };
  if (list.length > 1) {
    // 이름까지 같으면(같은 행이 두 번) 한 명으로 본다
    const names = new Set(list.map((s) => s.name));
    if (names.size === 1) return { student: list[0], known: true, dup: false };
    return { student: { grade: r.grade, cls: r.cls, num: r.num }, known: true, dup: true };
  }
  return { student: { grade: r.grade, cls: r.cls, num: r.num }, known: false, dup: false };
}

/**
 * 파일 경로(zip 내부 폴더 포함)로 반을 판별한다.
 * 여러 학생 참조가 있고 반이 서로 다르거나, 한 이름에 여러 반이 적혀 있으면('2학년 1반~3반') 'ambiguous'.
 */
export function classifyPath(raw: string, roster: IStudent[]): IClassifyResult {
  // '(예시) 탐구보고서_20101 ○○○.hwp'처럼 나눠 준 양식 이름의 괄호 낱말만 지우고 뒤는 읽는다(R8A-2)
  const path = raw.replace(/[(（[【][^()（）[\]【】:：\d]{0,8}예시\s*[)）\]】]/g, ' ');
  const weak = new Set<string>();
  // 띄어쓰기 구분·5자리 숫자로만 잡힌 학번은 명단에 있을 때만 학생으로 본다(U-10: '1 2 3', 금액 30520 등). 명단이 비었으면 예전처럼
  const refs = findStudentRefs(path, weak).filter((r) => !roster.length || !weak.has(`${r.grade}-${r.cls}-${r.num}`) || lookupStudent(roster, r).known);
  if (refs.length > 0) {
    const classes = new Set(refs.map((r) => classKey(r.grade, r.cls)));
    if (classes.size > 1) return { reason: 'ambiguous' };
    const looked = refs.map((r) => lookupStudent(roster, r));
    const students = looked.map((x) => x.student);
    // 학번 학생의 이름이 경로에 없고, 다른 학생 이름이 경로에 있으면 어느 쪽인지 알 수 없다
    const t = normalize(path);
    const named = students.filter((s) => (s as IStudent).name);
    const anyIdName = named.some((s) => studentInText(t, s as IStudent));
    let weakOther: IStudent | undefined;
    if (!anyIdName) {
      const other = matchStudentByName(path, roster);
      const ids = new Set(refs.map((r) => `${r.grade}-${r.cls}-${r.num}`));
      if (other && !ids.has(`${other.student.grade}-${other.student.cls}-${other.student.num}`)) {
        // 2글자 이름의 약한 일치('하늘 관측')는 학번을 뒤집지 않는다(참고로만)
        if (!other.weak) return { reason: 'conflict' };
        weakOther = other.student;
      }
    }
    const r = refs[0];
    const reason: IClassifyResult['reason'] = looked.some((x) => x.dup) ? 'id-dup' : looked.some((x) => !x.known) ? 'id-unknown' : 'id';
    const res: IClassifyResult = { grade: r.grade, cls: r.cls, student: students[0], students, reason };
    if (weakOther) res.weakOther = weakOther;
    return res;
  }
  const byName = matchStudentByName(path, roster);
  if (byName) {
    const s = byName.student;
    return { grade: s.grade, cls: s.cls, student: s, students: [s], reason: byName.weak ? 'name-weak' : 'name' };
  }
  const c = findClassOnly(path);
  if (c) {
    const at = path.split(/[\/\\]/).filter((x) => !!findClassOnly(x))[0];
    return at && findClasses(at).length > 1 ? { reason: 'ambiguous' } : { grade: c.grade, cls: c.cls, reason: 'class' };
  }
  return { reason: 'none' };
}

/** 확인창·경고의 이름·파일 목록은 모두 보인다. max(50)개가 넘을 때만 '외 N명/개' */
export function allNames(list: string[], unit: string, max = 50): string {
  return list.slice(0, max).join(', ') + (list.length > max ? ` 외 ${list.length - max}${unit}` : '');
}

/** 학년도: 3월~12월은 그 해, 1~2월은 전년도 */
export function currentSchoolYear(now: Date = new Date()): number {
  const y = now.getFullYear();
  return now.getMonth() + 1 >= 3 ? y : y - 1;
}

/** 앞 n칸(UTF-16)만 남기되 이모지 같은 서로게이트 쌍을 반으로 자르지 않는다 */
export function cutText(s: string, n: number): string {
  if (s.length <= n) return s;
  let out = s.slice(0, Math.max(0, n));
  const last = out.charCodeAt(out.length - 1);
  if (last >= 0xd800 && last <= 0xdbff) out = out.slice(0, -1);
  return out;
}

/** Windows·SharePoint에서 쓸 수 없는 이름(CON, NUL, COM1 …) */
const RESERVED = /^(con|prn|aux|nul|com[0-9]|lpt[0-9])$/i;

/**
 * SharePoint 폴더/파일 이름에 쓸 수 없는 문자 제거. 너무 길면 줄이되 확장자는 남긴다.
 * 쓸 수 있는 글자가 하나도 없으면('???', '...') 빈 글자를 돌려준다 → 부르는 쪽에서 isUsableName 으로 검사할 것.
 */
export function sanitizeName(name: string, max: number = 120): string {
  let clean = (name || '')
    .normalize('NFC')
    // eslint-disable-next-line no-control-regex
    .replace(/["*:<>?/\\|\u0000-\u001f]/g, ' ')
    .replace(/\s+/g, ' ')
    .replace(/^[\s.~]+|[\s.]+$/g, '')
    .replace(/_vti_/gi, 'vti_');
  if (RESERVED.test(clean)) clean = `${clean}_`;
  if (clean.length <= max) return clean;
  const dot = clean.lastIndexOf('.');
  const ext = dot > 0 && clean.length - dot <= 8 ? clean.slice(dot) : '';
  return cutText(clean, max - ext.length).replace(/[\s.]+$/, '') + ext;
}

/** 폴더·파일 이름으로 쓸 글자가 남는지(금지 문자·점·공백뿐이면 false) */
export function isUsableName(name: string): boolean {
  return sanitizeName(name) !== '';
}

/** 학년반 폴더 이름: 104(최가상) */
export function classFolderName(h: IHomeroom): string {
  return `${toClassCode(h.grade, h.cls)}(${sanitizeName(h.teacherName)})`;
}

export function yearFolderName(year: number): string {
  return `${year}학년도`;
}

/** Teams 표시 이름 뒤에 붙은 부서·계정 표기를 뗀다: "최가상(교육정보부/홈페이지, 3501)" → "최가상" */
export function shortName(displayName: string): string {
  const n = (displayName || '').replace(/\s*[([{（].*$/, '').trim();
  return n || (displayName || '').trim();
}

/**
 * 밖(Copilot 등)으로 보낼 글에서 학생을 가린다(U-18): 명단에 있는 이름은 '○○', 학번 모양(10415, 1-4-15, 1학년 4반 15번)은 '#####'.
 * 2글자 이상 이름만 가린다(긴 이름부터)
 */
export function maskStudents(text: string, roster: { name: string; formalName?: string }[]): string {
  let out = normalize(text)
    .replace(/([1-3])\s*학년\s*(\d{1,2})\s*반\s*(\d{1,2})\s*번?/g, '#학년 #반 #번')
    .replace(/(?<!\d)[1-3][-_. ]\d{1,2}[-_. ]\d{1,2}(?!\d)/g, '#####')
    .replace(/(?<!\d)[1-3]\d{4}(?!\d)/g, '#####');
  const names = Array.from(new Set(roster.map((s) => String(s.name || '').trim()).filter((n) => n.length >= 2))).sort((a, b) => b.length - a.length);
  names.forEach((n) => {
    out = out.split(n).join('○'.repeat(Math.min(n.length, 3)));
  });
  // 비고의 정식 이름(외국 이름 등)도 가린다: 대소문자·띄어쓰기·밑줄 차이 무시(8회차 A)
  roster.forEach((s) => {
    if (s.formalName) out = maskName(out, s.formalName, '○○○');
  });
  return out;
}
