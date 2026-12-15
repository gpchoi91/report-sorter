import { IHomeroom, IStudent, allNames, toStudentId } from './classify';
import { FORMAL_NAME_EXAMPLE, formalNameFromNote, formalNoteIssue, sameStudentNames } from './studentName';

/** 셀 2차원 배열(시트)에서 학생·담임 명단을 읽는 순수 함수 */

type Cell = string | number | boolean | Date | undefined;

function str(v: Cell): string {
  return v === undefined || (v as unknown) === null ? '' : String(v).trim();
}

function num(v: Cell): number {
  const m = /\d+/.exec(str(v));
  return m ? Number(m[0]) : NaN;
}

/** 머리글 행을 찾는다: 모든 키워드를 포함한 첫 행(공백 차이는 같게 봄: '담임 이메일' = '담임이메일') */
export function findHeaderRow(rows: Cell[][], keywords: string[], maxScan: number = 30): number {
  const keys = keywords.map((k) => k.replace(/\s/g, ''));
  for (let r = 0; r < Math.min(rows.length, maxScan); r++) {
    const texts = (rows[r] || []).map((v) => str(v).replace(/\s/g, ''));
    if (keys.every((k) => texts.some((t) => t === k))) return r;
  }
  return -1;
}

function colIndex(header: Cell[], ...names: string[]): number {
  // 공백·영문 대소문자 차이는 같게 본다('MS 계정' = 'ms계정', 'SEN스쿨 계정' = 'sen스쿨계정')
  const texts = header.map((h) => str(h).replace(/\s/g, '').toLowerCase());
  for (const n of names) {
    const i = texts.indexOf(n.replace(/\s/g, '').toLowerCase());
    if (i >= 0) return i;
  }
  return -1;
}

/** '반·담임' 시트: 학년 | 반 | 담임 | 담임 이메일 */
export function parseHomerooms(rows: Cell[][]): IHomeroom[] {
  const h = findHeaderRow(rows, ['학년', '반', '담임']);
  if (h < 0) throw new Error("'학년·반·담임' 머리글을 찾지 못했습니다.");
  const header = rows[h];
  const gi = colIndex(header, '학년');
  const ci = colIndex(header, '반');
  const ti = colIndex(header, '담임', '담임교사', '담임 교사', '담임 선생님');
  const ei = colIndex(header, '담임 이메일', '이메일', '담임 계정', '담임 메일');
  const out: IHomeroom[] = [];
  for (let r = h + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const g = num(row[gi]);
    const c = num(row[ci]);
    const t = str(row[ti]);
    if (!(g >= 1 && g <= 3) || !(c >= 1) || !t) continue;
    const e = ei >= 0 ? str(row[ei]) : '';
    out.push({ grade: g, cls: c, teacherName: t, teacherEmail: e.indexOf('@') > 0 ? e : undefined });
  }
  return out;
}

/** 동아리 칸 글자: 여러 동아리는 ', '로 잇는다 */
export function splitClubCell(v: string | undefined): string[] {
  const out: string[] = [];
  String(v || '')
    .split(/[,，、\n]/)
    .map((x) => x.trim())
    .filter((x) => x)
    .forEach((x) => {
      if (out.indexOf(x) < 0) out.push(x);
    });
  return out;
}
export function joinClubCell(clubs: string[]): string {
  return splitClubCell(clubs.join(',')).join(', ');
}

/** '학생' 시트 머리글 줄(parseStudents와 같은 방법, 없으면 -1) */
function studentHeaderRow(rows: Cell[][]): number {
  let h = findHeaderRow(rows, ['학년', '반', '번호', '이름']);
  if (h < 0) h = findHeaderRow(rows, ['학년', '반', '번호', '성명']);
  if (h < 0) h = findHeaderRow(rows, ['학번', '이름']);
  if (h < 0) h = findHeaderRow(rows, ['학번', '성명']);
  return h;
}

/** MS 계정(학교 Microsoft 365 주소). 새 머리글은 'MS 계정', 이미 올린 파일은 '계정' */
export const STUDENT_MAIL_HEAD = ['MS 계정', '계정', '이메일', '학생 계정', '메일'];
/** 센스쿨(SEN스쿨) 계정: 아이디만(비밀번호는 적지 않음). 없거나 비어 있으면 아직 받지 않은 것(알리지 않음) */
export const STUDENT_SEN_HEAD = ['센스쿨 계정', 'SEN스쿨 계정', '센스쿨', 'SEN스쿨', '센스쿨 아이디', 'SEN스쿨 아이디'];
const STUDENT_CLUB_HEAD = ['동아리', '동아리명'];

/**
 * '학생' 시트에서 읽기는 되지만 알릴 것(막지 않음): MS 계정·동아리 열을 찾지 못함(머리글 이름이 바뀐 경우).
 * 센스쿨 계정 열은 없어도 알리지 않는다(아직 받지 않은 해).
 * 머리글을 못 찾으면 빈 목록(그때는 parseStudents가 오류)
 */
export function studentSheetWarnings(rows: Cell[][]): string[] {
  const h = studentHeaderRow(rows);
  if (h < 0) return [];
  const header = rows[h];
  const out: string[] = [];
  if (colIndex(header, ...STUDENT_MAIL_HEAD) < 0)
    out.push(`'MS 계정' 열을 찾지 못해 학생 MS 계정 주소가 모두 빈칸으로 보입니다. 머리글 이름을 'MS 계정'으로 고쳐 주세요.`);
  if (colIndex(header, ...STUDENT_CLUB_HEAD) < 0)
    out.push(`'동아리' 열을 찾지 못해 동아리가 모두 빈칸으로 보이고 앱에서 동아리를 저장할 수 없습니다. 머리글에 '동아리' 열을 더하거나 이름을 '동아리'로 고쳐 주세요.`);
  return out.concat(formalNameWarnings(studentRowsWithNote(rows)));
}

/**
 * 비고 '정식 이름'에서 알릴 것(9회차 R9C-2·R9C-7·R9U-10). 이름 대신 학번만 보인다.
 * - 같은 줄에 값이 없음('정식 이름:' 뒤가 비었거나 '-'·'없음') → 읽지 않음
 * - 'LIAN, ZHIXUN'처럼 쉼표가 든 것 같음 → 쉼표 앞만 읽힘
 * - '정식 이름(여권):'처럼 콜론 앞에 다른 글이 있음 → 읽지 않음(10회차 R10C-5)
 * - 정식 이름이 다른 학생의 이름·정식 이름과 같음 → 그 이름으로는 어느 학생인지 정하지 않음(확인을 물음)
 */
function formalNameWarnings(list: { s: IStudent; note: string }[]): string[] {
  const out: string[] = [];
  const ids = (xs: IStudent[]): string => allNames(xs.map((x) => toStudentId(x)), '명', 10);
  const empty = list.filter((x) => formalNoteIssue(x.note) === 'empty').map((x) => x.s);
  if (empty.length)
    out.push(`비고에 '정식 이름'이라고 적었지만 같은 줄에 이름이 없어 읽지 않은 학생이 ${empty.length}명 있습니다(학번 ${ids(empty)}). '${FORMAL_NAME_EXAMPLE}'처럼 콜론 뒤 같은 줄에 적어 주세요.`);
  const comma = list.filter((x) => formalNoteIssue(x.note) === 'comma').map((x) => x.s);
  if (comma.length)
    out.push(`비고 정식 이름에 쉼표가 들어 있어 쉼표 앞까지만 읽은 학생이 ${comma.length}명 있습니다(학번 ${ids(comma)}). 정식 이름 안에는 쉼표를 넣지 말고 성과 이름 사이를 띄어 적어 주세요(예: '${FORMAL_NAME_EXAMPLE}').`);
  const label = list.filter((x) => formalNoteIssue(x.note) === 'label').map((x) => x.s);
  if (label.length)
    out.push(`비고에 '정식 이름(여권):'처럼 '정식 이름'과 콜론 사이에 다른 글이 있어 읽지 않은 학생이 ${label.length}명 있습니다(학번 ${ids(label)}). '${FORMAL_NAME_EXAMPLE}'처럼 '정식 이름' 바로 뒤에 콜론을 적어 주세요.`);
  const students = list.map((x) => x.s);
  const clash = students.filter(
    (s) => !!s.formalName && students.some((o) => o !== s && toStudentId(o) !== toStudentId(s) && sameStudentNames(o, s.formalName))
  );
  if (clash.length)
    out.push(`비고의 정식 이름이 다른 학생의 이름(또는 정식 이름)과 같은 학생이 ${clash.length}명 있습니다(학번 ${ids(clash)}). 그 이름만 적힌 곳(보고서 파일 이름·설문·학적변동 등)에서는 어느 학생인지 정하지 않고 확인을 묻습니다. 정말 같은 이름이면 그대로 두어도 됩니다.`);
  return out;
}

/**
 * '학생' 시트: 학번 | 학년 | 반 | 번호 | 이름 | MS 계정 | 센스쿨 계정 | 동아리 | 비고(학번·센스쿨 계정·동아리·비고는 없어도 됨).
 * MS 계정 머리글은 예전 이름 '계정'도 읽는다.
 * 학년·반·번호가 비었으면 학번 5자리(10101)로 채운다. 빈 줄·학년·반·번호를 알 수 없는 줄은 건너뛴다.
 * 계정·동아리가 빈 학생은 email·club 없이 넣는다(계정이 아직 없는 전입생, 동아리를 정하기 전).
 * 비고에 '정식 이름: MAPLE TESTNAME'이 있으면 formalName에 담는다(비고의 다른 글은 담지 않음).
 */
export function parseStudents(rows: Cell[][]): IStudent[] {
  return studentRowsWithNote(rows).map((x) => x.s);
}

/** parseStudents와 같이 읽되 줄마다 비고 원문도 함께(정식 이름 알림용) */
function studentRowsWithNote(rows: Cell[][]): { s: IStudent; note: string }[] {
  const h = studentHeaderRow(rows);
  if (h < 0) throw new Error("'학년·반·번호·이름'(또는 '학번·이름') 머리글을 찾지 못했습니다. 머리글 이름을 확인해 주세요.");
  const header = rows[h];
  const ii = colIndex(header, '학번');
  const gi = colIndex(header, '학년');
  const ci = colIndex(header, '반');
  const ni = colIndex(header, '번호');
  const nm = colIndex(header, '이름', '성명');
  const ei = colIndex(header, ...STUDENT_MAIL_HEAD);
  const ki = colIndex(header, ...STUDENT_CLUB_HEAD);
  const si = colIndex(header, ...STUDENT_SEN_HEAD);
  const bi = colIndex(header, '비고');
  const at = (row: Cell[], i: number): Cell => (i >= 0 ? row[i] : undefined);
  const out: { s: IStudent; note: string }[] = [];
  for (let r = h + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    let g = num(at(row, gi));
    let c = num(at(row, ci));
    let n = num(at(row, ni));
    const id = /^(\d)(\d{2})(\d{2})$/.exec(str(at(row, ii)).replace(/\s/g, ''));
    if (id && (isNaN(g) || isNaN(c) || isNaN(n))) {
      g = Number(id[1]);
      c = Number(id[2]);
      n = Number(id[3]);
    }
    const name = str(at(row, nm));
    if (!(g >= 1 && g <= 3) || !(c >= 1) || !(n >= 1) || !name) continue;
    const s: IStudent = { grade: g, cls: c, num: n, name, email: str(at(row, ei)) || undefined };
    const club = joinClubCell(splitClubCell(str(at(row, ki))));
    if (club) s.club = club;
    const sen = str(at(row, si));
    if (sen) s.senAccount = sen;
    // 비고의 '정식 이름: …'(외국 이름 등): 수강 시트 이름이 이 이름이어도 같은 학생으로 본다(8회차 A)
    const note = str(at(row, bi));
    const formal = formalNameFromNote(note);
    if (formal) s.formalName = formal;
    out.push({ s, note });
  }
  return out;
}
