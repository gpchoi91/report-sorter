import { IHomeroom, IStudent } from './classify';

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
  const texts = header.map((h) => str(h).replace(/\s/g, ''));
  for (const n of names) {
    const i = texts.indexOf(n.replace(/\s/g, ''));
    if (i >= 0) return i;
  }
  return -1;
}

/** '반·담임' 시트: 학년 | 반 | 담임 | 담임 이메일 */
export function parseHomerooms(rows: Cell[][]): IHomeroom[] {
  const h = findHeaderRow(rows, ['학년', '반', '담임']);
  if (h < 0) throw new Error("담임 명단 시트에서 '학년·반·담임' 머리글을 찾지 못했습니다.");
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

/**
 * '학생' 시트: 학번 | 학년 | 반 | 번호 | 이름 | 계정 | 동아리 | 비고(학번·동아리·비고는 없어도 됨).
 * 학년·반·번호가 비었으면 학번 5자리(10101)로 채운다. 빈 줄·학년·반·번호를 알 수 없는 줄은 건너뛴다.
 * 계정·동아리가 빈 학생은 email·club 없이 넣는다(계정이 아직 없는 전입생, 동아리를 정하기 전).
 */
export function parseStudents(rows: Cell[][]): IStudent[] {
  let h = findHeaderRow(rows, ['학년', '반', '번호', '이름']);
  if (h < 0) h = findHeaderRow(rows, ['학년', '반', '번호', '성명']);
  if (h < 0) h = findHeaderRow(rows, ['학번', '이름']);
  if (h < 0) h = findHeaderRow(rows, ['학번', '성명']);
  if (h < 0) throw new Error("학생 명단 시트에서 '학년·반·번호·이름'(또는 '학번·이름') 머리글을 찾지 못했습니다. 머리글 이름을 확인해 주세요.");
  const header = rows[h];
  const ii = colIndex(header, '학번');
  const gi = colIndex(header, '학년');
  const ci = colIndex(header, '반');
  const ni = colIndex(header, '번호');
  const nm = colIndex(header, '이름', '성명');
  const ei = colIndex(header, '계정', '이메일', '학생 계정', '메일');
  const ki = colIndex(header, '동아리', '동아리명');
  const at = (row: Cell[], i: number): Cell => (i >= 0 ? row[i] : undefined);
  const out: IStudent[] = [];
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
    out.push(s);
  }
  return out;
}
