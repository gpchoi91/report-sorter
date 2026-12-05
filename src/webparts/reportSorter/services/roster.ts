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

/** 머리글 행을 찾는다: 모든 키워드를 포함한 첫 행 */
export function findHeaderRow(rows: Cell[][], keywords: string[], maxScan: number = 30): number {
  for (let r = 0; r < Math.min(rows.length, maxScan); r++) {
    const texts = (rows[r] || []).map(str);
    if (keywords.every((k) => texts.some((t) => t === k || t.replace(/\s/g, '') === k))) return r;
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

/** '담임 명단' 시트: 학년 | 반 | 담임 | 담임 이메일 */
export function parseHomerooms(rows: Cell[][]): IHomeroom[] {
  const h = findHeaderRow(rows, ['학년', '반', '담임']);
  if (h < 0) throw new Error("담임 명단 시트에서 '학년·반·담임' 머리글을 찾지 못했습니다.");
  const header = rows[h];
  const gi = colIndex(header, '학년');
  const ci = colIndex(header, '반');
  const ti = colIndex(header, '담임', '담임교사', '담임 교사');
  const ei = colIndex(header, '담임 이메일', '이메일', '담임이메일');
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

/** '계정' 시트: 학년 | 반 | 번호 | 이름 | 계정 */
export function parseStudents(rows: Cell[][]): IStudent[] {
  const h = findHeaderRow(rows, ['학년', '반', '번호', '이름']);
  if (h < 0) throw new Error("학생 명단 시트에서 '학년·반·번호·이름' 머리글을 찾지 못했습니다.");
  const header = rows[h];
  const gi = colIndex(header, '학년');
  const ci = colIndex(header, '반');
  const ni = colIndex(header, '번호');
  const nm = colIndex(header, '이름', '성명');
  const ei = colIndex(header, '계정', '이메일');
  const out: IStudent[] = [];
  for (let r = h + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const g = num(row[gi]);
    const c = num(row[ci]);
    const n = num(row[ni]);
    const name = str(row[nm]);
    if (!(g >= 1 && g <= 3) || !(c >= 1) || !(n >= 1) || !name) continue;
    out.push({ grade: g, cls: c, num: n, name, email: ei >= 0 ? str(row[ei]) || undefined : undefined });
  }
  return out;
}
