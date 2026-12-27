import { CertReadError } from './volunteerCert';
import { ICaIn, MAX_CLS, round4 } from './classAssign';
import { ITtRow, ITtSheet, readTtFile } from './ttRead';

/**
 * 반 배정에 올린 성적 엑셀 읽기: 한 파일에 1반부터 끝 반까지 다 들어 있다(사용자 2026-12-28).
 * 학번(학년 1자리, 반 2자리, 번호 2자리)이 있으면 학번에서 반을 읽고, 없으면 반·번호 칸을 본다. 파일은 선생님 브라우저 안에서만 읽는다.
 */
export const CA_ACCEPT = '.xlsx,.csv';

export interface ICaRead {
  rows: ICaIn[];
  /** 점수 칸 이름 */
  cols: string[];
  /** 읽지 못한 줄(까닭과 함께). 이름은 화면에만 보인다 */
  bad: string[];
  /** 알아 두실 것 */
  notes: string[];
}

const tight = (t: string): string => t.replace(/\s/g, '');
const NAME = /^(이름|성명|학생명|학생이름|학생성명|성명\(한글\)|이름\(한글\))$/;
const ID = /^(학번|현학번|지금학번|현재학번|구학번|이전학번|학번\(.*\))$/;
const EXAM = /^(수험번호|수험번|접수번호|응시번호|반배치고사번호|배치고사번호|수험번호\(.*\))$/;
const GRADE = /^(학년|현학년|지금학년)$/;
const CLS = /^(반|학급|현반|지금반|현재반|이전반|구반)$/;
const NUM = /^(번호|번|현번호|지금번호|반번호|출석번호|구번호)$/;
/** 점수가 아닌 칸 */
const SKIP = /^(순|순번|연번|no\.?|번호|구분|비고|메모|성별|생년월일|주민번호|주민등록번호|전화|전화번호|연락처|휴대폰|휴대전화|보호자.*|주소|계정|메일|이메일|ms계정|센스쿨계정|동아리|담임|출신중|출신중학교|중학교|계열|과정|신학번|새학번|새반|인원|응시인원|수강자수|이수자수)$/i;
const SUMMARY = /^(평균|합계|총계|소계|계|최고|최저|최고점|최저점|표준편차|인원|응시자|비고|전체|반평균)$/;
const number = (t: string): number | undefined => {
  const x = t.replace(/,/g, '').replace(/\s*(점|등급|등|위)$/, '').trim();
  return /^-?\d+(\.\d+)?$/.test(x) ? round4(Number(x)) : undefined;
};
const isHead = (r: ITtRow): boolean => {
  const w = r.cells.map((c) => tight(c.text));
  return w.length > 1 && w.some((x) => NAME.test(x)) && (w.some((x) => ID.test(x) || EXAM.test(x) || CLS.test(x) || NUM.test(x)) || w.length > 1);
};
const cellAt = (r: ITtRow, c: number): string => (c < 0 ? '' : (r.cells.filter((x) => x.c === c)[0] || { text: '' }).text.trim());

interface IHead {
  name: number;
  id: number;
  exam: number;
  grade: number;
  cls: number;
  num: number;
  /** 그 밖의 칸: 열 → 머리글 */
  rest: { c: number; t: string }[];
}
function headOf(a: ITtRow, b?: ITtRow): IHead {
  const top: { [c: number]: string } = {};
  a.cells.forEach((x) => (top[x.c] = x.text));
  // 두 줄 머리글(국어 / 원점수, 등급). 세로로 합친 칸은 같은 글이 두 번 온다
  if (b) b.cells.forEach((x) => (top[x.c] = top[x.c] && tight(top[x.c]) !== tight(x.text) ? `${top[x.c]} ${x.text}` : x.text));
  const cs = Object.keys(top).map(Number).sort((x, y) => x - y);
  const find = (re: RegExp): number => {
    const hit = cs.filter((c) => re.test(tight(top[c])))[0];
    return hit === undefined ? -1 : hit;
  };
  const h = { name: find(NAME), id: find(ID), exam: find(EXAM), grade: find(GRADE), cls: find(CLS), num: find(NUM) };
  const used = [h.name, h.id, h.exam, h.grade, h.cls, h.num];
  const seen: { [t: string]: number } = Object.create(null);
  const rest = cs
    .filter((c) => used.indexOf(c) < 0 && !SKIP.test(tight(top[c])) && !NAME.test(tight(top[c])))
    .map((c) => {
      const t = top[c].slice(0, 40);
      seen[t] = (seen[t] || 0) + 1;
      return { c, t: seen[t] > 1 ? `${t} (${seen[t]})` : t };
    });
  return { ...h, rest };
}
const make = (g: number, c: number, n: number): string | undefined => (g >= 1 && g <= 3 && c >= 1 && c <= MAX_CLS && n >= 1 ? `${g}${`0${c}`.slice(-2)}${`0${n}`.slice(-2)}` : undefined);
/** '10102', '1-1-2', '1학년 1반 2번' → 10102 */
function idIn(t: string): string | undefined {
  const x = tight(t).replace(/\.0+$/, '');
  const m = /^([1-3])(\d{2})(\d{2})$/.exec(x) || /^([1-3])-(\d{1,2})-(\d{1,2})$/.exec(x) || /^([1-3])학년(\d{1,2})반(\d{1,2})번?$/.exec(x);
  return m ? make(Number(m[1]), Number(m[2]), Number(m[3])) : undefined;
}

/** 글자 표에서 학생과 점수를 읽는다. grade = 이 학생들의 지금 학년(신입생이면 0) */
export function readCaSheets(sheets: ITtSheet[], grade: number): ICaRead {
  const rows: ICaIn[] = [];
  const bad: string[] = [];
  const notes: string[] = [];
  const cols: string[] = [];
  const raw: { [col: string]: { n: number; all: number } } = Object.create(null);
  const texts: { row: ICaIn; col: string; text: string }[] = [];
  const byNo: { [no: string]: ICaIn } = Object.create(null);
  let heads = 0;
  let wrongGrade = 0;
  let twice = 0;
  sheets.forEach((s) => {
    let h: IHead | undefined;
    // '1반', '1학년 3반' 같은 시트 이름이나 제목 줄에서 반을 안다(반 칸도 학번도 없을 때만 쓴다)
    const classIn = (t: string): number => Number((/^(?:[1-3]\s*학년\s*)?(\d{1,2})\s*반(?![가-힣])/.exec(t.trim()) || [])[1]) || 0;
    let titled = classIn(s.part);
    for (let i = 0; i < s.rows.length; i++) {
      const r = s.rows[i];
      if (isHead(r)) {
        const next = s.rows[i + 1];
        const nameCol = headOf(r).name;
        // 바로 아랫줄이 머리글의 둘째 줄인가: 이름 칸이 비었거나 또 '이름'이고 숫자가 없다
        const second = next && (isHead(next) || (!cellAt(next, nameCol) && next.cells.length > 1 && next.cells.every((x) => number(x.text) === undefined)));
        h = headOf(r, second ? next : undefined);
        heads++;
        if (second) i++;
        continue;
      }
      if (!h) {
        if (r.cells.length <= 2) titled = r.cells.map((c) => classIn(c.text)).filter((x) => !!x)[0] || titled;
        continue;
      }
      const at = h;
      const name = cellAt(r, at.name).replace(/\s+/g, ' ');
      const where = `${s.part ? `${s.part} ` : ''}${r.n}번째 줄`;
      if (r.cells.length === 1) {
        titled = classIn(r.cells[0].text) || titled;
        continue;
      }
      if (!name || SUMMARY.test(tight(name))) {
        if (!name && (cellAt(r, at.id) || cellAt(r, at.exam))) bad.push(`${where}: 이름이 비었습니다.`);
        continue;
      }
      if (number(name) !== undefined) {
        bad.push(`${where}: 이름 칸에 숫자가 있습니다.`);
        continue;
      }
      const g = Number(tight(cellAt(r, at.grade)).replace(/학년$/, '')) || grade;
      const cls = Number(tight(cellAt(r, at.cls)).replace(/^[1-3]학년/, '').replace(/^[1-3]-/, '').replace(/반$/, '')) || 0;
      const num = Number(tight(cellAt(r, at.num)).replace(/번$/, '')) || 0;
      const idText = cellAt(r, at.id);
      let id = idText ? idIn(idText) : undefined;
      if (idText && !id && grade) {
        bad.push(`${where}(${name}): 학번은 10102처럼 다섯 자리여야 합니다.`);
        continue;
      }
      const c = cls >= 1 && cls <= MAX_CLS ? cls : titled <= MAX_CLS ? titled : 0;
      if (!id && grade && c && num) id = make(g, c, num);
      if (id && grade && Number(id.charAt(0)) !== grade) {
        wrongGrade++;
        continue;
      }
      if (id && cls && Number(id.slice(1, 3)) !== cls) {
        bad.push(`${where}(${name}): 학번의 반과 반 칸이 다릅니다.`);
        continue;
      }
      // 신입생 파일의 학번 칸은 아직 학번이 아니므로 수험 번호처럼 둔다
      const exam = cellAt(r, at.exam) || (!grade ? idText : '');
      const no = grade ? id : exam;
      let row = no ? byNo[no] : undefined;
      if (row && tight(row.name) !== tight(name)) {
        bad.push(`${where}(${name}): ${row.name} 학생과 번호가 같습니다.`);
        continue;
      }
      if (row) twice++;
      else {
        row = { name, sc: {}, ...(grade && id ? { id } : {}), ...(exam ? { exam } : {}), ...(c && !(grade && id) ? { cls: c } : {}) };
        if (no) byNo[no] = row;
        rows.push(row);
      }
      at.rest.forEach((x) => {
        const t = cellAt(r, x.c);
        if (!t) return;
        const n = number(t);
        const q = (raw[x.t] = raw[x.t] || { n: 0, all: 0 });
        q.all++;
        if (n !== undefined) q.n++;
        texts.push({ row: row!, col: x.t, text: t });
      });
    }
  });
  if (!heads) return { rows: [], cols: [], notes, bad: ["머리글 줄(학번, 이름, 점수)을 찾지 못했습니다. 첫 줄에 '학번', '이름'과 점수 이름을 적어 주세요."] };
  // 숫자가 대부분인 칸만 점수로 본다
  Object.keys(raw).forEach((c) => raw[c].n > 0 && raw[c].n >= raw[c].all * 0.7 && cols.push(c));
  let odd = 0;
  texts.forEach((x) => {
    if (cols.indexOf(x.col) < 0) return;
    const n = number(x.text);
    if (n === undefined) odd++;
    else x.row.sc[x.col] = n;
  });
  if (odd) notes.push(`'결시'처럼 숫자가 아닌 점수 ${odd}칸은 비워 두었습니다.`);
  if (wrongGrade) notes.push(`지금 ${grade}학년이 아닌 학생 ${wrongGrade}명은 넣지 않았습니다.`);
  if (twice) notes.push(`두 번 이상 적힌 학생은 한 번만 넣었습니다(${twice}줄).`);
  if (rows.length && !cols.length) notes.push('점수 칸을 찾지 못해 학생만 넣었습니다.');
  const nowhere = rows.filter((r) => !r.id && !r.cls).length;
  if (grade && nowhere) notes.push(`학번을 알 수 없는 학생이 ${nowhere}명 있습니다.`);
  if (!rows.length && !bad.length) bad.push(wrongGrade ? `지금 ${grade}학년 학생이 없습니다. 위에서 고른 학년이 맞는지 봐 주세요.` : '학생이 적힌 줄이 없습니다.');
  return { rows, cols, bad, notes };
}

export async function readCaFile(file: File, grade: number): Promise<ICaRead> {
  if (!/\.(xlsx|xls|csv)$/i.test(file.name)) throw new CertReadError('엑셀(.xlsx)만 올릴 수 있습니다.');
  return readCaSheets(await readTtFile(file), grade);
}
