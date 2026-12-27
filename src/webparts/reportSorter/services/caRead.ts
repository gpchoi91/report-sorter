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
/** 학번이나 번호가 없는 줄에서만 보는 넓은 요약 줄('학급 평균', '응시자 수') */
const TOTAL = /^담임|(평균|합계|총계|소계|총점|최고|최저|편차|응시자|응시생|결시자|학생|대상자|(?:응시|재적|총|수강|학급)인원)(점수|점|수)?$/;
const number = (t: string): number | undefined => {
  const x = t.replace(/,/g, '').replace(/\s*(점|등급|등|위)$/, '').trim();
  return /^-?\d+(\.\d+)?$/.test(x) ? round4(Number(x)) : undefined;
};
const isHead = (r: ITtRow): boolean => {
  const w = r.cells.map((c) => tight(c.text));
  return w.length > 1 && w.some((x) => NAME.test(x)) && (w.some((x) => ID.test(x) || EXAM.test(x) || CLS.test(x) || NUM.test(x)) || w.length > 1);
};
const digit = (t: string): boolean => /\d/.test(t);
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
const KEYS: [keyof Omit<IHead, 'rest'>, RegExp][] = [
  ['name', NAME],
  ['id', ID],
  ['exam', EXAM],
  ['grade', GRADE],
  ['cls', CLS],
  ['num', NUM]
];
/** 머리글 줄을 읽는다. 한 시트에 표가 옆으로 나란히 있으면(학번 이름 점수 | 학번 이름 점수) 표마다 하나씩 */
function headsOf(a: ITtRow, b?: ITtRow, above?: ITtRow): IHead[] {
  const top: { [c: number]: string } = {};
  a.cells.forEach((x) => (top[x.c] = x.text));
  // 두 줄 머리글(국어 / 원점수, 등급). 세로로 합친 칸은 같은 글이 두 번 온다
  if (b) b.cells.forEach((x) => (top[x.c] = top[x.c] && tight(top[x.c]) !== tight(x.text) ? `${top[x.c]} ${x.text}` : x.text));
  const cs = Object.keys(top).map(Number).sort((x, y) => x - y);
  const kindOf = (c: number): string => (KEYS.filter((k) => k[1].test(tight(top[c])))[0] || [''])[0];
  // 같은 종류의 칸이 다시 나오면 새 표로 본다. 이름이 없거나 합친 칸처럼 붙어 있으면 앞 표의 일부
  const blocks: number[][] = [[]];
  cs.forEach((c) => {
    const now = blocks[blocks.length - 1];
    const k = kindOf(c);
    if (k && now.some((x) => kindOf(x) === k)) blocks.push([c]);
    else now.push(c);
  });
  const real: number[][] = [];
  blocks.forEach((l) => {
    const last = real[real.length - 1];
    const name = l.filter((c) => kindOf(c) === 'name')[0];
    const was = last && last.filter((c) => kindOf(c) === 'name')[0];
    const apart = name !== undefined && was !== undefined && (l.some((c) => ['id', 'exam', 'num'].indexOf(kindOf(c)) >= 0) || name - was > 1);
    if (!last || apart) real.push(l);
    else last.push(...l);
  });
  return real.map((l): IHead => {
    const h = { name: -1, id: -1, exam: -1, grade: -1, cls: -1, num: -1, rest: [] } as IHead;
    KEYS.forEach(([k]) => {
      const hit = l.filter((c) => kindOf(c) === k)[0];
      if (hit !== undefined) h[k] = hit;
    });
    // 학번, 반 같은 칸이 또 있어도(구학번 등) 점수로 보지 않는다
    const cells = l.filter((c) => !kindOf(c) && !SKIP.test(tight(top[c])));
    // 같은 이름의 칸이 여럿이면(원점수, 등급이 과목마다) 바로 윗줄의 과목 이름을 붙인다
    const many = (c: number): boolean => cells.filter((x) => tight(top[x]) === tight(top[c])).length > 1;
    const over = (c: number): string => (above ? cellAt(above, c) : '');
    const seen: { [t: string]: number } = Object.create(null);
    h.rest = cells.map((c) => {
      const t = `${many(c) && over(c) ? `${over(c)} ` : ''}${top[c]}`.replace(/\s+/g, ' ').slice(0, 40);
      seen[t] = (seen[t] || 0) + 1;
      return { c, t: seen[t] > 1 ? `${t} (${seen[t]})` : t };
    });
    return h;
  });
}
const make = (g: number, c: number, n: number): string | undefined => (g >= 1 && g <= 3 && c >= 1 && c <= MAX_CLS && n >= 1 && n <= 99 ? `${g}${`0${c}`.slice(-2)}${`0${n}`.slice(-2)}` : undefined);
/** '10102', '1-1-2', '1학년 1반 2번' → 10102 */
function idIn(t: string): string | undefined {
  const x = tight(t).replace(/\.0+$/, '');
  const m = /^([1-3])(\d{2})(\d{2})$/.exec(x) || /^([1-3])-(\d{1,2})-(\d{1,2})$/.exec(x) || /^([1-3])학년(\d{1,2})반(\d{1,2})번?$/.exec(x);
  return m ? make(Number(m[1]), Number(m[2]), Number(m[3])) : undefined;
}

/** 글자 표에서 학생과 점수를 읽는다. grade = 이 학생들의 지금 학년(신입생이면 0) */
export function readCaSheets(input: ITtSheet[], grade: number): ICaRead {
  // 맥에서 만든 파일처럼 자모가 풀린 이름도 같은 이름으로 읽는다
  const sheets = input.map((s) => ({ ...s, part: s.part.normalize('NFC'), rows: s.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, text: c.text.normalize('NFC') })) })) }));
  const rows: ICaIn[] = [];
  const bad: string[] = [];
  const notes: string[] = [];
  const cols: string[] = [];
  const texts: { row: ICaIn; col: string; text: string; part: string }[] = [];
  const byNo: { [no: string]: ICaIn } = Object.create(null);
  let heads = 0;
  let wrongGrade = 0;
  let twice = 0;
  // '1반', '1학년 3반' 같은 시트 이름이나 제목 줄에서 반을 안다(반 칸도 학번도 없을 때만 쓴다). '1반~10반'은 한 반이 아니다
  const classIn = (t: string): number => Number((/^(?:[1-3]\s*학년\s*)?(\d{1,2})\s*반(?![가-힣])(?!\s*[~\-,·∼〜])/.exec(t.trim()) || [])[1]) || 0;
  sheets.forEach((s) => {
    let hs: IHead[] = [];
    let titled = classIn(s.part);
    /** 마지막 학생 줄 뒤에 무슨 반인지 모르는 글 줄이 있었는지 */
    let lost = false;
    const student = (r: ITtRow, at: IHead): void => {
      const name = cellAt(r, at.name).replace(/\s+/g, ' ');
      const where = `${s.part ? `${s.part} ` : ''}${r.n}번째 줄`;
      const keys = [at.id, at.exam, at.num].map((c) => cellAt(r, c));
      const keyed = keys.some(digit);
      if (!name || SUMMARY.test(tight(name)) || (!keyed && TOTAL.test(tight(name)))) {
        if (!name && [cellAt(r, at.id), cellAt(r, at.exam)].some(digit)) bad.push(`${where}: 이름이 비었습니다.`);
        return;
      }
      if (number(name) !== undefined) {
        bad.push(`${where}: 이름 칸에 숫자가 있습니다.`);
        return;
      }
      lost = false;
      const clsText = tight(cellAt(r, at.cls));
      // 반 칸이 '2-3'이나 '2학년3반'이면 그 학년도 본다
      const g = Number(tight(cellAt(r, at.grade)).replace(/학년$/, '')) || Number((/^([1-3])(?:학년|-)\d/.exec(clsText) || [])[1]) || grade;
      const cls = Number(clsText.replace(/^[1-3]학년/, '').replace(/^[1-3]-/, '').replace(/반$/, '')) || 0;
      const num = Number(tight(cellAt(r, at.num)).replace(/번$/, '')) || 0;
      const idText = cellAt(r, at.id);
      let id = idText ? idIn(idText) : undefined;
      if (idText && !id && grade) {
        bad.push(`${where}(${name}): 학번은 10102처럼 다섯 자리여야 합니다.`);
        return;
      }
      const c = cls >= 1 && cls <= MAX_CLS ? cls : titled <= MAX_CLS ? titled : 0;
      if (!id && grade && c && num) id = make(g, c, num);
      if (grade && (id ? Number(id.charAt(0)) : g) !== grade) {
        wrongGrade++;
        return;
      }
      if (id && cls && Number(id.slice(1, 3)) !== cls) {
        bad.push(`${where}(${name}): 학번의 반과 반 칸이 다릅니다.`);
        return;
      }
      // 신입생 파일의 학번 칸은 아직 학번이 아니므로 수험 번호처럼 둔다
      const exam = cellAt(r, at.exam) || (!grade ? idText : '');
      const no = grade ? id : exam;
      let row = no ? byNo[no] : undefined;
      if (row && tight(row.name) !== tight(name)) {
        bad.push(`${where}(${name}): ${row.name} 학생과 번호가 같습니다.`);
        return;
      }
      if (row) twice++;
      else {
        row = { name, sc: {}, ...(grade && id ? { id } : {}), ...(exam ? { exam } : {}), ...(c && !(grade && id) ? { cls: c } : {}) };
        if (no) byNo[no] = row;
        rows.push(row);
      }
      at.rest.forEach((x) => {
        const t = cellAt(r, x.c);
        if (t) texts.push({ row: row!, col: x.t, text: t, part: s.part });
      });
    };
    for (let i = 0; i < s.rows.length; i++) {
      const r = s.rows[i];
      if (isHead(r)) {
        const next = s.rows[i + 1];
        const nameCol = headsOf(r)[0].name;
        // 바로 아랫줄이 머리글의 둘째 줄인가: 이름 칸이 비었거나 또 '이름'이고 숫자가 없다
        const second = next && (isHead(next) || (!cellAt(next, nameCol) && next.cells.length > 1 && next.cells.every((x) => number(x.text) === undefined)));
        const above = s.rows[i - 1];
        hs = headsOf(r, second ? next : undefined, above && above.cells.length > 1 && above.cells.every((x) => !digit(x.text)) ? above : undefined);
        heads++;
        // 새 표의 제목에서 반을 못 읽었으면 앞 표의 반을 이어 쓰지 않는다(짐작하지 않음)
        if (lost) titled = classIn(s.part);
        lost = false;
        if (second) i++;
        continue;
      }
      const keyAt = (c: number): boolean => hs.some((h) => c === h.cls || c === h.grade);
      const title = r.cells.filter((c) => !keyAt(c.c) || r.cells.length === 1).map((c) => classIn(c.text)).filter((x) => !!x)[0] || 0;
      const plain = r.cells.every((c) => !digit(c.text) || !!classIn(c.text));
      if (!hs.length) {
        if (r.cells.length <= 2 || plain) titled = title || titled;
        continue;
      }
      // 표 사이의 제목 줄('2반', '담임 …')
      if (title && plain) {
        titled = title;
        lost = false;
        continue;
      }
      if (r.cells.length === 1) {
        const c = r.cells[0];
        if (hs.some((h) => h.name === c.c) && /^[가-힣]{2,4}$/.test(tight(c.text)) && !SUMMARY.test(tight(c.text)) && !TOTAL.test(tight(c.text))) bad.push(`${s.part ? `${s.part} ` : ''}${r.n}번째 줄(${c.text.trim()}): 이름만 있고 학번이나 점수가 없습니다.`);
        else lost = true;
        continue;
      }
      hs.forEach((h) => student(r, h));
    }
  });
  if (!heads) return { rows: [], cols: [], notes, bad: ["머리글 줄(학번, 이름, 점수)을 찾지 못했습니다. 첫 줄에 '학번', '이름'과 점수 이름을 적어 주세요."] };
  // 시트가 과목이나 학기마다 나뉘어 같은 학생의 같은 이름 칸에 다른 점수가 있으면 시트 이름을 붙여 따로 둔다
  const apart: { [col: string]: boolean } = Object.create(null);
  const at: { [col: string]: Map<ICaIn, { text: string; part: string }> } = Object.create(null);
  texts.forEach((x) => {
    const m = (at[x.col] = at[x.col] || new Map());
    const was = m.get(x.row);
    if (!was) m.set(x.row, x);
    else if (was.part !== x.part && was.text !== x.text) apart[x.col] = true;
  });
  texts.forEach((x) => apart[x.col] && (x.col = `${x.part} ${x.col}`.trim().slice(0, 40)));
  const raw: { [col: string]: { n: number; all: number } } = Object.create(null);
  texts.forEach((x) => {
    const q = (raw[x.col] = raw[x.col] || { n: 0, all: 0 });
    q.all++;
    if (number(x.text) !== undefined) q.n++;
  });
  // 숫자가 대부분인 칸만 점수로 본다
  Object.keys(raw).forEach((c) => raw[c].n > 0 && raw[c].n >= raw[c].all * 0.7 && cols.push(c));
  let odd = 0;
  let clash = 0;
  texts.forEach((x) => {
    if (cols.indexOf(x.col) < 0) return;
    const n = number(x.text);
    if (n === undefined) odd++;
    else if (x.row.sc[x.col] === undefined) x.row.sc[x.col] = n;
    else if (x.row.sc[x.col] !== n) clash++;
  });
  if (clash) notes.push(`같은 학생의 점수가 두 번 다르게 적힌 곳이 ${clash}칸 있어 먼저 적힌 것을 썼습니다.`);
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
