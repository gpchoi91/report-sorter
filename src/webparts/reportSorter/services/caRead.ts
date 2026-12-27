import { CertReadError } from './volunteerCert';
import { ICaIn, MAX_CLS, nextYear, round4 } from './classAssign';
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
const CLS = /^(반|학급|현반|지금반|현재반|이전반|구반|학반|학년[/\-·]?반)$/;
/** 반과 번호가 한 칸에(1/12) */
const PAIR = /^반[/\-·]번호$/;
/** 같은 종류의 칸이 둘이면 옛것은 뒤로(구학번보다 학번) */
const OLD = /^(구|이전)/;
const NUM = /^(번호|번|현번호|지금번호|반번호|출석번호|구번호)$/;
/** 점수가 아닌 칸 */
const SKIP = /^(순|순번|연번|no\.?|번호|구분|비고|메모|성별|생년월일|주민번호|주민등록번호|전화|전화번호|연락처|휴대폰|휴대전화|보호자.*|주소|계정|메일|이메일|ms계정|센스쿨계정|동아리|담임|출신중|출신중학교|중학교|계열|과정|신학번|새학번|새반|인원|응시인원|수강자수|이수자수)$/i;
const SUMMARY = /^(만점|배점|중앙값|평균|합계|총계|소계|계|최고|최저|최고점|최저점|표준편차|인원|응시자|비고|전체|반평균)$/;
/** 학번이나 번호가 없는 줄에서만 보는 넓은 요약 줄('학급 평균', '응시자 수') */
const TOTAL = /^담임|(평균|합계|총계|소계|총점|최고|최저|편차|응시자|응시생|결시자|학생|대상자|(?:응시|재적|총|수강|학급)인원)(점수|점|수)?$/;
/** 점수가 없다는 뜻의 글 */
const NONE = /^(-|–|—|결시|미응시|미이수|결석|불참|면제|이수|없음)$/;
const number = (t: string): number | undefined => {
  const x = t.replace(/,/g, '').replace(/\s*(점|등급|등|위)$/, '').trim();
  return /^-?\d+(\.\d+)?$/.test(x) ? round4(Number(x)) : undefined;
};
const isHead = (r: ITtRow): boolean => {
  const w = r.cells.map((c) => tight(c.text));
  return w.length > 1 && w.some((x) => NAME.test(x)) && (w.some((x) => ID.test(x) || EXAM.test(x) || CLS.test(x) || NUM.test(x)) || w.length > 1);
};
const digit = (t: string): boolean => /\d/.test(t);
const HANGUL = /[가-힣]/;
const cellAt = (r: ITtRow, c: number): string => (c < 0 ? '' : (r.cells.filter((x) => x.c === c)[0] || { text: '' }).text.trim());

interface IHead {
  name: number;
  id: number;
  exam: number;
  grade: number;
  cls: number;
  num: number;
  pair: number;
  /** 이 표의 첫 열 */
  start: number;
  /** 이 표가 몇 학년 몇 반인지(제목이나 시트 이름에서, 모르면 0) */
  g: number;
  titled: number;
  /** 머리글 줄의 글: 열 → 글 */
  top: { [c: number]: string };
  /** 반 칸이 '학반'이고 값이 모두 '13'(1학년 3반)처럼 학년과 반을 붙여 적은 것 */
  both?: boolean;
  /** 반 칸의 머리글이 '학반'이나 '학년반' */
  joint?: boolean;
  /** 그 밖의 칸: 열 → 머리글 */
  rest: { c: number; t: string }[];
}
const KEYS: ['name' | 'id' | 'exam' | 'grade' | 'cls' | 'num' | 'pair', RegExp][] = [
  ['name', NAME],
  ['id', ID],
  ['exam', EXAM],
  ['grade', GRADE],
  ['cls', CLS],
  ['num', NUM],
  ['pair', PAIR]
];
/** 머리글 줄을 읽는다. 한 시트에 표가 옆으로 나란히 있으면(학번 이름 점수 | 학번 이름 점수) 표마다 하나씩 */
function headsOf(a: ITtRow, more: ITtRow[] = [], above?: ITtRow): IHead[] {
  const top: { [c: number]: string } = {};
  a.cells.forEach((x) => (top[x.c] = x.text));
  // 두 줄 머리글(국어 / 원점수, 등급). 세로로 합친 칸은 같은 글이 두 번 오고, '학번' 아래 학년·반·번호처럼 아랫줄이 열쇠 칸이면 아랫줄만 본다
  more.forEach((b) =>
    b.cells.forEach((x) => {
      const [up, t] = [top[x.c], tight(x.text)];
      if (!up || KEYS.some((k) => k[1].test(t))) top[x.c] = x.text;
      // 세로로 합친 칸은 같은 글이 되풀이된다
      else if (tight(up).slice(-t.length) !== t) top[x.c] = `${up} ${x.text}`;
    })
  );
  // 과목 이름이 윗줄에만 있는 칸
  if (above) above.cells.forEach((x) => !top[x.c] && x.c > Math.min(...Object.keys(top).map(Number)) && (top[x.c] = x.text));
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
  // 이름과 점수 뒤로 빈 열을 두고 다시 '반'이 나오면 옆에 붙인 반별 평균 같은 다른 표다
  const trim = (l: number[]): number[] => {
    const cut = l.filter((c, i) => i > 0 && c - l[i - 1] > 1 && !!kindOf(c) && l.slice(0, i).some((x) => kindOf(x) === 'name') && l.slice(0, i).some((x) => !kindOf(x)))[0];
    return cut === undefined ? l : l.filter((c) => c < cut);
  };
  return real.map((all): IHead => {
    const l = trim(all);
    const h = { name: -1, id: -1, exam: -1, grade: -1, cls: -1, num: -1, pair: -1, rest: [], top, start: l[0], g: 0, titled: 0 } as IHead;
    KEYS.forEach(([k]) => {
      const same = l.filter((c) => kindOf(c) === k);
      const hit = same.concat().sort((x, y) => Number(OLD.test(tight(top[x]))) - Number(OLD.test(tight(top[y]))) || x - y)[0];
      if (hit !== undefined) h[k] = hit;
    });
    h.joint = h.cls >= 0 && /^학년?반$/.test(tight(top[h.cls]).replace(/[()/·,\s]/g, ''));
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

/** 반 칸의 글: '3', '3반', '1-3', '1학년 3반', '103' */
function clsOf(t: string, both = false): { g: number; c: number } {
  const x = tight(t).replace(/\.0+$/, '');
  if (both) return { g: Number(x.charAt(0)), c: Number(x.slice(1)) };
  const m = /^([1-3])(?:학년|[-/])(\d{1,2})반?$/.exec(x) || /^([1-3])(\d{2})$/.exec(x);
  return m ? { g: Number(m[1]), c: Number(m[2]) } : { g: 0, c: Number((/^(\d{1,2})반?$/.exec(x) || [])[1]) || 0 };
}
/** '3/12' → 3반 12번 */
const clsNum = (t: string): { c: number; n: number } | undefined => {
  const m = /^(\d{1,2})[/\-](\d{1,2})$/.exec(tight(t));
  return m ? { c: Number(m[1]), n: Number(m[2]) } : undefined;
};
interface ITitle {
  c: number;
  g: number;
  n: number;
}
/**
 * 제목이나 시트 이름의 학년과 반(n이 0이면 학년만). '2026학년도 1학년 3반 성적'처럼 글 가운데 있어도 읽고,
 * '1반~10반'이나 두 반이 함께 있으면 반은 읽지 않는다
 */
function titleOf(t: string, part = false): Omit<ITitle, 'c'> | undefined {
  const x = t.trim();
  const l: { g: number; n: number }[] = [];
  const grades: number[] = [];
  const re = /(?<!\d)([1-3])\s*학년(?!도)(?:\s*(\d{1,2})\s*반)?/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(x))) {
    grades.push(Number(m[1]));
    if (m[2]) l.push({ g: Number(m[1]), n: Number(m[2]) });
  }
  const g = grades.length && grades.every((y) => y === grades[0]) ? grades[0] : 0;
  const many = /\d\s*반?\s*[~∼〜]\s*\d|\d\s*반\s*[-,·]\s*\d/.test(x) || l.length > 1;
  if (l.length === 1 && !many) return l[0];
  const one = many ? null : /^(\d{1,2})\s*반(?![가-힣])/.exec(x);
  if (one) return { g, n: Number(one[1]) };
  // '1-3'은 시트 이름일 때만(칸에서는 날짜일 수 있다)
  const dash = part ? /^([1-3])\s*-\s*(\d{1,2})$/.exec(x) : null;
  if (dash) return { g: Number(dash[1]), n: Number(dash[2]) };
  return g ? { g, n: 0 } : undefined;
}

/** '2027학년도 2학년 반편성 자료'처럼 새 학년을 적은 제목 */
const COMING = /반\s*편\s*성|반\s*배\s*[정치]|진급|(?:새|신)\s*[1-3]?\s*학년/;

/** 글자 표에서 학생과 점수를 읽는다. grade = 이 학생들의 지금 학년(신입생이면 0) */
export function readCaSheets(input: ITtSheet[], grade: number): ICaRead {
  // 맥에서 만든 파일처럼 자모가 풀린 이름도 같은 이름으로 읽는다
  const sheets = input.map((s) => ({ ...s, part: s.part.normalize('NFC'), rows: s.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, text: c.text.normalize('NFC') })) })) }));
  /** 제목의 학년이 새 학년이면 학년과 반을 쓰지 않는다(지금 학년이 아니다) */
  const title = (t: string, part = false): Omit<ITitle, 'c'> | undefined => {
    const x = titleOf(t, part);
    return x && grade && x.g === grade + 1 && (COMING.test(t) || t.indexOf(`${nextYear()}학년도`) >= 0) ? undefined : x;
  };
  const rows: ICaIn[] = [];
  const bad: string[] = [];
  const notes: string[] = [];
  const cols: string[] = [];
  const texts: { row: ICaIn; col: string; text: string; part: string }[] = [];
  const byNo: { [no: string]: ICaIn } = Object.create(null);
  let heads = 0;
  let wrongGrade = 0;
  /** 학년을 제목이나 시트 이름에서 읽어 넣지 않은 학생 */
  let byTitle = 0;
  /** '학반' 칸의 두 자리 수를 학년과 반으로 읽었다 */
  let joined = false;
  let twice = 0;
  /** 요약 줄로 보고 넣지 않았지만 이름일 수도 있는 글 */
  const maybe: string[] = [];
  /** 반 칸과 번호 칸으로 학번을 만든 학생 */
  const made: { row: ICaIn; c: number; num: number }[] = [];
  sheets.forEach((s) => {
    let hs: IHead[] = [];
    /** 이 머리글 위에 있는 제목 줄들에서 읽은 반(반 칸도 학번도 없을 때만 쓴다) */
    let titles: ITitle[] = [];
    const base = title(s.part, true);
    /** 지금까지 읽은 마지막 번호 */
    let last = 0;
    const placed = (r: ITtRow): string => `${s.part ? `${s.part} ` : ''}${r.n}번째 줄`;
    /** 학번, 수험 번호, 번호 칸에 쓸 수 있는 값이 있는지 */
    const keyed = (r: ITtRow, at: IHead): boolean =>
      clsNum(cellAt(r, at.pair)) !== undefined ||
      !!idIn(cellAt(r, at.id)) || /^[\dA-Za-z-]*\d[\dA-Za-z-]*$/.test(tight(cellAt(r, at.id))) || /^[\dA-Za-z-]*\d[\dA-Za-z-]*$/.test(tight(cellAt(r, at.exam))) || /^\d+(\.0+)?번?$/.test(tight(cellAt(r, at.num)));
    const student = (r: ITtRow, at: IHead): void => {
      const name = cellAt(r, at.name).replace(/\s+/g, ' ');
      const where = placed(r);
      const has = keyed(r, at);
      const sum = SUMMARY.test(tight(name)) || TOTAL.test(tight(name));
      if (!name) {
        if (has && (cellAt(r, at.id) || cellAt(r, at.exam) || at.rest.some((x) => !!cellAt(r, x.c)))) bad.push(`${where}: 이름이 비었습니다.`);
        return;
      }
      if (!has) {
        const cols = at.id >= 0 || at.exam >= 0 || at.num >= 0 || at.pair >= 0;
        if (sum) {
          if (!cols && /^[가-힣]{2,4}$/.test(tight(name)) && !SUMMARY.test(tight(name))) maybe.push(name);
          return;
        }
        if (cols) {
          if (!digit(name) && HANGUL.test(name)) bad.push(`${where}(${name}): 번호가 없어 넣지 않았습니다.`);
          return;
        }
      }
      if (digit(name)) {
        bad.push(`${where}: 이름 칸에 숫자가 있습니다.`);
        return;
      }
      const pair = clsNum(cellAt(r, at.pair));
      const q = clsOf(cellAt(r, at.cls), at.both);
      const cls = q.c || (pair ? pair.c : 0);
      const num = Number(tight(cellAt(r, at.num)).replace(/\.0+$/, '').replace(/번$/, '')) || (pair ? pair.n : 0);
      // 학년은 학년 칸, 반 칸('2-3'), 제목('2학년 3반') 차례로 본다
      const g = Number(tight(cellAt(r, at.grade)).replace(/학년$/, '')) || q.g || at.g || grade;
      if (num) last = num;
      const idText = cellAt(r, at.id);
      let id = idText ? idIn(idText) : undefined;
      if (idText && !id && grade) {
        bad.push(`${where}(${name}): 학번은 10102처럼 다섯 자리여야 합니다.`);
        return;
      }
      const c = cls >= 1 && cls <= MAX_CLS ? cls : at.titled <= MAX_CLS ? at.titled : 0;
      const built = !id && !!grade && !!c && !!num;
      if (built) id = make(g, c, num);
      if (grade && (id ? Number(id.charAt(0)) : g) !== grade) {
        wrongGrade++;
        if (!id && !cellAt(r, at.grade) && !q.g) byTitle++;
        else if (built && !cellAt(r, at.grade) && !q.g) byTitle++;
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
        if (built && cls && !pair) made.push({ row, c, num });
      }
      at.rest.forEach((x) => {
        const t = cellAt(r, x.c);
        if (t) texts.push({ row: row!, col: x.t, text: t, part: s.part });
      });
    };
    /** i번째 줄 아래에서 이 표의 첫 번호 */
    const firstNum = (h: IHead, i: number): number => {
      for (let j = i; j < s.rows.length && !isHead(s.rows[j]); j++) {
        const t = tight(cellAt(s.rows[j], h.num)).replace(/번$/, '');
        if (/^\d+$/.test(t) && cellAt(s.rows[j], h.name)) return Number(t);
      }
      return 0;
    };
    /**
     * 표마다 몇 반인지: 자기 열 위의 제목 → 시트 이름 → 번호가 앞 표에서 이어지면(쪽이 나뉘었거나 두 단으로 적은 표) 앞 표의 반.
     * 어느 것도 아니면 모르는 것으로 둔다(짐작하지 않음)
     */
    /** 그 열 범위 위의 제목에서 읽은 학년과 반. 서로 다른 반이 둘 이상이면(반별 비교표 등) 제목으로 보지 않는다 */
    const titleIn = (h: IHead, whole: boolean, to: number): { g: number; n: number } => {
      const l = titles.filter((t) => (whole || t.c >= h.start) && t.c < to);
      const one = (x: number[]): number => (x.length && x.every((y) => y === x[0]) ? x[0] : 0);
      const n = one(l.map((t) => t.n).filter((x) => !!x));
      return { n, g: one((n ? l.filter((t) => t.n === n || !t.n) : l.length ? l : titles).map((t) => t.g).filter((x) => !!x)) };
    };
    /** 이 표의 학생 줄 */
    const under = (h: IHead, i: number): ITtRow[] => {
      const l: ITtRow[] = [];
      for (let j = i; j < s.rows.length && !isHead(s.rows[j]); j++) if (keyed(s.rows[j], h) && cellAt(s.rows[j], h.name)) l.push(s.rows[j]);
      return l;
    };
    /** 점수 칸 뒤로 빈 열을 두고 몇 줄만 적힌 칸은 옆에 붙인 다른 표(과목별 평균, 등급별 인원 등)다 */
    const aside = (h: IHead, l: ITtRow[]): void => {
      const full = (c: number): number => l.filter((r) => !!cellAt(r, c)).length / (l.length || 1);
      const at = h.rest.map((x) => x.c);
      /** 머리글도 값도 없는 열 */
      const blank = (c: number): boolean => !(c in h.top) && l.every((r) => !cellAt(r, c));
      /** 옆 표는 첫 줄부터 이어서 적혀 있다(선택 과목은 띄엄띄엄 있다) */
      const short = (c: number): boolean => {
        const n = l.filter((r) => !!cellAt(r, c)).length;
        return n > 0 && n <= l.length / 2 && l.slice(0, n).every((r) => !!cellAt(r, c));
      };
      const cut = l.length > 3 ? h.rest.filter((x, k) => k > 0 && blank(x.c - 1) && at.slice(0, k).some((c) => full(c) >= 0.8) && at.slice(k).every(short))[0] : undefined;
      if (!cut) return;
      const out = h.rest.filter((x) => x.c >= cut.c);
      h.rest = h.rest.filter((x) => x.c < cut.c);
      notes.push(`점수 옆에 따로 떨어져 있어 다른 표로 보고 넣지 않은 칸: ${out.map((x) => x.t).join(', ')}`);
    };
    const settle = (was: IHead[], i: number): void => {
      hs.forEach((h, k) => {
        const mine = under(h, i);
        aside(h, mine);
        const to = hs[k + 1] ? hs[k + 1].start : Infinity;
        const first = firstNum(h, i);
        const prev = k > 0 ? hs[k - 1] : was[0];
        const goes = !!prev && first > (k > 0 ? firstNum(prev, i) : last);
        const over = titleIn(h, k === 0, to);
        const g = over.g || (base ? base.g : 0);
        const n = over.n || (base ? base.n : 0);
        // '학반' 칸의 13은 1학년 3반. 제목에 11반이라고 적혀 있으면 11반이다
        const said = mine.map((r) => tight(cellAt(r, h.cls)).replace(/\.0+$/, ''));
        h.both = !!grade && h.joint && said.length > 0 && said.every((t) => new RegExp(`^${grade}(?:[1-9]|[12]\\d)$`).test(t) && Number(t) !== n);
        if (h.both) joined = said.every((t) => t.length === 2) || joined;
        Object.assign(h, n || !goes ? { g, titled: n } : { g: g || prev.g, titled: prev.titled });
      });
      titles = [];
    };
    for (let i = 0; i < s.rows.length; i++) {
      const r = s.rows[i];
      const next = s.rows[i + 1];
      if (isHead(r)) {
        const nameCol = headsOf(r)[0].name;
        // 바로 아랫줄들이 머리글의 이어지는 줄인가(세 줄까지): 이름 칸이 비었거나 또 '이름'이고 숫자가 없다
        const more: ITtRow[] = [];
        for (let x = s.rows[i + 1]; x && more.length < 2; x = s.rows[i + 1 + more.length]) {
          if (!isHead(x) && !(!cellAt(x, nameCol) && x.cells.length > 1 && x.cells.every((c) => number(c.text) === undefined))) break;
          more.push(x);
        }
        // 윗줄이 과목 이름 줄인가: 앞 표의 학생이나 제목, 숫자와 날짜가 아니다
        const above = s.rows[i - 1];
        const was = hs;
        const over = above && above.cells.length > 1 && above.cells.every((x) => !/^[\d\s.,:/-]+$/.test(x.text) && !titleOf(x.text)) && !hs.some((h) => keyed(above, h) && !!cellAt(above, h.name));
        hs = headsOf(r, more, over ? above : undefined);
        heads++;
        i += more.length;
        settle(was, i + 1);
        continue;
      }
      if (hs.some((h) => keyed(r, h) && !!cellAt(r, h.name))) {
        hs.forEach((h) => student(r, h));
        continue;
      }
      // 제목 줄('1반', '2026학년도 1학년 3반 성적', '2반 | 담임 …')
      const keyAt = (c: number): boolean => hs.some((h) => c === h.cls || c === h.grade || c === h.pair);
      const found = r.cells
        .filter((c) => !keyAt(c.c) || r.cells.length === 1)
        .map((c) => ({ c: c.c, t: title(c.text) }))
        .filter((x) => !!x.t)
        .map((x): ITitle => ({ c: x.c, ...x.t! }));
      const plain = r.cells.every((c) => !digit(c.text) || !!titleOf(c.text));
      if (found.length && (!hs.length || plain || r.cells.length === 1 || (!!next && isHead(next)))) {
        // 머리글 없이 '2반' 줄만 끼워 넣은 표: 아래 줄부터 그 반이다
        let j = i + 1;
        while (j < s.rows.length && !isHead(s.rows[j]) && !hs.some((h) => keyed(s.rows[j], h) && !!cellAt(s.rows[j], h.name))) j++;
        titles = titles.length && !found.some((t) => t.n) ? titles.concat(found) : found.concat(titles.filter((t) => !t.n));
        if (hs.length && j < s.rows.length && !isHead(s.rows[j])) {
          last = 0;
          settle([], j);
        }
        continue;
      }
      if (!hs.length) continue;
      if (r.cells.length === 1) {
        const c = r.cells[0];
        if (hs.some((h) => h.name === c.c) && /^[가-힣]{2,4}$/.test(tight(c.text)) && !SUMMARY.test(tight(c.text)) && !TOTAL.test(tight(c.text))) bad.push(`${placed(r)}(${c.text.trim()}): 이름만 있고 학번이나 점수가 없습니다.`);
      } else if (!next || !isHead(next) || hs.some((h) => h.rest.some((x) => number(cellAt(r, x.c)) !== undefined))) hs.forEach((h) => student(r, h));
    }
  });
  // 번호가 반마다 다시 시작하지 않고 끝까지 이어지면 번호가 아니라 연번이다. 학번을 지어내지 않는다
  const span: { c: number; lo: number; hi: number }[] = [];
  made.forEach((x) => {
    const q = span.filter((y) => y.c === x.c)[0];
    if (!q) span.push({ c: x.c, lo: x.num, hi: x.num });
    else Object.assign(q, { lo: Math.min(q.lo, x.num), hi: Math.max(q.hi, x.num) });
  });
  span.sort((x, y) => x.c - y.c);
  const goesOn = made.length > 3 && span.every((x, i) => !i || x.lo > span[i - 1].hi);
  // 석차순이나 가나다순 명단: 여러 반인데 같은 번호가 한 번도 겹치지 않는다
  const nos: { [n: number]: boolean } = {};
  const never = made.length > 10 && made.every((x) => !nos[x.num] && (nos[x.num] = true));
  if (span.length > 1 && (goesOn || never)) {
    made.forEach((x) => {
      delete x.row.id;
      x.row.cls = x.c;
    });
    notes.push('번호가 반마다 1번부터 시작하지 않고 끝까지 이어져 있어 학번을 만들지 않았습니다. 학번 칸이 있는 엑셀로 넣어 주세요.');
  }
  if (!heads) return { rows: [], cols: [], notes, bad: ["머리글 줄(학번, 이름, 점수)을 찾지 못했습니다. 첫 줄에 '학번', '이름'과 점수 이름을 적어 주세요."] };
  // 시트가 과목이나 학기마다 나뉘어 같은 학생의 같은 이름 칸에 다른 점수가 있으면 시트 이름을 붙여 따로 둔다.
  // 몇 명만 다르면 잘못 적힌 것이므로 나누지 않는다
  const apart: { [col: string]: boolean } = Object.create(null);
  const at: { [col: string]: { m: Map<ICaIn, { text: string; part: string }>; both: number; not: number } } = Object.create(null);
  const alike = (a: string, b: string): boolean => a === b || (number(a) !== undefined && number(a) === number(b));
  texts.forEach((x) => {
    const q = (at[x.col] = at[x.col] || { m: new Map(), both: 0, not: 0 });
    const was = q.m.get(x.row);
    if (!was) q.m.set(x.row, x);
    else if (was.part !== x.part) {
      q.both++;
      if (!alike(was.text, x.text)) q.not++;
    }
  });
  Object.keys(at).forEach((c) => (apart[c] = at[c].not * 2 > at[c].both));
  texts.forEach((x) => apart[x.col] && (x.col = `${x.part} ${x.col}`.trim().slice(0, 40)));
  const raw: { [col: string]: { n: number; all: number } } = Object.create(null);
  texts.forEach((x) => {
    const q = (raw[x.col] = raw[x.col] || { n: 0, all: 0 });
    if (number(x.text) !== undefined) q.n++;
    if (!NONE.test(tight(x.text))) q.all++;
  });
  // 숫자가 대부분인 칸만 점수로 본다
  const drop: string[] = [];
  Object.keys(raw).forEach((c) => (raw[c].n > 0 && raw[c].n >= raw[c].all * 0.7 ? cols.push(c) : raw[c].n > 0 && drop.push(c)));
  if (drop.length) notes.push(`숫자가 아닌 글이 많아 점수로 보지 않은 칸: ${drop.join(', ')}`);
  if (maybe.length) notes.push(`요약 줄로 보고 넣지 않은 줄: ${maybe.slice(0, 10).join(', ')}. 학생 이름이면 엑셀에 수험 번호를 적어 다시 넣어 주세요.`);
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
  if (wrongGrade) notes.push(`지금 ${grade}학년이 아닌 학생 ${wrongGrade}명은 넣지 않았습니다.${byTitle ? ' 엑셀의 제목이나 시트 이름에 적힌 학년을 보았습니다. 지금 학년이 맞으면 제목의 학년을 지우고 다시 넣어 주세요.' : ''}`);
  if (joined) notes.push(`'학반' 칸의 ${grade}3을 ${grade}학년 3반으로 읽었습니다.`);
  if (twice) notes.push(`두 번 이상 적힌 학생은 한 번만 넣었습니다(${twice}줄).`);
  if (rows.length && !cols.length) notes.push('점수 칸을 찾지 못해 학생만 넣었습니다.');
  // 학번이 있는 파일에 함께 든 담임 명단처럼 학번도 점수도 없는 줄은 학생이 아니다
  if (grade && rows.some((r) => r.id))
    for (let i = rows.length - 1; i >= 0; i--)
      if (!rows[i].id && !Object.keys(rows[i].sc).length) bad.push(`${rows.splice(i, 1)[0].name}: 학번도 점수도 없어 넣지 않았습니다.`);
  const nowhere = rows.filter((r) => !r.id && (!!grade || !r.cls)).length;
  if (grade && nowhere) notes.push(`학번을 알 수 없는 학생이 ${nowhere}명 있습니다.`);
  if (!rows.length && !bad.length) bad.push(wrongGrade ? `지금 ${grade}학년 학생이 없습니다. 위에서 고른 학년이 맞는지 봐 주세요.` : '학생이 적힌 줄이 없습니다.');
  return { rows, cols, bad, notes };
}

export async function readCaFile(file: File, grade: number): Promise<ICaRead> {
  if (!/\.(xlsx|xls|csv)$/i.test(file.name)) throw new CertReadError('엑셀(.xlsx)만 올릴 수 있습니다.');
  return readCaSheets(await readTtFile(file), grade);
}
