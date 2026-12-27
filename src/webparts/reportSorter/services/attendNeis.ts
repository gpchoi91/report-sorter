import { AttendCode, AttendWhat, IAttend, edgeName, missedPeriods, schoolDays } from './attend';
import { schoolYearOf } from './attendDocs';
import { addDays } from './duty';
import { isHiddenSheet, loadWorkbook, sheetToRows } from './excelSplit';
import { friendlyError } from './graph';
import { readPlainXlsx } from './plainXlsx';
import { sameStudentName } from './studentName';
import { expandZip } from './zip';

/**
 * 나이스 '월별 출결 현황' 엑셀 읽기(사용자 요청 2026-12-27): 받은 엑셀을 그대로 넣으면 질병·출석인정 신고서에 채울 건이 된다.
 * 나이스에서 받는 길에 따라 모양이 셋이다(머리글은 모두 일자·번호·성명·출결구분·결시교시·사유).
 *  ① 화면의 표만 ② 인쇄 모양(칸을 합침) ③ 인쇄 모양의 자료만(합친 칸 없음)
 * 하루에 한 줄이고, 앞줄과 같은 학생·구분·교시·사유는 합치거나 비워 둔다.
 * 브라우저 안에서만 읽고, 파일도 읽은 줄도 어디에 보내지 않는다.
 */

/** 엑셀의 하루 한 줄 */
export interface INeisRow {
  num: number;
  name: string;
  date: string;
  code: AttendCode;
  what: AttendWhat;
  periods: number[];
  /** 조회·종례가 결시교시에 있는지 */
  first: boolean;
  last: boolean;
  reason: string;
  /** 사유 칸이 비어 앞줄 것을 이어 썼다(③ 모양은 '앞줄과 같음'과 '사유 없음'을 가릴 수 없음) */
  guess?: boolean;
}

export interface INeisSheet {
  /** 제목의 '1학년 4반'(① 모양에는 없음) */
  cls?: { grade: number; cls: number };
  rows: INeisRow[];
  /** 읽지 못한 줄의 까닭 */
  bad: string[];
}

const tight = (s: string | undefined): string => String(s || '').replace(/\s/g, '');
const p2 = (n: number): string => (n < 10 ? `0${n}` : String(n));

/** '2026.12.02(수)'·'2026.12.02.(수)'·'2026-12-02' → '2026-12-02'. 없는 날이면 '' */
export function neisDate(s: string): string {
  const m = /^(\d{4})[.\-/](\d{1,2})[.\-/](\d{1,2})(?!\d)/.exec(tight(s));
  if (!m) return '';
  const d = new Date(+m[1], +m[2] - 1, +m[3]);
  return d.getMonth() === +m[2] - 1 && d.getDate() === +m[3] ? `${m[1]}-${p2(+m[2])}-${p2(+m[3])}` : '';
}

/** '질병조퇴'·'출석인정결석' → 구분과 종류. 모르는 말이면 undefined */
export function neisKind(s: string): { code: AttendCode; what: AttendWhat } | undefined {
  const m = /^(질병|출석인정|인정|미인정|무단|기타)(결석|지각|조퇴|결과)$/.exec(tight(s));
  if (!m) return undefined;
  const code = (m[1] === '인정' ? '출석인정' : m[1] === '무단' ? '미인정' : m[1]) as AttendCode;
  return { code, what: m[2] as AttendWhat };
}

const COLS = ['일자', '번호', '성명', '출결구분', '결시교시', '사유'];
const isHead = (r: string[]): boolean => ['일자', '번호', '성명', '출결구분'].every((h) => r.some((v) => tight(v) === h));

/** 표 하나 읽기. merged = 합친 칸이 있는 시트(합친 칸의 값이 모두 채워져 있으므로 빈칸은 정말 빈칸이다). 출결 표가 아니면 undefined */
export function readNeisRows(all: string[][], merged: boolean): INeisSheet | undefined {
  const top = all.findIndex(isHead);
  if (top < 0) return undefined;
  const out: INeisSheet = { rows: [], bad: [] };
  for (const r of all.slice(0, top)) {
    const m = r.map((v) => /(\d)\s*학년\s*(\d{1,2})\s*반/.exec(v)).filter((x) => x)[0];
    if (m) out.cls = { grade: Number(m[1]), cls: Number(m[2]) };
  }
  let at: number[] = [];
  /** 앞줄(비어 있는 칸은 이 값을 이어 씀) */
  let prev: { num: number; name: string; kind: string; times: string; reason: string } | undefined;
  all.slice(top).forEach((r) => {
    // 쪽이 바뀌면 머리글이 다시 나온다
    if (isHead(r)) {
      at = COLS.map((h) => r.findIndex((v) => tight(v) === h));
      return;
    }
    const v = (i: number): string => (at[i] < 0 ? '' : String(r[at[i]] || '').trim());
    const day = v(0);
    // 쪽 번호·학교 이름 줄에는 일자도 출결구분도 없다
    if (!day && !neisKind(v(3))) return;
    const date = neisDate(day);
    const own = !!v(1) || !!v(2);
    const num = own ? Number(v(1)) || 0 : prev ? prev.num : 0;
    const name = own ? v(2) : prev ? prev.name : '';
    const who = `${day || '일자 없음'} ${num ? `${num}번 ` : ''}${name}`.trim();
    if (!name) {
      if (date) out.bad.push(`${who}: 학생 이름이 없습니다.`);
      return;
    }
    // 합친 칸은 학생이 바뀌어도 앞줄과 이어지지 않는다
    const same = prev && prev.num === num && prev.name === name ? prev : undefined;
    const kindText = v(3) || (same ? same.kind : '');
    const times = v(4) || (same && (!merged || !v(3)) ? same.times : '');
    // 구분 칸까지 비었으면 앞줄과 모두 같은 줄이다. 구분이 적혀 있는데 사유만 비었으면 '같음'인지 '없음'인지 알 수 없어 짐작으로 표시한다
    const carry = !v(5) && !merged && !own && !!same && !!same.reason;
    const guess = carry && !!v(3);
    const reason = v(5) || (carry && same ? same.reason : '');
    prev = { num, name, kind: kindText, times, reason };
    const kind = neisKind(kindText);
    if (!date) out.bad.push(`${who}: 날짜를 알아볼 수 없습니다.`);
    else if (!kind) out.bad.push(`${who}: 출결구분 '${kindText || '빈칸'}'을 알아볼 수 없습니다.`);
    else {
      const ps = (tight(times).match(/\d{1,2}(?=교시)/g) || []).map(Number);
      out.rows.push({
        num,
        name,
        date,
        ...kind,
        periods: ps.filter((p, i) => p > 0 && p < 20 && ps.indexOf(p) === i).sort((a, b) => a - b),
        first: tight(times).indexOf('조회') >= 0,
        last: tight(times).indexOf('종례') >= 0,
        reason: reason.replace(/\s+/g, ' '),
        ...(guess ? { guess } : {})
      });
    }
  });
  return out;
}

export interface INeisFile extends INeisSheet {
  name: string;
}
export interface INeisRead {
  files: INeisFile[];
  /** 읽지 못한 파일과 까닭 */
  failed: { name: string; why: string }[];
}

/** 엑셀 하나에서 출결 표가 있는 시트 모두 */
async function readBook(name: string, data: ArrayBuffer): Promise<INeisSheet[]> {
  const found = (l: (INeisSheet | undefined)[]): INeisSheet[] => l.filter((x): x is INeisSheet => !!x);
  if (/\.xls$/i.test(name)) throw new Error('예전 엑셀 형식(.xls)입니다. 엑셀에서 열어 .xlsx로 다시 저장해 넣어 주세요.');
  let first: unknown;
  try {
    const wb = await loadWorkbook(name, data);
    const l = found(wb.worksheets.filter((w) => !isHiddenSheet(w)).map((w) => readNeisRows(sheetToRows(w), !!(w as unknown as { hasMerges?: boolean }).hasMerges)));
    if (l.length) return l;
  } catch (e) {
    first = e;
  }
  // 엑셀 프로그램이 아닌 서버가 만든 파일은 값만 읽는 방법으로 한 번 더(합친 칸은 첫 칸에만 값이 있어 앞줄을 이어 쓴다)
  const plain = found((await readPlainXlsx(data).catch(() => [])).map((s) => readNeisRows(s.rows, false)));
  if (!plain.length && first) throw new Error(`엑셀을 열지 못했습니다. 암호가 걸려 있으면 풀고 다시 넣어 주세요. (${friendlyError(first)})`);
  return plain;
}

/** 넣은 파일들(엑셀 여러 개, 압축 파일도 됨) 읽기 */
export async function readNeisFiles(list: { name: string; data: ArrayBuffer }[]): Promise<INeisRead> {
  const out: INeisRead = { files: [], failed: [] };
  const books: { name: string; data: ArrayBuffer }[] = [];
  for (const f of list) {
    if (!/\.zip$/i.test(f.name)) books.push(f);
    else
      try {
        const inner = (await expandZip(f.name, f.data)).filter((x) => /\.xls[xm]?$/i.test(x.name));
        if (!inner.length) out.failed.push({ name: f.name, why: '압축 파일 안에 엑셀이 없습니다.' });
        books.push(...inner.map((x) => ({ name: x.name, data: x.data })));
      } catch (e) {
        out.failed.push({ name: f.name, why: `압축 파일을 열지 못했습니다. ${friendlyError(e)}` });
      }
  }
  for (const f of books) {
    try {
      const l = await readBook(f.name, f.data);
      if (!l.length) out.failed.push({ name: f.name, why: "'일자·번호·성명·출결구분' 칸이 있는 출결 표를 찾지 못했습니다. 나이스의 월별 출결현황 엑셀인지 확인해 주세요." });
      l.forEach((s) => out.files.push({ ...s, name: f.name }));
    } catch (e) {
      out.failed.push({ name: f.name, why: friendlyError(e) });
    }
  }
  return out;
}

/** 우리 반 학생을 찾은 줄 */
export interface INeisDay extends INeisRow {
  /** 학생·날짜·종류(같은 줄을 두 번 넣지 않게) */
  key: string;
  id: string;
  /** 앱 명단의 이름 */
  student: string;
}
export interface INeisMatch {
  days: INeisDay[];
  /** 여러 파일에 똑같이 있어 한 번만 센 줄 수 */
  same: number;
  bad: string[];
}

const label = (r: INeisRow): string => `${Number(r.date.slice(5, 7))}월 ${Number(r.date.slice(8, 10))}일 ${r.num ? `${r.num}번 ` : ''}${r.name}`;
/** 우리 반 학생(formalName = 학생 시트 비고의 정식 이름) */
export interface INeisStudent {
  id: string;
  num: number;
  name: string;
  formalName?: string;
}

/** 읽은 줄을 우리 반 학생에 맞추고, 같은 날 같은 종류가 겹치면 하나로 */
export function matchNeis(files: INeisFile[], students: INeisStudent[], o: { grade: number; cls: number; year: number }): INeisMatch {
  const out: INeisMatch = { days: [], same: 0, bad: [] };
  const by: { [key: string]: { day: INeisDay; file: number } } = {};
  files.forEach((f, file) => {
    if (f.cls && (f.cls.grade !== o.grade || f.cls.cls !== o.cls)) {
      out.bad.push(`'${f.name}'은 ${f.cls.grade}학년 ${f.cls.cls}반 파일이라 넣지 않았습니다. 지금은 ${o.grade}학년 ${o.cls}반 화면입니다.`);
      return;
    }
    out.bad.push(...f.bad);
    f.rows.forEach((r) => {
      if (schoolYearOf(r.date) !== o.year) {
        out.bad.push(`${r.date.slice(0, 4)}년 ${label(r)}: ${o.year}학년도 출결이 아니라 넣지 않았습니다.`);
        return;
      }
      const named = students.filter((s) => sameStudentName(s, r.name));
      // 같은 이름이 둘이면 번호로 가린다. 하나뿐이면 번호가 달라도(전입·번호 바뀜) 그 학생이다
      const st = named.length > 1 ? named.filter((s) => s.num === r.num)[0] : named[0];
      if (!st) {
        out.bad.push(`${label(r)}: ${named.length > 1 ? '같은 이름의 학생이 여럿이고 번호가 맞지 않습니다.' : '지금 우리 반 명단에 없는 학생입니다.'}`);
        return;
      }
      const key = `${st.id}|${r.date}|${r.what}`;
      const old = by[key];
      if (!old) {
        by[key] = { day: { ...r, key, id: st.id, student: st.name }, file };
        out.days.push(by[key].day);
        return;
      }
      const d = old.day;
      if (d.code !== r.code) {
        // 나중에 넣은 파일을 따른다(순서는 파일 고른 차례)
        out.bad.push(`${label(r)} ${r.what}: 파일마다 구분이 달라(${d.code}, ${r.code}) '${r.code}'으로 넣었습니다. 나이스에서 확인해 주세요.`);
        d.code = r.code;
      } else if (old.file !== file) out.same++;
      // 결과가 교시마다 한 줄씩이면 교시를 모은다
      d.periods = d.what === '결과' ? d.periods.concat(r.periods.filter((p) => d.periods.indexOf(p) < 0)).sort((a, b) => a - b) : r.periods.length ? r.periods : d.periods;
      d.first = d.first || r.first;
      d.last = d.last || r.last;
      // 앞줄에서 이어 쓴 사유보다 그 줄에 적힌 사유가 확실하다. 합친 칸 모양에서 빈칸이면 정말 사유가 없다
      if (d.guess && !r.guess) {
        d.reason = r.reason;
        delete d.guess;
      } else if (!d.reason && r.reason && !r.guess) d.reason = r.reason;
      old.file = file;
    });
  });
  out.days.sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : a.date < b.date ? -1 : a.date > b.date ? 1 : 0));
  return out;
}

/** 교시를 알 수 없어 신고서를 채울 수 없는 줄(결시교시 칸이 비었음). 결석은 교시가 필요 없다 */
const noTime = (d: INeisDay): boolean => (d.what === '결과' ? !d.periods.length : d.what === '지각' ? !d.periods.length && !d.first : d.what === '조퇴' ? !d.periods.length && !d.last : false);

const toAttend = (d: INeisDay): IAttend => ({
  key: '',
  id: d.id,
  name: d.student,
  code: d.code,
  what: d.what,
  from: d.date,
  to: d.date,
  days: 1,
  // 지각은 마지막으로 빠진 교시까지, 조퇴는 처음 빠진 교시부터. 조회·종례만이면 0
  p: d.what === '지각' ? d.periods[d.periods.length - 1] || 0 : d.what === '조퇴' ? d.periods[0] || 0 : 1,
  periods: d.what === '결과' ? d.periods : [],
  reason: d.reason,
  proofs: [],
  proofText: '',
  hows: [],
  howText: '',
  seen: '',
  wrote: '',
  got: false,
  told: 0,
  at: ''
});

/** 신고서 한 벌에 넣을 것 */
export interface INeisPaper {
  id: string;
  days: INeisDay[];
  list: IAttend[];
  /** 앞줄에서 이어 쓴 사유가 있음 */
  guess: boolean;
  /** 교시를 몰라 골라야 함 */
  noTime: boolean;
}

/** 이어진 수업일의 결석인가(주말·공휴일은 건너뜀) */
const follows = (a: IAttend, d: INeisDay): boolean => {
  const next = schoolDays(addDays(a.to, 1), d.date);
  return next.length === 1 && next[0] === d.date;
};

/**
 * 줄들을 신고서로 묶는다. 이어진 결석은 한 건(첫날~마지막 날)이 되고,
 * join이면 같은 학생이 같은 달에 같은 구분·같은 사유로 빠진 것을 한 신고서에, 아니면 건마다 신고서 하나
 */
export function neisPapers(days: INeisDay[], join: boolean): INeisPaper[] {
  const papers: INeisPaper[] = [];
  const spans: { a: IAttend; days: INeisDay[] }[] = [];
  days.forEach((d) => {
    const last = d.what === '결석' && spans.filter((s) => s.a.id === d.id && s.a.what === '결석' && s.a.code === d.code).pop();
    if (last && last.a.reason === d.reason && follows(last.a, d)) {
      last.a = { ...last.a, to: d.date, days: last.a.days + 1 };
      last.days.push(d);
    } else spans.push({ a: toAttend(d), days: [d] });
  });
  spans.forEach((s) => {
    const mate = join && papers.filter((p) => p.list[0].id === s.a.id && p.list[0].code === s.a.code && p.list[0].reason === s.a.reason && p.list[0].from.slice(0, 7) === s.a.from.slice(0, 7))[0];
    if (mate) {
      mate.list.push(s.a);
      mate.days.push(...s.days);
    } else papers.push({ id: '', list: [s.a], days: s.days.slice(), guess: false, noTime: false });
  });
  return papers.map((p) => ({ ...p, id: p.days.map((d) => d.key).join(','), guess: p.days.some((d) => !!d.guess), noTime: p.days.some(noTime) }));
}

export type NeisState = 'new' | 'have' | 'differ';
/** 이 줄이 출결 기록에 이미 있는지. 같은 날 기록이 있는데 구분·종류·교시가 다르면 differ와 그 기록 */
export function neisState(d: INeisDay, log: IAttend[]): { state: NeisState; rec?: IAttend } {
  const a = toAttend(d);
  const recs = log.filter((x) => x.id === d.id && sameStudentName(x, d.student) && x.from <= d.date && (x.what === '결석' ? x.to : x.from) >= d.date);
  const near = recs.filter((x) => x.what === d.what)[0];
  if (near) {
    const time = d.what === '결석' || noTime(d) || (near.p === a.p && missedPeriods(near).join() === missedPeriods(a).join() && edgeName(near) === edgeName(a));
    return { state: near.code === d.code && time ? 'have' : 'differ', rec: near };
  }
  // 같은 날 지각과 조퇴처럼 함께 있을 수 있는 것은 새것. 결석은 다른 것과 함께일 수 없다
  const clash = recs.filter((x) => x.what === '결석' || d.what === '결석')[0];
  return clash ? { state: 'differ', rec: clash } : { state: 'new' };
}

