import { AttendCode, AttendWhat, IAttend, missedPeriods, schoolDays } from './attend';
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
  /** 이 칸이 비어 앞줄 것을 이어 썼다(③ 모양은 '앞줄과 같음'과 '빈칸'을 가릴 수 없음) */
  guess?: ('사유' | '교시')[];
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

/** '조회,1교시,2교시,'·'1~3교시'·'2,3교시' → 교시 숫자 */
export function neisPeriods(s: string): number[] {
  const t = tight(s).replace(/(\d{1,2})(?:교시)?[~\-](\d{1,2})/g, (_, a: string, b: string) => Array.from({ length: Math.max(0, Math.min(20, +b) - +a + 1) }, (_x, i) => +a + i).join());
  const l = (t.match(/\d{1,2}/g) || []).map(Number);
  return l.filter((p, i) => p > 0 && p < 20 && l.indexOf(p) === i).sort((a, b) => a - b);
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
  let prev: { num: number; name: string; day: string; kind: string; times: string; reason: string; guess: ('사유' | '교시')[] } | undefined;
  all.slice(top).forEach((r) => {
    // 쪽이 바뀌면 머리글이 다시 나온다
    if (isHead(r)) {
      at = COLS.map((h) => r.findIndex((v) => tight(v) === h));
      return;
    }
    const v = (i: number): string => (at[i] < 0 ? '' : String(r[at[i]] || '').trim());
    // 쪽 번호·학교 이름 줄에는 일자도 출결구분도 교시도 없다
    if (!v(0) && !neisKind(v(3)) && !/교시|조회|종례/.test(v(4))) return;
    const own = !!v(1) || !!v(2);
    // 같은 학생의 같은 날 둘째 줄은 일자도 비어 있을 수 있다
    const day = v(0) || (!own && prev ? prev.day : '');
    const date = neisDate(day);
    const num = own ? Number(v(1)) || 0 : prev ? prev.num : 0;
    const name = own ? v(2) : prev ? prev.name : '';
    const who = `${day || '일자 없음'} ${num ? `${num}번 ` : ''}${name}`.trim();
    if (!name) {
      // 누구인지 모르는 줄 다음의 빈 줄을 그 앞 학생에게 붙이지 않는다
      prev = undefined;
      if (date) out.bad.push(`${who}: 학생 이름이 없습니다.`);
      return;
    }
    const same = own ? undefined : prev;
    let [kindText, times, reason] = [v(3), v(4), v(5)];
    let guess: ('사유' | '교시')[] = [];
    if (same && !kindText) {
      // 구분까지 비었으면 앞줄과 모두 같은 줄
      kindText = same.kind;
      times = times || same.times;
      if (!reason) [reason, guess] = [same.reason, same.guess];
    } else if (same && !merged) {
      // 구분은 적혀 있는데 사유나 교시만 비었으면 '같음'인지 '빈칸'인지 알 수 없다(종류가 다르면 교시가 같을 수 없음)
      if (!times && kindText === same.kind) {
        times = same.times;
        if (times && !/결석$/.test(tight(kindText))) guess.push('교시');
      }
      if (!reason && same.reason) {
        reason = same.reason;
        guess.push('사유');
      }
    }
    prev = { num, name, day, kind: kindText, times, reason, guess };
    const kind = neisKind(kindText);
    if (!date) out.bad.push(`${who}: 날짜를 알아볼 수 없습니다.`);
    else if (!kind) out.bad.push(`${who}: 출결구분 '${kindText || '빈칸'}'을 알아볼 수 없습니다.`);
    else
      out.rows.push({
        num,
        name,
        date,
        ...kind,
        periods: neisPeriods(times),
        first: tight(times).indexOf('조회') >= 0,
        last: tight(times).indexOf('종례') >= 0,
        reason: reason.replace(/\s+/g, ' '),
        ...(guess.length ? { guess } : {})
      });
  });
  return out;
}

export interface INeisFile extends INeisSheet {
  name: string;
  /** 몇 번째 엑셀인지(한 엑셀에 시트가 여럿이면 같은 번호). 큰 쪽이 나중에 받은 것 */
  book?: number;
}
export interface INeisRead {
  /** 출결 표마다 하나 */
  files: INeisFile[];
  /** 출결을 읽은 엑셀 수 */
  books: number;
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
  const out: INeisRead = { files: [], books: 0, failed: [] };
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
      if (l.length) out.books++;
      l.forEach((s) => out.files.push({ ...s, name: f.name, book: out.books }));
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
  /** 반에 이 이름이 하나뿐(번호가 바뀌었어도 이름으로 알아봄) */
  only: boolean;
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

/** 두 줄이 같은 내용인가. 앞줄에서 짐작한 칸은 견주지 않는다 */
const sameRow = (a: INeisRow, b: INeisRow): boolean => {
  const sure = (k: '사유' | '교시'): boolean => (a.guess || []).concat(b.guess || []).indexOf(k) < 0;
  return a.code === b.code && (!sure('사유') || a.reason === b.reason) && (!sure('교시') || (a.periods.join() === b.periods.join() && a.first === b.first && a.last === b.last));
};
const guesses = (r: INeisRow): number => (r.guess || []).length;

/**
 * 읽은 줄을 우리 반 학생에 맞춘다. 여러 파일에 같은 날이 있으면 나중 파일(files의 뒤쪽) 것을 쓰고, 내용이 달랐으면 알린다.
 * 말없이 버리는 줄이 없게, 넣지 않은 줄은 모두 bad에 까닭을 적는다
 */
export function matchNeis(files: INeisFile[], students: INeisStudent[], o: { grade: number; cls: number; year: number }): INeisMatch {
  const out: INeisMatch = { days: [], same: 0, bad: [] };
  const by: { [key: string]: { day: INeisDay; file: number } } = {};
  const say = (t: string): void => {
    if (out.bad.indexOf(t) < 0) out.bad.push(t);
  };
  const mine = files.filter((f) => {
    const ok = !f.cls || (f.cls.grade === o.grade && f.cls.cls === o.cls);
    if (!ok && f.cls) say(`'${f.name}'은(는) ${f.cls.grade}학년 ${f.cls.cls}반 파일이라 넣지 않았습니다. 지금은 ${o.grade}학년 ${o.cls}반 화면입니다.`);
    return ok;
  });
  const rows = ([] as INeisRow[]).concat(...mine.map((f) => f.rows));
  mine.forEach((f, i) => {
    const file = f.book === undefined ? i : f.book;
    f.bad.forEach(say);
    f.rows.forEach((r) => {
      if (schoolYearOf(r.date) !== o.year) {
        say(`${r.date.slice(0, 4)}년 ${label(r)}: ${o.year}학년도 출결이 아니라 넣지 않았습니다.`);
        return;
      }
      const named = students.filter((s) => sameStudentName(s, r.name));
      const st = named.length === 1 ? named[0] : named.filter((s) => s.num === r.num)[0];
      if (!st) {
        say(`${label(r)}: ${named.length > 1 ? '같은 이름의 학생이 여럿이고 번호가 맞지 않습니다.' : '지금 우리 반 명단에 없는 학생입니다.'}`);
        return;
      }
      if (r.num && st.num !== r.num) {
        // 엑셀에 번호가 맞는 같은 이름이 따로 있으면 이 줄은 다른 학생(전출생 등)이다
        if (rows.some((x) => x.num === st.num && sameStudentName(st, x.name))) {
          say(`${label(r)}: 이름이 같은 다른 번호의 학생입니다. 명단에는 ${st.num}번뿐이라 넣지 않았습니다.`);
          return;
        }
        say(`${r.name} 학생은 엑셀에 ${r.num}번, 앱 명단에 ${st.num}번입니다. 이름으로 맞춰 ${st.num}번으로 넣었습니다.`);
      }
      // 결과는 하루에 구분이 다른 것이 함께 있을 수 있다
      const key = `${st.id}|${r.date}|${r.what}${r.what === '결과' ? `|${r.code}` : ''}`;
      const day: INeisDay = { ...r, key, id: st.id, student: st.name, only: named.length === 1 };
      const old = by[key];
      if (!old) {
        by[key] = { day, file };
        return;
      }
      const d = old.day;
      if (old.file === file) {
        // 한 파일에서 교시마다 한 줄씩이면 교시를 모은다
        d.periods = d.periods.concat(r.periods.filter((p) => d.periods.indexOf(p) < 0)).sort((a, b) => a - b);
        d.first = d.first || r.first;
        d.last = d.last || r.last;
        if (d.reason !== r.reason) d.reason = [d.reason, r.reason].filter((t) => t).join(', ');
        if (d.code !== r.code) say(`${label(r)} ${r.what}: 한 엑셀에 구분이 둘(${d.code}, ${r.code})입니다. '${d.code}'으로 넣었으니 확인해 주세요.`);
        return;
      }
      if (sameRow(d, r)) out.same++;
      else say(`${label(r)} ${r.what}: 엑셀마다 내용이 달라 나중 엑셀대로 넣었습니다(${d.code} ${d.reason || '사유 없음'} → ${r.code} ${r.reason || '사유 없음'}). 확인해 주세요.`);
      // 내용이 같으면 짐작이 적은 쪽을 남긴다
      by[key] = { day: sameRow(d, r) && guesses(d) <= guesses(r) ? d : day, file };
    });
  });
  // 월별 현황에는 그 달 출결이 모두 있으므로, 같은 달의 나중 엑셀에 없는 줄은 그사이 고치거나 지운 것이다
  const month = (d: string): string => d.slice(0, 7);
  const months = mine.map((f, i) => ({ file: f.book === undefined ? i : f.book, l: f.rows.map((x) => month(x.date)) }));
  const all = Object.keys(by)
    .map((k) => by[k])
    .filter((x) => {
      const gone = months.some((m) => m.file > x.file && m.l.indexOf(month(x.day.date)) >= 0);
      if (gone) say(`${label(x.day)} ${x.day.code} ${x.day.what}: 같은 달의 나중 엑셀에는 없어 넣지 않았습니다. 나이스에서 확인해 주세요.`);
      return !gone;
    });
  // 결석한 날에는 다른 종류가 있을 수 없다: 나중 파일 것만(한 파일이면 결석만) 넣는다
  const lose = all.filter((x) =>
    all.some((y) => y !== x && y.day.id === x.day.id && y.day.date === x.day.date && (y.day.what === '결석') !== (x.day.what === '결석') && (y.file > x.file || (y.file === x.file && y.day.what === '결석')))
  );
  lose.forEach((x) => say(`${label(x.day)}: 같은 날 결석과 ${x.day.what === '결석' ? '다른 출결' : x.day.what}이(가) 함께 있어 ${x.day.code} ${x.day.what}은(는) 넣지 않았습니다. 나이스에서 확인해 주세요.`));
  out.days = all.filter((x) => lose.indexOf(x) < 0).map((x) => x.day);
  out.days.sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : a.date < b.date ? -1 : a.date > b.date ? 1 : a.what < b.what ? -1 : 1));
  return out;
}

/** 교시를 알 수 없는 줄(결시교시 칸이 비었음). 결석은 교시가 필요 없다 */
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
  p: d.what === '지각' ? d.periods[d.periods.length - 1] || (d.first ? 0 : -1) : d.what === '조퇴' ? d.periods[0] || (d.last ? 0 : -1) : 1,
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
  /** 앞줄에서 이어 써서 확인이 필요한 칸 */
  guess: ('사유' | '교시')[];
}

/** 이어진 수업일의 결석인가(주말·공휴일은 건너뜀) */
const nextTo = (to: string, from: string): boolean => {
  const next = to < from ? schoolDays(addDays(to, 1), from) : [];
  return next.length === 1 && next[0] === from;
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
    if (last && last.a.reason === d.reason && nextTo(last.a.to, d.date)) {
      last.a = { ...last.a, to: d.date, days: last.a.days + 1 };
      last.days.push(d);
    } else spans.push({ a: toAttend(d), days: [d] });
  });
  spans.forEach((s) => {
    const mate = join && papers.filter((p) => p.list[0].id === s.a.id && p.list[0].code === s.a.code && p.list[0].reason === s.a.reason && p.list[0].from.slice(0, 7) === s.a.from.slice(0, 7))[0];
    if (mate) {
      mate.list.push(s.a);
      mate.days.push(...s.days);
    } else papers.push({ id: '', list: [s.a], days: s.days.slice(), guess: [] });
  });
  return papers.map((p) => ({ ...p, id: p.days[0].key, guess: (['사유', '교시'] as const).filter((k) => p.days.some((d) => (d.guess || []).indexOf(k) >= 0)) }));
}

export type NeisState = 'new' | 'have' | 'differ';
const isMine = (d: INeisDay, x: IAttend): boolean => (x.id === d.id || d.only) && sameStudentName({ name: d.student }, x.name);
/** 이 줄이 출결 기록에 이미 있는지. 같은 날 기록이 있는데 구분·종류·교시가 다르면 differ와 그 기록 */
export function neisState(d: INeisDay, log: IAttend[]): { state: NeisState; rec?: IAttend } {
  const a = toAttend(d);
  const recs = log.filter((x) => isMine(d, x) && x.from <= d.date && (x.what === '결석' ? x.to : x.from) >= d.date);
  const near = recs.filter((x) => x.what === d.what && x.code === d.code)[0] || recs.filter((x) => x.what === d.what)[0];
  // 구분이 다른 결과가 다른 교시에 따로 있는 것은 새것
  const apart = !!near && d.what === '결과' && near.code !== d.code && !near.periods.some((p) => d.periods.indexOf(p) >= 0);
  if (near && !apart) {
    const time = d.what === '결석' || noTime(d) || (near.p === a.p && missedPeriods(near).join() === missedPeriods(a).join());
    return { state: near.code === d.code && time ? 'have' : 'differ', rec: near };
  }
  // 같은 날 지각과 조퇴처럼 함께 있을 수 있는 것은 새것. 결석은 다른 것과 함께일 수 없다
  const clash = recs.filter((x) => x.what === '결석' || d.what === '결석')[0];
  return clash ? { state: 'differ', rec: clash } : { state: 'new' };
}

/** 이 신고서의 결석과 바로 이어지는 결석이 이미 기록에 있으면 그 기록(한 신고서로 합칠지 선생님이 보게) */
export function neisJoined(p: INeisPaper, log: IAttend[]): IAttend | undefined {
  return log.filter(
    (x) =>
      x.what === '결석' &&
      isMine(p.days[0], x) &&
      p.list.some((a) => a.what === '결석' && a.code === x.code && (nextTo(x.to, a.from) || nextTo(a.to, x.from)))
  )[0];
}

/** 저장할 때 읽은 가장 새 기록에 같은 건(학생·종류·날짜)이 이미 있으면 그 기록번호로 고쳐 두 줄이 되지 않게 한다 */
export function reuseKeys(old: IAttend[], list: IAttend[]): IAttend[] {
  const l = list.map((a) => {
    const o = old.some((x) => x.key === a.key) ? undefined : old.filter((x) => x.id === a.id && x.name === a.name && x.what === a.what && x.from === a.from && x.to === a.to && (a.what !== '결과' || x.code === a.code))[0];
    return o ? { ...a, key: o.key } : a;
  });
  return l;
}
