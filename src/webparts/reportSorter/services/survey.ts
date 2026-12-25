import type * as ExcelJSType from 'exceljs';
import { IHomeroom, IStudent, IStudentRef, classKey, findStudentRefs, toClassCode, toStudentId } from './classify';
import { loadExcelJS } from './dutyBook';
import { toArrayBuffer } from './graph';
import { studentNameKey, studentNameKeys } from './studentName';

/**
 * 설문 결과 모으기: Microsoft Forms 응답 엑셀을 학생별로 확인해 반별로 나누고,
 * 반마다 응답한 학생·안 한 학생을 센다(담임 선생님께 반 파일과 미응답 명단을 보냄).
 */

export interface ISurveyTable {
  sheet: string;
  header: string[];
  rows: string[][];
}

export interface IResponse {
  /** 원래 엑셀의 줄 번호(1부터, 머리글 포함) */
  line: number;
  row: string[];
  grade?: number;
  cls?: number;
  student?: IStudent | IStudentRef;
  /** 무엇으로 학생을 찾았는지 */
  how?: 'email' | 'id' | 'name';
  /** 화면에 보일 응답자(메일·이름) */
  who: string;
  /** 명단에 없는 학번(전학생·명단 누락·오타): 반 응답으로 세지 않고 따로 보임 */
  outside?: boolean;
  /** 학번으로 찾은 학생과 이름 칸이 다름: 응답으로 세지 않고 '확인 필요'로 따로 보임 */
  mismatch?: string;
}

export interface ISurveyParse {
  table: ISurveyTable;
  /** 학생을 찾은 응답(같은 학생이 여러 번 냈으면 마지막 것만) */
  matched: IResponse[];
  /** 같은 학생의 앞선 응답(빠짐) */
  duplicates: IResponse[];
  /** 학생을 찾지 못한 응답(선생님·외부 응답 등) */
  unknown: IResponse[];
  /** 학번과 이름이 서로 다른 응답(셈에서 빼고 '확인 필요'로 보임) */
  mismatched: IResponse[];
  cols: { email: number; name: number; id: number; time: number };
}

export interface IClassSummary {
  grade: number;
  cls: number;
  teacher?: IHomeroom;
  /** 명단 인원 */
  total: number;
  responses: IResponse[];
  missing: IStudent[];
  /** 학번은 이 반 학생인데 이름 칸이 달라 셈에서 뺀 학생(미응답 명단에 넣지 않고 '확인 필요'로 따로) */
  check: IStudent[];
  /** 확인 필요 학생의 응답에서 이름 칸에 적힌 글(학번 '1-1-1' → '이나래')·그 응답 줄(2회차 C10) */
  checkWritten?: { [key: string]: string };
  checkRows?: { [key: string]: string[] };
  /** 학생 명단에서 찾지 못했지만 선생님이 이 반으로 고른 답(팀즈 퀴즈). 응답 수·재적에는 넣지 않음 */
  extra?: { name: string; row: string[] }[];
}

const HEAD_RE = /^(id|번호|시작\s*시간|완료\s*시간|start\s*time|completion\s*time|전자\s*메일|이메일|메일|email|e-mail|이름|성명|성함|name|학번)$/i;
const EMAIL_RE = /^(전자\s*메일|이메일|메일|email|e-mail|응답자|respondent)$/i;
const NAME_RE = /^(이름|성명|성함|name|학생\s*(이름|성명)|응답자\s*이름)$/i;
const TIME_RE = /완료\s*시간|completion\s*time/i;

/** ExcelJS가 날짜 칸을 '2026-12-07T09:12:33.000Z'로 읽은 것을 '2026-12-07 09:12'로 */
export function tidyCell(s: string): string {
  return s.replace(/^(\d{4}-\d{2}-\d{2})T(\d{2}:\d{2})(:\d{2})?(\.\d+)?Z$/, '$1 $2');
}

/** 시트들 중 응답 표(머리글에 ID·메일·이름·학번 같은 칸이 있는 첫 시트) */
export function findTable(sheets: { name: string; rows: string[][] }[]): ISurveyTable | undefined {
  let best: { t: ISurveyTable; score: number } | undefined;
  for (const s of sheets) {
    const max = Math.min(s.rows.length, 10);
    for (let r = 0; r < max; r++) {
      const head = s.rows[r].map((c) => c.trim());
      const score = head.filter((c) => HEAD_RE.test(c) || /학번/.test(c)).length;
      if (score === 0) continue;
      const body = s.rows.slice(r + 1).filter((row) => row.some((c) => c.trim()));
      if (!best || score + body.length / 10000 > best.score) {
        let last = head.length;
        while (last > 0 && !head[last - 1]) last--;
        best = {
          t: { sheet: s.name, header: head.slice(0, last), rows: body.map((row) => head.slice(0, last).map((_, i) => tidyCell((row[i] || '').trim()))) },
          score: score + body.length / 10000
        };
      }
      break;
    }
  }
  return best && best.t;
}

const mailOf = (email: string): string => email.normalize('NFC').toLowerCase().trim();
const domainOf = (email: string): string => mailOf(email).split('@')[1] || '';
/** 이름 비교용: NFC(맥에서 저장한 한글)·대소문자·띄어쓰기 무시(앱 공통 규칙 studentName.ts와 같음) */
export const nameKey = (name: string): string => studentNameKey(name);

function findCols(header: string[]): ISurveyParse['cols'] {
  const at = (re: RegExp): number => header.findIndex((h) => re.test(h.replace(/\s+/g, ' ').trim()));
  let name = at(NAME_RE);
  if (name < 0) name = header.findIndex((h) => /이름|성명|성함/.test(h) && h.length <= 20);
  return { email: at(EMAIL_RE), name, id: header.findIndex((h) => /학번/.test(h)), time: at(TIME_RE) };
}

type Found = Pick<IResponse, 'grade' | 'cls' | 'student' | 'how' | 'outside' | 'mismatch'>;

/**
 * 응답 한 줄의 학생 찾기: 계정 메일(도메인까지 같아야) → 학번 칸 → 학교 계정 모양 메일(26_10101@) 속 학번 → 이름(명단에 한 명뿐일 때).
 * 학번이 명단에 없으면 이름·메일로 다시 찾고, 그래도 없으면 '명단에 없는 응답'(outside).
 * 학번으로 찾은 학생과 이름 칸이 다르면 mismatch를 단다.
 */
export function identify(row: string[], cols: ISurveyParse['cols'], roster: IStudent[]): Found {
  const email = mailOf(cols.email >= 0 ? row[cols.email] || '' : '');
  const name = cols.name >= 0 ? (row[cols.name] || '').trim() : '';
  const domains = new Set(roster.filter((x) => !!x.email).map((x) => domainOf(x.email!)));
  const fromRoster = (r: IStudentRef): IStudent | undefined => roster.find((x) => x.grade === r.grade && x.cls === r.cls && x.num === r.num);
  /** 학번·메일 속 학번으로 찾은 명단 학생: 이름 칸이 다르면 확인 필요 */
  const byRef = (s: IStudent, how: IResponse['how']): Found => {
    const res: Found = { grade: s.grade, cls: s.cls, student: s, how };
    // '이나래(10102)'처럼 이름이 들어 있으면 같은 학생으로 본다. 비고의 정식 이름(외국 이름 등)이어도 같다(8회차 A)
    if (name && !studentNameKeys(s).some((k) => nameKey(name).indexOf(k) >= 0)) res.mismatch = `학번 ${toStudentId(s)}(${s.name} 학생)인데 이름 칸은 '${name}'입니다.`;
    return res;
  };
  if (email.indexOf('@') > 0) {
    const s = roster.find((x) => !!x.email && mailOf(x.email) === email);
    if (s) return { grade: s.grade, cls: s.cls, student: s, how: 'email' };
  }
  /** 명단에 없는 학번(처음 찾은 것) — 다른 방법으로도 못 찾으면 '명단에 없는 응답' */
  let stray: IStudentRef | undefined;
  if (cols.id >= 0) {
    const refs = findStudentRefs(row[cols.id] || '');
    if (refs.length) {
      const s = fromRoster(refs[0]);
      if (s) return byRef(s, 'id');
      stray = refs[0];
    }
  }
  // 메일 속 학번은 학교 계정 모양(26_10101@학교 도메인)일 때만 믿는다(선생님 메일 kim10234@·외부 메일 제외)
  const at = email.indexOf('@');
  if (at > 0 && /^\d{2}_\d{5}$/.test(email.slice(0, at)) && (domains.size === 0 || domains.has(domainOf(email)))) {
    const refs = findStudentRefs(email.slice(3, at));
    if (refs.length === 1) {
      const s = fromRoster(refs[0]);
      if (s) return byRef(s, 'email');
      if (!stray) stray = refs[0];
    }
  }
  if (name) {
    const n = nameKey(name);
    const same = roster.filter((x) => studentNameKeys(x).indexOf(n) >= 0);
    if (same.length === 1) return { grade: same[0].grade, cls: same[0].cls, student: same[0], how: 'name' };
  }
  if (stray) return { grade: stray.grade, cls: stray.cls, student: stray, how: 'id', outside: true };
  return {};
}

/** 완료 시간 글자를 비교용 숫자로(2026-12-01 08:03 · 2026. 12. 7. 오후 3:12 · 12/7/2026 3:12 PM). 못 읽으면 undefined */
export function timeValue(raw: string): number | undefined {
  const t = (raw || '').trim();
  if (!t) return undefined;
  let y: number, mo: number, d: number;
  let rest: string;
  let m = /^(\d{4})\s*[-./]\s*(\d{1,2})\s*[-./]\s*(\d{1,2})\.?(.*)$/.exec(t);
  if (m) {
    y = +m[1];
    mo = +m[2];
    d = +m[3];
    rest = m[4];
  } else {
    m = /^(\d{1,2})\/(\d{1,2})\/(\d{4}|\d{2})(?!\d)(.*)$/.exec(t);
    if (!m) return undefined;
    mo = +m[1];
    d = +m[2];
    y = m[3].length === 2 ? 2000 + +m[3] : +m[3];
    rest = m[4];
  }
  let h = 0;
  let mi = 0;
  let sec = 0;
  const tm = /(\d{1,2}):(\d{2})(?::(\d{2}))?/.exec(rest);
  if (tm) {
    h = +tm[1];
    mi = +tm[2];
    sec = tm[3] ? +tm[3] : 0;
    const pm = /오후|pm/i.test(rest);
    const am = /오전|am/i.test(rest);
    if (pm && h < 12) h += 12;
    if (am && h === 12) h = 0;
  }
  return Date.UTC(y, mo - 1, d, h, mi, sec);
}

const studentKey = (s: IStudentRef): string => `${s.grade}-${s.cls}-${s.num}`;

export function parseResponses(table: ISurveyTable, roster: IStudent[]): ISurveyParse {
  const cols = findCols(table.header);
  const all: IResponse[] = table.rows.map((row, i) => {
    const who = [cols.name >= 0 ? row[cols.name] : '', cols.email >= 0 ? row[cols.email] : ''].filter(Boolean).join(' · ') || `${i + 2}번째 줄`;
    return { line: i + 2, row, who, ...identify(row, cols, roster) };
  });
  // 같은 학생이 여러 번 냈으면 완료 시간이 가장 늦은 응답(시간이 없거나 같으면 아래 줄)
  const when = (r: IResponse): number | undefined => (cols.time >= 0 ? timeValue(r.row[cols.time] || '') : undefined);
  const later = (a: IResponse, b: IResponse): boolean => {
    const ta = when(a);
    const tb = when(b);
    if (ta !== undefined && tb !== undefined && ta !== tb) return ta > tb;
    return a.line > b.line;
  };
  const counted = all.filter((r) => r.student && !r.mismatch);
  const last = new Map<string, IResponse>();
  counted.forEach((r) => {
    const k = studentKey(r.student!);
    const cur = last.get(k);
    if (!cur || later(r, cur)) last.set(k, r);
  });
  const matched: IResponse[] = [];
  const duplicates: IResponse[] = [];
  counted.forEach((r) => {
    if (last.get(studentKey(r.student!)) === r) matched.push(r);
    else duplicates.push(r);
  });
  return { table, matched, duplicates, unknown: all.filter((r) => !r.student), mismatched: all.filter((r) => !!r.mismatch), cols };
}

/** 명단에 없는 학번의 응답(반 응답으로 세지 않음) */
export const outsideResponses = (p: ISurveyParse): IResponse[] => p.matched.filter((r) => r.outside);

/** 대상 학년의 명단에 있는 반. 반마다 응답(명단 학생만)·미응답 */
export function summarize(p: ISurveyParse, roster: IStudent[], homerooms: IHomeroom[], grades: number[]): IClassSummary[] {
  const map = new Map<string, IClassSummary>();
  const get = (g: number, c: number): IClassSummary => {
    const k = classKey(g, c);
    let s = map.get(k);
    if (!s) {
      s = { grade: g, cls: c, teacher: homerooms.find((h) => h.grade === g && h.cls === c), total: 0, responses: [], missing: [], check: [] };
      map.set(k, s);
    }
    return s;
  };
  roster.filter((s) => grades.indexOf(s.grade) >= 0).forEach((s) => get(s.grade, s.cls));
  p.matched.forEach((r) => {
    if (r.outside) return;
    const s = map.get(classKey(r.grade!, r.cls!));
    if (s) s.responses.push(r);
  });
  map.forEach((s) => {
    const members = roster.filter((x) => x.grade === s.grade && x.cls === s.cls);
    const done = new Set(s.responses.map((r) => studentKey(r.student!)));
    // 학번은 맞고 이름만 다른 응답을 낸 학생은 '미응답'이 아니라 '확인 필요'(C7)
    const checkKeys = new Set(
      (p.mismatched || []).filter((r) => r.student && r.grade === s.grade && r.cls === s.cls).map((r) => studentKey(r.student!))
    );
    s.check = members.filter((m) => !done.has(studentKey(m)) && checkKeys.has(studentKey(m))).sort((a, b) => a.num - b.num);
    // 담임이 '본인이 이름을 다르게 쓴 것'인지 '다른 학생이 학번을 잘못 쓴 것'인지 가릴 수 있게 이름 칸 글을 함께(C10)
    s.checkWritten = {};
    s.checkRows = {};
    (p.mismatched || []).forEach((r) => {
      if (!r.student || r.grade !== s.grade || r.cls !== s.cls) return;
      const k = studentKey(r.student);
      if (!checkKeys.has(k) || done.has(k)) return;
      const w = p.cols.name >= 0 ? (r.row[p.cols.name] || '').trim() : '';
      const prev = s.checkWritten![k];
      if (w && (!prev || prev.split(', ').indexOf(w) < 0)) s.checkWritten![k] = prev ? `${prev}, ${w}` : w;
      s.checkRows![k] = r.row;
    });
    s.missing = members.filter((m) => !done.has(studentKey(m)) && !checkKeys.has(studentKey(m))).sort((a, b) => a.num - b.num);
    s.total = members.length;
    s.responses.sort((a, b) => (a.student!.num || 0) - (b.student!.num || 0));
  });
  return Array.from(map.values()).sort((a, b) => a.grade - b.grade || a.cls - b.cls);
}

/** 학생을 찾지 못한 답을 선생님이 고른 반에 붙인다(placed: 엑셀 줄 → 반 'g-c'). 고르지 않은 답은 어디에도 넣지 않는다 */
export function placeExtra(list: IClassSummary[], p: ISurveyParse, placed: { [line: number]: string }, homerooms: IHomeroom[]): IClassSummary[] {
  const out = list.map((s) => ({ ...s }));
  p.unknown.concat(outsideResponses(p)).forEach((r) => {
    const [grade, cls] = (placed[r.line] || '').split('-').map(Number);
    if (!grade || !cls) return;
    let s = out.find((x) => x.grade === grade && x.cls === cls);
    if (!s) {
      s = { grade, cls, teacher: homerooms.find((h) => h.grade === grade && h.cls === cls), total: 0, responses: [], missing: [], check: [] };
      out.push(s);
    }
    const name = (p.cols.name >= 0 && (r.row[p.cols.name] || '').trim()) || r.who;
    s.extra = [...(s.extra || []), { name, row: r.row }];
  });
  return out.sort((a, b) => a.grade - b.grade || a.cls - b.cls);
}

export const pct = (n: number, d: number): number => (d ? Math.round((n / d) * 100) : 0);

/** 'Forms 이름(1-30).xlsx' → 'Forms 이름' */
export function surveyNameOf(fileName: string): string {
  return fileName
    .replace(/\.(xlsx|xlsm|xls|csv)$/i, '')
    .replace(/\s*\(\d+\s*-\s*\d+\)\s*$/, '')
    .replace(/[_\s]+$/, '')
    .trim();
}

export const nameOf = (s: IStudent | IStudentRef | undefined): string => (s && (s as IStudent).name) || '';

/** 이름은 모두 보인다. 50명이 넘을 때만 '외 N명' */
export function missingText(missing: IStudent[], max: number = 50): string {
  const shown = missing.slice(0, max).map((m) => `${m.num} ${m.name}`);
  return shown.join(', ') + (missing.length > max ? ` 외 ${missing.length - max}명` : '');
}

/** 확인 필요 학생 한 명: '학번 10101 김가람 — 이름 칸: 이나래'(C10) */
export function checkLine(s: IClassSummary, x: IStudent): string {
  const w = (s.checkWritten || {})[studentKey(x)];
  return `학번 ${toStudentId(x)} ${x.name}${w ? ` — 이름 칸: ${w}` : ''}`;
}

/** 확인 필요 학생들(50명 넘을 때만 '외 N명') */
export function checkText(s: IClassSummary, max: number = 50): string {
  return checkLines(s, max).join(', ');
}

/** 확인 필요 학생들을 한 명씩(화면·채팅에서 줄바꿈해 보임. 3회차 D). 50명 넘으면 마지막 줄 '외 N명' */
export function checkLines(s: IClassSummary, max: number = 50): string[] {
  const list = s.check || [];
  const out = list.slice(0, max).map((x) => checkLine(s, x));
  if (list.length > max) out.push(`외 ${list.length - max}명`);
  return out;
}

// ---------------------------------------------------------------- 엑셀 만들기

type Ws = ExcelJSType.Worksheet;

/** 엑셀 칸 너비로 센 글자 폭(한글 2, 영문·숫자 1) */
const wide = (t: string): number => Array.from(t || '').reduce((n, c) => n + (c.charCodeAt(0) > 0x2e7f ? 2 : 1), 0);

function styleHead(ws: Ws, widths: number[]): void {
  const h = ws.getRow(1);
  h.font = { bold: true };
  h.eachCell((c) => {
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8EBFA' } };
    c.alignment = { vertical: 'middle', wrapText: true };
  });
  widths.forEach((w, i) => (ws.getColumn(i + 1).width = w));
  // 긴 질문이 두 줄 이상이면 제목 줄을 그만큼 높인다(한글은 두 칸, 오른쪽 거르기 단추 자리 3칸을 뺌)
  const lines = widths.map((w, i) => Math.ceil(wide(h.getCell(i + 1).text) / Math.max(4, w - 3)));
  const most = Math.min(8, Math.max(1, ...lines));
  if (most > 1) h.height = most * 16 + 4;
  ws.views = [{ state: 'frozen', ySplit: 1 }];
  if (ws.rowCount > 1) ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: Math.max(1, widths.length) } };
}

const colWidth = (header: string): number => Math.min(40, Math.max(10, header.length * 1.6 + 2));

/**
 * Forms가 붙이는 식별·메타 열(ID·시작/완료/마지막 수정 시간·메일·응답자 이름·학번·총점 등): 반 파일에는 넣지 않는다.
 * Google 설문·영어 Forms 열(타임스탬프·이메일 주소·Timestamp·Email address·Student ID·Full name)도 포함(1.62 2회차).
 * 열 제목 전체가 이 목록과 같을 때만(공백·대소문자 무시). '좋아하는 작가 이름'·'학번을 쓰는 이유' 같은 질문은 빼지 않는다(1.62 I4).
 */
const META_RE =
  /^(id|번호|시작\s*시간|완료\s*시간|마지막\s*(으로\s*)?수정(한|된)?\s*시간|start\s*time|completion\s*time|last\s*modified\s*time|전자\s*메일|이메일|메일|email|e-mail|응답자|respondent|응답자\s*(전자\s*메일|이메일|메일)|이름|성명|성함|name|응답자\s*이름|학생\s*(이름|성명)|학생\s*학번|학번(\s*\([^)]*\))?|총\s*점수?|total\s*points|퀴즈\s*피드백|quiz\s*feedback|(성적|점수|채점)\s*(이|을)?\s*(게시|공개)(된|한)?\s*시간|grade\s*posted\s*time|student\s*id|full\s*name|타임\s*스탬프|이메일\s*주소|time\s*stamp|e-?mail\s*address)$/i;

/**
 * 반 파일에 넣을 질문 열 번호(1.62.0: 번호·이름만 남기기).
 * 메타 열은 열 제목 전체 일치로만 판정한다. 이름 열을 찾을 때 쓰는 대체 규칙(이름이 들어간 짧은 제목)으로는 빼지 않는다(I4).
 */
export function answerCols(header: string[]): number[] {
  const out: number[] = [];
  const names = header.map((h) => (h || '').normalize('NFC').replace(/\s+/g, ' ').trim());
  names.forEach((t, i) => {
    if (META_RE.test(t)) return;
    // '점수 - 질문'(2026-12 한국어 Forms 퀴즈): 같은 이름의 질문 열이 있을 때만 채점 열로 본다
    const score = /^(?:점수|score)\s*[-–]\s*(.+)$/i.exec(t);
    if (score && names.indexOf(score[1]) >= 0) return;
    // '포인트 - 질문'·'피드백 - 질문'(퀴즈 채점 열)도 메타
    if (/^(포인트|피드백|points|feedback)\s*[-–]/i.test(t)) return;
    out.push(i);
  });
  return out;
}

/** 한 반 파일: '응답'(번호·이름 + 질문 답) · '미응답'(번호·이름) · '확인 필요'. Forms의 ID·시간·메일·학번 등은 넣지 않는다 */
export async function classWorkbook(title: string, header: string[], s: IClassSummary): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  const keep = answerCols(header);
  const qHead = keep.map((i) => header[i]);
  const answers = (row: string[]): string[] => keep.map((i) => row[i] || '');
  const a = wb.addWorksheet('응답');
  a.addRow(['번호', '이름', ...qHead]);
  s.responses.forEach((r) => a.addRow([(r.student as IStudentRef).num, nameOf(r.student), ...answers(r.row)]));
  (s.extra || []).forEach((x) => a.addRow(['', `${x.name}(명단에 없음)`, ...answers(x.row)]));
  styleHead(a, [6, (s.extra || []).length ? 24 : 10, ...qHead.map(colWidth)]);
  const m = wb.addWorksheet('미응답');
  m.addRow(['번호', '이름']);
  s.missing.forEach((x) => m.addRow([x.num, x.name]));
  styleHead(m, [6, 12]);
  if ((s.check || []).length) {
    const c = wb.addWorksheet('확인 필요');
    c.addRow(['번호', '이름(명단)', '이름 칸에 적힌 글', '까닭', ...qHead]);
    s.check.forEach((x) =>
      c.addRow([
        x.num,
        x.name,
        (s.checkWritten || {})[studentKey(x)] || '',
        '학번은 맞는데 이름 칸이 달라 응답으로 세지 않음. 본인이 다르게 썼는지, 다른 학생이 학번을 잘못 썼는지 확인해 주세요.',
        ...answers((s.checkRows || {})[studentKey(x)] || [])
      ])
    );
    styleHead(c, [6, 12, 16, 40, ...qHead.map(colWidth)]);
  }
  wb.title = `${title} ${s.grade}학년 ${s.cls}반`;
  return toArrayBuffer((await wb.xlsx.writeBuffer()) as unknown as ArrayBufferView);
}

/** 올린 선생님이 받는 전체 파일: 반별 현황 · 전체 응답 · 확인 못 한 응답 */
export async function summaryWorkbook(title: string, p: ISurveyParse, list: IClassSummary[]): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  const st = wb.addWorksheet('반별 현황');
  st.addRow(['학년', '반', '담임', '재적', '응답', '미응답', '응답률(%)', '미응답 학생', '확인 필요(이름 다름)']);
  list.forEach((s) =>
    st.addRow([
      s.grade,
      s.cls,
      s.teacher ? s.teacher.teacherName : '',
      s.total,
      s.responses.length,
      s.missing.length,
      pct(s.responses.length, s.total),
      missingText(s.missing, 999),
      checkText(s, 999)
    ])
  );
  const tot = list.reduce((a, s) => a + s.total, 0);
  const got = list.reduce((a, s) => a + s.responses.length, 0);
  const miss = list.reduce((a, s) => a + s.missing.length, 0);
  st.addRow(['합계', '', '', tot, got, miss, pct(got, tot), '', '']).font = { bold: true };
  styleHead(st, [6, 6, 10, 7, 7, 8, 10, 80, 30]);

  const all = wb.addWorksheet('전체 응답');
  all.addRow(['학년', '반', '번호', '이름(명단)', ...p.table.header]);
  list.forEach((s) =>
    s.responses.forEach((r) => all.addRow([s.grade, s.cls, (r.student as IStudentRef).num, nameOf(r.student), ...r.row]))
  );
  styleHead(all, [6, 6, 6, 10, ...p.table.header.map(colWidth)]);

  const outside = outsideResponses(p);
  const mismatched = p.mismatched || [];
  if (p.unknown.length || p.duplicates.length || outside.length || mismatched.length) {
    const u = wb.addWorksheet('확인 못 한 응답');
    u.addRow(['까닭', '엑셀 줄', ...p.table.header]);
    p.unknown.forEach((r) => u.addRow(['학생을 찾지 못함', r.line, ...r.row]));
    mismatched.forEach((r) => u.addRow([`확인 필요: ${r.mismatch}`, r.line, ...r.row]));
    outside.forEach((r) => {
      const st = r.student as IStudentRef;
      u.addRow([`명단에 없는 학번 ${st.grade}-${st.cls}-${st.num}`, r.line, ...r.row]);
    });
    p.duplicates.forEach((r) => u.addRow([`${toClassCode(r.grade!, r.cls!)} 같은 학생의 앞선 응답`, r.line, ...r.row]));
    styleHead(u, [30, 8, ...p.table.header.map(colWidth)]);
  }
  wb.title = title;
  return toArrayBuffer((await wb.xlsx.writeBuffer()) as unknown as ArrayBufferView);
}

// ---------------------------------------------------------------- 담임 채팅

function esc(s: string): string {
  return s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c] as string);
}

export function surveyChatHtml(o: {
  title: string;
  s: IClassSummary;
  sender: string;
  fileUrl?: string;
  folderUrl?: string;
  withMissing: boolean;
  note?: string;
  appName: string;
  appLink?: string;
  /** 팀즈 과제(퀴즈)로 받은 답: 셈은 과제를 받은 학생 안에서만 하므로 '재적' 대신 '과제를 받은 학생' */
  quiz?: boolean;
}): string {
  const { s, quiz } = o;
  const n = s.responses.length;
  const lines = [
    `<p>📊 <b>[${esc(o.title)}]</b> ${quiz ? '팀즈 퀴즈 답을' : '설문 결과를'} ${s.grade}학년 ${s.cls}반 것만 모아 드립니다.</p>`,
    `<p>담당: ${esc(o.sender)} 선생님 · 응답 <b>${n}명</b> / ${quiz ? '과제를 받은 학생' : '재적'} ${s.total}명 (${pct(n, s.total)}%)</p>`
  ];
  if (o.withMissing && (s.total || !(s.extra || []).length)) {
    lines.push(
      s.missing.length
        ? `<p>⏳ 아직 응답하지 않은 학생 ${s.missing.length}명: ${esc(missingText(s.missing))}</p>`
        : (s.check || []).length
          ? '<p>✅ 미응답 학생은 없습니다.</p>'
          : `<p>✅ ${quiz ? '과제를 받은' : '반'} 학생 모두 응답했습니다.</p>`
    );
    if ((s.check || []).length)
      lines.push(
        `<p>🔎 확인 필요 ${s.check.length}명(학번은 맞는데 이름 칸이 다름, 응답 수에서 뺌):<br>${checkLines(s)
          .map((l) => `· ${esc(l)}`)
          .join('<br>')}<br>본인이 이름을 다르게 썼는지, 다른 학생이 학번을 잘못 썼는지 확인해 주세요.</p>`
      );
  }
  const extra = s.extra || [];
  if (extra.length) lines.push(`<p>➕ 학생 명단에 없는 답 ${extra.length}건도 이 반으로 함께 보냅니다: ${esc(extra.map((x) => x.name).join(', '))}</p>`);
  const note = (o.note || '').trim();
  if (note) lines.push(`<p>💬 ${esc(note).replace(/\n/g, '<br>')}</p>`);
  const links = [o.fileUrl ? `<a href="${esc(o.fileUrl)}">우리 반 응답 엑셀 열기</a>` : '', o.folderUrl ? `<a href="${esc(o.folderUrl)}">폴더 열기</a>` : '']
    .filter(Boolean)
    .join(' · ');
  if (links) lines.push(`<p>📎 ${links}</p>`);
  if (o.appLink) lines.push(`<p>👉 <a href="${esc(o.appLink)}">${esc(o.appName)} › 우리 반 › 보고서</a>에서도 볼 수 있습니다.</p>`);
  lines.push(`<p style="color:#888;font-size:12px">※ ${esc(o.appName)} 앱의 '보고서 올리기 › ${quiz ? '팀즈 과제에서 가져오기' : '설문 결과 모으기'}'로 보낸 알림입니다. 엑셀의 '미응답' 시트에 응답하지 않은 학생이 있습니다.</p>`);
  return lines.join('');
}
