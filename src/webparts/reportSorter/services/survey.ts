import type * as ExcelJSType from 'exceljs';
import { IHomeroom, IStudent, IStudentRef, classKey, findStudentRefs, toClassCode } from './classify';
import { loadExcelJS } from './dutyBook';
import { toArrayBuffer } from './graph';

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
}

export interface ISurveyParse {
  table: ISurveyTable;
  /** 학생을 찾은 응답(같은 학생이 여러 번 냈으면 마지막 것만) */
  matched: IResponse[];
  /** 같은 학생의 앞선 응답(빠짐) */
  duplicates: IResponse[];
  /** 학생을 찾지 못한 응답(선생님·외부 응답 등) */
  unknown: IResponse[];
  cols: { email: number; name: number; id: number; time: number };
}

export interface IClassSummary {
  grade: number;
  cls: number;
  teacher?: IHomeroom;
  /** 명단 인원(명단에 없는 반이면 응답 수) */
  total: number;
  responses: IResponse[];
  missing: IStudent[];
}

const HEAD_RE = /^(id|번호|시작\s*시간|완료\s*시간|start\s*time|completion\s*time|전자\s*메일|이메일|메일|email|e-mail|이름|성명|name|학번)$/i;
const EMAIL_RE = /^(전자\s*메일|이메일|메일|email|e-mail|응답자|respondent)$/i;
const NAME_RE = /^(이름|성명|name|학생\s*이름)$/i;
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

const local = (email: string): string => email.toLowerCase().split('@')[0].trim();

function findCols(header: string[]): ISurveyParse['cols'] {
  const at = (re: RegExp): number => header.findIndex((h) => re.test(h.replace(/\s+/g, ' ').trim()));
  let name = at(NAME_RE);
  if (name < 0) name = header.findIndex((h) => /이름|성명/.test(h) && h.length <= 20);
  return { email: at(EMAIL_RE), name, id: header.findIndex((h) => /학번/.test(h)), time: at(TIME_RE) };
}

/** 응답 한 줄의 학생 찾기: 계정 메일 → 학번 칸 → 메일 속 학번 → 이름(명단에 한 명뿐일 때) */
export function identify(row: string[], cols: ISurveyParse['cols'], roster: IStudent[]): Pick<IResponse, 'grade' | 'cls' | 'student' | 'how'> {
  const ref = (r: IStudentRef, how: IResponse['how']): Pick<IResponse, 'grade' | 'cls' | 'student' | 'how'> => {
    const s = roster.find((x) => x.grade === r.grade && x.cls === r.cls && x.num === r.num);
    return { grade: r.grade, cls: r.cls, student: s || r, how };
  };
  const email = cols.email >= 0 ? row[cols.email] || '' : '';
  if (email.indexOf('@') > 0) {
    const l = local(email);
    const s = roster.find((x) => !!x.email && local(x.email) === l);
    if (s) return { grade: s.grade, cls: s.cls, student: s, how: 'email' };
  }
  if (cols.id >= 0) {
    const refs = findStudentRefs(row[cols.id] || '');
    if (refs.length) return ref(refs[0], 'id');
  }
  if (email) {
    const refs = findStudentRefs(email.split('@')[0]);
    if (refs.length === 1) return ref(refs[0], 'email');
  }
  if (cols.name >= 0) {
    const n = (row[cols.name] || '').replace(/\s+/g, '');
    const same = n ? roster.filter((x) => x.name.replace(/\s+/g, '') === n) : [];
    if (same.length === 1) return { grade: same[0].grade, cls: same[0].cls, student: same[0], how: 'name' };
  }
  return {};
}

const studentKey = (s: IStudentRef): string => `${s.grade}-${s.cls}-${s.num}`;

export function parseResponses(table: ISurveyTable, roster: IStudent[]): ISurveyParse {
  const cols = findCols(table.header);
  const all: IResponse[] = table.rows.map((row, i) => {
    const who = [cols.name >= 0 ? row[cols.name] : '', cols.email >= 0 ? row[cols.email] : ''].filter(Boolean).join(' · ') || `${i + 2}번째 줄`;
    return { line: i + 2, row, who, ...identify(row, cols, roster) };
  });
  const last = new Map<string, IResponse>();
  all.forEach((r) => r.student && last.set(studentKey(r.student), r));
  const matched: IResponse[] = [];
  const duplicates: IResponse[] = [];
  all.forEach((r) => {
    if (!r.student) return;
    if (last.get(studentKey(r.student)) === r) matched.push(r);
    else duplicates.push(r);
  });
  return { table, matched, duplicates, unknown: all.filter((r) => !r.student), cols };
}

/** 응답이 있는 반 + 대상 학년의 모든 반. 반마다 응답·미응답 */
export function summarize(p: ISurveyParse, roster: IStudent[], homerooms: IHomeroom[], grades: number[]): IClassSummary[] {
  const map = new Map<string, IClassSummary>();
  const get = (g: number, c: number): IClassSummary => {
    const k = classKey(g, c);
    let s = map.get(k);
    if (!s) {
      s = { grade: g, cls: c, teacher: homerooms.find((h) => h.grade === g && h.cls === c), total: 0, responses: [], missing: [] };
      map.set(k, s);
    }
    return s;
  };
  roster.filter((s) => grades.indexOf(s.grade) >= 0).forEach((s) => get(s.grade, s.cls));
  p.matched.forEach((r) => get(r.grade!, r.cls!).responses.push(r));
  map.forEach((s) => {
    const members = roster.filter((x) => x.grade === s.grade && x.cls === s.cls);
    const done = new Set(s.responses.map((r) => studentKey(r.student!)));
    s.missing = members.filter((m) => !done.has(studentKey(m))).sort((a, b) => a.num - b.num);
    s.total = members.length || s.responses.length;
    s.responses.sort((a, b) => (a.student!.num || 0) - (b.student!.num || 0));
  });
  return Array.from(map.values()).sort((a, b) => a.grade - b.grade || a.cls - b.cls);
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

export function missingText(missing: IStudent[], max: number = 40): string {
  const shown = missing.slice(0, max).map((m) => `${m.num} ${m.name}`);
  return shown.join(', ') + (missing.length > max ? ` 외 ${missing.length - max}명` : '');
}

// ---------------------------------------------------------------- 엑셀 만들기

type Ws = ExcelJSType.Worksheet;

function styleHead(ws: Ws, widths: number[]): void {
  const h = ws.getRow(1);
  h.font = { bold: true };
  h.eachCell((c) => {
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8EBFA' } };
    c.alignment = { vertical: 'middle', wrapText: true };
  });
  widths.forEach((w, i) => (ws.getColumn(i + 1).width = w));
  ws.views = [{ state: 'frozen', ySplit: 1 }];
  if (ws.rowCount > 1) ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: Math.max(1, widths.length) } };
}

const colWidth = (header: string): number => Math.min(40, Math.max(10, header.length * 1.6 + 2));

/** 한 반 파일: '응답'(번호·이름 + 설문 칸) · '미응답' */
export async function classWorkbook(title: string, header: string[], s: IClassSummary): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  const a = wb.addWorksheet('응답');
  a.addRow(['번호', '이름(명단)', ...header]);
  s.responses.forEach((r) => a.addRow([(r.student as IStudentRef).num, nameOf(r.student), ...r.row]));
  styleHead(a, [6, 10, ...header.map(colWidth)]);
  const m = wb.addWorksheet('미응답');
  m.addRow(['번호', '이름', '계정']);
  s.missing.forEach((x) => m.addRow([x.num, x.name, x.email || '']));
  styleHead(m, [6, 12, 28]);
  wb.title = `${title} ${s.grade}학년 ${s.cls}반`;
  return toArrayBuffer((await wb.xlsx.writeBuffer()) as unknown as ArrayBufferView);
}

/** 올린 선생님이 받는 전체 파일: 반별 현황 · 전체 응답 · 확인 못 한 응답 */
export async function summaryWorkbook(title: string, p: ISurveyParse, list: IClassSummary[]): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  const st = wb.addWorksheet('반별 현황');
  st.addRow(['학년', '반', '담임', '재적', '응답', '미응답', '응답률(%)', '미응답 학생']);
  list.forEach((s) =>
    st.addRow([s.grade, s.cls, s.teacher ? s.teacher.teacherName : '', s.total, s.responses.length, s.missing.length, pct(s.responses.length, s.total), missingText(s.missing, 999)])
  );
  const tot = list.reduce((a, s) => a + s.total, 0);
  const got = list.reduce((a, s) => a + s.responses.length, 0);
  st.addRow(['합계', '', '', tot, got, tot - got, pct(got, tot), '']).font = { bold: true };
  styleHead(st, [6, 6, 10, 7, 7, 8, 10, 80]);

  const all = wb.addWorksheet('전체 응답');
  all.addRow(['학년', '반', '번호', '이름(명단)', ...p.table.header]);
  list.forEach((s) =>
    s.responses.forEach((r) => all.addRow([s.grade, s.cls, (r.student as IStudentRef).num, nameOf(r.student), ...r.row]))
  );
  styleHead(all, [6, 6, 6, 10, ...p.table.header.map(colWidth)]);

  if (p.unknown.length || p.duplicates.length) {
    const u = wb.addWorksheet('확인 못 한 응답');
    u.addRow(['까닭', '엑셀 줄', ...p.table.header]);
    p.unknown.forEach((r) => u.addRow(['학생을 찾지 못함', r.line, ...r.row]));
    p.duplicates.forEach((r) => u.addRow([`${toClassCode(r.grade!, r.cls!)} 같은 학생의 앞선 응답`, r.line, ...r.row]));
    styleHead(u, [22, 8, ...p.table.header.map(colWidth)]);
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
}): string {
  const { s } = o;
  const n = s.responses.length;
  const lines = [
    `<p>📊 <b>[${esc(o.title)}]</b> 설문 결과를 ${s.grade}학년 ${s.cls}반 것만 모아 드립니다.</p>`,
    `<p>담당: ${esc(o.sender)} 선생님 · 응답 <b>${n}명</b> / 재적 ${s.total}명 (${pct(n, s.total)}%)</p>`
  ];
  if (o.withMissing) {
    lines.push(
      s.missing.length
        ? `<p>⏳ 아직 응답하지 않은 학생 ${s.missing.length}명: ${esc(missingText(s.missing))}</p>`
        : '<p>✅ 반 학생 모두 응답했습니다.</p>'
    );
  }
  const note = (o.note || '').trim();
  if (note) lines.push(`<p>💬 ${esc(note).replace(/\n/g, '<br>')}</p>`);
  const links = [o.fileUrl ? `<a href="${esc(o.fileUrl)}">우리 반 응답 엑셀 열기</a>` : '', o.folderUrl ? `<a href="${esc(o.folderUrl)}">폴더 열기</a>` : '']
    .filter(Boolean)
    .join(' · ');
  if (links) lines.push(`<p>📎 ${links}</p>`);
  if (o.appLink) lines.push(`<p>👉 <a href="${esc(o.appLink)}">${esc(o.appName)} › 보고서 확인하기</a>에서도 볼 수 있습니다.</p>`);
  lines.push(`<p style="color:#888;font-size:12px">※ ${esc(o.appName)} 앱의 '설문 결과 모으기'로 보낸 알림입니다. 엑셀의 '미응답' 시트에 응답하지 않은 학생이 있습니다.</p>`);
  return lines.join('');
}
