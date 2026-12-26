import { IHomonymLink, homonymEmail, knownMailOf } from './names';
import { Graph, IDriveItem, friendlyError, getAllPages, inWorkbookSession, isStatus } from './graph';
import { chatFailText, mayHaveArrived } from './limits';
import { classFolderPath } from './classFolder';
import {
  IHomeroom,
  IStudent,
  IStudentRef,
  IClassifyResult,
  classKey,
  classifyPath,
  cutText,
  findClasses,
  findStudentByName,
  isUsableName,
  sanitizeName,
  shortName,
  toClassCode,
  toStudentId,
  yearFolderName
} from './classify';
import { IInputFile, expandZip, isJunk, isZipLimit, loadJSZip } from './zip';
import {
  AND_MORE,
  IWorkbookAnalysis,
  LOG_COLUMNS,
  LOG_TABLE,
  analyzeSheet,
  analyzeWorkbook,
  ISplitStats,
  excelOpenProblem,
  missingResults,
  createLogWorkbook,
  LOG_LINK_COL,
  excelTextValue,
  hyperlinkFormula,
  loadWorkbook,
  rowNotes,
  splitWorkbook
} from './excelSplit';
import { STATUS_LATE, STATUS_NOT_SUBMITTED, STATUS_SUBMITTED, logKind } from './participants';
import { sameStudentNames } from './studentName';

export interface IPlanItem {
  id: string;
  /** 원래 어디서 왔는지(zip 경로, 엑셀 원본 이름 등) */
  source: string;
  fileName: string;
  data: ArrayBuffer;
  /** 저장할 때 내용을 받는 함수(팀즈 과제처럼 파일이 많을 때 미리 다 받아 두지 않게). 있으면 data 대신 쓴다 */
  load?: () => Promise<ArrayBuffer>;
  grade?: number;
  cls?: number;
  students: (IStudent | IStudentRef)[];
  /** excel = 엑셀에서 나눔, account = 팀즈 과제를 낸 계정으로 찾음 */
  reason: IClassifyResult['reason'] | 'excel' | 'account';
  /** 엑셀 분리로 생긴 항목(또는 나누지 못해 통째로 넣은 원본)이면 원본 엑셀 키 */
  excelKey?: string;
  /** 참고 안내(반은 정했지만 한 번 보면 좋은 것) */
  note?: string;
  /** 처음 파일에서 찾은 학생(반을 옮겼다 되돌릴 때 다시 씀). 없으면 students가 처음 그대로 */
  origStudents?: (IStudent | IStudentRef)[];
  /** 처음 안내(옮겼다 되돌리면 다시 보임) */
  origNote?: string;
}

const sameClass = (s: IStudentRef, grade: number, cls: number): boolean => s.grade === grade && s.cls === cls;

/**
 * 미리 보기에서 항목을 다른 반으로 옮기기(U-1).
 * 학생은 새 반 명단으로 다시 맞춘다: 처음 찾은 학생 가운데 새 반 학생만 남기고, 다른 반 학생은 새 반에 같은 이름이 한 명 있으면 그 학생으로,
 * 없으면 뺀다. 그래서 다른 반 학생의 학번·이름이 새 반 참여기록·담임 채팅에 들어가지 않는다.
 * 남은 학생이 없으면 파일 이름으로 새 반 명단에서 한 번 더 찾는다(확실한 이름일 때만).
 * key가 없으면 '반 미정'(학생은 그대로 두지만 올리지 않음).
 */
export function moveItemToClass(item: IPlanItem, to: { grade: number; cls: number } | undefined, roster: IStudent[]): IPlanItem {
  const orig = item.origStudents || item.students;
  const origNote = item.origStudents ? item.origNote : item.note;
  const base: IPlanItem = { ...item, origStudents: orig };
  if (origNote) base.origNote = origNote;
  else delete base.origNote;
  if (!to) {
    const out: IPlanItem = { ...base, grade: undefined, cls: undefined, students: orig };
    if (origNote) out.note = origNote;
    else delete out.note;
    return out;
  }
  const { grade, cls } = to;
  const classRoster = roster.filter((r) => sameClass(r, grade, cls));
  const students: (IStudent | IStudentRef)[] = [];
  const has = (x: IStudentRef): boolean => students.some((y) => toStudentId(y) === toStudentId(x));
  let dropped = 0;
  for (const s of orig) {
    if (sameClass(s, grade, cls)) {
      if (!has(s)) students.push(s);
      continue;
    }
    // 이름 비교는 공통 규칙(학생 시트 이름·비고의 정식 이름, studentName.ts)
    const name = (s as IStudent).name || '';
    const same = name ? classRoster.filter((r) => sameStudentNames(r, s as IStudent)) : [];
    if (same.length === 1) {
      if (!has(same[0])) students.push(same[0]);
    } else dropped++;
  }
  if (!students.length) {
    const byName = findStudentByName(`${item.source} ${item.fileName}`, classRoster);
    if (byName) students.push(byName);
  }
  const out: IPlanItem = { ...base, grade, cls, students };
  const back = orig.length > 0 && orig.every((s) => sameClass(s, grade, cls));
  if (back && origNote) out.note = origNote;
  else if (dropped)
    out.note = `다른 반 학생 ${dropped}명은 이 반 명단에 없어 뺐습니다.${students.length ? '' : " 참여기록에는 '(학생 미확인)'으로 적힙니다."} 이 반 학생이 맞는지 확인해 주세요.`;
  else delete out.note;
  // 엑셀에서 반별로 떼어 낸 파일은 파일 안에 원래 반 학생 줄이 들어 있다(학생 칸만 바꿔서는 막지 못함)
  if (item.reason === 'excel' && !back && orig.some((s) => !sameClass(s, grade, cls))) {
    // 원래 반을 적는다(R1U-18: '그 반'이 원래 반인지 새 반인지 모호하지 않게)
    const from: string[] = [];
    orig
      .filter((s) => !sameClass(s, grade, cls) && s.grade && s.cls)
      .forEach((s) => {
        const k = `${s.grade}학년 ${s.cls}반`;
        if (from.indexOf(k) < 0) from.push(k);
      });
    const fromText = from.length ? from.join('·') : '다른 반';
    out.note = `${out.note ? `${out.note} ` : ''}이 파일은 엑셀에서 ${fromText} 학생 줄을 떼어 낸 것이라 파일 안에 ${fromText} 학생 정보가 들어 있습니다. ${grade}학년 ${cls}반 폴더에 올려도 되는지 확인해 주세요.`;
  }
  return out;
}

export interface IExcelSource {
  key: string;
  fileName: string;
  data: ArrayBuffer;
  analysis: IWorkbookAnalysis;
}

export interface IPlan {
  items: IPlanItem[];
  excels: IExcelSource[];
  /** 읽지 못한 파일 등 선생님이 알아야 할 것(화면에 노란 줄로 보여 준다) */
  warnings?: string[];
}

const EXCEL_RE = /\.(xlsx|xlsm|xls)$/i;
let seq = 0;
const newId = (): string => `i${++seq}`;

function fromClassify(f: IInputFile, roster: IStudent[]): IPlanItem {
  let c = classifyPath(f.path, roster);
  // zip 안 경로로 반을 못 찾으면 zip 파일 이름의 반 표기("1학년 1반.zip")를 쓴다(학생 학번은 보지 않음)
  if (c.reason === 'none' && f.fromZip) {
    const z = findClasses(f.fromZip.replace(/\.zip$/i, ''));
    if (z.length) c = z.length > 1 ? { reason: 'ambiguous' } : { ...z[0], reason: 'class' };
  }
  const item: IPlanItem = {
    id: newId(),
    source: f.fromZip ? `${f.fromZip} › ${f.path}` : f.path,
    fileName: sanitizeName(f.name) || 'file',
    data: f.data,
    grade: c.grade,
    cls: c.cls,
    students: c.students || (c.student ? [c.student] : []),
    reason: c.reason
  };
  if (c.weakOther) item.note = `파일 이름의 '${c.weakOther.name}'은(는) 학생 이름이 아닐 수 있어 학번대로 반을 정했습니다.`;
  return item;
}

async function excelItems(src: IExcelSource, stats?: ISplitStats): Promise<IPlanItem[]> {
  const parts = await splitWorkbook(src.fileName, src.data, src.analysis, toClassCode, stats);
  return parts.map((p) => ({
    id: newId(),
    source: src.fileName,
    fileName: sanitizeName(p.fileName),
    data: p.data,
    grade: p.grade,
    cls: p.cls,
    students: p.students,
    reason: 'excel' as const,
    excelKey: src.key
  }));
}

/** 엑셀을 나누지 못했을 때 할 일(여러 반이 섞인 파일을 한 반에 통째로 넣지 않게) */
export const NOT_SPLIT_HINT = '한 반 파일이면 아래에서 반을 확인해 주시고, 여러 반 학생이 섞인 파일이면 목록에서 ✕로 빼 주세요.';

const missingResultsWarning = (name: string, n: number): string =>
  `${name}: 계산된 값이 없는 수식 칸 ${n}개는 빈 칸으로 나눴습니다. 값이 필요하면 엑셀에서 열어 저장(Ctrl+S)한 뒤 다시 올려 주세요.`;

const lostWarning = (name: string, n: number): string =>
  `${name}: 그림·차트 ${n}개는 반별 파일에 들어가지 않습니다. 원본은 백업 폴더에 그대로 보관됩니다.`;

/** 선택한 파일들로 분류 계획을 만든다 */
export async function buildPlan(files: File[], roster: IStudent[], onStatus?: (s: string) => void): Promise<IPlan> {
  const inputs: IInputFile[] = [];
  const warnings: string[] = [];
  for (const f of files) {
    // 폴더째 올리면 폴더 안 경로가 붙어 있다("1학년 4반/홍길동.hwp") → 반 찾기에 함께 쓴다
    const path =
      (f as File & { relPath?: string }).relPath || (f as File & { webkitRelativePath?: string }).webkitRelativePath || f.name;
    if (isJunk(path)) continue;
    onStatus?.(`읽는 중: ${path}`);
    let data: ArrayBuffer;
    try {
      data = await f.arrayBuffer();
    } catch {
      warnings.push(`${path}: 파일을 읽지 못해 뺐습니다(다른 프로그램에서 열려 있거나 옮겨졌을 수 있습니다).`);
      continue;
    }
    if (data.byteLength === 0) {
      warnings.push(`${path}: 빈 파일(0바이트)이라 뺐습니다.`);
      continue;
    }
    if (/\.(alz|egg|7z|rar|tar|gz|tgz|bz2|xz)$/i.test(f.name)) {
      warnings.push(`${path}: zip이 아닌 압축 파일은 풀지 못합니다. zip으로 다시 압축해 올려 주세요.`);
    }
    if (/\.zip$/i.test(f.name)) {
      let inner: IInputFile[];
      try {
        inner = await expandZip(f.name, data);
      } catch (e) {
        // 깨졌거나 암호가 걸린 zip, 또는 너무 큰 zip(U-5): 다른 파일은 그대로 진행하고, 이 zip은 파일 하나로 둔다
        warnings.push(
          isZipLimit(e)
            ? `${path}: ${e.message.replace(/^[^:]*: /, '')} 파일 그대로 두었으니 반을 직접 골라 주세요.`
            : `${path}: 압축을 풀지 못했습니다(깨졌거나 암호가 걸린 zip). 파일 그대로 두었으니 반을 직접 골라 주세요.`
        );
        inputs.push({ path, name: f.name, data });
        continue;
      }
      if (!inner.length) warnings.push(`${path}: 압축 파일 안에 파일이 없습니다.`);
      inner
        .filter((x) => /\.zip$/i.test(x.name))
        .forEach((x) => warnings.push(`${path} › ${x.path}: zip 안의 zip이 너무 깊어 풀지 않았습니다. 풀어서 다시 올려 주세요.`));
      const dir = path.indexOf('/') >= 0 ? path.slice(0, path.lastIndexOf('/') + 1) : '';
      inputs.push(...inner.map((x) => ({ ...x, path: dir + x.path })));
    } else inputs.push({ path, name: f.name, data });
  }

  const plan: IPlan = { items: [], excels: [], warnings };
  for (const f of inputs) {
    if (f.data.byteLength === 0) {
      warnings.push(`${f.fromZip ? `${f.fromZip} › ` : ''}${f.path}: 빈 파일(0바이트)이라 뺐습니다.`);
      continue;
    }
    const item = fromClassify(f, roster);
    let whole: string | undefined;
    // 파일 이름에 학생이 드러난 엑셀은 그 학생 한 명의 보고서로 본다
    if (EXCEL_RE.test(f.name) && item.reason !== 'id' && item.reason !== 'name') {
      onStatus?.(`엑셀 분석 중: ${f.name}`);
      let src: IExcelSource | undefined;
      try {
        // 파일·폴더 이름에 적힌 한 반(없으면 undefined)
        const named = item.reason === 'class' && item.grade && item.cls && !AND_MORE.test(f.name) ? { grade: item.grade, cls: item.cls } : undefined;
        const analysis = await analyzeWorkbook(f.name, f.data, roster, named);
        src = { key: newId(), fileName: f.name, data: f.data, analysis };
      } catch (e) {
        console.warn('엑셀 열기 실패', f.name, e);
        warnings.push(`${f.name}: ${excelOpenProblem(f.name, f.data)} ${NOT_SPLIT_HINT}`);
      }
      if (src) {
        try {
          const stats: ISplitStats = { missing: new Set(), withResult: 0 };
          const parts = await excelItems(src, stats);
          plan.excels.push(src);
          const missing = missingResults(stats);
          warnings.push(...rowNotes(src.analysis));
          if (parts.length > 0 && missing > 0) warnings.push(missingResultsWarning(f.name, missing));
          if (parts.length > 0 && stats.lost) warnings.push(lostWarning(f.name, stats.lost));
          whole = src.key;
          if (parts.length > 0) {
            plan.items.push(...parts);
            continue;
          }
        } catch (e) {
          // 열기는 됐는데 반별 파일을 만들다 실패: 파일이 망가졌다고 단정하지 않는다
          console.warn('엑셀 나누기 실패', f.name, e);
          warnings.push(
            `${f.name}: 엑셀은 열었지만 반별로 나누지 못했습니다. ${NOT_SPLIT_HINT} 엑셀에서 [파일 › 다른 이름으로 저장]으로 다시 저장해 올리면 나뉠 수 있습니다.`
          );
        }
      }
    }
    // 학번 열을 고르면 이 원본을 반별 파일로 바꿀 수 있게
    if (whole) {
      item.excelKey = whole;
      // 안에 여러 반이 섞인 것이 보이면 파일·폴더 이름의 반으로 통째로 보내지 않는다(R5F-1)
      const src = plan.excels.filter((e) => e.key === whole)[0];
      if (item.reason === 'class' && src && src.analysis.sheets.some((s) => s.mixed)) {
        item.grade = undefined;
        item.cls = undefined;
        item.reason = 'ambiguous';
      }
    }
    plan.items.push(item);
  }
  return plan;
}

/** 사용자가 엑셀 시트의 학번 열을 직접 고른 뒤 다시 분리 */
export async function resplitExcel(
  plan: IPlan,
  excelKey: string,
  sheetName: string,
  col: number,
  roster: IStudent[]
): Promise<IPlan> {
  const src = plan.excels.find((e) => e.key === excelKey);
  if (!src) return plan;
  const wb = await loadWorkbook(src.fileName, src.data);
  const ws = wb.getWorksheet(sheetName);
  if (!ws) return plan;
  const named = src.analysis.named;
  const sheets = src.analysis.sheets.map((s) => (s.name === sheetName ? analyzeSheet(ws, roster, col, named && { ...named, sure: true }) : s));
  const newSrc: IExcelSource = { ...src, analysis: { ...src.analysis, sheets } };
  const stats: ISplitStats = { missing: new Set(), withResult: 0 };
  const parts = await excelItems(newSrc, stats);
  // 학번 열을 다시 골라도 처음에 낸 안내는 남기고, 계산값 없는 수식 안내는 이 파일 것만 새로
  const missing = missingResults(stats);
  const old = rowNotes(src.analysis);
  const warnings = (plan.warnings || []).filter(
    (w) => old.indexOf(w) < 0 && w.indexOf(`${src.fileName}: 계산된 값이 없는 수식 칸`) !== 0 && w.indexOf(`${src.fileName}: 그림·차트`) !== 0
  );
  warnings.push(...rowNotes(newSrc.analysis));
  if (parts.length && missing > 0) warnings.push(missingResultsWarning(src.fileName, missing));
  if (parts.length && stats.lost) warnings.push(lostWarning(src.fileName, stats.lost));
  // 이 엑셀에서 나온 기존 항목과, 분리 실패로 통째로 들어간 원본 항목을 교체(이름이 같은 다른 엑셀은 그대로)
  const rest = plan.items.filter((i) => i.excelKey !== excelKey);
  return {
    excels: plan.excels.map((e) => (e.key === excelKey ? newSrc : e)),
    items: parts.length ? [...rest, ...parts] : plan.items,
    warnings
  };
}

// ---------------- 저장·기록·알림 ----------------

export interface IActivityMeta {
  description?: string;
  areas?: string[];
  remark?: string;
}

export const RECORD_AREAS = ['자율', '진로', '행동특성 및 특이사항'];

export interface IRunOptions {
  graph: Graph;
  driveId: string;
  rootFolder: string;
  year: number;
  activity: string;
  homerooms: IHomeroom[];
  me: { id: string; displayName: string; mail?: string; userPrincipalName: string };
  onLog: (line: string, level?: 'info' | 'ok' | 'warn' | 'error') => void;
  /** 활동 설명·생기부 영역·비고(모두 선택) */
  meta?: IActivityMeta;
  /** 파일 하나를 처리할 때마다 (처리한 수, 전체 수) */
  onProgress?: (done: number, total: number) => void;
  /** 활동은 했지만 보고서를 내지 않은 학생(참여기록에 '미제출(활동 참여)'로 남긴다. 이번에 파일이 있는 학생은 뺀다) */
  missing?: (IStudent | IStudentRef)[];
}

export interface IClassResult {
  grade: number;
  cls: number;
  teacher?: string;
  folderUrl?: string;
  uploaded: number;
  students: string[];
  notified: boolean | 'self';
  /** 담임 알림의 응답이 끊겨 이미 갔을 수 있음(다시 보내기 전에 묻는다, R3G-1) */
  notifyMaybe?: boolean;
  errors: string[];
  /** 학번 → 저장된 파일 이름('새로 낸 것 확인'에서 고쳐 내기 전 파일을 찾을 때) */
  files?: { [id: string]: string[] };
  /** 이미 같은 파일이 있어 건너뛴 수(다시 시도) */
  already?: number;
  /** 참여기록에 이번에 새로 들어간 줄 수 */
  logAdded?: number;
  /** 다시 올렸는데 새 파일·새 기록이 없어 알림을 보내지 않음(결과 화면에서 직접 보낼 수 있음) */
  notifySkipped?: boolean;
  /** 활동은 했지만 보고서를 내지 않은 학생('10415 홍길동'). 이번에 참여기록에 새로 적힌 학생만 */
  missing?: string[];
  /** 미제출로 골랐지만 적지 않은 학생('10415 홍길동'): 이미 제출 / 표시 취소된 적 있음 / 이미 미제출로 적혀 있음 */
  missingSkip?: { already: string[]; canceled: string[]; marked: string[] };
  /** 결과 화면 안내(그래도 미제출로 적기 뒤 등) */
  missingNote?: string;
  /** 결과 화면에서 곧바로 취소한 미제출 */
  missingCanceled?: string[];
}

function studentLabel(s: IStudent | IStudentRef): string {
  const name = (s as IStudent).name;
  return name ? `${toStudentId(s)} ${name}` : toStudentId(s);
}

function esc(s: string): string {
  return s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c] as string);
}

function nowText(): string {
  const d = new Date();
  const p = (n: number): string => (n < 10 ? `0${n}` : String(n));
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`;
}

export interface IChatSection {
  activity: string;
  description?: string;
  areas?: string[];
  fileCount: number;
  students: string[];
  folderUrl?: string;
  /** 활동은 했지만 보고서를 내지 않은 학생 */
  missing?: string[];
}

export interface IChatInfo {
  classLabel: string;
  uploader: string;
  sections: IChatSection[];
  note?: string;
  appLink?: string;
}

function metaHtml(s: IChatSection): string {
  const parts: string[] = [];
  if (s.description && s.description.trim()) parts.push(`📝 ${esc(s.description.trim()).replace(/\n/g, '<br>')}`);
  if (s.areas && s.areas.length) parts.push(`📌 생기부 영역: ${esc(s.areas.join(', '))}`);
  return parts.join('<br>');
}

function namesHtml(students: string[]): string {
  return students.length ? students.map(esc).join(', ') : '(파일 이름에서 학생을 확인하지 못함)';
}

/** '🙋 활동 참여·보고서 미제출 2명: …' 한 줄(없으면 빈 글자) */
function missingHtml(s: IChatSection): string {
  const m = s.missing || [];
  return m.length
    ? `🙋 <b>활동은 했지만 보고서 미제출 ${m.length}명</b>: ${m.map(esc).join(', ')}<br><span style="color:#888;font-size:12px">나중에 보고서를 내면 앱의 제출 현황에서 자동으로 제출로 바뀝니다.</span>`
    : '';
}

/** 제출한 학생 줄 + 미제출 줄. 파일이 없으면 미제출 줄만 */
function studentsHtml(s: IChatSection): string {
  const miss = missingHtml(s);
  if (!s.fileCount) return miss;
  return miss ? `${namesHtml(s.students)}<br>${miss}` : namesHtml(s.students);
}

/** 담임에게 보낼 채팅 본문(HTML). 활동이 여러 개면 한 메시지에 모아 보낸다. 미리보기에서도 같은 함수를 쓴다 */
export function buildChatHtml(c: IChatInfo): string {
  const note = (c.note || '').trim();
  const who = `담당: ${esc(shortName(c.uploader))} 선생님`;
  const link = (u?: string): string => (u ? ` · <a href="${esc(u)}">폴더 열기</a>` : '');
  let body: string;
  if (c.sections.length === 1) {
    const s = c.sections[0];
    body =
      (s.fileCount
        ? `<p>📄 <b>[${esc(s.activity)}]</b> 보고서가 ${esc(c.classLabel)}에 제출되었습니다.</p>` +
          `<p>${who} · 파일 ${s.fileCount}개 · 학생 ${s.students.length}명</p>`
        : `<p>📄 <b>[${esc(s.activity)}]</b> ${esc(c.classLabel)} 활동 참여 기록입니다.</p><p>${who}</p>`) +
      `<p>${studentsHtml(s)}</p>` +
      (metaHtml(s) ? `<p>${metaHtml(s)}</p>` : '') +
      (s.folderUrl ? `<p><a href="${esc(s.folderUrl)}">보고서 폴더 열기</a></p>` : '');
  } else {
    body =
      `<p>📄 ${esc(c.classLabel)}에 활동 보고서 <b>${c.sections.length}건</b>이 제출되었습니다. (${who})</p>` +
      c.sections
        .map(
          (s, i) =>
            `<p>${i + 1}. <b>[${esc(s.activity)}]</b> ${s.fileCount ? `파일 ${s.fileCount}개 · 학생 ${s.students.length}명` : '보고서 없음'}${link(s.folderUrl)}<br>` +
            `${studentsHtml(s)}${metaHtml(s) ? `<br>${metaHtml(s)}` : ''}</p>`
        )
        .join('');
  }
  return (
    body +
    (note ? `<p>💬 ${esc(note).replace(/\n/g, '<br>')}</p>` : '') +
    (c.appLink
      ? `<p>👉 <a href="${esc(c.appLink)}">대진고 편의 기능 › 우리 반 › 보고서</a>에서 우리 반 보고서를 zip으로 내려받을 수 있습니다.</p>`
      : `<p>대진고 편의 기능 › 우리 반 › 보고서에서 zip으로 내려받을 수 있습니다.</p>`) +
    `<p style="color:#888;font-size:12px">※ 이 메시지는 대진고 편의 기능 앱에서 자동으로 보낸 알림입니다. 답장하지 않으셔도 됩니다.</p>`
  );
}

export interface INotifyOptions {
  graph: Graph;
  homerooms: IHomeroom[];
  me: { id: string; displayName: string; mail?: string; userPrincipalName: string };
  note?: string;
  appLink?: string;
  onLog: (line: string, level?: 'info' | 'ok' | 'warn' | 'error') => void;
  /** 새 파일이 없어도 보낸다(결과 화면의 '알림 보내기' 단추) */
  force?: boolean;
  /** 내가 담임인 반 모두(미리보기와 같은 규칙: config.ts myClasses). 이 반은 'self'(보내지 않음) */
  myClasses?: { grade: number; cls: number }[];
  /** 같은 이름 규칙: 이메일 없는 담임 줄은 연결표로 계정을 찾고, 누구인지 모르면 보내지 않는다 */
  homonyms?: string[];
  links?: IHomonymLink[];
}

/** 같은 이름 선생님이라 누구인지 몰라 담임 알림을 보내지 않을 때 */
export const NOTIFY_HOMONYM_MSG = '같은 이름 선생님이 있어 누구인지 몰라 보내지 않았습니다(관리 › 같은 이름 선생님에서 계정 연결)';

/** 담임 명단에 없는 반이라 알림을 보내지 못함 */
export const NOTIFY_NO_HOMEROOM_MSG = '알림 실패: 담임 명단에 없는 반이라 담임에게 알리지 못했습니다';

/** 활동별 저장 결과를 반별로 모아 담임마다 채팅 한 통씩 보낸다. 결과의 notified를 채운다 */
export async function notifyTeachers(
  o: INotifyOptions,
  runs: { activity: string; meta?: IActivityMeta; results: IClassResult[] }[]
): Promise<void> {
  const byClass = new Map<string, { activity: string; meta?: IActivityMeta; r: IClassResult }[]>();
  runs.forEach((run) =>
    run.results.forEach((r) => {
      // 새 파일이 있거나, 지난번에 빠졌던 참여기록을 이번에 채운 반만 알린다(다시 올려도 같은 알림이 또 가지 않게)
      if (r.uploaded <= 0 && !r.logAdded && !o.force) {
        r.notifySkipped = true;
        return;
      }
      const k = classKey(r.grade, r.cls);
      byClass.set(k, [...(byClass.get(k) || []), { activity: run.activity, meta: run.meta, r }]);
    })
  );
  const myMail = (o.me.mail || o.me.userPrincipalName || '').toLowerCase();
  for (const list of Array.from(byClass.values())) {
    const { grade, cls } = list[0].r;
    const label = `${grade}학년 ${cls}반`;
    const hr = o.homerooms.find((h) => h.grade === grade && h.cls === cls);
    if (!hr) {
      // 담임 명단에 없는 반: 말없이 넘기지 않고 결과에 남긴다(U-12)
      list.forEach((x) => x.r.errors.indexOf(NOTIFY_NO_HOMEROOM_MSG) < 0 && x.r.errors.push(NOTIFY_NO_HOMEROOM_MSG));
      o.onLog(`${label}: ${NOTIFY_NO_HOMEROOM_MSG}`, 'warn');
      continue;
    }
    const mine = (o.myClasses || []).some((h) => h.grade === grade && h.cls === cls);
    if ((hr.teacherEmail && hr.teacherEmail.toLowerCase() === myMail) || mine) {
      list.forEach((x) => (x.r.notified = 'self'));
      continue;
    }
    // 이메일 없는 담임 줄: 같은 이름 규칙(괄호 이름은 연결표로, 기본 이름만이면 누구인지 모름 → 보내지 않음)
    let mail = (hr.teacherEmail || '').trim() || undefined;
    if (!mail) {
      const look = homonymEmail(hr.teacherName, o.homonyms || [], o.homerooms, o.links || []);
      if (look.kind === 'unknown') {
        list.forEach((x) => x.r.errors.push(`알림 실패: ${NOTIFY_HOMONYM_MSG}`));
        o.onLog(`${label}: ${hr.teacherName} — ${NOTIFY_HOMONYM_MSG}`, 'warn');
        continue;
      }
      mail = look.kind === 'email' ? look.email : knownMailOf(hr.teacherName, o.homerooms, o.links || []);
      if (mail && mail.toLowerCase() === myMail) {
        list.forEach((x) => (x.r.notified = 'self'));
        continue;
      }
    }
    let posting = false;
    try {
      const user = await o.graph.findUser(mail, hr.teacherEmail || !mail ? hr.teacherName : undefined);
      if (!user) throw new Error('담임 계정을 찾지 못함');
      const html = buildChatHtml({
        classLabel: label,
        uploader: o.me.displayName,
        sections: list.map((x) => ({
          activity: x.activity,
          description: x.meta?.description,
          areas: x.meta?.areas,
          // 이미 있던 파일에 미제출만 새로 더한 경우는 '보고서 제출' 알림처럼 보이지 않게
          fileCount: x.r.uploaded > 0 || !(x.r.missing || []).length ? x.r.uploaded + (x.r.already || 0) : 0,
          students: x.r.students,
          folderUrl: x.r.folderUrl,
          missing: x.r.missing
        })),
        note: o.note,
        appLink: o.appLink
      });
      posting = true;
      await o.graph.sendOneOnOne(o.me.id, user.id, html);
      list.forEach((x) => {
        x.r.notified = true;
        x.r.notifyMaybe = undefined;
      });
      o.onLog(`${label}: ${hr.teacherName} 선생님께 채팅 알림 보냄`, 'ok');
    } catch (e) {
      const why = posting ? chatFailText(e) : friendlyError(e);
      list.forEach((x) => {
        x.r.errors.push(`알림 실패: ${why}`);
        if (posting && mayHaveArrived(e)) x.r.notifyMaybe = true;
      });
      o.onLog(`${label}: 채팅 알림 실패 (${why})`, 'warn');
    }
  }
}

export interface ILogAppend {
  /** 새로 들어간 줄 */
  added: (string | number)[][];
  /** 같은 활동에 이미 제출 기록이 있어 미제출로 적지 않은 학번 */
  alreadySubmitted: string[];
  /** 담임이 '미제출 표시 취소'한 적이 있어 다시 적지 않은 학번 */
  canceled: string[];
  /** 이미 미제출로 적혀 있던 학번(다른 선생님이 먼저 적었거나 다시 저장) */
  alreadyMarked: string[];
  /** 예전 미제출 줄을 '나중에 제출함'으로 바꾼 수 */
  lateFixed: number;
}

/** 새 줄의 제출 상태(LOG_COLUMNS 순서) */
const ST = LOG_COLUMNS.indexOf('제출 상태');

/** 참여기록 파일이 없으면 이번 행들로 새로 만들고, 있으면 표에 행을 추가한다.
 *  예전 참여기록(열이 적은 표)이면 빠진 열을 오른쪽에 붙인 뒤 열 이름에 맞춰 넣는다.
 *  - 같은 줄(학번·활동·파일 이름)은 다시 넣지 않는다(다시 시도).
 *  - 같은 활동에 이미 제출 줄이 있는 학생은 미제출로 적지 않는다(지난번·다른 선생님이 올린 보고서).
 *  - 미제출이던 학생의 보고서가 들어오면 옛 미제출 줄을 '나중에 제출함'으로 바꾼다. */
export async function appendLog(
  o: Pick<IRunOptions, 'graph' | 'driveId' | 'onLog'>,
  classPath: string,
  code: string,
  rows: (string | number)[][],
  /** true면 담임이 취소한 적이 있어도 미제출로 다시 적는다(선생님이 결과 화면에서 직접 고른 경우) */
  force: boolean = false
): Promise<ILogAppend> {
  const path = `${classPath}/${code} 참여기록.xlsx`;
  let existing = await o.graph.getItemByPath(o.driveId, path);
  if (!existing) {
    const buf = await createLogWorkbook(`${code} 참여기록`, rows);
    try {
      await o.graph.upload(o.driveId, path, buf, 'fail');
      return { added: rows, alreadySubmitted: [], canceled: [], alreadyMarked: [], lateFixed: 0 };
    } catch (e) {
      if (!isStatus(e, 409)) throw e;
      existing = await o.graph.getItemByPath(o.driveId, path); // 다른 교사가 동시에 만든 경우
      if (!existing) throw e;
    }
  }
  // 열 더하기·있는 줄 읽기·새 줄 더하기를 한 엑셀 세션 안에서(연달아 올려도 앞에 더한 줄이 보여 두 번 적지 않게, 1.90.2)
  const file = existing;
  return inWorkbookSession(o.graph, o.driveId, file.id, () => appendToLog(o, file, rows, force));
}

async function appendToLog(
  o: Pick<IRunOptions, 'graph' | 'driveId' | 'onLog'>,
  existing: IDriveItem,
  rows: (string | number)[][],
  force: boolean
): Promise<ILogAppend> {
  let cols = await o.graph.tableColumns(o.driveId, existing.id, LOG_TABLE);
  const missingCols = LOG_COLUMNS.filter((c) => cols.indexOf(c) < 0);
  for (const m of missingCols) await o.graph.addTableColumn(o.driveId, existing.id, LOG_TABLE, m);
  if (missingCols.length) cols = await o.graph.tableColumns(o.driveId, existing.id, LOG_TABLE);
  const existingRows = await getAllPages<{ index?: number; values: (string | number)[][] }>(
    o.graph,
    `/drives/${o.driveId}/items/${existing.id}/workbook/tables/${encodeURIComponent(LOG_TABLE)}/rows?$select=index,values`
  );
  const colOf = (name: string): number => cols.indexOf(name);
  const cell = (v: (string | number)[], name: string): string => {
    const i = colOf(name);
    return i >= 0 ? String(v[i] === undefined ? '' : v[i]).trim() : '';
  };
  const keyOfTable = (v: (string | number)[]): string => [cell(v, '학번'), cell(v, '활동명'), cell(v, '파일 이름')].join('|');
  const keyOfNew = (r: (string | number)[]): string => [r[0], r[2], r[5]].map((x) => String(x === undefined ? '' : x).trim()).join('|');
  const who = (id: string | number, act: string | number): string => `${String(id).trim()}|${String(act).trim()}`;
  const have = new Set<string>();
  const submittedBefore = new Set<string>();
  const canceledBefore = new Set<string>();
  const oldMissing: { index: number; who: string; id: string; act: string }[] = [];
  existingRows.value.forEach((r, i) => {
    const v = (r.values && r.values[0]) || [];
    const st = cell(v, '제출 상태');
    const kind = logKind(st, cell(v, '파일 이름'));
    const w = who(cell(v, '학번'), cell(v, '활동명'));
    // 나중에 제출한 미제출 줄은 없는 셈 친다. 취소한 미제출은 담임이 지운 것이니 자동으로 다시 적지 않는다
    if (kind !== 'ignore') have.add(keyOfTable(v));
    if (kind === 'submitted') submittedBefore.add(w);
    else if (kind === 'missing') oldMissing.push({ index: typeof r.index === 'number' ? r.index : i, who: w, id: cell(v, '학번'), act: cell(v, '활동명') });
    else if (/취소/.test(st)) canceledBefore.add(w);
  });
  const alreadySubmitted: string[] = [];
  const canceled: string[] = [];
  const alreadyMarked: string[] = [];
  rows = rows.filter((r) => {
    if (have.has(keyOfNew(r))) {
      if (r[ST] === STATUS_NOT_SUBMITTED) alreadyMarked.push(String(r[0]));
      return false;
    }
    if (r[ST] === STATUS_NOT_SUBMITTED && submittedBefore.has(who(r[0], r[2]))) {
      alreadySubmitted.push(String(r[0]));
      return false;
    }
    if (!force && r[ST] === STATUS_NOT_SUBMITTED && canceledBefore.has(who(r[0], r[2]))) {
      canceled.push(String(r[0]));
      return false;
    }
    return true;
  });
  if (rows.length) {
    const mapped = rows.map((r) =>
      cols.map((c) => {
        const i = LOG_COLUMNS.indexOf(c);
        const v = i >= 0 && r[i] !== undefined ? r[i] : '';
        // 표에 글자로 넣은 주소는 엑셀이 링크로 바꾸지 않으므로 HYPERLINK 수식으로 넣는다(앱이 만든 수식은 이것 하나뿐)
        if (i === LOG_LINK_COL) {
          const f = hyperlinkFormula(String(v));
          if (f) return f;
        }
        // 그 밖의 값(학생이 정한 파일 이름·활동명·비고·이름 등)은 =·+·-·@로 시작해도 수식이 되지 않게 글자로(U-2)
        return excelTextValue(v);
      })
    );
    await o.graph.addTableRows(o.driveId, existing.id, LOG_TABLE, mapped);
  }
  // 보고서가 있는 학생(이번에 냈거나 예전에 냈는데 지난번 정리에 실패한 경우)의 미제출 줄 → '나중에 제출함'.
  // '제출 상태' 칸 하나만, 그 줄이 그대로일 때만 고친다(실패해도 저장은 된 것이므로 경고만)
  let lateFixed = 0;
  const nowSubmitted = new Set(rows.filter((r) => r[ST] !== STATUS_NOT_SUBMITTED).map((r) => who(r[0], r[2])));
  const stCol = colOf('제출 상태');
  for (const m of oldMissing) {
    if (stCol < 0 || !(nowSubmitted.has(m.who) || submittedBefore.has(m.who))) continue;
    try {
      const ok = await o.graph.setTableCell(o.driveId, existing.id, LOG_TABLE, m.index, stCol, STATUS_LATE, (v) =>
        cell(v, '학번') === m.id && cell(v, '활동명') === m.act && logKind(cell(v, '제출 상태')) === 'missing'
      );
      if (ok) lateFixed++;
    } catch (e) {
      o.onLog(`참여기록의 예전 미제출 줄을 고치지 못했습니다 (${friendlyError(e)})`, 'warn');
    }
  }
  return { added: rows, alreadySubmitted, canceled, alreadyMarked, lateFixed };
}

/** 학번 목록 → '10415 홍길동'(이번에 고른 학생에서 이름을 찾음) */
function missLabels(list: (IStudent | IStudentRef)[], ids: string[]): string[] {
  return ids.map((id) => {
    const s = list.find((x) => toStudentId(x) === id);
    return s ? studentLabel(s) : id;
  });
}

/** 미제출 줄 한 줄 */
function missingRow(o: Pick<IRunOptions, 'activity' | 'me' | 'meta'>, s: IStudent | IStudentRef, when: string): (string | number)[] {
  return [
    toStudentId(s),
    (s as IStudent).name || '',
    o.activity,
    when,
    shortName(o.me.displayName),
    '',
    '',
    (o.meta?.description || '').trim(),
    (o.meta?.areas || []).join(', '),
    (o.meta?.remark || '').trim(),
    STATUS_NOT_SUBMITTED
  ];
}

/** 결과 화면 '그래도 미제출로 적기': 취소된 적이 있어도 이 학생들을 미제출로 적는다. 새로 적은 학생('10415 홍길동')을 돌려준다 */
export async function recordMissing(
  o: Pick<IRunOptions, 'graph' | 'driveId' | 'rootFolder' | 'year' | 'activity' | 'me' | 'meta' | 'onLog'>,
  hr: IHomeroom,
  students: (IStudent | IStudentRef)[]
): Promise<string[]> {
  const classPath = await classFolderPath(o.graph, o.driveId, o.rootFolder, o.year, hr);
  const when = nowText();
  const r = await appendLog(o, classPath, toClassCode(hr.grade, hr.cls), students.map((s) => missingRow(o, s, when)), true);
  return missLabels(students, r.added.map((x) => String(x[0])));
}

export function nowStamp(): string {
  const d = new Date();
  const p = (n: number): string => (n < 10 ? `0${n}` : String(n));
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}${p(d.getMinutes())}`;
}

export const BACKUP_FOLDER = '00. 원본 백업';

/** SharePoint 경로 전체 길이 한도(400자)보다 넉넉히 짧게 */
export const MAX_PATH = 380;

/** 폴더 경로 + 파일 이름이 너무 길면 파일 이름 본문을 줄인다(확장자는 남김) */
export function fitPath(folder: string, fileName: string, max: number = MAX_PATH, tail: string = ''): string {
  const room = max - folder.length - 1;
  const dot = fileName.lastIndexOf('.');
  const ext = dot > 0 && fileName.length - dot <= 8 ? fileName.slice(dot) : '';
  const stem = fileName.slice(0, fileName.length - ext.length);
  // tail(예: '_10415')은 줄이더라도 꼭 남긴다
  if (stem.length + tail.length + ext.length <= room) return `${folder}/${stem}${tail}${ext}`;
  const keep = Math.max(8, room - ext.length - tail.length);
  return `${folder}/${cutText(stem, keep).trim()}${tail}${ext}`;
}

/** '보고서.hwp' + '10415' → '보고서_10415.hwp' */
export function withSuffix(fileName: string, suffix: string): string {
  const dot = fileName.lastIndexOf('.');
  return dot > 0 ? `${fileName.slice(0, dot)}_${suffix}${fileName.slice(dot)}` : `${fileName}_${suffix}`;
}

/** 내용 비교는 이 크기까지만(넘으면 다른 파일로 보고 따로 보관) */
const SAME_CHECK_MAX = 30 * 1024 * 1024;
/** 'rename'으로 생긴 '이름 N' 파일을 몇 개까지 살펴볼지 */
const SIBLING_CHECK_MAX = 30;

function sameBytes(a: ArrayBuffer, b: ArrayBuffer): boolean {
  if (a.byteLength !== b.byteLength) return false;
  const x = new Uint8Array(a);
  const y = new Uint8Array(b);
  for (let i = 0; i < x.length; i++) if (x[i] !== y[i]) return false;
  return true;
}

/** 만든 시각·문서 속성 때문에 내용이 같아도 바이트가 달라지는 형식(엑셀은 나눌 때마다 시각이 새로 들어가고, SharePoint는 올린 문서에 속성을 넣을 수 있음) */
const OFFICE_RE = /\.(xlsx|xlsm|docx|pptx)$/i;

/** 문서 속성만 빼고 안에 든 것(글·칸·서식·그림·링크)이 하나하나 모두 같은가. 조금이라도 다르거나 읽지 못하면 false */
async function sameOffice(a: ArrayBuffer, b: ArrayBuffer): Promise<boolean> {
  const JSZip = await loadJSZip();
  const [za, zb] = await Promise.all([JSZip.loadAsync(a), JSZip.loadAsync(b)]);
  const names = (z: typeof za): string[] =>
    Object.keys(z.files)
      .filter((n) => !z.files[n].dir && !/^(docProps|customXml)\//.test(n) && n !== '[Content_Types].xml')
      .sort();
  // 문서 속성을 가리키는 줄은 빼고 견준다
  const rels = (xml: string): string =>
    (xml.match(/<Relationship\b[^>]*>/g) || [])
      .filter((t) => !/Target="[^"]*(docProps|customXml)\//.test(t))
      .sort()
      .join('\n');
  const list = names(za);
  if (!list.length || list.join('\n') !== names(zb).join('\n')) return false;
  for (const n of list) {
    if (/\.rels$/.test(n)) {
      if (rels(await za.files[n].async('string')) !== rels(await zb.files[n].async('string'))) return false;
    } else if (!sameBytes(await za.files[n].async('arraybuffer'), await zb.files[n].async('arraybuffer'))) return false;
  }
  return true;
}

/**
 * 같은 이름에 내용까지 같은 파일이 이미 있으면(다시 시도) 새로 만들지 않고 그 파일을 쓴다.
 * 크기만 같고 내용이 다르거나(같은 양식의 다른 학생) 비교를 못 하면 '이름 1.hwp'처럼 따로 보관
 */
export async function uploadOnce(
  graph: Graph,
  driveId: string,
  path: string,
  data: ArrayBuffer
): Promise<{ item: IDriveItem; existed: boolean }> {
  try {
    return { item: await graph.upload(driveId, path, data, 'fail'), existed: false };
  } catch (e) {
    if (!isStatus(e, 409)) throw e;
    const same = async (p: string): Promise<IDriveItem | undefined | false> => {
      const cur = await graph.getItemByPath(driveId, p);
      if (!cur) return false; // 그 이름의 파일이 없음
      const office = OFFICE_RE.test(p);
      if ((cur.size !== data.byteLength && !office) || Math.max(cur.size || 0, data.byteLength) > SAME_CHECK_MAX) return undefined;
      try {
        const now = await graph.downloadItem(cur, driveId);
        return sameBytes(now, data) || (office && (await sameOffice(now, data))) ? cur : undefined;
      } catch {
        return undefined;
      }
    };
    const first = await same(path);
    if (first) return { item: first, existed: true };
    // 예전에 'rename'으로 저장된 '이름 1.hwp', '이름 2.hwp' …도 살펴본다(다시 시도할 때마다 쌓이지 않게)
    const dot = path.lastIndexOf('.');
    const slash = path.lastIndexOf('/');
    const hasExt = dot > slash + 1;
    const stem = hasExt ? path.slice(0, dot) : path;
    const ext = hasExt ? path.slice(dot) : '';
    for (let k = 1; k <= SIBLING_CHECK_MAX; k++) {
      const hit = await same(`${stem} ${k}${ext}`);
      if (hit === false) break;
      if (hit) return { item: hit, existed: true };
    }
    return { item: await graph.upload(driveId, path, data, 'rename'), existed: false };
  }
}

/** 담당 교사가 올린 원본 파일을 학년도 › 00. 원본 백업 › 활동명 › 일시 이름 › (원래 폴더 구조) 로 그대로 보관한다 */
export async function backupOriginals(
  o: Pick<IRunOptions, 'graph' | 'driveId' | 'rootFolder' | 'year' | 'activity' | 'me' | 'onLog'>,
  files: { path: string; data: () => Promise<ArrayBuffer> }[],
  onEach?: () => void,
  /** 백업 폴더 이름의 일시(다시 시도할 때 같은 값을 넘기면 같은 폴더에 이어서 보관) */
  stamp?: string
): Promise<{ saved: number; folderUrl?: string; errors: string[] }> {
  const base = `${o.rootFolder}/${yearFolderName(o.year)}/${BACKUP_FOLDER}/${sanitizeName(o.activity) || '활동'}/${stamp || nowStamp()} ${sanitizeName(shortName(o.me.displayName))}`;
  const out: { saved: number; folderUrl?: string; errors: string[] } = { saved: 0, errors: [] };
  try {
    const folder = await o.graph.ensureFolder(o.driveId, base);
    out.folderUrl = folder.webUrl;
  } catch (e) {
    out.errors.push(`백업 폴더를 만들지 못함: ${friendlyError(e)}`);
    o.onLog(`원본 백업 폴더를 만들지 못했습니다 (${friendlyError(e)})`, 'warn');
    return out;
  }
  for (const f of files) {
    const parts = f.path.split('/').map((x) => sanitizeName(x) || '_');
    const fileName = parts.pop() as string;
    const dir = parts.length ? `${base}/${parts.join('/')}` : base;
    try {
      // 폴더 부분은 그대로, 너무 길면 파일 이름만 줄인다
      const full = fitPath(dir, fileName);
      await uploadOnce(o.graph, o.driveId, full, await f.data());
      out.saved++;
    } catch (e) {
      out.errors.push(`${f.path}: ${friendlyError(e)}`);
      o.onLog(`원본 백업 실패: ${f.path} (${friendlyError(e)})`, 'warn');
    }
    if (onEach) onEach();
  }
  o.onLog(`원본 ${out.saved}개를 '${BACKUP_FOLDER}' 폴더에 보관했습니다`, out.errors.length ? 'warn' : 'ok');
  return out;
}

export async function runPlan(items: IPlanItem[], o: IRunOptions): Promise<IClassResult[]> {
  // '???'처럼 쓸 수 있는 글자가 없으면 반 폴더 바로 아래에 저장되므로 아예 시작하지 않는다
  if (!isUsableName(o.activity)) throw new Error(`활동명 '${o.activity}'에는 폴더 이름으로 쓸 수 있는 글자가 없습니다. 활동명을 바꿔 주세요.`);
  const activity = sanitizeName(o.activity);
  const groups = new Map<string, IPlanItem[]>();
  items.forEach((i) => {
    if (!i.grade || !i.cls) return;
    const k = classKey(i.grade, i.cls);
    groups.set(k, [...(groups.get(k) || []), i]);
  });
  // 미제출 학생: 이번에 파일이 있는 학생은 빼고, 반마다 모은다(파일이 없는 반도 기록한다)
  // 그 반에 올라가는 파일의 그 반 학생만 '냄'으로 센다(다른 반 학생이 섞인 파일 때문에 그 학생 반의 미제출에서 빠지지 않게)
  const submitted = new Set<string>();
  items.forEach((i) => i.grade && i.cls && i.students.forEach((s) => sameClass(s, i.grade!, i.cls!) && submitted.add(toStudentId(s))));
  const missByClass = new Map<string, (IStudent | IStudentRef)[]>();
  const missSeen = new Set<string>();
  (o.missing || []).forEach((s) => {
    const id = toStudentId(s);
    if (submitted.has(id) || missSeen.has(id)) return;
    missSeen.add(id);
    const k = classKey(s.grade, s.cls);
    missByClass.set(k, [...(missByClass.get(k) || []), s]);
    if (!groups.has(k)) groups.set(k, []);
  });

  const results: IClassResult[] = [];
  const total = items.filter((i) => i.grade && i.cls).length;
  let done = 0;
  const tick = (n = 1): void => {
    done += n;
    if (o.onProgress) o.onProgress(Math.min(done, total), total);
  };
  if (o.onProgress) o.onProgress(0, total);

  for (const [gkey, group] of Array.from(groups.entries())) {
    const [grade, cls] = gkey.split('-').map(Number);
    const missList = missByClass.get(gkey) || [];
    const res: IClassResult = { grade, cls, uploaded: 0, students: [], notified: false, errors: [] };
    results.push(res);
    const label = `${grade}학년 ${cls}반`;
    const hr = o.homerooms.find((h) => h.grade === grade && h.cls === cls);
    if (!hr) {
      res.errors.push('담임 명단에 없는 반');
      o.onLog(`${label}: 담임 명단에 없는 반이라 건너뜁니다.`, 'error');
      tick(group.length);
      continue;
    }
    res.teacher = hr.teacherName;
    const code = toClassCode(grade, cls);
    let classPath = '';
    let actPath = '';
    try {
      // 폴더 목록을 못 읽으면(일시 장애) 이 반만 실패로 두고 다른 반은 계속
      classPath = await classFolderPath(o.graph, o.driveId, o.rootFolder, o.year, hr);
      actPath = `${classPath}/${activity}`;
      if (group.length) {
        const folder = await o.graph.ensureFolder(o.driveId, actPath);
        // eslint-disable-next-line require-atomic-updates
        res.folderUrl = folder.webUrl;
      } else {
        // 보고서 파일 없이 미제출만 적는 반: 빈 활동 폴더는 만들지 않고 학년반 폴더(참여기록이 있는 곳)만 준비
        await o.graph.ensureFolder(o.driveId, classPath);
      }
    } catch (e) {
      res.errors.push(`폴더 만들기 실패: ${friendlyError(e)}`);
      o.onLog(`${label}: 폴더를 만들지 못했습니다 (${friendlyError(e)})`, 'error');
      tick(group.length);
      continue;
    }

    const logRows: (string | number)[][] = [];
    const when = nowText();
    const usedPaths = new Set<string>();
    const nameCount = new Map<string, number>();
    group.forEach((g) => nameCount.set(g.fileName.toLowerCase(), (nameCount.get(g.fileName.toLowerCase()) || 0) + 1));
    for (const item of group) {
      try {
        // 한 반에 같은 이름 파일이 여럿이면(학생마다 '보고서.hwp') 모두 학번을 붙여 따로 보관한다.
        // 이름이 늘 같게 정해지므로 다시 올려도 '이름 1', '이름 2'처럼 쌓이지 않는다
        const sid = item.students[0] ? toStudentId(item.students[0]) : '';
        const dupName = (nameCount.get(item.fileName.toLowerCase()) || 0) > 1;
        // 파일 이름에 학번·이름이 없으면 늘 학번을 붙인다(U-11: 함께 올린 파일에 따라 이름이 달라져 다시 올릴 때 같은 파일이 두 번 생기지 않게)
        const sname = item.students[0] ? String((item.students[0] as IStudent).name || '').trim() : '';
        // 엑셀에서 나눈 반 파일은 이름에 반이 들어 있고 학생 한 명의 것이 아니므로 붙이지 않는다
        const named = item.reason === 'excel' || (!!sid && (item.fileName.indexOf(sid) >= 0 || (!!sname && item.fileName.normalize('NFC').indexOf(sname.normalize('NFC')) >= 0)));
        let path = fitPath(actPath, item.fileName, MAX_PATH, sid && (dupName || !named) ? `_${sid}` : '');
        for (let k = 2; usedPaths.has(path.toLowerCase()); k++) {
          if (k > 200) throw new Error('같은 이름의 파일이 너무 많습니다. 파일 이름을 바꿔 다시 올려 주세요.');
          path = fitPath(actPath, item.fileName, MAX_PATH, `_${sid ? `${sid}_` : ''}${k}`);
        }
        usedPaths.add(path.toLowerCase());
        const { item: up, existed } = await uploadOnce(o.graph, o.driveId, path, item.load ? await item.load() : item.data);
        if (existed) {
          // 다시 시도: 파일은 이미 있으니 다시 만들지 않는다. 참여기록에 빠진 줄과 담임 알림은 다시 채운다
          res.already = (res.already || 0) + 1;
          o.onLog(`${label}: ${up.name} 은(는) 이미 저장돼 있어 파일은 그대로 둠`, 'info');
        } else {
          res.uploaded++;
          o.onLog(`${label}: ${up.name} 저장`, 'ok');
        }
        // 이 반 학생만 적는다(다른 반으로 옮긴 항목에 원래 반 학생이 남아 있어도 새 반 기록·알림에 들어가지 않게, U-1)
        const own = item.students.filter((s) => sameClass(s, grade, cls));
        if (own.length < item.students.length) o.onLog(`${label}: ${item.fileName} 의 다른 반 학생 ${item.students.length - own.length}명은 이 반 기록에 적지 않음`, 'warn');
        const studs = own.length ? own : [undefined];
        const seen = new Set<string>();
        studs.forEach((s) => {
          const id = s ? toStudentId(s) : '';
          if (s && seen.has(id)) return;
          seen.add(id);
          if (s) {
            res.students.push(studentLabel(s));
            res.files = res.files || {};
            res.files[id] = [...(res.files[id] || []), up.name];
          }
          logRows.push([
            id,
            s ? (s as IStudent).name || '' : '(학생 미확인)',
            o.activity,
            when,
            shortName(o.me.displayName),
            up.name,
            up.webUrl,
            (o.meta?.description || '').trim(),
            (o.meta?.areas || []).join(', '),
            (o.meta?.remark || '').trim(),
            STATUS_SUBMITTED
          ]);
        });
      } catch (e) {
        res.errors.push(`${item.fileName}: ${friendlyError(e)}`);
        o.onLog(`${label}: ${item.fileName} 저장 실패 (${friendlyError(e)})`, 'error');
      }
      tick();
    }
    res.students = Array.from(new Set(res.students)).sort();

    // 활동은 했지만 보고서를 내지 않은 학생: 파일 칸을 비우고 '미제출(활동 참여)'로 한 줄씩
    if (missList.length) {
      missList.forEach((s) => logRows.push(missingRow(o, s, when)));
    }

    if (logRows.length) {
      try {
        const r = await appendLog(o, classPath, code, logRows);
        const added = r.added.length;
        // eslint-disable-next-line require-atomic-updates
        res.logAdded = added;
        // 알림에는 이번에 실제로 미제출로 적힌 학생만
        const missIds = new Set(r.added.filter((x) => x[ST] === STATUS_NOT_SUBMITTED).map((x) => String(x[0])));
        const newMissing = missList.filter((s) => missIds.has(toStudentId(s))).map(studentLabel).sort();
        // eslint-disable-next-line require-atomic-updates
        if (newMissing.length) res.missing = newMissing;
        const skip = { already: r.alreadySubmitted, canceled: r.canceled, marked: r.alreadyMarked };
        if (skip.already.length || skip.canceled.length || skip.marked.length) {
          // eslint-disable-next-line require-atomic-updates
          res.missingSkip = {
            already: missLabels(missList, skip.already),
            canceled: missLabels(missList, skip.canceled),
            marked: missLabels(missList, skip.marked)
          };
          if (skip.already.length) o.onLog(`${label}: ${skip.already.join(', ')} 은(는) 이미 이 활동의 보고서를 내서 미제출로 적지 않음`, 'info');
          if (skip.canceled.length) o.onLog(`${label}: ${skip.canceled.join(', ')} 은(는) 미제출 표시가 취소된 적이 있어 다시 적지 않음`, 'info');
          if (skip.marked.length) o.onLog(`${label}: ${skip.marked.join(', ')} 은(는) 이미 미제출로 적혀 있음`, 'info');
        }
        if (r.lateFixed) o.onLog(`${label}: 예전에 미제출이던 ${r.lateFixed}명을 '나중에 제출함'으로 고침`, 'ok');
        o.onLog(added ? `${label}: 참여기록 ${added}줄 추가` : `${label}: 참여기록은 이미 모두 있음`, 'ok');
      } catch (e) {
        res.errors.push(
          `참여기록 실패: ${friendlyError(e)}${missList.length ? ` (미제출 ${missList.length}명도 적지 못함, 다시 저장해 주세요)` : ''}`
        );
        o.onLog(`${label}: 참여기록에 쓰지 못했습니다 (${friendlyError(e)})`, 'warn');
      }
    }
  }
  return results;
}
