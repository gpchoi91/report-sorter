import { Graph, isStatus } from './graph';
import {
  IHomeroom,
  IStudent,
  IStudentRef,
  IClassifyResult,
  classFolderName,
  classKey,
  classifyPath,
  sanitizeName,
  shortName,
  toClassCode,
  toStudentId,
  yearFolderName
} from './classify';
import { IInputFile, expandZip, isJunk } from './zip';
import {
  IWorkbookAnalysis,
  LOG_TABLE,
  analyzeSheet,
  analyzeWorkbook,
  createLogWorkbook,
  loadWorkbook,
  splitWorkbook
} from './excelSplit';

export interface IPlanItem {
  id: string;
  /** 원래 어디서 왔는지(zip 경로, 엑셀 원본 이름 등) */
  source: string;
  fileName: string;
  data: ArrayBuffer;
  grade?: number;
  cls?: number;
  students: (IStudent | IStudentRef)[];
  reason: IClassifyResult['reason'] | 'excel';
  /** 엑셀 분리로 생긴 항목이면 원본 엑셀 키 */
  excelKey?: string;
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
}

const EXCEL_RE = /\.(xlsx|xlsm|xls)$/i;
let seq = 0;
const newId = (): string => `i${++seq}`;

function fromClassify(f: IInputFile, roster: IStudent[]): IPlanItem {
  const c = classifyPath(f.path, roster);
  return {
    id: newId(),
    source: f.fromZip ? `${f.fromZip} › ${f.path}` : f.path,
    fileName: sanitizeName(f.name) || 'file',
    data: f.data,
    grade: c.grade,
    cls: c.cls,
    students: c.student ? [c.student] : [],
    reason: c.reason
  };
}

async function excelItems(src: IExcelSource): Promise<IPlanItem[]> {
  const parts = await splitWorkbook(src.fileName, src.data, src.analysis, toClassCode);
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

/** 선택한 파일들로 분류 계획을 만든다 */
export async function buildPlan(files: File[], roster: IStudent[], onStatus?: (s: string) => void): Promise<IPlan> {
  const inputs: IInputFile[] = [];
  for (const f of files) {
    // 폴더째 올리면 폴더 안 경로가 붙어 있다("1학년 4반/홍길동.hwp") → 반 찾기에 함께 쓴다
    const path =
      (f as File & { relPath?: string }).relPath || (f as File & { webkitRelativePath?: string }).webkitRelativePath || f.name;
    if (isJunk(path)) continue;
    onStatus?.(`읽는 중: ${path}`);
    const data = await f.arrayBuffer();
    if (/\.zip$/i.test(f.name)) {
      const inner = await expandZip(f.name, data);
      const dir = path.indexOf('/') >= 0 ? path.slice(0, path.lastIndexOf('/') + 1) : '';
      inputs.push(...inner.map((x) => ({ ...x, path: dir + x.path })));
    } else inputs.push({ path, name: f.name, data });
  }

  const plan: IPlan = { items: [], excels: [] };
  for (const f of inputs) {
    const byName = classifyPath(f.path, roster);
    // 파일 이름에 학생이 드러난 엑셀은 그 학생 한 명의 보고서로 본다
    if (EXCEL_RE.test(f.name) && byName.reason !== 'id' && byName.reason !== 'name') {
      onStatus?.(`엑셀 분석 중: ${f.name}`);
      try {
        const analysis = await analyzeWorkbook(f.name, f.data, roster);
        const src: IExcelSource = { key: newId(), fileName: f.name, data: f.data, analysis };
        const parts = await excelItems(src);
        if (parts.length > 0) {
          plan.excels.push(src);
          plan.items.push(...parts);
          continue;
        }
        plan.excels.push(src);
      } catch (e) {
        console.warn('엑셀 분석 실패', f.name, e);
      }
    }
    plan.items.push(fromClassify(f, roster));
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
  const sheets = src.analysis.sheets.map((s) => (s.name === sheetName ? analyzeSheet(ws, roster, col) : s));
  const newSrc: IExcelSource = { ...src, analysis: { ...src.analysis, sheets } };
  const parts = await excelItems(newSrc);
  // 이 엑셀에서 나온 기존 항목과, 분리 실패로 통째로 들어간 원본 항목을 교체
  const rest = plan.items.filter((i) => i.excelKey !== excelKey && !(i.source === src.fileName && i.reason !== 'excel'));
  return {
    excels: plan.excels.map((e) => (e.key === excelKey ? newSrc : e)),
    items: parts.length ? [...rest, ...parts] : plan.items
  };
}

// ---------------- 저장·기록·알림 ----------------

export interface IRunOptions {
  graph: Graph;
  driveId: string;
  rootFolder: string;
  year: number;
  activity: string;
  homerooms: IHomeroom[];
  me: { id: string; displayName: string; mail?: string; userPrincipalName: string };
  notify: boolean;
  /** 채팅에 덧붙일 교사 메모(선택) */
  note?: string;
  /** 채팅에 넣을 앱 바로가기 주소(선택) */
  appLink?: string;
  onLog: (line: string, level?: 'info' | 'ok' | 'warn' | 'error') => void;
  /** 파일 하나를 처리할 때마다 (처리한 수, 전체 수) */
  onProgress?: (done: number, total: number) => void;
}

export interface IClassResult {
  grade: number;
  cls: number;
  teacher?: string;
  folderUrl?: string;
  uploaded: number;
  students: string[];
  notified: boolean | 'self';
  errors: string[];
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

export interface IChatInfo {
  activity: string;
  classLabel: string;
  uploader: string;
  fileCount: number;
  students: string[];
  folderUrl?: string;
  note?: string;
  appLink?: string;
}

/** 담임에게 보낼 채팅 본문(HTML). 미리보기에서도 같은 함수를 쓴다 */
export function buildChatHtml(c: IChatInfo): string {
  const names = c.students.length ? c.students.map(esc).join(', ') : '(파일 이름에서 학생을 확인하지 못함)';
  const note = (c.note || '').trim();
  return (
    `<p>📄 <b>[${esc(c.activity)}]</b> 보고서가 ${esc(c.classLabel)}에 제출되었습니다.</p>` +
    `<p>담당: ${esc(shortName(c.uploader))} 선생님 · 파일 ${c.fileCount}개 · 학생 ${c.students.length}명</p>` +
    `<p>${names}</p>` +
    (note ? `<p>💬 ${esc(note).replace(/\n/g, '<br>')}</p>` : '') +
    (c.folderUrl ? `<p><a href="${esc(c.folderUrl)}">보고서 폴더 열기</a></p>` : '') +
    (c.appLink
      ? `<p>👉 <a href="${esc(c.appLink)}">학생보고서 앱 열기</a>에서 우리 반 보고서를 zip으로 내려받을 수 있습니다.</p>`
      : `<p style="color:#666">학생보고서 앱에서 zip으로 내려받을 수 있습니다.</p>`)
  );
}

/** 참여기록 파일이 없으면 이번 행들로 새로 만들고, 있으면 표에 행을 추가한다 */
async function appendLog(o: IRunOptions, classPath: string, code: string, rows: (string | number)[][]): Promise<void> {
  const path = `${classPath}/${code} 참여기록.xlsx`;
  let existing = await o.graph.getItemByPath(o.driveId, path);
  if (!existing) {
    const buf = await createLogWorkbook(`${code} 참여기록`, rows);
    try {
      await o.graph.upload(o.driveId, path, buf, 'fail');
      return;
    } catch (e) {
      if (!isStatus(e, 409)) throw e;
      existing = await o.graph.getItemByPath(o.driveId, path); // 다른 교사가 동시에 만든 경우
      if (!existing) throw e;
    }
  }
  await o.graph.addTableRows(o.driveId, existing.id, LOG_TABLE, rows);
}

export async function runPlan(items: IPlanItem[], o: IRunOptions): Promise<IClassResult[]> {
  const activity = sanitizeName(o.activity);
  const groups = new Map<string, IPlanItem[]>();
  items.forEach((i) => {
    if (!i.grade || !i.cls) return;
    const k = classKey(i.grade, i.cls);
    groups.set(k, [...(groups.get(k) || []), i]);
  });

  const results: IClassResult[] = [];
  const total = items.filter((i) => i.grade && i.cls).length;
  let done = 0;
  const tick = (n = 1): void => {
    done += n;
    if (o.onProgress) o.onProgress(Math.min(done, total), total);
  };
  if (o.onProgress) o.onProgress(0, total);
  const myMail = (o.me.mail || o.me.userPrincipalName || '').toLowerCase();

  for (const group of Array.from(groups.values())) {
    const { grade, cls } = group[0] as { grade: number; cls: number };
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
    const classPath = `${o.rootFolder}/${yearFolderName(o.year)}/${classFolderName(hr)}`;
    const actPath = `${classPath}/${activity}`;

    try {
      const folder = await o.graph.ensureFolder(o.driveId, actPath);
      // eslint-disable-next-line require-atomic-updates
      res.folderUrl = folder.webUrl;
    } catch (e) {
      res.errors.push(`폴더 만들기 실패: ${(e as Error).message}`);
      o.onLog(`${label}: 폴더를 만들지 못했습니다 (${(e as Error).message})`, 'error');
      tick(group.length);
      continue;
    }

    const logRows: (string | number)[][] = [];
    const when = nowText();
    for (const item of group) {
      try {
        const up = await o.graph.upload(o.driveId, `${actPath}/${item.fileName}`, item.data, 'rename');
        res.uploaded++;
        o.onLog(`${label}: ${up.name} 저장`, 'ok');
        const studs = item.students.length ? item.students : [undefined];
        const seen = new Set<string>();
        studs.forEach((s) => {
          const id = s ? toStudentId(s) : '';
          if (s && seen.has(id)) return;
          seen.add(id);
          if (s) res.students.push(studentLabel(s));
          logRows.push([
            id,
            s ? (s as IStudent).name || '' : '(학생 미확인)',
            o.activity,
            when,
            shortName(o.me.displayName),
            up.name,
            up.webUrl
          ]);
        });
      } catch (e) {
        res.errors.push(`${item.fileName}: ${(e as Error).message}`);
        o.onLog(`${label}: ${item.fileName} 저장 실패 (${(e as Error).message})`, 'error');
      }
      tick();
    }
    res.students = Array.from(new Set(res.students)).sort();

    if (logRows.length) {
      try {
        await appendLog(o, classPath, code, logRows);
        o.onLog(`${label}: 참여기록 ${logRows.length}줄 추가`, 'ok');
      } catch (e) {
        res.errors.push(`참여기록 실패: ${(e as Error).message}`);
        o.onLog(`${label}: 참여기록에 쓰지 못했습니다 (${(e as Error).message})`, 'warn');
      }
    }

    if (o.notify && res.uploaded > 0) {
      if (hr.teacherEmail && hr.teacherEmail.toLowerCase() === myMail) {
        res.notified = 'self';
      } else {
        try {
          const user = await o.graph.findUser(hr.teacherEmail, hr.teacherName);
          if (!user) throw new Error('담임 계정을 찾지 못함');
          const html = buildChatHtml({
            activity: o.activity,
            classLabel: label,
            uploader: o.me.displayName,
            fileCount: res.uploaded,
            students: res.students,
            folderUrl: res.folderUrl,
            note: o.note,
            appLink: o.appLink
          });
          await o.graph.sendOneOnOne(o.me.id, user.id, html);
          // eslint-disable-next-line require-atomic-updates
          res.notified = true;
          o.onLog(`${label}: ${hr.teacherName} 선생님께 채팅 알림 보냄`, 'ok');
        } catch (e) {
          res.errors.push(`알림 실패: ${(e as Error).message}`);
          o.onLog(`${label}: 채팅 알림 실패 (${(e as Error).message})`, 'warn');
        }
      }
    }
  }
  return results;
}
