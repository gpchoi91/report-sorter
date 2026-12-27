import { IHomeroom, IStudent } from './classify';
import { IAppConfig, IAppData, fileLink, homonymDeniedClasses, isAdmin, myClasses } from './config';
import { IMyName, resolveMyName } from './names';
import { EnrollmentStore, isNoYearSheet } from './enrollment';
import { Graph, friendlyError } from './graph';
import { IClassStudent, IClubRow, IEnrollMove, IStudentDetail, applyEnrollment, isActive, mergeClassStudents, notEnrolled, rosterRecordYearOf, studentLines } from './myClass';
import { readClubs, readDetail, textWorkbook } from './myClassStore';
import { rosterYearFor, studentClubRoster } from './clubRoster';
import { COMMON_BLOCK, ITimetable } from './timetable';
import { sameStudentName } from './studentName';

/**
 * 수업·분반 조회 › 전체 재학생 정보 엑셀(1.74.0 사용자 요청).
 * 학교 명단(학생·MS 계정·센스쿨 계정·담임) + 반별 학생 상세(생년월일·전화) + 동아리 + 학적을 한 줄에 모으고, 수강 과목은 과목마다 열 하나(듣는 학생 0).
 * 학적변동(전출·자퇴 등)으로 빠진 학생, 들어올 예정인 학생은 넣지 않는다(우리 반 화면과 같은 규칙).
 * 담임이 적은 비고·상담 기록은 넣지 않는다(민감할 수 있음).
 */
/**
 * 앞쪽 고정 열. 그 뒤에 선택 과목이 과목(선생님)마다 한 열씩 붙는다(2026-12-21 사용자 요청: 필터로 과목별 학생 보기).
 * 예전에는 '선택 과목(선생님)' 한 칸에 학생이 듣는 과목을 모두 적었다.
 */
export const EXPORT_HEADERS = ['학번', '학년', '반', '번호', '이름', '담임', 'MS 계정', '센스쿨 계정', '생년월일', '학생 전화', '보호자 전화', '동아리', '동아리 지도 교사', '학적'];
export const EXPORT_WIDTHS = [8, 6, 6, 6, 10, 12, 28, 16, 13, 15, 15, 14, 16, 16];
/** 과목 열에서 그 과목을 듣는 학생 칸에 적는 표시(사용자 요청 그대로 '0') */
export const EXPORT_MARK = '0';
/** 과목 열 너비(머리글은 줄바꿈) */
export const EXPORT_SUBJECT_WIDTH = 13;

/** 과목 열 머리글: 과목(선생님), 선생님을 모르면 과목만 */
export function subjectLabel(subject: string, teacher: string): string {
  return teacher ? `${subject}(${teacher})` : subject;
}

export interface IExportInput {
  students: IStudent[];
  homerooms: IHomeroom[];
  /** 반('1-2') → 상세(없으면 undefined: 그 반 상세 파일이 없거나 못 읽음) */
  details: { [gc: string]: IStudentDetail[] | undefined };
  moves?: IEnrollMove[];
  clubs?: IClubRow[];
  tt?: ITimetable;
  today: string;
}

/**
 * 누가 어느 반까지 받을 수 있는지(C-1: 생년월일·전화가 들어 있어 조회 화면을 여는 모든 선생님에게 열지 않음).
 *  - all: 앱 관리자 → 전교생
 *  - classes: 담임 → 내 반만(두 반 담임이면 두 반)
 *  - none: 그 밖의 선생님 → 받지 못함(why: 화면에 보일 안내)
 */
export type ExportScope = { kind: 'all' } | { kind: 'classes'; classes: { grade: number; cls: number }[] } | { kind: 'none'; why: string; /** 담임 명단에 내 이름은 있는데 같은 이름 선생님이 있어 반을 정하지 못함 */ homonym?: boolean };

export const EXPORT_DENIED_MSG = '학생 정보 엑셀(생년월일·전화번호)은 개인정보라 앱 관리자는 전교생, 담임 선생님은 맡은 반만 받을 수 있습니다. 필요하면 관리자에게 부탁해 주세요.';
/** 같은 이름 때문에 담임 반을 정하지 못한 담임(R1U-9) */
export const EXPORT_HOMONYM_MSG = '담임 반을 정하지 못해 학생 정보 엑셀을 받을 수 없습니다(같은 이름 선생님이 있음). 관리자에게 담임 명단에 담임 메일을 적어 달라고 해 주세요.';

/** who = 권한 판정용 나(permissionWho). 담임 반은 우리 반 화면과 같은 규칙(myClasses: 이메일 우선, 같은 이름이면 정하지 않음) */
export function exportScope(cfg: IAppConfig, data: Pick<IAppData, 'me' | 'settings' | 'homerooms'>, who?: IMyName): ExportScope {
  if (isAdmin(cfg, data)) return { kind: 'all' };
  const mine = myClasses(data.homerooms || [], data.me, undefined, who);
  if (mine.length) return { kind: 'classes', classes: mine.map((h) => ({ grade: h.grade, cls: h.cls })) };
  const me = who || resolveMyName(data.me, [], data.homerooms || []);
  if (homonymDeniedClasses(data.homerooms || [], me).length) return { kind: 'none', why: EXPORT_HOMONYM_MSG, homonym: true };
  return { kind: 'none', why: EXPORT_DENIED_MSG };
}

/** 반 목록: 담임 명단 + 학생이 있는 반(겹침 없이, 학년·반 순) */
export function exportClasses(students: IStudent[], homerooms: IHomeroom[]): { grade: number; cls: number }[] {
  const seen: { [k: string]: boolean } = {};
  const out: { grade: number; cls: number }[] = [];
  const add = (grade: number, cls: number): void => {
    if (!(grade >= 1 && cls >= 1)) return;
    const k = `${grade}-${cls}`;
    if (seen[k]) return;
    seen[k] = true;
    out.push({ grade, cls });
  };
  homerooms.forEach((h) => add(h.grade, h.cls));
  students.forEach((s) => add(s.grade, s.cls));
  return out.sort((a, b) => a.grade - b.grade || a.cls - b.cls);
}

/** 그 반에서 엑셀에 넣는 학생(빠진 학생·들어올 예정인 학생은 뺌) */
function exportList(o: IExportInput, grade: number, cls: number): IClassStudent[] {
  return applyEnrollment(mergeClassStudents(o.students, o.details[`${grade}-${cls}`], grade, cls), o.moves, grade, cls, o.today).filter(isActive);
}

/** 수강 명단에서 (번호나 이름이 달라) 찾지 못해 선택 과목 칸이 비는 학생의 학번(R6B-1) */
export function exportNotEnrolled(o: IExportInput): string[] {
  const out: string[] = [];
  exportClasses(o.students, o.homerooms).forEach(({ grade, cls }) => exportList(o, grade, cls).forEach((s) => notEnrolled(o.tt, s) && out.push(s.id)));
  return out;
}

export function buildExportRows(o: IExportInput): string[][] {
  const clubs = o.clubs || [];
  const people: { base: string[]; subjects: string[] }[] = [];
  // 과목 열: 이번 파일에 든 학생이 듣는 과목만, 학년 → 과목 이름 → 선생님 순
  const cols: { [label: string]: { grade: number; subject: string; teacher: string } } = {};
  exportClasses(o.students, o.homerooms).forEach(({ grade, cls }) => {
    const hrs = o.homerooms.filter((h) => h.grade === grade && h.cls === cls).map((h) => h.teacherName).filter((n) => !!n);
    exportList(o, grade, cls).forEach((s) => {
      // 같은 학번의 동아리 줄은 이름까지 같을 때(번호를 이어 쓴 전입생에게 옛 학생 동아리가 붙지 않게)
      const myClubs = clubs.filter((c) => c.id === s.id && (!c.name || !s.name || sameStudentName(s, c.name)));
      // 수강도 학번과 이름이 모두 맞을 때만(번호가 바뀐 명단에서 다른 학생 과목이 찍히지 않게, R6B-1)
      const lines = studentLines(o.tt, s).filter((l) => l.kind === 'subject' && (!l.course || l.course.block !== COMMON_BLOCK));
      const subjects: string[] = [];
      lines.forEach((l) => {
        const label = subjectLabel(l.subject, l.teacher);
        if (!label || subjects.indexOf(label) >= 0) return;
        subjects.push(label);
        const g = l.course ? l.course.grade : grade;
        const cur = cols[label];
        if (!cur || g < cur.grade) cols[label] = { grade: g, subject: l.subject, teacher: l.teacher };
      });
      const change = s.joined ? `${s.joined.kind}${s.joined.date ? ` ${s.joined.date}` : ''}` : s.leaving ? `${s.leaving.kind} 예정${s.leaving.date ? ` ${s.leaving.date}` : ''}` : '';
      people.push({
        base: [
          s.id,
          String(grade),
          String(cls),
          String(s.num),
          s.name,
          hrs.join(', '),
          s.email || '',
          s.senAccount || '',
          s.birth || '',
          s.phone || '',
          s.parentPhone || '',
          myClubs.map((c) => c.club).join(', '),
          myClubs.map((c) => c.teachers.map((t) => t.name).join(', ')).filter((x) => !!x).join(' / '),
          change
        ],
        subjects
      });
    });
  });
  const ko = (a: string, b: string): number => a.localeCompare(b, 'ko', { numeric: true });
  const labels = Object.keys(cols).sort((a, b) => cols[a].grade - cols[b].grade || ko(cols[a].subject, cols[b].subject) || ko(cols[a].teacher, cols[b].teacher) || ko(a, b));
  const rows: string[][] = [EXPORT_HEADERS.concat(labels)];
  people.forEach((p) => rows.push(p.base.concat(labels.map((l) => (p.subjects.indexOf(l) >= 0 ? EXPORT_MARK : '')))));
  return rows;
}

export interface IExportResult {
  buf: ArrayBuffer;
  name: string;
  count: number;
  /** 화면에 보일 안내(상세가 없는 반, 학적변동을 못 읽음 등) */
  notes: string[];
}

/** 모든 반 상세·동아리·학적변동을 읽어 엑셀로 만든다 */
export async function buildStudentExport(graph: Graph, config: IAppConfig, data: IAppData, now: Date = new Date(), scope?: ExportScope): Promise<IExportResult> {
  // 받을 수 있는 반만(scope를 안 주면 지금 사용자로 정함: 관리자 전교생, 담임 내 반, 그 밖은 막음)
  const sc = scope || exportScope(config, data);
  if (sc.kind === 'none') throw new Error(sc.why);
  const ry = rosterYearFor(data, now);
  // 우리 반과 같은 학년도: 3월에 명단을 바꾸기 전이면 지난 학년도 파일(R2H-4)
  const year = rosterRecordYearOf(ry);
  const notes: string[] = [];
  const inScope = (g: number, c: number): boolean => sc.kind === 'all' || sc.classes.some((x) => x.grade === g && x.cls === c);
  const students = data.students.filter((s) => inScope(s.grade, s.cls));
  const homerooms = data.homerooms.filter((h) => inScope(h.grade, h.cls));
  const classes = exportClasses(students, homerooms);
  if (!classes.length) throw new Error(data.rosterError ? `학생 명단을 읽지 못했습니다. ${data.rosterError}` : '학생 명단이 비어 있습니다.');
  const details: { [gc: string]: IStudentDetail[] | undefined } = {};
  const noDetail: string[] = [];
  const denied: string[] = [];
  let i = 0;
  const worker = async (): Promise<void> => {
    while (i < classes.length) {
      const c = classes[i++];
      const k = `${c.grade}-${c.cls}`;
      try {
        const d = await readDetail(graph, data.settingsLoc, year, c.grade, c.cls);
        if (d.state === 'ok') details[k] = d.students;
        else if (d.state === 'denied') denied.push(k);
        else noDetail.push(k);
      } catch {
        denied.push(k);
      }
    }
  };
  await Promise.all([worker(), worker(), worker(), worker()]);
  const sortK = (a: string, b: string): number => a.localeCompare(b, 'ko', { numeric: true });
  if (noDetail.length) notes.push(`학생 상세 정보 파일이 없는 반(생년월일·전화 빈칸): ${noDetail.sort(sortK).join(', ')}`);
  if (denied.length) notes.push(`학생 상세 정보를 읽지 못한 반(생년월일·전화 빈칸): ${denied.sort(sortK).join(', ')}`);

  let clubs: IClubRow[] | undefined;
  try {
    const r = await readClubs(graph, data.settingsLoc, year, studentClubRoster(graph, config, data, now), { applyPending: 'try' });
    clubs = r ? r.list : [];
    if (!r) notes.push('학생 동아리 편성이 아직 없어 동아리 칸은 비어 있습니다.');
  } catch (e) {
    notes.push(`동아리 목록·편성을 읽지 못했습니다(동아리 칸 빈칸). ${friendlyError(e)}`);
  }

  let moves: IEnrollMove[] | undefined;
  const link = fileLink(config, data.settings, 'enroll');
  if (link && !ry.stale) {
    try {
      const b = await new EnrollmentStore(graph, link).load(undefined, { year });
      moves = b.rows.map((r) => ({ kind: r.kind, id: r.id, name: r.name, outDate: r.outDate, inDate: r.inDate }));
    } catch (e) {
      notes.push(isNoYearSheet(e) ? `학적변동 엑셀에 ${year}학년도 시트가 없어 전입·전출은 반영하지 않았습니다.` : `학적변동 엑셀을 읽지 못해 전입·전출은 반영하지 않았습니다. ${friendlyError(e)}`);
    }
  } else if (ry.stale) {
    notes.push('학교 명단이 아직 지난 학년도라 전입·전출은 반영하지 않았습니다.');
  }
  if (!data.timetable) notes.push('수업 정보를 읽지 못해 선택 과목 열은 넣지 못했습니다.');

  const pad = (n: number): string => String(n).padStart(2, '0');
  const today = `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}`;
  const input: IExportInput = { students, homerooms, details, moves, clubs, tt: data.timetable, today };
  const rows = buildExportRows(input);
  const missed = exportNotEnrolled(input);
  if (missed.length) notes.push(`수강 명단에서 (번호나 이름이 달라) 찾지 못한 학생 ${missed.length}명은 선택 과목 칸이 비어 있습니다: ${missed.slice(0, 10).join(', ')}${missed.length > 10 ? ' 외' : ''}`);
  const what = sc.kind === 'all' ? '재학생' : sc.classes.map((c) => `${c.grade}학년 ${c.cls}반`).join('·');
  const help = [
    ['안내'],
    [`${year}학년도 ${what} 정보 · ${today} 기준 · ${rows.length - 1}명`],
    ['학적변동 엑셀의 전출·자퇴·휴학 등으로 빠진 학생은 넣지 않았고, 전입생은 넣었습니다.'],
    ['선택 과목은 과목(선생님)마다 한 열씩 두고, 그 과목을 듣는 학생 칸에 0을 적었습니다. 머리글의 필터 단추에서 0만 고르면 그 과목 학생만 보입니다.'],
    ['반 전체가 함께 듣는 공통 과목은 빼고 이동 수업만 넣었습니다.'],
    ['이 파일에는 학생 개인정보(생년월일·전화번호)가 들어 있습니다. 쓰고 나면 지우고, 메신저·메일로 주고받거나 출력해 두지 않습니다.'],
    ...notes.map((n) => [n])
  ];
  const buf = await textWorkbook([
    { name: '재학생', rows, widths: EXPORT_WIDTHS.concat(rows[0].slice(EXPORT_WIDTHS.length).map(() => EXPORT_SUBJECT_WIDTH)), filter: true, freezeCols: 5, wrapHeader: true, centerFrom: EXPORT_HEADERS.length },
    { name: '안내', rows: help, widths: [110] }
  ]);
  const fileWhat = sc.kind === 'all' ? '재학생' : sc.classes.map((c) => `${c.grade}-${c.cls}`).join(',') + '반 학생';
  return { buf, name: `${year}학년도 ${fileWhat} 정보(${today}).xlsx`, count: rows.length - 1, notes };
}
