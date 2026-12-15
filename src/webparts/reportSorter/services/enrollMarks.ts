import { Graph } from './graph';
import { IStoreLocation, readJson, updateJson } from './store';
import { CENTER_FOLDER } from './centerFolder';
import { isStudentUpn } from './studentAccounts';

/**
 * 학적변동 계정 '이미 처리함' 표시(1.90.0, 사용자 요청): Microsoft 365 관리 센터에서 직접 처리했거나
 * 해당이 없는 학적변동 줄을 표시해 할 일(처음 화면 칸 포함)에서 뺀다. 열쇠는 enrollAccounts.markKey.
 * 관리자·담당자만 편집하는 '관리자 기록' 폴더에 둔다.
 */
export const ENROLL_MARK_FILE = `${CENTER_FOLDER}/학적변동 계정 처리 표시.json`;

export interface IEnrollMark {
  by: string;
  at: string;
  note?: string;
  /** 앱이 채운 주소와 다르게 만든 계정 주소(나중 전출 때 이 계정을 막도록) */
  upn?: string;
}
export interface IEnrollMarks {
  marks: { [key: string]: IEnrollMark };
  /**
   * 학적변동(전출·자퇴) 계정의 로그인을 막은 때(user id → ISO). 관리센터 기록은 최근 것만 남아 잘려 나가므로
   * 막은 날을 여기에 따로 남긴다: 기록에서 찾은 막은 날, 기록이 없으면 앱이 막힌 계정을 처음 본 때.
   * 30일 삭제 기다림을 이 날부터 센다(모르는 날을 전출일처럼 앞당겨 세지 않게)
   */
  blocked?: { [userId: string]: string };
  /** 관리자가 직접 확인해 넣은 막은 날(user id → 넣은 분·때). 이 날은 '처음 본 날'이 아니라 확인한 날이다 */
  blockedManual?: { [userId: string]: IBlockedManual };
}

/** 사람이 직접 확인해 넣은 막은 날(누가·언제 넣었는지) */
export interface IBlockedManual {
  by: string;
  at: string;
}

/**
 * 표시 파일 정리(읽을 때). '다른 주소로 만든 계정(upn)'은 파일에 그대로 둔다: 학생 계정 모양이 아닌 주소도 지우지 않고
 * (표준 모양과 다르게 만든 학생 계정일 수 있음) aliasesOf가 할 일에 쓰지 않고, ignoredAliases로 관리자에게 보여 준다.
 * 모양이 잘못된 칸(글자가 아닌 upn, 날짜가 아닌 막은 날)만 버린다.
 */
export function cleanEnrollMarks(v: unknown): IEnrollMarks {
  const raw = v && typeof v === 'object' && (v as IEnrollMarks).marks && typeof (v as IEnrollMarks).marks === 'object' && !Array.isArray((v as IEnrollMarks).marks) ? (v as IEnrollMarks).marks : {};
  const marks: IEnrollMarks['marks'] = {};
  Object.keys(raw).forEach((k) => {
    const m = raw[k];
    if (!m || typeof m !== 'object') return;
    if (m.upn !== undefined && typeof m.upn !== 'string') {
      const rest: IEnrollMark = { ...m };
      delete rest.upn;
      marks[k] = rest;
    } else marks[k] = m;
  });
  const out: IEnrollMarks = { marks };
  const rawBlocked = v && typeof v === 'object' ? (v as IEnrollMarks).blocked : undefined;
  const blocked: { [userId: string]: string } = {};
  if (rawBlocked && typeof rawBlocked === 'object' && !Array.isArray(rawBlocked))
    Object.keys(rawBlocked).forEach((id) => {
      const at = rawBlocked[id];
      if (typeof at === 'string' && !isNaN(Date.parse(at))) blocked[id] = at;
    });
  if (Object.keys(blocked).length) out.blocked = blocked;
  const rawManual = v && typeof v === 'object' ? (v as IEnrollMarks).blockedManual : undefined;
  const manual: { [userId: string]: IBlockedManual } = {};
  if (rawManual && typeof rawManual === 'object' && !Array.isArray(rawManual))
    Object.keys(rawManual).forEach((id) => {
      const m = rawManual[id];
      if (m && typeof m === 'object' && typeof m.by === 'string' && typeof m.at === 'string' && blocked[id]) manual[id] = { by: m.by, at: m.at };
    });
  if (Object.keys(manual).length) out.blockedManual = manual;
  return out;
}

/** 할 일에 쓰지 않는 '다른 주소로 만든 계정' 별칭(학생 계정 모양이 아님): 관리자가 직접 확인하게 목록으로 보여 준다 */
export function ignoredAliases(marks: IEnrollMarks['marks'] | undefined, isStudent: (upn: string) => boolean = isStudentUpn): { key: string; upn: string; by: string; at: string }[] {
  const out: { key: string; upn: string; by: string; at: string }[] = [];
  Object.keys(marks || {}).forEach((k) => {
    const m = marks![k];
    if (m && typeof m.upn === 'string' && m.upn && !isStudent(m.upn)) out.push({ key: k, upn: m.upn, by: m.by, at: m.at });
  });
  return out;
}

export async function loadEnrollMarks(graph: Graph, loc: IStoreLocation): Promise<IEnrollMarks> {
  return cleanEnrollMarks(await readJson<IEnrollMarks>(graph, loc, ENROLL_MARK_FILE));
}

/** 표시 파일을 판(ETag)을 보고 바꾼다: 그사이 다른 분이 저장했으면 다시 읽어 change를 다시 적용(서로 덮지 않음) */
async function changeMarks(graph: Graph, loc: IStoreLocation, change: (cur: IEnrollMarks) => IEnrollMarks | undefined): Promise<IEnrollMarks> {
  // 읽은 그대로의 파일(cleanEnrollMarks가 버리는 칸까지)에 바꾼 칸만 얹는다: 모르는 칸은 지우지 않는다
  const out = await updateJson<IEnrollMarks>(graph, loc, ENROLL_MARK_FILE, (raw) => {
    const next = change(cleanEnrollMarks(raw));
    return next ? { ...((raw && typeof raw === 'object' ? raw : {}) as IEnrollMarks), ...next } : undefined;
  });
  return cleanEnrollMarks(out);
}

/** 표시하기(mark 있음)·지우기(mark 없음). 판을 보고 저장해 다른 분의 표시·막은 날을 지우지 않는다 */
export async function setEnrollMark(graph: Graph, loc: IStoreLocation, key: string, mark: IEnrollMark | undefined): Promise<IEnrollMarks> {
  if (mark && mark.upn !== undefined && !isStudentUpn(mark.upn)) throw new Error(`'${mark.upn}'은(는) 학생 계정 주소 모양이 아니라 표시에 적지 않았습니다.`);
  return changeMarks(graph, loc, (cur) => {
    const marks = { ...cur.marks };
    if (mark) marks[key] = mark;
    else if (marks[key] === undefined) return undefined;
    else delete marks[key];
    // 막은 날(blocked) 등 다른 칸은 그대로 둔다
    return { ...cur, marks };
  });
}

/**
 * 막은 날 남기기·지우기: 판을 보고 저장하며, 없는 것만 더하고(먼저 남긴 날을 앞당기거나 늦추지 않음), remove는 지운다.
 * keepOnly를 주면 그 목록에 없는 사용자(지워진 계정)의 막은 날도 지운다. 바뀐 것이 없으면 쓰지 않는다
 */
export async function updateBlockedSeen(
  graph: Graph,
  loc: IStoreLocation,
  add: { [userId: string]: string },
  remove: string[],
  keepOnly?: string[]
): Promise<IEnrollMarks> {
  return changeMarks(graph, loc, (cur) => applyBlockedChanges(cur, add, remove, keepOnly));
}

/** updateBlockedSeen의 계산(시험용으로 따로): 바뀐 것이 없으면 undefined */
export function applyBlockedChanges(cur: IEnrollMarks, add: { [userId: string]: string }, remove: string[], keepOnly?: string[]): IEnrollMarks | undefined {
  const blocked = { ...(cur.blocked || {}) };
  const manual = { ...(cur.blockedManual || {}) };
  let changed = false;
  const drop = (id: string): void => {
    if (blocked[id] === undefined) return;
    delete blocked[id];
    delete manual[id];
    changed = true;
  };
  remove.forEach(drop);
  if (keepOnly) {
    const keep: { [id: string]: boolean } = {};
    keepOnly.forEach((id) => (keep[id] = true));
    Object.keys(blocked).forEach((id) => !keep[id] && drop(id));
  }
  Object.keys(add).forEach((id) => {
    if (blocked[id] !== undefined || isNaN(Date.parse(add[id]))) return;
    blocked[id] = add[id];
    changed = true;
  });
  if (!changed) return undefined;
  const next: IEnrollMarks = { ...cur, blocked };
  if (Object.keys(manual).length) next.blockedManual = manual;
  else delete next.blockedManual;
  return next;
}

/**
 * 관리자가 Microsoft 365 관리 센터에서 직접 확인한 막은 날을 넣는다(앱이 처음 본 날 대신). 넣은 분·때를 함께 남긴다.
 * 날은 YYYY-MM-DD(한국 날짜), 오늘보다 뒤면 받지 않는다. 다시 넣으면 바꾼다.
 */
export async function setBlockedManual(graph: Graph, loc: IStoreLocation, userId: string, day: string, by: string, nowIso: string = new Date().toISOString()): Promise<IEnrollMarks> {
  const iso = manualBlockedIso(day, nowIso);
  return changeMarks(graph, loc, (cur) => ({
    ...cur,
    blocked: { ...(cur.blocked || {}), [userId]: iso },
    blockedManual: { ...(cur.blockedManual || {}), [userId]: { by, at: nowIso } }
  }));
}

/** 직접 넣은 막은 날(YYYY-MM-DD, 한국 날짜) → 그날 한국 0시의 ISO. 모양이 틀리거나 앞날이면 던진다 */
export function manualBlockedIso(day: string, nowIso: string): string {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(day || '').trim());
  if (!m) throw new Error('막은 날을 2026-03-02처럼 적어 주세요.');
  const ms = Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])) - 9 * 3600e3;
  const back = new Date(ms + 9 * 3600e3).toISOString().slice(0, 10);
  if (isNaN(ms) || back !== `${m[1]}-${m[2]}-${m[3]}`) throw new Error('없는 날짜입니다. 막은 날을 다시 적어 주세요.');
  if (ms > Date.parse(nowIso)) throw new Error('막은 날이 오늘보다 뒤입니다. Microsoft 365 관리 센터에서 확인한 날을 적어 주세요.');
  return new Date(ms).toISOString();
}
