import { Graph } from './graph';
import { IStoreLocation, readJson, writeJson } from './store';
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
}

/**
 * 표시 파일 정리: '다른 주소로 만든 계정(upn)'은 학생 계정 모양일 때만 믿는다.
 * 표시의 upn은 나중 전출 때 막기·삭제 대상이 되므로, 잘못 적혔거나 심어진 선생님·관리자 주소는 버린다(표시 자체는 남김).
 */
export function cleanEnrollMarks(v: unknown): IEnrollMarks {
  const raw = v && typeof v === 'object' && (v as IEnrollMarks).marks && typeof (v as IEnrollMarks).marks === 'object' && !Array.isArray((v as IEnrollMarks).marks) ? (v as IEnrollMarks).marks : {};
  const marks: IEnrollMarks['marks'] = {};
  Object.keys(raw).forEach((k) => {
    const m = raw[k];
    if (!m || typeof m !== 'object') return;
    if (m.upn !== undefined && !(typeof m.upn === 'string' && isStudentUpn(m.upn))) {
      const rest: IEnrollMark = { ...m };
      delete rest.upn;
      marks[k] = rest;
    } else marks[k] = m;
  });
  const rawBlocked = v && typeof v === 'object' ? (v as IEnrollMarks).blocked : undefined;
  const blocked: { [userId: string]: string } = {};
  if (rawBlocked && typeof rawBlocked === 'object' && !Array.isArray(rawBlocked))
    Object.keys(rawBlocked).forEach((id) => {
      const at = rawBlocked[id];
      if (typeof at === 'string' && !isNaN(Date.parse(at))) blocked[id] = at;
    });
  return Object.keys(blocked).length ? { marks, blocked } : { marks };
}

export async function loadEnrollMarks(graph: Graph, loc: IStoreLocation): Promise<IEnrollMarks> {
  return cleanEnrollMarks(await readJson<IEnrollMarks>(graph, loc, ENROLL_MARK_FILE));
}

/** 표시하기(mark 있음)·지우기(mark 없음). 저장 직전에 다시 읽어 다른 분의 표시를 지우지 않는다 */
export async function setEnrollMark(graph: Graph, loc: IStoreLocation, key: string, mark: IEnrollMark | undefined): Promise<IEnrollMarks> {
  if (mark && mark.upn !== undefined && !isStudentUpn(mark.upn)) throw new Error(`'${mark.upn}'은(는) 학생 계정 주소 모양이 아니라 표시에 적지 않았습니다.`);
  const cur = await loadEnrollMarks(graph, loc);
  const marks = { ...cur.marks };
  if (mark) marks[key] = mark;
  else delete marks[key];
  // 막은 날(blocked) 등 다른 칸은 그대로 둔다
  const next: IEnrollMarks = { ...cur, marks };
  await writeJson(graph, loc, ENROLL_MARK_FILE, next);
  return next;
}

/**
 * 막은 날 남기기·지우기: 저장 직전에 다시 읽어 없는 것만 더하고(먼저 남긴 날을 앞당기거나 늦추지 않음), remove는 지운다.
 * 바뀐 것이 없으면 쓰지 않는다
 */
export async function updateBlockedSeen(graph: Graph, loc: IStoreLocation, add: { [userId: string]: string }, remove: string[]): Promise<IEnrollMarks> {
  const cur = await loadEnrollMarks(graph, loc);
  const blocked = { ...(cur.blocked || {}) };
  let changed = false;
  remove.forEach((id) => {
    if (blocked[id] === undefined) return;
    delete blocked[id];
    changed = true;
  });
  Object.keys(add).forEach((id) => {
    if (blocked[id] !== undefined || isNaN(Date.parse(add[id]))) return;
    blocked[id] = add[id];
    changed = true;
  });
  if (!changed) return cur;
  const next: IEnrollMarks = { ...cur, blocked };
  await writeJson(graph, loc, ENROLL_MARK_FILE, next);
  return next;
}
