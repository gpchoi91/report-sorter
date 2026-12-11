import { Graph } from './graph';
import { IStoreLocation, readJson, writeJson } from './store';
import { CENTER_FOLDER } from './centerFolder';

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
}

export async function loadEnrollMarks(graph: Graph, loc: IStoreLocation): Promise<IEnrollMarks> {
  const v = await readJson<IEnrollMarks>(graph, loc, ENROLL_MARK_FILE);
  return { marks: (v && v.marks && typeof v.marks === 'object' ? v.marks : {}) as IEnrollMarks['marks'] };
}

/** 표시하기(mark 있음)·지우기(mark 없음). 저장 직전에 다시 읽어 다른 분의 표시를 지우지 않는다 */
export async function setEnrollMark(graph: Graph, loc: IStoreLocation, key: string, mark: IEnrollMark | undefined): Promise<IEnrollMarks> {
  const cur = await loadEnrollMarks(graph, loc);
  const marks = { ...cur.marks };
  if (mark) marks[key] = mark;
  else delete marks[key];
  const next = { marks };
  await writeJson(graph, loc, ENROLL_MARK_FILE, next);
  return next;
}
