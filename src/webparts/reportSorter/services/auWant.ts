import { Graph } from './graph';
import { IAppData } from './config';
import { IStoreLocation, readJson, writeJson } from './store';
import { CENTER_FOLDER } from './centerFolder';
import { AU_WANT_FILE } from './graphRunbook';
import { IClassWant, ROLES } from './classPassword';

/**
 * ① 담임 비밀번호 권한 목표 파일: 앱이 지금 명단(학생 계정·담임 메일)으로 만들고, 실행기가 밤마다 이 파일에 맞춘다.
 * 관리자·담당자가 관리 화면을 열 때 명단이 바뀌었으면 다시 쓴다(실행기는 마지막으로 고친 분이 관리자·담당자일 때만 믿음).
 */
export const AU_WANT_PATH = `${CENTER_FOLDER}/${AU_WANT_FILE}`;

export interface IAuWantFile {
  v: 1;
  roleId: string;
  classes: IClassWant[];
  at?: string;
  by?: string;
}

const sig = (classes: IClassWant[]): string =>
  JSON.stringify(
    classes
      .map((c) => ({ g: c.grade, c: c.cls, s: c.students.map((x) => x.toLowerCase()).sort(), t: c.teachers.map((x) => x.toLowerCase()).sort(), b: c.blankEmail || 0 }))
      .sort((a, b) => a.g - b.g || a.c - b.c)
  );

export const defaultAuRole = (): string => ROLES.filter((r) => r.key === 'password')[0].id;

/** 파일을 새로 써야 하는지(명단이나 역할이 바뀜) */
export function auWantChanged(cur: IAuWantFile | undefined, classes: IClassWant[], roleId: string): boolean {
  return !cur || cur.roleId !== roleId || sig(cur.classes || []) !== sig(classes);
}

export async function readAuWant(graph: Graph, loc: IStoreLocation): Promise<IAuWantFile | undefined> {
  return readJson<IAuWantFile>(graph, loc, AU_WANT_PATH);
}

/**
 * 명단이 바뀌었으면 목표 파일을 쓴다. roleId를 주지 않으면 파일에 있던 역할(없으면 '비밀번호 관리자').
 * 명단을 못 읽었거나 비어 있으면 쓰지 않는다(빈 목표로 모두 빼지 않게).
 */
export async function syncAuWant(
  graph: Graph,
  loc: IStoreLocation,
  data: Pick<IAppData, 'students' | 'rosterError' | 'me'>,
  classes: IClassWant[],
  roleId?: string
): Promise<'written' | 'same' | 'skipped'> {
  if (data.rosterError || !data.students.length || !classes.length) return 'skipped';
  const cur = await readAuWant(graph, loc);
  const role = roleId || (cur && ROLES.some((r) => r.id === cur.roleId) ? cur.roleId : defaultAuRole());
  if (!auWantChanged(cur, classes, role)) return 'same';
  await writeJson(graph, loc, AU_WANT_PATH, { v: 1, roleId: role, classes, at: new Date().toISOString(), by: data.me.displayName } as IAuWantFile);
  return 'written';
}
