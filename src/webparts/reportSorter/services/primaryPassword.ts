import { Graph } from './graph';
import { IStoreLocation, readJson, writeJson } from './store';
import { CENTER_FOLDER, centerFolderLocked, secureCenterFolder } from './centerFolder';
import { isTestEnv } from './env';

/**
 * 학생 계정 대표 비밀번호(1.89.0, 사용자 요청): 학교가 늘 쓰는 첫 비밀번호를 저장해 두고
 * 학적변동 계정 만들기·학생 계정 학년 전환 화면에 미리 채운다.
 * 저장 위치는 앱이 관리자·담당자만 편집하게 맞추는 '00. 앱 설정/관리자 기록' 폴더.
 * 폴더 권한을 맞추지 못하면(사이트 소유자가 아님 등) 저장하지 않는다(모든 선생님이 볼 수 있는 곳에 두지 않게).
 */
export const PRIMARY_PW_FILE = `${CENTER_FOLDER}/학생 대표 비밀번호.json`;

export interface IPrimaryPassword {
  password: string;
  by?: string;
  at?: string;
}

/** 저장한 대표 비밀번호와 저장한 분·때 */
export async function loadPrimaryPasswordInfo(graph: Graph, loc: IStoreLocation): Promise<IPrimaryPassword | undefined> {
  // 없으면(404) undefined, 그 밖의 읽기 오류는 던진다(없는 줄 알고 덮어쓰지 않게)
  const v = await readJson<IPrimaryPassword>(graph, loc, PRIMARY_PW_FILE);
  return v && typeof v.password === 'string' && v.password ? v : undefined;
}

export async function loadPrimaryPassword(graph: Graph, loc: IStoreLocation): Promise<string> {
  const v = await readJson<IPrimaryPassword>(graph, loc, PRIMARY_PW_FILE).catch(() => undefined);
  return v && typeof v.password === 'string' ? v.password : '';
}

/** 폴더를 관리자·담당자만으로 맞춘 뒤 저장. 맞추지 못하면 까닭과 함께 throw */
export async function savePrimaryPassword(graph: Graph, loc: IStoreLocation, password: string, by: string, allowed: string[], myMail = ''): Promise<void> {
  if (!isTestEnv()) {
    const d = { call: <T,>(m: string, p: string, b?: unknown) => graph.call<T>(m, p, b), sp: <T,>(u: string, m: string, p: string, b?: unknown) => graph.sp<T>(u, m, p, b) };
    const r = await secureCenterFolder(d, loc, allowed);
    // 사이트 소유자가 아닌 담당자: 소유자가 이미 잠가 둔 폴더이고 내가 관리자·담당자면 저장한다
    const mine = allowed.map((x) => x.trim().toLowerCase()).indexOf(myMail.trim().toLowerCase()) >= 0 && !!myMail;
    if (!r.ok && !(mine && (await centerFolderLocked(d, loc, allowed)))) throw new Error(`대표 비밀번호를 저장하지 않았습니다. 저장할 폴더를 관리자·담당자만 보게 맞추지 못했습니다. ${r.error || ''}`.trim());
  }
  await writeJson(graph, loc, PRIMARY_PW_FILE, { password, by, at: new Date().toISOString() } as IPrimaryPassword);
}
