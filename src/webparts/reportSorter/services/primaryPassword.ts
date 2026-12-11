import { Graph } from './graph';
import { IStoreLocation, readJson, writeJson } from './store';
import { CENTER_FOLDER, secureCenterFolder } from './centerFolder';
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

export async function loadPrimaryPassword(graph: Graph, loc: IStoreLocation): Promise<string> {
  const v = await readJson<IPrimaryPassword>(graph, loc, PRIMARY_PW_FILE).catch(() => undefined);
  return v && typeof v.password === 'string' ? v.password : '';
}

/** 폴더를 관리자·담당자만으로 맞춘 뒤 저장. 맞추지 못하면 까닭과 함께 throw */
export async function savePrimaryPassword(graph: Graph, loc: IStoreLocation, password: string, by: string, allowed: string[]): Promise<void> {
  if (!isTestEnv()) {
    const r = await secureCenterFolder({ call: (m, p, b) => graph.call(m, p, b), sp: (u, m, p, b) => graph.sp(u, m, p, b) }, loc, allowed);
    if (!r.ok) throw new Error(`대표 비밀번호를 저장하지 않았습니다. 저장할 폴더를 관리자·담당자만 보게 맞추지 못했습니다. ${r.error || ''}`.trim());
  }
  await writeJson(graph, loc, PRIMARY_PW_FILE, { password, by, at: new Date().toISOString() } as IPrimaryPassword);
}
