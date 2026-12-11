import { Graph } from './graph';
import { IStoreLocation, readJson, writeJson } from './store';
import { CENTER_FOLDER } from './centerFolder';

/**
 * 학생 계정 대표 비밀번호(1.89.0, 사용자 요청): 학교가 늘 쓰는 첫 비밀번호를 저장해 두고
 * 학적변동 계정 만들기·학생 계정 학년 전환 화면에 미리 채운다.
 * 저장 위치는 앱이 관리자·담당자만 편집하게 맞추는 '00. 앱 설정/관리자 기록' 폴더.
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

export async function savePrimaryPassword(graph: Graph, loc: IStoreLocation, password: string, by: string): Promise<void> {
  await writeJson(graph, loc, PRIMARY_PW_FILE, { password, by, at: new Date().toISOString() } as IPrimaryPassword);
}
