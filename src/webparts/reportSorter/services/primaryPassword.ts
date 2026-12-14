import { Graph, isStatus } from './graph';
import { IStoreLocation, readJson, writeJson } from './store';
import { CENTER_FOLDER, ICenterFolderDeps, centerFolderLocked, secureCenterFolder } from './centerFolder';
import { isTestEnv } from './env';

/**
 * 학생 계정 대표 비밀번호(1.89.0, 사용자 요청): 학교가 늘 쓰는 첫 비밀번호를 저장해 두고
 * 학적변동 계정 만들기·학생 계정 학년 전환 화면에 미리 채운다.
 * 저장 위치는 앱이 관리자·담당자만 편집하게 맞추는 '00. 앱 설정/관리자 기록' 폴더.
 * 폴더가 관리자·담당자만 보게 잠겼는지 다시 읽어 확인하지 못하면 저장하지 않는다(모든 선생님이 볼 수 있는 곳에 두지 않게).
 * 파일에는 비밀번호를 글자 그대로 두지 않고 가려서 둔다(검색·미리 보기에 그대로 뜨지 않게). 가림은 암호화가 아니라서
 * 진짜 보호는 폴더 잠금이고, 원래 값은 관리자가 따로 안전하게 보관한다.
 */
export const PRIMARY_PW_FILE = `${CENTER_FOLDER}/학생 대표 비밀번호.json`;

export interface IPrimaryPassword {
  password: string;
  by?: string;
  at?: string;
  /** 예전 모양(글자 그대로) 파일에서 읽음: 다음 저장 때 가린 모양으로 바꾸고 예전 판 기록을 지운다 */
  legacy?: boolean;
}

/** 파일 모양: v2는 가린 값(pw), 예전 파일(v 없음)은 password에 글자 그대로 */
export interface IPrimaryPasswordFile {
  v?: number;
  pw?: string;
  password?: string;
  by?: string;
  at?: string;
}

const PW_MARK = 'rs1:';
/** 글자 → UTF-8 바이트(TextEncoder 없이: 시험 환경에도 없음) */
function utf8Bytes(s: string): number[] {
  const e = encodeURIComponent(s);
  const out: number[] = [];
  for (let i = 0; i < e.length; i++) {
    if (e[i] === '%') {
      out.push(parseInt(e.slice(i + 1, i + 3), 16));
      i += 2;
    } else out.push(e.charCodeAt(i));
  }
  return out;
}
/** 비밀번호 가리기(UTF-8 → 뒤집기 → base64). 암호화가 아니다: 파일 검색·미리 보기에 그대로 보이지 않게 할 뿐 */
export function hidePassword(pw: string): string {
  return PW_MARK + btoa(utf8Bytes(pw).reverse().map((b) => String.fromCharCode(b)).join(''));
}
/** 가린 값 되돌리기(모양이 다르면 undefined) */
export function showPassword(hidden: string): string | undefined {
  if (typeof hidden !== 'string' || hidden.indexOf(PW_MARK) !== 0) return undefined;
  try {
    const bin = atob(hidden.slice(PW_MARK.length));
    const hex: string[] = [];
    for (let i = bin.length - 1; i >= 0; i--) hex.push(`%${`0${bin.charCodeAt(i).toString(16)}`.slice(-2)}`);
    return decodeURIComponent(hex.join(''));
  } catch {
    return undefined;
  }
}
/** 파일 내용 → 비밀번호(가린 값·예전 글자 그대로 모두 읽음) */
export function passwordOfFile(v: IPrimaryPasswordFile | undefined): IPrimaryPassword | undefined {
  if (!v || typeof v !== 'object') return undefined;
  if (typeof v.pw === 'string') {
    const pw = showPassword(v.pw);
    return pw ? { password: pw, by: v.by, at: v.at } : undefined;
  }
  const plain = typeof v.password === 'string' ? v.password : undefined;
  return plain ? { password: plain, by: v.by, at: v.at, legacy: true } : undefined;
}
/** 저장할 파일 내용(비밀번호는 가려서) */
export function primaryPasswordFile(password: string, by: string, at: string): IPrimaryPasswordFile {
  return { v: 2, pw: hidePassword(password), by, at };
}

/** 저장한 대표 비밀번호와 저장한 분·때 */
export async function loadPrimaryPasswordInfo(graph: Graph, loc: IStoreLocation): Promise<IPrimaryPassword | undefined> {
  // 없으면(404) undefined, 그 밖의 읽기 오류는 던진다(없는 줄 알고 덮어쓰지 않게)
  return passwordOfFile(await readJson<IPrimaryPasswordFile>(graph, loc, PRIMARY_PW_FILE));
}

export async function loadPrimaryPassword(graph: Graph, loc: IStoreLocation): Promise<string> {
  const v = passwordOfFile(await readJson<IPrimaryPasswordFile>(graph, loc, PRIMARY_PW_FILE).catch(() => undefined));
  return v ? v.password : '';
}

/**
 * 저장해도 되는지: 폴더를 관리자·담당자만으로 맞춰 보고(사이트 소유자만 됨), 그 뒤 실제로 잠겼는지 다시 읽어 확인한다.
 * 맞추기가 됐다고 해도 잠긴 것을 확인하지 못하면 저장하지 않는다. 맞추지 못한 분(사이트 소유자가 아님)은
 * 관리자·담당자이고 폴더가 이미 잠겨 있을 때만 저장한다. 저장하면 안 되면 까닭(글), 되면 undefined
 */
export async function primaryPasswordBlock(d: ICenterFolderDeps, loc: IStoreLocation, allowed: string[], myMail: string): Promise<string | undefined> {
  const me = myMail.trim().toLowerCase();
  const mine = !!me && allowed.map((x) => x.trim().toLowerCase()).indexOf(me) >= 0;
  const r = await secureCenterFolder(d, loc, allowed);
  if ((r.ok || mine) && (await centerFolderLocked(d, loc, allowed))) return undefined;
  // 두 줄: 무엇이 안 됐는지(까닭 원문은 짧게) / 그동안 어떻게 하는지
  const why = r.error ? ` (${r.error.replace(/\s+/g, ' ').trim()})` : '';
  return `대표 비밀번호를 저장하지 않았습니다: 저장할 폴더가 관리자·담당자만 보게 잠겼는지 확인하지 못했습니다.${why}\n계정을 만들 때는 '직접 입력'으로 적어 주세요.`;
}

/** 폴더가 관리자·담당자만 보게 잠긴 것을 확인한 뒤 저장(비밀번호는 가려서). 확인하지 못하면 까닭과 함께 throw */
export async function savePrimaryPassword(graph: Graph, loc: IStoreLocation, password: string, by: string, allowed: string[], myMail = ''): Promise<void> {
  if (!isTestEnv()) {
    const d: ICenterFolderDeps = { call: <T,>(m: string, p: string, b?: unknown) => graph.call<T>(m, p, b), sp: <T,>(u: string, m: string, p: string, b?: unknown) => graph.sp<T>(u, m, p, b) };
    const why = await primaryPasswordBlock(d, loc, allowed, myMail);
    if (why) throw new Error(why);
  }
  // 예전 모양(글자 그대로)으로 저장된 적이 있으면 파일을 지우고 새로 만든다: 그 파일의 판 기록(옛 평문)이 함께 지워진다.
  // 그냥 덮어쓰면 판 기록에 옛 평문이 남는다
  const old = await readJson<IPrimaryPasswordFile>(graph, loc, PRIMARY_PW_FILE).catch(() => undefined);
  if (old && typeof old === 'object' && (old.v === undefined || typeof old.password === 'string')) await deletePasswordFile(graph, loc);
  await writeJson(graph, loc, PRIMARY_PW_FILE, primaryPasswordFile(password, by, new Date().toISOString()));
}

/** 대표 비밀번호 파일 지우기(판 기록 함께). 없으면 그냥 넘어감 */
async function deletePasswordFile(graph: Graph, loc: IStoreLocation): Promise<void> {
  try {
    if (loc.folderId) await graph.deleteAt(loc.driveId, loc.folderId, PRIMARY_PW_FILE);
    else {
      const it = await graph.getItemByPath(loc.driveId, `${loc.path}/${PRIMARY_PW_FILE}`);
      if (it) await graph.call('DELETE', `/drives/${loc.driveId}/items/${it.id}`);
    }
  } catch (e) {
    if (!isStatus(e, 404)) throw e;
  }
}

/** 예전 모양 파일을 고친 뒤 관리자에게 보일 안내 */
export const LEGACY_PW_NOTE =
  '예전에 글자 그대로 저장했던 대표 비밀번호를 파일에서 바로 읽히지 않는 모양으로 바꾸고 예전 판 기록을 지웠습니다. 폴더를 잠그기 전에 다른 분이 보았을 수 있으니, 학교 대표 비밀번호를 바꾸는 것을 권합니다.';

/**
 * 예전 모양(글자 그대로) 파일을 가린 모양으로 바꾸기(관리자가 화면을 열 때). 저장과 같이 폴더 잠김을 확인한 뒤에만 쓴다.
 * 바꿨으면 true. 못 바꾸면 까닭과 함께 throw
 */
export async function convertLegacyPrimaryPassword(graph: Graph, loc: IStoreLocation, info: IPrimaryPassword, allowed: string[], myMail = ''): Promise<boolean> {
  if (!info.legacy) return false;
  await savePrimaryPassword(graph, loc, info.password, info.by || '', allowed, myMail);
  return true;
}
