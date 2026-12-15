import { Graph, friendlyError, isStatus } from './graph';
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
/** 새 모양 파일을 잠깐 두는 이름(예전 파일을 지우기 전에 먼저 써 두고 확인) */
export const PRIMARY_PW_TEMP = `${CENTER_FOLDER}/학생 대표 비밀번호(새로 쓰는 중).json`;

export interface IPrimaryPassword {
  password: string;
  by?: string;
  at?: string;
  /** 예전 모양(글자 그대로) 파일에서 읽음: 다음 저장 때 새 모양을 먼저 쓴 뒤 예전 파일을 판 기록과 함께 지운다 */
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
  const v = await readJson<IPrimaryPasswordFile>(graph, loc, PRIMARY_PW_FILE);
  if (v !== undefined) return passwordOfFile(v);
  // 예전 모양 고치기가 이름 바꾸기 앞에서 멈췄으면 새로 쓰는 중 파일에 있다(R2C-6)
  return passwordOfFile(await readJson<IPrimaryPasswordFile>(graph, loc, PRIMARY_PW_TEMP));
}

export async function loadPrimaryPassword(graph: Graph, loc: IStoreLocation): Promise<string> {
  const v = await loadPrimaryPasswordInfo(graph, loc).catch(() => undefined);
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

/** 저장 결과 */
export interface IPrimaryPasswordSaved {
  /** 예전 글자 그대로 파일을 새 모양으로 바꿨다 */
  converted?: boolean;
  /** 예전 파일을 휴지통을 거치지 않고 지우지 못해 사이트 휴지통에 남았다(관리자가 비워야 함) */
  inRecycleBin?: boolean;
}

/** 폴더가 관리자·담당자만 보게 잠긴 것을 확인한 뒤 저장(비밀번호는 가려서). 확인하지 못하면 까닭과 함께 throw */
export async function savePrimaryPassword(
  graph: Graph,
  loc: IStoreLocation,
  password: string,
  by: string,
  allowed: string[],
  myMail = ''
): Promise<IPrimaryPasswordSaved> {
  if (!isTestEnv()) {
    const d: ICenterFolderDeps = { call: <T,>(m: string, p: string, b?: unknown) => graph.call<T>(m, p, b), sp: <T,>(u: string, m: string, p: string, b?: unknown) => graph.sp<T>(u, m, p, b) };
    const why = await primaryPasswordBlock(d, loc, allowed, myMail);
    if (why) throw new Error(why);
  }
  return writePrimaryPasswordFile(graph, loc, password, by, new Date().toISOString());
}

const baseName = (rel: string): string => rel.split('/').pop() || rel;

/** 파일 쓰기에 쓰는 Graph 부분(시험에서 가짜로 바꿈) */
export type IPwGraph = Pick<Graph, 'call' | 'childAt' | 'getItemByPath' | 'downloadAt' | 'download' | 'uploadAt' | 'upload'>;

/**
 * 파일 쓰기(폴더 잠김 확인은 부른 쪽에서). 예전 모양(글자 그대로) 파일이 있으면(R2C-6):
 *  1) 새 모양을 다른 이름(PRIMARY_PW_TEMP)으로 먼저 쓰고 다시 읽어 같은 비밀번호인지 확인한다
 *  2) 확인되면 예전 파일을 휴지통을 거치지 않고 지운다(permanentDelete: 판 기록·휴지통에 평문이 남지 않게).
 *     그 길이 막혀 보통 지우기로 지웠으면 inRecycleBin(관리자가 사이트 휴지통 두 단계를 비워야 함)
 *  3) 새 파일 이름을 원래 이름으로 바꾼다. 바꾸지 못해도 읽기는 새로 쓰는 중 파일을 대신 읽는다
 * 중간에 멈춰도 비밀번호가 사라지지 않는다(1에서 멈추면 예전 파일 그대로, 2·3에서 멈추면 새 파일이 남음).
 * 예전 모양이 아니면 그냥 덮어쓴다(판 기록에는 가린 값만 남음).
 */
export async function writePrimaryPasswordFile(graph: IPwGraph, loc: IStoreLocation, password: string, by: string, at: string): Promise<IPrimaryPasswordSaved> {
  const g = graph as unknown as Graph;
  const file = primaryPasswordFile(password, by, at);
  const old = await readJson<IPrimaryPasswordFile>(g, loc, PRIMARY_PW_FILE).catch(() => undefined);
  const legacy = !!old && typeof old === 'object' && (old.v === undefined || typeof old.password === 'string');
  if (!legacy) {
    await writeJson(g, loc, PRIMARY_PW_FILE, file);
    // 전에 이름 바꾸기에서 멈춰 남은 새로 쓰는 중 파일은 치운다(가린 값이라 휴지통에 가도 됨)
    await removeFile(graph, loc, PRIMARY_PW_TEMP).catch(() => undefined);
    return {};
  }
  // 1) 새 파일을 먼저 쓰고 확인
  await writeJson(g, loc, PRIMARY_PW_TEMP, file);
  const back = passwordOfFile(await readJson<IPrimaryPasswordFile>(g, loc, PRIMARY_PW_TEMP).catch(() => undefined));
  if (!back || back.password !== password)
    throw new Error('새 모양으로 쓴 대표 비밀번호 파일을 다시 읽어 확인하지 못해 예전 파일을 그대로 두었습니다. 잠시 뒤 다시 해 주세요.');
  // 2) 예전 파일 지우기(휴지통을 거치지 않게)
  const how = await removeFile(graph, loc, PRIMARY_PW_FILE);
  // 3) 이름 바꾸기
  const tmp = await itemOf(graph, loc, PRIMARY_PW_TEMP);
  if (tmp) await graph.call('PATCH', `/drives/${loc.driveId}/items/${tmp.id}`, { name: baseName(PRIMARY_PW_FILE) });
  return how === 'recycle' ? { converted: true, inRecycleBin: true } : { converted: true };
}

async function itemOf(graph: IPwGraph, loc: IStoreLocation, rel: string): Promise<{ id: string } | undefined> {
  return loc.folderId ? graph.childAt(loc.driveId, loc.folderId, rel) : graph.getItemByPath(loc.driveId, `${loc.path}/${rel}`);
}

/**
 * 파일 지우기(판 기록 함께). 먼저 휴지통을 거치지 않는 지우기(permanentDelete)를 하고, 그 길이 막혔으면(지원 안 함·권한)
 * 보통 지우기로 지운다(그때는 'recycle': 사이트 휴지통에 남음). 없으면 'none'
 */
async function removeFile(graph: IPwGraph, loc: IStoreLocation, rel: string): Promise<'gone' | 'recycle' | 'none'> {
  const it = await itemOf(graph, loc, rel);
  if (!it) return 'none';
  try {
    await graph.call('POST', `/drives/${loc.driveId}/items/${it.id}/permanentDelete`);
    return 'gone';
  } catch (e) {
    if (isStatus(e, 404)) return 'none';
    // 보통 지우기로(휴지통에 남음)
  }
  try {
    await graph.call('DELETE', `/drives/${loc.driveId}/items/${it.id}`);
  } catch (e) {
    if (isStatus(e, 404)) return 'none';
    throw e;
  }
  return 'recycle';
}

/** 예전 모양 파일을 고친 뒤 관리자에게 보일 안내 */
export const LEGACY_PW_NOTE =
  '예전에 글자 그대로 저장했던 대표 비밀번호를 파일에서 바로 읽히지 않는 모양으로 새로 저장하고, 예전 파일은 버전 기록과 함께 휴지통을 거치지 않고 지웠습니다. 폴더를 잠그기 전에 다른 분이 보았을 수 있으니, 학교 대표 비밀번호를 바꾸는 것을 권합니다.';
/** 예전 파일이 사이트 휴지통에 남았을 때 덧붙이는 안내 */
export const LEGACY_PW_RECYCLE_NOTE =
  "예전 파일은 지웠지만 사이트 휴지통에 남아 있어, 되살리면 예전 글자를 볼 수 있습니다. 앱 설정 사이트의 '휴지통'과 그 아래 '두 번째 단계 휴지통'에서 '학생 대표 비밀번호.json'을 찾아 완전히 지워 주세요(두 번째 단계는 사이트 모음 관리자만 보입니다). 그리고 학교 대표 비밀번호를 바꾸는 것을 권합니다.";
/** 예전 모양 고치기가 실패했을 때 안내(R2U-21) */
export function legacyPwFailText(e: unknown): string {
  return `대표 비밀번호가 예전 모양(글자 그대로)으로 저장되어 있습니다. 위 칸의 '바꾸기'로 다시 저장해 주세요(파일에서 바로 읽히지 않는 모양으로 바꾸고 예전 버전 기록을 지웁니다). (까닭: ${friendlyError(e)})`;
}
/** 저장 결과에 맞는 안내(예전 모양을 바꾸지 않았으면 빈 글) */
export function legacyPwNote(r: IPrimaryPasswordSaved | undefined): string {
  if (!r || !r.converted) return '';
  return r.inRecycleBin ? `예전에 글자 그대로 저장했던 대표 비밀번호를 파일에서 바로 읽히지 않는 모양으로 새로 저장했습니다. ${LEGACY_PW_RECYCLE_NOTE}` : LEGACY_PW_NOTE;
}

/**
 * 예전 모양(글자 그대로) 파일을 가린 모양으로 바꾸기(관리자가 화면을 열 때). 저장과 같이 폴더 잠김을 확인한 뒤에만 쓴다.
 * 바꿨으면 저장 결과(legacyPwNote로 안내), 바꿀 것이 없으면 undefined. 못 바꾸면 까닭과 함께 throw
 */
export async function convertLegacyPrimaryPassword(
  graph: Graph,
  loc: IStoreLocation,
  info: IPrimaryPassword,
  allowed: string[],
  myMail = ''
): Promise<IPrimaryPasswordSaved | undefined> {
  if (!info.legacy) return undefined;
  return savePrimaryPassword(graph, loc, info.password, info.by || '', allowed, myMail);
}
