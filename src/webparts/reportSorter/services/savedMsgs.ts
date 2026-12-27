import { Graph, IDriveItem, encodePath, getAllPages, isStatus } from './graph';
import type { ISavedMsg } from './directChat';
import { IFolderVersionsResult, IStoreLocation, deleteOldVersions, flushUserData, hasOldVersions, readJsonTagged, updateJson, userFileRef, userGet, userSaveFailed, userSet } from './store';

/**
 * 1:1 대화에서 '저장한 메시지'를 두는 곳: 로그인한 선생님 본인 OneDrive의 정해진 폴더(SAVED_DIR).
 *  - 예전(2.3.x)에는 공용 앱 설정 폴더의 사용자 설정 파일(모든 선생님이 열 수 있는 곳)에 두었다 → 처음 열 때 옮기고 지운다(그 파일의 지난 판도 지운다).
 *  - 2.4.0 고침 판은 /me/drive/special/approot(앱 폴더)에 두었는데, 앱 폴더는 로그인한 앱 등록마다 달라서
 *    SharePoint 페이지 버전과 Teams·웹 버전이 서로 다른 목록을 보았다(R1F-7) → 어느 버전에서 열든 같은 경로를 쓰고, 앱 폴더의 것은 옮긴다.
 * 개인 대화 내용이라 본인 OneDrive에만 두고, 못 쓰면 공용 폴더로 돌아가지 않는다(이 창에서만 유지). 옛 공용 목록에서 지우기만은 된다(R1F-8).
 */

/** 본인 OneDrive 루트 아래 정해진 폴더(SharePoint 웹 파트·Teams·웹 모두 같은 곳) */
export const SAVED_DIR = '앱 자료/대진고 편의 기능';
export const SAVED_NAME = '저장한 메시지.json';
/** 옛 자리: 앱 폴더(approot) 안. 앱 등록마다 다른 폴더라 열 때마다 확인해 옮긴다 */
export const OLD_APPROOT_REL = 'report-sorter/saved-messages.json';
/** 저장한 메시지 최대 수(최근 것만 남김) */
export const SAVED_MAX = 200;

interface ISavedFile {
  v: 1;
  items: ISavedMsg[];
}

/** 본인 OneDrive가 없다(아직 만들어지지 않았거나 라이선스가 다름) */
export class NoOneDriveError extends Error {
  public readonly code: string = 'noOneDrive';
  public readonly status: number = 404;
  /** 할 일이 적힌 글이라 friendlyError가 그대로 보인다('파일을 찾지 못했습니다'로 바꾸지 않게) */
  public readonly plain: boolean = true;
  constructor() {
    super('내 OneDrive가 아직 없습니다. office.com에서 OneDrive를 한 번 열어 만든 뒤 다시 해 주세요.');
    Object.setPrototypeOf(this, NoOneDriveError.prototype);
    this.name = 'NoOneDriveError';
  }
}

export function isNoOneDrive(e: unknown): boolean {
  return !!e && typeof e === 'object' && (e as { code?: string }).code === 'noOneDrive';
}

/** 본인 OneDrive의 앱 자료 폴더(SAVED_DIR). OneDrive가 없으면 NoOneDriveError. 저장한 메시지·자리표가 함께 쓴다 */
export async function myAppFolder(graph: Pick<Graph, 'myDriveId'>): Promise<IStoreLocation> {
  let driveId: string;
  try {
    driveId = await graph.myDriveId();
  } catch (e) {
    // OneDrive가 아직 없는 분(처음 온 선생님, 다른 라이선스): 404·ResourceNotFound·mysite 없음
    const code = String((e && (e as { code?: string }).code) || '');
    if (isStatus(e, 404) || /ResourceNotFound|mysite/i.test(code)) throw new NoOneDriveError();
    throw e;
  }
  if (!driveId) throw new NoOneDriveError();
  return { driveId, path: SAVED_DIR };
}

const keyOf = (s: ISavedMsg): string => `${s.chatId}\n${s.msgId}`;

function isSaved(x: unknown): x is ISavedMsg {
  const s = x as ISavedMsg;
  return !!s && typeof s === 'object' && typeof s.chatId === 'string' && typeof s.msgId === 'string';
}

/** 파일 내용에서 목록만(깨진 칸은 버림) */
export function savedItems(raw: unknown): ISavedMsg[] {
  const items = raw && typeof raw === 'object' ? (raw as { items?: unknown }).items : undefined;
  return Array.isArray(items) ? items.filter(isSaved) : [];
}

/** 하나 저장(이미 있으면 맨 앞으로), 최근 max개만 */
export function addSaved(list: ISavedMsg[], s: ISavedMsg, max: number = SAVED_MAX): ISavedMsg[] {
  return [s].concat(list.filter((x) => keyOf(x) !== keyOf(s))).slice(0, max);
}

/** 저장 취소 */
export function removeSaved(list: ISavedMsg[], chatId: string, msgId: string): ISavedMsg[] {
  return list.filter((x) => !(x.chatId === chatId && x.msgId === msgId));
}

/** 옛 목록을 합친다(겹치면 지금 것 우선, 저장한 때가 최근인 것 먼저, 최근 max개만) */
export function mergeSaved(cur: ISavedMsg[], legacy: ISavedMsg[], max: number = SAVED_MAX): ISavedMsg[] {
  const seen: { [k: string]: boolean } = {};
  const out: ISavedMsg[] = [];
  cur.concat(legacy.filter(isSaved)).forEach((s) => {
    const k = keyOf(s);
    if (seen[k]) return;
    seen[k] = true;
    out.push(s);
  });
  // 정렬이 같으면 원래 순서를 지킨다
  return out
    .map((s, i) => ({ s, i }))
    .sort((a, b) => (b.s.savedAt || '').localeCompare(a.s.savedAt || '') || a.i - b.i)
    .map((x) => x.s)
    .slice(0, max);
}

/** 본인 OneDrive의 정해진 폴더에 저장한 메시지를 읽고 쓴다 */
export class SavedMsgStore {
  private loc: Promise<IStoreLocation> | undefined;
  /** 이 창에서 앱 폴더(approot)의 옛 목록을 이미 옮겼거나 없음을 확인했다 */
  private oldDone: boolean = false;

  constructor(private graph: Graph) {}

  /** 본인 OneDrive(없으면 NoOneDriveError). 실패하면 다음에 다시 찾는다 */
  private where(): Promise<IStoreLocation> {
    if (!this.loc) this.loc = myAppFolder(this.graph);
    // 실패하면 다음에 다시 찾는다(로그인·망이 잠깐 안 됐을 수 있음)
    return this.loc.catch((e) => {
      this.loc = undefined;
      throw e;
    });
  }

  /**
   * 앱 폴더(approot)에 남은 옛 목록을 정해진 폴더로 옮기고 앱 폴더 쪽 파일을 지운다(이 창에서 한 번).
   * 앱 폴더를 못 열면 이번에는 건너뛴다(다음에 다시 확인, 잃지 않게).
   */
  private async fromApproot(loc: IStoreLocation): Promise<void> {
    if (this.oldDone) return;
    let it: (IDriveItem & { parentReference?: { driveId?: string } }) | undefined;
    try {
      it = await this.graph.call<IDriveItem>('GET', `/me/drive/special/approot:${encodePath(`/${OLD_APPROOT_REL}`)}?$select=id,name,parentReference`);
    } catch (e) {
      if (isStatus(e, 404)) this.oldDone = true;
      return;
    }
    if (!it || !it.id) {
      this.oldDone = true;
      return;
    }
    const driveId = (it.parentReference && it.parentReference.driveId) || loc.driveId;
    const buf = await this.graph.call<unknown>('GET', `/drives/${driveId}/items/${it.id}/content`, undefined, undefined, undefined, true);
    let raw: unknown;
    try {
      raw = buf instanceof ArrayBuffer ? JSON.parse(new TextDecoder('utf-8').decode(buf).trim() || '{}') : buf;
    } catch {
      raw = undefined;
    }
    const old = savedItems(raw);
    if (old.length) await this.write(loc, (cur) => mergeSaved(cur, old));
    // 옮긴 뒤 지운다(다음에 이 버전에서 열 때 지운 메시지가 되살아나지 않게)
    await this.graph.call('DELETE', `/drives/${driveId}/items/${it.id}`).catch(() => undefined);
    this.oldDone = true;
  }

  private async write(loc: IStoreLocation, fn: (list: ISavedMsg[]) => ISavedMsg[]): Promise<ISavedMsg[]> {
    let out: ISavedMsg[] = [];
    await updateJson<ISavedFile>(this.graph, loc, SAVED_NAME, (cur) => {
      const before = savedItems(cur);
      out = fn(before);
      // 바뀐 것이 없으면 쓰지 않는다(파일이 없고 목록도 비었으면 만들지 않음)
      if (JSON.stringify(before) === JSON.stringify(out)) return undefined;
      return { v: 1, items: out };
    });
    return out;
  }

  /** 목록 읽기(앱 폴더의 옛 목록이 있으면 먼저 옮김) */
  public async list(): Promise<ISavedMsg[]> {
    const loc = await this.where();
    await this.fromApproot(loc).catch(() => undefined);
    return savedItems((await readJsonTagged<ISavedFile>(this.graph, loc, SAVED_NAME)).value);
  }

  /**
   * 목록을 바꿔 저장한다(그사이 다른 기기가 바꿨으면 최신 목록에 다시 적용). 저장한 뒤의 목록을 돌려준다.
   * 실패하면 예외(공용 폴더로 돌아가지 않는다).
   */
  public async update(fn: (list: ISavedMsg[]) => ISavedMsg[]): Promise<ISavedMsg[]> {
    const loc = await this.where();
    await this.fromApproot(loc).catch(() => undefined);
    return this.write(loc, fn);
  }

  /**
   * 처음 한 번: 옛 공용 사용자 설정에 있던 목록(legacy)을 본인 폴더로 옮긴다.
   * migrated가 true면 본인 폴더에 들어갔으니 공용 파일의 것을 지워도 된다.
   */
  public async load(legacy: ISavedMsg[] | undefined): Promise<{ items: ISavedMsg[]; migrated: boolean }> {
    const old = (legacy || []).filter(isSaved);
    if (!old.length) return { items: await this.list(), migrated: false };
    const items = await this.update((cur) => mergeSaved(cur, old));
    return { items, migrated: true };
  }
}

// ---------------------------------------------------------------- 옛 공용 목록(사용자 설정 파일)

/** 공용 사용자 설정 파일에 아직 남은 옛 목록(옮기지 못한 분) */
export function legacySaved(): ISavedMsg[] {
  return (userGet('savedMsgs') || []).filter(isSaved);
}

/**
 * 옛 공용 목록에서는 빼기만 한다(fn이 남긴 것만 남김, 새로 넣지 않음): OneDrive를 못 쓰는 분도
 * 저장을 취소한 개인 대화가 공용 파일에서 지워지게(R1F-8). 바뀌었으면 true
 */
export function trimLegacySaved(fn: (list: ISavedMsg[]) => ISavedMsg[]): boolean {
  const old = legacySaved();
  if (!old.length) return false;
  const keep: { [k: string]: boolean } = {};
  fn(old).forEach((s) => (keep[keyOf(s)] = true));
  const next = old.filter((s) => keep[keyOf(s)]);
  if (next.length === old.length) return false;
  userSet('savedMsgs', next.length ? next : undefined);
  userSet('savedVersionsLeft', true);
  return true;
}

/** 옛 공용 목록 모두 지우기(그 파일의 지난 판 정리는 cleanLegacyVersions). 지울 것이 있었으면 true */
export function clearLegacySaved(): boolean {
  if (userGet('savedMsgs') === undefined) return false;
  userSet('savedMsgs', undefined);
  userSet('savedVersionsLeft', true);
  return true;
}

/** 공용 파일 판 기록 정리 결과: done = 지움, none = 지울 판 없음, manual = 지우지 못해 관리자가 정리해야 함 */
export type CleanResult = 'done' | 'none' | 'manual';
let lastClean: CleanResult | undefined;

/** 이 창에서 마지막으로 해 본 판 기록 정리 결과(화면 안내용) */
export function legacyCleanResult(): CleanResult | undefined {
  return lastClean;
}

/** 지난 판을 못 지운 뒤 다시 해 보기까지(7일) */
const RETRY_CLEAN_MS = 7 * 86400000;

/** 내 공용 사용자 설정 파일의 판 번호들(파일이 없으면 undefined) */
async function versionNums(graph: Graph, ref: { loc: IStoreLocation; rel: string }): Promise<number[] | undefined> {
  const { loc, rel } = ref;
  const it = loc.folderId ? await graph.childAt(loc.driveId, loc.folderId, rel) : await graph.getItemByPath(loc.driveId, `${loc.path}/${rel}`);
  if (!it) return undefined;
  const list = await getAllPages<{ id: string }>(graph, `/drives/${loc.driveId}/items/${it.id}/versions`);
  return list.value.map((v) => parseFloat(String(v && v.id))).filter((n) => isFinite(n) && n >= 0);
}

/**
 * 옛 내용이 든 지난 판이 남았는가(R4F-7). cut(옛 목록을 뺀 뒤 처음 본 지금 판 번호)보다 앞 판만 센다:
 * 관리자가 일괄로 지운 뒤 선생님이 평소처럼 저장해 생긴 새 판(옛 내용 없음)으로 안내가 다시 뜨지 않게
 */
async function oldContentLeft(graph: Graph, ref: { loc: IStoreLocation; rel: string }, cut: number | undefined): Promise<boolean> {
  if (cut === undefined) return hasOldVersions(graph, ref.loc, ref.rel);
  const nums = await versionNums(graph, ref);
  return !!nums && nums.some((n) => n < cut);
}

/**
 * 옛 목록을 공용 사용자 설정 파일에서 뺀 뒤: 그 파일의 지난 판(옛 내용이 남아 있고, 폴더를 읽을 수 있는 분은 판 기록도 봄)을 지운다(R1F-6).
 * 뺀 내용이 파일에 먼저 저장된 뒤에만 한다. 본인이 지울 수 없으면 'manual'(관리자 안내)이고, 표시를 남겨 7일 뒤 다시 해 본다(그사이에는 묻지 않고 'manual').
 */
export async function cleanLegacyVersions(graph: Graph): Promise<CleanResult | undefined> {
  if (!userGet('savedVersionsLeft')) return undefined;
  await flushUserData();
  const ref = userFileRef();
  // 뺀 내용을 아직 저장하지 못했거나 옛 목록이 남아 있으면(지금 판에 옛 내용이 있음) 지난 판을 지워도 소용없다: 다음에
  if (!ref || userSaveFailed() || legacySaved().length) return undefined;
  const done = (): void => {
    userSet('savedVersionsLeft', undefined);
    userSet('savedVersionsTriedAt', undefined);
    userSet('savedVersionsCut', undefined);
  };
  // 지금 판(옛 내용을 뺀 뒤 저장됨)의 번호를 처음 한 번 적어 둔다. 이보다 앞 판에만 옛 내용이 있다(R4F-7)
  let cut = userGet('savedVersionsCut');
  if (typeof cut !== 'number') {
    const nums = await versionNums(graph, ref).catch(() => undefined);
    cut = nums && nums.length ? Math.max(...nums) : undefined;
    if (cut !== undefined) userSet('savedVersionsCut', cut);
  }
  // 그사이 관리자가 정리했으면(관리 › 파일·연결의 일괄 정리, R3F-16) 그 뒤 평소 저장으로 새 판이 생겼어도 안내를 거둔다(R4F-7).
  // 판 목록 읽기는 동의가 필요 없다
  const left = await oldContentLeft(graph, ref, cut).catch(() => true);
  if (!left) {
    lastClean = 'none';
    done();
    await flushUserData();
    return 'none';
  }
  // 못 지운 뒤 7일 안에는 다시 해 보지 않는다(학교 설정상 선생님이 지울 수 없으면 매번 헛수고, R2C-13). 관리자 안내는 그대로
  const tried = Date.parse(userGet('savedVersionsTriedAt') || '');
  if (isFinite(tried) && Date.now() - tried < RETRY_CLEAN_MS) {
    lastClean = 'manual';
    await flushUserData();
    return 'manual';
  }
  const r = await deleteOldVersions(graph, ref.loc, ref.rel).catch((): CleanResult => 'manual');
  lastClean = r;
  if (r !== 'manual') done();
  else userSet('savedVersionsTriedAt', new Date().toISOString());
  await flushUserData();
  return r;
}

/** 파일·연결 › 앱 설정 폴더 줄의 단추 이름(체크리스트·도움말이 같은 이름을 쓴다, R3F-16. '판' 대신 SharePoint 메뉴와 같은 '버전', R4U-8) */
export const USER_VERSIONS_BUTTON = '선생님 설정 파일 지난 버전 지우기';

/**
 * 단추 옆 흐린 설명: 언제 누르는지(R4U-5). 관리자는 선생님 화면을 보지 못하므로 선생님이 부탁해 오는 말로 적는다.
 * 선생님 화면(1:1 대화 저장 메시지 아래)의 실제 글은 USER_VERSIONS_TEACHER_ASK(R5U-3)
 */
export const USER_VERSIONS_WHEN = `선생님이 ‘${USER_VERSIONS_BUTTON}’를 부탁하면(그 선생님의 1:1 대화 저장 메시지 아래에 그 안내가 뜸) 한 번 눌러 주세요. 파일이 많으면 몇 분 걸릴 수 있습니다.`;

/** 선생님이 지난 버전을 지우지 못했을 때 1:1 대화 저장 메시지 아래에 뜨는 안내의 부탁 부분(관리 안내·체크리스트가 같은 글을 인용, R5U-3) */
export const USER_VERSIONS_TEACHER_ASK = `관리자에게 ⚙️ 관리 › 파일·연결의 ‘${USER_VERSIONS_BUTTON}’를 부탁해 주세요`;

/**
 * 사용자 설정 파일 지난 버전 확인 문구(R3F-16·R4U-5): 범위(모든 선생님 파일)·되돌릴 수 없음을 말한다.
 * canAsk = 웹 버전(Microsoft 권한 확인 창이 뜰 수 있음)일 때만 권한 창 문장
 */
export function userVersionsAsk(canAsk: boolean = true): string {
  return (
    '앱 설정 폴더 › 사용자 설정 폴더에 있는 모든 선생님 설정 파일의 지난 버전(버전 기록)을 지웁니다. 지금 내용은 그대로 남습니다.\n' +
    '• 예전에 저장한 1:1 대화가 지난 버전에 남아 다른 선생님도 볼 수 있어 지우는 것입니다.\n' +
    '• 지운 버전은 사이트 휴지통으로 가며, 휴지통에서 비우면 되살릴 수 없습니다.\n' +
    (canAsk ? "• Microsoft 권한 확인 창이 뜨면 '동의'를 눌러 주세요.\n" : '') +
    '지울까요?'
  );
}

/** 결과 수준: ok = 다 됨, warn = 일부 못 지움(할 일 있음), err = 하나도 못 지움(R4U-5) */
export type VersionsLevel = 'ok' | 'warn' | 'err';

/** 사용자 설정 파일 지난 버전 정리 결과 문구(R3F-16·R4U-5) */
export function userVersionsResultText(r: IFolderVersionsResult): { ok: boolean; level: VersionsLevel; text: string } {
  const total = r.done + r.none + r.manual.length;
  if (!total) return { ok: true, level: 'ok', text: '사용자 설정 폴더에 파일이 없습니다. 지울 것이 없습니다.' };
  const head = `${total}개 파일 중 ${r.done}개의 지난 버전을 지웠습니다${r.none ? `(지울 버전이 없던 파일 ${r.none}개)` : ''}.`;
  const bin = r.done ? ' 지운 버전은 사이트 휴지통으로 갑니다. 사이트 설정 › 휴지통(1단계·2단계)에서 이름 뒤에 버전 번호가 붙은 항목도 지워 주세요.' : '';
  if (!r.manual.length) return { ok: true, level: 'ok', text: head + bin };
  const names = r.manual.slice(0, 5).join(', ') + (r.manual.length > 5 ? ` 외 ${r.manual.length - 5}개` : '');
  return {
    ok: false,
    // 일부라도 지웠으면 '할 일'(노랑), 하나도 못 지웠으면 실패(빨강)
    level: r.done + r.none > 0 ? 'warn' : 'err',
    text: `${head}${bin} ${r.manual.length}개 파일(${names})은 지우지 못했습니다(권한 또는 Microsoft 권한 동의가 없음). SharePoint에서 그 파일의 ⋯ › 버전 기록 › 모든 버전 삭제로 지워 주세요.`
  };
}

/**
 * 관리자가 손으로 지난 버전을 지우는 방법(선생님이 지울 수 없을 때, R2F-11). 안내 화면·도움말이 같이 쓴다.
 * 지운 버전은 사이트 휴지통으로 가므로 휴지통(1단계·2단계)에서도 비워야 내용이 남지 않는다.
 */
export const LEGACY_VERSIONS_ADMIN_STEPS: string[] = [
  'SharePoint 사이트의 문서 라이브러리에서 앱 설정 폴더(00. 앱 설정) › 사용자 설정 폴더를 엽니다.',
  '파일을 하나 골라 ⋯ › 버전 기록을 열고 맨 위 모든 버전 삭제를 누릅니다(지금 버전은 남습니다). 파일마다 되풀이합니다.',
  '사이트 설정 › 휴지통에서 지운 버전(이름 뒤에 버전 번호)을 고르고 삭제, 2단계 휴지통에서도 한 번 더 삭제합니다.',
  '파일이 많으면 PnP PowerShell로: 폴더의 파일마다 Remove-PnPFileVersion -Url <파일 주소> -All -Force. 그 뒤 휴지통에서는 이 버전들만 골라 지웁니다(휴지통 전체 비우기는 다른 분이 지운 파일까지 없애므로 하지 않습니다).'
];

/**
 * 앱을 열 때 한 번(1:1 대화를 열지 않는 선생님도): 공용 사용자 설정에 옛 '저장한 메시지'가 남아 있으면 본인 폴더로 옮기고 공용 쪽에서 지운다.
 * 옛 목록이 없으면 옮기지 않는다. 옮기지 못하면 공용 쪽을 그대로 둔다(다음에 다시 옮김, 잃지 않게).
 * 옮긴 뒤에는 그 파일의 지난 판도 지운다(못 지우면 다음에 다시 해 보고, 화면에 관리자 안내).
 */
export async function migrateLegacySaved(graph: Graph): Promise<boolean> {
  const legacy = legacySaved();
  if (!legacy.length) {
    // 옮긴 뒤 판 정리를 끝내지 못했던 분: 다시 해 본다(표시가 없으면 아무것도 부르지 않음)
    await cleanLegacyVersions(graph).catch(() => undefined);
    return false;
  }
  const r = await new SavedMsgStore(graph).load(legacy);
  if (r.migrated) {
    clearLegacySaved();
    await cleanLegacyVersions(graph).catch(() => undefined);
  }
  return r.migrated;
}
