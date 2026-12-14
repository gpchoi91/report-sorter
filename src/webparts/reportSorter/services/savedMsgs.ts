import { Graph } from './graph';
import type { ISavedMsg } from './directChat';
import { IStoreLocation, readJsonTagged, updateJson, userGet, userSet } from './store';

/**
 * 1:1 대화에서 '저장한 메시지'를 두는 곳: 로그인한 선생님 본인 OneDrive의 앱 폴더(/me/drive/special/approot).
 * 예전에는 공용 앱 설정 폴더의 사용자 설정 파일(모든 선생님이 열 수 있는 곳)에 두었다.
 * 개인 대화 내용이라 본인 폴더에만 두고, 본인 폴더를 못 쓰면 공용 폴더로 돌아가지 않는다(이 창에서만 유지).
 */

/** 앱 폴더는 같은 회사의 다른 SharePoint 앱과 함께 쓰일 수 있어 하위 폴더에 둔다 */
export const SAVED_REL = 'report-sorter/saved-messages.json';
/** 저장한 메시지 최대 수(최근 것만 남김) */
export const SAVED_MAX = 200;

interface ISavedFile {
  v: 1;
  items: ISavedMsg[];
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

/** 옛 공용 파일의 목록을 합친다(겹치면 지금 것 우선, 저장한 때가 최근인 것 먼저, 최근 max개만) */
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

/** 본인 OneDrive 앱 폴더에 저장한 메시지를 읽고 쓴다 */
export class SavedMsgStore {
  private loc: Promise<IStoreLocation> | undefined;

  constructor(private graph: Graph) {}

  /** 본인 OneDrive 앱 폴더(없으면 Graph가 만든다). 실패하면 다음에 다시 찾는다 */
  private where(): Promise<IStoreLocation> {
    if (!this.loc) {
      this.loc = this.graph
        .call<{ id: string; parentReference?: { driveId?: string } }>('GET', '/me/drive/special/approot?$select=id,parentReference')
        .then(async (it) => {
          if (!it || !it.id) throw new Error('내 OneDrive 앱 폴더를 찾지 못했습니다.');
          const driveId = (it.parentReference && it.parentReference.driveId) || (await this.graph.myDriveId());
          return { driveId, folderId: it.id };
        });
    }
    // 실패하면 다음에 다시 찾는다(로그인·망이 잠깐 안 됐을 수 있음)
    return this.loc.catch((e) => {
      this.loc = undefined;
      throw e;
    });
  }

  /** 목록 읽기 */
  public async list(): Promise<ISavedMsg[]> {
    const loc = await this.where();
    return savedItems((await readJsonTagged<ISavedFile>(this.graph, loc, SAVED_REL)).value);
  }

  /**
   * 목록을 바꿔 저장한다(그사이 다른 기기가 바꿨으면 최신 목록에 다시 적용). 저장한 뒤의 목록을 돌려준다.
   * 실패하면 예외(공용 폴더로 돌아가지 않는다).
   */
  public async update(fn: (list: ISavedMsg[]) => ISavedMsg[]): Promise<ISavedMsg[]> {
    const loc = await this.where();
    let out: ISavedMsg[] = [];
    await updateJson<ISavedFile>(this.graph, loc, SAVED_REL, (cur) => {
      const before = savedItems(cur);
      out = fn(before);
      // 바뀐 것이 없으면 쓰지 않는다(파일이 없고 목록도 비었으면 만들지 않음)
      if (JSON.stringify(before) === JSON.stringify(out)) return undefined;
      return { v: 1, items: out };
    });
    return out;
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

/**
 * 앱을 열 때 한 번(1:1 대화를 열지 않는 선생님도): 공용 사용자 설정에 옛 '저장한 메시지'가 남아 있으면 본인 폴더로 옮기고 공용 쪽에서 지운다.
 * 옛 목록이 없으면 아무것도 부르지 않는다. 옮기지 못하면 공용 쪽을 그대로 둔다(다음에 다시 옮김, 잃지 않게).
 */
export async function migrateLegacySaved(graph: Graph): Promise<boolean> {
  const legacy = userGet('savedMsgs');
  if (!legacy || !legacy.length) return false;
  const r = await new SavedMsgStore(graph).load(legacy);
  if (r.migrated) userSet('savedMsgs', undefined);
  return r.migrated;
}
