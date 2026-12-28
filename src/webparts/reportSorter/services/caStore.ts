import { ICaDraft, emptyDraft, nextYear, readDraft } from './classAssign';
import { envName } from './env';
import { Graph, isStatus } from './graph';
import { SAVED_DIR, myAppFolder } from './savedMsgs';
import { IJsonTag, isStoreConflict, readJsonTagged, writeJson, writeJsonIf } from './store';

/**
 * 반 배정 저장: 담당자 본인 OneDrive의 앱 자료 폴더(시간표 짜기 초안과 같은 곳)에만 둔다. 학교 공용 폴더, 서버, 사용 기록에는 넣지 않는다.
 * 지금 하던 것(now)과 '저장하기'로 남긴 것(saved)이 한 파일에 있다.
 */
export interface ICaSaved {
  id: string;
  name: string;
  /** 저장한 때(ISO) */
  at: string;
  /** 확정 표시 */
  fixed?: boolean;
  draft: ICaDraft;
}
export interface ICaFile {
  v: 1;
  now: ICaDraft;
  /** 지금 하던 것이 저장한 어느 것을 열어 고치는 중인지 */
  from?: string;
  saved: ICaSaved[];
}
export const SAVED_MAX = 20;
export const emptyFile = (): ICaFile => ({ v: 1, now: emptyDraft(nextYear()), saved: [] });

export const caFileName = (): string => `${envName('반 배정')}.json`;
/** 지울 때 잠깐 쓰는 이름(도중에 끊겨도 명단이 사라지지 않게) */
const spareName = (): string => `${envName('반 배정 옮기는 중')}.json`;
export const caWhere = (): string => `내 원드라이브 › ${SAVED_DIR.split('/').join(' › ')} › ${caFileName()}`;

export function readFile(x: unknown): ICaFile | undefined {
  if (!x || typeof x !== 'object') return undefined;
  const o = x as Partial<ICaFile>;
  const now = readDraft(o.now);
  if (o.v !== 1 || !now || !Array.isArray(o.saved)) return undefined;
  const saved: ICaSaved[] = [];
  for (const s of o.saved as Partial<ICaSaved>[]) {
    const draft = s && readDraft(s.draft);
    // 하나라도 못 읽으면 멈춘다(다시 저장할 때 조용히 사라지지 않게)
    if (!draft || typeof s.id !== 'string' || typeof s.name !== 'string') return undefined;
    saved.push({ id: s.id, name: s.name, at: typeof s.at === 'string' ? s.at : '', draft, ...(s.fixed ? { fixed: true } : {}) });
  }
  return { v: 1, now, saved, ...(typeof o.from === 'string' && saved.some((s) => s.id === o.from) ? { from: o.from } : {}) };
}

export class CaStore {
  private tag: IJsonTag | undefined;
  constructor(private graph: Graph) {}

  /** 저장해 둔 것. 없으면 undefined. 읽을 수 없는 파일이면 오류(덮어써서 잃지 않게) */
  public async load(): Promise<ICaFile | undefined> {
    const loc = await myAppFolder(this.graph);
    const r = await readJsonTagged<unknown>(this.graph, loc, caFileName());
    this.tag = r.tag;
    let v = r.value;
    // 지우던 도중에 끊겼으면 옮기던 파일에 남아 있다
    if (v === undefined) v = (await readJsonTagged<unknown>(this.graph, loc, spareName())).value;
    if (v === undefined) return undefined;
    const f = readFile(v);
    if (!f) throw new Error(`저장해 둔 반 배정을 읽을 수 없습니다. ${caWhere()} 파일의 이름을 바꿔 두고 다시 열면 새로 시작합니다.`);
    return f;
  }
  /** 읽은 뒤 다른 창에서 먼저 저장했으면 StoreConflictError(덮어쓰지 않음) */
  public async save(f: ICaFile): Promise<void> {
    this.tag = await writeJsonIf(this.graph, await myAppFolder(this.graph), caFileName(), f, this.tag);
  }
  /**
   * 성적과 분리 목록을 지운 내용으로 바꾸고, 파일의 지난 판에도 남지 않게 예전 파일을 휴지통을 거치지 않고 지운 뒤 새로 쓴다.
   * 새 내용을 다른 이름으로 먼저 써 두므로 도중에 끊겨도 명단은 남는다.
   * 'gone' = 지난 판까지 지움, 'left' = 지우는 길이 막혀 지난 판이나 휴지통에 남을 수 있음,
   * 'again' = 지웠지만 새 내용을 아직 제 이름으로 못 씀(옮기던 파일에 있음, 다시 저장하면 됨)
   */
  public async wipe(f: ICaFile): Promise<'gone' | 'left' | 'again'> {
    const loc = await myAppFolder(this.graph);
    // 먼저 지금 파일을 새 내용으로(다른 창에서 바꿨으면 여기서 멈춘다)
    await this.save(f);
    const id = this.tag && this.tag.itemId;
    if (!id) return 'left';
    try {
      await writeJson(this.graph, loc, spareName(), f);
    } catch {
      return 'left';
    }
    let how: 'gone' | 'left' = 'left';
    try {
      await this.graph.call('POST', `/drives/${loc.driveId}/items/${id}/permanentDelete`);
      how = 'gone';
    } catch (e) {
      if (isStatus(e, 404)) how = 'gone';
      // 답만 못 받았고 실은 지워졌을 수 있다. 정말 없으면 새로 써야 명단이 남는다
      else {
        const still = await readJsonTagged<unknown>(this.graph, loc, caFileName()).then(
          (r) => r.value !== undefined,
          () => undefined
        );
        // 있는지조차 모르면 옮기던 파일을 남겨 둔다
        if (still === undefined) return 'left';
        if (!still) how = 'gone';
      }
    }
    if (how === 'gone') {
      this.tag = undefined;
      let ok = false;
      for (let i = 0; i < 3 && !ok; i++) {
        try {
          this.tag = await writeJsonIf(this.graph, loc, caFileName(), f, undefined);
          ok = true;
        } catch (e) {
          if (!isStoreConflict(e)) continue;
          // 앞에서 못 받은 답이 실은 저장된 것이면 이어 쓰고, 다른 창이 쓴 것이면 알린다
          const r = await readJsonTagged<unknown>(this.graph, loc, caFileName());
          if (JSON.stringify(r.value) !== JSON.stringify(f)) throw e;
          this.tag = r.tag;
          ok = true;
        }
      }
      if (!ok) return 'again';
    }
    // 옮기던 파일은 치운다(성적이 없는 내용이라 휴지통에 가도 됨)
    const spare = await readJsonTagged<unknown>(this.graph, loc, spareName()).catch(() => undefined);
    if (spare && spare.tag) await this.graph.call('DELETE', `/drives/${loc.driveId}/items/${spare.tag.itemId}`).catch(() => undefined);
    return how;
  }
}
