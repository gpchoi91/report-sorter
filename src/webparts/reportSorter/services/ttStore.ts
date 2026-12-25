/**
 * 시간표 짜기 초안 저장: 짜는 선생님 본인 OneDrive의 앱 자료 폴더(자리표와 같은 곳)에만 둔다.
 * 지금 쓰는 시간표(선생님 통합 자료)와는 다른 파일이라 바뀌지 않고, 새 권한도 필요 없다.
 */
import { envName } from './env';
import { Graph } from './graph';
import { SAVED_DIR, myAppFolder } from './savedMsgs';
import { IJsonTag, readJsonTagged, writeJsonIf } from './store';
import { ITtDraft, readDraft } from './ttMake';

/** 파일 이름(테스트 주소는 따로) */
export const ttFileName = (): string => `${envName('시간표 짜기')}.json`;
export const ttWhere = (): string => `내 원드라이브 › ${SAVED_DIR.split('/').join(' › ')} › ${ttFileName()}`;

export class TtStore {
  private tag: IJsonTag | undefined;
  constructor(private graph: Graph) {}

  /** 저장해 둔 초안. 없으면 undefined. 읽을 수 없는 파일이면 오류(덮어써서 잃지 않게) */
  public async load(): Promise<ITtDraft | undefined> {
    const r = await readJsonTagged<unknown>(this.graph, await myAppFolder(this.graph), ttFileName());
    this.tag = r.tag;
    if (r.value === undefined) return undefined;
    const d = readDraft(r.value);
    if (!d) throw new Error(`저장해 둔 초안을 읽을 수 없습니다. ${ttWhere()} 파일의 이름을 바꿔 두고 다시 열면 새로 시작합니다.`);
    return d;
  }
  /** 읽은 뒤 다른 창에서 먼저 저장했으면 StoreConflictError(덮어쓰지 않음) */
  public async save(d: ITtDraft): Promise<void> {
    this.tag = await writeJsonIf(this.graph, await myAppFolder(this.graph), ttFileName(), d, this.tag);
  }
}
