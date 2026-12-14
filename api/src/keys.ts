/**
 * 접속 키 기록. 저장소에는 키 해시를 이름으로 한 파일과 목록(index)만 둔다.
 * 키 기록에는 만든 사람(로그인한 계정)과 암호화된 로그인 유지 토큰이 들어 있다.
 */
import { IStore } from './blob';
import { KeyRole, hashKey, newApiKey, roleOfKey, seal, unseal } from './secret';

export interface IKeyRecord {
  id: string;
  role: KeyRole;
  email: string;
  name: string;
  oid?: string;
  label?: string;
  createdAt: string;
  /** 리프레시 토큰을 마지막으로 저장한 때 */
  savedAt: string;
  refresh: string;
}

export interface IKeyInfo {
  id: string;
  role: KeyRole;
  email: string;
  name: string;
  label?: string;
  createdAt: string;
}

const INDEX = 'keys/index.json';
/** 목록 쓰기가 겹칠 때 다시 해 볼 횟수 */
const INDEX_TRIES = 8;
type IIndexRow = IKeyInfo & { hash: string };
const rec = (hash: string): string => `keys/${hash}.json`;
/** 목록에 보이는 짧은 id(해시 앞 12자) */
export const shortId = (hash: string): string => hash.slice(0, 12);

export class KeyBook {
  constructor(private store: IStore, private tokenKey: Buffer) {}

  public async list(): Promise<(IKeyInfo & { hash: string })[]> {
    const t = await this.store.get(INDEX);
    return t ? (JSON.parse(t) as (IKeyInfo & { hash: string })[]) : [];
  }

  /**
   * 목록 고치기: 읽고-고치고-쓰는 사이에 다른 요청(또는 다른 인스턴스)이 먼저 썼으면
   * 버전 표시(ETag)가 달라 쓰기가 거절되고, 다시 읽어 다시 고친다. 그래서 한쪽 줄이 사라지지 않는다.
   */
  private async updateIndex(fn: (list: IIndexRow[]) => IIndexRow[]): Promise<void> {
    for (let i = 0; i < INDEX_TRIES; i++) {
      const cur = await this.store.getTagged(INDEX);
      const list = cur ? (JSON.parse(cur.text) as IIndexRow[]) : [];
      const next = fn(list);
      if (await this.store.putIf(INDEX, JSON.stringify(next, null, 1), cur ? cur.etag : null)) return;
      await new Promise((r) => setTimeout(r, 20 + Math.floor(Math.random() * 80) * (i + 1)));
    }
    throw new Error('키 목록을 고치지 못했습니다(다른 요청과 겹침). 잠시 뒤에 다시 해 주세요.');
  }

  /** 새 키를 만들고 원문을 돌려준다(원문은 어디에도 저장하지 않음) */
  public async create(o: { role: KeyRole; email: string; name: string; oid?: string; label?: string; refreshToken: string }): Promise<{ key: string; info: IKeyInfo }> {
    const key = newApiKey(o.role);
    const hash = hashKey(key);
    const now = new Date().toISOString();
    const r: IKeyRecord = {
      id: shortId(hash),
      role: o.role,
      email: o.email,
      name: o.name,
      oid: o.oid,
      label: o.label,
      createdAt: now,
      savedAt: now,
      refresh: seal(o.refreshToken, this.tokenKey)
    };
    await this.store.put(rec(hash), JSON.stringify(r));
    const info: IKeyInfo = { id: r.id, role: r.role, email: r.email, name: r.name, label: r.label, createdAt: now };
    try {
      await this.updateIndex((list) => list.filter((k) => k.hash !== hash).concat([{ ...info, hash }]));
    } catch (e) {
      // 목록에 못 올린 키는 관리자가 볼 수도 지울 수도 없으니 내주지 않는다
      await this.store.remove(rec(hash)).catch(() => undefined);
      throw e;
    }
    return { key, info };
  }

  /** 키 원문으로 기록 찾기(모양이 틀리거나 없으면 undefined) */
  public async find(key: string): Promise<{ hash: string; record: IKeyRecord; refreshToken: string } | undefined> {
    const role = roleOfKey(key);
    if (!role) return undefined;
    const hash = hashKey(key);
    const t = await this.store.get(rec(hash));
    if (!t) return undefined;
    const record = JSON.parse(t) as IKeyRecord;
    if (record.role !== role) return undefined;
    return { hash, record, refreshToken: unseal(record.refresh, this.tokenKey) };
  }

  /** 해시로 기록 찾기(서버 안에서만) */
  public async findByHash(hash: string): Promise<{ record: IKeyRecord; refreshToken: string } | undefined> {
    if (!/^[0-9a-f]{64}$/.test(hash)) return undefined;
    const t = await this.store.get(rec(hash));
    if (!t) return undefined;
    const record = JSON.parse(t) as IKeyRecord;
    return { record, refreshToken: unseal(record.refresh, this.tokenKey) };
  }

  /** 새 리프레시 토큰 저장(하루에 한 번 정도만 부른다) */
  public async rotate(hash: string, record: IKeyRecord, refreshToken: string): Promise<void> {
    const next: IKeyRecord = { ...record, refresh: seal(refreshToken, this.tokenKey), savedAt: new Date().toISOString() };
    await this.store.put(rec(hash), JSON.stringify(next));
  }

  /** 짧은 id로 키 지우기. 지운 키 정보(없으면 undefined) */
  public async revoke(id: string): Promise<IKeyInfo | undefined> {
    const hit = (await this.list()).find((k) => k.id === id);
    if (!hit) return undefined;
    await this.revokeHash(hit.hash);
    const { hash: _h, ...info } = hit;
    return info;
  }

  /**
   * 해시로 키 지우기(키를 가진 본인이 지울 때). 목록에 없어도 기록 파일을 지운다.
   * 지운 뒤에도 기록이 남아 있으면 오류(지웠다고 거짓으로 답하지 않게)
   */
  public async revokeHash(hash: string): Promise<void> {
    if (!/^[0-9a-f]{64}$/.test(hash)) throw new Error('키 모양이 맞지 않습니다.');
    await this.store.remove(rec(hash));
    if ((await this.store.get(rec(hash))) !== undefined) throw new Error('키를 지우지 못했습니다. 잠시 뒤에 다시 해 주세요.');
    await this.updateIndex((list) => list.filter((k) => k.hash !== hash));
  }
}
