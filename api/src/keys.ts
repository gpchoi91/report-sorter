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
const rec = (hash: string): string => `keys/${hash}.json`;
/** 마지막으로 쓴 때(키 기록과 따로 둬서 리프레시 토큰 저장과 겹치지 않게) */
const used = (hash: string): string => `keys-used/${hash}.json`;
/** 목록에 보이는 짧은 id(해시 앞 12자) */
export const shortId = (hash: string): string => hash.slice(0, 12);

export class KeyBook {
  constructor(private store: IStore, private tokenKey: Buffer) {}

  public async list(): Promise<(IKeyInfo & { hash: string })[]> {
    const t = await this.store.get(INDEX);
    return t ? (JSON.parse(t) as (IKeyInfo & { hash: string })[]) : [];
  }

  private async saveIndex(list: (IKeyInfo & { hash: string })[]): Promise<void> {
    await this.store.put(INDEX, JSON.stringify(list, null, 1));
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
    const list = await this.list();
    const info: IKeyInfo = { id: r.id, role: r.role, email: r.email, name: r.name, label: r.label, createdAt: now };
    list.push({ ...info, hash });
    await this.saveIndex(list);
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

  /** 이 키를 지금 썼다고 적기(서버가 한 시간에 한 번 정도만 부른다) */
  public async touch(hash: string): Promise<void> {
    await this.store.put(used(hash), JSON.stringify({ at: new Date().toISOString() }));
  }

  /** 마지막으로 쓴 때(기록이 없으면 undefined) */
  public async usedAt(hash: string): Promise<string | undefined> {
    const t = await this.store.get(used(hash));
    if (!t) return undefined;
    try {
      return String((JSON.parse(t) as { at?: string }).at || '') || undefined;
    } catch {
      return undefined;
    }
  }

  /** 목록 + 마지막으로 쓴 때(해시는 빼고) */
  public async listWithUse(): Promise<(IKeyInfo & { usedAt?: string })[]> {
    const list = await this.list();
    return Promise.all(list.map(async ({ hash, ...k }) => ({ ...k, usedAt: await this.usedAt(hash) })));
  }

  /** 짧은 id로 키 지우기. 지운 키 정보(없으면 undefined) */
  public async revoke(id: string): Promise<IKeyInfo | undefined> {
    const list = await this.list();
    const hit = list.find((k) => k.id === id);
    if (!hit) return undefined;
    await this.store.remove(rec(hit.hash));
    await this.store.remove(used(hit.hash)).catch(() => undefined);
    await this.saveIndex(list.filter((k) => k.id !== id));
    const { hash: _h, ...info } = hit;
    return info;
  }
}
