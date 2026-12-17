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
  /** 마지막으로 쓴 때(하루에 한 번만 적음, TOUCH_EVERY_MS) */
  lastUsedAt?: string;
  /** Claude 커넥터로 만든 키면 'connector'와 그 클라이언트 id */
  via?: 'connector';
  clientId?: string;
  refresh: string;
}

export interface IKeyInfo {
  id: string;
  role: KeyRole;
  email: string;
  name: string;
  label?: string;
  createdAt: string;
  oid?: string;
  via?: 'connector';
  clientId?: string;
  lastUsedAt?: string;
}

/**
 * 키를 쓸 수 있는 기간: 만든 학년도가 끝날 때까지(3월 1일 시작 학년도의 마지막 날, 2026학년도는 2027-02-28까지. 2026-12-17 선생님 결정).
 * 키가 새어 나가도, 선생님이 다른 학교로 가셔도 학년도가 끝나면 저절로 못 쓴다. 새 학년도에 다시 만든다.
 * 이미 만든 키도 만든 날로 같은 규칙을 따른다
 */
const KST_MS = 9 * 60 * 60 * 1000;
/** 이 시각이 속한 학년도(한국 시각, 3월 1일 시작) */
export function schoolYearAt(ms: number): number {
  const d = new Date(ms + KST_MS);
  return d.getUTCMonth() >= 2 ? d.getUTCFullYear() : d.getUTCFullYear() - 1;
}
/** 키가 끝나는 때: 만든 학년도 다음 해 3월 1일 0시(한국 시각). 만든 날을 모르면 0 */
export function keyExpiresAt(createdAt: string): number {
  const made = Date.parse(String(createdAt || ''));
  if (!isFinite(made)) return 0;
  return Date.UTC(schoolYearAt(made) + 1, 2, 1) - KST_MS;
}
/** 화면에 보일 마지막 날(YYYY-MM-DD, 한국 시각) */
export function keyLastDay(createdAt: string): string {
  const until = keyExpiresAt(createdAt);
  return until ? new Date(until - 1 + KST_MS).toISOString().slice(0, 10) : '';
}
/** 키가 끝났는지 볼 때 쓰는 시계(시험에서 날짜를 고정하려고 따로 둠) */
export const keyClock = { now: (): number => Date.now() };
export function keyExpired(rec: { createdAt: string }, now: number = keyClock.now()): boolean {
  const until = keyExpiresAt(rec.createdAt);
  // 만든 날을 알 수 없는 기록은 끝난 것으로 본다
  return !until || now >= until;
}

/** 마지막 사용 시각을 다시 적는 간격. 키 기록(리프레시 토큰이 든 파일)을 고쳐 쓰므로 하루에 한 번만 */
export const TOUCH_EVERY_MS = 24 * 60 * 60 * 1000;

/**
 * 2.3.6 서버가 Claude 커넥터를 연결할 때 만든 키(R8F-4): via·clientId 없이 이름표만 '<클라이언트 이름> 커넥터'.
 * 2.4.0(2026-12-15 운영)부터는 커넥터 키에 via를 적으므로, 이름표가 '커넥터'로 끝나고 via가 없으며 그 전에 만든 키만 이렇게 본다
 * (선생님이 키 만들기 화면에서 이름표를 '… 커넥터'로 적은 보통 키를 새로 잘못 보지 않게, 이 날 뒤에 만든 키는 넣지 않음).
 * 운영 API 2.4.0은 2026-12-15 15:37(한국 시각)에 올라가 이 기준일보다 앞이다(10회차 R10F-8 확인).
 * 이 키는 어느 Claude 연결(클라이언트)의 것인지 알 수 없어 다시 연결해도 지우지 않고 내 키·/keys에 '앱 2.3.6 때 만든 Claude 커넥터 키로 보임'만 표시한다(R10C-3)
 */
export const OLD_CONNECTOR_BEFORE = '2026-12-16T00:00:00+09:00';
export function isOldConnectorKey(k: { via?: string; label?: string; createdAt?: string }): boolean {
  if (k.via) return false;
  const made = Date.parse(String(k.createdAt || ''));
  return /커넥터$/.test(String(k.label || '').trim()) && isFinite(made) && made < Date.parse(OLD_CONNECTOR_BEFORE);
}

const INDEX = 'keys/index.json';
/** 목록 쓰기가 겹칠 때 다시 해 볼 횟수 */
const INDEX_TRIES = 8;
type IIndexRow = IKeyInfo & { hash: string };
const rec = (hash: string): string => `keys/${hash}.json`;
/**
 * 예전(2026-12-15 PR 97) 서버가 마지막 사용 시각을 따로 적던 곳. 지금은 키 기록의 lastUsedAt에 적고(ETag로 겹침 막음, 지운 키는 되살리지 않음),
 * 이곳은 그때 적힌 값을 읽기만 하고 키를 지울 때 함께 지운다.
 */
const oldUsed = (hash: string): string => `keys-used/${hash}.json`;
/** 목록에 보이는 짧은 id(해시 앞 12자) */
export const shortId = (hash: string): string => hash.slice(0, 12);

export class KeyBook {
  constructor(private store: IStore, private tokenKey: Buffer) {}

  public async list(): Promise<(IKeyInfo & { hash: string })[]> {
    const t = await this.store.get(INDEX);
    return t ? (JSON.parse(t) as (IKeyInfo & { hash: string })[]) : [];
  }

  /** 목록 + 기록에 적힌 마지막 사용 시각(관리자 키 목록·키 목록 화면·내 키용). 예전 keys-used/ 기록이 더 늦으면 그 값 */
  public async listWithUse(): Promise<(IKeyInfo & { hash: string })[]> {
    const rows = await this.list();
    const out: (IKeyInfo & { hash: string })[] = [];
    const at = async (name: string, pick: (v: Record<string, unknown>) => unknown): Promise<string | undefined> => {
      const t = await this.store.get(name).catch(() => undefined);
      try {
        const v = t ? pick(JSON.parse(t) as Record<string, unknown>) : undefined;
        return typeof v === 'string' && v ? v : undefined;
      } catch {
        return undefined;
      }
    };
    for (let i = 0; i < rows.length; i += 8) {
      const part = await Promise.all(
        rows.slice(i, i + 8).map(async (r) => {
          const [a, b] = await Promise.all([at(rec(r.hash), (v) => v.lastUsedAt), at(oldUsed(r.hash), (v) => v.at)]);
          const used = a && b ? (Date.parse(b) > Date.parse(a) ? b : a) : a || b;
          return used ? { ...r, lastUsedAt: used } : r;
        })
      );
      out.push(...part);
    }
    return out;
  }

  /**
   * 한 사람의 키(키 만들기 화면의 '내 키 보기·지우기'). Microsoft 계정 id(oid)가 같거나, oid가 없는 옛 줄은 이메일이 같으면.
   * 키의 이메일은 '메일(없으면 로그인 이름)'이고 로그인 화면에서 아는 것은 로그인 이름(UPN)일 수 있어,
   * 둘이 다른 분도 옛 키를 찾게 aliases(메일·로그인 이름)까지 맞춰 본다(R2C-11).
   * oid가 없는 옛 줄에는 oid를 채우지 않는다(R3C-14): 그 메일이 나중에 다른 분께 다시 배정되면 먼저 들어온 분의 oid가 찍혀
   * 키를 넘겨받게 되기 때문. 이런 줄은 legacy로 표시해 화면에 '예전 키(메일로 찾음)'로 보인다.
   */
  public async ownedBy(who: { email: string; oid?: string; aliases?: string[] }): Promise<(IKeyInfo & { hash: string; legacy?: boolean })[]> {
    const mails = [who.email].concat(who.aliases || []).map((x) => String(x || '').trim().toLowerCase()).filter((x) => !!x);
    const rows = await this.listWithUse();
    const out: (IKeyInfo & { hash: string; legacy?: boolean })[] = [];
    for (const r of rows) {
      let oid = r.oid;
      if (!oid) {
        const t = await this.store.get(rec(r.hash)).catch(() => undefined);
        try {
          oid = t ? (JSON.parse(t) as IKeyRecord).oid : undefined;
        } catch {
          oid = undefined;
        }
      }
      if (oid) {
        if (who.oid && oid === who.oid) out.push(r);
        // oid가 있는 키는 oid로만(메일이 같아도 다른 분일 수 있음). 이쪽 oid를 모를 때만 메일로
        else if (!who.oid && mails.indexOf(r.email.toLowerCase()) >= 0) out.push(r);
      } else if (mails.indexOf(r.email.toLowerCase()) >= 0) out.push({ ...r, legacy: true });
    }
    return out;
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
  public async create(o: {
    role: KeyRole;
    email: string;
    name: string;
    oid?: string;
    label?: string;
    refreshToken: string;
    via?: 'connector';
    clientId?: string;
  }): Promise<{ key: string; info: IKeyInfo }> {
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
      ...(o.via ? { via: o.via, clientId: o.clientId } : {}),
      refresh: seal(o.refreshToken, this.tokenKey)
    };
    await this.store.put(rec(hash), JSON.stringify(r));
    const info: IKeyInfo = { id: r.id, role: r.role, email: r.email, name: r.name, label: r.label, createdAt: now, ...(o.oid ? { oid: o.oid } : {}), ...(o.via ? { via: o.via, clientId: o.clientId } : {}) };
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

  /**
   * 기록 고치기(새 리프레시 토큰·마지막 사용 시각). 그새 지운 키는 다시 만들지 않는다:
   * 읽을 때의 버전(ETag)일 때만 쓰고, 기록이 없으면 false(지워진 키).
   */
  private async updateRecord(hash: string, fn: (r: IKeyRecord) => IKeyRecord | undefined): Promise<boolean> {
    for (let i = 0; i < 4; i++) {
      const cur = await this.store.getTagged(rec(hash));
      if (!cur) return false;
      const next = fn(JSON.parse(cur.text) as IKeyRecord);
      if (!next) return true;
      if (await this.store.putIf(rec(hash), JSON.stringify(next), cur.etag)) return true;
    }
    return true;
  }

  /** 새 리프레시 토큰 저장(하루에 한 번 정도만 부른다). 그새 지운 키면 false(되살리지 않음) */
  public rotate(hash: string, refreshToken: string): Promise<boolean> {
    return this.updateRecord(hash, (r) => ({ ...r, refresh: seal(refreshToken, this.tokenKey), savedAt: new Date().toISOString() }));
  }

  /** 마지막 사용 시각 적기(TOUCH_EVERY_MS에 한 번만 실제로 씀). 지운 키는 되살리지 않음 */
  public touch(hash: string, now = Date.now()): Promise<boolean> {
    return this.updateRecord(hash, (r) => (r.lastUsedAt && now - Date.parse(r.lastUsedAt) < TOUCH_EVERY_MS ? undefined : { ...r, lastUsedAt: new Date(now).toISOString() }));
  }

  /**
   * 키 목록(index)과 실제 키 기록(keys/*.json) 맞추기.
   * orphans: 기록은 있는데 목록에 없는 키(예전 목록 쓰기 경쟁으로 빠진 키 — 관리자 목록에 안 보이고 admin-key-revoke로도 못 지움)
   * dangling: 목록에는 있는데 기록이 없는 줄(이미 못 쓰는 키)
   * fix면 빠진 키를 목록에 다시 넣고 빈 줄을 지운다.
   */
  public async reconcile(fix: boolean): Promise<{ orphans: IKeyInfo[]; dangling: IKeyInfo[]; fixed: boolean }> {
    const files = (await this.store.list('keys/')).map((f) => /^keys\/([0-9a-f]{64})\.json$/.exec(f.name)).filter((m): m is RegExpExecArray => !!m).map((m) => m[1]);
    const rows = await this.list();
    const inIndex = new Set(rows.map((r) => r.hash));
    const onDisk = new Set(files);
    const orphans: IIndexRow[] = [];
    for (const h of files.filter((x) => !inIndex.has(x))) {
      const t = await this.store.get(rec(h));
      if (!t) continue;
      try {
        const r = JSON.parse(t) as IKeyRecord;
        orphans.push({ id: shortId(h), role: r.role, email: r.email, name: r.name, label: r.label, createdAt: r.createdAt, ...(r.oid ? { oid: r.oid } : {}), ...(r.via ? { via: r.via, clientId: r.clientId } : {}), ...(r.lastUsedAt ? { lastUsedAt: r.lastUsedAt } : {}), hash: h });
      } catch {
        // 깨진 기록은 키로 쓸 수 없으니 목록에 넣지 않고 알리기만
        orphans.push({ id: shortId(h), role: 'teacher', email: '?', name: '(읽을 수 없는 기록)', createdAt: '', hash: h });
      }
    }
    // 목록을 읽은 사이 새로 만든 키(기록을 먼저 쓰고 목록에 올림)는 파일 목록에 없을 수 있다:
    // 빈 줄로 보기 전에 기록이 정말 없는지 하나씩 다시 읽는다(R2C-10: 새 키가 목록에서 빠지지 않게)
    const dangling: IIndexRow[] = [];
    for (const r of rows.filter((x) => !onDisk.has(x.hash))) {
      if ((await this.store.get(rec(r.hash)).catch(() => 'error')) === undefined) dangling.push(r);
    }
    if (fix && (orphans.length || dangling.length)) {
      const good = orphans.filter((o) => o.email !== '?');
      // 목록에서 빼기 직전에 한 번 더 본다(그사이 같은 해시로 다시 만들어졌으면 남김)
      const gone = new Set<string>();
      for (const d of dangling) if ((await this.store.get(rec(d.hash)).catch(() => 'error')) === undefined) gone.add(d.hash);
      await this.updateIndex((list) => list.filter((k) => !gone.has(k.hash)).concat(good.filter((o) => !list.some((k) => k.hash === o.hash))));
    }
    const strip = (r: IIndexRow): IKeyInfo => {
      const { hash: _h, ...info } = r;
      return info;
    };
    return { orphans: orphans.map(strip), dangling: dangling.map(strip), fixed: fix && (orphans.length > 0 || dangling.length > 0) };
  }

  /** 짧은 id로 키 지우기. 지운 키 정보(없으면 undefined) */
  public async revoke(id: string, only?: (k: IKeyInfo) => boolean): Promise<IKeyInfo | undefined> {
    const hit = (await this.list()).find((k) => k.id === id && (!only || only(k)));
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
    await this.store.remove(oldUsed(hash)).catch(() => undefined);
  }
}
