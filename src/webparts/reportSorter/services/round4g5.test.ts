/**
 * 4회차 고침(g5) 동작 시험: 내 설정 파일 고치기(R3U-2), 남긴 변경 얹기(R3C-12),
 * 사용 기록 읽기 동시 수 제한(R3C-9)·버전 문구(R3U-25), 지난 판 정리 후속(R3F-16).
 */
import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';
import { Graph } from './graph';
import { AUDIT_READ_POOL, readAuditMonth } from './audit';
import { pool } from './pool';
import { userVersionsResultText } from './savedMsgs';

const g0 = global as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

const wait = (ms: number): Promise<void> => new Promise((resolve) => setTimeout(resolve, ms));
const enc = (s: string): ArrayBuffer => {
  const b = new TextEncoder().encode(s);
  const out = new ArrayBuffer(b.length);
  new Uint8Array(out).set(b);
  return out;
};
const dec = (b: ArrayBuffer): string => new TextDecoder().decode(b);
const status = (s: number, m: string): Error => Object.assign(new Error(m), { status: s });

/** 가짜 폴더: 상대 경로마다 파일, 쓸 때마다 판 번호가 오른다. 판 목록·판 지우기(SharePoint)도 흉내 */
class FakeFolder {
  public files = new Map<string, { text: string; ver: number; at?: string; gone: number }>();
  public uploads: string[] = [];
  public spCalls: { path: string; silent?: boolean }[] = [];
  public spError: Error | undefined;
  public writeError: Error | undefined;
  /** 동시에 진행 중인 판 목록 읽기 수(가장 컸던 값) */
  public maxVersionReads = 0;
  private versionReads = 0;
  private meta(rel: string): { id: string; name: string; webUrl: string; eTag: string; lastModifiedDateTime?: string } {
    const f = this.files.get(rel)!;
    return { id: `I:${rel}`, name: rel.split('/').pop() || rel, webUrl: '', eTag: `"v${f.ver}"`, ...(f.at ? { lastModifiedDateTime: f.at } : {}) };
  }
  private relOf(id: string): string {
    return id.replace(/^I:/, '');
  }
  private write(rel: string, buf: ArrayBuffer): unknown {
    if (this.writeError) throw this.writeError;
    const f = this.files.get(rel);
    this.files.set(rel, { text: dec(buf), ver: f ? f.ver + 1 : 1, gone: f ? f.gone : 0 });
    return this.meta(rel);
  }
  public put(rel: string, text: string, at?: string): void {
    const f = this.files.get(rel);
    this.files.set(rel, { text, ver: f ? f.ver + 1 : 1, at, gone: f ? f.gone : 0 });
  }
  public json(rel: string): unknown {
    const f = this.files.get(rel);
    return f ? JSON.parse(f.text) : undefined;
  }
  async downloadAt(_d: string, _f: string, rel: string): Promise<ArrayBuffer> {
    await wait(0);
    const f = this.files.get(rel);
    if (!f) throw status(404, 'itemNotFound');
    return enc(f.text);
  }
  async childAt(_d: string, _f: string, rel: string): Promise<unknown> {
    await wait(0);
    if (this.files.has(rel)) return this.meta(rel);
    const pre = rel + '/';
    return Array.from(this.files.keys()).some((k) => k.indexOf(pre) === 0) ? { id: `DIR:${rel}`, name: rel, webUrl: '', folder: {} } : undefined;
  }
  async listChildren(_d: string, id: string): Promise<unknown[]> {
    const pre = id.replace(/^DIR:/, '') + '/';
    return Array.from(this.files.keys())
      .filter((k) => k.indexOf(pre) === 0 && k.slice(pre.length).indexOf('/') < 0)
      .map((k) => this.meta(k));
  }
  /** 남은 판 번호(지금 판 포함) */
  private versionList(rel: string): { id: string; size: number }[] {
    const f = this.files.get(rel)!;
    const out: { id: string; size: number }[] = [];
    for (let n = f.ver; n > f.gone; n--) out.push({ id: `${n}.0`, size: n * 10 });
    if (f.gone && !out.length) out.push({ id: `${f.ver}.0`, size: 10 });
    return out;
  }
  async call(method: string, path: string): Promise<unknown> {
    await wait(0);
    const v = /\/items\/(.+)\/versions/.exec(path);
    if (method === 'GET' && v) {
      this.versionReads++;
      this.maxVersionReads = Math.max(this.maxVersionReads, this.versionReads);
      await wait(5);
      this.versionReads--;
      return { value: this.versionList(this.relOf(decodeURIComponent(v[1]))) };
    }
    const sp = /\/items\/([^?]+)\?\$select=id,sharepointIds$/.exec(path);
    if (method === 'GET' && sp) {
      const rel = this.relOf(decodeURIComponent(sp[1]));
      return { id: `I:${rel}`, sharepointIds: { siteUrl: 'https://t.sharepoint.com/sites/s', listItemUniqueId: this.guidOf(rel) } };
    }
    const m = /\/items\/(.+)\/content$/.exec(path);
    const rel = m ? this.relOf(decodeURIComponent(m[1])) : '';
    const f = this.files.get(rel);
    if (method !== 'GET' || !f) throw status(404, 'itemNotFound');
    return enc(f.text);
  }
  public guidOf(rel: string): string {
    const n = Array.from(this.files.keys()).indexOf(rel) + 1;
    return `00000000-0000-0000-0000-${String(n).padStart(12, '0')}`;
  }
  async sp(_site: string, method: string, path: string, _b?: unknown, _x?: unknown, silent?: boolean): Promise<unknown> {
    await wait(0);
    this.spCalls.push({ path, silent });
    if (this.spError) throw this.spError;
    const m = /GetFileById\('([0-9a-f-]{36})'\)\/versions\/DeleteAll\(\)$/.exec(path);
    if (method !== 'POST' || !m) throw new Error('예상하지 못한 호출');
    const rel = Array.from(this.files.keys()).find((k) => this.guidOf(k) === m[1]);
    if (!rel) throw status(404, 'x');
    const f = this.files.get(rel)!;
    f.gone = f.ver - 1;
    return undefined;
  }
  async replaceContent(_d: string, id: string, buf: ArrayBuffer, ifMatch?: string): Promise<unknown> {
    await wait(0);
    const rel = this.relOf(id);
    if (!this.files.has(rel)) throw status(404, 'itemNotFound');
    if (ifMatch && ifMatch !== this.meta(rel).eTag) throw status(412, 'precondition');
    return this.write(rel, buf);
  }
  async uploadIn(_d: string, _f: string, rel: string, buf: ArrayBuffer, conflict: string): Promise<unknown> {
    await wait(0);
    this.uploads.push(rel);
    if (this.files.has(rel) && conflict === 'fail') throw status(409, 'nameAlreadyExists');
    let r = rel;
    if (this.files.has(rel) && conflict === 'rename') r = rel.replace(/(\.[^./]+)$/, ' 1$1');
    return this.write(r, buf);
  }
  async uploadAt(_d: string, _f: string, rel: string, buf: ArrayBuffer): Promise<unknown> {
    await wait(0);
    return this.write(rel, buf);
  }
}
const asGraph = (g: FakeFolder): Graph => g as unknown as Graph;
const LOC = { driveId: 'D', folderId: 'F' };

type StoreMod = typeof import('./store');
/** 앱 한 벌(전역 캐시가 따로인 store: 다른 창·기기) */
function session(): StoreMod {
  let m: StoreMod | undefined;
  jest.isolateModules(() => {
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    m = require('./store') as StoreMod;
  });
  return m as StoreMod;
}
const baks = (g: FakeFolder): string[] => Array.from(g.files.keys()).filter((k) => /\.bak$/.test(k));

describe('설정 파일 고치기(R3U-2)', () => {
  const ACC = 'teacher@school.kr';
  beforeEach(() => window.localStorage.clear());

  it('두 번 눌러도 한 번만 고치고 보관 파일은 하나, 보관 이름을 돌려준다', async () => {
    const g = new FakeFolder();
    const S = session();
    const rel = S.userFileName(ACC);
    g.put(rel, '{"tileSize": ');
    await S.initUserData(asGraph(g), LOC, ACC);
    S.userSet('tileSize', 'small');
    const [a, b] = await Promise.all([S.repairUserFile(), S.repairUserFile()]);
    expect(a).toBe(b);
    expect(a.ok).toBe(true);
    expect(a.bak).toMatch(/\.손상-\d{8}-\d{6}\.json\.bak$/);
    expect(baks(g)).toHaveLength(1);
    expect(g.json(rel)).toEqual({ tileSize: 'small' });
    const t = S.repairResultText(a);
    expect(t.ok).toBe(true);
    expect(t.text).toMatch(/새로 만들었습니다.*\.json\.bak’\(으\)로 보관/);
    expect(t.text).not.toMatch(/사용자 설정\//);
  });

  it('보관은 됐는데 새로 만들기가 실패하면 실패 문구, 다시 눌러도 보관 파일을 또 만들지 않는다', async () => {
    const g = new FakeFolder();
    const S = session();
    const rel = S.userFileName(ACC);
    g.put(rel, 'not json');
    await S.initUserData(asGraph(g), LOC, ACC);
    // 보관(uploadIn)은 되고 새 파일 쓰기(uploadAt)는 실패
    const realAt = g.uploadAt.bind(g);
    g.uploadAt = async (): Promise<unknown> => {
      throw status(503, 'busy');
    };
    const r1 = await S.repairUserFile();
    expect(r1.ok).toBe(false);
    expect(r1.error).toMatch(/잠시|서버/);
    expect(baks(g)).toHaveLength(1);
    expect(S.userFileBroken()).toBe(true);
    const t = S.repairResultText(r1);
    expect(t.ok).toBe(false);
    expect(t.text).toMatch(/고치지 못했습니다\(손상된 파일은 그대로\)\. 잠시 뒤 다시 눌러 주세요/);
    expect(t.text).not.toMatch(/Request failed|busy/);
    g.uploadAt = realAt;
    const r2 = await S.repairUserFile();
    expect(r2.ok).toBe(true);
    expect(r2.bak).toBe(r1.bak);
    expect(baks(g)).toHaveLength(1);
    expect(S.userFileBroken()).toBe(false);
  });

  it('보관하지 못하면 새로 만들지 않는다(깨진 내용 그대로)', async () => {
    const g = new FakeFolder();
    const S = session();
    const rel = S.userFileName(ACC);
    g.put(rel, 'oops');
    await S.initUserData(asGraph(g), LOC, ACC);
    g.writeError = status(403, 'denied');
    const r = await S.repairUserFile();
    expect(r.ok).toBe(false);
    expect(r.error).toMatch(/권한/);
    expect(g.files.get(rel)!.text).toBe('oops');
  });

  it('그사이 다른 기기가 이미 고쳤으면 덮지 않고 다시 읽은 뒤 이 창의 변경만 얹는다', async () => {
    const g = new FakeFolder();
    const S = session();
    const rel = S.userFileName(ACC);
    g.put(rel, '{bad');
    await S.initUserData(asGraph(g), LOC, ACC);
    S.userSet('myHiddenTiles', ['weekly']);
    g.put(rel, JSON.stringify({ tileSize: 'small' }));
    const r = await S.repairUserFile();
    expect(r.ok).toBe(true);
    expect(baks(g)).toHaveLength(0);
    await S.flushUserData();
    expect(g.json(rel)).toEqual({ tileSize: 'small', myHiddenTiles: ['weekly'] });
  });

  it('누르기 전 확인 문구', () => {
    const S = session();
    expect(S.REPAIR_ASK).toMatch(/지금 이 창의 설정으로 내 설정 파일을 새로 만듭니다.*따로 보관.*고칠까요\?/);
  });
});

describe('창을 닫을 때 남긴 변경 얹기(R3C-12)', () => {
  const ACC = 'teacher@school.kr';
  beforeEach(() => window.localStorage.clear());
  const keep = (rel: string, p: unknown): void => window.localStorage.setItem(`rs-user-pending:${rel}`, JSON.stringify(p));

  it('남긴 뒤 다른 기기가 같은 칸을 다시 저장했으면 그쪽(더 새 값)을 지키고, 안 건드린 칸만 얹는다', async () => {
    const g = new FakeFolder();
    const S = session();
    const rel = S.userFileName(ACC);
    const ago = (d: number): string => new Date(Date.now() - d * 86400000).toISOString();
    g.put(rel, JSON.stringify({ tileSize: 'large', myHiddenTiles: ['meal'] }), ago(1));
    keep(rel, { mine: { tileSize: 'small', myHiddenTiles: ['meal'], todayFolded: true }, start: { tileSize: 'large', myHiddenTiles: [] }, at: ago(5) });
    await S.initUserData(asGraph(g), LOC, ACC);
    await S.flushUserData();
    await wait(0);
    // tileSize는 그 뒤 아무도 안 바꿨으므로 내 값, myHiddenTiles는 다른 기기가 나중에 바꿔 그쪽 값, todayFolded는 새 칸
    expect(S.userGet('tileSize')).toBe('small');
    expect(S.userGet('myHiddenTiles')).toEqual(['meal']);
    expect(S.userGet('todayFolded')).toBe(true);
  });

  it('겹치는 칸에서도 남긴 때가 파일 저장보다 뒤면 내 값', () => {
    const S = session();
    const p = { mine: { tileSize: 'small' as const }, start: { tileSize: 'large' as const }, at: '2026-12-10T09:00:00Z' };
    expect(S.pendingToApply(p, { tileSize: 'large' }, '2026-12-10T08:59:00Z', Date.parse('2026-12-11T00:00:00Z'))).toEqual({ tileSize: 'small' });
    // 파일이 나중에 저장되었고 그쪽도 이 칸을 바꿨으면 버림
    expect(S.pendingToApply(p, { tileSize: 'large', myTileOrder: ['a'] }, '2026-12-10T10:00:00Z', Date.parse('2026-12-11T00:00:00Z'))).toEqual({ tileSize: 'small' });
    expect(S.pendingToApply({ ...p, start: { tileSize: 'small' } }, { tileSize: 'large' }, '2026-12-10T10:00:00Z', Date.parse('2026-12-11T00:00:00Z'))).toEqual({ tileSize: 'small' });
    expect(S.pendingToApply({ mine: { tileSize: 'small' }, start: {}, at: '2026-12-10T09:00:00Z' }, { tileSize: 'large' }, '2026-12-10T10:00:00Z', Date.parse('2026-12-11T00:00:00Z'))).toEqual({});
    // 파일 수정 시각을 모르면 겹치는 칸은 파일 쪽
    expect(S.pendingToApply(p, { tileSize: 'medium' as never }, undefined, Date.parse('2026-12-11T00:00:00Z'))).toEqual({ tileSize: 'large' });
  });

  it('30일이 넘었거나 남긴 때가 없는(예전 형식) 변경은 버린다', async () => {
    const S = session();
    const p = { mine: { tileSize: 'small' as const }, start: {}, at: '2026-10-01T00:00:00Z' };
    expect(S.pendingToApply(p, {}, undefined, Date.parse('2026-12-15T00:00:00Z'))).toBeUndefined();
    expect(S.pendingToApply({ mine: { tileSize: 'small' }, start: {} }, {}, undefined)).toBeUndefined();
    const g = new FakeFolder();
    const rel = S.userFileName(ACC);
    g.put(rel, JSON.stringify({ tileSize: 'large' }));
    keep(rel, { mine: { tileSize: 'small' }, start: { tileSize: 'large' } });
    await S.initUserData(asGraph(g), LOC, ACC);
    await S.flushUserData();
    expect(g.json(rel)).toEqual({ tileSize: 'large' });
    expect(window.localStorage.getItem(`rs-user-pending:${rel}`)).toBeNull();
  });

  it('창을 닫는 중 충돌로 남길 때 남긴 때를 함께 적는다', async () => {
    const g = new FakeFolder();
    const phone = session();
    const pc = session();
    const rel = phone.userFileName(ACC);
    g.put(rel, JSON.stringify({}));
    await phone.initUserData(asGraph(g), LOC, ACC);
    await pc.initUserData(asGraph(g), LOC, ACC);
    phone.userSet('tileSize', 'small');
    await phone.flushUserData();
    pc.userSet('myHiddenTiles', ['weekly']);
    await pc.flushUserData();
    const kept = JSON.parse(window.localStorage.getItem(`rs-user-pending:${rel}`) || '{}');
    expect(Date.parse(kept.at)).toBeGreaterThan(Date.now() - 60000);
  });
});

describe('사용 기록 읽기(R3C-9·R3U-25)', () => {
  it('선생님 파일이 많아도 판 목록은 정해진 수만큼만 동시에 읽는다', async () => {
    const g = new FakeFolder();
    for (let n = 0; n < 20; n++) g.put(`사용 기록/2026-12/t${n}@school.kr.json`, JSON.stringify([{ at: '2026-12-01T00:00:00Z', by: 'ㄱ', email: `t${n}@school.kr`, feature: 'chat', action: '보냄' }]));
    const out = await readAuditMonth(asGraph(g), LOC, '2026-12');
    expect(out).toHaveLength(20);
    expect(g.maxVersionReads).toBeGreaterThan(1);
    expect(g.maxVersionReads).toBeLessThanOrEqual(AUDIT_READ_POOL);
  });

  it('pool: 순서대로 결과, 빈 목록도', async () => {
    let live = 0;
    let most = 0;
    const r = await pool([5, 1, 3, 2, 4], 2, async (x) => {
      live++;
      most = Math.max(most, live);
      await wait(x);
      live--;
      return x * 2;
    });
    expect(r).toEqual([10, 2, 6, 4, 8]);
    expect(most).toBe(2);
    await expect(pool([], 3, async (x: number) => x)).resolves.toEqual([]);
  });
});

describe('지난 판 정리 후속(R3F-16)', () => {
  it('관리자 일괄 정리: 사용자 설정 폴더의 .json마다 지난 판을 지우고(동의 창 허용) 결과를 센다', async () => {
    const g = new FakeFolder();
    const S = session();
    g.put('사용자 설정/a@school.kr.json', '{}');
    g.put('사용자 설정/a@school.kr.json', '{"x":1}');
    g.put('사용자 설정/b@school.kr.json', '{}');
    g.put('사용자 설정/c@school.kr.json', '{}');
    g.put('사용자 설정/c@school.kr.json', '{"y":1}');
    g.put('사용자 설정/c@school.kr.손상-20261201-000000.json.bak', 'x');
    const seen: string[] = [];
    const r = await S.deleteOldVersionsIn(asGraph(g), LOC, S.USER_SETTINGS_DIR, (n, total) => seen.push(`${n}/${total}`));
    expect(r).toEqual({ done: 2, none: 1, manual: [] });
    expect(seen[seen.length - 1]).toBe('3/3');
    expect(g.spCalls.every((c) => c.silent === false)).toBe(true);
    expect(await S.hasOldVersions(asGraph(g), LOC, '사용자 설정/a@school.kr.json')).toBe(false);
  });

  it('지우지 못한 파일은 이름을 모아 알리고, 폴더가 없으면 모두 0', async () => {
    const g = new FakeFolder();
    const S = session();
    g.put('사용자 설정/a@school.kr.json', '{}');
    g.put('사용자 설정/a@school.kr.json', '{"x":1}');
    g.spError = status(403, 'denied');
    const r = await S.deleteOldVersionsIn(asGraph(g), LOC, S.USER_SETTINGS_DIR);
    expect(r).toEqual({ done: 0, none: 0, manual: ['a@school.kr.json'] });
    expect(await S.deleteOldVersionsIn(asGraph(g), LOC, '없는 폴더')).toEqual({ done: 0, none: 0, manual: [] });
  });

  it('앱을 열 때 저절로 하는 지우기는 동의 창 없이(silent)', async () => {
    const g = new FakeFolder();
    const S = session();
    g.put('u.json', '{}');
    g.put('u.json', '{"x":1}');
    expect(await S.hasOldVersions(asGraph(g), LOC, 'u.json')).toBe(true);
    expect(await S.deleteOldVersions(asGraph(g), LOC, 'u.json')).toBe('done');
    expect(g.spCalls).toEqual([{ path: expect.stringMatching(/DeleteAll/), silent: true }]);
  });

  it('결과 문구: 휴지통 안내, 못 지운 파일 이름(5개까지)', () => {
    expect(userVersionsResultText({ done: 0, none: 0, manual: [] }).text).toMatch(/파일이 없습니다/);
    const ok = userVersionsResultText({ done: 3, none: 2, manual: [] });
    expect(ok.ok).toBe(true);
    expect(ok.text).toMatch(/5개 파일 중 3개의 지난 버전을 지웠습니다\(지울 버전이 없던 파일 2개\).*휴지통/);
    expect(ok.level).toBe('ok');
    const bad = userVersionsResultText({ done: 0, none: 0, manual: ['1.json', '2.json', '3.json', '4.json', '5.json', '6.json', '7.json'] });
    expect(bad.ok).toBe(false);
    // 하나도 못 지움 = 빨강, 일부만 못 지움 = 노랑(R4U-5)
    expect(bad.level).toBe('err');
    expect(userVersionsResultText({ done: 3, none: 0, manual: ['x.json'] }).level).toBe('warn');
    expect(bad.text).toMatch(/7개 파일\(1\.json, 2\.json, 3\.json, 4\.json, 5\.json 외 2개\)은 지우지 못했습니다/);
    expect(bad.text).not.toMatch(/휴지통/);
  });
});
