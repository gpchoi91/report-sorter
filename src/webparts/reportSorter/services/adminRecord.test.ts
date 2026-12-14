/**
 * 관리자 명단 지키기(N-1): 설정 파일의 admins는 모든 선생님이 고칠 수 있어 믿지 않고,
 * '관리자 명단.json'의 판마다 고친 분이 앞 판 관리자(또는 기본 관리자)인 것만 믿는다.
 */
import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';
import { ADMIN_RECORD_FILE, IAdminVersion, readAdminRecord, trustedAdmins } from './adminRecord';
import { IAppConfig, IPerson, DEFAULT_CONFIG } from './config';
import { Graph } from './graph';

const g0 = global as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

const DEF = 'boss@x';
const P = (m: string): IPerson => ({ name: m.split('@')[0], email: m });
const enc = (s: string): ArrayBuffer => {
  const b = new TextEncoder().encode(s);
  const out = new ArrayBuffer(b.length);
  new Uint8Array(out).set(b);
  return out;
};
const status = (s: number): Error => Object.assign(new Error(`e${s}`), { status: s });

// ------------------------------------------------------------------ 순수 판정

describe('trustedAdmins: 판마다 고친 분 확인', () => {
  const run = (vs: { by: string; admins?: IPerson[] }[]): Promise<{ admins: IPerson[]; index: number } | undefined> =>
    trustedAdmins(
      vs.map((v, i) => ({ id: String(i), by: v.by }) as IAdminVersion),
      async (i) => vs[i].admins,
      [DEF]
    );

  it('기본 관리자가 쓴 판 하나는 믿는다', async () => {
    expect(await run([{ by: DEF, admins: [P('a@x')] }])).toEqual({ admins: [P('a@x')], index: 0 });
  });
  it('기본 관리자가 아닌 분이 처음 만든 파일(지우고 새로 만들기)은 믿지 않는다', async () => {
    expect(await run([{ by: 'x@x', admins: [P('x@x')] }])).toBeUndefined();
  });
  it('앞 판 관리자가 고친 판은 믿는다(관리자가 자기를 빼도)', async () => {
    const r = await run([{ by: 'a@x', admins: [P('b@x')] }, { by: DEF, admins: [P('a@x'), P('b@x')] }]);
    expect(r && r.index).toBe(0);
  });
  it('앞 판 관리자가 아닌 분이 자기를 넣은 판은 건너뛰고 그 앞 판을 쓴다', async () => {
    const r = await run([{ by: 'x@x', admins: [P('a@x'), P('x@x')] }, { by: DEF, admins: [P('a@x')] }]);
    expect(r).toEqual({ admins: [P('a@x')], index: 1 });
  });
  it('같은 분이 두 번 고쳐도(믿지 않는 판 위의 판) 믿지 않는다', async () => {
    const r = await run([
      { by: 'x@x', admins: [P('a@x'), P('x@x')] },
      { by: 'x@x', admins: [P('a@x'), P('x@x')] },
      { by: DEF, admins: [P('a@x')] }
    ]);
    expect(r && r.index).toBe(2);
  });
  it('고친 분을 모르는 판, 깨진 판은 건너뛴다', async () => {
    expect(await run([{ by: '', admins: [P('x@x')] }, { by: DEF, admins: [P('a@x')] }])).toEqual({ admins: [P('a@x')], index: 1 });
    expect(await run([{ by: DEF, admins: undefined }, { by: DEF, admins: [P('a@x')] }])).toEqual({ admins: [P('a@x')], index: 1 });
  });
  it('대소문자가 달라도 같은 분', async () => {
    const r = await run([{ by: 'A@X', admins: [P('a@x')] }, { by: 'BOSS@X', admins: [P('a@x')] }]);
    expect(r && r.index).toBe(0);
  });
});

// ------------------------------------------------------------------ 가짜 Graph(관리자 명단 파일 + 설정 파일)

class FakeGraph {
  /** 관리자 명단 파일 판(최근 것부터) */
  public versions: { id: string; by: string; body: string }[] = [];
  public files = new Map<string, string>();
  public user = DEF;
  public denyRead = false;
  public denyWrite = false;
  public canAskScopes = false;
  async call<T>(method: string, path: string): Promise<T> {
    await Promise.resolve();
    const recPath = `/drives/D/items/F:/${encodeURIComponent(ADMIN_RECORD_FILE)}:?$select=id,lastModifiedBy`;
    if (method === 'GET' && path === recPath) {
      if (this.denyRead) throw status(403);
      if (!this.versions.length) throw status(404);
      return { id: 'R', lastModifiedBy: { user: { email: this.versions[0].by } } } as unknown as T;
    }
    if (method === 'GET' && path.indexOf('/drives/D/items/R/versions?') === 0) {
      return { value: this.versions.map((v) => ({ id: v.id, lastModifiedBy: { user: { email: v.by } } })) } as unknown as T;
    }
    if (method === 'GET' && path === '/drives/D/items/R/content') return enc(this.versions[0].body) as unknown as T;
    const m = /^\/drives\/D\/items\/R\/versions\/([^/]+)\/content$/.exec(path);
    if (method === 'GET' && m) {
      const v = this.versions.find((x) => x.id === decodeURIComponent(m[1]));
      if (!v) throw status(404);
      return enc(v.body) as unknown as T;
    }
    throw status(404);
  }
  async downloadAt(_d: string, _f: string, rel: string): Promise<ArrayBuffer> {
    await Promise.resolve();
    const v = this.files.get(rel);
    if (v === undefined) throw status(404);
    return enc(v);
  }
  async uploadAt(_d: string, _f: string, rel: string, buf: ArrayBuffer): Promise<void> {
    await Promise.resolve();
    const text = new TextDecoder().decode(buf);
    if (rel === ADMIN_RECORD_FILE) {
      if (this.denyWrite) throw status(403);
      this.versions.unshift({ id: `${this.versions.length + 1}.0`, by: this.user, body: text });
      return;
    }
    this.files.set(rel, text);
  }
  /** 다른 분이 파일을 직접 고침(앱 밖에서) */
  public tamper(by: string, admins: IPerson[]): void {
    this.versions.unshift({ id: `${this.versions.length + 1}.0`, by, body: JSON.stringify({ admins }) });
  }
}
const asGraph = (g: FakeGraph): Graph => g as unknown as Graph;
const LOC = { driveId: 'D', folderId: 'F' };
const SETTINGS = '편의 기능 설정.json';
const CFG: IAppConfig = { ...DEFAULT_CONFIG, feedbackEmail: DEF, feedbackName: '기본' };
const me = (mail: string): { mail: string; userPrincipalName: string } => ({ mail, userPrincipalName: mail });

type CfgMod = typeof import('./config');
function fresh(): CfgMod {
  let m: CfgMod | undefined;
  jest.isolateModules(() => {
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    m = require('./config') as CfgMod;
  });
  return m as CfgMod;
}

describe('readAdminRecord', () => {
  it('파일이 없으면 absent, 읽을 권한이 없으면 untrusted', async () => {
    const g = new FakeGraph();
    expect((await readAdminRecord(asGraph(g), LOC, [DEF])).kind).toBe('absent');
    g.tamper(DEF, [P('a@x')]);
    g.denyRead = true;
    expect((await readAdminRecord(asGraph(g), LOC, [DEF])).kind).toBe('untrusted');
  });
  it('지난 판 내용으로 거슬러 올라간다', async () => {
    const g = new FakeGraph();
    g.tamper(DEF, [P('a@x')]);
    g.tamper('x@x', [P('a@x'), P('x@x')]);
    const r = await readAdminRecord(asGraph(g), LOC, [DEF]);
    expect(r).toEqual({ kind: 'record', admins: [P('a@x')], latestTrusted: false });
  });
});

describe('관리자 명단 옮기기와 설정 파일 admins 무시(N-1)', () => {
  it('파일이 없고 기본 관리자가 열면 지금 관리자 명단을 옮긴다', async () => {
    const g = new FakeGraph();
    const mod = fresh();
    const s = await mod.loadAdmins(asGraph(g), CFG, LOC, { admins: [P('a@x'), P('b@x')] }, me(DEF));
    expect(g.versions.length).toBe(1);
    expect(JSON.parse(g.versions[0].body).admins).toEqual([P('a@x'), P('b@x')]);
    expect(s.admins).toEqual([P('a@x'), P('b@x')]);
    expect(mod.isAdmin(CFG, { me: { id: '', displayName: '', ...me('b@x') }, settings: s })).toBe(true);
  });
  it('기본 관리자가 아닌 분이 열면 옮기지 않고 예전처럼 설정 파일 admins를 쓴다', async () => {
    const g = new FakeGraph();
    const mod = fresh();
    const s = await mod.loadAdmins(asGraph(g), CFG, LOC, { admins: [P('a@x')] }, me('a@x'));
    expect(g.versions.length).toBe(0);
    expect(s.admins).toEqual([P('a@x')]);
  });
  it('옮긴 뒤에는 설정 파일 admins에 자기를 넣어도 관리자가 아니다', async () => {
    const g = new FakeGraph();
    g.tamper(DEF, [P('a@x')]);
    const mod = fresh();
    const s = await mod.loadAdmins(asGraph(g), CFG, LOC, { admins: [P('a@x'), P('x@x')] }, me('x@x'));
    expect(s.admins).toEqual([P('a@x')]);
    expect(mod.isAdmin(CFG, { me: { id: '', displayName: '', ...me('x@x') }, settings: s })).toBe(false);
    expect(mod.trustedSettingsNow()!.admins).toEqual(['a@x']);
  });
  it('관리자 명단 파일을 관리자가 아닌 분이 고치면 그 앞 판을 쓰고 관리자에게 알린다', async () => {
    const g = new FakeGraph();
    g.tamper(DEF, [P('a@x')]);
    g.tamper('x@x', [P('a@x'), P('x@x')]);
    const mod = fresh();
    const s = await mod.loadAdmins(asGraph(g), CFG, LOC, { admins: [P('a@x')] }, me('a@x'));
    expect(s.admins).toEqual([P('a@x')]);
    expect(mod.adminRecordNote(me('a@x'))).toMatch(/관리자가 아닌 분/);
    expect(mod.adminRecordNote(me('t@x'))).toBeUndefined();
  });
  it('기본 관리자가 아닌 분이 파일을 새로 만들면(지우고 다시) 기본 관리자만 관리자', async () => {
    const g = new FakeGraph();
    g.tamper('x@x', [P('x@x')]);
    const mod = fresh();
    const s = await mod.loadAdmins(asGraph(g), CFG, LOC, { admins: [P('x@x')] }, me('x@x'));
    expect(mod.isAdmin(CFG, { me: { id: '', displayName: '', ...me('x@x') }, settings: s })).toBe(false);
    expect(mod.isAdmin(CFG, { me: { id: '', displayName: '', ...me(DEF) }, settings: s })).toBe(true);
  });
  it('peekSettings도 믿을 수 있는 명단으로 바꿔 돌려준다', async () => {
    const g = new FakeGraph();
    g.tamper(DEF, [P('a@x')]);
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('x@x')] }));
    const mod = fresh();
    await mod.loadAdmins(asGraph(g), CFG, LOC, { admins: [P('x@x')] }, me('a@x'));
    expect((await mod.peekSettings(asGraph(g), LOC))!.admins).toEqual([P('a@x')]);
  });
});

describe('관리자 명단 저장은 관리자 명단 파일로(N-1)', () => {
  async function opened(g: FakeGraph, who: string): Promise<{ mod: CfgMod; s: import('./config').IAppSettings }> {
    const mod = fresh();
    const s = await mod.loadAdmins(asGraph(g), CFG, LOC, JSON.parse(g.files.get(SETTINGS) || '{}'), me(who));
    return { mod, s };
  }
  it('관리자가 넣은 분은 파일에 쓰이고 설정 파일 admins도 같게 맞춘다', async () => {
    const g = new FakeGraph();
    g.tamper(DEF, [P('a@x')]);
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x'), P('x@x')], notice: { text: 'n' } }));
    const { mod, s } = await opened(g, 'a@x');
    g.user = 'a@x';
    const out = await mod.saveSettings(asGraph(g), { settingsLoc: LOC }, { ...s, admins: [P('a@x'), P('c@x')] });
    expect(out.admins).toEqual([P('a@x'), P('c@x')]);
    expect(JSON.parse(g.versions[0].body).admins).toEqual([P('a@x'), P('c@x')]);
    expect(g.versions[0].by).toBe('a@x');
    const json = JSON.parse(g.files.get(SETTINGS) || '{}');
    expect(json.admins).toEqual([P('a@x'), P('c@x')]);
    expect(json.notice).toEqual({ text: 'n' });
  });
  it('관리자 명단을 바꾸지 않은 저장은 설정 파일에 몰래 넣은 admins를 원본으로 되돌린다', async () => {
    const g = new FakeGraph();
    g.tamper(DEF, [P('a@x')]);
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')] }));
    const { mod, s } = await opened(g, 'a@x');
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x'), P('x@x')] }));
    const out = await mod.saveSettings(asGraph(g), { settingsLoc: LOC }, { ...s, notice: { text: '공지' } });
    expect(out.admins).toEqual([P('a@x')]);
    expect(JSON.parse(g.files.get(SETTINGS) || '{}').admins).toEqual([P('a@x')]);
    expect(g.versions.length).toBe(1);
  });
  it('관리자가 아닌 분이 앱으로 명단을 바꾸면 적용되지 않는다', async () => {
    const g = new FakeGraph();
    g.tamper(DEF, [P('a@x')]);
    const { mod, s } = await opened(g, 'x@x');
    g.user = 'x@x';
    await expect(mod.saveSettings(asGraph(g), { settingsLoc: LOC }, { ...s, admins: [P('a@x'), P('x@x')] })).rejects.toThrow(/지금 관리자만/);
    // 다시 열어도 x는 관리자가 아니다
    const again = await opened(g, 'x@x');
    expect(again.s.admins).toEqual([P('a@x')]);
  });
  it('관리자 명단 파일에 쓸 권한이 없으면 한국어로 알리고 설정 파일도 바꾸지 않는다', async () => {
    const g = new FakeGraph();
    g.tamper(DEF, [P('a@x'), P('n@x')]);
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x'), P('n@x')] }));
    const { mod, s } = await opened(g, 'n@x');
    g.user = 'n@x';
    g.denyWrite = true;
    await expect(mod.saveSettings(asGraph(g), { settingsLoc: LOC }, { ...s, admins: [P('n@x')] })).rejects.toThrow(/쓸 권한이 없어/);
    expect(JSON.parse(g.files.get(SETTINGS) || '{}').admins).toEqual([P('a@x'), P('n@x')]);
  });
  it('관리자를 모두 빼면 저장하지 않는다', async () => {
    const g = new FakeGraph();
    g.tamper(DEF, [P('a@x')]);
    const { mod, s } = await opened(g, 'a@x');
    g.user = 'a@x';
    await expect(mod.saveSettings(asGraph(g), { settingsLoc: LOC }, { ...s, admins: [] })).rejects.toThrow(mod.NO_ADMIN_MSG);
  });
});
