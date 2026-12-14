/**
 * 권한 명단 지키기(N-1·R1C-1·R1C-2·R1C-10·R1F-1~5·R1F-9~14):
 * 관리자·담당자 명단은 모든 선생님이 고칠 수 있는 설정 파일이 아니라 '권한 명단.json'의 판 사슬로만 믿는다.
 * 실제 SharePoint 대신 판 기록·eTag를 흉내 내는 가짜 드라이브로 동작을 본다.
 */
import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';
import {
  IRoleRecord,
  IRoleVersion,
  IRoles,
  ROLE_RECORD_FILE,
  acceptVersion,
  applyRoles,
  parseRoleRecord,
  pickRoles,
  readRoleRecord,
  rolePaths,
  roleDiff,
  setRoleStore,
  stripRoles,
  trustRoles
} from './adminRecord';
import { DEFAULT_CONFIG, IAppConfig, IAppSettings, IPerson, adminList, isAdmin } from './config';
import { ICenterFolderDeps, secureAdminRecord } from './centerFolder';
import { Graph } from './graph';
import { roleRows } from './roles';

const g0 = global as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

const DEF = 'boss@x';
const P = (m: string): IPerson => ({ name: m.split('@')[0], email: m });
/** 메일로 만든 가짜 사용자 id(16진수, 실제 id 모양) */
const ID = (m: string): string => {
  const h = Array.from(m)
    .map((c) => c.charCodeAt(0).toString(16))
    .join('');
  return (h + '00000000').slice(0, Math.max(8, h.length));
};
const enc = (s: string): ArrayBuffer => {
  const b = new TextEncoder().encode(s);
  const out = new ArrayBuffer(b.length);
  new Uint8Array(out).set(b);
  return out;
};
const status = (s: number): Error => Object.assign(new Error(`e${s}`), { status: s });
const rec = (roles: IRoles, ids?: { [m: string]: string }): IRoleRecord => ({ v: 2, roles, ids: ids || {} });
const mails = (l: IPerson[] | undefined): string[] => (l || []).map((p) => String(p.email));

beforeEach(() => {
  // 앱 한 벌마다 따로 읽은 config·adminRecord는 같은 기기(localStorage)를 나눠 쓴다
  window.localStorage.clear();
  setRoleStore();
});

// ------------------------------------------------------------------ 판 사슬(순수 판정)

describe('trustRoles: 판마다 고친 분 확인', () => {
  const run = (vs: { by: string; byId?: string; r?: IRoleRecord }[], loads?: number[]): Promise<{ rec: IRoleRecord; latestOk: boolean } | undefined> =>
    trustRoles(
      vs.map((v, i) => ({ id: String(i), by: v.by, byId: v.byId || '' }) as IRoleVersion),
      async (i) => {
        if (loads) loads.push(i);
        return vs[i].r;
      },
      { mails: [DEF] }
    );

  it('기본 관리자가 쓴 판은 믿고, 기본 관리자가 아닌 분이 처음 만든 파일(지우고 새로 만들기)은 믿지 않는다', async () => {
    expect((await run([{ by: DEF, r: rec({ admins: [P('a@x')] }) }]))!.rec.roles.admins).toEqual([P('a@x')]);
    expect(await run([{ by: 'x@x', r: rec({ admins: [P('x@x')] }) }])).toBeUndefined();
  });

  it('관리자가 아닌 분이 자기를 넣은 판은 무시하고, 그 위에 관리자가 다시 저장하면 다시 믿는다(R1F-3)', async () => {
    const tampered = await run([{ by: 'x@x', r: rec({ admins: [P('a@x'), P('x@x')] }) }, { by: DEF, r: rec({ admins: [P('a@x')] }) }]);
    expect(mails(tampered!.rec.roles.admins)).toEqual(['a@x']);
    expect(tampered!.latestOk).toBe(false);
    // 관리자 a가 그 위에 다시 저장(바로 앞 판은 믿지 않는 판이지만, 앞까지 믿은 명단의 관리자)
    const fixed = await run([
      { by: 'a@x', r: rec({ admins: [P('a@x'), P('b@x')] }) },
      { by: 'x@x', r: rec({ admins: [P('a@x'), P('x@x')] }) },
      { by: DEF, r: rec({ admins: [P('a@x')] }) }
    ]);
    expect(mails(fixed!.rec.roles.admins)).toEqual(['a@x', 'b@x']);
    expect(fixed!.latestOk).toBe(true);
  });

  it('담당자는 자기 명단만 바꿀 수 있다(스스로 인수인계). 관리자·다른 명단을 바꾼 부분은 무시한다(R1F-5)', async () => {
    const base = rec({ admins: [P('a@x')], duty: { managers: { lunch: [P('d@x')] } }, m365: { managers: [] } });
    const handover = rec({ ...base.roles, duty: { managers: { lunch: [P('e@x')] } } });
    const ok = await run([{ by: 'd@x', r: handover }, { by: DEF, r: base }]);
    expect(mails(ok!.rec.roles.duty!.managers!.lunch)).toEqual(['e@x']);
    expect(ok!.latestOk).toBe(true);
    // 같은 판에서 자기를 관리자·M365 담당자로도 넣으면 그 부분은 무시
    const greedy = rec({ admins: [P('a@x'), P('d@x')], duty: { managers: { lunch: [P('d@x'), P('f@x')] } }, m365: { managers: [P('d@x')] } });
    const r = await run([{ by: 'd@x', r: greedy }, { by: DEF, r: base }]);
    expect(mails(r!.rec.roles.admins)).toEqual(['a@x']);
    expect(mails(r!.rec.roles.m365!.managers)).toEqual([]);
    expect(mails(r!.rec.roles.duty!.managers!.lunch)).toEqual(['d@x', 'f@x']);
    expect(r!.latestOk).toBe(false);
  });

  it('주간 계획 부서 담당자는 그 부서 부서 관리자(부장)도 정한다. 부서 관리자 명단 자체는 관리자만', async () => {
    const base = rec({ admins: [P('a@x')], deptSpaces: { d1: { managers: [P('h@x')] } }, weeklyPlan: { depts: { d1: { writers: [] } } } });
    const next = rec({ ...base.roles, weeklyPlan: { depts: { d1: { writers: [P('w@x')] } } } });
    const r = await run([{ by: 'h@x', r: next }, { by: DEF, r: base }]);
    expect(mails(r!.rec.roles.weeklyPlan!.depts!.d1.writers)).toEqual(['w@x']);
    const self = rec({ ...base.roles, deptSpaces: { d1: { managers: [P('h@x'), P('z@x')] } } });
    expect(mails((await run([{ by: 'h@x', r: self }, { by: DEF, r: base }]))!.rec.roles.deptSpaces!.d1.managers)).toEqual(['h@x']);
  });

  it('메일함 없는 관리 전용 계정(고친 분 메일이 빔)은 관리자가 적어 둔 사용자 id로 알아본다(R1F-11)', async () => {
    const base = rec({ admins: [P('a@x'), P('ops@x')] }, { 'ops@x': ID('ops') });
    const next = rec({ admins: [P('a@x'), P('ops@x'), P('n@x')] }, { 'ops@x': ID('ops') });
    const r = await run([{ by: '', byId: ID('ops'), r: next }, { by: DEF, r: base }]);
    expect(mails(r!.rec.roles.admins)).toEqual(['a@x', 'ops@x', 'n@x']);
    // id 표에 없는 id면 믿지 않는다
    const r2 = await run([{ by: '', byId: ID('other'), r: next }, { by: DEF, r: base }]);
    expect(mails(r2!.rec.roles.admins)).toEqual(['a@x', 'ops@x']);
  });

  it('담당자가 관리자 메일에 자기 id를 붙여 관리자 행세를 할 수 없다(id 표는 관리자 판에서만 바뀜)', async () => {
    const base = rec({ admins: [P('a@x')], enrollment: { managers: [P('m@x')] } });
    const sneaky = rec({ ...base.roles }, { 'a@x': ID('m') });
    const r1 = await run([{ by: 'm@x', byId: ID('m'), r: sneaky }, { by: DEF, r: base }]);
    expect(r1!.rec.ids).toEqual({});
    expect(r1!.latestOk).toBe(false);
    // 그다음 판(메일이 빈 채 같은 id로 저장)도 관리자로 보지 않는다
    const r2 = await run([{ by: '', byId: ID('m'), r: rec({ admins: [P('a@x'), P('m@x')] }) }, { by: 'm@x', byId: ID('m'), r: sneaky }, { by: DEF, r: base }]);
    expect(mails(r2!.rec.roles.admins)).toEqual(['a@x']);
  });

  it('명단과 관계없는 분이 쓴 판은 내용을 읽지 않고, 가장 최근 기본 관리자 판보다 오래된 판도 읽지 않는다', async () => {
    const loads: number[] = [];
    const r = await run(
      [
        { by: 'x@x', r: rec({ admins: [P('x@x')] }) },
        { by: DEF, r: rec({ admins: [P('a@x')] }) },
        { by: 'old@x', r: rec({ admins: [P('old@x')] }) },
        { by: DEF, r: rec({ admins: [P('old@x')] }) }
      ],
      loads
    );
    expect(mails(r!.rec.roles.admins)).toEqual(['a@x']);
    expect(loads).toEqual([1]);
  });

  it('acceptVersion: 관리자 판은 통째로 받아들인다', () => {
    const prev = rec({ admins: [P('a@x')] });
    const next = rec({ admins: [P('b@x')], m365: { managers: [P('m@x')] } }, { 'b@x': ID('b') });
    expect(acceptVersion(prev, next, { id: '1', by: 'a@x' })).toEqual({ rec: next, all: true });
  });
});

// ------------------------------------------------------------------ 명단 칸 다루기

describe('명단 칸: 설정 파일에서 빼고 끼우기', () => {
  const settings = {
    admins: [P('a@x')],
    classChangeManagers: [P('c@x')],
    enrollment: { managers: [P('e@x')], head: '머리' },
    m365: { managers: [P('m@x')] },
    duty: { managers: { lunch: [P('l@x')] } },
    training: { depts: { t1: { name: '연수부' } }, managers: { t1: [P('t@x')] } },
    deptGroups: [{ id: 'd1', name: '교무부', people: [] }],
    deptSpaces: { d1: { on: true, managers: [P('h@x')] } },
    weeklyPlan: { depts: { d1: { writers: [P('w@x')], tag: '교무' } }, posters: [P('p@x')] },
    notice: { text: '공지' }
  } as unknown as IAppSettings;

  it('stripRoles는 명단 칸만 빼고 다른 설정은 그대로 둔다', () => {
    const s = stripRoles(settings);
    expect(pickRoles(s)).toEqual({});
    expect(s.notice).toEqual({ text: '공지' });
    expect(s.enrollment).toEqual({ head: '머리' });
    expect((s.weeklyPlan as unknown as { depts: { d1: { tag: string } } }).depts.d1.tag).toBe('교무');
    expect((s.training as { depts?: unknown }).depts).toBeDefined();
    expect(settings.admins).toHaveLength(1); // 원본은 그대로
  });

  it('applyRoles는 설정 파일의 명단을 버리고 믿는 명단을 끼운다. 지운 부서 공간은 되살리지 않는다', () => {
    const roles: IRoles = { admins: [P('z@x')], deptSpaces: { d1: { managers: [P('y@x')] }, gone: { managers: [P('q@x')] } } };
    const s = applyRoles(settings, roles);
    expect(mails(s.admins)).toEqual(['z@x']);
    expect(s.m365).toEqual({});
    expect(mails(s.deptSpaces!.d1.managers)).toEqual(['y@x']);
    expect(s.deptSpaces!.gone).toBeUndefined();
  });

  it('배열이 아닌 명단 칸(손으로 고치다 깨짐)은 없는 것으로 보고, 관리자 판정이 깨지지 않는다(N-6)', () => {
    const broken = { admins: 'a@x', classChangeManagers: { x: 1 }, enrollment: { managers: 3 } } as unknown as IAppSettings;
    expect(pickRoles(broken)).toEqual({});
    const cfg: IAppConfig = { ...DEFAULT_CONFIG, feedbackEmail: DEF };
    expect(mails(adminList(cfg, broken))).toEqual([DEF]);
    expect(() => isAdmin(cfg, { me: { mail: 'a@x', userPrincipalName: 'a@x' }, settings: broken })).not.toThrow();
    expect(isAdmin(cfg, { me: { mail: 'a@x', userPrincipalName: 'a@x' }, settings: broken })).toBe(false);
  });

  it('__proto__ 같은 열쇠는 명단 칸으로 보지 않는다', () => {
    const evil = JSON.parse('{"duty":{"managers":{"__proto__":[{"name":"x","email":"x@x"}]}}}') as IAppSettings;
    expect(pickRoles(evil)).toEqual({});
  });

  it('roleDiff: 순서·표시 이름 차이는 같게 보고, 수업 변경 담당자는 정한 적 없음과 빈 목록을 구분한다', () => {
    expect(roleDiff({ admins: [P('a@x'), P('b@x')] }, { admins: [{ name: '비', email: 'B@x' }, P('a@x')] })).toEqual([]);
    expect(roleDiff({}, { m365: { managers: [] } })).toEqual([]);
    expect(roleDiff({}, { classChangeManagers: [] }).map((d) => d.path)).toEqual([['classChangeManagers']]);
  });

  it('1회차(배포 전) 모양 { admins }도 읽고, 사용자 id가 아닌 값은 id 표에 넣지 않는다', () => {
    expect(parseRoleRecord({ admins: [P('a@x')] })!.roles).toEqual({ admins: [P('a@x')] });
    expect(parseRoleRecord({ roles: {}, ids: { 'a@x': ID('a'), 'b@x': 'not an id' } })!.ids).toEqual({ 'a@x': ID('a') });
    expect(parseRoleRecord('x')).toBeUndefined();
  });

  it('역할 표(roleRows)에 주간 계획 작성 담당자·올리는 분이 있고, 설정의 모든 명단 칸이 표에 있다(N-43·N-54)', () => {
    const keys = roleRows({ ...DEFAULT_CONFIG }, { settings }).map((r) => r.key);
    expect(keys).toContain('weeklyPlan.posters');
    expect(keys).toContain('weeklyPlan.depts.d1.writers');
    const paths = rolePaths(settings);
    expect(paths.length).toBeGreaterThanOrEqual(9);
    paths.forEach((p) => expect(keys).toContain(p[0] === 'deptSpaces' ? p.slice(0, 2).join('.') : p.join('.')));
  });
});

// ------------------------------------------------------------------ 가짜 드라이브(권한 명단 판 기록 + 설정 파일 eTag)

const SETTINGS = '편의 기능 설정.json';
interface IVer {
  id: string;
  by: string;
  byId: string;
  body: string;
}
class FakeDrive {
  /** 권한 명단 판(최근 것부터) */
  public versions: IVer[] = [];
  public files = new Map<string, string>();
  public tags = new Map<string, number>();
  /** 지금 앱을 쓰는 분(파일 판의 '고친 분') */
  public user = { mail: DEF, id: ID(DEF) };
  public failVersions = false;
  /** 라이브러리 판 기록이 꺼져 판 목록이 빈 경우 */
  public noVersionList = false;
  public pageSize = 0;
  public prunedBelow = -1;
  public contentReads = 0;
  public canAskScopes = false;
  private roleTag(): string {
    return `"r${this.versions.length}"`;
  }
  private addVersion(body: string): { id: string; eTag: string } {
    this.versions.unshift({ id: `${this.versions.length + 1}.0`, by: this.user.mail, byId: this.user.id, body });
    return { id: 'R', eTag: this.roleTag() };
  }
  /** 다른 분이 앱 밖에서 파일을 직접 고침 */
  public tamper(by: string, roles: IRoles, byId: string = ''): void {
    this.versions.unshift({ id: `${this.versions.length + 1}.0`, by, byId, body: JSON.stringify({ v: 2, roles }) });
  }
  public settings(): IAppSettings {
    return JSON.parse(this.files.get(SETTINGS) || '{}') as IAppSettings;
  }
  async call<T>(method: string, path: string): Promise<T> {
    await Promise.resolve();
    const metaPath = `/drives/D/items/F:/${encodeURIComponent(ROLE_RECORD_FILE)}:?$select=id,eTag,lastModifiedBy,lastModifiedDateTime`;
    if (method === 'GET' && path === metaPath) {
      if (!this.versions.length) throw status(404);
      return { id: 'R', eTag: this.roleTag(), lastModifiedBy: { user: { email: this.versions[0].by, id: this.versions[0].byId } } } as unknown as T;
    }
    const vm = /^(?:https:\/\/graph\.microsoft\.com\/v1\.0)?\/drives\/D\/items\/R\/versions\?\$select=[^&]*(?:&page=(\d+))?$/.exec(path);
    if (method === 'GET' && vm) {
      if (this.failVersions) throw status(503);
      if (this.noVersionList) return { value: [] } as unknown as T;
      const rows = this.versions.map((v) => ({ id: v.id, lastModifiedBy: { user: { email: v.by, id: v.byId } }, lastModifiedDateTime: `t${v.id}` }));
      if (!this.pageSize) return { value: rows } as unknown as T;
      const page = Number(vm[1] || 0);
      const out: { value: unknown[]; '@odata.nextLink'?: string } = { value: rows.slice(page * this.pageSize, (page + 1) * this.pageSize) };
      if ((page + 1) * this.pageSize < rows.length) out['@odata.nextLink'] = `https://graph.microsoft.com/v1.0/drives/D/items/R/versions?$select=id&page=${page + 1}`;
      return out as unknown as T;
    }
    if (method === 'GET' && path === '/drives/D/items/R/content') {
      this.contentReads++;
      if (!this.versions.length) throw status(404);
      return enc(this.versions[0].body) as unknown as T;
    }
    const m = /^\/drives\/D\/items\/R\/versions\/([^/]+)\/content$/.exec(path);
    if (method === 'GET' && m) {
      this.contentReads++;
      const i = this.versions.findIndex((x) => x.id === decodeURIComponent(m[1]));
      if (i < 0 || (this.prunedBelow >= 0 && i >= this.prunedBelow)) throw status(404);
      return enc(this.versions[i].body) as unknown as T;
    }
    const u = /^\/users\/([^?]+)\?\$select=id$/.exec(path);
    if (method === 'GET' && u) return { id: ID(decodeURIComponent(u[1])) } as unknown as T;
    const c = /^\/drives\/D\/items\/(.+)\/content$/.exec(path);
    if (method === 'GET' && c) {
      const v = this.files.get(c[1]);
      if (v === undefined) throw status(404);
      return enc(v) as unknown as T;
    }
    throw status(404);
  }
  async childAt(_d: string, _f: string, rel: string): Promise<{ id: string; eTag: string } | undefined> {
    await Promise.resolve();
    if (rel === ROLE_RECORD_FILE) return this.versions.length ? { id: 'R', eTag: this.roleTag() } : undefined;
    return this.files.has(rel) ? { id: rel, eTag: `"${this.tags.get(rel) || 0}"` } : undefined;
  }
  async downloadAt(_d: string, _f: string, rel: string): Promise<ArrayBuffer> {
    await Promise.resolve();
    const v = this.files.get(rel);
    if (v === undefined) throw status(404);
    return enc(v);
  }
  async replaceContent(_d: string, itemId: string, buf: ArrayBuffer, ifMatch?: string): Promise<{ id: string; eTag: string }> {
    await Promise.resolve();
    const text = new TextDecoder().decode(buf);
    if (itemId === 'R') {
      if (!this.versions.length) throw status(404);
      if (ifMatch && ifMatch !== this.roleTag()) throw status(412);
      return this.addVersion(text);
    }
    if (!this.files.has(itemId)) throw status(404);
    if (ifMatch && ifMatch !== `"${this.tags.get(itemId) || 0}"`) throw status(412);
    this.files.set(itemId, text);
    this.tags.set(itemId, (this.tags.get(itemId) || 0) + 1);
    return { id: itemId, eTag: `"${this.tags.get(itemId)}"` };
  }
  async uploadIn(_d: string, _f: string, rel: string, buf: ArrayBuffer, conflict: string): Promise<{ id: string; eTag: string }> {
    await Promise.resolve();
    const text = new TextDecoder().decode(buf);
    if (rel === ROLE_RECORD_FILE) {
      if (conflict === 'fail' && this.versions.length) throw status(409);
      return this.addVersion(text);
    }
    if (conflict === 'fail' && this.files.has(rel)) throw status(409);
    this.files.set(rel, text);
    this.tags.set(rel, (this.tags.get(rel) || 0) + 1);
    return { id: rel, eTag: `"${this.tags.get(rel)}"` };
  }
}
const asGraph = (g: FakeDrive): Graph => g as unknown as Graph;
const LOC = { driveId: 'D', folderId: 'F' };
const CFG: IAppConfig = { ...DEFAULT_CONFIG, feedbackEmail: DEF, feedbackName: '기본' };
const me = (mail: string): { id: string; displayName: string; mail: string; userPrincipalName: string } => ({ id: ID(mail), displayName: mail, mail, userPrincipalName: mail });
/** 지금부터 who가 파일을 고친다(판의 '고친 분') */
const as = (g: FakeDrive, who: string): void => {
  g.user = { mail: who, id: ID(who) };
};

type CfgMod = typeof import('./config');
/** 앱 한 벌(따로 읽은 상태). 같은 기기(localStorage)를 나눠 쓴다 */
function app(): CfgMod {
  let m: CfgMod | undefined;
  jest.isolateModules(() => {
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    m = require('./config') as CfgMod;
  });
  return m as CfgMod;
}
interface IOpened {
  mod: CfgMod;
  data: { settings: IAppSettings; settingsLoc: typeof LOC; me: ReturnType<typeof me> };
}
/** who가 앱을 연다(설정 파일 + 권한 명단 읽기, loadAppData의 해당 부분) */
async function open(g: FakeDrive, who: string): Promise<IOpened> {
  const mod = app();
  // 저장 기준(settingsBase)을 지금 파일로 맞춘다(명단 칸은 권한 명단을 읽기 전이라 빼고)
  await mod.saveSettings(asGraph(g), { settingsLoc: LOC }, stripRoles(g.settings()));
  as(g, who);
  const settings = await mod.loadRoles(asGraph(g), CFG, LOC, g.settings(), me(who));
  return { mod, data: { settings, settingsLoc: LOC, me: me(who) } };
}
const adminOf = (mod: CfgMod, s: IAppSettings, who: string): boolean => mod.isAdmin(CFG, { me: me(who), settings: s });
/** 기본 관리자가 설정 파일 명단을 권한 명단으로 옮긴다 */
async function migrate(g: FakeDrive): Promise<void> {
  const boss = await open(g, DEF);
  await boss.mod.adoptRoles(asGraph(g), boss.data, boss.mod.roleStatus().fileRoles, '기본');
}
const body = (v: { v: 2; roles: IRoles }): string => JSON.stringify(v);

describe('readRoleRecord: 파일 읽기', () => {
  it('판 목록을 못 읽으면 지금 판 하나로 정하지 않고 읽기 실패로 본다(R1F-2)', async () => {
    const g = new FakeDrive();
    g.versions = [{ id: '1.0', by: DEF, byId: '', body: body({ v: 2, roles: { admins: [P('a@x')] } }) }];
    g.failVersions = true;
    expect((await readRoleRecord(asGraph(g), LOC, { mails: [DEF] })).kind).toBe('error');
  });

  it('파일이 없으면 absent', async () => {
    expect((await readRoleRecord(asGraph(new FakeDrive()), LOC, { mails: [DEF] })).kind).toBe('absent');
  });

  it('판 목록이 여러 쪽이어도 끝까지 거슬러 기본 관리자 판을 찾는다(R1C-10)', async () => {
    const g = new FakeDrive();
    g.versions = [{ id: '1.0', by: DEF, byId: '', body: body({ v: 2, roles: { admins: [P('a@x')] } }) }];
    for (let i = 0; i < 60; i++) g.tamper('x@x', { admins: [P('x@x')] });
    g.pageSize = 7;
    const r = await readRoleRecord(asGraph(g), LOC, { mails: [DEF] });
    expect(r.kind).toBe('record');
    if (r.kind === 'record') {
      expect(mails(r.rec.roles.admins)).toEqual(['a@x']);
      expect(r.latestOk).toBe(false);
    }
  });

  it('정리된 지난 판(404)은 건너뛴다: 믿을 판이 남지 않으면 untrusted', async () => {
    const g = new FakeDrive();
    g.versions = [
      { id: '2.0', by: 'x@x', byId: '', body: body({ v: 2, roles: { admins: [P('x@x')] } }) },
      { id: '1.0', by: DEF, byId: '', body: body({ v: 2, roles: { admins: [P('a@x')] } }) }
    ];
    g.prunedBelow = 1;
    expect((await readRoleRecord(asGraph(g), LOC, { mails: [DEF] })).kind).toBe('untrusted');
  });

  it('판 기록이 꺼져 판 목록이 비면 지금 판 하나만 본다(고친 분이 기본 관리자일 때만 믿음)', async () => {
    const g = new FakeDrive();
    g.noVersionList = true;
    g.versions = [{ id: '1.0', by: DEF, byId: '', body: body({ v: 2, roles: { admins: [P('a@x')] } }) }];
    expect((await readRoleRecord(asGraph(g), LOC, { mails: [DEF] })).kind).toBe('record');
    g.versions = [{ id: '2.0', by: 'a@x', byId: '', body: body({ v: 2, roles: { admins: [P('a@x')] } }) }];
    expect((await readRoleRecord(asGraph(g), LOC, { mails: [DEF] })).kind).toBe('untrusted');
  });

  it('고친 분 메일이 비고 id만 있으면 기본 관리자 id를 찾아 견준다(R1F-11)', async () => {
    const g = new FakeDrive();
    g.versions = [{ id: '1.0', by: '', byId: ID(DEF), body: body({ v: 2, roles: { admins: [P('a@x')] } }) }];
    expect((await readRoleRecord(asGraph(g), LOC, { mails: [DEF] })).kind).toBe('record');
    g.versions = [{ id: '1.0', by: '', byId: ID('x@x'), body: body({ v: 2, roles: { admins: [P('x@x')] } }) }];
    setRoleStore();
    expect((await readRoleRecord(asGraph(g), LOC, { mails: [DEF] })).kind).toBe('untrusted');
  });

  it('한 번 확인한 판은 다시 읽지 않는다(새 판만 읽음)', async () => {
    const g = new FakeDrive();
    g.versions = [{ id: '1.0', by: DEF, byId: '', body: body({ v: 2, roles: { admins: [P('a@x')] } }) }];
    await readRoleRecord(asGraph(g), LOC, { mails: [DEF] });
    const before = g.contentReads;
    g.tamper('a@x', { admins: [P('a@x'), P('b@x')] });
    const r = await readRoleRecord(asGraph(g), LOC, { mails: [DEF] });
    expect(r.kind === 'record' && mails(r.rec.roles.admins)).toEqual(['a@x', 'b@x']);
    expect(g.contentReads - before).toBe(1);
  });
});

describe('앱에서: 설정 파일 명단은 믿지 않는다', () => {
  it('권한 명단이 아직 없으면 기본 관리자만 관리자이고, 설정 파일에 넣은 관리자·담당자는 권한이 없다(R1C-2·R1F-1·R1F-5·R1C-1)', async () => {
    const g = new FakeDrive();
    g.files.set(
      SETTINGS,
      JSON.stringify({ admins: [P('a@x'), P('x@x')], m365: { managers: [P('x@x')] }, training: { depts: { t1: { name: '연수' } }, managers: { t1: [P('x@x')] } } })
    );
    const { mod, data } = await open(g, 'x@x');
    expect(adminOf(mod, data.settings, 'x@x')).toBe(false);
    expect(adminOf(mod, data.settings, 'a@x')).toBe(false);
    expect(adminOf(mod, data.settings, DEF)).toBe(true);
    expect(mod.isM365Manager(data.settings, 'x@x')).toBe(false);
    // 연수 확인 파일 등 '누가 썼는지' 확인(U-3)도 믿는 명단으로
    const t = mod.trustedSettingsNow()!;
    expect(t.admins).toEqual([DEF]);
    expect((t.settings.training as { managers?: unknown }).managers).toBeUndefined();
    // 앱을 열기만 해서는 권한 명단을 만들지 않는다(기본 관리자가 열어도)
    await open(g, DEF);
    expect(g.versions).toHaveLength(0);
  });

  it('기본 관리자가 명단을 보고 옮기기를 누르면 그 명단이 첫 판이 된다. 다른 관리자는 옮길 수 없다', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')], duty: { managers: { lunch: [P('d@x')] } } }));
    const other = await open(g, 'a@x');
    expect(other.mod.roleActions(other.data.me).adopt).toBe(false);
    await expect(other.mod.adoptRoles(asGraph(g), other.data, other.mod.roleStatus().fileRoles, 'a')).rejects.toThrow(/기본 관리자/);
    expect(other.mod.roleNote(other.data.me)).toMatch(/명단 옮기기 확인/);
    expect(g.versions).toHaveLength(0);

    const boss = await open(g, DEF);
    expect(boss.mod.roleActions(boss.data.me).adopt).toBe(true);
    const saved = await boss.mod.adoptRoles(asGraph(g), boss.data, boss.mod.roleStatus().fileRoles, '기본');
    expect(mails(saved.admins)).toEqual(['a@x']);
    expect(g.versions).toHaveLength(1);
    expect(g.settings().rolesSince).toBeTruthy();

    const later = await open(g, 'a@x');
    expect(later.mod.roleStatus().kind).toBe('record');
    expect(adminOf(later.mod, later.data.settings, 'a@x')).toBe(true);
    expect(mails(later.data.settings.duty!.managers!.lunch)).toEqual(['d@x']);
    expect(later.mod.roleNote(later.data.me)).toBeUndefined();
  });

  it('관리자가 관리자·담당자를 바꾸면 권한 명단에 쓰고, 설정 파일에는 사본만 적는다', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')] }));
    await migrate(g);
    const A = await open(g, 'a@x');
    const saved = await A.mod.saveSettingsAs(asGraph(g), A.data, { ...A.data.settings, m365: { managers: [P('m@x')] } }, 'm365.managers', 'a');
    expect(mails(saved.m365!.managers)).toEqual(['m@x']);
    expect(g.versions[0].by).toBe('a@x');
    expect(mails(g.settings().m365!.managers)).toEqual(['m@x']);
    const T = await open(g, 'm@x');
    expect(T.mod.isM365Manager(T.data.settings, 'm@x')).toBe(true);
    // 관리자 판에는 고친 분 확인용 사용자 id도 적는다(메일함 없는 계정 대비)
    expect((JSON.parse(g.versions[0].body) as IRoleRecord).ids!['a@x']).toBe(ID('a@x'));
  });

  it('두 관리자가 동시에 서로 다른 사람을 넣거나 빼면 둘 다 반영된다(If-Match + 3-way 병합)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x'), P('z@x')] }));
    await migrate(g);
    const A = await open(g, 'a@x');
    const Z = await open(g, 'z@x');
    as(g, 'a@x');
    await A.mod.saveSettingsAs(asGraph(g), A.data, { ...A.data.settings, admins: [P('a@x'), P('z@x'), P('x@x')] }, 'admins', 'a');
    as(g, 'z@x');
    await Z.mod.saveSettingsAs(asGraph(g), Z.data, { ...Z.data.settings, admins: [P('z@x'), P('y@x')] }, 'admins', 'z');
    const r = await readRoleRecord(asGraph(g), LOC, { mails: [DEF] });
    expect(r.kind === 'record' && mails(r.rec.roles.admins).sort()).toEqual(['x@x', 'y@x', 'z@x']);
    expect(mails(g.settings().admins).sort()).toEqual(['x@x', 'y@x', 'z@x']);
  });

  it('관리자를 0명으로 저장하려 하면 거절한다', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')] }));
    await migrate(g);
    const A = await open(g, 'a@x');
    await expect(A.mod.saveSettingsAs(asGraph(g), A.data, { ...A.data.settings, admins: [] }, 'admins', 'a')).rejects.toThrow(/한 명 이상/);
  });

  it('담당자는 자기 명단을 넘길 수 있지만, 자기를 다른 명단에 넣으면 적용되지 않고 관리자에게 흔적 안내가 보인다', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')], duty: { managers: { lunch: [P('d@x')] } } }));
    await migrate(g);
    const D = await open(g, 'd@x');
    await D.mod.saveSettingsAs(asGraph(g), D.data, { ...D.data.settings, duty: { managers: { lunch: [P('e@x')] } } } as IAppSettings, 'duty.managers.lunch', 'd');
    const E = await open(g, 'e@x');
    expect(mails(E.data.settings.duty!.managers!.lunch)).toEqual(['e@x']);
    // e가 자기를 M365 담당자로 넣으려 함(화면이 막아도 파일을 직접 고칠 수 있는 경우)
    await expect(E.mod.saveSettingsAs(asGraph(g), E.data, { ...E.data.settings, m365: { managers: [P('e@x')] } }, 'm365.managers', 'e')).rejects.toThrow(
      /적용되지 않았습니다/
    );
    const A = await open(g, 'a@x');
    expect(A.mod.isM365Manager(A.data.settings, 'e@x')).toBe(false);
    expect(A.mod.roleStatus().tampered).toBe(true);
    expect(A.mod.roleNote(A.data.me)).toMatch(/흔적/);
    // 관리자가 '명단 다시 저장'을 누르면 흔적 안내가 사라진다
    await A.mod.resaveRoles(asGraph(g), A.data);
    const A2 = await open(g, 'a@x');
    expect(A2.mod.roleStatus().tampered).toBe(false);
    expect(A2.mod.roleNote(A2.data.me)).toBeUndefined();
  });

  it('관리자가 아닌 분이 앱 밖에서 파일에 자기를 관리자로 적어도 믿지 않는다(R1C-2)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')] }));
    await migrate(g);
    g.tamper('x@x', { admins: [P('a@x'), P('x@x')] }, ID('x@x'));
    const X = await open(g, 'x@x');
    expect(adminOf(X.mod, X.data.settings, 'x@x')).toBe(false);
  });

  it('권한 명단 파일을 지우면 설정 파일로 돌아가지 않고, 이 기기에서 마지막으로 확인한 명단으로 버틴다(R1F-1)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')] }));
    await migrate(g);
    await open(g, 'a@x'); // 이 기기에서 믿을 수 있는 명단을 확인
    // 누군가 파일을 지우고 설정 파일에 자기를 넣음
    g.versions = [];
    g.files.set(SETTINGS, JSON.stringify({ ...g.settings(), admins: [P('a@x'), P('x@x')] }));
    const X = await open(g, 'x@x');
    expect(adminOf(X.mod, X.data.settings, 'x@x')).toBe(false);
    expect(adminOf(X.mod, X.data.settings, 'a@x')).toBe(true);
    const A = await open(g, 'a@x');
    expect(A.mod.roleStatus()).toEqual(expect.objectContaining({ kind: 'absent', since: true, fromCache: true }));
    expect(A.mod.roleNote(A.data.me)).toMatch(/없어졌습니다/);
    // 기기에 기억이 없으면(다른 기기) 기본 관리자만
    window.localStorage.clear();
    const Y = await open(g, 'a@x');
    expect(adminOf(Y.mod, Y.data.settings, 'a@x')).toBe(false);
    expect(adminOf(Y.mod, Y.data.settings, DEF)).toBe(true);
  });

  it('권한 명단을 잠깐 읽지 못해도 앱은 열리고(마지막으로 확인한 명단), 그동안 명단 저장은 거절한다(R1F-9·R1F-2)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')] }));
    await migrate(g);
    await open(g, 'a@x');
    g.failVersions = true;
    const A = await open(g, 'a@x');
    expect(A.mod.roleStatus().kind).toBe('error');
    expect(adminOf(A.mod, A.data.settings, 'a@x')).toBe(true);
    expect(A.mod.roleNote(A.data.me)).toMatch(/읽지 못했습니다/);
    await expect(A.mod.saveSettingsAs(asGraph(g), A.data, { ...A.data.settings, admins: [P('a@x'), P('n@x')] }, 'admins', 'a')).rejects.toThrow(/확인하지 못해/);
    // 명단이 아닌 설정은 저장된다(설정 파일 명단 칸은 건드리지 않음)
    await A.mod.saveSettingsAs(asGraph(g), A.data, { ...A.data.settings, notice: { text: '공지' } }, 'notice', 'a');
    expect(g.settings().notice!.text).toBe('공지');
    expect(mails(g.settings().admins)).toEqual(['a@x']);
  });

  it('믿을 수 있는 명단이 없을 때 다른 설정을 저장해도 설정 파일의 명단 칸은 그대로 둔다(R1F-13)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x'), P('b@x')], m365: { managers: [P('m@x')] } }));
    const boss = await open(g, DEF);
    await boss.mod.saveSettingsAs(asGraph(g), boss.data, { ...boss.data.settings, notice: { text: 'n' } }, 'notice', '기본');
    expect(mails(g.settings().admins)).toEqual(['a@x', 'b@x']);
    expect(mails(g.settings().m365!.managers)).toEqual(['m@x']);
    expect(g.versions).toHaveLength(0);
  });

  it('설정 파일 명단이 권한 명단과 다르면(옛 버전 화면 등) 관리자에게 차이를 보이고, 반영·버리기를 고를 수 있다(R1F-13·R1F-14)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')] }));
    await migrate(g);
    // 옛 버전 화면에서 관리자 b를 넣음(설정 파일에만 들어감)
    g.files.set(SETTINGS, JSON.stringify({ ...g.settings(), admins: [P('a@x'), P('b@x')] }));
    const A = await open(g, 'a@x');
    expect(adminOf(A.mod, A.data.settings, 'b@x')).toBe(false);
    expect(A.mod.roleStatus().fileDiff.map((d) => d.path)).toEqual([['admins']]);
    expect(A.mod.roleActions(A.data.me)).toEqual({ adopt: true, resave: false, discard: true });
    expect(A.mod.roleNote(A.data.me)).toMatch(/다릅니다/);
    // 관리자·담당자가 아닌 분에게는 안내가 보이지 않는다
    const T = await open(g, 't@x');
    expect(T.mod.roleNote(T.data.me)).toBeUndefined();
    // 반영
    as(g, 'a@x');
    await A.mod.adoptRoles(asGraph(g), A.data, A.mod.roleStatus().fileRoles, 'a');
    const A2 = await open(g, 'a@x');
    expect(adminOf(A2.mod, A2.data.settings, 'b@x')).toBe(true);
    expect(A2.mod.roleStatus().fileDiff).toEqual([]);
    // 버리기: 다시 설정 파일을 고친 뒤 버리면 사본이 권한 명단으로 돌아간다
    g.files.set(SETTINGS, JSON.stringify({ ...g.settings(), admins: [P('q@x')] }));
    const A3 = await open(g, 'a@x');
    await A3.mod.discardFileRoles(asGraph(g), A3.data);
    expect(mails(g.settings().admins)).toEqual(['a@x', 'b@x']);
  });

  it('로그인 이름(UPN)이 명단 메일과 같으면 메일 주소가 달라도 관리자다(R1F-11)', () => {
    expect(isAdmin(CFG, { me: { mail: 'alias@x', userPrincipalName: 'a@x' }, settings: { admins: [P('a@x')] } })).toBe(true);
    expect(isAdmin(CFG, { me: { mail: '', userPrincipalName: 'a@x' }, settings: { admins: [P('a@x')] } })).toBe(true);
  });

  it('안내 막대는 닫으면 7일 동안 다시 띄우지 않고, 닫으면 듣는 화면에 알린다(R1U-12)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')] }));
    const A = await open(g, 'a@x');
    const text = A.mod.roleNote(A.data.me)!;
    expect(text).toBeTruthy();
    let heard = 0;
    const stop = A.mod.onRoleNote(() => heard++);
    A.mod.dismissRoleNote(text);
    expect(heard).toBe(1);
    stop();
    A.mod.dismissRoleNote(text);
    expect(heard).toBe(1);
    expect(A.mod.roleNote(A.data.me)).toBeUndefined();
    expect(A.mod.roleNote(A.data.me, { all: true })).toBe(text);
  });
});

describe('secureAdminRecord: 권한 명단 파일 잠그기', () => {
  const deps = (versioning: boolean): { d: ICenterFolderDeps; posts: string[] } => {
    const posts: string[] = [];
    let uid = 100;
    const d: ICenterFolderDeps = {
      call: async <T,>(): Promise<T> => ({ sharepointIds: { siteUrl: 'https://s', listId: 'L', listItemId: '7' } }) as unknown as T,
      sp: async <T,>(_u: string, m: string, p: string): Promise<T> => {
        if (m === 'POST') {
          posts.push(p);
          return (p === 'web/ensureuser' ? { Id: uid++ } : undefined) as unknown as T;
        }
        if (p.indexOf('EnableVersioning') >= 0) return { EnableVersioning: versioning } as unknown as T;
        if (p.indexOf('associatedownergroup') >= 0) return { Id: 1 } as unknown as T;
        const k = /getbytype\((\d)\)/.exec(p);
        if (k) return { Id: Number(k[1]) * 10 } as unknown as T;
        if (p.indexOf('HasUniqueRoleAssignments') >= 0) return { HasUniqueRoleAssignments: true } as unknown as T;
        return { value: [] } as unknown as T;
      }
    };
    return { d, posts };
  };
  it('라이브러리 판 기록이 꺼져 있으면 알린다(R1F-4)', async () => {
    expect((await secureAdminRecord(deps(false).d, '/p:', ['a@x'])).versioningOff).toMatch(/판\(버전\) 기록/);
    expect((await secureAdminRecord(deps(true).d, '/p:', ['a@x'])).versioningOff).toBeUndefined();
  });
  it('관리자·담당자·기본 관리자 모두에게 편집을 준다(R1F-10)', async () => {
    const { d, posts } = deps(true);
    const r = await secureAdminRecord(d, '/p:', ['a@x', 'D@x', DEF]);
    expect(r.ok).toBe(true);
    expect(r.added).toEqual(['a@x', 'd@x', DEF]);
    expect(posts.filter((p) => p === 'web/ensureuser')).toHaveLength(3);
  });
});
