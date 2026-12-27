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
  authorMismatch,
  lastGoodRoles,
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
import { adoptConfirmText, pickerWarning, roleRows, unconfirmedKey, unconfirmedPeople } from './roles';
import { IRoleRequest, REQUEST_CHECK_DEPTH } from './roleGuard';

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
/** 판 번호로 만든 저장 시각(1.0 = 2026-01-01 01:00Z, 한 판에 한 시간씩) */
const atOf = (id: string): string => new Date(Date.UTC(2026, 0, 1) + parseFloat(id) * 3600e3).toISOString();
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
      const rows = this.versions.map((v) => ({ id: v.id, lastModifiedBy: { user: { email: v.by, id: v.byId } }, lastModifiedDateTime: atOf(v.id) }));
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
async function open(g: FakeDrive, who: string, cfg: IAppConfig = CFG): Promise<IOpened> {
  const mod = app();
  // 저장 기준(settingsBase)을 지금 파일로 맞춘다(명단 칸은 권한 명단을 읽기 전이라 빼고)
  await mod.saveSettings(asGraph(g), { settingsLoc: LOC }, stripRoles(g.settings()));
  as(g, who);
  const settings = await mod.loadRoles(asGraph(g), cfg, LOC, g.settings(), me(who));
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

  it('담당자가 자기 명단을 넘기면 권한 명단은 그대로이고 인수인계 요청으로 남아, 관리자가 반영한다(R2F-7)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')], duty: { managers: { lunch: [P('d@x')] } } }));
    await migrate(g);
    const D = await open(g, 'd@x');
    expect(D.mod.canWriteRoles(D.data.me)).toBe(false);
    const n = g.versions.length;
    const back = await D.mod.saveSettingsAs(asGraph(g), D.data, { ...D.data.settings, duty: { managers: { lunch: [P('e@x')] } } } as IAppSettings, 'duty.managers.lunch', 'd');
    // 권한 명단에는 쓰지 않는다(담당자는 파일을 읽기만)
    expect(g.versions).toHaveLength(n);
    expect(mails(back.duty!.managers!.lunch)).toEqual(['d@x']);
    expect(g.settings().roleRequests).toHaveLength(1);
    const E = await open(g, 'e@x');
    expect(mails(E.data.settings.duty!.managers!.lunch)).toEqual(['d@x']);
    // 관리자에게 안내 막대와 요청이 보인다
    const A = await open(g, 'a@x');
    expect(A.mod.roleNoteInfo(A.data.me)).toEqual(expect.objectContaining({ key: expect.stringMatching(/^requests\|/), days: 7 }));
    const [req] = A.mod.roleStatus().requests;
    expect(req).toEqual(expect.objectContaining({ path: ['duty', 'managers', 'lunch'], byMail: 'd@x' }));
    expect(mails(req.want)).toEqual(['e@x']);
    await A.mod.approveRoleRequest(asGraph(g), A.data, req.id, 'a');
    expect(g.versions[0].by).toBe('a@x');
    expect(g.settings().roleRequests).toBeUndefined();
    const E2 = await open(g, 'e@x');
    expect(mails(E2.data.settings.duty!.managers!.lunch)).toEqual(['e@x']);
  });

  it('담당자가 자기를 다른 명단에 넣어도 요청일 뿐 권한이 없고, 관리자가 지울 수 있다', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')], duty: { managers: { lunch: [P('d@x')] } } }));
    await migrate(g);
    const D = await open(g, 'd@x');
    await D.mod.saveSettingsAs(asGraph(g), D.data, { ...D.data.settings, m365: { managers: [P('d@x')] } }, 'm365.managers', 'd');
    const A = await open(g, 'a@x');
    expect(A.mod.isM365Manager(A.data.settings, 'd@x')).toBe(false);
    const [req] = A.mod.roleStatus().requests;
    await A.mod.dropRoleRequest(asGraph(g), A.data, req.id);
    expect(g.settings().roleRequests).toBeUndefined();
    // 담당자는 요청을 지울 수 없다
    await expect(D.mod.dropRoleRequest(asGraph(g), D.data, 'x')).rejects.toThrow(/관리자만/);
  });

  it('예전 판(파일을 잠그기 전)에 담당자가 자기를 다른 명단에 넣은 흔적은 무시하고 관리자에게 알린다', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')], duty: { managers: { lunch: [P('d@x')] } } }));
    await migrate(g);
    g.tamper('d@x', { admins: [P('a@x')], duty: { managers: { lunch: [P('d@x')] } }, m365: { managers: [P('d@x')] } }, ID('d@x'));
    const A = await open(g, 'a@x');
    expect(A.mod.isM365Manager(A.data.settings, 'd@x')).toBe(false);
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
    await expect(A.mod.saveSettingsAs(asGraph(g), A.data, { ...A.data.settings, admins: [P('a@x'), P('n@x')] }, 'admins', 'a')).rejects.toThrow(/읽지 못해/);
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
    expect(A.mod.roleActions(A.data.me)).toEqual(expect.objectContaining({ adopt: true, resave: false, discard: true }));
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

  it('안내 막대는 종류별로 닫힌다: 권한이 멈춘 안내는 하루, 나머지는 7일. 닫으면 듣는 화면에 알린다(R1U-12·R2U-4)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')] }));
    const A = await open(g, 'a@x');
    const note = A.mod.roleNoteInfo(A.data.me)!;
    expect(note).toEqual(expect.objectContaining({ key: 'absent-first', days: 1 }));
    let heard = 0;
    const stop = A.mod.onRoleNote(() => heard++);
    A.mod.dismissRoleNote(note.key);
    expect(heard).toBe(1);
    stop();
    A.mod.dismissRoleNote(note.key);
    expect(heard).toBe(1);
    expect(A.mod.roleNote(A.data.me)).toBeUndefined();
    expect(A.mod.roleNote(A.data.me, { all: true })).toBe(note.text);
    // 하루가 지나면 다시 뜬다
    const now = Date.now();
    const spy = jest.spyOn(Date, 'now').mockReturnValue(now + 25 * 3600e3);
    try {
      expect(A.mod.roleNote(A.data.me)).toBe(note.text);
    } finally {
      spy.mockRestore();
    }
  });

  it('읽기 실패 안내는 오류 글이 바뀌어도 종류(key)로 닫힌다(R2U-4)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')] }));
    await migrate(g);
    await open(g, 'a@x');
    g.failVersions = true;
    const A = await open(g, 'a@x');
    const note = A.mod.roleNoteInfo(A.data.me)!;
    expect(note.key).toBe('error');
    A.mod.dismissRoleNote(note.key);
    const A2 = await open(g, 'a@x');
    expect(A2.mod.roleNoteInfo(A2.data.me)).toBeUndefined();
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
    expect((await secureAdminRecord(deps(false).d, '/p:', ['a@x'])).versioningOff).toMatch(/버전 기록이 꺼져/);
    expect((await secureAdminRecord(deps(true).d, '/p:', ['a@x'])).versioningOff).toBeUndefined();
  });
  it('넘겨준 분(관리자·기본 관리자) 모두에게 편집을 준다(R1F-10)', async () => {
    const { d, posts } = deps(true);
    const r = await secureAdminRecord(d, '/p:', ['a@x', 'D@x', DEF]);
    expect(r.ok).toBe(true);
    expect(r.added).toEqual(['a@x', 'd@x', DEF]);
    expect(posts.filter((p) => p === 'web/ensureuser')).toHaveLength(3);
  });
});

// ------------------------------------------------------------------ 3회차(R2C·R2F·R2U)

describe('3회차: 권한 명단 지키기 더하기', () => {
  it('옮기기 전에는 기본 관리자도 평소 화면에서 명단을 바꿀 수 없고, 설정 파일의 다른 관리자·담당자 사본은 남는다(R2C-1)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x'), P('b@x')], m365: { managers: [P('m@x')] } }));
    const boss = await open(g, DEF);
    expect(boss.mod.roleEditBlock()).toMatch(/명단 옮기기 확인/);
    await expect(boss.mod.saveSettingsAs(asGraph(g), boss.data, { ...boss.data.settings, admins: [P(DEF), P('n@x')] }, 'admins', '기본')).rejects.toThrow(/명단 옮기기 확인/);
    expect(g.versions).toHaveLength(0);
    expect(mails(g.settings().admins)).toEqual(['a@x', 'b@x']);
    expect(mails(g.settings().m365!.managers)).toEqual(['m@x']);
    // 옮기기만 첫 판을 쓴다
    await boss.mod.adoptRoles(asGraph(g), boss.data, boss.mod.roleStatus().fileRoles, '기본');
    expect(g.versions).toHaveLength(1);
    const after = await open(g, 'b@x');
    expect(after.mod.roleEditBlock()).toBeUndefined();
    expect(adminOf(after.mod, after.data.settings, 'b@x')).toBe(true);
  });

  it('판 내용에 적힌 쓴 분과 판 기록의 고친 분이 다르면 그 판은 믿지 않는다(R2C-7)', async () => {
    expect(authorMismatch({ by: 'x@x' }, { id: '1', by: 'a@x' })).toBe(true);
    expect(authorMismatch({ by: 'a@x', byId: ID('a@x') }, { id: '1', by: 'a@x', byId: ID('a@x') })).toBe(false);
    // 메일이 비어도 id가 맞으면 같은 분
    expect(authorMismatch({ by: 'a@x', byId: ID('a@x') }, { id: '1', by: '', byId: ID('a@x') })).toBe(false);
    // 견줄 값이 없으면(예전 판) 다르다고 하지 않는다
    expect(authorMismatch({}, { id: '1', by: 'a@x' })).toBe(false);
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')] }));
    await migrate(g);
    // x가 판의 '고친 분'을 관리자 a로 꾸몄지만 내용은 앱 밖에서 쓴 것(쓴 분 x)
    g.versions.unshift({ id: `${g.versions.length + 1}.0`, by: 'a@x', byId: ID('a@x'), body: JSON.stringify({ v: 2, roles: { admins: [P('a@x'), P('x@x')] }, by: 'x@x' }) });
    const X = await open(g, 'x@x');
    expect(adminOf(X.mod, X.data.settings, 'x@x')).toBe(false);
    expect(X.mod.roleStatus().tampered).toBe(true);
    // 앱이 쓰는 판에는 쓴 분 메일·id가 함께 적힌다
    const A = await open(g, 'a@x');
    await A.mod.resaveRoles(asGraph(g), A.data);
    expect(JSON.parse(g.versions[0].body)).toEqual(expect.objectContaining({ by: 'a@x', byId: ID('a@x') }));
  });

  it('마지막으로 확인한 명단은 그 파일에만 쓴다(다른 파일로 바뀌면 버림, R2C-16)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')] }));
    await migrate(g);
    await open(g, 'a@x');
    // 앱(따로 읽은 모듈)과 같은 기기 기억(localStorage)을 본다
    setRoleStore({ get: (k) => window.localStorage.getItem(k) || undefined, set: (k, v) => window.localStorage.setItem(k, v) });
    expect(lastGoodRoles(LOC, 'R')).toBeDefined();
    expect(lastGoodRoles(LOC)).toBeDefined();
    expect(lastGoodRoles(LOC, 'other')).toBeUndefined();
  });

  it('설정에 없는 부서의 명단은 차이로 보이지 않고 따로 알린다(R2C-17)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')], deptGroups: [{ id: 'd1', name: '교무부', people: [] }], deptSpaces: { d1: { on: true, managers: [P('h@x')] } } }));
    await migrate(g);
    // 누가 설정 파일에서 부서를 지움
    const s = g.settings();
    delete s.deptSpaces;
    g.files.set(SETTINGS, JSON.stringify({ ...s, deptGroups: [] }));
    const A = await open(g, 'a@x');
    const st = A.mod.roleStatus();
    expect(st.fileDiff).toEqual([]);
    expect(st.orphans.map((d) => d.path)).toEqual([['deptSpaces', 'd1', 'managers']]);
    expect(A.mod.roleActions(A.data.me).discard).toBe(false);
  });

  it('권한을 넓히는 설정 칸(기능 공개 범위·부서 인원·같은 이름 연결)은 옮길 때의 값으로 보호한다(R2F-6)', async () => {
    const g = new FakeDrive();
    g.files.set(
      SETTINGS,
      JSON.stringify({
        admins: [P('a@x')],
        features: { zfeat: { mode: 'admin' } },
        deptGroups: [{ id: 'd1', name: '교무부', people: [P('t@x')] }],
        homonyms: [{ name: '같은이름', email: 'h1@x' }]
      })
    );
    await migrate(g);
    // 아무나 설정 파일을 고쳐 넓힘
    g.files.set(
      SETTINGS,
      JSON.stringify({
        ...g.settings(),
        features: { zfeat: { mode: 'all' } },
        deptGroups: [{ id: 'd1', name: '교무부', people: [P('t@x'), P('x@x')] }],
        homonyms: [{ name: '같은이름', email: 'h1@x' }, { name: '같은이름', email: 'x@x' }]
      })
    );
    const X = await open(g, 'x@x');
    expect(X.mod.featureState(X.data.settings, 'zfeat').mode).toBe('admin');
    expect(mails(X.data.settings.deptGroups![0].people)).toEqual(['t@x']);
    expect((X.data.settings.homonyms || []).map((h) => h.email)).toEqual(['h1@x']);
    // 칸을 지워 기본값(모두)으로 넓히는 것도 막는다
    const s = g.settings();
    delete s.features;
    g.files.set(SETTINGS, JSON.stringify(s));
    const X2 = await open(g, 'x@x');
    expect(X2.mod.featureState(X2.data.settings, 'zfeat').mode).toBe('admin');
    // 좁히는 것은 그대로 쓴다
    g.files.set(SETTINGS, JSON.stringify({ ...g.settings(), deptGroups: [{ id: 'd1', name: '교무부', people: [] }] }));
    const X3 = await open(g, 'x@x');
    expect(X3.data.settings.deptGroups![0].people).toEqual([]);
    // 관리자가 앱에서 넓히면 믿는 값도 바뀐다
    const A = await open(g, 'a@x');
    await A.mod.saveSettingsAs(asGraph(g), A.data, { ...A.data.settings, features: { zfeat: { mode: 'all' } } }, 'features', 'a');
    const T = await open(g, 't@x');
    expect(T.mod.featureState(T.data.settings, 'zfeat').mode).toBe('all');
  });

  it('부서에 연 기능: 관리자가 연 것만 보호값과 함께 남고, 옛 화면의 다른 관리자도 지금 열린 것을 새로 읽어 안다', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x'), P('c@x')], deptGroups: [{ id: 'd1', name: '가상부', people: [P('t@x')] }], deptSpaces: { d1: { on: true, managers: [P('h@x')] } } }));
    await migrate(g);
    const opens = (s: IAppSettings, l: string[]): IAppSettings => ({ ...s, deptSpaces: { ...s.deptSpaces, d1: { ...s.deptSpaces!.d1, opens: l } } });
    const C = await open(g, 'c@x');
    const A = await open(g, 'a@x');
    expect((await A.mod.saveSettingsAs(asGraph(g), A.data, opens(A.data.settings, ['ttMake']), 'deptOpens.d1', 'a')).deptSpaces!.d1.opens).toEqual(['ttMake']);
    // 다른 칸을 저장한 옛 화면은 보호값을 몰라 연 것이 없다고 보지만, 새로 읽으면 안다
    as(g, 'c@x');
    const s = await C.mod.saveSettingsAs(asGraph(g), C.data, { ...C.data.settings, notice: { text: '알림' } }, 'notice', 'c');
    expect((s.deptSpaces!.d1.opens || []).length).toBe(0);
    expect(g.settings().deptSpaces!.d1.opens).toEqual(['ttMake']);
    expect(await C.mod.deptOpensNow(asGraph(g), LOC, 'd1')).toEqual(['ttMake']);
    // 부서 관리자가 설정 파일을 직접 고쳐 더한 것은 열린 것으로 보지 않는다
    g.files.set(SETTINGS, JSON.stringify(opens(g.settings(), ['ttMake', 'duty'])));
    expect(await C.mod.deptOpensNow(asGraph(g), LOC, 'd1')).toEqual(['ttMake']);
    expect((await open(g, 't@x')).data.settings.deptSpaces!.d1.opens).toEqual(['ttMake']);
    g.failVersions = true;
    expect(await C.mod.deptOpensNow(asGraph(g), LOC, 'd1')).toBeUndefined();
    // 명단을 못 믿는 채로 앱을 열면 화면과 같은 기준(이 기기에서 확인한 보호값)으로 본다
    const X = await open(g, 'c@x');
    expect(await X.mod.deptOpensNow(asGraph(g), LOC, 'd1')).toEqual(X.data.settings.deptSpaces!.d1.opens);
  });
  it('보호를 시작하지 않은 예전 명단은 관리자가 \'지금 값으로 보호 시작\'을 누를 수 있다(R2F-6)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')], features: { zfeat: { mode: 'admin' } } }));
    // 2회차에 만든 명단(보호 칸 없음)
    g.versions = [{ id: '1.0', by: DEF, byId: ID(DEF), body: body({ v: 2, roles: { admins: [P('a@x')] } }) }];
    const A = await open(g, 'a@x');
    expect(A.mod.roleStatus().guarded).toBe(false);
    expect(A.mod.roleActions(A.data.me).guard).toBe(true);
    expect(A.mod.roleNoteInfo(A.data.me)!.key).toBe('guard');
    expect(A.mod.guardSummary(A.data.settings)[0]).toMatch(/따로 연 기능 없음/);
    await A.mod.startGuard(asGraph(g), A.data);
    g.files.set(SETTINGS, JSON.stringify({ ...g.settings(), features: { zfeat: { mode: 'all' } } }));
    const X = await open(g, 'x@x');
    expect(X.mod.roleStatus().guarded).toBe(true);
    expect(X.mod.featureState(X.data.settings, 'zfeat').mode).toBe('admin');
  });

  it('권한 명단 파일은 관리자·기본 관리자만 편집하고 담당자는 읽기만 한다(R2F-7)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')], m365: { managers: [P('m@x')] } }));
    await migrate(g);
    const A = await open(g, 'a@x');
    expect(A.mod.recordEditors().sort()).toEqual(['a@x', DEF].sort());
  });

  it('옮기기 확인 화면은 확인된 명단에 없던 이름을 \'확인 필요\'로 고른다(R2F-8)', async () => {
    const file: IRoles = { admins: [P('a@x'), P('x@x')], m365: { managers: [P('m@x')] } };
    const confirmed: IRoles = { admins: [P('a@x')], m365: { managers: [P('m@x')] } };
    expect(unconfirmedPeople(file, [confirmed])).toEqual([unconfirmedKey(['admins'], P('x@x'))]);
    // 견줄 명단이 없으면 모두 확인 필요
    expect(unconfirmedPeople(file, [])).toHaveLength(3);
    // 이 기기에서 확인한 명단이 견줄 명단으로 나온다
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')] }));
    await migrate(g);
    await open(g, 'a@x');
    g.versions = [];
    const boss = await open(g, DEF);
    const src = await boss.mod.migrationSources(asGraph(g), boss.data);
    expect(src.map((x) => mails(x.roles.admins))).toContainEqual(['a@x']);
  });

  it('기본 관리자 넘기기: 다음 분을 정하고 그분이 인수 확인을 하면 기본 관리자를 바꿔도 명단이 이어진다(R2F-12)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')], m365: { managers: [P('m@x')] } }));
    await migrate(g);
    // 다른 관리자는 다음 기본 관리자를 정할 수 없다
    const A = await open(g, 'a@x');
    expect(A.mod.roleActions(A.data.me).successor).toBe(false);
    await expect(A.mod.setSuccessor(asGraph(g), A.data, P('a@x'))).rejects.toThrow(/기본 관리자만/);
    const boss = await open(g, DEF);
    await boss.mod.setSuccessor(asGraph(g), boss.data, P('n@x'));
    const N = await open(g, 'n@x');
    expect(N.mod.roleStatus().successor!.email).toBe('n@x');
    expect(adminOf(N.mod, N.data.settings, 'n@x')).toBe(true);
    expect(N.mod.roleActions(N.data.me).takeOver).toBe(true);
    expect(N.mod.roleNoteInfo(N.data.me)!.key).toBe('successor');
    // 인수 확인 전에 기본 관리자를 바꾸면 믿을 판이 없다
    const CFG_N: IAppConfig = { ...CFG, feedbackEmail: 'n@x' };
    expect((await open(g, 'n@x', CFG_N)).mod.roleStatus().kind).toBe('untrusted');
    await N.mod.resaveRoles(asGraph(g), N.data);
    const N2 = await open(g, 'n@x');
    expect(N2.mod.roleStatus().successorSaved).toBe(true);
    expect(N2.mod.roleActions(N2.data.me).takeOver).toBe(false);
    // 배포 뒤(기본 관리자 = n): 명단이 그대로 이어진다
    const after = await open(g, 'm@x', CFG_N);
    expect(after.mod.roleStatus().kind).toBe('record');
    expect(adminOf(after.mod, after.data.settings, 'a@x')).toBe(true);
    expect(after.mod.isM365Manager(after.data.settings, 'm@x')).toBe(true);
  });

  it('관리자가 아닌 분이 쓴 판으로는 다음 기본 관리자를 바꿀 수 없다(R2F-12)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')], enrollment: { managers: [P('e@x')] } }));
    await migrate(g);
    const cur = JSON.parse(g.versions[0].body) as IRoleRecord;
    g.tamper('e@x', cur.roles, ID('e@x'));
    g.versions[0].body = JSON.stringify({ ...cur, successor: P('e@x') });
    const E = await open(g, 'e@x');
    expect(E.mod.roleStatus().successor).toBeUndefined();
    expect(E.mod.roleActions(E.data.me).takeOver).toBe(false);
  });

  it('판 기록이 꺼져 있으면 기본 관리자만 명단을 바꿀 수 있다(R2F-14)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')] }));
    await migrate(g);
    g.noVersionList = true;
    const A = await open(g, 'a@x');
    expect(A.mod.roleStatus()).toEqual(expect.objectContaining({ kind: 'record', versioningOff: true }));
    expect(A.mod.roleNoteInfo(A.data.me)!.key).toBe('versioning');
    await expect(A.mod.saveSettingsAs(asGraph(g), A.data, { ...A.data.settings, admins: [P('a@x'), P('b@x')] }, 'admins', 'a')).rejects.toThrow(/버전 기록이 꺼져/);
    const boss = await open(g, DEF);
    await boss.mod.saveSettingsAs(asGraph(g), boss.data, { ...boss.data.settings, admins: [P('a@x'), P('b@x')] }, 'admins', '기본');
    expect(mails((JSON.parse(g.versions[0].body) as IRoleRecord).roles.admins)).toEqual(['a@x', 'b@x']);
  });

  it('믿을 명단이 없고 기기 기억도 없으면 수업 변경 담당자는 비운다(소스 기본 이름에 열리지 않게, R2F-15)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')], classChangeManagers: [P('c@x')] }));
    const A = await open(g, 'a@x');
    expect(A.mod.roleStatus().roles.classChangeManagers).toEqual([]);
    expect(A.data.settings.classChangeManagers).toEqual([]);
  });

  it('그때 담당자였는지(wasInRoleAt): 판 사슬로 믿은 명단의 바뀐 시각으로 본다(R2C-2 도움)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')], enrollment: { managers: [P('e@x')] } }));
    await migrate(g); // 1.0
    const A = await open(g, 'a@x');
    await A.mod.saveSettingsAs(asGraph(g), A.data, { ...A.data.settings, enrollment: { managers: [P('f@x')] } }, 'enrollment.managers', 'a'); // 2.0
    const T = await open(g, 't@x');
    expect(T.mod.rolesTrusted()).toBe(true);
    const path = ['enrollment', 'managers'];
    expect(T.mod.wasInRoleAt(path, 'e@x', atOf('1.5'))).toBe(true);
    expect(T.mod.wasInRoleAt(path, 'f@x', atOf('1.5'))).toBe(false);
    expect(T.mod.wasInRoleAt(path, 'f@x', atOf('2.5'))).toBe(true);
    expect(T.mod.wasInRoleAt(path, 'e@x', atOf('2.5'))).toBe(false);
    // 사슬이 시작되기 전·이상한 시각은 모름
    expect(T.mod.wasInRoleAt(path, 'e@x', atOf('0.5'))).toBeUndefined();
    expect(T.mod.wasInRoleAt(path, 'e@x', 'x')).toBeUndefined();
  });

  it('설정 파일 명단 반영 확인 글은 새로 권한을 얻는 분과 빠지는 분을 적는다(R2U-1)', () => {
    const t = adoptConfirmText({ admins: [P('a@x')] }, { admins: [P('b@x')] }, {});
    expect(t).toMatch(/새로 권한을 얻는 분: b/);
    expect(t).toMatch(/권한이 빠지는 분: a/);
  });

  it('담당자·관리자 바꾸기 경고: 이메일 없는 관리자 항목과 자기가 빠지는 경우(R2C-18)', () => {
    expect(pickerWarning({ adminRole: true, admin: true, adminAfter: true, meBefore: true, meAfter: true, noMail: ['이름만'] })).toMatch(/이메일이 없어 관리자로 적용되지 않습니다/);
    expect(pickerWarning({ adminRole: true, admin: true, adminAfter: false, meBefore: true, meAfter: false, noMail: [] })).toMatch(/관리 화면을/);
    expect(pickerWarning({ adminRole: false, admin: false, adminAfter: false, meBefore: true, meAfter: false, noMail: [] })).toMatch(/이 기능을/);
    expect(pickerWarning({ adminRole: false, admin: true, adminAfter: true, meBefore: true, meAfter: false, noMail: [] })).toBeUndefined();
  });
});

describe('4회차: 권한 명단 지키기 더하기', () => {
  it('학교 자료 링크를 직접 고쳐도 보호한 값으로 읽는다(R3F-1)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')], files: { roster: 'https://s/roster.xlsx' } }));
    await migrate(g);
    expect((JSON.parse(g.versions[0].body) as IRoleRecord).guard!.files).toEqual(expect.objectContaining({ roster: 'https://s/roster.xlsx' }));
    g.files.set(SETTINGS, JSON.stringify({ ...g.settings(), files: { roster: 'https://evil/mine.xlsx' } }));
    const T = await open(g, 't@x');
    expect(T.data.settings.files!.roster).toBe('https://s/roster.xlsx');
  });

  it('예전 보호값(링크 없음)이면 관리자에게 링크 보호를 다시 시작하라고 알린다(R3F-1)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')] }));
    await migrate(g);
    const cur = JSON.parse(g.versions[0].body) as IRoleRecord;
    as(g, DEF);
    g.tamper(DEF, cur.roles, ID(DEF));
    g.versions[0].body = JSON.stringify({ ...cur, guard: { features: {}, depts: {}, homonyms: [] } });
    const A = await open(g, 'a@x');
    expect(A.mod.roleActions(A.data.me).guard).toBe(true);
    expect(A.mod.roleNoteInfo(A.data.me)!.key).toBe('guard-files');
  });

  it('다음 기본 관리자를 정하면 지금 기본 관리자도 관리자 명단에 남아 배포 뒤에도 관리자다. 지정 전에 저장한 판은 인수 확인으로 세지 않는다(R3F-2)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('n@x')] }));
    await migrate(g);
    // n은 이미 관리자라 지정 전에 판을 남겼다
    const N0 = await open(g, 'n@x');
    await N0.mod.resaveRoles(asGraph(g), N0.data);
    const boss = await open(g, DEF);
    await boss.mod.setSuccessor(asGraph(g), boss.data, P('n@x'));
    const admins = mails((JSON.parse(g.versions[0].body) as IRoleRecord).roles.admins);
    expect(admins).toEqual(expect.arrayContaining(['n@x', DEF]));
    const N = await open(g, 'n@x');
    expect(N.mod.roleStatus().successorSaved).toBe(false);
    expect(N.mod.roleActions(N.data.me).takeOver).toBe(true);
    await N.mod.resaveRoles(asGraph(g), N.data);
    expect((await open(g, 'n@x')).mod.roleStatus().successorSaved).toBe(true);
    // 배포 뒤(기본 관리자 = n): 예전 기본 관리자도 관리자
    const after = await open(g, DEF, { ...CFG, feedbackEmail: 'n@x' });
    expect(after.mod.roleStatus().kind).toBe('record');
    expect(adminOf(after.mod, after.data.settings, DEF)).toBe(true);
  });

  it('배포 뒤 새 기본 관리자에게는 인수 확인 안내를 다시 띄우지 않는다(R4F-3)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')] }));
    await migrate(g);
    const boss = await open(g, DEF);
    await boss.mod.setSuccessor(asGraph(g), boss.data, P('n@x'));
    // 배포 전: 새 분에게 인수 확인 단추
    const before = await open(g, 'n@x');
    expect(before.mod.roleActions(before.data.me).takeOver).toBe(true);
    await before.mod.resaveRoles(asGraph(g), before.data);
    // 배포 뒤(기본 관리자 = n): 사슬이 n의 버전부터 시작해도 인수 확인 단추를 다시 보이지 않고, 넘기기는 끝난 것으로 본다
    const after = await open(g, 'n@x', { ...CFG, feedbackEmail: 'n@x' });
    expect(after.mod.roleStatus().kind).toBe('record');
    expect(after.mod.roleActions(after.data.me).takeOver).toBe(false);
    expect(after.mod.roleStatus().successorSaved).toBe(true);
  });

  it('다음 기본 관리자를 정해 둔 동안에는 그분과 기본 관리자를 관리자 명단에서 뺄 수 없다(R4C-5)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')] }));
    await migrate(g);
    let boss = await open(g, DEF);
    await boss.mod.setSuccessor(asGraph(g), boss.data, P('n@x'));
    const A = await open(g, 'a@x');
    const without = (m: string): IPerson[] => A.data.settings.admins!.filter((p) => p.email !== m);
    await expect(A.mod.saveSettingsAs(asGraph(g), A.data, { ...A.data.settings, admins: without('n@x') }, 'admins', 'a')).rejects.toThrow(/다음 기본 관리자 지정을 먼저 지워/);
    await expect(A.mod.saveSettingsAs(asGraph(g), A.data, { ...A.data.settings, admins: without(DEF) }, 'admins', 'a')).rejects.toThrow(/다음 기본 관리자 지정을 먼저 지워/);
    // 다른 관리자를 더하는 것은 된다
    await A.mod.saveSettingsAs(asGraph(g), A.data, { ...A.data.settings, admins: [...A.data.settings.admins!, P('b@x')] }, 'admins', 'a');
    // 지정을 지운 뒤에는 뺄 수 있다
    boss = await open(g, DEF);
    await boss.mod.setSuccessor(asGraph(g), boss.data, undefined);
    const A2 = await open(g, 'a@x');
    await A2.mod.saveSettingsAs(asGraph(g), A2.data, { ...A2.data.settings, admins: A2.data.settings.admins!.filter((p) => p.email !== 'n@x') }, 'admins', 'a');
    expect(mails((JSON.parse(g.versions[0].body) as IRoleRecord).roles.admins)).not.toContain('n@x');
  });

  it('지정 지우기는 관리자 명단에서도 뺄지 고를 수 있다(R3F-14·R3C-11)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')] }));
    await migrate(g);
    let boss = await open(g, DEF);
    await boss.mod.setSuccessor(asGraph(g), boss.data, P('n@x'));
    boss = await open(g, DEF);
    await boss.mod.setSuccessor(asGraph(g), boss.data, undefined);
    let r = JSON.parse(g.versions[0].body) as IRoleRecord;
    expect(r.successor).toBeUndefined();
    expect(mails(r.roles.admins)).toContain('n@x');
    boss = await open(g, DEF);
    await boss.mod.setSuccessor(asGraph(g), boss.data, P('n@x'));
    boss = await open(g, DEF);
    await boss.mod.setSuccessor(asGraph(g), boss.data, undefined, { dropAdmin: true });
    r = JSON.parse(g.versions[0].body) as IRoleRecord;
    expect(mails(r.roles.admins)).not.toContain('n@x');
    expect(mails(r.roles.admins)).toContain('a@x');
  });

  it('담당자는 관리자 명단을 요청으로도 바꿀 수 없다(R3F-4)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')], enrollment: { managers: [P('e@x')] } }));
    await migrate(g);
    const E = await open(g, 'e@x');
    await expect(E.mod.saveSettingsAs(asGraph(g), E.data, { ...E.data.settings, admins: [P('a@x'), P('e@x')] }, 'admins', 'e')).rejects.toThrow(/관리자 명단은 관리자만/);
    // 파일에 직접 적은 관리자 명단 요청은 읽을 때 버린다
    g.files.set(SETTINGS, JSON.stringify({ ...g.settings(), roleRequests: [{ id: 'q', path: ['admins'], base: [], want: [P('e@x')], by: 'e', byMail: 'e@x', at: atOf('9') }] }));
    const A = await open(g, 'a@x');
    expect(A.mod.roleStatus().requests).toEqual([]);
  });

  it('명단 옮기기 전 담당자에게는 기본 관리자에게 부탁하라는 글을, 관리자에게는 할 일을 보인다(R3U-6)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')], enrollment: { managers: [P('e@x')] } }));
    const E = await open(g, 'e@x');
    expect(E.mod.roleEditBlock(E.data.me)).toMatch(/기본 관리자\(기본 선생님\)에게 '명단 옮기기 확인'을 부탁/);
    const B = await open(g, DEF);
    expect(B.mod.roleEditBlock(B.data.me)).toBe(B.mod.ROLES_ADOPT_FIRST_MSG);
    expect(B.mod.roleEditBlock()).toBe(B.mod.ROLES_ADOPT_FIRST_MSG);
  });

  it('기본 관리자 판 뒤로 판이 많이 쌓이면 기본 관리자에게 다시 저장하라고 알린다(R3F-6)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')] }));
    await migrate(g);
    const cur = JSON.parse(g.versions[0].body) as IRoleRecord;
    for (let i = 0; i < 50; i++) g.tamper('a@x', cur.roles, ID('a@x')); // 다른 관리자가 50번 저장
    const B = await open(g, DEF);
    expect(B.mod.roleStatus().originStale).toBe(true);
    expect(B.mod.roleActions(B.data.me).resave).toBe(true);
    expect(B.mod.roleNoteInfo(B.data.me)!.key).toBe('stale');
    await B.mod.resaveRoles(asGraph(g), B.data);
    // 가짜 드라이브의 판 시각(2026년 1월) 바로 뒤를 '지금'으로
    const now = jest.spyOn(Date, 'now').mockReturnValue(Date.parse(atOf('60')));
    try {
      expect((await open(g, DEF)).mod.roleStatus().originStale).toBeFalsy();
    } finally {
      now.mockRestore();
    }
  });

  it('판이 하나뿐이어도 라이브러리 판 기록이 꺼져 있으면 꺼진 것으로 본다(R3F-12)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')] }));
    await migrate(g);
    expect(g.versions).toHaveLength(1);
    const spy = g as unknown as { sp: (...a: unknown[]) => Promise<unknown>; call: FakeDrive['call'] };
    const call = g.call.bind(g);
    spy.call = (async (m: string, p: string) =>
      p === '/drives/D/items/R?$select=sharepointIds' ? { sharepointIds: { listId: 'L', siteUrl: 'https://s' } } : call(m, p)) as FakeDrive['call'];
    spy.sp = async () => ({ EnableVersioning: false });
    const A = await open(g, 'a@x');
    expect(A.mod.roleStatus().versioningOff).toBe(true);
    spy.sp = async () => ({ EnableVersioning: true });
    expect((await open(g, 'a@x')).mod.roleStatus().versioningOff).toBeFalsy();
  });

  it('wasInRoleAt는 판 사슬 결과와 같다: 관리자 칸에는 기본 관리자도 들고, 사슬 앞 시각은 모른다(R3C-6)', async () => {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')], enrollment: { managers: [P('e@x')] } }));
    await migrate(g); // 1.0
    const A = await open(g, 'a@x');
    await A.mod.saveSettingsAs(asGraph(g), A.data, { ...A.data.settings, admins: [P('a@x'), P('b@x')] }, 'admins', 'a'); // 2.0
    g.tamper('e@x', { admins: [P('a@x'), P('b@x'), P('e@x')], enrollment: { managers: [P('e@x')] } }, ID('e@x')); // 3.0 무시
    const T = await open(g, 't@x');
    const vs = g.versions.map((v) => ({ id: v.id, by: v.by, byId: v.byId, at: atOf(v.id) }) as IRoleVersion);
    for (const h of [1.5, 2.5, 3.5]) {
      const k = vs.findIndex((v) => Date.parse(v.at!) <= Date.parse(atOf(String(h))));
      const t = await trustRoles(vs.slice(k), async (i) => JSON.parse(g.versions[k + i].body) as IRoleRecord, { mails: [DEF] });
      for (const m of ['a@x', 'b@x', 'e@x']) expect([h, m, T.mod.wasInRoleAt(['admins'], m, atOf(String(h)))]).toEqual([h, m, mails(t!.rec.roles.admins).indexOf(m) >= 0]);
      expect(T.mod.wasInRoleAt(['admins'], DEF, atOf(String(h)))).toBe(true);
    }
    expect(T.mod.wasInRoleAt(['admins'], DEF, atOf('0.5'))).toBeUndefined();
  });

  it('요청한 분 확인: 요청 내용이 마지막으로 바뀐 버전의 고친 사람과 견준다(R3F-4·R4C-1·R4C-4)', async () => {
    const mod = app();
    const t0 = Date.UTC(2026, 2, 3, 1);
    const iso = (min: number): string => new Date(t0 + min * 60000).toISOString();
    const rq = (id: string, byMail: string, want: string[]): IRoleRequest => ({
      id,
      path: ['enrollment', 'managers'],
      base: [P('a@x')],
      want: want.map((m) => P(m)),
      by: byMail,
      byMail,
      at: iso(0)
    });
    const q1 = rq('q', 'x@x', ['x@x']); // x가 남긴 요청
    const q2 = rq('q', 'x@x', ['x@x', 'm@x']); // 누군가(d) 바꿀 명단을 고침
    const r1 = rq('r', 'd@x', ['d@x']);
    const old = rq('o', 'z@x', ['z@x']);
    const body = (reqs: IRoleRequest[]): ArrayBuffer => enc(JSON.stringify({ roleRequests: reqs }));
    // 최근 버전부터: 5(d가 q를 고침) 4(e, 그대로) 3(d가 r 넣음) 2(x가 q 넣음) 1(o만, 맨 처음)
    const rows = [
      { id: '5.0', by: 'd@x', reqs: [old, q2, r1] },
      { id: '4.0', by: 'e@x', reqs: [old, q1, r1] },
      { id: '3.0', by: 'd@x', reqs: [old, q1, r1] },
      { id: '2.0', by: 'x@x', reqs: [old, q1] },
      { id: '1.0', by: 'a@x', reqs: [old] }
    ];
    let lists = 0;
    let reads = 0;
    const graph = {
      call: async (_m: string, p: string): Promise<unknown> => {
        if (p.endsWith('?$select=id') && p.indexOf('/users/') < 0) return { id: 'S' };
        if (p.indexOf('/items/S/versions?') >= 0) {
          lists++;
          return { value: rows.map((r) => ({ id: r.id, lastModifiedBy: { user: { email: r.by } } })) };
        }
        reads++;
        if (p === '/drives/D/items/S/content') return body(rows[0].reqs);
        const m = /\/items\/S\/versions\/([^/]+)\/content$/.exec(p);
        if (m) return body(rows.filter((r) => r.id === decodeURIComponent(m[1]))[0].reqs);
        const u = /^\/users\/([^?]+)\?\$select=id$/.exec(p);
        if (u) return { id: ID(decodeURIComponent(u[1])) };
        throw status(404);
      }
    } as unknown as Graph;
    const d = { settingsLoc: LOC };
    const check = mod.requestAuthorChecker(graph, d);
    // 지금 q는 d가 바꾼 내용: x가 남겼다고 적혀 있어도 다른 분
    expect(await check(q2)).toEqual({ state: 'other', by: 'd@x' });
    // 처음 내용 그대로였다면 x(버전 2)
    expect(await check(q1)).toEqual({ state: 'ok', by: 'x@x' });
    expect(await check(r1)).toEqual({ state: 'ok', by: 'd@x' });
    // 맨 처음 버전부터 있던 요청은 누가 넣었는지 모른다
    expect(await check(old)).toEqual({ state: 'unknown' });
    // 어느 버전에도 없는 내용·메일 없음도 모른다
    expect(await check(rq('q', 'x@x', ['y@x']))).toEqual({ state: 'unknown' });
    expect(await check({ ...q1, byMail: '' })).toEqual({ state: 'unknown' });
    // 버전 목록·버전 내용은 한 번씩만 읽는다(R4C-4)
    expect(lists).toBe(1);
    expect(reads).toBeLessThanOrEqual(rows.length + 2);
    // 하나만 볼 때도 같은 답
    expect(await mod.requestAuthor(graph, d, q2)).toEqual({ state: 'other', by: 'd@x' });
  });

  it('요청 확인은 버전을 REQUEST_CHECK_DEPTH개까지만 본다: 그보다 오래 같은 내용이면 모른다(R4C-4)', async () => {
    const mod = app();
    const q: IRoleRequest = { id: 'q', path: ['enrollment', 'managers'], base: [], want: [P('x@x')], by: 'x', byMail: 'x@x', at: '' };
    const n = REQUEST_CHECK_DEPTH + 5;
    const rows = Array.from({ length: n }, (_, i) => ({ id: `${n - i}.0`, by: i === n - 2 ? 'x@x' : 'a@x', has: i <= n - 2 }));
    const graph = {
      call: async (_m: string, p: string): Promise<unknown> => {
        if (p.endsWith('?$select=id')) return { id: 'S' };
        if (p.indexOf('/items/S/versions?') >= 0) return { value: rows.map((r) => ({ id: r.id, lastModifiedBy: { user: { email: r.by } } })) };
        const m = /\/versions\/([^/]+)\/content$/.exec(p);
        const row = m ? rows.filter((r) => r.id === decodeURIComponent(m[1]))[0] : rows[0];
        return enc(JSON.stringify({ roleRequests: row.has ? [q] : [] }));
      }
    } as unknown as Graph;
    expect(await mod.requestAuthor(graph, { settingsLoc: LOC }, q)).toEqual({ state: 'unknown' });
  });
});

// ------------------------------------------------------------------ 7회차 g1: 넘기기 기록(R6U-1·R6F-1·R6C-3)

describe('넘기기 기록이 빠지지 않게(7회차 R6U-1·R6F-1·R6C-3)', () => {
  /** boss가 n을 다음 기본 관리자로 정하고, n이 인수 확인. stripBy = 예전 앱 버전처럼 정한 분(successorBy)을 모든 판에서 지움 */
  async function handover(stripBy: boolean): Promise<FakeDrive> {
    const g = new FakeDrive();
    g.files.set(SETTINGS, JSON.stringify({ admins: [P('a@x')] }));
    await migrate(g);
    const boss = await open(g, DEF);
    await boss.mod.setSuccessor(asGraph(g), boss.data, P('n@x'));
    const N = await open(g, 'n@x');
    await N.mod.resaveRoles(asGraph(g), N.data);
    if (stripBy)
      g.versions.forEach((v) => {
        const o = JSON.parse(v.body) as Record<string, unknown>;
        delete o.successorBy;
        v.body = JSON.stringify(o);
      });
    return g;
  }
  const NEW_CFG: IAppConfig = { ...CFG, feedbackEmail: 'n@x' };
  const past = (g: FakeDrive): string[] => ((JSON.parse(g.versions[0].body) as IRoleRecord).pastOrigins || []).map((p) => p.email);

  it("'명단 다시 저장' 전에 '넘기기 기록 지우기'를 눌러도 앞 기본 관리자가 남는다(R6F-1)", async () => {
    const g = await handover(false);
    const N = await open(g, 'n@x', NEW_CFG);
    expect(N.mod.roleStatus().handover!.unknown).toBeUndefined();
    await N.mod.setSuccessor(asGraph(g), N.data, undefined);
    expect(past(g)).toEqual([DEF]);
    // 그 뒤 저장에서도 남는다
    const N2 = await open(g, 'n@x', NEW_CFG);
    await N2.mod.resaveRoles(asGraph(g), N2.data);
    expect(past(g)).toEqual([DEF]);
  });

  it('예전 앱 버전에서 정한 넘기기: 정한 판을 고친 분을 후보로 보이고, 기본 관리자가 확인하면 앞 기본 관리자로 적는다(R6C-3·R8C-2)', async () => {
    const g = await handover(true);
    const N = await open(g, 'n@x', NEW_CFG);
    const st = N.mod.roleStatus();
    expect(st.handover!.successorBy).toBeUndefined();
    // 판 내용으로만 찾은 분이라 저절로 적지 않고 후보로 보임(R8C-2)
    expect(st.handover!.unknown).toBe(true);
    expect(st.handover!.guess).toBe(DEF);
    await N.mod.resaveRoles(asGraph(g), N.data);
    expect(past(g)).toEqual([]);
    // 다른 분을 확인했다고 보내도 적지 않음
    const N1 = await open(g, 'n@x', NEW_CFG);
    await N1.mod.resaveRoles(asGraph(g), N1.data, { confirmSetBy: 'a@x' });
    expect(past(g)).toEqual([]);
    const N2 = await open(g, 'n@x', NEW_CFG);
    expect(N2.mod.roleStatus().handover!.guess).toBe(DEF);
    await N2.mod.resaveRoles(asGraph(g), N2.data, { confirmSetBy: DEF });
    expect(past(g)).toEqual([DEF]);
    const after = await open(g, 'n@x', NEW_CFG);
    expect(after.mod.roleStatus().handover!.successorBy).toBe(DEF);
  });

  it('정한 판을 찾을 수 없으면 알 수 없음으로 알린다(R6C-3)', async () => {
    const g = await handover(true);
    // 다음 기본 관리자가 처음부터 적혀 있던 것처럼(정한 판을 알 수 없음)
    g.versions.forEach((v) => {
      const o = JSON.parse(v.body) as Record<string, unknown>;
      o.successor = P('n@x');
      v.body = JSON.stringify(o);
    });
    const N = await open(g, 'n@x', NEW_CFG);
    expect(N.mod.roleStatus().handover!.unknown).toBe(true);
    await N.mod.resaveRoles(asGraph(g), N.data);
    expect(past(g)).toEqual([]);
  });

  it('권한 명단을 다시 만들어도(옮기기) 이 기기가 믿었던 지난 기본 관리자 기록을 이어 받는다(R6F-1)', async () => {
    const g = await handover(false);
    const N = await open(g, 'n@x', NEW_CFG);
    await N.mod.resaveRoles(asGraph(g), N.data);
    expect(past(g)).toEqual([DEF]);
    // 이 기기가 믿은 명단을 기억한 뒤 권한 명단 파일이 지워짐
    await open(g, 'n@x', NEW_CFG);
    g.versions = [];
    const N2 = await open(g, 'n@x', NEW_CFG);
    expect(N2.mod.roleStatus().kind).toBe('absent');
    await N2.mod.adoptRoles(asGraph(g), N2.data, N2.mod.roleStatus().roles, '새 기본');
    expect(past(g)).toEqual([DEF]);
  });
});
