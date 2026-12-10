/**
 * 담당자 요청(공통) 오류 상황 회귀 테스트. R01… 번호는 /tmp/edge-request.md 목록과 같다.
 * saveSettings는 모듈 상태(settingsBase)를 쓰므로, 선생님·관리자 한 분 = jest.isolateModules로 따로 읽은 앱 한 벌.
 */
import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';
import { DEFAULT_CONFIG, IAppConfig, IAppSettings, IPerson } from './config';
import {
  IManagerRequest,
  IRoleDef,
  NOTE_MAX,
  REQ_DIR,
  cleanRequest,
  clip,
  groupOf,
  handoverHtml,
  hasRole,
  managerRoles,
  newRequestId,
  pendingOf,
  requestAutoOn,
  requestHtml,
  requestResultHtml,
  roleOf,
  withRequestAuto,
  withRolePerson
} from './managerRequest';
import type { Graph } from './graph';

const g0 = global as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

// ------------------------------------------------------------------ 가짜 Graph
const tick = (): Promise<void> => Promise.resolve().then(() => undefined);
const status = (s: number, m: string): Error => Object.assign(new Error(m), { status: s });
const enc = (s: string): ArrayBuffer => {
  const b = new TextEncoder().encode(s);
  const out = new ArrayBuffer(b.length);
  new Uint8Array(out).set(b);
  return out;
};
const F = 'F';
const LOC = { driveId: 'D', folderId: F };
const FILE = '편의 기능 설정.json';

class FakeGraph {
  public files = new Map<string, string>();
  public fail: (op: string, key: string) => Error | undefined = () => undefined;
  public chats: { to: string; html: string }[] = [];
  public noUser = new Set<string>();
  /** 로그인 계정과 메일 주소가 다른 분: 메일 → 계정 id */
  public byMail = new Map<string, string>();
  public chatFail = new Set<string>();
  private key(folder: string, rel: string): string {
    return folder === F ? rel : `${folder}/${rel}`;
  }
  async downloadAt(_d: string, f: string, rel: string): Promise<ArrayBuffer> {
    await tick();
    const k = this.key(f, rel);
    const e = this.fail('read', k);
    if (e) throw e;
    const v = this.files.get(k);
    if (v === undefined) throw status(404, 'itemNotFound');
    return enc(v);
  }
  async uploadAt(_d: string, f: string, rel: string, buf: ArrayBuffer): Promise<void> {
    await tick();
    const k = this.key(f, rel);
    const e = this.fail('write', k);
    if (e) throw e;
    this.files.set(k, new TextDecoder().decode(buf));
  }
  async childAt(_d: string, f: string, rel: string): Promise<{ id: string; name: string } | undefined> {
    await tick();
    const k = this.key(f, rel);
    const e = this.fail('child', k);
    if (e) throw e;
    const has = this.files.has(k) || Array.from(this.files.keys()).some((x) => x.indexOf(`${k}/`) === 0);
    return has ? { id: k, name: rel } : undefined;
  }
  async listChildren(_d: string, id: string): Promise<{ id: string; name: string }[]> {
    await tick();
    const e = this.fail('list', id);
    if (e) throw e;
    return Array.from(this.files.keys())
      .filter((k) => k.indexOf(`${id}/`) === 0 && k.slice(id.length + 1).indexOf('/') < 0)
      .map((k) => ({ id: k, name: k.slice(id.length + 1) }));
  }
  async downloadItem(it: { id: string }): Promise<ArrayBuffer> {
    await tick();
    const e = this.fail('read', it.id);
    if (e) throw e;
    return enc(this.files.get(it.id) || '');
  }
  async findUser(email?: string): Promise<{ id: string; displayName: string } | undefined> {
    await tick();
    const m = (email || '').toLowerCase();
    if (this.noUser.has(m)) return undefined;
    return { id: `U:${m}`, displayName: m };
  }
  async call<T>(method: string, url: string): Promise<T> {
    await tick();
    const m = /mail eq '([^']*)'/.exec(decodeURIComponent(url));
    const id = m ? this.byMail.get(m[1]) : undefined;
    return { value: id ? [{ id }] : [] } as unknown as T;
  }
  async sendOneOnOne(_me: string, to: string, html: string): Promise<void> {
    await tick();
    if (this.chatFail.has(to)) throw status(500, 'chat failed');
    this.chats.push({ to, html });
  }
  // 도움
  settings(): IAppSettings {
    return JSON.parse(this.files.get(FILE) || '{}') as IAppSettings;
  }
  reqs(): IManagerRequest[] {
    return Array.from(this.files.keys())
      .filter((k) => k.indexOf(`${REQ_DIR}/`) === 0)
      .map((k) => JSON.parse(this.files.get(k) || '{}') as IManagerRequest);
  }
  putReq(r: Partial<IManagerRequest> & { id: string }): void {
    this.files.set(`${REQ_DIR}/${r.id}.json`, JSON.stringify(r));
  }
}
const asGraph = (g: FakeGraph): Graph => g as unknown as Graph;

type CfgMod = typeof import('./config');
type ReqMod = typeof import('./managerRequest');
interface ISession {
  cfg: CfgMod;
  mr: ReqMod;
  settings: IAppSettings;
  d: import('./managerRequest').IReqDeps;
}

const CFG: IAppConfig = { ...DEFAULT_CONFIG, feedbackEmail: 'boss@x', feedbackName: '기본관리', classChangeManagers: [] };
const ADMINS: IPerson[] = [
  { name: '관리', email: 'adm@x' },
  { name: '부관리', email: 'adm2@x' }
];
const BASE: IAppSettings = {
  admins: ADMINS,
  // 학적변동은 기본 끔(학생 개인정보) → 바로 허락 시험을 위해 켜 둔다
  requestAutoApprove: { enrollment: true },
  // 지도 당번·연수는 기본 '관리자만'(준비 중)이라 요청을 받지 않으므로 켜 둔다
  features: { duty: { mode: 'all' }, training: { mode: 'all' } },
  training: { depts: { d1: { id: 'd1', name: '연구부' }, d2: { id: 'd2', name: '교무부', hidden: true } } } as IAppSettings['training']
};

interface IWho {
  name: string;
  mail: string;
  upn?: string;
  id?: string;
}
const T1: IWho = { name: '김교사', mail: 't1@x' };
const T2: IWho = { name: '이교사', mail: 't2@x' };
const ADM: IWho = { name: '관리', mail: 'adm@x' };
const ADM2: IWho = { name: '부관리', mail: 'adm2@x' };

/** 한 분이 앱을 연 상태: 지금 파일을 처음 읽은 것처럼 기준값을 맞춘다 */
async function open(g: FakeGraph, who: IWho, opt: { noLink?: boolean; cfg?: IAppConfig } = {}): Promise<ISession> {
  let cfg: CfgMod | undefined;
  let mr: ReqMod | undefined;
  jest.isolateModules(() => {
    /* eslint-disable @typescript-eslint/no-require-imports */
    cfg = require('./config') as CfgMod;
    mr = require('./managerRequest') as ReqMod;
    /* eslint-enable @typescript-eslint/no-require-imports */
  });
  const c = cfg as CfgMod;
  const m = mr as ReqMod;
  if (g.files.has(FILE)) await c.saveSettings(asGraph(g), { settingsLoc: LOC }, g.settings());
  const settings = g.settings();
  const d = {
    graph: asGraph(g),
    data: { settingsLoc: LOC, me: { id: who.id || `U:${who.mail}`, displayName: who.name, mail: who.mail, userPrincipalName: who.upn || who.mail }, settings },
    config: opt.cfg || CFG,
    appName: '편의앱',
    appLink: opt.noLink ? undefined : 'https://app/x?a=1',
    myName: who.name,
    myEmail: (who.mail || who.upn || '').toLowerCase(),
    store: new m.ManagerRequestStore(asGraph(g), LOC)
  };
  return { cfg: c, mr: m, settings, d };
}

function fresh(s: IAppSettings = BASE): FakeGraph {
  const g = new FakeGraph();
  g.files.set(FILE, JSON.stringify(s));
  return g;
}
const role = (s: IAppSettings, key: string): IRoleDef => roleOf(CFG, s, key) as IRoleDef;
const inRole = (g: FakeGraph, key: string, mail: string): boolean => hasRole(role(g.settings(), key), mail);
const R = (o: Partial<IManagerRequest> = {}): IManagerRequest => ({
  id: 'r1',
  role: 'enrollment',
  roleName: '학적변동 입력 담당자',
  group: 'enrollment',
  by: '김교사',
  byEmail: 't1@x',
  byId: 'U:t1@x',
  at: '2026-12-10T01:00:00.000Z',
  state: 'wait',
  ...o
});
const OFF: IAppSettings = { ...BASE, requestAutoApprove: { classChange: false, enrollment: false, duty: false, training: false } };

// ================================================================== 순수 함수
describe('담당자 요청: 역할·판정', () => {
  it('R01 역할 목록: 수업 변경·학적변동·지도 3종·보이는 부서만(숨긴 부서 뺌)', () => {
    const keys = managerRoles(CFG, BASE).map((r) => r.key);
    expect(keys).toEqual(['classChange', 'enrollment', 'duty:chapel', 'duty:lunch', 'duty:gate', 'training:d1']);
  });
  it('R02 모르는 역할 키·묶음', () => {
    expect(roleOf(CFG, BASE, 'training:d2')).toBeUndefined();
    expect(roleOf(CFG, BASE, 'admins')).toBeUndefined();
    expect(groupOf('training:d1')).toBe('training');
    expect(groupOf('nope:1')).toBeUndefined();
  });
  it('R03 이메일 대소문자·앞뒤 빈칸은 같은 분, 빈 이메일은 아님', () => {
    const r = role({ ...BASE, enrollment: { managers: [{ name: '김', email: ' T1@X ' }] } }, 'enrollment');
    expect(hasRole(r, 't1@x')).toBe(true);
    expect(hasRole(r, 'T1@x')).toBe(true);
    expect(hasRole(r, '')).toBe(false);
  });
  it('R04 이름만 적힌 항목은 맡은 것으로 보지 않는다(같은 이름 선생님)', () => {
    const r = role({ ...BASE, enrollment: { managers: [{ name: '김교사' }] } }, 'enrollment');
    expect(hasRole(r, 't1@x')).toBe(false);
  });
  it('R05 이름만 적힌 같은 이름 항목(앞뒤 빈칸 포함)은 이메일 항목으로 바뀌고 다른 분은 남는다', () => {
    const s = { ...BASE, enrollment: { managers: [{ name: ' 김교사 ' }, { name: '박교사' }] } };
    const out = withRolePerson(role(s, 'enrollment'), s, { name: '김교사', email: 'T1@X' });
    expect(out.enrollment!.managers).toEqual([{ name: '박교사' }, { name: '김교사', email: 't1@x' }]);
  });
  it('R06 이메일이 없으면 넣지 않는다(이름만 항목이 생겨 권한이 새지 않게)', () => {
    const s = { ...BASE };
    expect(withRolePerson(role(s, 'enrollment'), s, { name: '김교사', email: ' ' })).toBe(s);
  });
  it('R07 이미 맡았으면 설정 그대로', () => {
    const s = { ...BASE, enrollment: { managers: [{ name: '김', email: 't1@x' }] } };
    expect(withRolePerson(role(s, 'enrollment'), s, { name: '김', email: 'T1@x' })).toBe(s);
  });
  it('R08 바로 허락: 기본 켬, false일 때만 끔, 망가진 값은 켬', () => {
    expect(requestAutoOn({}, 'duty')).toBe(true);
    expect(requestAutoOn({ requestAutoApprove: { duty: false } }, 'duty')).toBe(false);
    expect(requestAutoOn({ requestAutoApprove: { duty: false } }, 'training')).toBe(true);
    expect(requestAutoOn({ requestAutoApprove: [false] as unknown as { [k: string]: boolean } }, 'duty')).toBe(true);
    expect(requestAutoOn({ requestAutoApprove: 'off' as unknown as { [k: string]: boolean } }, 'duty')).toBe(true);
    // 학적변동은 따로 정하지 않으면 끔(관리자 허락)
    expect(requestAutoOn({}, 'enrollment')).toBe(false);
    expect(requestAutoOn({ requestAutoApprove: { enrollment: true } }, 'enrollment')).toBe(true);
  });
  it('R09 바로 허락 저장: 망가진 값(배열·글)이면 새 객체로', () => {
    expect(withRequestAuto({ requestAutoApprove: ['x'] as unknown as { [k: string]: boolean } }, 'duty', false).requestAutoApprove).toEqual({ duty: false });
    expect(withRequestAuto({ requestAutoApprove: 'x' as unknown as { [k: string]: boolean } }, 'duty', false).requestAutoApprove).toEqual({ duty: false });
    expect(withRequestAuto({ requestAutoApprove: { training: false } }, 'duty', true).requestAutoApprove).toEqual({ training: false, duty: true });
  });
  it('R10 메모 자르기: 이모지를 반으로 자르지 않고, 빈칸뿐이면 없음', () => {
    const s = 'a'.repeat(NOTE_MAX - 1) + '😀😀';
    const c = clip(s, NOTE_MAX) as string;
    expect(Array.from(c).length).toBe(NOTE_MAX);
    expect(c.endsWith('😀')).toBe(true);
    expect(clip('   ', NOTE_MAX)).toBeUndefined();
    expect(clip(undefined, NOTE_MAX)).toBeUndefined();
  });
  it('R11 망가진 요청 JSON 다듬기: 꼭 있어야 할 칸·상태가 이상하면 버리고, 글이 아닌 칸은 비운다', () => {
    expect(cleanRequest(null)).toBeUndefined();
    expect(cleanRequest([1])).toBeUndefined();
    expect(cleanRequest({ ...R(), state: 'xyz' })).toBeUndefined();
    expect(cleanRequest({ ...R(), byEmail: '' })).toBeUndefined();
    expect(cleanRequest({ ...R(), role: 'nope:1', group: undefined })).toBeUndefined();
    const c = cleanRequest({ ...R(), by: 5, roleName: null, note: { x: 1 }, byEmail: 'T1@X' }) as IManagerRequest;
    expect(c.by).toBe('t1@x');
    expect(c.roleName).toBe('enrollment');
    expect(c.note).toBeUndefined();
    expect(c.byEmail).toBe('t1@x');
  });
  it('R12 기다리는 내 요청 찾기: 이메일 대소문자 무시, 처리된 요청은 아님', () => {
    const l = [R({ state: 'no' }), R({ id: 'r2', byEmail: 'T1@X' })];
    expect(pendingOf(l, 'enrollment', 't1@x')!.id).toBe('r2');
    expect(pendingOf([R({ state: 'auto' })], 'enrollment', 't1@x')).toBeUndefined();
    expect(pendingOf(l, 'classChange', 't1@x')).toBeUndefined();
  });
});

describe('담당자 요청: 채팅 글', () => {
  it('R13 요청 채팅: 이름·역할·메모·링크를 이스케이프하고 appLink 없으면 링크 없음', () => {
    const r = R({ by: '<b>김</b>', roleName: '"역할"&', note: '<script>x</script>' });
    const h = requestHtml({ r, auto: false, appName: '<앱>', link: 'https://a/?x=1&y="2"' });
    expect(h).not.toMatch(/<script>|<b>김/);
    expect(h).toContain('&lt;script&gt;');
    expect(h).toContain('href="https://a/?x=1&amp;y=&quot;2&quot;"');
    expect(h).toContain('&lt;앱&gt;');
    expect(requestHtml({ r, auto: true, appName: 'a' })).not.toContain('href');
  });
  it('R14 요청 채팅: 긴 메모는 NOTE_MAX에서 줄임표', () => {
    const h = requestHtml({ r: R({ note: '가'.repeat(NOTE_MAX + 20) }), auto: false, appName: 'a' });
    expect(h).toContain('가'.repeat(NOTE_MAX) + '…');
    expect(h).not.toContain('가'.repeat(NOTE_MAX + 1));
  });
  it('R15 결과 채팅: 거절 까닭 이스케이프, 링크 없으면 링크 없음', () => {
    const h = requestResultHtml({ r: R({ reason: '<i>바쁨</i>' }), ok: false, appName: 'a' });
    expect(h).toContain('&lt;i&gt;바쁨');
    expect(h).not.toContain('href');
    expect(requestResultHtml({ r: R(), ok: true, appName: 'a', link: 'https://a' })).toContain('href="https://a"');
  });
  it('R16 인수인계 채팅: 이름 이스케이프, 넣음·뺌 한쪽만 있어도 됨', () => {
    const h = handoverHtml({ roleName: '역할', byName: '<x>', added: ['<a>'], removed: [], appName: 'a' });
    expect(h).toContain('&lt;x&gt;');
    expect(h).toContain('넣음: &lt;a&gt;');
    expect(h).not.toContain('뺌');
  });
  it('R17 요청 번호: 이메일의 못 쓰는 글자는 바꾸고, 빈 이메일은 x', () => {
    const now = new Date(2026, 11, 10, 9, 5, 7);
    expect(newRequestId('A/b#c@x', now)).toMatch(/^20261210-090507-a_b_c-[0-9a-z]{3}$/);
    expect(newRequestId('', now)).toMatch(/^20261210-090507-x-/);
  });
});

// ================================================================== 저장소
describe('담당자 요청: 요청 파일', () => {
  it('R18 목록: 망가진 JSON·빈 파일·json 아닌 파일·이상한 상태는 건너뛰고 최근 것부터', async () => {
    const g = fresh();
    g.putReq(R({ id: 'a', at: '2026-12-01T00:00:00Z' }));
    g.putReq(R({ id: 'b', at: '2026-12-02T00:00:00Z' }));
    g.files.set(`${REQ_DIR}/bad.json`, '{ "id": ');
    g.files.set(`${REQ_DIR}/empty.json`, '');
    g.files.set(`${REQ_DIR}/note.txt`, '{}');
    g.putReq({ ...R({ id: 'c' }), state: 'zzz' as IManagerRequest['state'] });
    const s = await open(g, T1);
    expect((await s.d.store.list()).map((r) => r.id)).toEqual(['b', 'a']);
  });
  it('R19 목록: 요청 폴더가 아직 없으면 빈 목록', async () => {
    const s = await open(fresh(), T1);
    expect(await s.d.store.list()).toEqual([]);
  });
  it('R20 목록: 파일 하나 내려받기 실패는 그것만 빼고 보여 준다', async () => {
    const g = fresh();
    g.putReq(R({ id: 'a' }));
    g.putReq(R({ id: 'b' }));
    g.fail = (op, k) => (op === 'read' && k === `${REQ_DIR}/a.json` ? status(500, 'x') : undefined);
    const s = await open(g, T1);
    expect((await s.d.store.list()).map((r) => r.id)).toEqual(['b']);
  });
  it('R21 한 건 읽기: 망가진 JSON이면 오류 대신 없음', async () => {
    const g = fresh();
    g.files.set(`${REQ_DIR}/r1.json`, '{"id":"r1",');
    const s = await open(g, T1);
    await expect(s.d.store.read('r1')).resolves.toBeUndefined();
  });
  it('R22 한 건 읽기: 모양이 이상한 요청(상태 없음)은 없음', async () => {
    const g = fresh();
    g.putReq({ id: 'r1', role: 'enrollment', byEmail: 't1@x' });
    const s = await open(g, T1);
    await expect(s.d.store.read('r1')).resolves.toBeUndefined();
  });
});

// ================================================================== 보내기
describe('담당자 요청: 보내기', () => {
  it('R23 바로 허락(기본 켬): 바로 담당자(이메일 소문자), 상태 auto, 관리자 두 분께 요청 링크', async () => {
    const g = fresh();
    const s = await open(g, { name: '김교사', mail: 'T1@X' });
    const res = await s.mr.sendRequest(s.d, 'enrollment', '  올해 맡았습니다 ');
    expect(res.r.state).toBe('auto');
    expect(res.r.note).toBe('올해 맡았습니다');
    expect(g.settings().enrollment!.managers).toEqual([{ name: '김교사', email: 't1@x' }]);
    expect(res.settings!.enrollment!.managers).toEqual([{ name: '김교사', email: 't1@x' }]);
    expect(g.chats.map((c) => c.to).sort()).toEqual(['U:adm2@x', 'U:adm@x']);
    expect(g.chats[0].html).toContain('바로 허락');
    expect(g.chats[0].html).toContain(encodeURIComponent(`admin:req:${res.r.id}`));
    expect(g.reqs()[0].state).toBe('auto');
  });
  it('R24 바로 허락 끔: 기다리는 요청만 남고 설정은 그대로', async () => {
    const g = fresh(OFF);
    const s = await open(g, T1);
    const res = await s.mr.sendRequest(s.d, 'duty:lunch', '');
    expect(res.r.state).toBe('wait');
    expect(res.settings).toBeUndefined();
    expect(g.settings().duty).toBeUndefined();
    expect(g.chats[0].html).toContain('허락 또는 거절');
  });
  it('R25 계정 이메일이 없으면 보내지 않는다(이름만 담당자가 생기지 않게)', async () => {
    const g = fresh();
    const s = await open(g, { name: '김교사', mail: '', upn: '' });
    await expect(s.mr.sendRequest(s.d, 'enrollment', '')).rejects.toThrow(s.mr.NO_EMAIL_MSG);
    expect(g.reqs()).toEqual([]);
    expect(g.settings().enrollment).toBeUndefined();
  });
  it('R26 설정 파일 읽기 실패(서버 오류): 한국어 안내, 아무것도 남기지 않음', async () => {
    const g = fresh();
    const s = await open(g, T1);
    g.fail = (op, k) => (op === 'read' && k === FILE ? status(503, 'x') : undefined);
    await expect(s.mr.sendRequest(s.d, 'enrollment', '')).rejects.toThrow(/학교 설정을 읽지 못해 요청을 보내지 않았습니다. 요청이 많아/);
    expect(g.reqs()).toEqual([]);
    expect(g.chats).toEqual([]);
  });
  it('R27 설정 파일이 손상(JSON 아님): 영어 원문 대신 손상 안내', async () => {
    const g = fresh();
    const s = await open(g, T1);
    g.files.set(FILE, '{ "admins": [');
    const e = await s.mr.sendRequest(s.d, 'enrollment', '').catch((x: Error) => x);
    expect((e as Error).message).toMatch(/학교 설정 파일이 손상되어 요청을 보내지 않았습니다/);
    expect((e as Error).message).not.toMatch(/Unexpected|JSON/);
  });
  it('R28 그사이 숨긴 연수 부서: 보내지 않는다', async () => {
    const g = fresh();
    const s = await open(g, T1);
    g.files.set(FILE, JSON.stringify({ ...BASE, training: { depts: { d1: { id: 'd1', name: '연구부', hidden: true } } } }));
    await expect(s.mr.sendRequest(s.d, 'training:d1', '')).rejects.toThrow(/숨기거나 지운/);
    expect(g.reqs()).toEqual([]);
  });
  it('R29 이미 담당자(파일의 이메일 대소문자 다름): 보내지 않는다', async () => {
    const g = fresh({ ...BASE, enrollment: { managers: [{ name: '김', email: 'T1@X' }] } });
    const s = await open(g, T1);
    await expect(s.mr.sendRequest(s.d, 'enrollment', '')).rejects.toThrow(/이미 학적변동 입력 담당자/);
  });
  it('R30 이미 담당자(UPN으로 적힘, 메일과 다름): 같은 분으로 본다', async () => {
    const g = fresh({ ...BASE, enrollment: { managers: [{ name: '김', email: 'kim@upn' }] } });
    const s = await open(g, { name: '김', mail: 'kim@mail', upn: 'kim@upn' });
    await expect(s.mr.sendRequest(s.d, 'enrollment', '')).rejects.toThrow(/이미/);
    expect(g.settings().enrollment!.managers).toHaveLength(1);
  });
  it('R31 같은 역할 두 번 요청(기다리는 중): 막는다', async () => {
    const g = fresh(OFF);
    const s = await open(g, T1);
    await s.mr.sendRequest(s.d, 'enrollment', '');
    await expect(s.mr.sendRequest(s.d, 'enrollment', '')).rejects.toThrow(/이미 요청을 보냈습니다/);
    expect(g.reqs()).toHaveLength(1);
  });
  it('R32 이름만 적힌 같은 이름 항목이 있으면 이메일 항목으로 바꿔 넣는다', async () => {
    const g = fresh({ ...BASE, duty: { managers: { lunch: [{ name: '김교사' }, { name: '박', email: 'p@x' }] } } } as IAppSettings);
    const s = await open(g, T1);
    await s.mr.sendRequest(s.d, 'duty:lunch', '');
    expect(g.settings().duty!.managers!.lunch).toEqual([{ name: '박', email: 'p@x' }, { name: '김교사', email: 't1@x' }]);
  });
  it('R33 관리자 채팅이 모두 실패: 요청은 남고 못 보낸 이름을 돌려준다', async () => {
    const g = fresh(OFF);
    g.chatFail.add('U:adm@x');
    g.noUser.add('adm2@x');
    const s = await open(g, T1);
    const res = await s.mr.sendRequest(s.d, 'enrollment', '');
    expect(res.sent).toBe(0);
    expect(res.failed.sort()).toEqual(['관리', '부관리'].sort());
    expect(g.reqs()).toHaveLength(1);
  });
  it('R34 관리자가 나 한 분뿐: 보낼 분 0(화면은 직접 말씀하시라고 안내)', async () => {
    const g = fresh({ ...OFF, admins: [{ name: '관리', email: 'adm@x' }] });
    const s = await open(g, ADM);
    const res = await s.mr.sendRequest(s.d, 'enrollment', '');
    expect(res.sent).toBe(0);
    expect(res.failed).toEqual([]);
    expect(g.chats).toEqual([]);
  });
  it('R35 관리자 목록에 같은 분이 대소문자만 달리 두 번: 채팅은 한 번', async () => {
    const g = fresh({ ...OFF, admins: [{ name: '관리', email: 'adm@x' }, { name: '관리', email: 'ADM@X ' }] });
    const s = await open(g, T1);
    const res = await s.mr.sendRequest(s.d, 'enrollment', '');
    expect(res.sent).toBe(1);
    expect(g.chats).toHaveLength(1);
  });
  it('R36 요청한 분이 관리자이면 나에게는 보내지 않는다(UPN으로 적혀 있어도)', async () => {
    const g = fresh({ ...OFF, admins: [{ name: '관리', email: 'adm@upn' }, { name: '부관리', email: 'adm2@x' }] });
    const s = await open(g, { name: '관리', mail: 'adm@mail', upn: 'adm@upn' });
    await s.mr.sendRequest(s.d, 'enrollment', '');
    expect(g.chats.map((c) => c.to)).toEqual(['U:adm2@x']);
  });
  it('R37 관리자가 모두 이름만: 기본 관리자에게 보낸다', async () => {
    const g = fresh({ ...OFF, admins: [{ name: '관리' }] });
    const s = await open(g, T1);
    await s.mr.sendRequest(s.d, 'enrollment', '');
    expect(g.chats.map((c) => c.to)).toEqual(['U:boss@x']);
  });
  it('R38 앱 링크(appLink)가 없으면 링크 없이 보낸다', async () => {
    const g = fresh();
    const s = await open(g, T1, { noLink: true });
    await s.mr.sendRequest(s.d, 'enrollment', '');
    expect(g.chats[0].html).not.toContain('href');
  });
  it('R39 메모: 상한 넘으면 자르고, 이모지는 온전하게', async () => {
    const g = fresh(OFF);
    const s = await open(g, T1);
    const res = await s.mr.sendRequest(s.d, 'enrollment', '가'.repeat(NOTE_MAX - 1) + '👍👍👍');
    expect(Array.from(res.r.note as string)).toHaveLength(NOTE_MAX);
    expect(res.r.note!.endsWith('👍')).toBe(true);
  });
  it('R40 바로 허락: 설정 저장 실패 → 오류, 요청 파일·채팅 없음', async () => {
    const g = fresh();
    const s = await open(g, T1);
    g.fail = (op, k) => (op === 'write' && k === FILE ? status(423, 'locked') : undefined);
    await expect(s.mr.sendRequest(s.d, 'enrollment', '')).rejects.toThrow(/잠겨/);
    expect(g.reqs()).toEqual([]);
    expect(g.chats).toEqual([]);
  });
  it('R41 바로 허락: 담당자는 됐는데 요청 기록 저장 실패 → 그래도 관리자에게 알리고 recordFailed', async () => {
    const g = fresh();
    const s = await open(g, T1);
    g.fail = (op, k) => (op === 'write' && k.indexOf(REQ_DIR) === 0 ? status(500, 'x') : undefined);
    const res = await s.mr.sendRequest(s.d, 'enrollment', '');
    expect(res.recordFailed).toBe(true);
    expect(inRole(g, 'enrollment', 't1@x')).toBe(true);
    expect(g.chats).toHaveLength(2);
    // 기록이 없으니 관리 화면 요청 링크 대신 기능 링크
    expect(g.chats[0].html).not.toContain('admin%3Areq');
  });
  it('R42 기다림 요청: 요청 파일 저장 실패 → 오류, 채팅 없음', async () => {
    const g = fresh(OFF);
    const s = await open(g, T1);
    g.fail = (op, k) => (op === 'write' && k.indexOf(REQ_DIR) === 0 ? status(500, 'x') : undefined);
    await expect(s.mr.sendRequest(s.d, 'enrollment', '')).rejects.toThrow();
    expect(g.chats).toEqual([]);
  });
  it('R43 화면은 바로 허락 켬인데 그사이 관리자가 끔: 지금 파일을 따라 기다림 요청', async () => {
    const g = fresh();
    const s = await open(g, T1);
    g.files.set(FILE, JSON.stringify(OFF));
    const res = await s.mr.sendRequest(s.d, 'enrollment', '');
    expect(res.r.state).toBe('wait');
    expect(g.settings().enrollment).toBeUndefined();
  });
  it('R44 화면은 끔인데 그사이 켬: 바로 허락', async () => {
    const g = fresh(OFF);
    const s = await open(g, T1);
    g.files.set(FILE, JSON.stringify(BASE));
    const res = await s.mr.sendRequest(s.d, 'enrollment', '');
    expect(res.r.state).toBe('auto');
    expect(inRole(g, 'enrollment', 't1@x')).toBe(true);
  });
  it('R45 두 분이 같은 역할을 바로 허락으로(둘 다 연 뒤 차례로 저장): 둘 다 남는다', async () => {
    const g = fresh();
    const a = await open(g, T1);
    const b = await open(g, T2);
    await a.mr.sendRequest(a.d, 'duty:gate', '');
    await b.mr.sendRequest(b.d, 'duty:gate', '');
    expect(g.settings().duty!.managers!.gate!.map((p) => p.email)).toEqual(['t1@x', 't2@x']);
  });
  it('R46 두 분이 서로 다른 역할(연수 부서·수업 변경)을 바로 허락으로: 둘 다 남는다', async () => {
    const g = fresh();
    const a = await open(g, T1);
    const b = await open(g, T2);
    await a.mr.sendRequest(a.d, 'training:d1', '');
    await b.mr.sendRequest(b.d, 'classChange', '');
    expect(inRole(g, 'training:d1', 't1@x')).toBe(true);
    expect(inRole(g, 'classChange', 't2@x')).toBe(true);
    expect(g.settings().training!.depts!.d1.name).toBe('연구부');
  });
  it('R47 바로 허락과 관리자의 담당자 바꾸기가 겹침: 관리자가 넣은 분·나 모두 남는다', async () => {
    const g = fresh();
    const t = await open(g, T1);
    const a = await open(g, ADM);
    await a.cfg.saveSettingsAs(asGraph(g), a.d.data, { ...a.settings, enrollment: { managers: [{ name: '박', email: 'p@x' }] } }, 'enrollment.managers', '관리');
    await t.mr.sendRequest(t.d, 'enrollment', '');
    expect(g.settings().enrollment!.managers!.map((p) => p.email)).toEqual(['p@x', 't1@x']);
  });
  it('R48 화면엔 담당자로 보이는데 그사이 빠짐: 다시 요청하면 실제로 다시 들어간다', async () => {
    const g = fresh({ ...BASE, enrollment: { managers: [{ name: '김교사', email: 't1@x' }] } });
    const t = await open(g, T1);
    g.files.set(FILE, JSON.stringify(BASE)); // 관리자가 뺌
    const res = await t.mr.sendRequest(t.d, 'enrollment', '');
    expect(res.r.state).toBe('auto');
    expect(inRole(g, 'enrollment', 't1@x')).toBe(true);
  });
  it('R49 두 관리자가 서로 다른 묶음의 바로 허락을 끔: 둘 다 남는다', async () => {
    const g = fresh();
    const a = await open(g, ADM);
    const b = await open(g, ADM2);
    await a.cfg.saveSettingsAs(asGraph(g), a.d.data, withRequestAuto(a.settings, 'training', false), 'requestAutoApprove.training', '관리');
    await b.cfg.saveSettingsAs(asGraph(g), b.d.data, withRequestAuto(b.settings, 'duty', false), 'requestAutoApprove.duty', '부관리');
    expect(g.settings().requestAutoApprove).toEqual({ enrollment: true, training: false, duty: false });
  });
  it('R50 지도 당번: 다른 지도의 담당자는 그대로', async () => {
    const g = fresh({ ...BASE, duty: { managers: { chapel: [{ name: '박', email: 'p@x' }] } } } as IAppSettings);
    const s = await open(g, T1);
    await s.mr.sendRequest(s.d, 'duty:lunch', '');
    expect(g.settings().duty!.managers).toEqual({ chapel: [{ name: '박', email: 'p@x' }], lunch: [{ name: '김교사', email: 't1@x' }] });
  });
  it('R51 수업 변경: 앱에서 아직 정하지 않아 기본 담당자(설정값)를 쓰는 중이면 기본 담당자도 남긴다', async () => {
    const cfg = { ...CFG, classChangeManagers: ['원래담당@x'] };
    const g = fresh();
    const s = await open(g, T1, { cfg });
    await s.mr.sendRequest(s.d, 'classChange', '');
    expect(g.settings().classChangeManagers!.map((p) => p.email)).toEqual(['원래담당@x', 't1@x']);
  });
  it('R52 화면을 연 뒤 새로 만든 연수 부서: 요청이 되고 부서 정보도 그대로', async () => {
    const g = fresh();
    const s = await open(g, T1);
    g.files.set(FILE, JSON.stringify({ ...BASE, training: { depts: { ...BASE.training!.depts, d3: { id: 'd3', name: '안전부' } } } }));
    await s.mr.sendRequest(s.d, 'training:d3', '');
    expect(inRole(g, 'training:d3', 't1@x')).toBe(true);
    expect(g.settings().training!.depts!.d3.name).toBe('안전부');
  });
});

// ================================================================== 거두기
describe('담당자 요청: 거두기', () => {
  it('R53 내 기다리는 요청 거두기', async () => {
    const g = fresh(OFF);
    g.putReq(R());
    const s = await open(g, T1);
    expect((await s.mr.cancelRequest(s.d, 'r1')).state).toBe('cancel');
    expect(g.reqs()[0].state).toBe('cancel');
  });
  it('R54 다른 분 요청은 거둘 수 없다', async () => {
    const g = fresh(OFF);
    g.putReq(R());
    const s = await open(g, T2);
    await expect(s.mr.cancelRequest(s.d, 'r1')).rejects.toThrow(/내가 보낸 요청만/);
    expect(g.reqs()[0].state).toBe('wait');
  });
  it('R55 관리자가 이미 처리한 요청은 거둘 수 없다', async () => {
    const g = fresh(OFF);
    g.putReq(R({ state: 'ok' }));
    const s = await open(g, T1);
    await expect(s.mr.cancelRequest(s.d, 'r1')).rejects.toThrow(/처리한 요청/);
  });
  it('R56 없는 요청(지워짐) 거두기', async () => {
    const s = await open(fresh(OFF), T1);
    await expect(s.mr.cancelRequest(s.d, 'zz')).rejects.toThrow(/찾지 못했습니다/);
  });
  it('R57 요청한 분이 거둔 뒤 관리자가 허락: 처리하지 않고 담당자도 되지 않는다', async () => {
    const g = fresh(OFF);
    g.putReq(R());
    const t = await open(g, T1);
    const a = await open(g, ADM);
    await t.mr.cancelRequest(t.d, 'r1');
    await expect(a.mr.decideRequest(a.d, 'r1', true)).rejects.toThrow(/거둔 요청/);
    expect(g.settings().enrollment).toBeUndefined();
    expect(g.reqs()[0].state).toBe('cancel');
  });
});

// ================================================================== 허락·거절
describe('담당자 요청: 허락·거절', () => {
  it('R58 허락: 담당자가 되고 요청한 분께 기능 링크 채팅', async () => {
    const g = fresh(OFF);
    g.putReq(R());
    const a = await open(g, ADM);
    const res = await a.mr.decideRequest(a.d, 'r1', true, '무시될 까닭');
    expect(res.r.state).toBe('ok');
    expect(res.r.reason).toBeUndefined();
    expect(inRole(g, 'enrollment', 't1@x')).toBe(true);
    expect(g.chats).toHaveLength(1);
    expect(g.chats[0].to).toBe('U:t1@x');
    expect(g.chats[0].html).toContain('feature=enrollment');
  });
  it('R59 거절: 까닭 자르고 이스케이프해 채팅, 설정 그대로', async () => {
    const g = fresh(OFF);
    g.putReq(R());
    const a = await open(g, ADM);
    const res = await a.mr.decideRequest(a.d, 'r1', false, '<b>' + '가'.repeat(NOTE_MAX + 5));
    expect(Array.from(res.r.reason as string)).toHaveLength(NOTE_MAX);
    expect(g.chats[0].html).toContain('&lt;b&gt;');
    expect(g.settings().enrollment).toBeUndefined();
  });
  it('R60 관리자가 아닌 분이 허락을 부르면 막는다', async () => {
    const g = fresh(OFF);
    g.putReq(R({ byEmail: 't2@x' }));
    const t = await open(g, T1);
    await expect(t.mr.decideRequest(t.d, 'r1', true)).rejects.toThrow(t.mr.NOT_ADMIN_MSG);
    expect(g.reqs()[0].state).toBe('wait');
    expect(g.settings().enrollment).toBeUndefined();
  });
  it('R61 화면을 연 뒤 관리자에서 빠졌으면 처리하지 않는다', async () => {
    const g = fresh(OFF);
    g.putReq(R());
    const a = await open(g, ADM2);
    g.files.set(FILE, JSON.stringify({ ...OFF, admins: [{ name: '관리', email: 'adm@x' }] }));
    await expect(a.mr.decideRequest(a.d, 'r1', false)).rejects.toThrow(a.mr.NOT_ADMIN_MSG);
    expect(g.reqs()[0].state).toBe('wait');
  });
  it('R62 두 관리자가 동시에 허락: 한 분만 처리, 채팅 한 번, 담당자 한 번', async () => {
    const g = fresh(OFF);
    g.putReq(R());
    const a = await open(g, ADM);
    const b = await open(g, ADM2);
    const out = await Promise.allSettled([a.mr.decideRequest(a.d, 'r1', true), b.mr.decideRequest(b.d, 'r1', true)]);
    expect(out.filter((x) => x.status === 'fulfilled')).toHaveLength(1);
    expect(g.chats).toHaveLength(1);
    expect(g.settings().enrollment!.managers!.filter((p) => p.email === 't1@x')).toHaveLength(1);
    expect(g.reqs()[0].state).toBe('ok');
  });
  it('R63 한 관리자는 허락, 다른 관리자는 거절(동시): 파일 결과와 담당자가 어긋나지 않는다', async () => {
    const g = fresh(OFF);
    g.putReq(R());
    const a = await open(g, ADM);
    const b = await open(g, ADM2);
    const out = await Promise.allSettled([a.mr.decideRequest(a.d, 'r1', true), b.mr.decideRequest(b.d, 'r1', false)]);
    expect(out.filter((x) => x.status === 'fulfilled')).toHaveLength(1);
    const st = g.reqs()[0].state;
    expect(inRole(g, 'enrollment', 't1@x')).toBe(st === 'ok');
    expect(g.chats).toHaveLength(1);
  });
  it('R64 그사이 숨긴 부서 요청 허락: 막고 요청은 기다림 그대로(거절은 됨)', async () => {
    const g = fresh(OFF);
    g.putReq(R({ role: 'training:d2', group: 'training', roleName: '교무부 연수 담당자' }));
    const a = await open(g, ADM);
    await expect(a.mr.decideRequest(a.d, 'r1', true)).rejects.toThrow(/거절해 주세요/);
    expect(g.reqs()[0].state).toBe('wait');
    expect((await a.mr.decideRequest(a.d, 'r1', false)).r.state).toBe('no');
  });
  it('R65 그사이 다른 분이 이미 담당자로 넣음: 허락만 적고 설정은 다시 쓰지 않는다', async () => {
    const g = fresh({ ...OFF, enrollment: { managers: [{ name: '김교사', email: 'T1@x' }] } });
    g.putReq(R());
    const a = await open(g, ADM);
    const before = g.files.get(FILE);
    const res = await a.mr.decideRequest(a.d, 'r1', true);
    expect(res.r.state).toBe('ok');
    expect(res.settings).toBeUndefined();
    expect(g.files.get(FILE)).toBe(before);
  });
  it('R66 허락: 설정 저장 실패 → 오류, 요청은 기다림으로 되돌림', async () => {
    const g = fresh(OFF);
    g.putReq(R());
    const a = await open(g, ADM);
    g.fail = (op, k) => (op === 'write' && k === FILE ? status(500, 'x') : undefined);
    await expect(a.mr.decideRequest(a.d, 'r1', true)).rejects.toThrow();
    expect(g.reqs()[0].state).toBe('wait');
    expect(g.chats).toEqual([]);
  });
  it('R67 허락: 요청한 분께 채팅 실패 → 허락은 되고 chatFailed', async () => {
    const g = fresh(OFF);
    g.putReq(R());
    g.chatFail.add('U:t1@x');
    const a = await open(g, ADM);
    const res = await a.mr.decideRequest(a.d, 'r1', true);
    expect(res.chatFailed).toBe(true);
    expect(inRole(g, 'enrollment', 't1@x')).toBe(true);
  });
  it('R68 요청에 계정 번호(byId)가 없으면 이메일로 찾고, 못 찾으면 chatFailed', async () => {
    const g = fresh(OFF);
    g.putReq(R({ byId: '' }));
    g.noUser.add('t1@x');
    const a = await open(g, ADM);
    expect((await a.mr.decideRequest(a.d, 'r1', false)).chatFailed).toBe(true);
  });
  it('R69 망가진 요청 파일을 허락: 영어 오류 대신 처리된 요청 안내', async () => {
    const g = fresh(OFF);
    g.files.set(`${REQ_DIR}/r1.json`, '{"id":');
    const a = await open(g, ADM);
    await expect(a.mr.decideRequest(a.d, 'r1', true)).rejects.toThrow(a.mr.CHANGED_MSG);
  });
  it('R70 관리자 화면엔 요청한 분이 담당자로 보이는데 그사이 빠짐: 허락하면 실제로 들어간다', async () => {
    const g = fresh({ ...OFF, enrollment: { managers: [{ name: '김교사', email: 't1@x' }] } });
    const a = await open(g, ADM);
    g.files.set(FILE, JSON.stringify(OFF));
    g.putReq(R());
    await a.mr.decideRequest(a.d, 'r1', true);
    expect(inRole(g, 'enrollment', 't1@x')).toBe(true);
  });
  it('R71 관리자 화면을 연 뒤 새로 만든 부서 요청: 숨김으로 오인하지 않고 허락', async () => {
    const g = fresh(OFF);
    const a = await open(g, ADM);
    g.files.set(FILE, JSON.stringify({ ...OFF, training: { depts: { ...BASE.training!.depts, d3: { id: 'd3', name: '안전부' } } } }));
    g.putReq(R({ role: 'training:d3', group: 'training', roleName: '안전부 연수 담당자' }));
    await a.mr.decideRequest(a.d, 'r1', true);
    expect(inRole(g, 'training:d3', 't1@x')).toBe(true);
  });
  it('R72 이미 처리된 요청을 다시 거절: 처리했다는 안내(changed 표시)', async () => {
    const g = fresh(OFF);
    g.putReq(R({ state: 'no' }));
    const a = await open(g, ADM);
    const e = (await a.mr.decideRequest(a.d, 'r1', false).catch((x: unknown) => x)) as { changed?: boolean };
    expect(e.changed).toBe(true);
  });
});

// ================================================================== 인수인계 알림
describe('담당자 요청: 인수인계 알림', () => {
  it('R73 바뀐 사람이 없으면 보내지 않는다', async () => {
    const g = fresh();
    const s = await open(g, T1);
    await s.mr.notifyHandover(s.d, '역할', 'duty', [], []);
    expect(g.chats).toEqual([]);
  });
  it('R74 넣고 뺀 분을 관리자에게(이름 없으면 이메일, 이스케이프), 나는 빼고', async () => {
    const g = fresh();
    const s = await open(g, ADM2);
    const r = await s.mr.notifyHandover(s.d, '<역할>', 'duty', [{ name: '', email: 'New@x' }], [{ name: '<옛>' }]);
    expect(r.sent).toBe(1);
    expect(g.chats.map((c) => c.to)).toEqual(['U:adm@x']);
    expect(g.chats[0].html).toContain('넣음: new@x');
    expect(g.chats[0].html).toContain('뺌: &lt;옛&gt;');
    expect(g.chats[0].html).toContain('&lt;역할&gt;');
    expect(g.chats[0].html).toContain('feature=duty');
  });
});

// ================================================================== 3회차 검토 반영
describe('담당자 요청: 3회차 검토', () => {
  it('R75 관리자가 담당자에서 뺀 분이 다시 요청하면 바로 허락하지 않고 기다림', async () => {
    const g = fresh();
    const t = await open(g, T1);
    const first = await t.mr.sendRequest(t.d, 'classChange', '');
    expect(first.r.state).toBe('auto');
    const a = await open(g, ADM);
    await a.mr.removeFromRole(a.d, 'classChange', 't1@x', first.r.id);
    expect(inRole(g, 'classChange', 't1@x')).toBe(false);
    expect(g.reqs().find((x) => x.id === first.r.id)!.removed).toBeTruthy();
    const t2 = await open(g, T1);
    const again = await t2.mr.sendRequest(t2.d, 'classChange', '');
    expect(again.r.state).toBe('wait');
    expect(inRole(g, 'classChange', 't1@x')).toBe(false);
  });
  it('R76 기능이 관리자만(준비 중)이면 요청을 받지 않는다(오래 열어 둔 화면에서도)', async () => {
    const g = fresh();
    const t = await open(g, T1);
    g.files.set(FILE, JSON.stringify({ ...BASE, features: { duty: { mode: 'admin' } } }));
    await expect(t.mr.sendRequest(t.d, 'duty:gate', '')).rejects.toThrow(/준비 중/);
    expect(g.chats).toEqual([]);
  });
  it('R77 요청 알림에는 같은 이름 선생님을 가리게 계정 앞부분이 붙는다', async () => {
    const g = fresh(OFF);
    const t = await open(g, T1);
    await t.mr.sendRequest(t.d, 'classChange', '');
    expect(g.chats[0].html).toContain('(t1)');
  });
  it('R78 로그인 계정과 메일 주소가 다른 관리자도 메일 주소로 찾아 알린다(이름으로는 찾지 않음)', async () => {
    const g = fresh(OFF);
    g.noUser.add('adm2@x');
    g.byMail.set('adm2@x', 'U:real-adm2');
    const t = await open(g, T1);
    await t.mr.sendRequest(t.d, 'classChange', '');
    expect(g.chats.map((c) => c.to).sort()).toEqual(['U:adm@x', 'U:real-adm2']);
  });
});
