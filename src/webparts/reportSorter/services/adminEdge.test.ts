/**
 * 처음 화면·관리(admin) 오류 상황 회귀 테스트(1.61.0 점검에서 찾은 것).
 */
import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';
import { adminList, clampText, effectiveAdmins, featureState, isAdmin, nameOnlyAdminMatch, mergePeople, orderFeatures, salvageAdmins, unresolvedAdmins, IAppSettings, IAppConfig, DEFAULT_CONFIG, TILE_NAME_MAX } from './config';
import * as fs from 'fs';
import * as path from 'path';
import { mergeChanged } from './store';
import { stripRoles } from './adminRecord';
import { featureName } from './guides';
import { targetDay } from './today';
import { digestDates, digestHtml } from './todayDigest';
import { offDayOf } from './holidays';
import { TestGuard, TestGuardError } from './testGuard';
import { setAppEnv, isTestEnv } from './env';
import { friendlyError, GraphError, Graph } from './graph';
import { APP_VERSION } from './version';

// 테스트 환경(jsdom)에는 TextEncoder가 없다
const g0 = global as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

// ------------------------------------------------------------------ 가짜 Graph
const tick = (): Promise<void> => Promise.resolve().then(() => undefined);
const status = (s: number, m: string): Error => Object.assign(new Error(m), { status: s });
const enc = (s: string): ArrayBuffer => {
  const b = new TextEncoder().encode(s);
  // jsdom 안의 ArrayBuffer여야 앱 코드의 instanceof ArrayBuffer가 맞는다
  const out = new ArrayBuffer(b.length);
  new Uint8Array(out).set(b);
  return out;
};

interface IItem { id: string; fields: { [k: string]: unknown } }
class FakeGraph {
  public files = new Map<string, string>();
  public items: IItem[] = [];
  public nextId = 1;
  public fail: (op: string, key: string) => Error | undefined = () => undefined;
  public writes: string[] = [];
  async downloadAt(_d: string, _f: string, rel: string): Promise<ArrayBuffer> {
    await tick();
    const e = this.fail('read', rel);
    if (e) throw e;
    const v = this.files.get(rel);
    if (v === undefined) throw status(404, 'itemNotFound');
    return enc(v);
  }
  async uploadAt(_d: string, _f: string, rel: string, buf: ArrayBuffer): Promise<void> {
    await tick();
    const e = this.fail('write', rel);
    if (e) throw e;
    this.writes.push(rel);
    this.files.set(rel, new TextDecoder().decode(buf));
  }
  /** 파일 판(eTag): 저장할 때마다 바뀐다(If-Match 확인, N-3) */
  public tags = new Map<string, number>();
  /** 다음 쓰기 바로 앞에 한 번 부르는 함수(그사이 다른 분이 저장한 상황) */
  public beforeWrite: (() => void) | undefined;
  private put(rel: string, text: string): { id: string; eTag: string } {
    this.writes.push(rel);
    this.files.set(rel, text);
    this.tags.set(rel, (this.tags.get(rel) || 0) + 1);
    return { id: rel, eTag: `"${this.tags.get(rel)}"` };
  }
  async childAt(_d: string, _f: string, rel: string): Promise<{ id: string; name: string; webUrl: string; eTag?: string } | undefined> {
    await tick();
    const has = Array.from(this.files.keys()).some((k) => k.indexOf(`${rel}/`) === 0 || k === rel);
    return has ? { id: rel, name: rel, webUrl: '', eTag: `"${this.tags.get(rel) || 0}"` } : undefined;
  }
  async replaceContent(_d: string, itemId: string, buf: ArrayBuffer, ifMatch?: string): Promise<{ id: string; eTag: string }> {
    await tick();
    const e = this.fail('write', itemId);
    if (e) throw e;
    const hook = this.beforeWrite;
    this.beforeWrite = undefined;
    if (hook) hook();
    if (!this.files.has(itemId)) throw status(404, 'itemNotFound');
    if (ifMatch && ifMatch !== `"${this.tags.get(itemId) || 0}"`) throw status(412, 'preconditionFailed');
    return this.put(itemId, new TextDecoder().decode(buf));
  }
  async uploadIn(_d: string, _f: string, rel: string, buf: ArrayBuffer, conflict: string): Promise<{ id: string; eTag: string }> {
    await tick();
    const e = this.fail('write', rel);
    if (e) throw e;
    const hook = this.beforeWrite;
    this.beforeWrite = undefined;
    if (hook) hook();
    if (conflict === 'fail' && this.files.has(rel)) throw status(409, 'nameAlreadyExists');
    return this.put(rel, new TextDecoder().decode(buf));
  }
  async listChildren(_d: string, id: string): Promise<{ id: string; name: string; webUrl: string }[]> {
    await tick();
    return Array.from(this.files.keys()).filter((k) => k.indexOf(`${id}/`) === 0).map((k) => ({ id: k, name: k.slice(id.length + 1), webUrl: '' }));
  }
  async downloadItem(it: { id: string }): Promise<ArrayBuffer> {
    await tick();
    const e = this.fail('read', it.id);
    if (e) throw e;
    return enc(this.files.get(it.id) || '');
  }
  async deleteAt(_d: string, _f: string, rel: string): Promise<boolean> { return this.files.delete(rel); }
  async getSiteId(): Promise<string> { return 'S'; }
  async getList(): Promise<{ id: string; webUrl: string }> { return { id: 'L', webUrl: '' }; }
  async addListItem(_s: string, _l: string, fields: { [k: string]: unknown }): Promise<void> {
    await tick();
    this.items.push({ id: String(this.nextId++), fields });
  }
  async call<T>(method: string, path: string, body?: unknown): Promise<T> {
    await tick();
    const content = /^\/drives\/D\/items\/(.+)\/content$/.exec(path);
    if (method === 'GET' && content) {
      const e = this.fail('read', content[1]);
      if (e) throw e;
      const v = this.files.get(content[1]);
      if (v === undefined) throw status(404, 'itemNotFound');
      return enc(v) as unknown as T;
    }
    if (method === 'GET' && path.indexOf('/items?') > 0) {
      const m = path.match(/NotifyDate eq '([^']+)'/);
      return { value: this.items.filter((i) => !m || i.fields.NotifyDate === m[1]) } as unknown as T;
    }
    if (method === 'PATCH') {
      const id = path.split('/items/')[1].split('/')[0];
      const it = this.items.find((i) => i.id === id);
      if (it) Object.assign(it.fields, (body as object) || {});
      return undefined as unknown as T;
    }
    if (method === 'DELETE') {
      const id = path.split('/items/')[1];
      this.items = this.items.filter((i) => i.id !== id);
      return undefined as unknown as T;
    }
    return undefined as unknown as T;
  }
}
const asGraph = (g: FakeGraph): Graph => g as unknown as Graph;
const LOC = { driveId: 'D', folderId: 'F' };
const FILE = '편의 기능 설정.json';

type CfgMod = typeof import('./config');
/** 관리자 한 명 = 따로 읽어 온 설정 기준(settingsBase)을 가진 앱 한 벌 */
function adminSession(g: FakeGraph): CfgMod {
  let m: CfgMod | undefined;
  jest.isolateModules(() => {
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    m = require('./config') as CfgMod;
  });
  return m as CfgMod;
}
/** 이 관리자가 지금 파일 내용을 '처음 읽은' 상태로 만든다(파일은 그대로) */
async function openAs(g: FakeGraph): Promise<{ mod: CfgMod; settings: IAppSettings }> {
  const mod = adminSession(g);
  const cur = JSON.parse(g.files.get(FILE) || '{}') as IAppSettings;
  // 기준값 맞추기(내용 변화 없음). 명단 칸은 권한 명단을 읽기 전이라 저장 대상이 아니므로 빼고 맞춘다
  await mod.saveSettings(asGraph(g), { settingsLoc: LOC }, stripRoles(cur));
  return { mod, settings: JSON.parse(g.files.get(FILE) || '{}') as IAppSettings };
}
const read = (g: FakeGraph): IAppSettings => JSON.parse(g.files.get(FILE) || '{}') as IAppSettings;
const me = (mail: string): { me: { id: string; displayName: string; mail: string; userPrincipalName: string } } => ({ me: { id: 'u', displayName: '관', mail, userPrincipalName: mail } });

describe('admin 회귀: 설정 동시 저장(덮어쓰기)', () => {
  it('서로 다른 칸(공지 vs 담당자) 동시 저장은 둘 다 남는다', async () => {
    const g = new FakeGraph();
    g.files.set(FILE, JSON.stringify({ admins: [{ name: 'a', email: 'a@x' }] }));
    const A = await openAs(g);
    const B = await openAs(g);
    await A.mod.saveSettingsAs(asGraph(g), { settingsLoc: LOC, ...me('a@x') }, { ...A.settings, notice: { text: '공지' } }, 'notice', 'A');
    await B.mod.saveSettingsAs(asGraph(g), { settingsLoc: LOC, ...me('b@x') }, { ...B.settings, enrollment: { channel: { teamId: 't', channelId: 'c' } } } as IAppSettings, 'enrollment.channel', 'B');
    const f = read(g);
    expect(f.notice && f.notice.text).toBe('공지');
    expect(f.enrollment && (f.enrollment as { channel?: unknown }).channel).toBeDefined();
  });

  it('그사이 다른 분이 저장해 판이 바뀌면(412) 다시 읽어 합친 뒤 저장한다(N-3)', async () => {
    const g = new FakeGraph();
    g.files.set(FILE, JSON.stringify({ notice: { text: '원래' } }));
    const A = await openAs(g);
    // A가 읽은 뒤 쓰기 직전에 다른 분이 texts를 저장
    g.beforeWrite = () => {
      g.files.set(FILE, JSON.stringify({ notice: { text: '원래' }, texts: { names: { duty: '다른 분' } } }));
      g.tags.set(FILE, (g.tags.get(FILE) || 0) + 1);
    };
    await A.mod.saveSettingsAs(asGraph(g), { settingsLoc: LOC, ...me('a@x') }, { ...A.settings, notice: { text: 'A 공지' } }, 'notice', 'A');
    const f = read(g);
    expect(f.notice!.text).toBe('A 공지');
    expect(f.texts && f.texts.names && f.texts.names.duty).toBe('다른 분');
  });

  it('권한 명단을 읽기 전(앱 자료를 읽지 않음)에는 관리자·담당자 명단을 설정 파일에 쓰지 않는다', async () => {
    const g = new FakeGraph();
    g.files.set(FILE, JSON.stringify({ admins: [{ name: 'a', email: 'a@x' }] }));
    const A = await openAs(g);
    await expect(
      A.mod.saveSettingsAs(asGraph(g), { settingsLoc: LOC, ...me('a@x') }, { ...A.settings, enrollment: { managers: [{ name: 'm', email: 'm@x' }] } }, 'enrollment.managers', 'A')
    ).rejects.toThrow(/명단/);
    expect(read(g).enrollment).toBeUndefined();
  });

  it('기능 켜기·끄기: 관리자 A가 duty를, B가 rooms를 바꿔 저장해도 둘 다 남는다(바꾼 기능만 적고 키 단위로 합침)', async () => {
    const g = new FakeGraph();
    g.files.set(FILE, JSON.stringify({ features: { upload: { mode: 'all' } } }));
    const A = await openAs(g);
    const B = await openAs(g);
    // FeaturesTab은 바꾼 기능만 지금 features 위에 얹어 저장한다
    await A.mod.saveSettingsAs(asGraph(g), { settingsLoc: LOC, ...me('a@x') }, { ...A.settings, features: { ...A.settings.features, duty: { mode: 'all' } } }, 'features.duty', 'A');
    await B.mod.saveSettingsAs(asGraph(g), { settingsLoc: LOC, ...me('b@x') }, { ...B.settings, features: { ...B.settings.features, rooms: { mode: 'all' } } }, 'features.rooms', 'B');
    const f = read(g).features!;
    expect(f.duty.mode).toBe('all');
    expect(f.rooms.mode).toBe('all');
    expect(f.upload.mode).toBe('all');
  });

  it('mergeChanged: 객체는 키 단위로 합치고 배열은 통째로 바꾼다', () => {
    const base = { a: { x: 1, y: 1 }, l: [1, 2] };
    const latest = { a: { x: 1, y: 2, z: 3 }, l: [1, 2, 3] };
    const mine = { a: { x: 5, y: 1 }, l: [9] };
    expect(mergeChanged(mine, base, latest)).toEqual({ a: { x: 5, y: 2, z: 3 }, l: [9] });
    // 내가 지운 키는 지운다
    expect(mergeChanged({ a: { x: 1 } }, { a: { x: 1, y: 1 } }, { a: { x: 1, y: 1, z: 1 } })).toEqual({ a: { x: 1, z: 1 } });
  });

  it('mergeChanged: 내가 객체 칸을 통째로 지웠으면 상대가 안쪽을 바꿨어도 지운 상태 유지(I14a)', () => {
    const base = { notice: { text: '공지', at: '1' }, k: 1 };
    const latest = { notice: { text: '상대가 고침', at: '2' }, k: 2 };
    const mine = { k: 1 } as typeof base;
    // 내가 안 바꾼 칸(k)은 상대 값
    expect(mergeChanged(mine, base, latest)).toEqual({ k: 2 });
  });
  it('mergeChanged: 상대가 객체 칸을 지웠는데 내가 안쪽을 바꿨으면 내가 바꾼 칸만 살린다(I14a)', () => {
    const base = { texts: { a: '가', b: '나' }, k: 1 };
    const latest = { k: 1 } as typeof base;
    const mine = { texts: { a: '내가 고침', b: '나' }, k: 1 };
    expect(mergeChanged(mine, base, latest)).toEqual({ texts: { a: '내가 고침' }, k: 1 });
    // 내가 안쪽을 안 바꿨으면 상대처럼 지운 상태
    expect(mergeChanged({ texts: { a: '가', b: '나' }, k: 3 }, base, latest)).toEqual({ k: 3 });
  });
  it('mergePeople: 같은 이메일 선생님의 이름 변경을 반영한다(I14b)', () => {
    const start = [{ name: '김가', email: 'k@x' }, { name: '이나', email: 'l@x' }];
    const latest = [{ name: '김가', email: 'k@x' }, { name: '이나', email: 'l@x' }, { name: '박다', email: 'p@x' }];
    const mine = [{ name: '김가(국어)', email: 'K@x' }, { name: '이나', email: 'l@x' }];
    expect(mergePeople(mine, start, latest)).toEqual([{ name: '김가(국어)', email: 'K@x' }, { name: '이나', email: 'l@x' }, { name: '박다', email: 'p@x' }]);
    // 내가 안 고친 사람은 상대가 바꾼 이름 그대로
    expect(mergePeople(start, start, [{ name: '김가(수학)', email: 'k@x' }, { name: '이나', email: 'l@x' }])).toEqual([
      { name: '김가(수학)', email: 'k@x' },
      { name: '이나', email: 'l@x' }
    ]);
  });

  it('mergePeople: 이메일 없는 항목은 이름으로 구분', () => {
    expect(mergePeople([{ name: '가' }, { name: '나' }], [{ name: '가' }], [{ name: '가' }, { name: '다', email: 'd@x' }])).toEqual([
      { name: '가' },
      { name: '다', email: 'd@x' },
      { name: '나' }
    ]);
  });

  it('texts(타일 이름 vs 설명 고치기) 동시 저장: 둘 다 남는다', async () => {
    const g = new FakeGraph();
    g.files.set(FILE, JSON.stringify({}));
    const A = await openAs(g);
    const B = await openAs(g);
    await A.mod.saveSettingsAs(asGraph(g), { settingsLoc: LOC, ...me('a@x') }, { ...A.settings, texts: { tiles: { upload: { desc: 'A가 고친 설명' } } } }, 'texts', 'A');
    await B.mod.saveSettingsAs(asGraph(g), { settingsLoc: LOC, ...me('b@x') }, { ...B.settings, texts: { names: { duty: 'B 이름' } } }, 'names', 'B');
    const t = read(g).texts || {};
    expect(t.tiles && t.tiles.upload).toBeDefined();
    expect(t.names && t.names.duty).toBe('B 이름');
  });

  it('같은 칸(공지)을 동시에 고치면 나중 저장이 이긴다(마지막 저장 우선, 경고 없음) - 현재 동작 기록', async () => {
    const g = new FakeGraph();
    g.files.set(FILE, JSON.stringify({ notice: { text: '원래' } }));
    const A = await openAs(g);
    const B = await openAs(g);
    await A.mod.saveSettingsAs(asGraph(g), { settingsLoc: LOC, ...me('a@x') }, { ...A.settings, notice: { text: 'A 공지' } }, 'notice', 'A');
    await B.mod.saveSettingsAs(asGraph(g), { settingsLoc: LOC, ...me('b@x') }, { ...B.settings, notice: { text: 'B 공지' } }, 'notice', 'B');
    expect(read(g).notice!.text).toBe('B 공지');
  });
});

describe('admin 회귀: 관리자 목록 자기 삭제·0명·이메일 없음', () => {
  const cfg: IAppConfig = { ...DEFAULT_CONFIG };
  it('관리자가 자기 자신만 빼고 저장하면 그 즉시 관리자가 아님(서비스는 막지 않음, 화면 경고만) - 현재 동작', () => {
    const s: IAppSettings = { admins: [{ name: '다른분', email: 'o@x' }] };
    expect(isAdmin(cfg, { settings: s, ...me('me@x') })).toBe(false);
  });
  it('admins=[]로 저장되면 config 기본 관리자(feedbackEmail)가 되살아난다 - 현재 동작', () => {
    const l = adminList(cfg, { admins: [] });
    expect(l.map((p) => p.email)).toEqual([DEFAULT_CONFIG.feedbackEmail]);
    // 기본 관리자는 settings에 없어도 모든 관리 권한을 얻는다
    expect(isAdmin(cfg, { settings: { admins: [] }, ...me(DEFAULT_CONFIG.feedbackEmail!) })).toBe(true);
  });
  it('이메일 없이 이름만 있는 관리자 항목은 명단과 상관없이 인정하지 않는다(2회차 I2·C6: 동명이인 권한 상승 막기)', () => {
    const s: IAppSettings = { admins: [{ name: '관' }, { name: 'a', email: 'a@x' }] };
    expect(isAdmin(cfg, { settings: s, ...me('me@x') })).toBe(false);
    // 담임 명단에 그 이름이 한 분뿐이어도(예전엔 인정) 이제 인정하지 않는다
    const withRoster = { settings: s, ...me('me@x'), homerooms: [{ teacherName: '관', teacherEmail: 'me@x' }] };
    expect(isAdmin(cfg, withRoster)).toBe(false);
    expect(unresolvedAdmins(cfg, { settings: s }).map((p) => p.name)).toEqual(['관']);
    // 이메일이 있는 항목은 이메일로만
    expect(isAdmin(cfg, { settings: s, ...me('a@x') })).toBe(true);
    expect(isAdmin(cfg, { settings: { admins: [{ name: '관', email: 'o@x' }] }, ...me('me@x') })).toBe(false);
  });
  it('이름만 항목과 내 표시 이름이 같으면 처음 화면 안내 대상(괄호 뗀 이름도 같게 봄), 관리자거나 이름이 다르면 아님', () => {
    const s: IAppSettings = { admins: [{ name: '김가상' }, { name: 'a', email: 'a@x' }] };
    const who = (mail: string, displayName: string): ReturnType<typeof me> => ({ me: { id: mail, mail, displayName, userPrincipalName: mail } });
    expect(nameOnlyAdminMatch(cfg, { settings: s, ...who('k1@x', '김가상(국어)') })).toBe(true);
    expect(nameOnlyAdminMatch(cfg, { settings: s, ...who('k2@x', '김가상') })).toBe(true);
    expect(nameOnlyAdminMatch(cfg, { settings: s, ...who('p@x', '박교무') })).toBe(false);
    expect(nameOnlyAdminMatch(cfg, { settings: s, ...who('a@x', '김가상') })).toBe(false);
  });
  it('관리자 목록이 모두 이름만이라 아무도 인정되지 않으면 기본 관리자(feedbackEmail)가 관리자다(잠김 방지)', () => {
    const s: IAppSettings = { admins: [{ name: '이름만' }, { name: '또이름' }] };
    expect(isAdmin(cfg, { settings: s, ...me(DEFAULT_CONFIG.feedbackEmail!) })).toBe(true);
    expect(isAdmin(cfg, { settings: s, ...me('other@x') })).toBe(false);
    expect(effectiveAdmins(cfg, s).map((p) => p.email)).toEqual([DEFAULT_CONFIG.feedbackEmail]);
  });
  it('기본 관리자는 늘 관리자가 아니다: 이메일 있는 관리자가 한 명이라도 있으면 목록대로만(2회차 C7 되돌림)', () => {
    const s: IAppSettings = { admins: [{ name: '새관리자', email: 'new@x' }] };
    expect(isAdmin(cfg, { settings: s, ...me(DEFAULT_CONFIG.feedbackEmail!) })).toBe(false);
    expect(isAdmin(cfg, { settings: s, ...me('new@x') })).toBe(true);
    // 이름만 항목이 섞여 있어도 이메일 있는 항목이 있으면 기본 관리자는 빠진다
    expect(isAdmin(cfg, { settings: { admins: [{ name: '이름만' }, { name: 'n', email: 'new@x' }] }, ...me(DEFAULT_CONFIG.feedbackEmail!) })).toBe(false);
    expect(effectiveAdmins(cfg, s).map((p) => p.email)).toEqual(['new@x']);
  });
  it('깨진 설정 파일에서 관리자 이메일을 건진다', () => {
    expect(salvageAdmins('{"admins": [{"name": "가", "email": "a@x"}, {"name": "나", "email": "b@x"}], "notice": {"text": ')).toEqual([
      { name: '가', email: 'a@x' },
      { name: '나', email: 'b@x' }
    ]);
    expect(salvageAdmins('{"admins": [{"name":')).toEqual([]);
    expect(salvageAdmins('엉망')).toEqual([]);
  });
  it('이메일 대소문자·공백은 무시', () => {
    expect(isAdmin(cfg, { settings: { admins: [{ name: 'a', email: ' A@X.kr ' }] }, ...me('a@x.kr') })).toBe(true);
  });
});

describe('admin 회귀: 설정 JSON 깨짐·없음·권한', () => {
  it('설정 파일이 아직 없으면(404) 저장은 새로 만든다', async () => {
    const g = new FakeGraph();
    const A = adminSession(g);
    await A.saveSettings(asGraph(g), { settingsLoc: LOC }, { notice: { text: 'n' } });
    expect(read(g).notice!.text).toBe('n');
  });
  it('빈 파일(0바이트)은 아직 없음으로 본다', async () => {
    const g = new FakeGraph();
    g.files.set(FILE, '   ');
    const A = adminSession(g);
    await A.saveSettings(asGraph(g), { settingsLoc: LOC }, { notice: { text: 'n' } });
    expect(read(g).notice!.text).toBe('n');
  });
  it('읽은 뒤 파일이 깨졌을 때(저장 시점 읽기에서 JSON 오류) 선생님 말로 안내', async () => {
    const g = new FakeGraph();
    g.files.set(FILE, '{}');
    const A = await openAs(g);
    g.files.set(FILE, '{"admins": [{"name":'); // 누군가 파일을 손으로 고치다 깨뜨림
    let msg = '';
    try {
      await A.mod.saveSettingsAs(asGraph(g), { settingsLoc: LOC, ...me('a@x') }, { ...A.settings, notice: { text: 'n' } }, 'notice', 'A');
    } catch (e) {
      msg = (e as Error).message;
    }
    expect(msg).toMatch(/손상/);
    expect(g.files.get(FILE)).toBe('{"admins": [{"name":'); // 깨진 파일을 덮어쓰지 않음
  });
  it('저장 중 403(쓰기 권한 없음): 한국어 안내', async () => {
    const g = new FakeGraph();
    g.files.set(FILE, '{}');
    const A = await openAs(g);
    g.fail = (op) => (op === 'write' ? new GraphError(403, 'Access denied') : undefined);
    let msg = '';
    try {
      await A.mod.saveSettingsAs(asGraph(g), { settingsLoc: LOC, ...me('a@x') }, { ...A.settings, notice: { text: 'n' } }, 'notice', 'A');
    } catch (e) {
      msg = friendlyError(e);
    }
    expect(msg).toMatch(/[가-힣]/);
  });
  it('friendlyError는 403·401·423·429에 한국어 문구를 준다(재검증)', () => {
    [401, 403, 423, 429].forEach((s) => expect(friendlyError(new GraphError(s, 'x'))).toMatch(/[가-힣]/));
  });
  it('설정 폴더 링크를 못 열면(저장 막힘) 저장 시도는 안내 문구로 거절 - 기존 보호 재검증', async () => {
    // settingsUnavailable()은 loadAppData 안에서만 켜진다. 여기서는 상수 문구만 확인
    const m = adminSession(new FakeGraph());
    expect(m.SETTINGS_READ_FAILED_MSG).toMatch(/저장하지 않았습니다/);
  });
});

describe('admin 회귀: 로그인 만료 중 저장(401)', () => {
  const realFetch = (global as { fetch?: unknown }).fetch;
  afterEach(() => ((global as { fetch?: unknown }).fetch = realFetch));
  it('401이 계속되면 한국어 로그인 만료 안내', async () => {
    (global as { fetch?: unknown }).fetch = async (): Promise<Response> =>
      ({
        ok: false,
        status: 401,
        statusText: 'Unauthorized',
        headers: { get: (k: string) => (k === 'Content-Type' ? 'application/json' : null) },
        json: async () => ({ error: { code: 'InvalidAuthenticationToken', message: 'Access token has expired or is not yet valid.' } })
      } as unknown as Response);
    let tokens = 0;
    const graph = new Graph({ getToken: async () => `t${tokens++}` });
    const A = adminSession(new FakeGraph());
    let msg = '';
    try {
      await A.saveSettings(graph, { settingsLoc: LOC }, { notice: { text: 'n' } });
    } catch (e) {
      msg = (e as Error).message;
    }
    expect(tokens).toBe(2); // 토큰을 한 번 새로 받아 다시 시도는 함
    expect(msg).toMatch(/[가-힣]/);
  });
});

describe('admin 회귀: 타일·딥링크·공지 데이터', () => {
  it('기능 이름이 빈값/공백이면 기본 이름', () => {
    expect(featureName('upload', '보고서', { names: { upload: '' } })).toBe('보고서');
    expect(featureName('upload', '보고서', { names: { upload: '   ' } })).toBe('보고서');
  });
  it('기능 이름은 저장할 때 상한(20자)까지만 남긴다(입력 칸도 같은 상한)', () => {
    const long = '가'.repeat(2000);
    expect(clampText(long, TILE_NAME_MAX)).toHaveLength(TILE_NAME_MAX);
    expect(clampText('보고서', TILE_NAME_MAX)).toBe('보고서');
  });
  it('featureOrder에 없는 키·중복 키가 있어도 목록은 줄지 않는다', () => {
    const l = [{ key: 'a' }, { key: 'b' }, { key: 'c' }];
    expect(orderFeatures(l, ['zzz', 'c', 'c']).map((x) => x.key).sort()).toEqual(['a', 'b', 'c']);
  });
  it('features[key]가 {}(mode 없음)로 깨져 있으면 기본 상태로 본다', () => {
    const s = { features: { upload: {} as never, duty: { mode: 'zzz' } as never } } as IAppSettings;
    expect(featureState(s, 'upload').mode).toBe('all');
    expect(featureState(s, 'duty')).toEqual({ mode: 'admin', hide: true });
  });
});

describe('admin 회귀: 오늘 한눈에 날짜(주말·공휴일·방학)', () => {
  it('토·일은 다음 월요일(재검증)', () => {
    expect(targetDay(new Date(2026, 11, 12, 9)).ahead).toBe(true);
    expect(targetDay(new Date(2026, 11, 13, 23, 59)).date).toBe('2026-12-14');
  });
  it('평일 공휴일(12/25 금)이면 쉬는 날을 알리고 다음 수업일(12/28 월)을 보여 준다', () => {
    expect(offDayOf('2026-12-25')).toBeDefined();
    const t = targetDay(new Date(2026, 11, 25, 9));
    expect(t.off).toBe('성탄절');
    expect(t.date).toBe('2026-12-28');
    expect(t.ahead).toBe(true);
  });
  it('토요일에 보는 월요일이 공휴일이면 그 다음 평일을 보여 준다', () => {
    // 2027-03-01(월) 삼일절 대체공휴일 여부와 무관하게, 2026-12-25 직전 토요일은 12/19 → 12/21(월)이라 해당 없음.
    // 2026-05-05(화) 어린이날 앞 월요일은 아님. 설날 연휴(2027-02-08 월)가 공휴일인 사례로 확인
    const sat = new Date(2027, 1, 6, 10); // 2027-02-06(토)
    const t = targetDay(sat);
    expect(offDayOf(t.date)).toBeUndefined();
  });
  it('digestDates는 주말·공휴일을 건너뛴다(재검증)', () => {
    const d = digestDates(new Date(2026, 11, 23, 6, 0), 4);
    expect(d).toEqual(['2026-12-23', '2026-12-24', '2026-12-28', '2026-12-29']);
  });
  it('digestDates: 07:20 이후 신청하면 오늘 것은 만들지 않는다 - 현재 동작', () => {
    expect(digestDates(new Date(2026, 11, 7, 7, 25), 1)).toEqual(['2026-12-08']);
  });
  it('digestHtml: 이름·글에 HTML 특수문자가 있어도 이스케이프', () => {
    const h = digestHtml('2026-12-07', ['changes'], { changes: ['<script>x</script> & "q"'] }, 'https://a/?x=1&y="2"');
    expect(h).not.toContain('<script>');
    expect(h).toContain('&amp;');
  });
});

describe('admin 회귀: 아침 채팅(오늘 한눈에) 신청·갱신', () => {
  /* eslint-disable @typescript-eslint/no-require-imports */
  type Dig = typeof import('./todayDigest');
  function digest(loadScheduleImpl?: () => Promise<unknown>): Dig {
    let m: Dig | undefined;
    jest.isolateModules(() => {
      if (loadScheduleImpl) jest.doMock('./scheduleSource', () => ({ loadSchedule: loadScheduleImpl }));
      m = require('./todayDigest') as Dig;
    });
    return m as Dig;
  }
  const sub = (email: string, parts: string[]): string => JSON.stringify({ email, name: email.split('@')[0], parts, at: '2026-12-01T00:00:00Z' });
  const env = (g: FakeGraph): Parameters<Dig['refreshDigests']>[0] => ({
    graph: asGraph(g),
    config: { ...DEFAULT_CONFIG },
    data: { settings: {}, settingsLoc: LOC } as never
  });
  afterEach(() => jest.dontMock('./scheduleSource'));

  it('같은 사람이 순서대로 두 번 갱신해도 목록에 중복이 생기지 않는다(멱등)', async () => {
    const g = new FakeGraph();
    g.files.set('오늘 한눈에 채팅/a@x.json', sub('a@x', ['changes']));
    const D = digest();
    await D.refreshDigests(env(g));
    const n = g.items.length;
    await D.refreshDigests(env(g));
    expect(n).toBeGreaterThan(0);
    expect(g.items.length).toBe(n);
  });
  it('한 창에서 갱신이 겹쳐도(신청 직후 + 하루 첫 갱신) 같은 날 같은 사람 글은 하나', async () => {
    const g = new FakeGraph();
    g.files.set('오늘 한눈에 채팅/a@x.json', sub('a@x', ['changes']));
    const D = digest();
    await Promise.all([D.refreshDigests(env(g)), D.refreshDigests(env(g))]);
    const titles = g.items.map((i) => i.fields.Title as string);
    expect(titles.length).toBeGreaterThan(0);
    expect(new Set(titles).size).toBe(titles.length);
  });
  it('두 기기(다른 선생님)가 동시에 갱신해도 같은 Title 중복은 정리된다', async () => {
    const g = new FakeGraph();
    g.files.set('오늘 한눈에 채팅/a@x.json', sub('a@x', ['changes']));
    const D1 = digest();
    const D2 = digest();
    await Promise.all([D1.refreshDigests(env(g)), D2.refreshDigests(env(g))]);
    const titles = g.items.map((i) => i.fields.Title as string);
    expect(new Set(titles).size).toBe(titles.length);
  });
  it('하루 한 번 잠금: 두 기기가 동시에 열어도 잠금을 다시 읽어 한 곳만 갱신한다', async () => {
    const g = new FakeGraph();
    g.files.set('오늘 한눈에 채팅/a@x.json', sub('a@x', ['changes']));
    const D1 = digest();
    const D2 = digest();
    D1.setLockSettle(0);
    D2.setLockSettle(0);
    let lists = 0;
    const orig = g.call.bind(g);
    g.call = (async (m: string, p: string, b?: unknown) => {
      if (m === 'GET' && p.indexOf('/items?') > 0) lists++;
      return orig(m, p, b);
    }) as typeof g.call;
    await Promise.all([D1.dailyDigestRefresh(env(g)), D2.dailyDigestRefresh(env(g))]);
    expect(lists).toBeGreaterThan(0);
    const once = lists;
    // 같은 날 다시 열면 아무도 돌지 않는다
    await D1.dailyDigestRefresh(env(g));
    expect(lists).toBe(once);
    const titles = g.items.map((i) => i.fields.Title as string);
    expect(new Set(titles).size).toBe(titles.length);
  });
  it('하루 한 번 갱신이 실패하면 그날 잠금을 풀어 다음 기기가 다시 시도한다(I10)', async () => {
    const g = new FakeGraph();
    g.files.set('오늘 한눈에 채팅/a@x.json', sub('a@x', ['changes']));
    const D1 = digest();
    const D2 = digest();
    D1.setLockSettle(0);
    D2.setLockSettle(0);
    let lists = 0;
    let broken = true;
    const orig = g.call.bind(g);
    g.call = (async (m: string, p: string, b?: unknown) => {
      if (m === 'GET' && p.indexOf('/items?') > 0) {
        lists++;
        if (broken) throw status(503, 'unavailable');
      }
      return orig(m, p, b);
    }) as typeof g.call;
    await expect(D1.dailyDigestRefresh(env(g))).rejects.toBeDefined();
    const lock = JSON.parse(g.files.get('오늘 한눈에 채팅/_새로 고침.json') || '{}') as { day?: string };
    expect(lock.day).toBe('');
    broken = false;
    const before = lists;
    await D2.dailyDigestRefresh(env(g));
    expect(lists).toBeGreaterThan(before);
    expect(g.items.length).toBeGreaterThan(0);
  });
  it('신청 파일 하나를 읽다 일시 오류(429)가 나면 지우기 단계를 건너뛴다(이미 만든 글 유지)', async () => {
    const g = new FakeGraph();
    g.files.set('오늘 한눈에 채팅/a@x.json', sub('a@x', ['changes']));
    g.files.set('오늘 한눈에 채팅/b@x.json', sub('b@x', ['changes']));
    const D = digest();
    await D.refreshDigests(env(g));
    const before = g.items.length;
    g.fail = (op, key) => (op === 'read' && key.indexOf('b@x') >= 0 ? status(429, 'throttled') : undefined);
    await D.refreshDigests(env(g)); // 다른 선생님이 앱을 열어 갱신
    expect(g.items.length).toBe(before);
  });
  it('시간표를 못 읽은(일시 오류) 날 갱신해도 이미 적어 둔 "내 수업" 글은 그대로 둔다', async () => {
    const g = new FakeGraph();
    g.files.set('오늘 한눈에 채팅/a@x.json', sub('a@x', ['classes']));
    const ok = digest(async () => ({ teacher: { sheet: 's', title: 't', kind: 'teacher', periods: 7, rows: [{ name: 'a', slots: [1, 2, 3, 4, 5].flatMap((day) => [{ day: day - 1, period: 1, text: '105 국어' }]) }] } }));
    await ok.refreshDigests(env(g));
    const first = g.items.map((i) => i.fields.Message as string);
    expect(first.every((m) => m.indexOf('105 국어') >= 0)).toBe(true);
    const bad = digest(async () => { throw status(429, 'throttled'); });
    await bad.refreshDigests(env(g));
    expect(g.items.map((i) => i.fields.Message as string)).toEqual(first);
  });
  it('시간표를 못 읽은 채 새로 만드는 글에는 "없음" 대신 "불러오지 못했습니다"', async () => {
    const g = new FakeGraph();
    g.files.set('오늘 한눈에 채팅/a@x.json', sub('a@x', ['classes']));
    const bad = digest(async () => { throw status(429, 'throttled'); });
    await bad.refreshDigests(env(g));
    expect(g.items.length).toBeGreaterThan(0);
    expect(g.items.every((i) => (i.fields.Message as string).indexOf('불러오지 못했습니다') >= 0)).toBe(true);
    expect(g.items.some((i) => (i.fields.Message as string).indexOf('수업이 없습니다') >= 0)).toBe(false);
  });
  /** 학사력 읽기 결과를 정해 둔 아침 채팅(1.84.0 학사력 바로 읽기) */
  function digestCal(r: { name?: string; calUnread?: boolean; directFailed?: boolean }): Dig {
    let m: Dig | undefined;
    jest.isolateModules(() => {
      jest.doMock('./schoolCal', () => {
        const real = jest.requireActual('./schoolCal');
        const ev = new Proxy({}, { get: (_t, d) => (r.name && typeof d === 'string' && /^\d{4}-/.test(d) ? { date: d, name: r.name, off: false } : undefined) });
        return { ...real, hasCalendar: () => true, loadCalendarEvents: async () => ({ ev, warn: [], directFailed: !!r.directFailed, calUnread: !!r.calUnread }) };
      });
      m = require('./todayDigest') as Dig;
    });
    jest.dontMock('./schoolCal');
    return m as Dig;
  }
  it('학사력을 바로도 예비로도 못 읽으면 이미 적은 학사일정 글을 덮어쓰지 않는다(1.84.0)', async () => {
    const g = new FakeGraph();
    g.files.set('오늘 한눈에 채팅/a@x.json', sub('a@x', ['events']));
    await digestCal({ name: '입학식' }).refreshDigests(env(g));
    const first = g.items.map((i) => i.fields.Message as string);
    expect(first.every((m) => m.indexOf('입학식') >= 0)).toBe(true);
    const r = await digestCal({ calUnread: true, directFailed: true }).refreshDigests(env(g));
    expect(r.calUnread).toBe(true);
    expect(g.items.map((i) => i.fields.Message as string)).toEqual(first);
  });
  it('예비 자료로 대신 읽었으면 평소처럼 고친다(1.84.0)', async () => {
    const g = new FakeGraph();
    g.files.set('오늘 한눈에 채팅/a@x.json', sub('a@x', ['events']));
    await digestCal({ name: '입학식' }).refreshDigests(env(g));
    const r = await digestCal({ name: '개학식', directFailed: true }).refreshDigests(env(g));
    expect(r.calUnread).toBeFalsy();
    expect(g.items.every((i) => (i.fields.Message as string).indexOf('개학식') >= 0)).toBe(true);
  });
  it('학사력을 못 읽은 채 끝난 날은 다음에 여는 분이 다시 맞추고(하루 3번까지), 읽히면 고친다(1.84.0)', async () => {
    const g = new FakeGraph();
    g.files.set('오늘 한눈에 채팅/a@x.json', sub('a@x', ['events']));
    const runs: Dig[] = [];
    for (let i = 0; i < 4; i++) runs.push(digestCal({ calUnread: true, directFailed: true }));
    runs.forEach((d) => d.setLockSettle(0));
    await runs[0].dailyDigestRefresh(env(g));
    let lock = JSON.parse(g.files.get('오늘 한눈에 채팅/_새로 고침.json') || '{}') as { day?: string; retry?: number };
    expect(lock.day).toBe('');
    expect(lock.retry).toBe(1);
    await runs[1].dailyDigestRefresh(env(g));
    await runs[2].dailyDigestRefresh(env(g));
    lock = JSON.parse(g.files.get('오늘 한눈에 채팅/_새로 고침.json') || '{}') as { day?: string; retry?: number };
    expect(lock.retry).toBe(3);
    await runs[3].dailyDigestRefresh(env(g));
    lock = JSON.parse(g.files.get('오늘 한눈에 채팅/_새로 고침.json') || '{}') as { day?: string; retry?: number };
    // 3번 넘게 못 읽으면 그날은 더 돌지 않는다(잠금 유지)
    expect(lock.day).not.toBe('');
    expect(g.items.every((i) => (i.fields.Message as string).indexOf('불러오지 못했습니다') >= 0)).toBe(true);
  });
  it('학사력 못 읽은 날 공유받은 분이 다음에 열면 "불러오지 못함" 글을 고친다(1.84.0)', async () => {
    const g = new FakeGraph();
    g.files.set('오늘 한눈에 채팅/a@x.json', sub('a@x', ['events']));
    const bad = digestCal({ calUnread: true, directFailed: true });
    const good = digestCal({ name: '입학식' });
    bad.setLockSettle(0);
    good.setLockSettle(0);
    await bad.dailyDigestRefresh(env(g));
    expect(g.items.every((i) => (i.fields.Message as string).indexOf('불러오지 못했습니다') >= 0)).toBe(true);
    await good.dailyDigestRefresh(env(g));
    expect(g.items.every((i) => (i.fields.Message as string).indexOf('입학식') >= 0)).toBe(true);
    const lock = JSON.parse(g.files.get('오늘 한눈에 채팅/_새로 고침.json') || '{}') as { day?: string };
    expect(lock.day).not.toBe('');
  });
  it('신청 파일이 깨진 JSON이면 그 신청만 건너뛴다(다른 사람 것은 정상) - 재검증', async () => {
    const g = new FakeGraph();
    g.files.set('오늘 한눈에 채팅/a@x.json', '{broken');
    g.files.set('오늘 한눈에 채팅/b@x.json', sub('b@x', ['changes']));
    const D = digest();
    await D.refreshDigests(env(g));
    expect(g.items.every((i) => i.fields.ToEmail === 'b@x')).toBe(true);
    expect(g.items.length).toBeGreaterThan(0);
  });
  it('그만 받기(removeSub) 뒤 갱신하면 아직 안 간 예약은 지워진다', async () => {
    const g = new FakeGraph();
    g.files.set('오늘 한눈에 채팅/a@x.json', sub('a@x', ['changes']));
    const D = digest();
    await D.refreshDigests(env(g));
    expect(g.items.length).toBeGreaterThan(0);
    await D.removeSub(asGraph(g), LOC, 'a@x');
    const r = await D.refreshDigests(env(g), { emails: ['a@x'] });
    expect(r.removed).toBeGreaterThan(0);
    expect(g.items.length).toBe(0);
  });
  it('신청 파일이 없을 때 그만 받기(removeSub)는 오류 없이 끝난다', async () => {
    const g = new FakeGraph();
    const D = digest();
    await expect(D.removeSub(asGraph(g), LOC, 'nobody@x')).resolves.toBeUndefined();
  });
});

describe('admin 회귀: 테스트 환경 안전장치(testGuard)', () => {
  const G = 'https://graph.microsoft.com/v1.0';
  const guard = (): TestGuard =>
    new TestGuard(async <T,>(p: string): Promise<T> => {
      if (p.indexOf('/me/drive') === 0) return { id: 'MYDRIVE' } as unknown as T;
      if (p.indexOf('/drives/D/items/PROD') === 0) return { name: '명단.xlsx', parentReference: { path: '/drives/D/root:/00. DJ' } } as unknown as T;
      if (p.indexOf('/drives/D/items/TEST') === 0) return { name: '00. 앱 설정(테스트)', parentReference: { path: '/drives/D/root:/공유' } } as unknown as T;
      if (p.indexOf('/sites/S/lists/PL') === 0) return { displayName: '예약 알림' } as unknown as T;
      throw status(404, 'nf');
    });
  it('운영 설정 파일 경로로 PUT은 막는다', async () => {
    await expect(guard().check('PUT', `${G}/drives/D/root:/17.%20학생보고서/00.%20앱%20설정/${encodeURIComponent('편의 기능 설정.json')}:/content`)).rejects.toBeInstanceOf(TestGuardError);
  });
  it('운영 폴더 아이디 기준 상대 경로(items/PROD:/...)도 막는다', async () => {
    await expect(guard().check('PUT', `${G}/drives/D/items/PROD:/${encodeURIComponent('a.json')}:/content`)).rejects.toBeInstanceOf(TestGuardError);
  });
  it('(테스트) 폴더 id 기준 파일은 통과', async () => {
    const r = await guard().check('PUT', `${G}/drives/D/items/TEST:/${encodeURIComponent('사용 기록/a.json')}:/content`);
    expect(r.kind).toBe('pass');
  });
  it('운영 예약 알림 목록에 항목 추가·수정·삭제는 막는다(아침 채팅이 운영 목록에 들어가는 사고 방지)', async () => {
    await expect(guard().check('POST', `${G}/sites/S/lists/PL/items`, { fields: {} })).rejects.toBeInstanceOf(TestGuardError);
    await expect(guard().check('PATCH', `${G}/sites/S/lists/PL/items/3/fields`, {})).rejects.toBeInstanceOf(TestGuardError);
    await expect(guard().check('DELETE', `${G}/sites/S/lists/PL/items/3`)).rejects.toBeInstanceOf(TestGuardError);
  });
  it('운영 파일 삭제(DELETE items/PROD)는 막는다', async () => {
    await expect(guard().check('DELETE', `${G}/drives/D/items/PROD`)).rejects.toBeInstanceOf(TestGuardError);
  });
  it('sendMail·$batch·알 수 없는 쓰기는 기본 차단', async () => {
    await expect(guard().check('POST', `${G}/me/sendMail`, {})).rejects.toBeInstanceOf(TestGuardError);
    await expect(guard().check('POST', `${G}/$batch`, {})).rejects.toBeInstanceOf(TestGuardError);
  });
  it('(테스트) 표시가 파일 이름에만 있는 운영 경로는 막는다(폴더 이름이 (테스트)로 끝날 때만 통과, I3)', async () => {
    await expect(guard().check('PUT', `${G}/drives/D/root:/17.%20학생보고서/보고서(테스트).xlsx:/content`)).rejects.toBeInstanceOf(TestGuardError);
    // 폴더 이름 가운데에 있는 표시도 인정하지 않는다
    await expect(guard().check('PUT', `${G}/drives/D/root:/${encodeURIComponent('(테스트)용 운영')}/a.xlsx:/content`)).rejects.toBeInstanceOf(TestGuardError);
    // 운영 폴더 안 '(테스트)' 이름의 파일을 새로 만드는 POST children(폴더 아님)도 막는다
    await expect(guard().check('POST', `${G}/drives/D/items/PROD/children`, { name: '보고서(테스트).xlsx', file: {} })).rejects.toBeInstanceOf(TestGuardError);
    // 운영 폴더 안 파일 이름에만 (테스트)가 있는 항목(id)도 막는다
    const g2 = new TestGuard(async <T,>(p: string): Promise<T> => {
      if (p.indexOf('/me/drive') === 0) return { id: 'MYDRIVE' } as unknown as T;
      if (p.indexOf('/drives/D/items/F1') === 0) return { name: '당번표(테스트).xlsx', file: {}, parentReference: { path: '/drives/D/root:/00. DJ' } } as unknown as T;
      throw status(404, 'nf');
    });
    await expect(g2.check('PATCH', `${G}/drives/D/items/F1/workbook/worksheets('a')/range(address='A1')`, {})).rejects.toBeInstanceOf(TestGuardError);
    // SharePoint 권한: 파일 이름에만 표시가 있으면 막는다
    const spGet = async <T,>(): Promise<T> => ({ FileRef: '/sites/x/Shared Documents/시험/감독표(테스트).xlsx' }) as unknown as T;
    await expect(guard().checkSp('POST', "web/lists(guid'L')/items(3)/breakroleinheritance(copyRoleAssignments=true)", spGet)).rejects.toBeInstanceOf(TestGuardError);
  });
  it('실제로 쓰는 테스트 폴더·목록·채널은 계속 통과한다(17. 학생보고서(테스트), 00. 앱 설정(테스트), 예약 알림(테스트), 기능별 파일)', async () => {
    const g3 = new TestGuard(async <T,>(p: string): Promise<T> => {
      if (p.indexOf('/me/drive') === 0) return { id: 'MYDRIVE' } as unknown as T;
      // 설정 폴더 자신(폴더)
      if (p.indexOf('/drives/D/items/SET') === 0) return { name: '00. 앱 설정(테스트)', folder: {}, parentReference: { path: '/drives/D/root:/공유' } } as unknown as T;
      // 설정 폴더 안 당번표·특별실·투표 파일
      if (p.indexOf('/drives/D/items/DUTY') === 0) return { name: '1학년 당번표.xlsx', file: {}, parentReference: { path: '/drives/D/root:/%EA%B3%B5%EC%9C%A0/00.%20%EC%95%B1%20%EC%84%A4%EC%A0%95(%ED%85%8C%EC%8A%A4%ED%8A%B8)' } } as unknown as T;
      // 보고서 폴더 안 학년도·반 폴더
      if (p.indexOf('/drives/D/items/CLS') === 0) return { name: '1학년 4반', folder: {}, parentReference: { path: '/drives/D/root:/17. 학생보고서(테스트)/2026학년도' } } as unknown as T;
      if (p.indexOf('/sites/S/lists/RL') === 0) return { displayName: '예약 알림(테스트)' } as unknown as T;
      if (p.indexOf('/teams/T/channels/TC') === 0) return { displayName: '학적변동(테스트)' } as unknown as T;
      throw status(404, 'nf');
    });
    const pass = async (m: string, u: string, b?: unknown): Promise<void> => expect((await g3.check(m, `${G}${u}`, b)).kind).toBe('pass');
    await pass('PUT', `/drives/D/root:/${encodeURIComponent('17. 학생보고서(테스트)')}/2026학년도/1학년%204반/a.hwp:/content`, new ArrayBuffer(1));
    await pass('POST', `/drives/D/root:/${encodeURIComponent('17. 학생보고서(테스트)')}/big.zip:/createUploadSession`, {});
    await pass('PUT', `/drives/D/items/SET:/${encodeURIComponent('편의 기능 설정.json')}:/content`, new ArrayBuffer(1));
    await pass('PUT', `/drives/D/items/SET:/${encodeURIComponent('특별실 예약/2026-12-07.json')}:/content`, new ArrayBuffer(1));
    await pass('DELETE', '/drives/D/items/SET');
    await pass('PATCH', `/drives/D/items/DUTY/workbook/worksheets('a')/range(address='A1')`, {});
    await pass('POST', '/drives/D/items/DUTY/workbook/tables/t/rows/add', {});
    await pass('POST', '/drives/D/items/CLS/children', { name: '활동', folder: {} });
    await pass('POST', '/drives/D/root/children', { name: '17. 학생보고서(테스트)', folder: {} });
    await pass('POST', '/sites/S/lists/RL/items', { fields: {} });
    await pass('POST', '/teams/T/channels/TC/messages', { body: { content: 'x' } });
    const spGet = async <T,>(): Promise<T> => ({ FileRef: '/sites/x/Shared Documents/17. 학생보고서(테스트)/시험/감독표.xlsx' }) as unknown as T;
    await expect(g3.checkSp('POST', "web/lists(guid'L')/items(3)/breakroleinheritance(copyRoleAssignments=true)", spGet)).resolves.toBeUndefined();
  });
  it('테스트 환경에서 다른 채팅의 읽음 표시는 하지 않고 조용히 성공 처리한다(나와의 채팅만 그대로, I12b)', async () => {
    const r = await guard().check('POST', `${G}/chats/19:abc@thread.v2/markChatReadForUser`, { user: { id: 'u' } });
    expect(r.kind).toBe('fake');
    const r2 = await guard().check('POST', `${G}/users/u/chats/19:abc/markChatReadForUser`, {});
    expect(r2.kind).toBe('fake');
    const self = await guard().check('POST', `${G}/chats/48:notes/markChatReadForUser`, {});
    expect(self.kind).toBe('pass');
  });
  it('경로 거슬러 오르기(../)로 운영 폴더에 쓰는 요청은 막는다', async () => {
    const url = `${G}/drives/D/root:/${encodeURIComponent('(테스트)')}/../${encodeURIComponent('17. 학생보고서')}/a.xlsx:/content`;
    await expect(guard().check('PUT', url)).rejects.toBeInstanceOf(TestGuardError);
  });
  it('다른 선생님 일정(users/{타인}/events)에 쓰는 요청은 막고, 내 일정(users/{나})은 통과', async () => {
    await expect(guard().check('POST', `${G}/users/other@school.kr/events`, { subject: 's' })).rejects.toBeInstanceOf(TestGuardError);
    const mine = new TestGuard(async <T,>(p: string): Promise<T> => {
      if (p.indexOf('/me?') === 0) return { id: 'ME1', mail: 'Me@school.kr', userPrincipalName: 'me@school.kr' } as unknown as T;
      throw status(404, 'nf');
    });
    expect((await mine.check('POST', `${G}/users/me@school.kr/events`, { subject: 's' })).kind).toBe('pass');
    await expect(mine.check('POST', `${G}/users/other@school.kr/events`, { subject: 's' })).rejects.toBeInstanceOf(TestGuardError);
  });
  it('운영 환경에서는 막지 않는다(env 기본값 production)', () => {
    expect(isTestEnv()).toBe(false);
    setAppEnv('test');
    expect(isTestEnv()).toBe(true);
    setAppEnv('production');
  });
  it('parentReference.path가 없는 항목은 parentReference.id로 올라가며 (테스트) 폴더 안인지 본다(2회차 I8)', async () => {
    const g4 = new TestGuard(async <T,>(p: string): Promise<T> => {
      if (p.indexOf('/me/drive') === 0) return { id: 'MYDRIVE' } as unknown as T;
      // 경로 없이 부모 id만 오는 파일 → 부모 → (테스트) 폴더
      if (p.indexOf('/drives/D/items/NP1?') === 0) return { name: 'a.xlsx', file: {}, parentReference: { id: 'SUB' } } as unknown as T;
      if (p.indexOf('/drives/D/items/SUB?') === 0) return { name: '2026학년도', folder: {}, parentReference: { id: 'TF' } } as unknown as T;
      if (p.indexOf('/drives/D/items/TF?') === 0) return { name: '17. 학생보고서(테스트)', folder: {}, parentReference: { id: 'ROOT' } } as unknown as T;
      // 운영 폴더 안 파일(경로 없음): 위로 올라가도 표시 없음
      if (p.indexOf('/drives/D/items/NP2?') === 0) return { name: 'b(테스트).xlsx', file: {}, parentReference: { id: 'OPS' } } as unknown as T;
      if (p.indexOf('/drives/D/items/OPS?') === 0) return { name: '00. DJ', folder: {}, parentReference: { id: 'ROOT' } } as unknown as T;
      if (p.indexOf('/drives/D/items/ROOT?') === 0) return { name: 'root', folder: {} } as unknown as T;
      throw status(404, 'nf');
    });
    expect((await g4.check('PATCH', `${G}/drives/D/items/NP1/workbook/worksheets('a')/range(address='A1')`, {})).kind).toBe('pass');
    await expect(g4.check('PATCH', `${G}/drives/D/items/NP2/workbook/worksheets('a')/range(address='A1')`, {})).rejects.toBeInstanceOf(TestGuardError);
  });
  it('이동·복사는 도착 폴더도 (테스트) 폴더 안이어야 통과한다(2회차 I9)', async () => {
    const g5 = new TestGuard(async <T,>(p: string): Promise<T> => {
      if (p.indexOf('/me/drive') === 0) return { id: 'MYDRIVE' } as unknown as T;
      if (p.indexOf('/drives/D/items/INT?') === 0) return { name: 'a.json', file: {}, parentReference: { path: '/drives/D/root:/00. 앱 설정(테스트)' } } as unknown as T;
      if (p.indexOf('/drives/D/items/TDEST?') === 0) return { name: '보관(테스트)', folder: {}, parentReference: { path: '/drives/D/root:/공유' } } as unknown as T;
      if (p.indexOf('/drives/D/items/PDEST?') === 0) return { name: '00. DJ', folder: {}, parentReference: { path: '/drives/D/root:' } } as unknown as T;
      throw status(404, 'nf');
    });
    // (테스트) 폴더 안 파일을 운영 폴더로 옮기기는 막는다
    await expect(g5.check('PATCH', `${G}/drives/D/items/INT`, { parentReference: { id: 'PDEST' } })).rejects.toBeInstanceOf(TestGuardError);
    // 경로로 적은 운영 도착 폴더도 막는다
    await expect(g5.check('PATCH', `${G}/drives/D/items/INT`, { parentReference: { path: '/drives/D/root:/00. DJ' } })).rejects.toBeInstanceOf(TestGuardError);
    // 운영 폴더로 복사도 막는다
    await expect(g5.check('POST', `${G}/drives/D/items/INT/copy`, { parentReference: { driveId: 'D', id: 'PDEST' } })).rejects.toBeInstanceOf(TestGuardError);
    // 내 OneDrive 파일을 공유 문서 운영 폴더로 옮기기도 막는다
    await expect(g5.check('PATCH', `${G}/me/drive/items/X`, { parentReference: { driveId: 'D', id: 'PDEST' } })).rejects.toBeInstanceOf(TestGuardError);
    // (테스트) 폴더로 옮기기·이름만 바꾸기는 통과
    expect((await g5.check('PATCH', `${G}/drives/D/items/INT`, { parentReference: { id: 'TDEST' } })).kind).toBe('pass');
    expect((await g5.check('PATCH', `${G}/drives/D/items/INT`, { name: 'b.json' })).kind).toBe('pass');
  });
});

describe('admin 회귀: testGuard 상위 폴더 조회 캐시·확인 못 함 문구(3회차 I)', () => {
  const G = 'https://graph.microsoft.com/v1.0';
  const PATCH_URL = (id: string): string => `${G}/drives/D/items/${id}/workbook/worksheets('a')/range(address='A1')`;
  const make = (items: { [id: string]: unknown }, calls: string[]): TestGuard =>
    new TestGuard(async <T,>(p: string): Promise<T> => {
      calls.push(p);
      if (p.indexOf('/me/drive') === 0) return { id: 'MYDRIVE' } as unknown as T;
      const m = p.match(/^\/drives\/D\/items\/([^?]+)\?/);
      if (m && items[m[1]] === 403) throw status(403, 'denied');
      if (m && items[m[1]]) return items[m[1]] as T;
      throw status(404, 'nf');
    });
  const reads = (calls: string[]): number => calls.filter((c) => c.indexOf('/drives/') === 0).length;
  it('상위 폴더를 읽지 못하면(403) "확인하지 못해 막았습니다"로 막고, 같은 항목은 다시 묻지 않는다', async () => {
    const calls: string[] = [];
    const g = make({ F: { name: 'a.xlsx', file: {}, parentReference: { id: 'P' } }, P: 403 }, calls);
    const e1 = await g.check('PATCH', PATCH_URL('F'), {}).catch((e) => e);
    expect(e1).toBeInstanceOf(TestGuardError);
    expect((e1 as TestGuardError).unknown).toBe(true);
    expect((e1 as Error).message).toContain('테스트 폴더인지 확인하지 못해 막았습니다');
    const n = reads(calls);
    const e2 = await g.check('PATCH', PATCH_URL('F'), {}).catch((e) => e);
    expect((e2 as TestGuardError).unknown).toBe(true);
    expect(reads(calls)).toBe(n);
  });
  it('항목 자신을 읽지 못해도 확인 못 함으로 막고 캐시한다', async () => {
    const calls: string[] = [];
    const g = make({}, calls);
    const e = await g.check('PATCH', PATCH_URL('GONE'), {}).catch((x) => x);
    expect((e as TestGuardError).unknown).toBe(true);
    const n = reads(calls);
    await g.check('PATCH', PATCH_URL('GONE'), {}).catch(() => undefined);
    expect(reads(calls)).toBe(n);
  });
  it('4회차: 일시 오류(429)로 상위 폴더를 못 읽으면 이번만 막고, 다음에는 다시 확인해 통과한다', async () => {
    const calls: string[] = [];
    let fail = true;
    const items: { [id: string]: unknown } = { F: { name: 'a.xlsx', file: {}, parentReference: { id: 'P' } }, P: { name: '17. 학생보고서(테스트)', folder: {}, parentReference: { id: 'ROOT' } } };
    const g = new TestGuard(async <T,>(p: string): Promise<T> => {
      calls.push(p);
      if (p.indexOf('/me/drive') === 0) return { id: 'MYDRIVE' } as unknown as T;
      const m = p.match(/^\/drives\/D\/items\/([^?]+)\?/);
      if (m && m[1] === 'P' && fail) throw status(429, 'busy');
      if (m && items[m[1]]) return items[m[1]] as T;
      throw status(404, 'nf');
    });
    const e1 = await g.check('PATCH', PATCH_URL('F'), {}).catch((e) => e);
    expect((e1 as TestGuardError).unknown).toBe(true);
    fail = false;
    const r = await g.check('PATCH', PATCH_URL('F'), {});
    expect(r.kind).toBe('pass');
  });
  it('운영 폴더로 확인된 경우는 기존 "운영 자료" 문구(구분)', async () => {
    const calls: string[] = [];
    const g = make({ F: { name: 'a.xlsx', file: {}, parentReference: { id: 'OPS' } }, OPS: { name: '00. DJ', folder: {}, parentReference: { id: 'ROOT' } }, ROOT: { name: 'root', folder: {} } }, calls);
    const e = await g.check('PATCH', PATCH_URL('F'), {}).catch((x) => x);
    expect((e as TestGuardError).unknown).toBe(false);
    expect((e as Error).message).toContain('운영 자료');
  });
  it('31단계 넘게 깊으면 확인 못 함으로 막는다', async () => {
    const items: { [id: string]: unknown } = { F: { name: 'a.xlsx', file: {}, parentReference: { id: 'L0' } } };
    for (let i = 0; i < 40; i++) items[`L${i}`] = { name: `층${i}`, folder: {}, parentReference: { id: `L${i + 1}` } };
    const calls: string[] = [];
    const e = await make(items, calls).check('PATCH', PATCH_URL('F'), {}).catch((x) => x);
    expect((e as TestGuardError).unknown).toBe(true);
    expect(reads(calls)).toBeLessThanOrEqual(31);
  });
  it('폴더가 돌고 돌면(순환) 확인 못 함으로 막는다', async () => {
    const calls: string[] = [];
    const g = make({ F: { name: 'a.xlsx', file: {}, parentReference: { id: 'A' } }, A: { name: 'A', folder: {}, parentReference: { id: 'B' } }, B: { name: 'B', folder: {}, parentReference: { id: 'A' } } }, calls);
    const e = await g.check('PATCH', PATCH_URL('F'), {}).catch((x) => x);
    expect((e as TestGuardError).unknown).toBe(true);
    expect(reads(calls)).toBeLessThanOrEqual(4);
  });
  it('같은 폴더 아래 다른 파일은 올라가며 본 폴더 결과를 다시 쓴다(id별 캐시)', async () => {
    const calls: string[] = [];
    const g = make(
      {
        F1: { name: 'a.xlsx', file: {}, parentReference: { id: 'SUB' } },
        F2: { name: 'b.xlsx', file: {}, parentReference: { id: 'SUB' } },
        SUB: { name: '2026학년도', folder: {}, parentReference: { id: 'TF' } },
        TF: { name: '17. 학생보고서(테스트)', folder: {}, parentReference: { id: 'ROOT' } }
      },
      calls
    );
    expect((await g.check('PATCH', PATCH_URL('F1'), {})).kind).toBe('pass');
    const n = reads(calls);
    expect((await g.check('PATCH', PATCH_URL('F2'), {})).kind).toBe('pass');
    // F2 자신만 읽고, SUB·TF는 다시 읽지 않는다
    expect(reads(calls)).toBe(n + 1);
  });
  it('목록 이름을 읽지 못하면 확인 못 함 문구로 막는다', async () => {
    const calls: string[] = [];
    const e = await make({}, calls).check('POST', `${G}/sites/S/lists/X/items`, { fields: {} }).catch((x) => x);
    expect((e as TestGuardError).unknown).toBe(true);
  });
});

describe('공용: 확인창(Confirm) 줄바꿈·닫는 단추(D1)', () => {
  const src = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/Confirm.tsx'), 'utf8');
  it('본문은 줄바꿈을 보여 주고(pre-line) • 줄은 글머리로 내어쓴다', () => {
    expect(src).toContain("whiteSpace: 'pre-line'");
    expect(src).toMatch(/\[•·\]/);
    // Fluent subText(white-space: normal)에 문구를 넣지 않는다
    expect(src).not.toMatch(/subText:\s*state/);
  });
  it('useConfirm()[0](message, okText?, opts?: { cancelText? }) 꼴이고 닫는 단추 이름을 바꿀 수 있다(기존 호출 호환)', () => {
    expect(src).toMatch(/\(message: string, okText\?: string, opts\?: IConfirmOptions\) => Promise<boolean>/);
    expect(src).toMatch(/cancelText\?: string/);
    expect(src).toContain("opts?.cancelText || '취소'");
  });
});

describe('admin 회귀: 버전·기타', () => {
  it('앱 버전이 package.json과 같다', () => {
    const pkg = require('../../../../package.json') as { version: string };
    expect(APP_VERSION).toBe(pkg.version);
  });
});

describe('admin 회귀: 2회차 화면 문구(C7·I2·C6·C14)', () => {
  const comp = (f: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components', f), 'utf8');
  it('처음 화면: 이름만 적힌 관리자 항목과 내 이름이 같으면 한 줄 안내, 관리자 줄은 실제 권한 있는 관리자', () => {
    const home = comp('ReportSorter.tsx');
    expect(home).toContain('nameOnlyAdminMatch(props.config, data)');
    expect(home).toContain('관리자 목록에 이름만 적혀 있어 관리 권한을 확인하지 못했습니다. 다른 관리자에게 이메일로 다시 지정해 달라고 해 주세요.');
    expect(home).toContain('effectiveAdmins(props.config, data.settings)');
  });
  it('관리자 바꾸기: 저장 뒤 실제 권한으로 자기 제외 경고, 이름만 항목은 "적용되지 않습니다"', () => {
    const mp = comp('ManagerPicker.tsx');
    expect(mp).toContain('isAdmin(config, { me: data.me, settings: props.apply(data.settings, list) })');
    expect(mp).toContain('이메일이 없어 관리자로 적용되지 않습니다');
    expect(mp).not.toContain('같은 이름 선생님이 없을 때만');
  });
  it('C14 README의 testGuard 설명은 "(테스트)로 끝나는 폴더 안"', () => {
    const readme = fs.readFileSync(path.join(__dirname, '../../../../README.md'), 'utf8');
    expect(readme).toContain('폴더 이름이 `(테스트)`로 끝나는 폴더 안');
    expect(readme).not.toContain('경로·이름에 `(테스트)`가 있는 곳');
  });
});

describe('admin 회귀: 3회차 관리 화면(D3·D 이메일 없음 칩)', () => {
  const comp = (f: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components', f), 'utf8');
  it('D3 역할 표는 휴대폰에서 줄마다 카드(머리줄 숨김, 칸을 세로로 쌓음)', () => {
    const av = comp('AdminView.tsx');
    expect(av).toContain('${styles.table} ${styles.adminRoleTable}');
    expect(av).toContain('className={styles.adminRoleAct}');
    const scss = comp('ReportSorter.module.scss');
    const block = scss.slice(scss.indexOf('.table.adminRoleTable {'));
    expect(block).toMatch(/@media \(max-width: 600px\)[\s\S]*thead \{ display: none; \}[\s\S]*tr \{ display: block;[\s\S]*td \{ display: block;/);
  });
  it('관리자 줄·관리자 바꾸기 창의 이메일 없는 칩은 경고색 테두리 + "⚠ 이메일 없음"', () => {
    const av = comp('AdminView.tsx');
    expect(av).toContain("r.key === 'admins' && noEmailPeople([p]).length > 0");
    expect(av).toContain('⚠ 이메일 없음');
    const pp = comp('PersonPicker.tsx');
    expect(pp).toContain('⚠ 이메일 없음');
    expect(pp).toContain('styles.roleTagBare');
    expect(comp('ManagerPicker.tsx')).toContain('flagNoEmail={adminRole}');
    const scss = comp('ReportSorter.module.scss');
    expect(scss).toMatch(/\.roleTagBare \{ border: 1px dashed var\(--rs-warn\)/);
  });
  it('담당자 바꾸기 창: 경고 뒤 단추는 "그래도 저장", 오류는 friendlyError(영어 원문 안 보임)', () => {
    const pp = comp('PersonPicker.tsx');
    expect(pp).toContain("warning ? '그래도 저장' : '저장'");
    expect(pp).not.toContain('(e as Error).message');
    expect(pp).toContain('friendlyError(e)');
  });
});
