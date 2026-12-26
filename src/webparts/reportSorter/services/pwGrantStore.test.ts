/**
 * 학생 비밀번호 변경 권한 저장·예약 시험. 가짜 드라이브·가짜 Azure만 쓰고 아무 데도 요청하지 않는다. 이름·계정은 지어낸 값.
 */
import { TextDecoder as TD, TextEncoder as TE } from 'util';
import { setAppEnv } from './env';
import { Graph, GraphError } from './graph';
import { IRunnerConfig, IRunnerDeps } from './exoRunner';
import { TASK_FILE } from './graphRunner';
import * as gate from './pwGrant';
import { IPwGrant, PW_GRANT_FILE, PW_NOTICE_FILE, secOf } from './pwGrant';
import { GONE, ILastRun, IPwCtx, MOVED, OWNER_FIRST, PW_DAILY, PW_RESULT_FILE, SEEN_CHANGED, TAMPERED, endGrant, endSched, giveGrant, givenState, lastRun, loadGrantFile, loadMyGrants, pwFailText, resync, startSched } from './pwGrantStore';
import { IAppData } from './config';
import { AU_WANT_PATH, syncAuWant } from './auWant';
import { IClassWant, ROLES } from './classPassword';
import { PW_RUNBOOK_NAME, PW_RUNBOOK_VERSION } from './pwGrantRunbook';

const g0 = globalThis as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = TE;
if (!g0.TextDecoder) g0.TextDecoder = TD;

const NOW = secOf('2026-12-25', '14:00')!;
const G = (o: Partial<IPwGrant> = {}): IPwGrant => ({
  id: 'abcdef1234',
  teachers: [{ name: '한여름', email: 'tch1@school.kr' }],
  classes: ['1-1'],
  from: secOf('2026-12-28', '08:00')!,
  until: secOf('2026-12-29')!,
  by: '관리',
  byMail: 'adm@school.kr',
  at: 'x',
  ...o
});
const ROSTER = [
  { grade: 1, cls: 1, email: '26_10101@school.kr' },
  { grade: 1, cls: 2, email: '26_10201@school.kr' }
];

/** 가짜 드라이브(마지막으로 고친 분까지) */
class Drive {
  public files: { [p: string]: { id: string; eTag: string; value: unknown; by: string } } = {};
  public me = 'adm@school.kr';
  public calls: string[] = [];
  public failWrite = false;
  private n = 0;
  public put(p: string, value: unknown, by: string = this.me): { id: string; eTag: string } {
    const old = this.files[p];
    this.files[p] = { id: old ? old.id : `i${++this.n}`, eTag: `e${++this.n}`, value: JSON.parse(JSON.stringify(value)), by };
    return this.files[p];
  }
  public graph(): Graph {
    const parse = (d: ArrayBuffer): unknown => JSON.parse(new TD().decode(new Uint8Array(d)));
    const byId = (id: string): string => Object.keys(this.files).filter((k) => this.files[k].id === id)[0];
    return {
      getItemByPath: async (_d: string, p: string) => this.files[p],
      download: async (_d: string, p: string) => {
        if (!this.files[p]) throw new GraphError(404, 'x', '없음');
        return this.files[p].value;
      },
      call: async (m: string, u: string) => {
        this.calls.push(`${m} ${u}`);
        const c = /items\/(i\d+)\/content/.exec(u);
        if (c) return this.files[byId(c[1])].value;
        const meta = /root:\/([^:]+):\?\$select=lastModifiedBy/.exec(u);
        if (!meta) throw new Error(`모르는 호출 ${u}`);
        const f = this.files[decodeURIComponent(meta[1])];
        if (!f) throw new GraphError(404, 'x', '없음');
        return { lastModifiedBy: { user: { email: f.by } } };
      },
      replaceContent: async (_d: string, id: string, d: ArrayBuffer, tag?: string) => {
        if (this.failWrite) throw new GraphError(503, 'x', '서버 오류');
        if (tag && this.files[byId(id)].eTag !== tag) throw new GraphError(412, 'x', '충돌');
        return this.put(byId(id), parse(d));
      },
      upload: async (_d: string, p: string, d: ArrayBuffer) => {
        if (this.failWrite) throw new GraphError(503, 'x', '서버 오류');
        return this.put(p, parse(d));
      }
    } as unknown as Graph;
  }
}

/** 가짜 Azure Automation */
class Azure {
  public log: string[] = [];
  public schedules: { [n: string]: { startTime: string; frequency: string; timeZone: string } } = {};
  public links: { name: string; id: string }[] = [];
  public version = 0;
  public published = 0;
  public failOn: { [k: string]: number } = {};
  public seoulOk = true;
  public out: unknown = undefined;
  /** 구독 소유자가 올린 실행 프로그램의 설명·상태(실행 권한만 있는 분도 읽음) */
  public meta: { description: string; state: string } | undefined;
  /** 실행기를 기다리는 동안 다른 관리자가 하는 일 */
  public during: (() => Promise<void>) | undefined;
  public status = 'Completed';
  private uploaded = 0;
  public deps(): IRunnerDeps {
    return {
      sleep: async () => undefined,
      call: async <T>(m: string, u: string, b?: unknown): Promise<T> => {
        const p = u.replace(/^.*automationAccounts\/[^/]+\//, '').replace(/\?.*$/, '');
        this.log.push(`${m} ${p}`);
        const bad = Object.keys(this.failOn).filter((k) => `${m} ${p}`.indexOf(k) === 0)[0];
        if (bad) throw new GraphError(this.failOn[bad], 'x', 'AuthorizationFailed');
        const seg = p.split('/');
        const props = ((b as { properties?: unknown }) || {}).properties as { [k: string]: never };
        let r: unknown = {};
        if (m === 'GET' && p === 'schedules') r = { value: Object.keys(this.schedules).concat('rs-task-au').map((name) => ({ name })) };
        else if (m === 'GET' && p === 'jobSchedules') r = { value: this.links.map((l) => ({ properties: { jobScheduleId: l.id, schedule: { name: l.name }, runbook: { name: PW_RUNBOOK_NAME } } })) };
        else if (m === 'GET' && /content$/.test(p)) {
          if (!this.version) throw new GraphError(404, 'x', '없음');
          r = `RS_RUNBOOK_VERSION=${this.version}`;
        } else if (m === 'GET' && p === `runbooks/${PW_RUNBOOK_NAME}`) {
          if (!this.meta) throw new GraphError(404, 'x', '없음');
          r = { properties: this.meta };
        } else if (m === 'PUT' && /draft\/content$/.test(p)) this.uploaded = PW_RUNBOOK_VERSION;
        else if (m === 'POST' && /publish$/.test(p)) {
          this.version = this.uploaded;
          this.published++;
        } else if (m === 'PUT' && seg[0] === 'schedules') {
          if (!this.seoulOk && props.timeZone === 'Asia/Seoul') throw new GraphError(400, 'x', '시간대');
          this.schedules[seg[1]] = props as never;
        } else if (m === 'DELETE' && seg[0] === 'schedules') delete this.schedules[seg[1]];
        else if (m === 'PUT' && seg[0] === 'jobSchedules') {
          expect(props).toMatchObject({ runbook: { name: PW_RUNBOOK_NAME }, parameters: { Task: 'pwgrant', Scheduled: '1' } });
          this.links.push({ name: (props.schedule as { name: string }).name, id: seg[1] });
        } else if (m === 'PUT' && seg[0] === 'jobs') expect(props).toMatchObject({ runbook: { name: PW_RUNBOOK_NAME }, parameters: { Task: 'pwgrant' } });
        else if (m === 'GET' && /output$/.test(p)) r = `RS_GRAPH:${JSON.stringify(this.out)}`;
        else if (m === 'GET' && seg[0] === 'jobs') {
          const f = this.during;
          this.during = undefined;
          if (f) await f();
          r = { properties: { status: this.status } };
        }
        else if (!(m === 'PUT' && seg[0] === 'runbooks')) throw new Error(`모르는 Azure 호출 ${m} ${p}`);
        return r as T;
      }
    };
  }
}
const RC = { v: 1, subscriptionId: 's', resourceGroup: 'r', account: 'a', location: 'koreacentral', organization: 'o' } as IRunnerConfig;
const file = (d: Drive): { grants: IPwGrant[]; students: unknown } => d.files[`설정/${PW_GRANT_FILE}`].value as never;
let drive: Drive;
let az: Azure;
const ctx = (o: Partial<IPwCtx> = {}): IPwCtx => ({ graph: drive.graph(), loc: { driveId: 'd', path: '설정' }, admins: ['adm@school.kr'], deps: az.deps(), config: RC, ...o });
const given = (o: object = {}): unknown => ({ ok: true, trusted: true, dropped: [], failed: [], grants: [{ id: 'abcdef1234', state: 'given', students: 1, missing: 0, refused: 0, given: ['tch1@school.kr'], failed: [], ...o }] });

beforeEach(() => {
  drive = new Drive();
  az = new Azure();
  drive.put(`설정/${TASK_FILE}`, { v: 1 });
});
afterEach(() => {
  setAppEnv('production');
  jest.restoreAllMocks();
});

describe('닫아 두었을 때(스위치를 끔)', () => {
  beforeEach(() => {
    jest.spyOn(gate, 'pwGrantOpen').mockReturnValue(false);
  });
  it('주기·거두기·맞추기·탭 읽기가 모두 아무 일도 하지 않음', async () => {
    await expect(giveGrant(ctx(), G(), '관리', ROSTER, false, NOW)).rejects.toThrow('아직 열리지 않은');
    await expect(endGrant(ctx(), G(), '관리', ROSTER, NOW)).rejects.toThrow('아직 열리지 않은');
    await expect(resync(ctx(), '관리', ROSTER, NOW)).rejects.toThrow('아직 열리지 않은');
    drive.put(`설정/${PW_NOTICE_FILE}`, { v: 1, grants: [{ id: 'a', emails: ['tch1@school.kr'], classes: ['1-1'], from: 1, until: 9e9 }] });
    expect(await loadMyGrants(drive.graph(), { driveId: 'd', path: '설정' }, { mail: 'tch1@school.kr' }, NOW)).toEqual([]);
    expect([az.log, Object.keys(drive.files).length]).toEqual([[], 2]);
  });
});

describe('테스트 주소', () => {
  beforeEach(() => setAppEnv('test'));
  it('Azure를 한 번도 부르지 않고 파일만 쓴다. 받은 분은 시작 시각부터 탭이 보임', async () => {
    const r = await giveGrant(ctx(), G(), '관리', ROSTER, false, NOW);
    expect([r.ok, r.saved, r.text]).toEqual([true, true, expect.stringContaining('실제 M365 권한은 주지 않았')]);
    expect(file(drive).students).toEqual({ '1-1': ['26_10101@school.kr'] });
    const me = { mail: 'TCH1@school.kr' };
    const loc = { driveId: 'd', path: '설정' };
    expect(await loadMyGrants(drive.graph(), loc, me, NOW)).toEqual([]);
    expect((await loadMyGrants(drive.graph(), loc, me, G().from)).length).toBe(1);
    expect(await loadMyGrants(drive.graph(), loc, { mail: 'tch2@school.kr' }, G().from)).toEqual([]);
    await endGrant(ctx(), G(), '관리', ROSTER, NOW + 60);
    expect(await loadMyGrants(drive.graph(), loc, me, G().from)).toEqual([]);
    await resync(ctx(), '관리', ROSTER, NOW + 90);
    expect(az.log).toEqual([]);
  });
  it('학생 계정은 안내 파일에 이름이 있어도 탭이 보이지 않음', async () => {
    drive.put(`설정/${PW_NOTICE_FILE}`, { v: 1, grants: [{ id: 'a', emails: ['26_10101@school.kr'], classes: ['1-1'], from: 1, until: 9e9 }] }, '26_10101@school.kr');
    expect(await loadMyGrants(drive.graph(), { driveId: 'd', path: '설정' }, { userPrincipalName: '26_10101@school.kr' }, NOW)).toEqual([]);
  });
  it('관리자가 아닌 분이 고친 목록이면 살펴보기 전에는 저장하지 않음', async () => {
    drive.put(`설정/${PW_GRANT_FILE}`, { v: 1, grants: [G({ id: 'sneaky1', teachers: [{ name: '몰래', email: 'tch2@school.kr' }] })], students: {} }, 'tch2@school.kr');
    await expect(giveGrant(ctx(), G(), '관리', ROSTER, false, NOW)).rejects.toThrow(TAMPERED);
    await expect(endGrant(ctx(), G(), '관리', ROSTER, NOW)).rejects.toThrow(TAMPERED);
    await expect(resync(ctx(), '관리', ROSTER, NOW)).rejects.toThrow(TAMPERED);
    expect(drive.files[`설정/${PW_GRANT_FILE}`].by).toBe('tch2@school.kr');
    expect((await giveGrant(ctx({ checked: true }), G(), '관리', ROSTER, false, NOW)).ok).toBe(true);
  });
  it('그사이 다른 관리자가 거둔 권한은 기간 바꾸기로 되살아나지 않음', async () => {
    await giveGrant(ctx(), G(), '관리', ROSTER, false, NOW);
    await endGrant(ctx(), G(), '다른 관리', ROSTER, NOW + 60);
    await expect(giveGrant(ctx(), G({ until: G().until + 86400 }), '관리', ROSTER, true, NOW + 90)).rejects.toThrow(GONE);
    expect(file(drive).grants[0].ended).toBe(NOW + 60);
  });
  it('거둘 때 그사이 바뀐 기간·선생님을 옛 값으로 되돌리지 않음', async () => {
    await giveGrant(ctx(), G(), '관리', ROSTER, false, NOW);
    await giveGrant(ctx(), G({ why: '바뀐 이유' }), '관리', ROSTER, true, NOW);
    await endGrant(ctx(), G(), '관리', ROSTER, NOW + 60);
    expect(file(drive).grants[0]).toMatchObject({ why: '바뀐 이유', ended: NOW + 60, endedBy: '관리' });
  });
});

describe('운영(가짜 Azure)', () => {
  it('운영에 열려 있음', () => expect(gate.pwGrantOpen()).toBe(true));
  it('예약: 실행 프로그램을 올리고 날마다·시작·끝 예약을 만든 뒤 저장·실행', async () => {
    az.out = given({ state: 'waiting', given: [] });
    const r = await giveGrant(ctx(), G(), '관리', ROSTER, false, NOW);
    expect([r.ok, r.saved, r.text]).toEqual([true, true, expect.stringContaining('예약했습니다')]);
    expect(az.published).toBe(1);
    expect(az.schedules).toMatchObject({
      [PW_DAILY]: { frequency: 'Day', startTime: '2026-12-26T00:20:00+09:00', timeZone: 'Asia/Seoul' },
      [startSched(G())]: { frequency: 'OneTime', startTime: '2026-12-28T08:00:00+09:00' },
      [endSched(G())]: { frequency: 'OneTime', startTime: '2026-12-29T00:00:00+09:00' }
    });
    expect(az.links.map((l) => l.name).sort()).toEqual(Object.keys(az.schedules).sort());
    // 끝 예약이 저장·실행보다 먼저
    const at = (x: string): number => az.log.findIndex((l) => l.indexOf(x) === 0);
    expect(at(`PUT schedules/${endSched(G())}`)).toBeLessThan(at('PUT jobs/'));
  });
  it('끝 예약을 못 만들면 아무것도 저장하지 않고 실행하지도 않음', async () => {
    az.version = PW_RUNBOOK_VERSION;
    az.failOn = { 'PUT schedules/rs-pw-abcdef1234-end': 403 };
    const r = await giveGrant(ctx(), G(), '관리', ROSTER, false, NOW);
    expect([r.ok, r.saved, r.text]).toEqual([false, undefined, expect.stringContaining('아무것도 바꾸지 않았습니다')]);
    expect(drive.files[`설정/${PW_GRANT_FILE}`]).toBeUndefined();
    expect(az.log.some((l) => l.indexOf('PUT jobs/') === 0)).toBe(false);
  });
  it('실행기가 준비되지 않았으면 저장하지 않고 할 일을 알림', async () => {
    delete drive.files[`설정/${TASK_FILE}`];
    const r = await giveGrant(ctx(), G(), '관리', ROSTER, false, NOW);
    expect([r.ok, r.saved, r.text]).toEqual([false, undefined, expect.stringContaining('실행기 자동 작업')]);
  });
  it('저장이 안 되면 만들어 둔 예약을 지움', async () => {
    az.version = PW_RUNBOOK_VERSION;
    drive.failWrite = true;
    await expect(giveGrant(ctx(), G(), '관리', ROSTER, false, NOW)).rejects.toMatchObject({ status: 503 });
    expect(Object.keys(az.schedules)).toEqual([PW_DAILY]);
  });
  it('예전 실행 프로그램(2)이 올라가 있으면 새것으로 바꿔 올린 뒤 실행(6회차 R6D-2)', async () => {
    az.version = PW_RUNBOOK_VERSION - 1;
    az.out = given();
    await giveGrant(ctx(), G(), '관리', ROSTER, false, NOW);
    expect(az.version).toBe(PW_RUNBOOK_VERSION);
    const at = (x: string): number => az.log.findIndex((l) => l.indexOf(x) === 0);
    expect(at(`PUT runbooks/${PW_RUNBOOK_NAME}/draft/content`)).toBeGreaterThanOrEqual(0);
    expect(at(`PUT runbooks/${PW_RUNBOOK_NAME}/draft/content`)).toBeLessThan(at('PUT jobs/'));
  });
  it('시간대 이름을 받지 않으면 다른 이름으로', async () => {
    az.seoulOk = false;
    az.out = given();
    await giveGrant(ctx(), G(), '관리', ROSTER, false, NOW);
    expect(az.schedules[endSched(G())].timeZone).toBe('Korea Standard Time');
  });
  it('바로 주기 → 기간 바꾸기(새 끝 예약, 옛 끝 예약 지움) → 거두기(예약 모두 지움)', async () => {
    az.out = given();
    const g = G({ from: NOW - 300, until: secOf('2026-12-26')! });
    const r = await giveGrant(ctx(), g, '관리', ROSTER, false, NOW);
    expect(r.text).toContain('1분께 권한을 줬습니다(학생 1명)');
    expect(Object.keys(az.schedules).sort()).toEqual([PW_DAILY, endSched(g)].sort());
    const g2 = { ...g, until: secOf('2026-12-27')! };
    await giveGrant(ctx(), g2, '관리', ROSTER, true, NOW);
    expect(Object.keys(az.schedules).sort()).toEqual([PW_DAILY, endSched(g2)].sort());
    az.out = { ok: true, trusted: true, dropped: ['abcdef1234'], failed: [], grants: [] };
    expect((await endGrant(ctx(), g2, '관리', ROSTER, NOW + 60)).ok).toBe(true);
    expect(Object.keys(az.schedules)).toEqual([PW_DAILY]);
    expect((await loadGrantFile(drive.graph(), { driveId: 'd', path: '설정' })).grants[0].endedBy).toBe('관리');
  });
  it('실행기가 권한을 못 주면 됐다고 하지 않음', async () => {
    const g = G({ from: NOW - 300, until: secOf('2026-12-26')! });
    az.out = { ...(given({ state: 'failed', given: [], failed: ['role: AadPremium license needed'] }) as object), ok: false };
    let r = await giveGrant(ctx(), g, '관리', ROSTER, false, NOW);
    expect([r.ok, r.saved, r.text]).toEqual([false, true, expect.stringContaining('라이선스')]);
    az.out = given({ state: 'waiting', given: [] });
    r = await giveGrant(ctx(), g, '관리', ROSTER, true, NOW);
    expect([r.ok, r.text]).toEqual([false, expect.stringContaining('시계')]);
    az.failOn = { 'PUT jobs/': 403 };
    r = await giveGrant(ctx(), g, '관리', ROSTER, true, NOW);
    expect([r.ok, r.text]).toEqual([false, expect.stringContaining('실행기를 돌리지 못했습니다')]);
  });
  it('거두기: 실행기를 못 돌리면 권한이 남았다고 분명히 말함', async () => {
    az.out = given();
    const g = G({ from: NOW - 300, until: secOf('2026-12-26')! });
    await giveGrant(ctx(), g, '관리', ROSTER, false, NOW);
    az.failOn = { 'PUT jobs/': 403 };
    let r = await endGrant(ctx(), g, '관리', ROSTER, NOW + 60);
    expect([r.ok, r.text]).toEqual([false, expect.stringContaining('아직 남아 있습니다')]);
    az.failOn = {};
    az.out = { ok: false, trusted: true, dropped: [], grants: [], failed: ['take away abcdef1234: unrole: 503'] };
    r = await resync(ctx(), '관리', ROSTER, NOW + 90);
    expect([r.ok, r.text]).toEqual([false, expect.stringContaining('거두지 못했습니다')]);
  });
  it('명단이 바뀌었으면 다시 맞추기가 학생을 새로 적음', async () => {
    az.out = given();
    await giveGrant(ctx(), G(), '관리', ROSTER, false, NOW);
    await resync(ctx(), '관리', ROSTER.concat([{ grade: 1, cls: 1, email: '26_10130@school.kr' }]), NOW);
    expect(file(drive).students).toEqual({ '1-1': ['26_10101@school.kr', '26_10130@school.kr'] });
  });
});

describe('PWG 1회차', () => {
  const PATH = `설정/${PW_GRANT_FILE}`;
  const A = G({ id: 'aaaaaa1111', classes: ['1-1'], from: NOW - 300, until: secOf('2026-12-26')! });
  const B = G({ id: 'bbbbbb2222', classes: ['1-1', '1-2'], teachers: [{ name: '윤겨울', email: 'tch2@school.kr' }], from: NOW - 300, until: secOf('2026-12-29')! });
  const S = { '1-1': ['26_10101@school.kr'], '1-2': ['26_10201@school.kr'] };
  beforeEach(() => {
    az.version = PW_RUNBOOK_VERSION;
    az.out = given();
  });
  it('PWG-1 명단을 못 읽은 날 한 권한을 거둬도 다른 선생님 권한의 학생은 그대로. 새로 주기는 막힘', async () => {
    drive.put(PATH, { v: 1, grants: [A, B], students: S });
    az.out = { ok: true, trusted: true, dropped: ['aaaaaa1111'], failed: [], grants: [] };
    expect((await endGrant(ctx(), A, '관리', [], NOW)).ok).toBe(true);
    expect(file(drive).students).toEqual(S);
    expect(file(drive).grants.filter((g) => g.id === A.id)[0].ended).toBe(NOW);
    // 거둔 권한의 반은 남기지 않음
    await endGrant(ctx(), B, '관리', [], NOW);
    expect(file(drive).students).toEqual({});
    const r = await giveGrant(ctx(), G(), '관리', [], false, NOW);
    expect([r.ok, r.saved, r.text]).toEqual([false, undefined, expect.stringContaining('학생 명단을 읽지 못')]);
  });
  it('PWG-1 관리자가 아닌 분이 고친 파일이면 적힌 학생을 그대로 옮기지 않음(덜 주는 쪽)', async () => {
    drive.put(PATH, { v: 1, grants: [A, B], students: { '1-1': ['26_30101@school.kr'] } }, 'tch2@school.kr');
    await endGrant(ctx({ checked: true }), A, '관리', [], NOW);
    expect(file(drive).students).toEqual({ '1-1': [], '1-2': [] });
  });
  it('PWG-2 옛 관리자가 쓴 목록: 살펴보고 다시 맞추면 지금 관리자 이름으로 새로 저장', async () => {
    drive.put(PATH, { v: 1, grants: [B], students: S }, 'old@school.kr');
    await expect(resync(ctx(), '관리', ROSTER, NOW)).rejects.toThrow(TAMPERED);
    expect(drive.files[PATH].by).toBe('old@school.kr');
    const r = await resync(ctx({ checked: true, seen: JSON.stringify([B]) }), '관리', ROSTER, NOW);
    expect([r.ok, drive.files[PATH].by, file(drive).grants, file(drive).students]).toEqual([true, 'adm@school.kr', [B], S]);
    // 이미 관리자가 쓴 목록이고 달라진 것이 없으면 다시 쓰지 않음
    const tag = drive.files[PATH].eTag;
    await resync(ctx(), '관리', ROSTER, NOW);
    expect(drive.files[PATH].eTag).toBe(tag);
  });
  it('PWG-2 살펴본 뒤 끼워 넣은 권한은 저장하지 않음', async () => {
    drive.put(PATH, { v: 1, grants: [B, G({ id: 'sneaky1' })], students: S }, 'tch2@school.kr');
    const x = ctx({ checked: true, seen: JSON.stringify([B]) });
    await expect(resync(x, '관리', ROSTER, NOW)).rejects.toThrow(SEEN_CHANGED);
    await expect(endGrant(x, B, '관리', ROSTER, NOW)).rejects.toThrow(SEEN_CHANGED);
    await expect(giveGrant(x, A, '관리', ROSTER, false, NOW)).rejects.toThrow(SEEN_CHANGED);
    expect(drive.files[PATH].by).toBe('tch2@school.kr');
  });
  it('PWG-3 실행 권한만 있는 관리자: 소유자가 올려 둔 버전이 맞으면 그대로 줌', async () => {
    az.failOn = { [`GET runbooks/${PW_RUNBOOK_NAME}/content`]: 403, [`PUT runbooks/`]: 403 };
    az.meta = { description: `report-sorter student password rights v${PW_RUNBOOK_VERSION}`, state: 'Published' };
    expect((await giveGrant(ctx(), { ...A, id: 'abcdef1234' }, '관리', ROSTER, false, NOW)).ok).toBe(true);
    expect((await resync(ctx(), '관리', ROSTER, NOW)).ok).toBe(true);
    expect(az.log.some((l) => l.indexOf('PUT runbooks/') === 0)).toBe(false);
  });
  it.each([
    ['옛 버전', { description: 'report-sorter student password rights v1', state: 'Published' }],
    ['올리다 만 것', { description: `report-sorter student password rights v${PW_RUNBOOK_VERSION}`, state: 'Edit' }],
    ['없음', undefined]
  ])('PWG-3 실행 프로그램이 %s이면 구독 소유자가 할 일을 알림', async (_n, meta) => {
    az.failOn = { [`GET runbooks/${PW_RUNBOOK_NAME}/content`]: 403, [`PUT runbooks/`]: 403 };
    az.meta = meta;
    const r = await giveGrant(ctx(), A, '관리', ROSTER, false, NOW);
    expect([r.ok, r.saved, r.text]).toEqual([false, undefined, `아무것도 바꾸지 않았습니다. ${OWNER_FIRST}`]);
  });
  it('PWG-3 실행 권한도 없으면 권한 맞추기를 부탁하라는 안내 그대로', async () => {
    az.failOn = { [`GET runbooks/`]: 403 };
    expect((await giveGrant(ctx(), A, '관리', ROSTER, false, NOW)).text).toContain('실행 권한 맞추기');
  });
  it('PWG-4 기다리는 사이 다른 관리자가 만든 예약은 지우지 않음(저장 전이든 뒤든)', async () => {
    const C = G({ id: 'cccccc3333' });
    const D = G({ id: 'dddddd4444' });
    const sched = (n: string): void => {
      az.schedules[n] = { startTime: '', frequency: 'OneTime', timeZone: '' };
    };
    az.during = async () => {
      drive.put(PATH, { ...(drive.files[PATH].value as object), grants: [C].concat(file(drive).grants) });
      // D는 예약만 만들고 아직 목록에 저장하기 전
      [startSched(C), endSched(C), startSched(D), endSched(D)].forEach(sched);
    };
    await giveGrant(ctx(), A, '관리', ROSTER, false, NOW);
    expect(Object.keys(az.schedules).sort()).toEqual([PW_DAILY, endSched(A), startSched(C), endSched(C), startSched(D), endSched(D)].sort());
  });
  it('PWG-6 실행기가 안 끝나면 바로 주는 권한은 갔는지 모른다고 알림(예약은 그대로)', async () => {
    az.status = 'Running';
    let t = 0;
    const slow = (): IPwCtx => ctx({ deps: { ...az.deps(), now: () => new Date((t += 60000)) } });
    const now = await giveGrant(slow(), A, '관리', ROSTER, false, NOW);
    expect([now.ok, now.saved, now.unsure]).toEqual([true, true, true]);
    const later = await giveGrant(slow(), G(), '관리', ROSTER, false, NOW);
    expect([later.ok, later.saved, later.unsure]).toEqual([true, true, false]);
  });
  describe('NYR-5 새 학년도 명단으로 바꾼 뒤', () => {
    const NEXT = [
      { grade: 1, cls: 1, email: '27_10101@school.kr' },
      { grade: 1, cls: 2, email: '27_10201@school.kr' }
    ];
    const old = ctx.bind(undefined, { rosterYear: 2026 });
    const next = ctx.bind(undefined, { rosterYear: 2027 });
    beforeEach(async () => {
      await giveGrant(old(), A, '관리', ROSTER, false, NOW);
      await giveGrant(old(), B, '관리', ROSTER, false, NOW);
      expect(file(drive).students).toEqual(S);
    });
    it('다른 권한을 거두거나 다시 맞춰도 남은 권한에 새 학년도 학생이 들어가지 않음', async () => {
      await endGrant(next(), A, '관리', NEXT, NOW);
      expect(file(drive).students).toEqual(S);
      const r = await resync(next(), '관리', NEXT, NOW);
      expect(file(drive).students).toEqual(S);
      expect(r.text).toContain('새 명단의 학생을 넣지 않았습니다');
    });
    it('남은 권한이 있으면 새로 주기·기간 바꾸기를 막고, 모두 거두면 새 명단으로 줌', async () => {
      const N = G({ id: 'nnnnnn5555' });
      await expect(giveGrant(next(), N, '관리', NEXT, false, NOW)).rejects.toThrow(MOVED);
      await expect(giveGrant(next(), { ...B, until: B.until + 86400 }, '관리', NEXT, true, NOW)).rejects.toThrow(MOVED);
      expect(Object.keys(az.schedules).some((k) => k.indexOf(N.id) >= 0)).toBe(false);
      await endGrant(next(), A, '관리', NEXT, NOW);
      await endGrant(next(), B, '관리', NEXT, NOW);
      await giveGrant(next(), N, '관리', NEXT, false, NOW);
      expect(file(drive).students).toEqual({ '1-1': ['27_10101@school.kr'] });
    });
    it('같은 학년도 안에서 명단을 고친 것은 지금처럼 다시 맞춤', async () => {
      await resync(old(), '관리', ROSTER.concat([{ grade: 1, cls: 1, email: '26_10130@school.kr' }]), NOW);
      expect((file(drive).students as { [k: string]: string[] })['1-1']).toEqual(['26_10101@school.kr', '26_10130@school.kr']);
    });
  });
});

describe('PWG-5 담임 비밀번호 권한 목표', () => {
  const P = `설정/${AU_WANT_PATH}`;
  const want = [{ grade: 1, cls: 1, students: ['26_10101@school.kr'], teachers: ['tch1@school.kr'] }] as IClassWant[];
  const data = { students: [{}], me: { displayName: '관리', mail: 'adm@school.kr' } } as unknown as IAppData;
  const loc = { driveId: 'd', path: '설정' };
  const [pw, , user] = ROLES;
  const put = (roleId: string, by: string): unknown => drive.put(P, { v: 1, roleId, classes: want }, by);
  const sync = (roleId?: string, shown?: string, allowed: string[] = ['adm@school.kr']): Promise<string> => syncAuWant(drive.graph(), loc, data, want, roleId, { allowed, ...(shown ? { shown } : {}) });
  it('쓴 분이 관리자에서 빠졌으면 명단이 같아도 다시 쓰고, 그다음부터는 쓰지 않음', async () => {
    put(pw.id, 'old@school.kr');
    expect(await sync()).toBe('written');
    expect(drive.files[P].by).toBe('adm@school.kr');
    expect(await sync()).toBe('same');
  });
  it('넓은 역할은 화면에서 보고 눌렀을 때만 이어 씀', async () => {
    put(user.id, 'old@school.kr');
    expect(await sync()).toBe('held');
    expect(await sync(undefined, pw.id)).toBe('held');
    expect(drive.files[P].by).toBe('old@school.kr');
    expect(await sync(undefined, user.id)).toBe('written');
    expect((drive.files[P].value as { roleId: string }).roleId).toBe(user.id);
  });
  it('내가 명단에 없으면(다시 써도 소용없음) 그대로 둠', async () => {
    put(pw.id, 'old@school.kr');
    expect(await sync(undefined, undefined, ['other@school.kr'])).toBe('same');
  });
});

describe('실제로 권한이 갔는지', () => {
  const run = (g: object | undefined): ILastRun => ({ at: 'x', failed: [], grants: g ? { abcdef1234: { state: 'given', given: [], why: [], ...g } } : {} });
  const two = G({ teachers: [{ name: '한여름', email: 'Tch1@school.kr' }, { name: '윤겨울', email: 'tch2@school.kr' }] });
  it('실행기 결과로만 정함', () => {
    expect(givenState(two, undefined)).toBe('wait');
    expect(givenState(two, run(undefined))).toBe('wait');
    expect(givenState(two, run({ state: 'waiting' }))).toBe('wait');
    expect(givenState(two, run({ state: 'failed' }))).toBe('no');
    expect(givenState(two, run({ given: ['tch1@school.kr'] }))).toBe('part');
    expect(givenState(two, run({ given: ['tch1@school.kr', 'tch2@school.kr'] }))).toBe('ok');
  });
  it('실행 프로그램 1판이 남긴 error도 까닭과 할 일로', async () => {
    drive.put(`설정/${PW_RESULT_FILE}`, { ok: false, at: '2026-12-25T09:12:00Z', failed: ['abcdef1234 error'], grants: [{ id: 'abcdef1234', state: 'failed', given: [], failed: ['error'] }] });
    const l = (await lastRun(drive.graph(), { driveId: 'd', path: '설정' }))!;
    expect(l.grants.abcdef1234.why).toEqual([expect.stringMatching(/학생 묶음.*지금 다시 맞추기/)]);
    expect(l.failed).toEqual(l.grants.abcdef1234.why);
    expect(givenState(G(), l)).toBe('no');
  });
});

it('까닭 글에는 늘 할 일이 있고 영어만 남지 않음', () => {
  ['error', 'abcdef1234 unit not ready', 'stopped: GET /x: 404 nf', 'stopped: GET /x: 503 busy', 'unit: bad', 'add member: bad', 'role: bad', 'abcdef1234 role: bad', 'stopped: odd'].forEach((e) => {
    expect([e, pwFailText(e)]).toEqual([e, expect.stringMatching(/^[가-힣M].*지금 다시 맞추기/)]);
  });
  expect(pwFailText('no students in unit')).toContain('학생 명단');
});

it('영어 까닭을 우리말로', () => {
  ['grant file edited by someone who is not an admin', 'grant file unreadable', 'x student account refused: a', 'x teacher account not found: a@b', 'period too long: x', 'notice not saved', 'role: Forbidden'].forEach((e) =>
    expect(pwFailText(e)).toMatch(/[가-힣]/)
  );
});
