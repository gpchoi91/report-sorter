/**
 * 6회차 권한 명단 고치기(가짜 이름·가짜 드라이브만 씀. 실제 학교 시스템에는 보내지 않는다)
 *  - R5C-1 요청 확인 결과는 요청 번호+내용으로 기억하고, 반영 직전에 다시 확인
 *  - R5F-1 실행기 v22: 권한 명단을 믿기 전에는 폴더 권한을 더하기만
 *  - R5F-2 넘기기를 마치면 지난 기본 관리자를 적어 두고, 넘기기 전 연수 확인은 그분의 판 사슬로 판정
 *  - R5F-3 지도 당번 선생님(duty.pool) 보호
 *  - R5F-5 요청 승인 주의 글이 늘 보임
 */
import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';
import { IRoleGuard, IRoleRecord, acceptVersion, cleanPool, handoverFields, handoverRecorded, parseRoleRecord, roleRecordPath } from './adminRecord';
import { IAppSettings, IPerson } from './config';
import { IRoleRequest, REQUEST_CHANGED_MSG, adoptableGuard, applyGuard, guardDiffLines, guardLinksMissing, guardSnapshot, guardSummary, mergeGuard, recheckRequest, requestAuthorChecker, requestKey } from './roleGuard';
import { requestWhoText } from './roles';
import { GRAPH_RUNBOOK_VERSION, graphRunbookScript } from './graphRunbook';
import { pastVerdict, readRoleHistory } from './training';
import { Graph } from './graph';
import { resultText, rolesPendingText } from '../components/AdminGraphRunner';

const g0 = global as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

const P = (m: string): IPerson => ({ name: m.split('@')[0], email: m });
const enc = (v: unknown): ArrayBuffer => {
  const b = new TextEncoder().encode(typeof v === 'string' ? v : JSON.stringify(v));
  const out = new ArrayBuffer(b.length);
  new Uint8Array(out).set(b);
  return out;
};
const status = (s: number): Error => Object.assign(new Error(`e${s}`), { status: s });
const LOC = { driveId: 'D', path: 'S', folderId: 'F' };

// ---------------------------------------------------------------- R5C-1

describe('요청 확인 결과는 번호+내용으로 기억하고 반영 직전에 다시 본다(R5C-1)', () => {
  const q1: IRoleRequest = { id: 'q', path: ['enrollment', 'managers'], base: [P('a@x')], want: [P('x@x')], by: 'x', byMail: 'x@x', at: '2026-03-01T00:00:00Z' };
  const q2: IRoleRequest = { ...q1, want: [P('x@x'), P('m@x')] };

  it('같은 번호라도 내용이 바뀌면 다른 열쇠', () => {
    expect(requestKey(q1)).not.toBe(requestKey(q2));
    expect(requestKey(q1)).toBe(requestKey({ ...q1, want: [P('x@x')] }));
    expect(requestKey(q1).startsWith('q\u0001')).toBe(true);
  });

  it('화면이 확인한 내용과 다르거나, 지금 파일이 바뀌었거나, 다른 분이 바꿨거나, ok가 확인 못 함으로 바뀌면 반영하지 않는다', async () => {
    const g = {} as Graph;
    const d = { settingsLoc: LOC };
    const ok = async (): Promise<{ state: 'ok' }> => ({ state: 'ok' });
    await expect(recheckRequest(g, d, q2, { key: requestKey(q1), state: 'ok' }, ok)).rejects.toThrow(REQUEST_CHANGED_MSG);
    await expect(recheckRequest(g, d, q1, { key: requestKey(q1), state: 'ok' }, async () => ({ state: 'unknown', changed: true }))).rejects.toThrow(/내용이 바뀌어/);
    await expect(recheckRequest(g, d, q1, { key: requestKey(q1), state: 'unknown' }, async () => ({ state: 'other', by: 'd@x' }))).rejects.toThrow(/d@x/);
    await expect(recheckRequest(g, d, q1, { key: requestKey(q1), state: 'ok' }, async () => ({ state: 'unknown' }))).rejects.toThrow(/다시 확인하지 못해/);
    await expect(recheckRequest(g, d, q1, { key: requestKey(q1), state: 'ok' }, ok)).resolves.toBeUndefined();
    // 화면이 '확인 못 함' 경고를 보인 뒤 관리자가 누른 것은 그대로(그때도 확인 못 함)
    await expect(recheckRequest(g, d, q1, { key: requestKey(q1), state: 'unknown' }, async () => ({ state: 'unknown' }))).resolves.toBeUndefined();
  });

  it('now: 지금 파일의 요청 내용이 확인한 내용과 다르면 changed', async () => {
    // 최근 버전부터: 2(d가 q를 q2로 고침) 1(x가 q1을 넣음) 0(처음)
    const rows = [
      { id: '3.0', by: 'd@x', reqs: [q2] },
      { id: '2.0', by: 'x@x', reqs: [q1] },
      { id: '1.0', by: 'a@x', reqs: [] }
    ];
    const graph = {
      call: async (_m: string, p: string): Promise<unknown> => {
        if (p.endsWith('?$select=id')) return { id: 'S1' };
        if (p.indexOf('/items/S1/versions?') >= 0) return { value: rows.map((r) => ({ id: r.id, lastModifiedBy: { user: { email: r.by } } })) };
        if (p === '/drives/D/items/S1/content') return enc({ roleRequests: rows[0].reqs });
        const m = /\/versions\/([^/]+)\/content$/.exec(p);
        if (m) return enc({ roleRequests: rows.filter((r) => r.id === decodeURIComponent(m[1]))[0].reqs });
        throw status(404);
      }
    } as unknown as Graph;
    const d = { settingsLoc: LOC };
    // 예전 방식(now 없음)은 옛 버전에서 같은 내용을 찾아 'ok'라고 한다
    expect(await requestAuthorChecker(graph, d)(q1)).toEqual({ state: 'ok', by: 'x@x' });
    expect(await requestAuthorChecker(graph, d, { now: true })(q1)).toEqual({ state: 'unknown', changed: true });
    expect(await requestAuthorChecker(graph, d, { now: true })(q2)).toEqual({ state: 'other', by: 'd@x' });
    await expect(recheckRequest(graph, d, q1, { key: requestKey(q1), state: 'ok' })).rejects.toThrow(REQUEST_CHANGED_MSG);
  });
});

describe('요청 승인 주의 글은 마우스를 올리지 않아도 보인다(R5F-5)', () => {
  it('ok일 때 note로 돌려준다(화면은 이름 아래 흐린 글)', () => {
    const w = requestWhoText({ by: '담당', byMail: 'd@x' }, { state: 'ok', by: 'd@x' });
    expect(w.note).toMatch(/틀릴 수 있습니다/);
    expect((w as { title?: string }).title).toBeUndefined();
  });
});

// ---------------------------------------------------------------- R5F-1

describe('실행기 v22: 권한 명단을 믿기 전에는 폴더 권한을 빼지 않는다(R5F-1)', () => {
  const ps = graphRunbookScript();
  it('버전·동작·ASCII', () => {
    expect(GRAPH_RUNBOOK_VERSION).toBeGreaterThanOrEqual(22);
    expect(ps).toMatch(/function Roles-Confirmed/);
    expect(ps).toMatch(/elseif \(-not \(Roles-Confirmed\)\) \{[\s\S]{0,200}\$res\.rolesPending = \$true/);
    expect(ps).toMatch(/rolesPending = \(-not \(Roles-Confirmed\)\)/);
    expect(ps).toMatch(/\$pools = \$tg\.dutyPool/);
    expect(/[^ -~\s]/.test(ps)).toBe(false);
  });
  it('결과 글: 빼지 않은 까닭과 풀리는 길', () => {
    const t = resultText('folder', { ok: true, added: ['a@x'], removed: [], heldRemove: 3, rolesPending: true });
    expect(t).toContain('3명은 빼지 않음');
    expect(t).toContain(rolesPendingText().fix);
    expect(resultText('folder', { ok: true, added: [], removed: [], heldRemove: 2 })).toContain('넣기 실패가 있어 빼기 미룸');
    expect(resultText('au', { ok: false, error: 'want file edited by someone who is not an admin or manager', rolesPending: true })).toContain("'명단 옮기기 확인'");
    expect(resultText('au', { ok: false, error: 'want file edited by someone who is not an admin or manager' })).not.toContain('명단 옮기기 확인');
  });
});

// ---------------------------------------------------------------- R5F-2

describe('넘기기 기록(R5F-2·R5U-5)', () => {
  it('정할 때 정한 분, 넘기기를 마치면 지난 기본 관리자로', () => {
    const succ = P('new@x');
    const a = handoverFields({}, succ, { def: true, me: 'Boss@x', named: true, originMails: ['boss@x'] });
    expect(a).toEqual({ successorBy: 'boss@x' });
    // 다른 관리자가 저장해도 그대로
    expect(handoverFields(a, succ, { def: false, me: 'x@x', named: false, originMails: ['boss@x'] })).toEqual({ successorBy: 'boss@x' });
    // 앱 구성의 기본 관리자를 바꿔 배포한 뒤 새 기본 관리자가 저장
    const done = handoverFields(a, succ, { def: true, me: 'new@x', named: false, originMails: ['new@x'], now: '2026-10-01T00:00:00Z' });
    expect(done.pastOrigins).toEqual([{ email: 'boss@x', until: '2026-10-01T00:00:00Z' }]);
    expect(handoverRecorded(done)).toBe(true);
    expect(handoverRecorded(a)).toBe(false);
    // 두 번 저장해도 한 번만
    expect(handoverFields(done, succ, { def: true, me: 'new@x', named: false, originMails: ['new@x'] }).pastOrigins).toHaveLength(1);
    // 지정을 지워도 지난 기본 관리자는 남는다
    expect(handoverFields(done, undefined, { def: true, me: 'new@x', named: true, originMails: ['new@x'] })).toEqual({ pastOrigins: done.pastOrigins });
    // 이 칸이 생기기 전에 정한 지정: 넘기기 전 저장 때 지금 기본 관리자로 채움
    expect(handoverFields({}, succ, { def: false, me: 'new@x', named: false, originMails: ['boss@x'] })).toEqual({ successorBy: 'boss@x' });
  });

  it('파일에서 읽고, 관리자 판은 넘기기 기록을 바꾸지 못한다', () => {
    const raw = { v: 2, roles: { admins: [P('boss@x')] }, successorBy: 'Boss@x', pastOrigins: [{ email: 'Old@x', until: '2026-01-01T00:00:00Z' }, { email: 'bad' }, { email: 'b@x', until: 'x' }] };
    const r = parseRoleRecord(raw)!;
    expect(r.successorBy).toBe('boss@x');
    expect(r.pastOrigins).toEqual([{ email: 'old@x', until: '2026-01-01T00:00:00Z' }]);
    const prev: IRoleRecord = { v: 2, roles: { admins: [P('a@x')] }, ids: {}, pastOrigins: r.pastOrigins };
    const next: IRoleRecord = { v: 2, roles: { admins: [P('a@x')] }, ids: {}, by: 'a@x', pastOrigins: [{ email: 'a@x', until: '2099-01-01T00:00:00Z' }] };
    const out = acceptVersion(prev, next, { id: '2.0', by: 'a@x' });
    expect(out.rec.pastOrigins).toEqual(r.pastOrigins);
  });

  /** 판(최근 것부터): v3 새 기본 관리자의 다시 저장(넘기기 끝), v2 인수 확인, v1 앞 기본 관리자(연수 담당 mgr) */
  const rec = (admins: string[], d1: string[], extra: object = {}): unknown => ({
    v: 2,
    roles: { admins: admins.map(P), training: { managers: { d1: d1.map(P) } } },
    ...extra
  });
  const versions = [
    { id: '3.0', by: 'new@x', at: '2026-10-01T00:00:00Z', body: rec(['new@x'], [], { pastOrigins: [{ email: 'boss@x', until: '2026-10-01T00:00:00Z' }] }) },
    { id: '2.0', by: 'new@x', at: '2026-09-01T00:00:00Z', body: rec(['boss@x', 'new@x'], ['mgr@x'], { successor: P('new@x'), successorBy: 'boss@x' }) },
    { id: '1.0', by: 'boss@x', at: '2026-03-01T00:00:00Z', body: rec(['boss@x', 'new@x'], ['mgr@x']) }
  ];
  const graph = {
    call: async <T>(_m: string, p: string): Promise<T> => {
      if (p.indexOf(roleRecordPath(LOC)) === 0) return { id: 'R', createdDateTime: '2026-03-01T00:00:00Z' } as unknown as T;
      if (p.indexOf('/items/R/versions?') >= 0)
        return { value: versions.map((v) => ({ id: v.id, lastModifiedBy: { user: { email: v.by } }, lastModifiedDateTime: v.at })) } as unknown as T;
      if (p === '/drives/D/items/R/content') return enc(versions[0].body) as unknown as T;
      const m = /\/versions\/([^/]+)\/content$/.exec(p);
      if (m) return enc(versions.filter((v) => v.id === decodeURIComponent(m[1]))[0].body) as unknown as T;
      throw status(404);
    }
  } as unknown as Pick<Graph, 'call'>;
  const past = [{ email: 'boss@x', until: '2026-10-01T00:00:00Z' }];

  it('넘기기 전 확인은 지난 기본 관리자의 판 사슬로 판정해 그대로 인정한다', async () => {
    const before = (await readRoleHistory(graph, LOC, { mails: ['new@x'] }))!;
    // 지난 기본 관리자를 모르면 넘기기 전 판은 믿을 수 없어 '다시 확인 필요'
    expect(await pastVerdict(before, 'd1', { by: 'mgr@x', at: '2026-05-01T00:00:00Z' })).toBeUndefined();
    const h = (await readRoleHistory(graph, LOC, { mails: ['new@x'] }, past))!;
    expect(await pastVerdict(h, 'd1', { by: 'mgr@x', at: '2026-05-01T00:00:00Z' })).toBe('past');
    expect(await pastVerdict(h, 'd2', { by: 'mgr@x', at: '2026-05-01T00:00:00Z' })).toBeUndefined();
    // 앞 기본 관리자 본인의 확인: 넘기기 전 = 인정, 넘긴 뒤(명단에 없음) = 인정 안 함
    expect(await pastVerdict(h, 'd1', { by: 'boss@x', at: '2026-05-01T00:00:00Z' })).toBe('past');
    expect(await pastVerdict(h, 'd1', { by: 'boss@x', at: '2026-11-01T00:00:00Z' })).toBeUndefined();
    // 넘긴 뒤 빠진 담당자의 넘긴 뒤 확인은 인정하지 않는다
    expect(await pastVerdict(h, 'd1', { by: 'mgr@x', at: '2026-11-01T00:00:00Z' })).toBeUndefined();
    // 첫 판보다 앞선 확인: 지난 기본 관리자를 알면 그분의 첫 판(1.0)으로, 모르면 처음 믿을 수 있는 판(2.0)으로 본다(둘 다 mgr가 담당)
    expect(await pastVerdict(before, 'd1', { by: 'mgr@x', at: '2026-02-01T00:00:00Z' })).toBe('before');
    expect(await pastVerdict(h, 'd1', { by: 'mgr@x', at: '2026-02-01T00:00:00Z' })).toBe('before');
  });
});

// ---------------------------------------------------------------- R5F-3

describe('지도 당번 선생님(duty.pool) 보호(R5F-3)', () => {
  const pool = { lunch: { groups: [{ mail: 'T@x', name: '교사' }], include: [P('a@x')], exclude: ['b@x'] } };
  const settings = { duty: { pool } } as unknown as IAppSettings;
  const g = guardSnapshot(settings);

  it('보호값에 들어가고 다듬어진다(메일 소문자)', () => {
    expect(g.dutyPool).toEqual({ lunch: { groups: [{ mail: 't@x', name: '교사' }], include: [P('a@x')], exclude: ['b@x'] } });
    expect(cleanPool({ groups: [{ name: 'x' }, { mail: 'B@x' }, { mail: 'a@x' }], include: 'x', exclude: ['A@x', 'a@x', 3] })).toEqual({
      groups: [{ mail: 'a@x' }, { mail: 'b@x' }],
      include: [],
      exclude: ['a@x']
    });
  });

  it('선생님이 설정 파일을 고쳐 자기를 빼거나 그룹을 더해도 믿는 값으로 되돌린다', () => {
    const forged = { duty: { pool: { lunch: { ...pool.lunch, exclude: ['b@x', 'me@x'] }, gate: { groups: [{ mail: 'any@x' }] } }, notices: { lunch: '안내' } } } as unknown as IAppSettings;
    const out = applyGuard(forged, g);
    expect(guardSnapshot(out).dutyPool).toEqual(g.dutyPool);
    expect(out.duty!.notices).toEqual({ lunch: '안내' });
    // 같은 값이면 건드리지 않는다
    expect(applyGuard(settings, g)).toBe(settings);
    // 예전 보호값(dutyPool 없음)이면 설정 값 그대로, '지금 값으로 보호 시작'을 다시 알린다
    const old: IRoleGuard = { ...g };
    delete old.dutyPool;
    expect(applyGuard(forged, old)).toBe(forged);
    expect(guardLinksMissing(old)).toBe(true);
    expect(guardLinksMissing(g)).toBe(false);
  });

  it('관리자가 바꾼 지도만 믿는 값에 얹는다', () => {
    const mine = guardSnapshot({ duty: { pool: { ...pool, gate: { groups: [{ mail: 'g@x' }] } } } } as unknown as IAppSettings);
    const cur: IRoleGuard = { ...g, dutyPool: { ...g.dutyPool!, wall: cleanPool({ groups: [{ mail: 'w@x' }] }) } };
    expect(Object.keys(mergeGuard(cur, g, mine).dutyPool!)).toEqual(['gate', 'lunch', 'wall']);
    expect(mergeGuard({ ...g, dutyPool: undefined }, g, g).dutyPool).toBeUndefined();
  });

  it('요약·다른 값·믿지 못한 파일 값', () => {
    const lines = guardSummary(settings);
    expect(lines[lines.length - 3]).toMatch(/^지도 당번 선생님: 중식지도 \(그룹 교사 · 더한 분 a · 뺀 분 b@x\)/);
    const wide = guardDiffLines({ duty: { pool: { lunch: { groups: [{ mail: 'evil@x' }] } } } } as unknown as IAppSettings, g);
    expect(wide.join('\n')).toMatch(/지도 당번 선생님: 중식지도 다름/);
    // 예전 기록(dutyPool 없음)과는 견주지 않는다
    expect(guardDiffLines(settings, { features: {} })).toEqual([]);
    const file: IRoleGuard = { dutyPool: { lunch: cleanPool({ groups: [{ mail: 'evil@x' }] }) } };
    const a = adoptableGuard(settings, file, []);
    expect(a.guard.dutyPool).toEqual(g.dutyPool);
    expect(a.dropped.join('\n')).toMatch(/확인된 값과 달라 받지 않음/);
    expect(adoptableGuard(settings, file, [file]).guard.dutyPool).toEqual(file.dutyPool);
  });

  it('권한 명단 파일에서 읽는다', () => {
    const r = parseRoleRecord({ v: 2, roles: {}, guard: { dutyPool: { lunch: { groups: [{ mail: 'T@x' }] }, 'a.b': {}, __proto__: {} } } });
    expect(r!.guard!.dutyPool).toEqual({ lunch: { groups: [{ mail: 't@x' }], include: [], exclude: [] } });
  });
});
