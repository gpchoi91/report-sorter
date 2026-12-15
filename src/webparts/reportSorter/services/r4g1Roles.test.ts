/**
 * 4회차 권한 명단 고치기(R3F-1·2·4·5·6·12·14, R3C-6·7·8·11·13, R3U-1·5·6·7·8·9·10) 가운데 순수 함수·작은 가짜 Graph로 보는 것.
 * 앱 전체 흐름(저장·열기)은 adminRecord.test.ts의 '4회차' 묶음에서 본다.
 */
import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';
import {
  IRoleRecord,
  IRoleVersion,
  IRoles,
  ORIGIN_STALE_DAYS,
  ORIGIN_STALE_VERSIONS,
  authorMismatch,
  originStale,
  parseRoleRecord,
  savedAfter,
  trustRoles
} from './adminRecord';
import { IAppSettings, IPerson } from './config';
import { applyGuard, cleanRequests, guardDiffLines, guardSnapshot, guardSummary, mergeGuard, requestPathAllowed, requestResult, REQUESTS_MAX } from './roleGuard';
import { pendingRequestNote, requestWhoText, successorAskText } from './roles';
import { GRAPH_RUNBOOK_VERSION, graphRunbookScript } from './graphRunbook';

const g0 = global as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

const DEF = 'boss@x';
const P = (m: string): IPerson => ({ name: m.split('@')[0], email: m });
const rec = (roles: IRoles, extra: Partial<IRoleRecord> = {}): IRoleRecord => ({ v: 2, roles, ids: {}, ...extra });
const mails = (l: IPerson[] | undefined): string[] => (l || []).map((p) => String(p.email));
const at = (h: number): string => new Date(Date.UTC(2026, 0, 1) + h * 3600e3).toISOString();
/** 오래된 판부터 적은 목록을 최근 판부터로(판 id = 순번, 고친 때 = 순번 시각) */
const chain = (list: { by: string; r?: IRoleRecord }[]): { versions: IRoleVersion[]; bodies: (IRoleRecord | undefined)[] } => {
  const versions = list.map((x, i) => ({ id: `${i + 1}.0`, by: x.by, byId: '', at: at(i + 1) }) as IRoleVersion).reverse();
  const bodies = list.map((x) => x.r).reverse();
  return { versions, bodies };
};

describe('학교 자료 링크도 보호한다(R3F-1)', () => {
  const base: IAppSettings = { files: { roster: 'https://s/roster.xlsx', schedule: 'https://s/t.xlsx' } } as IAppSettings;

  it('보호값과 다른 링크(직접 고친 설정 파일)는 보호값으로 되돌리고, 보호값에 없는 링크는 지운다', () => {
    const g = guardSnapshot(base);
    expect(g.files).toEqual(expect.objectContaining({ roster: 'https://s/roster.xlsx', schedule: 'https://s/t.xlsx' }));
    const forged = { ...base, files: { roster: 'https://evil/me.xlsx', schedule: 'https://s/t.xlsx', enroll: 'https://evil/e.xlsx' } } as IAppSettings;
    const out = applyGuard(forged, g);
    expect(out.files).toEqual(expect.objectContaining({ roster: 'https://s/roster.xlsx', schedule: 'https://s/t.xlsx' }));
    expect((out.files as { enroll?: string }).enroll).toBeUndefined();
    // 같으면 그대로(같은 객체)
    expect(applyGuard(base, g)).toBe(base);
  });

  it('예전 보호값(링크 칸 없음)은 링크를 건드리지 않고, 관리자가 링크를 바꿔 저장하면 그때부터 보호한다', () => {
    const old = { features: {}, depts: {}, homonyms: [] };
    const forged = { files: { roster: 'https://evil/me.xlsx' } } as IAppSettings;
    expect(applyGuard(forged, old)).toBe(forged);
    // 링크를 바꾸지 않은 저장: 링크 칸은 여전히 없음
    expect(mergeGuard(old, guardSnapshot(base), guardSnapshot(base)).files).toBeUndefined();
    // 관리자가 화면에서 링크를 바꿔 저장: 저장한 값 전부로 보호 시작
    const mine = { ...base, files: { ...base.files, roster: 'https://s/new.xlsx' } } as IAppSettings;
    expect(mergeGuard(old, guardSnapshot(base), guardSnapshot(mine)).files).toEqual(expect.objectContaining({ roster: 'https://s/new.xlsx', schedule: 'https://s/t.xlsx' }));
  });

  it('보호 중에는 관리자가 바꾼 칸만 바꾼다(다른 관리자가 그사이 바꾼 칸은 남김)', () => {
    const cur = { ...guardSnapshot(base), files: { roster: 'https://s/roster.xlsx', schedule: 'https://s/other.xlsx' } };
    const mine = { ...base, files: { ...base.files, roster: 'https://s/new.xlsx' } } as IAppSettings;
    const out = mergeGuard(cur, guardSnapshot(base), guardSnapshot(mine));
    expect(out.files).toEqual(expect.objectContaining({ roster: 'https://s/new.xlsx', schedule: 'https://s/other.xlsx' }));
  });
});

describe('인수인계 요청(R3F-4·R3C-7·R3U-5)', () => {
  const req = (id: string, path: string[], extra: object = {}): object => ({ id, path, base: [], want: [P('w@x')], by: 'd', byMail: 'D@X', at: at(1), ...extra });

  it('관리자 명단 요청은 받지 않고, 요청은 최근 100개만 남긴다', () => {
    expect(requestPathAllowed(['admins'])).toBe(false);
    expect(requestPathAllowed(['duty', 'managers', 'lunch'])).toBe(true);
    expect(cleanRequests([req('1', ['admins']), req('2', ['enrollment', 'managers'])]).map((r) => r.id)).toEqual(['2']);
    const many = Array.from({ length: REQUESTS_MAX + 5 }, (_, i) => req(`r${i}`, ['enrollment', 'managers']));
    const kept = cleanRequests(many);
    expect(kept).toHaveLength(REQUESTS_MAX);
    expect(kept[0].id).toBe('r5');
    expect(kept[0].byMail).toBe('d@x');
  });

  it('반영하면 될 명단은 요청한 때 뒤로 바뀐 것을 살린 병합 결과다(관리자 확인 창과 같은 값)', () => {
    const roles: IRoles = { enrollment: { managers: [P('a@x'), P('c@x')] } };
    // 요청: [a] → [a, w]. 그사이 관리자가 c를 넣음 → [a, c, w]
    const out = requestResult(roles, { path: ['enrollment', 'managers'], base: [P('a@x')], want: [P('a@x'), P('w@x')] });
    expect(mails(out).sort()).toEqual(['a@x', 'c@x', 'w@x']);
  });

  it('요청한 분 표시: 고친 사람 기록과 같음 / 다른 분 / 확인 못 함 / 확인 전(R4F-4·R4U-1)', () => {
    const r = { by: '담당', byMail: 'd@x' };
    const ok = requestWhoText(r, { state: 'ok', by: 'd@x' });
    expect(ok).toMatchObject({ warn: false, ready: true });
    expect(ok.text).toMatch(/고친 사람 기록으로도 이분/);
    expect(ok.text).not.toMatch(/확인함/);
    expect(ok.title).toMatch(/틀릴 수 있습니다/);
    expect(requestWhoText(r, { state: 'other', by: 'x@x' })).toMatchObject({ text: expect.stringMatching(/x@x.*반영하지 마세요/), warn: true, ready: true });
    expect(requestWhoText(r, { state: 'unknown' })).toMatchObject({ warn: true, ready: true });
    expect(requestWhoText(r, { state: 'unknown' }).text).toMatch(/직접 물어본 뒤/);
    // 확인 전에는 반영 단추가 꺼진다(ready false). 확인이 끝났는데 결과가 없으면 '확인 중'에 머물지 않는다
    expect(requestWhoText(r)).toMatchObject({ ready: false, text: expect.stringMatching(/확인 중/) });
    expect(requestWhoText(r, undefined, false)).toMatchObject({ ready: false, text: expect.stringMatching(/아직 확인하지 않음/) });
  });

  it('담당자 바꾸기 창을 다시 열면 내가 남긴 요청이 기다리고 있다고 알린다(그 칸 요청만)', () => {
    const settings = { enrollment: { managers: [P('d@x')] }, duty: { managers: { lunch: [P('d@x')] } } } as unknown as IAppSettings;
    const apply = (s: IAppSettings, l: IPerson[]): IAppSettings => ({ ...s, enrollment: { ...(s.enrollment || {}), managers: l } }) as IAppSettings;
    const reqs = cleanRequests([
      req('1', ['duty', 'managers', 'lunch'], { byMail: 'd@x', at: '2026-03-02T01:00:00Z' }),
      req('2', ['enrollment', 'managers'], { byMail: 'd@x', at: '2026-03-04T01:00:00Z', want: [P('e@x')] }),
      req('3', ['enrollment', 'managers'], { byMail: 'z@x', at: '2026-03-05T01:00:00Z' })
    ]);
    const t = pendingRequestNote(reqs, settings, apply, 'D@x');
    expect(t).toMatch(/^3월 4일에 남긴 요청\(d → e\)이 관리자 반영을 기다리고 있습니다\. 새로 남기면 그 요청을 바꿉니다\.$/);
    expect(pendingRequestNote(reqs, settings, apply, 'q@x')).toBeUndefined();
  });
});

describe('보호값을 이름으로 보이기(R3F-5·R3U-8)', () => {
  const s = {
    deptGroups: [{ id: 'd1', name: '과학', people: [P('a@x'), P('b@x')] }],
    homonyms: [{ name: '김가', email: 'k1@x' }],
    files: { roster: 'https://s/roster.xlsx' }
  } as unknown as IAppSettings;

  it('부서 인원·같은 이름 연결·학교 자료 링크를 이름으로 적는다', () => {
    const lines = guardSummary(s).join('\n');
    expect(lines).toMatch(/과학\(a, b\)/);
    expect(lines).toMatch(/김가 → k1@x/);
    expect(lines).toMatch(/학생 통합 자료 roster\.xlsx/);
    expect(lines).toMatch(/당번표 링크: 없음\(기본 위치\)/);
    expect(lines).toMatch(/선생님 통합 자료 \(링크 없음: 기본 위치\)/);
  });

  it('견줄 값(기본 관리자가 저장한 설정 판)보다 넓거나 다른 곳만 적는다', () => {
    const ref = guardSnapshot({ ...s, deptGroups: [{ id: 'd1', name: '과학', people: [P('a@x')] }], homonyms: [] } as unknown as IAppSettings);
    const diff = guardDiffLines(s, ref);
    expect(diff).toEqual([expect.stringMatching(/과학에 b 더함/), expect.stringMatching(/김가 → k1@x 더함/)]);
    expect(guardDiffLines(s, guardSnapshot(s))).toEqual([]);
  });
});

describe('판 사슬 표시: 시작 판·다음 기본 관리자 지정 판(R3C-6·R3F-2)', () => {
  it('since는 사슬이 시작된 기본 관리자 판, succFrom은 다음 기본 관리자를 처음 적은 판', async () => {
    const { versions, bodies } = chain([
      { by: 'x@x', r: rec({ admins: [P('x@x')] }) },
      { by: DEF, r: rec({ admins: [P('a@x')] }) },
      { by: 'a@x', r: rec({ admins: [P('a@x'), P('n@x')] }) },
      { by: DEF, r: rec({ admins: [P('a@x'), P('n@x')] }, { successor: P('n@x') }) },
      { by: 'n@x', r: rec({ admins: [P('a@x'), P('n@x')] }, { successor: P('n@x') }) }
    ]);
    const t = await trustRoles(versions, async (i) => bodies[i], { mails: [DEF] });
    expect(t!.since).toEqual({ id: '4.0', at: at(4) });
    expect(t!.succFrom).toEqual({ id: '4.0', at: at(4) });
    // n이 지정 전(3.0의 a 판)에 저장한 판은 인수 확인으로 세지 않고, 지정 뒤(5.0) 판만 센다
    const byN = (v: IRoleVersion): boolean => v.by === 'n@x';
    expect(savedAfter(versions, t!.succFrom, byN)).toBe(true);
    expect(savedAfter(versions.slice(1), t!.succFrom, byN)).toBe(false);
    expect(savedAfter(versions, undefined, byN)).toBe(false);
  });

  it('이어서 처리할 때(from)도 표시를 넘겨받고, 지정을 지우면 succFrom이 없다', async () => {
    const { versions, bodies } = chain([
      { by: DEF, r: rec({ admins: [P('a@x')] }, { successor: P('n@x') }) },
      { by: DEF, r: rec({ admins: [P('a@x')] }) }
    ]);
    const first = await trustRoles(versions.slice(1), async (i) => bodies[i + 1], { mails: [DEF] });
    expect(first!.succFrom).toEqual({ id: '1.0', at: at(1) });
    const next = await trustRoles(versions, async (i) => bodies[i], { mails: [DEF] }, { index: 1, rec: first!.rec, latestOk: true, since: first!.since, succFrom: first!.succFrom });
    expect(next!.since).toEqual({ id: '1.0', at: at(1) });
    expect(next!.succFrom).toBeUndefined();
    expect(next!.rec.successor).toBeUndefined();
  });

  it('판이 사라졌으면 고친 때로 견준다', () => {
    const versions = [{ id: '9.0', by: 'n@x', byId: '', at: at(9) } as IRoleVersion];
    expect(savedAfter(versions, { id: '4.0', at: at(4) }, () => true)).toBe(true);
    expect(savedAfter(versions, { id: '4.0', at: at(10) }, () => true)).toBe(false);
  });
});

describe('기본 관리자 판이 오래됨(R3F-6)', () => {
  const now = Date.parse(at(1));
  const v = (by: string, h: number): IRoleVersion => ({ id: String(h), by, byId: '', at: new Date(now - h * 3600e3).toISOString() }) as IRoleVersion;
  it('기본 관리자 판이 없거나, 50판 뒤로 밀렸거나, 120일이 지나면 알린다', () => {
    const o = { mails: [DEF] };
    expect(originStale([v('a@x', 1)], o, now)).toBe(true);
    expect(originStale([v('a@x', 1), v(DEF, 2)], o, now)).toBe(false);
    const pushed = Array.from({ length: ORIGIN_STALE_VERSIONS }, (_, i) => v('a@x', i + 1)).concat([v(DEF, 100)]);
    expect(originStale(pushed, o, now)).toBe(true);
    expect(originStale([v(DEF, (ORIGIN_STALE_DAYS + 1) * 24)], o, now)).toBe(true);
  });
});

describe('고친 분 기록이 두 가지 메일일 때(R3C-13)', () => {
  it('내용의 쓴 분(by)이나 다른 메일(byAlt) 가운데 하나가 판의 고친 분과 같으면 맞는 판이다', () => {
    const r = parseRoleRecord({ v: 2, roles: { admins: [P('a@x')] }, by: 'a@x', byAlt: 'A.Upn@X' })!;
    expect(r.byAlt).toBe('a.upn@x');
    expect(authorMismatch(r, { id: '1', by: 'a.upn@x', byId: '' } as IRoleVersion)).toBe(false);
    expect(authorMismatch(r, { id: '1', by: 'a@x', byId: '' } as IRoleVersion)).toBe(false);
    expect(authorMismatch(r, { id: '1', by: 'z@x', byId: '' } as IRoleVersion)).toBe(true);
  });
});

describe('화면 글(R3U-10)', () => {
  it('다음 기본 관리자 확인 글은 이름과 메일, 관리자 명단에도 들어간다는 것을 적는다', () => {
    expect(successorAskText(P('n@x'))).toBe('다음 기본 관리자: n(n@x)\n이분으로 정할까요? 관리자 명단에도 함께 들어갑니다.');
  });
});

describe('실행기(R3F-2·R3C-8·R3C-13)', () => {
  it(`v${GRAPH_RUNBOOK_VERSION}: 다른 메일(byAlt)도 고친 분으로 받고, 믿을 판이 없거나 읽기 오류면 화면에 저장한 명단을 지금 권한 명단과 겹치는 분으로 좁힌다`, () => {
    const s = graphRunbookScript();
    expect(GRAPH_RUNBOOK_VERSION).toBe(21);
    expect(s).toContain('$rec.byAlt');
    expect(s).toContain('function Role-Latest');
    expect(s).toContain('function Narrow-To');
    expect(s).not.toContain('GetNewClosure');
  });
});
