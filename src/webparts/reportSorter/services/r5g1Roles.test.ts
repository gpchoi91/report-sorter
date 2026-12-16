/**
 * 5회차 권한 명단 고치기(R4F-1·R4C-3 믿지 못한 파일의 보호값, R4F-9 당번표 링크 보호, R4F-10 실행기 v21, R4U-10·14·17)
 * 가운데 순수 함수로 보는 것. 저장·열기 흐름은 adminRecord.test.ts에서 본다.
 */
import { IRoleGuard, parseRoleRecord } from './adminRecord';
import { IAppSettings, IPerson, rolesAdoptFirstTeacherMsg } from './config';
import { adoptableGuard, applyGuard, guardDiffLines, guardLinksMissing, guardSnapshot, guardSummary, linkLabel, mergeGuard } from './roleGuard';
import { GRAPH_RUNBOOK_VERSION, graphRunbookScript } from './graphRunbook';
import { peopleSourceText } from '../components/AdminGraphRunner';

const P = (m: string): IPerson => ({ name: m.split('@')[0], email: m });
const site = 'https://t.sharepoint.com/sites/s/Shared%20Documents';

describe('믿지 못한 권한 명단 파일의 보호값은 그대로 받지 않는다(R4F-1·R4C-3)', () => {
  const settings = {
    features: { exam: { mode: 'admin' }, rooms: { mode: 'managers' } },
    deptGroups: [{ id: 'd1', name: '과학', people: [P('a@x'), P('b@x')] }],
    homonyms: [{ name: '김가', email: 'k1@x' }],
    files: { roster: `${site}/학생.xlsx`, duty: { lunch: `${site}/점심.xlsx` } }
  } as unknown as IAppSettings;
  const now = guardSnapshot(settings);

  it('파일이 더 넓히는 값(기능 모두에게 열기·부서 인원·같은 이름 연결 더하기)은 버리고 좁히는 값만 받는다', () => {
    const wide = guardSnapshot({
      ...settings,
      deptGroups: [{ id: 'd1', name: '과학', people: [P('a@x'), P('b@x'), P('evil@x')] }],
      homonyms: [{ name: '김가', email: 'k1@x' }, { name: '김가', email: 'evil@x' }]
    } as unknown as IAppSettings);
    const file: IRoleGuard = { features: { exam: 'all', rooms: 'admin' }, depts: wide.depts, homonyms: wide.homonyms };
    const { guard, dropped } = adoptableGuard(settings, file, []);
    expect(guard.features!.exam).toBe('admin'); // 넓히는 값(all)은 버림
    expect(guard.features!.rooms).toBe('admin'); // 좁히는 값은 받음
    expect(guard.depts!['id:d1']).toEqual(now.depts!['id:d1']);
    expect(guard.homonyms).toEqual(now.homonyms);
    // 버린 값을 화면에 보인다
    expect(dropped.length).toBeGreaterThan(0);
    expect(dropped.join('\n')).toMatch(/evil@x/);
  });

  it('파일에 없는 부서 인원·같은 이름 연결은 빼고 시작한다(지금 값과 파일 값의 겹치는 부분)', () => {
    const file: IRoleGuard = { features: {}, depts: { 'id:d1': [now.depts!['id:d1'][0]] }, homonyms: [] };
    const { guard } = adoptableGuard(settings, file, []);
    expect(guard.depts!['id:d1']).toEqual([now.depts!['id:d1'][0]]);
    expect(guard.homonyms).toEqual([]);
    // 이렇게 만든 보호값을 설정에 얹으면 부서 인원이 줄어든다
    const out = applyGuard(settings, guard);
    expect((out.deptGroups || [])[0].people).toHaveLength(1);
  });

  it('파일의 링크는 확인된 값(기본 관리자가 저장한 설정 버전)과 같을 때만 받고, 아니면 지금 설정 링크를 쓴다', () => {
    const okLink = `${site}/학생-옛.xlsx`;
    const file: IRoleGuard = { files: { roster: okLink, schedule: 'https://evil/t.xlsx' }, dutyFiles: { lunch: 'https://evil/d.xlsx', gate: `${site}/정문.xlsx` } };
    const trusted: IRoleGuard[] = [{ files: { roster: okLink }, dutyFiles: { gate: `${site}/정문.xlsx` } }];
    const { guard, dropped } = adoptableGuard(settings, file, trusted);
    expect(guard.files!.roster).toBe(okLink);
    expect(guard.files!.schedule).toBe(''); // 확인되지 않은 링크는 버리고 지금 값(없음)
    expect(guard.dutyFiles).toEqual({ gate: `${site}/정문.xlsx`, lunch: `${site}/점심.xlsx` });
    expect(dropped.join('\n')).toMatch(/선생님 통합 자료 링크는 확인된 링크와 달라 받지 않음\(t\.xlsx\)/);
    expect(dropped.join('\n')).toMatch(/중식지도 링크는 확인된 링크와 달라 받지 않음\(d\.xlsx\)/);
    // 확인된 값이 없으면 파일 링크는 하나도 받지 않는다
    const none = adoptableGuard(settings, file, []).guard;
    expect(none.files!.roster).toBe(`${site}/학생.xlsx`);
    expect(none.dutyFiles).toEqual({ lunch: `${site}/점심.xlsx` });
  });

  it('파일 보호값이 없으면 지금 설정 값 그대로', () => {
    expect(adoptableGuard(settings, undefined, [])).toEqual({ guard: now, dropped: [] });
  });
});

describe('지도 당번표 링크도 보호한다(R4F-9)', () => {
  const s = { files: { roster: `${site}/r.xlsx`, duty: { lunch: `${site}/점심.xlsx` } } } as unknown as IAppSettings;

  it('보호값에 적히고, 설정 파일을 직접 고친 링크는 보호값으로 되돌린다', () => {
    const g = guardSnapshot(s);
    expect(g.dutyFiles).toEqual({ lunch: `${site}/점심.xlsx` });
    const forged = { ...s, files: { ...s.files, duty: { lunch: 'https://evil/x.xlsx', gate: 'https://evil/y.xlsx' } } } as unknown as IAppSettings;
    expect(applyGuard(forged, g).files!.duty).toEqual({ lunch: `${site}/점심.xlsx` });
    // 보호값이 빈 목록이면 적힌 당번표 링크를 모두 지운다
    expect(applyGuard(forged, { ...g, dutyFiles: {} }).files!.duty).toBeUndefined();
    // 같으면 그대로
    expect(applyGuard(s, g)).toBe(s);
    // 예전 보호값(당번표 칸 없음)은 당번표 링크를 건드리지 않는다
    const old = { ...g };
    delete old.dutyFiles;
    expect(applyGuard(forged, old).files!.duty).toEqual(forged.files!.duty);
  });

  it('보호값을 저장할 때: 예전 보호값이면 관리자가 바꿔 저장한 화면 값 전부로, 아니면 바꾼 칸만', () => {
    const base = guardSnapshot(s);
    const mine = guardSnapshot({ ...s, files: { ...s.files, duty: { lunch: `${site}/점심2.xlsx` } } } as unknown as IAppSettings);
    const cur: IRoleGuard = { features: {}, depts: {}, homonyms: [], files: base.files };
    expect(mergeGuard(cur, base, mine).dutyFiles).toEqual({ lunch: `${site}/점심2.xlsx` });
    // 당번표를 바꾸지 않은 저장은 예전 보호값에 당번표 칸을 만들지 않는다
    expect(mergeGuard(cur, base, base).dutyFiles).toBeUndefined();
    // 이미 보호 중이면 바꾼 칸만(보호값의 다른 칸은 그대로)
    const cur2: IRoleGuard = { ...cur, dutyFiles: { lunch: `${site}/점심.xlsx`, gate: `${site}/정문.xlsx` } };
    expect(mergeGuard(cur2, base, mine).dutyFiles).toEqual({ gate: `${site}/정문.xlsx`, lunch: `${site}/점심2.xlsx` });
  });

  it('링크 칸이 빠진 예전 보호값이면 다시 보호를 시작하라고 알린다', () => {
    expect(guardLinksMissing(undefined)).toBe(false);
    expect(guardLinksMissing({ files: {} })).toBe(true);
    expect(guardLinksMissing({ files: {}, dutyFiles: {} })).toBe(true); // 6회차: 지도 당번 선생님(dutyPool)도 보호
    expect(guardLinksMissing({ files: {}, dutyFiles: {}, dutyPool: {} })).toBe(false);
  });

  it('권한 명단 파일에서 당번표 링크를 읽는다(이상한 칸은 버림)', () => {
    const raw = '{"v":2,"roles":{},"ids":{},"guard":{"dutyFiles":{"lunch":" https://s/a.xlsx ","bad":3,"a.b":"x","__proto__":"x"}}}';
    const r = parseRoleRecord(JSON.parse(raw));
    expect(r && r.guard && r.guard.dutyFiles).toEqual({ lunch: 'https://s/a.xlsx' });
  });

  it('견줄 값에 당번표 칸이 없으면(예전 판) 당번표 차이는 적지 않는다', () => {
    const ref = guardSnapshot(s);
    delete ref.dutyFiles;
    const other = { ...s, files: { ...s.files, duty: { lunch: 'https://evil/x.xlsx' } } } as unknown as IAppSettings;
    expect(guardDiffLines(other, ref)).toEqual([]);
    expect(guardDiffLines(other, guardSnapshot(s)).join('\n')).toMatch(/당번|중식지도/);
  });
});

describe('링크를 알아볼 모양으로(R4U-10)', () => {
  it('SharePoint 주소는 폴더 한 단계와 파일 이름을 보인다', () => {
    expect(linkLabel(`${site}/2026/%ED%95%99%EC%83%9D.xlsx`)).toBe('…/2026/학생.xlsx');
    expect(linkLabel('')).toBe('');
  });

  it('요약에 당번표 링크 줄이 있다', () => {
    const lines = guardSummary({ files: { duty: { lunch: `${site}/점심.xlsx` } } } as unknown as IAppSettings);
    expect(lines[lines.length - 1]).toMatch(/^당번표 링크: .*중식지도.*점심\.xlsx/);
  });
});

describe('기본 관리자 이름이 없을 때 빈 괄호를 보이지 않는다(R4U-14)', () => {
  it('이름이 있으면 괄호 안에, 없으면 괄호 없이', () => {
    expect(rolesAdoptFirstTeacherMsg('')).not.toMatch(/\(\s*\)/);
    expect(rolesAdoptFirstTeacherMsg('보스')).toMatch(/보스/);
  });
});

describe('실행기 v21(지금은 v26): 권한 명단 파일이 없으면 기본 관리자만 믿고, 당번 명단 맞추기는 보호값을 쓴다(R4F-9·R4F-10)', () => {
  const ps = graphRunbookScript();
  it('버전과 동작', () => {
    expect(GRAPH_RUNBOOK_VERSION).toBe(26);
    expect(ps).toMatch(/default admin only \(role list missing/);
    expect(ps).toMatch(/function Trusted-Guard/);
    expect(ps).toMatch(/\$tg\.dutyFiles/);
    expect(ps).toMatch(/\$tg\.homonyms/);
    expect(/[^ -~\s]/.test(ps)).toBe(false);
  });
  it('실행기 화면 글', () => {
    expect(peopleSourceText('default admin only (role list missing: x)').text).toMatch(/기본 관리자만.*권한 명단 파일이 없음/);
  });
});
