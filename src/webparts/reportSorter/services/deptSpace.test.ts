import { IAppSettings } from './config';
import { applyOp, cleanDept, clearOldNotices, confirmDuty, deptBadge, deptSpaces, dutyCounts, dutyState, emptyDept, idsByName, isDeptManager, isDeptMember, mergeDutyRows, deptOpens, openedByDept, myDeptSpaces, myDutyRow, openableDept, resetConfirms, sortNotices, syncDutyRows, validId, withDeptIds, IDutyRow } from './deptSpace';
import { roleRows } from './roles';
import { YEAR_STEPS } from './yearChecklist';
import { FEATURE_TABS } from './guides';
import { managerFeature } from './handover';
import { applyGuard, guardSnapshot, guardSummary, guardDiffLines, mergeGuard, adoptableGuard } from './roleGuard';
import { parseRoleRecord } from './adminRecord';
import { withListMerge } from './settingsLists';
import { mergeChanged } from './store';

const settings = (more: Partial<IAppSettings> = {}): IAppSettings => ({
  deptGroups: [
    { id: 'dabc', name: '교무부', people: [{ name: '김교무', email: 'kim@s.kr' }, { name: '이교무', email: 'LEE@s.kr' }] },
    { id: 'dinfo', name: '교육정보부', people: [{ name: '박정보', email: 'park@s.kr' }] },
    { name: '이름만', people: [] }
  ],
  deptSpaces: { dabc: { on: true, managers: [{ name: '최부장', email: 'choi@s.kr' }] }, dinfo: { on: false } },
  ...more
});

describe('부서 공간 목록·권한', () => {
  it('id 없는 부서는 부서 공간이 아니다', () => {
    expect(deptSpaces(settings()).map((d) => d.id)).toEqual(['dabc', 'dinfo']);
  });
  it('켠 부서만, 내가 속한 부서만 보인다(이메일 대소문자 무시)', () => {
    expect(myDeptSpaces(settings(), 'lee@s.kr').map((d) => d.name)).toEqual(['교무부']);
    expect(myDeptSpaces(settings(), 'park@s.kr')).toEqual([]);
  });
  it('관리자도 처음 화면 타일은 자기 부서만, 열기는 켠 부서 모두', () => {
    expect(myDeptSpaces(settings(), 'x@s.kr')).toEqual([]);
    expect(openableDept(settings(), 'dabc', 'x@s.kr', true)).toBeTruthy();
    expect(openableDept(settings(), 'dinfo', 'x@s.kr', true)).toBeUndefined();
    expect(openableDept(settings(), 'dabc', 'x@s.kr', false)).toBeUndefined();
    expect(openableDept(settings(), 'dabc', 'kim@s.kr', false)).toBeTruthy();
  });
  it('부서 관리자는 인원이 아니어도 부서 사람', () => {
    const d = deptSpaces(settings())[0];
    expect(isDeptMember(d, 'CHOI@s.kr')).toBe(true);
    expect(isDeptManager(d, 'choi@s.kr')).toBe(true);
    expect(isDeptManager(d, 'kim@s.kr')).toBe(false);
  });
  it('빈 이메일은 아무 부서에도 속하지 않는다', () => {
    const s = settings({ deptGroups: [{ id: 'dabc', name: '교무부', people: [{ name: '이름만' }] }] });
    expect(myDeptSpaces(s, '')).toEqual([]);
  });
  it('깨진 설정에도 멈추지 않는다', () => {
    const s = { deptGroups: [undefined, { id: 'dabc', name: '  ', people: [] }, { id: 'BAD ID', name: 'x', people: [] }], deptSpaces: { dabc: undefined } } as unknown as IAppSettings;
    expect(deptSpaces(s)).toEqual([]);
    expect(deptSpaces({})).toEqual([]);
  });
  it('__proto__ 같은 키를 부서 설정으로 읽지 않는다', () => {
    const s = settings({ deptGroups: [{ id: 'dabc', name: 'a', people: [] }], deptSpaces: JSON.parse('{"__proto__":{"on":true}}') });
    expect(deptSpaces(s)[0].on).toBe(false);
  });
});

describe('부서에 넣은 담당자용 기능은 그 부서 선생님께 열린다', () => {
  const open = (opens: unknown, more: Partial<IAppSettings> = {}, on = true): IAppSettings =>
    settings({ deptSpaces: { dabc: { on, managers: [{ name: '최부장', email: 'choi@s.kr' }], opens } as never, dinfo: { on: true } }, ...more });
  const can = (s: IAppSettings, mail: string, key = 'ttMake'): boolean => openedByDept(s, key, { mail });
  it('그 부서 인원과 부서 관리자만, 넣은 기능만', () => {
    const s = open(['ttMake']);
    expect(['kim@s.kr', 'lee@s.kr', 'CHOI@s.kr'].map((m) => can(s, m))).toEqual([true, true, true]);
    expect(['park@s.kr', 'x@s.kr', '', '김교무'].map((m) => can(s, m))).toEqual([false, false, false, false]);
    expect(can(s, 'kim@s.kr', 'duty')).toBe(false);
    expect(openedByDept(s, 'ttMake', { mail: '', userPrincipalName: 'Kim@s.kr' })).toBe(true);
    expect(openedByDept(s, 'ttMake', { mail: 'other@s.kr', userPrincipalName: 'kim@s.kr' })).toBe(true);
  });
  it('두 부서에 든 분은 어느 한 곳에만 넣어도 열리고, 그 부서에서 빠지면 닫힌다', () => {
    const both = [
      { id: 'dabc', name: '교무부', people: [{ name: '김교무', email: 'kim@s.kr' }] },
      { id: 'dinfo', name: '교육정보부', people: [{ name: '김교무', email: 'kim@s.kr' }, { name: '박정보', email: 'park@s.kr' }] }
    ];
    expect([can(open(['ttMake'], { deptGroups: both }), 'kim@s.kr'), can(open(['ttMake'], { deptGroups: both }), 'park@s.kr')]).toEqual([true, false]);
    expect(can(open(['ttMake'], { deptGroups: [{ ...both[0], people: [] }, both[1]] }), 'kim@s.kr')).toBe(false);
  });
  it('부서에서 기능을 빼거나 부서 공간을 끄면 닫히고, M365 관리센터와 모르는 기능·깨진 값은 열리지 않는다', () => {
    expect(can(open([]), 'kim@s.kr')).toBe(false);
    expect(can(open(['ttMake'], {}, false), 'kim@s.kr')).toBe(false);
    expect(['m365', 'admin', 'enrollment'].map((k) => can(open(['m365', 'admin', 'enrollment']), 'kim@s.kr', k))).toEqual([false, false, false]);
    expect(can(open('ttMake'), 'kim@s.kr')).toBe(false);
    expect(deptOpens(open(['ttMake', 'ttMake', 'm365', 'duty', 3]), 'dabc')).toEqual(['duty', 'ttMake']);
  });
  it('권한 보호를 시작했으면 관리자가 저장한 것만 연다(설정 파일을 직접 고친 것은 버림)', () => {
    const base = open([]);
    const g = guardSnapshot(base);
    expect(g.deptOpens).toBeUndefined();
    expect(can(applyGuard(open(['ttMake']), g), 'kim@s.kr')).toBe(false);
    const g2 = mergeGuard(g, guardSnapshot(base), guardSnapshot(open(['ttMake'])));
    expect(g2.deptOpens).toEqual({ dabc: ['ttMake'] });
    expect(can(applyGuard(open(['ttMake', 'duty']), g2), 'kim@s.kr')).toBe(true);
    expect(can(applyGuard(open(['ttMake', 'duty']), g2), 'kim@s.kr', 'duty')).toBe(false);
    // 다른 관리자가 그사이 더한 것은 남고 내가 뺀 것만 빠진다
    expect(mergeGuard({ ...g2, deptOpens: { dabc: ['duty', 'ttMake'] } }, guardSnapshot(open(['ttMake'])), guardSnapshot(base)).deptOpens).toEqual({ dabc: ['duty'] });
    expect(mergeGuard(g2, guardSnapshot(open(['ttMake'])), guardSnapshot(base)).deptOpens).toBeUndefined();
    // 관계없는 칸을 저장해도 그대로
    expect(mergeGuard(g2, guardSnapshot(open(['ttMake'])), guardSnapshot(open(['ttMake'], { homonyms: [{ name: '가', email: 'a@s.kr' }] }))).deptOpens).toEqual({ dabc: ['ttMake'] });
  });
  it('두 관리자가 같은 부서에 거의 동시에 다른 기능을 열어도 둘 다 남고, 뺀 것만 빠진다', () => {
    const merge = (mine: string[], start: string[], latest: string[]): string[] => {
      const [m, b, l] = [open(mine), open(start), open(latest)];
      return deptOpens(withListMerge(mergeChanged(m, b, l), m, b, l), 'dabc');
    };
    expect(merge(['duty'], [], ['ttMake'])).toEqual(['duty', 'ttMake']);
    expect(merge([], ['duty'], ['duty', 'ttMake'])).toEqual(['ttMake']);
    expect(merge(['ttMake'], ['ttMake'], [])).toEqual([]);
    const [m, b] = [open(['duty']), settings()];
    expect(deptOpens(withListMerge(mergeChanged(m, b, b), m, b, b), 'dabc')).toEqual(['duty']);
  });
  it('보호값 파일을 읽고, 확인 창에 부서 이름으로 보이고, 믿지 못한 파일에서는 둘 다 있는 것만 받는다', () => {
    const s = open(['ttMake']);
    const rec = parseRoleRecord(JSON.parse('{"v":2,"roles":{"admins":[]},"guard":{"deptOpens":{"dabc":["ttMake",3],"__proto__":["x"],"none":[]}}}'));
    expect(rec && rec.guard && rec.guard.deptOpens).toEqual({ dabc: ['ttMake'] });
    expect(guardSummary(s).join('\n')).toContain('부서 선생님께 연 담당자용 기능: 교무부(ttMake)');
    expect(guardDiffLines(s, guardSnapshot(open([]))).join('\n')).toContain('교무부에 ttMake 더함');
    expect(adoptableGuard(open(['ttMake', 'duty']), guardSnapshot(s), []).guard.deptOpens).toEqual({ dabc: ['ttMake'] });
    expect(adoptableGuard(s, guardSnapshot(open([])), []).guard.deptOpens).toBeUndefined();
  });
});

describe('부서 id', () => {
  it('없는 id를 붙이고, 겹치는 id는 새로 만든다', () => {
    const out = withDeptIds([{ name: 'a', people: [] }, { id: 'dx1', name: 'b', people: [] }, { id: 'dx1', name: 'c', people: [] }]);
    expect(out[1].id).toBe('dx1');
    expect(out[0].id && validId(out[0].id)).toBeTruthy();
    expect(out[2].id).not.toBe('dx1');
    expect(new Set(out.map((d) => d.id)).size).toBe(3);
  });
  it('파일 이름에 못 쓰는 id는 바꾼다', () => {
    expect(validId('../x')).toBe(false);
    expect(withDeptIds([{ id: '../x', name: 'a', people: [] }])[0].id).not.toBe('../x');
  });
});

describe('부서 자료 파일', () => {
  it('빈 값·깨진 값은 빈 자료', () => {
    expect(cleanDept(undefined)).toEqual(emptyDept());
    expect(cleanDept([1, 2])).toEqual(emptyDept());
    expect(cleanDept({ notices: 'x', duties: {} })).toEqual(emptyDept());
  });
  it('제목·내용 없는 공지와 이름 없는 줄은 버린다', () => {
    const d = cleanDept({
      notices: [{ id: 'a', title: '', body: '' }, { id: 'b', title: 't', at: '2026-01-01' }, { title: 'id 없음' }],
      duties: [{ id: 'r', name: '' }, { id: 's', name: '김', work: '교육과정' }]
    });
    expect(d.notices.map((n) => n.id)).toEqual(['b']);
    expect(d.notices[0].by).toBe('(이름 없음)');
    expect(d.duties.map((r) => r.id)).toEqual(['s']);
  });
  it('모르는 타일 숨김·이상한 바로가기는 버린다', () => {
    const d = cleanDept({ hidden: { notice: true, evil: true }, links: ['chat', 'chat', '<x>', 3] });
    expect(d.hidden).toEqual({ notice: true });
    expect(d.links).toEqual(['chat']);
  });
  it('공지는 고정 먼저, 그다음 최근 것', () => {
    const l = sortNotices([
      { id: '1', title: 'a', body: '', by: '', email: '', at: '2026-01-01' },
      { id: '2', title: 'b', body: '', by: '', email: '', at: '2026-03-01' },
      { id: '3', title: 'c', body: '', by: '', email: '', at: '2025-01-01', pin: true }
    ]);
    expect(l.map((n) => n.id)).toEqual(['3', '2', '1']);
  });
  it('저장은 최신 파일에 내 변경만 얹는다(그사이 다른 분의 공지를 지우지 않음)', () => {
    const latest = cleanDept({ notices: [{ id: 'other', title: '다른 분 공지', at: '2026-01-02' }] });
    const next = applyOp(latest, (d) => ({ ...d, notices: [{ id: 'mine', title: '내 공지', body: '', by: '나', email: 'me', at: '2026-01-03' }].concat(d.notices) }), '나');
    expect(next.notices.map((n) => n.id)).toEqual(['mine', 'other']);
    expect(next.updatedBy).toBe('나');
  });
});

describe('업무 분장', () => {
  it('확인 상태', () => {
    expect(dutyState({ id: '1', name: 'a', email: 'a@s.kr', work: '' })).toBe('none');
    expect(dutyState({ id: '1', name: 'a', email: 'a@s.kr', work: 'x' })).toBe('todo');
    expect(dutyState({ id: '1', name: 'a', email: 'a@s.kr', work: 'x', okAt: 't', okWork: 'x' })).toBe('ok');
    expect(dutyState({ id: '1', name: 'a', email: 'a@s.kr', work: 'y', okAt: 't', okWork: 'x' })).toBe('changed');
  });
  it('부서 인원에 맞춰 빠진 분만 더하고 있던 줄은 그대로', () => {
    const rows = syncDutyRows([{ id: '1', name: '김교무', email: 'KIM@s.kr', work: '교육과정' }], [{ name: '김교무', email: 'kim@s.kr' }, { name: '이교무', email: 'lee@s.kr' }]);
    expect(rows.map((r) => r.name)).toEqual(['김교무', '이교무']);
    expect(rows[0].work).toBe('교육과정');
  });
});

describe('관리·새 학년도·인수인계에 들어 있다', () => {
  it('관리 탭에 부서 공간이 있다', () => {
    expect(FEATURE_TABS.admin.some((t) => t.key === 'deptSpaces')).toBe(true);
  });
  it('새 학년도 체크리스트에 부서 공간 항목이 있다', () => {
    expect(YEAR_STEPS.some((s) => s.go && s.go.tab === 'deptSpaces')).toBe(true);
  });
  it('켠 부서의 부서 관리자가 담당자 목록(인수인계 문서)에 나온다', () => {
    const rows = roleRows({} as never, { settings: settings() });
    const r = rows.find((x) => x.key === 'deptSpaces.dabc');
    expect(r && r.list.map((p) => p.name)).toEqual(['최부장']);
    expect(rows.some((x) => x.key === 'deptSpaces.dinfo')).toBe(false);
    const after = r!.apply(settings(), [{ name: '새부장', email: 'new@s.kr' }]);
    expect(after.deptSpaces!.dabc.on).toBe(true);
    expect(after.deptSpaces!.dabc.managers).toEqual([{ name: '새부장', email: 'new@s.kr' }]);
  });
  it('부서 관리자 알림 링크는 그 부서 공간', () => {
    expect(managerFeature('deptSpaces.dabc')).toBe('dept:dabc');
  });
});

describe('2회차: 동시 저장·확인·새 학년도', () => {
  const rows = (): IDutyRow[] => [
    { id: 'a', name: '김', email: 'kim@s.kr', work: '교육과정' },
    { id: 'b', name: '이', email: 'lee@s.kr', work: '학적' },
    { id: 'c', name: '겸임', work: '시간표' }
  ];
  it('본 업무와 지금 업무가 같을 때만 확인', () => {
    const d = { ...emptyDept(), duties: rows() };
    expect(confirmDuty(d, 'KIM@s.kr', '교육과정', 't').ok).toBe(true);
    expect(confirmDuty(d, 'kim@s.kr', '옛 업무', 't').ok).toBe(false);
    expect(confirmDuty(d, '', '시간표', 't').ok).toBe(false);
  });
  it('내 메일이 비면 계정 없는 줄을 내 줄로 잡지 않는다', () => {
    expect(myDutyRow(rows(), '')).toBeUndefined();
  });
  it('확인 수는 업무와 계정이 있는 줄만', () => {
    const r = rows();
    r[0].okAt = 't';
    r[0].okWork = '교육과정';
    expect(dutyCounts(r)).toEqual({ ok: 1, need: 2 });
    expect(dutyState(r[2])).toBe('noAccount');
  });
  it('표 저장은 내가 바꾼 줄만 얹는다(남이 더한 줄·확인은 그대로)', () => {
    const start = rows();
    const latest = rows().concat({ id: 'd', name: '박', email: 'park@s.kr', work: '남이 더함' });
    latest[1] = { ...latest[1], okAt: 't', okWork: '학적' };
    const mine = [{ ...start[0], work: '교육과정·평가' }, start[1]];
    const out = mergeDutyRows(latest, start, mine);
    expect(out.map((r) => r.id)).toEqual(['a', 'b', 'd']);
    expect(out[0].work).toBe('교육과정·평가');
    expect(out[1].okAt).toBe('t');
  });
  it('남이 지운 줄은 손대지 않았으면 되살리지 않는다', () => {
    const start = rows();
    const latest = rows().filter((r) => r.id !== 'b');
    expect(mergeDutyRows(latest, start, start).map((r) => r.id)).toEqual(['a', 'c']);
  });
  it('확인 모두 다시 받기·지난 공지 지우기(고정은 남김)', () => {
    const d = { ...emptyDept(), duties: [{ id: 'a', name: '김', email: 'k', work: 'x', okAt: 't', okWork: 'x' }] };
    expect(resetConfirms(d).duties[0].okAt).toBeUndefined();
    const n = { ...emptyDept(), notices: [
      { id: '1', title: '옛', body: '', by: '', email: '', at: '2026-03-01T00:00:00Z' },
      { id: '2', title: '고정', body: '', by: '', email: '', at: '2026-03-01T00:00:00Z', pin: true },
      { id: '3', title: '새', body: '', by: '', email: '', at: '2027-03-02T00:00:00Z' }
    ] };
    expect(clearOldNotices(n, '2027-03-01').notices.map((x) => x.id)).toEqual(['2', '3']);
  });
  it('처음 화면 표시: 본 뒤 올라온 남의 공지 수, 내 업무 확인 필요', () => {
    const d = { ...emptyDept(), notices: [
      { id: '1', title: 'a', body: '', by: '', email: 'other@s.kr', at: '2026-03-02' },
      { id: '2', title: 'b', body: '', by: '', email: 'kim@s.kr', at: '2026-03-03' },
      { id: '3', title: 'c', body: '', by: '', email: 'other@s.kr', at: '2026-02-01' }
    ], duties: rows() };
    expect(deptBadge(d, 'kim@s.kr', '2026-03-01')).toEqual({ fresh: 1, confirm: true });
    expect(deptBadge(d, 'nobody@s.kr', undefined)).toEqual({ fresh: 3, confirm: false });
  });
  it('공지가 너무 많으면 고정 공지는 남긴다', () => {
    const many = Array.from({ length: 205 }, (_, i) => ({ id: `n${i}`, title: 't', at: `2026-01-01T00:00:${String(i % 60).padStart(2, '0')}Z`, pin: i === 0 }));
    const d = cleanDept({ notices: many });
    expect(d.notices.length).toBe(200);
    expect(d.notices.some((n) => n.id === 'n0')).toBe(true);
  });
  it('번호가 없어진 부서는 같은 이름의 옛 번호를 이어 받는다', () => {
    const s = settings({ deptSpaces: { dabc: { on: true, name: '교무부' } } });
    const out = withDeptIds([{ name: '교무부', people: [] }, { name: '새부서', people: [] }], idsByName(s));
    expect(out[0].id).toBe('dabc');
    expect(out[1].id).not.toBe('dabc');
  });
});

describe('2회차 검토 반영', () => {
  it('숨긴 기능은 처음 화면 표시도 끈다', () => {
    const d = { ...emptyDept(), hidden: { notice: true, duties: true }, notices: [{ id: '1', title: 'a', body: '', by: '', email: 'o@s.kr', at: '2026-03-02' }], duties: [{ id: 'a', name: '김', email: 'kim@s.kr', work: 'x' }] };
    expect(deptBadge(d, 'kim@s.kr', undefined)).toEqual({ fresh: 0, confirm: false });
  });
  it('지난 공지 지우기는 이 기기 날짜로 비교한다', () => {
    const at = new Date();
    at.setHours(0, 30, 0, 0);
    const today = new Date();
    const iso = `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, '0')}-${String(today.getDate()).padStart(2, '0')}`;
    const n = { ...emptyDept(), notices: [{ id: '1', title: '오늘 새벽', body: '', by: '', email: '', at: at.toISOString() }] };
    expect(clearOldNotices(n, iso).notices.length).toBe(1);
  });
  it('두 관리자가 같은 선생님 줄을 동시에 더해도 한 줄만', () => {
    const latest: IDutyRow[] = [{ id: 'x1', name: '김', email: 'kim@s.kr', work: '' }];
    const mine: IDutyRow[] = [{ id: 'y1', name: '김', email: 'KIM@s.kr', work: '' }];
    expect(mergeDutyRows(latest, [], mine).map((r) => r.id)).toEqual(['x1']);
  });
});
