import { IAppSettings } from './config';
import { applyOp, cleanDept, deptSpaces, dutyState, emptyDept, isDeptManager, isDeptMember, myDeptSpaces, sortNotices, syncDutyRows, validId, withDeptIds } from './deptSpace';
import { roleRows } from './roles';
import { YEAR_STEPS } from './yearChecklist';
import { FEATURE_TABS } from './guides';
import { managerFeature } from './handover';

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
    expect(myDeptSpaces(settings(), 'lee@s.kr', false).map((d) => d.name)).toEqual(['교무부']);
    expect(myDeptSpaces(settings(), 'park@s.kr', false)).toEqual([]);
  });
  it('관리자는 켠 부서 모두', () => {
    expect(myDeptSpaces(settings(), 'x@s.kr', true).map((d) => d.id)).toEqual(['dabc']);
  });
  it('부서 관리자는 인원이 아니어도 부서 사람', () => {
    const d = deptSpaces(settings())[0];
    expect(isDeptMember(d, 'CHOI@s.kr')).toBe(true);
    expect(isDeptManager(d, 'choi@s.kr')).toBe(true);
    expect(isDeptManager(d, 'kim@s.kr')).toBe(false);
  });
  it('빈 이메일은 아무 부서에도 속하지 않는다', () => {
    const s = settings({ deptGroups: [{ id: 'dabc', name: '교무부', people: [{ name: '이름만' }] }] });
    expect(myDeptSpaces(s, '', false)).toEqual([]);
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
    expect(dutyState({ id: '1', name: 'a', work: '' })).toBe('none');
    expect(dutyState({ id: '1', name: 'a', work: 'x' })).toBe('todo');
    expect(dutyState({ id: '1', name: 'a', work: 'x', okAt: 't', okWork: 'x' })).toBe('ok');
    expect(dutyState({ id: '1', name: 'a', work: 'y', okAt: 't', okWork: 'x' })).toBe('changed');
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
