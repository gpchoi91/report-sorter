/**
 * 학생 비밀번호 변경 권한: 날짜·반·목록 규칙과 운영에 열고 닫는 스위치. 이름·계정은 모두 지어낸 값.
 */
import * as fs from 'fs';
import * as path from 'path';
import { CENTER_FOLDER } from './centerFolder';
import { AU_MARK, parseAuDescription } from './classPassword';
import { setAppEnv } from './env';
import { featureTabs, tabDefs } from './guides';
import { isStudentUpn } from './noStudentGroups';
import {
  IPwGrant,
  PW_AUDIT_ACTION,
  PW_GRANT_FILE,
  PW_GRANT_LIVE,
  PW_GRANT_NAME,
  PW_MARK,
  auditDetail,
  auditOfGrant,
  classesText,
  cleanGrantFile,
  dayStart,
  daysLeft,
  fromText,
  grantProblem,
  grantState,
  isoDay,
  monthsOf,
  myGrants,
  newGrantId,
  noticeOf,
  putGrant,
  pwGrantOpen,
  schoolYearEnd,
  secOf,
  spanEnd,
  studentsFor,
  untilText
} from './pwGrant';

const at = (d: string, t?: string): number => secOf(d, t)!;
const G = (o: Partial<IPwGrant> = {}): IPwGrant => ({
  id: 'abcdef1234',
  teachers: [{ name: '한여름', email: 'tch1@school.kr' }],
  classes: ['1-1'],
  from: at('2026-12-28', '08:00'),
  until: at('2026-12-29'),
  by: '관리',
  byMail: 'adm@school.kr',
  at: '',
  ...o
});
const ALL = [1, 2, 3].reduce((a: string[], g) => a.concat(Array.from({ length: g === 3 ? 11 : 10 }, (_, i) => `${g}-${i + 1}`)), []);
const NOW = at('2026-12-25', '14:00');

afterEach(() => setAppEnv('production'));

describe('운영에 열고 닫기', () => {
  it('스위치를 끄면 두 탭이 어디에도 없음', () => {
    jest.isolateModules(() => {
      jest.doMock('./pwGrant', () => ({ ...jest.requireActual<object>('./pwGrant'), pwGrantOpen: () => false }));
      // eslint-disable-next-line @typescript-eslint/no-require-imports
      const g = require('./guides') as { tabDefs: typeof tabDefs; featureTabs: typeof featureTabs };
      expect(g.tabDefs('lookup').map((t) => t.key)).not.toContain('password');
      expect(g.tabDefs('admin').map((t) => t.key)).not.toContain('pwGrants');
      expect(g.featureTabs('lookup').map((t) => t.key)).not.toContain('password');
    });
    jest.dontMock('./pwGrant');
  });
  it.each(['production', 'test'] as const)('%s: 열려 있음(2.4.19부터), 탭은 한눈에 보기 바로 오른쪽', (env) => {
    setAppEnv(env);
    expect(PW_GRANT_LIVE).toBe(true);
    expect(pwGrantOpen()).toBe(true);
    const keys = featureTabs('lookup').map((t) => t.key);
    // 한눈에 보기 바로 오른쪽(사용자 요청)
    expect(keys[keys.indexOf('overview') + 1]).toBe('password');
    // 관리자가 예전에 순서를 저장해 두었어도 한눈에 보기 바로 오른쪽
    const old = featureTabs('lookup', { tabs: { lookup: { order: ['overview', 'student', 'class', 'course', 'club', 'grid', 'status', 'homeroom'] } } } as never).map((t) => t.key);
    expect(old.slice(0, 2)).toEqual(['overview', 'password']);
    expect(tabDefs('admin').map((t) => t.key)).toContain('pwGrants');
  });
  it('화면은 닫힌 탭까지 든 FEATURE_TABS를 바로 그리지 않는다', () => {
    const dir = path.resolve(process.cwd(), 'src/webparts/reportSorter/components');
    fs.readdirSync(dir)
      .filter((f) => /\.tsx$/.test(f) && !/\.test\./.test(f))
      .forEach((f) => expect([f, /FEATURE_TABS(\.|\[)/.test(fs.readFileSync(path.join(dir, f), 'utf8'))]).toEqual([f, false]));
  });
  it('편의 기능 API(서버)는 이 기능을 모른다', () => {
    const dir = path.resolve(process.cwd(), 'api/src');
    const walk = (d: string): string[] => fs.readdirSync(d, { withFileTypes: true }).reduce((a: string[], e) => a.concat(e.isDirectory() ? walk(path.join(d, e.name)) : [path.join(d, e.name)]), []);
    walk(dir).forEach((f) => expect([f, /pwGrant|비밀번호 변경 권한|passwordProfile/.test(fs.readFileSync(f, 'utf8'))]).toEqual([f, false]));
  });
});

describe('이름과 자리', () => {
  it('권한 파일은 관리자만 고치는 폴더, 담임용 표시와 섞이지 않음', () => {
    expect(PW_GRANT_FILE).toBe(`${CENTER_FOLDER}/${PW_GRANT_NAME}`);
    expect(PW_MARK.indexOf(AU_MARK)).toBe(-1);
    // 담임 권한 맞추기(앱·실행기)가 임시 권한 관리 단위를 자기 것으로 보지 않음
    expect(parseAuDescription(`${PW_MARK} abcdef1234 1798000000`)).toBeUndefined();
  });
});

describe('기간', () => {
  it('하루·이틀·일주일·한 달은 시작하는 날부터 세고 밤 12시에 끝남', () => {
    const f = at('2026-12-28', '08:00');
    expect(spanEnd(f, 'd1')).toBe(at('2026-12-29'));
    expect(spanEnd(f, 'd2')).toBe(at('2026-12-30'));
    expect(spanEnd(f, 'w1')).toBe(at('2027-01-04'));
    expect(spanEnd(f, 'm1')).toBe(at('2027-01-28'));
    expect(spanEnd(at('2027-01-31', '09:00'), 'm1')).toBe(at('2027-02-28'));
    expect(untilText(spanEnd(f, 'd1'))).toBe('12월 28일(월) 밤 12시');
    expect(fromText(f)).toBe('12월 28일(월) 오전 8시');
    expect(fromText(at('2026-12-28', '13:30'))).toBe('12월 28일(월) 오후 1시 30분');
  });
  it('기기 시간대와 상관없이 한국 날짜', () => {
    expect(isoDay(Date.UTC(2026, 11, 25, 15, 0) / 1000)).toBe('2026-12-26');
    expect(isoDay(dayStart(NOW))).toBe('2026-12-25');
    expect(secOf('2026-02-30')).toBeUndefined();
    expect(secOf('2026-12-28', '25:00')).toBeUndefined();
    expect(secOf('')).toBeUndefined();
  });
  it('남은 날·상태', () => {
    expect(daysLeft(at('2026-12-26'), NOW)).toBe(0);
    expect(daysLeft(at('2027-01-01'), NOW)).toBe(6);
    const g = G();
    expect(grantState(g, g.from - 1)).toBe('wait');
    expect(grantState(g, g.from)).toBe('on');
    expect(grantState(g, g.until - 1)).toBe('on');
    expect(grantState(g, g.until)).toBe('over');
    expect(grantState({ ...g, ended: g.from - 5 }, NOW)).toBe('cancelled');
    expect(grantState({ ...g, ended: g.from + 5 }, NOW)).toBe('ended');
  });
  it('학년도 끝(3월 1일)', () => {
    expect(schoolYearEnd(NOW)).toBe(at('2027-03-01'));
    expect(schoolYearEnd(at('2027-02-28', '23:59'))).toBe(at('2027-03-01'));
    expect(schoolYearEnd(at('2027-03-01'))).toBe(at('2028-03-01'));
  });
});

describe('저장 전 확인', () => {
  const p = (o: Partial<IPwGrant>, now: number = NOW): string | undefined => grantProblem(G(o), now, isStudentUpn);
  it('맞으면 없음', () => expect(p({})).toBeUndefined());
  it('빠진 것·틀린 것', () => {
    expect(p({ teachers: [] })).toContain('선생님');
    expect(p({ teachers: [{ name: '가나', email: '' }] })).toContain('이메일');
    expect(p({ teachers: [{ name: '다라', email: '26_10101@school.kr' }] })).toContain('학생 계정');
    expect(p({ classes: [] })).toContain('반을');
    expect(p({ until: G().from })).toContain('빠릅니다');
    expect(p({ from: at('2026-12-25', '23:30'), until: at('2026-12-26') })).toContain('한 시간');
    expect(p({ until: at('2027-01-29') })).toContain('31일');
    expect(p({ until: at('2027-01-28') })).toBeUndefined();
    expect(p({ from: at('2027-02-20'), until: at('2027-03-02') })).toContain('3월 1일');
    expect(p({ from: NaN })).toContain('날짜');
  });
});

describe('반 글', () => {
  it.each([
    [ALL, '전체 학년'],
    [ALL.filter((k) => k[0] === '1'), '1학년 전체'],
    [ALL.filter((k) => k[0] !== '3'), '1학년 전체, 2학년 전체'],
    [['1-1', '1-2', '1-3', '1-4', '1-5'], '1학년 1반~5반'],
    [['2-10', '2-1', '2-2', '1-3'], '1학년 3반, 2학년 1반·2반·10반'],
    [[], '고른 반 없음']
  ])('%j', (l, t) => expect(classesText(l as string[], ALL)).toBe(t));
});

describe('목록 파일', () => {
  it('이상한 줄은 버리고 같은 id는 하나만', () => {
    const f = cleanGrantFile({ grants: [G(), G(), G({ id: '../x' }), G({ id: 'zzzzzz', until: 1 }), G({ id: 'yyyyyy', teachers: [] }), null, 3], students: { '1-1': ['A@school.kr', 5], x: ['q@school.kr'] } });
    expect(f.grants.map((g) => g.id)).toEqual(['abcdef1234']);
    expect(f.students).toEqual({ '1-1': ['a@school.kr'] });
    expect(cleanGrantFile(undefined)).toEqual({ v: 1, grants: [], students: {} });
  });
  it('id는 실행기가 받는 모양', () => {
    for (let i = 0; i < 50; i++) expect(newGrantId()).toMatch(/^[a-z0-9]{10}$/);
  });
  it('얹기: 바꾸면 하나로, 오래된 것은 뺌', () => {
    const f = cleanGrantFile({ grants: [G(), G({ id: 'oldold', from: at('2026-04-01'), until: at('2026-04-02') })] });
    const n = putGrant(f, G({ why: '새' }), NOW);
    expect(n.grants.map((g) => [g.id, g.why])).toEqual([['abcdef1234', '새']]);
  });
  it('남은 권한의 반 학생만, 계정 없는 학생은 빼고', () => {
    const roster = [
      { grade: 1, cls: 1, email: 'B@school.kr' },
      { grade: 1, cls: 1, email: 'a@school.kr' },
      { grade: 1, cls: 1 },
      { grade: 1, cls: 2, email: 'c@school.kr' }
    ];
    expect(studentsFor([G(), G({ classes: ['1-2'], ended: 5 })], roster, NOW)).toEqual({ '1-1': ['a@school.kr', 'b@school.kr'] });
  });
});

describe('선생님 화면', () => {
  const n = noticeOf({ v: 1, grants: [G(), G({ id: 'bbbbbb', teachers: [{ name: '윤', email: 'tch2@school.kr' }] })], students: {} }, NOW, '');
  it('내 권한이고 지금이 기간 안일 때만', () => {
    const f = G().from;
    expect(myGrants(n, ['TCH1@school.kr'], f).map((g) => g.id)).toEqual(['abcdef1234']);
    expect(myGrants(n, ['tch1@school.kr'], f - 1)).toEqual([]);
    expect(myGrants(n, ['tch1@school.kr'], G().until)).toEqual([]);
    expect(myGrants(n, ['tch3@school.kr', undefined], f)).toEqual([]);
    expect(myGrants(n, ['', undefined], f)).toEqual([]);
  });
  it('망가진 안내 파일이면 없음', () => {
    [undefined, null, 5, {}, { grants: 3 }, { grants: [null, {}, { emails: 'x', from: 1, until: 9e9, classes: ['1-1'] }] }].forEach((x) => expect(myGrants(x, ['tch1@school.kr'], NOW)).toEqual([]));
  });
});

describe('바꾼 기록', () => {
  it('반 전체는 줄여 적고, 이름·비밀번호는 없음', () => {
    const d = auditDetail(['abcdef1234'], [{ cls: '1-1', sid: '10101' }, { cls: '1-1', sid: '10102' }, { cls: '1-2', sid: '10203' }], { '1-1': 2, '1-2': 5 }, 1);
    expect(d).toBe('권한 abcdef1234: 1-1 모두(2명), 10203 / 실패 1');
    const e = [{ action: PW_AUDIT_ACTION, detail: d }, { action: PW_AUDIT_ACTION, detail: '권한 xyzxyz,abcdef1234: 10101' }, { action: '다른 일', detail: d }, { action: PW_AUDIT_ACTION, detail: '권한 zabcdef1234: 1' }];
    expect(auditOfGrant(e, 'abcdef1234').length).toBe(2);
  });
  it('걸친 달', () => {
    expect(monthsOf(G({ from: at('2026-12-28'), until: at('2027-01-28') }), at('2027-02-10'))).toEqual(['2026-12', '2027-01']);
    expect(monthsOf(G(), NOW)).toEqual(['2026-12']);
    expect(monthsOf(G({ from: at('2026-12-31'), until: at('2027-01-31') }), at('2027-01-01', '01:00'))).toEqual(['2026-12', '2027-01']);
  });
});
