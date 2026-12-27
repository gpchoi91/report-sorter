/**
 * 명단 학년도 표(2회차 R2F-1·R2F-4·R2H-4): 봉사활동·우리 반(반 기록), 과제, 사진, 비밀번호 권한, 동아리·내보내기가
 * 1월, 2월 명단 바꾸기 전·뒤, 3월 바꾸기 전·뒤, 5월에 모두 같은 학년도를 쓰는지 굳힌다. 학년도가 갈리면 다른 학생의 자료가 보이거나 저장된다.
 * 이름·주소는 지어낸 값.
 */
jest.mock('uuid', () => ({ v4: () => 'u' }));

import * as fs from 'fs';
import * as path from 'path';
import { clubYearOf } from '../components/ClubInput';
import { classLockNote, lockAllClassFiles } from './classFileLock';
import { IRosterYearData, rosterFileYearFor, rosterYearFor, studentClubRoster } from './clubRoster';
import { DEFAULT_CONFIG, IAppData } from './config';
import { ICenterFolderDeps } from './centerFolder';
import { Graph } from './graph';
import { accountRosterYear } from './midYear';
import { rosterRecordYearOf, rosterSheetYearOf } from './myClass';
import { keepStudents, rosterMoved } from './pwGrant';
import { exportScope, buildStudentExport } from './studentExport';
import { photoYearOf } from './studentPhotos';
import { workSchoolYear } from './teamsWork';

type Rows = { grade: number; cls: number; num: number; email?: string }[];
/** 2학년 1반 네 명. yy: 계정 앞자리(''면 계정 없음), up: 계정 속 학번이 지난해(1학년) 것 */
const roster = (yy: string, up: boolean = false): Rows => [1, 2, 3, 4].map((n) => ({ grade: 2, cls: 1, num: n, ...(yy ? { email: `${yy}_${up ? 1 : 2}010${n}@x.kr` } : {}) }));
const h = (year: number, parts: string[], more: object = {}): object => ({ at: '2027-02-20T01:00:00.000Z', by: 'x', year, status: 'done', parts, backups: [], ...more });
const LIST = ['학생 명단'];
const ENROLL = ['수업(수강)'];
const D = (hist: object[], rosterYear: number | undefined, students: Rows, more: object = {}): IRosterYearData => ({ settings: { newYear: { history: hist } }, rosterYear, students, ...more }) as unknown as IRosterYearData;
const at = (d: string): Date => new Date(`${d}T10:00:00`);
const JAN = '2027-01-15';
const FEB = '2027-02-25';
const MAR = '2027-03-03';
const MAY = '2027-05-10';

/** 비밀번호 권한 화면(AdminPwGrants)이 쓰는 값과 같은 식 */
const pwYear = (d: IRosterYearData, now: Date): number | undefined => {
  const r = rosterYearFor(d, now);
  return r.guess ? undefined : rosterSheetYearOf(r);
};
/** [반 기록, 과제, 사진, 비밀번호 권한] */
const years = (d: IRosterYearData, day: string): (number | undefined)[] => [rosterRecordYearOf(rosterYearFor(d, at(day))), workSchoolYear(d, at(day)), photoYearOf(d, at(day)), pwYear(d, at(day))];
const all = (y: number): number[] => [y, y, y, y];

describe('명단 학년도 표: 모든 기능이 같은 학년도', () => {
  it('바꾸기 전(명단 2026): 수강만 올린 기록이 있든 없든, 새 학년도 수강을 먼저 바꿨든 5월까지 2026', () => {
    const cases: { [name: string]: IRosterYearData } = {
      '기록 없음': D([], 2026, roster('26')),
      // R2F-1: 전입생 수강을 앱에서 한 번이라도 올린 학교(고치기 전 3월: 반 기록·과제 2027, 사진 2026)
      '2026 수강만 올린 기록': D([h(2026, ENROLL)], 2026, roster('26')),
      '2027 수강만 먼저 바꿈': D([h(2027, ENROLL)], 2027, roster('26')),
      // 처음 쓰는 학교: 바꾸기 기록도 수강 학년도 칸도 없지만 학생 계정이 말해 줌
      '처음 쓰는 학교(계정 있음)': D([], undefined, roster('26')),
      // 버전 기록으로 지난 명단을 되살림: 사진만 2026, 나머지는 2027이었음
      '명단을 바꾼 뒤 버전 기록으로 되살림': D([h(2027, LIST)], 2027, roster('26'))
    };
    Object.keys(cases).forEach((k) => [JAN, FEB, MAR, MAY].forEach((day) => expect([k, day, ...years(cases[k], day)]).toEqual([k, day, ...all(2026)])));
  });
  it('바꾼 뒤(명단 2027): 2월부터 2027, 계정 주소가 아직 지난해여도 2027', () => {
    const cases: { [name: string]: IRosterYearData } = {
      '앱에서 바꿈(계정 27_)': D([h(2027, LIST)], 2027, roster('27')),
      '앱에서 바꿈(계정은 아직 26_옛학번)': D([h(2027, LIST), h(2026, ENROLL)], 2026, roster('26', true)),
      '앱에서 바꿈(계정 칸 빔)': D([h(2027, LIST)], 2026, roster('')),
      // 앱 밖에서 엑셀로 바꿈(기록 없음, 수강 시트는 옛것): 사진만 2027이었음
      '앱 밖에서 바꿈(계정 27_)': D([], 2026, roster('27'))
    };
    Object.keys(cases).forEach((k) => [FEB, MAR, MAY].forEach((day) => expect([k, day, ...years(cases[k], day)]).toEqual([k, day, ...all(2027)])));
  });
  it('계정이 없으면: 지난 학년도 수강만 올린 기록이면 3월에도 2026(학생 명단은 그보다 새것일 수 없음)', () => {
    const d = D([h(2026, ENROLL)], 2026, roster(''));
    expect(rosterYearFor(d, at(MAR))).toEqual({ year: 2027, stale: 2026 });
    expect([years(d, MAR), years(d, MAY)]).toEqual([all(2026), all(2026)]);
    // 기록·계정·수강 학년도가 모두 없는 처음 쓰는 학교, 새 학년도 수강만 바꾼 학교: 3·4월은 짐작이라 달력대로, 사진·비밀번호 견주기는 하지 않음
    [D([], undefined, roster('')), D([h(2027, ENROLL)], 2027, roster(''))].forEach((x) => {
      expect(rosterYearFor(x, at(MAR))).toEqual({ year: 2027, stale: 2026, guess: true });
      expect(years(x, MAR)).toEqual([2027, 2027, undefined, undefined]);
      expect(years(x, FEB)).toEqual([2026, 2026, undefined, 2026]);
    });
  });
  it('계정 몇 줄이 우연히 맞은 것으로 바꾸기 기록을 뒤집지 않는다', () => {
    const few = roster('').map((s, i) => (i ? s : { ...s, email: '26_20101@x.kr' }));
    expect(accountRosterYear(few)).toBe(2026);
    expect(accountRosterYear(few, 2027)).toBeUndefined();
    expect(years(D([h(2027, LIST)], 2027, few), MAR)).toEqual(all(2027));
  });
  it('이 창에서 방금 바꾸거나 되돌리면 파일 학년도는 기록으로(기억한 명단은 옛것), 우리 반 등은 기억한 명단 그대로', () => {
    const loadedAt = Date.parse('2027-02-25T00:00:00Z');
    const swapped = D([h(2027, LIST, { at: '2027-02-25T00:30:00.000Z' })], 2026, roster('26'), { loadedAt });
    expect(rosterSheetYearOf(rosterFileYearFor(swapped, at(FEB)))).toBe(2027);
    expect(rosterSheetYearOf(rosterYearFor(swapped, at(FEB)))).toBe(2026);
    expect(studentClubRoster({} as Graph, DEFAULT_CONFIG, { rosterDriveId: 'd', ...swapped }, at(FEB)).year).toBe(2027);
    const back = D([h(2027, LIST, { rolledBackAt: '2027-02-25T00:40:00.000Z' })], 2027, roster('27'), { loadedAt });
    expect(rosterSheetYearOf(rosterFileYearFor(back, at(FEB)))).toBe(2026);
    // 새로 연 뒤에는 둘이 같다
    const fresh = D([h(2027, LIST)], 2027, roster('27'), { loadedAt });
    expect(rosterFileYearFor(fresh, at(FEB))).toEqual(rosterYearFor(fresh, at(FEB)));
  });
});

it('비밀번호 권한: 수강만 올린 기록이 있어도 명단이 바뀐 것을 알아 남은 1-3 권한의 학생을 바꾸지 않는다(R2F-1)', () => {
  const now = Math.floor(Date.parse('2027-02-26T01:00:00Z') / 1000);
  const g = { id: 'abcdef1', teachers: [{ name: '가온담', email: 't@x.kr' }], classes: ['2-1'], from: now - 86400, until: now + 86400, by: 'a', byMail: 'a@x.kr', at: '' };
  const f0 = { v: 1 as const, grants: [g], students: {} };
  const before = D([h(2026, ENROLL)], 2026, roster('26'));
  const after = D([h(2027, LIST.concat(ENROLL)), h(2026, ENROLL)], 2027, roster('27'));
  const f1 = { ...f0, ...keepStudents(f0, [g], before.students as Rows, now, pwYear(before, at(FEB))) };
  expect(f1.rosterYear).toBe(2026);
  expect(rosterMoved(f1, pwYear(after, at(FEB)), now)).toBe(true);
  expect(keepStudents(f1, [g], after.students as Rows, now, pwYear(after, at(FEB))).students).toEqual(f1.students);
  // 화면이 이 식을 쓰는지
  const src = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/AdminPwGrants.tsx'), 'utf8');
  expect(src).toContain('const rosterYear = ry.guess ? undefined : rosterSheetYearOf(ry);');
});

describe('R2H-4·R2F-4 3월에 명단을 바꾸기 전 동아리·재학생 정보 엑셀', () => {
  afterEach(() => jest.useRealTimers());
  it('동아리는 명단 학년도, 새 학년도 앞자리 계정만 고르면 새 학년도 편성', () => {
    jest.useFakeTimers().setSystemTime(at(MAR));
    const d = D([], 2026, roster('26'));
    expect(clubYearOf(d)).toBe(2026);
    expect(clubYearOf(d, ['26', '26'])).toBe(2026);
    // 27_새학번 학생을 2026 명단 칸에 적으면 다른 학생 칸이 된다
    expect(clubYearOf(d, ['27', '27'])).toBe(2027);
    expect(clubYearOf(d, ['26', '27'])).toBe(2026);
    expect(clubYearOf(d, [''])).toBe(2026);
    expect(clubYearOf(D([h(2027, LIST)], 2027, roster('27')), ['27'])).toBe(2027);
  });
  it('엑셀은 우리 반과 같은 2026 폴더를 읽고 이름도 2026학년도', async () => {
    const seen: string[] = [];
    const graph = new Proxy({} as Graph, {
      get: (_t, k) =>
        k === 'then'
          ? undefined
          : async (...a: unknown[]): Promise<unknown> => {
              seen.push(a.map(String).join(' '));
              if (k === 'childAt' || k === 'getItemByPath') return undefined;
              throw Object.assign(new Error('404'), { status: 404 });
            }
    });
    const data = {
      ...D([], 2026, roster('26')),
      settingsLoc: { driveId: 'D', path: 'S', folderId: 'F' },
      students: roster('26').map((s) => ({ ...s, name: `가상${s.num}` })),
      homerooms: [{ grade: 2, cls: 1, teacherName: '담일' }],
      me: { id: 'm', displayName: '담일' }
    } as unknown as IAppData;
    expect(exportScope(DEFAULT_CONFIG, data).kind).toBeTruthy();
    const r = await buildStudentExport(graph, DEFAULT_CONFIG, data, at(MAR), { kind: 'all' });
    expect(r.name).toBe('2026학년도 재학생 정보(2027-03-03).xlsx');
    const detail = seen.filter((x) => /학생 상세/.test(x));
    expect(detail.length).toBeGreaterThan(0);
    expect(detail.every((x) => x.indexOf('2026학년도') >= 0)).toBe(true);
    // 학적변동은 지난 학년도 명단에 반영하지 않는다(그대로)
    expect(r.notes.join(' ')).toContain('아직 지난 학년도');
  });
  it('수업·분반 조회의 동아리도 같은 학년도', () => {
    const src = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/LookupView.tsx'), 'utf8');
    expect(src).toContain('const year = rosterRecordYearOf(rosterYearFor(data));');
  });
});

describe('R2F-2 3월에 명단을 바꾸기 전 미리 올린 새 학년도 학생 정보 파일', () => {
  const drive = (log: string[]): ICenterFolderDeps =>
    ({
      call: async (_m: string, p: string): Promise<unknown> => {
        if (p.indexOf('$select=id,name,folder') >= 0) return { value: [{ name: '2026학년도', folder: {} }, { name: '2027학년도', folder: {} }] };
        if (/\?\$select=id$/.test(p) && !/%ED%95%99%EC%83%9D/.test(p)) return { id: 'M' };
        log.push(decodeURIComponent(p));
        throw Object.assign(new Error('404'), { status: 404 });
      },
      sp: async (): Promise<unknown> => ({})
    }) as unknown as ICenterFolderDeps;
  const loc = { driveId: 'D', path: 'x', folderId: 'F' };
  it('2026 파일은 그대로, 2027 파일은 관리자만으로 맞춘다. 안내는 담임 명단 탓을 하지 않는다', async () => {
    const log: string[] = [];
    const r = await lockAllClassFiles(drive(log), loc, 2026, ['boss@x'], undefined, undefined, undefined);
    expect(r.years).toEqual([2027]);
    expect(r.waitYears).toEqual([2026]);
    expect(log.some((x) => x.indexOf('2027학년도') >= 0)).toBe(true);
    const n = classLockNote({ ...r, oldRoster: 'sure' })!;
    expect(n.ok).toBe(true);
    expect(n.text).toBe('학교 명단이 아직 지난 학년도 것이라 2026학년도 학생 정보 파일 권한은 바꾸지 않고 그대로 두었습니다. 새 학년도 명단으로 바꾼 뒤 이 화면을 다시 열면 맞춥니다.');
    const maybe = classLockNote({ ...r, oldRoster: 'maybe' })!;
    expect(maybe.ok).toBe(false);
    expect(maybe.text).toContain('지난 학년도 것일 수 있어');
    expect(classLockNote(r)!.text).toContain('담임 명단을 읽지 못했거나');
  });
  it('화면은 지난 학년도 명단인 것을 확실히 알 때만 새 학년도 파일을 잠근다(2월에 미리 바꾼 때는 지금 학년도 파일을 그대로)', () => {
    const src = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/AdminMyClass.tsx'), 'utf8');
    expect(src).toContain("old === 'sure' ? undefined : currentSchoolYear()");
    expect(src).toContain('if (old) r.oldRoster = old;');
  });
});
