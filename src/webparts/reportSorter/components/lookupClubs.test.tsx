/**
 * @jest-environment jsdom
 */
/**
 * 수업·분반 조회 › 동아리, 우리 반 › 학생 표(2026-12-22). 가짜 자료만 쓴다(이름·계정은 지어낸 값)
 */
// exceljs 가 쓰는 uuid 는 ESM 이라 jest 에서 못 읽는다 → 가짜로 대체(myClassEdge.test.ts와 같음)
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));

import * as fs from 'fs';
import * as path from 'path';
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { AccountText, ClubText } from './ClubText';
import { ClubTab } from './LookupClubs';
import { IClubState, StudentClubLine } from './LookupView';
import { IClubRow } from '../services/myClass';
import { clubGroups } from '../services/clubView';
import { ITTStudent, ITimetable } from '../services/timetable';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
// 시험은 lib-commonjs에서 돌므로 저장소 뿌리에서 src를 읽는다(round11g3와 같음)
const read = (f: string): string => fs.readFileSync(path.join(__dirname, '../../../..', 'src/webparts/reportSorter/components', f), 'utf8');

const btn = (part: string): HTMLButtonElement | undefined => Array.from(document.body.querySelectorAll('button')).find((b) => (b.textContent || '').indexOf(part) >= 0) as HTMLButtonElement | undefined;

let root: Root | undefined;
/** Fluent 알림 막대는 글을 조금 뒤에 그린다 */
const flush = async (): Promise<void> => {
  for (let i = 0; i < 4; i++)
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 0));
    });
};
const mount = async (el: React.ReactElement): Promise<void> => {
  (globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
  const host = document.createElement('div');
  document.body.appendChild(host);
  root = createRoot(host);
  await act(async () => {
    root!.render(el);
  });
  await flush();
};
const redraw = async (el: React.ReactElement): Promise<void> => {
  await act(async () => {
    root!.render(el);
  });
  await flush();
};
const press = async (part: string): Promise<void> => {
  await act(async () => {
    btn(part)!.click();
  });
  await flush();
};
afterEach(() => {
  act(() => {
    if (root) root.unmount();
  });
  root = undefined;
  document.body.innerHTML = '';
});
const body = (): string => document.body.textContent || '';

const clubs: IClubRow[] = [
  { id: '10101', name: '가나다', club: '별빛부', teachers: [{ name: '김하나' }], place: '1-2반' },
  { id: '20101', name: '라마바', club: '별빛부', teachers: [{ name: '김하나' }], place: '1-2반' },
  { id: '10102', name: '사아자', club: '바람부', teachers: [] }
];
const st: ITTStudent = { id: '10101', grade: 1, cls: 1, num: 1, name: '가나다', email: '26_10101@school.example', courses: [] };
const tt = { courses: [], students: [st], byId: { '10101': st }, warnings: [] } as unknown as ITimetable;
const state = (x: Partial<IClubState> = {}): IClubState => ({ list: clubs, groups: clubGroups(clubs), retry: () => undefined, ...x });
const tab = (s: IClubState, more: Partial<React.ComponentProps<typeof ClubTab>> = {}): React.ReactElement => (
  <ClubTab tt={tt} state={s} filter="" setFilter={() => undefined} setSelected={() => undefined} openStudent={() => undefined} openClass={() => undefined} copy={async () => undefined} {...more} />
);

describe('수업·분반 조회 › 동아리', () => {
  it('동아리마다 선생님과 인원, 선생님이 비면 담당 교사 없음', async () => {
    await mount(tab(state()));
    expect(btn('별빛부')!.textContent).toBe('별빛부김하나2명');
    expect(btn('바람부')!.textContent).toBe('바람부담당 교사 없음1명');
  });
  it('고른 동아리의 선생님·수업 위치·학생. 수업 명단에 있는 학생은 눌러 학생 찾기로', async () => {
    const seen: string[] = [];
    await mount(tab(state(), { selected: '별빛부', openStudent: (s) => seen.push(s.id) }));
    expect(body()).toContain('담당 김하나 · 2명');
    expect(body()).toContain('수업 위치 1-2반');
    expect(Array.from(document.querySelectorAll('tbody tr')).map((r) => r.textContent)).toEqual(['110101가나다', '220101라마바']);
    await press('가나다');
    expect(seen).toEqual(['10101']);
    expect(btn('라마바')).toBeUndefined();
    await redraw(tab(state(), { selected: '바람부' }));
    expect(body()).toContain('담당 교사 없음 · 1명');
    expect(body()).not.toContain('담당 담당');
  });
  it('읽는 중·못 읽음(다시 시도)·동아리 없음을 나눠 보인다', async () => {
    let n = 0;
    await mount(tab(state({ list: undefined, groups: undefined, err: '연결 끊김', retry: () => n++ })));
    expect(body()).toContain('읽지 못했습니다. 연결 끊김');
    await press('다시 시도');
    expect(n).toBe(1);
    await redraw(tab(state({ list: undefined, groups: undefined })));
    expect(body()).toContain('불러오는 중');
    await redraw(tab(state({ list: [], groups: [] })));
    expect(body()).toContain('아직 정해지지 않았습니다');
  });
  it("학생 찾기 카드: '동아리(선생님)'을 누르면 그 동아리로", async () => {
    const seen: string[] = [];
    await mount(<StudentClubLine s={st} clubs={state()} openClub={(c) => seen.push(c)} />);
    expect(body()).toContain('별빛부(김하나)');
    await press('별빛부');
    expect(seen).toEqual(['별빛부']);
    await redraw(<StudentClubLine s={{ ...st, id: '10109' }} clubs={state()} openClub={() => undefined} />);
    expect(body()).toContain('없음');
  });
});

describe('우리 반 › 학생 표', () => {
  it("칸 글은 '동아리(선생님)', 좁으면 괄호·@ 앞에서 줄바꿈", async () => {
    await mount(
      <>
        <ClubText clubs={clubs.filter((c) => c.id !== '20101')} />
        <AccountText v="26_10101@school.example" />
      </>
    );
    expect(body()).toBe('별빛부(김하나), 바람부26_10101@school.example');
    expect(document.querySelectorAll('wbr')).toHaveLength(2);
  });
  it('이름 아래 줄은 좁은 화면에서만: .subLine(display: block)보다 앞서는 규칙이고, 옛 showSm과 함께 쓰지 않는다', () => {
    const css = read('ReportSorter.module.scss');
    const at = css.indexOf('.table.classListTable {');
    expect(at).toBeGreaterThan(css.indexOf('\n.subLine {'));
    expect(css.slice(at, at + 1600)).toContain('.subLine.underClub, .subLine.underAcct { display: none; }');
    const src = read('MyClassView.tsx');
    expect(src).toContain('styles.classListTable');
    expect(src).not.toContain('showSm');
  });
});
