/**
 * @jest-environment jsdom
 */
/** 5회차 R5B-2: 전출 알림에서 수강 명단의 같은 번호가 다른 학생이면 그 선생님께 보내지 않고 알린다. 이름은 지어낸 것 */
jest.mock('uuid', () => ({ v4: () => 'u' }));
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act } from 'react-dom/test-utils';
import { classTeachers } from '../services/myClass';
import { DEFAULT_CONFIG } from '../services/config';
import { buildTimetable } from '../services/timetable';
import { MyClassNotify } from './MyClassNotify';

(globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

let root: Root;
let box: HTMLDivElement;
afterEach(() => {
  act(() => root.unmount());
  box.remove();
});

it('전출: 다른 학생의 선택 과목 선생님은 나오지 않고 찾지 못했다고 알린다', async () => {
  const tt = buildTimetable(
    [['학년도', '2027', '학기', '1'], ['학년', '블록', '이동반', '개설강의실', '과목', '교사'], ['2', 'A', '1', 'A202', '생명과학', '생명쌤']],
    [['학년도', '학기', '학년', '반', '번호', '성명', '개설강의실', '개설과목'], ['2027', '1', '2', '1', '3', '윤가카', 'A202', '생명과학']],
    []
  );
  const st = (name: string, more: object = {}): any => ({ id: '20103', grade: 2, cls: 1, num: 3, name, ...more });
  const all = [st('정가차'), st('윤가카', { left: { kind: '전출', date: '2027-03-05', src: '학적변동' } })];
  const list = classTeachers(tt, all);
  const me = { id: 'me', displayName: '담임', mail: 'me@x', userPrincipalName: 'me@x' };
  const ctx: any = {
    data: { me, homerooms: [], students: [], settings: {}, settingsLoc: { driveId: 'd', path: 'p' } }, graph: {}, config: DEFAULT_CONFIG, hr: { grade: 2, cls: 1, teacherName: '담임' }, year: 2027,
    tt, clubs: [], teacherNames: ['생명쌤'], students: all.slice(0, 1), notifyStudents: all, allStudents: all, classList: list, classListAll: list, teachers: [{ id: 'b', name: '생명쌤', email: 'b@x' }],
    needTeachers: () => 0, acctNote: () => '', myName: '담임', appName: '앱', sched: { cls: { periods: 7, rows: [] } }, retry: () => 0
  };
  box = document.createElement('div');
  document.body.appendChild(box);
  root = createRoot(box);
  await act(async () => root.render(<MyClassNotify ctx={ctx} />));
  const click = async (re: RegExp): Promise<void> => {
    const b = Array.from(box.querySelectorAll('button')).filter((x) => re.test(x.textContent || ''))[0];
    await act(async () => b.click());
    // 노란 안내는 조금 뒤에 그려진다
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 30));
    });
  };
  await click(/전출/);
  await click(/정가차/);
  expect(box.textContent).toContain('수강 명단에서 정가차 학생을 찾지 못해');
  expect(box.textContent).toContain('0분께 알림 보내기');
  await click(/정가차/);
  await click(/윤가카/);
  expect(box.textContent).not.toContain('학생을 찾지 못해');
  expect(box.textContent).toContain('1분께 알림 보내기');
});
