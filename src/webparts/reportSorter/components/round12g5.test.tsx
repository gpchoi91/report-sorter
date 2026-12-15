/**
 * @jest-environment jsdom
 */
const readMock = jest.fn();
jest.mock('../services/myClassStore', () => ({ ...jest.requireActual('../services/myClassStore'), readDetailForSave: (...a: unknown[]) => (readMock as (...x: unknown[]) => unknown)(...a) }));
const logProps: Record<string, unknown>[] = [];
const teacherMock = jest.fn(async () => [{ name: '가상교사', email: 't1@example.org' }]);
jest.mock('./RemindLog', () => ({
  ...jest.requireActual('./RemindLog'),
  RemindLog: (p: Record<string, unknown>) => {
    logProps.push(p);
    return null;
  }
}));
jest.mock('./AdminGuide', () => ({ ...jest.requireActual('./AdminGuide'), AdminAutomation: () => null }));
jest.mock('../services/teachers', () => ({ ...jest.requireActual('../services/teachers'), loadTeacherList: (...a: unknown[]) => (teacherMock as (...x: unknown[]) => unknown)(...a) }));
jest.mock('../services/remindLog', () => {
  const real = jest.requireActual('../services/remindLog');
  class FakeStore {
    public async countsOn(): Promise<undefined> {
      return undefined;
    }
  }
  return { ...real, RemindLogStore: FakeStore };
});
jest.mock('../services/audit', () => ({ ...jest.requireActual('../services/audit'), audit: () => undefined }));
/**
 * 12회차 g5 화면 시험(가짜 파일 읽기·저장만 씀. 실제 학교 시스템에는 보내지 않는다. 이름·전화는 지어낸 값)
 *  R12U-4 학생 정보 고치기: 바뀐 칸만 저장(그사이 다른 곳에서 고친 칸을 덮지 않음), 같은 칸을 양쪽에서 고쳤으면 멈추고 알림
 *  R12U-5 학생을 찾지 못했으면 칸을 고칠 수 없고 '다시 해 주세요' 안내는 감춤
 *  R11U-13·R12U-13 기록 제목 하나('📋 예약 확인·보낸 기록'), 지도 당번 예약 현황 요약 한 줄
 *  R12C-13 관리 › 알림·자동화 기록에 선생님 명단을 넘기는지(소스 글자 비교 대신 그려 봄)
 */
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { EditStudent, IMyClassCtx } from './MyClassView';
import { IClassStudent, IStudentDetail, planStudentEdit, studentEditOf } from '../services/myClass';
import { AdminViewParts } from './AdminView';
import { REMIND_LOG_TITLE } from './RemindLog';
import { dutyRemindSummary } from './DutyView';
import { IRemindItem } from '../services/dutyRemind';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;


const base: IStudentDetail = { id: '20301', grade: 2, cls: 3, num: 1, name: '가상학생', phone: '010-1111-1111', parentPhone: '010-2222-2222', note: '처음 비고' };
const fileWith = (o: Partial<IStudentDetail>): { state: 'ok'; students: IStudentDetail[]; counsels: never[] } => ({
  state: 'ok',
  students: [{ ...base, ...o }, { id: '20302', grade: 2, cls: 3, num: 2, name: '다른학생', phone: '010-9999-9999' }],
  counsels: []
});

let root: Root | undefined;
let host: HTMLElement;
const flush = async (): Promise<void> => {
  for (let i = 0; i < 10; i++) {
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 0));
    });
  }
};
const mount = async (el: React.ReactElement): Promise<void> => {
  (globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
  host = document.createElement('div');
  document.body.appendChild(host);
  root = createRoot(host);
  await act(async () => {
    root!.render(el);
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

const field = (label: string): HTMLInputElement | HTMLTextAreaElement => {
  const lab = Array.prototype.slice.call(document.body.querySelectorAll('label')).find((l: HTMLLabelElement) => (l.textContent || '').trim() === label) as HTMLLabelElement;
  if (!lab) throw new Error(`칸 없음: ${label}`);
  return document.getElementById(lab.htmlFor) as HTMLInputElement | HTMLTextAreaElement;
};
const type = async (label: string, v: string): Promise<void> => {
  const el = field(label);
  const proto = el instanceof HTMLTextAreaElement ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
  const setter = Object.getOwnPropertyDescriptor(proto, 'value')!.set!;
  await act(async () => {
    setter.call(el, v);
    el.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await flush();
};
const button = (text: string): HTMLElement => {
  const b = Array.prototype.slice
    .call(document.body.querySelectorAll('button'))
    .filter((x: HTMLElement) => (x.textContent || '').trim() === text || (x.textContent || '').indexOf(text) >= 0)
    .pop() as HTMLElement;
  if (!b) throw new Error(`단추 없음: ${text}`);
  return b;
};
const click = async (b: HTMLElement): Promise<void> => {
  await act(async () => {
    b.click();
  });
  await flush();
};

const setup = (opts: { gone?: boolean } = {}): { saved: IStudentDetail[][]; onSaved: jest.Mock; el: React.ReactElement } => {
  const saved: IStudentDetail[][] = [];
  const ctx = {
    graph: {},
    data: { settingsLoc: {} },
    year: 2026,
    hr: { grade: 2, cls: 3 },
    detail: fileWith({}),
    saveStudents: async (list: IStudentDetail[]) => {
      saved.push(list);
    },
    refreshDetail: async () => undefined
  } as unknown as IMyClassCtx;
  const s: IClassStudent = { ...base };
  const onSaved = jest.fn();
  return { saved, onSaved, el: <EditStudent ctx={ctx} s={s} gone={opts.gone} onClose={() => undefined} onSaved={onSaved} /> };
};

describe('R12U-4 바뀐 칸만 저장하는 계획(planStudentEdit)', () => {
  const open = studentEditOf(base);
  it('내가 비고만 고치고 파일은 보호자 전화가 바뀜 → 비고만 patch, 멈추지 않음', () => {
    const p = planStudentEdit(open, { ...open, note: '새 비고' }, { ...open, parentPhone: '010-3333-3333' });
    expect(p.conflicts).toEqual([]);
    expect(p.patch).toEqual({ note: '새 비고' });
  });
  it('같은 칸을 양쪽에서 다른 값으로 → conflicts, patch 없음', () => {
    const p = planStudentEdit(open, { ...open, parentPhone: '010-4444-4444', note: '새 비고' }, { ...open, parentPhone: '010-3333-3333' });
    expect(p.conflicts).toEqual([{ key: 'parentPhone', theirs: '010-3333-3333' }]);
    expect(p.patch).toEqual({});
  });
  it('양쪽이 같은 값으로 고쳤으면 멈추지 않음, 지운 칸은 빈 값, 명단 표시를 되돌리면 mark 없음', () => {
    expect(planStudentEdit(open, { ...open, phone: '010-5555-5555' }, { ...open, phone: '010-5555-5555' }).conflicts).toEqual([]);
    expect(planStudentEdit(open, { ...open, phone: '' }, undefined).patch).toEqual({ phone: '' });
    const marked = { ...open, mark: '빠짐' };
    expect(planStudentEdit(marked, { ...marked, mark: '' }, marked).patch).toEqual({ mark: undefined });
  });
  it('전화 모양만 다르면 같은 값(01011112222 = 010-1111-2222)', () => {
    const p = planStudentEdit(studentEditOf({ phone: '01011112222' }), studentEditOf({ phone: '010-1111-2222' }), undefined);
    expect(p.changed).toEqual([]);
  });
});

describe('R12U-4 학생 정보 고치기 창(실제 저장 흐름)', () => {
  it('다른 곳에서 보호자 전화를 고친 뒤 내가 비고만 고쳐 저장하면 보호자 전화는 새 값 그대로', async () => {
    readMock.mockImplementation(async () => fileWith({ parentPhone: '010-3333-3333' }));
    const t = setup();
    await mount(t.el);
    await type('비고', '새 비고');
    await click(button('저장'));
    expect(t.saved.length).toBe(1);
    const me = t.saved[0].find((x) => x.id === '20301')!;
    expect(me.parentPhone).toBe('010-3333-3333');
    expect(me.note).toBe('새 비고');
    expect(me.phone).toBe('010-1111-1111');
    expect(t.saved[0].find((x) => x.id === '20302')!.phone).toBe('010-9999-9999');
    expect(t.onSaved).toHaveBeenCalledWith('가상학생 학생 정보를 저장했습니다.');
  });
  it('같은 칸을 양쪽에서 고쳤으면 멈추고 알림, 한 번 더 누르면 내 값으로 저장', async () => {
    readMock.mockImplementation(async () => fileWith({ parentPhone: '010-3333-3333', note: '다른 곳 비고' }));
    const t = setup();
    await mount(t.el);
    await type('보호자 전화', '010-4444-4444');
    await click(button('저장'));
    expect(t.saved.length).toBe(0);
    expect(host.textContent).toContain("보호자 전화을(를) '010-3333-3333'(으)로 바꿨습니다");
    expect(host.textContent).toContain('아무것도 저장하지 않았습니다');
    // 내가 고치지 않은 비고는 다른 곳의 값으로 채워짐
    expect((field('비고') as HTMLTextAreaElement).value).toBe('다른 곳 비고');
    await click(button('저장'));
    expect(t.saved.length).toBe(1);
    const me = t.saved[0].find((x) => x.id === '20301')!;
    expect(me.parentPhone).toBe('010-4444-4444');
    expect(me.note).toBe('다른 곳 비고');
  });
  it("'다른 곳의 값으로 칸 채우기'를 누르면 그 값이 칸에 들어가고 저장할 것이 없으면 저장하지 않음", async () => {
    readMock.mockImplementation(async () => fileWith({ phone: '010-7777-7777' }));
    const t = setup();
    await mount(t.el);
    await type('학생 전화', '010-8888-8888');
    await click(button('저장'));
    expect(t.saved.length).toBe(0);
    await click(button('다른 곳의 값으로 칸 채우기'));
    expect((field('학생 전화') as HTMLInputElement).value).toBe('010-7777-7777');
    await click(button('저장'));
    expect(t.saved.length).toBe(0);
    expect(t.onSaved).toHaveBeenCalledWith('가상학생 학생 정보에서 바뀐 칸이 없어 저장하지 않았습니다.');
  });
});

describe('R12U-5 학생을 찾지 못했을 때', () => {
  it('칸은 읽기만, 저장 꺼짐, 빨간 안내 하나', async () => {
    readMock.mockImplementation(async () => fileWith({}));
    const t = setup({ gone: true });
    await mount(t.el);
    expect(field('학생 전화').readOnly).toBe(true);
    expect(field('보호자 전화').readOnly).toBe(true);
    expect(field('비고').readOnly).toBe(true);
    expect((host.querySelector('fieldset') as HTMLFieldSetElement).disabled).toBe(true);
    expect((button('저장') as HTMLButtonElement).disabled).toBe(true);
    expect(host.textContent).toContain('이 창을 닫고 표에서 학생을 다시 골라 주세요');
    expect(host.textContent).not.toContain('다시 해 주세요');
  });
});

describe('R12C-13 관리 › 알림·자동화 기록(그려 봄)', () => {
  it('선생님 명단을 읽어 기록에 넘기고, 모든 종류·고치기를 켠다', async () => {
    logProps.length = 0;
    const props = {
      data: { settings: {}, me: { id: 'u1', displayName: '가상관리자', userPrincipalName: 'admin@example.org' } },
      graph: {},
      config: { siteUrl: 'https://example.org' },
      onSettings: () => undefined
    } as unknown as React.ComponentProps<typeof AdminViewParts.AutoTab>;
    await mount(<AdminViewParts.AutoTab {...props} />);
    expect(teacherMock).toHaveBeenCalled();
    const last = logProps[logProps.length - 1];
    expect(last.teachers).toEqual([{ name: '가상교사', email: 't1@example.org' }]);
    expect(last.showKind).toBe(true);
    expect(last.canEdit).toBe(true);
    expect((last.match as (r: unknown) => boolean)({})).toBe(true);
    // 제목은 기본(모든 화면이 같은 이름), 덧붙임은 아래 한 줄
    expect(last.title).toBeUndefined();
    expect(String(last.sub)).toContain('모든 종류');
  });
});

describe('R11U-13·R12U-13 기록 제목·지도 당번 요약', () => {
  it('기록 제목은 하나', () => {
    expect(REMIND_LOG_TITLE).toBe('📋 예약 확인·보낸 기록');
  });
  it('예약 현황 요약 한 줄: 예약 중·보냄·다시 시도 중·못 보냄', () => {
    const it0 = (o: Partial<IRemindItem>): IRemindItem => ({ id: String(Math.random()), to: 'a@example.org', sent: false, cc: false, date: '2026-12-21', before: 1, rest: '자리', ...o }) as unknown as IRemindItem;
    const text = dutyRemindSummary([
      it0({}),
      it0({}),
      it0({ sent: true }),
      it0({ tries: 1, failed: '실패 07:30' }),
      it0({ sent: true, tries: 3, failed: '실패 07:50' })
    ]);
    expect(text).toBe('알림 5건: 예약 중 2건 · 보냄 1건 · ⚠ 다시 시도 중 1건 · ⚠ 못 보냄 1건.');
    expect(dutyRemindSummary([it0({})])).toBe('알림 1건: 예약 중 1건 · 보냄 0건.');
  });
});
