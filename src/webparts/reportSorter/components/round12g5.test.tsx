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
 *  문서: R12F-2(TeamMember.ReadWrite.All 관리자 동의·다음 버전에서 바뀐 것), R12F-4(보낸 시각 업데이트·20분 뒤 확인), R12F-9(학생을 넣을 수 없는 팀), R12F-11(2.4.1로 되돌리기), R11U-9(예약 시각 표기)
 */
import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { EditStudent, IMyClassCtx } from './MyClassView';
import { IClassStudent, IStudentDetail, planStudentEdit, studentEditOf } from '../services/myClass';
import { AdminViewParts } from './AdminView';
import { REMIND_LOG_TITLE } from './RemindLog';
import { dutyRemindSummary } from './DutyView';
import { IRemindItem } from '../services/dutyRemind';
import {
  CHANGES_NEXT_NOTE,
  NEXT_VERSION,
  DEPLOY_ORDER,
  EXTRA_SCOPES,
  FLOW_FIRST_NOTE,
  FLOW_TEST_NOTE,
  ROLLBACK_241_NOTE,
  TEAM_CONSENT_NOTE,
  YEAR_STEPS
} from '../services/yearChecklist';
import { handoverFacts } from '../services/handoverDoc';
import { GUIDES } from '../services/guides';

const ROOT = path.join(__dirname, '../../../..');
const readRoot = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');
const readSrc = (rel: string): string => readRoot(path.join('src/webparts/reportSorter', rel));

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

const setup = (opts: { gone?: boolean; mark?: string } = {}): { saved: IStudentDetail[][]; onSaved: jest.Mock; el: React.ReactElement } => {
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
  const s: IClassStudent = { ...base, ...(opts.mark ? { mark: opts.mark } : {}) } as IClassStudent;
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
    // 13회차 R13U-1: 조사를 바로 쓰고, 양쪽 값을 줄로, 주 단추는 '내 값으로 저장'
    expect(host.textContent).toContain('다른 곳에서 보호자 전화를 고쳐, 덮어쓰지 않도록 아무것도 저장하지 않았습니다');
    expect(host.textContent).toContain('보호자 전화: 다른 곳 ‘010-3333-3333’ · 내 값 ‘010-4444-4444’');
    expect(host.textContent).not.toContain('(를)');
    expect(host.textContent).not.toContain('(으)로');
    expect(host.textContent).toContain('내가 고치지 않은 비고는 다른 곳의 값으로 채웠습니다');
    // 내가 고치지 않은 비고는 다른 곳의 값으로 채워짐
    expect((field('비고') as HTMLTextAreaElement).value).toBe('다른 곳 비고');
    await click(button('내 값으로 저장'));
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
    // 채운 칸이 없으면 '채웠습니다' 줄은 나오지 않음
    expect(host.textContent).not.toContain('내가 고치지 않은');
    await click(button('다른 곳의 값으로 칸 채우기'));
    expect((field('학생 전화') as HTMLInputElement).value).toBe('010-7777-7777');
    expect(host.textContent).toContain('그 값은 이미 저장돼 있어 더 저장하지 않아도 됩니다');
    await click(button('저장'));
    expect(t.saved.length).toBe(0);
    // 저장하지 않은 알림은 정보(파란) 막대로(두 번째 인자 true), 실제 뜻대로
    expect(t.onSaved).toHaveBeenCalledWith('가상학생 학생 정보는 다른 곳에서 고친 값이 이미 저장돼 있어 따로 저장하지 않았습니다.', true);
  });
  it('그냥 열었다가 저장하면 바뀐 칸이 없다는 정보 알림', async () => {
    readMock.mockImplementation(async () => fileWith({}));
    const t = setup();
    await mount(t.el);
    await click(button('저장'));
    expect(t.saved.length).toBe(0);
    expect(t.onSaved).toHaveBeenCalledWith('가상학생 학생 정보에서 바뀐 칸이 없어 저장하지 않았습니다.', true);
  });
  it("명단 칸의 빈 값은 '(빈칸)'이 아니라 '학적변동 따르기'로 보임", async () => {
    // 창을 열 때는 '반에서 빼기', 파일은 다른 곳에서 '학적변동 따르기'(값 없음)로 되돌림, 나는 '반에 남기기'를 고름
    readMock.mockImplementation(async () => fileWith({}));
    const t = setup({ mark: '빠짐' });
    await mount(t.el);
    await click(button('반에 남기기'));
    await click(button('저장'));
    expect(t.saved.length).toBe(0);
    expect(host.textContent).toContain('다른 곳에서 우리 반 명단을 고쳐');
    expect(host.textContent).toContain('우리 반 명단: 다른 곳 ‘학적변동 따르기’ · 내 값 ‘반에 남기기’');
    expect(host.textContent).not.toContain('빈칸');
  });
});

describe('R12U-5 학생을 찾지 못했을 때', () => {
  it('칸은 읽기만, 저장 꺼짐, 빨간 안내 하나', async () => {
    readMock.mockImplementation(async () => fileWith({}));
    const t = setup({ gone: true });
    await mount(t.el);
    // 13회차 R13U-6: 명단 묶음은 legend로 이름이 있음. 14회차 R14C-4: 글 칸은 readOnly(쓰던 글을 골라 복사할 수 있게) + aria-disabled
    for (const l of ['학생 전화', '보호자 전화', '비고']) {
      expect(field(l).readOnly).toBe(true);
      expect(field(l).disabled).toBe(false);
      expect(field(l).getAttribute('aria-disabled')).toBe('true');
    }
    expect((host.querySelector('fieldset') as HTMLFieldSetElement).disabled).toBe(true);
    expect((host.querySelector('fieldset legend') as HTMLElement).textContent).toContain('우리 반 명단');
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
    expect(String(last.subtitle)).toContain('모든 종류');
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
    // g4 동작과 같은 말: 바꾸다 멈춘 줄은 '확인 필요', 지난 날인데 보내기 전이면 '안 감'(오늘 줄은 기록에 맡김)
    expect(
      dutyRemindSummary(
        [
          it0({ sent: true, failed: '앱이 바꾸는 중' }),
          it0({ notifyDate: '2026-12-14' }),
          it0({ notifyDate: '2026-12-15' })
        ],
        '2026-12-15'
      )
    ).toBe('알림 3건: 예약 중 1건 · 보냄 0건 · ⚠ 확인 필요 1건 · ⚠ 안 감 1건.');
  });
});

describe('문서(12회차 g5)', () => {
  it('R12F-2 운영 배포 순서: ⓪ 다음 ⓪-2에 TeamMember.ReadWrite.All 관리자 동의, 두 기능 자리와 안 했을 때', () => {
    expect(DEPLOY_ORDER).toContain(TEAM_CONSENT_NOTE);
    const a = DEPLOY_ORDER.indexOf('⓪ ');
    const b = DEPLOY_ORDER.indexOf('⓪-2');
    expect(a).toBeGreaterThanOrEqual(0);
    expect(b).toBeGreaterThan(a);
    expect(DEPLOY_ORDER.indexOf('① 버전 숫자 맞추기')).toBeGreaterThan(b);
    for (const w of ['TeamMember.ReadWrite.All', '관리자 동의 허용', '위임된 권한', '분반 명단', '우리 반 › 학생', '아무것도 바꾸지 않습니다']) expect(TEAM_CONSENT_NOTE).toContain(w);
    expect(EXTRA_SCOPES.find((x) => x.scope === 'TeamMember.ReadWrite.All')!.why).toContain('우리 반 › 학생');
  });
  it('R12F-2 README·release.yml·관리 안내·인수인계에도 같은 할 일', () => {
    const readme = readRoot('README.md');
    expect(readme).toContain('**⓪-2 Entra 권한**');
    expect(readme).toContain('**`TeamMember.ReadWrite.All`**');
    expect(readme.indexOf('⓪-2 Entra 권한')).toBeLessThan(readme.indexOf('1. **버전 숫자 맞추기**'));
    const yml = readRoot('.github/workflows/release.yml');
    expect(yml.split('TeamMember.ReadWrite.All').length - 1).toBe(4); // 맨 위 주석과 실행 요약(15회차 R15F-7: 각각 ⓪-1 상태 칸 확인·⓪-2 동의)
    expect(readSrc('components/AdminGuide.tsx')).toContain('<b>TeamMember.ReadWrite.All</b>(관리자 동의 필요)');
    const rec = handoverFacts({ rootFolder: '보고서', dataFolder: 'D', appRootFolder: 'R' }).find((f) => f.label === '운영 배포 기록(확인 줄)')!;
    // 13회차 R13F-1: 두 권한·점검 표 확인까지 적음(14회차: 점검 표 이름 '✅ 이 계정에 있음'·Entra 상태 칸)
    expect(rec.value).toContain('TeamMember.ReadWrite.All과 Team.ReadBasic.All 더하고 관리자 동의 허용(운영 배포 순서 ⓪-2, 팀에 구성원 넣기. 점검·정보 ‘🔑 앱 권한’ 표에서 ‘✅ 이 계정에 있음’, Entra ‘상태’ 칸에서 학교 전체 동의 확인): (동의한 날을 손으로 적기)');
  });
  it('R12F-2 다음 버전에서 바뀐 것: 버전 숫자 없이, 체크리스트·인수인계·README에', () => {
    for (const w of ['‘; ’', '단체 채팅', '팀에 구성원 넣기', '‘수업’ 형식', '대진고등학교', '새 창으로', '바깥 링크', '🚫 학생을 넣을 수 없는 팀', '바꾼 칸만 저장', 'confirm'])
      expect(CHANGES_NEXT_NOTE).toContain(w);
    // 버전 숫자는 되돌릴 곳 2.4.1과, 버전 숫자를 올렸으면 그 숫자(NEXT_VERSION)만
    expect(Array.from(new Set(CHANGES_NEXT_NOTE.match(/\d+\.\d+\.\d+/g))).sort()).toEqual(
      (NEXT_VERSION === '다음 버전' ? ['2.4.1'] : ['2.4.1', NEXT_VERSION]).sort()
    );
    const deploy = YEAR_STEPS.find((x) => x.id === 'deploy')!;
    expect(deploy.cautions).toContain(CHANGES_NEXT_NOTE);
    const facts = handoverFacts({ rootFolder: '보고서', dataFolder: 'D', appRootFolder: 'R' });
    expect(facts.find((f) => f.label === `${NEXT_VERSION}에서 바뀐 것`)!.value).toBe(CHANGES_NEXT_NOTE);
    const readme = readRoot('README.md');
    // 버전 숫자를 올리면 README 제목도 손으로 그 숫자로 고침(운영 배포 순서 ①)
    expect(readme).toContain(
      NEXT_VERSION === '다음 버전'
        ? '### 다음 버전에서 바뀐 것(짧게, 버전 숫자는 올릴 때 적음)'
        : `### ${NEXT_VERSION}에서 바뀐 것(짧게, `
    );
    expect(readme.indexOf(`### ${NEXT_VERSION}에서 바뀐 것`)).toBeGreaterThan(-1);
    expect(readme.indexOf(`### ${NEXT_VERSION}에서 바뀐 것`)).toBeLessThan(readme.indexOf('### 2.4.1에서 바뀐 것'));
    expect(readme).toContain('`🤖 도우미에게 묻기`는 새 창으로 열림(Teams 안에서는 Teams가 기본 브라우저로 엶)');
  });
  it('R12F-4 보낸 시각 업데이트는 제목·보냄도 함께, 예약 시각 20분 뒤 실행 기록 성공까지 확인', () => {
    expect(FLOW_FIRST_NOTE).toContain('ID = ID, 제목 = 제목, 보냄 = 예, 보낸 시각(SentAt) = ');
    expect(FLOW_FIRST_NOTE).toContain('실패 횟수·못 보냄 칸은 비움');
    expect(FLOW_FIRST_NOTE).toContain(FLOW_TEST_NOTE);
    for (const w of ['예약 시각 20분 뒤', '한 번만', '10분 뒤 두 번째', '실행 기록', '‘성공’']) expect(FLOW_TEST_NOTE).toContain(w);
    const guide = readSrc('components/AdminGuide.tsx');
    expect(guide).not.toContain('다른 칸은 비움');
    expect(guide).not.toContain('10~20분 뒤');
    expect(guide).toContain('ID = ID, 제목 = 제목, 보냄 = 예, 보낸 시각 = 아래 표');
    expect(guide).toContain('예약 시각 <b>20분 뒤</b>');
    const readme = readRoot('README.md');
    expect(readme).toContain('**제목 = 제목**(목록의 필수 칸), **보냄 = 예**');
    expect(readme).toContain('**예약 시각 20분 뒤에**');
    const yml = readRoot('.github/workflows/release.yml');
    expect(yml).not.toContain('SentAt만 적는');
    expect(yml).toContain('제목 = 제목');
    const flow = handoverFacts({ rootFolder: '보고서', dataFolder: 'D', appRootFolder: 'R' }).find((f) => f.label === '예약 알림 흐름(Power Automate)')!;
    expect(flow.value).toContain('제목 = 제목');
    expect(flow.value).toContain(FLOW_TEST_NOTE);
  });
  it('R12F-9 새 학년도 체크리스트·인수인계: 학생을 넣을 수 없는 팀', () => {
    const st = YEAR_STEPS.find((x) => x.id === 'noStudentTeams')!;
    expect(st.go).toEqual({ tab: 'files' });
    expect(st.where).toContain('파일·연결');
    expect(JSON.stringify(st.cautions)).toContain('‘대진고등학교’ 팀은 목록에 없어도 코드가 늘 막습니다');
    expect(st.what).toContain('‘수업’ 형식');
    const f = handoverFacts({ rootFolder: '보고서', dataFolder: 'D', appRootFolder: 'R' }).find((x) => x.label === '팀에 구성원 넣기(분반 명단·우리 반)')!;
    expect(f.value).toContain('🚫 학생을 넣을 수 없는 팀');
    expect(f.value).toContain('TeamMember.ReadWrite.All');
  });
  it('R12F-11 2.4.1로 되돌릴 때: 보내지 않음 줄은 다시 보내지 않음, 사라지는 것', () => {
    expect(ROLLBACK_241_NOTE).toContain('‘못 보냄’(까닭 ‘보내지 않음’)');
    expect(ROLLBACK_241_NOTE).toContain('‘못 보낸 분께 다시 보내기’를 누르지 않습니다');
    expect(ROLLBACK_241_NOTE).toContain('‘팀에 구성원 넣기’ 단추');
    expect(CHANGES_NEXT_NOTE).toContain(ROLLBACK_241_NOTE);
    expect(readRoot('README.md')).toContain(`${NEXT_VERSION}에서 2.4.1로 되돌린 동안에는 수업 변경 기록의 \`못 보냄\`(까닭 \`보내지 않음\`) 줄을`);
  });
  it('R11U-9·R12U-18 예약 시각 표기, 관리 안내 할 일은 번호 목록', () => {
    const yc = readSrc('services/yearChecklist.ts');
    const guide = readSrc('components/AdminGuide.tsx');
    for (const t of [yc, guide]) {
      expect(t).not.toContain('23시 50분');
      expect(t).not.toContain('00:00~23:50');
      expect(t).not.toContain('예약 시간을');
    }
    expect(yc).toContain('⑥ 시험 감독 예약 시각');
    const i = guide.indexOf('<b>할 일(이미 흐름을 만들어 둔 경우)</b>');
    const list = guide.slice(i, guide.indexOf('</ol>', i));
    for (const w of ['<b>반복</b>', '<b>성공 쪽 업데이트</b>', '<b>확인</b>', '<b>언제</b>']) expect(list).toContain(w);
  });
  it('R12U-9 도움말: 실제 단추 이름(팀즈 단체 채팅 열기), 내 수업 분반만, 막힌 팀·관리자 승인 전 안내', () => {
    const all = JSON.stringify(GUIDES);
    // 단추 글은 g2의 CourseTeamTools '팀즈 단체 채팅 열기'와 같게(합친 뒤 맞춤)
    expect(all).toContain('**팀즈 단체 채팅 열기**');
    expect(all).toContain('내 수업 분반에서만 보입니다');
    expect(all).not.toContain('Teams **팀 만들기**');
    expect(all).toContain('수업 팀이 아닌 팀과 관리자가 막은 팀에는 넣을 수 없습니다');
  });
});
