/**
 * @jest-environment jsdom
 */
/**
 * 지도 당번 화면 동작 시험(3회차 R2C-18: 소스 글자 대신 화면을 그려서 본다).
 * 가짜 ctx·가짜 알림 목록으로 탭 하나씩 그린다. 학교 시스템에는 요청하지 않는다. 이름·메일은 지어낸 값이다.
 */
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { DutyViewParts } from './DutyView';
import { TodayCard } from './TodayCard';
import { targetDay } from '../services/today';
import { DutyFilesMaker, EMPTY_POOL_ASK } from './DutyFiles';
import { PlanExcelTools, useNeisOff } from './DutyPlanTools';
import { DUTY_KINDS, IDutyDay, IDutyRequest, CLAIM_MARK, SlotRenameError, draftAfterSave, draftAfterSlots, planDraftKey, keepPlanDraft } from '../services/duty';
import { IRemindFields, IRemindItem, IReplaceResult, remindTitle } from '../services/dutyRemind';
import * as dutyBook from '../services/dutyBook';
import * as config from '../services/config';
import * as todayDigest from '../services/todayDigest';

// React 18.3은 React.act를 쓴다(타입에는 아직 없어 test-utils 것으로 대신)
const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;

const flush = async (): Promise<void> => {
  for (let i = 0; i < 10; i++) {
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 0));
    });
  }
};

const buttons = (): HTMLButtonElement[] => Array.prototype.slice.call(document.body.querySelectorAll('button'));
const button = (text: string): HTMLButtonElement => {
  // 같은 글자 단추가 여럿이면 맨 나중 것(새로 열린 확인 창)
  const b = buttons()
    .filter((x) => (x.textContent || '').indexOf(text) >= 0)
    .pop();
  if (!b) throw new Error(`단추 없음: ${text} / 있는 단추: ${buttons().map((x) => x.textContent).join(' | ')}`);
  return b;
};
const click = async (b: HTMLElement): Promise<void> => {
  await act(async () => {
    b.click();
  });
  await flush();
};
const bodyText = (): string => document.body.textContent || '';
/** 닫힌 확인 창이 사라지는 동안(화면 효과) 기다린다 */
const settle = async (): Promise<void> => {
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, 400));
  });
};

const LUNCH = DUTY_KINDS.find((k) => k.key === 'lunch')!;
const SLOTS = [{ name: '지도 1' }, { name: '지도 2' }];

/** 가짜 ctx(쓰는 칸만). any 대신 unknown으로 넘긴다 */
interface IFake {
  ctx: Record<string, unknown>;
  reminders: { itemsOn: jest.Mock; replace: jest.Mock; remove: jest.Mock };
  calls: { adds: IRemindFields[]; removes: string[] }[];
}
function makeCtx(o: { days: IDutyDay[]; requests?: IDutyRequest[]; existing?: IRemindItem[]; off?: (d: string) => boolean; teacherErr?: string; settings?: unknown; store?: unknown }): IFake {
  const calls: { adds: IRemindFields[]; removes: string[] }[] = [];
  const reminders = {
    itemsOn: jest.fn(async () => (o.existing || []).slice()),
    replace: jest.fn(async (adds: IRemindFields[], removes: string[]): Promise<IReplaceResult> => {
      calls.push({ adds, removes });
      return { added: adds.length, removed: removes.length, total: adds.length, stopped: false, leftover: 0, failedRemove: 0 };
    }),
    remove: jest.fn(async () => undefined)
  };
  const teachers = [
    { id: 't1', name: '가나', email: 'a@x' },
    { id: 't2', name: '다라', email: 'b@x' }
  ];
  const ctx: Record<string, unknown> = {
    data: {
      me: { id: 'me', mail: 'mgr@x', userPrincipalName: 'mgr@x', displayName: '담당' },
      settings: o.settings || { duty: { remind: { lunch: { days: [1], cc: false } } } },
      settingsLoc: {}
    },
    graph: {},
    config: {},
    appName: '앱',
    onSettings: jest.fn(),
    store: o.store || { load: jest.fn(async () => undefined), book: undefined },
    reminders,
    book: { days: o.days, requests: o.requests || [], teachers: [], kindTeachers: {}, files: {} },
    teachers,
    myName: '담당',
    hom: [],
    who: { name: '담당', homonyms: [] },
    admin: true,
    myKinds: [LUNCH],
    today: '2026-12-14',
    refresh: jest.fn(),
    slots: () => SLOTS,
    findTeacher: (name: string) => teachers.find((t) => t.name === name),
    sharedMails: () => ({ emails: [], names: [], missing: [] }),
    chat: jest.fn(async () => true),
    reschedule: jest.fn(),
    offDay: o.off || (() => false),
    teacherErr: o.teacherErr
  };
  return { ctx, reminders, calls };
}

const day = (date: string, cells: { [slot: string]: string }): IDutyDay => {
  const c: { [k: string]: string } = {};
  Object.keys(cells).forEach((s) => (c[`${LUNCH.key}/${s}`] = cells[s]));
  return { date, cells: c, rows: {}, note: '' };
};

let seq = 0;
const item = (date: string, before: number, slot: string, to: string, notifyDate: string, sent: boolean = false): IRemindItem => {
  const title = remindTitle({ cc: false, kind: LUNCH.key, date, before, rest: slot });
  return { cc: false, kind: LUNCH.key, date, before, rest: slot, id: `old${++seq}`, title, notifyDate, to, sent };
};

describe('지도 당번 화면(동작)', () => {
  let root: Root | undefined;
  let host: HTMLElement;
  const g = globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean };
  beforeEach(() => {
    g.IS_REACT_ACT_ENVIRONMENT = true;
    host = document.createElement('div');
    document.body.appendChild(host);
    window.sessionStorage.clear();
  });
  afterEach(() => {
    act(() => {
      if (root) root.unmount();
    });
    root = undefined;
    document.body.innerHTML = '';
    jest.useRealTimers();
  });
  const render = async (el: React.ReactElement): Promise<void> => {
    const r = createRoot(host);
    root = r;
    await act(async () => {
      r.render(el);
    });
    await flush();
  };
  const Notice = DutyViewParts.NoticeTab as unknown as React.FC<Record<string, unknown>>;

  it('R2C-5·D-47: 예약하기는 새로 쉬는 날이 된 날과 예전에 고른 다른 며칠 전의 보내기 전 알림을 지우고 확인 창에 알린다', async () => {
    // 다음 주 2026-12-21(월)·22(화) 당번. 22일은 이제 쉬는 날
    const days = [day('2026-12-21', { '지도 1': '가나' }), day('2026-12-22', { '지도 1': '다라' })];
    const offOld = item('2026-12-22', 1, '지도 1', 'b@x', '2026-12-21');
    const before2 = item('2026-12-21', 2, '지도 1', 'a@x', '2026-12-17');
    const sentOld = item('2026-12-21', 3, '지도 1', 'a@x', '2026-12-16', true);
    const { ctx, calls } = makeCtx({ days, existing: [offOld, before2, sentOld], off: (d) => d === '2026-12-22' });
    await render(<Notice {...ctx} />);
    await click(button('예약하기'));
    expect(bodyText()).toContain('쉬는 날이 된 12월 22일(화)에 걸려 있던 알림 1건(보내기 전)은 지웁니다');
    expect(bodyText()).toContain("예전에 다른 '며칠 전'으로 걸어 둔 알림 1건(보내기 전)은 지웁니다");
    const ok = buttons().filter((b) => (b.textContent || '').trim() === '예약하기');
    await click(ok[ok.length - 1]);
    expect(calls.length).toBe(1);
    expect(calls[0].adds.map((x) => x.Title)).toEqual([remindTitle({ cc: false, kind: LUNCH.key, date: '2026-12-21', before: 1, rest: '지도 1' })]);
    expect(calls[0].removes.sort()).toEqual([offOld.id, before2.id].sort());
    expect(bodyText()).toContain('쉬는 날이 된 날의 옛 알림 1건을 지웠습니다');
  });

  it('R2U-11: 선생님 명단을 못 읽으면 보내기·예약하기 단추를 끄고 까닭을 옆에 적는다', async () => {
    const { ctx, reminders } = makeCtx({ days: [day('2026-12-21', { '지도 1': '가나' })], teacherErr: '권한 없음' });
    await render(<Notice {...ctx} />);
    expect(button('예약하기').disabled).toBe(true);
    expect(button('명께 보내기').disabled).toBe(true);
    expect(bodyText()).toContain('선생님 명단을 다시 읽은 뒤 누를 수 있습니다');
    expect(reminders.replace).not.toHaveBeenCalled();
  });

  it('명단이 있으면 예약하기 단추가 켜져 있다', async () => {
    const { ctx } = makeCtx({ days: [day('2026-12-21', { '지도 1': '가나' })] });
    await render(<Notice {...ctx} />);
    expect(button('예약하기').disabled).toBe(false);
  });

  it('당번 정하기: 저장하지 않은 칸은 탭을 다시 열면(화면을 떠났다 돌아옴) 다시 불러오고, 그사이 엑셀에서 바뀐 칸은 버린다', async () => {
    const days = [day('2026-12-21', { '지도 1': '가나', '지도 2': '다라' })];
    const key = planDraftKey('mgr@x');
    // 떠나기 전 적어 둔 칸: 지도 1은 엑셀 그대로(가나) → 다라로, 지도 2는 적을 때 엑셀이 '바바'였는데 지금은 '다라'(다른 분이 바꿈)
    keepPlanDraft(window.sessionStorage, key, LUNCH.key, '2026-12', { '2026-12-21': { [`${LUNCH.key}/지도 1`]: '다라', [`${LUNCH.key}/지도 2`]: '마바' } }, (d, k) =>
      k.endsWith('지도 1') ? '가나' : '바바'
    );
    const { ctx } = makeCtx({ days });
    const Plan = DutyViewParts.PlanTab as unknown as React.FC<Record<string, unknown>>;
    await render(<Plan {...ctx} />);
    expect(bodyText()).toContain('저장하지 않았던 1칸을 다시 불러왔습니다');
    expect(bodyText()).toContain('그사이 엑셀에서 바뀐 1칸은 덮어쓰지 않게 불러오지 않았습니다');
    expect(button('저장 (1칸)').disabled).toBe(false);
    // 다시 불러온 칸은 다시 창 안에 남는다(또 나가도 사라지지 않게)
    expect(window.sessionStorage.getItem(key)).toContain('다라');
  });

  it('R2U-10: 자리 이름 바꾸기가 멈추면 그만두기 단추로 빠져나올 수 있다', async () => {
    const store = {
      renameSlots: jest.fn(async () => {
        throw new SlotRenameError(new Error('잠깐 연결 끊김'), [{ from: '~바꾸는 중 1', to: '새 자리' }], 0);
      })
    };
    const { ctx } = makeCtx({ days: [day('2026-12-21', { '지도 1': '가나' })], store });
    const Slot = DutyViewParts.SlotEditor as unknown as React.FC<{ ctx: unknown; kind: unknown; onSaved: () => void }>;
    await render(<Slot ctx={ctx} kind={LUNCH} onSaved={() => undefined} />);
    const input = host.querySelector('input[value="지도 1"]') as HTMLInputElement;
    await act(async () => {
      const set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!;
      set.call(input, '새 자리');
      input.dispatchEvent(new Event('input', { bubbles: true }));
    });
    await click(button('자리 저장'));
    expect(button('이름 바꾸기 이어서 하기')).toBeTruthy();
    expect(bodyText()).toContain("그다음 위 ‘이름 바꾸기 이어서 하기’를 눌러 주세요");
    expect(button('자리 저장').disabled).toBe(true);
    // R3U-15: 단추 글은 짧게 '그만두기'(휴대폰에서 잘리지 않게), 설명은 확인 창에
    expect(buttons().some((x) => (x.textContent || '').indexOf('이번 고치기 그만두기') >= 0)).toBe(false);
    await click(button('그만두기'));
    expect(bodyText()).toContain("'~바꾸는 중 1' → '새 자리'");
    const ok = buttons().filter((b) => (b.textContent || '').trim() === '그만두기');
    await click(ok[ok.length - 1]);
    expect(buttons().some((b) => (b.textContent || '').indexOf('이어서 하기') >= 0)).toBe(false);
    expect(bodyText()).toContain('자리 이름 바꾸기를 그만뒀습니다');
    // R3U-15: 할 일(엑셀 직접 고치기)이 있어 흐린 글이 아니라 경고색으로 보인다
    expect(bodyText()).toContain("엑셀에 남은 임시 이름 칸('~바꾸는 중 1' → '새 자리')은 직접 고쳐 주세요");
    // 표는 저장된 자리로 되돌아가 다시 고칠 수 있다
    expect(host.querySelector('input[value="지도 1"]')).toBeTruthy();
  });

  it('처리할 요청: 다른 분이 아직 처리 중인 요청은 수락·거절을 끄고, 멈춘 요청은 수락 마무리·경고를 보인다', async () => {
    const base = { row: 2, at: '', kind: LUNCH.name, slot: '지도 1', from: '가나', fromEmail: 'a@x', to: '다라', toEmail: 'b@x', swapDate: '', reason: '', byAt: '' };
    const working = { ...base, id: 'W', date: '2026-12-21', status: '처리 중', by: '라마', answer: `${CLAIM_MARK}${Date.now()}-a` } as IDutyRequest;
    const stuck = { ...base, id: 'S', date: '2026-12-22', status: '처리 중', by: '라마', answer: `${CLAIM_MARK}${Date.now() - 60 * 60 * 1000}-b` } as IDutyRequest;
    const days = [day('2026-12-21', { '지도 1': '가나' }), day('2026-12-22', { '지도 1': '다라' })];
    const { ctx } = makeCtx({ days, requests: [working, stuck] });
    const Req = DutyViewParts.RequestsTab as unknown as React.FC<Record<string, unknown>>;
    await render(<Req {...ctx} />);
    const accept = buttons().filter((b) => (b.textContent || '').indexOf('✅') >= 0);
    expect(accept.length).toBe(2);
    expect(accept[0].disabled).toBe(true);
    expect(accept[0].title).toContain('라마 선생님이 처리하고 있습니다');
    expect(accept[1].disabled).toBe(false);
    expect(accept[1].textContent).toMatch(/수락 마무리|다시 수락/);
    expect(accept.every((b) => (b.textContent || '').trim() !== '마무리')).toBe(true);
    expect(bodyText()).toContain('처리가 멈췄습니다');
  });

  it('내 당번: 멈춘 자동 허락을 마무리할 때 최신 설정을 읽지 못하면 옛 설정으로 판단하지 않고 멈춘다', async () => {
    const r = {
      row: 2, at: '', kind: LUNCH.name, date: '2026-12-21', slot: '지도 1', from: '담당', fromEmail: 'mgr@x', to: '가나', toEmail: 'a@x', swapDate: '', reason: '', byAt: '',
      id: 'A', status: '처리 중', by: '자동 허락', answer: `${CLAIM_MARK}${Date.now() - 60 * 60 * 1000}-c`
    } as IDutyRequest;
    const store = { load: jest.fn(async () => undefined), accept: jest.fn() };
    const { ctx } = makeCtx({
      days: [day('2026-12-21', { '지도 1': '담당' })],
      requests: [r],
      store,
      settings: { duty: { autoAccept: { lunch: true } } }
    });
    // 설정 읽기가 실패하는 graph
    ctx.graph = { call: jest.fn(async () => Promise.reject(new Error('읽기 실패'))), readFile: jest.fn(async () => Promise.reject(new Error('읽기 실패'))) };
    const Mine = DutyViewParts.MineTab as unknown as React.FC<Record<string, unknown>>;
    await render(<Mine {...ctx} />);
    // D4: '내가 보낸 변경 요청' 표는 휴대폰에서 카드형으로 바뀌는 표 모양(dutyMineTable)을 쓴다
    const tables = Array.prototype.slice.call(host.querySelectorAll('table')) as HTMLTableElement[];
    expect(tables.some((t) => /dutyMineTable/.test(t.className))).toBe(true);
    await click(button('수락 마무리'));
    const ok = buttons().filter((b) => (b.textContent || '').trim() === '수락 마무리');
    await click(ok[ok.length - 1]);
    expect(store.accept).not.toHaveBeenCalled();
    expect(bodyText()).toContain('설정을 읽지 못해 마무리하지 않았습니다');
  });

  describe('당번이 바뀌면 오늘 한눈에 아침 채팅도 바뀐 날로 다시 맞춘다(R7C-1)', () => {
    const req = (o: Partial<IDutyRequest> = {}): IDutyRequest =>
      ({
        row: 2, id: 'A', at: '', kind: LUNCH.name, date: '2026-12-21', slot: '지도 1', from: '담당', fromEmail: 'mgr@x', to: '가나', toEmail: 'a@x', swapDate: '2026-12-23', swapSlot: '지도 2',
        reason: '', byAt: '', status: '대기', by: '', answer: '', ...o
      }) as IDutyRequest;
    const days = [day('2026-12-21', { '지도 1': '담당' }), day('2026-12-23', { '지도 2': '가나' })];
    const stuck = (o: Partial<IDutyRequest> = {}): IDutyRequest => req({ status: '처리 중', by: '라마', answer: `${CLAIM_MARK}${Date.now() - 60 * 60 * 1000}-c`, ...o });
    let spy: jest.SpyInstance;
    const datesOf = (): (string[] | undefined)[] => spy.mock.calls.map((c) => c[1].dates);
    const open = async (tab: 'RequestsTab' | 'MineTab', r: IDutyRequest, done: Partial<IDutyRequest>, settings?: unknown): Promise<void> => {
      spy = jest.spyOn(todayDigest, 'refreshDigests').mockResolvedValue({ added: 0, updated: 0, removed: 0 });
      const finish = jest.fn(async () => ({ ...r, ...done }));
      const load = jest.fn(async () => undefined);
      const store = { load, loadFor: load, accept: finish, reject: finish, cancel: finish };
      const { ctx } = makeCtx({ days, requests: [r], store, settings });
      ctx.reschedule = jest.fn(async () => ({ n: 0, level: 'ok', text: '', missing: [] }));
      const Tab = DutyViewParts[tab] as unknown as React.FC<Record<string, unknown>>;
      await render(<Tab {...ctx} />);
    };
    /** 목록의 단추 → 창의 단추 */
    const twice = async (a: string, b: string): Promise<void> => {
      await click(button(a));
      await click(button(b));
    };
    afterEach(() => jest.restoreAllMocks());

    it('담당자가 맞바꾸기를 수락: 두 날 모두', async () => {
      await open('RequestsTab', req(), { status: '수락' });
      await twice('✅', '수락');
      expect(bodyText()).toContain('수락했습니다');
      expect(datesOf()).toEqual([['2026-12-21', '2026-12-23']]);
    });
    it('멈춘 자동 허락을 마무리', async () => {
      const auto = { duty: { autoAccept: { lunch: true } } };
      jest.spyOn(config, 'peekSettings').mockResolvedValue(auto as never);
      await open('MineTab', stuck({ by: '자동 허락', swapDate: '', swapSlot: '' } as Partial<IDutyRequest>), { status: '수락' }, auto);
      await twice('수락 마무리', '수락 마무리');
      expect(bodyText()).toContain('자동 허락으로 당번표에 반영했습니다');
      expect(datesOf()).toEqual([['2026-12-21']]);
    });
    it('멈춘 처리를 되돌리고 거절하거나 취소하면 맞추고, 칸이 그대로인 거절은 건드리지 않는다', async () => {
      await open('RequestsTab', stuck(), { status: '거절', reverted: 2 } as Partial<IDutyRequest>);
      await twice('↩️ 거절', '거절');
      expect(bodyText()).toContain('되돌린 뒤 거절했습니다');
      expect(datesOf()).toEqual([['2026-12-21', '2026-12-23']]);
      act(() => root!.unmount());
      jest.restoreAllMocks();
      await open('MineTab', stuck(), { status: '취소', reverted: 1 } as Partial<IDutyRequest>);
      await twice('요청 취소', '요청 취소하기');
      expect(bodyText()).toContain('원래대로 되돌리고 요청을 취소했습니다');
      expect(datesOf()).toEqual([['2026-12-21', '2026-12-23']]);
      act(() => root!.unmount());
      jest.restoreAllMocks();
      await open('RequestsTab', req(), { status: '거절' });
      await twice('↩️ 거절', '거절');
      expect(bodyText()).toContain('거절했습니다. 당번은 그대로입니다');
      expect(datesOf()).toEqual([]);
    });
  });

  it('useMinuteTick은 1분(60초)마다 다시 그린다(30초에는 그대로)', async () => {
    jest.useFakeTimers();
    try {
      const seen: number[] = [];
      const Probe = (): React.ReactElement => {
        seen.push(DutyViewParts.useMinuteTick());
        return <span />;
      };
      const r = createRoot(host);
      root = r;
      await act(async () => {
        r.render(<Probe />);
      });
      const n0 = seen.length;
      await act(async () => {
        jest.advanceTimersByTime(30 * 1000);
      });
      expect(seen.length).toBe(n0);
      await act(async () => {
        jest.advanceTimersByTime(31 * 1000);
      });
      expect(seen.length).toBe(n0 + 1);
    } finally {
      jest.useRealTimers();
    }
  });

  it('R2U-12: 넣을 선생님 명단이 비면 같은 단추를 두 번 누르게 하지 않고 확인 창으로 묻는다', async () => {
    // 엑셀 서식 만들기는 이 시험의 관심 밖이라 작은 가짜 내용으로(jsdom에서는 엑셀 꾸러미를 읽지 못함)
    const spy = jest.spyOn(dutyBook, 'buildDutyTemplate').mockImplementation(async () => new ArrayBuffer(1));
    const store = { loadLegacy: jest.fn(async () => undefined), create: jest.fn(async () => undefined) };
    const created = jest.fn();
    await render(<DutyFilesMaker store={store as never} teachers={[]} missing={[LUNCH]} canMake={[LUNCH]} full onCreated={created} />);
    await click(button('1개 만들기'));
    expect(bodyText()).toContain(EMPTY_POOL_ASK.split('\n')[0]);
    await click(button('만들지 않기'));
    await settle();
    expect(store.create).not.toHaveBeenCalled();
    await click(button('1개 만들기'));
    await click(button('빈 명단으로 만들기'));
    // 엑셀 서식을 만드는 데 시간이 조금 걸린다
    for (let i = 0; i < 5 && !store.create.mock.calls.length; i++) await settle();
    expect(bodyText()).not.toContain('넣을 선생님 명단이 비어 있습니다. 이대로');
    expect(store.create).toHaveBeenCalledTimes(1);
    expect(created).toHaveBeenCalled();
    spy.mockRestore();
  });

  it("당번표 '이 달 모두 지우기'는 단추와 같은 말('모두 지울까요?')로 묻고, 답하면 칸을 비운다", async () => {
    const ask = jest.fn(async () => true);
    const fills: unknown[] = [];
    await render(
      <PlanExcelTools
        kind={LUNCH}
        slots={SLOTS}
        month="2026-12"
        dates={['2026-12-21']}
        val={(d, k) => (k.endsWith('지도 1') ? '가나' : '')}
        cur={() => ''}
        unknown={() => false}
        known={['가나']}
        busy={false}
        ask={ask}
        onFill={(f) => fills.push(f)}
        onMsg={() => undefined}
        showCounts={false}
        onToggleCounts={() => undefined}
      />
    );
    await click(button('이 달 모두 지우기'));
    expect(ask).toHaveBeenCalledTimes(1);
    const calls = ask.mock.calls as unknown as [string, string][];
    expect(calls[0][0]).toContain('모두 지울까요?');
    expect(calls[0][1]).toBe('모두 지우기');
    expect(fills.length).toBe(1);
  });
  it('R3U-14: 다시 불러온 칸 막대에 버리는 방법을 적고, 되돌리기는 묻고 나서 버린다', async () => {
    const days = [day('2026-12-21', { '지도 1': '가나', '지도 2': '다라' })];
    const key = planDraftKey('mgr@x');
    keepPlanDraft(window.sessionStorage, key, LUNCH.key, '2026-12', { '2026-12-21': { [`${LUNCH.key}/지도 1`]: '다라' } }, () => '가나');
    const { ctx } = makeCtx({ days });
    const Plan = DutyViewParts.PlanTab as unknown as React.FC<Record<string, unknown>>;
    await render(<Plan {...ctx} />);
    expect(bodyText()).toContain("필요 없으면 '되돌리기'로 버릴 수 있습니다");
    await click(button('되돌리기'));
    expect(bodyText()).toContain('저장하지 않은 1칸을 버릴까요?');
    await click(button('그대로 두기'));
    await settle();
    expect(button('저장 (1칸)').disabled).toBe(false);
    await click(button('되돌리기'));
    const ok = buttons().filter((b) => (b.textContent || '').trim() === '버리기');
    await click(ok[ok.length - 1]);
    await settle();
    expect(buttons().some((b) => (b.textContent || '').indexOf('저장 (1칸)') >= 0)).toBe(false);
  }, 30000);

  const uncheck = async (name: string): Promise<void> => {
    const box = host.querySelector(`input[type="checkbox"][aria-label="${name}"]`) as HTMLInputElement;
    expect(box).toBeTruthy();
    await click(box);
  };

  it('예약하기: 이번에 뺀 선생님께 예전에 건 알림은 이름과 함께 묻고, 함께 지우기를 고를 때만 지운다', async () => {
    const days = [day('2026-12-21', { '지도 1': '가나', '지도 2': '다라' })];
    const left = item('2026-12-21', 1, '지도 2', 'b@x', '2026-12-18');
    const { ctx, calls } = makeCtx({ days, existing: [left] });
    await render(<Notice {...ctx} />);
    await uncheck('다라');
    await click(button('예약하기'));
    const ok = buttons().filter((b) => (b.textContent || '').trim() === '예약하기');
    await click(ok[ok.length - 1]);
    await settle();
    expect(bodyText()).toContain('받는 선생님에서 체크를 끈 다라 선생님께 예전에 걸어 둔');
    expect(bodyText()).toContain('알림 1건(아직 안 감)이 남아 있습니다');
    // 줄마다 누구 알림인지(R4U-6)
    expect(bodyText()).toContain('지도 2 · 다라 · 1일 전');
    // 기본은 '그대로 두기'(주 단추, 앞자리). '함께 지우기'는 보통 단추(R4U-6)
    const keep = button('그대로 두기');
    const drop = button('함께 지우기');
    expect(keep.className).toMatch(/ms-Button--primary/);
    expect(drop.className).not.toMatch(/ms-Button--primary/);
    expect(keep.compareDocumentPosition(drop) & Node.DOCUMENT_POSITION_FOLLOWING).toBeTruthy();
    await click(button('함께 지우기'));
    expect(calls.length).toBe(1);
    expect(calls[0].adds.map((x) => x.ToEmail)).toEqual(['a@x']);
    expect(calls[0].removes).toEqual([left.id]);
    expect(bodyText()).toContain('이번에 뺀 선생님 알림 1건을 지웠습니다');
  }, 30000);

  it("예약하기: 뺀 선생님 알림을 '그대로 두기'로 고르면 지우지 않고 그대로 둔다고 알린다", async () => {
    const days = [day('2026-12-21', { '지도 1': '가나', '지도 2': '다라' })];
    const left = item('2026-12-21', 1, '지도 2', 'b@x', '2026-12-18');
    const { ctx, calls } = makeCtx({ days, existing: [left] });
    await render(<Notice {...ctx} />);
    await uncheck('다라');
    await click(button('예약하기'));
    const ok = buttons().filter((b) => (b.textContent || '').trim() === '예약하기');
    await click(ok[ok.length - 1]);
    await settle();
    await click(button('그대로 두기'));
    expect(calls.length).toBe(1);
    expect(calls[0].removes).toEqual([]);
    expect(bodyText()).toContain('이번에 뺀 선생님께 예전에 건 알림 1건은 그대로 둡니다');
  }, 30000);

  it('R3F-11: 예전 판이 건 주말 당번 알림(금요일 오늘 문구)이 있으면 예약하기를 다시 누르라고 알린다', async () => {
    const days = [day('2026-12-26', { '지도 1': '가나' })];
    const wrong = { ...item('2026-12-26', 0, '지도 1', 'a@x', '2026-12-24'), message: '<b>[점심 오늘 당번]</b>' };
    const { ctx } = makeCtx({ days, existing: [wrong] });
    await render(<Notice {...ctx} />);
    const to = host.querySelector('input[aria-label="끝 날짜"]') as HTMLInputElement;
    await act(async () => {
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(to, '2026-12-26');
      to.dispatchEvent(new Event('input', { bubbles: true }));
    });
    await flush();
    expect(bodyText()).toContain('앱의 예전 버전이 걸어 둔 주말 당번 알림 1건');
    expect(bodyText()).toContain('한 번 더 눌러 주세요');
  }, 30000);

  it("R4U-6: 새로 걸 알림 없이 뺀 선생님 알림만 남았을 때 '그대로 두기'를 고르면 말없이 끝나지 않고 결과를 알린다", async () => {
    // 가나 대신 계정이 없는 분(마바)이 남아 새로 걸 알림이 없다
    const days = [day('2026-12-21', { '지도 1': '마바', '지도 2': '다라' })];
    const left = item('2026-12-21', 1, '지도 2', 'b@x', '2026-12-18');
    const { ctx, calls } = makeCtx({ days, existing: [left] });
    await render(<Notice {...ctx} />);
    await uncheck('다라');
    await click(button('예약하기'));
    await settle();
    expect(bodyText()).toContain('받는 선생님에서 체크를 끈 다라 선생님께');
    await click(button('그대로 두기'));
    await settle();
    expect(calls.length).toBe(0);
    expect(bodyText()).toContain('새로 걸 알림이 없습니다. 체크를 끈 선생님께 예전에 건 알림 1건은 그대로 둡니다');
  }, 30000);

  it('R4U-7: 예약하기는 오늘 알림을 바꿔 끼우지 않고, 내일 이후 같은 글 알림도 그대로 둔다(문의 이름만 달라도)', async () => {
    const days = [day('2026-12-21', { '지도 1': '가나' })];
    const tomorrow = { ...item('2026-12-21', 1, '지도 1', 'a@x', '2026-12-18'), message: 'x' };
    const { ctx, calls } = makeCtx({ days, existing: [tomorrow] });
    await render(<Notice {...ctx} />);
    await click(button('예약하기'));
    const ok = buttons().filter((b) => (b.textContent || '').trim() === '예약하기');
    await click(ok[ok.length - 1]);
    await settle();
    // 옛 글('x')과 새 글이 달라 내일 이후 알림은 바꿔 끼운다
    expect(calls.length).toBe(1);
    expect(calls[0].removes).toEqual([tomorrow.id]);
    expect(calls[0].adds.length).toBe(1);
    // 같은 글로 다시 걸린 상태에서 한 번 더 누르면 아무것도 바꾸지 않는다
    const same = { ...tomorrow, id: 'n1', message: calls[0].adds[0].Message.replace('문의: 담당 선생님', '문의: 다른 분 선생님') };
    ctx.reminders = { ...(ctx.reminders as object), itemsOn: jest.fn(async () => [same]) };
    (ctx.reminders as { replace: jest.Mock }).replace = jest.fn(async (adds: IRemindFields[], removes: string[]) => {
      calls.push({ adds, removes });
      return { added: adds.length, removed: removes.length, total: adds.length, stopped: false, leftover: 0, failedRemove: 0 };
    });
    await act(async () => {
      root!.unmount();
    });
    host.innerHTML = '';
    await render(<Notice {...ctx} />);
    await click(button('예약하기'));
    const ok2 = buttons().filter((b) => (b.textContent || '').trim() === '예약하기');
    await click(ok2[ok2.length - 1]);
    await settle();
    expect(calls.length).toBe(2);
    expect(calls[1]).toEqual({ adds: [], removes: [] });
    expect(bodyText()).toContain('이미 걸려 있는 같은 알림 1건은 그대로 둡니다');
  }, 30000);

  it("R3U-16: 확인 창 전 걸린 알림을 읽는 동안 단추는 '걸린 알림 확인 중...'", async () => {
    const days = [day('2026-12-21', { '지도 1': '가나' })];
    const { ctx, reminders } = makeCtx({ days });
    let release: () => void = () => undefined;
    reminders.itemsOn.mockImplementation(() => new Promise((resolve) => (release = () => resolve([]))));
    await render(<Notice {...ctx} />);
    release();
    await flush();
    reminders.itemsOn.mockImplementation(() => new Promise((resolve) => (release = () => resolve([]))));
    await act(async () => {
      button('예약하기').click();
    });
    expect(bodyText()).toContain('걸린 알림 확인 중...');
    expect(bodyText()).not.toContain('예약 중...');
    release();
    await flush();
  }, 30000);

  const typeIn = async (label: string, v: string): Promise<void> => {
    const input = host.querySelector(`input[aria-label="${label}"]`) as HTMLInputElement;
    expect(input).toBeTruthy();
    await act(async () => {
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, v);
      input.dispatchEvent(new Event('input', { bubbles: true }));
    });
  };
  const cell = (label: string): string => (host.querySelector(`input[aria-label="${label}"]`) as HTMLInputElement).value;

  it('DUT-7 당번 정하기: 저장하는 동안 이어서 적은 칸은 저장이 끝나도 남는다', async () => {
    keepPlanDraft(window.sessionStorage, planDraftKey('mgr@x'), LUNCH.key, '2026-12', { '2026-12-21': { [`${LUNCH.key}/지도 1`]: '다라' } }, () => '가나');
    const days = [day('2026-12-21', { '지도 1': '가나' })];
    let finish: () => void = () => undefined;
    const store = {
      load: jest.fn(async () => undefined),
      setCells: jest.fn(
        () =>
          new Promise((resolve) => {
            finish = () => {
              days[0].cells[`${LUNCH.key}/지도 1`] = '다라';
              resolve({ n: 1, warnings: [] });
            };
          })
      )
    };
    const { ctx } = makeCtx({ days, store });
    ctx.reschedule = jest.fn(async () => ({ n: 0, missing: [], level: 'ok', text: '' }));
    const Plan = DutyViewParts.PlanTab as unknown as React.FC<Record<string, unknown>>;
    await render(<Plan {...ctx} />);
    await click(button('저장 (1칸)'));
    // 시험 명단에 없는 이름이라 한 번 묻는다
    await click(button('그래도 저장'));
    await typeIn('12월 22일(화) 지도 1', '가나');
    finish();
    await flush();
    expect(store.setCells).toHaveBeenCalledTimes(1);
    expect(bodyText()).toContain('1칸을 당번표 엑셀에 저장했습니다');
    expect(cell('12월 22일(화) 지도 1')).toBe('가나');
    expect(cell('12월 21일(월) 지도 1')).toBe('다라');
    expect(button('저장 (1칸)').disabled).toBe(false);
  }, 30000);

  it('R2C-3 당번 정하기: 표와 같은 칸은 적어 둔 칸으로 남지 않아, 그사이 다른 분이 바꾼 당번을 옛 이름으로 되돌리지 않는다', async () => {
    // 표는 이번 달로 열린다. 시험이 도는 달에 따라 표가 달라지지 않게 오늘을 정해 둔다(makeCtx의 today와 같은 날)
    jest.useFakeTimers({ now: new Date('2026-12-14T03:00:00.000Z'), doNotFake: ['nextTick', 'setImmediate', 'clearImmediate', 'setTimeout', 'clearTimeout', 'setInterval', 'clearInterval', 'queueMicrotask', 'requestAnimationFrame', 'cancelAnimationFrame', 'requestIdleCallback', 'cancelIdleCallback', 'hrtime', 'performance'] });
    // 저장을 시작할 때 적혀 있던 칸은 바뀌지 않았어도 뺀다
    expect(draftAfterSave({ d1: { a: '가나', b: '다라', c: '바사' } }, { d1: { a: '가나', b: '다라 ', c: '마바' } })).toEqual({ d1: { c: '바사' } });
    const days = [day('2026-12-21', { '지도 1': '가나', '지도 2': '다라' })];
    const { ctx } = makeCtx({ days });
    const Plan = DutyViewParts.PlanTab as unknown as React.FC<Record<string, unknown>>;
    await render(<Plan {...ctx} />);
    // 고쳤다가 원래 이름으로 되돌려 적음
    await typeIn('12월 21일(월) 지도 1', '다라');
    expect(button('저장 (1칸)').disabled).toBe(false);
    await typeIn('12월 21일(월) 지도 1', '가나');
    // 그사이 다른 분이 그 칸을 바꾼 표가 들어옴
    days[0].cells[`${LUNCH.key}/지도 1`] = '마바';
    await typeIn('12월 21일(월) 지도 2', '가나');
    expect(cell('12월 21일(월) 지도 1')).toBe('마바');
    expect(button('저장 (1칸)').disabled).toBe(false);
  }, 30000);

  it('DUT-6 저장 안 한 칸: 자리 이름을 바꾸면 새 이름으로 옮기고 뺀 자리만 버린다, 저장한 칸만 뺀다', () => {
    const k = (s: string): string => `${LUNCH.key}/${s}`;
    const draft = { '2026-12-21': { [k('가')]: '김', [k('나')]: '이', [k('다')]: '박' } };
    // 설명만 고침
    expect(draftAfterSlots(draft, LUNCH.key, [], [{ name: '가' }, { name: '나' }, { name: '다' }])).toEqual(draft);
    // 두 자리 이름을 서로 바꾸고 하나는 뺌
    expect(draftAfterSlots(draft, LUNCH.key, [{ from: '가', to: '나' }, { from: '나', to: '가' }], [{ name: '나' }, { name: '가' }])).toEqual({ '2026-12-21': { [k('나')]: '김', [k('가')]: '이' } });
    expect(draftAfterSave({ d1: { a: '김 ', b: '이' }, d2: { a: '박' } }, { d1: { a: '김', b: '최' } })).toEqual({ d1: { b: '이' }, d2: { a: '박' } });
  });

  it("DUT-6 당번 정하기: 위치 설명만 고쳐 '자리 저장'을 눌러도 아래 표에 적어 둔 칸은 남는다", async () => {
    const save = jest.spyOn(config, 'saveSettingsAs').mockImplementation(async (_g, _d, s) => s);
    keepPlanDraft(window.sessionStorage, planDraftKey('mgr@x'), LUNCH.key, '2026-12', { '2026-12-21': { [`${LUNCH.key}/지도 1`]: '다라' } }, () => '가나');
    const { ctx } = makeCtx({ days: [day('2026-12-21', { '지도 1': '가나' })], store: { load: jest.fn(async () => undefined), renameSlots: jest.fn(async () => 0) } });
    const Plan = DutyViewParts.PlanTab as unknown as React.FC<Record<string, unknown>>;
    await render(<Plan {...ctx} />);
    const desc = host.querySelector('input[placeholder^="예: 본관"]') as HTMLInputElement;
    await act(async () => {
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(desc, '1층 복도');
      desc.dispatchEvent(new Event('input', { bubbles: true }));
    });
    await click(button('자리 저장'));
    expect(save).toHaveBeenCalledTimes(1);
    expect(bodyText()).toContain('자리를 2개로 저장했습니다');
    expect(cell('12월 21일(월) 지도 1')).toBe('다라');
    save.mockRestore();
  }, 30000);

  const GATE = DUTY_KINDS.find((k) => k.key === 'gate')!;
  const trimmed = (t: string): HTMLButtonElement[] => buttons().filter((b) => (b.textContent || '').trim() === t);
  const fill = async (el: Element, v: string): Promise<void> => {
    const P = el.tagName === 'TEXTAREA' ? HTMLTextAreaElement : HTMLInputElement;
    await act(async () => {
      Object.getOwnPropertyDescriptor(P.prototype, 'value')!.set!.call(el, v);
      el.dispatchEvent(new Event('input', { bubbles: true }));
    });
    await flush();
  };

  it("R4D-1 당번 정하기: '이 지도 선생님' 창을 연 채 지도를 바꾸면 닫히고, 다시 열면 바꾼 지도 명단이 나온다", async () => {
    const wrote: string[] = [];
    const { ctx } = makeCtx({
      days: [],
      store: { loadFor: jest.fn(async () => undefined), writeKindTeachers: async (k: { key: string }, l: { name: string }[]) => wrote.push(`${k.key}:${l.map((x) => x.name).join()}`) }
    });
    ctx.myKinds = [LUNCH, GATE];
    ctx.book = { days: [], requests: [], teachers: [], kindTeachers: { lunch: [{ name: '가나', email: 'a@x' }], gate: [{ name: '다라', email: 'b@x' }] }, files: {} };
    const Plan = DutyViewParts.PlanTab as unknown as React.FC<Record<string, unknown>>;
    await render(<Plan {...ctx} />);
    await click(button(`👥 ${LUNCH.short} 선생님`));
    expect(bodyText()).toContain(`${LUNCH.name}에 들어가는 선생님`);
    await click(button(GATE.name));
    expect(bodyText()).not.toContain('에 들어가는 선생님 (');
    await click(button(`👥 ${GATE.short} 선생님`));
    await click(trimmed('저장').pop()!);
    expect(wrote).toEqual(['gate:다라']);
    // 고르던 것이 있으면 지도를 바꾸기 전에 묻는다
    await click(button('모두 빼기'));
    await click(button(LUNCH.name));
    expect(bodyText()).toContain('적던 내용이 있습니다');
    await click(button('계속 적기'));
    await settle();
    expect(bodyText()).toContain(`${GATE.name}에 들어가는 선생님 (0명)`);
  }, 30000);

  it('R4D-2 당번 정하기: 자리 설정 저장이 실패한 뒤 다른 지도로 옮기면 다시 저장 단추가 없고, 돌아오면 그 지도 자리로 저장한다', async () => {
    const saves: unknown[] = [];
    let down = true;
    const locked: boolean[] = [];
    const renameSlots = async (): Promise<number> => {
      await new Promise((resolve) => setTimeout(resolve, 0));
      // 저장하는 동안 적으면 끝날 때 지워지므로 그동안은 칸을 막는다(R4B-3과 같은 꼴)
      locked.push((host.querySelector('input[placeholder^="예: 본관"]') as HTMLInputElement).disabled);
      return 1;
    };
    const save = jest.spyOn(config, 'saveSettingsAs').mockImplementation(async (_g, _d, s) => {
      if (down) throw new Error('연결 끊김');
      saves.push((s as { duty: { slots: unknown } }).duty.slots);
      return s;
    });
    const { ctx } = makeCtx({ days: [], store: { load: jest.fn(async () => undefined), renameSlots } });
    ctx.myKinds = [LUNCH, GATE];
    const Plan = DutyViewParts.PlanTab as unknown as React.FC<Record<string, unknown>>;
    await render(<Plan {...ctx} />);
    await fill(host.querySelector('input[value="지도 1"]')!, '급식실 앞');
    await click(button('자리 저장'));
    expect(button('자리 설정 다시 저장')).toBeTruthy();
    await click(button(GATE.name));
    await click(button('저장하지 않고 닫기'));
    await settle();
    expect(trimmed('자리 설정 다시 저장').length).toBe(0);
    await click(button(LUNCH.name));
    down = false;
    await click(button('자리 설정 다시 저장'));
    expect(locked).toEqual([true, true]);
    expect(saves).toEqual([{ lunch: [{ name: '급식실 앞' }, { name: '지도 2' }] }]);
    expect(bodyText()).toContain(`${LUNCH.name} 자리를 2개로 저장했습니다`);
    expect(trimmed('자리 설정 다시 저장').length).toBe(0);
    save.mockRestore();
  }, 30000);

  it('R4B-3 안내 문구·예약 알림 문구: 저장하는 동안 이어서 적은 글은 저장이 끝나도 남는다', async () => {
    let finish: () => void = () => undefined;
    const save = jest.spyOn(config, 'saveSettingsAs').mockImplementation((_g, _d, s) => new Promise((resolve) => (finish = () => resolve(s))));
    const { ctx } = makeCtx({ days: [day('2026-12-21', { '지도 1': '가나' })] });
    await render(<Notice {...ctx} />);
    const boxes = (): HTMLTextAreaElement[] => (Array.prototype.slice.call(host.querySelectorAll('textarea')) as HTMLTextAreaElement[]).filter((x) => /안내/.test(x.placeholder));
    for (const [i, name] of [[0, '안내 문구 저장'], [1, '예약 알림 문구 저장']] as [number, string][]) {
      await fill(boxes()[i], '첫 글');
      await click(button(name));
      await fill(boxes()[i], '첫 글과 이어 적은 글');
      finish();
      await flush();
      expect(boxes()[i].value).toBe('첫 글과 이어 적은 글');
    }
    expect(save).toHaveBeenCalledTimes(2);
    save.mockRestore();
  }, 30000);

  it('DUT-14 지금 보내기: 계정을 못 찾은 분과 연결 문제로 못 보낸 분을 나눠 알린다', async () => {
    const { ctx } = makeCtx({ days: [day('2026-12-21', { '지도 1': '가나', '지도 2': '바사' })] });
    ctx.chat = jest.fn(async () => Promise.reject(new Error('잠깐 연결이 끊겼습니다')));
    await render(<Notice {...ctx} />);
    await click(button('명께 보내기'));
    const ok = buttons().filter((b) => (b.textContent || '').trim() === '보내기');
    await click(ok[ok.length - 1]);
    await settle();
    expect(bodyText()).toContain('계정을 찾지 못한 분: 바사.');
    expect(bodyText()).toMatch(/보내지 못한 분: 가나\. .*잠깐 연결이 끊겼습니다.*다시 보내 주세요/);
  }, 30000);

  it('R3G-1 지금 보내기: 응답이 끊긴 분은 다시 누를 때 묻고, 같은 이름 선생님 가운데 받은 분께는 또 가지 않는다', async () => {
    const { ctx } = makeCtx({ days: [day('2026-12-21', { '지도 1': '가나', '지도 2': '바사' })] });
    ctx.sharedMails = (n: string) => (n === '바사' ? { emails: ['p@x', 'q@x'], names: ['바사(국어)', '바사(수학)'], missing: [] } : { emails: [], names: [], missing: [] });
    const got: string[] = [];
    const fail: { [k: string]: number } = { 가나: 504, 'q@x': 403 };
    ctx.chat = jest.fn(async (name: string, mail?: string) => {
      const k = mail || name;
      const st = fail[k];
      delete fail[k];
      if (!st || st === 504) got.push(k);
      if (st) throw Object.assign(new Error('x'), { status: st });
      return true;
    });
    const press = async (): Promise<void> => {
      await click(button('명께 보내기'));
    };
    const yes = async (t: string): Promise<void> => {
      const b = buttons().filter((x) => (x.textContent || '').trim() === t);
      await click(b[b.length - 1]);
      await settle();
    };
    await render(<Notice {...ctx} />);
    await press();
    await yes('보내기');
    expect(got).toEqual(['가나', 'p@x']);
    expect(bodyText()).toContain('가나(응답이 끊겼습니다. 이미 갔을 수 있습니다)');
    expect(bodyText()).toContain('보낼 권한이 없습니다');
    await press();
    expect(bodyText()).toContain('가나 선생님은 지난번에 응답이 끊겨 이미 받았을 수 있습니다');
    await yes('그래도 보내기');
    expect(got).toEqual(['가나', 'p@x', '가나', 'q@x']);
    expect(bodyText()).toContain('채팅 2명 보냄.');
  }, 30000);

  it('DUT-13 예약하기: NEIS 휴업일을 다 읽은 뒤에 계획을 세워 그날 당번 알림은 걸지 않는다', async () => {
    let ready = false;
    const { ctx, calls } = makeCtx({ days: [day('2026-12-21', { '지도 1': '가나' }), day('2026-12-22', { '지도 1': '다라' })], off: (d) => ready && d === '2026-12-21' });
    ctx.offReady = jest.fn(async () => {
      await new Promise((resolve) => setTimeout(resolve, 0));
      ready = true;
    });
    ctx.offMsg = 'NEIS 휴업일을 읽지 못해';
    await render(<Notice {...ctx} />);
    ready = false;
    await click(button('예약하기'));
    const ok = buttons().filter((b) => (b.textContent || '').trim() === '예약하기');
    await click(ok[ok.length - 1]);
    await settle();
    expect(calls.length).toBe(1);
    // 12-22 당번의 1일 전은 휴업일(12-21)을 건너뛴 금요일
    expect(calls[0].adds.map((x) => [x.ToEmail, x.NotifyDate])).toEqual([['b@x', '2026-12-18']]);
    expect(bodyText()).toContain('NEIS 휴업일을 읽지 못해');
  }, 30000);

  it('DUT-13 NEIS 휴업일 읽기: 부를 때 한 번만 읽고, 실패하면 알리고 다음에 다시 읽는다', async () => {
    const g2 = globalThis as unknown as { fetch: unknown };
    const real = g2.fetch;
    const row = { AA_YMD: '20261221', EVENT_NM: '재량휴업일', SBTR_DD_SC_NM: '휴업일' };
    let down = true;
    const f = jest.fn(async () => {
      if (down) throw new Error('x');
      return { ok: true, json: async () => ({ SchoolSchedule: [{ head: [{ list_total_count: 1 }, { RESULT: { CODE: 'INFO-000' } }] }, { row: [row] }] }) };
    });
    g2.fetch = f;
    window.localStorage.clear();
    try {
      let hook: ReturnType<typeof useNeisOff> | undefined;
      const H = (): React.ReactElement => {
        hook = useNeisOff({ key: 'k' } as never, '2026-12-14');
        return <i>{hook.msg}</i>;
      };
      await render(<H />);
      expect(f).not.toHaveBeenCalled();
      await act(async () => hook!.ready());
      expect(bodyText()).toContain('NEIS 휴업일을 읽지 못해');
      expect(hook!.events()).toEqual({});
      down = false;
      await act(async () => hook!.ready());
      await act(async () => hook!.ready());
      expect(f).toHaveBeenCalledTimes(2);
      expect(hook!.events()['2026-12-21']).toMatchObject({ off: true, name: '재량휴업일' });
      expect(bodyText()).toBe('');
    } finally {
      g2.fetch = real;
      window.localStorage.clear();
    }
  });

  it('DUT-12 오늘 한눈에: 학사일정에 휴업일로 든 날은 학기 시간표를 보이지 않고 까닭을 알린다(학사일정 칸을 닫아 두어도)', async () => {
    const g2 = globalThis as unknown as { fetch: unknown };
    const real = g2.fetch;
    const row = { AA_YMD: targetDay().date.replace(/-/g, ''), EVENT_NM: '재량휴업일', SBTR_DD_SC_NM: '휴업일' };
    g2.fetch = jest.fn(async () => ({ ok: true, json: async () => ({ SchoolSchedule: [{ head: [{ list_total_count: 1 }, { RESULT: { CODE: 'INFO-000' } }] }, { row: [row] }] }) }));
    window.localStorage.clear();
    try {
      const props = {
        graph: {},
        config: { rosterFilePath: 'x.xlsx' },
        data: { me: { id: 'me', mail: 'a@x', userPrincipalName: 'a@x', displayName: '가나' }, settings: { neis: { key: 'k' } }, settingsLoc: {}, homerooms: [] },
        myName: '가나',
        showDuty: false,
        canOpen: () => false,
        onOpen: () => undefined,
        forceOpen: true,
        hidden: ['week', 'meal', 'changes']
      };
      const Card = TodayCard as unknown as React.FC<Record<string, unknown>>;
      await render(<Card {...props} />);
      await flush();
      expect(bodyText()).toContain('학사일정에 쉬는 날(재량휴업일)이라 수업을 보이지 않습니다.');
      expect(bodyText()).not.toContain('불러오지 못했습니다');
    } finally {
      g2.fetch = real;
      window.localStorage.clear();
    }
  });
});
