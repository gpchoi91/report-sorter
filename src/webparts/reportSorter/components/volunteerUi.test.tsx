/**
 * @jest-environment jsdom
 */
/**
 * 봉사활동 화면 시험(2.5.0). 가짜 드라이브·가짜 채팅만 쓴다. 실제 학교 시스템에는 보내지 않는다. 이름·메일은 지어낸 값.
 */
jest.setTimeout(30000);
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));

import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act } from 'react-dom/test-utils';
import { TextDecoder as TD, TextEncoder as TE } from 'util';
import { Graph, GraphError } from '../services/graph';
import { DEFAULT_CONFIG, IAppConfig, IAppData } from '../services/config';
import { IStudent } from '../services/classify';
import { IVol, sigOf } from '../services/volunteer';
import { currentSchoolYear } from '../services/classify';
import { setCertReaders } from '../services/volunteerCert';
import { VolunteerView } from './VolunteerView';
import { VolunteerBox, staleVols } from './VolunteerBox';
import { MyClassVolunteer } from './MyClassVolunteer';
import { setAppEnv } from '../services/env';
import { saveSeal } from '../services/sealStore';
import { loadExcelJS } from '../services/excelSplit';
import { NeisSample, neisSheet } from '../services/volunteerNeis.testkit';
import type { IMyClassCtx } from './MyClassView';

const g0 = globalThis as unknown as { TextEncoder?: unknown; TextDecoder?: unknown; IS_REACT_ACT_ENVIRONMENT?: boolean };
if (!g0.TextEncoder) g0.TextEncoder = TE;
if (!g0.TextDecoder) g0.TextDecoder = TD;
g0.IS_REACT_ACT_ENVIRONMENT = true;

/** 가짜 드라이브와 채팅 */
class FakeGraph {
  public files: { [path: string]: { id: string; eTag: string; data: ArrayBuffer } } = {};
  public chats: { to: string; html: string }[] = [];
  public failRead = '';
  public failWrite = '';
  public failChat = '';
  /** 이 분께는 채팅이 간 뒤 답만 끊긴다 */
  public cutChat = '';
  private n = 0;
  private put(path: string, data: ArrayBuffer): { id: string; eTag: string; webUrl: string; name: string; size: number } {
    if (this.failWrite && path.indexOf(this.failWrite) >= 0) throw new GraphError(503, 'x', '서버 오류');
    const old = this.files[path];
    this.files[path] = { id: old ? old.id : `i${++this.n}`, eTag: `e${++this.n}`, data };
    return this.item(path);
  }
  private item(path: string): { id: string; eTag: string; webUrl: string; name: string; size: number } {
    const f = this.files[path];
    return { id: f.id, eTag: f.eTag, webUrl: `https://school.example/${encodeURIComponent(path)}`, name: path.split('/').pop()!, size: f.data.byteLength };
  }
  public json(path: string): any { // eslint-disable-line @typescript-eslint/no-explicit-any
    const f = this.files[path];
    return f && JSON.parse(new TD().decode(new Uint8Array(f.data)));
  }
  public seed(path: string, value: unknown): void {
    this.put(path, new TE().encode(JSON.stringify(value)).buffer as ArrayBuffer);
  }
  public fail(what: 'failRead' | 'failWrite' | 'failChat', v: string): void {
    this[what] = v;
  }
  public asGraph(): Graph {
    const self = this;
    const g = {
      getItemByPath: async (_d: string, p: string) => {
        if (self.failRead && p.indexOf(self.failRead) >= 0) throw new GraphError(503, 'x', '서버 오류');
        return self.files[p] ? self.item(p) : undefined;
      },
      listChildren: async () => [],
      call: async (_m: string, url: string) => {
        const m = /items\/(i\d+)\/content/.exec(url);
        const p = m && Object.keys(self.files).filter((k) => self.files[k].id === m[1])[0];
        if (!p) throw new GraphError(404, 'x', '없음');
        // jsdom과 Node의 ArrayBuffer가 달라 값으로 돌려준다
        return JSON.parse(new TD().decode(new Uint8Array(self.files[p].data)));
      },
      replaceContent: async (_d: string, id: string, data: ArrayBuffer, tag?: string) => {
        const p = Object.keys(self.files).filter((k) => self.files[k].id === id)[0];
        if (tag && self.files[p].eTag !== tag) throw new GraphError(412, 'x', '충돌');
        return self.put(p, data);
      },
      upload: async (_d: string, p: string, data: ArrayBuffer, how: string) => {
        if (how === 'fail' && self.files[p]) throw new GraphError(409, 'x', '있음');
        return self.put(p, data);
      },
      findUser: async (email?: string, name?: string) => ({ id: email || name || '', displayName: name || '' }),
      sendOneOnOne: async (_me: string, to: string, html: string) => {
        if (self.failChat && to === self.failChat) throw new GraphError(403, 'x', '막힘');
        self.chats.push({ to, html });
        if (self.cutChat && to === self.cutChat) throw new GraphError(504, 'x', 'Gateway Timeout');
      }
    };
    return g as unknown as Graph;
  }
}

const Y = currentSchoolYear();
const SCHOOL = `설정/봉사활동/${Y}학년도/학교 활동.json`;
const CLS = (c: string): string => `설정/봉사활동/${Y}학년도/${c}.json`;
const NAMES = ['가온', '나래', '다솜', '라온', '마루', '바다'];
const students: IStudent[] = [];
[1, 2].forEach((c) => NAMES.forEach((n, i) => students.push({ grade: 1, cls: c, num: i + 1, name: `${c === 1 ? '한' : '두'}${n}` } as IStudent)));
const homerooms = [
  { grade: 1, cls: 1, teacherName: '담일', teacherEmail: 't1@school.kr' },
  { grade: 1, cls: 2, teacherName: '담이', teacherEmail: 't2@school.kr' }
];
const dataOf = (mail: string, name: string): IAppData =>
  ({
    driveId: 'd',
    rosterDriveId: 'd',
    homerooms,
    students,
    rosterYear: Y,
    me: { id: mail, displayName: name, mail, userPrincipalName: mail },
    settings: { features: { volunteer: { mode: 'all' }, myclass: { mode: 'all' } } },
    settingsLoc: { driveId: 'd', path: '설정' }
  }) as unknown as IAppData;
const config: IAppConfig = DEFAULT_CONFIG;

let root: Root;
let box: HTMLDivElement;
beforeEach(() => {
  box = document.createElement('div');
  document.body.appendChild(box);
  root = createRoot(box);
});
afterEach(() => {
  act(() => root.unmount());
  document.body.innerHTML = '';
});
const wait = async (ms: number = 30): Promise<void> => {
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, ms));
  });
};
/** 조건이 될 때까지(엑셀 만들기 등) */
const until = async (f: () => boolean, what: string): Promise<void> => {
  for (let i = 0; i < 100; i++) {
    if (f()) return;
    await wait(50);
  }
  throw new Error(`기다렸지만 안 됨: ${what}\n${document.body.textContent}`);
};
const text = (): string => document.body.textContent || '';
const all = (sel: string): HTMLElement[] => Array.prototype.slice.call(document.body.querySelectorAll(sel));
const btn = (t: string): HTMLButtonElement => {
  const b = all('button').filter((x) => (x.textContent || '').indexOf(t) >= 0 && !x.closest('[hidden]'))[0] as HTMLButtonElement;
  if (!b) throw new Error(`단추 없음: ${t}\n${text()}`);
  return b;
};
const click = async (t: string): Promise<void> => {
  const b = btn(t);
  if (b.disabled) throw new Error(`꺼진 단추: ${t}`);
  await act(async () => {
    b.click();
  });
  await wait();
};
/** 앱 확인 창의 단추 */
const confirmBtn = async (t: string): Promise<void> => {
  await until(() => all('[role=dialog] button,[role=alertdialog] button').some((x) => (x.textContent || '').trim() === t), `확인 창 ${t}`);
  await act(async () => {
    all('[role=dialog] button,[role=alertdialog] button').filter((x) => (x.textContent || '').trim() === t)[0].click();
  });
  await wait();
};
const type = async (label: string, value: string): Promise<void> => {
  const l = all('label').filter((x) => (x.textContent || '').indexOf(label) === 0 && !x.closest('[hidden]'))[0];
  if (!l) throw new Error(`칸 없음: ${label}`);
  const el = l.querySelector('input,textarea,select') as HTMLInputElement;
  const proto = el.tagName === 'SELECT' ? HTMLSelectElement.prototype : el.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
  await act(async () => {
    Object.getOwnPropertyDescriptor(proto, 'value')!.set!.call(el, value);
    el.dispatchEvent(new Event(el.tagName === 'SELECT' ? 'change' : 'input', { bubbles: true }));
  });
};
const show = async (el: React.ReactElement): Promise<void> => {
  await act(async () => {
    root.render(el);
  });
  await wait();
};
const vol = (o: Partial<IVol>): IVol => ({
  id: 'v1', name: '환경지킴이', at: `${Y}-05-01T00:00:00.000Z`, by: { name: '김담당', email: 'me@school.kr' }, kind: '학교',
  from: `${Y}-05-02`, to: `${Y}-05-03`, hours: 4, place: '(학교)새솔고등학교', what: '교내 환경 보호 활동', area: '', students: [{ id: '10101', name: '한가온' }, { id: '10203', name: '두다솜' }], ...o
});
const ctxOf = (g: FakeGraph, mail: string = 't1@school.kr', cls: number = 1): IMyClassCtx => {
  const data = dataOf(mail, cls === 1 ? '담일' : '담이');
  return { data, graph: g.asGraph(), config, appName: '', hr: homerooms[cls - 1], year: Y, students: students.filter((s) => s.cls === cls).map((s) => ({ ...s, id: `1010${s.num}`.replace(/^101/, `10${cls}`) })) } as unknown as IMyClassCtx;
};

describe('봉사활동 기록하기', () => {
  it('① 이름과 학생만 저장 → 첫 안내, ② 나중에 채워 확정 → 확정 안내와 반 엑셀', async () => {
    const g = new FakeGraph();
    await show(<VolunteerView data={dataOf('me@school.kr', '김담당')} graph={g.asGraph()} config={config} />);
    await until(() => text().indexOf('지금 어디까지') >= 0, '새로 기록');
    await click('이름과 학생만 정해졌어요');
    await type('활동 이름', '환경지킴이');
    await click('학번 붙여넣기');
    await type('붙여 넣는 칸', '10101\n10203 두다솜');
    expect(text()).toContain('2명 찾음');
    await click('명 넣기');
    expect(text()).toContain('고른 학생 2명');
    await click('저장하고 담임께 첫 안내 보내기');
    await confirmBtn('저장하기');
    await until(() => g.chats.length === 2 && text().indexOf('저장했습니다') >= 0, '첫 안내');
    const saved = g.json(SCHOOL).vols[0];
    expect(saved.students.map((s: { id: string }) => s.id)).toEqual(['10101', '10203']);
    expect(Object.keys(saved.told)).toEqual(['1-1', '1-2']);
    expect(g.chats.map((c) => c.to)).toEqual(['t1@school.kr', 't2@school.kr']);
    // 방금 알린 반을 '알리지 않은 반'으로 보이지 않는다(같은 채팅이 두 번 가지 않게)
    expect(text()).not.toContain('알리지 않은 반');
    // 내가 기록한 활동으로 넘어가 있고, 빈칸이 보인다
    expect(text()).toContain('정하는 중');
    await click('직접 적기');
    await type('시작일자', `${Y}-05-02`);
    await type('시간', '4시간');
    await type('봉사활동내용', '교내 환경 보호 활동');
    await click('확정하고 담임 2개 반에 알리기');
    expect(text()).toContain('하루 활동');
    await confirmBtn('확정하기');
    await until(() => text().indexOf('확정해 저장했습니다') >= 0, '확정');
    const v = g.json(SCHOOL).vols[0];
    expect(v.fixedAt).toBeTruthy();
    expect(v.to).toBe(`${Y}-05-02`);
    expect(v.hours).toBe(4);
    expect(g.chats.length).toBe(4);
    expect(Object.keys(g.files).filter((k) => /봉사활동 기록\.xlsx$/.test(k)).length).toBe(2);
    await until(() => text().indexOf('나이스에 넣음 0 / 2반') >= 0, '반별 현황');
    // 확정 뒤에는 알릴 반이 남지 않는다
    expect(text()).not.toContain('알리지 않은 반');
  });

  it('기록을 못 읽으면 새로 적는 화면을 열지 않고, 다시 시도로 이어진다', async () => {
    const g = new FakeGraph();
    g.fail('failRead', '학교 활동');
    await show(<VolunteerView data={dataOf('me@school.kr', '김담당')} graph={g.asGraph()} config={config} />);
    await until(() => text().indexOf('읽지 못했습니다') >= 0, '오류');
    expect(text()).not.toContain('지금 어디까지');
    g.fail('failRead', '');
    await act(async () => {
      (all('button,a').filter((x) => x.textContent === '다시 시도')[0]).click();
    });
    await until(() => text().indexOf('지금 어디까지') >= 0, '다시');
  });

  it('저장이 실패하면 적은 내용이 남고, 채팅은 가지 않는다', async () => {
    const g = new FakeGraph();
    await show(<VolunteerView data={dataOf('me@school.kr', '김담당')} graph={g.asGraph()} config={config} />);
    await until(() => text().indexOf('지금 어디까지') >= 0, '새로 기록');
    await type('활동 이름', '도서관 봉사');
    await click('학번 붙여넣기');
    await type('붙여 넣는 칸', '10102');
    await click('명 넣기');
    g.fail('failWrite', '학교 활동');
    await click('저장하고 담임께 첫 안내 보내기');
    await confirmBtn('저장하기');
    await until(() => text().indexOf('저장하지 못했습니다') >= 0, '실패');
    expect(g.chats.length).toBe(0);
    expect((all('input[placeholder="예: 환경지킴이"]')[0] as HTMLInputElement).value).toBe('도서관 봉사');
  });

  it('한 반에 채팅이 막히면 그 반만 알리지 못한 반으로 남고, 다시 알릴 수 있다', async () => {
    const g = new FakeGraph();
    g.seed(SCHOOL, { vols: [vol({})] });
    g.fail('failChat', 't2@school.kr');
    await show(<VolunteerView data={dataOf('me@school.kr', '김담당')} graph={g.asGraph()} config={config} mine />);
    await until(() => text().indexOf('환경지킴이') >= 0, '목록');
    await click('확정하고 담임께 알리기');
    await confirmBtn('확정하고 알리기');
    await until(() => text().indexOf('알리지 못한 반: 1학년 2반') >= 0, '실패 반');
    g.fail('failChat', '');
    await until(() => text().indexOf('알리지 않은 반이 1개') >= 0, '남은 반');
    // 앞 확인 창이 닫히는 움직임이 끝난 뒤(사람이 누르는 빠르기)
    await wait(500);
    await click('지금 알리기');
    await confirmBtn('알리기');
    await until(() => g.chats.length === 2, '다시 알림');
    await until(() => text().indexOf('알리지 않은 반') < 0, '다 알림');
  });

  it('응답이 끊겨 담임이 이미 받았을 수 있는 반은 다시 알리기 전에 묻는다(R3G-1)', async () => {
    const g = new FakeGraph();
    g.seed(SCHOOL, { vols: [vol({})] });
    g.cutChat = 't2@school.kr';
    await show(<VolunteerView data={dataOf('me@school.kr', '김담당')} graph={g.asGraph()} config={config} mine />);
    await until(() => text().indexOf('환경지킴이') >= 0, '목록');
    await click('확정하고 담임께 알리기');
    await confirmBtn('확정하고 알리기');
    await until(() => text().indexOf('알리지 못한 반: 1학년 2반(응답이 끊겼습니다. 이미 갔을 수 있습니다)') >= 0, '실패 반');
    g.cutChat = '';
    await until(() => text().indexOf('알리지 않은 반이 1개') >= 0, '남은 반');
    await wait(500);
    await click('지금 알리기');
    await until(() => text().indexOf('1학년 2반 담임 선생님은 지난번에 응답이 끊겨 이미 받았을 수 있습니다') >= 0, '물음');
    expect(g.chats.length).toBe(2);
    await confirmBtn('그래도 알리기');
    await until(() => text().indexOf('알리지 않은 반') < 0, '다 알림');
    expect(g.chats.length).toBe(3);
  });

  it('확인서 파일만 보관하지 못하면 실제로 있는 단추로 다시 올리라고 한다(R3I-8)', async () => {
    const pick = async (): Promise<void> => {
      setCertReaders(async () => ({ hwp: async () => { throw new Error('깨짐'); }, pdf: async () => { throw new Error('깨짐'); }, image: async () => { throw new Error('깨짐'); } }) as never);
      const f = new File([new Uint8Array([1])], '확인서.pdf', { type: 'application/pdf' });
      (f as unknown as { arrayBuffer: () => Promise<ArrayBuffer> }).arrayBuffer = async () => new Uint8Array([1]).buffer;
      const input = all('input[type=file]').filter((x) => !x.closest('[hidden]'))[0] as HTMLInputElement;
      Object.defineProperty(input, 'files', { value: [f] });
      await act(async () => {
        input.dispatchEvent(new Event('change', { bubbles: true }));
      });
      await until(() => text().indexOf('파일은 저장할 때 함께 보관합니다') >= 0, '못 읽음');
    };
    const g = new FakeGraph();
    g.seed(SCHOOL, { vols: [vol({})] });
    g.fail('failWrite', '확인서 원본');
    await show(<VolunteerView data={dataOf('me@school.kr', '김담당')} graph={g.asGraph()} config={config} mine />);
    await until(() => text().indexOf('환경지킴이') >= 0, '목록');
    await click('확인서 올려 채우기');
    // 확정하지 않고 저장만: '확인서 올려 채우기'가 카드에 있다
    await pick();
    await click('저장하고 담임께 첫 안내 보내기');
    await confirmBtn('저장하기');
    await until(() => text().indexOf('확인서 파일을 보관하지 못했습니다') >= 0, '보관 실패');
    expect(text()).toContain("'확인서 올려 채우기'로 다시 올려 주세요");
    expect(btn('확인서 올려 채우기')).toBeTruthy();
  });

  it('다른 창에서 먼저 고친 활동은 덮어쓰지 않는다', async () => {
    const g = new FakeGraph();
    g.seed(SCHOOL, { vols: [vol({ what: '' })] });
    await show(<VolunteerView data={dataOf('me@school.kr', '김담당')} graph={g.asGraph()} config={config} mine />);
    await until(() => text().indexOf('환경지킴이') >= 0, '목록');
    await click('직접 적기');
    await type('봉사활동내용', '내가 적음');
    g.seed(SCHOOL, { vols: [vol({ what: '다른 창에서 적음' })] });
    await click('확정하고 담임 2개 반에 알리기');
    await confirmBtn('확정하기');
    await until(() => text().indexOf('그사이 이 활동 내용이 바뀌었습니다') >= 0, '충돌');
    expect(g.json(SCHOOL).vols[0].what).toBe('다른 창에서 적음');
    expect(g.chats.length).toBe(0);
  });

  it('③ 확인서로 한 번에: 읽은 내용이 채워지고, 못 읽어도 파일을 보관하며 손으로 적을 수 있다', async () => {
    const g = new FakeGraph();
    setCertReaders(async () => ({
      hwp: async () => { throw new Error('깨짐'); },
      pdf: async () => { throw new Error('깨짐'); },
      image: async () => { throw new Error('깨짐'); }
    }) as never);
    await show(<VolunteerView data={dataOf('me@school.kr', '김담당')} graph={g.asGraph()} config={config} />);
    await until(() => text().indexOf('지금 어디까지') >= 0, '새로 기록');
    await click('활동이 끝나 확인서가 있어요');
    const f = new File([new Uint8Array([1, 2, 3])], '확인서.pdf', { type: 'application/pdf' });
    (f as unknown as { arrayBuffer: () => Promise<ArrayBuffer> }).arrayBuffer = async () => new Uint8Array([1, 2, 3]).buffer;
    const input = all('input[type=file]')[0] as HTMLInputElement;
    Object.defineProperty(input, 'files', { value: [f] });
    await act(async () => {
      input.dispatchEvent(new Event('change', { bubbles: true }));
    });
    await until(() => text().indexOf('파일은 저장할 때 함께 보관합니다') >= 0, '못 읽음');
    await type('활동 이름', '급식 도우미');
    await click('학번 붙여넣기');
    await type('붙여 넣는 칸', '10101 3');
    await click('명 넣기');
    await click('저장하고 담임께 첫 안내 보내기');
    await confirmBtn('저장하기');
    await until(() => text().indexOf('저장했습니다') >= 0, '저장');
    expect(Object.keys(g.files).some((k) => /00\. 확인서 원본\/급식 도우미\/확인서\.pdf$/.test(k))).toBe(true);
    expect(g.json(SCHOOL).vols[0].certs.length).toBe(1);
  });
});

describe('봉사활동 두 번째 점검에서 고친 것', () => {
  const F = { fixedAt: `${Y}-05-04T00:00:00.000Z` };
  it('카드를 펼쳐 적는 동안에는 그 카드의 확정 단추가 없다(적던 내용이 확정을 되돌리지 않게)', async () => {
    const g = new FakeGraph();
    g.seed(SCHOOL, { vols: [vol({})] });
    await show(<VolunteerView data={dataOf('me@school.kr', '김담당')} graph={g.asGraph()} config={config} mine />);
    await until(() => text().indexOf('환경지킴이') >= 0, '목록');
    btn('확정하고 담임께 알리기');
    await click('직접 적기');
    expect(all('button').some((b) => b.textContent === '확정하고 담임께 알리기' && !b.closest('[hidden]'))).toBe(false);
  });

  it('기록 파일에 적지 못해도 보낸 반은 다시 보내라고 하지 않는다', async () => {
    const g = new FakeGraph();
    g.seed(SCHOOL, { vols: [vol(F)] });
    await show(<VolunteerView data={dataOf('me@school.kr', '김담당')} graph={g.asGraph()} config={config} mine />);
    await until(() => text().indexOf('알리지 않은 반이 2개') >= 0, '목록');
    g.fail('failWrite', '학교 활동');
    await click('지금 알리기');
    await confirmBtn('알리기');
    await until(() => text().indexOf('보낸 기록을 적지 못했습니다') >= 0, '안내');
    expect(g.chats.length).toBe(2);
    expect(text()).not.toContain('알리지 않은 반이');
  });

  it('다시 알리기는 누를 때 새로 읽어, 다 넣은 반은 빼고 일부만 넣은 반에는 남은 학생만 적는다', async () => {
    const g = new FakeGraph();
    const v = vol({ ...F, students: [{ id: '10101', name: '한가온' }, { id: '10102', name: '한나래' }, { id: '10203', name: '두다솜' }] });
    g.seed(SCHOOL, { vols: [v] });
    await show(<VolunteerView data={dataOf('me@school.kr', '김담당')} graph={g.asGraph()} config={config} mine />);
    await until(() => text().indexOf('나이스에 넣음 0 / 2반') >= 0, '목록');
    await click('반별로 보기');
    const mark = (id: string, n: string): unknown => ({ [id]: { at: F.fixedAt, v: v.name, n, sig: { f: v.from, t: v.to, h: 4, k: '학교', p: v.place, w: v.what, a: '' } } });
    g.seed(CLS('1-1'), { acts: [], put: { v1: mark('10101', '한가온') } });
    g.seed(CLS('1-2'), { acts: [], put: { v1: mark('10203', '두다솜') } });
    await click('다시 알리기');
    await confirmBtn('알리기');
    await until(() => g.chats.length === 1, '한 반만');
    expect(g.chats[0].to).toBe('t1@school.kr');
    expect(g.chats[0].html).toContain('2번 한나래');
    expect(g.chats[0].html).not.toContain('한가온');
  });

  it('지울 때 이미 넣은 반 담임께 나이스에서 지워 달라고 알린다', async () => {
    const g = new FakeGraph();
    g.seed(SCHOOL, { vols: [vol(F)] });
    g.seed(CLS('1-1'), { acts: [], put: { v1: { '10101': { at: F.fixedAt, v: '환경지킴이', n: '한가온', sig: {} } } } });
    await show(<VolunteerView data={dataOf('me@school.kr', '김담당')} graph={g.asGraph()} config={config} mine />);
    await until(() => text().indexOf('환경지킴이') >= 0, '목록');
    await click('고치기');
    await click('이 활동 기록 지우기');
    await confirmBtn('기록 지우기');
    await until(() => g.chats.length === 1, '알림');
    expect(g.chats[0].html).toContain('지워 주세요');
    expect(g.json(SCHOOL).vols.length).toBe(0);
  });

  it('선생님께 아직 열지 않은 기능이면 담임께 채팅을 보내지 않는다', async () => {
    const g = new FakeGraph();
    g.seed(SCHOOL, { vols: [vol({})] });
    const d = dataOf('me@school.kr', '김담당');
    (d as unknown as { settings: unknown }).settings = {};
    await show(<VolunteerView data={d} graph={g.asGraph()} config={config} mine />);
    await until(() => text().indexOf('환경지킴이') >= 0, '목록');
    await click('확정하기');
    await confirmBtn('확정하기');
    await until(() => text().indexOf('확정해 저장했습니다') >= 0, '확정');
    expect(g.chats.length).toBe(0);
  });
});

describe('봉사활동 세 번째 점검에서 고친 것', () => {
  it('탭을 옮겨도 적던 내용이 남고, 카드를 접을 때는 묻는다', async () => {
    const g = new FakeGraph();
    g.seed(SCHOOL, { vols: [vol({ what: '' })] });
    await show(<VolunteerView data={dataOf('me@school.kr', '김담당')} graph={g.asGraph()} config={config} mine />);
    await until(() => text().indexOf('환경지킴이') >= 0, '목록');
    await click('직접 적기');
    await type('봉사활동내용', '적던 글');
    await click('새로 기록');
    await click('내가 기록한 활동');
    const val = (): string => (all('label').filter((x) => (x.textContent || '').indexOf('봉사활동내용') === 0 && !x.closest('[hidden]'))[0].querySelector('input') as HTMLInputElement).value;
    expect(val()).toBe('적던 글');
    await click('확인서 올려 채우기');
    await confirmBtn('계속 적기');
    expect(val()).toBe('적던 글');
  });

  it('우리 반 활동에 여러 반이 섞인 확인서를 올리면 다른 반 학생은 세어만 준다', async () => {
    const g = new FakeGraph();
    const W = ['학년', '반', '번호', '성명', '활동시간'];
    const rows = [W, ['1', '1', '1', '한가온', '4'], ['1', '2', '1', '두가온', '4'], ['1', '2', '2', '모르는이', '4']].map((r) => r.map((t, c) => ({ c, text: t })));
    setCertReaders(async () => ({ readPdf: async () => ({ pages: [{ rows }], ocr: true }) }) as never);
    await show(<MyClassVolunteer ctx={ctxOf(g)} />);
    await until(() => text().indexOf('우리 반 활동 추가') >= 0, '화면');
    await click('우리 반 활동 추가');
    await click('활동이 끝나 확인서가 있어요');
    const f = new File([new Uint8Array([1])], '확인서.pdf', { type: 'application/pdf' });
    (f as unknown as { arrayBuffer: () => Promise<ArrayBuffer> }).arrayBuffer = async () => new Uint8Array([1]).buffer;
    const input = all('input[type=file]')[0] as HTMLInputElement;
    Object.defineProperty(input, 'files', { value: [f] });
    await act(async () => {
      input.dispatchEvent(new Event('change', { bubbles: true }));
    });
    await until(() => text().indexOf('다른 반 학생 2명은 넣지 않았습니다') >= 0, '다른 반');
    expect(text()).toContain('고른 학생 1명');
    expect(text()).toContain('0명확인할 학생');
  });
});

describe('우리 반 › 봉사활동', () => {
  const fixed = { fixedAt: `${Y}-05-04T00:00:00.000Z` };
  it('나이스와 같은 칸, 시간별로 나눠 넣고 되돌린다', async () => {
    const g = new FakeGraph();
    g.seed(SCHOOL, { vols: [vol({ ...fixed, students: [{ id: '10101', name: '한가온' }, { id: '10102', name: '한나래', h: 2 }] })] });
    await show(<MyClassVolunteer ctx={ctxOf(g)} />);
    await until(() => text().indexOf('나이스에 넣기 (2번)') >= 0, '넣을 차례');
    await click('나이스에 넣기 (2번)');
    expect(text()).toContain(`${Y}.05.02.`);
    await click('나이스에 넣었어요');
    await until(() => Object.keys((g.json(CLS('1-1')) || { put: { v1: {} } }).put.v1).length === 1, '①');
    await until(() => !btn('나이스에 넣었어요').disabled, '②');
    await click('나이스에 넣었어요');
    await until(() => text().indexOf('에 넣음') >= 0 && Object.keys(g.json(CLS('1-1')).put.v1).length === 2, '다 넣음');
    await click('표시 되돌리기');
    await until(() => text().indexOf('넣을 차례 1') >= 0, '되돌림');
    expect(g.json(CLS('1-1')).put.v1).toBeUndefined();
  });

  it('넣은 뒤 담당이 시간을 고치면 옛 값 → 새 값, 활동을 지우면 나이스에서 지우라고 나온다', async () => {
    const g = new FakeGraph();
    const v = vol({ ...fixed, students: [{ id: '10101', name: '한가온' }] });
    g.seed(SCHOOL, { vols: [v] });
    await show(<MyClassVolunteer ctx={ctxOf(g)} />);
    await until(() => text().indexOf('나이스에 넣기') >= 0, '넣을 차례');
    await click('나이스에 넣기');
    await click('나이스에 넣었어요');
    await until(() => !!g.json(CLS('1-1')), '넣음');
    g.seed(SCHOOL, { vols: [{ ...v, hours: 6 }] });
    act(() => root.unmount());
    root = createRoot(box);
    await show(<MyClassVolunteer ctx={ctxOf(g)} />);
    await until(() => text().indexOf('바뀐 내용 보기') >= 0, '바뀜');
    await click('바뀐 내용 보기');
    expect(text()).toContain('4시간 → 6시간');
    await click('나이스에서 고쳤어요');
    await until(() => text().indexOf('바뀐 내용 보기') < 0, '고침');
    g.seed(SCHOOL, { vols: [] });
    act(() => root.unmount());
    root = createRoot(box);
    await show(<MyClassVolunteer ctx={ctxOf(g)} />);
    await until(() => text().indexOf('나이스에서 이 봉사를 지워 주세요') >= 0, '지워짐');
    await click('나이스에서 지웠어요');
    await until(() => text().indexOf('지워 주세요') < 0, '지움');
  });

  it('우리 반 활동 추가는 채팅 없이 바로 넣을 차례로, 우리 반 학생만', async () => {
    const g = new FakeGraph();
    await show(<MyClassVolunteer ctx={ctxOf(g)} />);
    await until(() => text().indexOf('우리 반 활동 추가') >= 0, '화면');
    await click('우리 반 활동 추가');
    await type('활동 이름', '교실 환경 꾸미기');
    expect(text()).not.toContain('2학년');
    await click('모두 고르기');
    expect(text()).toContain('고른 학생 6명');
    await type('시작일자', `${Y}-05-02`);
    await type('시간', '1');
    await type('봉사활동내용', '교실 환경 정리');
    await click('확정하기');
    await confirmBtn('확정하기');
    await until(() => text().indexOf('나이스에 넣을 차례 1') >= 0, '넣을 차례');
    expect(g.chats.length).toBe(0);
    expect(g.files[SCHOOL]).toBeUndefined();
    expect(g.json(CLS('1-1')).acts[0].own).toBe('1-1');
    await click('나이스에 넣기');
    expect(text()).toContain('우리 반 모두 체크');
  });

  it("저장해 둔 우리 반 활동의 '고치기·확인서 올리기'에 확인서 올리는 칸이 있고, 올리면 빈칸이 채워진다(R4E-1)", async () => {
    const g = new FakeGraph();
    g.seed(CLS('1-1'), { acts: [vol({ id: 'a1', name: '교실 가꾸기', own: '1-1', by: { name: '담일', email: 't1@school.kr' }, from: '', to: '', hours: undefined, what: '', students: [{ id: '10101', name: '한가온' }] })], put: {}, notes: [] });
    const rows = [[{ c: 0, text: '활동 일시' }, { c: 1, text: `${Y}. 5. 2. ~ ${Y}. 5. 3. 총 4시간` }]];
    setCertReaders(async () => ({ readPdf: async () => ({ pages: [{ rows }], ocr: false }) }) as never);
    await show(<MyClassVolunteer ctx={ctxOf(g)} />);
    await until(() => text().indexOf('이어서 적기') >= 0, '적는 중 활동');
    await click('이어서 적기');
    await click('고치기·확인서 올리기');
    expect(text()).toContain('확인서를 여기로');
    const f = new File([new Uint8Array([1])], '확인서.pdf', { type: 'application/pdf' });
    (f as unknown as { arrayBuffer: () => Promise<ArrayBuffer> }).arrayBuffer = async () => new Uint8Array([1]).buffer;
    const input = all('input[type=file]')[0] as HTMLInputElement;
    Object.defineProperty(input, 'files', { value: [f] });
    await act(async () => {
      input.dispatchEvent(new Event('change', { bubbles: true }));
    });
    const val = (label: string): string => (all('label').filter((x) => (x.textContent || '').indexOf(label) === 0)[0].querySelector('input') as HTMLInputElement).value;
    await until(() => val('종료일자') === `${Y}-05-03`, '채움');
    expect(val('시작일자')).toBe(`${Y}-05-02`);
  });

  it('학생 한 명 봉사(이미 넣음)와 학생별 표, 관리대장 창', async () => {
    const g = new FakeGraph();
    g.seed(SCHOOL, { vols: [vol(fixed), vol({ id: 'v2', name: '도서관', hours: undefined })] });
    await show(<MyClassVolunteer ctx={ctxOf(g)} />);
    await until(() => text().indexOf('학생별') >= 0, '화면');
    await click('학생별');
    expect(text()).toContain('4시간');
    expect(text()).toContain('미정');
    await click('학생 한 명 봉사 적기');
    await type('학생 *', '10102');
    await type('시간 *', '3');
    await type('시작일자', `${Y}-06-01`);
    await type('장소 또는 주관기관명', '새솔도서관');
    await type('봉사활동내용', '책 정리');
    await act(async () => {
      all('[role=dialog] input[type=checkbox]')[0].click();
    });
    await click('저장하기');
    await until(() => !!g.json(CLS('1-1')), '저장');
    const c = g.json(CLS('1-1'));
    expect(c.acts[0]).toMatchObject({ single: true, kind: '개인', to: `${Y}-06-01`, hours: 3 });
    expect(Object.keys(c.put[c.acts[0].id])).toEqual(['10102']);
    await until(() => text().indexOf('✅ 3') >= 0, '표');
    await click('관리대장 받기');
    expect(text()).toContain('한글 파일 받기 (2명)');
    expect(text()).toContain('아직 확정되지 않은 활동 1개는 빠집니다');
    expect(text()).toContain('도서관(1명)');
    // 양식 고르기: 두 양식이 같은 선택(누구·봉사 없는 학생·지도교사)을 쓴다
    expect(text()).toContain('학생 한 명에 한 쪽씩');
    expect(text()).toContain('빈 쪽으로 넣기');
    const radio = (label: string): HTMLInputElement => all('[role=dialog] label').filter((l) => (l.textContent || '').indexOf(label) >= 0)[0].querySelector('input') as HTMLInputElement;
    await act(async () => radio('반 전체를 한 표로').click());
    expect(text()).toContain('반 전체를 한 표에 채워');
    expect(text()).toContain('빈 줄로 넣기');
    expect(text()).toContain('한글 파일 받기 (2명)');
    const n = NAMES.length;
    await act(async () => radio('빈 줄로 넣기').click());
    expect(text()).toContain(`한글 파일 받기 (${n}명)`);
    await act(async () => radio('빈 줄로 넣기').click());
    await act(async () => radio('학생 고르기').click());
    expect(text()).toContain('받을 학생을 골라 주세요');
    expect(text()).toContain('한글 파일 받기 (0명)');
  });

  it('관리대장 창의 내 직인: 올려 둔 직인이 운영에서도 보이고, 지도교사가 본인일 때만 찍는다', async () => {
    const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
    const g = new FakeGraph();
    g.seed(SCHOOL, { vols: [vol(fixed)] });
    const graph = Object.assign(g.asGraph(), { myDriveId: async () => 'od' });
    const ctx = { ...ctxOf(g), graph, myName: '담일' } as IMyClassCtx;
    const sizes: number[] = [];
    const u = URL as unknown as { createObjectURL: unknown };
    const old = u.createObjectURL;
    u.createObjectURL = (b: Blob) => (sizes.push(b.size), 'blob:x');
    const link = jest.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => undefined);
    const get = async (): Promise<number> => {
      const n = sizes.length;
      await click('한글 파일 받기');
      await until(() => sizes.length > n, '받기');
      await wait(20);
      return sizes[n];
    };
    const open = async (): Promise<void> => {
      await until(() => text().indexOf('학생별') >= 0, '화면');
      await click('학생별');
      await click('관리대장 받기');
    };
    try {
      setAppEnv('production');
      await show(<MyClassVolunteer key="none" ctx={ctx} />);
      await open();
      expect(text()).toContain('내 직인 올리기');
      expect(document.querySelector('[role=dialog] img')).toBeNull();
      const plain = await get();
      await saveSeal(graph, { png: PNG, w: 1, h: 1 });
      await show(<MyClassVolunteer key="seal" ctx={ctx} />);
      await open();
      await until(() => !!document.querySelector('[role=dialog] img'), '직인 그림');
      expect(text()).toContain('지도교사 (인) 자리에 내 직인 찍기');
      expect(await get()).toBeGreaterThan(plain);
      await type('지도교사', '두담이');
      expect(await get()).toBeLessThanOrEqual(plain + 20);
    } finally {
      setAppEnv('production');
      link.mockRestore();
      u.createObjectURL = old;
    }
  });

  it("'내용이 달라요'는 담당 선생님께만 간다", async () => {
    const g = new FakeGraph();
    g.seed(SCHOOL, { vols: [vol(fixed)] });
    await show(<MyClassVolunteer ctx={ctxOf(g)} />);
    await until(() => text().indexOf('나이스에 넣기') >= 0, '화면');
    await click('나이스에 넣기');
    await click('내용이 달라요');
    await type('김담당 선생님께 보낼 말', '시간이 <다릅니다>');
    await click('Teams 채팅으로 보내기');
    await until(() => g.chats.length === 1, '보냄');
    expect(g.chats[0].to).toBe('me@school.kr');
    expect(g.chats[0].html).toContain('&lt;다릅니다&gt;');
  });
});

describe('우리 반 활동 추가 › 나이스에서 받은 엑셀', () => {
  const OWN = CLS('1-1');
  const xlsx = async (rows: NeisSample[], o: Parameters<typeof neisSheet>[1] = {}): Promise<File> => {
    const wb = new (await loadExcelJS()).Workbook();
    const ws = wb.addWorksheet('sheet1');
    neisSheet(rows, { cls: '1-1', year: Y, from: `${Y}.03.01.`, to: `${Y + 1}.02.28.`, ...o }).forEach((r, i) => r.forEach((c, k) => c && (ws.getCell(i + 1, k + 1).value = /^\d+$/.test(c) ? Number(c) : c)));
    const data = (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer;
    return { name: '봉사활동.xlsx', lastModified: 1, arrayBuffer: async () => data } as unknown as File;
  };
  const put = async (f: File): Promise<void> => {
    const input = all('input[type=file]')[0] as HTMLInputElement;
    Object.defineProperty(input, 'files', { value: [f], configurable: true });
    await act(async () => {
      input.dispatchEvent(new Event('change', { bubbles: true }));
    });
    await until(() => text().indexOf('엑셀에서 읽은 봉사활동') >= 0 || text().indexOf('것입니다.') >= 0, '엑셀 읽기');
  };
  const open = async (g: FakeGraph): Promise<void> => {
    await show(<MyClassVolunteer ctx={ctxOf(g)} />);
    await until(() => text().indexOf('우리 반 활동 추가') >= 0, '봉사활동');
    await click('우리 반 활동 추가');
    await click('나이스에서 받은 엑셀이 있어요');
  };
  const ROWS: NeisSample[] = [
    [1, '한가온', `${Y}.09.08.(화)`, '', '', '헌혈', '(학교)새솔혈액원', 4],
    [2, '한나래', `${Y}.09.08.(화)`, '', '', '헌혈', '(학교)새솔혈액원', 4],
    [3, '한다솜', `${Y}.05.02.`, `${Y}.05.03.`, '', '교내 환경 보호', '(학교)새솔고등학교', 4]
  ];

  it('넣기 → 확인 → 저장: 활동으로 묶이고 나이스에 넣음으로, 채팅은 가지 않는다. 다시 넣으면 새로 넣을 것이 없다', async () => {
    const g = new FakeGraph();
    await open(g);
    expect(text()).toContain('나이스 › 학급담임 › 학생생활 › 창의적체험활동 › 봉사활동실적관리 › 출력');
    // 엑셀 화면에서는 직접 적는 칸이 보이지 않는다
    expect(all('button').some((b) => /저장/.test(b.textContent || '') && !b.closest('[hidden]'))).toBe(false);
    await put(await xlsx(ROWS));
    expect(text()).toContain('1번 한가온, 2번 한나래');
    await click('활동 2개 넣기');
    await until(() => text().indexOf('활동 2개를 넣었습니다') >= 0, '저장');
    expect(text()).toContain('나이스 엑셀로 확인');
    const f = g.json(OWN);
    expect(f.acts.map((a: IVol) => [a.name, a.students.length])).toEqual([['교내 환경 보호', 1], ['헌혈', 2]]);
    expect(g.chats).toEqual([]);
    await until(() => Object.keys(g.files).some((p) => /봉사활동 기록\.xlsx$/.test(p)), '반 엑셀');
    await click('우리 반 활동 추가');
    await click('나이스에서 받은 엑셀이 있어요');
    await put(await xlsx(ROWS));
    expect(text()).toContain('새로 넣을 것이 없습니다');
    expect(btn('저장하기').disabled).toBe(true);
  });

  it('담당 선생님이 올린 같은 날짜 봉사가 있으면 나란히 보여 주고, 고를 때까지 저장할 수 없다', async () => {
    const g = new FakeGraph();
    g.seed(SCHOOL, { vols: [vol({ fixedAt: 'x', what: '꽃밭 가꾸기', students: [{ id: '10103', name: '한다솜' }] })] });
    await open(g);
    await put(await xlsx(ROWS));
    expect(text()).toContain('두 번 들어가는 것이 아닌지 확인해 주세요');
    expect(text()).toContain('3번 한다솜 학생은 같은 날짜의 봉사가 이미 적혀 있습니다');
    expect(btn('활동 1개 넣기').disabled).toBe(true);
    await click('같은 봉사예요');
    await click('활동 1개 넣기');
    await until(() => text().indexOf('활동 1개를 넣었습니다') >= 0, '저장');
    const f = g.json(OWN);
    expect(f.acts.map((a: IVol) => a.name)).toEqual(['헌혈']);
    expect(Object.keys(f.put.v1)).toEqual(['10103']);
    expect(text()).not.toContain('두 번 적힌 것 같습니다');
  });

  it('다른 반 엑셀이면 까닭을 말하고 아무것도 저장하지 않는다. 저장이 실패하면 읽은 내용이 남는다', async () => {
    const g = new FakeGraph();
    await open(g);
    await put(await xlsx(ROWS, { cls: '1-2' }));
    await until(() => text().indexOf('1학년 2반 것입니다') >= 0, '다른 반');
    await put(await xlsx(ROWS));
    await until(() => text().indexOf('엑셀에서 읽은 봉사활동') >= 0, '읽기');
    g.fail('failWrite', '1-1.json');
    await click('활동 2개 넣기');
    await until(() => text().indexOf('저장하지 못했습니다') >= 0, '실패');
    expect(text()).toContain('1번 한가온, 2번 한나래');
    g.fail('failWrite', '');
    await click('활동 2개 넣기');
    await until(() => text().indexOf('활동 2개를 넣었습니다') >= 0, '다시 저장');
    expect(g.json(OWN).acts).toHaveLength(2);
  });

  it('엑셀로 넣은 뒤 담당 선생님이 같은 봉사를 확정하면 알려 주고, 하나로 합친다', async () => {
    const g = new FakeGraph();
    await open(g);
    await put(await xlsx(ROWS));
    await click('활동 2개 넣기');
    await until(() => text().indexOf('활동 2개를 넣었습니다') >= 0, '저장');
    g.seed(SCHOOL, { vols: [vol({ name: '사랑의 헌혈', fixedAt: 'x', from: `${Y}-09-08`, to: `${Y}-09-08`, what: '헌혈 참여', students: [{ id: '10101', name: '한가온' }, { id: '10102', name: '한나래' }] })] });
    await show(<div />);
    await show(<MyClassVolunteer ctx={ctxOf(g)} />);
    await until(() => text().indexOf('같은 봉사가 두 번 적힌 것 같습니다') >= 0, '겹침 안내');
    await click('하나로 합치기');
    await until(() => text().indexOf('두 번 적힌 것 같습니다') < 0, '합침');
    const f = g.json(OWN);
    expect(f.acts.map((a: IVol) => a.name)).toEqual(['교내 환경 보호']);
    expect(Object.keys(f.put.v1).sort()).toEqual(['10101', '10102']);
  });

  const dup = (o: Partial<IVol> = {}): IVol => vol({ fixedAt: 'x', what: '꽃밭 가꾸기', students: [{ id: '10103', name: '한다솜' }], ...o });

  it('화면을 연 뒤 담당이 같은 날짜 봉사를 올렸으면 저장하지 않고, 물음이 바로 나와 고르면 저장된다', async () => {
    const g = new FakeGraph();
    await open(g);
    await put(await xlsx(ROWS));
    g.seed(SCHOOL, { vols: [dup()] });
    await click('활동 2개 넣기');
    await until(() => text().indexOf('기록이 바뀌어 다시 견줬습니다') >= 0, '바뀜');
    expect(g.json(OWN)).toBeUndefined();
    await click('같은 봉사예요');
    await click('활동 1개 넣기');
    await until(() => text().indexOf('활동 1개를 넣었습니다') >= 0, '저장');
    expect(Object.keys(g.json(OWN).put.v1)).toEqual(['10103']);
  });

  it('다른 칸에 적던 내용이 있으면 엑셀을 저장하기 전에 묻는다', async () => {
    const g = new FakeGraph();
    await open(g);
    await click('다 정해졌어요');
    await type('활동 이름', '적던 것');
    await click('나이스에서 받은 엑셀이 있어요');
    const input = all('input[type=file]')[0];
    expect(input).toBeTruthy();
    await put(await xlsx(ROWS));
    await click('활동 2개 넣기');
    await confirmBtn('계속 적기');
    expect(g.json(OWN)).toBeUndefined();
    // 확인 창이 닫히는 움직임이 끝난 뒤
    await wait(500);
    await click('활동 2개 넣기');
    expect(text()).toContain('엑셀을 저장하면 적던 내용은 사라집니다');
    await confirmBtn('엑셀만 저장');
    await until(() => text().indexOf('활동 2개를 넣었습니다') >= 0, '저장');
  });

  it('읽어 둔 엑셀이 있는데 닫으면 한 번만 묻는다', async () => {
    const g = new FakeGraph();
    await open(g);
    await put(await xlsx(ROWS));
    await click('다 정해졌어요');
    await click('닫기');
    await confirmBtn('머무르기');
    expect(text()).toContain('지금 어디까지');
    // 확인 창이 닫히는 움직임이 끝난 뒤
    await wait(500);
    await click('닫기');
    await confirmBtn('그래도 나가기');
    await until(() => text().indexOf('지금 어디까지') < 0, '닫힘');
  });

  it('저장할 것이 없는 까닭을 맞게 말한다: 모두 체크를 끔 / 명단에 없는 학생뿐', async () => {
    const g = new FakeGraph();
    await open(g);
    await put(await xlsx(ROWS));
    for (const c of all('input[type=checkbox]'))
      await act(async () => {
        c.click();
      });
    expect(text()).toContain('체크한 활동이 없어 저장할 것이 없습니다');
    expect(btn('저장하기').disabled).toBe(true);
    // 고른 것(체크)이 있으면 비우기 전에 묻고, 비운 뒤에는 넣는 칸 제목으로 옮겨 간다
    await click('다른 엑셀 넣기');
    await confirmBtn('비우기');
    await until(() => text().indexOf('받은 엑셀을 여기에') >= 0, '비움');
    await put(await xlsx([[9, '없는이', `${Y}.09.08.`, '', '', '헌혈', '(학교)새솔혈액원', 4]]));
    expect(text()).toContain('넣을 수 있는 우리 반 학생 기록이 없습니다');
    expect(text()).toContain('1건엑셀에서 읽음');
    // 저장할 것이 없으면 묻지 않고 닫힌다
    await wait(500);
    await click('닫기');
    await until(() => text().indexOf('지금 어디까지') < 0, '닫힘');
  });

  it('시간이 다르던 것을 나이스에서 고친 뒤 새 엑셀을 넣으면, 새로 넣을 것이 없어도 저장되어 끝난다', async () => {
    const g = new FakeGraph();
    g.seed(SCHOOL, { vols: [dup({ hours: 3, what: '교내 환경 보호' })] });
    await open(g);
    await put(await xlsx(ROWS));
    expect(text()).toContain('시간 4시간');
    await click('같은 봉사예요');
    await click('활동 1개 넣기');
    await until(() => text().indexOf('‘넣을 차례’에서 봐 주세요') >= 0, '시간 다름');
    expect(text()).toContain('바뀐 내용 보기');
    await click('우리 반 활동 추가');
    await click('나이스에서 받은 엑셀이 있어요');
    await put(await xlsx(ROWS.map((r) => (r[0] === 3 ? ([...r.slice(0, 7), 3] as NeisSample) : r))));
    await click('저장하기');
    await until(() => text().indexOf('기록을 맞췄습니다') >= 0, '맞춤');
    expect(text()).not.toContain('바뀐 내용 보기');
  });

  it('겹친 우리 반 활동을 고친 뒤 합쳐도 남기겠다고 보여 준 쪽이 남는다', async () => {
    const g = new FakeGraph();
    const st = [{ id: '10101', name: '한가온' }];
    g.seed(OWN, { acts: [vol({ id: 'a', own: '1-1', name: '교실 청소', what: '교실 청소', fixedAt: 'x', students: st }), vol({ id: 'b', own: '1-1', name: '책 정리', what: '책 정리', hours: 3, fixedAt: 'x', students: st })], put: {} });
    await show(<MyClassVolunteer ctx={ctxOf(g)} />);
    await until(() => text().indexOf('두 번 적힌 것 같습니다') >= 0, '겹침 안내');
    await click('나이스에 넣기');
    await click('고치기');
    await type('장소 또는 주관기관명', '(학교)새솔고등학교 도서관');
    await click('저장하기');
    if (all('[role=dialog] button').length) await confirmBtn('저장하기');
    await until(() => text().indexOf('저장했습니다') >= 0, '고침');
    const keep = /우리 반 활동 \(남길 것\)(교실 청소|책 정리)/.exec(text())![1];
    await click('하나로 합치기');
    await until(() => text().indexOf('두 번 적힌 것 같습니다') < 0, '합침');
    expect(g.json(OWN).acts.map((a: IVol) => a.name)).toEqual([keep]);
  });

  it('겹침 안내를 누르기 전에 담당이 활동을 지웠으면 우리 반 활동을 지우지 않는다', async () => {
    const g = new FakeGraph();
    const own = vol({ id: 'o1', own: '1-1', fixedAt: 'x', students: [{ id: '10103', name: '한다솜' }] });
    g.seed(OWN, { acts: [own], put: {} });
    g.seed(SCHOOL, { vols: [dup()] });
    await show(<MyClassVolunteer ctx={ctxOf(g)} />);
    await until(() => text().indexOf('두 번 적힌 것 같습니다') >= 0, '겹침 안내');
    g.seed(SCHOOL, { vols: [] });
    await click('하나로 합치기');
    await until(() => text().indexOf('두 번 적힌 것 같습니다') < 0, '안내 없어짐');
    expect(g.json(OWN).acts).toHaveLength(1);
    expect(text()).toContain('그사이 기록이 바뀌어 합치지 않았습니다');
  });

  it('읽어 둔 엑셀이 있는데 직접 적은 활동을 저장하면 먼저 묻는다', async () => {
    const g = new FakeGraph();
    await open(g);
    await put(await xlsx(ROWS));
    await click('이름과 학생만 정해졌어요');
    await type('활동 이름', '적던 것');
    await click('학번 붙여넣기');
    await type('붙여 넣는 칸', '10102');
    await click('명 넣기');
    await click('빈칸 두고 저장');
    expect(text()).toContain('엑셀에서 읽은 내용은 사라집니다');
    await confirmBtn('머무르기');
    expect(g.json(OWN)).toBeUndefined();
    await wait(500);
    await click('빈칸 두고 저장');
    await confirmBtn('적은 활동만 저장');
    await until(() => !!g.json(OWN), '저장');
    expect(g.json(OWN).acts.map((a: IVol) => a.name)).toEqual(['적던 것']);
  });

  it('고치던 카드가 있을 때 합치면 그 카드는 접히고 옛 내용이 남지 않는다', async () => {
    const g = new FakeGraph();
    g.seed(OWN, { acts: [vol({ id: 'o1', name: '우리것', own: '1-1', fixedAt: 'x', students: [{ id: '10102', name: '한나래' }, { id: '10103', name: '한다솜' }] })], put: {} });
    g.seed(SCHOOL, { vols: [dup()] });
    await show(<MyClassVolunteer ctx={ctxOf(g)} />);
    await until(() => text().indexOf('두 번 적힌 것 같습니다') >= 0, '겹침 안내');
    for (const b of all('button').filter((x) => /^나이스에 넣기/.test(x.textContent || ''))) {
      if (all('button').some((x) => /고치기/.test(x.textContent || ''))) break;
      await act(async () => {
        b.click();
      });
      await wait();
    }
    await click('고치기');
    await type('활동 이름', '고치던 이름');
    await click('하나로 합치기');
    await confirmBtn('저장하지 않고 닫기');
    await until(() => text().indexOf('두 번 적힌 것 같습니다') < 0, '합침');
    expect(all('input').some((x) => (x as HTMLInputElement).value === '고치던 이름')).toBe(false);
    expect(g.json(OWN).acts.map((a: IVol) => a.students.map((x) => x.id))).toEqual([['10102']]);
  });

  it('다른 카드에 담당 선생님께 보낼 말을 적던 중이면 합치기 전에 묻는다', async () => {
    const g = new FakeGraph();
    g.seed(OWN, { acts: [vol({ id: 'o1', own: '1-1', fixedAt: 'x', students: [{ id: '10103', name: '한다솜' }] })], put: {} });
    g.seed(SCHOOL, { vols: [dup()] });
    await show(<MyClassVolunteer ctx={ctxOf(g)} />);
    await until(() => text().indexOf('두 번 적힌 것 같습니다') >= 0, '겹침 안내');
    for (const b of all('button').filter((x) => /^나이스에 넣기/.test(x.textContent || ''))) {
      if (all('button').some((x) => x.textContent === '내용이 달라요')) break;
      await act(async () => {
        b.click();
      });
      await wait();
    }
    await click('내용이 달라요');
    await type('김담당 선생님께 보낼 말', '시간이 다릅니다');
    await click('하나로 합치기');
    await confirmBtn('계속 적기');
    expect(g.json(OWN).acts).toHaveLength(1);
    expect((all('textarea')[0] as HTMLTextAreaElement).value).toBe('시간이 다릅니다');
  });

  it('담당 선생님께 보낼 말은 같은 카드의 넣었어요를 눌러도 남는다', async () => {
    const g = new FakeGraph();
    g.seed(SCHOOL, { vols: [dup()] });
    await show(<MyClassVolunteer ctx={ctxOf(g)} />);
    await until(() => all('button').some((x) => /^나이스에 넣기/.test(x.textContent || '')), '카드');
    await click('나이스에 넣기');
    await click('내용이 달라요');
    await type('김담당 선생님께 보낼 말', '시간이 다릅니다');
    await click('나이스에 넣었어요');
    await until(() => Object.keys(g.json(OWN).put).length === 1, '표시');
    await wait(100);
    expect((all('textarea')[0] as HTMLTextAreaElement).value).toBe('시간이 다릅니다');
    // 볼 활동만 바꾸면 적던 글이 남으니 묻지 않는다
    await click('전체 1');
    await click('넣음 1');
    expect(all('[role=dialog] button,[role=alertdialog] button')).toHaveLength(0);
    expect((all('textarea')[0] as HTMLTextAreaElement).value).toBe('시간이 다릅니다');
  });

  it('반 전체가 같은 날 봉사를 두 건 했으면, 같은 말을 학생마다 되풀이하지 않고 한 번에 묶어 알린다', async () => {
    const g = new FakeGraph();
    await open(g);
    await put(await xlsx([[1, '한가온'], [2, '한나래']].reduce((a: NeisSample[], [k, name]) => a.concat([[k as number, name as string, `${Y}.09.08.`, '', '', '헌혈', '(학교)새솔혈액원', 4], [0, '', `${Y}.09.08.`, '', '', '교실 청소', '(학교)새솔고등학교', 1]]), [])));
    expect(text()).toContain('교실 청소 / 헌혈(1번 한가온, 2번 한나래)');
  });

  it('한 기록과는 다른 봉사, 다른 기록과는 같은 봉사로 고르면 새로 넣는다고 말하지 않는다', async () => {
    const g = new FakeGraph();
    g.seed(SCHOOL, { vols: [dup(), dup({ id: 'v2', name: '나무 심기', what: '나무 심기' })] });
    await open(g);
    await put(await xlsx(ROWS.slice(2)));
    await click('다른 봉사예요');
    const asks = (): HTMLElement[] => all('[role=group]').filter((x) => /같은 봉사인지/.test(x.getAttribute('aria-label') || ''));
    expect(asks()).toHaveLength(2);
    expect(text()).toContain('이 기록과는 다른 봉사로 봅니다');
    expect(text()).not.toContain('따로 새 활동으로 넣습니다');
    for (const a of asks())
      await act(async () => {
        (a.querySelectorAll('button')[1] as HTMLButtonElement).click();
      });
    expect(text()).toContain('따로 새 활동으로 넣습니다');
  });

  it('엑셀을 넣은 결과 줄은 그 활동을 지우면 사라진다', async () => {
    const g = new FakeGraph();
    await open(g);
    await put(await xlsx(ROWS.slice(2)));
    await click('활동 1개 넣기');
    await until(() => text().indexOf('활동 1개를 넣었습니다') >= 0, '저장');
    await click('자세히');
    await click('기록 지우기');
    await confirmBtn('기록 지우기');
    await until(() => !g.json(OWN).acts.length, '지움');
    await wait(100);
    expect(text()).not.toContain('활동 1개를 넣었습니다');
  });
});

describe('처음 화면 봉사활동 칸', () => {
  it('담임: 넣을 활동이 있을 때만, 담당: 끝났는데 빈칸인 활동이 있을 때만', async () => {
    const g = new FakeGraph();
    g.seed(SCHOOL, { vols: [vol({ fixedAt: `${Y}-05-04T00:00:00.000Z` })] });
    await show(<VolunteerBox data={dataOf('t1@school.kr', '담일')} graph={g.asGraph()} config={config} onClass={() => undefined} />);
    await until(() => text().indexOf('나이스에 넣을 활동 1개') >= 0, '담임');
    await show(<VolunteerBox key="b" data={dataOf('x@school.kr', '다른')} graph={g.asGraph()} config={config} />);
    await wait(100);
    expect(text()).toBe('');
    const now = new Date(Y, 5, 20);
    expect(staleVols([vol({ what: '' })], ['me@school.kr'], now).length).toBe(1);
    expect(staleVols([vol({ what: '', to: `${Y}-12-20`, at: `${Y}-06-10T00:00:00.000Z` })], ['me@school.kr'], now).length).toBe(0);
    expect(staleVols([vol({ what: '' })], ['x@school.kr'], now).length).toBe(0);
  });
});

describe('봉사활동 1회차 점검에서 고친 것', () => {
  const F = { fixedAt: `${Y}-05-04T00:00:00.000Z` };

  it('VOL-2 명단이 아직 지난 학년도 것이면 지난 학년도 활동이 그대로 보이고, 새 활동도 그 학년도에 저장한다', async () => {
    const g = new FakeGraph();
    const past = SCHOOL.replace(String(Y), String(Y - 1));
    g.seed(past, { vols: [vol(F)] });
    const data = { ...dataOf('me@school.kr', '김담당'), rosterYear: Y - 1 };
    const c = ctxOf(g);
    await show(<MyClassVolunteer ctx={{ ...c, data: { ...c.data, rosterYear: Y - 1 } }} />);
    await until(() => text().indexOf('환경지킴이') >= 0, '지난 학년도 활동');
    await show(<VolunteerView key="b" data={data} graph={g.asGraph()} config={config} />);
    await until(() => text().indexOf('지금 어디까지') >= 0, '새로 기록');
    await type('활동 이름', '도서관 봉사');
    await click('학번 붙여넣기');
    await type('붙여 넣는 칸', '10102');
    await click('명 넣기');
    await click('저장하고 담임께 첫 안내 보내기');
    await confirmBtn('저장하기');
    await until(() => text().indexOf('저장했습니다') >= 0, '저장');
    expect(g.json(past).vols.length).toBe(2);
    expect(g.json(SCHOOL)).toBeUndefined();
  });

  it('VOL-3 학생별 ‘확정된 시간’은 거르기와 상관없이 모두 더하고, 거르기에 걸리는 활동이 없으면 그렇게 말한다', async () => {
    const g = new FakeGraph();
    const done = vol({ ...F, hours: 10 });
    g.seed(SCHOOL, { vols: [done, vol({ ...F, id: 'v2', name: '급식 도우미', hours: 4 })] });
    g.seed(CLS('1-1'), { acts: [], put: { v1: { '10101': { at: F.fixedAt, n: '한가온', sig: sigOf(done, done.students[0]) } } }, ok: {} });
    await show(<MyClassVolunteer ctx={ctxOf(g)} />);
    await until(() => text().indexOf('급식 도우미') >= 0, '목록');
    await click('학생별');
    const sum = (): string => (all('tbody tr')[0].lastElementChild as HTMLElement).textContent || '';
    expect(sum()).toBe('14시간');
    await click('넣을 차례');
    expect(all('thead th').map((x) => x.textContent)).toEqual(['번호 이름', '급식 도우미', '확정된 시간']);
    expect(sum()).toBe('14시간');
    await click('활동 중');
    expect(text()).toContain('여기에 해당하는 활동이 없습니다.');
    expect(text()).not.toContain('아직 기록된 봉사활동이 없습니다');
  });

  it('VOL-4 관리대장 받기 창이 이름이 달라 빠지는 학생을 알려 준다', async () => {
    const g = new FakeGraph();
    g.seed(SCHOOL, { vols: [vol({ ...F, students: [{ id: '10101', name: '한옛날' }, { id: '10102', name: '한나래' }] })] });
    await show(<MyClassVolunteer ctx={ctxOf(g)} />);
    await until(() => text().indexOf('환경지킴이') >= 0, '목록');
    await click('학생별');
    await click('봉사활동 관리대장 받기');
    expect(text()).toContain('지금 명단과 번호나 이름이 맞지 않는 학생 1명은 빠집니다');
    expect(text()).toContain('1번 한옛날(환경지킴이 4시간)');
  });

  it('VOL-5 확인서에서 읽지 못한 쪽을 알려 준다', async () => {
    const g = new FakeGraph();
    const row = (...t: string[]): { c: number; text: string }[] => t.map((x, c) => ({ c, text: x }));
    const pages = [{ rows: [row('학번', '성명', '활동시간'), row('10101', '한가온', '3')] }, { rows: [] }];
    setCertReaders(async () => ({ readPdf: async () => ({ pages, ocr: true, noTable: [2], total: 12 }) }) as never);
    try {
      await show(<VolunteerView data={dataOf('me@school.kr', '김담당')} graph={g.asGraph()} config={config} />);
      await until(() => text().indexOf('지금 어디까지') >= 0, '새로 기록');
      await click('활동이 끝나 확인서가 있어요');
      const f = new File([new Uint8Array([1])], '확인서.pdf', { type: 'application/pdf' });
      (f as unknown as { arrayBuffer: () => Promise<ArrayBuffer> }).arrayBuffer = async () => new Uint8Array([1]).buffer;
      const input = all('input[type=file]')[0] as HTMLInputElement;
      Object.defineProperty(input, 'files', { value: [f] });
      await act(async () => {
        input.dispatchEvent(new Event('change', { bubbles: true }));
      });
      await until(() => text().indexOf('확인서에서 읽은 내용') >= 0, '읽음');
      await until(() => text().indexOf('읽지 못한 쪽이') >= 0, '읽지 못한 쪽');
      expect(text()).toContain('읽지 못한 쪽이 있습니다. 2쪽에서는 표를 찾지 못했습니다. 2쪽까지만 읽었습니다(모두 12쪽).');
    } finally {
      setCertReaders(undefined);
    }
  });
});
