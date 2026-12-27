/**
 * @jest-environment jsdom
 */
/**
 * 학생 비밀번호 변경 권한 화면 시험. 가짜 드라이브·가짜 비밀번호 바꾸기·가짜 채팅만 쓴다. 이름·계정은 지어낸 값.
 */
jest.setTimeout(30000);
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
jest.mock('../services/teachers', () => ({
  ...jest.requireActual('../services/teachers'),
  loadTeacherList: async () => [
    { id: 't1', name: '한여름', displayName: '한여름', email: 'tch1@school.kr', dept: '과학부', title: '' },
    { id: 't2', name: '윤겨울', displayName: '윤겨울', email: 'tch2@school.kr', dept: '수학부', title: '' }
  ]
}));

import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act } from 'react-dom/test-utils';
import { TextDecoder as TD, TextEncoder as TE } from 'util';
import { Graph, GraphError } from '../services/graph';
import { DEFAULT_CONFIG, IAppConfig, IAppData } from '../services/config';
import { IStudent } from '../services/classify';
import { setAppEnv } from '../services/env';
import * as gate from '../services/pwGrant';
import { initAudit, stopAudit } from '../services/audit';
import { IPwGrant, IPwNotice, PW_GRANT_FILE, PW_NOTICE_FILE, dayStart, nowSec } from '../services/pwGrant';
import * as store from '../services/pwGrantStore';
import { PW_RESULT_FILE } from '../services/pwGrantStore';
import { AdminPwGrants } from './AdminPwGrants';
import { LookupPassword, useMyPwGrants } from './LookupPassword';
import { MyClassPassword } from './MyClassPassword';
import { IMyClassCtx } from './MyClassView';

const g0 = globalThis as unknown as { TextEncoder?: unknown; TextDecoder?: unknown; IS_REACT_ACT_ENVIRONMENT?: boolean };
if (!g0.TextEncoder) g0.TextEncoder = TE;
if (!g0.TextDecoder) g0.TextDecoder = TD;
g0.IS_REACT_ACT_ENVIRONMENT = true;

class Fake {
  public files: { [p: string]: { id: string; eTag: string; value: unknown; by: string } } = {};
  public chats: { to: string; html: string }[] = [];
  public resets: { who: string; force: boolean }[] = [];
  public failReset: string[] = [];
  public failRead = false;
  public outside: string[] = [];
  private n = 0;
  public put(p: string, value: unknown, by: string = 'adm@school.kr'): { id: string; eTag: string } {
    const old = this.files[p];
    this.files[p] = { id: old ? old.id : `i${++this.n}`, eTag: `e${++this.n}`, value: JSON.parse(JSON.stringify(value)), by };
    return this.files[p];
  }
  public graph(): Graph {
    const parse = (d: ArrayBuffer): unknown => JSON.parse(new TD().decode(new Uint8Array(d)));
    const byId = (id: string): string => Object.keys(this.files).filter((k) => this.files[k].id === id)[0];
    return {
      getItemByPath: async (_d: string, p: string) => this.files[p],
      download: async (_d: string, p: string) => {
        if (this.failRead) throw new GraphError(503, 'x', '서버 오류');
        if (!this.files[p]) throw new GraphError(404, 'x', '없음');
        return this.files[p].value;
      },
      call: async (m: string, u: string, b?: { passwordProfile: { password: string; forceChangePasswordNextSignIn: boolean } }) => {
        if (u.indexOf('https://') === 0) this.outside.push(u);
        const c = /items\/(i\d+)\/content/.exec(u);
        if (c) return this.files[byId(c[1])].value;
        const meta = /root:\/([^:]+):\?\$select=lastModifiedBy/.exec(u);
        if (meta) {
          const f = this.files[decodeURIComponent(meta[1])];
          if (!f) throw new GraphError(404, 'x', '없음');
          return { lastModifiedBy: { user: { email: f.by } } };
        }
        const w = /^\/users\/(.+)$/.exec(u);
        if (m === 'PATCH' && w && b) {
          const who = decodeURIComponent(w[1]);
          if (this.failReset.indexOf(who) >= 0) throw new GraphError(403, 'Authorization_RequestDenied', 'Insufficient privileges');
          this.resets.push({ who, force: b.passwordProfile.forceChangePasswordNextSignIn });
          return undefined;
        }
        throw new Error(`모르는 호출 ${m} ${u}`);
      },
      replaceContent: async (_d: string, id: string, d: ArrayBuffer) => this.put(byId(id), parse(d)),
      upload: async (_d: string, p: string, d: ArrayBuffer) => this.put(p, parse(d)),
      findUser: async (email?: string) => ({ id: email || '', displayName: '' }),
      sendOneOnOne: async (_me: string, to: string, html: string) => this.chats.push({ to, html })
    } as unknown as Graph;
  }
}

const students: IStudent[] = [];
[1, 2].forEach((g) =>
  [1, 2, 3].forEach((c) =>
    ['가온', '나래', '다솜'].forEach((n, i) =>
      students.push({ grade: g, cls: c, num: i + 1, name: `${'강노도'[c - 1]}${n}`, ...(g === 1 && c === 1 && i === 2 ? {} : { email: `26_${g}0${c}0${i + 1}@school.kr` }) } as IStudent)
    )
  )
);
const dataOf = (mail: string, name: string): IAppData =>
  ({
    driveId: 'd',
    homerooms: [],
    students,
    me: { id: mail, displayName: name, mail, userPrincipalName: mail },
    settings: { admins: [{ name: '관리', email: 'adm@school.kr' }] },
    settingsLoc: { driveId: 'd', path: '설정' }
  }) as unknown as IAppData;
const config: IAppConfig = DEFAULT_CONFIG;
const GRANT = `설정/${PW_GRANT_FILE}`;
const NOTICE = `설정/${PW_NOTICE_FILE}`;
const grants = (f: Fake): IPwGrant[] => ((f.files[GRANT] && (f.files[GRANT].value as { grants: IPwGrant[] }).grants) || []);

let root: Root;
let fake: Fake;
beforeEach(() => {
  setAppEnv('test');
  fake = new Fake();
  const box = document.createElement('div');
  document.body.appendChild(box);
  root = createRoot(box);
});
afterEach(() => {
  act(() => root.unmount());
  document.body.innerHTML = '';
  setAppEnv('production');
  stopAudit();
});
const wait = async (ms: number = 30): Promise<void> => {
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, ms));
  });
};
const text = (): string => document.body.textContent || '';
const until = async (f: () => boolean, what: string): Promise<void> => {
  for (let i = 0; i < 80; i++) {
    if (f()) return;
    await wait(30);
  }
  throw new Error(`기다렸지만 안 됨: ${what}\n${text()}`);
};
const all = (sel: string): HTMLElement[] => Array.prototype.slice.call(document.body.querySelectorAll(sel));
const btn = (t: string | RegExp): HTMLButtonElement => {
  const l = all('button').filter((b) => (typeof t === 'string' ? (b.textContent || '').trim() === t || b.getAttribute('aria-label') === t : t.test(b.textContent || '')));
  if (!l.length) throw new Error(`단추 없음: ${t}\n${text()}`);
  return l[l.length - 1] as HTMLButtonElement;
};
const click = async (t: string | RegExp): Promise<void> => {
  const b = btn(t);
  expect([String(t), b.disabled]).toEqual([String(t), false]);
  await act(async () => b.click());
  await wait();
};
const type = async (el: Element, v: string): Promise<void> => {
  await act(async () => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(el, v);
    el.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await wait();
};
const field = (label: string): Element => {
  const l = all('label').filter((x) => (x.textContent || '').indexOf(label) === 0)[0];
  if (!l) throw new Error(`칸 없음: ${label}`);
  return document.getElementById(l.getAttribute('for')!)!;
};

describe('관리자 화면', () => {
  const show = async (): Promise<void> => {
    await act(async () => root.render(<AdminPwGrants graph={fake.graph()} data={dataOf('adm@school.kr', '관리')} config={config} appName="앱" />));
    await wait();
  };
  const make = async (): Promise<void> => {
    await click('+ 새로 권한 주기');
    await type(document.querySelector('input[role="searchbox"]')!, '한여름');
    await click(/^\+ 한여름/);
    await click('1학년 1반');
    await click('1학년 2반');
  };
  it('바로 주기: 요약 문장 그대로 저장되고, 선생님께 알리고, 실제 Azure는 부르지 않음', async () => {
    await show();
    expect(text()).toContain('아직 준 권한이 없습니다');
    await click('+ 새로 권한 주기');
    expect(btn('🔑 권한 주기').disabled).toBe(true);
    await click('취소');
    await make();
    // 1-1 세 명 가운데 한 명은 계정이 없음
    if (/한 시간도/.test(text())) await click('이틀');
    expect(text()).toContain('한여름 선생님이 1학년 1반·2반 학생 5명의 비밀번호를 지금부터');
    expect(text()).toContain('계정이 없는 1명은 빠집니다');
    await click('🔑 권한 주기');
    await until(() => /쓰는 중 1/.test(text()), '목록');
    expect(text()).toContain('실제 M365 권한은 주지 않았고');
    const g = grants(fake)[0];
    expect(g).toMatchObject({ teachers: [{ name: '한여름', email: 'tch1@school.kr' }], classes: ['1-1', '1-2'], byMail: 'adm@school.kr' });
    expect(g.from).toBeLessThanOrEqual(nowSec());
    expect(dayStart(g.until)).toBe(g.until);
    expect(fake.chats.length).toBe(1);
    expect(fake.chats[0].to).toBe('tch1@school.kr');
    expect(fake.chats[0].html).toContain('1학년 1반·2반');
    expect((fake.files[NOTICE].value as IPwNotice).grants[0].emails).toEqual(['tch1@school.kr']);
    expect(fake.outside).toEqual([]);
  });
  it('학년 전체·전체 학년 켜고 끄기, 예약, 고치기, 예약 취소', async () => {
    await show();
    await make();
    await click('1학년 전체');
    await click('2학년 전체');
    await click('일주일');
    expect(text()).toContain('전체 학년 학생 17명');
    await click('2학년 전체');
    expect(text()).toContain('1학년 전체 학생 8명');
    await click('⏰ 예약');
    const d = new Date((nowSec() + 3 * 86400 + 9 * 3600) * 1000).toISOString().slice(0, 10);
    await type(field('시작하는 날'), d);
    await type(field('시작 시각'), '09:30');
    expect(text()).toContain('오전 9시 30분부터');
    await click('🔑 권한 예약하기');
    await until(() => /예약 1/.test(text()), '예약');
    const id = grants(fake)[0].id;
    await click('고치기');
    await click('한여름 선생님 빼기');
    expect(btn('바꾸기').disabled).toBe(true);
    await type(document.querySelector('input[role="searchbox"]')!, '윤겨울');
    await click(/^\+ 윤겨울/);
    await click('바꾸기');
    await until(() => /윤겨울 선생님1학년/.test(text()), '바뀜');
    expect(grants(fake).map((g) => [g.id, g.teachers[0].name])).toEqual([[id, '윤겨울']]);
    await click('예약 취소');
    // 물음 창의 닫는 단추는 '취소'가 아니라 '닫기'(R3I-7)
    expect(all('.ms-Dialog-main button').map((b) => b.textContent).filter((t) => !!t)).toEqual(['예약 취소', '닫기']);
    await act(async () => (all('.ms-Dialog-main button, [role="dialog"] button, [role="alertdialog"] button').filter((b) => b.textContent === '예약 취소')[0] as HTMLButtonElement).click());
    await until(() => /예약 취소함/.test(text()), '취소');
    expect(grants(fake)[0].ended).toBeGreaterThan(0);
  });
  it('지난 시각 예약·끝이 빠른 기간은 막힘', async () => {
    await show();
    await make();
    await click('⏰ 예약');
    await type(field('시작하는 날'), '2020-01-01');
    expect(text()).toContain('10분 뒤부터');
    expect(btn('🔑 권한 예약하기').disabled).toBe(true);
    await click('직접 정하기');
    await click('지금 바로');
    await type(field('끝나는 날'), '2020-01-01');
    expect(btn('🔑 권한 주기').disabled).toBe(true);
    await type(field('끝나는 날'), '');
    expect(text()).toContain('끝나는 날을 확인해');
  });
  it('운영: 저장만 되고 M365 권한이 안 갔으면 쓰는 중이라고 하지 않고 까닭과 할 일을 보임', async () => {
    setAppEnv('production');
    const now = nowSec();
    const g = { id: 'abcdef1234', teachers: [{ name: '한여름', email: 'tch1@school.kr' }], classes: ['1-1'], from: now - 300, until: now + 90000, by: '관리', byMail: 'adm@school.kr', at: '' };
    fake.put(GRANT, { v: 1, grants: [g], students: {} });
    await show();
    expect(text()).toContain('쓰는 중 0');
    expect(text()).toContain('확인 중 · 권한이 갔는지 아직 모름');
    const result = (o: object): unknown => fake.put(`설정/${PW_RESULT_FILE}`, { ok: false, at: new Date().toISOString(), failed: [], grants: [{ id: 'abcdef1234', ...o }] });
    const again = async (): Promise<void> => {
      await act(async () => root.render(<div />));
      await show();
    };
    result({ state: 'failed', given: [], failed: ['error'] });
    await again();
    expect(text()).toContain('안 감·확인 중 1');
    expect(text()).toContain('⚠ 권한이 가지 않음');
    expect(text()).toContain("'지금 다시 맞추기'를 눌러");
    expect(text()).toContain("'지금 거두기'를 누릅니다");
    expect(text()).not.toMatch(/일 남음|\berror\b/);
    result({ state: 'given', given: ['tch1@school.kr'], failed: [] });
    await again();
    expect(text()).toContain('쓰는 중 1');
    expect(text()).toMatch(/쓰는 중 · .*남음/);
    expect(text()).not.toContain('안 감·확인 중');
    // 예약을 준비하지 못한 것도 시작 전에 알림
    fake.put(GRANT, { v: 1, grants: [{ ...g, from: now + 7200 }], students: {} });
    result({ state: 'failed', given: [], failed: ['unit not ready'] });
    await again();
    expect(text()).toContain('예약을 준비하지 못했습니다');
    expect(fake.outside).toEqual([]);
  });
  it('관리자가 아닌 분이 고친 목록: 살펴봤다고 해야 단추가 열림', async () => {
    fake.put(GRANT, { v: 1, grants: [], students: {} }, 'tch2@school.kr');
    await show();
    expect(text()).toContain('관리자가 아닌 분이 마지막으로 고쳤습니다');
    expect(btn('+ 새로 권한 주기').disabled).toBe(true);
    await act(async () => (document.querySelector('input[type="checkbox"]') as HTMLInputElement).click());
    expect(btn('+ 새로 권한 주기').disabled).toBe(false);
  });
  it('R3F-1 적는 사이 목록이 바뀌어 저장이 막혀도 취소로 목록에 돌아가 살펴볼 수 있음', async () => {
    await show();
    await make();
    if (/한 시간도/.test(text())) await click('이틀');
    fake.put(GRANT, { schemaVersion: 1, grants: [] }, 'other@school.kr');
    await click('🔑 권한 주기');
    await until(() => /권한 목록을 먼저 살펴봐야/.test(text()), '막힘');
    expect(btn('🔑 권한 주기').disabled).toBe(true);
    await click('취소');
    expect(text()).toContain('목록을 살펴봤습니다');
  });
  it('PWG-1 학생 명단을 못 읽었으면 고치기는 꺼지고 거두기만 됨', async () => {
    const now = nowSec();
    fake.put(GRANT, { v: 1, grants: [{ id: 'abcdef1234', teachers: [{ name: '한여름', email: 'tch1@school.kr' }], classes: ['1-1'], from: now - 300, until: now + 90000, by: '관리', byMail: 'adm@school.kr', at: '' }], students: {} });
    await act(async () => root.render(<AdminPwGrants graph={fake.graph()} data={{ ...dataOf('adm@school.kr', '관리'), students: [], rosterError: '잠겨 있음' }} config={config} appName="앱" />));
    await wait();
    expect([btn('기간 바꾸기').disabled, btn('+ 새로 권한 주기').disabled, btn('지금 거두기').disabled]).toEqual([true, true, false]);
  });
  it('PWG-6 실행기가 안 끝나 권한이 갔는지 모르면 선생님께 채팅을 보내지 않음', async () => {
    const spy = jest.spyOn(store, 'giveGrant').mockResolvedValue({ ok: true, saved: true, unsure: true, text: '저장했습니다.' });
    try {
      await show();
      await make();
      if (/한 시간도/.test(text())) await click('이틀');
      await click('🔑 권한 주기');
      await until(() => /직접 알려 주세요/.test(text()), '안내');
      expect(fake.chats).toEqual([]);
    } finally {
      spy.mockRestore();
    }
  });
  it("R2F-5 '수업·분반 조회'가 닫혀 있으면 알리고, 권한은 주되 채팅은 보내지 않음", async () => {
    setAppEnv('production');
    const spy = jest.spyOn(store, 'giveGrant').mockResolvedValue({ ok: true, saved: true, text: '1분께 권한을 줬습니다.' });
    const showWith = async (mode: string): Promise<void> => {
      const d = dataOf('adm@school.kr', '관리');
      const settings = { ...d.settings, features: { lookup: { mode } } } as unknown as IAppData['settings'];
      await act(async () => root.render(<AdminPwGrants key={mode} graph={fake.graph()} data={{ ...d, settings }} config={config} appName="앱" />));
      await wait();
    };
    const give = async (): Promise<void> => {
      await make();
      if (/한 시간도/.test(text())) await click('이틀');
      await click('🔑 권한 주기');
      await until(() => /권한을 줬습니다/.test(text()), '줌');
    };
    try {
      await showWith('admin');
      expect(text()).toContain("'수업·분반 조회'가 닫혀 있어 권한을 받은 선생님이 비밀번호를 바꿀 수 없습니다");
      await give();
      expect(fake.chats).toEqual([]);
      await showWith('all');
      expect(text()).not.toContain('닫혀 있어');
      await give();
      expect(fake.chats.length).toBe(1);
    } finally {
      spy.mockRestore();
    }
  });
  it('읽지 못하면 빈 목록처럼 보이지 않음', async () => {
    fake.failRead = true;
    await show();
    expect(text()).toContain('준 권한을 읽지 못했습니다');
    fake.failRead = false;
    await click('다시 읽기');
    expect(text()).toContain('아직 준 권한이 없습니다');
  });
});

describe('선생님 화면', () => {
  const notice = (o: object = {}): void => {
    fake.put(NOTICE, { v: 1, grants: [{ id: 'abcdef1234', emails: ['tch1@school.kr'], classes: ['1-1', '1-2'], from: nowSec() - 60, until: nowSec() + 7200, ...o }] });
  };
  function Host(p: { graph: Graph; data: IAppData }): React.ReactElement {
    const l = useMyPwGrants(p.graph, p.data);
    return l.length ? <LookupPassword graph={p.graph} data={p.data} grants={l} /> : <span>탭 없음</span>;
  }
  const show = async (mail: string = 'tch1@school.kr'): Promise<void> => {
    const graph = fake.graph();
    const data = dataOf(mail, '한여름');
    initAudit(graph, data.settingsLoc, '한여름', mail);
    await act(async () => root.render(<Host graph={graph} data={data} />));
    await wait();
  };
  const check = async (t: string): Promise<void> => {
    const l = all('label').filter((x) => (x.textContent || '').indexOf(t) >= 0)[0];
    await act(async () => (l.querySelector('input') || (document.getElementById(l.getAttribute('for')!) as HTMLInputElement)).click());
    await wait();
  };
  const confirm = async (): Promise<void> => {
    await until(() => all('[role="dialog"] button, [role="alertdialog"] button').some((b) => b.textContent === '비밀번호 바꾸기'), '확인창');
    await act(async () => (all('[role="dialog"] button, [role="alertdialog"] button').filter((b) => b.textContent === '비밀번호 바꾸기')[0] as HTMLButtonElement).click());
    await wait(60);
  };
  it('권한이 없는 분·기간 밖·학생·운영에는 탭이 없음', async () => {
    notice();
    await show('tch2@school.kr');
    expect(text()).toBe('탭 없음');
    notice({ emails: ['26_10101@school.kr'] });
    await show('26_10101@school.kr');
    expect(text()).toBe('탭 없음');
    notice({ from: nowSec() + 600 });
    await show();
    expect(text()).toBe('탭 없음');
    // 스위치를 끄면 받은 분께도 안 보임. 운영도 켜 두면(2.4.19부터) 테스트 주소처럼 보임
    setAppEnv('production');
    notice();
    const off = jest.spyOn(gate, 'pwGrantOpen').mockReturnValue(false);
    await show();
    off.mockRestore();
    expect(text()).toBe('탭 없음');
    await show();
    expect(text()).toContain('학생의 비밀번호를');
  });
  it('받은 반 학생만 보이고, 고른 학생만 바꾸고, 기록에 비밀번호와 이름이 없음', async () => {
    notice();
    await show();
    expect(text()).toContain('1학년 1반·2반 학생의 비밀번호를');
    expect(all('button').some((b) => b.textContent === '3반')).toBe(false);
    expect(text()).toContain('10101 강가온');
    expect(text()).toContain('10103 강다솜(계정 없음)');
    await check('10101');
    await click('2반');
    await check('모두 고르기(3명)');
    expect(text()).toContain('고른 학생 4명');
    await type(field('바꿀 비밀번호'), 'abc');
    expect(btn(/비밀번호 바꾸기/).disabled).toBe(true);
    await type(field('바꿀 비밀번호'), 'Welcome!2026');
    fake.failReset = ['26_10202@school.kr'];
    await click('🔑 4명 비밀번호 바꾸기');
    await confirm();
    await until(() => /3명의 비밀번호를 바꿨습니다/.test(text()), '결과');
    expect(fake.resets.map((r) => r.who).sort()).toEqual(['26_10101@school.kr', '26_10201@school.kr', '26_10203@school.kr']);
    expect(fake.resets.every((r) => r.force)).toBe(true);
    expect(text()).toContain('아직 이 학생을 바꿀 권한이 M365에 없습니다');
    fake.failReset = [];
    // 앞 확인창이 닫히는 동안(애니메이션)은 새 창이 뜨지 않음
    await wait(500);
    await click(/실패한 1명만 다시/);
    await confirm();
    await until(() => /4명의 비밀번호를 바꿨습니다/.test(text()), '다시');
    await wait(100);
    const log = JSON.stringify(Object.keys(fake.files).filter((k) => /사용 기록/.test(k)).map((k) => fake.files[k].value));
    expect(log).toContain('권한 abcdef1234: 10101, 10201 10203 / 실패 1');
    expect(log).not.toContain('Welcome');
    expect(log).not.toContain('강가온');
  });
  it('이름으로 찾기는 받은 반 안에서만', async () => {
    notice();
    await show();
    await type(document.querySelector('input[role="searchbox"]')!, '도가온');
    expect(text()).toContain('받은 반에서 찾는 학생이 없습니다');
    await type(document.querySelector('input[role="searchbox"]')!, '노가온');
    expect(text()).toContain('10201 노가온');
  });
  it.each([
    ['거둠', () => fake.put(NOTICE, { v: 1, grants: [] }), '권한이 끝났습니다'],
    ['범위 바뀜', () => notice({ classes: ['1-2'] }), '1명은 바꿀 수 없습니다'],
    ['확인 못 함', () => (fake.failRead = true), '확인하지 못해 바꾸지 않았습니다']
  ])('도중에 %s: 아무도 바꾸지 않음', async (_n, change, say) => {
    notice();
    await show();
    await check('10101');
    await type(field('바꿀 비밀번호'), 'Welcome!2026');
    change();
    await click('🔑 1명 비밀번호 바꾸기');
    await until(() => text().indexOf(say) >= 0, say);
    expect(fake.resets).toEqual([]);
  });
  it('열어 둔 채 기간이 끝나면 멈춤 안내로 바뀜', async () => {
    notice();
    await show();
    jest.spyOn(Date, 'now').mockReturnValue((nowSec() + 7300) * 1000);
    try {
      await check('10101');
      await type(field('바꿀 비밀번호'), 'Welcome!2026');
      await click('🔑 1명 비밀번호 바꾸기');
      await until(() => /끝났습니다/.test(text()), '끝남');
      expect(fake.resets).toEqual([]);
    } finally {
      jest.restoreAllMocks();
    }
  });
});

it('PWG-7 우리 반: 이름으로 찾은 계정의 학생은 고를 수 없고 까닭이 보임', async () => {
  const list = [
    { id: '10101', num: 1, name: '강가온', email: '26_10101@school.kr' },
    { id: '10102', num: 2, name: '강나래', email: '26_10102@school.kr', acctFound: true },
    { id: '10103', num: 3, name: '강다솜' }
  ];
  const ctx = { graph: fake.graph(), hr: { grade: 1, cls: 1 }, students: list, acctNote: (s: { email?: string }) => (s.email ? '' : 'MS 계정 없음') } as unknown as IMyClassCtx;
  await act(async () => root.render(<MyClassPassword ctx={ctx} />));
  await wait();
  const box = (t: string): [boolean, string] => {
    const l = all('label').filter((x) => (x.textContent || '').indexOf(t) >= 0)[0];
    return [(document.getElementById(l.getAttribute('for')!) as HTMLInputElement).disabled, (l.textContent || '').replace(/^[^0-9]*/, '')];
  };
  expect([box('강가온'), box('강나래'), box('강다솜')]).toEqual([
    [false, '1번 강가온'],
    [true, '2번 강나래 (명단에 계정 없음)'],
    [true, '3번 강다솜 (MS 계정 없음)']
  ]);
});
