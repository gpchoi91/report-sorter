/**
 * 6회차 R6D-1: 학적변동 계정 '학생 명단과 맞춰 보기'로 찾은 학생의 계정을 만들거나 로그인을 풀면, 계정 목록을 다시 읽어도
 * 그 줄과 결과(실패 까닭)가 남고, 반 그룹이 메일 그룹이면 메일 그룹 넣기 상자가 뜬다. 가짜 연결·지어낸 이름만 씀.
 */
import * as React from 'react';
import { Root, createRoot } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { EnrollTab } from './M365Enroll';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const D = 'school.example';
type Any = { [k: string]: unknown };
const text = (): string => document.body.textContent || '';

let root: Root | undefined;
beforeEach(() => {
  (globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
});
afterEach(async () => {
  await act(async () => root && root.unmount());
  root = undefined;
  document.body.innerHTML = '';
});
const wait = async (n: number = 60): Promise<void> => {
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, n));
  });
};
const click = async (re: RegExp, n: number = 150): Promise<void> => {
  const b = (Array.from(document.querySelectorAll('button')) as HTMLButtonElement[]).filter((x) => re.test((x.textContent || '').trim()) && !x.disabled).pop();
  if (!b) throw new Error(`단추 없음: ${re}`);
  await act(async () => {
    b.click();
  });
  await wait(n);
};
const until = async (f: () => boolean): Promise<void> => {
  for (let i = 0; i < 60 && !f(); i++) await wait(100);
};

const user = (id: string, name: string, on: boolean = true): Any => ({ id: `u${id}`, displayName: name, userPrincipalName: `26_${id}@${D}`, mail: `26_${id}@${D}`, accountEnabled: on, assignedLicenses: [], userType: 'Member' });

async function open(o: { fail?: boolean; third?: Any }): Promise<{ writes: string[] }> {
  let users: Any[] = [user('10101', '가가가'), user('10102', '나나나')].concat(o.third ? [o.third] : []);
  const mailGroup = { id: 'gm', displayName: '1학년 1반', mail: `101@${D}`, securityEnabled: false, mailEnabled: true, groupTypes: [] };
  const writes: string[] = [];
  const call = async (m: string, p: string, b?: Any): Promise<unknown> => {
    if (m !== 'GET') writes.push(`${m} ${p}`);
    if (o.fail && m !== 'GET' && /^\/users(\/|$)/.test(p)) throw Object.assign(new Error('Insufficient privileges to complete the operation.'), { status: 403 });
    if (m === 'POST' && p === '/users') {
      const u: Any = { id: 'unew', ...b, mail: b!.userPrincipalName, assignedLicenses: [] };
      users = users.concat([u]);
      return u;
    }
    if (m === 'PATCH') users = users.map((u) => (p === `/users/${u.id}` ? { ...u, ...b } : u));
    if (/^\/users\/[^/?]+\?/.test(p)) return users.filter((u) => p.indexOf(`/users/${u.id}?`) === 0 || p.indexOf(`/users/${String(u.userPrincipalName)}?`) === 0)[0] || {};
    if (/^\/users\?/.test(p)) return { value: users };
    // 나는 전역 관리자(관리자 역할 확인)
    if (/^\/directoryRoles\?/.test(p)) return { value: [{ id: 'ga', displayName: 'Global Administrator', roleTemplateId: '62e90394-69f5-4237-9190-012177145e10' }] };
    if (/^\/directoryRoles\/ga\/members/.test(p)) return { value: [{ id: 'me' }] };
    return { value: [] };
  };
  let hist: unknown;
  const me = { id: 'me', name: '나', mail: `me@${D}` };
  const deps = (on: unknown): unknown => ({ call, loadHistory: async () => hist, saveHistory: async (h: unknown) => (hist = h), me, test: false, onProgress: on, sleep: async () => undefined });
  const graph = {
    canAskScopes: true,
    call: async () => {
      throw Object.assign(new Error('없음'), { status: 404 });
    },
    download: async () => undefined
  };
  const S = (num: number, name: string): unknown => ({ grade: 1, cls: 1, num, name, formalName: '', club: '' });
  const app = { settingsLoc: { driveId: 'd', path: 'p' }, settings: {}, me: { displayName: '나', mail: me.mail, userPrincipalName: me.mail }, students: [S(1, '가가가'), S(2, '나나나'), S(3, '다다다')], homerooms: [] };
  function Wrap(): React.ReactElement {
    const [us, setUs] = React.useState(users);
    const data = { users: us, groups: [mailGroup], groupMap: { gm: mailGroup }, skus: [{ skuId: 'L', skuPartNumber: 'STANDARDWOFFPACK_STUDENT', enabled: 10, consumed: 0 }], me, call, test: false, canWrite: true, noStudentTeams: [] };
    const props = { data, deps, onBusy: () => undefined, onDone: async () => setUs(users.slice()), graph, app, runs: [], enrollLink: undefined, allowed: [me.mail], onPrefill: () => undefined };
    return <EnrollTab {...(props as unknown as React.ComponentProps<typeof EnrollTab>)} />;
  }
  const host = document.createElement('div');
  document.body.appendChild(host);
  root = createRoot(host);
  await act(async () => {
    root!.render(<Wrap />);
  });
  await wait(150);
  await click(/학생 명단과 맞춰 보기/);
  return { writes };
}
const make = async (): Promise<void> => {
  const r = (Array.from(document.querySelectorAll('input[type=radio]')) as HTMLInputElement[]).filter((x) => /임시 비밀번호/.test((x.parentElement as Element).textContent || ''))[0];
  await act(async () => {
    r.click();
  });
  await click(/다다다 계정 만들기/);
  await click(/^만들기$/);
};

describe('R6D-1 명단에서 찾은 학생 처리 뒤에도 줄과 결과가 남음', () => {
  jest.setTimeout(30000);
  it('만든 뒤: 그 학생이 고른 채 처리됨으로 보이고, 메일 반 그룹 넣기 상자가 뜸', async () => {
    const { writes } = await open({});
    expect(text()).toContain('② 고른 학생: 1번 다다다 (명단) — 계정 만들기');
    await make();
    await until(() => /메일 그룹이라 계정을 만든 뒤/.test(text()));
    expect(writes).toContain('POST /users');
    expect(text()).toContain('다다다 (명단) — 처리됨');
    expect(text()).toContain(`26_10103@${D}`);
    expect(text()).toContain('1학년 1반은(는) 메일 그룹이라 계정을 만든 뒤');
    expect(text()).toContain('메일 그룹 넣기 (1건)');
    expect(text()).toContain(`-Identity '101@${D}' -Member '26_10103@${D}'`);
  });
  it('만들지 못하면: 실패 까닭이 남고 같은 줄에서 다시 만들 수 있음(메일 그룹 넣기는 뜨지 않음)', async () => {
    await open({ fail: true });
    await make();
    await until(() => /하지 못했습니다/.test(text()));
    await wait(200);
    expect(text()).toContain('다다다 (명단) — 계정 만들기');
    expect(text()).toContain('0개를 했습니다. 2개는 하지 못했습니다');
    expect(text()).toContain('다다다 · 계정 만들기: 바꿀 권한이 없습니다');
    expect(text()).not.toContain('메일 그룹이라 계정을 만든 뒤');
    expect(text()).not.toContain('처리됨');
  });
  it('막힌 학생 로그인 풀기: 끝난 뒤에도 결과가 남음', async () => {
    const { writes } = await open({ third: user('10103', '다다다', false) });
    expect(text()).toContain('다다다 (명단) — 로그인 풀기');
    await click(/^미리 보기 만들기/, 600);
    await click(/^1명 바꾸기/, 600);
    await click(/^바꾸기$/, 600);
    await until(() => writes.some((x) => x === 'PATCH /users/u10103'));
    await wait(400);
    expect(text()).toContain('다다다 (명단) — 처리됨');
    expect(text()).toContain('3개를 했습니다');
  });
});
