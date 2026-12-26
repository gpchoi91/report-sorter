/**
 * @jest-environment jsdom
 */
/**
 * 보고서 올리기 › 팀즈 과제에서 가져오기 화면 시험. 가짜 수업 팀·과제·드라이브·채팅만 쓴다. 이름·메일은 모두 지어낸 값.
 */
jest.setTimeout(30000);
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));

import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act } from 'react-dom/test-utils';
import { TextDecoder as TD, TextEncoder as TE } from 'util';
import { Graph, GraphError } from '../services/graph';
import { DEFAULT_CONFIG, IAppData } from '../services/config';
import { IStudent, currentSchoolYear } from '../services/classify';
import { loadExcelJS } from '../services/excelSplit';
import { UploadView } from './UploadView';

const g0 = globalThis as unknown as { TextEncoder?: unknown; TextDecoder?: unknown; IS_REACT_ACT_ENVIRONMENT?: boolean };
if (!g0.TextEncoder) g0.TextEncoder = TE;
if (!g0.TextDecoder) g0.TextDecoder = TD;
g0.IS_REACT_ACT_ENVIRONMENT = true;

const Y = currentSchoolYear();
const YY = String(Y % 100);
const mail = (id: string): string => `${YY}_${id}@school.kr`;
const NAMES: { [id: string]: string } = { '10101': '강이루', '10102': '고아람', '10103': '남다솜', '10201': '노을찬', '10202': '도담이', '10203': '라온별' };
const students: IStudent[] = Object.keys(NAMES).map((id) => ({ grade: 1, cls: +id.slice(1, 3), num: +id.slice(3), name: NAMES[id], email: mail(id) }));
const homerooms = [
  { grade: 1, cls: 1, teacherName: '담일', teacherEmail: 't1@school.kr' },
  { grade: 1, cls: 2, teacherName: '담이', teacherEmail: 't2@school.kr' }
];
const data = {
  driveId: 'd', rosterDriveId: 'd', homerooms, students, rosterYear: Y,
  me: { id: 'me', displayName: '도라온', mail: 'me@school.kr', userPrincipalName: 'me@school.kr' },
  settings: {}, settingsLoc: { driveId: 'd', path: '설정' }
} as unknown as IAppData;

const DUE = `${Y}-12-18T14:59:00Z`;
interface ISub { id: string; status: string; at?: string; files?: string[] }

/** 가짜 팀즈·드라이브 */
class Fake {
  public subs: ISub[] = [];
  public uploads: { path: string; data: ArrayBuffer }[] = [];
  public chats: { to: string; html: string }[] = [];
  public asked: string[][] = [];
  public downloads = 0;
  public forbidden = false;
  /** 과제에 붙은 자료(퀴즈) */
  public resources: unknown[] = [];
  public book: ArrayBuffer = new ArrayBuffer(0);
  /** 참여기록 엑셀(항목 id마다)의 줄 */
  public logs: { [item: string]: string[][] } = {};
  public get rows(): string[][] {
    return Object.keys(this.logs).reduce<string[][]>((a, k) => a.concat(this.logs[k]), []);
  }
  public fill(book: ArrayBuffer): void {
    this.book = book;
  }
  public asGraph(): Graph {
    const self = this;
    const g = {
      askScopes: async (s: string[]) => {
        self.asked.push(s);
      },
      call: async (_m: string, p: string): Promise<unknown> => {
        if (p.indexOf('/education/') === 0 && self.forbidden) throw new GraphError(403, 'accessDenied', 'no');
        if (/\/assignments$/.test(p)) return { value: [{ id: 'a1', displayName: '빛의 이중성 탐구', status: 'assigned', dueDateTime: DUE }, { id: 'a0', displayName: '초안', status: 'draft' }] };
        if (/\/assignments\/a1\/resources$/.test(p)) return { value: self.resources };
        const log = /\/items\/(.+)\/workbook\/tables\/.*\/rows\?/.exec(p);
        if (log) return { value: (self.logs[log[1]] || []).map((x, index) => ({ index, values: [x] })) };
        if (/\/submissions/.test(p))
          return {
            value: self.subs.map((s) => ({
              status: s.status, submittedDateTime: s.at || null, recipient: { userId: s.id },
              submittedResources: (s.files || []).map((n) => ({ resource: { '@odata.type': '#microsoft.graph.educationWordResource', displayName: n, fileUrl: `https://graph.microsoft.com/v1.0/drives/e/items/${s.id}` } }))
            }))
          };
        if (/^https:\/\/graph\.microsoft\.com\/v1\.0\/drives\/e\/items\/\d+\/content$/.test(p)) {
          self.downloads++;
          return new ArrayBuffer(9);
        }
        if (/\/groups\/t1\/members/.test(p)) return { value: students.map((s) => ({ id: `10${s.cls}0${s.num}`, userPrincipalName: s.email })).concat([{ id: '99999', userPrincipalName: 'test@school.kr', displayName: '최시험' } as never]) };
        if (/\/me\/drive\/root\/children/.test(p)) return { value: [{ id: 'bk', name: '빛의 이중성 탐구.xlsx', webUrl: 'https://school-my.sharepoint.com/bk', lastModifiedDateTime: DUE, file: {}, parentReference: { driveId: 'od' } }] };
        if (/^\/drives\/od\/items\/bk/.test(p)) {
          return /content$/.test(p) ? self.book : { id: 'bk', name: '빛의 이중성 탐구.xlsx', webUrl: 'https://school-my.sharepoint.com/bk', lastModifiedDateTime: DUE };
        }
        if (/joinedTeams|ownedObjects/.test(p)) return { value: [{ id: 't1', displayName: '1학년 통합과학', description: '', '@odata.type': '#microsoft.graph.group', groupTypes: ['Unified'], resourceProvisioningOptions: ['Team'], creationOptions: ['classAssignments'] }] };
        if (/\/teams\/t1/.test(p)) return { id: 't1', displayName: '1학년 통합과학', specialization: 'educationClass' };
        return { value: [] };
      },
      getItemByPath: async (_d: string, p: string) => ({ id: `item:${p}`, name: p.split('/').pop(), webUrl: `https://x/${encodeURIComponent(p)}`, folder: {} }),
      listChildren: async () => [{ id: 'c101', name: '101(담일)', folder: {} }, { id: 'c102', name: '102(담이)', folder: {} }],
      ensureFolder: async (_d: string, p: string) => ({ id: `dir:${p}`, name: p, webUrl: `https://x/${encodeURIComponent(p)}` }),
      upload: async (_d: string, path: string, buf: ArrayBuffer) => {
        self.uploads.push({ path, data: buf });
        return { id: 'n', name: path.split('/').pop(), webUrl: `https://x/${encodeURIComponent(path)}` };
      },
      tableColumns: async () => ['학번', '이름', '활동명', '제출일시', '담당 교사', '파일 이름', '파일 링크', '활동 설명', '생기부 영역', '비고', '제출 상태'],
      withWorkbookSession: (_d: string, _i: string, fn: () => Promise<unknown>) => fn(),
      addTableRows: async (_d: string, i: string, _t: string, rows: (string | number)[][]) => {
        // 엑셀은 앞의 '를 떼고 글자로 둔다
        self.logs[i] = (self.logs[i] || []).concat(rows.map((x) => x.map((v) => String(v).replace(/^'/, ''))));
      },
      setTableCell: async (_d: string, i: string, _t: string, at: number, c: number, v: string, ok: (x: string[]) => boolean) => {
        if (!ok(self.logs[i][at])) return false;
        self.logs[i][at][c] = v;
        return true;
      },
      beginSession: async () => undefined,
      findUser: async (email?: string) => ({ id: email || '', displayName: '' }),
      sendOneOnOne: async (_me: string, to: string, html: string) => {
        self.chats.push({ to, html });
      }
    };
    return new Proxy(g, { get: (t, k) => (t as never)[k] || (k === 'then' ? undefined : async () => undefined) }) as unknown as Graph;
  }
}

let root: Root;
beforeEach(() => {
  window.localStorage.clear();
  const box = document.createElement('div');
  document.body.appendChild(box);
  root = createRoot(box);
});
afterEach(() => {
  act(() => root.unmount());
  document.body.innerHTML = '';
});
const wait = async (ms: number = 20): Promise<void> => {
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, ms));
  });
};
const text = (): string => document.body.textContent || '';
const until = async (f: () => boolean, what: string): Promise<void> => {
  for (let i = 0; i < 100; i++) {
    if (f()) return;
    await wait(40);
  }
  throw new Error(`기다렸지만 안 됨: ${what}\n${text()}`);
};
const has = (t: string): (() => boolean) => () => text().indexOf(t) >= 0;
const btns = (sel: string = 'button'): HTMLButtonElement[] => Array.prototype.slice.call(document.body.querySelectorAll(sel));
const click = async (t: string, sel?: string): Promise<void> => {
  const b = btns(sel).filter((x) => (x.textContent || '').indexOf(t) >= 0)[0];
  if (!b || b.disabled) throw new Error(`누를 수 없음: ${t}\n${text()}`);
  await act(async () => {
    b.click();
  });
  await wait();
};
const DIALOG = '[role=dialog] button,[role=alertdialog] button';
const open = async (f: Fake, on: boolean = true): Promise<void> => {
  await act(async () => {
    root.render(<UploadView data={data} graph={f.asGraph()} config={DEFAULT_CONFIG} appLink="" appName="편의 기능" teamsWork={on ? { state: 'open' } : { state: 'hidden' }} />);
  });
  await wait();
};
const at = `${Y}-12-17T01:00:00Z`;

describe('팀즈 과제에서 가져오기', () => {
  it('꺼져 있으면 고르기가 보이지 않고 권한도 묻지 않는다', async () => {
    const f = new Fake();
    await open(f, false);
    expect(text()).not.toContain('보고서를 어디서 가져올까요?');
    expect(btns('[role=radio]')).toHaveLength(0);
    expect(f.asked).toEqual([]);
  });

  it('고를 때만 권한을 받고, 과제를 골라 반별로 저장하고 담임께 알린다', async () => {
    const f = new Fake();
    f.subs = [
      { id: '10101', status: 'submitted', at, files: ['보고서.docx'] },
      { id: '10102', status: 'working' },
      { id: '10201', status: 'returned', at: `${Y}-12-19T01:00:00Z`, files: ['내 보고서.docx', '사진.jpg'] },
      { id: '10202', status: 'submitted', at }
    ];
    await open(f);
    expect(f.asked).toEqual([]);
    await click('팀즈 과제에서 가져오기', '[role=radio]');
    expect(f.asked).toHaveLength(1);
    await until(has('빛의 이중성 탐구'), '과제 목록');
    expect(text()).not.toContain('초안');
    await until(has('3 / 4명'), '낸 학생 수');
    await click('빛의 이중성 탐구', '[role=radio]');
    await click('낸 보고서 가져오기');
    await until(has('안 낸 학생'), '확인');
    // 반별 표: 안 낸 학생, 늦게 낸 학생, 파일 없이 낸 학생
    expect(text()).toContain('3명낸 학생 (파일 3개)');
    expect(text()).toContain('고아람');
    expect(text()).toContain('1명은 파일 없이 냈습니다');
    expect(f.downloads).toBe(0);
    await click('저장하고 알림 보내기');
    if (btns(DIALOG).length) await act(async () => btns(DIALOG).filter((b) => /올리기|저장|보내/.test(b.textContent || ''))[0].click());
    await until(() => f.chats.length === 2 && f.uploads.length === 3, '저장·알림');
    expect(f.downloads).toBe(3);
    expect(f.uploads.map((u) => u.path.split('/').pop()).sort()).toEqual(['내 보고서_10201.docx', '보고서_10101.docx', '사진_10201.jpg']);
    expect(f.chats.map((c) => c.to).sort()).toEqual(['t1@school.kr', 't2@school.kr']);
    await until(has('내가 올린 기록 (1)'), '기록');
    expect(text()).toContain('저장을 마쳤습니다');
    // 참여기록: 낸 파일 3줄 + 안 낸 학생 1줄
    expect(f.rows.map((x) => [String(x[0]), x[10]]).sort()).toEqual([['10101', '제출'], ['10102', '미제출(활동 참여)'], ['10201', '제출'], ['10201', '제출']]);

    // 그 뒤 고아람이 새로 냄 → 올린 기록에서 그 학생만 더 보낸다
    f.subs[1] = { id: '10102', status: 'submitted', at: `${Y}-12-20T01:00:00Z`, files: ['늦은 보고서.docx'] };
    await click('내가 올린 기록');
    await click('새로 낸 것 확인');
    await until(has('새로 낸 학생 1명'), '새로 낸 학생');
    await click('이 1명만 담임 1명께 보내기');
    await until(has('1명의 보고서를 보냈습니다'), '더 보내기');
    expect(f.uploads.map((u) => u.path.split('/').pop()).slice(3)).toEqual(['늦은 보고서_10102.docx']);
    expect(f.chats).toHaveLength(3);
    expect(f.chats[2].to).toBe('t1@school.kr');
    // 앞서 적힌 '미제출' 줄은 나중에 낸 것으로 바뀐다
    expect(f.rows.filter((x) => x[0] === '10102').map((x) => x[10].slice(0, 5))).toEqual(['나중에 제', '제출']);
    // 한 번 보낸 뒤에는 다시 나오지 않는다
    await click('새로 낸 것 확인');
    await until(has('새로 내거나 고쳐 낸 학생이 없습니다'), '없음');
  });

  it('저장하는 중에 다른 탭을 눌렀다 돌아와도 결과 화면이 남고, 명단이 새 학년도로 바뀌면 더 보내기를 막는다(점검 1회차 TWK-7·8)', async () => {
    const f = new Fake();
    f.subs = [{ id: '10101', status: 'submitted', at, files: ['보고서.docx'] }];
    let go: () => void = () => undefined;
    const g = f.asGraph() as unknown as { upload: (...a: unknown[]) => Promise<unknown> };
    const upload = g.upload;
    const slow = new Proxy(g, { get: (t, k) => (k === 'upload' ? async (...a: unknown[]) => { await new Promise<void>((resolve) => (go = resolve)); return upload(...a); } : (t as never)[k]) });
    f.asGraph = () => slow as unknown as Graph;
    await open(f);
    await click('팀즈 과제에서 가져오기', '[role=radio]');
    await until(has('빛의 이중성 탐구'), '과제');
    await click('빛의 이중성 탐구', '[role=radio]');
    await click('낸 보고서 가져오기');
    await until(has('저장하고 알림 보내기'), '확인');
    await click('저장하고 알림 보내기');
    if (btns(DIALOG).length) await act(async () => btns(DIALOG).filter((b) => /저장|보내/.test(b.textContent || ''))[0].click());
    await until(has('저장하는 중'), '저장하는 중');
    await click('내가 올린 기록');
    // 숨기기만 하고 진행 표시는 그대로 있다
    const box = (): HTMLElement => Array.prototype.slice.call(document.querySelectorAll('div[hidden]')).filter((x: HTMLElement) => /저장/.test(x.textContent || ''))[0];
    expect(box().textContent).toContain('저장하는 중');
    go();
    await until(() => /저장을 마쳤습니다/.test((box() || document.createElement('i')).textContent || ''), '숨은 결과 화면');
    expect(f.chats).toHaveLength(1);
    expect(btns().filter((b) => /새로 낸 것 확인/.test(b.textContent || '')).length).toBeGreaterThan(0);
    // 달력은 그대로인데 학생 명단만 새 학년도로 바뀐 때(2월 말): 계정 앞자리도 새 학년도(학년도는 이것을 먼저 봄)
    const next = students.map((s) => ({ ...s, email: String(s.email).replace(`${YY}_`, `${(Y + 1) % 100}_`) }));
    await act(async () => {
      root.render(<UploadView data={{ ...data, students: next, rosterYear: Y + 1 }} graph={f.asGraph()} config={DEFAULT_CONFIG} appLink="" appName="편의 기능" teamsWork={{ state: 'open' }} />);
    });
    await wait();
    expect(btns().filter((b) => /새로 낸 것 확인/.test(b.textContent || ''))).toHaveLength(0);
    expect(text()).toContain('학생 명단이 새 학년도로 바뀌어 더 보낼 수 없습니다');
    await click('보고서 올리기', '[role=tab]');
    expect(box()).toBeUndefined();
    expect(text()).toContain('저장을 마쳤습니다');
  });

  it('결과 화면에서 미제출 표시 취소를 누르면 확인창이 뜨고, 새로 낸 것을 보내는 중에는 다른 탭으로 옮기지 않는다(점검 2회차 R2B-1)', async () => {
    const f = new Fake();
    f.subs = [{ id: '10101', status: 'submitted', at, files: ['보고서.docx'] }, { id: '10102', status: 'working' }];
    const hold: { on?: Promise<void> } = {};
    const g = f.asGraph() as unknown as { upload: (...a: unknown[]) => Promise<unknown> };
    const slow = new Proxy(g, { get: (t, k) => (k === 'upload' ? async (...a: unknown[]) => { if (hold.on) await hold.on; return g.upload(...a); } : (t as never)[k]) });
    f.asGraph = () => slow as unknown as Graph;
    await open(f);
    await click('팀즈 과제에서 가져오기', '[role=radio]');
    await until(has('빛의 이중성 탐구'), '과제');
    await click('빛의 이중성 탐구', '[role=radio]');
    await click('낸 보고서 가져오기');
    await until(has('저장하고 알림 보내기'), '확인');
    await click('저장하고 알림 보내기');
    if (btns(DIALOG).length) await act(async () => btns(DIALOG).filter((b) => /저장|보내/.test(b.textContent || ''))[0].click());
    await until(has('저장을 마쳤습니다'), '결과');
    await wait(400);
    // 전에는 확인창이 그려지지 않아 누른 뒤 단추가 모두 멈춰 있었다
    const x = (): HTMLButtonElement => btns().filter((b) => /고아람.*미제출 표시 취소/.test(b.getAttribute('aria-label') || ''))[0];
    await act(async () => x().click());
    await until(() => btns(DIALOG).length > 0, '확인창');
    await act(async () => btns(DIALOG).filter((b) => /^(취소|닫기)$/.test((b.textContent || '').trim()))[0].click());
    await until(() => !!x() && !x().disabled, '단추가 다시 열림');
    await wait(400);
    // 새로 낸 학생을 보내는 중
    f.subs[1] = { id: '10102', status: 'submitted', at: `${Y}-12-20T01:00:00Z`, files: ['늦은 보고서.docx'] };
    await click('내가 올린 기록');
    await click('새로 낸 것 확인');
    await until(has('새로 낸 학생 1명'), '새로 낸 학생');
    let go: () => void = () => undefined;
    hold.on = new Promise<void>((resolve) => (go = resolve));
    await click('이 1명만 담임 1명께 보내기');
    await click('보고서 올리기', '[role=tab]');
    expect(text()).toContain('저장하거나 보내는 중입니다');
    await act(async () => btns(DIALOG).filter((b) => (b.textContent || '').trim() === '확인')[0].click());
    await wait(400);
    go();
    await until(has('1명의 보고서를 보냈습니다'), '더 보내기');
    await click('보고서 올리기', '[role=tab]');
    expect(btns('[role=tab][aria-selected=true]')[0].textContent).toContain('보고서 올리기');
  });

  it('명단에 없는 학생이 낸 파일은 이름과 함께 보이고, 반을 고르면 보낸다', async () => {
    const f = new Fake();
    f.subs = [{ id: '99999', status: 'submitted', at, files: ['보고서.docx'] }];
    await open(f);
    await click('팀즈 과제에서 가져오기', '[role=radio]');
    await until(has('빛의 이중성 탐구'), '과제');
    await click('빛의 이중성 탐구', '[role=radio]');
    await click('낸 보고서 가져오기');
    await until(has('학생 명단에 없는 구성원 1명'), '확인');
    expect(text()).toContain('최시험(파일 1개)');
    expect(text()).toContain('반 미지정');
    expect(text()).toContain('보고서_최시험.docx');
    // 반을 고르지 않으면 보낼 수 없다
    expect(btns().filter((b) => (b.textContent || '').indexOf('저장하고 알림 보내기') >= 0)[0].disabled).toBe(true);
    const box = (Array.prototype.slice.call(document.body.querySelectorAll('[role=combobox]')) as HTMLElement[]).filter((x) => (x.textContent || '').indexOf('반 미지정') >= 0 || (x.textContent || '').indexOf('반 고르기') >= 0)[0];
    await act(async () => box.click());
    await wait();
    await click('1학년 2반', '[role=option]');
    await click('저장하고 알림 보내기');
    if (btns(DIALOG).length) await act(async () => btns(DIALOG).filter((b) => /저장|보내/.test(b.textContent || ''))[0].click());
    await until(() => f.chats.length === 1 && f.uploads.length === 1, '저장·알림');
    expect(f.uploads[0].path).toContain('102');
    expect(f.uploads[0].path.split('/').pop()).toBe('보고서_최시험.docx');
    expect(f.chats[0].to).toBe('t2@school.kr');
  });

  it('권한이 없으면 까닭과 관리자에게 보낼 글을 보인다', async () => {
    const f = new Fake();
    f.forbidden = true;
    await open(f);
    await click('팀즈 과제에서 가져오기', '[role=radio]');
    await until(has('EduAssignments.ReadBasic'), '권한 안내');
    expect(text()).toContain('관리자에게 보낼 글 복사');
  });

  const answers = async (rows: [string, string][]): Promise<ArrayBuffer> => {
    const E = await loadExcelJS();
    const wb = new E.Workbook();
    const ws = wb.addWorksheet('Sheet1');
    ws.addRow(['ID', '시작 시간', '완료 시간', '전자 메일', '이름', '총점', '빛은 무엇인가요?', '포인트 - 빛은 무엇인가요?']);
    rows.forEach(([id, t], i) => ws.addRow([i + 1, t, t, NAMES[id] ? mail(id) : 'test@school.kr', NAMES[id] || '최시험', 5, `${NAMES[id]}의 답`, 5]));
    return (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer;
  };

  it('퀴즈: 엑셀을 골라 과제를 받은 학생만 세고, 덜 채워진 엑셀은 알린 뒤 다시 읽는다', async () => {
    const f = new Fake();
    // 라온별(10203)은 과제를 받지 않은 학생
    f.subs = [
      { id: '10101', status: 'submitted', at },
      { id: '10102', status: 'submitted', at },
      { id: '10103', status: 'working' },
      { id: '10201', status: 'submitted', at }
    ];
    const early = await answers([['10101', `${Y}-12-17 10:00`], ['10201', `${Y}-12-17 11:30`]]);
    const full = await answers([['10101', `${Y}-12-17 10:00`], ['10201', `${Y}-12-17 11:30`], ['10102', `${Y}-12-17 12:00`]]);
    f.fill(early);
    await open(f);
    await click('팀즈 과제에서 가져오기', '[role=radio]');
    await until(has('빛의 이중성 탐구'), '과제');
    await click('빛의 이중성 탐구', '[role=radio]');
    await click('퀴즈로 답한 과제', '[role=radio]');
    await click('답이 모인 엑셀 고르기');
    await until(has('빛의 이중성 탐구.xlsx'), '엑셀 목록');
    await click('빛의 이중성 탐구.xlsx');
    await until(has('엑셀에 모인 답'), '엑셀 읽기');
    expect(text()).toContain(`마지막 답 ${Y}-12-17 11:30`);
    expect(text()).toContain('1명은 팀즈에 냈는데 엑셀에 답이 없습니다: 10102 고아람');
    expect(text()).not.toContain('라온별');
    // 엑셀을 열어 새 답이 채워진 뒤
    f.fill(full);
    await click('다시 읽기');
    await until(has('답이 모두 엑셀에 있습니다'), '다시 읽기');
    await click('2개 반 저장하고 보내기');
    await until(() => btns(DIALOG).length > 0, '확인 창');
    expect(text()).toContain('엑셀에 모인 답 3건');
    await act(async () => btns(DIALOG).filter((b) => (b.textContent || '').trim() === '저장하고 보내기')[0].click());
    await until(() => f.chats.length === 2, '채팅');
    expect(f.uploads.map((u) => u.path.split('/').pop())).toEqual(['빛의 이중성 탐구_101 (1학년 통합과학).xlsx', '빛의 이중성 탐구_102 (1학년 통합과학).xlsx']);
    expect(f.chats[0].html).toContain('과제를 받은 학생 3명');
    expect(f.chats[0].html).toContain('남다솜');
    expect(f.chats[1].html).toContain('학생 모두 응답했습니다');
  });

  it('퀴즈: Forms 링크는 선생님용 응답 화면으로, 내려받은 엑셀을 올려 명단에 없는 답도 반을 골라 보낸다', async () => {
    const f = new Fake();
    const ID = 'WeDUCnPp8UG0-ABC_defghijklmnopqrstuv';
    f.resources = [{ id: 'r', resource: { displayName: '빛의 이중성 탐구', webUrl: `https://forms.office.com/Pages/ResponsePage.aspx?id=${ID}` } }];
    f.subs = [{ id: '99999', status: 'submitted', at }];
    await open(f);
    await click('팀즈 과제에서 가져오기', '[role=radio]');
    await until(has('빛의 이중성 탐구'), '과제');
    await click('빛의 이중성 탐구', '[role=radio]');
    // 과제에 퀴즈가 붙어 있으면 '퀴즈로 답한 과제'가 미리 골라진다
    await until(has('답이 모인 엑셀 고르기'), '퀴즈로 미리 고름');
    await click('답이 모인 엑셀 고르기');
    await until(has('이 퀴즈의 응답 열기'), 'Forms 링크');
    const a = Array.prototype.slice.call(document.querySelectorAll('a')).filter((x: HTMLAnchorElement) => /이 퀴즈의 응답/.test(x.textContent || ''))[0] as HTMLAnchorElement;
    expect(a.href).toBe(`https://forms.cloud.microsoft/Pages/DesignPageV2.aspx?subpage=design&id=${ID}&analysis=true`);
    expect(a.target).toBe('_blank');
    // 내려받은 엑셀을 끌어 놓기
    const buf = await answers([['99999', `${Y}-12-17 10:00`]]);
    const drop = btns('[role=button]').filter((x) => /끌어 놓으세요/.test(x.textContent || ''))[0];
    const e = new Event('drop', { bubbles: true, cancelable: true });
    Object.defineProperty(e, 'dataTransfer', { value: { files: [{ name: '빛의 이중성 탐구(1-1).xlsx', arrayBuffer: async () => buf }] } });
    await act(async () => {
      drop.dispatchEvent(e);
    });
    await until(has('학생 명단에 없는 답 1건'), '명단에 없는 답');
    expect(text()).toContain('냈지만 학생 명단에 없는 구성원 1명');
    expect(text()).not.toContain('답이 모두 엑셀에 있습니다');
    const box = document.querySelector('[aria-label$="답을 보낼 반"]') as HTMLElement;
    await act(async () => box.click());
    await click('1학년 2반 (담이)', '[role=option]');
    await until(has('명단에 없는 답 1건 '.trim()), '반');
    await click('1개 반 저장하고 보내기');
    await until(() => btns(DIALOG).length > 0, '확인 창');
    await act(async () => btns(DIALOG).filter((b) => (b.textContent || '').trim() === '저장하고 보내기')[0].click());
    await until(() => f.chats.length === 1, '채팅');
    expect(f.uploads.map((u) => u.path.split('/').pop())).toEqual(['빛의 이중성 탐구_102 (1학년 통합과학).xlsx']);
    expect(f.chats[0].to).toBe('t2@school.kr');
    expect(f.chats[0].html).toContain('학생 명단에 없는 답 1건');
    expect(f.chats[0].html).not.toContain('모두 응답했습니다');
  });
});
