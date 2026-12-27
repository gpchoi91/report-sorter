/**
 * @jest-environment jsdom
 */
/**
 * 화면 점검(UIX, 2026-12-26): 표의 짧은 말이 꺾이지 않게 · 긴 표의 쪽 번호 · 적던 내용·보내는 중에 묻기 · 아침 채팅 안내 글 · 어두운 화면 글씨.
 * 이름·계정은 지어낸 값, 학교 시스템에는 닿지 않는다.
 */
import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { PagedRows, pageFirst } from './Pager';
import { Sheet, useSheetClose } from './Sheet';
import { PollSheet } from './PollSheet';
import { StatusTab } from './LookupOverview';
import { RemindLog } from './RemindLog';
import { askStay, stayWhy } from './useLeaveGuard';
import { useLeaveWarning } from './useLeaveWarning';
import { ICourse, ITTStudent, ITimetable } from '../services/timetable';
import { toLogRow } from '../services/remindLog';
import { IDigestDay, digestHtml } from '../services/todayDigest';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const read = (rel: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter', rel), 'utf8');
const scss = read('components/ReportSorter.module.scss');

let root: Root | undefined;
let host: HTMLElement;
const flush = async (): Promise<void> => {
  for (let i = 0; i < 8; i++) {
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 0));
    });
  }
};
const show = async (el: React.ReactElement): Promise<void> => {
  await act(async () => root!.render(el));
  await flush();
};
beforeEach(() => {
  (globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
  host = document.createElement('div');
  document.body.appendChild(host);
  root = createRoot(host);
});
afterEach(() => {
  act(() => root!.unmount());
  document.body.innerHTML = '';
});
const list = (sel: string, from: ParentNode = document.body): HTMLElement[] => Array.prototype.slice.call(from.querySelectorAll(sel));
const press = async (el: HTMLElement | undefined): Promise<void> => {
  if (!el) throw new Error('누를 것이 없음');
  await act(async () => el.click());
  await flush();
};
const button = (text: string): HTMLElement | undefined => list('button').filter((b) => (b.textContent || '').trim() === text)[0];
const page = (n: number): HTMLElement | undefined => list(`nav button[aria-label="${n}쪽"]`)[0];
const type = async (el: HTMLInputElement, v: string): Promise<void> => {
  await act(async () => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(el, v);
    el.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await flush();
};
const outside = async (): Promise<void> => {
  const back = list('[role="dialog"]').filter((d) => d.getAttribute('aria-modal') === 'true' && !!d.parentElement && host.contains(d))[0].parentElement!;
  await act(async () => {
    back.dispatchEvent(new MouseEvent('mousedown', { bubbles: true }));
  });
  await flush();
};
const esc = async (): Promise<void> => {
  await act(async () => {
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
  });
  await flush();
};

/** 확인창이 닫히는 움직임까지 기다린다 */
const gone = async (): Promise<void> => {
  for (let i = 0; i < 40 && document.querySelector('.ms-Dialog-main'); i++) {
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 50));
    });
  }
};

describe('UIX-1 표의 짧은 말이 글자 단위로 꺾이지 않게', () => {
  it('표 칸은 낱말 단위로만 줄을 바꾼다(.app의 anywhere를 물려받지 않음). 흐린 글씨 칸도', () => {
    expect(scss).toContain(':where(.table th, .table td) { overflow-wrap: break-word; }');
    expect(scss).toContain('.table td.muted, .table td.mcWrap { overflow-wrap: break-word; }');
    // .table의 줄 규칙이 뒤에서 다시 anywhere로 덮지 않는다
    expect(scss).not.toMatch(/\n\.table (th|td)[^{]*\{[^}]*overflow-wrap: anywhere/);
  });
  it('긴 계정 칸은 폭을 지키고, 주간계획 설정 표는 옆으로 밀리는 틀 안에 있다', () => {
    const v = read('components/LookupView.tsx');
    expect(v).toContain("const MAIL_CELL: React.CSSProperties = { minWidth: 150, overflowWrap: 'anywhere' };");
    expect(v.split('style={MAIL_CELL}')).toHaveLength(3);
    expect(read('components/WeeklyPlanView.tsx')).toMatch(/<div className=\{styles\.tableWrap\}>\s*<table className=\{styles\.wpSetTable\}>/);
    // 꺾어도 되는 칸(anywhere·break-all)은 폭을 함께 준다: 옆 칸이 넓어지며 한 글자로 눌리지 않게
    for (const f of ['AdminAccounts', 'AdminGraduates', 'AdminNewYear', 'AdminNoStudentTeams'])
      (read(`components/${f}.tsx`).match(/<td style=\{\{[^}]*(anywhere|break-all)[^}]*\}\}>/g) || []).forEach((t) => expect(t).toContain('minWidth'));
  });
});

describe('R2E 휴대폰·태블릿에서 화면 전체가 옆으로 밀리지 않게', () => {
  it('두 칸 화면(.chatSplit)의 칸은 안에 든 표만큼 늘어나지 않는다', () => {
    const at = scss.indexOf('\n.chatSplit {');
    const rule = scss.slice(at, scss.indexOf('\n}', at));
    expect(rule).toContain('grid-template-columns: minmax(280px, 400px) minmax(0, 1fr);');
    expect(rule).toContain('@media (max-width: 760px) { grid-template-columns: minmax(0, 1fr); }');
  });
  it("봉사활동 '나이스 칸'은 태블릿 세로(920px 이하)부터 한 칸", () => {
    expect(scss).toContain('@media (max-width: 920px) { .volNeis { grid-template-columns: minmax(0, 1fr); } }');
    // 세 칸 규칙보다 뒤에 있어야 이긴다
    expect(scss.indexOf('@media (max-width: 920px) { .volNeis')).toBeGreaterThan(scss.indexOf('\n.volNeis {'));
  });
  it('확인서 단추는 파일 이름이 길면 줄을 바꾼다', () => {
    expect(read('components/MyClassVolunteer.tsx')).toMatch(/className=\{styles\.pillBtn\} style=\{\{ whiteSpace: 'normal', flex: '0 1 auto', minWidth: 0, overflowWrap: 'anywhere' \}\}>\s*📎 확인서/);
  });
});

describe('UIX-2·3·10 긴 표의 쪽 번호', () => {
  const nums = Array.from({ length: 45 }).map((_, i) => i + 1);
  const table = (rows: number[], reset?: string, picked?: (n: number) => boolean): React.ReactElement => (
    <PagedRows rows={rows} label="쪽" reset={reset} picked={picked}>
      {(now) => <ul>{now.map((n) => <li key={n}>{n}</li>)}</ul>}
    </PagedRows>
  );
  const items = (): string[] => list('li', host).map((l) => l.textContent || '');
  it('스무 줄씩, 거르기가 바뀌면 1쪽으로, 줄이 줄면 마지막 쪽으로', async () => {
    await show(table(nums, 'a'));
    expect(items()).toHaveLength(20);
    await press(page(3));
    expect(items()).toEqual(['41', '42', '43', '44', '45']);
    // 3쪽의 줄이 모두 빠지면 2쪽, 번호 표시도 2쪽
    await show(table(nums.slice(0, 40), 'a'));
    expect(items()[0]).toBe('21');
    expect(list('nav [aria-current="page"]').map((b) => b.textContent)).toEqual(['2']);
    await show(table(nums, 'b'));
    expect(items()[0]).toBe('1');
    await show(table(nums.slice(0, 20), 'b'));
    expect(host.querySelector('nav')).toBeNull();
  });
  it('고르기 체크가 있는 표는 안 보이는 쪽에 고른 수를 알린다', async () => {
    await show(table(nums, 'a', (n) => n > 18));
    expect(host.textContent).toContain('다른 쪽에 고른 것이 25개 더 있습니다.');
    await show(table(nums, 'a', (n) => n < 5));
    expect(host.textContent).not.toContain('다른 쪽에 고른');
  });
  it('여러 쪽이면 꼭 봐야 할 줄을 앞쪽으로, 한 쪽이면 차례 그대로', () => {
    expect(pageFirst(nums, (n) => n === 40).slice(0, 3)).toEqual([40, 1, 2]);
    expect(pageFirst(nums, (n) => n === 40)).toHaveLength(45);
    expect(pageFirst([1, 2, 3], (n) => n === 3)).toEqual([1, 2, 3]);
  });
  it('학기 중 다시 올리기의 학생 표 네 개는 모두 쪽을 나눈다(저장 단추가 멀리 밀리지 않게)', () => {
    const s = read('components/AdminMidYear.tsx');
    for (const l of ['학생 정보', '수강', '학생 동아리', '센스쿨 계정']) expect(s.split('\n').some((x) => x.indexOf('<PagedRows rows={pageFirst(') >= 0 && x.indexOf(`label="${l} 쪽 번호">`) > 0)).toBe(true);
    expect(s).not.toMatch(/\b(sen\.plan|enroll\.m|clubs)\.changes\.map\(/);
  });

  it('분반 현황: 스무 줄씩 보이고, 반별 학생 수 칸은 폭을 지키며 꼬리표 사이에서 줄이 바뀐다', async () => {
    const st = (cls: number, n: number): ITTStudent => ({ id: `2${cls < 10 ? '0' : ''}${cls}0${n}`, grade: 2, cls, num: n, name: '가상', courses: [] });
    const courses: ICourse[] = nums.map((n) => ({ key: `k${n}`, grade: 2, block: 'A', section: n, subject: `과목${n}`, short: '', teacher: '가상ㄱ', room: '2-3', course: '', remark: '', students: [st(3, 1), st(12, 2)] }));
    const tt: ITimetable = { courses, students: [], byId: {}, unmatchedRows: 0, emptyRows: 0, warnings: [] };
    await show(<StatusTab tt={tt} grade={2} setGrade={() => undefined} openCourse={() => undefined} openClass={() => undefined} />);
    expect(list('tbody tr', host)).toHaveLength(20);
    const th = list('th', host).filter((x) => x.textContent === '반별 학생 수')[0];
    expect(th.style.minWidth).toBe('260px');
    expect(list('tbody tr', host)[0].lastElementChild!.textContent).toBe('3반 1 12반 1 ');
    await press(page(3));
    expect(list('tbody tr', host)).toHaveLength(5);
  });

  it('예약 확인: 모두 고르기는 모든 쪽의 줄을 고르고 다른 쪽에 고른 수를 보인다', async () => {
    const rows = nums.map((n) => toLogRow({ id: String(n), fields: { NotifyDate: '2026-12-15', NotifyTime: '18:00', ToEmail: `t${n}@x`, Message: '안내', Title: `연수|t|t${n}@x`, Sent: false } }));
    const store = { rowsOn: async () => rows, remove: jest.fn(), resend: jest.fn() };
    await show(
      <RemindLog
        {...({ graph: {}, config: {}, what: '예약', feature: 'training', match: () => true, initialDate: '2026-12-15', canEdit: true, store, now: () => new Date(2026, 11, 15, 9, 0) } as unknown as React.ComponentProps<typeof RemindLog>)}
      />
    );
    expect(list('tbody tr', host)).toHaveLength(20);
    await press(host.querySelector('input[aria-label="이 분류의 줄 모두 고르기(모든 쪽)"]') as HTMLElement);
    expect(button('고른 45건 취소')).toBeDefined();
    expect(host.textContent).toContain('다른 쪽에 고른 것이 25개 더 있습니다.');
    // 쪽을 넘겨도 고른 것이 남는다
    await press(page(2));
    expect(button('고른 45건 취소')).toBeDefined();
    expect(list('tbody input[type="checkbox"]', host).every((c) => (c as HTMLInputElement).checked)).toBe(true);
  });
});

describe('UIX-5 글을 적다가 창 바깥·Esc를 눌러도 묻지 않고 사라지지 않게', () => {
  function Memo(p: { onClose: () => void }): React.ReactElement {
    const [t, setT] = React.useState('');
    const [close, closeEl] = useSheetClose(!!t.trim(), p.onClose);
    return (
      <Sheet title="기록" onClose={close}>
        <input aria-label="글" value={t} onChange={(e) => setT(e.target.value)} />
        {closeEl}
      </Sheet>
    );
  }
  it('적은 글이 없으면 바로 닫히고, 있으면 묻는다. 계속 적기면 글이 그대로', async () => {
    const onClose = jest.fn();
    await show(<Memo onClose={onClose} />);
    await outside();
    expect(onClose).toHaveBeenCalledTimes(1);
    await type(host.querySelector('input') as HTMLInputElement, '길게 적은 글');
    await outside();
    expect(onClose).toHaveBeenCalledTimes(1);
    expect(document.body.textContent).toContain('적던 내용이 있습니다. 저장하지 않고 닫을까요?');
    await press(button('계속 적기'));
    await gone();
    expect(onClose).toHaveBeenCalledTimes(1);
    expect((host.querySelector('input') as HTMLInputElement).value).toBe('길게 적은 글');
    await esc();
    await press(button('저장하지 않고 닫기'));
    expect(onClose).toHaveBeenCalledTimes(2);
  });
  it('투표 만들기: 질문을 적었으면 창 바깥·취소에서 묻는다', async () => {
    const onClose = jest.fn();
    const props = { graph: {}, data: { me: { id: 'u1', displayName: '가상ㄱ', mail: 'a@x' } }, targets: [{ id: 'u2', name: '가상ㄴ', email: 'b@x' }], deliver: jest.fn(), onClose } as unknown as React.ComponentProps<typeof PollSheet>;
    await show(<PollSheet {...props} />);
    await type(host.querySelector('input[placeholder^="예: 다음 협의회"]') as HTMLInputElement, '언제가 좋을까요');
    await outside();
    expect(onClose).not.toHaveBeenCalled();
    await press(button('계속 적기'));
    await gone();
    await press(button('취소'));
    expect(onClose).not.toHaveBeenCalled();
    await press(button('저장하지 않고 닫기'));
    expect(onClose).toHaveBeenCalledTimes(1);
  });
  it('글을 적는 창은 모두 이 닫기를 쓴다', () => {
    const uses = (f: string): number => read(`components/${f}.tsx`).split('useSheetClose(').length - 1;
    // 우리 반: 상담 기록·학생 정보 고치기·학생 넣기
    expect(uses('MyClassView')).toBe(3);
    for (const f of ['MyClassVolunteer', 'TrainingEditor', 'MeetingSheet', 'PollSheet', 'TrainingManage']) expect(uses(f)).toBe(1);
    expect(read('components/MyClassView.tsx')).not.toMatch(/<Sheet[^>]*onClose=\{props\.onClose\}/);
  });
});

describe('UIX-4·6 적던 내용·보내는 중에 화면을 옮길 때', () => {
  function Sending(p: { on: boolean }): React.ReactElement {
    useLeaveWarning(p.on);
    return <i />;
  }
  it('여러 분께 보내는 동안은 화면을 옮기지 못하고, 끝나면 옮길 수 있다', async () => {
    const ask = jest.fn(async () => true);
    await show(<Sending on />);
    expect(stayWhy()).toBe('busy');
    expect(await askStay(ask)).toBe(false);
    expect((ask.mock.calls as unknown as string[][])[0][0]).toContain('보내는 중입니다');
    await show(<Sending on={false} />);
    expect(stayWhy()).toBeUndefined();
    expect(await askStay(ask)).toBe(true);
    expect(ask).toHaveBeenCalledTimes(1);
  });
  it('보내기·비밀번호 바꾸기 화면이 모두 문을 걸고, 결과가 사라지는 탭 바꾸기도 묻는다', () => {
    // 문은 useLeaveGuard(창 닫기까지 함께)나 useStayGate로 건다. 탭 줄(FeaturePivot)이 스스로 묻고 확인창도 그린다(동작은 leaveGates 시험)
    for (const f of ['SendChatView', 'UploadView', 'MyClassView', 'MyClassPassword', 'LookupPassword', 'ClassChangeView'])
      expect(read(`components/${f}.tsx`)).toMatch(/\b(useStayGate\('[A-Za-z]+', .*\? 'busy' : .*undefined\);|useLeaveGuard\([^\n]+, '[A-Za-z]+'\);)/);
    expect(read('components/Guide.tsx')).toMatch(/else if \(k\) stay\(\(\) => p\.onSelect\(k\)\);[^]*\{stayEl\}/);
    // 보고서 올리기 탭·여러 선생님께 보내기는 오가도 결과가 남아(teamsWorkUi 시험) 그 문만 빼고 묻는다
    expect(read('components/UploadView.tsx')).toContain("const UP_KEEPS = ['upload'];");
    expect(read('components/SendChatView.tsx')).toContain("const KEEPS = ['chatBulk'];");
    for (const f of ['UploadView', 'SendChatView', 'LookupView']) expect(read(`components/${f}.tsx`)).toContain('<FeaturePivot');
  });
  it("'← 부서 이름'도 '처음 화면'과 같은 물음을 거친다", () => {
    const s = read('components/ReportSorter.tsx');
    expect(s).toContain('onClick={() => goDept(backDept)}');
    expect(s).toMatch(/const goDept = async[^]*?if \(await leaveOk\(\)\) choose\(`dept:\$\{id\}` as Role\);/);
    expect(s).toMatch(/const goHome = async[^]*?if \(await leaveOk\(\)\) choose\(undefined\);/);
    // 적던 내용은 주간 계획·부서 관리를 빼고(위에서 물음), 보내는 중은 모든 문을 먼저 본다
    expect(s).toMatch(/const leaveOk = async[^]*?if \(stuck && !\(await askStay\(askLeave\)\)\) return false;[^]*?return stuck \|\| askStay\(askLeave, undefined, \['weekly', 'dept'\]\);/);
  });
});

describe('UIX-7·8 안내 글과 어두운 화면', () => {
  it('아침 채팅 끝 안내는 있는 곳(내 설정)을 알린다', () => {
    const html = digestHtml('2026-12-15', [], {} as IDigestDay);
    expect(html).toContain('처음 화면 ‘⚙️ 내 설정’의 ‘오늘 한눈에 아침 채팅’에서 바꿔 주세요.');
    const rs = read('components/ReportSorter.tsx');
    expect(rs).toContain('⚙️ 내 설정');
    expect(rs).toContain('💬 오늘 한눈에 아침 채팅</h4>');
  });
  it('글씨 색은 어두운 화면 값이 있는 변수로', () => {
    for (const c of ['.txDirty', '.ceImpTag', '.dmMenuDanger', '.dutyOffRow td:first-child']) {
      const at = scss.indexOf(`\n${c} {`);
      expect(at).toBeGreaterThan(0);
      expect(scss.slice(at, scss.indexOf('}', at))).toMatch(/color: var\(--rs-(bad|warn)\)/);
    }
    expect(scss).toMatch(/\.ceImp \{[^}]*color: var\(--rs-bad\);/);
    for (const f of ['AdminStudentAccounts', 'M365Create', 'M365GroupDelete']) expect(read(`components/${f}.tsx`)).not.toMatch(/#a4262c|#605e5c/);
  });
});
