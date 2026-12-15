/**
 * @jest-environment jsdom
 */
/**
 * 12회차 g3 시험: 팀즈 탭 안 바깥 링크(R12C-3·R12U-3·R12F-6). 가짜 openLink·가짜 창만 쓴다(실제 Teams·Graph 요청 없음).
 *  1 소스 검사: src·web에 남은 target="_blank"·'_blank'·window.open( 은 허용 목록(파일별 개수)뿐
 *  2 먼저 창 열고 나중에 주소(beginOpen): Teams 안은 빈 창 없이 주소가 나온 뒤 Teams에게, 밖은 지금처럼 빈 창을 먼저
 *  3 문서 클릭 위임(ExternalLinkCatcher): 채팅·주간 계획 본문(HTML) 속 링크, mailto·다운로드·이미 처리한 누름은 그대로
 *  4 바꾼 화면 몇 곳: 지도 당번 엑셀 열기, 연수 링크, 저장한 메시지 'Teams', Fluent 모양 링크
 */
import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { ExternalFluentLink, ExternalLink, ExternalLinkCatcher, useExternalOpener } from './ExternalLink';
import { DutyOpenLink } from './DutyFiles';
import { TrainingLinks } from './TrainingView';
import { SavedList } from './ChatMsgMenu';
import { safeChatHtml } from './safeHtml';
import { OPEN_FAILED_TITLE, beginOpen, linkToCatch, setHostLinkOpener } from '../services/externalLink';
import { IDutyKind } from '../services/dutyBase';
import { ISavedMsg } from '../services/directChat';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const ROOT = path.join(__dirname, '../../../..');
const SRC = path.join(ROOT, 'src/webparts/reportSorter');

let root: Root | undefined;
let host: HTMLElement;
const mount = async (el: React.ReactElement): Promise<void> => {
  (globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
  host = document.createElement('div');
  document.body.appendChild(host);
  root = createRoot(host);
  await act(async () => {
    root!.render(el);
  });
};
const flush = async (): Promise<void> => {
  for (let i = 0; i < 4; i++)
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 0));
    });
};
const click = async (el: Element): Promise<MouseEvent> => {
  const ev = new MouseEvent('click', { bubbles: true, cancelable: true, button: 0 });
  await act(async () => {
    el.dispatchEvent(ev);
  });
  await flush();
  return ev;
};
/** 가짜 Teams openLink(받은 주소를 모음) */
const fakeTeams = (): string[] => {
  const seen: string[] = [];
  setHostLinkOpener(async (u) => {
    seen.push(u);
  });
  return seen;
};
afterEach(() => {
  act(() => {
    if (root) root.unmount();
  });
  root = undefined;
  document.body.innerHTML = '';
  setHostLinkOpener(undefined);
  jest.restoreAllMocks();
});

const FILE = 'https://school.example/sites/t/Shared%20Documents/a.xlsx';

// ---------------------------------------------------------------- 1

describe('1 남은 새 창 링크·window.open은 허용 목록뿐', () => {
  /** 파일(저장소 기준 경로) → 남아도 되는 줄 수와 까닭 */
  const ALLOWED: { [file: string]: number } = {
    // openExternal의 window.open 대체, beginOpen의 Teams 밖 빈 창, linkToCatch의 target 비교
    'src/webparts/reportSorter/services/externalLink.ts': 3,
    // ExternalLink·ExternalButton·ExternalFluentLink: Teams 밖에서는 보통 새 탭 링크
    'src/webparts/reportSorter/components/ExternalLink.tsx': 3,
    // 채팅·주간 계획 본문 HTML(문자열)의 링크: Teams 안은 ExternalLinkCatcher가 문서 클릭 위임으로 연다
    'src/webparts/reportSorter/components/safeHtml.ts': 2,
    'src/webparts/reportSorter/components/wpHtml.ts': 1,
    // 문서 파일(5번 개발자 담당). Teams 안은 ExternalLinkCatcher가 연다
    'src/webparts/reportSorter/components/AdminGuide.tsx': 2
  };
  const PAT = /target=["']_blank|["']_blank["']|window\.open\(/;
  const walk = (dir: string, out: string[]): string[] => {
    for (const n of fs.readdirSync(dir)) {
      const p = path.join(dir, n);
      if (fs.statSync(p).isDirectory()) walk(p, out);
      else if (/\.tsx?$/.test(n) && !/\.test\.tsx?$/.test(n)) out.push(p);
    }
    return out;
  };
  const isComment = (line: string): boolean => /^\s*(\*|\/\/|\/\*|\{\/\*)/.test(line);

  it('파일별 개수가 허용 목록과 같다(새로 생기면 ExternalLink·ExternalButton·useExternalOpener로)', () => {
    const found: { [file: string]: number } = {};
    for (const f of walk(path.join(ROOT, 'src'), []).concat(walk(path.join(ROOT, 'web'), []))) {
      const rel = path.relative(ROOT, f).split(path.sep).join('/');
      const n = fs
        .readFileSync(f, 'utf8')
        .split('\n')
        .filter((l) => !isComment(l) && PAT.test(l)).length;
      if (n) found[rel] = n;
    }
    expect(found).toEqual(ALLOWED);
  });

  it('먼저 창을 여는 네 곳과 저장한 메시지 열기는 useExternalOpener를 쓴다', () => {
    const wp = fs.readFileSync(path.join(SRC, 'components/WeeklyPlanView.tsx'), 'utf8');
    expect(wp.split('opener.begin()').length - 1).toBe(2);
    for (const f of ['components/TrainingManage.tsx', 'components/TrainingView.tsx'])
      expect(fs.readFileSync(path.join(SRC, f), 'utf8')).toContain('const w = opener.begin();');
    expect(fs.readFileSync(path.join(SRC, 'components/DirectChatView.tsx'), 'utf8')).toContain('opener.open(messageLink(x.chatId, x.msgId));');
  });

  it('웹 앱 맨 위에 문서 클릭 위임을 한 번 그린다', () => {
    const main = fs.readFileSync(path.join(ROOT, 'web/main.tsx'), 'utf8');
    expect(main.split('<ExternalLinkCatcher />').length - 1).toBe(1);
    expect(main).toContain('<ExternalButton text="브라우저에서 열기" href={WEB_URL} />');
  });
});

// ---------------------------------------------------------------- 2

describe('2 주소를 찾은 뒤 열기(beginOpen)', () => {
  it('Teams 안: 누를 때 빈 창을 열지 않고, 주소가 나오면 Teams에게', async () => {
    const seen = fakeTeams();
    const win = { open: jest.fn() };
    const p = beginOpen(win);
    expect(win.open).not.toHaveBeenCalled();
    expect(await p.go(FILE)).toBe('host');
    expect(seen).toEqual([FILE]);
    expect(win.open).not.toHaveBeenCalled();
    p.cancel(); // 아무 일 없음
  });

  it('웹 Teams(브라우저): 팝업 차단을 피하려고 지금처럼 누른 그때 빈 창을 먼저 연다', async () => {
    const seen: string[] = [];
    setHostLinkOpener(
      async (u) => {
        seen.push(u);
      },
      { inBrowser: true }
    );
    const tab = { opener: {} as unknown, location: { href: '' }, close: jest.fn() };
    const win = { open: jest.fn(() => tab as unknown as Window) };
    const p = beginOpen(win);
    expect(win.open).toHaveBeenCalledWith('', '_blank');
    expect(await p.go(FILE)).toBe('window');
    expect(tab.location.href).toBe(FILE);
    expect(seen).toEqual([]);
    // 빈 창이 막혔으면 Teams에게(openLink)
    expect(await beginOpen({ open: () => null }).go(FILE)).toBe('host');
    expect(seen).toEqual([FILE]);
    // 함수를 빼면 브라우저 표시도 함께 지워진다
    setHostLinkOpener(async () => undefined);
    const win2 = { open: jest.fn() };
    beginOpen(win2);
    expect(win2.open).not.toHaveBeenCalled();
  });

  it('Teams 안: https가 아니면 열지 않는다', async () => {
    const seen = fakeTeams();
    const win = { open: jest.fn() };
    expect(await beginOpen(win).go('http://school.example/a')).toBe('failed');
    expect(seen).toEqual([]);
    expect(win.open).not.toHaveBeenCalled();
  });

  it('Teams 밖: 지금처럼 누른 그때 빈 창을 열고, 주소가 나오면 그 창으로(opener 끊음)', async () => {
    const tab = { opener: {} as unknown, location: { href: '' }, close: jest.fn() };
    const win = { open: jest.fn(() => tab as unknown as Window) };
    const p = beginOpen(win);
    expect(win.open).toHaveBeenCalledWith('', '_blank');
    expect(await p.go(FILE)).toBe('window');
    expect(tab.location.href).toBe(FILE);
    expect(tab.opener).toBeNull();
    expect(win.open).toHaveBeenCalledTimes(1);
  });

  it('Teams 밖: 열 것이 없거나 https가 아니면 미리 연 창을 닫는다', async () => {
    const tab = { opener: {}, location: { href: '' }, close: jest.fn() };
    const win = { open: jest.fn(() => tab as unknown as Window) };
    beginOpen(win).cancel();
    expect(tab.close).toHaveBeenCalledTimes(1);
    expect(await beginOpen(win).go(['javascript', 'alert(1)'].join(':'))).toBe('failed');
    expect(tab.close).toHaveBeenCalledTimes(2);
    expect(tab.location.href).toBe('');
  });

  it('Teams 밖: 빈 창이 막혔으면 주소로 한 번 더 열어 보고, 그래도 막히면 failed', async () => {
    const tab = { opener: {}, location: { href: '' } };
    const open = jest.fn((u?: string) => (u ? (tab as unknown as Window) : null));
    expect(await beginOpen({ open }).go(FILE)).toBe('window');
    expect(open.mock.calls).toEqual([['', '_blank'], [FILE, '_blank']]);
    expect(await beginOpen({ open: () => null }).go(FILE)).toBe('failed');
  });

  function Opener(p: { url: string }): React.ReactElement {
    const o = useExternalOpener();
    return (
      <>
        <button type="button" id="later" onClick={() => {
            const w = o.begin();
            Promise.resolve()
              .then(() => w.go(p.url))
              .catch(() => undefined);
          }}>
          later
        </button>
        <button type="button" id="now" onClick={() => o.open(p.url)}>
          now
        </button>
        {o.dialog}
      </>
    );
  }

  it('useExternalOpener: Teams 안은 주소가 나온 뒤 Teams에게(빈 창 없음)', async () => {
    const seen = fakeTeams();
    const open = jest.spyOn(window, 'open');
    await mount(<Opener url={FILE} />);
    await click(host.querySelector('#later')!);
    await click(host.querySelector('#now')!);
    expect(seen).toEqual([FILE, FILE]);
    expect(open).not.toHaveBeenCalled();
    expect(document.body.textContent).not.toContain(OPEN_FAILED_TITLE);
  });

  it('useExternalOpener: Teams 안에서 openLink·window.open 모두 안 되면 주소 복사 창', async () => {
    setHostLinkOpener(() => Promise.reject(new Error('x')));
    jest.spyOn(window, 'open').mockImplementation(() => null);
    await mount(<Opener url={FILE} />);
    await click(host.querySelector('#later')!);
    expect(document.body.textContent).toContain(OPEN_FAILED_TITLE);
    expect((document.body.querySelector('textarea') as HTMLTextAreaElement).value).toBe(FILE);
  });

  it('useExternalOpener: Teams 밖 실패는 화면이 알리던 대로(주소 복사 창 없음)', async () => {
    jest.spyOn(window, 'open').mockImplementation(() => null);
    await mount(<Opener url={FILE} />);
    await click(host.querySelector('#now')!);
    expect(window.open).toHaveBeenCalledWith(FILE, '_blank');
    expect(document.body.textContent).not.toContain(OPEN_FAILED_TITLE);
  });
});

// ---------------------------------------------------------------- 3

describe('3 본문(HTML) 속 링크: 문서 클릭 위임', () => {
  const body = (html: string): HTMLElement => {
    const d = document.createElement('div');
    d.innerHTML = safeChatHtml(html);
    document.body.appendChild(d);
    return d;
  };

  it('Teams 밖에서는 아무것도 잡지 않는다', () => {
    const d = body('<a href="https://x.example/a">링크</a>');
    expect(linkToCatch({ defaultPrevented: false, button: 0, target: d.querySelector('a') })).toBeUndefined();
  });

  it('잡는 것: 새 창 https 링크(안의 글자를 눌러도). 안 잡는 것: mailto·다운로드·새 창 아님·http·이미 처리함·다른 단추', () => {
    fakeTeams();
    const d = body('<a href="https://x.example/a"><b>굵게</b></a><a href="mailto:a@school.example">메일</a><a href="http://x.example/h">h</a>');
    const [https, mail, http] = Array.prototype.slice.call(d.querySelectorAll('a')) as HTMLAnchorElement[];
    const ev = (target: unknown, extra?: Partial<{ defaultPrevented: boolean; button: number }>): { defaultPrevented: boolean; button: number; target: unknown } => ({
      defaultPrevented: false,
      button: 0,
      target,
      ...extra
    });
    expect(linkToCatch(ev(https.querySelector('b')))).toBe('https://x.example/a');
    expect(linkToCatch(ev(mail))).toBeUndefined();
    expect(linkToCatch(ev(http))).toBeUndefined();
    expect(linkToCatch(ev(https, { defaultPrevented: true }))).toBeUndefined();
    expect(linkToCatch(ev(https, { button: 1 }))).toBeUndefined();
    const dl = document.createElement('a');
    dl.href = FILE;
    dl.target = '_blank';
    dl.setAttribute('download', 'a.xlsx');
    expect(linkToCatch(ev(dl))).toBeUndefined();
    const same = document.createElement('a');
    same.href = FILE;
    expect(linkToCatch(ev(same))).toBeUndefined();
    const hash = document.createElement('a');
    hash.setAttribute('href', '#top');
    hash.target = '_blank';
    expect(linkToCatch(ev(hash))).toBeUndefined();
  });

  it('Teams 안: 채팅 본문 링크를 누르면 기본 동작을 막고 Teams에게 연다', async () => {
    const seen = fakeTeams();
    await mount(<ExternalLinkCatcher />);
    const d = body('<p>회의 자료 <a href="https://x.example/doc">보기</a></p>');
    const ev = await click(d.querySelector('a')!);
    expect(ev.defaultPrevented).toBe(true);
    expect(seen).toEqual(['https://x.example/doc']);
  });

  it('Teams 안: 고치는 칸(contenteditable) 안의 링크는 잡지 않는다(편집기에서 링크 글자를 눌러도 열리지 않게)', async () => {
    const seen = fakeTeams();
    await mount(<ExternalLinkCatcher />);
    const ed = document.createElement('div');
    ed.setAttribute('contenteditable', 'true');
    ed.innerHTML = '<p><a href="https://x.example/doc" target="_blank">보기</a></p>';
    document.body.appendChild(ed);
    const ev = await click(ed.querySelector('a')!);
    expect(ev.defaultPrevented).toBe(false);
    expect(seen).toEqual([]);
    // 고칠 수 없게 꺼 둔 칸(contenteditable=false)은 읽기 화면처럼 연다
    ed.setAttribute('contenteditable', 'false');
    expect((await click(ed.querySelector('a')!)).defaultPrevented).toBe(true);
    expect(seen).toEqual(['https://x.example/doc']);
  });

  it('Teams 안: mailto 링크는 그대로 둔다', async () => {
    const seen = fakeTeams();
    await mount(<ExternalLinkCatcher />);
    const d = body('<a href="mailto:a@school.example">메일</a>');
    const ev = await click(d.querySelector('a')!);
    expect(ev.defaultPrevented).toBe(false);
    expect(seen).toEqual([]);
  });

  it('Teams 밖: 본문 링크를 막지 않는다(보통 새 탭)', async () => {
    const open = jest.spyOn(window, 'open');
    await mount(<ExternalLinkCatcher />);
    const d = body('<a href="https://x.example/doc">보기</a>');
    const ev = await click(d.querySelector('a')!);
    expect(ev.defaultPrevented).toBe(false);
    expect(open).not.toHaveBeenCalled();
  });

  it('ExternalLink와 함께 있어도 한 번만 연다', async () => {
    const seen = fakeTeams();
    await mount(
      <>
        <ExternalLinkCatcher />
        <ExternalLink href={FILE}>열기</ExternalLink>
      </>
    );
    await click(host.querySelector('a')!);
    expect(seen).toEqual([FILE]);
  });
});

// ---------------------------------------------------------------- 4

describe('4 바꾼 화면 몇 곳', () => {
  const kind = { key: 'k', name: '지도', short: '지도', icon: '', color: '#123456', defaults: [] } as unknown as IDutyKind;

  it('지도 당번 엑셀 열기: Teams 안은 Teams에게, 색 모양은 그대로', async () => {
    const seen = fakeTeams();
    await mount(<DutyOpenLink kind={kind} url={FILE} />);
    const a = host.querySelector('a')!;
    expect(a.getAttribute('style')).toContain('color');
    const ev = await click(a);
    expect(ev.defaultPrevented).toBe(true);
    expect(seen).toEqual([FILE]);
  });

  it('연수 바로 가기·첨부: Teams 밖은 보통 새 탭 링크(막지 않음)', async () => {
    await mount(<TrainingLinks t={{ link: 'https://edu.example/c', files: [{ name: 'a.pdf', url: FILE, size: 10 } as never] }} />);
    const as = host.querySelectorAll('a');
    expect(as.length).toBe(2);
    for (const a of Array.prototype.slice.call(as) as HTMLAnchorElement[]) {
      expect(a.getAttribute('target')).toBe('_blank');
      expect(a.getAttribute('rel')).toBe('noopener noreferrer');
      expect((await click(a)).defaultPrevented).toBe(false);
    }
  });

  it('저장한 메시지 Teams 딥링크: Teams 안은 Teams 화면으로', async () => {
    const seen = fakeTeams();
    const link = 'https://teams.microsoft.com/l/message/c1/m1';
    const s = { chatId: 'c1', msgId: 'm1', withId: 'w', withName: '선생님A', text: '안녕', at: '2026-12-15T00:00:00Z' } as unknown as ISavedMsg;
    await mount(<SavedList items={[s]} linkOf={() => link} onRemove={() => undefined} onOpen={() => undefined} />);
    const a = host.querySelector('a[title="Teams에서 보기"]')!;
    expect((await click(a)).defaultPrevented).toBe(true);
    expect(seen).toEqual([link]);
  });

  it('Fluent 모양 링크(센스쿨·NEIS·모임 링크 자리): Teams 안은 Teams에게', async () => {
    const seen = fakeTeams();
    await mount(<ExternalFluentLink href="https://senedu.kr/">센스쿨</ExternalFluentLink>);
    const a = host.querySelector('a')!;
    expect(a.getAttribute('target')).toBe('_blank');
    expect((await click(a)).defaultPrevented).toBe(true);
    expect(seen).toEqual(['https://senedu.kr/']);
  });
});
