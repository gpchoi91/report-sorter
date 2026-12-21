/**
 * @jest-environment jsdom
 */
/**
 * 37회차 g1 시험(R37U-1: 넣을 학생이 하나도 없어 '팀즈 단체 채팅 열기'·'팀에 구성원 넣기' 단추가 아예 없을 때의 안내 글).
 * 실제 Teams·학교 시스템에는 보내지 않는다. 계정은 지어낸 값.
 *  - MS 계정 0명(모두 빈칸, 새 학년도 초 새 1학년 반): '빼고 엽니다' 대신 단추가 없는 까닭과 생기게 하는 방법
 *  - 분반 학생이 모두 학생 명단에 없음(전출 등): 단추가 없는 까닭(MS 계정 안내는 붙이지 않음)
 *  - 둘이 섞임: 두 수를 다 말하고 MS 계정 안내
 *  - 대조(단추가 있을 때 글은 그대로): 일부만 빈칸·전부 있음·나눠 열기·학생 한 명
 *  - 대조: 나와 같은 계정만 있을 때(팀 넣기 단추는 있음)는 '단추가 없어요'라고 하지 않음
 *  - 화면: GroupChatButtons(단추)와 GroupChatNote(글)를 같은 인자로 그려 단추 수와 글이 맞는지, 글 속 단추 이름이 실제 단추 글과 같은지
 */
import * as React from 'react';
import * as fs from 'fs';
import * as path from 'path';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { GROUP_CHAT_OPEN_LABEL, TEAM_ADD_LABEL, groupChatLinks, groupChatNote } from '../services/teamsChat';
import { GroupChatButtons, GroupChatNote } from './CourseTeamTools';

const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
const mail = (n: number): string => `26_${10100 + n}@school.example`;
const ME = 'teacher@school.example';
const TOPIC = '2학년 3반';
const blanks = (n: number): (string | undefined)[] => Array.from({ length: n }, (_, i) => (i % 2 ? '' : undefined));
const note = (emails: (string | undefined)[], gone?: number, me?: string): string => groupChatNote(groupChatLinks(emails, { me, topic: TOPIC }), gone);

const NONE_TAIL = `'${GROUP_CHAT_OPEN_LABEL}'·'${TEAM_ADD_LABEL}' 단추가 없어요.`;

describe('R37U-1 단추가 0개일 때 안내', () => {
  it('MS 계정 0명(모두 빈칸 28명): 까닭과 방법, "빼고 엽니다"는 없음', () => {
    const l = groupChatLinks(blanks(28), { topic: TOPIC });
    expect(l.parts).toHaveLength(0);
    const t = groupChatNote(l);
    expect(t).toBe(`MS 계정이 없는 학생 28명뿐이라 ${NONE_TAIL} 학생 통합 자료에 MS 계정을 넣으면 생겨요.`);
    expect(t).not.toContain('빼고 엽니다');
  });

  it('나는 계정이 있어도 학생이 모두 빈칸이면 같은 글(나만 뺀 것이 아님)', () => {
    expect(note([...blanks(27), undefined], 0, ME)).toBe(`MS 계정이 없는 학생 28명뿐이라 ${NONE_TAIL} 학생 통합 자료에 MS 계정을 넣으면 생겨요.`);
  });

  it('분반 학생이 모두 학생 명단에 없음(gone 3): 까닭만, MS 계정 안내는 없음', () => {
    const t = note([], 3);
    expect(t).toBe(`학생 명단에 없는 학생(전출 등) 3명뿐이라 ${NONE_TAIL}`);
    expect(t).not.toContain('MS 계정');
    expect(t).not.toContain('빼고 엽니다');
  });

  it('섞임(빈칸 2 + 명단에 없음 1): 두 수를 다 말하고 MS 계정 안내', () => {
    expect(note(blanks(2), 1)).toBe(
      `MS 계정이 없는 학생 2명, 학생 명단에 없는 학생(전출 등) 1명뿐이라 ${NONE_TAIL} 학생 통합 자료에 MS 계정을 넣으면 생겨요.`
    );
  });

  it('학생이 아무도 없으면(빈칸·명단 밖 0) 글 없음', () => {
    expect(note([])).toBe('');
    expect(note([], 0)).toBe('');
  });
});

describe('대조: 단추가 있을 때 글은 그대로', () => {
  it('일부만 빈칸: "빼고 엽니다"', () => {
    expect(note([mail(1), undefined])).toBe('MS 계정이 없는 학생 1명은 빼고 엽니다.');
    expect(note([mail(1), mail(2), '', undefined], 2)).toBe('MS 계정이 없는 학생 2명, 학생 명단에 없는 학생(전출 등) 2명은 빼고 엽니다.');
    expect(note([mail(1)], 4)).toBe('학생 명단에 없는 학생(전출 등) 4명은 빼고 엽니다.');
  });

  it('전부 있음: 글 없음, 나눠 열면 나눈 까닭만', () => {
    expect(note([mail(1), mail(2), mail(3)])).toBe('');
    expect(note([mail(1)])).toBe('');
    const many = Array.from({ length: 150 }, (_, i) => mail(i + 1));
    const l = groupChatLinks(many, { topic: TOPIC });
    expect(groupChatNote(l)).toBe(`학생이 많아 한 번에 열 수 없어 단체 채팅을 ${l.parts.length}개로 나눠 엽니다.`);
    expect(groupChatNote(groupChatLinks([...many, undefined], { topic: TOPIC }))).toBe(
      `학생이 많아 한 번에 열 수 없어 단체 채팅을 ${l.parts.length}개로 나눠 엽니다. MS 계정이 없는 학생 1명은 빼고 엽니다.`
    );
  });

  it('나와 같은 계정만 있으면(팀 넣기 단추는 그려짐) "단추가 없어요"라고 하지 않음', () => {
    const l = groupChatLinks([ME.toUpperCase(), undefined], { me: ME, topic: TOPIC });
    expect(l.parts).toHaveLength(0);
    expect(l.self).toBe(1);
    expect(groupChatNote(l)).toBe('MS 계정이 없는 학생 1명은 빼고 엽니다.');
  });

  it('self는 나와 같은 계정 수만(겹친 학생 계정은 세지 않음)', () => {
    const l = groupChatLinks([mail(1), mail(1).toUpperCase(), ME], { me: ME });
    expect(l.total).toBe(1);
    expect(l.self).toBe(1);
    expect(groupChatLinks([mail(1)]).self).toBe(0);
  });
});

// ---------------------------------------------------------------- 화면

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
afterEach(() => {
  act(() => {
    if (root) root.unmount();
  });
  root = undefined;
  if (host) host.remove();
});

const both = (emails: (string | undefined)[], gone?: number, folder?: boolean): React.ReactElement =>
  React.createElement(
    'div',
    undefined,
    React.createElement(GroupChatButtons, { emails, me: ME, topic: TOPIC, folder }),
    React.createElement(GroupChatNote, { emails, me: ME, topic: TOPIC, gone })
  );

describe('화면: 단추 수와 안내 글이 맞음', () => {
  for (const folder of [true, false]) {
    const where = folder ? '우리 반' : '분반 명단';
    it(`${where}: 모두 빈칸이면 단추 없이 '단추가 없어요' 글`, async () => {
      await mount(both(blanks(5), undefined, folder));
      expect(host.querySelectorAll('a,button')).toHaveLength(0);
      expect(host.textContent).toContain(NONE_TAIL);
      expect(host.textContent).not.toContain('빼고 엽니다');
    });
    it(`${where}: 일부 빈칸이면 단추 하나와 '빼고 엽니다'(앞과 같음)`, async () => {
      await mount(both([mail(1), mail(2), undefined], undefined, folder));
      const btns = host.querySelectorAll('a,button');
      expect(btns).toHaveLength(1);
      expect(btns[0].textContent).toContain(GROUP_CHAT_OPEN_LABEL);
      expect(host.textContent).toContain('MS 계정이 없는 학생 1명은 빼고 엽니다.');
    });
  }
  it('분반 명단: 모두 학생 명단에 없음(gone)이면 단추 없이 까닭', async () => {
    await mount(both([], 2));
    expect(host.querySelectorAll('a,button')).toHaveLength(0);
    expect(host.textContent).toBe(`학생 명단에 없는 학생(전출 등) 2명뿐이라 ${NONE_TAIL}`);
  });
});

describe('소스: 두 화면 모두 같은 안내 함수, 단추 이름은 화면 그대로', () => {
  // 시험은 lib-commonjs에서 돌므로 저장소 뿌리에서 src를 읽는다(round11g3와 같음)
  const read = (f: string): string => fs.readFileSync(path.join(__dirname, '../../../..', 'src/webparts/reportSorter/components', f), 'utf8');
  it('단추 이름 상수는 화면 글과 같음', () => {
    expect(GROUP_CHAT_OPEN_LABEL).toBe('팀즈 단체 채팅 열기');
    expect(TEAM_ADD_LABEL).toBe('팀에 구성원 넣기');
    const src = read('CourseTeamTools.tsx');
    expect(src).toContain('👥 {TEAM_ADD_LABEL}');
    expect(src).toContain('text={TEAM_ADD_LABEL}');
    expect(src).toContain('n === 1 ? GROUP_CHAT_OPEN_LABEL');
  });
  it('우리 반·분반 명단은 단추와 같은 계정 목록으로 GroupChatNote를 그림', () => {
    const my = read('MyClassView.tsx');
    expect(my).toContain('<GroupChatButtons emails={mails} me={myMail} meId={props.me.id} topic={title} folder graph={props.graph} />');
    expect(my).toContain('<GroupChatNote emails={mails} me={myMail} topic={title} />');
    const lk = read('LookupView.tsx');
    expect(lk).toContain('<GroupChatButtons emails={allMails} me={myMail} meId={props.me && props.me.id} topic={name} graph={props.graph} />');
    expect(lk).toContain('<GroupChatNote emails={allMails} me={myMail} topic={name} gone={gone} />');
  });
});
