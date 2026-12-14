import {
  IPollState,
  canSeeResults,
  cleanChoices,
  draftProblem,
  isChoiceIndex,
  isOpen,
  makePoll,
  myVote,
  pollCard,
  pollCsv,
  pollHtml,
  pollIdFromArg,
  pollIdFromUrl,
  tally,
  voteEmail,
  voteFile
} from './poll';
import { featureLink } from './enrollment';

const me = { id: 'u0', name: '최나상', email: 'T077@x.kr' };
const to = [
  { id: 'a', name: '김철수', email: 'a@x.kr' },
  { id: 'b', name: '이영희', email: 'B@x.kr' }
];
const poll = makePoll(
  { question: '협의회 <날짜>?', options: [' 월 ', '화', '', '수'], multi: false, anonymous: false, showResults: true, includeMe: true },
  me,
  to,
  new Date(2026, 11, 7, 9, 5, 3)
);
const st = (votes: IPollState['votes'], patch: Partial<IPollState['p']> = {}): IPollState => ({ p: { ...poll, ...patch }, votes, full: true });

describe('투표', () => {
  it('만들 때 항목을 다듬고 나도 넣는다', () => {
    // 같은 초에 만든 두 투표가 겹치지 않게 끝에 무작위 꼬리(M-24)
    expect(poll.id).toMatch(/^20261207-090503-t077-[a-z0-9]+$/);
    expect(poll.options).toEqual(['월', '화', '수']);
    expect(poll.to.map((x) => x.name)).toEqual(['김철수', '이영희', '최나상']);
    expect(poll.byEmail).toBe('t077@x.kr');
    const noMe = makePoll({ question: 'q', options: ['a', 'b'], multi: true, anonymous: true, showResults: false, includeMe: false }, me, to.concat({ ...to[0] }));
    expect(noMe.to.length).toBe(2);
  });

  it('입력 확인', () => {
    expect(draftProblem({ question: ' ', options: ['a', 'b'] })).toMatch(/질문/);
    expect(draftProblem({ question: 'q', options: ['a', ' '] })).toMatch(/두 개/);
    expect(draftProblem({ question: 'q', options: ['a', 'a '] })).toMatch(/같은 항목/);
    expect(draftProblem({ question: 'q', options: Array.from({ length: 11 }, (_, i) => `o${i}`) })).toMatch(/10개/);
    expect(draftProblem({ question: 'q', options: ['a', 'b'] })).toBeUndefined();
  });

  it('응답 파일 이름 ↔ 이메일', () => {
    expect(voteFile('B@x.kr')).toBe('응답 b@x.kr.json');
    expect(voteEmail('응답 b@x.kr.json')).toBe('b@x.kr');
    expect(voteEmail('투표.json')).toBeUndefined();
  });

  it('하나 고르기는 하나만, 범위 밖은 뺀다', () => {
    expect(cleanChoices(poll, [2, 0, 9, -1])).toEqual([0]);
    expect(cleanChoices({ ...poll, multi: true }, [2, 0, 2, 9])).toEqual([0, 2]);
  });

  it('정수가 아닌 보기 번호는 뺀다', () => {
    const many = { ...poll, multi: true };
    expect(cleanChoices(many, [1.5, 0, NaN, Infinity, 2])).toEqual([0, 2]);
    expect(cleanChoices(many, ['1', null, {}] as unknown as number[])).toEqual([]);
    expect(cleanChoices(many, undefined as unknown as number[])).toEqual([]);
    expect(isChoiceIndex(1, 3)).toBe(true);
    expect(isChoiceIndex(1.5, 3)).toBe(false);
    expect(isChoiceIndex(3, 3)).toBe(false);
  });

  it('저장된 응답이 잘못돼 있어도 결과를 센다(기명)', () => {
    const bad = st([
      { email: 'a@x.kr', choices: [1.5, 1, 1], at: '' },
      { email: 't077@x.kr', choices: 'x' as unknown as number[], at: '' }
    ]);
    const t = tally(bad);
    expect(t.counts).toEqual([0, 1, 0]);
    expect(t.names[1]).toEqual(['김철수']);
    expect(t.voters).toBe(2);
  });

  it('세고 안 한 분을 찾는다', () => {
    const s = st([
      { email: 'a@x.kr', choices: [1], at: '' },
      { email: 't077@x.kr', choices: [1], at: '' }
    ]);
    const t = tally(s);
    expect(t.counts).toEqual([0, 2, 0]);
    expect(t.names[1]).toEqual(['김철수', '최나상']);
    expect(t.voters).toBe(2);
    expect(t.waiting.map((w) => w.name)).toEqual(['이영희']);
    expect(myVote(s, 'A@x.kr')).toBeTruthy();
    expect(tally(st(s.votes, { anonymous: true })).names[1]).toEqual([]);
  });

  it('결과를 볼 수 있는 사람', () => {
    const s = st([{ email: 'a@x.kr', choices: [0], at: '' }]);
    expect(canSeeResults(s, 't077@x.kr', false, '2026-12-07')).toBe(true);
    expect(canSeeResults(s, 'a@x.kr', false, '2026-12-07')).toBe(true);
    expect(canSeeResults(s, 'b@x.kr', false, '2026-12-07')).toBe(false);
    expect(canSeeResults(s, 'b@x.kr', true, '2026-12-07')).toBe(true);
    expect(canSeeResults(st(s.votes, { closed: true }), 'b@x.kr', false)).toBe(true);
    expect(canSeeResults(st(s.votes, { showResults: false }), 'a@x.kr', false)).toBe(false);
  });

  it('마감일이 지나면 닫힌다', () => {
    expect(isOpen({ ...poll, due: '2026-12-08' }, '2026-12-08')).toBe(true);
    expect(isOpen({ ...poll, due: '2026-12-08' }, '2026-12-09')).toBe(false);
    expect(isOpen({ ...poll, closed: true }, '2026-12-01')).toBe(false);
  });

  it('바로가기 링크에서 번호를 찾는다', () => {
    expect(pollIdFromArg('poll:20261207-090503-t077')).toBe('20261207-090503-t077');
    expect(pollIdFromArg('x')).toBeUndefined();
    const link = featureLink('https://teams.microsoft.com/l/entity/app/page', `chat:poll:${poll.id}`) as string;
    expect(pollIdFromUrl(link)).toBe(poll.id);
    expect(pollIdFromUrl(featureLink('https://x.github.io/app/', `chat:poll:${poll.id}`) as string)).toBe(poll.id);
    expect(pollIdFromUrl('https://example.com')).toBeUndefined();
  });

  it('카드와 글', () => {
    const card = pollCard(poll, 'https://l') as { body: { text?: string; items?: { text: string }[] }[]; actions: { url: string; title: string }[] };
    expect(card.body[1].text).toBe('협의회 <날짜>?');
    expect((card.body[3].items || []).map((x) => x.text)).toEqual(['1. 월', '2. 화', '3. 수']);
    expect(card.actions[0].url).toBe('https://l');
    expect((pollCard(poll) as { actions: unknown[] }).actions.length).toBe(0);
    expect((pollCard(poll, 'https://l', true) as { actions: { title: string }[] }).actions[0].title).toMatch(/지금/);
    const h = pollHtml(poll, 'https://l');
    expect(h).toContain('협의회 &lt;날짜&gt;?');
    expect(h).toContain('href="https://l"');
  });

  it('결과 CSV', () => {
    const csv = pollCsv(st([{ email: 'a@x.kr', choices: [0], at: '' }]));
    expect(csv.charCodeAt(0)).toBe(0xfeff);
    expect(csv).toContain('월,1,김철수');
    expect(csv).toContain('투표한 분,1/3');
    expect(csv).toContain('아직 안 한 분,이영희 최나상');
  });
});
