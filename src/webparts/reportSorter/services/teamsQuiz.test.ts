import { IStudent } from './classify';
import { bookFromLink, checkQuiz, formIdsIn, listAnswerBooks, looksLike, quizAnswersUrl, readBook, searchWord } from './teamsQuiz';
import { answerCols, findTable, parseResponses, placeExtra, summarize, surveyChatHtml } from './survey';

// 모두 지어낸 학생
const stu = (id: string, name: string): IStudent => ({ grade: +id[0], cls: +id.slice(1, 3), num: +id.slice(3), name, email: `26_${id}@school.kr` });
const ROSTER = [stu('10101', '강이루'), stu('10102', '고아람'), stu('10103', '남다솜'), stu('10201', '노을찬'), stu('10202', '도담이')];
const HEAD = ['ID', '시작 시간', '완료 시간', '전자 메일', '이름', '총점', '퀴즈 피드백', '성적 게시 시간', '빛의 이중성을 설명해 보세요.', '포인트 - 빛의 이중성을 설명해 보세요.', '피드백 - 빛의 이중성을 설명해 보세요.'];
const line = (id: string, at: string, mail: string, name: string, ans: string): string[] => [id, at, at, mail, name, '5', '', '', ans, '5', ''];
const ROWS = [line('1', '2026-12-18 09:00', '26_10101@school.kr', '강이루', '파동이면서 입자'), line('2', '2026-12-18 14:03', '26_10201@school.kr', '노을찬', '답'), line('3', '2026-12-17 08:00', '26_10201@school.kr', '노을찬', '옛 답')];
const parse = parseResponses(findTable([{ name: 'Sheet1', rows: [HEAD, ...ROWS] }])!, ROSTER);

describe('팀즈 퀴즈 답이 모인 엑셀', () => {
  it('답 수와 마지막 답 시각, 팀즈에는 냈는데 엑셀에 없는 학생을 알린다', () => {
    // 고아람은 팀즈에 냈지만 엑셀에 답이 없음, 남다솜은 안 냄, 도담이는 과제를 받지 않음
    const c = checkQuiz(parse, { sent: { '10101': '', '10102': '', '10201': '' }, missing: ['10103'] }, ROSTER);
    expect(c.rows).toBe(3);
    expect(c.last).toBe('2026-12-18 14:03');
    expect(c.behind.map((s) => s.name)).toEqual(['고아람']);
    // 과제를 받지 않은 학생과 엑셀에 아직 없는 학생은 '안 낸 학생'으로 담임께 가지 않는다
    const sum = summarize(parse, c.roster, [], [1, 2, 3]);
    expect(sum.map((s) => [s.cls, s.responses.length, s.missing.map((m) => m.name), s.total])).toEqual([
      [1, 1, ['남다솜'], 2],
      [2, 1, [], 1]
    ]);
  });

  it('반 파일에는 질문의 답만(점수·피드백·메일은 빼고)', () => {
    expect(answerCols(HEAD).map((i) => HEAD[i])).toEqual(['빛의 이중성을 설명해 보세요.']);
    expect(answerCols(['Grade posted time', 'Total points', 'Q'])).toEqual([2]);
    // 2026-12-25에 팀즈 과제 퀴즈에서 내려받은 엑셀의 실제 머리글: 총 점수, '점수 - 질문'
    const real = ['ID', '시작 시간', '완료 시간', '전자 메일', '이름', '총 점수', '퀴즈 피드백', '가까운 별은?', '점수 - 가까운 별은?', '피드백 - 가까운 별은?', '까닭을 적어 주세요.', '점수 - 까닭을 적어 주세요.', '피드백 - 까닭을 적어 주세요.'];
    expect(answerCols(real).map((i) => real[i])).toEqual(['가까운 별은?', '까닭을 적어 주세요.']);
    // 짝이 되는 질문이 없으면 진짜 질문으로 본다
    expect(answerCols(['이름', '점수 - 스스로 매긴 점수는?'])).toEqual([1]);
  });

  it('담임 채팅 글은 재적이 아니라 과제를 받은 학생으로 센다', () => {
    const s = summarize(parse, checkQuiz(parse, { sent: {}, missing: ['10103'] }, ROSTER).roster, [], [1])[0];
    const html = surveyChatHtml({ title: '빛 퀴즈', s, sender: '도라온', withMissing: true, quiz: true, appName: '편의 기능' });
    expect(html).toContain('과제를 받은 학생 2명');
    expect(html).toContain('팀즈 과제에서 가져오기');
    expect(html).not.toContain('재적');
    expect(surveyChatHtml({ title: 'x', s, sender: 'y', withMissing: true, appName: 'z' })).toContain('재적 2명');
  });

  const item = (id: string, name: string, modified: string, more: object = {}): object => ({ id, name, webUrl: `https://school-my.sharepoint.com/${id}`, lastModifiedDateTime: modified, file: {}, parentReference: { driveId: 'd1' }, ...more });

  it('내 원드라이브와 팀 파일에서 찾아 과제 이름과 닮은 것부터, 한 번씩만 보인다', async () => {
    const paths: string[] = [];
    const call = async (_m: string, p: string): Promise<unknown> => {
      paths.push(p);
      if (p.indexOf('/me/drive/root/children') === 0) return { value: [item('a', '회의.xlsx', '2026-12-20'), item('b', '빛의 이중성 퀴즈.xlsx', '2026-12-01'), item('f', '폴더.xlsx', '2026-12-20', { folder: {} }), item('w', '글.docx', '2026-12-20')] };
      if (p.indexOf('/me/drive/root/search') === 0) return { value: [item('b', '빛의 이중성 퀴즈.xlsx', '2026-12-01')] };
      throw Object.assign(new Error('x'), { status: p.indexOf('children') > 0 ? 404 : 503 });
    };
    const r = await listAnswerBooks({ call } as never, 't1', "빛의 이중성 '퀴즈'");
    expect(r.books.map((b) => [b.id, b.place])).toEqual([['b', 'me'], ['a', 'me']]);
    expect(r.failed).toBe(true);
    // 검색 식에 따옴표가 들어가지 않는다
    expect(paths[1]).toContain(`search(q='${encodeURIComponent('빛의 이중성 퀴즈')}')`);
    await expect(listAnswerBooks({ call: () => Promise.reject(Object.assign(new Error('막힘'), { status: 503 })) } as never, 't', 'x')).rejects.toThrow('막힘');
  });

  it('이름 견주기', () => {
    expect(searchWord("a'b(c) 가")).toBe('a b c 가');
    expect(looksLike('빛의 이중성 퀴즈(1-28).xlsx', '빛의 이중성 퀴즈')).toBe(true);
    expect(looksLike('회의.xlsx', '빛의 이중성 퀴즈')).toBe(false);
    expect(looksLike('퀴즈.xlsx', '빛의 이중성 퀴즈')).toBe(false);
    expect(looksLike('통합 문서1.xlsx', '[시험용] 퀴즈 답하기 연습')).toBe(false);
    expect(looksLike('[시험용] 퀴즈 답하기 연습 (테스트12)(1-1).xlsx', '[시험용] 퀴즈 답하기 연습')).toBe(true);
  });

  it('과제 자료에 Forms 양식이 꼭 하나일 때만 그 퀴즈의 응답 화면 주소를 만든다', async () => {
    const A = 'WeDUCnPp8UG0-ABC_defghijklmnopqrstuv';
    const B = 'WeDUCnPp8UG0-ABC_zzzzzzzzzzzzzzzzzzzz';
    const page = (id: string): string => `https://forms.office.com/Pages/ResponsePage.aspx?id=${id}&x=1`;
    expect(formIdsIn(`<a href="${page(A)}">`)).toEqual([A]);
    // 다른 곳의 주소나 짧은 공유 주소에서는 짐작하지 않는다
    expect(formIdsIn(`https://evil.example.com/forms.office.com/Pages/x?id=${A} https://forms.office.com/r/abcd https://forms.office.com.evil.kr/p?id=${A}`)).toEqual([]);
    const g = (...res: unknown[]): never => ({ call: async (_m: string, p: string) => (/\/assignments\/a\/resources$/.test(p) ? { value: res.map((resource) => ({ resource })) } : undefined) }) as never;
    const url = `https://forms.cloud.microsoft/Pages/DesignPageV2.aspx?subpage=design&id=${A}&analysis=true`;
    await expect(quizAnswersUrl(g({ webUrl: page(A), nested: { url: page(A) } }), 'c', 'a')).resolves.toBe(url);
    await expect(quizAnswersUrl(g({ webUrl: page(A) }, { webUrl: page(B) }), 'c', 'a')).resolves.toBeUndefined();
    await expect(quizAnswersUrl(g({ link: 'https://school.kr' }), 'c', 'a')).resolves.toBeUndefined();
  });

  it('명단에 없는 답은 고른 반에만 붙고 응답 수에는 들지 않는다', () => {
    const p = parseResponses(findTable([{ name: 'S', rows: [HEAD, ...ROWS, line('4', '2026-12-18 15:00', 'test@other.kr', '최시험', '밖의 답')] }])!, ROSTER);
    const l = summarize(p, ROSTER, [], [1]);
    expect(placeExtra(l, p, {}, []).some((s) => !!s.extra)).toBe(false);
    const r = placeExtra(l, p, { 5: '1-2' }, []);
    expect(r.map((s) => [s.cls, s.responses.length, (s.extra || []).map((x) => x.name)])).toEqual([
      [1, 1, []],
      [2, 1, ['최시험']]
    ]);
    // 과제를 받은 학생이 하나도 없는 반도 고르면 생긴다
    expect(placeExtra([], p, { 5: '2-3' }, []).map((s) => [s.grade, s.cls, s.total])).toEqual([[2, 3, 0]]);
  });

  it('붙여 넣은 주소는 쉐어포인트의 엑셀만 받는다', async () => {
    const resolveShare = jest.fn(async (u: string) => ({ id: 'i', driveId: 'd', webUrl: u, name: u.indexOf('doc') > 0 ? 'a.docx' : 'a.xlsx' }));
    const g = { resolveShare } as never;
    await expect(bookFromLink(g, 'https://evil.example.com/x.sharepoint.com/a')).rejects.toThrow('주소');
    await expect(bookFromLink(g, 'https://school.sharepoint.com/doc')).rejects.toThrow('.xlsx');
    expect((await bookFromLink(g, ' https://school-my.sharepoint.com/:x:/g/abc?e=1 ')).place).toBe('link');
    expect(resolveShare).toHaveBeenCalledTimes(2);
  });

  it('읽을 때마다 지금 엑셀과 고친 때를 새로 받는다', async () => {
    const call = async (_m: string, p: string): Promise<unknown> => (/content$/.test(p) ? new ArrayBuffer(4) : { id: 'i', name: 'a.xlsx', webUrl: 'https://x', lastModifiedDateTime: '2026-12-25' });
    const r = await readBook({ call } as never, { driveId: 'd', id: 'i', name: 'a.xlsx', webUrl: '', place: 'me' });
    expect([r.data.byteLength, r.book.modified]).toEqual([4, '2026-12-25']);
  });
});
