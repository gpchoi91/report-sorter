import { IStudent } from './classify';
import { bookFromLink, checkQuiz, listAnswerBooks, looksLike, readBook, searchWord } from './teamsQuiz';
import { answerCols, findTable, parseResponses, summarize, surveyChatHtml } from './survey';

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
