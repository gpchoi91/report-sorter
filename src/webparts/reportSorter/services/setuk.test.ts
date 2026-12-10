import { ISetukRequest, ISetukState, doneEmail, doneFile, personProgress, requestProgress, setukDoneHtml, setukRequestHtml, waitingPeople, isOverdue } from './setuk';

const r: ISetukRequest = {
  id: '20261210-090000-me-abc',
  kind: '과세특',
  grade: 2,
  cls: 1,
  by: '최기쁨',
  byEmail: 'me@s.kr',
  byId: 'u-me',
  at: '2026-12-10T00:00:00Z',
  due: '2026-12-24',
  note: '<b>500자</b>',
  to: [
    {
      id: 't1',
      name: '이바다',
      email: 'b@s.kr',
      items: [
        { key: '화작|2학년 B블록 1반', subject: '화작', label: '2학년 B블록 1반', students: [{ id: '20101', name: '홍길동' }] },
        { key: '로봇|동아리', subject: '로봇', label: '동아리', students: [{ id: '20101', name: '홍길동' }] }
      ]
    },
    { id: 't2', name: '김하늘', email: 'Ha@s.kr', items: [{ key: '문학|공통', subject: '문학', label: '공통', students: [{ id: '20101', name: '홍길동' }, { id: '20102', name: '김민준' }] }] }
  ]
};

describe('세특 요청', () => {
  it('완료 파일 이름 ↔ 이메일', () => {
    expect(doneFile('Ha@s.kr')).toBe('완료 ha@s.kr.json');
    expect(doneEmail('완료 ha@s.kr.json')).toBe('ha@s.kr');
    expect(doneEmail('요청.json')).toBeUndefined();
  });
  it('과목 단위 진행과 다시 알릴 분', () => {
    const s: ISetukState = { r, done: { 'b@s.kr': { email: 'b@s.kr', items: { '화작|2학년 B블록 1반': { at: '2026-12-11T01:00:00Z' } } }, 'ha@s.kr': { email: 'ha@s.kr', items: { '문학|공통': { at: '2026-12-12T01:00:00Z' } } } } };
    expect(personProgress(s, r.to[0])).toEqual({ done: 1, total: 2, at: undefined });
    expect(personProgress(s, r.to[1]).at).toBe('2026-12-12T01:00:00Z');
    expect(requestProgress(s)).toEqual({ done: 2, total: 3, people: 2, peopleDone: 1 });
    expect(waitingPeople(s).map((p) => p.id)).toEqual(['t1']);
    expect(waitingPeople(s, 't1')).toEqual([]);
  });
  it('마감 지남', () => {
    expect(isOverdue(r, '2026-12-25')).toBe(true);
    expect(isOverdue({ ...r, closed: true }, '2026-12-25')).toBe(false);
  });
  it('채팅 문구: 학생 명단·마감·이스케이프, 다시 알림은 끝낸 과목을 뺀다', () => {
    const h = setukRequestHtml({ r, p: r.to[0], appName: '앱', link: 'https://x/?feature=myclass%3Asetuk%3A1' });
    expect(h).toContain('12월 24일');
    expect(h).toContain('화작');
    expect(h).toContain('1번 홍길동');
    expect(h).toContain('&lt;b&gt;500자');
    const again = setukRequestHtml({ r, p: r.to[0], appName: '앱', remind: true, doneKeys: ['화작|2학년 B블록 1반'] });
    expect(again).toContain('다시 알림');
    expect(again).not.toContain('<b>화작</b>');
    expect(again).toContain('<b>로봇</b>');
    const d = setukDoneHtml({ r, who: '이바다', items: r.to[0].items, all: true, appName: '앱' });
    expect(d).toContain('모두 마쳤습니다');
  });
});
