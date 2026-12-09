import { SELF_CHAT, TestGuard, guardLogs, toSelfMessage } from './testGuard';
import { envName, setAppEnv } from './env';

const G = 'https://graph.microsoft.com/v1.0';

/** 가짜 읽기: 경로별 답 */
function guardWith(answers: { [prefix: string]: unknown }): TestGuard {
  return new TestGuard(async <T,>(p: string): Promise<T> => {
    const k = Object.keys(answers).find((x) => p.indexOf(x) === 0);
    if (!k) throw Object.assign(new Error('404'), { status: 404 });
    return answers[k] as T;
  });
}

describe('테스트 환경 안전장치', () => {
  const g = guardWith({
    '/me/drive': { id: 'MYDRIVE' },
    '/drives/D/items/TESTFOLDER': { name: '00. 앱 설정(테스트)', parentReference: { path: '/drives/D/root:/공유' } },
    '/drives/D/items/INTEST': { name: 'a.json', parentReference: { path: '/drives/D/root:/17.%20학생보고서(테스트)/2026학년도' } },
    '/drives/D/items/PROD': { name: '대진고 명단.xlsx', parentReference: { path: '/drives/D/root:/00. DJ, Home' } },
    '/sites/S/lists/L1': { displayName: '예약 알림' },
    '/sites/S/lists/L2': { displayName: '예약 알림(테스트)' },
    '/teams/T/channels/C1': { displayName: '학적변동' },
    '/teams/T/channels/C2': { displayName: '알림(테스트)' }
  });

  it('채팅방 만들기는 나와의 채팅으로 바꾼다', async () => {
    const r = await g.check('POST', `${G}/chats`, { chatType: 'oneOnOne' });
    expect(r).toEqual({ kind: 'fake', value: { id: SELF_CHAT } });
  });

  it('실제 채팅·채널 메시지는 나와의 채팅으로', async () => {
    const r = await g.check('POST', `${G}/chats/19:abc/messages`, { body: { contentType: 'html', content: '<p>안녕</p>' } });
    expect(r.kind).toBe('pass');
    if (r.kind !== 'pass') return;
    expect(r.url).toBe(`${G}/chats/48%3Anotes/messages`);
    expect((r.body as { body: { content: string } }).body.content).toContain('원래 받는 곳: 채팅 19:abc');
    const c = await g.check('POST', `${G}/teams/T/channels/C1/messages`, { subject: '알림', body: { contentType: 'html', content: 'x' } });
    expect(c.kind === 'pass' && c.url).toBe(`${G}/chats/48%3Anotes/messages`);
    expect(c.kind === 'pass' && JSON.stringify(c.body)).toContain('채널 학적변동');
    // (테스트) 채널은 그대로
    const t = await g.check('POST', `${G}/teams/T/channels/C2/messages`, { body: { content: 'x' } });
    expect(t.kind === 'pass' && t.url).toBe(`${G}/teams/T/channels/C2/messages`);
  });

  it('실제 대화의 반응·지우기는 하지 않는다', async () => {
    const r = await g.check('POST', `${G}/users/me1/chats/19:abc/messages/1/softDelete`);
    expect(r.kind).toBe('fake');
  });

  it('모임 초대는 받는 분을 뺀다', async () => {
    const r = await g.check('POST', `${G}/me/events`, { subject: 'a', attendees: [{ emailAddress: { address: 'x@y' } }] });
    expect(r.kind === 'pass' && (r.body as { attendees: unknown[] }).attendees).toEqual([]);
  });

  it('(테스트) 폴더·내 OneDrive만 쓰고 운영 파일은 막는다', async () => {
    expect((await g.check('PUT', `${G}/drives/D/root:/17.%20학생보고서(테스트)/a.xlsx:/content`, new ArrayBuffer(1))).kind).toBe('pass');
    expect((await g.check('PUT', `${G}/drives/D/items/TESTFOLDER:/설정.json:/content`, new ArrayBuffer(1))).kind).toBe('pass');
    expect((await g.check('PATCH', `${G}/drives/D/items/INTEST/workbook/worksheets('a')/range(address='A1:B2')`, {})).kind).toBe('pass');
    expect((await g.check('POST', `${G}/drives/D/items/ROOTX/children`, { name: '00. 앱 설정(테스트)', folder: {} })).kind).toBe('pass');
    expect((await g.check('PUT', `${G}/drives/MYDRIVE/items/x:/a.png:/content`, new ArrayBuffer(1))).kind).toBe('pass');
    await expect(g.check('PATCH', `${G}/drives/D/items/PROD/workbook/worksheets('a')/range(address='A1')`, {})).rejects.toMatchObject({ status: 403 });
    // 참여기록 '제출 상태' 칸 고치기(setTableCell)
    expect((await g.check('PATCH', `${G}/drives/D/items/INTEST/workbook/worksheets/%EC%B0%B8/range(address='K5')`, {})).kind).toBe('pass');
    await expect(g.check('PATCH', `${G}/drives/D/items/PROD/workbook/worksheets/%EC%B0%B8/range(address='K5')`, {})).rejects.toMatchObject({ status: 403 });
    await expect(g.check('PUT', `${G}/drives/D/root:/17.%20학생보고서/a.xlsx:/content`, new ArrayBuffer(1))).rejects.toMatchObject({ status: 403 });
    await expect(g.check('DELETE', `${G}/drives/D/items/UNKNOWN`)).rejects.toMatchObject({ status: 403 });
    expect(guardLogs().some((l) => l.kind === 'blocked')).toBe(true);
  });

  it('목록은 (테스트) 목록만', async () => {
    expect((await g.check('POST', `${G}/sites/S/lists/L2/items`, { fields: {} })).kind).toBe('pass');
    expect((await g.check('POST', `${G}/sites/S/lists`, { displayName: '예약 알림(테스트)' })).kind).toBe('pass');
    await expect(g.check('POST', `${G}/sites/S/lists/L1/items`, { fields: {} })).rejects.toMatchObject({ status: 403 });
    await expect(g.check('POST', `${G}/sites/S/lists`, { displayName: '예약 알림' })).rejects.toMatchObject({ status: 403 });
  });

  it('SharePoint 권한 바꾸기는 (테스트) 파일만', async () => {
    const spGet = async <T,>(p: string): Promise<T> => ({ FileRef: p.indexOf('items(1)') >= 0 ? '/sites/x/Shared Documents/시험(테스트)/a.xlsx' : '/sites/x/Shared Documents/a.xlsx' }) as T;
    await expect(g.checkSp('POST', "web/lists(guid'L')/items(1)/breakroleinheritance(copyRoleAssignments=true)", spGet)).resolves.toBeUndefined();
    await expect(g.checkSp('POST', "web/lists(guid'L')/items(2)/breakroleinheritance(copyRoleAssignments=true)", spGet)).rejects.toMatchObject({ status: 403 });
  });

  it('읽기용 POST(일정 비어 있는 시간)는 통과', async () => {
    expect((await g.check('POST', `${G}/me/calendar/getSchedule`, {})).kind).toBe('pass');
  });

  it('채널 멘션·제목은 나와의 채팅에 맞게 바꾼다', () => {
    const m = toSelfMessage({ subject: '제목', body: { contentType: 'html', content: '<at id="0">학적변동</at> 안내' }, mentions: [{ id: 0 }] }, '채널 X') as {
      body: { content: string };
      mentions?: unknown;
      subject?: unknown;
    };
    expect(m.mentions).toBeUndefined();
    expect(m.subject).toBeUndefined();
    expect(m.body.content).toContain('@학적변동 안내');
    expect(m.body.content).toContain('제목: 제목');
  });

  it('환경 이름', () => {
    setAppEnv('test');
    expect(envName('예약 알림')).toBe('예약 알림(테스트)');
    setAppEnv('production');
    expect(envName('예약 알림')).toBe('예약 알림');
  });
});
