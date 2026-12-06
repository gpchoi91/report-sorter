import { mergeMsgs, msgTime, plain, toMsg, toRecent } from './directChat';
import { safeChatHtml } from '../components/safeHtml';

describe('1:1 대화', () => {
  it('메시지 모양 바꾸기', () => {
    const m = toMsg({
      id: '1',
      createdDateTime: '2026-12-07T01:00:00Z',
      messageType: 'message',
      from: { user: { id: 'u1', displayName: '이영희' } },
      body: { contentType: 'text', content: 'a<b>\n둘째 줄' },
      attachments: [
        { id: 'x', contentType: 'reference', contentUrl: 'https://sp/a.hwp', name: 'a.hwp' },
        { id: 'y', contentType: 'messageReference' }
      ]
    });
    expect(m.html).toBe('a&lt;b&gt;<br>둘째 줄');
    expect(m.files).toEqual([{ name: 'a.hwp', url: 'https://sp/a.hwp' }]);
    expect(m.system).toBe(false);
    expect(toMsg({ id: '2', createdDateTime: 'x', messageType: 'systemEventMessage' }).system).toBe(true);
  });
  it('최근 대화와 안 읽음', () => {
    const r = toRecent(
      {
        id: 'c1',
        chatType: 'oneOnOne',
        members: [{ userId: 'me' }, { userId: 'u1' }],
        viewpoint: { lastMessageReadDateTime: '2026-12-07T00:00:00Z' },
        lastMessagePreview: { createdDateTime: '2026-12-07T01:00:00Z', body: { content: '<p>안녕&nbsp;하세요</p>' }, from: { user: { id: 'u1' } } }
      },
      'me'
    );
    expect(r).toEqual({ chatId: 'c1', userId: 'u1', at: '2026-12-07T01:00:00Z', preview: '안녕 하세요', fromMe: false, unread: true });
    expect(toRecent({ id: 'g', chatType: 'group', members: [] }, 'me')).toBeUndefined();
  });
  it('합치기·시간', () => {
    const a = { id: 'a', at: '2026-12-07T01:00:00Z', fromName: '', html: 'old', deleted: false, system: false, files: [] };
    const b = { ...a, html: 'new' };
    const c = { ...a, id: 'c', at: '2026-12-06T01:00:00Z' };
    expect(mergeMsgs([a], [b, c]).map((x) => `${x.id}${x.html}`)).toEqual(['cold', 'anew']);
    const now = new Date(2026, 11, 7, 15, 0);
    expect(msgTime(new Date(2026, 11, 7, 15, 5).toISOString(), now)).toBe('오후 3:05');
    expect(msgTime(new Date(2026, 11, 5, 9, 0).toISOString(), now)).toBe('12/5(토) 오전 9:00');
    expect(plain('<b>가</b><br>나')).toBe('가 나');
  });
  it('본문 거르기', () => {
    const h = safeChatHtml(
      '<p onclick="x()">안녕 <at id="0">김철수</at> <emoji alt="😀"></emoji></p><script>alert(1)</script>' +
        '<a href="javascript:alert(1)">나쁜</a><a href="https://ok.kr">좋은</a><img src="https://graph.microsoft.com/v1.0/chats/1/messages/2/hostedContents/3/$value"><attachment id="9"></attachment><custom>글</custom>'
    );
    expect(h).toBe(
      '<p>안녕 <b>@김철수</b> 😀</p><a>나쁜</a><a href="https://ok.kr" target="_blank" rel="noreferrer noopener">좋은</a>' +
        '<img data-hosted="https://graph.microsoft.com/v1.0/chats/1/messages/2/hostedContents/3/$value" alt="그림">글'
    );
  });
});
