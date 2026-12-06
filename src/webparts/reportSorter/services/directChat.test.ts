import { mergeMsgs, msgTime, plain, toMsg, toRecent } from './directChat';
import { editorHtml, personalizeHtml, safeChatHtml } from '../components/safeHtml';
import { postChatMessage } from './graph';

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

  it('입력 칸 HTML을 보낼 서식만 남긴다', () => {
    const raw =
      '<div><br></div><div><b>굵게</b> <span style="color:red">빨강</span> <font face="x">글꼴</font></div>' +
      '<ul><li>하나</li><li><i>둘</i></li></ul><blockquote>인용</blockquote><pre>코드</pre>' +
      '<a href="javascript:alert(1)">나쁜 링크</a> <a href="https://x.kr" onclick="y">좋은 링크</a><img src="https://x/y.png"><script>z</script><div><br></div>';
    expect(editorHtml(raw)).toBe(
      '<div><b>굵게</b> 빨강 글꼴</div><ul><li>하나</li><li><i>둘</i></li></ul><blockquote>인용</blockquote><pre>코드</pre>나쁜 링크 <a href="https://x.kr">좋은 링크</a>'
    );
    expect(editorHtml('<div><br></div>&nbsp;')).toBe('');
    expect(personalizeHtml('<b>{이름}</b> 선생님, { 이름 }', '홍<길동>')).toBe('<b>홍&lt;길동&gt;</b> 선생님, 홍&lt;길동&gt;');
  });

  it('중요도를 붙여 보내고, 긴급이 거절되면 중요로 다시 보낸다', async () => {
    const calls: { importance?: string; body: { content: string } }[] = [];
    const ok = {
      call: async (_m: string, _p: string, b: unknown) => {
        calls.push(b as never);
      }
    };
    expect(await postChatMessage(ok as never, 'c', '<p>a</p>', [{ id: 'f1', url: 'https://sp/a', name: 'a.hwp' }], 'high')).toBe('high');
    expect(calls[0].importance).toBe('high');
    expect(calls[0].body.content).toBe('<p>a</p><attachment id="f1"></attachment>');
    calls.length = 0;
    await postChatMessage(ok as never, 'c', 'x', []);
    expect(calls[0].importance).toBeUndefined();
    calls.length = 0;
    const picky = {
      call: async (_m: string, _p: string, b: { importance?: string }) => {
        calls.push(b as never);
        if (b.importance === 'urgent') throw Object.assign(new Error('Bad Request'), { status: 400 });
      }
    };
    expect(await postChatMessage(picky as never, 'c', 'x', [], 'urgent')).toBe('high');
    expect(calls.map((c) => c.importance)).toEqual(['urgent', 'high']);
    expect(toMsg({ id: '9', createdDateTime: 'x', messageType: 'message', importance: 'urgent' }).importance).toBe('urgent');
    expect(toMsg({ id: '9', createdDateTime: 'x', messageType: 'message', importance: 'normal' }).importance).toBeUndefined();
  });
});
