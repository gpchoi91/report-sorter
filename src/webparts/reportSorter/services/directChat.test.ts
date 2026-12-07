import { cardOf, mergeMsgs, msgTime, plain, previewText, toMsg, toRecent } from './directChat';
import * as dc from './directChat';
import { editorHtml, personalizeHtml, safeChatHtml } from '../components/safeHtml';
import { postCardMessage, postChatMessage } from './graph';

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

  it('붙여 넣은 그림은 메시지 안에 작게 넣어 보낸다', async () => {
    const calls: { body: { content: string }; hostedContents?: { '@microsoft.graph.temporaryId': string; contentBytes: string; contentType: string }[] }[] = [];
    const ok = {
      call: async (_m: string, _p: string, b: unknown) => {
        calls.push(b as never);
      }
    };
    await postChatMessage(ok as never, 'c', '<p>보세요</p>', [], 'normal', [
      { base64: 'AAA', type: 'image/png', width: 1200, height: 600 },
      { base64: 'BBB', type: 'image/jpeg', width: 100, height: 50 }
    ]);
    expect(calls[0].body.content).toBe(
      '<p>보세요</p><p><img src="../hostedContents/1/$value" alt="그림" width="360" height="180" style="width:360px;height:180px"></p>' +
        '<p><img src="../hostedContents/2/$value" alt="그림" width="100" height="50" style="width:100px;height:50px"></p>'
    );
    expect(calls[0].hostedContents).toEqual([
      { '@microsoft.graph.temporaryId': '1', contentBytes: 'AAA', contentType: 'image/png' },
      { '@microsoft.graph.temporaryId': '2', contentBytes: 'BBB', contentType: 'image/jpeg' }
    ]);
    calls.length = 0;
    await postChatMessage(ok as never, 'c', 'x', []);
    expect(calls[0].hostedContents).toBeUndefined();
  });

  it('카드를 보내고, 카드를 안 받으면 글로 보낸다', async () => {
    const calls: { body: { content: string }; attachments?: { id: string; contentType: string; content: string }[] }[] = [];
    const ok = {
      call: async (_m: string, _p: string, b: unknown) => {
        calls.push(b as never);
      }
    };
    expect(await postCardMessage(ok as never, 'c', { type: 'AdaptiveCard' }, '<p>글</p>')).toBe('card');
    const a = calls[0].attachments![0];
    expect(a.contentType).toBe('application/vnd.microsoft.card.adaptive');
    expect(calls[0].body.content).toBe(`<attachment id="${a.id}"></attachment>`);
    expect(JSON.parse(a.content)).toEqual({ type: 'AdaptiveCard' });
    calls.length = 0;
    const noCard = {
      call: async (_m: string, _p: string, b: { attachments?: unknown[] }) => {
        calls.push(b as never);
        if (b.attachments) throw Object.assign(new Error('Bad Request'), { status: 400 });
      }
    };
    expect(await postCardMessage(noCard as never, 'c', { type: 'AdaptiveCard' }, '<p>글</p>')).toBe('html');
    expect(calls[1].body.content).toBe('<p>글</p>');
  });

  it('받은 카드에서 글과 링크를 뽑는다', () => {
    const card = {
      type: 'AdaptiveCard',
      body: [
        { type: 'TextBlock', text: '📊 투표' },
        { type: 'TextBlock', text: '질문' },
        { type: 'Container', items: [{ type: 'TextBlock', text: '1. 월' }] }
      ],
      actions: [
        { type: 'Action.OpenUrl', title: '투표하기', url: 'https://l' },
        { type: 'Action.OpenUrl', title: '나쁜', url: 'ftp://x' },
        { type: 'Action.Submit', title: '보내기' }
      ]
    };
    const m = toMsg({
      id: '1',
      createdDateTime: 'x',
      messageType: 'message',
      body: { contentType: 'html', content: '<attachment id="a"></attachment>' },
      attachments: [{ id: 'a', contentType: 'application/vnd.microsoft.card.adaptive', content: JSON.stringify(card) }]
    });
    expect(m.cards).toEqual([{ lines: ['📊 투표', '질문', '1. 월'], links: [{ title: '투표하기', url: 'https://l' }] }]);
    expect(cardOf('{깨진')).toBeUndefined();
    expect(previewText('<attachment id="a"></attachment>')).toBe('📎 첨부·카드');
    expect(previewText('<p>안녕</p><attachment id="a"></attachment>')).toBe('안녕');
    expect(toMsg({ id: '2', createdDateTime: 'x' }).cards).toBeUndefined();
  });
});

describe('메시지 메뉴', () => {
  const base = { id: 'm1', createdDateTime: '2026-12-07T01:00:00Z', messageType: 'message', from: { user: { id: 'u2', displayName: '김선생' } }, body: { contentType: 'html', content: '<p>안녕 <img src="x"></p>' } };
  it('반응을 이모지별로 묶고 내 것을 표시', () => {
    const m = dc.toMsg(
      {
        ...base,
        reactions: [
          { reactionType: 'like', user: { user: { id: 'me', displayName: '나' } } },
          { reactionType: '👍', user: { user: { id: 'u2', displayName: '김선생' } } },
          { reactionType: '😮', user: { user: { id: 'u2' } } }
        ]
      },
      'me'
    );
    expect(m.reactions).toEqual([
      { emoji: '👍', count: 2, mine: true, names: ['나', '김선생'] },
      { emoji: '😮', count: 1, mine: false, names: [] }
    ]);
    expect(dc.toMsg(base).reactions).toBeUndefined();
  });
  it('내 반응 켜고 끄기', () => {
    const on = dc.toggleReaction(undefined, '❤️', '나');
    expect(on).toEqual([{ emoji: '❤️', count: 1, mine: true, names: ['나'] }]);
    expect(dc.toggleReaction(on, '❤️', '나')).toEqual([]);
    const two = dc.toggleReaction([{ emoji: '👍', count: 1, mine: false, names: ['김'] }], '👍', '나');
    expect(two[0]).toEqual({ emoji: '👍', count: 2, mine: true, names: ['김', '나'] });
  });
  it('따옴표 회신 첨부를 읽는다', () => {
    const m = dc.toMsg({
      ...base,
      attachments: [{ id: 'q', contentType: 'messageReference', content: JSON.stringify({ messageId: 'old', messagePreview: '원래 <b>글</b>', messageSender: { user: { displayName: '이선생' } } }) }]
    });
    expect(m.quotes).toEqual([{ from: '이선생', text: '원래 글', id: 'old' }]);
  });
  it('링크·전달·저장', () => {
    expect(dc.messageLink('19:a@unq.gbl.spaces', '123')).toBe('https://teams.microsoft.com/l/message/19%3Aa%40unq.gbl.spaces/123?context=%7B%22contextType%22%3A%22chat%22%7D');
    const m = dc.toMsg(base);
    const f = dc.forwardHtml({ ...m, files: [{ name: 'a<b>.hwp', url: 'https://x/a' }] }, '참고 <하세요>', '오전 10:00');
    expect(f).toContain('<p>참고 &lt;하세요&gt;</p>');
    expect(f).toContain('전달된 메시지</b> · 김선생 · 오전 10:00');
    expect(f).toContain('[그림]');
    expect(f).not.toContain('<img');
    expect(f).toContain('📄 <a href="https://x/a">a&lt;b&gt;.hwp</a>');
    const s = dc.savedOf(m, 'c1', 'u2', '김선생');
    expect(s).toMatchObject({ chatId: 'c1', msgId: 'm1', withId: 'u2', withName: '김선생', fromName: '김선생', text: '안녕' });
  });
  it('따옴표 회신: 되면 replyWithQuote, 400이면 인용 넣은 보통 메시지', async () => {
    const calls: { path: string; body: unknown }[] = [];
    let fail = false;
    const g = {
      call: async (_m: string, path: string, body: unknown) => {
        calls.push({ path, body });
        if (fail && path.indexOf('replyWithQuote') > 0) throw Object.assign(new Error('bad'), { status: 400 });
        return {};
      }
    };
    const chat = new dc.DirectChat(g as never, 'me');
    const q = dc.toMsg(base);
    expect(await chat.replyQuote('c1', q, '<p>네</p>')).toBe('quote');
    expect(calls[0]).toEqual({ path: '/chats/c1/messages/replyWithQuote', body: { messageIds: ['m1'], replyMessage: { body: { contentType: 'html', content: '<p>네</p>' } } } });
    fail = true;
    calls.length = 0;
    expect(await chat.replyQuote('c1', q, '<p>네</p>')).toBe('plain');
    expect(calls[1].path).toBe('/chats/c1/messages');
    expect(JSON.stringify(calls[1].body)).toContain('<blockquote><b>김선생</b>');
  });
});
