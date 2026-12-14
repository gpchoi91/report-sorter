/**
 * 선생님께 채팅 보내기(chat) 오류 상황 회귀 테스트(점검 보고서 /probe-reports/chat.md 번호).
 */
import { TextDecoder as TD, TextEncoder as TE } from 'util';
import { chatFailText, chatSizeProblem, longestName, mayHaveArrived, MAX_CHAT_HTML, MAX_CHAT_IMAGES } from './limits';
import { MAX_BYTES } from './chatImage';
import { personalizeHtml, safeChatHtml, editorHtml } from '../components/safeHtml';
import { IPollState, PollStore, canSeeResults, draftProblem as pollProblem, isOpen, makePoll, myVote, pollCard, pollHtml, tally, voteFile } from './poll';
import { draftProblem as meetProblem, eventBody, localStamp, meetingHtml, meetingWhen } from './meeting';
import { postCardMessage, postChatMessage, friendlyError } from './graph';
import { forwardHtml, toMsg } from './directChat';

Object.assign(global, { TextEncoder: TE, TextDecoder: TD });
const enc = (s: string): number => new TextEncoder().encode(s).length;

// ---------------------------------------------------------------- 메시지 크기
describe('chat: 크기 한도', () => {
  it('한글 8000자(24000바이트)는 통과, 8001자는 막는다', () => {
    expect(chatSizeProblem('가'.repeat(8000))).toBeUndefined();
    expect(chatSizeProblem('가'.repeat(8001))).toMatch(/너무 깁니다/);
  });

  it('#8 {이름}은 가장 긴 받는 분 이름으로 바꾼 글로 잰다(화면이 이렇게 검사)', () => {
    const body = '<p>{이름}</p>'.repeat(1400);
    expect(chatSizeProblem(body)).toBeUndefined(); // 바꾸기 전에는 한도 안
    const longest = longestName(['김철수', 'Alexander Hamilton Jr.', '이영희']);
    expect(longest).toBe('Alexander Hamilton Jr.');
    expect(enc(personalizeHtml(body, longest))).toBeGreaterThan(MAX_CHAT_HTML);
    expect(chatSizeProblem(personalizeHtml(body, longest))).toMatch(/너무 깁니다/);
  });

  it('#10 그림 한 장 한도(prepareImage)와 보낼 때 합계 한도(base64)가 맞는다', () => {
    const base64Len = Math.ceil((MAX_BYTES / 3)) * 4; // 2.5MB 그림의 base64 길이
    // prepareImage는 2.5MB 이하면 그대로 받아 주는데 보낼 때 chatSizeProblem이 막는다
    const prob = chatSizeProblem('x', [{ base64: 'A'.repeat(base64Len) } as never]);
    expect(base64Len).toBeLessThanOrEqual(MAX_CHAT_IMAGES); // 실패 = 불일치
    expect(prob).toBeUndefined();
  });

  it('#10 그림 한 장이 너무 크면 "그림 수를 줄이라" 대신 더 작은 그림을 붙이라고 한다', () => {
    const p = chatSizeProblem('x', [{ base64: 'A'.repeat(MAX_CHAT_IMAGES + 1) } as never]);
    expect(p).toMatch(/더 작은 그림/);
    expect(p).not.toMatch(/그림 수를/);
    const two = chatSizeProblem('x', [{ base64: 'A'.repeat(MAX_CHAT_IMAGES / 2 + 1) }, { base64: 'A'.repeat(MAX_CHAT_IMAGES / 2 + 1) }] as never);
    expect(two).toMatch(/그림 수를 줄이거나/);
  });

  it('첨부 0바이트·초과 파일은 이름과 함께 막는다', () => {
    expect(chatSizeProblem('x', [], [{ name: 'a.hwp', size: 0 }])).toMatch(/a\.hwp/);
    expect(chatSizeProblem('x', [], [{ name: 'big.zip', size: 300 * 1024 * 1024 }])).toMatch(/big\.zip/);
  });
});

// ---------------------------------------------------------------- HTML 붙여넣기·표시
describe('chat: HTML 위험 태그', () => {
  it('받은 메시지: script·iframe·onerror·javascript: 링크·style 제거', () => {
    const out = safeChatHtml(
      '<p onclick="x()">a<script>alert(1)</script><iframe src="//e"></iframe><img src=x onerror="alert(1)"><a href="javascript:alert(1)">l</a><a href="https://ok.kr">ok</a><svg onload=alert(1)><circle/></svg><style>*{}</style></p>'
    );
    expect(out).not.toMatch(/script|iframe|onerror|onclick|javascript:|<svg|<style|onload/i);
    expect(out).toMatch(/href="https:\/\/ok\.kr"/);
  });

  it('받은 메시지: 외부 http(비 https) 그림·data: 그림은 src가 사라진다', () => {
    const out = safeChatHtml('<img src="http://evil/x.png"><img src="data:image/svg+xml;base64,AAA"><img src="https://graph.microsoft.com/v1.0/chats/1/messages/2/hostedContents/3/$value">');
    expect(out).not.toMatch(/src="http:/);
    expect(out).not.toMatch(/data:/);
    expect(out).toMatch(/data-hosted/);
  });

  it('받은 메시지: https 외부 그림은 바로 불러오지 않고 누르면 여는 링크로 바뀐다(M-21 추적 그림 막기)', () => {
    const out = safeChatHtml('<img src="https://tracker.example/p.gif" alt="표">');
    expect(out).not.toMatch(/<img/);
    expect(out).toMatch(/<a href="https:\/\/tracker\.example\/p\.gif"[^>]*>🖼 바깥 그림 열기\(표\)<\/a>/);
  });

  it('받은 메시지: 앱이 보낸 data: 그림(png·jpeg·gif)은 그대로, svg data는 뺀다(M-21)', () => {
    expect(safeChatHtml('<img src="data:image/png;base64,iVBORw0KGgo=">')).toMatch(/src="data:image\/png;base64,iVBORw0KGgo="/);
    expect(safeChatHtml('<img src="data:image/svg+xml;base64,AAA">')).not.toMatch(/data:/);
    expect(safeChatHtml('<img src="data:image/png;base64,AA\"onerror=x">')).not.toMatch(/onerror/);
  });

  it('보낼 글: 입력 칸 HTML에서 script·img·style·onclick 제거, javascript: 링크는 글만 남김', () => {
    const out = editorHtml('<div onclick="x()"><b>굵게</b><script>1</script><img src=x><a href="javascript:alert(1)">링크</a><a href="https://a.kr" style="x">ok</a></div>');
    expect(out).not.toMatch(/script|<img|javascript:|onclick|style/i);
    expect(out).toMatch(/굵게/);
    expect(out).toMatch(/<a href="https:\/\/a\.kr">ok<\/a>/);
  });

  it('{이름}에 들어간 이름의 < & 는 이스케이프된다', () => {
    expect(personalizeHtml('<p>{ 이름 }님</p>', '<b>김&철수</b>')).toBe('<p>&lt;b&gt;김&amp;철수&lt;/b&gt;님</p>');
  });

  it('#13 이름에 "$&"·"$\'" 같은 치환 기호가 있어도 그대로 들어간다', () => {
    expect(personalizeHtml('{이름}', '김$&철수')).toBe('김$&amp;철수');
    expect(personalizeHtml('a{이름}b', "x$'y$`z")).toBe("ax$'y$`zb");
  });

  it('전달 메시지: 보낸 사람 이름·파일명 이스케이프, 링크 속성 따옴표 이스케이프', () => {
    const m = toMsg({ id: '1', createdDateTime: '2026-12-07T01:00:00Z', messageType: 'message', from: { user: { id: 'u', displayName: '<img src=x onerror=1>' } }, body: { contentType: 'html', content: '<p>안녕</p>' }, attachments: [{ contentType: 'reference', contentUrl: 'https://sp/a"onmouseover="1', name: 'a<b>.hwp' }] });
    const h = forwardHtml(m, '', '오늘');
    expect(h).not.toMatch(/<img src=x/);
    expect(h).not.toMatch(/"onmouseover="/);
  });
});

// ---------------------------------------------------------------- 보내기 중 실패
describe('chat: 보내기 실패·중복', () => {
  it('#1 POST는 502/504/끊김에서 저절로 다시 보내지 않는다(서버가 이미 처리했을 수 있음)', async () => {
    let posted = 0;
    const g = {
      call: async (): Promise<unknown> => {
        posted++;
        throw Object.assign(new Error('504 Gateway Timeout'), { status: 504 });
      }
    };
    await expect(postChatMessage(g as never, 'c', '<p>안녕</p>', [])).rejects.toBeTruthy();
    expect(posted).toBe(1);
  });

  it('#1 응답이 끊긴 실패(502·504·연결 끊김)는 "이미 갔을 수 있음"으로 가려낸다', () => {
    expect(mayHaveArrived({ status: 504 })).toBe(true);
    expect(mayHaveArrived({ status: 502 })).toBe(true);
    expect(mayHaveArrived({ status: 0, code: 'network' })).toBe(true);
    expect(mayHaveArrived(new TypeError('Failed to fetch'))).toBe(true);
    expect(mayHaveArrived({ status: 429 })).toBe(false);
    expect(mayHaveArrived({ status: 403 })).toBe(false);
    expect(mayHaveArrived(undefined)).toBe(false);
    expect(chatFailText({ status: 504, message: 'Gateway Timeout' })).toMatch(/이미 갔을 수 있습니다/);
  });

  it('메시지는 갔는데 카드가 실패하면(투표) 메시지와 카드는 따로 보낸다(다시 보낼 때 메시지는 빼고 카드만)', async () => {
    const calls: string[] = [];
    const g = {
      call: async (_m: string, _p: string, b: { attachments?: unknown[] }): Promise<unknown> => {
        calls.push(b.attachments && b.attachments.length ? 'card' : 'msg');
        if (b.attachments && b.attachments.length) throw Object.assign(new Error('Too Many Requests'), { status: 429 });
        return {};
      }
    };
    await postChatMessage(g as never, 'c', '안내', []);
    await expect(postCardMessage(g as never, 'c', { a: 1 }, '<p>x</p>')).rejects.toBeTruthy();
    expect(calls).toEqual(['msg', 'card']);
  });

  it('#2 429로 끝내 실패하면 영어 원문 대신 한국어 안내', () => {
    const e = Object.assign(new Error('Too Many Requests'), { status: 429 });
    expect(chatFailText(e)).toBe(friendlyError(e));
    expect(chatFailText(e)).not.toMatch(/Too Many/);
    expect(chatFailText(e)).toMatch(/잠시/);
  });

  it('#3 채팅 만들기에서 403·404면 계정 문제일 수 있다고 알린다', () => {
    expect(chatFailText(Object.assign(new Error('Forbidden'), { status: 403 }), 'chat')).toMatch(/사용 중지/);
    expect(chatFailText(Object.assign(new Error('NotFound'), { status: 404 }), 'chat')).toMatch(/계정이 없거나/);
    expect(chatFailText(Object.assign(new Error('Forbidden'), { status: 403 }), 'send')).toMatch(/권한/);
    expect(chatFailText(Object.assign(new Error('Forbidden'), { status: 403 }), 'send')).not.toMatch(/Forbidden/);
  });
});

// ---------------------------------------------------------------- 투표
function memGraph(): { graph: never; files: { [p: string]: string } } {
  const files: { [p: string]: string } = {};
  const graph = {
    upload: async (_d: string, p: string, buf: ArrayBuffer | Uint8Array) => {
      files[p] = new TextDecoder().decode(buf as ArrayBuffer);
      return { id: p, name: p.split('/').pop() };
    },
    getItemByPath: async (_d: string, p: string) => {
      const any = Object.keys(files).some((k) => k === p || k.indexOf(`${p}/`) === 0);
      return any ? { id: p, name: p.split('/').pop(), folder: {} } : undefined;
    },
    listChildren: async (_d: string, id: string) => {
      const names: { [n: string]: boolean } = {};
      const out: { id: string; name: string; folder?: object }[] = [];
      Object.keys(files).forEach((k) => {
        if (k.indexOf(`${id}/`) !== 0) return;
        const rest = k.slice(id.length + 1);
        const nm = rest.split('/')[0];
        if (names[nm]) return;
        names[nm] = true;
        out.push({ id: `${id}/${nm}`, name: nm, ...(rest.indexOf('/') > 0 ? { folder: {} } : {}) });
      });
      return out;
    },
    downloadItem: async (it: { id: string }) => JSON.parse(files[it.id]),
    // updateJson(판 확인 저장)이 쓰는 내용 읽기·바꾸기(판은 흉내만)
    replaceContent: async (_d: string, id: string, buf: ArrayBuffer | Uint8Array) => {
      files[id] = new TextDecoder().decode(buf as ArrayBuffer);
      return { id, name: id.split('/').pop(), eTag: `e${Date.now()}` };
    },
    call: async (method: string, url: string) => {
      const m = /^\/drives\/[^/]+\/items\/(.+)\/content$/.exec(url);
      if (method === 'GET' && m) {
        if (files[m[1]] === undefined) throw Object.assign(new Error('not found'), { status: 404 });
        return JSON.parse(files[m[1]]);
      }
      return {};
    }
  };
  return { graph: graph as never, files };
}

describe('chat: 투표', () => {
  const me = { id: 'u0', name: '최나상', email: 'owner@x.kr' };
  const to = [
    { id: 'a', name: '김철수', email: 'a@x.kr' },
    { id: 'b', name: '이영희', email: 'b@x.kr' }
  ];
  const draft = { question: '언제?', options: ['월', '화'], multi: false, anonymous: false, showResults: true, includeMe: false };

  it('같은 사람 중복 선택·나 포함 중복은 한 명으로(받는 사람 이메일 대소문자 달라도)', () => {
    const p = makePoll({ ...draft, includeMe: true }, me, to.concat({ id: 'a2', name: '김철수', email: 'A@X.KR' }, { ...me, email: 'OWNER@x.kr' }));
    expect(p.to.map((x) => x.email.toLowerCase())).toEqual(['a@x.kr', 'b@x.kr', 'owner@x.kr']);
  });

  it('받는 사람 0명·나만 투표해도 만들어진다(받는 사람 0명이면 UI에서 📊 단추가 막힘)', () => {
    const p = makePoll({ ...draft, includeMe: true }, me, []);
    expect(p.to.length).toBe(1);
  });

  it('동시 투표: 두 사람이 동시에 투표해도 서로 덮어쓰지 않는다(사람별 파일)', async () => {
    const { graph, files } = memGraph();
    const store = new PollStore(graph, { driveId: 'd', path: 'cfg' } as never);
    const p = makePoll(draft, me, to);
    await store.save(p);
    await Promise.all([store.vote(p, { name: '김철수', email: 'a@x.kr' }, [0]), store.vote(p, { name: '이영희', email: 'b@x.kr' }, [1])]);
    expect(Object.keys(files).filter((k) => /응답/.test(k)).length).toBe(2);
    const s = (await store.reload(p.id)) as IPollState;
    expect(tally(s).counts).toEqual([1, 1]);
  });

  it('#16 마감(closed)된 투표는 화면이 마감 전 상태여도 저장하지 않고 알린다', async () => {
    const { graph } = memGraph();
    const store = new PollStore(graph, { driveId: 'd', path: 'cfg' } as never);
    const p = makePoll(draft, me, to);
    await store.save({ ...p, closed: true });
    // 투표자의 화면은 마감 전 상태(p)를 들고 있다
    await expect(store.vote(p, { name: '김철수', email: 'a@x.kr' }, [0])).rejects.toThrow(/마감/);
    const s = (await store.reload(p.id)) as IPollState;
    expect(s.votes.length).toBe(0); // 기대: 거절. 실제: 1
  });

  it('#16 마감일이 지난 투표는 저장하지 않는다', async () => {
    const { graph } = memGraph();
    const store = new PollStore(graph, { driveId: 'd', path: 'cfg' } as never);
    const p = makePoll({ ...draft, due: '2020-01-01' }, me, to);
    await store.save(p);
    expect(isOpen(p)).toBe(false);
    await expect(store.vote(p, { name: '김철수', email: 'a@x.kr' }, [0])).rejects.toThrow(/마감/);
    const s = (await store.reload(p.id)) as IPollState;
    expect(s.votes.length).toBe(0);
  });

  it('#16 지워진 투표에는 저장하지 않는다', async () => {
    const { graph } = memGraph();
    const store = new PollStore(graph, { driveId: 'd', path: 'cfg' } as never);
    const p = makePoll(draft, me, to);
    await expect(store.vote(p, { name: '김철수', email: 'a@x.kr' }, [0])).rejects.toThrow(/지워졌습니다/);
  });

  it('#18 마감·다시 알림은 최신 투표.json에 바꿀 칸만 고쳐 저장한다', async () => {
    const { graph } = memGraph();
    const store = new PollStore(graph, { driveId: 'd', path: 'cfg' } as never);
    const p = makePoll(draft, me, to);
    await store.save(p);
    // 다른 분(관리자)이 그사이 다시 알림
    await store.update(p, (cur) => ({ reminded: (cur.reminded || []).concat('2026-12-09T01:00:00Z') }));
    // 만든 분은 오래된 p로 마감
    const np = await store.update(p, () => ({ closed: true }));
    expect(np.closed).toBe(true);
    expect(np.reminded).toEqual(['2026-12-09T01:00:00Z']);
    const s = (await store.reload(p.id)) as IPollState;
    expect(s.p.closed).toBe(true);
    expect(s.p.reminded).toEqual(['2026-12-09T01:00:00Z']);
  });

  it('#19 받는 사람 아닌 사람의 응답 파일은 표·"투표한 분 수"에 넣지 않는다', async () => {
    const { graph } = memGraph();
    const store = new PollStore(graph, { driveId: 'd', path: 'cfg' } as never);
    const p = makePoll(draft, me, to);
    await store.save(p);
    await store.vote(p, { name: '외부', email: 'x@x.kr' }, [0]);
    await store.vote(p, { name: '김철수', email: 'a@x.kr' }, [0]);
    const s = (await store.reload(p.id)) as IPollState;
    expect(tally(s).voters).toBe(1);
    expect(tally(s).counts[0]).toBe(1);
    expect(tally(s).waiting.map((w) => w.name)).toEqual(['이영희']);
  });

  it('#19 응답 파일을 못 읽으면(손상·429) "투표함"으로 치지 않고 집계에서도 뺀다', async () => {
    const { graph, files } = memGraph();
    const store = new PollStore(graph, { driveId: 'd', path: 'cfg' } as never);
    const p = makePoll(draft, me, to);
    await store.save(p);
    files[`cfg/투표/${p.id}/${voteFile('a@x.kr')}`] = '{깨진 json';
    const s = (await store.reload(p.id)) as IPollState;
    expect(myVote(s, 'a@x.kr')).toBeUndefined();
    expect(s.votes.filter((v) => v.unread).length).toBe(1);
    expect(tally(s).voters).toBe(0);
    expect(tally(s).waiting.length).toBe(2);
  });

  it('#20 투표 질문·항목이 아주 길면 막고, 한도 안이면 카드가 Teams 한도(28KB) 안', () => {
    const long = { question: '가'.repeat(5000), options: Array.from({ length: 10 }, (_, i) => `${i}${'나'.repeat(2000)}`), multi: false, anonymous: false, showResults: true, includeMe: false };
    const p = makePoll(long, me, to);
    const size = enc(JSON.stringify(pollCard(p, 'https://x'))) ;
    expect(pollProblem(long) || size < 28000 ? 'ok' : `카드 ${size}바이트인데 막지 않음`).toBe('ok');
    expect(pollHtml(p).length).toBeGreaterThan(0);
    expect(pollProblem({ question: '가'.repeat(201), options: ['a', 'b'] })).toMatch(/질문이 너무 깁니다/);
    expect(pollProblem({ question: 'q', options: ['a', '나'.repeat(101)] })).toMatch(/항목이 너무 깁니다/);
    const max = { ...long, question: '가'.repeat(200), options: Array.from({ length: 10 }, (_, i) => `${i}${'나'.repeat(99)}`) };
    expect(pollProblem(max)).toBeUndefined();
    expect(enc(JSON.stringify(pollCard(makePoll(max, me, to), 'https://x')))).toBeLessThan(28000);
  });

  it('질문에 HTML 넣어도 카드 글·채팅 글에서 이스케이프', () => {
    const p = makePoll({ ...draft, question: '<script>x</script>&"' }, me, to);
    expect(pollHtml(p)).not.toMatch(/<script>/);
    expect(JSON.stringify(pollCard(p))).toContain('<script>x</script>'); // 카드는 JSON 글이라 문제 없음
  });

  it('항목이 같은 글(공백·대소문자만 다름)이면 막는다', () => {
    expect(pollProblem({ question: 'q', options: ['A', 'a'] })).toBeUndefined(); // 허용(낮음)
    expect(pollProblem({ question: 'q', options: ['A', ' A '] })).toMatch(/같은 항목/);
  });

  it('마감 날짜 경계: 오늘이 마감일이면 열려 있고 다음 날 닫힌다', () => {
    const p = makePoll({ ...draft, due: '2026-12-09' }, me, to);
    expect(isOpen(p, '2026-12-09')).toBe(true);
    expect(isOpen(p, '2026-12-10')).toBe(false);
  });

  it('마감 후 결과 공개: showResults면 마감 뒤 누구나, 아니면 만든 사람·관리자만', () => {
    const p = makePoll({ ...draft, due: '2026-12-01' }, me, to);
    const s: IPollState = { p, votes: [], full: true };
    expect(canSeeResults(s, 'a@x.kr', false, '2026-12-09')).toBe(true);
    expect(canSeeResults({ ...s, p: { ...p, showResults: false } }, 'a@x.kr', false, '2026-12-09')).toBe(false);
  });
});

// ---------------------------------------------------------------- 모임
describe('chat: 모임 예약', () => {
  const base = { title: '협의회', date: '2026-12-10', start: '15:00', minutes: 30, online: true };
  // 모임 시각은 한국 시각이므로 기기 시간대와 상관없이 한국 시각으로 정한 순간(M-43)
  const now = new Date('2026-12-09T10:00:00+09:00');

  it('과거 시각·어제 날짜는 막고, 1분 이내 지난 것은 통과', () => {
    expect(meetProblem({ ...base, date: '2026-12-08' }, now)).toMatch(/지난/);
    expect(meetProblem({ ...base, date: '2026-12-09', start: '10:00' }, new Date('2026-12-09T10:00:30+09:00'))).toBeUndefined();
    expect(meetProblem({ ...base, date: '2026-12-09', start: '09:00' }, now)).toMatch(/지난/);
  });

  it('#25 자정을 넘는 모임(23:30+90분): 끝 시각이 다음 날로 만들어지고 안내문에 "다음 날"', () => {
    const d = { ...base, start: '23:30', minutes: 90 };
    const b = eventBody(d, []) as { end: { dateTime: string } };
    expect(b.end.dateTime).toBe('2026-12-11T01:00:00');
    expect(meetingWhen(d)).toBe('12월 10일(목) 23:30~다음 날 01:00');
    expect(meetingWhen({ ...d, start: '15:00', minutes: 30 })).toBe('12월 10일(목) 15:00~15:30');
  });

  it('#26 제목이 255자를 넘으면 막는다(Graph subject 한도 255)', () => {
    expect(meetProblem({ ...base, title: '가'.repeat(256) }, now)).toMatch(/제목이 너무 깁니다/);
    expect(meetProblem({ ...base, title: '가'.repeat(255) }, now)).toBeUndefined();
  });

  it('#26 모임 시간이 하루(1440분)를 넘으면 막는다', () => {
    expect(meetProblem({ ...base, minutes: 5000 }, now)).toMatch(/하루/);
    expect(meetProblem({ ...base, minutes: 1440 }, now)).toBeUndefined();
  });

  it('종일 모임 개념이 없다: isAllDay 없이 시각 지정만(안내)', () => {
    const b = eventBody(base, []) as Record<string, unknown>;
    expect(b.isAllDay).toBeUndefined();
  });

  it('시간대: 항상 KST로 보내고 브라우저 시간대와 무관하게 같은 문자열', () => {
    expect(localStamp('2026-03-08', 14 * 60 + 5)).toBe('2026-03-08T14:05:00');
    const b = eventBody(base, [{ name: 'A', email: 'a@x' }]) as { start: { timeZone: string } };
    expect(b.start.timeZone).toBe('Korea Standard Time');
  });

  it('메모·제목의 HTML은 이스케이프', () => {
    const h = meetingHtml({ d: { ...base, title: '<b>x</b>', note: '<script>1</script>\n줄' }, joinUrl: 'https://t/"x' });
    expect(h).not.toMatch(/<script>|<b>x<\/b>/);
    expect(h).not.toMatch(/href="https:\/\/t\/"x"/);
  });
});

describe('chat: 1회차 검토 반영(I1·I15·D2)', () => {
  /* eslint-disable @typescript-eslint/no-require-imports */
  const fs = require('fs') as typeof import('fs');
  const path = require('path') as typeof import('path');
  /* eslint-enable @typescript-eslint/no-require-imports */
  const comp = (f: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components', f), 'utf8');
  const direct = comp('DirectChatView.tsx');
  const sendOne = direct.slice(direct.indexOf('const sendOne = async'), direct.indexOf('const notifyOne ='));

  it('I1 투표·모임과 함께 보내는 메시지가 실패하면 입력 칸·첨부를 비우지 않는다(메시지가 간 뒤에만 비움)', () => {
    expect(sendOne.length).toBeGreaterThan(100);
    // 메시지를 보낸 바로 뒤에서만 비운다
    expect(sendOne).toMatch(/await dc\.send\(cid, html, att, imp, imgs\);[\s\S]*?needMsg = false;\s*clearSent\(\);/);
    // 결과와 상관없이 비우던 꼴이 없어야 한다
    expect(sendOne).not.toMatch(/if \(withMessage\) \{\s*if \(editor\.current\) editor\.current\.clear\(\);/);
    // 다시 보내기 전에 새로 쓴 글은 지운다면 안 된다(보낸 글과 같을 때만 비움)
    expect(sendOne).toContain('editor.current.getHtml() === html');
  });

  it('I15 응답이 끊긴 실패(504)는 "갔을 수 있음" 한 문장만 보이고 friendlyError 문구를 덧붙이지 않는다', () => {
    const t = chatFailText({ status: 504, message: 'Gateway Timeout' });
    expect(t).toBe('응답이 끊겼습니다. 이미 갔을 수 있습니다');
    expect(t).not.toContain(friendlyError({ status: 504, message: 'Gateway Timeout' }));
    expect(direct).not.toMatch(/다시 보내 주세요\. \(\$\{friendlyError\(e\)\}\)/);
    // 여러 명 보내기 결과: 갔을 수 있는 분은 '보내지 못했습니다' 목록에 다시 넣지 않는다
    const send = comp('SendChatView.tsx');
    expect(send).toContain('failIds.filter((id) => !status[id].maybe).map(');
  });

  it('D2 여러 명 보내기 확인창: 첫 줄 한 문장 + 참고는 • 줄, 단추는 보내기/그래도 보내기', () => {
    const send = comp('SendChatView.tsx');
    expect(send).toContain("...askNotes.map((n) => `• ${n}`)].join('\\n')");
    expect(send).toContain("maybe.length ? '그래도 보내기' : '보내기'");
  });
});

describe('chat: 2회차 검토 반영(C15·D 낮음 말투)', () => {
  /* eslint-disable @typescript-eslint/no-require-imports */
  const fs = require('fs') as typeof import('fs');
  const path = require('path') as typeof import('path');
  /* eslint-enable @typescript-eslint/no-require-imports */
  const comp = (f: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components', f), 'utf8');
  it('C15 "보내 보십시오" 대신 합니다체 "보내 주세요"', () => {
    const d = comp('DirectChatView.tsx');
    expect(d).not.toContain('보십시오');
    expect(d).toContain('첫 메시지를 보내 주세요.');
  });
  it('보내기 단추·결과 문구의 사람 수는 "N명께"로 통일(에게 안 씀)', () => {
    ['SendChatView.tsx', 'PollView.tsx', 'PollSheet.tsx', 'MeetingSheet.tsx'].forEach((f) => {
      expect({ f, bad: /명에게/.test(comp(f)) }).toEqual({ f, bad: false });
    });
    expect(comp('SendChatView.tsx')).toContain('${sel.length}명께 보내기');
  });
});
