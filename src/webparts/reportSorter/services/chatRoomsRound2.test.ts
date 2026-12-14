/* eslint-disable @typescript-eslint/no-explicit-any */
// 2회차 고침(영역 4: 채팅·투표·회람·특별실) 시험. 이름·주소는 모두 지어낸 것
import { RoomStore, IBooking, bookableError, isBooker, endsOutOfOrder, MAX_AHEAD_DAYS } from './rooms';
import { PollStore, makePoll, pollIdFromArg, isPollGone, tally, IPollState } from './poll';
import { attachName, CircularStore, ICircular } from './circular';
import { sendInTurn, THROTTLE_STOP } from './sendLoop';
import { movableHtml, isHostedImageUrl, forwardHtml, IChatMsg } from './directChat';
import { bytesOf } from './chatImage';
import { matchHomeroom, loadTeacherList, clearTeacherCache, TEACHER_CACHE_MS } from './teachers';
import { addDays } from './duty';
import { TextEncoder as TE, TextDecoder as TD } from 'util';
import * as fs from 'fs';
import * as path from 'path';

Object.assign(global, { TextEncoder: TE, TextDecoder: TD });

const src = (f: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/', f), 'utf8');

/** 메모리 속 가짜 Graph(경로 = id). 폴더 목록, 내용 읽기·바꾸기(eTag), 실패 끼워 넣기 */
class MemGraph {
  public files: { [p: string]: { body: string; etag: number } } = {};
  /** 이 경로에 쓰려 하면 네트워크 오류 */
  public failWrite?: (p: string) => boolean;
  /** 이 경로를 읽으려 하면 오류 */
  public failRead?: (p: string) => boolean;
  public async getItemByPath(_d: string, p: string): Promise<any> {
    if (this.files[p]) return { id: p, name: p.split('/').pop(), eTag: String(this.files[p].etag) };
    return Object.keys(this.files).some((k) => k.indexOf(`${p}/`) === 0) ? { id: p, name: p.split('/').pop(), folder: {} } : undefined;
  }
  public async childAt(d: string, _f: string, rel: string): Promise<any> {
    return this.getItemByPath(d, rel);
  }
  public async listChildren(_d: string, id: string): Promise<any[]> {
    const seen: { [n: string]: boolean } = {};
    const out: any[] = [];
    Object.keys(this.files).forEach((k) => {
      if (k.indexOf(`${id}/`) !== 0) return;
      const rest = k.slice(id.length + 1);
      const nm = rest.split('/')[0];
      if (seen[nm]) return;
      seen[nm] = true;
      out.push({ id: `${id}/${nm}`, name: nm, ...(rest.indexOf('/') > 0 ? { folder: {} } : {}) });
    });
    return out;
  }
  public async downloadItem(it: any): Promise<ArrayBuffer> {
    if (this.failRead && this.failRead(it.id)) throw Object.assign(new Error('read fail'), { status: 500 });
    return Uint8Array.from(new TextEncoder().encode(this.files[it.id].body)).buffer as ArrayBuffer;
  }
  public async upload(_d: string, p: string, data: ArrayBuffer, conflict: string): Promise<any> {
    if (this.failWrite && this.failWrite(p)) throw Object.assign(new Error('network'), { status: 503 });
    if (conflict === 'fail' && this.files[p]) throw Object.assign(new Error('exists'), { status: 409 });
    this.files[p] = { body: new TextDecoder().decode(data), etag: 1 };
    return { id: p, name: p.split('/').pop(), eTag: '1', webUrl: `https://x.sharepoint.com/${p}` };
  }
  public async replaceContent(_d: string, id: string, data: ArrayBuffer, etag?: string): Promise<any> {
    if (this.failWrite && this.failWrite(id)) throw Object.assign(new Error('network'), { status: 503 });
    const f = this.files[id];
    if (!f) throw Object.assign(new Error('gone'), { status: 404 });
    if (etag && etag !== String(f.etag)) throw Object.assign(new Error('precondition'), { status: 412 });
    f.body = new TextDecoder().decode(data);
    f.etag++;
    return { id, name: id.split('/').pop(), eTag: String(f.etag) };
  }
  public async call(method: string, url: string, body?: ArrayBuffer, headers?: { [k: string]: string }): Promise<any> {
    const m = /^\/drives\/[^/]+\/items\/(.+?)(\/content)?$/.exec(url);
    const id = m ? m[1] : '';
    if (method === 'GET' && m && m[2]) {
      if (!this.files[id]) throw Object.assign(new Error('nf'), { status: 404 });
      return Uint8Array.from(new TextEncoder().encode(this.files[id].body)).buffer;
    }
    if (method === 'PUT' && m && m[2]) {
      if (this.failWrite && this.failWrite(id)) throw Object.assign(new Error('network'), { status: 503 });
      const f = this.files[id];
      if (headers && headers['If-Match'] && headers['If-Match'] !== '*' && headers['If-Match'] !== String(f.etag))
        throw Object.assign(new Error('precondition'), { status: 412 });
      f.body = new TextDecoder().decode(body as ArrayBuffer);
      f.etag++;
      return { id, eTag: String(f.etag) };
    }
    if (method === 'DELETE') {
      Object.keys(this.files).forEach((k) => (k === id || k.indexOf(`${id}/`) === 0) && delete this.files[k]);
      return {};
    }
    return {};
  }
}

const LOC = { driveId: 'd', path: 'cfg' } as any;
const roomsOf = (g: MemGraph, settings?: any): RoomStore => {
  const s = new RoomStore(g as any, LOC);
  s.today = () => '2026-12-09';
  s.settings = settings;
  return s;
};
const bk = (by: string, email: string, id?: string, at = '2026-12-09T01:00:00.000Z'): IBooking => ({ by, byEmail: email, ...(id ? { byId: id } : {}), what: '수업', at });
const roomRel = (room: string, week: string): string => `cfg/특별실 예약/${room}/${week}.json`;

// ---------------------------------------------------------------- 특별실

describe('특별실 2회차', () => {
  it('M-7 반복 예약 중 뒤 주에서 네트워크 오류가 나면 앞 주 예약도 되돌린다', async () => {
    const g = new MemGraph();
    const s = roomsOf(g);
    // 셋째 주 파일 쓰기만 실패
    g.failWrite = (p) => p.indexOf('2026-12-21') >= 0;
    const slots = ['2026-12-10', '2026-12-17', '2026-12-24'].map((date) => ({ date, period: 2 }));
    await expect(s.bookAll('r1', slots, bk('가선생', 'ga@s.kr'))).rejects.toThrow();
    g.failWrite = undefined;
    for (const w of ['2026-12-07', '2026-12-14', '2026-12-21']) expect(Object.keys((await s.week('r1', w)).slots)).toEqual([]);
  });

  it('M-8 교시 범위·쓰는 일 길이·없는 특별실을 거부한다', async () => {
    const g = new MemGraph();
    const s = roomsOf(g, { list: [{ id: 'r1', name: '과학실' }], periods: 7 });
    await expect(s.book('r1', '2026-12-10', 8, bk('가', 'ga@s.kr'))).rejects.toThrow(/1~7교시/);
    await expect(s.book('r1', '2026-12-10', 1.5, bk('가', 'ga@s.kr'))).rejects.toThrow(/교시/);
    await expect(s.book('r1', '2026-12-10', 2, { ...bk('가', 'ga@s.kr'), what: 'x'.repeat(101) })).rejects.toThrow(/100자/);
    await expect(s.book('nope', '2026-12-10', 2, bk('가', 'ga@s.kr'))).rejects.toThrow(/특별실이 없습니다/);
    await s.book('r1', '2026-12-10', 2, bk('가', 'ga@s.kr'));
  });

  it('M-9 지난 날 예약은 취소하지 않는다(관리 작업만 allowPast)', async () => {
    const g = new MemGraph();
    const s = roomsOf(g);
    s.today = () => '2026-12-08';
    await s.book('r1', '2026-12-08', 3, bk('가', 'ga@s.kr'));
    s.today = () => '2026-12-09';
    await expect(s.cancel('r1', '2026-12-08', 3)).rejects.toThrow(/지난 날/);
    const r = await s.cancel('r1', '2026-12-08', 3, undefined, { allowPast: true });
    expect(r.removed).toBe(true);
  });

  it('M-27 약 6달보다 먼 날은 예약하지 않는다', () => {
    expect(bookableError(addDays('2026-12-09', MAX_AHEAD_DAYS + 7), '2026-12-09')).toMatch(/너무 먼 날/);
    expect(bookableError('2027-02-31', '2026-12-09')).toMatch(/없는 날짜/);
    expect(bookableError('2027-01-05', '2026-12-09')).toBeUndefined();
  });

  it('M-28 계정 이메일이 바뀌어도 id가 같으면 내 예약(겹침 아님·취소 가능)', async () => {
    const g = new MemGraph();
    const s = roomsOf(g);
    await s.book('r1', '2026-12-10', 2, bk('가', 'old@s.kr', 'u1'));
    expect(isBooker({ byEmail: 'old@s.kr', byId: 'u1' }, { email: 'new@s.kr', id: 'u1' })).toBe(true);
    expect(isBooker({ byEmail: 'old@s.kr' }, { email: 'new@s.kr', id: 'u1' })).toBe(false);
    await s.book('r1', '2026-12-10', 2, bk('가', 'new@s.kr', 'u1')); // 겹침으로 보지 않음
    const r = await s.cancel('r1', '2026-12-10', 2, { byEmail: 'new@s.kr', byId: 'u1' });
    expect(r.removed).toBe(true);
  });

  it('M-16·M-41 weeksIn: 있는 주 파일만 읽고, 읽지 못한 주는 따로 알린다', async () => {
    const g = new MemGraph();
    const s = roomsOf(g);
    await s.book('r1', '2026-12-10', 2, bk('가', 'ga@s.kr'));
    await s.book('r1', '2027-01-07', 2, bk('가', 'ga@s.kr'));
    await s.book('r1', '2027-03-04', 2, bk('가', 'ga@s.kr'));
    g.failRead = (p) => p === roomRel('r1', '2027-01-04');
    const r = await s.weeksIn('r1', '2026-12-07', '9999-12-31');
    expect(r.weeks.map((w) => w.week)).toEqual(['2026-12-07', '2027-03-01']);
    expect(r.failed).toEqual(['2027-01-04']);
    expect(await s.weeksIn('none', '2026-12-07', '9999-12-31')).toEqual({ weeks: [], failed: [] });
  });

  it('M-26 교시 끝 시각 순서 확인', () => {
    expect(endsOutOfOrder(['09:40', '10:40', '', '10:30', '12:00'])).toEqual([3]);
    expect(endsOutOfOrder(['09:40', '09:40'])).toEqual([1]);
    expect(endsOutOfOrder(['', '', ''])).toEqual([]);
  });
});

// ---------------------------------------------------------------- 투표

describe('투표 2회차', () => {
  const me = { id: 'u0', name: '나선생', email: 'me@s.kr' };
  const to = [
    { id: 'a', name: '가선생', email: 'a@s.kr' },
    { id: 'b', name: '나다선생', email: 'b@s.kr' }
  ];
  const draft = { question: '언제?', options: ['월', '화'], multi: false, anonymous: false, showResults: true, includeMe: false };

  it('M-24 같은 초에 만든 투표도 번호가 겹치지 않는다', () => {
    const now = new Date(2026, 11, 9, 9, 0, 0);
    const a = makePoll(draft, me, to, now, 'aaa');
    const b = makePoll(draft, me, to, now, 'bbb');
    expect(a.id).not.toBe(b.id);
  });

  it('점이 든 계정 이름의 투표 번호도 바로가기에서 읽는다', () => {
    expect(pollIdFromArg('poll:20261209-090000-kim.na-abc')).toBe('20261209-090000-kim.na-abc');
  });

  it('M-10·M-6 list(keep, me): 나에게 온 투표만 모으고 내 응답만 내용까지 읽는다', async () => {
    const g = new MemGraph();
    const store = new PollStore(g as any, LOC);
    // 남의 투표 여러 개 + 나에게 온 오래된 투표 하나
    const mineOld = makePoll(draft, { ...me, email: 'other@s.kr' }, [{ id: 'm', name: '나선생', email: 'me@s.kr' }], new Date(2026, 0, 1), 'old');
    await store.save(mineOld);
    for (let i = 0; i < 8; i++) await store.save(makePoll(draft, { ...me, email: 'other@s.kr' }, to, new Date(2026, 5, i + 1), `t${i}`));
    await store.vote(mineOld, { name: '나선생', email: 'me@s.kr' }, [1]);
    const r = await store.list(3, { keep: (s) => s.p.to.some((x) => x.email === 'me@s.kr'), me: 'me@s.kr' });
    expect(r.items.map((s) => s.p.id)).toEqual([mineOld.id]);
    const v = r.items[0].votes.find((x) => x.email === 'me@s.kr');
    expect(v && v.choices).toEqual([1]);
  });

  it('M-25·M-36 update: 판을 보고 저장하고, 지워진 투표는 다시 만들지 않는다', async () => {
    const g = new MemGraph();
    const store = new PollStore(g as any, LOC);
    const p = makePoll({ ...draft, due: '2026-12-01' }, me, to);
    await store.save(p);
    const np = await store.update(p, () => ({ closed: false, due: undefined }));
    expect(np.due).toBeUndefined();
    expect(JSON.parse(g.files[`cfg/투표/${p.id}/투표.json`].body).due).toBeUndefined();
    await store.remove(p.id);
    const e = await store.update(p, () => ({ closed: true })).catch((x) => x);
    expect(isPollGone(e)).toBe(true);
    expect(g.files[`cfg/투표/${p.id}/투표.json`]).toBeUndefined();
  });

  it('M-5 익명 투표 응답에는 이름을 넣지 않고, 정수 아닌 보기는 버린다(M-45)', async () => {
    const g = new MemGraph();
    const store = new PollStore(g as any, LOC);
    const p = makePoll({ ...draft, anonymous: true }, me, to);
    await store.save(p);
    await store.vote(p, { name: '가선생', email: 'a@s.kr' }, [1.5 as any, 0]);
    const body = JSON.parse(g.files[`cfg/투표/${p.id}/응답 a@s.kr.json`].body);
    expect(body.name).toBeUndefined();
    expect(body.choices).toEqual([0]);
    await expect(store.vote(p, { name: '가선생', email: 'a@s.kr' }, [7])).rejects.toThrow(/고른 항목이 없습니다/);
    const s = (await store.reload(p.id)) as IPollState;
    expect(tally(s).counts).toEqual([1, 0]);
  });
});

// ---------------------------------------------------------------- 회람

describe('회람 2회차', () => {
  it('M-35 첨부 이름의 .. 과 앞 점을 지운다', () => {
    expect(attachName('../../a.pdf')).not.toMatch(/\.\./);
    expect(attachName('.hidden')).not.toMatch(/^\./);
    expect(attachName('')).toBe('첨부');
  });

  it('M-10 list(keep): 남의 회람이 많아도 나에게 온 회람을 모은다', async () => {
    const g = new MemGraph();
    const store = new CircularStore(g as any, LOC);
    const c = (id: string, toEmail: string): ICircular => ({
      id,
      title: id,
      body: 'b',
      by: '가',
      byEmail: 'x@s.kr',
      byId: 'x',
      at: '2026-12-01T00:00:00Z',
      to: [{ id: 't', name: '받는분', email: toEmail }],
      files: []
    });
    await store.create(c('20260101-000000-x-aaa', 'me@s.kr'));
    for (let i = 0; i < 6; i++) await store.create(c(`2026060${i + 1}-000000-x-b${i}`, 'z@s.kr'));
    const r = await store.list(2, (s) => s.c.to.some((x) => x.email === 'me@s.kr'));
    expect(r.items.map((s) => s.c.id)).toEqual(['20260101-000000-x-aaa']);
    const old = await store.list(2);
    expect(old.items.length).toBe(2);
    expect(old.more).toBe(true);
  });
});

// ---------------------------------------------------------------- 보내기 반복(M-30)

describe('sendInTurn', () => {
  const busy = (): Error => Object.assign(new Error('busy'), { status: 429 });
  it(`요청이 많다는 답이 ${THROTTLE_STOP}번 잇달아 오면 남은 분께는 보내지 않는다`, async () => {
    const sent: number[] = [];
    const r = await sendInTurn([1, 2, 3, 4, 5, 6], async (x) => {
      if (x >= 2) throw busy();
      sent.push(x);
    });
    expect(r.ok).toEqual([1]);
    expect(r.failed.map((f) => f.item)).toEqual([2, 3, 4]);
    expect(r.skipped).toEqual([5, 6]);
    expect(r.stopped).toBe(true);
  });
  it('중간에 성공하면 다시 센다, 다른 오류는 세지 않는다', async () => {
    const r = await sendInTurn([1, 2, 3, 4, 5, 6], async (x) => {
      if (x === 3) return;
      if (x === 6) throw new Error('other');
      throw busy();
    });
    expect(r.stopped).toBe(false);
    expect(r.skipped).toEqual([]);
    expect(r.ok).toEqual([3]);
  });
});

// ---------------------------------------------------------------- 1:1 채팅

describe('1:1 채팅 2회차', () => {
  const msg = (html: string, files: { name: string; url: string }[] = []): IChatMsg =>
    ({ id: 'm1', html, fromName: '가선생', fromId: 'u1', at: '2026-12-09T01:00:00Z', files } as any);

  it('M-15 전달·인용 HTML에서 attachment·at 태그를 뺀다', () => {
    const h = movableHtml('<p>안녕 <at id="0">나선생</at></p><attachment id="abc"></attachment>');
    expect(h).not.toMatch(/<attachment|<at[\s>]/);
    expect(h).toMatch(/@나선생/);
    const f = forwardHtml(msg('<p>본문</p><attachment id="x"></attachment>', [{ name: '나쁜 파일', url: ['java', 'script:alert(1)'].join('') }]), '', '12/9');
    expect(f).not.toMatch(/javascript:/);
    expect(f).toMatch(/나쁜 파일/);
    expect(f).not.toMatch(/<attachment/);
  });

  it('M-22 받은 그림 주소는 이 대화 메시지의 hostedContents만 읽는다', () => {
    expect(isHostedImageUrl('https://graph.microsoft.com/v1.0/chats/19:a@thread.v2/messages/123/hostedContents/aGk=/$value')).toBe(true);
    expect(isHostedImageUrl('https://graph.microsoft.com/v1.0/me/messages')).toBe(false);
    expect(isHostedImageUrl('https://graph.microsoft.com/v1.0/chats/1/messages/2/hostedContents/3/$value?x=/users')).toBe(false);
  });

  it('M-20 data 주소 크기 계산', () => {
    expect(bytesOf(`data:image/jpeg;base64,${'A'.repeat(400)}`)).toBe(300);
  });

  it('M-13·M-14·M-34 화면: 보내기 잠금, 대화 확인, 선생님별 쓰던 글', () => {
    const v = src('components/DirectChatView.tsx');
    expect(v).toMatch(/sending\.current\) return;/);
    expect(v).toMatch(/curChat\.current === chatId && setMsgs/);
    expect(v).toMatch(/drafts\.current\[sel\.id\] = \{ html, files, pasted \}/);
    // 막힌 주소는 단추 모양이 아닌 흐린 글로(R1U-14)
    expect(v).not.toMatch(/<span key=\{a\.url\} className=\{styles\.pollCardBtn\}/);
    expect(v).not.toMatch(/<span key=\{f\.url\} className=\{styles\.dmFile\}/);
  });

  it('M-33 한글 조합 중 Enter는 보내지 않는다(keyCode 229)', () => {
    const v = src('components/ChatEditor.tsx');
    expect(v).toMatch(/e\.keyCode === 229/);
    expect(v).toMatch(/!isComposingKey\(native\)/);
    expect(v).toMatch(/onFiles\?: \(files: File\[\]\) => void/);
    expect(v).toMatch(/e\.key === 'Escape'/);
  });
});

// ---------------------------------------------------------------- 선생님 명단

describe('선생님 명단 2회차', () => {
  it('M-23 이메일 없는 담임은 같은 이름이 한 분일 때만 잇는다', () => {
    const ts = [
      { id: '1', name: '가선생', email: 'a1@s.kr' },
      { id: '2', name: '가선생', email: 'a2@s.kr' },
      { id: '3', name: '나선생', email: 'n@s.kr' }
    ] as any[];
    expect(matchHomeroom({ teacherName: '가선생' } as any, ts)).toBeUndefined();
    expect((matchHomeroom({ teacherName: '나선생' } as any, ts) || ({} as any)).id).toBe('3');
    expect((matchHomeroom({ teacherName: '가선생', teacherEmail: 'A2@s.kr' } as any, ts) || ({} as any)).id).toBe('2');
  });

  it('M-11 명단 캐시는 10분 뒤 다시 읽는다', async () => {
    clearTeacherCache();
    let n = 0;
    const graph = {
      listGroupUsers: async () => {
        n++;
        return [{ id: 'x', displayName: '가선생', mail: 'a@s.kr', userPrincipalName: 'a@s.kr', accountEnabled: true }];
      },
      call: async () => undefined
    } as any;
    const srcCfg = { groups: [{ mail: 'teachers@s.kr' }], include: [], exclude: [] };
    const t0 = 1000000;
    await loadTeacherList(graph, srcCfg, 'me@s.kr', t0);
    await loadTeacherList(graph, srcCfg, 'me@s.kr', t0 + 1000);
    expect(n).toBe(1);
    await loadTeacherList(graph, srcCfg, 'me@s.kr', t0 + TEACHER_CACHE_MS + 1);
    expect(n).toBe(2);
    clearTeacherCache();
  });

  it('M-39 강제로 넣는 교사도 사용 중지된 계정은 뺀다', async () => {
    clearTeacherCache();
    const graph = {
      listGroupUsers: async () => [],
      call: async (_m: string, url: string) =>
        /off/.test(url)
          ? { id: 'o', displayName: '떠난선생', mail: 'off@s.kr', userPrincipalName: 'off@s.kr', accountEnabled: false }
          : { id: 'k', displayName: '남은선생', mail: 'keep@s.kr', userPrincipalName: 'keep@s.kr', accountEnabled: true }
    } as any;
    const list = await loadTeacherList(graph, { groups: [{ mail: 'g@s.kr' }], include: [{ name: '떠난선생', email: 'off@s.kr' }, { name: '남은선생', email: 'keep@s.kr' }], exclude: [] }, 'me@s.kr');
    expect(list.map((t) => t.email)).toEqual(['keep@s.kr']);
    clearTeacherCache();
  });
});

// ---------------------------------------------------------------- 화면 글(소스 확인)

describe('화면 2회차', () => {
  it('M-29·M-30 여러 분께 보내는 화면에 창 닫기 경고·멈춤 규칙', () => {
    for (const f of ['PollView', 'CircularView', 'RoomsView', 'SurveyView', 'MeetingSheet']) expect(src(`components/${f}.tsx`)).toMatch(/useLeaveWarning\(/);
    for (const f of ['PollView', 'CircularView', 'RoomsView']) expect(src(`components/${f}.tsx`)).toMatch(/sendInTurn\(/);
    expect(src('components/SurveyView.tsx')).toMatch(/busyRun >= THROTTLE_STOP/);
  });
  it('M-36 결과 안내에 관리자, 마감일 지난 투표 다시 열기', () => {
    const v = src('components/PollView.tsx');
    expect(v).toMatch(/결과는 만든 분과 관리자만 봅니다/);
    expect(v).toMatch(/closed, due: undefined/);
    expect(v).toMatch(/POLL_GONE_MSG/);
  });
  it('M-38 감사 기록에 채팅 본문·모임 제목을 남기지 않는다', () => {
    expect(src('components/SendChatView.tsx')).not.toMatch(/text\.trim\(\)\.slice\(0, 40\)/);
    expect(src('components/MeetingSheet.tsx')).not.toMatch(/'모임 예약', attendees\.length, `\$\{d\.title\}/);
  });
  it('M-42·R1U-14 회람: 명단 실패를 빈 명단과 나누고, 막힌 첨부는 흐린 글', () => {
    const v = src('components/CircularView.tsx');
    expect(v).toMatch(/teachersErr/);
    expect(v).toMatch(/열 수 없는 주소라 막았습니다/);
    // 훅은 이른 return보다 먼저
    expect(v.indexOf('const [showAll, setShowAll]')).toBeLessThan(v.indexOf("if (!ctx.teachers) return <Spinner"));
  });
});
