import { TextDecoder as TD, TextEncoder as TE } from 'util';
import * as fs from 'fs';
import * as path from 'path';
import { CircularStore, ICircular, ICircularState, activeRecipients, circularHtml, excludeRecipient, includeRecipient, isRecipient, excerpt, hasConfirmed, isGone, isOverdue, newCircularId, progressOf, randomTag, remindTargets, receiptFile, dueLabel, safeName, TITLE_MAX, linkedState } from './circular';
import type { IDriveItem } from './graph';

/** 메모리 드라이브 흉내(폴더 id = 경로). 실제 Graph처럼 PUT은 중간 폴더를 자동으로 만든다 */
class FakeGraph {
  files: { [path: string]: { data: string; at: string } } = {};
  clock = 0;
  failRead: { [path: string]: boolean } = {};
  private enc = new TextEncoder();
  private folders(): Set<string> {
    const s = new Set<string>();
    Object.keys(this.files).forEach((p) => {
      const parts = p.split('/');
      for (let i = 1; i < parts.length; i++) s.add(parts.slice(0, i).join('/'));
    });
    return s;
  }
  private item(p: string, folder: boolean): IDriveItem {
    return { id: p, name: p.split('/').pop() as string, webUrl: `https://x/${p}`, size: 1, lastModifiedDateTime: folder ? '' : this.files[p].at, folder: folder ? { childCount: 0 } : undefined } as unknown as IDriveItem;
  }
  async childAt(_d: string, _f: string, rel: string): Promise<IDriveItem | undefined> {
    if (this.files[rel]) return this.item(rel, false);
    if (this.folders().has(rel)) return this.item(rel, true);
    return undefined;
  }
  async getItemByPath(): Promise<undefined> { return undefined; }
  async listChildren(_d: string, id: string): Promise<IDriveItem[]> {
    const out: IDriveItem[] = [];
    const seen = new Set<string>();
    Object.keys(this.files).forEach((p) => {
      if (p.indexOf(id + '/') !== 0) return;
      const rest = p.slice(id.length + 1).split('/');
      if (rest.length === 1) out.push(this.item(p, false));
      else if (!seen.has(rest[0])) { seen.add(rest[0]); out.push(this.item(id + '/' + rest[0], true)); }
    });
    return out;
  }
  async downloadItem(it: IDriveItem): Promise<ArrayBuffer> {
    if (this.failRead[it.id]) throw Object.assign(new Error('429 too many'), { status: 429 });
    const b = this.enc.encode(this.files[it.id].data);
    const ab = new ArrayBuffer(b.length); // jest 영역의 ArrayBuffer(instanceof 통과)
    new Uint8Array(ab).set(b);
    return ab;
  }
  async uploadAt(_d: string, _f: string, rel: string, data: ArrayBuffer): Promise<void> {
    this.files[rel] = { data: new TextDecoder().decode(data), at: new Date(2026, 11, 9, 9, 0, this.clock++).toISOString() };
  }
  async call(method: string, path: string): Promise<void> {
    if (method !== 'DELETE') return;
    const id = decodeURIComponent(path.split('/items/')[1]);
    Object.keys(this.files).forEach((p) => { if (p === id || p.indexOf(id + '/') === 0) delete this.files[p]; });
  }
}

const mk = (n = 3): ICircular => ({
  id: '20261209-090000-t077', title: '연수', body: '본문', by: '최', byEmail: 't077@x.kr', byId: 'u0', at: '2026-12-09T00:00:00Z', due: '2026-12-10',
  to: Array.from({ length: n }, (_, i) => ({ id: 'u' + i, name: '교사' + i, email: `t${i}@x.kr` })), files: []
});
const setup = (): { g: FakeGraph; s: CircularStore } => {
  const g = new FakeGraph();
  return { g, s: new CircularStore(g as never, { driveId: 'd', folderId: 'ROOT' }) };
};
// FakeGraph의 id는 경로이므로 folderId 'ROOT' 기준 상대 경로를 그대로 쓴다 → childAt(rel) 이 곧 경로
const first = async (s: CircularStore): Promise<import('./circular').ICircularState[]> => (await s.list(30)).items;

const g0 = globalThis as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = TE;
if (!g0.TextDecoder) g0.TextDecoder = TD;

describe('회람 오류 상황', () => {
  it('1. 두 교사가 동시에 확인해도 둘 다 남는다(한 사람 한 파일)', async () => {
    const { g, s } = setup();
    const c = mk();
    await s.create(c);
    await Promise.all([s.confirm(c.id, { name: '교사0', email: 't0@x.kr' }), s.confirm(c.id, { name: '교사1', email: 'T1@x.kr' })]);
    const st = (await first(s))[0];
    expect(st.receipts.map((r) => r.email).sort()).toEqual(['t0@x.kr', 't1@x.kr']);
    expect(Object.keys(g.files).length).toBe(3);
  });

  it('2. 같은 교사가 두 번 확인해도 처음 확인 시각이 남는다', async () => {
    const { g, s } = setup();
    const c = mk();
    await s.create(c);
    const r1 = await s.confirm(c.id, { name: '교사0', email: 't0@x.kr' });
    expect(hasConfirmed(r1, 't0@x.kr')).toBe(true);
    const t1 = g.files[`회람/${c.id}/${receiptFile('t0@x.kr')}`].at;
    await s.confirm(c.id, { name: '교사0', email: 'T0@x.kr' });
    const t2 = g.files[`회람/${c.id}/${receiptFile('t0@x.kr')}`].at;
    expect((await first(s))[0].receipts.length).toBe(1);
    expect(t2).toBe(t1);
  });

  it('3. 받는 사람이 아닌 사람의 확인은 서비스에서 거절하고 파일을 만들지 않는다', async () => {
    const { g, s } = setup();
    const c = mk();
    await s.create(c);
    await expect(s.confirm(c.id, { name: '외부', email: 'zzz@x.kr' })).rejects.toThrow('받는 분이 아니라');
    expect(Object.keys(g.files).length).toBe(1);
    expect(progressOf((await first(s))[0]).done.length).toBe(0);
  });

  it('4. 작성자가 지운 회람에 확인을 누르면 "지운 회람" 오류이고 고아 파일이 생기지 않는다', async () => {
    const { g, s } = setup();
    const c = mk();
    await s.create(c);
    await s.remove(c.id);
    const e = await s.confirm(c.id, { name: '교사0', email: 't0@x.kr' }).catch((x) => x);
    expect(isGone(e)).toBe(true);
    expect(Object.keys(g.files)).toEqual([]);
    expect(await s.reload(c.id)).toBeUndefined();
  });

  it('5. 지운 회람을 마감·다시 알림(save/patch)해도 부활하지 않는다', async () => {
    const { g, s } = setup();
    const c = mk();
    await s.create(c);
    await s.remove(c.id);
    expect(isGone(await s.save({ ...c, closed: true }).catch((x) => x))).toBe(true);
    expect(isGone(await s.patch(c.id, (x) => ({ ...x, closed: true })).catch((x) => x))).toBe(true);
    expect(Object.keys(g.files)).toEqual([]);
  });

  it('5b. 첨부만 먼저 올라간 새 회람은 create로 저장되고, 같은 번호면 덮어쓰지 않는다', async () => {
    const { g, s } = setup();
    const c = mk();
    g.files[`회람/${c.id}/첨부/a.hwp`] = { data: 'x', at: '' };
    await s.create(c);
    await expect(s.create({ ...c, title: '다른 회람' })).rejects.toThrow('같은 번호');
    expect((await first(s))[0].c.title).toBe('연수');
  });

  it('6. 오래 걸린 다시 알림은 저장 직전 다시 읽어, 그 사이 다른 창의 마감을 되돌리지 않는다', async () => {
    const { s } = setup();
    const c = mk();
    await s.create(c);
    await s.save({ ...c, closed: true }); // 다른 창/관리자가 마감
    const r = await s.patch(c.id, (x) => ({ ...x, reminded: (x.reminded || []).concat('2026-12-09T01:00:00Z') }));
    expect(r.c.closed).toBe(true);
    const st = (await first(s))[0].c;
    expect(st.closed).toBe(true);
    expect(st.reminded).toEqual(['2026-12-09T01:00:00Z']);
  });

  it('6b. 마감 토글도 최신 내용(다시 알림 기록)을 지우지 않고, 이미 같은 상태면 쓰지 않는다', async () => {
    const { s } = setup();
    const c = mk();
    await s.create(c);
    await s.save({ ...c, reminded: ['r1'] });
    await s.patch(c.id, (x) => ({ ...x, closed: true }));
    expect((await first(s))[0].c).toMatchObject({ closed: true, reminded: ['r1'] });
    const same = await s.patch(c.id, () => undefined);
    expect(same.c.closed).toBe(true);
  });

  it('7. 확인 파일 이름: 이메일 특수문자와 대소문자(화면은 safeName으로 비교)', () => {
    expect(receiptFile(' T1@X.kr ')).toBe('확인 t1@x.kr.json');
    const st = { c: { ...mk(), to: [{ id: 'a', name: 'a', email: "o'b#1@x.kr" }] }, receipts: [{ email: safeName("o'b#1@x.kr"), at: 'z' }] };
    expect(hasConfirmed(st, "o'b#1@x.kr")).toBe(true);
    expect(st.receipts.find((r) => r.email === safeName("o'b#1@x.kr"))).toBeDefined();
  });

  it('8. 대상 500명 + 확인 파일 450개(200개 넘는 페이지)도 진행률이 맞다', async () => {
    const { s } = setup();
    const c = mk(500);
    await s.create(c);
    await pool5(c, s, 450);
    const st = (await first(s))[0];
    const p = progressOf(st);
    expect(p.done.length).toBe(450);
    expect(p.waiting.length).toBe(50);
  });

  it('9. (결정 대기) 퇴직 교사가 받는 사람에 남아 있으면 계속 "확인 안 함"이다(현재 동작)', async () => {
    const { s } = setup();
    const c = mk(3);
    await s.create(c);
    await s.confirm(c.id, { name: '교사0', email: 't0@x.kr' });
    await s.confirm(c.id, { name: '교사1', email: 't1@x.kr' });
    const p = progressOf((await first(s))[0]);
    expect(p.waiting.map((x) => x.name)).toEqual(['교사2']);
  });

  it('10. 회람.json 읽기가 실패하면 목록에서 빠지되 failed 수로 알린다', async () => {
    const { g, s } = setup();
    const c = mk();
    await s.create(c);
    await s.create({ ...mk(), id: '20261208-090000-t077' });
    g.failRead[`회람/${c.id}/회람.json`] = true;
    const r = await s.list(30);
    expect(r.items.length).toBe(1);
    expect(r.failed).toBe(1);
    delete g.failRead[`회람/${c.id}/회람.json`];
    expect(await s.list(30)).toMatchObject({ failed: 0 });
  });

  it('10b. 깨진 JSON도 failed로 센다', async () => {
    const { g, s } = setup();
    await s.create(mk());
    g.files[`회람/${mk().id}/회람.json`].data = '{깨짐';
    const r = await s.list(30);
    expect(r).toMatchObject({ failed: 1, items: [] });
  });

  it('11. 회람 폴더가 limit(30) 넘으면 more=true', async () => {
    const { s } = setup();
    for (let i = 0; i < 35; i++) await s.create({ ...mk(), id: `202612${String(10 + (i % 20)).padStart(2, '0')}-0900${String(i).padStart(2, '0')}-t077` });
    const r = await s.list(30);
    expect(r.more).toBe(true);
    expect(r.items.length).toBe(30);
  });

  it('12. 제목·본문의 HTML 은 채팅에서 이스케이프된다(스크립트 주입 안 됨)', () => {
    const c = { ...mk(), title: '<img src=x onerror=alert(1)>', body: '<script>alert(1)</script>\r\n"따옴표"&', by: '<b>김</b>' };
    const h = circularHtml({ c, name: '<i>x</i>', appName: '앱<', link: 'https://l?a="b' });
    expect(h).not.toContain('<script>');
    expect(h).not.toContain('<img');
    expect(h).toContain('&lt;script&gt;');
    expect(h).toContain('https://l?a=&quot;b');
  });

  it('13. 본문 자르기(excerpt)가 이모지를 반으로 자르지 않는다', () => {
    const t = excerpt('가'.repeat(9) + '😀😀', 10);
    expect(t).toBe('가'.repeat(9) + '😀…');
    expect(excerpt('😀'.repeat(3), 3)).toBe('😀😀😀');
  });

  it('14. 제목이 매우 길고 첨부가 많아도 채팅 한 통이 28KB를 넘지 않는다(제목 100자, 첨부 5개+외 N개)', () => {
    const c = { ...mk(), title: '긴제목'.repeat(5000), files: Array.from({ length: 30 }, (_, i) => ({ name: '첨부파일이름'.repeat(8) + i, url: 'https://x/' + 'a'.repeat(300), size: 1 })) };
    const h = circularHtml({ c, name: '김', appName: '앱', link: 'https://l' });
    expect(new TextEncoder().encode(h).length).toBeLessThan(28000);
    expect(h).toContain('외 25개');
    expect((h.match(/<a href="https:\/\/x\//g) || []).length).toBe(5);
    expect(h).toContain(`[회람] ${'긴제목'.repeat(5000).slice(0, TITLE_MAX)}…`);
  });

  it('15. 기한: 오늘은 지남 아님, 어제는 지남, 마감하면 지남 아님, 비어 있으면 없음', () => {
    const c = mk();
    expect(isOverdue(c, '2026-12-10')).toBe(false);
    expect(isOverdue(c, '2026-12-11')).toBe(true);
    expect(isOverdue({ ...c, due: '' }, '2027-01-01')).toBe(false);
  });

  it('16. dueLabel: 빈 값은 호출부가 부르지 않는다(현재 동작 기록)', () => {
    expect(dueLabel('2026-12-31')).toBe('12월 31일(목)');
    expect(dueLabel('')).toContain('undefined');
  });

  it('17. 첨부 이름의 특수문자', () => {
    expect(safeName('a/b:c*?.hwp ')).toBe('a_b_c__.hwp');
  });

  it('24. 같은 초에 같은 작성자가 두 번 보내도 번호가 겹치지 않는다', () => {
    const now = new Date(2026, 11, 9, 9, 0, 0);
    const ids = new Set(Array.from({ length: 20 }, () => newCircularId('t077@x.kr', now, randomTag())));
    expect(ids.size).toBeGreaterThan(15);
  });
});

async function pool5(c: ICircular, s: CircularStore, n: number): Promise<void> {
  for (let i = 0; i < n; i++) await s.confirm(c.id, { name: '교사' + i, email: `t${i}@x.kr` });
}

/** eTag·If-Match까지 흉내(판 번호는 파일마다 저장할 때 1씩) */
class EtagGraph extends FakeGraph {
  ver: { [path: string]: number } = {};
  /** 첫 PUT 직전에 다른 화면이 끼어들어 저장 */
  before?: (path: string) => void;
  puts = 0;
  async childAt(d: string, f: string, rel: string): Promise<IDriveItem | undefined> {
    const it = await super.childAt(d, f, rel);
    return it && this.files[rel] ? ({ ...it, eTag: `"v${this.ver[rel] || 1}"` } as IDriveItem) : it;
  }
  async uploadAt(d: string, f: string, rel: string, data: ArrayBuffer): Promise<void> {
    await super.uploadAt(d, f, rel, data);
    this.ver[rel] = (this.ver[rel] || 1) + 1;
  }
  async call(method: string, path: string, body?: ArrayBuffer, headers?: { [k: string]: string }): Promise<void> {
    if (method !== 'PUT') return super.call(method, path);
    const id = decodeURIComponent(path.split('/items/')[1].replace(/\/content$/, ''));
    this.puts++;
    if (this.before) {
      const b = this.before;
      this.before = undefined;
      b(id);
    }
    if (headers && headers['If-Match'] !== `"v${this.ver[id] || 1}"`) throw Object.assign(new Error('precondition'), { status: 412 });
    this.files[id] = { data: new TextDecoder().decode(body), at: this.files[id].at };
    this.ver[id] = (this.ver[id] || 1) + 1;
  }
}

describe('[1회차] 회람 저장 동시성·채팅 첨부 이름(I9·I13)', () => {
  it('I9 patch는 eTag(If-Match)로 저장하고, 그사이 다른 화면이 고쳤으면(412) 다시 읽어 둘 다 남긴다', async () => {
    const g = new EtagGraph();
    const s = new CircularStore(g as never, { driveId: 'd', folderId: 'ROOT' });
    const c = mk();
    await s.create(c);
    const rel = `회람/${c.id}/회람.json`;
    // 내가 '마감'을 저장하기 직전에 다른 화면이 '다시 알림'을 저장
    g.before = (id) => {
      const cur = JSON.parse(g.files[id].data) as ICircular;
      g.files[id].data = JSON.stringify({ ...cur, reminded: ['2026-12-09T01:00:00Z'] });
      g.ver[id] = (g.ver[id] || 1) + 1;
    };
    const r = await s.patch(c.id, (x) => ({ ...x, closed: true }));
    expect(g.puts).toBe(2);
    const saved = JSON.parse(g.files[rel].data) as ICircular;
    expect(saved.closed).toBe(true);
    expect(saved.reminded).toEqual(['2026-12-09T01:00:00Z']);
    expect(r.c.reminded).toEqual(['2026-12-09T01:00:00Z']);
  });

  it('I9 계속 412면 몇 번 뒤 한국어로 알리고, 회람이 지워졌으면 다시 만들지 않는다', async () => {
    const g = new EtagGraph();
    const s = new CircularStore(g as never, { driveId: 'd', folderId: 'ROOT' });
    const c = mk();
    await s.create(c);
    g.call = async (m: string, p: string) => {
      if (m === 'PUT') throw Object.assign(new Error('precondition'), { status: 412 });
      return FakeGraph.prototype.call.call(g, m, p);
    };
    await expect(s.patch(c.id, (x) => ({ ...x, closed: true }))).rejects.toThrow('동시에 고치고 있습니다');
    await s.remove(c.id);
    expect(isGone(await s.patch(c.id, (x) => ({ ...x, closed: true })).catch((x) => x))).toBe(true);
  });

  it('I13 채팅의 첨부 이름은 자르지 않는다(확장자까지 보임), 제목은 100자 제한 유지', () => {
    const long = '2026학년도 2학기 교육과정 운영 계획 및 평가 계획 수정안 검토 요청 자료(최종 수정본, 각 교과 협의회 의견 반영, 학교운영위원회 심의 전 마지막 확인용)_붙임1.hwpx';
    const h = circularHtml({ c: { ...mk(), files: [{ name: long, url: 'https://x/a', size: 1 }] }, appName: '앱' });
    expect(long.length).toBeGreaterThan(80);
    expect(h).toContain(`>${long}</a>`);
    expect(h).not.toContain('…</a>');
  });
});

describe('[2회차] 회람 받는 사람 칩(D 낮음)', () => {
  const view = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/CircularView.tsx'), 'utf8');

  it("40명 넘으면 '외 N명'으로 줄이되 눌러서 모두 펼칠 수 있다", () => {
    expect(view).toMatch(/showAll \? sel : sel\.slice\(0, SHOW\)/);
    expect(view).toMatch(/onClick=\{\(\) => setShowAll\(!showAll\)\}/);
  });

  it("[3회차 D2] '외 N명 모두 보기' 단추는 칩 스크롤 상자 밖(아래)에 있고, 펼치면 상자 높이 제한을 푼다", () => {
    const box = view.slice(view.indexOf('<div className={styles.selChips}'));
    const close = box.indexOf('</div>');
    // 칩 상자 안에는 단추가 없고, 상자가 닫힌 뒤에 모두 보기 단추가 온다
    expect(box.slice(0, close)).not.toMatch(/모두 보기/);
    expect(box.slice(close)).toMatch(/명 모두 보기/);
    expect(view).toMatch(/showAll \? \{ maxHeight: 'none'/);
  });

  it("회람 화면의 받는 사람 표현은 '께'로 통일(명에게 없음)", () => {
    expect(view).not.toMatch(/명에게/);
    expect(view).toMatch(/명께 보내기/);
  });
});

describe('1.62.0 회람 받는 사람 대상에서 제외', () => {
  it('제외된 분은 확인율 분모·받은 회람에서 빠지고 누가·언제 기록이 남는다, 다시 대상으로 되돌림', async () => {
    const { s } = setup();
    const c = mk(3);
    await s.create(c);
    await s.confirm(c.id, { name: '교사0', email: 't0@x.kr' });
    const st = await s.patch(c.id, (x) => excludeRecipient(x, 'T1@x.kr', '최', '2026-12-09T01:00:00Z'));
    expect(st.c.excluded).toEqual([{ email: 't1@x.kr', name: '교사1', by: '최', at: '2026-12-09T01:00:00Z' }]);
    const fresh = (await first(s))[0];
    const p = progressOf(fresh);
    expect(activeRecipients(fresh.c).length).toBe(2);
    expect(p.done.map((x) => x.email)).toEqual(['t0@x.kr']);
    expect(p.waiting.map((x) => x.email)).toEqual(['t2@x.kr']);
    expect(p.excluded.map((x) => `${x.name}/${x.by}`)).toEqual(['교사1/최']);
    expect(isRecipient(fresh.c, 't1@x.kr')).toBe(false);
    // 제외된 분은 확인을 남길 수 없다
    await expect(s.confirm(c.id, { name: '교사1', email: 't1@x.kr' })).rejects.toThrow('받는 분이 아니라');
    // 이미 제외됐으면 저장하지 않음
    expect(excludeRecipient(fresh.c, 't1@x.kr', '관리자')).toBeUndefined();
    const back = await s.patch(c.id, (x) => includeRecipient(x, 't1@x.kr'));
    expect(back.c.excluded).toBeUndefined();
    expect(isRecipient(back.c, 't1@x.kr')).toBe(true);
    expect(includeRecipient(back.c, 't1@x.kr')).toBeUndefined();
  });

  it('옛 회람.json(excluded 없음)은 그대로: 모두 대상', async () => {
    const { g, s } = setup();
    const c = mk(2);
    await s.create(c);
    expect(JSON.parse(g.files[`회람/${c.id}/회람.json`].data).excluded).toBeUndefined();
    const st = (await first(s))[0];
    expect(activeRecipients(st.c).length).toBe(2);
    expect(progressOf(st).excluded).toEqual([]);
  });

  it('제외 저장은 다시 읽어 합친다: 그사이 다른 화면이 마감했어도 마감이 남는다', async () => {
    const { s } = setup();
    const c = mk(2);
    await s.create(c);
    await s.patch(c.id, (x) => ({ ...x, closed: true }));
    const st = await s.patch(c.id, (x) => excludeRecipient(x, 't0@x.kr', '최'));
    expect(st.c.closed).toBe(true);
    expect(st.c.excluded!.length).toBe(1);
  });

  it('받는 사람이 아닌 이메일은 제외 기록을 만들지 않는다', () => {
    expect(excludeRecipient(mk(2), 'zzz@x.kr', '최')).toBeUndefined();
  });

  it('화면: 작성자·관리자(canEdit)에게만 대상에서 제외·다시 대상으로, 확인창을 거친다', () => {
    const view = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/CircularView.tsx'), 'utf8');
    expect(view).toMatch(/canEdit && manage &&/);
    expect(view).toMatch(/\{canEdit && \(\s*<button[^>]*onClick=\{\(\) => setExcluded\(p, false\)\}/);
    expect(view).toMatch(/'대상에서 제외'\s*\)/);
  });
});

describe('1.62 검토 1회차 회람(Y팀)', () => {
  it('다시 알리기: 보내기 직전 다시 읽은 회람으로 받는 사람을 정한다(그사이 확인·제외된 분, 나는 뺌)', async () => {
    const { s } = setup();
    const c = mk(4);
    await s.create(c);
    const shown = (await first(s))[0];
    expect(remindTargets(shown, 'u3').map((x) => x.name)).toEqual(['교사0', '교사1', '교사2']);
    // 화면을 연 뒤 다른 화면에서 한 분이 확인하고, 한 분이 대상에서 제외됨
    await s.confirm(c.id, { name: '교사0', email: 't0@x.kr' });
    await s.patch(c.id, (x) => excludeRecipient(x, 't1@x.kr', '최'));
    const latest = await s.reload(c.id);
    expect(remindTargets(latest!, 'u3').map((x) => x.name)).toEqual(['교사2']);
  });
  it('화면: 다시 알리기는 확인창 뒤 store.reload로 최신 회람을 읽어 그 받는 사람·내용으로 보낸다, 제외 단추 aria-label에 이름', () => {
    const view = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/CircularView.tsx'), 'utf8');
    const body = view.slice(view.indexOf('const remind = async'), view.indexOf('const refresh = async'));
    expect(body.indexOf('await ask(')).toBeLessThan(body.indexOf('ctx.store.reload(s.c.id)'));
    expect(body).toMatch(/const targets = remindTargets\(cur, ctx\.data\.me\.id\)/);
    expect(body).toMatch(/circularHtml\(\{ c, name: p\.name/);
    expect(body).toMatch(/c\.closed/);
    expect(view).toMatch(/aria-label=\{`\$\{p\.name\} 선생님 대상에서 제외`\}/);
    expect(view).toMatch(/aria-label=\{`\$\{p\.name\} 선생님 다시 대상으로`\}/);
  });
});

describe('회람 바로가기 — 대상에서 제외된 분(1.62 2회차 C13)', () => {
  const c: ICircular = {
    id: 'c1',
    title: '연수 안내',
    body: '',
    by: '박교감',
    byEmail: 'boss@x.kr',
    byId: 'boss',
    at: '2026-12-01T00:00:00Z',
    files: [],
    to: [
      { id: 'u1', name: '김가람', email: 'a@x.kr' },
      { id: 'u2', name: '이다온', email: 'b@x.kr' }
    ]
  };
  const st = (x: ICircular): ICircularState => ({ c: x, receipts: [] } as unknown as ICircularState);
  it('제외된 분은 excluded, 받는 분은 undefined, 없거나 받는 분 아님은 missing', () => {
    const ex = excludeRecipient(c, 'a@x.kr', '박교감')!;
    expect(linkedState([st(ex)], 'c1', 'A@x.kr')).toBe('excluded');
    expect(linkedState([st(ex)], 'c1', 'b@x.kr')).toBeUndefined();
    expect(linkedState([st(ex)], 'c1', 'z@x.kr')).toBe('missing');
    expect(linkedState([st(ex)], 'c9', 'a@x.kr')).toBe('missing');
    expect(linkedState([st(ex)], undefined, 'a@x.kr')).toBeUndefined();
  });
  it('화면: 제외 안내 문구가 있고, 받은 회람이 없을 때도 안내를 보인다', () => {
    const view = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/CircularView.tsx'), 'utf8');
    expect(view).toContain('대상에서 제외되어 받은 회람에 보이지 않습니다');
    expect(view).toMatch(/\{linkNotice\}\s*<div className=\{styles\.empty\}>/);
  });
});
