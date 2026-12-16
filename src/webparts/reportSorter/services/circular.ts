import { Graph, IDriveItem, isStatus, outcomeUnknown, readbackSleep } from './graph';
import { IStoreLocation, writeJson } from './store';
import { isoDate } from './dates';
import { pool } from './pool';

/**
 * 회람 확인.
 * 앱 설정 폴더 '회람/{번호}/' 아래에
 *  - 회람.json: 제목·본문·받는 사람·첨부 링크
 *  - 첨부/: 첨부 파일
 *  - 확인 {이메일}.json: 받은 선생님이 '확인했습니다'를 누르면 생기는 파일(한 분에 하나라 서로 덮어쓰지 않음)
 */

export const CIRCULAR_DIR = '회람';
const META = '회람.json';
const RECEIPT_PREFIX = '확인 ';

export interface ICircularPerson {
  id: string;
  name: string;
  email: string;
}

export interface ICircularFile {
  name: string;
  url: string;
  size: number;
}

export interface ICircular {
  id: string;
  title: string;
  body: string;
  by: string;
  byEmail: string;
  byId: string;
  /** 보낸 때(ISO) */
  at: string;
  /** 확인 기한(YYYY-MM-DD) */
  due?: string;
  to: ICircularPerson[];
  files: ICircularFile[];
  /** 마감: 더는 확인을 받지 않음 */
  closed?: boolean;
  /** 다시 알린 때(ISO) */
  reminded?: string[];
  /** 작성자·관리자가 '대상에서 제외'한 분(1.62.0). 옛 회람.json에는 없음 */
  excluded?: ICircularExcluded[];
}

/** 대상에서 제외한 기록: 누구를 · 누가 · 언제 */
export interface ICircularExcluded {
  email: string;
  name: string;
  by: string;
  at: string;
}

export interface IReceipt {
  email: string;
  name?: string;
  at: string;
}

export interface ICircularState {
  c: ICircular;
  receipts: IReceipt[];
  /** 이 회람 폴더 주소(관리용) */
  webUrl?: string;
}

const lower = (s?: string): string => (s || '').trim().toLowerCase();

/** 파일 이름에 쓸 수 없는 글자를 바꾼다 */
export function safeName(s: string): string {
  return s.replace(/[\\/:*?"<>|#%]/g, '_').replace(/\s+$/g, '');
}

/** 회람 번호: 보낸 시각 + 계정 앞부분(+ 임의 글자). 이름순 = 시간순 */
export function newCircularId(email: string, now: Date = new Date(), tag?: string): string {
  const p = (n: number): string => String(n).padStart(2, '0');
  const t = `${now.getFullYear()}${p(now.getMonth() + 1)}${p(now.getDate())}-${p(now.getHours())}${p(now.getMinutes())}${p(now.getSeconds())}`;
  const who = safeName(lower(email).split('@')[0] || 'x').slice(0, 20);
  return tag ? `${t}-${who}-${tag}` : `${t}-${who}`;
}

/** 회람 번호 끝에 붙일 임의 3글자(같은 초에 두 번 보내도 겹치지 않게) */
export function randomTag(): string {
  return Math.floor(Math.random() * 36 * 36 * 36)
    .toString(36)
    .padStart(3, '0');
}

/** 지워진 회람에 쓰려 할 때 */
export const GONE_MSG = '보낸 선생님이 지운 회람입니다. 회람 목록을 다시 열어 주세요.';
export function isGone(e: unknown): boolean {
  return !!e && (e as { gone?: boolean }).gone === true;
}
const goneError = (): Error => Object.assign(new Error(GONE_MSG), { gone: true });

export const receiptFile = (email: string): string => `${RECEIPT_PREFIX}${safeName(lower(email))}.json`;

/** '확인 t077@daejin.sen.hs.kr.json' → 이메일 */
export function receiptEmail(fileName: string): string | undefined {
  if (fileName.indexOf(RECEIPT_PREFIX) !== 0 || !/\.json$/i.test(fileName)) return undefined;
  return lower(fileName.slice(RECEIPT_PREFIX.length).replace(/\.json$/i, ''));
}

/** 대상에서 제외된 분인지 */
export function isExcluded(c: ICircular, email: string): boolean {
  const m = lower(email);
  return !!m && (c.excluded || []).some((x) => lower(x.email) === m);
}

/** 받는 분인지(대상에서 제외된 분은 아님: 받은 회람·빨간 점·배지에서 빠진다) */
export function isRecipient(c: ICircular, email: string): boolean {
  const m = lower(email);
  return c.to.some((p) => lower(p.email) === m) && !isExcluded(c, m);
}

/**
 * 채팅 바로가기로 연 회람이 받은 회람 목록에 없을 때 까닭(1.62 2회차 C13).
 * 'excluded': 받는 분이었지만 대상에서 제외됨, 'missing': 지워졌거나 받는 분이 아님, undefined: 목록에 있음.
 */
export function linkedState(list: ICircularState[], id: string | undefined, email: string): 'excluded' | 'missing' | undefined {
  if (!id) return undefined;
  const s = list.find((x) => x.c.id === id);
  if (s && isRecipient(s.c, email)) return undefined;
  if (s && isExcluded(s.c, email)) return 'excluded';
  return 'missing';
}

/** 확인율 분모: 제외된 분을 뺀 받는 사람 */
export function activeRecipients(c: ICircular): ICircularPerson[] {
  return c.to.filter((p) => !isExcluded(c, p.email));
}

/** 대상에서 제외(이미 제외됐거나 받는 분이 아니면 undefined: patch가 저장하지 않음) */
export function excludeRecipient(c: ICircular, email: string, by: string, at: string = new Date().toISOString()): ICircular | undefined {
  const m = lower(email);
  const p = c.to.find((x) => lower(x.email) === m);
  if (!p || isExcluded(c, m)) return undefined;
  return { ...c, excluded: (c.excluded || []).concat({ email: m, name: p.name, by, at }) };
}

/** 다시 대상으로(제외 기록이 없으면 undefined) */
export function includeRecipient(c: ICircular, email: string): ICircular | undefined {
  if (!isExcluded(c, email)) return undefined;
  const m = lower(email);
  const rest = (c.excluded || []).filter((x) => lower(x.email) !== m);
  const next: ICircular = { ...c, excluded: rest };
  if (!rest.length) delete next.excluded;
  return next;
}

export function hasConfirmed(s: ICircularState, email: string): boolean {
  const m = safeName(lower(email));
  return s.receipts.some((r) => r.email === m);
}

/** 확인한 분 / 아직인 분 */
export function progressOf(s: ICircularState): {
  done: (ICircularPerson & { at: string })[];
  waiting: ICircularPerson[];
  /** 대상에서 제외된 분(확인율에 넣지 않음) */
  excluded: (ICircularPerson & ICircularExcluded)[];
} {
  const at: { [email: string]: string } = {};
  s.receipts.forEach((r) => (at[r.email] = r.at));
  const done: (ICircularPerson & { at: string })[] = [];
  const waiting: ICircularPerson[] = [];
  const excluded: (ICircularPerson & ICircularExcluded)[] = [];
  for (const p of s.c.to) {
    const ex = (s.c.excluded || []).find((x) => lower(x.email) === lower(p.email));
    if (ex) {
      excluded.push({ ...p, ...ex, email: p.email, name: p.name });
      continue;
    }
    const t = at[safeName(lower(p.email))];
    if (t) done.push({ ...p, at: t });
    else waiting.push(p);
  }
  done.sort((a, b) => (a.at < b.at ? -1 : a.at > b.at ? 1 : 0));
  return { done, waiting, excluded };
}

/** 다시 알릴 분: 아직 확인하지 않은 분(대상에서 제외된 분·나는 뺌). 보내기 직전 다시 읽은 회람으로 구한다(1.62 검토 1회차) */
export function remindTargets(s: ICircularState, myId: string): ICircularPerson[] {
  return progressOf(s).waiting.filter((p) => p.id !== myId);
}

/** 기한이 지났는지(마감한 회람은 아님) */
export function isOverdue(c: ICircular, today: string = isoDate()): boolean {
  return !c.closed && !!c.due && c.due < today;
}

// ---------------------------------------------------------------- 채팅 문구

function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

const DOW = ['일', '월', '화', '수', '목', '금', '토'];
export function dueLabel(due: string): string {
  const [y, m, d] = due.split('-').map(Number);
  return `${m}월 ${d}일(${DOW[new Date(y, m - 1, d).getDay()]})`;
}

/** 본문 앞부분(채팅에 미리 보이는 만큼). 이모지 같은 글자를 반으로 자르지 않는다 */
export function excerpt(body: string, max: number = 180): string {
  const t = body.trim();
  const chars = Array.from(t);
  return chars.length > max ? `${chars.slice(0, max).join('').trimEnd()}…` : t;
}

/** 제목 글자 수 한도(입력 칸·채팅 모두) */
export const TITLE_MAX = 100;
/** 채팅에 보이는 첨부 수(나머지는 '외 N개') */
export const CHAT_FILES_MAX = 5;

export function circularHtml(o: { c: ICircular; name?: string; appName: string; link?: string; remind?: boolean }): string {
  const { c } = o;
  const title = esc(excerpt(c.title, TITLE_MAX));
  const head = o.remind ? `⏰ <b>[회람 확인 요청] ${title}</b>` : `📢 <b>[회람] ${title}</b>`;
  const who = o.name ? `${esc(o.name)} 선생님, ` : '';
  const ask = o.remind
    ? `${who}${esc(c.by)} 선생님이 보낸 회람을 아직 확인하지 않으셨습니다.`
    : `${who}${esc(c.by)} 선생님이 보낸 회람입니다.`;
  const due = c.due ? ` <b>${dueLabel(c.due)}까지</b> 읽고 앱에서 <b>확인</b>을 눌러 주세요.` : ' 읽고 앱에서 <b>확인</b>을 눌러 주세요.';
  const body = esc(excerpt(c.body)).replace(/\n/g, '<br>');
  // 첨부 이름은 자르지 않는다(확장자까지 보이게, 길면 채팅에서 줄바꿈)
  const shown = c.files.slice(0, CHAT_FILES_MAX).map((f) => `📎 <a href="${esc(f.url)}">${esc(f.name)}</a>`);
  if (c.files.length > CHAT_FILES_MAX) shown.push(`📎 외 ${c.files.length - CHAT_FILES_MAX}개(앱에서 보기)`);
  const files = shown.join('<br>');
  return [
    `<p>${head}</p>`,
    `<p>${ask}${due}</p>`,
    body ? `<blockquote>${body}</blockquote>` : '',
    files ? `<p>${files}</p>` : '',
    o.link ? `<p><a href="${esc(o.link)}">👉 회람 열고 확인하기</a></p>` : '<p>앱의 <b>선생님께 채팅 보내기 › 회람 확인</b>에서 확인을 눌러 주세요.</p>',
    `<p style="color:#888;font-size:12px">이 메시지는 ${esc(o.appName)}에서 자동으로 보냈습니다. 답장 대신 앱에서 확인을 눌러 주세요.</p>`
  ].join('');
}

// ---------------------------------------------------------------- 저장소

function jsonBuf(obj: unknown): ArrayBuffer {
  const b = new TextEncoder().encode(JSON.stringify(obj, undefined, 2));
  return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
}

/** 여러 일을 동시에 n개씩만(services/pool.ts, 예전 자리에서도 쓸 수 있게) */
export { pool };

/** 첨부 파일 이름: 쓸 수 없는 글자와 '..'(위 폴더)·앞뒤 점을 바꾼다(M-35, API 쪽과 같게). 비면 '첨부' */
export function attachName(name: string): string {
  const n = safeName(String(name || '')).replace(/\.{2,}/g, '_').replace(/^[.\s]+/, '').trim();
  return n || '첨부';
}

export class CircularStore {
  constructor(private graph: Graph, private loc: IStoreLocation) {}

  private async item(rel: string): Promise<IDriveItem | undefined> {
    if (this.loc.folderId) return this.graph.childAt(this.loc.driveId, this.loc.folderId, rel);
    return this.graph.getItemByPath(this.loc.driveId, `${this.loc.path}/${rel}`);
  }

  /** 회람 폴더들(최근 것부터). 아직 회람이 없으면 [] */
  public async folders(): Promise<IDriveItem[]> {
    const root = await this.item(CIRCULAR_DIR);
    if (!root) return [];
    const list = await this.graph.listChildren(this.loc.driveId, root.id);
    return list.filter((x) => !!x.folder).sort((a, b) => (a.name < b.name ? 1 : a.name > b.name ? -1 : 0));
  }

  /** 회람 하나(본문 + 확인한 분) */
  public async read(folder: IDriveItem): Promise<ICircularState | undefined> {
    const kids = await this.graph.listChildren(this.loc.driveId, folder.id);
    const meta = kids.find((k) => k.name === META);
    if (!meta) return undefined;
    const buf = await this.graph.downloadItem(meta, this.loc.driveId);
    const c = (buf instanceof ArrayBuffer ? JSON.parse(new TextDecoder('utf-8').decode(buf)) : buf) as ICircular;
    if (!c || !c.id || !Array.isArray(c.to)) return undefined;
    const receipts: IReceipt[] = [];
    for (const k of kids) {
      const email = receiptEmail(k.name);
      if (email) receipts.push({ email, at: k.lastModifiedDateTime || '' });
    }
    return { c: { ...c, files: c.files || [] }, receipts, webUrl: folder.webUrl };
  }

  /** 최근 회람 limit개 읽기. failed: 읽다가 오류가 난 회람 수(조용히 빠지지 않게 화면에 알린다) */
  /**
   * 최근 회람 limit개 읽기. failed: 읽다가 오류가 난 회람 수(조용히 빠지지 않게 화면에 알린다).
   * keep을 주면 그 조건에 맞는 회람만 limit개가 될 때까지 더 오래된 폴더도 읽는다
   * (M-10: 다른 회람이 많아도 나에게 온 회람·내가 보낸 회람이 빠지지 않게. 너무 많이 읽지 않게 maxScan까지만)
   */
  public async list(limit: number, keep?: (s: ICircularState) => boolean, maxScan?: number): Promise<{ items: ICircularState[]; more: boolean; failed: number }> {
    const fs = await this.folders();
    const n = Math.max(1, Math.floor(limit) || 1);
    let failed = 0;
    const readOne = (f: IDriveItem): Promise<ICircularState | undefined> =>
      this.read(f)
        .then((s) => (s && keep && !keep(s) ? undefined : s))
        .catch(() => {
          failed++;
          return undefined;
        });
    if (!keep) {
      const read = await pool(fs.slice(0, n), 6, readOne);
      return { items: read.filter((x): x is ICircularState => !!x), more: fs.length > n, failed };
    }
    const cap = Math.max(n, maxScan || n * 6);
    const items: ICircularState[] = [];
    let i = 0;
    while (i < fs.length && i < cap && items.length < n) {
      const batch = fs.slice(i, Math.min(i + Math.max(12, n - items.length), cap));
      i += batch.length;
      const read = await pool(batch, 6, readOne);
      read.forEach((x) => x && items.length < n && items.push(x));
    }
    return { items, more: i < fs.length, failed };
  }

  public async reload(id: string): Promise<ICircularState | undefined> {
    const f = await this.item(`${CIRCULAR_DIR}/${id}`);
    return f ? this.read(f) : undefined;
  }

  /** 새 회람 저장(같은 번호가 이미 있으면 덮어쓰지 않는다) */
  public async create(c: ICircular): Promise<void> {
    if (await this.item(`${CIRCULAR_DIR}/${c.id}/${META}`)) throw new Error('같은 번호의 회람이 이미 있습니다. 다시 보내 주세요.');
    await writeJson(this.graph, this.loc, `${CIRCULAR_DIR}/${c.id}/${META}`, c);
  }

  /** 있는 회람 고쳐 저장. 지워진 회람이면 다시 만들지 않고 오류 */
  public async save(c: ICircular): Promise<void> {
    if (!(await this.item(`${CIRCULAR_DIR}/${c.id}/${META}`))) throw goneError();
    await writeJson(this.graph, this.loc, `${CIRCULAR_DIR}/${c.id}/${META}`, c);
  }

  /**
   * 저장 직전 최신 회람을 다시 읽어 fn으로 바꾼 뒤 저장(그사이 다른 화면이 바꾼 것을 되돌리지 않게).
   * fn이 undefined를 주면 저장하지 않고 최신 상태만 돌려준다.
   * fn의 두 번째 값(afterUnknown)이 참이면 앞 저장이 결과를 모르게 끝난 뒤의 다시 적용이다: 이미 바뀌어 있어도
   * 내 앞 저장이 늦게 들어간 것일 수 있으니 '그사이 다른 화면이 이미 함'으로 알리지 않는다(R16C-8)
   */
  public async patch(id: string, fn: (latest: ICircular, afterUnknown: boolean) => ICircular | undefined): Promise<ICircularState> {
    const rel = `${CIRCULAR_DIR}/${id}/${META}`;
    /**
     * 앞 저장이 결과를 모르게 끝남(R15C-4): 판(If-Match)을 건 저장은 Graph가 저절로 다시 보내지 않고, 늦게라도 들어갔으면
     * 다시 읽은 회람이 그 값과 같다 → fn을 한 번 더 적용하지 않는다('다시 알린 때'가 두 번 붙지 않게)
     */
    let pending: string | undefined;
    let lastUnknown: unknown;
    for (let attempt = 0; attempt < 5; attempt++) {
      // 읽기 전에 판(eTag)을 먼저 잡는다: 그 뒤에 누가 고치면 저장이 412로 막혀 다시 읽는다
      const meta = await this.item(rel);
      if (!meta) throw goneError();
      const cur = await this.reload(id);
      if (!cur) throw goneError();
      if (pending !== undefined && JSON.stringify(cur.c) === pending) return cur;
      // afterUnknown(R16C-8): 앞 저장이 결과를 모르게 끝난 뒤 다시 적용함. '이미 됨'이 내 앞 저장 때문일 수 있다
      const next = fn(cur.c, pending !== undefined);
      if (!next) return cur;
      try {
        let guarded = !!meta.eTag;
        if (guarded)
          try {
            await this.graph.call('PUT', `/drives/${this.loc.driveId}/items/${meta.id}/content`, jsonBuf(next), { 'If-Match': meta.eTag as string }, undefined, undefined, {
              noRetry: true
            });
          } catch (e) {
            // If-Match를 받지 않는 환경(400)이면 예전처럼 그대로 쓴다
            if (!isStatus(e, 400)) throw e;
            guarded = false;
          }
        if (!guarded) await writeJson(this.graph, this.loc, rel, next);
        return { ...cur, c: next };
      } catch (e) {
        // 결과 모름(5xx·끊김·시간 초과): 잠깐 쉬고 다시 읽어 판정(들어갔으면 위에서 끝, 판이 그대로면 같은 판으로 다시)
        if (meta.eTag && outcomeUnknown(e)) {
          pending = JSON.stringify(next);
          lastUnknown = e;
          await readbackSleep(0);
          continue;
        }
        // 412: 그사이 다른 화면이 고침 → 다시 읽어 되풀이(상대가 바꾼 것을 되돌리지 않게)
        if (isStatus(e, 412)) {
          lastUnknown = undefined;
          await new Promise((resolve) => setTimeout(resolve, 100 + Math.random() * 300));
          continue;
        }
        throw e;
      }
    }
    if (lastUnknown) throw lastUnknown;
    throw new Error('다른 화면에서 같은 회람을 동시에 고치고 있습니다. 잠시 뒤 다시 해 주세요.');
  }

  /** 첨부 올리기(같은 이름이면 새 이름으로) */
  public async upload(id: string, name: string, data: ArrayBuffer): Promise<ICircularFile> {
    const rel = `${CIRCULAR_DIR}/${id}/첨부/${attachName(name)}`;
    const it = this.loc.folderId
      ? await this.graph.uploadIn(this.loc.driveId, this.loc.folderId, rel, data, 'rename')
      : await this.graph.upload(this.loc.driveId, `${this.loc.path}/${rel}`, data, 'rename');
    return { name: it.name, url: it.webUrl, size: data.byteLength };
  }

  /**
   * 확인했습니다. 회람이 지워졌거나 받는 분이 아니면 오류.
   * 이미 확인했으면 다시 쓰지 않는다(처음 확인 시각 유지). 저장 뒤 최신 상태를 돌려준다.
   */
  public async confirm(id: string, me: { name: string; email: string }): Promise<ICircularState> {
    const cur = await this.reload(id);
    if (!cur) throw goneError();
    if (!isRecipient(cur.c, me.email)) throw new Error('이 회람을 받는 분이 아니라 확인을 남길 수 없습니다.');
    if (hasConfirmed(cur, me.email)) return cur;
    await writeJson(this.graph, this.loc, `${CIRCULAR_DIR}/${id}/${receiptFile(me.email)}`, { name: me.name, email: lower(me.email), at: new Date().toISOString() });
    const fresh = await this.reload(id).catch(() => undefined);
    return fresh && hasConfirmed(fresh, me.email) ? fresh : { ...cur, receipts: cur.receipts.concat({ email: safeName(lower(me.email)), at: new Date().toISOString() }) };
  }

  /** 회람 지우기(폴더째) */
  public async remove(id: string): Promise<void> {
    const f = await this.item(`${CIRCULAR_DIR}/${id}`);
    if (f) await this.graph.call('DELETE', `/drives/${this.loc.driveId}/items/${f.id}`);
  }
}
