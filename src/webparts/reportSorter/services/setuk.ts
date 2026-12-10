import { Graph, IDriveItem, isStatus } from './graph';
import { IStoreLocation, writeJson } from './store';
import { dueLabel, newCircularId, pool, randomTag, safeName } from './circular';
import { isoDate } from './dates';
import { idLabel } from './myClass';

/**
 * 세특 작성 요청(1.65.0, 담임 → 교과·동아리 선생님).
 * 앱 설정 폴더 '세특 요청/{번호}/' 아래에
 *  - 요청.json: 반·종류·마감일·받는 선생님과 맡은 과목(학생 명단)
 *  - 완료 {이메일}.json: 받은 선생님이 과목마다 '작성 완료'를 누르면 그 과목 열쇠가 쌓이는 파일(한 분에 하나라 서로 덮어쓰지 않음)
 * 회람(services/circular.ts)과 같은 방식.
 */

export const SETUK_DIR = '세특 요청';
const META = '요청.json';
const DONE_PREFIX = '완료 ';

export type SetukKind = '과세특' | '동아리';
export const SETUK_KIND_LABEL: { [k in SetukKind]: string } = { 과세특: '교과 세부능력 및 특기사항(과세특)', 동아리: '동아리 활동 특기사항' };

export interface ISetukItem {
  /** 과목 열쇠(받는 분 안에서 겹치지 않음): '화작|2학년 B블록 3반' */
  key: string;
  subject: string;
  label: string;
  students: { id: string; name: string }[];
}

export interface ISetukPerson {
  id: string;
  name: string;
  email: string;
  items: ISetukItem[];
}

export interface ISetukRequest {
  id: string;
  kind: SetukKind;
  grade: number;
  cls: number;
  by: string;
  byEmail: string;
  byId: string;
  at: string;
  /** YYYY-MM-DD */
  due?: string;
  note?: string;
  to: ISetukPerson[];
  closed?: boolean;
  reminded?: string[];
}

/** 받은 선생님의 완료 기록 */
export interface ISetukDone {
  email: string;
  name?: string;
  /** 과목 열쇠 → 완료 시각(ISO)·한마디 */
  items: { [key: string]: { at: string; memo?: string } };
}

export interface ISetukState {
  r: ISetukRequest;
  done: { [email: string]: ISetukDone };
  webUrl?: string;
}

const lower = (s?: string): string => (s || '').trim().toLowerCase();

export const doneFile = (email: string): string => `${DONE_PREFIX}${safeName(lower(email))}.json`;
export function doneEmail(fileName: string): string | undefined {
  if (fileName.indexOf(DONE_PREFIX) !== 0 || !/\.json$/i.test(fileName)) return undefined;
  return lower(fileName.slice(DONE_PREFIX.length).replace(/\.json$/i, ''));
}

export function newSetukId(email: string, now: Date = new Date()): string {
  return newCircularId(email, now, randomTag());
}

export const itemKey = (subject: string, label: string): string => `${subject}|${label}`;

/** 받는 분의 완료 기록(없으면 undefined) */
export function doneOf(s: ISetukState, email: string): ISetukDone | undefined {
  return s.done[safeName(lower(email))];
}

/** 받는 분 한 명의 완료 상태 */
export function personProgress(s: ISetukState, p: ISetukPerson): { done: number; total: number; at?: string } {
  const d = s.done[safeName(lower(p.email))];
  let n = 0;
  let last: string | undefined;
  for (const it of p.items) {
    const x = d && d.items[it.key];
    if (x) {
      n++;
      if (!last || x.at > last) last = x.at;
    }
  }
  return { done: n, total: p.items.length, at: n === p.items.length ? last : undefined };
}

/** 전체 진행(과목 단위) */
export function requestProgress(s: ISetukState): { done: number; total: number; people: number; peopleDone: number } {
  let done = 0;
  let total = 0;
  let peopleDone = 0;
  for (const p of s.r.to) {
    const x = personProgress(s, p);
    done += x.done;
    total += x.total;
    if (x.total > 0 && x.done === x.total) peopleDone++;
  }
  return { done, total, people: s.r.to.length, peopleDone };
}

/** 아직 다 쓰지 않은 분(다시 알리기 대상, 나는 뺌) */
export function waitingPeople(s: ISetukState, myId?: string): ISetukPerson[] {
  return s.r.to.filter((p) => p.id !== myId && personProgress(s, p).done < p.items.length);
}

export function isOverdue(r: ISetukRequest, today: string = isoDate()): boolean {
  return !r.closed && !!r.due && r.due < today;
}

export function myPart(r: ISetukRequest, email: string): ISetukPerson | undefined {
  const m = lower(email);
  return r.to.find((p) => lower(p.email) === m);
}

// ---------------------------------------------------------------- 채팅 문구

function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** 받는 선생님께: 요청(또는 다시 알림) */
export function setukRequestHtml(o: { r: ISetukRequest; p: ISetukPerson; appName: string; link?: string; remind?: boolean; doneKeys?: string[] }): string {
  const { r, p } = o;
  const cls = `${r.grade}학년 ${r.cls}반`;
  const head = o.remind ? `⏰ <b>[세특 작성 다시 알림] ${esc(cls)} ${esc(r.kind)}</b>` : `✍️ <b>[세특 작성 요청] ${esc(cls)} ${esc(r.kind)}</b>`;
  const due = r.due ? ` <b>${dueLabel(r.due)}까지</b>` : '';
  const items = p.items
    .filter((it) => !(o.doneKeys || []).some((k) => k === it.key))
    .map((it) => {
      const names = it.students.map((s) => `${idLabel(s.id).split(' ')[1] || ''} ${esc(s.name)}`.trim()).join(', ');
      return `• <b>${esc(it.subject)}</b> <span style="color:#777">(${esc(it.label)}, ${it.students.length}명)</span><br><span style="color:#555">${names}</span>`;
    });
  return [
    `<p>${head}</p>`,
    `<p>${esc(p.name)} 선생님, ${esc(r.by)} 선생님(${esc(cls)} 담임)이 ${esc(SETUK_KIND_LABEL[r.kind])} 작성을 부탁드립니다.${due} 다 쓰신 뒤 앱에서 <b>작성 완료</b>를 눌러 주세요.</p>`,
    `<p>${items.join('<br>')}</p>`,
    r.note && r.note.trim() ? `<blockquote>${esc(r.note.trim()).replace(/\n/g, '<br>')}</blockquote>` : '',
    o.link ? `<p><a href="${esc(o.link)}">👉 받은 세특 요청 열기</a></p>` : '<p>앱의 <b>우리 반 › 받은 세특 요청</b>에서 작성 완료를 눌러 주세요.</p>',
    `<p style="color:#888;font-size:12px">이 메시지는 ${esc(o.appName)}에서 보냈습니다. 답장 대신 앱에서 작성 완료를 눌러 주세요.</p>`
  ].join('');
}

/** 담임 선생님께: 작성 완료 알림 */
export function setukDoneHtml(o: { r: ISetukRequest; who: string; items: ISetukItem[]; all: boolean; memo?: string; appName: string; link?: string }): string {
  const cls = `${o.r.grade}학년 ${o.r.cls}반`;
  const subj = o.items.map((it) => `${esc(it.subject)}(${esc(it.label)})`).join(', ');
  return [
    `<p>✅ <b>[세특 작성 완료] ${esc(cls)} ${esc(o.r.kind)}</b></p>`,
    `<p>${esc(o.who)} 선생님이 <b>${subj}</b> 작성을 마쳤습니다.${o.all ? ' 맡은 과목을 모두 마쳤습니다.' : ''}</p>`,
    o.memo && o.memo.trim() ? `<blockquote>${esc(o.memo.trim()).replace(/\n/g, '<br>')}</blockquote>` : '',
    o.link ? `<p><a href="${esc(o.link)}">👉 세특 요청 현황 보기</a></p>` : '',
    `<p style="color:#888;font-size:12px">이 메시지는 ${esc(o.appName)}에서 자동으로 보냈습니다.</p>`
  ].join('');
}

// ---------------------------------------------------------------- 저장소

function jsonBuf(obj: unknown): ArrayBuffer {
  const b = new TextEncoder().encode(JSON.stringify(obj, undefined, 2));
  return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
}

export const SETUK_GONE_MSG = '담임 선생님이 지운 세특 요청입니다. 새로 고쳐 주세요.';
const gone = (): Error => Object.assign(new Error(SETUK_GONE_MSG), { gone: true });

export class SetukStore {
  constructor(private graph: Graph, private loc: IStoreLocation) {}

  private async item(rel: string): Promise<IDriveItem | undefined> {
    if (this.loc.folderId) return this.graph.childAt(this.loc.driveId, this.loc.folderId, rel);
    return this.graph.getItemByPath(this.loc.driveId, `${this.loc.path}/${rel}`);
  }

  private async readJsonItem<T>(it: IDriveItem): Promise<T | undefined> {
    const buf = await this.graph.downloadItem(it, this.loc.driveId);
    if (!(buf instanceof ArrayBuffer)) return buf as unknown as T;
    const t = new TextDecoder('utf-8').decode(buf).trim();
    return t ? (JSON.parse(t) as T) : undefined;
  }

  public async folders(): Promise<IDriveItem[]> {
    const root = await this.item(SETUK_DIR);
    if (!root) return [];
    const list = await this.graph.listChildren(this.loc.driveId, root.id);
    return list.filter((x) => !!x.folder).sort((a, b) => (a.name < b.name ? 1 : a.name > b.name ? -1 : 0));
  }

  /** 요청 파일만 읽기(완료 파일은 아직) */
  private async readMeta(folder: IDriveItem): Promise<{ r: ISetukRequest; kids: IDriveItem[] } | undefined> {
    const kids = await this.graph.listChildren(this.loc.driveId, folder.id);
    const meta = kids.find((k) => k.name === META);
    if (!meta) return undefined;
    const r = await this.readJsonItem<ISetukRequest>(meta);
    if (!r || !r.id || !Array.isArray(r.to)) return undefined;
    return { r, kids };
  }

  /** 완료 파일까지. 완료 파일을 읽지 못하면 오류(완료한 분이 '아직'으로 보여 다시 알림이 가지 않게) */
  private async readDone(m: { r: ISetukRequest; kids: IDriveItem[] }, folder: IDriveItem): Promise<ISetukState> {
    const done: { [email: string]: ISetukDone } = {};
    await pool(
      m.kids.filter((k) => !!doneEmail(k.name)),
      4,
      async (k) => {
        const d = await this.readJsonItem<ISetukDone>(k);
        if (d && d.items) done[safeName(doneEmail(k.name)!)] = d;
      }
    );
    return { r: m.r, done, webUrl: folder.webUrl };
  }

  public async read(folder: IDriveItem): Promise<ISetukState | undefined> {
    const m = await this.readMeta(folder);
    return m ? this.readDone(m, folder) : undefined;
  }

  /**
   * 최근 요청 limit개. want = 폴더 이름으로 먼저 거르기, keep = 요청 내용으로 거르기(완료 파일은 남은 것만 읽어 가볍게).
   * failed = 읽다 오류 난 수
   */
  public async list(
    limit: number,
    want?: (folderName: string) => boolean,
    keep?: (r: ISetukRequest) => boolean
  ): Promise<{ items: ISetukState[]; more: boolean; failed: number }> {
    const fs = (await this.folders()).filter((f) => !want || want(f.name));
    // keep(내 반·내가 받은 것)으로 거른 뒤 limit개: 다른 반 요청이 자리를 차지하지 않게. 최신부터 6개씩 읽다가 채우면 멈춤
    let failed = 0;
    const items: ISetukState[] = [];
    let i = 0;
    let more = false;
    while (i < fs.length) {
      if (items.length >= limit) {
        more = true;
        break;
      }
      const chunk = fs.slice(i, i + 6);
      i += chunk.length;
      const got = await pool(chunk, 6, async (f) => {
        try {
          const m = await this.readMeta(f);
          if (!m || (keep && !keep(m.r))) return undefined;
          return await this.readDone(m, f);
        } catch {
          failed++;
          return undefined;
        }
      });
      got.forEach((x) => {
        if (!x) return;
        if (items.length < limit) items.push(x);
        else more = true;
      });
    }
    return { items, more, failed };
  }

  public async reload(id: string): Promise<ISetukState | undefined> {
    const f = await this.item(`${SETUK_DIR}/${id}`);
    return f ? this.read(f) : undefined;
  }

  public async create(r: ISetukRequest): Promise<void> {
    if (await this.item(`${SETUK_DIR}/${r.id}/${META}`)) throw new Error('같은 번호의 요청이 이미 있습니다. 다시 보내 주세요.');
    await writeJson(this.graph, this.loc, `${SETUK_DIR}/${r.id}/${META}`, r);
  }

  /** 최신 요청을 다시 읽어 fn으로 바꾼 뒤 저장(If-Match, 겹치면 다시) */
  public async patch(id: string, fn: (latest: ISetukRequest) => ISetukRequest | undefined): Promise<ISetukState> {
    const rel = `${SETUK_DIR}/${id}/${META}`;
    for (let attempt = 0; attempt < 5; attempt++) {
      const meta = await this.item(rel);
      if (!meta) throw gone();
      const cur = await this.reload(id);
      if (!cur) throw gone();
      const next = fn(cur.r);
      if (!next) return cur;
      try {
        let guarded = !!meta.eTag;
        if (guarded)
          try {
            await this.graph.call('PUT', `/drives/${this.loc.driveId}/items/${meta.id}/content`, jsonBuf(next), { 'If-Match': meta.eTag as string });
          } catch (e) {
            if (!isStatus(e, 400)) throw e;
            guarded = false;
          }
        if (!guarded) await writeJson(this.graph, this.loc, rel, next);
        return { ...cur, r: next };
      } catch (e) {
        if (isStatus(e, 412)) {
          await new Promise((resolve) => setTimeout(resolve, 100 + Math.random() * 300));
          continue;
        }
        throw e;
      }
    }
    throw new Error('다른 화면에서 같은 요청을 동시에 고치고 있습니다. 잠시 뒤 다시 해 주세요.');
  }

  /**
   * 받은 선생님: 과목 작성 완료(또는 취소). keys = 바꿀 과목 열쇠, on = 완료/취소.
   * 내 완료 파일만 고치므로 다른 선생님과 겹치지 않는다. 받는 분이 아니면 오류.
   */
  public async mark(id: string, me: { name: string; email: string }, keys: string[], on: boolean, memo?: string): Promise<ISetukState> {
    const cur = await this.reload(id);
    if (!cur) throw gone();
    const p = myPart(cur.r, me.email);
    if (!p) throw new Error('이 요청을 받은 선생님이 아니라 완료를 남길 수 없습니다.');
    if (cur.r.closed && on) throw new Error('담임 선생님이 마감한 요청입니다.');
    const k = safeName(lower(me.email));
    const prev: ISetukDone = cur.done[k] || { email: lower(me.email), name: me.name, items: {} };
    const items = { ...prev.items };
    const now = new Date().toISOString();
    keys.forEach((key) => {
      if (!p.items.some((it) => it.key === key)) return;
      if (on) items[key] = items[key] || (memo && memo.trim() ? { at: now, memo: memo.trim() } : { at: now });
      else delete items[key];
    });
    const next: ISetukDone = { email: lower(me.email), name: me.name, items };
    await writeJson(this.graph, this.loc, `${SETUK_DIR}/${id}/${doneFile(me.email)}`, next);
    return { ...cur, done: { ...cur.done, [k]: next } };
  }

  public async remove(id: string): Promise<void> {
    const f = await this.item(`${SETUK_DIR}/${id}`);
    if (f) await this.graph.call('DELETE', `/drives/${this.loc.driveId}/items/${f.id}`);
  }
}
