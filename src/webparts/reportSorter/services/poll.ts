import { Graph, IDriveItem } from './graph';
import { IStoreLocation, StoreConflictError, updateJson, writeJson } from './store';
import { isoDate } from './dates';
import { ICircularPerson, dueLabel, newCircularId, pool, randomTag, safeName } from './circular';

/**
 * 채팅 입력 칸 › 📊 투표.
 * 앱 설정 폴더 '투표/{번호}/' 아래에
 *  - 투표.json: 질문·항목·설정·참여하는 분
 *  - 응답 {이메일}.json: 한 분의 선택(한 분에 하나라 서로 덮어쓰지 않음, 다시 고르면 바뀜)
 * 채팅에는 카드(안 되면 글)로 보내고, '투표하기' 단추를 누르면 앱이 열려 투표한다.
 */

export const POLL_DIR = '투표';
const META = '투표.json';
const VOTE_PREFIX = '응답 ';
export const MAX_OPTIONS = 10;
/** 질문·항목 글자 수 한도(Teams 카드 한 통에 들어가게) */
export const MAX_QUESTION = 200;
export const MAX_OPTION_LEN = 100;

export interface IPoll {
  id: string;
  question: string;
  options: string[];
  /** 여러 개 고르기 */
  multi: boolean;
  /** 익명: 앱에서 누가 무엇을 골랐는지 보이지 않음 */
  anonymous: boolean;
  /** 투표한 분께도 결과 보이기(만든 분·관리자는 늘 봄) */
  showResults: boolean;
  by: string;
  byEmail: string;
  byId: string;
  /** 만든 때(ISO) */
  at: string;
  /** 마감일(YYYY-MM-DD, 그날까지) */
  due?: string;
  /** 투표할 분 */
  to: ICircularPerson[];
  closed?: boolean;
  /** 다시 알린 때(ISO) */
  reminded?: string[];
}

export interface IVote {
  email: string;
  name?: string;
  /** 고른 항목 번호(0부터). 목록만 읽었을 때는 없음 */
  choices?: number[];
  at: string;
  /** 응답 파일을 읽지 못함(손상·일시 오류): 집계·'투표함'에서 뺀다 */
  unread?: boolean;
}

export interface IPollState {
  p: IPoll;
  votes: IVote[];
  /** 응답 내용까지 읽었는지 */
  full: boolean;
  webUrl?: string;
}

export interface IPollDraft {
  question: string;
  options: string[];
  multi: boolean;
  anonymous: boolean;
  showResults: boolean;
  due?: string;
  /** 만든 사람도 투표에 참여 */
  includeMe: boolean;
}

const lower = (s?: string): string => (s || '').trim().toLowerCase();

export const newPollId = newCircularId;
export const voteFile = (email: string): string => `${VOTE_PREFIX}${safeName(lower(email))}.json`;

export function voteEmail(fileName: string): string | undefined {
  if (fileName.indexOf(VOTE_PREFIX) !== 0 || !/\.json$/i.test(fileName)) return undefined;
  return lower(fileName.slice(VOTE_PREFIX.length).replace(/\.json$/i, ''));
}

/** 만들기 전에 확인: 문제가 있으면 그 글 */
export function draftProblem(d: Pick<IPollDraft, 'question' | 'options'>): string | undefined {
  if (!d.question.trim()) return '질문을 적어 주세요.';
  if (d.question.trim().length > MAX_QUESTION) return `질문이 너무 깁니다. ${MAX_QUESTION}자까지 적어 주세요.`;
  const opts = cleanOptions(d.options);
  const long = opts.find((o) => o.length > MAX_OPTION_LEN);
  if (long) return `항목이 너무 깁니다(${long.slice(0, 10)}…). 항목은 ${MAX_OPTION_LEN}자까지입니다.`;
  if (opts.length < 2) return '항목을 두 개 이상 적어 주세요.';
  if (opts.length > MAX_OPTIONS) return `항목은 ${MAX_OPTIONS}개까지입니다.`;
  const seen: { [k: string]: boolean } = {};
  for (const o of opts) {
    if (seen[o]) return `같은 항목이 두 번 있습니다: ${o}`;
    seen[o] = true;
  }
  return undefined;
}

export function cleanOptions(options: string[]): string[] {
  return options.map((o) => o.trim()).filter((o) => !!o);
}

/** tag: 같은 초에 만든 두 투표가 같은 폴더를 쓰지 않게 번호 끝에 붙이는 임의 글자(M-24). 시험에서만 ''로 뺀다 */
export function makePoll(d: IPollDraft, me: ICircularPerson, to: ICircularPerson[], now: Date = new Date(), tag: string = randomTag()): IPoll {
  const people = d.includeMe ? to.concat(me) : to.slice();
  const uniq = people.filter((p, i) => people.findIndex((x) => lower(x.email) === lower(p.email)) === i);
  return {
    id: newPollId(me.email, now, tag || undefined),
    question: d.question.trim(),
    options: cleanOptions(d.options),
    multi: d.multi,
    anonymous: d.anonymous,
    showResults: d.showResults,
    by: me.name,
    byEmail: lower(me.email),
    byId: me.id,
    at: now.toISOString(),
    ...(d.due ? { due: d.due } : {}),
    to: uniq
  };
}

export function isVoter(p: IPoll, email: string): boolean {
  const m = lower(email);
  return p.to.some((x) => lower(x.email) === m);
}

export function isOwner(p: IPoll, email: string): boolean {
  return lower(p.byEmail) === lower(email);
}

export function myVote(s: IPollState, email: string): IVote | undefined {
  const m = safeName(lower(email));
  return s.votes.find((v) => v.email === m && !v.unread);
}

/** 익명 투표를 하는 분께 보이는 안내(R2U-9: 완전한 비밀 투표로 믿지 않게, 짧고 차분하게) */
export const ANON_NOTE = 'ℹ️ 익명 투표: 앱 화면에는 누가 골랐는지 나오지 않습니다(관리자는 저장 파일에서 볼 수 있음).';

/** 지워진 투표에 쓰려 할 때(지워진 투표를 다시 만들지 않는다) */
export const POLL_GONE_MSG = "그 투표는 지워졌습니다. 위 '🔄 새로 고침'을 눌러 목록을 다시 확인해 주세요.";
export function isPollGone(e: unknown): boolean {
  return !!e && (e as { pollGone?: boolean }).pollGone === true;
}
const pollGone = (): Error => Object.assign(new Error(POLL_GONE_MSG), { pollGone: true });

/** 아직 투표를 받는지 */
export function isOpen(p: IPoll, today: string = isoDate()): boolean {
  return !p.closed && !(p.due && p.due < today);
}

/** 결과를 볼 수 있는지 */
export function canSeeResults(s: IPollState, email: string, admin: boolean, today: string = isoDate()): boolean {
  if (admin || isOwner(s.p, email)) return true;
  if (!s.p.showResults) return false;
  return !!myVote(s, email) || !isOpen(s.p, today);
}

export interface ITally {
  /** 항목별 표 수 */
  counts: number[];
  /** 항목별 고른 분(익명이면 빈 목록) */
  names: string[][];
  /** 투표한 분 수 */
  voters: number;
  /** 아직 안 한 분 */
  waiting: ICircularPerson[];
}

export function tally(s: IPollState): ITally {
  const counts = s.p.options.map(() => 0);
  const names: string[][] = s.p.options.map(() => []);
  const nameOf: { [email: string]: string } = {};
  s.p.to.forEach((x) => (nameOf[safeName(lower(x.email))] = x.name));
  // 받는 분(투표할 분)의 응답만 센다. 읽지 못한 응답은 뺀다
  const counted = s.votes.filter((v) => !v.unread && Object.prototype.hasOwnProperty.call(nameOf, v.email));
  for (const v of counted) {
    // 저장된 응답이 잘못돼 있어도(1.5·문자·같은 번호 두 번) 멈추지 않고 그 값만 건너뛴다
    const seen: number[] = [];
    for (const c of Array.isArray(v.choices) ? v.choices : []) {
      if (!isChoiceIndex(c, counts.length) || seen.indexOf(c) >= 0) continue;
      seen.push(c);
      counts[c]++;
      if (!s.p.anonymous) names[c].push(nameOf[v.email] || v.name || v.email);
    }
  }
  const voted: { [email: string]: boolean } = {};
  counted.forEach((v) => (voted[v.email] = true));
  return {
    counts,
    names: names.map((n) => n.sort((a, b) => a.localeCompare(b, 'ko'))),
    voters: counted.length,
    waiting: s.p.to.filter((x) => !voted[safeName(lower(x.email))])
  };
}

/** 다시 알릴 분: 아직 안 한 분에서 나와, 응답 파일은 있는데 읽지 못한 분(이미 투표했을 수 있음)을 뺀다 */
export function pollRemindTargets(s: IPollState, myEmail: string): ICircularPerson[] {
  const unread: { [email: string]: boolean } = {};
  s.votes.forEach((v) => v.unread && (unread[v.email] = true));
  return tally(s).waiting.filter((w) => !!w.id && lower(w.email) !== lower(myEmail) && !unread[safeName(lower(w.email))]);
}

/** 보기 번호로 쓸 수 있는 값인가(0부터, 보기 수보다 작은 정수) */
export function isChoiceIndex(c: unknown, optionCount: number): c is number {
  return typeof c === 'number' && Number.isInteger(c) && c >= 0 && c < optionCount;
}

/** 고른 것 정리: 하나 고르기면 하나만, 범위 밖·정수 아님·겹침은 뺌 */
export function cleanChoices(p: IPoll, choices: number[]): number[] {
  const list: unknown[] = Array.isArray(choices) ? choices : [];
  const ok = list.filter((c, i, a): c is number => isChoiceIndex(c, p.options.length) && a.indexOf(c) === i).sort((a, b) => a - b);
  return p.multi ? ok : ok.slice(0, 1);
}

/** 결과 CSV(엑셀에서 열림) */
export function pollCsv(s: IPollState): string {
  const q = (x: string): string => (/[",\n]/.test(x) ? `"${x.replace(/"/g, '""')}"` : x);
  const t = tally(s);
  const lines: string[] = [];
  lines.push(['질문', s.p.question].map(q).join(','));
  lines.push(['항목', '표 수', s.p.anonymous ? '' : '고른 분'].map(q).join(','));
  s.p.options.forEach((o, i) => lines.push([o, String(t.counts[i]), s.p.anonymous ? '' : t.names[i].join(' ')].map(q).join(',')));
  lines.push('');
  lines.push(['투표한 분', `${t.voters}/${s.p.to.length}`].map(q).join(','));
  if (t.waiting.length) lines.push(['아직 안 한 분', t.waiting.map((w) => w.name).join(' ')].map(q).join(','));
  return '﻿' + lines.join('\r\n');
}

/** 바로가기 'chat:poll:번호'의 'poll:번호' 부분 → 번호 */
export function pollIdFromArg(arg: string | undefined): string | undefined {
  // 번호에는 계정 앞부분이 들어가 '.'이 있을 수 있다(kim.a 같은 계정)
  const m = /^poll:([\w.-]+)$/.exec(arg || '');
  return m ? m[1] : undefined;
}

/** 채팅에 있는 링크에서 투표 번호 찾기(앱 바로가기 링크) */
export function pollIdFromUrl(url: string): string | undefined {
  let u = url;
  try {
    u = decodeURIComponent(url);
  } catch {
    /* 그대로 */
  }
  const m = /chat:poll:([\w.-]+)/.exec(u);
  return m ? m[1] : undefined;
}

// ---------------------------------------------------------------- 채팅에 보낼 카드·글

function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function metaLine(p: IPoll): string {
  return [`${p.by} 선생님`, p.multi ? '여러 개 고르기' : '하나 고르기', p.anonymous ? '익명(관리자는 볼 수 있음)' : '', p.due ? `${dueLabel(p.due)}까지` : '']
    .filter((x) => !!x)
    .join(' · ');
}

/** Teams 적응형 카드(단추는 앱을 여는 링크) */
export function pollCard(p: IPoll, link?: string, remind?: boolean): Record<string, unknown> {
  return {
    type: 'AdaptiveCard',
    $schema: 'http://adaptivecards.io/schemas/adaptive-card.json',
    version: '1.4',
    msteams: { width: 'Full' },
    body: [
      { type: 'TextBlock', text: remind ? '⏰ 투표 요청' : '📊 투표', size: 'Small', weight: 'Bolder', color: 'Accent' },
      { type: 'TextBlock', text: p.question, wrap: true, size: 'Medium', weight: 'Bolder', spacing: 'Small' },
      { type: 'TextBlock', text: metaLine(p), wrap: true, isSubtle: true, size: 'Small', spacing: 'None' },
      {
        type: 'Container',
        spacing: 'Medium',
        items: p.options.map((o, i) => ({ type: 'TextBlock', text: `${i + 1}. ${o}`, wrap: true, spacing: 'Small' }))
      },
      ...(link ? [] : [{ type: 'TextBlock', text: "앱의 '선생님께 채팅 보내기 › 투표'에서 투표해 주세요.", wrap: true, isSubtle: true, size: 'Small' }])
    ],
    actions: link ? [{ type: 'Action.OpenUrl', title: remind ? '🗳️ 지금 투표하기' : '🗳️ 투표하기', url: link }] : []
  };
}

/** 카드를 못 보낼 때 쓰는 글 */
export function pollHtml(p: IPoll, link?: string, remind?: boolean): string {
  return [
    `<p>${remind ? '⏰' : '📊'} <b>[${remind ? '투표 요청' : '투표'}] ${esc(p.question)}</b></p>`,
    `<p style="color:#888;font-size:12px">${esc(metaLine(p))}</p>`,
    `<p>${p.options.map((o, i) => `${i + 1}. ${esc(o)}`).join('<br>')}</p>`,
    link ? `<p><a href="${esc(link)}">🗳️ 투표하기</a></p>` : "<p>앱의 <b>선생님께 채팅 보내기 › 투표</b>에서 투표해 주세요.</p>"
  ].join('');
}

// ---------------------------------------------------------------- 저장소

export class PollStore {
  constructor(private graph: Graph, private loc: IStoreLocation) {}

  private async item(rel: string): Promise<IDriveItem | undefined> {
    if (this.loc.folderId) return this.graph.childAt(this.loc.driveId, this.loc.folderId, rel);
    return this.graph.getItemByPath(this.loc.driveId, `${this.loc.path}/${rel}`);
  }

  private async json<T>(it: IDriveItem): Promise<T> {
    const buf = await this.graph.downloadItem(it, this.loc.driveId);
    return (buf instanceof ArrayBuffer ? JSON.parse(new TextDecoder('utf-8').decode(buf)) : buf) as T;
  }

  /** 투표 폴더들(최근 것부터) */
  public async folders(): Promise<IDriveItem[]> {
    const root = await this.item(POLL_DIR);
    if (!root) return [];
    const list = await this.graph.listChildren(this.loc.driveId, root.id);
    return list.filter((x) => !!x.folder).sort((a, b) => (a.name < b.name ? 1 : a.name > b.name ? -1 : 0));
  }

  /** 투표 하나. full이면 응답 내용(고른 항목)까지 읽는다 */
  public async read(folder: IDriveItem, full: boolean): Promise<IPollState | undefined> {
    const kids = await this.graph.listChildren(this.loc.driveId, folder.id);
    const meta = kids.find((k) => k.name === META);
    if (!meta) return undefined;
    const p = await this.json<IPoll>(meta);
    if (!p || !p.id || !Array.isArray(p.to) || !Array.isArray(p.options)) return undefined;
    const files = kids.filter((k) => !!voteEmail(k.name));
    const votes: IVote[] = full
      ? await pool(files, 6, async (k) => {
          const v = await this.json<IVote>(k).catch(() => undefined);
          const ok = !!v && Array.isArray(v.choices);
          const out: IVote = { email: voteEmail(k.name) as string, name: v && v.name, choices: ok ? (v as IVote).choices!.map(Number).filter((c) => Number.isInteger(c)) : undefined, at: k.lastModifiedDateTime || (v && v.at) || '' };
          if (!ok) out.unread = true;
          return out;
        })
      : files.map((k) => ({ email: voteEmail(k.name) as string, at: k.lastModifiedDateTime || '' }));
    return { p, votes, full, webUrl: folder.webUrl };
  }

  /**
   * 최근 투표 limit개. opts가 없으면 예전처럼 최근 폴더 limit개를 읽는다.
   * opts.keep: 이 조건에 맞는 투표만 limit개가 될 때까지 더 오래된 폴더도 읽는다(M-10: 남의 투표가 많아도 나에게 온 투표가 빠지지 않게).
   * opts.me: 내 응답 파일은 내용까지 읽어 myVote(s, me).choices가 채워진다(M-6).
   * opts.full: 이 조건에 맞는 투표는 응답 내용까지 읽는다(결과를 볼 수 있는 투표만, M-6).
   * failed: 읽다가 오류가 난 투표 수
   */
  public async list(
    limit: number,
    opts?: { keep?: (s: IPollState) => boolean; me?: string; full?: (s: IPollState) => boolean; maxScan?: number }
  ): Promise<{ items: IPollState[]; more: boolean; failed: number }> {
    const fs = await this.folders();
    const n = Math.max(1, Math.floor(limit) || 1);
    let failed = 0;
    const readOne = async (f: IDriveItem): Promise<IPollState | undefined> => {
      try {
        const s = await this.read(f, false);
        if (!s || !opts) return s;
        if (opts.keep && !opts.keep(s)) return undefined;
        if (opts.full && opts.full(s)) return (await this.read(f, true)) || s;
        if (opts.me) return await this.withMyVote(s, opts.me);
        return s;
      } catch {
        failed++;
        return undefined;
      }
    };
    if (!opts || !opts.keep) {
      const read = await pool(fs.slice(0, n), 6, readOne);
      return { items: read.filter((x): x is IPollState => !!x), more: fs.length > n, failed };
    }
    // 조건에 맞는 투표가 n개가 될 때까지 묶음으로 읽는다(너무 많이 읽지 않게 maxScan까지만)
    const maxScan = Math.max(n, opts.maxScan || n * 6);
    const items: IPollState[] = [];
    let i = 0;
    while (i < fs.length && i < maxScan && items.length < n) {
      const batch = fs.slice(i, Math.min(i + Math.max(12, n - items.length), maxScan));
      i += batch.length;
      const read = await pool(batch, 6, readOne);
      read.forEach((x) => x && items.length < n && items.push(x));
    }
    return { items, more: i < fs.length, failed };
  }

  /** 응답 목록은 이름만 읽은 상태에서 내 응답 파일만 내용까지 읽는다 */
  private async withMyVote(s: IPollState, email: string): Promise<IPollState> {
    const m = safeName(lower(email));
    const v = s.votes.find((x) => x.email === m);
    if (!v) return s;
    const it = await this.item(`${POLL_DIR}/${s.p.id}/${voteFile(email)}`);
    const body = it ? await this.json<IVote>(it).catch(() => undefined) : undefined;
    const ok = !!body && Array.isArray(body.choices);
    const mine: IVote = { ...v, choices: ok ? (body as IVote).choices!.filter((c) => Number.isInteger(c)) : undefined, ...(ok ? {} : { unread: true }) };
    return { ...s, votes: s.votes.map((x) => (x === v ? mine : x)) };
  }

  public async reload(id: string): Promise<IPollState | undefined> {
    const f = await this.item(`${POLL_DIR}/${id}`);
    return f ? this.read(f, true) : undefined;
  }

  public async save(p: IPoll): Promise<void> {
    await writeJson(this.graph, this.loc, `${POLL_DIR}/${p.id}/${META}`, p);
  }

  /** 투표.json만 새로 읽기(응답은 안 읽음) */
  public async meta(id: string): Promise<IPoll | undefined> {
    const it = await this.item(`${POLL_DIR}/${id}/${META}`);
    if (!it) return undefined;
    const p = await this.json<IPoll>(it);
    return p && p.id ? p : undefined;
  }

  /**
   * 설정 일부만 바꿔 저장(마감·다시 알림). 그사이 다른 분이 바꾼 것을 덮지 않도록
   * 저장 직전에 최신 투표.json을 읽어 바꿀 칸만 고친다. 고친 최신 투표를 돌려준다
   */
  public async update(p: IPoll, patch: (cur: IPoll) => Partial<IPoll>): Promise<IPoll> {
    // 읽은 판(eTag)일 때만 쓰고, 그사이 다른 화면이 저장했으면 다시 읽어 바꿀 칸만 다시 얹는다(M-25).
    // 그사이 지워졌으면 다시 만들지 않는다
    let gone = false;
    let out: IPoll | undefined;
    try {
      out = await updateJson<IPoll>(this.graph, this.loc, `${POLL_DIR}/${p.id}/${META}`, (cur) => {
        if (!cur || !cur.id) {
          gone = true;
          return undefined;
        }
        const next: IPoll = { ...cur, ...patch(cur) };
        // undefined로 지운 칸은 파일에서도 뺀다
        (Object.keys(next) as (keyof IPoll)[]).forEach((k) => next[k] === undefined && delete next[k]);
        return next;
      });
    } catch (e) {
      if (e instanceof StoreConflictError) throw new Error('다른 화면에서 같은 투표를 동시에 고치고 있습니다. 잠시 뒤 다시 해 주세요.');
      throw e;
    }
    if (gone || !out) throw pollGone();
    return out;
  }

  /** 투표 저장. 그사이 마감됐으면(화면을 마감 전에 열어 둔 경우) 저장하지 않고 알린다 */
  public async vote(p: IPoll, me: { name: string; email: string }, choices: number[]): Promise<void> {
    const cur = await this.meta(p.id);
    if (!cur) throw pollGone();
    if (!isOpen(cur)) throw new Error("이미 마감된 투표입니다. 위 '🔄 새로 고침'을 눌러 결과를 확인해 주세요.");
    // 저장된 최신 투표(보기 수·하나 고르기·익명)를 기준으로 정리한다
    const body: IVote = { email: lower(me.email), choices: cleanChoices(cur, choices), at: new Date().toISOString() };
    if (!body.choices!.length) throw new Error('고른 항목이 없습니다.');
    if (!cur.anonymous) body.name = me.name;
    await writeJson(this.graph, this.loc, `${POLL_DIR}/${p.id}/${voteFile(me.email)}`, body);
  }

  public async remove(id: string): Promise<void> {
    const f = await this.item(`${POLL_DIR}/${id}`);
    if (f) await this.graph.call('DELETE', `/drives/${this.loc.driveId}/items/${f.id}`);
  }
}
