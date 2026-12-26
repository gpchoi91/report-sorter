import { Graph, silentScopes } from './graph';
import { CHAT_READ_SCOPES } from './directChat';
import { excludedText } from './teamMembers';

/**
 * 분반 명단 '팀즈 단체 채팅 열기'(11회차 g3): Teams 딥링크로 학생을 넣은 새 단체 채팅 창을 연다(보내기 전까지 아무것도 만들어지지 않음).
 * https://teams.microsoft.com/l/chat/0/0?users=계정1,계정2,...&topicName=이름 (공식 문서 'Deep link to start a new chat')
 *
 * 한도
 *  - Teams 단체 채팅 인원은 공식 250명(나 포함) → 한 채팅에 학생 249명까지.
 *  - 딥링크 주소가 너무 길면 브라우저·Teams가 자르거나 열지 못한다. 공식 한도는 없지만 오래된 브라우저·프록시의 안전선인
 *    2,000자를 넘지 않게 나눈다(학생 계정 26_10101@학교주소가 25자 안팎이라 한 번에 70명쯤).
 *  - 넘으면 1/2, 2/2처럼 나눠 연다(나눌 때는 고르게).
 * 나(로그인한 선생님)는 Teams가 저절로 넣으므로 뺀다. MS 계정이 빈 학생은 빼고 몇 명 뺐는지 알린다.
 *
 * 이 딥링크는 '새 채팅 시작' 주소라, 같은 학생들과 만든 단체 채팅이 이미 있어도 Teams가 새 방을 만든다(특히 방 이름을 붙이면).
 * 그래서 단추를 누르면 먼저 내 채팅 목록에서 같은 사람들만 든 단체 채팅을 찾아(findGroupChat) 있으면 그 방을 열고,
 * 없거나 찾지 못했을 때만 이 새 채팅 주소를 연다(44회차, 사용자 제보: 다시 누르면 새 방이 생김).
 */
export const GROUP_CHAT_MAX_MEMBERS = 250;
/** 한 채팅에 넣는 학생 수 상한(나 1명을 뺀 수) */
export const GROUP_CHAT_MAX_OTHERS = GROUP_CHAT_MAX_MEMBERS - 1;
/** 딥링크 주소 길이 안전선 */
export const DEEP_LINK_MAX_CHARS = 2000;

const CHAT_BASE = 'https://teams.microsoft.com/l/chat/0/0';

export interface IChatLinkPart {
  url: string;
  /** 이 채팅에 넣는 학생 수 */
  count: number;
  /** 이 채팅에 넣는 학생 계정(나 빼고). 기존 단체 채팅 찾기에 씀 */
  users: string[];
}

export interface IChatLinks {
  parts: IChatLinkPart[];
  /** 넣는 학생 수(겹친 계정·나 빼고) */
  total: number;
  /** MS 계정이 비어 뺀 학생 수 */
  blank: number;
  /** 나(로그인한 선생님)와 같은 계정이라 뺀 수(R37U-1: 단추가 0개인 까닭이 '나뿐'인지 가리려고) */
  self?: number;
  /** 나눠 연 까닭(여러 개일 때만): 'members' = 채팅 인원 한도, 'length' = 주소 길이(R12U-11) */
  why?: 'members' | 'length';
}

function chatUrl(users: string[], topic?: string): string {
  const q = `users=${users.map((u) => encodeURIComponent(u)).join(',')}`;
  // 이름은 단체 채팅(나 말고 2명 이상)에서만 쓰인다
  return `${CHAT_BASE}?${q}${topic && users.length > 1 ? `&topicName=${encodeURIComponent(topic)}` : ''}`;
}

function fits(users: string[], topic: string | undefined, maxChars: number): boolean {
  return users.length <= GROUP_CHAT_MAX_OTHERS && chatUrl(users, topic).length <= maxChars;
}

/**
 * 학생 MS 계정 목록 → 단체 채팅 딥링크(나눠야 하면 여러 개). 빈 계정·겹친 계정(대소문자 무시)·나는 뺀다.
 * maxChars는 시험용
 */
export function groupChatLinks(emails: (string | undefined)[], opts: { me?: string; topic?: string; maxChars?: number } = {}): IChatLinks {
  const maxChars = opts.maxChars || DEEP_LINK_MAX_CHARS;
  const me = (opts.me || '').trim().toLowerCase();
  const seen: { [k: string]: boolean } = {};
  const users: string[] = [];
  let blank = 0;
  let self = 0;
  for (const raw of emails) {
    const e = (raw || '').trim();
    if (!e) {
      blank++;
      continue;
    }
    const k = e.toLowerCase();
    if (k === me) {
      self++;
      continue;
    }
    if (seen[k]) continue;
    seen[k] = true;
    users.push(e);
  }
  if (!users.length) return { parts: [], total: 0, blank, self };
  // 먼저 앞에서부터 꽉 채워 몇 묶음이 필요한지 세고
  const greedy: string[][] = [];
  let cur: string[] = [];
  for (const u of users) {
    if (cur.length && !fits(cur.concat(u), opts.topic, maxChars)) {
      greedy.push(cur);
      cur = [];
    }
    cur.push(u);
  }
  greedy.push(cur);
  // 같은 묶음 수로 고르게 나눈다(40·38처럼). 고르게 나눈 것이 한도를 넘으면 꽉 채운 쪽을 쓴다
  let groups = greedy;
  if (greedy.length > 1) {
    const n = greedy.length;
    const even: string[][] = [];
    let at = 0;
    for (let i = 0; i < n; i++) {
      const size = Math.ceil((users.length - at) / (n - i));
      even.push(users.slice(at, at + size));
      at += size;
    }
    if (even.every((g) => fits(g, opts.topic, maxChars))) groups = even;
  }
  const out: IChatLinks = { parts: groups.map((g) => ({ url: chatUrl(g, opts.topic), count: g.length, users: g })), total: users.length, blank, self };
  if (groups.length > 1) out.why = users.length > GROUP_CHAT_MAX_OTHERS ? 'members' : 'length';
  return out;
}

/** 화면의 단추 이름 그대로(R37U-1 안내 글에서 씀) */
export const GROUP_CHAT_OPEN_LABEL = '팀즈 단체 채팅 열기';
export const TEAM_ADD_LABEL = '팀에 구성원 넣기';

/**
 * 단추 아래 한 줄 안내(나눠 열기·뺀 학생). 알릴 것이 없으면 ''.
 * 나눈 까닭은 실제 까닭 하나만(R12U-11). gone = 학생 명단에 없어(전출 등) 미리 뺀 학생 수(분반 명단, R12F-10)
 * 넣을 학생이 하나도 없어 단체 채팅·팀 넣기 단추가 아예 없을 때는(모두 MS 계정 빈칸·모두 학생 명단에 없음) '빼고 엽니다' 대신
 * 단추가 없는 까닭과 생기게 하는 방법을 알린다(R37U-1). 나와 같은 계정만 있을 때(팀 넣기 단추는 있음)는 앞 글 그대로
 */
export function groupChatNote(l: IChatLinks, gone?: number): string {
  if (!l.parts.length && !l.self && (l.blank > 0 || (gone || 0) > 0)) {
    const why = excludedText(l.blank, gone || 0, '', '뿐이라');
    const fix = l.blank > 0 ? ' 학생 통합 자료에 MS 계정을 넣으면 생겨요.' : '';
    return `${why} '${GROUP_CHAT_OPEN_LABEL}'·'${TEAM_ADD_LABEL}' 단추가 없어요.${fix}`;
  }
  const out: string[] = [];
  if (l.parts.length > 1) {
    const why = l.why === 'members' ? `한 채팅에 ${GROUP_CHAT_MAX_MEMBERS}명(나 포함)까지만 들어가서` : '학생이 많아 한 번에 열 수 없어';
    out.push(`${why} 단체 채팅을 ${l.parts.length}개로 나눠 엽니다.`);
  }
  const ex = excludedText(l.blank, gone || 0, '', '은 빼고 엽니다.');
  if (ex) out.push(ex);
  return out.join(' ');
}

/** 내 채팅 목록에서 읽는 채팅 하나(기존 단체 채팅 찾기에 쓰는 칸만. 메시지 내용은 쓰지 않음) */
interface IRawGroupChat {
  id?: string;
  chatType?: string;
  topic?: string;
  webUrl?: string;
  /** 방을 만든 때(지난 학년도 방 가리기) */
  createdDateTime?: string;
  lastUpdatedDateTime?: string;
  lastMessagePreview?: { createdDateTime?: string };
  members?: IRawMember[];
}
interface IRawMember {
  userId?: string;
  email?: string;
}

/** 찾은 기존 단체 채팅 */
export interface IFoundChat {
  id: string;
  url: string;
}

/** 나(로그인한 선생님): 채팅 구성원에서 빼는 데 쓴다. id가 있으면 id로, 없으면 계정으로 */
export interface IChatMe {
  id?: string;
  mail?: string;
}

/** 기존 단체 채팅 찾기에 기다리는 시간 상한(ms). 넘으면 새 채팅 주소로 연다 */
export const FIND_CHAT_TIMEOUT_MS = 8000;
/** 최근 채팅을 몇 쪽(한 쪽 50개)까지 볼지 */
export const FIND_CHAT_MAX_PAGES = 4;
/** 구성원이 덜 와 보이는 채팅을 구성원 목록으로 다시 확인하는 수 상한 */
export const FIND_CHAT_MAX_RECHECK = 5;
/** 찾은 방을 기억하는 시간(ms). 그 사이 방을 나가거나 지웠을 수 있어 길게 두지 않는다 */
export const FOUND_CHAT_TTL_MS = 5 * 60 * 1000;

const low = (e: string | undefined): string => String(e || '').trim().toLowerCase();
const memberKey = (emails: string[]): string =>
  emails
    .map(low)
    .filter((e) => !!e)
    .sort()
    .join(',');

/** 이번에 앱을 연 동안 찾은 방(같은 사람들 → 채팅). 다시 누를 때 바로 연다 */
const found: { [key: string]: IFoundChat & { at: number } } = {};

/** 시험용: 기억한 방 비우기 */
export function resetFoundChats(): void {
  Object.keys(found).forEach((k) => delete found[k]);
}

/** 채팅을 여는 주소. Graph가 준 webUrl이 Teams 채팅 주소면 그대로, 아니면 채팅 id로 만든다(https만) */
export function existingChatUrl(c: { id: string; webUrl?: string }): string {
  const w = String(c.webUrl || '').trim();
  if (/^https:\/\/teams\.microsoft\.com\/l\/chat\/[^\s]+$/i.test(w)) return w;
  return `https://teams.microsoft.com/l/chat/${encodeURIComponent(c.id)}/conversations`;
}

/** 채팅 구성원에서 나를 뺀 계정들과, 계정(email)이 비어 누군지 모르는 구성원 수 */
function othersOf(members: IRawMember[], me: IChatMe): { emails: string[]; unknown: number } {
  const myId = (me.id || '').trim();
  const myMail = low(me.mail);
  const emails: string[] = [];
  let unknown = 0;
  for (const m of members) {
    if (!m) continue;
    if (myId && m.userId === myId) continue;
    const e = low(m.email);
    if (myMail && e === myMail) continue;
    if (!e) unknown++;
    else emails.push(e);
  }
  return { emails, unknown };
}

/** 이번 학년도(3월 1일부터)에 만든 방인지. 만든 때를 모르면 그렇다고 본다 */
function madeThisYear(at: string | undefined): boolean {
  const t = Date.parse(at || '');
  if (isNaN(t)) return true;
  const now = new Date();
  return t >= new Date(now.getMonth() < 2 ? now.getFullYear() - 1 : now.getFullYear(), 2, 1).getTime();
}

/**
 * 이 채팅을 열어도 되는지.
 *  - 'same': 나와 users(나 빼고)만 든 단체 채팅
 *  - 'topic': 방 이름이 topic과 같고 users가 모두 들어 있음(다른 선생님을 더 넣었거나 전출 학생이 남은 방).
 *    계정이 비어 보이는 구성원(메일함 없는 학생 등)이 있으면, 못 찾은 학생 수가 그 수 이하일 때 들어 있다고 본다.
 *    다만 방 이름에는 학년도가 없어 작년 방(지운 계정은 비어 보임)도 이름이 같으므로, 학생 절반 이상이 실제로 확인되고 이번 학년도에 만든 방일 때만
 *  - 'short': 구성원이 덜 와서(목록이 잘렸을 수 있음) 다시 확인할 방. 들어 있는 사람이 모두 users 안이거나, 방 이름이 같을 때
 *  - undefined: 다른 방
 * 방 이름이 다른 방은 계정이 빈 구성원이 있으면 누군지 몰라 열지 않는다
 */
export function chatMatch(c: IRawGroupChat, users: string[], me: IChatMe, topic?: string): 'same' | 'topic' | 'short' | undefined {
  if (!c.id || c.chatType !== 'group' || !c.members) return undefined;
  const { emails, unknown } = othersOf(c.members, me);
  const want = memberKey(users).split(',');
  const has: { [k: string]: boolean } = {};
  emails.forEach((e) => (has[e] = true));
  if (!unknown && memberKey(emails) === want.join(',')) return 'same';
  const missing = want.filter((u) => !has[u]).length;
  const sameTopic = !!topic && (c.topic || '').trim() === topic.trim();
  if (sameTopic && (!missing || (missing <= unknown && missing * 2 <= want.length && madeThisYear(c.createdDateTime)))) return 'topic';
  const total = emails.length + unknown;
  if (total < want.length) {
    const wantSet: { [k: string]: boolean } = {};
    want.forEach((u) => (wantSet[u] = true));
    if (sameTopic || (!unknown && emails.every((e) => wantSet[e]))) return 'short';
  }
  return undefined;
}

/** 시험용(예전 이름): 나와 users만 든 단체 채팅인지 */
export function sameGroupChat(c: IRawGroupChat, users: string[], me: string | IChatMe): boolean {
  return chatMatch(c, users, typeof me === 'string' ? { mail: me } : me) === 'same';
}

const lastAt = (c: IRawGroupChat): string => (c.lastMessagePreview && c.lastMessagePreview.createdDateTime) || c.lastUpdatedDateTime || '';

/**
 * 나와 users(학생 계정, 나 빼고)가 든 기존 단체 채팅 찾기. 없거나 읽지 못하면 undefined(새 채팅 주소로 염).
 * 채팅 목록·구성원 계정·마지막 메시지 시각만 읽고 메시지 내용은 쓰지 않는다. 이미 동의된 채팅 읽기 권한(Chat.Read)으로만 읽고
 * 동의 창은 띄우지 않는다(silent). 먼저 방 이름(topic)이 같은 채팅을 보고, 없으면 최근 채팅을 FIND_CHAT_MAX_PAGES쪽까지 본다
 * (방 이름을 바꾼 채팅도 찾게). 같은 방이 여러 개면(예전에 단추가 새 방을 만들던 때 생긴 것) 가장 최근에 대화한 방.
 * 찾은 방은 FOUND_CHAT_TTL_MS 동안 기억한다. 계정·결과는 기록·콘솔에 남기지 않는다
 */
export async function findGroupChat(graph: Graph, users: string[], opts: { me?: string | IChatMe; topic?: string } = {}): Promise<IFoundChat | undefined> {
  const key = memberKey(users);
  if (!key || users.length < 2) return undefined;
  const hit = found[key];
  if (hit && Date.now() - hit.at < FOUND_CHAT_TTL_MS) return { id: hit.id, url: hit.url };
  const me: IChatMe = typeof opts.me === 'string' ? { mail: opts.me } : opts.me || {};
  const topic = (opts.topic || '').trim();
  const scopes = silentScopes(CHAT_READ_SCOPES);
  const get = <T>(path: string): Promise<T> => graph.call<T>('GET', path, undefined, undefined, scopes);
  type Page = { value?: IRawGroupChat[]; '@odata.nextLink'?: string };
  let rechecks = 0;
  /** 이 쪽에서 열 수 있는 방들 중 가장 최근 방(구성원이 덜 온 방은 구성원 목록으로 다시 확인) */
  const pick = async (list: IRawGroupChat[] | undefined): Promise<IFoundChat | undefined> => {
    const ok: { c: IRawGroupChat; same: boolean }[] = [];
    for (const c of list || []) {
      let m = chatMatch(c, users, me, topic);
      if (m === 'short' && rechecks < FIND_CHAT_MAX_RECHECK) {
        rechecks++;
        try {
          const r = await get<{ value?: IRawMember[] }>(`/chats/${encodeURIComponent(c.id as string)}/members`);
          m = chatMatch({ ...c, members: r.value || [] }, users, me, topic);
        } catch {
          m = undefined;
        }
      }
      if (m === 'same' || m === 'topic') ok.push({ c, same: m === 'same' });
    }
    if (!ok.length) return undefined;
    // 정확히 같은 방을 먼저, 그다음 가장 최근에 대화한 방
    ok.sort((a, b) => {
      if (a.same !== b.same) return a.same ? -1 : 1;
      const ta = lastAt(a.c);
      const tb = lastAt(b.c);
      return ta < tb ? 1 : ta > tb ? -1 : 0;
    });
    const c = ok[0].c;
    return { id: c.id as string, url: existingChatUrl({ id: c.id as string, webUrl: c.webUrl }) };
  };
  const remember = (f: IFoundChat | undefined): IFoundChat | undefined => {
    if (f) found[key] = { ...f, at: Date.now() };
    return f;
  };
  if (topic) {
    let r: Page | undefined;
    try {
      r = await get<Page>(`/me/chats?$filter=${encodeURIComponent(`topic eq '${topic.replace(/'/g, "''")}'`)}&$expand=members,lastMessagePreview&$top=50`);
    } catch {
      r = undefined; // 방 이름으로 못 찾으면 최근 채팅에서
    }
    const f = r && (await pick(r.value));
    if (f) return remember(f);
  }
  let r: Page;
  try {
    r = await get<Page>('/me/chats?$expand=members,lastMessagePreview&$orderby=lastMessagePreview/createdDateTime desc&$top=50');
  } catch {
    // 정렬을 받지 않는 경우(recents와 같은 대비)
    r = await get<Page>('/me/chats?$expand=members&$top=50');
  }
  for (let page = 1; ; page++) {
    const f = await pick(r.value);
    if (f) return remember(f);
    const next = r['@odata.nextLink'];
    if (!next || page >= FIND_CHAT_MAX_PAGES) return undefined;
    r = await get<Page>(next);
  }
}

/**
 * 단추를 눌렀을 때 열 주소: 기존 단체 채팅이 있으면 그 방, 없거나 찾지 못하면(권한 없음·시간 초과·오류) 새 채팅 주소.
 * 학생 1명뿐이면 1:1 채팅이라 Teams가 같은 방을 열어 찾지 않는다
 */
export async function groupChatOpenUrl(
  graph: Graph | undefined,
  part: IChatLinkPart,
  opts: { me?: string | IChatMe; topic?: string; timeoutMs?: number } = {}
): Promise<string> {
  if (!graph || part.users.length < 2) return part.url;
  let timer: ReturnType<typeof setTimeout> | undefined;
  const timeout = new Promise<undefined>((resolve) => {
    timer = setTimeout(() => resolve(undefined), opts.timeoutMs || FIND_CHAT_TIMEOUT_MS);
  });
  try {
    const f = await Promise.race([findGroupChat(graph, part.users, opts).catch(() => undefined), timeout]);
    return f ? f.url : part.url;
  } finally {
    if (timer) clearTimeout(timer);
  }
}
