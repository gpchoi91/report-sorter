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
  const out: IChatLinks = { parts: groups.map((g) => ({ url: chatUrl(g, opts.topic), count: g.length })), total: users.length, blank, self };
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
