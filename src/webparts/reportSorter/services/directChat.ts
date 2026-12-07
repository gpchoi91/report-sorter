import { ChatImportance, Graph, IChatAttachment, IChatImageBytes, postChatMessage } from './graph';
import { attachmentId } from './teachers';

/**
 * 채팅 보내기 › 1:1 대화: 한 선생님과의 Teams 1:1 채팅을 읽고 보낸다.
 * 읽기에는 Chat.Read 위임 권한이 더 필요하다(처음 한 번 동의 창이 뜰 수 있음).
 */

export const CHAT_READ_SCOPES = ['https://graph.microsoft.com/Chat.Read'];
export const CHAT_FILES_FOLDER = 'Microsoft Teams 채팅 파일';

export interface IChatMsg {
  id: string;
  at: string;
  fromId?: string;
  fromName: string;
  /** Teams가 준 본문(HTML). 화면에 넣기 전에 반드시 걸러야 한다 */
  html: string;
  deleted: boolean;
  /** 사람이 쓴 메시지가 아닌 것(참가자 추가 등) */
  system: boolean;
  files: { name: string; url: string }[];
  /** 중요(high)·긴급(urgent)이면 */
  importance?: 'high' | 'urgent';
  /** 카드(투표 등): 글 줄과 링크 단추 */
  cards?: IChatCard[];
}

export interface IChatCard {
  lines: string[];
  links: { title: string; url: string }[];
}

export interface IRecent {
  chatId: string;
  userId: string;
  at?: string;
  preview: string;
  fromMe: boolean;
  unread: boolean;
}

interface IRawMsg {
  id: string;
  createdDateTime: string;
  deletedDateTime?: string;
  messageType?: string;
  importance?: string;
  from?: { user?: { id?: string; displayName?: string }; application?: { displayName?: string } };
  body?: { contentType?: string; content?: string };
  attachments?: { id?: string; contentType?: string; contentUrl?: string; name?: string; content?: string }[];
}

interface IRawChat {
  id: string;
  chatType?: string;
  members?: { userId?: string }[];
  viewpoint?: { lastMessageReadDateTime?: string };
  lastMessagePreview?: {
    createdDateTime?: string;
    isDeleted?: boolean;
    body?: { content?: string };
    from?: { user?: { id?: string } };
  };
}

const esc = (s: string): string => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c] as string);

interface ICardNode {
  type?: string;
  text?: string;
  title?: string;
  url?: string;
  items?: ICardNode[];
  columns?: ICardNode[];
  body?: ICardNode[];
  actions?: ICardNode[];
  facts?: { title?: string; value?: string }[];
}

/** 적응형 카드에서 글 줄과 링크 단추만 뽑는다(그 밖의 것은 무시) */
export function cardOf(content: string | undefined): IChatCard | undefined {
  let root: ICardNode;
  try {
    root = JSON.parse(content || '') as ICardNode;
  } catch {
    return undefined;
  }
  if (!root || typeof root !== 'object') return undefined;
  const lines: string[] = [];
  const links: { title: string; url: string }[] = [];
  const walk = (n: ICardNode | undefined, depth: number): void => {
    if (!n || typeof n !== 'object' || depth > 8) return;
    if (n.type === 'TextBlock' && n.text) lines.push(String(n.text));
    if (n.type === 'FactSet' && Array.isArray(n.facts)) n.facts.forEach((f) => lines.push(`${f.title || ''} ${f.value || ''}`.trim()));
    if (n.type === 'Action.OpenUrl' && n.url && /^https?:/i.test(n.url)) links.push({ title: n.title || '열기', url: n.url });
    [n.body, n.items, n.columns, n.actions].forEach((list) => Array.isArray(list) && list.forEach((x) => walk(x, depth + 1)));
  };
  walk(root, 0);
  return lines.length || links.length ? { lines: lines.slice(0, 20), links: links.slice(0, 6) } : undefined;
}

export function toMsg(m: IRawMsg): IChatMsg {
  const content = (m.body && m.body.content) || '';
  const html = m.body && m.body.contentType === 'html' ? content : esc(content).replace(/\r?\n/g, '<br>');
  const user = m.from && m.from.user;
  const app = m.from && m.from.application;
  return {
    id: m.id,
    at: m.createdDateTime,
    fromId: (user && user.id) || undefined,
    fromName: (user && user.displayName) || (app && app.displayName) || '',
    html,
    deleted: !!m.deletedDateTime,
    system: !!m.messageType && m.messageType !== 'message',
    files: (m.attachments || [])
      .filter((a) => a.contentType === 'reference' && a.contentUrl)
      .map((a) => ({ name: a.name || '파일', url: a.contentUrl as string })),
    ...(m.importance === 'high' || m.importance === 'urgent' ? { importance: m.importance } : {}),
    ...cardsOf(m)
  };
}

function cardsOf(m: IRawMsg): { cards?: IChatCard[] } {
  const cards = (m.attachments || [])
    .filter((a) => a.contentType === 'application/vnd.microsoft.card.adaptive')
    .map((a) => cardOf(a.content))
    .filter((c): c is IChatCard => !!c);
  return cards.length ? { cards } : {};
}

/** 미리보기 글(HTML 태그 빼기) */
export function plain(html: string): string {
  return html
    .replace(/<br\s*\/?>/gi, ' ')
    .replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/g, ' ')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&amp;/g, '&')
    .replace(/\s+/g, ' ')
    .trim();
}

/** 최근 대화 미리보기: 글이 없고 첨부(카드·파일)만 있으면 그렇게 적는다 */
export function previewText(html: string): string {
  const t = plain(html);
  return t || (/<attachment/i.test(html) ? '📎 첨부·카드' : '');
}

export function toRecent(c: IRawChat, myId: string): IRecent | undefined {
  if (c.chatType && c.chatType !== 'oneOnOne') return undefined;
  const other = (c.members || []).find((m) => m.userId && m.userId !== myId);
  if (!other || !other.userId) return undefined;
  const p = c.lastMessagePreview;
  const at = p && p.createdDateTime;
  const fromMe = !!(p && p.from && p.from.user && p.from.user.id === myId);
  const read = c.viewpoint && c.viewpoint.lastMessageReadDateTime;
  return {
    chatId: c.id,
    userId: other.userId,
    at: at || undefined,
    preview: p ? (p.isDeleted ? '삭제된 메시지' : previewText((p.body && p.body.content) || '')) : '',
    fromMe,
    unread: !!at && !fromMe && (!read || read < at)
  };
}

/** 오래된 것부터, 같은 메시지는 새것으로 */
export function mergeMsgs(a: IChatMsg[], b: IChatMsg[]): IChatMsg[] {
  const map: { [id: string]: IChatMsg } = {};
  a.concat(b).forEach((m) => (map[m.id] = m));
  return Object.keys(map)
    .map((k) => map[k])
    .sort((x, y) => (x.at < y.at ? -1 : x.at > y.at ? 1 : 0));
}

/** '오후 3:05' 또는 다른 날이면 '12/5(금) 오후 3:05' */
export function msgTime(iso: string, now: Date = new Date()): string {
  const d = new Date(iso);
  const h = d.getHours();
  const t = `${h < 12 ? '오전' : '오후'} ${h % 12 || 12}:${String(d.getMinutes()).padStart(2, '0')}`;
  if (d.toDateString() === now.toDateString()) return t;
  const dow = ['일', '월', '화', '수', '목', '금', '토'][d.getDay()];
  const md = `${d.getMonth() + 1}/${d.getDate()}(${dow})`;
  return d.getFullYear() === now.getFullYear() ? `${md} ${t}` : `${d.getFullYear()}/${md} ${t}`;
}

export class DirectChat {
  private ids: { [userId: string]: string } = {};

  constructor(private graph: Graph, private myId: string) {}

  /** 이 선생님과의 1:1 채팅(없으면 만들고, 있으면 그 채팅) */
  public async chatWith(userId: string, known?: string): Promise<string> {
    if (known) this.ids[userId] = known;
    if (this.ids[userId]) return this.ids[userId];
    const chat = await this.graph.call<{ id: string }>('POST', '/chats', {
      chatType: 'oneOnOne',
      members: [this.myId, userId].map((id) => ({
        '@odata.type': '#microsoft.graph.aadUserConversationMember',
        roles: ['owner'],
        'user@odata.bind': `https://graph.microsoft.com/v1.0/users('${id}')`
      }))
    });
    this.ids[userId] = chat.id;
    return chat.id;
  }

  /** 최근 메시지 50개(next를 주면 그 앞의 50개) */
  public async messages(chatId: string, next?: string): Promise<{ items: IChatMsg[]; next?: string }> {
    const r = await this.graph.call<{ value: IRawMsg[]; '@odata.nextLink'?: string }>(
      'GET',
      next || `/chats/${chatId}/messages?$top=50&$orderby=createdDateTime desc`,
      undefined,
      undefined,
      CHAT_READ_SCOPES
    );
    return { items: r.value.map(toMsg), next: r['@odata.nextLink'] };
  }

  /** 최근 1:1 대화(안 읽은 것 표시). 실패하면 [] */
  public async recents(): Promise<IRecent[]> {
    const get = (q: string): Promise<{ value: IRawChat[] }> => this.graph.call('GET', `/me/chats?${q}`, undefined, undefined, CHAT_READ_SCOPES);
    let r: { value: IRawChat[] };
    try {
      r = await get('$expand=members,lastMessagePreview&$orderby=lastMessagePreview/createdDateTime desc&$top=50');
    } catch {
      r = await get('$expand=members&$top=50');
    }
    const out: IRecent[] = [];
    r.value.forEach((c) => {
      const x = toRecent(c, this.myId);
      if (x) {
        this.ids[x.userId] = x.chatId;
        out.push(x);
      }
    });
    return out;
  }

  /** 본문 속 그림(hostedContents)을 받아 화면에 넣을 주소로 */
  public async image(url: string): Promise<string> {
    const buf = await this.graph.call<ArrayBuffer>('GET', url, undefined, undefined, CHAT_READ_SCOPES, true);
    return URL.createObjectURL(new Blob([buf]));
  }

  /** 파일을 내 OneDrive에 올리고 이 선생님께만 공유 */
  public async attach(files: File[], email: string, onStep?: (s: string) => void): Promise<IChatAttachment[]> {
    if (!files.length) return [];
    const driveId = await this.graph.myDriveId();
    const out: IChatAttachment[] = [];
    for (let i = 0; i < files.length; i++) {
      const f = files[i];
      if (onStep) onStep(`파일 올리는 중 (${i + 1}/${files.length}) ${f.name}`);
      const item = await this.graph.upload(driveId, `${CHAT_FILES_FOLDER}/${f.name}`, await f.arrayBuffer(), 'rename');
      const id = attachmentId(item.eTag);
      if (!id) throw new Error(`${f.name}: 첨부 정보를 만들지 못했습니다.`);
      if (email) await this.graph.shareWith(driveId, item.id, [email]);
      out.push({ id, url: item.webUrl, name: item.name });
    }
    return out;
  }

  public async send(chatId: string, html: string, attachments: IChatAttachment[] = [], importance: ChatImportance = 'normal', images: IChatImageBytes[] = []): Promise<ChatImportance> {
    return postChatMessage(this.graph, chatId, html, attachments, importance, images);
  }
}
