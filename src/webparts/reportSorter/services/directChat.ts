import { ChatImportance, Graph, IChatAttachment, IChatImageBytes, isStatus, postChatMessage, silentScopes } from './graph';
import { attachmentId } from './teachers';
import { safeUrl } from './safeUrl';

/**
 * 채팅 보내기 › 1:1 대화: 한 선생님과의 Teams 1:1 채팅을 읽고 보낸다.
 * 읽기에는 Chat.Read 위임 권한이 더 필요하다(처음 한 번 동의 창이 뜰 수 있음).
 */

export const CHAT_READ_SCOPES = ['https://graph.microsoft.com/Chat.Read'];
export const CHAT_FILES_FOLDER = 'Microsoft Teams 채팅 파일';
/** 내 메시지 삭제에만 필요(쓸 때만 동의 요청) */
export const CHAT_WRITE_SCOPES = ['https://graph.microsoft.com/Chat.ReadWrite'];
/** 메시지 위에 올리면 보이는 빠른 반응 */
export const QUICK_REACTIONS = ['👍', '❤️', '😆', '😮', '😢', '😡'];
/** 예전 Teams 반응 이름 → 이모지 */
const REACTION_NAMES: { [k: string]: string } = { like: '👍', heart: '❤️', laugh: '😆', surprised: '😮', sad: '😢', angry: '😡' };

export interface IReaction {
  emoji: string;
  count: number;
  mine: boolean;
  names: string[];
}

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
  /** 반응(이모지별로 묶음) */
  reactions?: IReaction[];
  /** 따옴표로 회신한 원래 메시지 */
  quotes?: { from: string; text: string; id?: string }[];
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
  reactions?: { reactionType?: string; displayName?: string; user?: { user?: { id?: string; displayName?: string } } }[];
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

export const reactionEmoji = (t: string): string => REACTION_NAMES[t] || t;

/** 반응을 이모지별로 묶는다(myId가 단 것은 mine) */
export function reactionsOf(raw: IRawMsg['reactions'], myId?: string): IReaction[] {
  const out: IReaction[] = [];
  (raw || []).forEach((r) => {
    if (!r || !r.reactionType) return;
    const emoji = reactionEmoji(r.reactionType);
    const u = r.user && r.user.user;
    let x = out.find((o) => o.emoji === emoji);
    if (!x) out.push((x = { emoji, count: 0, mine: false, names: [] }));
    x.count++;
    if (u && u.id && u.id === myId) x.mine = true;
    if (u && u.displayName) x.names.push(u.displayName);
  });
  return out;
}

/** 내 반응을 켜거나 끈 결과(서버 응답을 기다리지 않고 바로 보이게) */
export function toggleReaction(list: IReaction[] | undefined, emoji: string, myName: string): IReaction[] {
  const cur = (list || []).map((r) => ({ ...r, names: r.names.slice() }));
  const x = cur.find((r) => r.emoji === emoji);
  if (x && x.mine) {
    x.mine = false;
    x.count--;
    x.names = x.names.filter((n) => n !== myName);
    return cur.filter((r) => r.count > 0);
  }
  if (x) {
    x.mine = true;
    x.count++;
    x.names.push(myName);
    return cur;
  }
  return cur.concat({ emoji, count: 1, mine: true, names: [myName] });
}

/** Teams에서 이 메시지로 바로 가는 링크 */
export function messageLink(chatId: string, msgId: string): string {
  return `https://teams.microsoft.com/l/message/${encodeURIComponent(chatId)}/${encodeURIComponent(msgId)}?context=${encodeURIComponent('{"contextType":"chat"}')}`;
}

/** 본문 속 그림은 다른 채팅으로 옮길 수 없으니 [그림]으로 바꾼다 */
export function withoutImages(html: string): string {
  return html.replace(/<img\b[^>]*>/gi, '[그림]');
}

/**
 * 다른 메시지 안에 옮겨 넣을 본문(전달·인용, M-15). 원래 메시지의 &lt;attachment id&gt;·&lt;at id&gt;는 짝이 되는
 * attachments·mentions 없이 보내면 Teams가 거절하므로 지운다(멘션은 '@이름' 글자로). 그림은 [그림]으로
 */
export function movableHtml(html: string): string {
  return withoutImages(html || '')
    .replace(/<attachment\b[^>]*>[\s\S]*?<\/attachment>/gi, '')
    .replace(/<\/?attachment\b[^>]*>/gi, '')
    .replace(/<at\b[^>]*>([\s\S]*?)<\/at>/gi, (_m, name: string) => `@${name}`)
    .replace(/<\/?at\b[^>]*>/gi, '');
}

/** 본문 그림으로 받아도 되는 주소: 이 앱이 읽는 Teams 메시지 그림(hostedContents)만(M-22: 보낸 분이 고른 아무 Graph 주소를 받는 분 권한으로 부르지 않게) */
export function isHostedImageUrl(url: string): boolean {
  return /^https:\/\/graph\.microsoft\.com\/(v1\.0|beta)\/chats\/[^/?#]+\/messages\/[^/?#]+\/hostedContents\/[^/?#]+\/\$value$/i.test((url || '').trim());
}

/** 전달할 메시지(누가·언제 쓴 글인지 위에 적고 인용으로 감쌈) */
export function forwardHtml(m: IChatMsg, note: string, when: string): string {
  // 저장된 주소가 http(s)가 아니면 링크 없이 이름만(M-4)
  const files = m.files
    .map((f) => {
      const u = safeUrl(f.url);
      return u ? `<br>📄 <a href="${esc(u)}">${esc(f.name)}</a>` : `<br>📄 ${esc(f.name)}`;
    })
    .join('');
  const cards = (m.cards || []).map((c) => `<br>${c.lines.map(esc).join('<br>')}`).join('');
  const head = `<p>↪ <b>전달된 메시지</b> · ${esc(m.fromName || '')} · ${esc(when)}</p>`;
  return `${note ? `<p>${esc(note).replace(/\r?\n/g, '<br>')}</p>` : ''}${head}<blockquote>${movableHtml(m.html)}${files}${cards}</blockquote>`;
}

/** 저장한 메시지(사용자 설정에 둠) */
export interface ISavedMsg {
  chatId: string;
  msgId: string;
  /** 대화 상대 */
  withId: string;
  withName: string;
  fromName: string;
  at: string;
  text: string;
  savedAt: string;
}

export function savedOf(m: IChatMsg, chatId: string, withId: string, withName: string): ISavedMsg {
  const files = m.files.map((f) => `📄 ${f.name}`).join(' ');
  const cards = (m.cards || []).map((c) => c.lines.join(' ')).join(' ');
  const text = [plain(m.html), files, cards].filter((x) => x).join(' ').trim();
  return { chatId, msgId: m.id, withId, withName, fromName: m.fromName, at: m.at, text: text.length > 400 ? `${text.slice(0, 400)}…` : text || '(내용 없음)', savedAt: new Date().toISOString() };
}

export function toMsg(m: IRawMsg, myId?: string): IChatMsg {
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
    ...cardsOf(m),
    ...quotesOf(m),
    ...(m.reactions && m.reactions.length ? { reactions: reactionsOf(m.reactions, myId) } : {})
  };
}

/** 따옴표 회신(messageReference 첨부)에서 원래 메시지를 뽑는다 */
function quotesOf(m: IRawMsg): { quotes?: { from: string; text: string; id?: string }[] } {
  const quotes = (m.attachments || [])
    .filter((a) => a.contentType === 'messageReference' && a.content)
    .map((a) => {
      try {
        const c = JSON.parse(a.content as string) as { messageId?: string; messagePreview?: string; messageSender?: { user?: { displayName?: string }; application?: { displayName?: string } } };
        const snd = c.messageSender || {};
        return { from: (snd.user && snd.user.displayName) || (snd.application && snd.application.displayName) || '', text: plain(c.messagePreview || ''), ...(c.messageId ? { id: c.messageId } : {}) };
      } catch {
        return undefined;
      }
    })
    .filter((q): q is { from: string; text: string; id?: string } => !!q);
  return quotes.length ? { quotes } : {};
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
    return { items: r.value.map((x) => toMsg(x, this.myId)), next: r['@odata.nextLink'] };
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
    if (!isHostedImageUrl(url)) throw new Error('이 앱이 열 수 없는 그림 주소입니다.');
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

  /** 반응 달기·떼기(unicode 이모지) */
  public async react(chatId: string, msgId: string, emoji: string, on: boolean): Promise<void> {
    await this.graph.call('POST', `/chats/${chatId}/messages/${msgId}/${on ? 'setReaction' : 'unsetReaction'}`, { reactionType: emoji });
  }

  /** 따옴표로 회신. 안 되면(400·404) 인용을 본문에 넣어 보통 메시지로 보낸다 */
  public async replyQuote(chatId: string, quoted: IChatMsg, html: string, attachments: IChatAttachment[] = [], importance: ChatImportance = 'normal', images: IChatImageBytes[] = []): Promise<'quote' | 'plain'> {
    if (!attachments.length && !images.length && importance === 'normal') {
      try {
        await this.graph.call('POST', `/chats/${chatId}/messages/replyWithQuote`, {
          messageIds: [quoted.id],
          replyMessage: { body: { contentType: 'html', content: html } }
        });
        return 'quote';
      } catch (e) {
        if (!isStatus(e, 400) && !isStatus(e, 404) && !isStatus(e, 405)) throw e;
      }
    }
    const q = `<blockquote><b>${esc(quoted.fromName || '')}</b> · ${esc(msgTime(quoted.at))}<br>${movableHtml(quoted.html)}</blockquote>`;
    await postChatMessage(this.graph, chatId, q + html, attachments, importance, images);
    return 'plain';
  }

  private tenants: { [chatId: string]: Promise<string | undefined> } = {};

  /** 이 대화에서 내 계정의 테넌트 id(대화 참가자 목록에서) */
  private tenantOf(chatId: string): Promise<string | undefined> {
    if (!this.tenants[chatId])
      this.tenants[chatId] = this.graph
        .call<{ value: { userId?: string; tenantId?: string }[] }>('GET', `/chats/${chatId}/members`)
        .then((r) => {
          const me = (r.value || []).find((m) => m.userId === this.myId);
          return me && me.tenantId;
        })
        .catch(() => undefined)
        .then((t) => {
          // 못 찾았으면 다음에 다시 물어본다(한 번 실패를 계속 기억하지 않음)
          if (!t) delete this.tenants[chatId];
          return t;
        });
    return this.tenants[chatId];
  }

  /**
   * Teams에서도 이 대화를 읽음으로(안 읽음 숫자 지우기). Chat.ReadWrite에 이미 동의된 경우에만 하고,
   * 동의 창은 띄우지 않는다. 안 되면 false
   */
  public async markRead(chatId: string): Promise<boolean> {
    try {
      const tenantId = await this.tenantOf(chatId);
      if (!tenantId) return false;
      await this.graph.call(
        'POST',
        `/chats/${chatId}/markChatReadForUser`,
        { user: { id: this.myId, tenantId } },
        undefined,
        silentScopes(CHAT_WRITE_SCOPES)
      );
      return true;
    } catch {
      return false;
    }
  }

  /** 내 메시지 삭제(Chat.ReadWrite 필요) */
  public async remove(chatId: string, msgId: string): Promise<void> {
    await this.graph.call('POST', `/users/${this.myId}/chats/${chatId}/messages/${msgId}/softDelete`, undefined, undefined, CHAT_WRITE_SCOPES);
  }

  public async send(chatId: string, html: string, attachments: IChatAttachment[] = [], importance: ChatImportance = 'normal', images: IChatImageBytes[] = []): Promise<ChatImportance> {
    return postChatMessage(this.graph, chatId, html, attachments, importance, images);
  }
}
