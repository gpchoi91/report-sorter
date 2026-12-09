/**
 * 테스트 환경 안전장치.
 * 테스트 주소(…/staging/)로 연 앱은 Graph·SharePoint에 '쓰는' 호출을 모두 여기서 거른다.
 *  - 채팅·채널 메시지: 받는 사람 대신 '나와의 채팅(48:notes)'으로 보낸다(이름에 (테스트)가 붙은 채널은 그대로)
 *  - Outlook 모임: 초대 받는 분을 빼고 내 일정에만 만든다
 *  - 파일·폴더·엑셀: 경로의 '폴더 이름' 중 하나가 (테스트)로 끝나는 곳(파일 이름에만 붙은 표시는 인정하지 않음), 내 OneDrive만 고친다
 *  - 목록: 이름에 (테스트)가 있는 목록만. 나머지는 막는다(운영 파일 보호)
 *  - 반응·메시지 지우기·읽음 표시처럼 실제 대화를 건드리는 것은 하지 않고 넘어간다
 */
import { TEST_MARK } from './env';

export const SELF_CHAT = '48:notes';

const GRAPH_ROOT = /^https:\/\/graph\.microsoft\.com\/(v1\.0|beta)/;

export interface IGuardLog {
  at: string;
  kind: 'redirect' | 'blocked' | 'skipped';
  what: string;
}

const logs: IGuardLog[] = [];
const listeners: ((l: IGuardLog[]) => void)[] = [];

function addLog(kind: IGuardLog['kind'], what: string): void {
  logs.unshift({ at: new Date().toISOString(), kind, what });
  if (logs.length > 200) logs.pop();
  listeners.forEach((f) => f(logs.slice()));
}

export function guardLogs(): IGuardLog[] {
  return logs.slice();
}

export function onGuardLog(fn: (l: IGuardLog[]) => void): () => void {
  listeners.push(fn);
  return () => {
    const i = listeners.indexOf(fn);
    if (i >= 0) listeners.splice(i, 1);
  };
}

/** 테스트 환경이 막은 호출(403) */
export class TestGuardError extends Error {
  public status = 403;
  public code = 'testGuard';
  constructor(what: string) {
    super(`테스트 환경이라 운영 자료(${what})는 바꾸지 않았습니다. 이름이 ${TEST_MARK}로 끝나는 폴더 안, 이름에 ${TEST_MARK}가 붙은 목록·채널에서만 시험할 수 있습니다.`);
    Object.setPrototypeOf(this, TestGuardError.prototype);
    this.name = 'TestGuardError';
  }
}

export type GuardResult = { kind: 'pass'; url: string; body?: unknown } | { kind: 'fake'; value: unknown };

/** 쓰기 판단에 필요한 읽기(GET) */
export type GuardGet = <T>(urlOrPath: string) => Promise<T>;

const hasMark = (s: string | undefined): boolean => !!s && s.indexOf(TEST_MARK) >= 0;

/** 폴더 이름이 (테스트)로 끝나는지 */
const folderMarked = (name: string | undefined): boolean => !!name && name.trim().endsWith(TEST_MARK);

/** 경로(이미 풀어 쓴 글)의 폴더 이름 중 하나라도 (테스트)로 끝나는지. lastIsFolder가 아니면 맨 끝 이름(파일)은 보지 않는다 */
export function pathMarked(path: string, lastIsFolder: boolean): boolean {
  const parts = (path || '').split('/').filter((x) => x);
  const folders = lastIsFolder ? parts : parts.slice(0, -1);
  return folders.some(folderMarked);
}

function decode(s: string): string {
  try {
    return decodeURIComponent(s);
  } catch {
    return s;
  }
}

/** 메시지 본문 앞에 '[테스트] 원래 받는 곳'을 붙이고, 채팅에서 못 쓰는 것(제목·채널 멘션)을 뺀다 */
export function toSelfMessage(body: unknown, target: string): unknown {
  const src = (body && typeof body === 'object' ? body : {}) as Record<string, unknown>;
  // replyWithQuote는 replyMessage 안에 본문이 있다
  const msg = { ...((src.replyMessage as Record<string, unknown>) || src) };
  const b = (msg.body as { contentType?: string; content?: string }) || { contentType: 'html', content: '' };
  let content = b.content || '';
  const subject = typeof msg.subject === 'string' && msg.subject ? msg.subject : '';
  if (Array.isArray(msg.mentions)) {
    content = content.replace(/<at id="?\d+"?>([\s\S]*?)<\/at>/g, '@$1');
    delete msg.mentions;
  }
  delete msg.subject;
  const head = `🧪 [테스트] 원래 받는 곳: ${target}${subject ? ` · 제목: ${subject}` : ''}`;
  const html = (b.contentType || 'html').toLowerCase() === 'html';
  msg.body = {
    contentType: html ? 'html' : 'text',
    content: html ? `<p><b>${head.replace(/</g, '&lt;')}</b></p>${content}` : `${head}\n${content}`
  };
  return msg;
}

export class TestGuard {
  private itemInfo: { [key: string]: { inMarked: boolean; name: string; isFolder: boolean } } = {};
  private listOk: { [key: string]: boolean } = {};
  private channelName: { [key: string]: string } = {};
  private myDrive: Promise<string> | undefined;
  private myIds: Promise<string[]> | undefined;

  constructor(private get: GuardGet) {}

  private async isMyDrive(driveId: string): Promise<boolean> {
    if (!this.myDrive) this.myDrive = this.get<{ id: string }>('/me/drive?$select=id').then((d) => d.id).catch(() => '');
    return (await this.myDrive) === driveId;
  }

  /** 나를 가리키는 값(id·메일·UPN, 소문자) */
  private async isMe(who: string): Promise<boolean> {
    if (!this.myIds) {
      this.myIds = this.get<{ id?: string; mail?: string; userPrincipalName?: string }>('/me?$select=id,mail,userPrincipalName')
        .then((u) => [u.id, u.mail, u.userPrincipalName].filter((x): x is string => !!x).map((x) => x.toLowerCase()))
        .catch(() => []);
    }
    return (await this.myIds).indexOf(who.toLowerCase()) >= 0;
  }

  /** parentReference.path(/drives/{id}/root:/폴더/폴더)에서 'root:' 뒤 폴더 경로 */
  private static rootPath(path: string): string {
    const p = decode(path);
    const at = p.indexOf('root:');
    return at >= 0 ? p.slice(at + 5) : p;
  }

  /**
   * 항목이 (테스트) 폴더 안에 있는지(asFolder면 그 항목 자신이 폴더로서 (테스트)로 끝나도 인정).
   * Graph가 parentReference.path를 주지 않으면(링크로 공유받은 파일 등) parentReference.id를 따라 한 단계씩 올라가며 폴더 이름을 본다.
   */
  private async itemMarked(driveId: string, itemId: string, asFolder: boolean): Promise<boolean> {
    const key = `${driveId}/${itemId}`;
    if (this.itemInfo[key] === undefined) {
      type Item = { name?: string; folder?: unknown; parentReference?: { path?: string; id?: string; driveId?: string } };
      const read = (d: string, id: string): Promise<Item> => this.get<Item>(`/drives/${d}/items/${id}?$select=name,folder,parentReference`);
      try {
        const it = await read(driveId, itemId);
        let inMarked = false;
        let ref = it.parentReference;
        // 위로 올라가는 단계 상한(폴더가 돌고 도는 일 막기)
        for (let depth = 0; ref && depth < 30; depth++) {
          if (ref.path) {
            inMarked = pathMarked(TestGuard.rootPath(ref.path), true);
            break;
          }
          if (!ref.id) break;
          const up = await read(ref.driveId || driveId, ref.id);
          if (up.folder !== undefined && folderMarked(up.name)) {
            inMarked = true;
            break;
          }
          ref = up.parentReference;
        }
        this.itemInfo[key] = { inMarked, name: it.name || '', isFolder: !!it.folder };
      } catch {
        return false;
      }
    }
    const info = this.itemInfo[key];
    return info.inMarked || ((asFolder || info.isFolder) && folderMarked(info.name));
  }

  /** 이동·복사 요청의 도착 폴더(본문 parentReference)가 (테스트) 폴더 안인지. 도착 폴더가 없으면 undefined */
  private async destMarked(driveId: string, body: Record<string, unknown>): Promise<boolean | undefined> {
    const ref = body.parentReference as { id?: string; driveId?: string; path?: string } | undefined;
    if (!ref || typeof ref !== 'object' || (!ref.id && !ref.path)) return undefined;
    const d = ref.driveId || driveId;
    if (await this.isMyDrive(d)) return true;
    if (ref.path) return pathMarked(TestGuard.rootPath(ref.path), true);
    return this.itemMarked(d, ref.id!, true);
  }

  private async listMarked(siteId: string, list: string): Promise<boolean> {
    const key = `${siteId}/${list}`;
    if (this.listOk[key] === undefined) {
      if (hasMark(decode(list))) return (this.listOk[key] = true);
      try {
        const l = await this.get<{ displayName?: string }>(`/sites/${siteId}/lists/${list}?$select=displayName`);
        this.listOk[key] = hasMark(l.displayName);
      } catch {
        return false;
      }
    }
    return this.listOk[key];
  }

  private selfMessage(body: unknown, target: string): GuardResult {
    addLog('redirect', `메시지 → 나와의 채팅 (원래: ${target})`);
    return { kind: 'pass', url: `https://graph.microsoft.com/v1.0/chats/${encodeURIComponent(SELF_CHAT)}/messages`, body: toSelfMessage(body, target) };
  }

  private block(what: string): never {
    addLog('blocked', what);
    throw new TestGuardError(what);
  }

  /** Graph 쓰기 호출 하나를 판단한다(GET은 부르지 않는다) */
  public async check(method: string, url: string, body?: unknown): Promise<GuardResult> {
    const m = method.toUpperCase();
    const pass: GuardResult = { kind: 'pass', url, body };
    // 업로드 세션 주소(SharePoint) 같은 Graph 밖 주소: 세션을 만들 때 이미 걸렀다
    if (!GRAPH_ROOT.test(url)) return pass;
    const full = url.replace(GRAPH_ROOT, '');
    const path = full.split('?')[0];
    const seg = path.split('/').filter((x) => x);
    // '(테스트)/../운영 폴더'처럼 경로를 거슬러 올라가는 요청은 표시와 상관없이 막는다
    if (m !== 'GET' && decode(path).split('/').some((x) => x === '..' || x === '.')) return this.block('경로 거슬러 오르기(..)');
    const b = (body && typeof body === 'object' ? body : {}) as Record<string, unknown>;

    // Copilot 대화, 일정 비어 있는 시간 묻기 같은 '읽기용 POST'
    if (seg[0] === 'copilot' || /\/calendar\/getSchedule$/.test(path)) return pass;

    // ---- 채팅 ----
    if (m === 'POST' && path === '/chats') {
      addLog('redirect', '채팅방 만들기 → 나와의 채팅');
      return { kind: 'fake', value: { id: SELF_CHAT } };
    }
    const chatAt = seg[0] === 'chats' ? 1 : seg[0] === 'users' && seg[2] === 'chats' ? 3 : seg[0] === 'me' && seg[1] === 'chats' ? 2 : -1;
    if (chatAt >= 0) {
      const chatId = decode(seg[chatAt] || '');
      if (chatId === SELF_CHAT) return pass;
      const rest = seg.slice(chatAt + 1).join('/');
      // 실제 채팅의 읽음 표시는 상대 화면에 '읽음'으로 보일 수 있어 하지 않는다(조용히 성공 처리)
      if (m === 'POST' && rest === 'markChatReadForUser') {
        addLog('skipped', `실제 채팅 ${chatId} 읽음 표시는 하지 않음`);
        return { kind: 'fake', value: undefined };
      }
      if (m === 'POST' && (rest === 'messages' || rest === 'messages/replyWithQuote')) return this.selfMessage(body, `채팅 ${chatId}`);
      addLog('skipped', `실제 채팅의 ${rest || '설정'} 바꾸기는 하지 않음`);
      return { kind: 'fake', value: undefined };
    }

    // ---- 채널 ----
    if (seg[0] === 'teams' && seg[2] === 'channels' && seg[4] === 'messages') {
      const key = `${seg[1]}/${seg[3]}`;
      if (this.channelName[key] === undefined) {
        this.channelName[key] = await this.get<{ displayName?: string }>(`/teams/${seg[1]}/channels/${seg[3]}?$select=displayName`)
          .then((c) => c.displayName || '')
          .catch(() => '');
      }
      const name = this.channelName[key];
      if (hasMark(name)) return pass;
      if (m === 'POST' && (seg.length === 5 || seg[6] === 'replies')) return this.selfMessage(body, `채널 ${name || seg[3]}`);
      addLog('skipped', `실제 채널(${name || seg[3]}) 메시지 바꾸기는 하지 않음`);
      return { kind: 'fake', value: undefined };
    }

    // ---- 일정(모임 초대) ----
    if ((seg[0] === 'me' || seg[0] === 'users') && path.indexOf('/events') >= 0) {
      // 다른 선생님 일정은 건드리지 않는다(내 일정만)
      if (seg[0] === 'users' && !(await this.isMe(decode(seg[1] || '')))) return this.block('다른 선생님 일정');
      if ((m === 'POST' || m === 'PATCH') && Array.isArray(b.attendees) && b.attendees.length) {
        addLog('redirect', `모임 초대 ${b.attendees.length}명 → 초대 없이 내 일정에만`);
        return { kind: 'pass', url, body: { ...b, attendees: [] } };
      }
      return pass;
    }

    // ---- 파일 공유 초대: 실제 선생님께 초대(메일)가 가므로 하지 않는다 ----
    if (m === 'POST' && /\/invite$/.test(path)) {
      const n = Array.isArray(b.recipients) ? b.recipients.length : 0;
      addLog('skipped', `파일 공유 초대 ${n}명은 보내지 않음`);
      return { kind: 'fake', value: { value: [] } };
    }

    // ---- 내 OneDrive ----
    if (seg[0] === 'me' && seg[1] === 'drive') {
      // 내 OneDrive에서 공유 문서(운영 폴더)로 옮기거나 복사하는 것은 막는다
      const ref = b.parentReference as { driveId?: string } | undefined;
      if (ref && typeof ref === 'object' && ref.driveId && (await this.destMarked(ref.driveId, b)) === false) return this.block('운영 폴더로 옮기기·복사');
      return pass;
    }

    // ---- 파일·폴더·엑셀 ----
    if (seg[0] === 'drives') {
      const driveId = seg[1];
      // 이동(PATCH)·복사(POST …/copy)는 도착 폴더도 (테스트) 폴더 안이어야 한다(운영 폴더로 옮겨 쓰는 길 막기)
      const dest = await this.destMarked(driveId, b);
      if (dest === false) return this.block('운영 폴더로 옮기기·복사');
      if (await this.isMyDrive(driveId)) return pass;
      // root:/경로: 또는 items/{id}:/경로: — 폴더 이름만 본다(':/children'이면 끝 이름도 폴더)
      const colon = decode(full.split('?')[0]).match(/:(\/[^:]*)(?::(\/[^?]*))?/);
      const colonTail = colon && colon[2] ? colon[2] : '';
      if (colon && pathMarked(colon[1], /^\/children$/.test(colonTail))) return pass;
      // 이름이 (테스트)로 끝나는 새 폴더
      if (m === 'POST' && /\/children$/.test(path) && b.folder && folderMarked(typeof b.name === 'string' ? b.name : '')) return pass;
      if (seg[2] === 'items' && seg[3]) {
        const itemId = decode(seg[3]).split(':')[0];
        // items/{id}:/경로 꼴이거나 items/{id}/children이면 {id}는 폴더
        const asFolder = decode(seg[3]).indexOf(':') >= 0 || seg[4] === 'children';
        if (await this.itemMarked(driveId, itemId, asFolder)) return pass;
      }
      return this.block(colon ? colon[1] : '공유 문서의 파일');
    }

    // ---- SharePoint 목록 ----
    if (seg[0] === 'sites' && seg[2] === 'lists') {
      if (seg.length === 3) return hasMark(typeof b.displayName === 'string' ? b.displayName : '') ? pass : this.block(`목록 만들기 '${b.displayName || ''}'`);
      if (await this.listMarked(seg[1], seg[3])) return pass;
      return this.block('SharePoint 목록');
    }

    return this.block(`${m} ${path}`);
  }

  /** SharePoint REST 쓰기 판단: (테스트) 파일의 권한, (테스트) 목록만 */
  public async checkSp(method: string, path: string, spGet: GuardGet): Promise<void> {
    if (method.toUpperCase() === 'GET') return;
    const item = path.match(/^web\/lists\(guid'([^']+)'\)\/items\((\d+)\)/);
    if (item) {
      const r = await spGet<{ FileRef?: string }>(`web/lists(guid'${item[1]}')/items(${item[2]})?$select=FileRef`).catch(() => undefined);
      if (r && r.FileRef && pathMarked(r.FileRef, false)) return;
      this.block((r && r.FileRef) || '공유 문서의 파일 권한');
    }
    const list = path.match(/^web\/lists\(guid'([^']+)'\)$/);
    if (list) {
      const r = await spGet<{ Title?: string }>(`web/lists(guid'${list[1]}')?$select=Title`).catch(() => undefined);
      if (r && hasMark(r.Title)) return;
      this.block(`목록 '${(r && r.Title) || ''}'`);
    }
    this.block(`SharePoint ${path}`);
  }
}
