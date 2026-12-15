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
  /** unknown: 폴더·목록을 읽지 못해(권한 없음·링크 공유·너무 깊음) 테스트 자료인지 확인하지 못하고 막음 */
  public unknown: boolean;
  constructor(what: string, unknown?: boolean) {
    super(
      unknown
        ? `테스트 폴더인지 확인하지 못해 막았습니다(${what}). 폴더를 읽을 권한이 없거나 링크로만 공유된 항목일 수 있습니다.`
        : `테스트 환경이라 운영 자료(${what})는 바꾸지 않았습니다. 이름이 ${TEST_MARK}로 끝나는 폴더 안, 이름에 ${TEST_MARK}가 붙은 목록·채널에서만 시험할 수 있습니다.`
    );
    this.unknown = !!unknown;
    Object.setPrototypeOf(this, TestGuardError.prototype);
    this.name = 'TestGuardError';
  }
}

/** 권한 없음·없음처럼 다시 물어도 같은 실패(캐시해도 되는 실패). 429·5xx·네트워크 끊김은 일시 오류 */
function permanentFail(e: unknown): boolean {
  const st = (e as { status?: number }).status;
  return st === 401 || st === 403 || st === 404 || st === 410;
}

/** (테스트) 폴더 안인지 판단 결과. unknown = 읽지 못해 모름(막는다) */
type Marked = boolean | 'unknown';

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

interface IGuardRef {
  path?: string;
  id?: string;
  driveId?: string;
}
interface IGuardItem {
  name?: string;
  folder?: unknown;
  parentReference?: IGuardRef;
}

export class TestGuard {
  private itemInfo: { [key: string]: { inMarked: Marked; name: string; isFolder: boolean } } = {};
  /** 폴더 id(드라이브/id)별: 그 폴더 자신이나 그 위 폴더가 (테스트)로 끝나는지. 읽기 실패·깊이 초과·순환은 'unknown'(세션 동안 다시 묻지 않음) */
  private folderUnder: { [key: string]: Marked } = {};
  private listOk: { [key: string]: Marked } = {};
  private channelName: { [key: string]: string } = {};
  /** 팀 id → 이름(구성원 넣기 판단용) */
  private teamName: { [id: string]: string } = {};
  private calOk: { [key: string]: boolean } = {};
  private myDrive: Promise<string> | undefined;
  private myIds: Promise<string[]> | undefined;

  /** 마지막 상위 폴더 조회에서 일시 오류(429·5xx·끊김)가 있었는지 */
  private transientHit = false;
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
  private async itemMarked(driveId: string, itemId: string, asFolder: boolean): Promise<Marked> {
    const key = `${driveId}/${itemId}`;
    if (this.itemInfo[key] === undefined) {
      try {
        const it = await this.readItem(driveId, itemId);
        this.transientHit = false;
        const inMarked = it.parentReference ? await this.underMarked(driveId, it.parentReference) : false;
        const info = { inMarked, name: it.name || '', isFolder: !!it.folder };
        // 위 폴더를 일시 오류로 못 읽었으면 이번 결과만 쓰고 저장하지 않는다(다음에 다시 확인)
        if (this.transientHit) return (asFolder || info.isFolder) && folderMarked(info.name) ? true : inMarked;
        this.itemInfo[key] = info;
      } catch (e) {
        // 항목 자신을 읽지 못함: 권한 없음·없음(403·404)이면 세션 동안 다시 묻지 않고 막는다. 일시 오류는 이번만 막고 다음에 다시 확인
        if (!permanentFail(e)) return 'unknown';
        this.itemInfo[key] = { inMarked: 'unknown', name: '', isFolder: false };
      }
    }
    const info = this.itemInfo[key];
    if ((asFolder || info.isFolder) && folderMarked(info.name)) return true;
    return info.inMarked;
  }

  private readItem(d: string, id: string): Promise<IGuardItem> {
    return this.get<IGuardItem>(`/drives/${d}/items/${id}?$select=name,folder,parentReference`);
  }

  /**
   * 부모 폴더(ref)부터 위로 올라가며 (테스트)로 끝나는 폴더가 있는지. 올라가며 본 폴더마다 결과를 캐시한다.
   * 읽기 실패(403·404)·30단계 초과·순환이면 'unknown'.
   */
  private async underMarked(driveId: string, start: IGuardRef): Promise<Marked> {
    const seen: string[] = [];
    let ref: IGuardRef | undefined = start;
    let result: Marked = false;
    let transient = false;
    // 위로 올라가는 단계 상한(폴더가 돌고 도는 일 막기)
    for (let depth = 0; ; depth++) {
      if (!ref) break;
      if (ref.path) {
        result = pathMarked(TestGuard.rootPath(ref.path), true);
        break;
      }
      if (!ref.id) break;
      const k = `${ref.driveId || driveId}/${ref.id}`;
      if (this.folderUnder[k] !== undefined) {
        result = this.folderUnder[k];
        break;
      }
      if (seen.indexOf(k) >= 0 || depth >= 30) {
        result = 'unknown';
        break;
      }
      seen.push(k);
      let up: IGuardItem;
      try {
        up = await this.readItem(ref.driveId || driveId, ref.id);
      } catch (e) {
        result = 'unknown';
        transient = !permanentFail(e);
        if (transient) this.transientHit = true;
        break;
      }
      if (up.folder !== undefined && folderMarked(up.name)) {
        result = true;
        break;
      }
      ref = up.parentReference;
    }
    if (!transient) seen.forEach((k) => (this.folderUnder[k] = result));
    return result;
  }

  /** 이동·복사 요청의 도착 폴더(본문 parentReference)가 (테스트) 폴더 안인지. 도착 폴더가 없으면 undefined */
  private async destMarked(driveId: string, body: Record<string, unknown>): Promise<Marked | undefined> {
    const ref = body.parentReference as { id?: string; driveId?: string; path?: string } | undefined;
    if (!ref || typeof ref !== 'object' || (!ref.id && !ref.path)) return undefined;
    const d = ref.driveId || driveId;
    if (await this.isMyDrive(d)) return true;
    if (ref.path) return pathMarked(TestGuard.rootPath(ref.path), true);
    return this.itemMarked(d, ref.id!, true);
  }

  private async listMarked(siteId: string, list: string): Promise<Marked> {
    const key = `${siteId}/${list}`;
    if (this.listOk[key] === undefined) {
      if (hasMark(decode(list))) return (this.listOk[key] = true);
      try {
        const l = await this.get<{ displayName?: string }>(`/sites/${siteId}/lists/${list}?$select=displayName`);
        this.listOk[key] = hasMark(l.displayName);
      } catch (e) {
        if (!permanentFail(e)) return 'unknown';
        this.listOk[key] = 'unknown';
      }
    }
    return this.listOk[key];
  }

  private selfMessage(body: unknown, target: string): GuardResult {
    addLog('redirect', `메시지 → 나와의 채팅 (원래: ${target})`);
    return { kind: 'pass', url: `https://graph.microsoft.com/v1.0/chats/${encodeURIComponent(SELF_CHAT)}/messages`, body: toSelfMessage(body, target) };
  }

  private block(what: string, unknown?: boolean): never {
    addLog('blocked', unknown ? `${what} (테스트 폴더인지 확인하지 못함)` : what);
    throw new TestGuardError(what, unknown);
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

    // ---- 계정 비밀번호·관리 단위·역할(1.76.0): 테스트 주소에서는 실제로 바꾸지 않고 된 것처럼 ----
    if (seg[0] === 'users' && seg.length === 2 && m === 'PATCH' && b.passwordProfile) {
      addLog('skipped', `학생 비밀번호 바꾸기(${decode(seg[1])})는 하지 않음`);
      return { kind: 'fake', value: undefined };
    }
    if ((seg[0] === 'directory' && seg[1] === 'administrativeUnits') || (seg[0] === 'roleManagement' && seg[1] === 'directory')) {
      addLog('skipped', `관리 단위·역할 ${m} ${seg.slice(1, 4).join('/')}는 하지 않음`);
      return { kind: 'fake', value: m === 'POST' ? { id: `test-${Math.random().toString(16).slice(2, 10)}` } : undefined };
    }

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

    // ---- 팀 구성원 넣기(11회차 g3 분반 명단 '팀에 구성원 넣기'): 이름에 (테스트)가 있는 팀만, 실제 팀은 막는다 ----
    if (seg[0] === 'teams' && seg[2] === 'members' && seg.length <= 4) {
      if (this.teamName[seg[1]] === undefined) {
        this.teamName[seg[1]] = await this.get<{ displayName?: string }>(`/teams/${seg[1]}?$select=displayName`)
          .then((t) => t.displayName || '')
          .catch(() => '');
      }
      if (hasMark(this.teamName[seg[1]])) return pass;
      return this.block(`실제 팀(${this.teamName[seg[1]] || seg[1]})에 구성원 넣기`);
    }

    // ---- 내 일정 만들기: 이름에 (테스트)가 있는 것만(학사력 일정 넣기의 '학사력(테스트)') ----
    const calAt = seg[0] === 'me' && seg[1] === 'calendars' ? 2 : seg[0] === 'users' && seg[2] === 'calendars' ? 3 : -1;
    if (calAt >= 0) {
      if (seg[0] === 'users' && !(await this.isMe(decode(seg[1] || '')))) return this.block('다른 선생님 일정');
      if (seg.length === calAt) return m === 'POST' && hasMark(typeof b.name === 'string' ? b.name : '') ? pass : this.block(`일정 만들기 '${b.name || ''}'`);
      // 특정 일정(달력) 안의 쓰기·이름 바꾸기·지우기: 그 일정 이름이 (테스트)여야 한다(다른 사람 일정 열기로 추가한 실제 학사력 보호)
      const calId = decode(seg[calAt]);
      if (this.calOk[calId] === undefined) {
        try {
          const c = await this.get<{ name?: string }>(`/me/calendars/${encodeURIComponent(calId)}?$select=name`);
          this.calOk[calId] = hasMark(c.name);
        } catch (e) {
          // 권한 없음·없음만 기억하고, 일시 오류는 이번만 막는다
          if (permanentFail(e)) this.calOk[calId] = false;
          return this.block('일정 이름을 확인하지 못한 일정', !permanentFail(e));
        }
      }
      if (!this.calOk[calId]) return this.block('이름이 (테스트)가 아닌 일정');
      if (seg.length === calAt + 1 && m === 'PATCH' && typeof b.name === 'string' && !hasMark(b.name)) return this.block('테스트 일정 이름 바꾸기');
      return pass;
    }

    // 일정 묶음(calendarGroups) 안의 일정 쓰기는 쓰지 않으므로 막는다
    if ((seg[0] === 'me' || seg[0] === 'users') && path.indexOf('/calendarGroups/') >= 0) return this.block('일정 묶음 안의 일정');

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

    // ---- 계정 정보(성·이름·표시 이름·부서·직함·사무실 전화·사무실, 1.76.0·1.93.0): 내 계정만 실제로 바꾼다 ----
    if (seg[0] === 'users' && seg.length === 2 && m === 'PATCH') {
      if (await this.isMe(decode(seg[1] || ''))) return pass;
      return this.block('다른 선생님 계정 정보');
    }
    if (seg[0] === 'me' && seg.length === 1 && m === 'PATCH') return pass;
    // 관리자(매니저) 연결(1.96.0): 테스트 주소에서는 누구 계정이든 바꾸지 않고 된 것처럼
    if ((seg[0] === 'users' || seg[0] === 'me') && path.indexOf('/manager/') >= 0 && (m === 'PUT' || m === 'DELETE' || m === 'POST')) {
      addLog('skipped', `관리자(매니저) ${m === 'DELETE' ? '지우기' : '바꾸기'}(${decode(seg[1] || 'me')})는 하지 않음`);
      return { kind: 'fake', value: undefined };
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
      if (ref && typeof ref === 'object' && ref.driveId) {
        const d = await this.destMarked(ref.driveId, b);
        if (d === false || d === 'unknown') return this.block('운영 폴더로 옮기기·복사', d === 'unknown');
      }
      return pass;
    }

    // ---- 파일·폴더·엑셀 ----
    if (seg[0] === 'drives') {
      const driveId = seg[1];
      // 이동(PATCH)·복사(POST …/copy)는 도착 폴더도 (테스트) 폴더 안이어야 한다(운영 폴더로 옮겨 쓰는 길 막기)
      const dest = await this.destMarked(driveId, b);
      if (dest === false || dest === 'unknown') return this.block('운영 폴더로 옮기기·복사', dest === 'unknown');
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
        const marked = await this.itemMarked(driveId, itemId, asFolder);
        if (marked === true) return pass;
        // 엑셀 세션 열기·닫기는 내용을 바꾸지 않는다: 운영 파일이면 세션 없이 하도록 조용히 빈 답(뒤 쓰기는 그대로 막힘)
        if (m === 'POST' && /\/workbook\/(createSession|closeSession)$/.test(path)) return { kind: 'fake', value: {} };
        if (marked === 'unknown') return this.block(colon ? colon[1] : '공유 문서의 파일', true);
      }
      return this.block(colon ? colon[1] : '공유 문서의 파일');
    }

    // ---- SharePoint 목록 ----
    if (seg[0] === 'sites' && seg[2] === 'lists') {
      if (seg.length === 3) return hasMark(typeof b.displayName === 'string' ? b.displayName : '') ? pass : this.block(`목록 만들기 '${b.displayName || ''}'`);
      const lm = await this.listMarked(seg[1], seg[3]);
      if (lm === true) return pass;
      return this.block('SharePoint 목록', lm === 'unknown');
    }

    return this.block(`${m} ${path}`);
  }

  /** SharePoint REST 쓰기 판단: (테스트) 파일의 권한, (테스트) 목록만 */
  public async checkSp(method: string, path: string, spGet: GuardGet): Promise<void> {
    if (method.toUpperCase() === 'GET') return;
    // 계정을 사이트 사용자로 찾기만 함(자료를 바꾸지 않음): 파일 권한을 주기 전 사용자 번호를 얻는 데 씀(우리 반 학생 정보)
    if (/^web\/ensureuser$/i.test(path)) return;
    const item = path.match(/^web\/lists\(guid'([^']+)'\)\/items\((\d+)\)/);
    if (item) {
      const r = await spGet<{ FileRef?: string }>(`web/lists(guid'${item[1]}')/items(${item[2]})?$select=FileRef`).catch(() => undefined);
      if (r && r.FileRef && pathMarked(r.FileRef, false)) return;
      this.block((r && r.FileRef) || '공유 문서의 파일 권한', !r);
    }
    const list = path.match(/^web\/lists\(guid'([^']+)'\)$/);
    if (list) {
      const r = await spGet<{ Title?: string }>(`web/lists(guid'${list[1]}')?$select=Title`).catch(() => undefined);
      if (r && hasMark(r.Title)) return;
      this.block(`목록 '${(r && r.Title) || ''}'`, !r);
    }
    this.block(`SharePoint ${path}`);
  }
}
