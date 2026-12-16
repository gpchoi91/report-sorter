import { Graph, GraphError, IDriveItem, getAllPages, isStatus } from './graph';
import { IAppConfig } from './config';
import {
  CLAIM_FRESH_MIN,
  CLAIM_MARK,
  CancelResult,
  DutyReminders,
  IRemindFields,
  IRowExpect,
  claimFreeAt,
  claimUntilLabel,
  claimedItem,
  ensureRemindColumns,
  freshClaim,
  ifMatchCall,
  outcomeUnknown,
  pauseBeforeReread,
  sameEtag,
  stuckItem
} from './dutyRemind';
import { isoDate } from './dates';
import { IBannerImage, IChannelRef, PostResult, postToChannel } from './enrollment';
import { attachmentId } from './teachers';
import { IExamPerson, isExamTitle } from './examProctor';

/** 결과를 모르게 끝난 받는 곳에서 채널 게시를 가리키는 값(R18C-1) */
export const EXAM_CHANNEL_KEY = 'channel';

/** 이 화면에서 지금 보내기(게시)는 확실히 됐고 옛 예약 정리만 못 한 받는 곳 */
export interface IExamSentUntidy {
  /** 메일(소문자) 또는 EXAM_CHANNEL_KEY */
  to: string;
  /** 보낸 때(서버 ms) */
  at: number;
}

/** 이 화면에서 결과를 모르게 끝난 받는 곳 하나(R18C-1) */
export interface IExamUnsure {
  /** 메일(소문자) 또는 EXAM_CHANNEL_KEY */
  to: string;
  /** 결과를 모르게 끝난 때(서버 ms). 이때부터 CLAIM_FRESH_MIN분 동안 건너뜀 */
  at: number;
  /** 지금 보내기(게시)였는지, 시험 날 아침 예약이었는지(다시 누를 때 할 일 안내가 다름, R18U-3) */
  how: 'now' | 'morning';
  /**
   * '그대로 두고 새로 더 걸기'로 했는지(R19U-2). 아침 예약이면 이전 예약이 '예약 중'으로 그대로 남아 새 줄과 섞여 보이고,
   * 다시 걸 때도 같은 방법이어야 남겨 둔 예약을 지우지 않는다
   */
  keep?: boolean;
}

/** 감독배정표를 올릴 채널 파일 폴더 안 하위 폴더 */
export const EXAM_FOLDER = '감독배정표';

export type IExamFile = IDriveItem & { eTag?: string; driveId: string };

export interface IExamItem {
  id: string;
  title: string;
  notifyDate: string;
  to: string;
  sent: boolean;
  channel: boolean;
  message: string;
  /** 'HH:mm', 비면 07:30 */
  time?: string;
  /** 흐름이 보내지 못했으면 그 표시(SendError) */
  failed?: string;
  /** 실패 횟수(Tries) */
  tries?: number;
  /** 읽을 때의 판(eTag). 옛 예약을 잡거나 지울 때 If-Match로 건다(R12C-5·R12C-10) */
  etag?: string;
  /** 줄을 마지막으로 고친 때(lastModifiedDateTime, ms). 잡힌 줄이 방금 잡힌 것인지(다른 화면이 바꾸는 중) 볼 때 쓴다(R15F-1) */
  changedAt?: number;
}

type RawExam = {
  id: string;
  eTag?: string;
  '@odata.etag'?: string;
  lastModifiedDateTime?: string;
  fields: { Title?: string; NotifyDate?: string; NotifyTime?: string; ToEmail?: string; Sent?: boolean; Message?: string; SendError?: string; Tries?: number };
};

const examItem = (it: RawExam): IExamItem => {
  const etag = it.eTag || it['@odata.etag'];
  const changed = Date.parse(it.lastModifiedDateTime || '');
  return {
    id: it.id,
    title: it.fields.Title || '',
    notifyDate: it.fields.NotifyDate || '',
    to: it.fields.ToEmail || '',
    sent: !!it.fields.Sent,
    channel: (it.fields.Title || '').indexOf('감독채널|') === 0,
    message: it.fields.Message || '',
    time: it.fields.NotifyTime || undefined,
    failed: (it.fields.SendError || '').trim() || undefined,
    tries: Number(it.fields.Tries) || undefined,
    ...(etag ? { etag } : {}),
    ...(isNaN(changed) ? {} : { changedAt: changed })
  };
};

const EXAM_SELECT = 'Title,NotifyDate,NotifyTime,ToEmail,Sent,Message,SendError,Tries';

/**
 * 시험 감독 예약 알림. 다른 예약 알림과 같은 '예약 알림' 목록·흐름(매일 10분마다)을 쓴다.
 * 개인: 제목 '감독|시험 날|이메일', 받는 사람 = 이메일
 * 채널: 제목 '감독채널|시험 날', 받는 사람 = 'channel|팀 id|채널 id'(흐름의 채널 단계가 받는다)
 */
export class ExamSender {
  private list: DutyReminders;
  /** 이 화면이 잡은 옛 예약의 잡은 순간 모습(id → 줄). 되돌릴 때 쓴다(R13C-3) */
  private held: { [id: string]: IExamItem } = {};
  /**
   * 이 화면이 잡았거나(결과 모름 포함) 잡았을 수 있는데 아직 마무리·되돌리기를 확인하지 못한 줄(R16C-2).
   *  - 'idle': 새 일(act)은 하지 않음(되돌리기만 실패). 다시 보낼 때 '다른 화면이 바꾸는 중'으로 보고 건너뛰지 않는다(새 안내가 한 번 감)
   *  - 'acted': 새 일을 했는지 모름(보냈는지·걸었는지 모름, R17C-1). 다시 누르면 두 번 갈 수 있어 예전처럼 15분 동안 건너뛴다(잡힌 줄로 막음).
   *    새 일은 됐고 마무리만 못 한 줄은 'idle'로 둔다(R18C-3: 보낸 것은 확실)
   */
  private mine: { [id: string]: 'idle' | 'acted' } = {};
  /**
   * 이 화면에서 새 일(지금 보내기·새 예약·채널 게시)의 결과를 모르게 끝난 받는 곳(R18C-1). '날짜|받는 곳' → 그때(서버 ms)·어떤 일.
   * 잡은 옛 예약이 없어도(그 날 처음 보내기 등) 같은 화면에서 다시 누르면 CLAIM_FRESH_MIN분 동안 건너뛴다(두 번 가지 않게)
   */
  private unsure: { [key: string]: IExamUnsure } = {};

  /**
   * 이 화면에서 지금 보내기(채널 지금 게시)는 확실히 됐는데 옛 예약 정리('보냄' 적기)만 못 한 받는 곳('날짜|받는 곳' → 그때 서버 ms).
   * 그 옛 예약은 잡힌 채('확인 필요')라 다시 읽어도 보내기 전 줄로 보이지 않는다: 같은 화면에서 다시 누르면 아무것도 막지 않아 두 번 간다.
   * 이미 보낸 곳이니 이 화면이 열려 있는 동안 그 날은 다시 지금 보내지 않는다(15분이 아니라 그날 그 화면 동안. 시험 날 아침 예약은 다른 안내라 막지 않음, R19C-1)
   */
  private sentUntidy: { [key: string]: IExamSentUntidy } = {};

  /** 지금 보내기는 됐고 옛 예약 정리만 못 한 받는 곳을 적는다. to = 메일(대소문자 무시) 또는 EXAM_CHANNEL_KEY, at = 서버 시각(ms) */
  public markSentUntidy(date: string, to: string, at: number): void {
    const key = `${date}|${to.toLowerCase()}`;
    if (!this.sentUntidy[key]) this.sentUntidy[key] = { to: to.toLowerCase(), at };
  }

  /** 이 날 이 화면에서 이미 지금 보냈고 옛 예약 정리만 못 한 받는 곳(그날 그 화면 동안 다시 보내지 않음) */
  public sentUntidyOn(date: string): IExamSentUntidy[] {
    return Object.keys(this.sentUntidy)
      .filter((k) => k.indexOf(`${date}|`) === 0)
      .map((k) => this.sentUntidy[k]);
  }

  /** 결과를 모르게 끝난 받는 곳을 적는다(R18C-1). to = 메일(대소문자 무시) 또는 EXAM_CHANNEL_KEY, at = 서버 시각(ms), keep = 그대로 두고 새로 더 걸기(R19U-2) */
  public markUnsure(date: string, to: string, at: number, how: 'now' | 'morning', keep?: boolean): void {
    this.unsure[`${date}|${to.toLowerCase()}`] = { to: to.toLowerCase(), at, how, ...(keep ? { keep: true } : {}) };
  }

  /** 이 날 결과를 모르게 끝난 지 CLAIM_FRESH_MIN분이 지나지 않은 받는 곳(now = 서버 ms, R18C-1) */
  public unsureOn(date: string, now: number): IExamUnsure[] {
    return Object.keys(this.unsure)
      .filter((k) => k.indexOf(`${date}|`) === 0 && now < this.unsure[k].at + CLAIM_FRESH_MIN * 60000)
      .map((k) => this.unsure[k]);
  }

  /** 이 화면이 잡았다 되돌리지 못했는데 새 일은 하지 않은 줄 id(R16C-2·R17C-1): 다시 보낼 때 건너뛰지 않는다 */
  public ownClaims(): string[] {
    return Object.keys(this.mine).filter((id) => this.mine[id] === 'idle');
  }

  /** 이 화면이 잡고 새 일을 했는지 모르는 줄 id(R17C-1·R18C-3): 15분 동안 건너뛴다 */
  public actedClaims(): string[] {
    return Object.keys(this.mine).filter((id) => this.mine[id] === 'acted');
  }

  /** 이 화면이 남긴 잡힌 줄 모두(R17C-2): 기록 화면이 '다른 화면이 바꾸는 중'이 아닌 '확인 필요'로 보이게 넘긴다 */
  public leftClaims(): string[] {
    return Object.keys(this.mine);
  }

  /** 잡은 줄에 새 일을 했는지 모름(R17C-1). replaceOldRows가 act가 결과 모름으로 끝났을 때 표시한다(R18C-3: 성공 뒤 마무리 실패는 표시 안 함) */
  public markActed(id: string): void {
    if (this.mine[id]) this.mine[id] = 'acted';
  }

  constructor(private graph: Graph, cfg: IAppConfig) {
    this.list = new DutyReminders(graph, cfg);
  }

  /** 이 알림 날에 걸린 시험 감독 줄 */
  public async itemsOn(date: string): Promise<IExamItem[]> {
    const { siteId, listId } = await this.list.list();
    const r = await getAllPages<RawExam>(
      this.graph,
      `/sites/${siteId}/lists/${listId}/items?$expand=fields($select=${EXAM_SELECT})&$filter=fields/NotifyDate eq '${date}'&$top=999`,
      { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' }
    );
    return r.value.filter((it) => isExamTitle(it.fields.Title)).map(examItem);
  }

  /** 한 줄 다시 읽기(없으면 undefined) */
  public async item(id: string): Promise<IExamItem | undefined> {
    const { siteId, listId } = await this.list.list();
    try {
      return examItem(
        await this.graph.call<RawExam>('GET', `/sites/${siteId}/lists/${listId}/items/${id}?$select=id,eTag,lastModifiedDateTime&$expand=fields($select=${EXAM_SELECT})`)
      );
    } catch (e) {
      if (isStatus(e, 404)) return undefined;
      throw e;
    }
  }

  /**
   * 옛 예약 잡기(R12C-5): 보냄 = 예 + 못 보냄 = CLAIM_MARK로 바꿔 흐름이 더는 집지 않게 한다. 읽은 판(If-Match)을 건다.
   * 그사이 흐름이 고쳤으면(412) 다시 읽어, 흐름이 이미 보냈으면 'sent', 3번 실패해 멈췄으면 'stuck'(R18C-2: 안 간 것이라 '먼저 보냄'이 아님),
   * 지워졌으면 'gone', 다른 화면이 잡고 있으면 'busy'(R14C-1),
   * 아직 보내기 전이면(실패 한 번 적힘 등) 그 판으로 다시 잡는다.
   * 결과를 모르는 실패(5xx·끊김·시간 초과, R14C-1)는 잠깐 쉬고 다시 읽어: 판이 그대로면 닿지 않은 것이라 다시 잡고, 판이 바뀌어 잡힌 줄이면
   * 내가 잡은 것으로 보고 이어 간다. SharePoint가 첫 잡기를 늦게(다시 읽은 뒤) 적용하면 다시 잡기가 412가 되는데(R15C-1), 그때 잡힌 줄을
   * 남의 잡기('busy')로 읽으면 옛 예약이 잡힌 채 남고 새 예약도 걸리지 않아 알림이 사라진다. 그래서 '내가 썼을 수도 있음'을 다음 바퀴까지
   * 기억해 그 뒤의 412는 내용으로 판정한다(잡힌 줄이면 내 잡기). 판이 바뀌었는데 잡힌 줄이 아니면 내 늦은 잡기는 더는 적용될 수 없다(판이 다름).
   * 결과 모름만 이어져 못 잡으면 그 오류를 그대로 던진다(R15C-10: 412 '계속 바뀜'으로 말하지 않게)
   */
  public async claim(x: IExamItem): Promise<'ok' | 'sent' | 'gone' | 'busy' | 'stuck'> {
    const { siteId, listId } = await this.list.list();
    const path = `/sites/${siteId}/lists/${listId}/items/${x.id}`;
    let cur: IExamItem = x;
    /** 앞 바퀴의 잡기가 결과를 모르게 끝나 늦게 적용됐을 수 있음(R15C-1) */
    let mayHave = false;
    let lastUnknown: unknown;
    for (let i = 0; i < 3; i++) {
      let unknown: unknown;
      try {
        await ifMatchCall(this.graph, path, cur.etag, (h, o) =>
          this.graph.call('PATCH', `${path}/fields`, { Sent: true, SendError: CLAIM_MARK }, h, undefined, undefined, o)
        );
        // 잡은 순간의 실패 표시·횟수(R13C-3): 되돌릴 때 처음 읽은 값이 아니라 이 값으로(그사이 흐름이 올린 실패 횟수를 잃지 않게)
        this.held[x.id] = cur;
        this.mine[x.id] = 'idle';
        return 'ok';
      } catch (e) {
        if (isStatus(e, 404)) return 'gone';
        if (cur.etag && outcomeUnknown(e)) {
          unknown = e;
          mayHave = true;
        } else if (!isStatus(e, 412)) throw e;
      }
      lastUnknown = unknown;
      if (unknown) await pauseBeforeReread();
      let again: IExamItem | undefined;
      try {
        again = await this.item(x.id);
      } catch (e) {
        throw this.maybeClaimed(x, cur, mayHave, unknown || e);
      }
      if (!again) return 'gone';
      // 결과를 모르는데 판이 그대로: 아직 닿지 않았다(늦게 닿을 수도 있어 mayHave는 그대로 둔다)
      if (unknown && sameEtag(again.etag, cur.etag)) continue;
      lastUnknown = undefined;
      if (claimedItem(again)) {
        if (mayHave) {
          // 늦게 적용된 내 잡기(R15C-1). 다른 화면의 잡기와 몇 초 안에 겹친 경우는 가리지 못한다(같은 표시)
          this.held[x.id] = cur;
          this.mine[x.id] = 'idle';
          return 'ok';
        }
        return 'busy';
      }
      // 흐름이 3번 실패해 멈춘 줄(보냄 = 예 + 실패 표시, R18C-2)은 보낸 것이 아니다: '먼저 보냄'으로 세지 않게 따로 알린다(잡지는 않음)
      if (stuckItem(again)) return 'stuck';
      if (again.sent) return 'sent';
      // 판이 바뀌었고 잡힌 줄이 아니다: 앞의 잡기(옛 판)는 더는 적용될 수 없다
      mayHave = false;
      cur = again;
    }
    if (lastUnknown) throw this.maybeClaimed(x, cur, mayHave, lastUnknown);
    throw new GraphError(412, '그사이 옛 예약이 계속 바뀌어 잡지 못했습니다.');
  }

  /**
   * 잡기가 결과를 모르는 채 끝남(R16C-2): 서버가 늦게 적용하면 옛 예약이 잡힌 채(흐름이 보내지 않음) 남는다. 오류에 표시를 달아
   * replaceOldRows가 그 줄도 되돌려 보게 하고(release는 아직 잡힌 줄일 때만 되돌림), 되돌릴 때 쓸 잡기 전 모습을 기억한다
   */
  private maybeClaimed(x: IExamItem, cur: IExamItem, mayHave: boolean, e: unknown): unknown {
    if (!mayHave) return e;
    this.held[x.id] = cur;
    this.mine[x.id] = 'idle';
    if (e && typeof e === 'object') (e as IClaimError).mayHaveClaimed = true;
    return e;
  }

  /**
   * 잡은 옛 예약을 원래대로(보냄 = 아니요, 잡은 순간의 실패 표시·횟수, R13C-3).
   * 먼저 다시 읽어 아직 잡힌 줄(CLAIM_MARK)일 때만 그 판(If-Match)으로 되돌린다: 다른 화면이 그사이 마무리했거나 바꾼 줄은 덮지 않는다.
   * 이미 없으면 그대로 끝. 되돌리지 못하면 던진다(기록에 '확인 필요'로 남음).
   * 되돌리기가 412이거나 결과를 모르면(R14C-1) 다시 읽어, 더는 잡힌 줄이 아니면 끝(되돌려졌거나 다른 화면이 마무리함), 아직 잡혀 있으면 다시
   */
  public async release(x: IExamItem): Promise<void> {
    const { siteId, listId } = await this.list.list();
    const path = `/sites/${siteId}/lists/${listId}/items/${x.id}`;
    const orig = this.held[x.id] || x;
    let last: unknown;
    for (let i = 0; i < 3; i++) {
      const now = await this.item(x.id);
      // 없거나, 그사이 다른 화면이 마무리했거나(지움·'보냄') 바꾼 줄(또는 앞 되돌리기가 닿음): 이 화면이 잡은 줄이 아니니 덮지 않는다
      if (!now || !claimedItem(now)) {
        delete this.held[x.id];
        delete this.mine[x.id];
        return;
      }
      try {
        await ifMatchCall(this.graph, path, now.etag, (h, o) =>
          this.graph.call('PATCH', `${path}/fields`, { Sent: false, SendError: orig.failed || '', Tries: orig.tries || 0 }, h, undefined, undefined, o)
        );
        delete this.held[x.id];
        delete this.mine[x.id];
        return;
      } catch (e) {
        if (isStatus(e, 404)) {
          delete this.held[x.id];
          delete this.mine[x.id];
          return;
        }
        if (!now.etag || !(isStatus(e, 412) || outcomeUnknown(e))) throw e;
        last = e;
        // 늦게 적용될 수 있으니 잠깐 쉬고 다시 읽는다(R15C-1). 되돌려졌으면 다음 바퀴에서 잡힌 줄이 아니라 끝
        if (outcomeUnknown(e)) await pauseBeforeReread();
      }
    }
    throw last;
  }

  /**
   * time = 'HH:mm'(흐름이 그 시각 이후 첫 회차에 보냄, 07:30이면 적지 않음).
   * body = 채널 알림(배너) 요청 본문 JSON. 흐름의 'Graph HTTP 요청'이 보내고, 실패하면 Message(글)로 올린다.
   */
  public async add(f: IRemindFields, time?: string, body?: string): Promise<void> {
    const more: Record<string, unknown> = {};
    if (time && time !== '07:30') more.NotifyTime = time;
    if (body) more.Body = body;
    if (!Object.keys(more).length) {
      await this.list.add(f);
      return;
    }
    const { siteId, listId } = await this.list.list();
    await this.graph.addListItem(siteId, listId, { ...(f as unknown as Record<string, unknown>), ...more });
  }

  /** 예전 목록에 '알림 시간'(NotifyTime)·'게시 본문'(Body)·'못 보냄'(SendError) 열이 없으면 더한다 */
  public async ensureTimeColumn(): Promise<void> {
    const { siteId, listId } = await this.list.list();
    await ensureRemindColumns(this.graph, siteId, listId);
  }

  /** 지우기. etag를 주면 If-Match로 걸어 그사이 흐름이 보낸 줄(412)은 지우지 않고 false(R12C-10) */
  public async remove(id: string, etag?: string): Promise<boolean> {
    const done = await this.list.remove(id, etag);
    if (done) delete this.mine[id];
    return done;
  }

  /**
   * 보내기 전 옛 예약 취소(R13C-1): 412면 다시 읽어 보냈으면 'sent', 아직 안 갔고 내용(expect)이 그대로면 새 판으로 다시 지우고,
   * 못 지우면 까닭('changed'·'busy'·'unread', R14C-2·R15U-5)
   */
  public cancel(id: string, etag?: string, expect?: IRowExpect): Promise<CancelResult> {
    return this.list.cancel(id, etag, expect);
  }

  /**
   * '지금 바로 보내기'로 방금 보낸 분의, 흐름이 3번 실패해 멈춘 옛 예약을 '보냄'으로 바꾼다(R11C-6).
   * 보낸 시각(SentAt)에 지금을 적고 실패 표시·횟수를 지운다. SentAt 열이 없는 목록(400)이면 실패 표시·횟수만 지운다(보낸 시각 기록 없음으로 보임).
   * etag를 주면 If-Match로 걸어 읽은 뒤 바뀐 줄(412)은 건드리지 않고 false(R12C-10).
   * 결과를 모르면(R14C-1) 잠깐 쉬고 다시 읽어 판이 그대로면 한 번 더. 그 뒤 412가 나도 앞 쓰기가 늦게 적용됐을 수 있어(R15C-1) 다시 읽어
   * '보냄'(실패 표시 없음)이면 내가 적은 것으로 true.
   * message를 주면 메시지 칸도 그때 간 새 안내로 바꾼다(R17U-5: 기록의 '메시지 보기'가 가지 않은 옛 내용을 보이지 않게)
   */
  public async markSentNow(id: string, now: Date = new Date(), etag?: string, message?: string): Promise<boolean> {
    const { siteId, listId } = await this.list.list();
    const item = `/sites/${siteId}/lists/${listId}/items/${id}`;
    const p = (n: number): string => (n < 10 ? `0${n}` : String(n));
    const at = `${isoDate(now)} ${p(now.getHours())}:${p(now.getMinutes())}`;
    const msg: Record<string, unknown> = typeof message === 'string' ? { Message: message } : {};
    const patch = (body: Record<string, unknown>): Promise<unknown> =>
      ifMatchCall(this.graph, item, etag, (h, o) => this.graph.call('PATCH', `${item}/fields`, { ...body, ...msg }, h, undefined, undefined, o));
    /** 앞 쓰기가 결과를 모르게 끝남(R15C-1) */
    let mayHave = false;
    const mine = (cur: IExamItem): boolean => cur.sent && !cur.failed;
    for (let i = 0; ; i++) {
      try {
        try {
          await patch({ SentAt: at, SendError: '', Tries: 0, Sent: true });
        } catch (e) {
          if (!isStatus(e, 400)) throw e;
          await patch({ SendError: '', Tries: 0, Sent: true });
        }
        delete this.mine[id];
        return true;
      } catch (e) {
        if (etag && isStatus(e, 412)) {
          if (!mayHave) return false;
          const cur = await this.item(id).catch(() => undefined);
          return !!cur && mine(cur);
        }
        // 결과를 모르는 실패(R14C-1): 다시 읽어 판이 그대로면 닿지 않은 것이라 한 번 더, '보냄'(실패 표시 없음)이면 내가 적은 것
        if (!etag || !outcomeUnknown(e) || i >= 2) throw e;
        mayHave = true;
        await pauseBeforeReread();
        const cur = await this.item(id).catch(() => null);
        if (cur === null) throw e;
        if (!cur) return false;
        if (sameEtag(cur.etag, etag)) continue;
        return mine(cur);
      }
    }
  }

  /**
   * 채널 파일 폴더의 '감독배정표' 폴더에 올린다. 같은 이름 파일이 있으면 덮어쓰지 않고 이름 뒤에 번호를 붙여 새로 올린다
   * (D-21: 다른 시험의 같은 이름 파일을 덮으면 앞서 예약한 알림의 링크가 새 파일을 가리키고 권한도 섞인다)
   */
  public async uploadToChannel(ch: IChannelRef, fileName: string, data: ArrayBuffer): Promise<IExamFile> {
    const folder = await this.graph.call<{ id: string; parentReference: { driveId: string } }>(
      'GET',
      `/teams/${ch.teamId}/channels/${encodeURIComponent(ch.channelId)}/filesFolder`
    );
    const driveId = folder.parentReference.driveId;
    const item = await this.graph.uploadIn(driveId, folder.id, `${EXAM_FOLDER}/${fileName}`, data, 'rename');
    return { ...item, driveId };
  }

  /**
   * 학교 구성원 누구나 여는 공유 링크(보기 또는 편집). 채널 구성원이 아닌 선생님도 개인 채팅의 링크로 열 수 있다.
   * 학교 정책으로 막히면 예외를 던진다.
   */
  public async orgLink(file: IExamFile): Promise<string> {
    const r = await this.graph.call<{ link: { webUrl: string } }>('POST', `/drives/${file.driveId}/items/${file.id}/createLink`, { type: 'view', scope: 'organization' });
    return r.link.webUrl;
  }

  /**
   * 이 파일만 팀(사이트) 구성원 그룹을 '편집 가능' → '보기 가능'으로.
   * 상속을 끊고(지금 권한은 복사) 구성원 그룹의 권한을 읽기로 바꾼다. 소유자·방문자는 그대로.
   */
  public async membersReadOnly(file: IExamFile): Promise<void> {
    const it = await this.graph.call<{ sharepointIds: { listId: string; listItemId: string; siteUrl: string } }>(
      'GET',
      `/drives/${file.driveId}/items/${file.id}?$select=sharepointIds`
    );
    const { siteUrl, listId, listItemId } = it.sharepointIds;
    const item = `web/lists(guid'${listId}')/items(${listItemId})`;
    const group = await this.graph.sp<{ Id: number }>(siteUrl, 'GET', 'web/associatedmembergroup?$select=Id');
    const reader = await this.graph.sp<{ Id: number }>(siteUrl, 'GET', 'web/roledefinitions/getbytype(2)?$select=Id');
    await this.graph.sp(siteUrl, 'POST', `${item}/breakroleinheritance(copyRoleAssignments=true,clearSubscopes=true)`);
    // 읽기 권한을 먼저 더한 뒤 편집 권한을 뺀다(D-22: 중간에 멈춰도 구성원이 파일을 못 여는 일이 없게).
    // 한 사람(그룹)에게 역할이 둘이면 넓은 쪽(편집)이 남으므로, 읽기를 더한 뒤 편집 역할만 지운다
    await this.graph.sp(siteUrl, 'POST', `${item}/roleassignments/addroleassignment(principalid=${group.Id},roledefid=${reader.Id})`);
    const ra = await this.graph.sp<{ RoleDefinitionBindings?: { results?: { Id: number }[] } | { Id: number }[] }>(
      siteUrl,
      'GET',
      `${item}/roleassignments/getbyprincipalid(${group.Id})?$expand=RoleDefinitionBindings&$select=RoleDefinitionBindings/Id`
    );
    const raw = ra && ra.RoleDefinitionBindings;
    const defs = (Array.isArray(raw) ? raw : (raw && raw.results) || []).map((d) => d.Id).filter((id) => id !== reader.Id);
    for (const id of defs) {
      try {
        await this.graph.sp(siteUrl, 'POST', `${item}/roleassignments/removeroleassignment(principalid=${group.Id},roledefid=${id})`);
      } catch (e) {
        if ((e as { status?: number }).status !== 404) throw e;
      }
    }
  }

  /** 지금 채널에 올리기: 알림(배너 제목·배경 이미지) + 감독배정표 파일 카드 */
  public postNow(ch: IChannelRef, html: string, file: IExamFile, opts: { title?: string; image?: IBannerImage }): Promise<PostResult> {
    const id = attachmentId(file.eTag);
    return postToChannel(this.graph, ch, html, { ...opts, files: id ? [{ id, url: file.webUrl, name: file.name }] : [] });
  }
}

/**
 * '지금 바로 보내기'로 방금 받은 분(sentEmails)·채널(channel)의, 흐름이 3번 실패해 멈춘 옛 예약(R11C-6).
 * 지금 보내기는 예약 목록에 줄을 만들지 않아, 그대로 두면 기록 화면의 '다시 보내기'가 같은 안내를 한 번 더 보낸다
 */
export function stuckSentNow(items: IExamItem[], sentEmails: string[], channel: boolean): IExamItem[] {
  const mails = sentEmails.map((m) => m.toLowerCase());
  return items.filter((x) => stuckItem(x) && (x.channel ? channel : mails.indexOf((x.to || '').toLowerCase()) >= 0));
}

/**
 * 새 예약 걸기가 결과를 모르게 끝난 뒤(시간 초과 등) 다시 읽은 이 날 줄(items)에 새 줄이 걸렸는지(R13C-3·R14C-3).
 * 처음 읽은 줄(knownIds)이 아닌 같은 제목·받는 곳 줄이면 걸린 것이다. 그사이 자동 보내기가 그 새 줄을 이미 보냈어도 걸린 것으로 본다
 * ('안 걸림'으로 보면 잡은 옛 예약을 되돌려 옛 예약도 가서 두 번 감)
 */
export function madeNewRow(items: IExamItem[], knownIds: string[], title: string, to: string): boolean {
  return items.some((y) => knownIds.indexOf(y.id) < 0 && y.title === title && y.to.toLowerCase() === to.toLowerCase());
}

/** 옛 예약 줄을 누구 것인지 이름으로(R14U-7: 결과 경고에 이름을 붙여 받는 분께 확인할 수 있게). 모르면 이메일, 채널은 '채널 게시' */
export function examRowWho(x: Pick<IExamItem, 'channel' | 'to'>, teachers: { name: string; email: string }[] | undefined): string {
  if (x.channel) return '채널 게시';
  const t = (teachers || []).find((y) => y.email.toLowerCase() === (x.to || '').toLowerCase());
  return t ? t.name : x.to;
}

/** 잡기 오류 표시(R16C-2): 결과를 모르는 잡기가 늦게 적용됐을 수 있음 */
export interface IClaimError {
  mayHaveClaimed?: boolean;
}

/** 이 잡기 오류 뒤 옛 예약이 잡혀 있을 수 있는지(R16C-2) */
export function mayHaveClaimed(e: unknown): boolean {
  return !!e && typeof e === 'object' && !!(e as IClaimError).mayHaveClaimed;
}

/** 옛 예약 바꾸기에 쓰는 저장소 부분(시험에서 가짜로 바꿔 넣음). markActed는 없어도 됨(R17C-1) */
export type IOldRows = Pick<ExamSender, 'claim' | 'release' | 'remove' | 'markSentNow'> & Partial<Pick<ExamSender, 'markActed'>>;

/** replaceOldRows 덧붙임(R17F-1·R17U-5) */
export interface IReplaceOpts {
  /**
   * 잡기 전에 흐름이 옛 예약 하나를 이미 보내(raced) 새 일을 하지 않을 때, 이미 잡은 다른 옛 예약을 지울지(true) 되돌릴지(false).
   * 주지 않으면 done === 'delete'. 지금 보내기 + 지우고 새로 걸기는 마무리는 'sent'지만 raced 때는 사용자가 고른 대로 지운다(R17F-1)
   */
  racedDrop?: boolean;
  /** done = 'sent'일 때 옛 예약의 메시지 칸에 적을, 이번에 간 새 안내(R17U-5) */
  sentMessage?: string;
}

export interface IReplaceOutcome {
  /** 새 일(act)을 했고 옛 예약을 마무리함 */
  ok: boolean;
  /** act·잡기 실패 까닭 */
  error?: unknown;
  /** 잡기 전에 흐름이 옛 예약을 이미 보냄: 두 번 가지 않게 act를 하지 않았다 */
  raced: number;
  /**
   * 다른 화면이 같은 옛 예약을 바꾸는 중(잡힌 줄, R14C-1): 두 번 가지 않게 act를 하지 않았다. 그 화면이 마무리하거나 되돌린다.
   * 그 화면이 멈추면 기록에 '확인 필요'로 남는다
   */
  busy?: number;
  /**
   * 확인 창을 보는 사이 다른 화면이 같은 옛 예약을 바꿔 끝냄(R16C-1·R16F-1): 잡으려던 옛 예약이 없어지고 같은 분·채널의 새 줄이 생겼다.
   * 두 번 가지 않게 act를 하지 않았다(그 화면의 새 안내가 감)
   */
  otherNew?: number;
  /**
   * act는 했는데(확실히 감·걸림) 잡은 옛 예약을 지우거나 '보냄'으로 못 적음(기록에 '확인 필요'로 남고 다시 보내기에서 빠짐).
   * 보낸 것은 확실하니 같은 화면에서 다시 눌러도 '보냈는지 모름'으로 막지 않는다(R18C-3)
   */
  unfinished: number;
  /**
   * 잡으려던 옛 예약이 그사이 흐름의 3번째 실패로 멈춘 줄(R18C-2). 보낸 것이 아니라 raced로 세지 않고 act를 이어 간다.
   * 부른 쪽이 지금 보내기면 그 줄을 '보냄'으로 바꾸고(다시 보내기로 두 번 가지 않게), 아침 예약이면 그대로 둔다
   */
  stuck?: IExamItem[];
  /** act가 실패했는데 잡은 옛 예약을 되돌리지 못함(기록에 '확인 필요'로 남음) */
  unreleased: number;
  /**
   * act가 시간 초과·연결 끊김·서버 오류로 실패해 실제로 됐는지 알 수 없음(R13C-3). 잡은 옛 예약은 되돌리지 않고
   * '확인 필요'로 둔다(되돌리면 이미 간 새 일과 옛 예약이 두 번 갈 수 있음). verify로 확인되면 이 값은 없다
   */
  unknownAct?: boolean;
  /** 그때 '확인 필요'로 남긴 옛 예약 수 */
  unknown: number;
}

/** 요청이 서버에 닿아 실제로 됐는지 알 수 없는 실패(시간 초과·연결 끊김·5xx, R13C-3). dutyRemind로 옮김(R14C-1, 판을 건 쓰기도 씀) */
export { outcomeUnknown };

/**
 * 옛 예약을 새 일로 바꾼다(R12C-5): ① 옛 예약을 잡고(보냄 = 예 + '앱이 바꾸는 중', 흐름이 더는 집지 않음) ② 새 일(act: 새 예약 걸기·지금 보내기)
 * ③ 잡은 옛 예약을 지우거나(done = 'delete', 바꿔 걸기) '보냄'으로 적는다(done = 'sent', 지금 보내기가 그 예약을 대신함).
 *  - act가 실패하면 잡은 옛 예약을 원래대로 되돌린다(예약을 잃지 않게). 시간 초과처럼 됐는지 모르는 실패면 verify로 확인하고,
 *    알 수 없으면 되돌리지 않고 '확인 필요'로 둔다(R13C-3: 두 번 가지 않게)
 *  - 잡기 전에 흐름이 옛 예약을 이미 보냈으면(raced) act를 하지 않는다(두 번 가지 않게). 잡은 다른 줄은 opts.racedDrop(기본: 바꿔 걸기)이면
 *    지우고, 아니면 되돌린다. 흐름이 3번 실패해 멈춘 줄은 보낸 것이 아니라 raced가 아니다(stuck, R18C-2)
 *  - 잡기가 실패하면 act를 하지 않고 잡은 줄을 되돌린다(옛 예약 그대로)
 * 흐름은 판(If-Match)을 보지 않아, 흐름이 목록을 읽은 바로 뒤 보내는 몇 초 사이는 막을 수 없다
 */
export async function replaceOldRows(
  s: IOldRows,
  rows: IExamItem[],
  act: () => Promise<void>,
  done: 'delete' | 'sent',
  now: Date = new Date(),
  verify?: () => Promise<boolean | undefined>,
  /**
   * 잡으려던 옛 예약이 없을 때(404 'gone') 그사이 다른 화면이 그 분·채널에 새 줄을 걸었는지(R16C-1·R16F-1: 같은 제목·받는 곳의, 처음 읽은
   * 줄이 아닌 줄). true면 act를 하지 않는다. 주지 않거나 false면 예전처럼(사용자가 기록에서 지운 경우 등) 이어 간다
   */
  gone?: (x: IExamItem) => Promise<boolean>,
  opts: IReplaceOpts = {}
): Promise<IReplaceOutcome> {
  const out: IReplaceOutcome = { ok: false, raced: 0, unfinished: 0, unreleased: 0, unknown: 0 };
  const held: IExamItem[] = [];
  /**
   * 잡은 줄에 새 일을 했는지 모름(R17C-1: 같은 화면에서 다시 눌러도 15분 동안 건너뛰게). act가 된 뒤 마무리만 못 한 줄(unfinished)은
   * 표시하지 않는다(R18C-3: 보낸 것은 확실 — 'idle'로 남아 기록에 '확인 필요'. 아침 예약은 다시 누르면 새 예약 한 벌로 이어 가고,
   * 지금 보낸 곳은 runExamSend가 markSentUntidy로 기억해 같은 화면에서 그날 다시 보내지 않음)
   */
  const acted = (): void => held.forEach((x) => s.markActed && s.markActed(x.id));
  const undo = async (drop: boolean): Promise<void> => {
    for (const x of held) {
      try {
        if (drop) await s.remove(x.id);
        else await s.release(x);
      } catch {
        out.unreleased++;
      }
    }
  };
  for (const x of rows) {
    let r: 'ok' | 'sent' | 'gone' | 'busy' | 'stuck';
    try {
      r = await s.claim(x);
    } catch (e) {
      // 결과를 모르는 잡기가 늦게 적용됐을 수 있다(R16C-2): 그 줄도 되돌려 본다(release는 아직 잡힌 줄일 때만 되돌림, 못 하면 unreleased)
      if (mayHaveClaimed(e)) held.push(x);
      await undo(false);
      return { ...out, error: e };
    }
    if (r === 'ok') held.push(x);
    else if (r === 'sent') out.raced++;
    else if (r === 'stuck') out.stuck = (out.stuck || []).concat(x);
    else if (r === 'busy') out.busy = (out.busy || 0) + 1;
    else if (r === 'gone' && gone) {
      let other: boolean;
      try {
        other = await gone(x);
      } catch (e) {
        // 새 줄이 생겼는지 모르면 새 일을 하지 않는다(두 번 가지 않게)
        await undo(false);
        return { ...out, error: e };
      }
      if (other) out.otherNew = (out.otherNew || 0) + 1;
    }
  }
  if (out.busy || out.otherNew) {
    // 다른 화면이 바꾸는 중: 이 화면은 새 일을 하지 않고 잡은 줄을 되돌린다(그 화면이 끝나거나 되돌리면 옛 예약은 한 번만 감)
    await undo(false);
    return out;
  }
  if (out.raced) {
    // 새 일은 하지 않았다. 잡은 다른 옛 예약은 사용자가 고른 대로(지우고 새로 걸기면 지움, R17F-1). '보냄' 마무리와는 따로 정한다
    await undo(opts.racedDrop !== undefined ? opts.racedDrop : done === 'delete');
    return out;
  }
  try {
    await act();
  } catch (e) {
    // 시간 초과처럼 됐는지 모르는 실패(R13C-3): 되돌리면 이미 간 새 일과 옛 예약이 두 번 갈 수 있다.
    // verify(다시 읽어 새 예약이 걸렸는지)가 '됨'이면 마무리, '안 됨'이면 되돌리고, 알 수 없으면 옛 예약을 잡힌 채('확인 필요') 둔다
    let did: boolean | undefined = false;
    if (outcomeUnknown(e)) {
      did = undefined;
      if (verify) {
        try {
          did = await verify();
        } catch {
          did = undefined;
        }
      }
    }
    if (did === undefined) {
      acted();
      return { ...out, error: e, unknownAct: true, unknown: held.length };
    }
    if (!did) {
      await undo(false);
      return { ...out, error: e };
    }
  }
  for (const x of held) {
    try {
      if (done === 'delete') await s.remove(x.id);
      else await s.markSentNow(x.id, now, undefined, opts.sentMessage);
    } catch {
      out.unfinished++;
    }
  }
  return { ...out, ok: true };
}

/** 다른 화면이 바꾸는 중인 옛 예약(R15F-1) */
export interface IExamBusy {
  /** 방금(CLAIM_FRESH_MIN분 안) 잡힌 줄 */
  rows: IExamItem[];
  /** 이 분(메일, 소문자)의 옛 예약이 바꾸는 중 */
  mail: (mail: string) => boolean;
  /** 채널 옛 예약이 바꾸는 중 */
  channel: boolean;
  /**
   * 이 줄들을 더는 '바꾸는 중'으로 보지 않는 가장 늦은 때(서버 시각 ms, R16U-3). 고친 때를 모르는 줄이 있으면 now + CLAIM_FRESH_MIN분
   * (잡힌 때는 now보다 앞이라 그 안에 끝남). 줄이 없으면 undefined
   */
  freeAt?: number;
}

/** freeAt(서버 시각)을 이 PC 시계의 'HH:mm'으로(R16U-3). dutyRemind.claimUntilLabel과 같다 */
export { claimUntilLabel as busyUntilLabel };

/**
 * 보내기 전에 읽은 이 날 줄 가운데 다른 화면이 방금 잡은 것(R15F-1). 잡힌 줄은 보냄 = 예라 '보내기 전 옛 예약'에서 빠지므로,
 * 그대로 두면 뒤에 연 화면은 잡을 줄도 'busy'도 없이 새 예약을 걸거나 지금 보내 같은 분께 두 번 간다.
 * 그 분·채널은 이번에 보내거나 걸지 않고 이름을 알린다. 오래된 잡힘(멈춘 화면)은 '확인 필요'로 두고 막지 않는다.
 * now는 서버 시각(serverNowOf(graph), R16F-2)
 */
export function examBusy(dayItems: IExamItem[], now: Date = new Date(), own: string[] = []): IExamBusy {
  // 이 화면이 잡았다 마무리를 확인하지 못한 줄(own, R16C-2)은 다른 화면의 일이 아니다: 건너뛰지 않는다(기록에 '확인 필요'로 남음)
  const rows = dayItems.filter((x) => own.indexOf(x.id) < 0 && freshClaim(x, now));
  const ends = rows.map((x) => claimFreeAt(x) || now.getTime() + CLAIM_FRESH_MIN * 60000);
  return {
    rows,
    ...(ends.length ? { freeAt: Math.max(...ends) } : {}),
    mail: (mail: string) => rows.some((x) => !x.channel && x.to.toLowerCase() === mail.toLowerCase()),
    channel: rows.some((x) => x.channel)
  };
}

/** '보내기'를 누른 뒤 다시 읽은 이 날 감독 줄로 다시 세운 것(R16C-1·R16F-1) */
export interface IExamRecheck {
  /** 다시 읽은 이 날 줄 */
  day: IExamItem[];
  /** 잡아 바꿀 옛 예약: 다시 읽은 보내기 전 줄 + 처음 읽은 보내기 전 줄 가운데 이제 보내기 전이 아닌 줄(없어짐·'보냄'·잡힘) */
  old: IExamItem[];
  /** 처음·다시 읽은 줄 번호 모두(이 밖의 같은 제목·받는 곳 줄은 그 뒤 새로 걸린 줄, madeNewRow) */
  knownIds: string[];
  /** 다시 센 '다른 화면이 바꾸는 중'(서버 시각, 이 화면이 잡은 줄 뺌) */
  busy: IExamBusy;
}

/**
 * 확인 창에서 '보내기'를 누른 뒤 이 날 줄을 다시 읽어 옛 예약·바꾸는 중을 다시 센다(R16C-1·R16F-1).
 * 확인 창을 보는 사이(사람이 글을 읽는 몇 초~몇십 초) 다른 화면이 같은 옛 예약을 바꿔 끝냈을 수 있다: 그 화면이 새로 건 줄은
 * 이제 이 화면의 옛 예약이 되어 잡아 바꾸고(한 벌만 남음), 처음 읽은 옛 예약 가운데 없어지거나 '보냄'·잡힘이 된 줄은 잡기가
 * 'gone'(+ 그사이 새 줄이 생겼는지 replaceOldRows의 gone)·'sent'·'busy'로 가린다. 읽기에 실패하면 던진다(부른 쪽은 아무것도 하지 않음)
 */
export async function recheckDay(sender: Pick<ExamSender, 'itemsOn' | 'ownClaims'>, date: string, first: IExamItem[], firstOld: IExamItem[], now: Date): Promise<IExamRecheck> {
  const again = await sender.itemsOn(date);
  const old = again.filter((x) => !x.sent).concat(firstOld.filter((x) => !again.some((y) => y.id === x.id && !y.sent)));
  const knownIds = again.map((x) => x.id).concat(first.map((x) => x.id).filter((id) => !again.some((y) => y.id === id)));
  return { day: again, old, knownIds, busy: examBusy(again, now, sender.ownClaims()) };
}

/** 지금 보내기가 대신할 옛 예약: 예약 시각이 다 되어(다음 흐름 10분 안) 곧 갈 줄. 바꿔 걸기를 고르지 않아도 두 번 가지 않게 잡는다 */
export function dueSoon(x: Pick<IExamItem, 'notifyDate' | 'time'>, now: Date = new Date()): boolean {
  const d = (x.notifyDate || '').slice(0, 10);
  const today = isoDate(now);
  if (!d || d > today) return false;
  if (d < today) return true;
  const m = /^(\d{1,2}):(\d{2})/.exec((x.time || '07:30').trim());
  const t = m ? +m[1] * 60 + +m[2] : 7 * 60 + 30;
  return t <= now.getHours() * 60 + now.getMinutes() + 10;
}

/** 시험 감독 개인 알림 한 분(같은 계정은 하나로 합침) */
export interface IExamTarget<T extends { email: string }> {
  p: IExamPerson;
  t?: T;
  /** 기본 이름만 적힌 같은 이름 칸이라 같은 이름 선생님께 함께 보냄: 받는 분 수·못 찾은 분 수 */
  shared?: { sent: number; missing: number };
  /** 다른 이름 칸('김영수'와 '김영수(국어)' 등)에서 온 감독을 함께 넣음 */
  merged?: boolean;
}

/**
 * 같은 계정이 여러 이름으로 잡히면(기본 이름 '김영수' 칸을 함께 받는 분 + '김영수(국어)' 칸, 한 분을 다른 괄호로 적은 경우)
 * 이메일로 하나로 합친다(중복 발송·예약 Title 중복 없음, I3). 감독 줄은 교시 순으로 합치고, 계정이 없는 줄은 그대로 둔다.
 */
export function mergeExamTargets<T extends { email: string }>(list: IExamTarget<T>[]): IExamTarget<T>[] {
  const out: IExamTarget<T>[] = [];
  for (const x of list) {
    const mail = x.t ? x.t.email.trim().toLowerCase() : '';
    const i = mail ? out.findIndex((y) => !!y.t && y.t.email.trim().toLowerCase() === mail) : -1;
    if (i < 0) {
      out.push({ ...x, p: { name: x.p.name, duties: x.p.duties.slice() } });
      continue;
    }
    const y = out[i];
    const duties = y.p.duties.slice();
    x.p.duties.forEach((d) => !duties.some((e) => e.period === d.period && e.text === d.text) && duties.push(d));
    duties.sort((a, b) => a.period - b.period);
    // 이름은 괄호 이름(직접 적힌 칸)을 앞세운다
    const name = y.shared && !x.shared ? x.p.name : y.p.name;
    // 한 분이 두 이름으로 잡혀 같은 자리에 있으면 '함께'에서 자기 다른 이름은 뺀다
    const self = [x.p.name, y.p.name];
    const own = duties.map((d) => (d.with && d.with.some((w) => self.indexOf(w.name) >= 0) ? { ...d, with: d.with.filter((w) => self.indexOf(w.name) < 0) } : d));
    out[i] = { ...y, p: { name, duties: own }, shared: y.shared || x.shared, merged: true };
  }
  return out;
}

/**
 * 감독 알림 받는 분 모으기(ExamView 보내기와 확인창이 같은 값을 쓰게).
 * 칸에 적힌 분을 찾으면(find) 그분께, 못 찾았는데 기본 이름만 적힌 같은 이름 칸이면(shared) 같은 이름 선생님 모두에게.
 * 같은 계정은 mergeExamTargets로 하나. lost = 같은 이름 칸에서 못 보내는 분 수: 이름(칸)마다 한 번만 센다
 * (같은 '김영수' 칸이 여러 교시에 있어도 두 번 세지 않음). 계정은 아는데 선생님 명단에 없는 분도 못 보내는 분.
 */
export function examTargets<T extends { email: string }>(
  people: IExamPerson[],
  find: (name: string) => T | undefined,
  shared: (name: string) => { emails: string[]; missing: string[] } | undefined,
  byMail: (email: string) => T | undefined
): { targets: IExamTarget<T>[]; lost: number; nShared: number } {
  const raw: IExamTarget<T>[] = [];
  const counted: string[] = [];
  let lost = 0;
  let nShared = 0;
  for (const p of people) {
    const t = find(p.name);
    const sh = t ? undefined : shared(p.name);
    const ts = sh ? sh.emails.map(byMail).filter((x): x is T => !!x) : [];
    const gone = sh ? sh.missing.length + sh.emails.length - ts.length : 0;
    if (ts.length) {
      nShared++;
      if (counted.indexOf(p.name) < 0) {
        counted.push(p.name);
        lost += gone;
      }
      ts.forEach((x) => raw.push({ p, t: x, shared: { sent: ts.length, missing: gone } }));
    } else raw.push({ p, t });
  }
  return { targets: mergeExamTargets(raw), lost, nShared };
}

/**
 * 채널 '지금 바로 올리기'가 채널 권한 창에서 멈췄을 때 시험 감독 화면에 보일 글(R6U-6).
 * 개인 채팅도 함께 멈췄으니 '다른 기능은 그대로'(로그인 쪽 글)는 빼고, 채널 없이 개인 채팅만 보내는 길을 알린다
 */
export function examChannelStopText(why: string, personalOn: boolean): string {
  const base = String(why || '')
    .replace(/\s*다른 기능은 그대로 쓸 수 있습니다\./g, '')
    .trim();
  return personalOn
    ? `${base} 개인 채팅도 아직 보내거나 예약하지 않았습니다. 채널 없이 개인 채팅만 보내려면 '채널에 감독배정표 올리기'를 '올리지 않기'로 바꾼 뒤 다시 보내 주세요.`
    : `${base} 아직 아무것도 올리지 않았습니다.`;
}
