import { Graph, IDriveItem, getAllPages, isStatus } from './graph';
import { IAppConfig } from './config';
import { DutyReminders, IRemindFields, ensureRemindColumns, stuckItem } from './dutyRemind';
import { isoDate } from './dates';
import { IBannerImage, IChannelRef, PostResult, postToChannel } from './enrollment';
import { attachmentId } from './teachers';
import { IExamPerson, isExamTitle } from './examProctor';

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
}

/**
 * 시험 감독 예약 알림. 다른 예약 알림과 같은 '예약 알림' 목록·흐름(매일 10분마다)을 쓴다.
 * 개인: 제목 '감독|시험 날|이메일', 받는 사람 = 이메일
 * 채널: 제목 '감독채널|시험 날', 받는 사람 = 'channel|팀 id|채널 id'(흐름의 채널 단계가 받는다)
 */
export class ExamSender {
  private list: DutyReminders;

  constructor(private graph: Graph, cfg: IAppConfig) {
    this.list = new DutyReminders(graph, cfg);
  }

  /** 이 알림 날에 걸린 시험 감독 줄 */
  public async itemsOn(date: string): Promise<IExamItem[]> {
    const { siteId, listId } = await this.list.list();
    const r = await getAllPages<{
      id: string;
      fields: { Title?: string; NotifyDate?: string; NotifyTime?: string; ToEmail?: string; Sent?: boolean; Message?: string; SendError?: string; Tries?: number };
    }>(
      this.graph,
      `/sites/${siteId}/lists/${listId}/items?$expand=fields($select=Title,NotifyDate,NotifyTime,ToEmail,Sent,Message,SendError,Tries)&$filter=fields/NotifyDate eq '${date}'&$top=999`,
      { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' }
    );
    return r.value
      .filter((it) => isExamTitle(it.fields.Title))
      .map((it) => ({
        id: it.id,
        title: it.fields.Title || '',
        notifyDate: it.fields.NotifyDate || '',
        to: it.fields.ToEmail || '',
        sent: !!it.fields.Sent,
        channel: (it.fields.Title || '').indexOf('감독채널|') === 0,
        message: it.fields.Message || '',
        time: it.fields.NotifyTime || undefined,
        failed: (it.fields.SendError || '').trim() || undefined,
        tries: Number(it.fields.Tries) || undefined
      }));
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

  public remove(id: string): Promise<void> {
    return this.list.remove(id);
  }

  /**
   * '지금 바로 보내기'로 방금 보낸 분의, 흐름이 3번 실패해 멈춘 옛 예약을 '보냄'으로 바꾼다(R11C-6).
   * 보낸 시각(SentAt)에 지금을 적고 실패 표시·횟수를 지운다. SentAt 열이 없는 목록(400)이면 실패 표시·횟수만 지운다(보낸 시각 기록 없음으로 보임)
   */
  public async markSentNow(id: string, now: Date = new Date()): Promise<void> {
    const { siteId, listId } = await this.list.list();
    const url = `/sites/${siteId}/lists/${listId}/items/${id}/fields`;
    const p = (n: number): string => (n < 10 ? `0${n}` : String(n));
    const at = `${isoDate(now)} ${p(now.getHours())}:${p(now.getMinutes())}`;
    try {
      await this.graph.call('PATCH', url, { SentAt: at, SendError: '', Tries: 0 });
    } catch (e) {
      if (!isStatus(e, 400)) throw e;
      await this.graph.call('PATCH', url, { SendError: '', Tries: 0 });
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
