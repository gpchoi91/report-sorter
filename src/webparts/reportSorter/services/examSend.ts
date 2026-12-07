import { Graph, IDriveItem } from './graph';
import { IAppConfig } from './config';
import { DutyReminders, IRemindFields } from './dutyRemind';
import { IBannerImage, IChannelRef, PostResult, postToChannel } from './enrollment';
import { attachmentId } from './teachers';
import { isExamTitle } from './examProctor';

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
}

/**
 * 시험 감독 예약 알림. 수업 변경 당일 알림과 같은 목록·평일 07:30 흐름을 쓴다.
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
    const r = await this.graph.call<{
      value: { id: string; fields: { Title?: string; NotifyDate?: string; NotifyTime?: string; ToEmail?: string; Sent?: boolean; Message?: string } }[];
    }>(
      'GET',
      `/sites/${siteId}/lists/${listId}/items?$expand=fields($select=Title,NotifyDate,NotifyTime,ToEmail,Sent,Message)&$filter=fields/NotifyDate eq '${date}'&$top=999`,
      undefined,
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
        time: it.fields.NotifyTime || undefined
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
    if (!Object.keys(more).length) return this.list.add(f);
    const { siteId, listId } = await this.list.list();
    await this.graph.addListItem(siteId, listId, { ...(f as unknown as Record<string, unknown>), ...more });
  }

  /** 예전 목록에 '알림 시간'(NotifyTime)·'게시 본문'(Body) 열이 없으면 더한다 */
  public async ensureTimeColumn(): Promise<void> {
    const { siteId, listId } = await this.list.list();
    const cols = await this.graph.call<{ value: { name: string }[] }>('GET', `/sites/${siteId}/lists/${listId}/columns?$select=name`);
    const has = (n: string): boolean => cols.value.some((c) => c.name === n);
    if (!has('NotifyTime'))
      await this.graph.call('POST', `/sites/${siteId}/lists/${listId}/columns`, { name: 'NotifyTime', displayName: '알림 시간', text: { maxLength: 5 } });
    if (!has('Body'))
      await this.graph.call('POST', `/sites/${siteId}/lists/${listId}/columns`, {
        name: 'Body',
        displayName: '게시 본문(JSON)',
        text: { allowMultipleLines: true, textType: 'plain', linesForEditing: 6 }
      });
  }

  public remove(id: string): Promise<void> {
    return this.list.remove(id);
  }

  /** 채널 파일 폴더의 '감독배정표' 폴더에 올린다(같은 이름이면 바꿔 씀) */
  public async uploadToChannel(ch: IChannelRef, fileName: string, data: ArrayBuffer): Promise<IExamFile> {
    const folder = await this.graph.call<{ id: string; parentReference: { driveId: string } }>(
      'GET',
      `/teams/${ch.teamId}/channels/${encodeURIComponent(ch.channelId)}/filesFolder`
    );
    const driveId = folder.parentReference.driveId;
    const item = await this.graph.uploadAt(driveId, folder.id, `${EXAM_FOLDER}/${fileName}`, data);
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
    try {
      await this.graph.sp(siteUrl, 'DELETE', `${item}/roleassignments/getbyprincipalid(${group.Id})`);
    } catch (e) {
      if ((e as { status?: number }).status !== 404) throw e;
    }
    await this.graph.sp(siteUrl, 'POST', `${item}/roleassignments/addroleassignment(principalid=${group.Id},roledefid=${reader.Id})`);
  }

  /** 지금 채널에 올리기: 알림(배너 제목·배경 이미지) + 감독배정표 파일 카드 */
  public postNow(ch: IChannelRef, html: string, file: IExamFile, opts: { title?: string; image?: IBannerImage }): Promise<PostResult> {
    const id = attachmentId(file.eTag);
    return postToChannel(this.graph, ch, html, { ...opts, files: id ? [{ id, url: file.webUrl, name: file.name }] : [] });
  }
}
