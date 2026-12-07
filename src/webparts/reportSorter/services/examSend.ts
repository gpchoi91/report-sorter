import { Graph, IDriveItem } from './graph';
import { IAppConfig } from './config';
import { DutyReminders, IRemindFields } from './dutyRemind';
import { CHANNEL_SCOPES, IChannelRef } from './enrollment';
import { attachmentId } from './teachers';
import { isExamTitle } from './examProctor';

/** 감독배정표를 올릴 채널 파일 폴더 안 하위 폴더 */
export const EXAM_FOLDER = '감독배정표';

export interface IExamItem {
  id: string;
  title: string;
  notifyDate: string;
  to: string;
  sent: boolean;
  channel: boolean;
  message: string;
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
    const r = await this.graph.call<{ value: { id: string; fields: { Title?: string; NotifyDate?: string; ToEmail?: string; Sent?: boolean; Message?: string } }[] }>(
      'GET',
      `/sites/${siteId}/lists/${listId}/items?$expand=fields($select=Title,NotifyDate,ToEmail,Sent,Message)&$filter=fields/NotifyDate eq '${date}'&$top=999`,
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
        message: it.fields.Message || ''
      }));
  }

  public add(f: IRemindFields): Promise<void> {
    return this.list.add(f);
  }

  public remove(id: string): Promise<void> {
    return this.list.remove(id);
  }

  /** 채널 파일 폴더의 '감독배정표' 폴더에 올린다(같은 이름이면 바꿔 씀) */
  public async uploadToChannel(ch: IChannelRef, fileName: string, data: ArrayBuffer): Promise<IDriveItem & { eTag?: string }> {
    const folder = await this.graph.call<{ id: string; parentReference: { driveId: string } }>(
      'GET',
      `/teams/${ch.teamId}/channels/${encodeURIComponent(ch.channelId)}/filesFolder`
    );
    return this.graph.uploadAt(folder.parentReference.driveId, folder.id, `${EXAM_FOLDER}/${fileName}`, data);
  }

  /** 지금 채널에 올리기(파일을 진짜 첨부로) */
  public async postNow(ch: IChannelRef, html: string, file: IDriveItem & { eTag?: string }): Promise<void> {
    const id = attachmentId(file.eTag);
    const body = id
      ? {
          body: { contentType: 'html', content: `${html}<attachment id="${id}"></attachment>` },
          attachments: [{ id, contentType: 'reference', contentUrl: file.webUrl, name: file.name }]
        }
      : { body: { contentType: 'html', content: html } };
    await this.graph.call('POST', `/teams/${ch.teamId}/channels/${encodeURIComponent(ch.channelId)}/messages`, body, undefined, CHANNEL_SCOPES);
  }
}
