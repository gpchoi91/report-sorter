import { Graph, IDriveItem } from './graph';
import { IChatImage, hostedContents, imageTags } from './chatImage';
import { IAppConfig } from './config';
import { DutyReminders, IRemindFields } from './dutyRemind';
import { CHANNEL_SCOPES, IChannelRef } from './enrollment';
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
  public async orgLink(file: IExamFile, type: 'view' | 'edit'): Promise<string> {
    const r = await this.graph.call<{ link: { webUrl: string } }>('POST', `/drives/${file.driveId}/items/${file.id}/createLink`, { type, scope: 'organization' });
    return r.link.webUrl;
  }

  /** 지금 채널에 올리기(파일을 진짜 첨부로) */
  public async postNow(ch: IChannelRef, html: string, file: IExamFile, images: IChatImage[] = []): Promise<void> {
    const id = attachmentId(file.eTag);
    const content = html + imageTags(images);
    const pics = images.length ? { hostedContents: hostedContents(images) } : {};
    const body = id
      ? {
          body: { contentType: 'html', content: `${content}<attachment id="${id}"></attachment>` },
          attachments: [{ id, contentType: 'reference', contentUrl: file.webUrl, name: file.name }],
          ...pics
        }
      : { body: { contentType: 'html', content }, ...pics };
    await this.graph.call('POST', `/teams/${ch.teamId}/channels/${encodeURIComponent(ch.channelId)}/messages`, body, undefined, CHANNEL_SCOPES);
  }
}
