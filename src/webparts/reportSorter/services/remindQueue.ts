import { DEFAULT_CONFIG, IAppConfig } from './config';
import { Graph } from './graph';
import { REMIND_LIST } from './classChange';
import { htmlToText, noticeLines } from './today';

/** '수업변경 알림' 목록에 걸려 있는(아직 안 간) 수업 변경 당일 알림. 당번 알림은 지도 당번 화면에서 다룬다 */

export interface IQueued {
  id: string;
  date: string;
  email: string;
  name: string;
  sender: string;
  lines: string[];
}

interface IRaw {
  id: string;
  fields: { Title?: string; NotifyDate?: string; ToEmail?: string; Message?: string; Sent?: boolean; Sender?: string };
}

/** 목록 줄 → 알림(당번 알림·이미 보낸 것은 뺌). 받는 사람 이름은 Title '김철수 2026-12-07'에서 */
export function toQueued(items: IRaw[]): IQueued[] {
  return items
    .filter((x) => !x.fields.Sent && (x.fields.Title || '').indexOf('당번') !== 0 && (x.fields.Title || '').indexOf('한눈에|') !== 0 && (x.fields.Title || '').indexOf('감독') !== 0)
    .map((x) => {
      const date = x.fields.NotifyDate || '';
      const title = (x.fields.Title || '').trim();
      const name = date && title.slice(-date.length) === date ? title.slice(0, -date.length).trim() : title;
      return {
        id: x.id,
        date,
        email: x.fields.ToEmail || '',
        name: name || x.fields.ToEmail || '',
        sender: x.fields.Sender || '',
        lines: noticeLines(htmlToText(x.fields.Message || ''))
      };
    })
    .sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : a.name < b.name ? -1 : a.name > b.name ? 1 : 0));
}

export class RemindQueue {
  private ref: { siteId: string; listId: string; webUrl: string } | undefined;

  constructor(private graph: Graph, private cfg: IAppConfig) {}

  /** 목록이 없으면 undefined */
  private async list(): Promise<{ siteId: string; listId: string; webUrl: string } | undefined> {
    if (this.ref) return this.ref;
    const siteId = await this.graph.getSiteId(this.cfg.siteUrl);
    const l = await this.graph.getList(siteId, this.cfg.remindListName || DEFAULT_CONFIG.remindListName || REMIND_LIST);
    if (!l) return undefined;
    this.ref = { siteId, listId: l.id, webUrl: l.webUrl };
    return this.ref;
  }

  public async webUrl(): Promise<string | undefined> {
    const l = await this.list();
    return l && l.webUrl;
  }

  private async all(first: string): Promise<IRaw[]> {
    const out: IRaw[] = [];
    let url: string | undefined = first;
    while (url) {
      const r: { value: IRaw[]; '@odata.nextLink'?: string } = await this.graph.call('GET', url, undefined, {
        Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly'
      });
      out.push(...r.value);
      url = r['@odata.nextLink'];
    }
    return out;
  }

  /** from 날짜(포함)부터 아직 안 간 수업 변경 알림 */
  public async pending(from: string): Promise<IQueued[]> {
    const l = await this.list();
    if (!l) return [];
    const base = `/sites/${l.siteId}/lists/${l.listId}/items?$expand=fields($select=Title,NotifyDate,ToEmail,Message,Sent,Sender)&$top=500`;
    let raw: IRaw[];
    try {
      raw = await this.all(`${base}&$filter=fields/NotifyDate ge '${from}'`);
    } catch {
      // 비교 거르기가 안 되는 목록이면 모두 읽어 앱에서 거른다(목록은 작다)
      raw = await this.all(base);
    }
    return toQueued(raw.filter((x) => (x.fields.NotifyDate || '') >= from));
  }

  public async remove(id: string): Promise<void> {
    const l = await this.list();
    if (!l) return;
    await this.graph.call('DELETE', `/sites/${l.siteId}/lists/${l.listId}/items/${id}`);
  }
}
