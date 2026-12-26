import { Graph, getAllPages, isStatus } from './graph';
import { IAppConfig } from './config';
import { openRemindList } from './remindList';
import { parseTrainRemind, remindTitle } from './training';

/**
 * 연수증 예약 독촉. '예약 알림' 목록에 Title '연수|연수번호|이메일'로 적어 두면
 * Power Automate 흐름 '예약 알림 보내기'가 그날 아침 1:1 채팅으로 보낸다.
 * 선생님이 연수증을 내면 그분 줄을 지우고, 연수를 고치거나 지우면 다시 건다.
 */
export interface ITrainRemindItem {
  id: string;
  trainingId: string;
  email: string;
  notifyDate: string;
  sent: boolean;
}

export class TrainingReminders {
  private ref: Promise<{ siteId: string; listId: string }> | undefined;

  constructor(
    private graph: Graph,
    private cfg: IAppConfig
  ) {}

  private list(): Promise<{ siteId: string; listId: string }> {
    if (!this.ref) {
      const p = (async () => {
        const siteId = await this.graph.getSiteId(this.cfg.siteUrl);
        const l = await openRemindList(this.graph, siteId, this.cfg);
        return { siteId, listId: l.id };
      })();
      this.ref = p;
      p.catch(() => {
        if (this.ref === p) this.ref = undefined;
      });
    }
    return this.ref;
  }

  /** 이 날들에 걸린 이 연수의 독촉(email을 주면 그분 것만) */
  public async itemsOn(trainingId: string, dates: string[], email?: string): Promise<ITrainRemindItem[]> {
    if (!dates.length) return [];
    const { siteId, listId } = await this.list();
    const out: ITrainRemindItem[] = [];
    for (const d of dates) {
      const page = await getAllPages<{ id: string; fields: { Title?: string; NotifyDate?: string; Sent?: boolean } }>(
        this.graph,
        `/sites/${siteId}/lists/${listId}/items?$expand=fields($select=Title,NotifyDate,Sent)&$filter=fields/NotifyDate eq '${d}'&$top=999`,
        { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' }
      );
      for (const it of page.value) {
        const k = parseTrainRemind(it.fields.Title);
        if (!k || k.id !== trainingId) continue;
        if (email && k.email !== email.trim().toLowerCase()) continue;
        out.push({ id: it.id, trainingId: k.id, email: k.email, notifyDate: (it.fields.NotifyDate || '').slice(0, 10), sent: !!it.fields.Sent });
      }
    }
    return out;
  }

  public async add(o: { trainingId: string; email: string; date: string; html: string; sender: string; name: string }): Promise<void> {
    const { siteId, listId } = await this.list();
    await this.graph.addListItem(siteId, listId, {
      Title: remindTitle(o.trainingId, o.email),
      NotifyDate: o.date,
      ToEmail: o.email,
      Message: o.html,
      Sent: false,
      Sender: o.sender
    });
  }

  /** 아직 보내지 않은 독촉 지우기. 지운 수. 끝까지 지워 본 뒤 못 지운 줄이 하나라도 있으면 오류를 낸다(부른 화면이 독촉이 갈 수 있다고 알리게, R3G-2) */
  public async clear(trainingId: string, dates: string[], email?: string): Promise<number> {
    if (!dates.length) return 0;
    const items = (await this.itemsOn(trainingId, dates, email)).filter((x) => !x.sent);
    const { siteId, listId } = await this.list();
    let n = 0;
    let bad: unknown;
    for (const it of items) {
      try {
        await this.graph.call('DELETE', `/sites/${siteId}/lists/${listId}/items/${it.id}`);
        n++;
      } catch (e) {
        // 그사이 흐름이 보냈거나 다른 화면에서 지움 → 지운 것으로 친다
        if (isStatus(e, 404)) n++;
        else bad = bad || e;
      }
    }
    if (bad) throw bad;
    return n;
  }
}
