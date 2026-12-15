import * as React from 'react';
import { Checkbox, DefaultButton, MessageBar, MessageBarType, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppConfig } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { isoDate } from '../services/dates';
import { audit } from '../services/audit';
import {
  IRemindLogRow,
  LOG_TABS,
  LogTab,
  REMIND_KIND_LABEL,
  RemindLogStore,
  canResend,
  filterLog,
  logCounts,
  logStatus,
  recipientLabel,
  resendFields,
  sentAtLabel,
  sortLog,
  statusText
} from '../services/remindLog';
import { useConfirm } from './Confirm';
import { safeChatHtml } from './safeHtml';

export interface IRemindLogProps {
  graph: Graph;
  config: IAppConfig;
  /** 무엇의 예약인지(확인 창·빈 목록 글): '감독 예약', '당일 알림' 등 */
  what: string;
  /** 이 화면이 볼 줄(자기 종류만) */
  match: (r: IRemindLogRow) => boolean;
  /** 머리(기본 '⏰ 예약 확인·보낸 기록') */
  title?: string;
  /** 날짜 칸 이름(기본 '알림 날') */
  dateLabel?: string;
  /** 고른 날짜를 밖에서 쥘 때(시험 감독: 시험 날을 고르면 따라감) */
  date?: string;
  setDate?: (d: string) => void;
  /** 밖에서 쥐지 않을 때 처음 날짜(기본 오늘) */
  initialDate?: string;
  /** 바뀌면 다시 읽음(새로 예약한 뒤 등) */
  refreshKey?: number;
  /** 거르는 기준(match)이 바뀌는 열쇠(지도 종류 등). 바뀌면 다시 읽음 */
  matchKey?: string;
  /** 받는 분 이름을 찾을 명단 */
  teachers?: { name: string; email: string }[];
  /** 고른 것 취소·다시 보내기를 쓸 수 있는지(담당자). 아니면 보기만 */
  canEdit?: boolean;
  /** 종류 칸을 보일지(관리 화면: 모든 예약) */
  showKind?: boolean;
  /** '이 날 예약 모두 취소'·'보낸 기록 모두 지우기' 단추(시험 감독) */
  bulk?: boolean;
  /** 사용 기록의 기능 이름 */
  feature: string;
  /** 시험용: 목록 읽기·쓰기와 지금 시각을 바꿔 넣음 */
  store?: Pick<RemindLogStore, 'rowsOn' | 'remove' | 'resend'>;
  now?: () => Date;
}

/**
 * 예약 확인·보낸 기록(10회차, 예약 알림 목록에 줄을 넣는 모든 화면이 함께 씀).
 * 고른 날짜의 줄을 전체 / 예약 중 / 보냄 / 못 보냄으로 걸러 보이고(칸마다 건수),
 * 받는 분·예약 시간·실제 보낸 시각·상태를 표로 보인다(좁은 화면은 줄마다 카드). 받는 분 이름·메일은 화면에만 보인다.
 */
export function RemindLog(p: IRemindLogProps): React.ReactElement {
  const { graph, config } = p;
  const now = p.now || ((): Date => new Date());
  const own = React.useMemo(() => p.store || new RemindLogStore(graph, config), [p.store, graph, config]);
  const [innerDate, setInnerDate] = React.useState(p.initialDate || isoDate(now()));
  const date = p.date !== undefined ? p.date : innerDate;
  const setDate = p.setDate || setInnerDate;
  const [rows, setRows] = React.useState<IRemindLogRow[] | string | undefined>();
  const [tab, setTab] = React.useState<LogTab>('all');
  const [picked, setPicked] = React.useState<string[]>([]);
  const [open, setOpen] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState(false);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [ask, askEl] = useConfirm();
  const matchRef = React.useRef(p.match);
  matchRef.current = p.match;

  const load = React.useCallback(() => {
    setRows(undefined);
    setPicked([]);
    if (!date) return setRows([]);
    let live = true;
    own
      .rowsOn(date)
      .then((list) => live && setRows(sortLog(list.filter((r) => matchRef.current(r)))))
      .catch((e) => live && setRows(friendlyError(e)));
    return () => {
      live = false;
    };
  }, [own, date, p.refreshKey, p.matchKey]);
  React.useEffect(load, [load]);

  const all = Array.isArray(rows) ? rows : [];
  const counts = logCounts(all);
  const shown = filterLog(all, tab);
  const today = isoDate(now());
  const failedIds = all.filter((r) => canResend(r, today)).map((r) => r.id);
  const openIds = all.filter((r) => !r.sent).map((r) => r.id);
  const sentIds = all.filter((r) => r.sent).map((r) => r.id);
  const shownIds = shown.map((r) => r.id);
  const pickedNow = picked.filter((id) => all.some((r) => r.id === id));
  const pickedSent = pickedNow.filter((id) => sentIds.indexOf(id) >= 0).length;
  const pickedOpen = pickedNow.length - pickedSent;
  const name = (r: IRemindLogRow): string => recipientLabel(r, p.teachers);

  /** 고른 것 취소(보내기 전)·지우기(보낸 기록) */
  const cancel = async (ids: string[]): Promise<void> => {
    if (!ids.length) return;
    const s = ids.filter((id) => sentIds.indexOf(id) >= 0).length;
    const o = ids.length - s;
    const ok = o
      ? await ask(
          `보내기 전 ${p.what} ${o}건을 취소합니다. 취소한 예약은 가지 않습니다.` +
            (s ? `\n• 보낸 기록 ${s}건은 목록에서 지웁니다(이미 간 채팅·채널 글은 Teams에 그대로 남습니다).` : ''),
          '예약 취소하기',
          { cancelText: '닫기' }
        )
      : await ask(`${p.what} 보낸 기록 ${s}건을 목록에서 지웁니다.\n• 이미 간 채팅·채널 글은 Teams에 그대로 남습니다.`, '지우기');
    if (!ok) return;
    setBusy(true);
    setMsg(undefined);
    let done = 0;
    try {
      for (const id of ids) {
        await own.remove(id);
        done++;
      }
      audit(p.feature, s && !o ? `${p.what} 보낸 기록 지우기` : `${p.what} 취소`, ids.length, date);
    } catch (e) {
      // 일부만 됐을 수 있다: 몇 건까지 됐는지 알리고 다시 읽는다(D-24)
      setMsg({ ok: false, text: `${ids.length}건 중 ${done}건만 ${o ? '취소' : '지우기'}하고 멈췄습니다(${friendlyError(e)}). 목록을 다시 읽었으니 남은 것을 다시 골라 주세요.` });
    } finally {
      setBusy(false);
      load();
    }
  };

  /** 못 보낸 분께 다시 보내기: 못 보냄 줄만 같은 줄을 다시 예약(지난 시각이면 가까운 다음 10분) */
  const resend = async (): Promise<void> => {
    const list = all.filter((r) => failedIds.indexOf(r.id) >= 0);
    if (!list.length) return;
    const at = now();
    const plans = list.map((r) => ({ r, x: resendFields(r, at) }));
    const moved = plans.filter((x) => x.x.moved);
    const pastDay = plans.filter((x) => x.r.notifyDate < isoDate(at)).length;
    const when = moved.length ? `${moved[0].x.date === isoDate(at) ? '오늘' : moved[0].x.date} ${moved[0].x.time}` : '';
    const ok = await ask(
      `못 보낸 ${p.what} ${list.length}건을 다시 예약합니다.` +
        (moved.length ? `\n• 예약 시각이 지난 ${moved.length}건은 가까운 다음 10분(${when})에 갑니다.` : '') +
        (pastDay ? `\n• 알림 날이 지난 ${pastDay}건은 오늘로 옮겨 가고 글은 그대로라 '오늘·내일' 같은 말이 맞지 않을 수 있습니다.` : '') +
        '\n• 같은 줄을 다시 예약하므로 두 번 걸리지 않고, 그 줄의 실패 표시는 지워집니다.' +
        '\n• 흐름이 왜 못 보냈는지(계정·채널 문제 등) 먼저 확인하지 않으면 다시 못 갈 수 있습니다.',
      '다시 보내기',
      { cancelText: '닫기' }
    );
    if (!ok) return;
    setBusy(true);
    setMsg(undefined);
    let done = 0;
    try {
      for (const x of plans) {
        await own.resend(x.r, at);
        done++;
      }
      audit(p.feature, `${p.what} 다시 보내기`, done, date);
      setMsg({ ok: true, text: `못 보낸 ${done}건을 다시 예약했습니다.${when ? ` ${when}에 갑니다.` : ''}` });
    } catch (e) {
      setMsg({ ok: false, text: `${list.length}건 중 ${done}건만 다시 예약하고 멈췄습니다(${friendlyError(e)}). 목록을 다시 읽었으니 남은 것을 확인해 주세요.` });
    } finally {
      setBusy(false);
      load();
    }
  };

  const tag = (r: IRemindLogRow): React.ReactElement => {
    const s = logStatus(r);
    const cls = s.state === 'failed' ? styles.roleFailed : s.state === 'sent' ? styles.roleHomeroom : '';
    const title =
      s.state === 'failed' || s.failures ? `흐름이 보내지 못했습니다(${r.failed || '실패'}). Power Automate 실행 기록에서 까닭을 볼 수 있습니다.` : undefined;
    return (
      <span className={`${styles.roleTag} ${cls}`} title={title}>
        {s.state === 'failed' ? '⚠ ' : ''}
        {statusText(s)}
      </span>
    );
  };

  return (
    <div className={styles.section}>
      {askEl}
      <h3 className={styles.h3}>{p.title || '⏰ 예약 확인·보낸 기록'}</h3>
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.warning} isMultiline onDismiss={() => setMsg(undefined)}>
          {msg.text}
        </MessageBar>
      )}
      <div className={styles.ccSummary} style={{ alignItems: 'flex-end' }}>
        <TextField label={p.dateLabel || '알림 날'} type="date" value={date} onChange={(_, v) => setDate(v || '')} styles={{ root: { width: 170 } }} />
        <DefaultButton text="🔄 새로 고침" onClick={load} />
        {p.canEdit && (
          <>
            <DefaultButton
              text={
                !pickedNow.length
                  ? '고른 것 취소'
                  : pickedSent && pickedOpen
                    ? `고른 ${pickedNow.length}건 취소·지우기`
                    : pickedSent
                      ? `고른 보낸 기록 ${pickedSent}건 지우기`
                      : `고른 ${pickedOpen}건 취소`
              }
              disabled={busy || !pickedNow.length}
              onClick={() => cancel(pickedNow)}
            />
            <DefaultButton
              text={`못 보낸 분께 다시 보내기${failedIds.length ? `(${failedIds.length})` : ''}`}
              disabled={busy || !failedIds.length}
              onClick={() => resend().catch(() => undefined)}
              title="못 보냄 줄만 다시 예약합니다(지난 시각이면 가까운 다음 10분)"
            />
            {p.bulk && <DefaultButton text="이 날 예약 모두 취소" disabled={busy || !openIds.length} onClick={() => cancel(openIds)} />}
            {p.bulk && (
              <DefaultButton text={`보낸 기록 모두 지우기${sentIds.length ? `(${sentIds.length})` : ''}`} disabled={busy || !sentIds.length} onClick={() => cancel(sentIds)} />
            )}
          </>
        )}
      </div>
      <div className={styles.segment} role="group" aria-label="상태로 걸러 보기" style={{ margin: '4px 0 8px' }}>
        {LOG_TABS.map((t) => (
          <button key={t.key} type="button" className={t.key === tab ? styles.segOn : ''} aria-pressed={t.key === tab} onClick={() => setTab(t.key)}>
            {t.text} {counts[t.key]}
          </button>
        ))}
      </div>
      {rows === undefined && <Spinner size={SpinnerSize.small} label="예약을 읽는 중..." />}
      {typeof rows === 'string' && <MessageBar messageBarType={MessageBarType.warning}>예약을 읽지 못했습니다: {rows}</MessageBar>}
      {Array.isArray(rows) && !shown.length && (
        <p className={styles.muted}>{all.length ? '이 칸에 해당하는 줄이 없습니다.' : `이 날 걸어 둔 ${p.what}이(가) 없습니다.`}</p>
      )}
      {shown.length > 0 && (
        <div className={styles.tableWrap}>
          <table className={`${styles.table} ${styles.logTable}${p.canEdit ? ` ${styles.logEdit}` : ''}`}>
            <thead>
              <tr>
                {p.canEdit && (
                  <th style={{ width: 32 }}>
                    <Checkbox
                      ariaLabel="보이는 줄 모두 고르기"
                      checked={shownIds.length > 0 && shownIds.every((id) => pickedNow.indexOf(id) >= 0)}
                      onChange={(_, c) => setPicked((v) => (c ? v.filter((id) => shownIds.indexOf(id) < 0).concat(shownIds) : v.filter((id) => shownIds.indexOf(id) < 0)))}
                    />
                  </th>
                )}
                <th>받는 분</th>
                {p.showKind && <th>종류</th>}
                <th>예약 시간</th>
                <th>실제 보낸 시각</th>
                <th>상태</th>
                <th>내용</th>
              </tr>
            </thead>
            <tbody>
              {shown.map((r) => (
                <React.Fragment key={r.id}>
                  <tr>
                    {p.canEdit && (
                      <td className={styles.logPick}>
                        <Checkbox
                          ariaLabel={`${name(r)} 고르기`}
                          checked={pickedNow.indexOf(r.id) >= 0}
                          onChange={(_, c) => setPicked((v) => (c ? v.filter((y) => y !== r.id).concat(r.id) : v.filter((y) => y !== r.id)))}
                        />
                      </td>
                    )}
                    <td data-label="받는 분" className={styles.logWho}>
                      {name(r)}
                    </td>
                    {p.showKind && <td data-label="종류">{REMIND_KIND_LABEL[r.kind]}</td>}
                    <td data-label="예약 시간">{r.time}</td>
                    <td data-label="실제 보낸 시각">{sentAtLabel(r)}</td>
                    <td data-label="상태">{tag(r)}</td>
                    <td data-label="내용">
                      <button type="button" className={styles.dutyBtn} onClick={() => setOpen(open === r.id ? undefined : r.id)}>
                        {open === r.id ? '접기' : '메시지 보기'}
                      </button>
                    </td>
                  </tr>
                  {open === r.id && (
                    <tr className={styles.logMsgRow}>
                      <td colSpan={(p.canEdit ? 1 : 0) + (p.showKind ? 6 : 5)}>
                        <div className={styles.chatBubble}>
                          <div dangerouslySetInnerHTML={{ __html: safeChatHtml(r.message) }} />
                        </div>
                      </td>
                    </tr>
                  )}
                </React.Fragment>
              ))}
            </tbody>
          </table>
        </div>
      )}
      <p className={styles.muted} style={{ marginTop: 6 }}>
        &apos;실제 보낸 시각&apos;은 흐름이 보낸 시각을 적어 둔 줄만 보입니다(비면 —). 못 보냄은 흐름이 3번 실패해 멈춘 줄입니다.
      </p>
    </div>
  );
}
