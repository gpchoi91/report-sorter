import * as React from 'react';
import { Checkbox, DefaultButton, MessageBar, MessageBarType, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { IAppConfig, IAppData } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { refreshDigests } from '../services/todayDigest';
import { INotRemoved, IQueued, RemindQueue, notRemovedGroups, shortCause, unreadCauseText } from '../services/remindQueue';
import { isKept } from '../services/dutyRemind';
import { isoDate } from '../services/dates';
import { dayLabel } from '../services/duty';
import { audit } from '../services/audit';
import { useConfirm } from './Confirm';
import { allNames } from '../services/classify';
import { ExternalFluentLink } from './ExternalLink';

/** 수업 변경 안내 › 예약된 당일 알림: 아직 안 간 알림을 보고 지운다(잘못 보낸 안내·시험용 알림 정리) */
export function RemindQueueView(props: {
  graph: Graph;
  config: IAppConfig;
  /** 지운 뒤 '오늘 한눈에' 아침 채팅을 다시 맞출 때 */
  data?: IAppData;
  link?: string;
  refreshKey?: number;
}): React.ReactElement {
  const { graph, config } = props;
  const store = React.useMemo(() => new RemindQueue(graph, config), [graph, config]);
  const [items, setItems] = React.useState<IQueued[]>();
  const [url, setUrl] = React.useState<string>();
  const [err, setErr] = React.useState<string>();
  const [busy, setBusy] = React.useState<string>();
  const [picked, setPicked] = React.useState<string[]>([]);
  const [done, setDone] = React.useState<{ ok: boolean; text: string }>();
  const [open, setOpen] = React.useState(false);
  /** 날짜로 거르지 못해 목록 전체를 읽음(목록이 커지면 느려짐, D-37) */
  const [readAll, setReadAll] = React.useState(false);
  const [ask, confirmEl] = useConfirm();

  /** 고른 알림을 지우는 중(목록 읽기는 막지 않음) */
  const [removing, setRemoving] = React.useState(false);
  useLeaveGuard(removing);

  const load = React.useCallback(() => {
    setErr(undefined);
    setBusy('예약된 알림을 읽는 중...');
    // 지난 2주 안에 날짜가 지났는데 아직 안 간 알림도 함께 보여 준다
    Promise.all([store.pending(isoDate(), 14), store.webUrl()])
      .then(([list, u]) => {
        setReadAll(store.readAll);
        setItems(list);
        setUrl(u);
        setPicked((p) => p.filter((id) => list.some((x) => x.id === id)));
      })
      .catch((e) => setErr(friendlyError(e)))
      .finally(() => setBusy(undefined));
  }, [store]);
  React.useEffect(load, [load, props.refreshKey]);

  const remove = async (): Promise<void> => {
    if (!items) return;
    const targets = items.filter((x) => picked.indexOf(x.id) >= 0);
    const people = targets.map((x) => x.name).filter((v, i, a) => a.indexOf(v) === i);
    const ok = await ask(
      `예약된 당일 알림 ${targets.length}건을 지웁니다. 지운 알림은 아침에 가지 않습니다.\n• 받는 선생님: ${allNames(people, '명')}`,
      '지우기'
    );
    if (!ok) return;
    setDone(undefined);
    setRemoving(true);
    let n = 0;
    /** 그사이 자동 보내기가 보내 지우지 않은 알림(보낸 기록으로 남김, R13C-1) */
    let sentBefore = 0;
    /** 지우지 못한 알림(까닭별, R15U-4·R15U-5) */
    const failed: INotRemoved[] = [];
    for (const t of targets) {
      setBusy(`지우는 중... (${n + sentBefore + failed.length + 1}/${targets.length})`);
      try {
        // 412면 다시 읽어 보냈는지·아직 안 갔는지(실패 횟수만 올라감) 가린다. 안 갔으면 새 판으로 다시 지운다(R13C-1)
        // 읽을 때의 내용도 넘겨, 그사이 다른 화면이 새로 고친 알림(다시 보내기 포함, R15C-5)은 지우지 않는다(R14C-2)
        const r = await store.remove(t.id, t.etag, { to: t.email, notifyDate: t.date, message: t.message, failed: t.failed, tries: t.tries });
        if (r === 'removed') n++;
        else if (r === 'sent') sentBefore++;
        else if (isKept(r)) failed.push({ who: t.name, why: r });
      } catch (e) {
        // 예외는 지웠는지 알 수 없다(결과를 모르고 다시 읽기도 실패 등): '아직 갈 수 있음'으로 단정하지 않는다(R15U-4)
        failed.push({ who: t.name, why: 'unread', err: shortCause(e) });
      }
    }
    setRemoving(false);
    // 오늘 한눈에 아침 채팅을 신청한 분은 지운 알림이 빠지도록 다시 맞춘다
    if (props.data && n) {
      const emails = targets.map((x) => x.email).filter((v, i, a) => v && a.indexOf(v) === i);
      const days = targets.map((x) => x.date).filter((v, i, a) => v >= isoDate() && a.indexOf(v) === i);
      if (emails.length && days.length)
        refreshDigests({ graph, config, data: props.data, link: props.link }, { emails, dates: days }).catch(() => undefined);
    }
    audit('classChange', '당일 알림 지움', n, people.slice(0, 5).join(', '));
    setPicked([]);
    const sentNote = sentBefore ? ` ${sentBefore}건은 그사이 자동 보내기가 이미 보내 지우지 않았습니다.` : '';
    const g = notRemovedGroups(failed);
    setDone({
      ok: !failed.length && !sentBefore,
      text:
        `${n}건을 지웠습니다.${sentNote}` +
        (g.kept ? ` 지우지 못한 알림 ${g.kept}건(아직 갈 수 있음): ${g.keptNames}.` : '') +
        (g.unread ? ` 지웠는지 확인하지 못한 알림 ${g.unread}건${unreadCauseText(g.unreadCause)}: ${g.unreadNames}.` : '') +
        (failed.length ? ' 목록을 다시 읽었으니 남아 있으면 다시 골라 지워 주세요.' : '')
    });
    load();
  };

  const count = items ? items.length : 0;
  const missed = items ? items.filter((x) => x.missed).length : 0;
  const stuck = items ? items.filter((x) => x.failed && !x.missed).length : 0;
  const dates = items ? items.map((x) => x.date).filter((v, i, a) => a.indexOf(v) === i) : [];

  return (
    <details className={styles.section} open={open} onToggle={(e) => setOpen((e.target as HTMLDetailsElement).open)}>
      <summary>
        <b>📬 예약된 당일 알림</b>{' '}
        <span className={styles.muted}>{items ? `아직 안 간 알림 ${count - missed}건` : busy ? '읽는 중…' : ''}</span>
        {missed > 0 && <span className={`${styles.roleTag} ${styles.roleFailed}`}>지난 날 안 간 알림 {missed}건</span>}
        {stuck > 0 && <span className={`${styles.roleTag} ${styles.roleFailed}`}>자동 보내기가 보내지 못한 알림 {stuck}건</span>}
      </summary>
      <p className={styles.muted} style={{ margin: '8px 0' }}>
        수업 변경 안내를 보낼 때 예약한 당일 아침 알림입니다(오늘부터, 지난 2주 안에 가지 못한 알림 포함). 잘못 보냈거나 시험으로 보낸 안내는 여기서 지우면 아침에 가지 않습니다. 날짜마다 갔는지(보냄·못 보냄)와 실제 보낸 시각, 못 보낸 분께 다시 보내기는 아래 &apos;예약 확인·보낸 기록&apos;에서 봅니다. 당번 알림은 지도 당번 화면에서 다룹니다.
      </p>
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          알림 목록을 읽지 못했습니다: {err}
        </MessageBar>
      )}
      {readAll && !err && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline>
          예약 알림 목록을 날짜로 거르지 못해 전체를 읽었습니다. 목록이 커지면 느려지니, 사이트 관리자께 &apos;예약 알림&apos; 목록 설정 › 인덱싱된 열에 &apos;알림 날&apos;(NotifyDate)을 더해 달라고 해 주세요.
        </MessageBar>
      )}
      {done && (
        <MessageBar messageBarType={done.ok ? MessageBarType.success : MessageBarType.warning} isMultiline onDismiss={() => setDone(undefined)}>
          {done.text}
        </MessageBar>
      )}
      {busy && <Spinner size={SpinnerSize.small} label={busy} />}
      {items && !items.length && !busy && <p className={styles.muted}>예약된 알림이 없습니다.</p>}
      {items && items.length > 0 && (
        <>
          <div className={styles.row} style={{ alignItems: 'center', margin: '6px 0' }}>
            <DefaultButton text={picked.length === count ? '모두 풀기' : '모두 고르기'} disabled={!!busy} onClick={() => setPicked(picked.length === count ? [] : items.map((x) => x.id))} />
            {dates.map((d) => (
              <DefaultButton
                key={d}
                text={`${dayLabel(d)} 것만`}
                disabled={!!busy}
                onClick={() => setPicked(items.filter((x) => x.date === d).map((x) => x.id))}
              />
            ))}
            <DefaultButton
              text={`고른 ${picked.length}건 지우기`}
              iconProps={{ iconName: 'Delete' }}
              disabled={!!busy || !picked.length}
              onClick={() => remove().catch((e) => setErr(friendlyError(e)))}
              styles={{ root: { borderColor: 'var(--rs-bad)' }, label: { color: 'var(--rs-bad)' } }}
            />
          </div>
          <div className={styles.tableWrap}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th />
                  <th>알림 날짜</th>
                  <th>받는 선생님</th>
                  <th>바뀐 수업</th>
                  <th>보낸 사람</th>
                </tr>
              </thead>
              <tbody>
                {items.map((x) => (
                  <tr key={x.id}>
                    <td>
                      <Checkbox
                        ariaLabel={`${x.name} ${x.date}`}
                        checked={picked.indexOf(x.id) >= 0}
                        disabled={!!busy}
                        onChange={(_, v) => setPicked(v ? [...picked, x.id] : picked.filter((id) => id !== x.id))}
                      />
                    </td>
                    <td style={{ whiteSpace: 'nowrap' }}>{dayLabel(x.date)}</td>
                    <td title={x.email}>
                      <div style={{ whiteSpace: 'nowrap' }}>{x.name}</div>
                      {x.missed && (
                        <span className={`${styles.roleTag} ${styles.roleFailed}`} title="날짜가 지났는데 보내지 않은 알림입니다. 필요 없으면 지워 주세요.">
                          ⚠ 지난 날 안 감
                        </span>
                      )}
                      {!x.missed && x.failed && (
                        <>
                          <span className={`${styles.roleTag} ${styles.roleFailed}`}>
                            {x.gaveUp ? `⚠ 못 보냄(${x.tries || 3}번 실패)` : `⚠ 다시 시도 중(${x.tries || 1}/3)`}
                          </span>
                          <div className={styles.muted}>
                            {/[가-힣]/.test(x.failed) ? `자동 보내기가 못 보낸 까닭: ${x.failed}` : '자동 보내기가 보내지 못했습니다. 관리자에게 알려 주세요.'}
                          </div>
                        </>
                      )}
                      {x.dup && (
                        <span className={`${styles.roleTag} ${styles.roleFailed}`} title="같은 선생님·같은 날 알림이 또 있습니다. 하나를 지우지 않으면 두 번 갑니다.">
                          ⚠ 같은 알림 또 있음
                        </span>
                      )}
                    </td>
                    <td style={{ fontSize: 12.5 }}>{x.lines.join(' / ')}</td>
                    <td style={{ whiteSpace: 'nowrap' }}>{x.sender}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </>
      )}
      <div className={styles.row} style={{ marginTop: 8, alignItems: 'center' }}>
        <DefaultButton text="새로 읽기" iconProps={{ iconName: 'Refresh' }} disabled={!!busy} onClick={load} />
        {url && (
          <ExternalFluentLink href={url}>
            SharePoint 목록 열기
          </ExternalFluentLink>
        )}
      </div>
      {confirmEl}
    </details>
  );
}
