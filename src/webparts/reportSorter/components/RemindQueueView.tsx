import * as React from 'react';
import { Checkbox, DefaultButton, Link, MessageBar, MessageBarType, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppConfig } from '../services/config';
import { Graph } from '../services/graph';
import { IQueued, RemindQueue } from '../services/remindQueue';
import { isoDate } from '../services/dates';
import { dayLabel } from '../services/duty';
import { audit } from '../services/audit';
import { useConfirm } from './Confirm';

/** 수업 변경 안내 › 예약된 당일 알림: 아직 안 간 알림을 보고 지운다(잘못 보낸 안내·시험용 알림 정리) */
export function RemindQueueView(props: { graph: Graph; config: IAppConfig; refreshKey?: number }): React.ReactElement {
  const { graph, config } = props;
  const store = React.useMemo(() => new RemindQueue(graph, config), [graph, config]);
  const [items, setItems] = React.useState<IQueued[]>();
  const [url, setUrl] = React.useState<string>();
  const [err, setErr] = React.useState<string>();
  const [busy, setBusy] = React.useState<string>();
  const [picked, setPicked] = React.useState<string[]>([]);
  const [done, setDone] = React.useState<string>();
  const [open, setOpen] = React.useState(false);
  const [ask, confirmEl] = useConfirm();

  const load = React.useCallback(() => {
    setErr(undefined);
    setBusy('예약된 알림을 읽는 중...');
    Promise.all([store.pending(isoDate()), store.webUrl()])
      .then(([list, u]) => {
        setItems(list);
        setUrl(u);
        setPicked((p) => p.filter((id) => list.some((x) => x.id === id)));
      })
      .catch((e: Error) => setErr(e.message))
      .finally(() => setBusy(undefined));
  }, [store]);
  React.useEffect(load, [load, props.refreshKey]);

  const remove = async (): Promise<void> => {
    if (!items) return;
    const targets = items.filter((x) => picked.indexOf(x.id) >= 0);
    const people = targets.map((x) => x.name).filter((v, i, a) => a.indexOf(v) === i);
    const ok = await ask(
      `예약된 당일 알림 ${targets.length}건(${people.slice(0, 6).join(', ')}${people.length > 6 ? ` 외 ${people.length - 6}명` : ''})을 지웁니다. 지운 알림은 아침에 가지 않습니다.`,
      '지우기'
    );
    if (!ok) return;
    setDone(undefined);
    let n = 0;
    const failed: string[] = [];
    for (const t of targets) {
      setBusy(`지우는 중... (${n + failed.length + 1}/${targets.length})`);
      try {
        await store.remove(t.id);
        n++;
      } catch (e) {
        failed.push(`${t.name}(${(e as Error).message})`);
      }
    }
    audit('classChange', '당일 알림 지움', n, people.slice(0, 5).join(', '));
    setPicked([]);
    setDone(failed.length ? `${n}건을 지웠습니다. 지우지 못한 알림: ${failed.join(', ')}` : `${n}건을 지웠습니다.`);
    load();
  };

  const count = items ? items.length : 0;
  const dates = items ? items.map((x) => x.date).filter((v, i, a) => a.indexOf(v) === i) : [];

  return (
    <details className={styles.section} open={open} onToggle={(e) => setOpen((e.target as HTMLDetailsElement).open)}>
      <summary>
        <b>📬 예약된 당일 알림</b>{' '}
        <span className={styles.muted}>{items ? `아직 안 간 알림 ${count}건` : busy ? '읽는 중…' : ''}</span>
      </summary>
      <p className={styles.muted} style={{ margin: '8px 0' }}>
        수업 변경 안내를 보낼 때 예약한 당일 아침 알림입니다(오늘부터). 잘못 보냈거나 시험으로 보낸 안내는 여기서 지우면 아침에 가지 않습니다. 당번 알림은 지도 당번 화면에서 다룹니다.
      </p>
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          알림 목록을 읽지 못했습니다: {err}
        </MessageBar>
      )}
      {done && (
        <MessageBar messageBarType={MessageBarType.success} isMultiline onDismiss={() => setDone(undefined)}>
          {done}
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
              onClick={() => remove().catch((e: Error) => setErr(e.message))}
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
                    <td style={{ whiteSpace: 'nowrap' }} title={x.email}>
                      {x.name}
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
          <Link href={url} target="_blank">
            SharePoint 목록 열기
          </Link>
        )}
      </div>
      {confirmEl}
    </details>
  );
}
