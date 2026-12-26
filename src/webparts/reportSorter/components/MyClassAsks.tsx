import * as React from 'react';
import { MessageBar, MessageBarType, Spinner, SpinnerSize, Link } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { attendOpen } from '../services/attend';
import { friendlyError } from '../services/graph';
import { IAskState, SetukAskStore, askProgress } from '../services/setukAsk';
import { dayLabel } from '../services/myClass';
import { dday } from '../services/training';
import { isoDate } from '../services/dates';
import { audit } from '../services/audit';
import { useConfirm } from './Confirm';
import type { IMyClassCtx } from './MyClassView';

/** 우리 반 › 세특 부탁 현황(1.72.0): 전출·전학 학생 세특을 부탁받은 선생님이 '✅ 작성했어요'를 눌렀는지 */
export function MyClassAsks({ ctx }: { ctx: IMyClassCtx }): React.ReactElement {
  const { graph, data, hr } = ctx;
  const [items, setItems] = React.useState<IAskState[] | undefined>();
  const [failed, setFailed] = React.useState(0);
  const [err, setErr] = React.useState<string | undefined>();
  const [msg, setMsg] = React.useState<{ type: MessageBarType; text: string } | undefined>();
  const [busy, setBusy] = React.useState<string | undefined>();
  useLeaveGuard(!!busy);
  const [n, setN] = React.useState(0);
  const [ask, askEl] = useConfirm();
  React.useEffect(() => {
    let alive = true;
    setItems(undefined);
    setErr(undefined);
    new SetukAskStore(graph, data.settingsLoc)
      .ofClass(hr.grade, hr.cls, ctx.year)
      .then((r) => {
        if (!alive) return;
        setItems(r.items);
        setFailed(r.failed);
      })
      .catch((e) => alive && setErr(friendlyError(e)));
    return () => {
      alive = false;
    };
  }, [graph, data.settingsLoc, hr.grade, hr.cls, n, ctx.year]);
  const today = isoDate();
  const remove = async (st: IAskState): Promise<void> => {
    const p = askProgress(st);
    const ok = await ask(
      `${st.ask.student.name} 학생 세특 부탁 기록을 지웁니다.\n• 받은 선생님 ${st.ask.to.length}분의 처음 화면에서도 사라집니다.\n• 작성했어요 표시 ${p.done.length}건도 함께 지워집니다.\n• 이미 간 채팅은 지워지지 않습니다.`,
      '기록 지우기'
    );
    if (!ok) return;
    setBusy(st.ask.id);
    setMsg(undefined);
    try {
      await new SetukAskStore(graph, data.settingsLoc).remove(st.ask.id);
      audit('myclass', '세특 부탁 지우기', 1, `${hr.grade}-${hr.cls}`);
      setItems((cur) => (cur || []).filter((x) => x.ask.id !== st.ask.id));
      setMsg({ type: MessageBarType.success, text: `${st.ask.student.name} 학생 세특 부탁 기록을 지웠습니다.` });
    } catch (e) {
      setMsg({ type: MessageBarType.error, text: `지우지 못했습니다. ${friendlyError(e)}` });
    } finally {
      setBusy(undefined);
    }
  };
  return (
    <>
      {askEl}
      <p className={styles.muted} style={{ marginTop: 0 }}>
        {attendOpen() ? '출결 서류·알림의 알림만 보내기' : '출결·학적 알림'}에서 전출·전학 학생 세특 작성을 부탁하면 여기에 나옵니다. 부탁받은 선생님은 앱 처음 화면 맨 위 ✍️ 세특 부탁 칸에서 ✅ 작성했어요를 누릅니다.
      </p>
      {msg && (
        <MessageBar messageBarType={msg.type} isMultiline onDismiss={() => setMsg(undefined)}>
          {msg.text}
        </MessageBar>
      )}
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          세특 부탁 현황을 읽지 못했습니다. {err} <Link onClick={() => setN((x) => x + 1)}>다시 시도</Link>
        </MessageBar>
      )}
      {!err && !items && <Spinner size={SpinnerSize.small} label="세특 부탁 현황을 불러오는 중..." labelPosition="right" styles={{ root: { justifyContent: 'flex-start' } }} />}
      {failed > 0 && <p className={styles.badText}>읽지 못한 부탁 기록이 {failed}건 있습니다.</p>}
      {items && !items.length && !err && <p className={styles.muted}>아직 보낸 세특 부탁이 없습니다.</p>}
      {items &&
        items.map((st) => {
          const p = askProgress(st);
          const late = p.pending.length > 0 && st.ask.due < today;
          return (
            <div key={st.ask.id} className={styles.section}>
              <div className={styles.row} style={{ alignItems: 'center', flexWrap: 'wrap', gap: 8 }}>
                <b>
                  {st.ask.student.name} 학생 ({st.ask.kind}
                  {st.ask.date ? ` ${dayLabel(st.ask.date)}` : ''})
                </b>
                <span className={late ? styles.badText : styles.muted}>
                  마감 {dayLabel(st.ask.due)} · {dday(st.ask.due, today)} · 작성 {p.done.length}/{st.ask.to.length}분
                </span>
                <span className={styles.spacer} />
                <button type="button" className={styles.linkBtn} disabled={!!busy} onClick={() => remove(st)}>
                  {busy === st.ask.id ? '지우는 중...' : '🗑️ 기록 지우기'}
                </button>
              </div>
              <div className={styles.tableWrap}>
                <table className={`${styles.table} ${styles.myClassTable}`}>
                  <thead>
                    <tr>
                      <th>선생님</th>
                      <th>과목</th>
                      <th>작성</th>
                    </tr>
                  </thead>
                  <tbody>
                    {p.done.map((t) => (
                      <tr key={t.email}>
                        <td style={{ whiteSpace: 'nowrap' }}>{t.name}</td>
                        <td className={styles.wrapCell}>{t.subjects.join(', ')}</td>
                        <td style={{ whiteSpace: 'nowrap' }}>✅ {t.at && !isNaN(new Date(t.at).getTime()) ? dayLabel(isoDate(new Date(t.at))) : '작성함'}</td>
                      </tr>
                    ))}
                    {p.pending.map((t) => (
                      <tr key={t.email}>
                        <td style={{ whiteSpace: 'nowrap' }}>{t.name}</td>
                        <td className={styles.wrapCell}>{t.subjects.join(', ')}</td>
                        <td style={{ whiteSpace: 'nowrap' }} className={late ? styles.badText : styles.muted}>
                          ⏳ 아직
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          );
        })}
    </>
  );
}
