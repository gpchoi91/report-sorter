import * as React from 'react';
import styles from './ReportSorter.module.scss';
import { Graph, friendlyError } from '../services/graph';
import { IAppData } from '../services/config';
import { IMyAsk, SetukAskStore } from '../services/setukAsk';
import { dayLabel } from '../services/myClass';
import { dday } from '../services/training';
import { isoDate } from '../services/dates';
import { audit } from '../services/audit';
import { currentSchoolYear } from '../services/classify';

/** 처음 화면 맨 위 칸('오늘 한눈에'와 따로, 끌 수 없음): 나에게 온 전출·전학 학생 세특 부탁과 '✅ 작성했어요'(1.72.0) */
export function SetukAskBox(props: { graph: Graph; data: IAppData; myName: string }): React.ReactElement | null {
  const { graph, data } = props;
  const email = (data.me.mail || data.me.userPrincipalName || '').toLowerCase();
  const alt = (data.me.userPrincipalName || '').toLowerCase();
  const [items, setItems] = React.useState<IMyAsk[] | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState<string | undefined>();
  const [msg, setMsg] = React.useState<string | undefined>();
  // 이번에 화면에서 누른 것(목록에서 바로 사라지지 않고 '되돌리기'를 보여 줌)
  const [touched, setTouched] = React.useState<string[]>([]);
  const [tick, setTick] = React.useState(0);
  React.useEffect(() => {
    let alive = true;
    setErr(undefined);
    new SetukAskStore(graph, data.settingsLoc)
      .mine([email, alt], currentSchoolYear())
      .then((r) => alive && setItems(r.items))
      .catch((e) => alive && setErr(friendlyError(e)));
    return () => {
      alive = false;
    };
  }, [graph, data.settingsLoc, email, alt, tick]);
  // 읽기에 실패하면 한 줄로 알리고 다시 읽게 한다(C-16: 부탁을 모른 채 놓치지 않게)
  if (err)
    return (
      <div className={`${styles.section} ${styles.setukAskBox}`} role="region" aria-label="세특 부탁">
        <p className={styles.muted} style={{ margin: 0 }}>
          ✍️ 나에게 온 세특 부탁을 불러오지 못했습니다.{' '}
          <button type="button" className={styles.linkBtn} onClick={() => setTick((n) => n + 1)}>
            다시 시도
          </button>
        </p>
      </div>
    );
  if (!items) return null;
  const show = items.filter((x) => !x.doneAt || touched.indexOf(x.id) >= 0);
  // 부탁받은 것이 없으면 칸을 아예 그리지 않는다(대부분의 선생님)
  if (!show.length) return null;
  const today = isoDate();
  const me = { name: props.myName, email, alt };
  const toggle = async (x: IMyAsk): Promise<void> => {
    setBusy(x.id);
    setMsg(undefined);
    try {
      const store = new SetukAskStore(graph, data.settingsLoc);
      if (x.doneAt) {
        await store.undoDone(x.id, me);
        setItems((cur) => (cur || []).map((y) => (y.id === x.id ? { ...y, doneAt: undefined } : y)));
      } else {
        const at = await store.markDone(x.id, me);
        setItems((cur) => (cur || []).map((y) => (y.id === x.id ? { ...y, doneAt: at || new Date().toISOString() } : y)));
        audit('myclass', '세특 작성했어요', 1, `${x.grade}-${x.cls}`);
      }
      setTouched((t) => (t.indexOf(x.id) >= 0 ? t : t.concat(x.id)));
    } catch (e) {
      setMsg(friendlyError(e));
    } finally {
      setBusy(undefined);
    }
  };
  return (
    <div className={`${styles.section} ${styles.setukAskBox}`} role="region" aria-label="세특 부탁">
      <h4>
        ✍️ 세특 부탁 <span className={styles.muted}>({show.filter((x) => !x.doneAt).length}건)</span>
      </h4>
      <ul className={styles.todayList}>
        {show.map((x) => {
          const late = !x.doneAt && x.due < today;
          return (
            <li key={x.id}>
              <b>
                {x.grade}-{x.cls} {x.student.name}
              </b>{' '}
              <span className={styles.muted}>
                · {x.kind} · {x.subjects.join(', ')}
              </span>
              <span className={late ? `${styles.subLine} ${styles.badText}` : styles.subLine}>
                마감 {dayLabel(x.due)} · {dday(x.due, today)}
                {x.from.name ? ` · ${x.from.name} 선생님 부탁` : ''}
              </span>
              {x.doneAt ? (
                <span className={styles.subLine}>
                  ✅ 담임 선생님께 작성했다고 알렸습니다.
                  <button type="button" className={`${styles.linkBtn} ${styles.askUndoBtn}`} disabled={!!busy} onClick={() => toggle(x)}>
                    {busy === x.id ? '되돌리는 중...' : '되돌리기'}
                  </button>
                </span>
              ) : (
                <button type="button" className={`${styles.folderBtn} ${styles.askDoneBtn}`} aria-label={`${x.student.name} 학생 세특 작성했어요`} disabled={!!busy} onClick={() => toggle(x)}>
                  {busy === x.id ? '표시하는 중...' : '✅ 작성했어요'}
                </button>
              )}
            </li>
          );
        })}
      </ul>
      {msg && (
        <p className={styles.badText} role="alert">
          {msg}
        </p>
      )}
    </div>
  );
}
