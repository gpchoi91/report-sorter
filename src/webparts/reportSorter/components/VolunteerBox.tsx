import * as React from 'react';
import styles from './ReportSorter.module.scss';
import { Graph, friendlyError } from '../services/graph';
import { IAppConfig, IAppData } from '../services/config';
import { classKey, toStudentId } from '../services/classify';
import { isoDate } from '../services/dates';
import { IVol, classView, classStatus, clsLabel, missingOf, orphanPuts, volsOfClass } from '../services/volunteer';
import { useVolunteer } from './useVolunteer';

const DAY = 86400000;
const isStale = (x: IVol, today: string, now: Date): boolean => (x.to ? x.to < today : now.getTime() - Date.parse(x.at) > 30 * DAY);
/** 아직 확정하지 않은 내 활동 가운데 볼 때가 된 것: 끝난 날이 지났거나, 끝나는 날을 모른 채 30일이 넘음 */
export function staleVols(vols: IVol[], emails: string[], now: Date = new Date()): IVol[] {
  const today = isoDate(now);
  return vols.filter((x) => !x.fixedAt && emails.indexOf(x.by.email) >= 0 && isStale(x, today, now));
}

/** 처음 화면: 담임이 나이스에 넣을 봉사활동과, 아직 안 정해진 내 활동(있을 때만) */
export function VolunteerBox(p: { graph: Graph; data: IAppData; config: IAppConfig; onClass?: () => void; onMine?: () => void }): React.ReactElement | null {
  const v = useVolunteer(p);
  const [todo, setTodo] = React.useState<{ cls: string; names: string[]; fix: string[]; own: string[] }[] | undefined>();
  const [stale, setStale] = React.useState<IVol[]>([]);
  const [err, setErr] = React.useState<string | undefined>();
  const [n, setN] = React.useState(0);
  const cls = v.me.classes.join();
  React.useEffect(() => {
    let alive = true;
    setErr(undefined);
    (async () => {
      const list = cls ? cls.split(',') : [];
      const [school, files] = await Promise.all([v.store.school(), v.store.classes(list)]);
      if (!alive) return;
      setStale(staleVols(school, v.me.emails));
      setTodo(
        list
          .map((c) => {
            const roster = v.data.students.filter((s) => classKey(s.grade, s.cls) === c).map((s) => ({ id: toStudentId(s), name: s.name, formalName: s.formalName }));
            const vols = volsOfClass(school, files[c], c);
            const views = vols.map((x) => classView(x, c, roster, files[c].put));
            const now = new Date();
            // 우리 반 화면에서 다 넣은 활동은 뺀다(학생 통합 자료에 남은 전출생 때문에 계속 보이지 않게)
            const todo = views.filter((x) => x.state === 'todo' && !classStatus(x.vol, c, roster, files[c]).done);
            return {
              cls: c,
              names: todo.filter((x) => x.groups.length).map((x) => x.vol.name),
              fix: todo.filter((x) => x.changed.length || x.removed.length).map((x) => x.vol.name).concat(orphanPuts(files[c].put, vols).map((o) => o.name)),
              own: files[c].acts.filter((x) => !x.fixedAt && isStale(x, isoDate(now), now)).map((x) => x.name)
            };
          })
          .filter((x) => x.names.length + x.fix.length + x.own.length > 0)
      );
    })().catch((e) => alive && setErr(friendlyError(e)));
    return () => {
      alive = false;
    };
  }, [v.store, cls, n]);
  if (err && cls)
    return (
      <div className={`${styles.section} ${styles.setukAskBox}`} role="region" aria-label="봉사활동">
        <p className={styles.muted} style={{ margin: 0 }}>
          🤝 우리 반 봉사활동을 불러오지 못했습니다.{' '}
          <button type="button" className={styles.linkBtn} onClick={() => setN((x) => x + 1)}>
            다시 시도
          </button>
        </p>
      </div>
    );
  if ((!todo || !todo.length) && !stale.length) return null;
  const short = (l: string[]): string => l.slice(0, 3).join(', ') + (l.length > 3 ? ` 외 ${l.length - 3}개` : '');
  return (
    <div className={`${styles.section} ${styles.setukAskBox}`} role="region" aria-label="봉사활동">
      <h4>🤝 봉사활동</h4>
      <ul className={styles.todayList}>
        {(todo || []).map((t) => (
          <li key={t.cls}>
            <b>{[t.names.length ? `나이스에 넣을 활동 ${t.names.length}개` : '', t.fix.length ? `나이스에서 고치거나 지울 활동 ${t.fix.length}개` : '', t.own.length ? `확정하지 않은 우리 반 활동 ${t.own.length}개` : ''].filter((x) => x).join(' · ')}</b>{' '}
            <span className={styles.muted}>· {clsLabel(t.cls)}</span>
            <span className={styles.subLine}>{short(t.names.concat(t.fix, t.own).filter((x, i, a) => a.indexOf(x) === i))}</span>
            {p.onClass && (
              <button type="button" className={`${styles.folderBtn} ${styles.askDoneBtn}`} onClick={p.onClass}>
                우리 반 봉사활동 열기 →
              </button>
            )}
          </li>
        ))}
        {stale.length > 0 && (
          <li>
            <b>아직 확정하지 않은 내 활동 {stale.length}개</b>
            <span className={styles.subLine}>{short(stale.map((x) => `${x.name}${missingOf(x).length ? `(${missingOf(x)[0]})` : ''}`))}</span>
            {p.onMine && (
              <button type="button" className={`${styles.folderBtn} ${styles.askDoneBtn}`} onClick={p.onMine}>
                내 활동 열기 →
              </button>
            )}
          </li>
        )}
      </ul>
    </div>
  );
}
