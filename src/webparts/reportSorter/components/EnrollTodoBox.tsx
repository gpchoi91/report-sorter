import * as React from 'react';
import styles from './ReportSorter.module.scss';
import { Graph } from '../services/graph';
import { IAppData } from '../services/config';
import { currentSchoolYear } from '../services/classify';
import { loadEnrollTodoRows } from '../services/enrollment';
import { readJson } from '../services/store';
import { isTestEnv } from '../services/env';
import { CENTER_FOLDER } from '../services/centerFolder';
import { loadEnrollMarks } from '../services/enrollMarks';
import { CENTER_HISTORY_FILE, CenterCall, ICHistory, loadCenterUsers, runsOf } from '../services/m365Center';
import { EA_ACTION_TEXT, IEaItem, actionable, aliasesOf, enrollTodo, studentDomain, studentNameFormat, studentPrefix } from '../services/enrollAccounts';

/**
 * 처음 화면 맨 위 칸(관리자·M365 간편 관리센터 담당자만, 1.89.0): 학적변동 계정 할 일 건수.
 * 누르면 M365 간편 관리센터 › 학적변동 계정 탭으로 간다. 할 일이 없으면 그리지 않고, 읽지 못하면 한 줄로 알린다.
 */
/**
 * 처음 화면을 오갈 때마다 다시 읽지 않게 30분 동안 기억(관리센터에서 처리하면 지워짐).
 * 학교 전체 계정 목록을 읽는 일이라 자주 읽으면 느린 망·큰 학교에서 부담(요청 제한)이 된다
 */
const CACHE_MS = 30 * 60 * 1000;
let cache: { key: string; at: number; items: IEaItem[]; histFailed: boolean } | undefined;
export function clearEnrollTodoCache(): void {
  cache = undefined;
}

export function EnrollTodoBox(props: { graph: Graph; data: IAppData; enrollLink?: string; onOpen: () => void }): React.ReactElement | null {
  const { graph, data } = props;
  const [items, setItems] = React.useState<IEaItem[] | undefined>();
  const [failed, setFailed] = React.useState(false);
  /** 관리센터 기록을 읽지 못함: 막은 날을 몰라 삭제 할 일은 세지 않는다 */
  const [histFailed, setHistFailed] = React.useState(false);
  React.useEffect(() => {
    if (!props.enrollLink) return;
    let live = true;
    setFailed(false);
    const key = `${props.enrollLink}|${data.me.id}`;
    if (cache && cache.key === key && Date.now() - cache.at < CACHE_MS) {
      setItems(cache.items);
      setHistFailed(cache.histFailed);
      return;
    }
    const year = currentSchoolYear();
    const call: CenterCall = (m, p, b, h, s) => graph.call(m, p, b, h, s);
    let histBad = false;
    (async (): Promise<IEaItem[]> => {
      // 올해 시트 + 지난 학년도의 전출·자퇴·휴학(막기·삭제가 남은 것, 1.90.1). 올해 시트가 아직 없어도 지난 것은 본다
      const { rows } = await loadEnrollTodoRows(graph, props.enrollLink!, year);
      // 기록이 없으면 학교 계정은 읽지 않는다(처음 화면을 가볍게)
      if (!rows.some((r) => r.kind && r.name)) return [];
      const [users, hist, marks] = await Promise.all([
        loadCenterUsers(call),
        readJson<ICHistory>(graph, data.settingsLoc, `${CENTER_FOLDER}/${CENTER_HISTORY_FILE}`).catch(() => {
          histBad = true;
          return undefined;
        }),
        // 표시 파일을 못 읽으면 처리한 줄이 다시 뜨므로 '읽지 못함'으로 보인다
        loadEnrollMarks(graph, data.settingsLoc)
      ]);
      const my = (data.me.userPrincipalName || '').split('@')[1] || '';
      // 처음 화면은 가볍게: 반 그룹 회원은 읽지 않아 '반 그룹 넣기'는 여기 건수에 들지 않는다(관리센터 학적변동 계정 탭에서 보임)
      const all = enrollTodo({
        rows,
        users,
        groups: [],
        runs: runsOf(hist),
        prefix: studentPrefix(users, year),
        domain: studentDomain(users, my),
        nameFormat: studentNameFormat(users),
        now: Date.now(),
        test: isTestEnv(),
        done: Object.keys(marks.marks),
        aliases: aliasesOf(marks.marks),
        blockedSeen: marks.blocked,
        blockedManual: marks.blockedManual,
        // 학생 시트 비고의 정식 이름으로 적힌 학적변동 줄도 그 학생 계정으로 찾는다(10회차 R10F-6)
        roster: data.students
      });
      // 기록을 못 읽으면 막은 날·로그인 푼 날을 몰라 삭제 제안이 틀릴 수 있다: 삭제는 빼고 '확인 불가'로 알린다
      return histBad ? all.filter((x) => x.action !== 'delete') : all;
    })()
      .then((list) => {
        cache = { key, at: Date.now(), items: list, histFailed: histBad };
        if (!live) return;
        setItems(list);
        setHistFailed(histBad);
      })
      .catch(() => {
        if (!live) return;
        setItems([]);
        setFailed(true);
      });
    return () => {
      live = false;
    };
  }, [graph, props.enrollLink, data.settingsLoc]);
  if (failed)
    return (
      <div className={`${styles.section} ${styles.setukAskBox}`} role="region" aria-label="학적변동 계정 할 일">
        <span className={styles.muted}>🔄 학적변동 계정 할 일을 읽지 못했습니다(학적변동 기록 파일, 학교 계정 목록 또는 처리 표시 파일).</span>{' '}
        <button type="button" className={styles.pillBtn} onClick={props.onOpen}>
          🧰 관리센터에서 확인
        </button>
      </div>
    );
  if (!items) return null;
  const todo = actionable(items);
  if (!todo.length && !histFailed) return null;
  const n = (a: IEaItem['action']): number => todo.filter((x) => x.action === a).length;
  const parts = [
    n('create') ? `만들기 ${n('create')}` : '',
    n('unblock') ? `로그인 풀기 ${n('unblock')}` : '',
    n('block') ? `막기·회수 ${n('block')}` : '',
    n('hold') ? `휴학 막기 ${n('hold')}` : '',
    n('delete') ? `삭제 ${n('delete')}` : '',
    n('check') ? `확인 ${n('check')}` : ''
  ].filter((x) => !!x);
  return (
    <div className={`${styles.section} ${styles.setukAskBox}`} role="region" aria-label="학적변동 계정 할 일">
      <h4>
        🔄 학적변동 계정 할 일 <span className={styles.muted}>({todo.length}건)</span>
      </h4>
      <ul className={styles.todayList}>
        {todo.slice(0, 5).map((x) => (
          <li key={x.key}>
            <b>
              {x.grade ? `${x.grade}-${x.cls} ` : ''}
              {x.name}
            </b>{' '}
            <span className={styles.muted}>
              · {x.kind} · {EA_ACTION_TEXT[x.action]}
            </span>
          </li>
        ))}
        {todo.length > 5 && <li className={styles.muted}>외 {todo.length - 5}건</li>}
      </ul>
      <div style={{ display: 'flex', gap: 8, alignItems: 'center', flexWrap: 'wrap', marginTop: 4 }}>
        <button type="button" className={styles.pillBtn} onClick={props.onOpen}>
          🧰 처리하러 가기
        </button>
        <span className={styles.muted}>{parts.join(' · ')}</span>
      </div>
      {histFailed && <div className={styles.muted}>관리센터 기록을 읽지 못해 막은 날을 확인할 수 없어, 계정 삭제 할 일은 세지 않았습니다(관리센터에서 확인해 주세요).</div>}
    </div>
  );
}
