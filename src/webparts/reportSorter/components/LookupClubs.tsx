import * as React from 'react';
import { DefaultButton, Link, MessageBar, MessageBarType, SearchBox, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { ITTStudent, ITimetable } from '../services/timetable';
import { NO_CLUB_TEACHER, IClubGroup, clubTeacherNames, filterClubs } from '../services/clubView';
import { sameStudentName } from '../services/studentName';
import { IClubState, RollbookButton } from './LookupView';
import { ORDER_HEAD } from '../services/accountCells';
import { FILE_LABEL } from '../services/config';

/** 수업·분반 조회 › 동아리: 왼쪽에서 동아리를 고르면 담당 선생님·수업 위치와 학생 명단(분반 명단과 같은 모양). 보기만 한다 */
export function ClubTab(props: {
  tt: ITimetable;
  state: IClubState;
  filter: string;
  setFilter: (f: string) => void;
  /** 고른 동아리(clubKey) */
  selected?: string;
  setSelected: (key: string) => void;
  openStudent: (s: ITTStudent) => void;
  openClass: (g: number, c: number) => void;
  copy: (title: string, text: string, done: string) => Promise<void>;
}): React.ReactElement {
  const { state } = props;
  if (state.err)
    return (
      <MessageBar messageBarType={MessageBarType.warning} isMultiline>
        동아리 목록·편성을 읽지 못했습니다. {state.err} <Link onClick={state.retry}>다시 시도</Link>
      </MessageBar>
    );
  if (!state.groups) return <Spinner size={SpinnerSize.large} label="동아리를 불러오는 중..." />;
  if (!state.groups.length)
    return (
      <p className={styles.muted}>
        동아리가 아직 정해지지 않았습니다({FILE_LABEL.roster} &apos;학생&apos; 시트 동아리 칸이 비어 있음). 관리자가 동아리를 넣으면 여기에 보입니다.
      </p>
    );
  const list = filterClubs(state.groups, props.filter);
  const sel = state.groups.find((g) => g.key === props.selected);
  return (
    <>
      <div className={styles.filterRow}>
        <SearchBox placeholder="동아리·선생님·학생 이름으로 찾기" value={props.filter} onChange={(_, v) => props.setFilter(v || '')} className={styles.lookupFilter} />
      </div>
      <div className={styles.lookupSplit}>
        <div className={styles.courseList}>
          {list.length === 0 && <p className={styles.muted}>맞는 동아리가 없습니다.</p>}
          {list.map((g) => (
            <button key={g.key} type="button" className={`${styles.courseItem} ${sel && sel.key === g.key ? styles.courseOn : ''}`} onClick={() => props.setSelected(g.key)}>
              <span className={styles.courseMain}>
                <b>{g.club}</b>
                <span className={styles.muted}>{clubTeacherNames(g) || NO_CLUB_TEACHER}</span>
              </span>
              <span className={styles.countPill}>{g.members.length}명</span>
            </button>
          ))}
        </div>
        <div className={styles.courseDetail}>
          {sel ? (
            <ClubDetail g={sel} tt={props.tt} openStudent={props.openStudent} openClass={props.openClass} copy={props.copy} />
          ) : (
            <div className={styles.empty}>
              <div className={styles.emptyIcon}>👈</div>
              <p>동아리를 고르면 담당 선생님과 학생 명단이 나옵니다.</p>
            </div>
          )}
        </div>
      </div>
    </>
  );
}

/** 동아리 한 개의 명단 */
function ClubDetail(props: {
  g: IClubGroup;
  tt: ITimetable;
  openStudent: (s: ITTStudent) => void;
  openClass: (g: number, c: number) => void;
  copy: (title: string, text: string, done: string) => Promise<void>;
}): React.ReactElement {
  const { g, tt } = props;
  const byClass: { [gc: string]: number } = {};
  g.members.forEach((m) => {
    const x = /^(\d)(\d{2})\d{2}$/.exec(m.id);
    if (x) byClass[`${x[1]}-${Number(x[2])}`] = (byClass[`${x[1]}-${Number(x[2])}`] || 0) + 1;
  });
  /** 학생 찾기로 넘어갈 수 있는 학생(수업 명단에 같은 학번·이름으로 있을 때) */
  const inTt = (m: { id: string; name: string }): ITTStudent | undefined => {
    const s = tt.byId[m.id];
    return s && sameStudentName(s, m.name) ? s : undefined;
  };
  const rows = g.members.map((m) => {
    const s = inTt(m);
    return { id: m.id, name: m.name, email: s && s.email, senAccount: s && s.senAccount };
  });
  return (
    <div className={styles.personCard}>
      <div className={styles.detailHead}>
        <div>
          <div className={styles.personName}>{g.club}</div>
          <div className={styles.personSub}>
            담당 {clubTeacherNames(g) || <span className={styles.muted}>{NO_CLUB_TEACHER}</span>} · {g.members.length}명
          </div>
          {g.place && <div className={styles.muted}>수업 위치 {g.place}</div>}
        </div>
        <div className={styles.detailBtns}>
          <DefaultButton
            iconProps={{ iconName: 'Copy' }}
            text="이름 복사"
            disabled={!g.members.length}
            onClick={() => props.copy(`${g.club} 명단`, g.members.map((m) => `${m.id} ${m.name}`).join('\n'), `${g.members.length}명 이름을 복사했습니다(한 줄에 한 명).`)}
          />
          <RollbookButton title={`${g.club} 명렬표`} rows={rows} />
        </div>
      </div>
      <div className={styles.classMix}>
        {Object.keys(byClass)
          .sort((a, b) => a.localeCompare(b, 'ko', { numeric: true }))
          .map((gc) => {
            const [gr, cl] = gc.split('-').map(Number);
            return (
              <button key={gc} type="button" className={styles.mixChip} onClick={() => props.openClass(gr, cl)} title="이 반 보기">
                {gc} <b>{byClass[gc]}</b>
              </button>
            );
          })}
      </div>
      {g.members.length === 0 ? (
        <p className={styles.muted}>이 동아리에 들어간 학생이 없습니다.</p>
      ) : (
        <div className={styles.tableWrap}>
          <table className={styles.table}>
            <thead>
              <tr>
                <th>{ORDER_HEAD}</th>
                <th>학번</th>
                <th>이름</th>
              </tr>
            </thead>
            <tbody>
              {g.members.map((m, i) => {
                const s = inTt(m);
                return (
                  <tr key={`${m.id}|${m.name}`}>
                    <td className={styles.muted}>{i + 1}</td>
                    <td>{m.id}</td>
                    <td>
                      {s ? (
                        <button type="button" className={styles.linkBtn} onClick={() => props.openStudent(s)}>
                          {m.name}
                        </button>
                      ) : (
                        m.name
                      )}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}
