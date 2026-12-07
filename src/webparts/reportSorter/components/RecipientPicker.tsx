import * as React from 'react';
import { Checkbox, SearchBox } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IHomeroom } from '../services/classify';
import { IGroup, ISavedGroup, ITeacher, deptTree, quickGroups, searchTeachers } from '../services/teachers';
import { IDeptSetting } from '../services/config';
import { ISubjectGroup } from '../services/subjects';

interface IProps {
  teachers: ITeacher[];
  homerooms: IHomeroom[];
  myId: string;
  selected: string[];
  onChange: (ids: string[]) => void;
  busy?: boolean;
  /** 저장한 묶음(채팅 보내기와 같은 것) */
  saved?: ISavedGroup[];
  onRemoveSaved?: (name: string) => void;
  title?: React.ReactNode;
  /** 교과별 보기(교사 시간표로 만든 것). undefined = 읽는 중, null = 못 읽음. 넘기지 않으면 교과별 단추가 없다 */
  subjects?: { groups: ISubjectGroup[]; missing: string[]; admin?: boolean } | null;
  showSubjects?: boolean;
  /** 관리자가 정한 부서 묶음(없으면 계정의 부서) */
  deptGroups?: IDeptSetting[];
}

/** 받는 선생님 고르기: 전체·담임·부장 묶음, 저장한 묶음, 찾기, 부서별 목록 */
export function RecipientPicker(p: IProps): React.ReactElement {
  const { teachers, myId, selected, busy } = p;
  const [query, setQuery] = React.useState('');
  const [open, setOpen] = React.useState<{ [dept: string]: boolean }>({});
  const [view, setView] = React.useState<'dept' | 'subject'>('dept');
  const byId: { [id: string]: ITeacher } = {};
  teachers.forEach((t) => (byId[t.id] = t));
  const groups = quickGroups(teachers, p.homerooms);
  const depts = React.useMemo(() => deptTree(teachers, p.deptGroups), [teachers, p.deptGroups]);
  const isSel = (id: string): boolean => selected.indexOf(id) >= 0;

  const toggle = (id: string, on?: boolean): void => {
    if (id === myId || busy) return;
    const has = isSel(id);
    const want = on === undefined ? !has : on;
    if (want && !has) p.onChange(selected.concat(id));
    else if (!want && has) p.onChange(selected.filter((x) => x !== id));
  };
  const setMany = (ids: string[], on: boolean): void => {
    if (busy) return;
    const list = ids.filter((id) => id !== myId);
    p.onChange(on ? selected.concat(list.filter((id) => selected.indexOf(id) < 0)) : selected.filter((x) => list.indexOf(x) < 0));
  };
  const allIn = (ids: string[]): boolean => {
    const l = ids.filter((id) => id !== myId);
    return l.length > 0 && l.every(isSel);
  };
  const someIn = (ids: string[]): boolean => ids.some(isSel);

  const groupChip = (g: IGroup | (ISavedGroup & { key: string; icon: string; label: string }), onRemove?: () => void): React.ReactElement => {
    const ids = g.ids.filter((id) => byId[id] && id !== myId);
    const on = allIn(ids);
    return (
      <span key={g.key} className={`${styles.groupChip} ${on ? styles.groupOn : ''}`}>
        <button type="button" disabled={busy || !ids.length} onClick={() => setMany(ids, !on)} title={on ? '이 묶음 빼기' : '이 묶음 모두 고르기'}>
          {g.icon} {g.label} <b>{ids.length}</b>
        </button>
        {onRemove && (
          <button type="button" className={styles.groupX} onClick={onRemove} title="저장한 묶음 지우기" aria-label="저장한 묶음 지우기">
            ✕
          </button>
        )}
      </span>
    );
  };

  const teacherRow = (t: ITeacher, showDept?: boolean): React.ReactElement => {
    const me = t.id === myId;
    return (
      <label key={t.id} className={`${styles.tRow} ${isSel(t.id) ? styles.tOn : ''} ${me ? styles.tMe : ''}`}>
        <Checkbox checked={isSel(t.id)} disabled={me || busy} onChange={(_, c) => toggle(t.id, !!c)} />
        <span className={styles.tName}>
          {t.name}
          {me && <span className={styles.muted}> (나)</span>}
        </span>
        <span className={styles.tMeta}>{[showDept ? t.dept : '', t.title].filter(Boolean).join(' · ')}</span>
      </label>
    );
  };

  /** 펼치는 줄(부서·교과·과목 공통) */
  const foldHead = (key: string, label: React.ReactNode, ids: string[], ariaName: string, sub?: boolean): React.ReactElement => {
    const all = allIn(ids);
    const isOpen = !!open[key];
    const n = ids.filter(isSel).length;
    return (
      <div className={`${styles.deptHead} ${sub ? styles.subCourseHead : ''}`}>
        <Checkbox checked={all} indeterminate={!all && someIn(ids)} disabled={busy} onChange={(_, c) => setMany(ids, !!c)} ariaLabel={`${ariaName} 모두 고르기`} />
        <button type="button" className={styles.deptName} onClick={() => setOpen({ ...open, [key]: !isOpen })} aria-expanded={isOpen}>
          <span>{label}</span>
          <span className={styles.muted}>
            {n ? `${n}/` : ''}
            {ids.length}명
          </span>
          <span className={styles.deptArrow}>{isOpen ? '▾' : '▸'}</span>
        </button>
      </div>
    );
  };

  const subjectList = (): React.ReactElement => {
    const sj = p.subjects;
    if (sj === undefined) return <p className={styles.muted}>시간표를 읽는 중...</p>;
    if (sj === null || !sj.groups.length)
      return <p className={styles.muted}>교사 시간표를 읽지 못해 교과별로 보여 드릴 수 없습니다. 부서별로 골라 주세요.</p>;
    return (
      <div className={styles.deptList}>
        {sj.groups.map((g) => {
          const ids = g.ids.filter((id) => byId[id]);
          const key = `s:${g.subject}`;
          return (
            <div key={key} className={styles.dept}>
              {foldHead(key, <b>{g.subject}</b>, ids, g.subject)}
              {open[key] && g.direct && <div className={`${styles.tList} ${styles.subCourseList}`}>{ids.map((id) => teacherRow(byId[id], true))}</div>}
              {open[key] && !g.direct && (
                <div className={styles.subCourses}>
                  {g.courses.map((c) => {
                    const cids = c.ids.filter((id) => byId[id]);
                    const ck = `${key}|${c.short}`;
                    return (
                      <div key={ck}>
                        {foldHead(ck, c.label, cids, c.short, true)}
                        {open[ck] && <div className={`${styles.tList} ${styles.subCourseList}`}>{cids.map((id) => teacherRow(byId[id], true))}</div>}
                      </div>
                    );
                  })}
                </div>
              )}
            </div>
          );
        })}
        <p className={styles.muted} style={{ marginTop: 8 }}>
          {sj.admin ? '관리자가 정한 교과 묶음입니다.' : '교사 시간표의 과목으로 묶었습니다(수업이 없는 선생님은 빠짐).'} 한 선생님이 여러 곳에 나올 수 있습니다.
          {sj.missing.length > 0 && ` 명단에서 찾지 못한 이름: ${sj.missing.join(', ')}`}
        </p>
      </div>
    );
  };

  const q = query.trim();
  const found = q ? searchTeachers(teachers, q) : [];
  const saved = p.saved || [];

  return (
    <div className={styles.pickPanel}>
      <div className={styles.panelTitle}>{p.title || '받는 선생님 고르기'}</div>
      <div className={styles.groupRow}>{[{ key: 'all', label: '전체 선생님', icon: '🏫', ids: teachers.map((t) => t.id) }, ...groups].map((g) => groupChip(g))}</div>
      {saved.length > 0 && (
        <div className={styles.groupRow}>
          <span className={styles.muted}>저장한 묶음</span>
          {saved.map((g) =>
            groupChip({ ...g, key: `s:${g.name}`, icon: '📌', label: g.name }, p.onRemoveSaved ? () => p.onRemoveSaved!(g.name) : undefined)
          )}
        </div>
      )}
      <SearchBox placeholder="이름·부서·직함으로 찾기" value={query} onChange={(_, v) => setQuery(v || '')} className={styles.pickSearch} />
      {p.showSubjects && !q && (
        <div className={styles.viewSwitch} role="tablist" aria-label="목록 보기">
          <button type="button" role="tab" aria-selected={view === 'dept'} className={view === 'dept' ? styles.on : ''} onClick={() => setView('dept')}>
            부서별
          </button>
          <button type="button" role="tab" aria-selected={view === 'subject'} className={view === 'subject' ? styles.on : ''} onClick={() => setView('subject')}>
            교과별
          </button>
        </div>
      )}

      {q ? (
        <div className={styles.tList}>
          {found.length === 0 && <p className={styles.muted}>찾는 선생님이 없습니다.</p>}
          {found.map((t) => teacherRow(t, true))}
        </div>
      ) : p.showSubjects && view === 'subject' ? (
        subjectList()
      ) : (
        <div className={styles.deptList}>
          {depts.map((d) => {
            const ids = d.teachers.map((t) => t.id);
            const all = allIn(ids);
            const isOpen = !!open[d.dept];
            const n = ids.filter(isSel).length;
            return (
              <div key={d.dept} className={styles.dept}>
                <div className={styles.deptHead}>
                  <Checkbox
                    checked={all}
                    indeterminate={!all && someIn(ids)}
                    disabled={busy}
                    onChange={(_, c) => setMany(ids, !!c)}
                    ariaLabel={`${d.dept} 모두 고르기`}
                  />
                  <button type="button" className={styles.deptName} onClick={() => setOpen({ ...open, [d.dept]: !isOpen })}>
                    <span>{d.dept}</span>
                    <span className={styles.muted}>
                      {n ? `${n}/` : ''}
                      {ids.length}명
                    </span>
                    <span className={styles.deptArrow}>{isOpen ? '▾' : '▸'}</span>
                  </button>
                </div>
                {isOpen && <div className={styles.tList}>{d.teachers.map((t) => teacherRow(t))}</div>}
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}
