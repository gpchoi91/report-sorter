import * as React from 'react';
import { Checkbox, SearchBox } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IHomeroom } from '../services/classify';
import { IGroup, ISavedGroup, ITeacher, byDepartment, quickGroups, searchTeachers } from '../services/teachers';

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
}

/** 받는 선생님 고르기: 전체·담임·부장 묶음, 저장한 묶음, 찾기, 부서별 목록 */
export function RecipientPicker(p: IProps): React.ReactElement {
  const { teachers, myId, selected, busy } = p;
  const [query, setQuery] = React.useState('');
  const [open, setOpen] = React.useState<{ [dept: string]: boolean }>({});
  const byId: { [id: string]: ITeacher } = {};
  teachers.forEach((t) => (byId[t.id] = t));
  const groups = quickGroups(teachers, p.homerooms);
  const depts = byDepartment(teachers);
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

      {q ? (
        <div className={styles.tList}>
          {found.length === 0 && <p className={styles.muted}>찾는 선생님이 없습니다.</p>}
          {found.map((t) => teacherRow(t, true))}
        </div>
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
