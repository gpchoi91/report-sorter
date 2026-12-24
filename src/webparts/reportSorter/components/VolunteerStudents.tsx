import * as React from 'react';
import styles from './ReportSorter.module.scss';
import { IStudent, classKey, toStudentId } from '../services/classify';
import {
  IVol,
  IVolStudent,
  PASTE_SAMPLE,
  addStudents,
  byDate,
  clsLabel,
  clsOf,
  hoursText,
  numOf,
  pasteStudents,
  readHours,
  readPaste,
  shortDate,
  sortCls,
  uniq
} from '../services/volunteer';

interface IProps {
  roster: IStudent[];
  value: IVolStudent[];
  onChange: (list: IVolStudent[]) => void;
  /** 우리 반 활동이면 그 반('1-4'): 우리 반 학생만 */
  own?: string;
  /** 지난 활동 명단(내가 기록한 활동) */
  past: IVol[];
  hours?: number;
  disabled?: boolean;
}

type Way = 'class' | 'paste' | 'past';

/** 학생 고르기: 반에서 / 학번 붙여넣기 / 지난 활동 명단 */
export function VolunteerStudents(p: IProps): React.ReactElement {
  const { value, onChange, own, disabled } = p;
  const roster = React.useMemo(() => (own ? p.roster.filter((s) => classKey(s.grade, s.cls) === own) : p.roster), [p.roster, own]);
  const [way, setWay] = React.useState<Way>('class');
  const [eachOn, setEach] = React.useState(false);
  // 학생별 시간이 하나라도 있으면 늘 보인다(숨은 시간이 활동 시간보다 앞서지 않게)
  const each = eachOn || value.some((s) => s.h !== undefined);
  /** 숫자가 아닌 채 적힌 글(칸에 그대로 남겨 어디가 틀렸는지 보이게) */
  const [typed, setTyped] = React.useState<{ [id: string]: string }>({});
  const classes = sortCls(uniq(value.map((s) => clsOf(s.id))));
  const setH = (id: string, t: string): void => {
    setTyped({ ...typed, [id]: t.trim() });
    onChange(value.map((s) => (s.id === id ? { id: s.id, name: s.name, ...(t.trim() ? { h: readHours(t) } : {}) } : s)));
  };
  const ways: [Way, string][] = [
    ['class', own ? '우리 반에서 고르기' : '반에서 고르기'],
    ['paste', '학번 붙여넣기'],
    ['past', '지난 활동 명단 가져오기']
  ];
  return (
    <div>
      <div className={styles.volHead}>
        <b>학생 *</b>
        <span className={styles.muted}>{value.length ? `${value.length}명${own ? '' : ` · ${classes.length}개 반`}` : '아직 없음'}</span>
        <span className={styles.spacer} />
        <div className={styles.segment} role="group" aria-label="학생 고르는 방법">
          {ways.map(([k, t]) => (
            <button key={k} type="button" disabled={disabled} aria-pressed={way === k} className={way === k ? styles.segOn : ''} onClick={() => setWay(k)}>
              {t}
            </button>
          ))}
        </div>
      </div>
      {way === 'class' && <PickClass roster={roster} value={value} onChange={onChange} own={own} disabled={disabled} />}
      {way === 'paste' && <PickPaste roster={roster} onAdd={(l) => onChange(addStudents(value, l))} disabled={disabled} own={own} />}
      {way === 'past' && <PickPast roster={roster} past={p.past} onAdd={(l) => onChange(addStudents(value, l))} disabled={disabled} />}
      {value.length > 0 && (
        <div className={styles.volPicked}>
          <div className={styles.volHead}>
            <b>고른 학생 {value.length}명</b>
            <label className={styles.volCheck}>
              <input type="checkbox" checked={each} disabled={disabled} onChange={(e) => {
                setEach(e.target.checked);
                if (!e.target.checked) onChange(value.map((s) => ({ id: s.id, name: s.name })));
              }} />
              학생마다 시간이 다름
            </label>
            {each && <span className={styles.muted}>체크를 풀면 학생별 시간을 지우고 아래 ‘시간’ 하나를 씁니다.</span>}
            <span className={styles.spacer} />
            <button type="button" className={styles.linkBtn} disabled={disabled} onClick={() => onChange([])}>
              모두 빼기
            </button>
          </div>
          {classes.map((c) => {
            const list = value.filter((s) => clsOf(s.id) === c);
            return (
              <div key={c} className={styles.volClsRow}>
                {!own && <b>{clsLabel(c)}</b>}
                <div className={styles.volNames}>
                  {list.map((s) => (
                    <span key={s.id} className={styles.volChip}>
                      {numOf(s.id)} {s.name}
                      {each && (
                        <input
                          className={`${styles.volHour} ${s.h !== undefined && isNaN(s.h) ? styles.volHourBad : ''}`}
                          aria-invalid={s.h !== undefined && isNaN(s.h)}
                          inputMode="numeric"
                          aria-label={`${s.name} 시간`}
                          placeholder={p.hours !== undefined ? String(p.hours) : '시간'}
                          defaultValue={s.h === undefined ? '' : isNaN(s.h) ? typed[s.id] || '' : String(s.h)}
                          key={`${s.id}${s.h}`}
                          disabled={disabled}
                          onBlur={(e) => setH(s.id, e.target.value)}
                        />
                      )}
                      <button type="button" className={styles.chipX} aria-label={`${s.name} 빼기`} disabled={disabled} onClick={() => onChange(value.filter((x) => x.id !== s.id))}>
                        ✕
                      </button>
                    </span>
                  ))}
                </div>
                {!own && <span className={styles.muted}>{list.length}명</span>}
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}

function PickClass({ roster, value, onChange, own, disabled }: { roster: IStudent[]; value: IVolStudent[]; onChange: (l: IVolStudent[]) => void; own?: string; disabled?: boolean }): React.ReactElement {
  const classes = React.useMemo(() => sortCls(uniq(roster.map((s) => classKey(s.grade, s.cls)))), [roster]);
  const [cls, setCls] = React.useState<string | undefined>(own);
  const grades = uniq(classes.map((c) => c.split('-')[0]));
  const list = roster.filter((s) => classKey(s.grade, s.cls) === (own || cls)).sort((a, b) => a.num - b.num);
  const on = (id: string): boolean => value.some((s) => s.id === id);
  const add = (l: IStudent[]): void => onChange(addStudents(value, l.filter((s) => !on(toStudentId(s))).map((s) => ({ id: toStudentId(s), name: s.name }))));
  const cut = (l: IStudent[]): void => onChange(value.filter((s) => !l.some((x) => toStudentId(x) === s.id)));
  return (
    <div className={styles.volPick}>
      {!own &&
        grades.map((g) => (
          <div key={g} className={styles.volGradeRow}>
            <span className={styles.muted}>{g}학년</span>
            {classes
              .filter((c) => c.split('-')[0] === g)
              .map((c) => {
                const n = value.filter((s) => clsOf(s.id) === c).length;
                return (
                  <button key={c} type="button" aria-pressed={cls === c} className={`${styles.volClsBtn} ${cls === c ? styles.volOn : ''}`} disabled={disabled} onClick={() => setCls(cls === c ? undefined : c)}>
                    {c.split('-')[1]}반{n ? ` (${n})` : ''}
                  </button>
                );
              })}
          </div>
        ))}
      {!own && !cls && <p className={styles.muted}>반을 누르면 학생이 나옵니다. 여러 반에서 차례로 고를 수 있습니다.</p>}
      {(own || cls) && (
        <>
          <div className={styles.volHead}>
            <b>{clsLabel((own || cls)!)}</b>
            <button type="button" className={styles.pillBtn} disabled={disabled} onClick={() => add(list)}>
              모두 고르기
            </button>
            <button type="button" className={styles.pillBtn} disabled={disabled} onClick={() => cut(list)}>
              모두 빼기
            </button>
          </div>
          <div className={styles.volGrid}>
            {list.map((s) => {
              const id = toStudentId(s);
              return (
                <label key={id} className={styles.volCheck}>
                  <input type="checkbox" checked={on(id)} disabled={disabled} onChange={() => (on(id) ? cut([s]) : add([s]))} />
                  {s.num} {s.name}
                </label>
              );
            })}
          </div>
          {!list.length && <p className={styles.muted}>이 반 학생이 명단에 없습니다.</p>}
          {!own && <p className={styles.muted}>막 전입한 학생은 관리자가 학생 통합 자료에 넣은 뒤에 보입니다.</p>}
        </>
      )}
    </div>
  );
}

const KIND_TEXT = { ok: '✓ 찾음', name: '이름이 다름', none: '없는 학번', dup: '두 번 적힘', many: '같은 이름이 여럿' };

function PickPaste({ roster, onAdd, disabled, own }: { roster: IStudent[]; onAdd: (l: IVolStudent[]) => void; disabled?: boolean; own?: string }): React.ReactElement {
  const [text, setText] = React.useState('');
  const [yes, setYes] = React.useState<{ [i: number]: string }>({});
  const [done, setDone] = React.useState<string | undefined>();
  const rows = React.useMemo(() => readPaste(text, roster), [text, roster]);
  const list = pasteStudents(rows, yes);
  const look = rows.filter((r) => r.kind !== 'ok').length;
  return (
    <div className={styles.volPick}>
      <div className={styles.volPaste}>
        <div>
          <label className={styles.volField}>
            <span>붙여 넣는 칸</span>
            <textarea
              rows={8}
              value={text}
              placeholder={PASTE_SAMPLE}
              disabled={disabled}
              onChange={(e) => {
                setText(e.target.value);
                setYes({});
                setDone(undefined);
              }}
            />
          </label>
          <p className={styles.muted}>한 줄에 한 명. 학번만 있어도 되고, 이름이나 시간을 함께 적어도 됩니다. 엑셀의 학년·반·번호·이름 칸도 그대로 붙여 넣을 수 있습니다.</p>
        </div>
        <div>
          <b>찾은 결과</b>{' '}
          {rows.length > 0 && (
            <span className={styles.muted}>
              {rows.length}줄 가운데 {list.length}명 찾음{look ? ` · 확인할 줄 ${look}개` : ''}
            </span>
          )}
          {!rows.length && <p className={styles.muted}>{done || '붙여 넣으면 여기에 학교 명단과 맞춰 본 결과가 나옵니다.'}</p>}
          {rows.length > 0 && (
            <div className={styles.tableWrap} style={{ maxHeight: 320, overflowY: 'auto' }}>
              <table className={styles.table}>
                <thead>
                  <tr>
                    <th>붙여 넣은 글</th>
                    <th>학교 명단</th>
                    <th>결과</th>
                  </tr>
                </thead>
                <tbody>
                  {rows.map((r, i) => (
                    <tr key={i} className={r.kind === 'ok' ? undefined : styles.volLook}>
                      <td>{r.raw}</td>
                      <td>
                        {r.student && `${r.student.grade}-${r.student.cls} · ${r.student.num}번 ${r.student.name}`}
                        {r.kind === 'none' && '없음'}
                        {r.many &&
                          r.many.map((s) => (
                            <label key={toStudentId(s)} className={styles.volCheck}>
                              <input type="radio" name={`many${i}`} checked={yes[i] === toStudentId(s)} disabled={disabled} onChange={() => setYes({ ...yes, [i]: toStudentId(s) })} />
                              {s.grade}-{s.cls} {s.num}번
                            </label>
                          ))}
                      </td>
                      <td>
                        <span className={r.kind === 'ok' ? styles.volTagOk : r.kind === 'none' ? styles.volTagBad : styles.volTagWarn}>{r.kind === 'none' && own ? '우리 반에 없음' : r.kind === 'none' && !/\d/.test(r.raw) ? '명단에 없음' : KIND_TEXT[r.kind]}</span>
                        {r.h !== undefined && r.student && <span className={styles.volTag}>{r.h}시간도 넣음</span>}
                        {r.odd && r.student && <span className={styles.volTagWarn}>‘{r.odd}’은(는) 시간으로 넣지 않음</span>}
                        {r.kind === 'name' && (
                          <label className={styles.volCheck}>
                            <input
                              type="checkbox"
                              checked={!!yes[i]}
                              disabled={disabled}
                              onChange={(e) => {
                                const next = { ...yes };
                                if (e.target.checked) next[i] = '1';
                                else delete next[i];
                                setYes(next);
                              }}
                            />
                            이 학생이 맞음
                          </label>
                        )}
                        {r.kind === 'dup' && <span className={styles.muted}> 한 번만 넣음</span>}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      </div>
      {rows.length > 0 && (
        <div className={styles.volFoot}>
          <span className={styles.muted}>없는 학번은 넣지 않습니다. 고쳐 적으면 바로 다시 찾습니다.</span>
          <span className={styles.spacer} />
          <button type="button" className={styles.folderBtn} disabled={disabled} onClick={() => setText('')}>
            모두 지우기
          </button>
          <button
            type="button"
            className={styles.volMain}
            disabled={disabled || !list.length}
            onClick={() => {
              onAdd(list);
              setText('');
              setYes({});
              setDone(`${list.length}명을 넣었습니다. 더 붙여 넣을 수 있습니다.`);
            }}
          >
            찾은 학생 {list.length}명 넣기
          </button>
        </div>
      )}
    </div>
  );
}

function PickPast({ roster, past, onAdd, disabled }: { roster: IStudent[]; past: IVol[]; onAdd: (l: IVolStudent[]) => void; disabled?: boolean }): React.ReactElement {
  const [id, setId] = React.useState<string | undefined>();
  const [off, setOff] = React.useState<string[]>([]);
  const [done, setDone] = React.useState<string | undefined>();
  const map: { [id: string]: IStudent } = {};
  roster.forEach((s) => (map[toStudentId(s)] = s));
  const list = past.filter((v) => !v.single).sort(byDate).reverse();
  const v = list.filter((x) => x.id === id)[0];
  // 전출했거나 번호가 다른 학생으로 바뀐 줄은 저절로 뺀다
  const here = v ? v.students.filter((s) => map[s.id] && map[s.id].name === s.name) : [];
  const gone = v ? v.students.filter((s) => here.indexOf(s) < 0) : [];
  const pick = here.filter((s) => off.indexOf(s.id) < 0);
  if (!list.length) return <p className={`${styles.muted} ${styles.volPick}`}>올해 기록한 활동이 아직 없습니다. 활동을 하나 저장하면 다음부터 그 명단을 가져올 수 있습니다.</p>;
  return (
    <div className={styles.volPick}>
      {done && <p className={styles.okText}>{done}</p>}
      <div className={styles.volGradeRow}>
        {list.map((x) => (
          <button
            key={x.id}
            type="button"
            aria-pressed={x.id === id}
            className={`${styles.volClsBtn} ${x.id === id ? styles.volOn : ''}`}
            disabled={disabled}
            onClick={() => {
              setId(x.id === id ? undefined : x.id);
              setOff([]);
              setDone(undefined);
            }}
          >
            {x.name} · {x.students.length}명{x.from ? ` · ${shortDate(x.from)}` : ''}
          </button>
        ))}
      </div>
      {!v && <p className={styles.muted}>활동을 누르면 학생 명단이 나옵니다. 시간과 날짜는 가져오지 않습니다.</p>}
      {v && (
        <>
          <p className={styles.muted}>
            {hoursText(v) === '시간 아직 모름' ? '' : '학생만 가져옵니다. '}빼고 싶은 학생은 체크를 풀어 주세요.
            {gone.length > 0 && ` 지금 명단에 없는 ${gone.length}명(${gone.map((s) => s.name).join(', ')})은 뺐습니다.`}
          </p>
          <div className={styles.volGrid}>
            {here.map((s) => (
              <label key={s.id} className={styles.volCheck}>
                <input type="checkbox" checked={off.indexOf(s.id) < 0} disabled={disabled} onChange={() => setOff(off.indexOf(s.id) < 0 ? off.concat(s.id) : off.filter((x) => x !== s.id))} />
                {clsOf(s.id)} {numOf(s.id)} {s.name}
              </label>
            ))}
          </div>
          <div className={styles.volFoot}>
            <span className={styles.spacer} />
            <button
              type="button"
              className={styles.volMain}
              disabled={disabled || !pick.length}
              onClick={() => {
                onAdd(pick.map((s) => ({ id: s.id, name: s.name })));
                setDone(`'${v.name}'에서 ${pick.length}명을 넣었습니다.`);
                setId(undefined);
              }}
            >
              {pick.length}명 가져오기
            </button>
          </div>
        </>
      )}
    </div>
  );
}
