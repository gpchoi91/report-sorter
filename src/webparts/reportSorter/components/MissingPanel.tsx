import * as React from 'react';
import { DefaultButton, Dropdown, Link, MessageBar, MessageBarType, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IHomeroom, IStudent, classKey, toStudentId } from '../services/classify';
import { IPlanItem } from '../services/processor';
import { effectiveMissing, notSubmittedIds, parseParticipants } from '../services/participants';

/** 반 이름 '1학년 4반' */
function classTitle(grade: number, cls: number): string {
  return `${grade}학년 ${cls}반`;
}

function sortIds(ids: string[]): string[] {
  return ids.slice().sort();
}

interface IPasteResult {
  participants: number;
  submitted: number;
  added: number;
  unknown: string[];
  ambiguous: { name: string; candidates: IStudent[] }[];
  corrected: string[];
}

/**
 * 활동은 했지만 보고서를 내지 않은 학생 고르기.
 * ① 참여 명단을 붙여넣으면 파일이 없는 학생을 찾아 표시하고, ② 반 명단에서 눌러 더하거나 뺀다.
 * 이번에 보고서 파일이 있는 학생은 고를 수 없다(파일이 있으면 제출).
 */
export function MissingPanel({
  activity,
  items,
  missing,
  students,
  homerooms,
  disabled,
  onChange
}: {
  activity: string;
  /** 이 활동의 분류 결과(파일) */
  items: IPlanItem[];
  /** 미제출로 고른 학번 */
  missing: string[];
  students: IStudent[];
  homerooms: IHomeroom[];
  disabled?: boolean;
  onChange: (ids: string[]) => void;
}): React.ReactElement {
  // 반을 정한 파일의 학생 = 제출
  const submitted = React.useMemo(() => {
    const set = new Set<string>();
    // 그 반으로 올라가는 파일의 그 반 학생만(다른 반 파일에 섞인 학생은 제 반에서 낸 것이 아님, 저장할 때와 같은 규칙)
    items.forEach((i) => i.grade && i.cls && i.students.forEach((s) => s.grade === i.grade && s.cls === i.cls && set.add(toStudentId(s))));
    return set;
  }, [items]);
  const eff = effectiveMissing(missing, submitted);
  // 파일이 있어 제출로 본 학생: 표시만 잠시 빼고 고른 목록에는 남겨 둔다(U-17: 잘못 분류돼 제출로 잡힌 파일을 빼거나 옮기면 미제출 표시가 되살아나게)
  const held = Array.from(new Set(missing.filter((id) => submitted.has(id))));
  // 학생을 알아보지 못한 파일(반 미지정 포함): 그 학생은 제출로 셀 수 없어 미제출로 잘못 잡힐 수 있다
  const unread = items.filter((i) => !i.grade || !i.cls || !i.students.length).length;
  const noFiles = items.length === 0;
  const [open, setOpen] = React.useState(noFiles || missing.length > 0);
  const [text, setText] = React.useState('');
  const [result, setResult] = React.useState<IPasteResult | undefined>();

  const byId = React.useMemo(() => {
    const m = new Map<string, IStudent>();
    students.forEach((s) => m.set(toStudentId(s), s));
    return m;
  }, [students]);
  const label = (id: string): string => {
    const s = byId.get(id);
    return s ? `${s.num} ${s.name}` : id;
  };

  // 반 명단: 처음엔 파일이 가장 많은 반(없으면 첫 반)
  const classOptions = React.useMemo(
    () => homerooms.map((h) => ({ key: classKey(h.grade, h.cls), text: `${classTitle(h.grade, h.cls)} (${h.teacherName})` })),
    [homerooms]
  );
  const firstClass = React.useMemo(() => {
    const count = new Map<string, number>();
    items.forEach((i) => i.grade && i.cls && count.set(classKey(i.grade, i.cls), (count.get(classKey(i.grade, i.cls)) || 0) + 1));
    const best = Array.from(count.entries()).sort((a, b) => b[1] - a[1])[0];
    return best ? best[0] : classOptions[0]?.key;
  }, [items, classOptions]);
  const [cls, setCls] = React.useState<string | undefined>(firstClass);
  const shownClass = cls || firstClass;
  const roster = React.useMemo(() => {
    if (!shownClass) return [];
    const [g, c] = shownClass.split('-').map(Number);
    return students.filter((s) => s.grade === g && s.cls === c).sort((a, b) => a.num - b.num);
  }, [students, shownClass]);

  const set = (ids: string[]): void => onChange(sortIds(Array.from(new Set(ids))));
  const toggle = (id: string): void => (missing.indexOf(id) >= 0 ? set(missing.filter((x) => x !== id)) : set([...missing, id]));

  const compare = (): void => {
    const r = parseParticipants(text, students);
    const ids = notSubmittedIds(r.found, submitted);
    const before = new Set(missing);
    set([...missing, ...ids]);
    setResult({
      participants: r.found.length,
      submitted: r.found.length - ids.length,
      added: ids.filter((id) => !before.has(id)).length,
      unknown: r.unknown,
      ambiguous: r.ambiguous,
      corrected: r.corrected
    });
    if (r.found.length && !r.unknown.length && !r.ambiguous.length) setText('');
  };

  // 고른 학생을 반별로
  const groups = new Map<string, string[]>();
  eff.forEach((id) => {
    const s = byId.get(id);
    const k = s ? classKey(s.grade, s.cls) : `${id.slice(0, 1)}-${Number(id.slice(1, 3))}`;
    groups.set(k, [...(groups.get(k) || []), id]);
  });
  const groupList = Array.from(groups.entries()).sort((a, b) => {
    const [ag, ac] = a[0].split('-').map(Number);
    const [bg, bc] = b[0].split('-').map(Number);
    return ag - bg || ac - bc;
  });

  return (
    <div className={styles.missBox}>
      <div className={styles.missHead}>
        <span>🙋 활동은 했지만 보고서를 안 낸 학생</span>
        {eff.length > 0 ? <span className={styles.missCount}>{eff.length}명</span> : <span className={styles.muted}>(선택)</span>}
        <Link style={{ marginLeft: 'auto' }} onClick={() => setOpen(!open)}>
          {open ? '접기' : eff.length ? '보기·고치기' : '체크하기'}
        </Link>
      </div>
      {!open && eff.length > 0 && (
        <p className={styles.muted} style={{ margin: '4px 0 0' }}>
          {groupList.map(([k, ids]) => `${classTitle(+k.split('-')[0], +k.split('-')[1])} ${ids.map(label).join(', ')}`).join(' · ')}
        </p>
      )}
      {open && (
        <>
          <p className={styles.muted} style={{ margin: '4px 0 0' }}>
            {noFiles
              ? `[${activity || '이 활동'}]에는 보고서 파일이 없습니다. 활동에 참여한 학생만 미제출로 기록하고 담임 선생님께 알릴 수 있습니다.`
              : '고른 학생은 참여기록 엑셀에 「미제출(활동 참여)」로 남고, 담임 선생님 알림과 제출 현황표에 따로 보입니다. 보고서 파일이 있는 학생은 자동으로 제출로 봅니다.'}
          </p>
          <div className={styles.missGrid}>
            <div>
              <TextField
                label="① 참여 학생 명단 붙여넣기"
                multiline
                rows={5}
                resizable
                placeholder={'한 줄에 한 명, 또는 쉼표로 나눠 적습니다.\n예) 10415\n10416 홍길동\n엑셀에서 학번·이름 칸을 복사해 붙여도 됩니다.'}
                value={text}
                onChange={(_, v) => setText(v || '')}
                disabled={disabled}
              />
              <DefaultButton
                text="파일과 대조해 미제출 찾기"
                iconProps={{ iconName: 'People' }}
                style={{ marginTop: 6 }}
                disabled={disabled || !text.trim()}
                onClick={compare}
              />
              {result && (
                <MessageBar
                  messageBarType={result.unknown.length || result.ambiguous.length ? MessageBarType.warning : MessageBarType.success}
                  isMultiline
                  onDismiss={() => setResult(undefined)}
                  styles={{ root: { marginTop: 6 } }}
                >
                  <ul className={styles.resultList}>
                    <li>
                      참여 {result.participants}명: 보고서 있음 {result.submitted}명 · <b>미제출 {result.participants - result.submitted}명</b>
                      {result.added !== result.participants - result.submitted && ` (새로 표시 ${result.added}명)`}
                    </li>
                    {result.unknown.length > 0 && <li>명단에서 찾지 못함(다시 확인해 주세요): {result.unknown.join(', ')}</li>}
                    {result.corrected.length > 0 && <li>학번과 이름이 맞지 않아 이름으로 찾음: {result.corrected.join(', ')}</li>}
                    {result.ambiguous.map((a) => (
                      <li key={a.name}>
                        이름이 같은 학생이 있습니다(<b>{a.name}</b>). 누구인지 눌러 골라 주세요:
                        <div className={styles.rosterGrid} style={{ marginTop: 4 }}>
                          {a.candidates.map((c) => {
                            const id = toStudentId(c);
                            const has = submitted.has(id);
                            const on = missing.indexOf(id) >= 0;
                            return (
                              <button
                                key={id}
                                type="button"
                                className={`${styles.rosterBtn} ${has ? styles.rosterDone : on ? styles.rosterOn : ''}`}
                                disabled={disabled || has || on}
                                onClick={() => set([...missing, id])}
                              >
                                {has ? '✔ ' : on ? '🙋 ' : ''}
                                {classTitle(c.grade, c.cls)} {c.num}번{has ? ' (보고서 있음)' : ''}
                              </button>
                            );
                          })}
                        </div>
                      </li>
                    ))}
                  </ul>
                </MessageBar>
              )}
            </div>
            <div>
              <Dropdown
                label="② 반 명단에서 눌러 고르기"
                options={classOptions}
                selectedKey={shownClass}
                onChange={(_, o) => o && setCls(String(o.key))}
                disabled={disabled}
              />
              <div className={styles.rosterGrid} role="group" aria-label="반 명단">
                {roster.map((s) => {
                  const id = toStudentId(s);
                  const has = submitted.has(id);
                  const on = !has && missing.indexOf(id) >= 0;
                  return (
                    <button
                      key={id}
                      type="button"
                      className={`${styles.rosterBtn} ${has ? styles.rosterDone : on ? styles.rosterOn : ''}`}
                      aria-pressed={on}
                      disabled={disabled || has}
                      title={has ? '보고서 파일이 있어 제출로 처리' : on ? '눌러서 미제출 표시 지우기' : '눌러서 미제출로 표시'}
                      onClick={() => toggle(id)}
                    >
                      {has ? '✔ ' : on ? '🙋 ' : ''}
                      {s.num} {s.name}
                    </button>
                  );
                })}
                {!roster.length && <span className={styles.muted}>이 반 학생 명단이 없습니다.</span>}
              </div>
              <p className={styles.muted} style={{ margin: '6px 0 0' }}>
                ✔ 초록 = 보고서 있음 · 🙋 주황 = 미제출로 표시함
              </p>
            </div>
          </div>
          {held.length > 0 && (
            <p className={styles.muted} style={{ margin: '8px 0 0' }}>
              미제출로 표시했던 {held.map(label).join(', ')} 학생은 이번 파일이 있어 제출로 셉니다. 그 파일을 빼거나 다른 반으로 옮기면 미제출 표시가 다시 살아납니다.
            </p>
          )}
          {eff.length > 0 && (
            <div style={{ marginTop: 10 }}>
              <b style={{ fontSize: 13 }}>미제출로 표시한 학생 {eff.length}명</b>{' '}
              <Link disabled={disabled} onClick={() => set([])}>
                표시 모두 지우기
              </Link>
              {groupList.map(([k, ids]) => (
                <p key={k} className={styles.chips} style={{ margin: '4px 0' }}>
                  <b style={{ fontSize: 13, marginRight: 4 }}>{classTitle(+k.split('-')[0], +k.split('-')[1])}</b>
                  {ids.map((id) => (
                    <span key={id} className={`${styles.tag} ${styles.chip} ${styles.missChip}`}>
                      {label(id)}
                      <button
                        type="button"
                        className={styles.chipX}
                        aria-label={`${label(id)} 미제출 표시 지우기`}
                        title="미제출 표시 지우기"
                        disabled={disabled}
                        onClick={() => toggle(id)}
                      >
                        ✕
                      </button>
                    </span>
                  ))}
                </p>
              ))}
            </div>
          )}
          {unread > 0 && (
            <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 8 } }}>
              학생을 알아보지 못했거나 반을 정하지 않은 파일이 {unread}개 있습니다. 그 파일을 낸 학생은 미제출로 잡힐 수 있으니 명단을 한 번 확인해 주세요.
            </MessageBar>
          )}
          <p className={styles.muted} style={{ margin: '8px 0 0' }}>
            예전에 이 활동 보고서를 낸 학생은 저장할 때 자동으로 뺍니다. 잘못 표시했으면 저장 직후 결과 화면에서 ✕로 바로 취소할 수 있고, 그 뒤에는 담임 선생님이 「학생별 제출 현황」에서 취소합니다.
          </p>
        </>
      )}
    </div>
  );
}
