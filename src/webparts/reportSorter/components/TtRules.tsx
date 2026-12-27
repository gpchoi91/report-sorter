import * as React from 'react';
import css from './TtMake.module.scss';
import { DAYS } from '../services/schedule';
import { ITtDraft, ITtFixed, blocksOf, fixedAt, gradesOf, rangeText, shrinkLoss, slotKey, slotName, slotOf, slotsText, teachersOf, withClasses, withPeriods } from '../services/ttMake';
import { BlockBadge } from './LookupView';
import { Num, Pick, Switch, TtChange, Week } from './TtParts';

export function TtRules(props: { draft: ITtDraft; change: TtChange; ask: (message: string, okText?: string) => Promise<boolean> }): React.ReactElement {
  const { draft, change } = props;
  const teachers = React.useMemo(() => teachersOf(draft), [draft]);
  const [t, setT] = React.useState(Object.keys(draft.no).filter((x) => draft.no[x].length && teachers.indexOf(x) >= 0)[0] || teachers[0] || '');
  const who = teachers.indexOf(t) >= 0 ? t : teachers[0] || '';
  const no = draft.no[who] || [];
  const grades = gradesOf(draft);
  const mine = draft.jobs.filter((j) => j.t === who).map((j) => j.g);
  const setNo = (name: string, l: string[]): void => change((d) => ({ ...d, no: { ...d.no, [name]: l } }));
  const rule = (r: Partial<ITtDraft['rules']>): void => change((d) => ({ ...d, rules: { ...d.rules, ...r } }));
  const [fix, setFix] = React.useState<number | undefined>();
  const [room, setRoom] = React.useState<number | undefined>();
  const subs = React.useMemo(() => draft.jobs.map((j) => j.sub).filter((x, i, l) => !!x && l.indexOf(x) === i).sort((a, b) => a.localeCompare(b, 'ko')), [draft.jobs]);
  const putFix = (i: number, f: ITtFixed | undefined): void => change((d) => ({ ...d, fixed: f ? d.fixed.map((x, k) => (k === i ? f : x)) : d.fixed.filter((_, k) => k !== i) }));
  const putRoom = (i: number, r: ITtDraft['rooms'][number] | undefined): void => change((d) => ({ ...d, rooms: r ? d.rooms.map((x, k) => (k === i ? r : x)) : d.rooms.filter((_, k) => k !== i) }));
  /** 교시 수·반 수 바꾸기: 줄여서 함께 지워지는 것이 있으면 먼저 묻는다 */
  const resize = async (what: string, fn: (d: ITtDraft) => ITtDraft): Promise<void> => {
    const loss = shrinkLoss(draft, fn(draft));
    if (loss && !(await props.ask(`${what} 줄이면 ${loss}도 함께 지워집니다. 다시 늘려도 돌아오지 않습니다. 줄일까요?`, '줄이기'))) return;
    change(fn);
  };
  const off = Object.keys(draft.no).filter((x) => draft.no[x].length && teachers.indexOf(x) >= 0).sort((a, b) => a.localeCompare(b, 'ko'));

  return (
    <div className={`${css.cols} ${css.colsHalf}`}>
      <div className={css.card}>
        <h3>수업을 못 하는 시간</h3>
        <p className={css.muted}>선생님을 고르고 칸을 누르면 ✕가 됩니다. 요일 이름을 누르면 그날 전체가 바뀝니다. 시간강사 선생님이 안 나오시는 요일도 이렇게 넣습니다.</p>
        {!teachers.length ? (
          <p>1. 시수에서 선생님을 먼저 채워 주세요.</p>
        ) : (
          <>
            <div className={css.line} style={{ marginBottom: 12 }}>
              <select aria-label="선생님" value={who} onChange={(e) => setT(e.target.value)} style={{ minWidth: 170 }}>
                {teachers.map((x) => (
                  <option key={x} value={x}>
                    {x} 선생님
                  </option>
                ))}
              </select>
              <span className={css.pick}>
                {DAYS.map((x, q) => {
                  const day = Array.from({ length: draft.periods[q] }, (_, i) => slotKey(q, i + 1));
                  const all = day.length > 0 && day.every((s) => no.indexOf(s) >= 0);
                  return (
                    <button key={x} type="button" aria-pressed={all} aria-label={`${x}요일 전체`} disabled={!day.length} onClick={() => setNo(who, no.filter((s) => day.indexOf(s) < 0).concat(all ? [] : day))}>
                      {x}
                    </button>
                  );
                })}
              </span>
            </div>
            <Week
              draft={draft}
              cell={(s) => {
                const f = mine.map((g) => fixedAt(draft, g, s)).find((x) => !!x);
                const on = no.indexOf(s) >= 0;
                return {
                  tone: on ? css.wNo : f ? css.wOff : '',
                  body: on ? '✕' : f ? f.name : '',
                  label: `${slotName(s)} ${on ? '못 함' : '할 수 있음'}`,
                  pressed: on,
                  onClick: () => setNo(who, on ? no.filter((x) => x !== s) : no.concat(s))
                };
              }}
            />
            <div style={{ marginTop: 14 }}>
              {off.map((x) => (
                <div key={x} className={`${css.row} ${x === who ? css.rowOn : ''}`}>
                  <button type="button" className={css.text} style={{ fontWeight: 700, fontSize: 14 }} onClick={() => setT(x)}>
                    {x}
                  </button>
                  <span>{slotsText(draft, draft.no[x])}</span>
                  <button type="button" className={`${css.text} ${css.push}`} aria-label={`${x} 선생님 못 하는 시간 지우기`} onClick={() => setNo(x, [])}>
                    지우기
                  </button>
                </div>
              ))}
            </div>
          </>
        )}
      </div>
      <div className={css.side}>
        <div className={css.card}>
          <h3>지킬 것</h3>
          <p className={css.muted}>처음부터 이렇게 켜져 있습니다. 바꿀 것만 바꾸세요. 겹침과 못 하는 시간은 늘 막습니다.</p>
          <div className={css.row}>
            <span>한 반에 같은 과목은 하루 한 번만</span>
            <span className={css.push}>
              <Switch label="한 반에 같은 과목은 하루 한 번만" on={draft.rules.once} onChange={(once) => rule({ once })} />
            </span>
          </div>
          <div className={css.row}>
            <span>한 분이 하루에 많아도</span>
            <span className={`${css.line} ${css.push}`}>
              <Num label="하루에 많아도" value={draft.rules.maxDay} min={1} max={7} onChange={(maxDay) => rule({ maxDay })} /> 시간
            </span>
          </div>
          <div className={css.row}>
            <span>쉬지 않고 많아도</span>
            <span className={`${css.line} ${css.push}`}>
              <Num label="쉬지 않고 많아도" value={draft.rules.maxRun} min={1} max={7} onChange={(maxRun) => rule({ maxRun })} /> 시간
            </span>
          </div>
          {draft.rooms.map((r, i) => (
            <React.Fragment key={i}>
              <div className={css.row}>
                <span>
                  {r.name || '(이름 없음)'}: 같은 시간에 많아도
                  <button type="button" className={css.text} aria-expanded={room === i} onClick={() => setRoom(room === i ? undefined : i)}>
                    {room === i ? '접기' : `과목 ${r.subs.length}개 고치기`}
                  </button>
                </span>
                <span className={`${css.line} ${css.push}`}>
                  <Num label={`${r.name} 같은 시간에`} value={r.max} min={1} max={20} onChange={(max) => putRoom(i, { ...r, max })} /> 개 반
                </span>
              </div>
              {room === i && (
                <div className={css.stack} style={{ paddingBottom: 12 }}>
                  <span className={css.line}>
                    <input type="text" aria-label="함께 쓰는 곳 이름" placeholder="보기: 과학실" value={r.name} maxLength={10} style={{ width: 130 }} onChange={(e) => putRoom(i, { ...r, name: e.target.value })} />
                    <button
                      type="button"
                      className={css.text}
                      onClick={() => {
                        putRoom(i, undefined);
                        setRoom(undefined);
                      }}
                    >
                      이 줄 지우기
                    </button>
                  </span>
                  <span className={css.muted}>여기를 쓰는 과목을 모두 고르세요.</span>
                  <Pick label="쓰는 과목" items={subs.map((x) => ({ key: x, text: x }))} value={r.subs} onChange={(l) => putRoom(i, { ...r, subs: l })} />
                </div>
              )}
            </React.Fragment>
          ))}
          <div className={css.row}>
            <span>1교시와 마지막 교시를 고르게 나누기</span>
            <span className={css.push}>
              <Switch label="1교시와 마지막 교시를 고르게 나누기" on={draft.rules.even} onChange={(even) => rule({ even })} />
            </span>
          </div>
          <button
            type="button"
            className={css.add}
            onClick={() => {
              setRoom(draft.rooms.length);
              change((d) => ({ ...d, rooms: d.rooms.concat({ name: '', subs: [], max: 1 }) }));
            }}
          >
            + 함께 쓰는 곳 더하기
          </button>
        </div>
        <div className={css.card}>
          <h3 style={{ marginBottom: 8 }}>시간이 정해진 수업</h3>
          {draft.fixed.map((f, i) => (
            <React.Fragment key={i}>
              <div className={css.row}>
                <b>{f.name || '(이름 없음)'}</b>
                <span>
                  {f.grades.length === grades.length ? '모든 반' : `${rangeText(f.grades)}학년`} {DAYS[f.day]}요일 {f.period}교시
                </span>
                <button type="button" className={`${css.text} ${css.push}`} aria-expanded={fix === i} onClick={() => setFix(fix === i ? undefined : i)}>
                  {fix === i ? '접기' : '고치기'}
                </button>
              </div>
              {fix === i && (
                <div className={css.line} style={{ paddingBottom: 12 }}>
                  <input type="text" aria-label="이름" placeholder="보기: 자율" value={f.name} maxLength={10} style={{ width: 110 }} onChange={(e) => putFix(i, { ...f, name: e.target.value.trim() })} />
                  <select aria-label="요일과 교시" value={slotKey(f.day, f.period)} onChange={(e) => putFix(i, { ...f, day: slotOf(e.target.value).d, period: slotOf(e.target.value).p })}>
                    {draft.periods.map((n, q) =>
                      Array.from({ length: n }, (_, k) => slotKey(q, k + 1)).map((s) => (
                        <option key={s} value={s}>
                          {slotName(s)}
                        </option>
                      ))
                    )}
                  </select>
                  <Pick label="학년" items={grades.map((g) => ({ key: g, text: `${g}학년` }))} value={f.grades} onChange={(l) => l.length && putFix(i, { ...f, grades: l.sort() })} />
                  <button
                    type="button"
                    className={css.text}
                    onClick={() => {
                      putFix(i, undefined);
                      setFix(undefined);
                    }}
                  >
                    지우기
                  </button>
                </div>
              )}
            </React.Fragment>
          ))}
          <div className={css.row}>
            <button
              type="button"
              className={css.add}
              onClick={() => {
                setFix(draft.fixed.length);
                change((d) => ({ ...d, fixed: d.fixed.concat({ name: '', day: 0, period: 1, grades: gradesOf(d) }) }));
              }}
            >
              + 더하기
            </button>
          </div>
        </div>
        {(draft.avoid || []).length > 0 && (
          <div className={css.card}>
            <h3 style={{ marginBottom: 8 }}>과목이 피할 시간</h3>
            {(draft.avoid || []).map((a, i) => (
              <div key={`${a.g}${a.sub}`} className={css.row}>
                <b>
                  {a.g}학년 {a.sub}
                </b>
                <span>{slotsText(draft, a.slots)}</span>
                <button type="button" className={`${css.text} ${css.push}`} aria-label={`${a.g}학년 ${a.sub} 피할 시간 지우기`} onClick={() => change((d) => ({ ...d, avoid: (d.avoid || []).filter((_, k) => k !== i) }))}>
                  지우기
                </button>
              </div>
            ))}
          </div>
        )}
        <div className={css.card}>
          <h3 style={{ marginBottom: 8 }}>
            함께 움직이는 선택과목 <span className={css.muted}>시수에서 채웠습니다</span>
          </h3>
          {grades.map((g) => {
            const l = blocksOf(draft, g);
            if (!l.length) return null;
            const h = l.map((x) => x.h);
            const n = l.map((x) => x.n);
            const same = (a: number[]): string => (Math.min(...a) === Math.max(...a) ? `${a[0]}` : `${Math.min(...a)}~${Math.max(...a)}`);
            return (
              <div key={g} className={css.row}>
                <b>{g}학년</b>
                {l.map((x) => (
                  <BlockBadge key={x.b} block={x.b} />
                ))}
                <span className={css.muted}>
                  묶음마다 {same(h)}시간, {same(n)}개 수업이 같은 시간에
                  {l.some((x) => x.pair > 0) ? ` · ${l.filter((x) => x.pair > 0).map((x) => x.b).join(', ')}는 두 시간 이어서` : ''}
                </span>
              </div>
            );
          })}
          {!grades.some((g) => blocksOf(draft, g).length) && <p className={css.muted}>선택과목 묶음이 없습니다.</p>}
        </div>
        <div className={css.card}>
          <h3 style={{ marginBottom: 8 }}>교시 수, 점심, 반 수</h3>
          <div className={css.row}>
            {DAYS.map((x, q) => (
              <span key={x} className={css.line} style={{ gap: 5 }}>
                {x} <Num label={`${x}요일 교시 수`} value={draft.periods[q]} min={0} max={8} onChange={(n) => void resize(`${x}요일을 ${n}교시로`, (d) => withPeriods(d, q, n))} />
              </span>
            ))}
          </div>
          <div className={css.row}>
            점심은 <Num label="점심 앞 교시" value={draft.lunch} min={1} max={7} onChange={(lunch) => change((d) => ({ ...d, lunch }))} /> 교시 뒤
            <span className={css.muted}>이어서 하는 수업은 점심을 사이에 두지 않습니다.</span>
          </div>
          <div className={css.row}>
            {[1, 2, 3].map((g) => (
              <span key={g} className={css.line} style={{ gap: 5 }}>
                {g}학년 <Num label={`${g}학년 반 수`} value={draft.classes[g] || 0} min={0} max={20} onChange={(n) => void resize(`${g}학년을 ${n}개 반으로`, (d) => withClasses(d, g, n))} /> 반
              </span>
            ))}
          </div>
        </div>
      </div>
    </div>
  );
}
