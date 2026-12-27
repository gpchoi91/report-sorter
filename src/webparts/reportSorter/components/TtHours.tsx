import * as React from 'react';
import { MessageBarType } from '@fluentui/react';
import css from './TtMake.module.scss';
import { Graph, friendlyError } from '../services/graph';
import { IAppConfig, IAppData } from '../services/config';
import { saveBlob } from '../services/download';
import { loadSchedule } from '../services/scheduleSource';
import { buildHoursBook, readHoursBook, withJobs } from '../services/ttBook';
import { ITtDraft, ITtJob, classLoads, clsKey, clsName, draftFromSchedule, gradesOf, idleOf, isBlk, isJoin, jobsOf, newJobId, pairsOf, rangeText, staffOf, teacherHours, teachersOf } from '../services/ttMake';
import { BlockBadge } from './LookupView';
import { JobChip, Num, Pick, Seg, Switch, TtChange } from './TtParts';
import { TtAiFill, TtAiReview } from './TtAi';
import { TtRoster } from './TtRoster';
import { ITtAi } from './useTtAi';

const BLOCKS = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'].map((b) => ({ key: b, text: b }));
const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

interface IProps {
  draft: ITtDraft;
  change: TtChange;
  graph: Graph;
  config: IAppConfig;
  data: IAppData;
  ask: (message: string, okText?: string) => Promise<boolean>;
  tell: (text: string, type?: MessageBarType, more?: string[]) => void;
  /** 처음부터 펼칠 선생님(못 넣은 수업의 '시수 고치기') */
  open?: string;
  ai: ITtAi;
  /** 코파일럿이 읽은 것 가운데 체크한 것을 채운다 */
  applyAi: () => void;
  /** 모두 비울 때마다 바뀌는 번호(비운 뒤에 늦게 온 것을 넣지 않게) */
  era: () => number;
}

function JobEdit(props: { draft: ITtDraft; j: ITtJob; put: (j: ITtJob | undefined) => void }): React.ReactElement {
  const { draft, j, put } = props;
  const blk = isBlk(j) || !!j.rooms;
  const maxPair = Math.min(5, Math.floor(j.h / 2));
  const classes = Array.from({ length: draft.classes[j.g] || 0 }, (_, i) => ({ key: i + 1, text: `${i + 1}` }));
  return (
    <div className={css.job}>
      <div className={css.line}>
        <Seg items={gradesOf(draft).map((g) => ({ key: g, text: `${g}학년` }))} value={j.g} onChange={(g) => put({ ...j, g, cls: j.cls.filter((c) => c <= (draft.classes[g] || 0)) })} />
        <input type="text" aria-label="과목" placeholder="과목" value={j.sub} maxLength={12} style={{ width: 110 }} onChange={(e) => put({ ...j, sub: e.target.value.replace(/[_\s]/g, '') })} />
        <Seg
          items={[
            { key: 'cls', text: '반 수업' },
            { key: 'blk', text: '선택과목 묶음' }
          ]}
          value={blk ? 'blk' : 'cls'}
          onChange={(k) => put(k === 'blk' ? { ...j, cls: [], join: undefined, rooms: j.rooms || {} } : { ...j, blk: [], rooms: undefined, parts: undefined })}
        />
        <button type="button" className={`${css.text} ${css.push}`} onClick={() => put(undefined)}>
          이 수업 빼기
        </button>
      </div>
      <div className={css.line}>
        {blk ? (
          <Pick label="맡은 묶음" items={BLOCKS} value={j.blk} onChange={(l) => put({ ...j, blk: l.sort(), parts: undefined })} />
        ) : (
          <Pick label="맡은 반" items={classes} value={j.cls} onChange={(l) => put({ ...j, cls: l.sort((a, b) => a - b) })} />
        )}
        <span className={`${css.line} ${css.push}`}>
          {blk ? '한 묶음에' : '한 반에'} <Num label="한 주 시간" value={j.h} min={1} max={15} onChange={(h) => put({ ...j, h, parts: undefined })} /> 시간
        </span>
      </div>
      {(maxPair > 0 || (!blk && j.cls.length > 1)) && (
        <div className={css.line}>
          {maxPair > 0 && (
            <span className={css.line}>
              <Switch label="두 시간 이어서" on={pairsOf(j) > 0} onChange={(on) => put({ ...j, pair: on ? maxPair : undefined })} /> 두 시간 이어서
              {pairsOf(j) > 0 && maxPair > 1 && (
                <>
                  일주일에 <Num label="이어서 하는 횟수" value={pairsOf(j)} min={1} max={maxPair} onChange={(pair) => put({ ...j, pair })} /> 번
                </>
              )}
              {pairsOf(j) > 0 && j.h > pairsOf(j) * 2 && <span className={css.muted}>나머지 {j.h - pairsOf(j) * 2}시간은 다른 날</span>}
            </span>
          )}
          {!blk && j.cls.length > 1 && (
            <span className={css.line}>
              <Switch label="합반" on={!!j.join} onChange={(on) => put({ ...j, join: on || undefined })} /> 합반
              <span className={css.muted}>{j.join ? `${rangeText(j.cls)}반을 한꺼번에` : '고른 반을 한꺼번에 가르칠 때'}</span>
            </span>
          )}
        </div>
      )}
      {blk && pairsOf(j) > 0 && <span className={css.muted}>이 줄의 묶음 모두 이어서 하고, 같은 묶음의 다른 선생님 수업도 함께 이어집니다. 일부 묶음만이면 줄을 나눠 적으세요.</span>}
      {blk && j.blk.length > 0 && (
        <div className={css.line}>
          <span className={css.muted}>강의실</span>
          {j.blk.map((b) => (
            <span key={b} className={css.line} style={{ gap: 4 }}>
              <BlockBadge block={b} />
              <input type="text" aria-label={`${b} 묶음 강의실`} value={(j.rooms && j.rooms[b]) || ''} maxLength={10} style={{ width: 74 }} onChange={(e) => put({ ...j, rooms: { ...j.rooms, [b]: e.target.value.replace(/\s/g, '') } })} />
            </span>
          ))}
        </div>
      )}
    </div>
  );
}

export function TtHours(props: IProps): React.ReactElement {
  const { draft, change, tell } = props;
  const [by, setBy] = React.useState<'t' | 'c'>('t');
  const [find, setFind] = React.useState(props.open || '');
  const [open, setOpen] = React.useState<string | undefined>(props.open);
  const [busy, setBusy] = React.useState<string | undefined>();
  const [name, setName] = React.useState<{ was?: string; text: string } | undefined>();
  const file = React.useRef<HTMLInputElement>(null);
  const [roster, setRoster] = React.useState(false);
  /** 코파일럿 칸은 시수가 비었을 때 펼쳐 두고, 채워져 있으면 한 줄로 접어 둔다 */
  const ai = props.ai;
  const [aiOpen, setAiOpen] = React.useState(!draft.jobs.length || ai.files.length > 0 || !!ai.wish || !!ai.busy || !!ai.err);
  // 되돌려서 자료와 적은 말이 되살아나면 보이게 펼친다
  const held = ai.files.length > 0 || !!ai.wish;
  React.useEffect(() => {
    if (held) setAiOpen(true);
  }, [held]);
  const hand = React.useRef<HTMLDivElement>(null);
  /** 확인 화면을 닫은 뒤 적던 칸으로 돌아간다 */
  const backToWish = (): void => {
    setAiOpen(true);
    setTimeout(() => {
      const el = document.getElementById('tt-ai-wish');
      if (el) el.focus();
    });
  };

  const teachers = React.useMemo(() => staffOf(draft), [draft]);
  const total = teachers.reduce((a, t) => a + teacherHours(draft, t), 0);
  const grades = gradesOf(draft);
  const loads = React.useMemo(() => classLoads(draft), [draft]);
  const top = Math.max(20, ...teachers.map((t) => teacherHours(draft, t)));
  const q = find.trim();
  const shown = teachers.filter((t) => !q || t.indexOf(q) >= 0 || t === open || jobsOf(draft, t).some((j) => j.sub.indexOf(q) >= 0));

  const put = (id: string, j: ITtJob | undefined): void => change((d) => ({ ...d, jobs: j ? d.jobs.map((x) => (x.id === id ? j : x)) : d.jobs.filter((x) => x.id !== id) }));
  const addJob = (t: string): void => change((d) => ({ ...d, jobs: d.jobs.concat({ id: newJobId(), t, sub: (jobsOf(d, t)[0] || { sub: '' }).sub, g: (jobsOf(d, t)[0] || { g: 1 }).g, cls: [], blk: [], h: 1 }) }));

  const run = async (what: string, fn: () => Promise<void>): Promise<void> => {
    setBusy(what);
    try {
      await fn();
    } catch (e) {
      tell(`${what} 실패: ${friendlyError(e)}`, MessageBarType.error);
    } finally {
      setBusy(undefined);
    }
  };
  const fill = async (): Promise<void> => {
    if (draft.jobs.length && !(await props.ask('지금 적힌 시수와 짠 시간표를 지우고, 지금 쓰는 시간표에서 다시 가져올까요?\n못 하는 시간, 과목이 피할 시간, 지킬 것(함께 쓰는 곳), 점심은 그대로 둡니다. 정해진 수업과 교시 수, 반 수는 지금 시간표대로 바뀝니다.', '다시 가져오기'))) return;
    const era = props.era();
    await run('지금 시간표 가져오기', async () => {
      const s = await loadSchedule(props.graph, props.config, props.data);
      // 읽는 동안 모두 비웠으면 넣지 않는다
      if (props.era() !== era) return;
      const r = draftFromSchedule(s, draft);
      change(() => r.draft);
      setOpen(undefined);
      setFind('');
      tell(`지금 시간표에서 선생님 ${teachersOf(r.draft).length}명의 시수를 가져왔습니다. 새 학기에 달라진 것만 고치세요.`, MessageBarType.success, r.notes);
    });
  };
  const upload = async (f: File): Promise<void> => {
    const era = props.era();
    await run('엑셀 읽기', async () => {
      const r = await readHoursBook(f.name, await f.arrayBuffer(), draft);
      if (props.era() !== era) return;
      if (r.bad.length) {
        tell('엑셀에 고칠 곳이 있어 아직 넣지 않았습니다.', MessageBarType.warning, r.bad.slice(0, 12).concat(r.bad.length > 12 ? [`외 ${r.bad.length - 12}줄`] : []));
        return;
      }
      if (draft.jobs.length && !(await props.ask(`지금 적힌 시수를 지우고 엑셀의 ${r.jobs.length}줄로 바꿀까요?\n짠 시간표도 지워집니다.`, '바꾸기'))) return;
      if (props.era() !== era) return;
      change((d) => withJobs(d, r.jobs, r.names));
      const next = withJobs(draft, r.jobs, r.names);
      const idle = idleOf(next).length;
      tell(`엑셀에서 ${r.jobs.length}줄을 넣었습니다.${idle ? ` 시수가 빈 선생님이 ${idle}명 있습니다.` : ''}`, MessageBarType.success);
    });
  };
  const saveName = (): void => {
    if (!name) return;
    const to = name.text.replace(/\s/g, '');
    if (!to) return;
    // 그대로 누르면 바꾸지 않고 칸만 닫는다
    if (to === name.was) {
      setName(undefined);
      return;
    }
    if (teachers.indexOf(to) >= 0) {
      tell(`${to} 선생님이 이미 있습니다. 이름이 같은 분이면 뒤에 과목을 붙여 주세요. 예: ${to}(국어)`, MessageBarType.warning);
      return;
    }
    const was = name.was;
    if (was) {
      change((d) => {
        const no = { ...d.no };
        if (no[was]) {
          no[to] = no[was];
          delete no[was];
        }
        return { ...d, no, names: (d.names || []).map((t) => (t === was ? to : t)), jobs: d.jobs.map((j) => (j.t === was ? { ...j, t: to } : j)) };
      });
    } else change((d) => ({ ...d, names: (d.names || []).concat(to) }));
    // 바꾼 이름의 줄이 바로 보이게
    setFind(to);
    setOpen(to);
    setName(undefined);
  };

  const nameBox = (
    <span className={css.line}>
      <input type="text" autoFocus aria-label="선생님 이름" placeholder="선생님 이름" maxLength={12} value={name ? name.text : ''} style={{ width: 140 }} onChange={(e) => setName({ ...name, text: e.target.value })} onKeyDown={(e) => e.key === 'Enter' && !e.nativeEvent.isComposing && saveName()} />
      <button type="button" className={`${css.btn} ${css.pri}`} onClick={saveName}>
        {name && name.was ? '이름 바꾸기' : '더하기'}
      </button>
      <button type="button" className={css.btn} onClick={() => setName(undefined)}>
        취소
      </button>
    </span>
  );

  const pickBtn = (
    <button type="button" className={`${css.btn} ${css.pri} ${css.wide}`} disabled={!!busy || !!ai.busy} onClick={() => setRoster(true)}>
      👥 명단에서 선생님 고르기
    </button>
  );
  const rosterEl = roster && (
    <TtRoster
      graph={props.graph}
      config={props.config}
      data={props.data}
      have={teachers}
      close={() => setRoster(false)}
      add={(l) => {
        change((d) => ({ ...d, names: (d.names || []).concat(l) }));
        setRoster(false);
        setBy('t');
        setFind('');
        tell(`선생님 ${l.length}명을 넣었습니다. 표에서 '고치기'를 눌러 맡은 수업을 넣거나, 이름이 적힌 '엑셀 양식 받기'로 시수를 채워 올리세요.`, MessageBarType.success);
      }}
    />
  );
  const fromNow = (
    <button type="button" className={`${css.btn} ${css.wide}`} disabled={!!busy || !!ai.busy} onClick={() => void fill()}>
      {busy === '지금 시간표 가져오기' ? '가져오는 중…' : '🗓️ 지금 시간표 가져오기'}
    </button>
  );

  // 읽은 내용을 확인하는 동안에는 그것만 보여 준다(그 아래 시수와 헷갈리지 않게)
  if (ai.result)
    return (
      <TtAiReview
        ai={ai}
        apply={() => {
          props.applyAi();
          setAiOpen(false);
          setOpen(undefined);
          setFind('');
        }}
        done={backToWish}
      />
    );
  return (
    <>
      <div className={aiOpen ? `${css.cols} ${css.colsAi}` : `${css.stack} ${css.colsAi}`}>
        {aiOpen ? (
          <TtAiFill graph={props.graph} config={props.config} data={props.data} ai={ai} empty={!draft.jobs.length} ask={props.ask} byHand={() => hand.current && hand.current.scrollIntoView({ block: 'nearest' })} />
        ) : (
          <div className={`${css.ai} ${css.line}`}>
            <h3>✨ AI로 채우기</h3>
            <span className={css.muted}>자료를 올리거나 원하는 것을 말로 적으면 시수와 조건으로 정리해 줍니다.</span>
            <button type="button" className={`${css.btn} ${css.aiBtn} ${css.push}`} onClick={() => setAiOpen(true)}>
              열기
            </button>
          </div>
        )}
        <div className={css.side} ref={hand}>
          <div className={`${css.card} ${aiOpen ? '' : css.handRow}`}>
            <h3>직접 넣기</h3>
            <p className={css.muted}>AI 없이 쓰는 방법입니다.</p>
            {(aiOpen || !teachers.length) && pickBtn}
            <button type="button" className={`${css.btn} ${css.wide}`} disabled={!!busy || !!ai.busy} onClick={() => file.current && file.current.click()}>
              {busy === '엑셀 읽기' ? '읽는 중…' : '📊 엑셀로 올리기'}
            </button>
            <button
              type="button"
              className={`${css.btn} ${css.wide}`}
              disabled={!!busy}
              onClick={() => void run('엑셀 양식 받기', async () => {
                saveBlob(new Blob([await buildHoursBook(draft)], { type: XLSX }), '시간표 짜기 시수.xlsx');
              })}
            >
              엑셀 양식 받기
            </button>
            {!aiOpen && fromNow}
            <input
              ref={file}
              type="file"
              accept=".xlsx"
              hidden
              onChange={(e) => {
                const f = e.target.files && e.target.files[0];
                e.target.value = '';
                if (f) void upload(f);
              }}
            />
          </div>
          {aiOpen && (
            <div className={css.card}>
              <h3>지난 시간표에서 시작하고 싶다면</h3>
              <p className={css.muted} style={{ marginBottom: 0 }}>
                지금 쓰는 시간표의 선생님과 시수를 불러옵니다.
              </p>
              {fromNow}
            </div>
          )}
        </div>
      </div>
      {rosterEl}
      {!teachers.length ? (
        <div className={`${css.card} ${css.none}`}>
          <h3>아직 넣은 시수가 없습니다</h3>
          <p className={css.muted}>새 시간표는 빈 상태에서 시작합니다. 위에서 자료를 올리거나 명단에서 선생님을 골라 주세요.</p>
        </div>
      ) : (
      <div className={draft.jobs.length ? css.cols : undefined}>
        <div className={css.card}>
          <div className={css.line} style={{ marginBottom: 12 }}>
            <h3>{by === 't' ? '선생님별 시수' : '반별 시수'}</h3>
            <span className={css.muted}>
              {teachers.length}명, {total.toLocaleString()}시간
            </span>
            <span className={css.push}>{pickBtn}</span>
          </div>
          <div className={css.line} style={{ marginBottom: 12 }}>
            {by === 't' && <input type="text" aria-label="선생님 이름이나 과목 찾기" placeholder="🔎 선생님 이름이나 과목" value={find} style={{ width: 230, maxWidth: '100%' }} onChange={(e) => setFind(e.target.value)} />}
            <span className={css.push}>
              <Seg
                items={[
                  { key: 't', text: '선생님별' },
                  { key: 'c', text: '반별' }
                ]}
                value={by}
                onChange={setBy}
              />
            </span>
          </div>
          {by === 't' ? (
            <div className={css.scroll}>
              <table className={css.hours}>
                <thead>
                  <tr>
                    <th>선생님</th>
                    <th>맡은 수업</th>
                    <th>한 주 시간</th>
                    <th aria-label="고치기" />
                  </tr>
                </thead>
                <tbody>
                  {shown.map((t) => (
                    <React.Fragment key={t}>
                      <tr className={open === t ? css.rowOn : undefined}>
                        <td>{t}</td>
                        <td>
                          <span className={css.chips}>
                            {jobsOf(draft, t).map((j) => (
                              <JobChip key={j.id} j={j} />
                            ))}
                            {!jobsOf(draft, t).length && <span className={css.muted}>아직 수업이 없습니다</span>}
                          </span>
                        </td>
                        <td>
                          <span className={css.bar} style={{ '--w': `${Math.round((teacherHours(draft, t) / top) * 100)}%` } as React.CSSProperties}>
                            <i />
                            <span>
                              <b>{teacherHours(draft, t)}</b>시간
                            </span>
                          </span>
                        </td>
                        <td style={{ textAlign: 'right' }}>
                          <button type="button" className={css.btn} aria-expanded={open === t} aria-label={`${t} 선생님 시수 ${open === t ? '접기' : '고치기'}`} onClick={() => setOpen(open === t ? undefined : t)}>
                            {open === t ? '접기' : '고치기'}
                          </button>
                        </td>
                      </tr>
                      {open === t && (
                        <tr className={css.rowOn}>
                          <td colSpan={4} style={{ borderTop: 0, whiteSpace: 'normal', fontWeight: 400 }}>
                            <div className={css.edit}>
                              {jobsOf(draft, t).map((j) => (
                                <JobEdit key={j.id} draft={draft} j={j} put={(x) => put(j.id, x)} />
                              ))}
                              <div className={css.line} style={{ marginTop: 12 }}>
                                <button type="button" className={css.add} onClick={() => addJob(t)}>
                                  + 수업 더하기
                                </button>
                                {name && name.was === t ? (
                                  nameBox
                                ) : (
                                  <span className={css.push}>
                                    <button type="button" className={css.text} onClick={() => setName({ was: t, text: t })}>
                                      다른 선생님 이름으로 바꾸기
                                    </button>
                                    <button
                                      type="button"
                                      className={css.text}
                                      onClick={async () => {
                                        if (jobsOf(draft, t).length && !(await props.ask(`${t} 선생님과 맡은 수업 ${teacherHours(draft, t)}시간을 뺄까요?`, '빼기'))) return;
                                        change((d) => ({ ...d, names: (d.names || []).filter((x) => x !== t), jobs: d.jobs.filter((j) => j.t !== t) }));
                                        setOpen(undefined);
                                      }}
                                    >
                                      이 선생님 빼기
                                    </button>
                                  </span>
                                )}
                              </div>
                            </div>
                          </td>
                        </tr>
                      )}
                    </React.Fragment>
                  ))}
                </tbody>
              </table>
            </div>
          ) : (
            <div className={css.scroll}>
              <table className={css.hours}>
                <thead>
                  <tr>
                    <th>반</th>
                    <th>반 수업</th>
                    <th>한 주 시간</th>
                  </tr>
                </thead>
                <tbody>
                  {loads.map((x) => (
                    <tr key={clsKey(x.g, x.c)}>
                      <td>{clsName(x.g, x.c)}</td>
                      <td>
                        <span className={css.chips}>
                          {draft.jobs
                            .filter((j) => j.g === x.g && j.cls.indexOf(x.c) >= 0)
                            .map((j) => (
                              <span key={j.id} className={css.chip}>
                                <b>{j.sub}</b> {j.t} {j.h}{isJoin(j) ? ' 합반' : ''}
                              </span>
                            ))}
                        </span>
                      </td>
                      <td>
                        <Load have={x.have} need={x.need} />
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
          {by === 't' && (
            <div className={css.line} style={{ marginTop: 12 }}>
              {name && !name.was ? (
                nameBox
              ) : (
                <button type="button" className={css.add} onClick={() => setName({ text: '' })}>
                  + 선생님 더하기
                </button>
              )}
              {shown.length < teachers.length && (
                <span className={css.muted}>
                  {shown.length}명만 보이는 중 · 전체 {teachers.length}명
                </span>
              )}
            </div>
          )}
        </div>
        {draft.jobs.length > 0 && (
        <div className={css.side}>
          <div className={css.card}>
            <h3 style={{ marginBottom: 8 }}>반마다 시간이 맞는지</h3>
            {grades.map((g) => {
              const l = loads.filter((x) => x.g === g);
              const bad = l.filter((x) => x.have !== x.need);
              return (
                <div key={g} className={css.row}>
                  <span>
                    {g}학년 {l.length}개 반
                  </span>
                  <span className={css.push}>{bad.length ? <span className={css.badTag}>{bad.length}개 반이 안 맞음</span> : <Load have={l[0].have} need={l[0].need} />}</span>
                  {bad.length > 0 && (
                    <span className={css.muted} style={{ width: '100%' }}>
                      {bad
                        .slice(0, 5)
                        .map((x) => `${x.c}반 ${x.have < x.need ? `${x.need - x.have}시간 모자람` : `${x.have - x.need}시간 많음`}`)
                        .join(', ')}
                      {bad.length > 5 ? ` 외 ${bad.length - 5}개 반` : ''}
                    </span>
                  )}
                </div>
              );
            })}
            <p className={css.muted} style={{ marginBottom: 0 }}>
              정해진 수업(자율·동아리)과 선택과목까지 더해 셉니다. 모자란 만큼은 빈 시간으로 남습니다.
            </p>
          </div>
        </div>
        )}
      </div>
      )}
    </>
  );
}

function Load({ have, need }: { have: number; need: number }): React.ReactElement {
  return <span className={have === need ? css.okTag : css.badTag}>{have === need ? `${have}시간 ✓` : `${have}시간 / ${need}칸`}</span>;
}
