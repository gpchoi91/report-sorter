import * as React from 'react';
import { MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField, Link } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { friendlyError } from '../services/graph';
import { appHomonyms, appTeacherNames, homonymLinks } from '../services/names';
import { isoDate } from '../services/dates';
import { audit } from '../services/audit';
import { featureLink } from '../services/enrollment';
import { dueLabel } from '../services/circular';
import { useConfirm } from './Confirm';
import { Segment } from './LookupView';
import { idLabel } from '../services/myClass';
import { currentSchoolYear } from '../services/classify';
import { featureState } from '../services/config';
import { RESOLVE_NOTE, resolveTeacher } from '../services/myClassSend';
import {
  ISetukPerson,
  SetukStore,
  doneOf,
  ISetukRequest,
  ISetukState,
  SETUK_KIND_LABEL,
  SetukKind,
  isOverdue,
  itemKey,
  myPart,
  newSetukId,
  personProgress,
  requestProgress,
  setukDoneHtml,
  setukRequestHtml,
  waitingPeople
} from '../services/setuk';
import type { IMyClassCtx, IMyClassProps } from './MyClassView';
import { SchedNote } from './MyClassView';

/** 한 학년도 요청을 다 읽는다(그보다 많으면 오래된 것은 '더 있음' 안내) */
const LIMIT = 400;

/** 요청 폴더 이름(YYYYMMDD-…)이 이 학년도(3/1~다음 해 2월 말)인지 */
export function inSchoolYear(folderName: string, year: number): boolean {
  const d = folderName.slice(0, 8);
  return /^\d{8}$/.test(d) && d >= `${year}0301` && d < `${year + 1}0301`;
}

/** ISO 시각 → 이 기기 날짜 'M/D'(UTC 날짜로 하루 밀리지 않게) */
export function localDay(iso: string): string {
  const t = new Date(iso);
  return isNaN(t.getTime()) ? iso.slice(5, 10) : `${t.getMonth() + 1}/${t.getDate()}`;
}

function addDays(iso: string, n: number): string {
  const [y, m, d] = iso.split('-').map(Number);
  const t = new Date(y, m - 1, d + n);
  const p = (x: number): string => (x < 10 ? `0${x}` : String(x));
  return `${t.getFullYear()}-${p(t.getMonth() + 1)}-${p(t.getDate())}`;
}

const lower = (s?: string): string => (s || '').trim().toLowerCase();

// ---------------------------------------------------------------- 담임: 보내기·현황

export function MyClassSetuk({ ctx }: { ctx: IMyClassCtx }): React.ReactElement {
  const { data, graph, hr } = ctx;
  const store = React.useMemo(() => new SetukStore(ctx.graph, ctx.data.settingsLoc), [graph, data.settingsLoc]);
  const [list, setList] = React.useState<ISetukState[] | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [failed, setFailed] = React.useState(0);
  const [more, setMore] = React.useState(false);
  const [writing, setWriting] = React.useState(false);
  const [sentMsg, setSentMsg] = React.useState<{ type: MessageBarType; text: string } | undefined>();
  const seq = React.useRef(0);
  const load = React.useCallback(() => {
    const my = ++seq.current;
    setErr(undefined);
    setList(undefined);
    store
      // 이 반 요청은 보낸 분이 아니어도(담임 교체·공동 담임) 지금 담임이 본다
      .list(
        LIMIT,
        (n) => inSchoolYear(n, ctx.year),
        (r) => r.grade === hr.grade && r.cls === hr.cls
      )
      .then((r) => {
        if (my !== seq.current) return; // 반을 바꾼 뒤 늦게 온 응답
        setFailed(r.failed);
        setMore(r.more);
        setList(r.items);
      })
      .catch((e) => my === seq.current && setErr(friendlyError(e)));
  }, [store, hr.grade, hr.cls, ctx.year]);
  React.useEffect(load, [load]);
  React.useEffect(() => {
    ctx.needTeachers();
  }, []);
  return (
    <>
      {!writing && (
        <div className={styles.filterRow}>
          <PrimaryButton
            text="✏️ 새 세특 요청"
            onClick={() => {
              setSentMsg(undefined);
              setWriting(true);
            }}
          />
          <span className={styles.spacer} />
          <button type="button" className={styles.linkBtn} onClick={load}>
            🔄 새로 고침
          </button>
        </div>
      )}
      {sentMsg && !writing && (
        <MessageBar messageBarType={sentMsg.type} isMultiline onDismiss={() => setSentMsg(undefined)}>
          {sentMsg.text}
        </MessageBar>
      )}
      {writing && (
        <NewRequest
          ctx={ctx}
          onCancel={() => setWriting(false)}
          onSent={(m) => {
            setWriting(false);
            setSentMsg(m);
            load();
          }}
        />
      )}
      {more && !writing && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline>
          이 학년도 요청이 많아 최근 {LIMIT}개만 보입니다.
        </MessageBar>
      )}
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          세특 요청을 읽지 못했습니다. {err} <Link onClick={load}>다시 시도</Link>
        </MessageBar>
      )}
      {failed > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          요청 {failed}개를 읽다가 오류가 나 빠졌습니다. 잠시 뒤 새로 고쳐 주세요.
        </MessageBar>
      )}
      {!list && !err && <Spinner size={SpinnerSize.large} label="보낸 세특 요청을 불러오는 중..." />}
      {list && list.length === 0 && !writing && !err && (
        <div className={styles.empty}>
          <div className={styles.emptyIcon}>✍️</div>
          <p>아직 보낸 세특 요청이 없습니다. 새 세특 요청으로 교과·동아리 선생님께 작성을 부탁해 보세요.</p>
        </div>
      )}
      {list &&
        !writing &&
        list.map((s) => (
          <RequestCard
            key={s.r.id}
            ctx={ctx}
            s={s}
            onChange={(next) => setList((cur) => (cur || []).map((x) => (x.r.id === next.r.id ? next : x)))}
            onRemoved={() => setList((cur) => (cur || []).filter((x) => x.r.id !== s.r.id))}
          />
        ))}
    </>
  );
}

function NewRequest(props: { ctx: IMyClassCtx; onCancel: () => void; onSent: (m: { type: MessageBarType; text: string }) => void }): React.ReactElement {
  const { ctx } = props;
  const { data, graph, students, hr } = ctx;
  const [kind, setKind] = React.useState<SetukKind>('과세특');
  const [due, setDue] = React.useState(addDays(isoDate(), 14));
  const [note, setNote] = React.useState('');
  const [off, setOff] = React.useState<{ [k: string]: boolean }>({});
  const [busy, setBusy] = React.useState<string | undefined>();
  const [result, setResult] = React.useState<{ type: MessageBarType; text: string } | undefined>();
  const [ask, askEl] = useConfirm();
  const nameOf: { [id: string]: string } = {};
  students.forEach((s) => (nameOf[s.id] = s.name));
  const all = ctx.classList;
  const wantKind = kind === '과세특' ? 'subject' : 'club';
  const people = all.map((t) => ({ ...t, duties: t.duties.filter((d) => d.kind === wantKind) })).filter((t) => t.duties.length > 0);
  const hom = React.useMemo(() => appHomonyms(data, ctx.teacherNames), [data, ctx.teacherNames]);
  const names = React.useMemo(() => appTeacherNames(data).concat(ctx.teacherNames), [data, ctx.teacherNames]);
  const links = homonymLinks(data.settings);
  const myMail = lower(data.me.mail || data.me.userPrincipalName);
  const rows = people.map((t) => ({
    t,
    r: ctx.teachers ? resolveTeacher(t.name, t.email, { teachers: ctx.teachers, hom, names, homerooms: data.homerooms, links, allowShared: false }) : undefined
  }));
  const key = (n: string, e?: string): string => lower(e || n);
  const chosen = rows.filter((x) => !off[key(x.t.name, x.t.email)] && x.r && x.r.state === 'ok');
  // 시범 운영(관리자만) 중에는 받는 선생님이 앱을 못 열어 완료를 남길 수 없다
  const closed = featureState(data.settings, 'myclass').mode !== 'all';
  const send = async (): Promise<void> => {
    if (!chosen.length) return;
    if (due < isoDate()) {
      setResult({ type: MessageBarType.warning, text: '마감일이 오늘보다 앞입니다. 날짜를 확인해 주세요.' });
      return;
    }
    const whoList = chosen.map((x) => x.t.name);
    if (
      !(await ask(
        `${kind} 작성 요청을 ${chosen.length}분께 보냅니다.\n• 받는 분: ${whoList.slice(0, 50).join(', ')}${whoList.length > 50 ? ` 외 ${whoList.length - 50}분` : ''}\n• 마감: ${dueLabel(due)}\n• 한 분씩 1:1 채팅으로 갑니다.`,
        '요청 보내기'
      ))
    )
      return;
    setBusy('저장하는 중...');
    setResult(undefined);
    // 같은 계정이 두 줄로 잡히면(드묾) 하나로 합친다
    const to: ISetukPerson[] = [];
    for (const x of chosen) {
      const t = x.r!.list[0];
      const items = x.t.duties.map((d) => ({ key: itemKey(d.subject, d.label), subject: d.subject, label: d.label, students: d.students.map((id) => ({ id, name: nameOf[id] || '' })) }));
      const same = to.find((p) => p.id === t.id);
      if (same) items.forEach((it) => !same.items.some((y) => y.key === it.key) && same.items.push(it));
      else to.push({ id: t.id, name: t.name, email: lower(t.email), items });
    }
    const r: ISetukRequest = {
      id: newSetukId(myMail),
      kind,
      grade: hr.grade,
      cls: hr.cls,
      by: ctx.myName,
      byEmail: myMail,
      byId: data.me.id,
      at: new Date().toISOString(),
      due,
      note: note.trim() || undefined,
      to
    };
    const store = new SetukStore(ctx.graph, ctx.data.settingsLoc);
    try {
      await store.create(r);
    } catch (e) {
      setBusy(undefined);
      setResult({ type: MessageBarType.error, text: `요청을 저장하지 못했습니다. ${friendlyError(e)}` });
      return;
    }
    let ok = 0;
    const failed: string[] = [];
    const link = featureLink(ctx.appLink, `myclass:setuk:${r.id}`);
    for (let i = 0; i < to.length; i++) {
      const p = to[i];
      if (lower(p.email) === myMail || p.id === data.me.id) {
        ok++;
        continue;
      }
      setBusy(`보내는 중... (${i + 1}/${to.length})`);
      try {
        await graph.sendOneOnOne(data.me.id, p.id, setukRequestHtml({ r, p, appName: ctx.appName, link }));
        ok++;
      } catch (e) {
        failed.push(`${p.name}(${friendlyError(e)})`);
      }
    }
    audit('myclass', `세특 요청(${kind})`, ok, `${hr.grade}-${hr.cls}`);
    setBusy(undefined);
    // 저장한 요청은 다시 보내지 않게 폼을 닫는다(못 보낸 분은 현황의 '다시 알리기')
    props.onSent(
      failed.length
        ? { type: MessageBarType.warning, text: `요청은 저장했고 ${ok}분께 보냈습니다. 보내지 못한 분: ${failed.join(', ')}. 아래 현황의 '아직인 분께 다시 알리기'로 다시 보낼 수 있습니다.` }
        : { type: MessageBarType.success, text: `${kind} 작성 요청을 ${ok}분께 보냈습니다.` }
    );
  };
  return (
    <div className={styles.section}>
      {askEl}
      <div className={styles.sectionTitle}>✏️ 새 세특 요청 — {hr.grade}학년 {hr.cls}반</div>
      <Segment
        items={[
          { key: '과세특', text: '📘 교과(과세특)' },
          { key: '동아리', text: '🎨 동아리' }
        ]}
        value={kind}
        onChange={(v) => {
          setKind(v);
          setOff({});
        }}
      />
      <p className={styles.muted} style={{ margin: '6px 0' }}>
        {SETUK_KIND_LABEL[kind]} 작성을 부탁합니다. 선생님마다 맡은 우리 반 학생 명단이 함께 갑니다.
      </p>
      <div className={styles.filterRow} style={{ alignItems: 'flex-end' }}>
        <TextField label="마감일" type="date" value={due} onChange={(_, v) => setDue(v || due)} styles={{ root: { width: 170 } }} />
      </div>
      <TextField label="부탁 말씀(선택)" multiline rows={2} value={note} onChange={(_, v) => setNote((v || '').slice(0, 1000))} placeholder="예: 학생별 500자 안팎으로 부탁드립니다." />
      <div className={styles.sectionTitle} style={{ marginTop: 10 }}>
        받는 선생님 {chosen.length}분
      </div>
      {!ctx.teachers && <Spinner size={SpinnerSize.small} label="선생님 계정을 찾는 중..." />}
      {ctx.teachers && people.length === 0 && (
        <p className={styles.muted}>
          {kind === '동아리' ? '우리 반 학생의 동아리 편성이 없습니다. 관리자가 ⚙️ 관리 › 우리 반 자료에서 동아리 편성을 올려야 합니다.' : '우리 반 학생이 듣는 수업을 찾지 못했습니다.'}
        </p>
      )}
      {ctx.teachers && (
        <div className={styles.enPending}>
          {rows.map(({ t, r }) => {
            const k = key(t.name, t.email);
            const can = !!r && r.state === 'ok';
            return (
              <label key={k} className={styles.enCheck} style={{ flexWrap: 'wrap' }}>
                <input type="checkbox" checked={can && !off[k]} disabled={!can} onChange={(e) => setOff({ ...off, [k]: !e.target.checked })} />
                <b>{t.name}</b>
                <span className={styles.muted}>
                  {' '}
                  · {t.duties.map((d) => `${d.subject} ${d.students.length}명`).join(', ')}
                  {r && r.state !== 'ok' ? ` (${RESOLVE_NOTE[r.state]}: 관리 › 같은 이름 선생님에서 계정을 연결하면 보낼 수 있습니다)` : ''}
                </span>
              </label>
            );
          })}
        </div>
      )}
      {kind === '과세특' && <SchedNote ctx={ctx} />}
      {closed && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ text: { textAlign: 'left' } }}>
          지금 우리 반 기능이 모든 선생님께 열려 있지 않아, 받는 선생님이 앱에서 &apos;작성 완료&apos;를 누를 수 없습니다. 관리자가 ⚙️ 관리 › 기능 켜기·끄기에서 우리 반을 &apos;모든 선생님&apos;으로 연 뒤 보낼 수 있습니다.
        </MessageBar>
      )}
      {result && (
        <MessageBar messageBarType={result.type} isMultiline onDismiss={() => setResult(undefined)}>
          {result.text}
        </MessageBar>
      )}
      <div className={styles.row} style={{ marginTop: 8, gap: 8 }}>
        <PrimaryButton text={busy || `✍️ ${chosen.length}분께 요청 보내기`} disabled={!!busy || !chosen.length || closed} onClick={() => send()} />
        <button type="button" className={styles.folderBtn} disabled={!!busy} onClick={props.onCancel}>
          닫기
        </button>
      </div>
    </div>
  );
}

function RequestCard(props: { ctx: IMyClassCtx; s: ISetukState; onChange: (s: ISetukState) => void; onRemoved: () => void }): React.ReactElement {
  const { ctx, s } = props;
  const { r } = s;
  const [busy, setBusy] = React.useState<string | undefined>();
  const [msg, setMsg] = React.useState<{ type: MessageBarType; text: string } | undefined>();
  const [open, setOpen] = React.useState(false);
  const [ask, askEl] = useConfirm();
  const pr = requestProgress(s);
  const store = new SetukStore(ctx.graph, ctx.data.settingsLoc);
  const over = isOverdue(r);
  const refresh = async (): Promise<void> => {
    const fresh = await store.reload(r.id);
    if (fresh) props.onChange(fresh);
  };
  const remind = async (): Promise<void> => {
    setMsg(undefined);
    const fresh = (await store.reload(r.id).catch(() => undefined)) || s;
    const wait = waitingPeople(fresh, ctx.data.me.id);
    if (!wait.length) {
      setMsg({ type: MessageBarType.info, text: '모두 작성을 마쳐 다시 알릴 분이 없습니다.' });
      props.onChange(fresh);
      return;
    }
    const wn = wait.map((p) => p.name);
    if (!(await ask(`아직 다 쓰지 않은 ${wait.length}분께 다시 알립니다.\n• 받는 분: ${wn.slice(0, 50).join(', ')}${wn.length > 50 ? ` 외 ${wn.length - 50}분` : ''}`, '다시 알리기'))) return;
    let ok = 0;
    const failed: string[] = [];
    const link = featureLink(ctx.appLink, `myclass:setuk:${r.id}`);
    for (let i = 0; i < wait.length; i++) {
      const p = wait[i];
      setBusy(`보내는 중... (${i + 1}/${wait.length})`);
      const d = doneOf(fresh, p.email);
      try {
        await ctx.graph.sendOneOnOne(ctx.data.me.id, p.id, setukRequestHtml({ r: fresh.r, p, appName: ctx.appName, link, remind: true, doneKeys: d ? Object.keys(d.items) : [] }));
        ok++;
      } catch (e) {
        failed.push(`${p.name}(${friendlyError(e)})`);
      }
    }
    try {
      props.onChange(await store.patch(r.id, (l) => ({ ...l, reminded: (l.reminded || []).concat(new Date().toISOString()) })));
    } catch {
      /* 기록만 못 남김 */
    }
    audit('myclass', '세특 다시 알리기', ok, `${r.grade}-${r.cls}`);
    setBusy(undefined);
    setMsg(failed.length ? { type: MessageBarType.warning, text: `${ok}분께 보냈습니다. 보내지 못한 분: ${failed.join(', ')}` } : { type: MessageBarType.success, text: `${ok}분께 다시 알렸습니다.` });
  };
  const toggleClose = async (): Promise<void> => {
    setBusy(r.closed ? '다시 여는 중...' : '마감하는 중...');
    try {
      props.onChange(await store.patch(r.id, (l) => ({ ...l, closed: !l.closed })));
    } catch (e) {
      setMsg({ type: MessageBarType.error, text: friendlyError(e) });
    } finally {
      setBusy(undefined);
    }
  };
  const remove = async (): Promise<void> => {
    if (!(await ask('이 세특 요청을 지웁니다.\n• 받은 선생님의 완료 기록도 함께 지워지고 되살릴 수 없습니다.', '지우기'))) return;
    setBusy('지우는 중...');
    try {
      await store.remove(r.id);
      audit('myclass', '세특 요청 지우기', 1, r.id);
      props.onRemoved();
    } catch (e) {
      setMsg({ type: MessageBarType.error, text: friendlyError(e) });
      setBusy(undefined);
    }
  };
  return (
    <div className={styles.section}>
      {askEl}
      <div className={styles.row} style={{ alignItems: 'center', flexWrap: 'wrap', gap: 8 }}>
        <b style={{ fontSize: 15 }}>
          {r.kind === '동아리' ? '🎨' : '📘'} {r.kind}
        </b>
        {r.due && <span className={over ? styles.badText : styles.muted}>마감 {dueLabel(r.due)}{over ? ' · 지남' : ''}</span>}
        {r.closed && <span className={styles.tag}>마감함</span>}
        <span className={styles.muted}>
          {r.by} 선생님 · 보낸 날 {localDay(r.at)}
        </span>
        <span className={styles.spacer} />
        <b>
          {pr.people}분 중 {pr.peopleDone}분 완료
        </b>
        <span className={styles.muted}>
          (과목 {pr.done}/{pr.total})
        </span>
      </div>
      <div className={styles.pollBar} style={{ marginTop: 6 }} aria-hidden="true">
        <div style={{ width: `${pr.people ? Math.round((pr.peopleDone / pr.people) * 100) : 0}%` }} />
      </div>
      {msg && (
        <MessageBar messageBarType={msg.type} isMultiline onDismiss={() => setMsg(undefined)}>
          {msg.text}
        </MessageBar>
      )}
      <div className={styles.row} style={{ marginTop: 8, flexWrap: 'wrap', gap: 6 }}>
        <button type="button" className={styles.folderBtn} onClick={() => setOpen(!open)} aria-expanded={open}>
          {open ? '▲ 접기' : '▼ 선생님별 현황'}
        </button>
        <button type="button" className={styles.folderBtn} disabled={!!busy || !!r.closed} onClick={() => remind()}>
          ⏰ 아직인 분께 다시 알리기
        </button>
        <button type="button" className={styles.folderBtn} disabled={!!busy} onClick={() => refresh().catch((e) => setMsg({ type: MessageBarType.error, text: friendlyError(e) }))}>
          🔄 현황 새로 고침
        </button>
        <span className={styles.spacer} />
        <span className={styles.row} style={{ gap: 16 }}>
          <button type="button" className={styles.linkBtn} disabled={!!busy} onClick={() => toggleClose()}>
            {r.closed ? '다시 열기' : '마감하기'}
          </button>
          <button type="button" className={`${styles.linkBtn} ${styles.dangerLink}`} disabled={!!busy} onClick={() => remove()}>
            🗑 지우기
          </button>
        </span>
      </div>
      {busy && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" styles={{ root: { justifyContent: 'flex-start', marginTop: 6 } }} />}
      {open && (
        <div className={styles.tableWrap} style={{ marginTop: 8 }}>
          <table className={styles.table}>
            <thead>
              <tr>
                <th>선생님</th>
                <th>과목·동아리</th>
                <th>상태</th>
              </tr>
            </thead>
            <tbody>
              {r.to.map((p) => {
                const d = doneOf(s, p.email);
                const pp = personProgress(s, p);
                return p.items.map((it, i) => {
                  const x = d && d.items[it.key];
                  return (
                    <tr key={`${p.id}|${it.key}`}>
                      {i === 0 && (
                        <td rowSpan={p.items.length} style={{ whiteSpace: 'nowrap', verticalAlign: 'top' }}>
                          <b>{p.name}</b>
                          <div className={styles.muted}>
                            {pp.done}/{pp.total}
                          </div>
                        </td>
                      )}
                      <td>
                        {it.subject} <span className={styles.muted}>({it.label}, {it.students.length}명)</span>
                      </td>
                      <td>
                        {x ? (
                          <span className={styles.okText}>
                            ✅ {localDay(x.at)}
                          </span>
                        ) : (
                          <span className={styles.muted}>⏳ 아직</span>
                        )}
                        {x && x.memo && (
                          <div className={styles.muted} style={{ maxWidth: 360, whiteSpace: 'pre-wrap' }}>
                            {x.memo}
                          </div>
                        )}
                      </td>
                    </tr>
                  );
                });
              })}
            </tbody>
          </table>
        </div>
      )}
      {r.note && (
        <p className={styles.muted} style={{ whiteSpace: 'pre-wrap' }}>
          부탁 말씀: {r.note}
        </p>
      )}
    </div>
  );
}

// ---------------------------------------------------------------- 받은 세특 요청(모든 선생님)

export function SetukInbox(props: IMyClassProps & { myName: string; openId?: string; onCount?: (n: number) => void }): React.ReactElement {
  const { data, graph } = props;
  const store = React.useMemo(() => new SetukStore(props.graph, props.data.settingsLoc), [graph, data.settingsLoc]);
  const myMails = [data.me.mail, data.me.userPrincipalName].map(lower).filter((x) => !!x);
  const mine = (r: ISetukRequest): ISetukPerson | undefined => {
    for (const m of myMails) {
      const p = myPart(r, m);
      if (p) return p;
    }
    return undefined;
  };
  const [list, setList] = React.useState<ISetukState[] | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [more, setMore] = React.useState(false);
  const [failed, setFailed] = React.useState(0);
  const [showDone, setShowDone] = React.useState(false);
  const year = currentSchoolYear();
  const seq = React.useRef(0);
  const load = React.useCallback(() => {
    const my = ++seq.current;
    setErr(undefined);
    setList(undefined);
    (async () => {
      // 이 학년도와 지난 학년도(2월에 마감이 걸친 요청)까지
      const r = await store.list(
        LIMIT,
        (n) => inSchoolYear(n, year) || inSchoolYear(n, year - 1),
        (q) => !!mine(q)
      );
      const items = r.items;
      // 링크로 연 요청이 목록 밖(오래됨)이면 그것만 따로 읽는다
      if (props.openId && !items.some((s) => s.r.id === props.openId)) {
        const one = await store.reload(props.openId).catch(() => undefined);
        if (one && mine(one.r)) items.unshift(one);
      }
      if (my !== seq.current) return;
      setMore(r.more);
      setFailed(r.failed);
      setList(items);
    })().catch((e) => my === seq.current && setErr(friendlyError(e)));
  }, [store, props.openId]);
  React.useEffect(load, [load]);
  const left = (s: ISetukState): number => {
    const p = mine(s.r);
    if (!p || s.r.closed) return 0;
    const x = personProgress(s, p);
    return x.total - x.done;
  };
  React.useEffect(() => {
    // 지난 학년도 요청은 남은 건수(타일 숫자)에 세지 않음
    if (list && props.onCount) props.onCount(list.filter((s) => left(s) > 0 && inSchoolYear(s.r.id, year)).length);
  }, [list]);
  const linked = props.openId && list ? list.find((s) => s.r.id === props.openId) : undefined;
  const shown = (list || []).filter((s) => showDone || left(s) > 0 || (linked && s.r.id === linked.r.id));
  return (
    <>
      <div className={styles.filterRow}>
        <label className={styles.enCheck}>
          <input type="checkbox" checked={showDone} onChange={(e) => setShowDone(e.target.checked)} /> 다 쓴 요청·마감된 요청도 보기
        </label>
        <span className={styles.spacer} />
        <button type="button" className={styles.linkBtn} onClick={load}>
          🔄 새로 고침
        </button>
      </div>
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          받은 세특 요청을 읽지 못했습니다. {err} <Link onClick={load}>다시 시도</Link>
        </MessageBar>
      )}
      {more && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline>
          요청이 많아 최근 {LIMIT}개 안에서만 찾았습니다.
        </MessageBar>
      )}
      {failed > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          요청 {failed}개를 읽다가 오류가 나 빠졌습니다. 잠시 뒤 새로 고쳐 주세요.
        </MessageBar>
      )}
      {props.openId && list && !linked && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline>
          링크의 세특 요청을 찾지 못했습니다. 담임 선생님이 지웠거나 받는 분이 바뀌었을 수 있습니다.
        </MessageBar>
      )}
      {!list && !err && <Spinner size={SpinnerSize.large} label="받은 세특 요청을 불러오는 중..." />}
      {list && shown.length === 0 && (
        <div className={styles.empty}>
          <div className={styles.emptyIcon}>📭</div>
          <p>{list.length ? '남은 세특 요청이 없습니다. 모두 작성하셨습니다 👍' : '받은 세특 요청이 없습니다.'}</p>
        </div>
      )}
      {shown.map((s) => (
        <InboxCard
          key={s.r.id}
          {...props}
          s={s}
          me={mine(s.r)!}
          highlight={!!linked && linked.r.id === s.r.id}
          onChange={(next) => setList((cur) => (cur || []).map((x) => (x.r.id === next.r.id ? next : x)))}
        />
      ))}
    </>
  );
}

function InboxCard(props: IMyClassProps & { myName: string; s: ISetukState; me: ISetukPerson; highlight: boolean; onChange: (s: ISetukState) => void }): React.ReactElement {
  const { s, me, data, graph } = props;
  const { r } = s;
  const store = new SetukStore(props.graph, props.data.settingsLoc);
  const done = doneOf(s, me.email);
  const [memo, setMemo] = React.useState('');
  const [busy, setBusy] = React.useState<string | undefined>();
  const [msg, setMsg] = React.useState<{ type: MessageBarType; text: string } | undefined>();
  const ref = React.useRef<HTMLDivElement>(null);
  React.useEffect(() => {
    if (props.highlight && ref.current && ref.current.scrollIntoView) ref.current.scrollIntoView({ block: 'start' });
  }, [props.highlight]);
  const over = isOverdue(r);
  const past = !inSchoolYear(r.id, currentSchoolYear());
  const mark = async (keys: string[], on: boolean): Promise<void> => {
    setBusy(on ? '저장하는 중...' : '취소하는 중...');
    setMsg(undefined);
    try {
      const next = await store.mark(r.id, { name: props.myName, email: me.email }, keys, on, memo);
      props.onChange(next);
      audit('myclass', on ? '세특 작성 완료' : '세특 완료 취소', keys.length, r.id);
      if (on) {
        const items = me.items.filter((it) => keys.indexOf(it.key) >= 0);
        const pp = personProgress(next, me);
        try {
          const html = setukDoneHtml({ r, who: props.myName, items, all: pp.done === pp.total, memo, appName: props.appName, link: featureLink(props.appLink, 'myclass') });
          const sentTo: string[] = [];
          if (r.byId && r.byId !== data.me.id) {
            await graph.sendOneOnOne(data.me.id, r.byId, html);
            sentTo.push(r.by);
          }
          // 담임이 바뀌었으면 지금 담임께도(담임 명단 이메일이 있을 때만). 지난 학년도 요청은 그 반 담임이 다른 반이라 요청한 분께만
          const myMail = lower(data.me.mail || data.me.userPrincipalName);
          for (const h of past ? [] : data.homerooms.filter((x) => x.grade === r.grade && x.cls === r.cls && !!x.teacherEmail)) {
            const em = lower(h.teacherEmail);
            if (em === lower(r.byEmail) || em === myMail) continue;
            const u = await graph.findUser(em).catch(() => undefined);
            if (!u || u.id === r.byId) continue;
            await graph.sendOneOnOne(data.me.id, u.id, html).then(
              () => sentTo.push(h.teacherName),
              () => undefined
            );
          }
          setMsg({ type: MessageBarType.success, text: sentTo.length ? `작성 완료를 남기고 ${sentTo.join(', ')} 선생님께 알렸습니다.` : '작성 완료를 남겼습니다.' });
        } catch (e) {
          setMsg({ type: MessageBarType.warning, text: `작성 완료는 남겼지만 담임 선생님께 채팅을 보내지 못했습니다(${friendlyError(e)}). 담임 선생님 현황에는 보입니다.` });
        }
        setMemo('');
      }
    } catch (e) {
      setMsg({ type: MessageBarType.error, text: friendlyError(e) });
    } finally {
      setBusy(undefined);
    }
  };
  const left = me.items.filter((it) => !(done && done.items[it.key]));
  return (
    <div ref={ref} className={styles.section} style={props.highlight ? { outline: '2px solid var(--rs-accent, #5b5fc7)' } : undefined}>
      <div className={styles.row} style={{ alignItems: 'center', flexWrap: 'wrap', gap: 8 }}>
        <b style={{ fontSize: 15 }}>
          {r.kind === '동아리' ? '🎨' : '📘'} {r.grade}학년 {r.cls}반 {r.kind}
        </b>
        {past && <span className={styles.tag}>지난 학년도</span>}
        <span className={styles.muted}>{r.by} 선생님 요청</span>
        {r.due && <span className={over ? styles.badText : styles.muted}>마감 {dueLabel(r.due)}{over ? ' · 지남' : ''}</span>}
        {r.closed && <span className={styles.tag}>담임 선생님이 마감함</span>}
      </div>
      {r.note && (
        <p className={styles.muted} style={{ whiteSpace: 'pre-wrap', margin: '6px 0' }}>
          {r.note}
        </p>
      )}
      {msg && (
        <MessageBar messageBarType={msg.type} isMultiline onDismiss={() => setMsg(undefined)}>
          {msg.text}
        </MessageBar>
      )}
      {me.items.map((it) => {
        const x = done && done.items[it.key];
        return (
          <div key={it.key} className={styles.checkLine} style={{ alignItems: 'flex-start', marginTop: 6 }}>
            <div style={{ flex: 1, minWidth: 0 }}>
              <b>{it.subject}</b> <span className={styles.muted}>({it.label}, {it.students.length}명)</span>
              <div className={styles.muted} style={{ fontSize: 13 }}>
                {it.students.map((st) => `${idLabel(st.id).split(' ')[1] || ''} ${st.name}`.trim()).join(', ')}
              </div>
            </div>
            {x ? (
              <span style={{ whiteSpace: 'nowrap' }}>
                <span className={styles.okText}>✅ 완료 {localDay(x.at)}</span>{' '}
                <button type="button" className={styles.linkBtn} disabled={!!busy} onClick={() => mark([it.key], false)}>
                  취소
                </button>
              </span>
            ) : (
              <PrimaryButton text="✅ 작성 완료" disabled={!!busy || !!r.closed} onClick={() => mark([it.key], true)} styles={{ root: { whiteSpace: 'nowrap', flexShrink: 0 } }} />
            )}
          </div>
        );
      })}
      {left.length > 0 && !r.closed && (
        <div className={styles.filterRow} style={{ marginTop: 8, alignItems: 'flex-end' }}>
          <TextField label="담임 선생님께 한마디(선택)" value={memo} onChange={(_, v) => setMemo((v || '').slice(0, 200))} styles={{ root: { flex: 1, minWidth: 200 } }} />
          {left.length > 1 && (
            <PrimaryButton text={`✅ 남은 ${left.length}개 모두 완료`} disabled={!!busy} onClick={() => mark(left.map((it) => it.key), true)} />
          )}
        </div>
      )}
      {busy && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" styles={{ root: { justifyContent: 'flex-start', marginTop: 6 } }} />}
    </div>
  );
}
