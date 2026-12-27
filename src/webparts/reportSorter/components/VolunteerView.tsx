import * as React from 'react';
import { Link, MessageBar, MessageBarType, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { Graph, friendlyError } from '../services/graph';
import { maybeAskText } from '../services/limits';
import { IAppConfig, IAppData } from '../services/config';
import { audit } from '../services/audit';
import { classKey, toStudentId } from '../services/classify';
import { IClassVol, IVol, ITellTarget, byDate, classStatus, clsLabel, clsOf, dayOf, hoursText, missingOf, sortCls, spanText, toTell, uniq, warnsOf } from '../services/volunteer';
import { ITellResult, canEditVol } from '../services/volunteerStore';
import { FeatureIntro, FeaturePivot, FeatureTitle, Guide, useFirstTab } from './Guide';
import { ExternalLink } from './ExternalLink';
import { useConfirm } from './Confirm';
import { askStay, useLeaveGuard } from './useLeaveGuard';
import { IVolCtx, useVolunteer } from './useVolunteer';
import { isoDate } from '../services/dates';
import { IVolDone, VolDoneBar, VolunteerForm, unsavedText } from './VolunteerForm';

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  appLink?: string;
  /** '내가 기록한 활동'으로 열기(처음 화면 칸에서) */
  mine?: boolean;
}
type Tab = 'new' | 'mine';

/** 봉사활동 기록하기(사용자 요청 2026-12-24): 담당 선생님이 활동과 학생을 올리고 확인서로 채운다 */
export function VolunteerView(props: IProps): React.ReactElement {
  const v = useVolunteer(props);
  const first = useFirstTab('volunteer');
  const [tab, setTab] = React.useState<Tab>(props.mine ? 'mine' : (first as Tab));
  const [vols, setVols] = React.useState<IVol[] | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [n, setN] = React.useState(0);
  const [done, setDone] = React.useState<IVolDone | undefined>();
  /** 새로 기록을 마치면 빈 화면으로 다시 */
  const [round, setRound] = React.useState(0);
  /** 한 번 열어 본 목록은 탭을 옮겨도 그대로 둔다(적던 내용·보내는 중인 것이 사라지지 않게) */
  const [seen, setSeen] = React.useState(tab === 'mine');
  React.useEffect(() => {
    if (tab === 'mine') setSeen(true);
  }, [tab]);
  React.useEffect(() => {
    let alive = true;
    setErr(undefined);
    v.store
      .school()
      .then((l) => alive && setVols(l))
      .catch((e) => alive && setErr(friendlyError(e)));
    return () => {
      alive = false;
    };
  }, [v.store, n]);
  const mine = (vols || []).filter((x) => v.me.emails.indexOf(x.by.email) >= 0);
  const put = (vol: IVol): void => setVols((l) => (l || []).filter((x) => x.id !== vol.id).concat([vol]));
  return (
    <>
      <FeatureTitle feature="volunteer" icon="🤝" name="봉사활동 기록하기" />
      <FeatureIntro feature="volunteer" />
      <Guide id="volunteer" />
      <FeaturePivot feature="volunteer" selected={tab} onSelect={(k) => setTab(k as Tab)} keeps="all" suffix={{ mine: mine.length ? ` (${mine.length})` : '' }} icons={{ new: 'Edit', mine: 'FolderOpen' }} headersOnly />
      <div style={{ marginTop: 12 }}>
        {done && <VolDoneBar r={done} onClose={() => setDone(undefined)} />}
        {err && (
          <MessageBar messageBarType={MessageBarType.error} isMultiline>
            봉사활동 기록을 읽지 못했습니다. {err} <Link onClick={() => setN((x) => x + 1)}>다시 시도</Link>
          </MessageBar>
        )}
        {/* 기록을 읽지 못한 채 새로 적으면 같은 활동이 두 번 생길 수 있어 읽은 뒤에 연다 */}
        {!err && !vols && <Spinner size={SpinnerSize.small} label="올해 기록을 불러오는 중..." labelPosition="right" styles={{ root: { justifyContent: 'flex-start' } }} />}
        {vols && (
          <div hidden={tab !== 'new'}>
            <VolunteerForm
              key={round}
              v={v}
              vols={vols}
              onDone={(r) => {
                put(r.vol);
                setDone(r);
                setRound((x) => x + 1);
                setTab('mine');
              }}
            />
          </div>
        )}
        {vols && (seen || tab === 'mine') && (
          <div hidden={tab !== 'mine'}>
            <MyVols v={v} vols={vols} mine={mine} onChange={put} onDone={setDone} onRemove={(id) => setVols((l) => (l || []).filter((x) => x.id !== id))} tick={n} onReload={() => setN((x) => x + 1)} />
          </div>
        )}
      </div>
    </>
  );
}

/** 활동의 상태 한 마디와 색 */
function stateOf(x: IVol): { text: string; tone: 'wait' | 'ready' | 'done' } {
  if (x.fixedAt) return { text: '✅ 확정', tone: 'done' };
  return missingOf(x).length ? { text: '정하는 중', tone: 'wait' } : { text: '다 적음 · 활동 중', tone: 'ready' };
}

function MyVols(p: { v: IVolCtx; vols: IVol[]; mine: IVol[]; onChange: (x: IVol) => void; onDone: (r: IVolDone | undefined) => void; onRemove: (id: string) => void; tick: number; onReload: () => void }): React.ReactElement {
  const { v } = p;
  const [all, setAll] = React.useState(false);
  const [open, setOpen] = React.useState<{ id: string; how: 'edit' | 'cert' | 'classes' } | undefined>();
  const [files, setFiles] = React.useState<{ [cls: string]: IClassVol }>({});
  const [filesErr, setFilesErr] = React.useState<string | undefined>();
  const [ask, askEl] = useConfirm();
  const [busy, setBusy] = React.useState<{ id: string; text: string } | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  useLeaveGuard(!!busy, 'list');
  /** 펼친 폼이 저장하거나 보내는 중 */
  const [saving, setSaving] = React.useState(false);
  const off = !!busy || saving;
  const list = (all ? p.vols : p.mine).slice().sort((a, b) => (a.fixedAt ? 1 : 0) - (b.fixedAt ? 1 : 0) || (a.fixedAt ? byDate(b, a) : byDate(a, b)));
  // 확정된 활동이 있는 반만 나이스에 넣었는지 읽는다
  const need = sortCls(uniq(list.filter((x) => x.fixedAt).reduce((l: string[], x) => l.concat(x.students.map((s) => clsOf(s.id))), []))).join();
  React.useEffect(() => {
    let alive = true;
    setFilesErr(undefined);
    if (need)
      v.store
        .classes(need.split(','))
        .then((r) => alive && setFiles(r))
        .catch((e) => alive && setFilesErr(friendlyError(e)));
    return () => {
      alive = false;
    };
  }, [v.store, need, p.tick]);
  const rosterOf = React.useMemo(() => {
    const m: { [cls: string]: { id: string; name: string; formalName?: string }[] } = {};
    v.data.students.forEach((s) => {
      const c = classKey(s.grade, s.cls);
      (m[c] = m[c] || []).push({ id: toStudentId(s), name: s.name, formalName: s.formalName });
    });
    return m;
  }, [v.data.students]);
  /** 반마다 나이스에 넣었는지 */
  const status = (x: IVol): { cls: string; n: number; done?: boolean; at?: string }[] =>
    sortCls(uniq(x.students.map((s) => clsOf(s.id)))).map((cls) => {
      const n = x.students.filter((s) => clsOf(s.id) === cls).length;
      if (!files[cls]) return { cls, n };
      const c = classStatus(x, cls, rosterOf[cls] || [], files[cls]);
      return { cls, n, done: c.done, at: c.at };
    });
  const send = async (x: IVol, targets: ITellTarget[], why: string): Promise<void> => {
    const cut = v.store.maybeTold(x.id, targets);
    if (!(await ask(`'${x.name}' 활동을 ${why} 담임 선생님께 알립니다.\n• ${targets.map((t) => clsLabel(t.cls)).join(', ')}\n• Teams 채팅이 반마다 한 통씩 갑니다.${cut.length ? `\n• ⚠ ${maybeAskText(cut.map(clsLabel), ' 담임 선생님')}` : ''}`, cut.length ? '그래도 알리기' : '알리기'))) return;
    setErr(undefined);
    setBusy({ id: x.id, text: '담임 선생님께 알리는 중...' });
    try {
      const r = await v.store.tell(x, targets, { ...v.tell, onStatus: (text) => setBusy({ id: x.id, text }) });
      audit('volunteer', '봉사활동 담임 안내', r.list.filter((t) => t.state === 'sent').length, x.name);
      p.onChange(r.vol);
      p.onDone({ vol: r.vol, fixed: false, told: true, tells: r.list, bad: r.unsaved.length ? [unsavedText(r.unsaved)] : [] });
    } catch (e) {
      setErr(`알리지 못했습니다. ${friendlyError(e)}`);
    } finally {
      setBusy(undefined);
    }
  };
  /** 단추를 누른 때의 반 파일을 다시 읽어, 그사이 넣은 반에는 보내지 않는다 */
  const again = async (x: IVol): Promise<void> => {
    setErr(undefined);
    setBusy({ id: x.id, text: '반별로 넣었는지 다시 보는 중...' });
    let targets: ITellTarget[] = [];
    try {
      const list = sortCls(uniq(x.students.map((s) => clsOf(s.id))));
      const now = await v.store.classes(list);
      setFiles((f) => ({ ...f, ...now }));
      targets = list
        .map((cls) => ({ cls, c: classStatus(x, cls, rosterOf[cls] || [], now[cls]) }))
        .filter((t) => !t.c.done)
        // 일부를 이미 넣은 반에는 남은 학생만 적어 두 번 넣지 않게
        .map((t): ITellTarget => (t.c.some && t.c.rest.length ? { cls: t.cls, kind: 'left', rest: t.c.rest } : { cls: t.cls, kind: 'fixed' }));
    } catch (e) {
      setErr(`반별로 넣었는지 읽지 못했습니다. ${friendlyError(e)}`);
      return;
    } finally {
      setBusy(undefined);
    }
    if (!targets.length) return;
    await send(x, targets, '아직 나이스에 넣지 않은 반');
  };
  const fix = async (x: IVol): Promise<void> => {
    const next: IVol = { ...x, to: x.to || x.from, fixedAt: new Date().toISOString() };
    const targets = v.tellOff ? [] : toTell(next);
    const lines = [`'${x.name}' 활동을 확정합니다(${x.students.length}명).`, `• ${spanText(next, v.year)} · ${hoursText(x)}`];
    if (next.to > isoDate()) lines.push('• 종료일자가 아직 지나지 않았습니다. 끝나지 않은 활동이면 취소해 주세요.');
    warnsOf(next, v.year).forEach((w) => lines.push(`• ${w}`));
    lines.push(targets.length ? `• 담임 선생님 ${targets.length}개 반에 '나이스에 넣어 주세요' 채팅을 한 통씩 보냅니다.` : `• ${v.tellOff || '담임 선생님께 보낼 채팅은 없습니다.'}`);
    if (!(await ask(lines.join('\n'), v.tellOff ? '확정하기' : '확정하고 알리기'))) return;
    setErr(undefined);
    setBusy({ id: x.id, text: '확정하는 중...' });
    try {
      let saved = await v.store.save(next, x);
      audit('volunteer', '봉사활동 확정', saved.students.length, saved.name);
      p.onChange(saved);
      const bad: string[] = [];
      let tells: ITellResult[] = [];
      try {
        if (targets.length) {
          const r = await v.store.tell(saved, toTell(saved), { ...v.tell, onStatus: (text) => setBusy({ id: x.id, text }) });
          tells = r.list;
          saved = r.vol;
          p.onChange(saved);
          if (r.unsaved.length) bad.push(unsavedText(r.unsaved));
        }
      } catch (e) {
        bad.push(`담임 선생님께 알리다가 멈췄습니다(${friendlyError(e)}). 아래에서 다시 알려 주세요.`);
      }
      setBusy({ id: x.id, text: '반 폴더의 기록 엑셀을 만드는 중...' });
      const books = await v.store.writeClassBooks(sortCls(uniq(saved.students.map((s) => clsOf(s.id)))), v.data.homerooms, saved).catch((e) => [{ cls: '', why: friendlyError(e) }]);
      if (books.length) bad.push(`반 폴더의 기록 엑셀을 만들지 못한 반: ${books.map((b) => `${b.cls ? clsLabel(b.cls) : ''}(${b.why})`).join(', ')}`);
      p.onDone({ vol: saved, fixed: true, tells, bad });
    } catch (e) {
      setErr(`확정하지 못했습니다. ${friendlyError(e)}`);
    } finally {
      setBusy(undefined);
    }
  };
  const remove = async (x: IVol): Promise<void> => {
    // 이미 나이스에 넣은 반: 확정한 적이 있으면 새로 읽어 센다
    let putCls: string[] = [];
    const list = sortCls(uniq(x.students.map((s) => clsOf(s.id)).concat(Object.keys(x.told || {}))));
    if (x.fixedAt) {
      setErr(undefined);
      setBusy({ id: x.id, text: '나이스에 넣은 반이 있는지 보는 중...' });
      try {
        const now = await v.store.classes(list);
        putCls = list.filter((c) => Object.keys(now[c].put[x.id] || {}).length > 0);
      } catch (e) {
        setErr(`나이스에 넣은 반이 있는지 읽지 못해 지우지 않았습니다. ${friendlyError(e)}`);
        return;
      } finally {
        setBusy(undefined);
      }
    }
    const put = putCls.length;
    const ok = await ask(
      `'${x.name}' 활동 기록을 지웁니다(${x.students.length}명).\n• 담임 선생님 화면에서도 사라집니다.${put ? `\n• 이미 나이스에 넣은 반이 ${put}개 있습니다. 그 반 담임 선생님 화면에 '나이스에서 지워 주세요'가 나오고${v.tellOff ? '' : ', 채팅으로도 알립니다'}.` : ''}\n• 올린 확인서 파일은 학교 폴더에 그대로 둡니다.`,
      '기록 지우기',
      { safe: true }
    );
    if (!ok) return;
    setErr(undefined);
    setBusy({ id: x.id, text: '지우는 중...' });
    try {
      await v.store.remove(x);
      audit('volunteer', '봉사활동 지움', x.students.length, x.name);
      p.onRemove(x.id);
      setOpen(undefined);
      // 확정했던 활동이면 반 폴더의 엑셀에서도 뺀다
      if (put && !v.tellOff) {
        const r = await v.store.tell({ ...x, students: [] }, putCls.map((cls): ITellTarget => ({ cls, kind: 'changed' })), { ...v.tell, onStatus: (text) => setBusy({ id: x.id, text }) });
        const no = r.list.filter((t) => t.state === 'fail').map((t) => (t.maybe ? `${clsLabel(t.cls)}(${t.why})` : clsLabel(t.cls)));
        if (no.length) setErr(`활동은 지웠지만 ${no.join(', ')} 담임 선생님께는 알리지 못했습니다. 나이스에서 지워 달라고 직접 알려 주세요.`);
      }
      if (x.fixedAt) await v.store.writeClassBooks(sortCls(uniq(x.students.map((s) => clsOf(s.id)))), v.data.homerooms, undefined, x.id).catch(() => undefined);
    } catch (e) {
      setErr(`지우지 못했습니다. ${friendlyError(e)}`);
    } finally {
      setBusy(undefined);
    }
  };

  return (
    <>
      {askEl}
      {v.me.admin && (
        <div className={styles.segment} role="group" aria-label="볼 활동" style={{ marginBottom: 10 }}>
          <button type="button" aria-pressed={!all} className={!all ? styles.segOn : ''} onClick={() => setAll(false)}>
            내 활동
          </button>
          <button type="button" aria-pressed={all} className={all ? styles.segOn : ''} onClick={() => setAll(true)}>
            모든 활동 {p.vols.length} (관리자)
          </button>
        </div>
      )}
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setErr(undefined)}>
          {err}
        </MessageBar>
      )}
      {filesErr && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          반별로 나이스에 넣었는지 읽지 못했습니다. {filesErr} <Link onClick={p.onReload}>다시 시도</Link>
        </MessageBar>
      )}
      {!list.length && <p className={styles.muted}>아직 기록한 활동이 없습니다. ‘새로 기록’에서 활동 이름과 학생만 있어도 올릴 수 있습니다.</p>}
      {list.map((x) => {
        const st = stateOf(x);
        const miss = missingOf(x);
        const edit = canEditVol(x, v.me);
        const doing = busy && busy.id === x.id ? busy.text : undefined;
        const how = open && open.id === x.id ? open.how : undefined;
        const cls = x.fixedAt ? status(x) : [];
        const ready = cls.filter((c) => c.done !== undefined);
        const due = toTell(x);
        const toggle = async (h: 'edit' | 'cert' | 'classes'): Promise<void> => {
          // 펼친 폼에 적던 내용이 있으면 묻고 닫는다
          if (open && open.how !== 'classes' && !(await askStay(ask, open.id))) return;
          setOpen(how === h ? undefined : { id: x.id, how: h });
        };
        return (
          <div key={x.id} className={`${styles.volCard} ${st.tone === 'done' ? styles.volDone : st.tone === 'wait' ? styles.volWait : styles.volReady}`}>
            <div className={styles.volCardRow}>
              <div className={styles.volCardMain}>
                <b className={styles.volName}>{x.name}</b> <span className={st.tone === 'done' ? styles.volTagOk : st.tone === 'wait' ? styles.volTagWarn : styles.volTag}>{st.text}</span>
                <div className={styles.muted}>
                  {x.students.length}명 · {uniq(x.students.map((s) => clsOf(s.id))).length}개 반 · {spanText(x, v.year)} · {hoursText(x)}
                  {all ? ` · ${x.by.name} 선생님` : ''}
                </div>
                {!x.fixedAt && miss.length > 0 && (
                  <div className={styles.volMiss}>
                    {miss.map((m) => (
                      <span key={m}>{m.indexOf('확인할') === 0 ? m : `${m} 빈칸`}</span>
                    ))}
                  </div>
                )}
                {(x.certs || []).length > 0 && (
                  <div className={styles.muted}>
                    📎{' '}
                    {(x.certs || []).map((c, i) => (
                      <React.Fragment key={c.url}>
                        {i > 0 && ', '}
                        <ExternalLink href={c.url}>{c.name}</ExternalLink>
                      </React.Fragment>
                    ))}
                  </div>
                )}
                {due.length > 0 && !doing && !v.tellOff && (
                  <div className={styles.volNote}>
                    담임 선생님께 {x.fixedAt ? (due.some((a) => a.kind === 'changed') ? '바뀐 내용을' : '확정됐다고') : '첫 안내를'} 알리지 않은 반이 {due.length}개 있습니다.{' '}
                    {edit && (
                      <button type="button" className={styles.linkBtn} disabled={off} onClick={() => send(x, due, x.fixedAt ? '확정 내용을' : '한다고')}>
                        지금 알리기
                      </button>
                    )}
                  </div>
                )}
              </div>
              <div className={styles.volBtns}>
                {doing && <Spinner size={SpinnerSize.small} label={doing} labelPosition="right" />}
                {x.fixedAt && (
                  <button type="button" className={styles.folderBtn} aria-expanded={how === 'classes'} disabled={off} onClick={() => toggle('classes')}>
                    나이스에 넣음 {ready.length ? `${cls.filter((c) => c.done).length} / ${cls.length}반` : '…'} · 반별로 보기
                  </button>
                )}
                {edit && !x.fixedAt && (
                  <button type="button" className={miss.length ? styles.volMain : styles.folderBtn} aria-expanded={how === 'cert'} disabled={off} onClick={() => toggle('cert')}>
                    📄 확인서 올려 채우기
                  </button>
                )}
                {edit && (
                  <button type="button" className={styles.folderBtn} aria-expanded={how === 'edit'} disabled={off} onClick={() => toggle('edit')}>
                    ✏️ {x.fixedAt ? '고치기' : '직접 적기'}
                  </button>
                )}
                {edit && !x.fixedAt && !miss.length && how !== 'edit' && how !== 'cert' && (
                  <button type="button" className={styles.volGo} disabled={off} onClick={() => fix(x)}>
                    {v.tellOff ? '확정하기' : '확정하고 담임께 알리기'}
                  </button>
                )}
              </div>
            </div>
            {how === 'classes' && (
              <div className={styles.volOpen}>
                <p className={styles.volFoot} style={{ marginTop: 0 }}>
                  <span className={styles.muted}>담임 선생님이 ‘나이스에 넣었어요’를 누르면 ✅로 바뀝니다.</span>
                  <button type="button" className={styles.linkBtn} disabled={off} onClick={p.onReload}>
                    🔄 새로 보기
                  </button>
                </p>
                <div className={styles.volClsList}>
                  {cls.map((c) => (
                    <span key={c.cls} className={c.done ? styles.volTagOk : styles.volTag}>
                      {c.done === undefined ? '…' : c.done ? '✅' : '⏳'} {clsLabel(c.cls)} {c.n}명{c.done && c.at ? ` · ${dayOf(c.at)}` : ''}
                    </span>
                  ))}
                </div>
                {edit && !v.tellOff && cls.some((c) => c.done === false) && (
                  <p className={styles.volFoot}>
                    <button type="button" className={styles.folderBtn} disabled={off} onClick={() => again(x)}>
                      아직 안 넣은 {cls.filter((c) => c.done === false).length}개 반에 다시 알리기
                    </button>
                    <span className={styles.muted}>누를 때만 갑니다. 저절로 다시 알리지 않습니다.</span>
                  </p>
                )}
                {edit && (
                  <button type="button" className={styles.linkBtn} disabled={off} onClick={() => toggle('cert')}>
                    📄 고친 확인서 다시 올리기
                  </button>
                )}
              </div>
            )}
            {(how === 'edit' || how === 'cert') && (
              <div className={styles.volOpen}>
                <VolunteerForm
                  key={how}
                  v={v}
                  base={x}
                  cert={how === 'cert'}
                  vols={p.vols}
                  onCancel={() => setOpen(undefined)}
                  onDone={(r) => {
                    p.onChange(r.vol);
                    p.onDone(r);
                    setOpen((o) => (o && o.id === x.id ? undefined : o));
                  }}
                  onBusy={setSaving}
                />
                <button type="button" className={styles.linkBtn} disabled={off} onClick={() => remove(x)}>
                  🗑️ 이 활동 기록 지우기
                </button>
              </div>
            )}
          </div>
        );
      })}
    </>
  );
}
