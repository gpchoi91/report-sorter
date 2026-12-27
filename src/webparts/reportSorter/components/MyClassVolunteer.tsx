import * as React from 'react';
import { Link, MessageBar, MessageBarType, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { friendlyError } from '../services/graph';
import { CHAT_CUT_MSG, chatFailText, mayHaveArrived } from '../services/limits';
import { audit } from '../services/audit';
import { saveBlob, safeFileName } from '../services/download';
import { IStudent, classKey, shortName } from '../services/classify';
import {
  IClassVol,
  IClassVolView,
  IVol,
  IVolGroup,
  IVolStudent,
  VolState,
  blankVol,
  byDate,
  classView,
  clsLabel,
  dayOf,
  endOf,
  hoursOf,
  hoursText,
  markPut,
  missingOf,
  okMap,
  neisDate,
  newVolId,
  numOf,
  okHours,
  orphanPuts,
  readHours,
  saveBlock,
  spanText,
  unmarkPut,
  volsOfClass,
  warnsOf
} from '../services/volunteer';
import { HWPX_TYPE, fillRegister, registerStudents, RegForm } from '../services/volunteerRegister';
import { askFix, canEditVol } from '../services/volunteerStore';
import { featureLink } from '../services/enrollment';
import { useVolunteer, IVolCtx } from './useVolunteer';
import { IVolDone, VolDoneBar, VolunteerForm } from './VolunteerForm';
import { VolunteerDups, VolunteerNeis } from './VolunteerNeis';
import { ExternalLink } from './ExternalLink';
import { copyText, useConfirm } from './Confirm';
import { askStay, stayWhy, useLeaveGuard } from './useLeaveGuard';
import { SealBox, useSeal } from './Seal';
import { mySealFor } from '../services/sealStore';
import { attendOpen } from '../services/attend';
import { Sheet, useSheetClose } from './Sheet';
import type { IMyClassCtx } from './MyClassView';

const ORDER: VolState[] = ['todo', 'doing', 'done'];
const STATE_TEXT: { [k in VolState]: string } = { todo: '나이스에 넣을 차례', doing: '활동 중', done: '나이스에 넣음' };
const CIRCLED = '①②③④⑤⑥⑦⑧⑨⑩';

/** 앞 세 명과 나머지 수. 반 전체면 '반 전체' */
function namesText(c: IClassVolView, size: number): string {
  const l = c.students;
  if (l.length > 1 && l.length === size) return '반 전체';
  if (size - l.length <= 3 && l.length > 6) return `반 전체 가운데 ${size - l.length}명 빠짐`;
  return l.slice(0, 3).map((s) => `${numOf(s.id)} ${s.name}`).join(', ') + (l.length > 3 ? ` 외 ${l.length - 3}명` : '');
}

/** 우리 반 › 봉사활동: 활동별(나이스에 넣기)·학생별(시간 합계, 관리대장 받기) */
export function MyClassVolunteer({ ctx }: { ctx: IMyClassCtx }): React.ReactElement {
  const v = useVolunteer({ graph: ctx.graph, data: ctx.data, config: ctx.config, appLink: ctx.appLink });
  const cls = classKey(ctx.hr.grade, ctx.hr.cls);
  const [school, setSchool] = React.useState<IVol[] | undefined>();
  const [cv, setCv] = React.useState<IClassVol | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [n, setN] = React.useState(0);
  const [way, setWay] = React.useState<'act' | 'student'>('act');
  const [only, setOnly] = React.useState<VolState | undefined>();
  const [form, setForm] = React.useState<'add' | 'neis' | 'single' | 'register' | undefined>();
  /** 나이스 엑셀을 넣은 결과 */
  const [said, setSaid] = React.useState<string | undefined>();
  /** 활동 목록을 새로 여는 차례(합친 뒤 펼친 카드를 접는다) */
  const [turn, setTurn] = React.useState(0);
  const [hold, setHold] = React.useState(false);
  const [done, setDone] = React.useState<IVolDone | undefined>();
  const [stay, stayEl] = useConfirm();
  /** 펼친 카드에 적던 내용이 있으면 묻고 옮긴다 */
  const go = (f: () => void) => async (): Promise<void> => {
    if (await askStay(stay)) f();
  };
  /** 볼 활동만 바꾼다: 담당 선생님께 적던 말은 그대로 남으니 묻지 않는다 */
  const look = (to: VolState | undefined) => async (): Promise<void> => {
    if (await askStay(stay, undefined, ['volActs'])) setOnly(to);
  };
  React.useEffect(() => {
    let alive = true;
    setErr(undefined);
    Promise.all([v.store.school(), v.store.cls(cls)])
      .then(([s, c]) => {
        if (!alive) return;
        setSchool(s);
        setCv(c);
      })
      .catch((e) => alive && setErr(friendlyError(e)));
    return () => {
      alive = false;
    };
  }, [v.store, cls, n]);
  const roster = React.useMemo(() => ctx.students.map((s) => ({ id: s.id, name: s.name, formalName: s.formalName })).sort((a, b) => (a.id < b.id ? -1 : 1)), [ctx.students]);
  // 우리 반 활동에서 고를 학생: 학적변동(전입·전출)까지 본 우리 반 명단
  const people = React.useMemo((): IStudent[] => roster.map((s) => ({ grade: ctx.hr.grade, cls: ctx.hr.cls, num: numOf(s.id), name: s.name, formalName: s.formalName }) as IStudent), [roster, ctx.hr]);
  /** 결과 줄은 마지막에 한 일 하나만(앞의 것이 남아 틀린 말이 되지 않게) */
  const tell = (r: IVolDone | undefined): void => {
    setSaid(undefined);
    setDone(r);
  };
  const reload = (): void => setN((x) => x + 1);
  /** 방금 저장한 활동을 화면에 얹는다(바로 다시 읽으면 옛 값이 나올 수 있음) */
  const keep = (x: IVol): void => setCv((c) => c && { ...c, acts: c.acts.filter((y) => y.id !== x.id).concat([x]) });
  const cut = (id: string): void => setCv((c) => c && { ...c, acts: c.acts.filter((y) => y.id !== id) });

  if (err && (!school || !cv))
    return (
      <MessageBar messageBarType={MessageBarType.error} isMultiline>
        봉사활동 기록을 읽지 못했습니다. {err} <Link onClick={reload}>다시 시도</Link>
      </MessageBar>
    );
  if (!school || !cv) return <Spinner size={SpinnerSize.small} label="우리 반 봉사활동을 불러오는 중..." labelPosition="right" styles={{ root: { justifyContent: 'flex-start' } }} />;
  const vols = volsOfClass(school, cv, cls);
  const views = vols.map((x) => classView(x, cls, roster, cv.put));
  const orphans = orphanPuts(cv.put, vols);
  const count = (s: VolState): number => views.filter((x) => x.state === s).length + (s === 'todo' ? orphans.length : 0);
  const p: IPart = { v, cls, roster, vols, views, cv, setCv, people, keep, cut };

  if (form === 'add' || form === 'neis')
    return (
      <>
        <div className={styles.volHead}>
          <h3 className={styles.h3}>🤝 우리 반 활동 추가</h3>
          <span className={styles.muted}>{clsLabel(cls)} · 우리 반만 한 봉사활동</span>
        </div>
        {stayEl}
        <VolunteerForm
          v={v}
          own={cls}
          people={people}
          vols={cv.acts.concat(school.filter((x) => v.me.emails.indexOf(x.by.email) >= 0))}
          neisFirst={form === 'neis'}
          hold={hold}
          neis={
            <VolunteerNeis
              v={v}
              cls={cls}
              roster={roster}
              school={school}
              cv={cv}
              onCancel={go(() => setForm(undefined))}
              beforeSave={async () => !stayWhy('new') || stay('직접 적던 활동이 있습니다. 엑셀을 저장하면 적던 내용은 사라집니다. 엑셀만 저장할까요?', '엑셀만 저장', { cancelText: '계속 적기', safe: true })}
              onBusy={setHold}
              onFresh={(r) => {
                setSchool(r.school);
                setCv(r.cv);
              }}
              onDone={(r) => {
                setSchool(r.school);
                setCv(r.cv);
                setSaid(r.text);
                setForm(undefined);
                setWay('act');
                setOnly(undefined);
              }}
            />
          }
          beforeSave={async () => !stayWhy('volNeis') || stay('읽어 둔 나이스 엑셀이 있습니다. 적은 활동을 저장하면 엑셀에서 읽은 내용은 사라집니다. 적은 활동만 저장할까요?', '적은 활동만 저장', { cancelText: '머무르기', safe: true })}
          onCancel={async () => {
            // 이 화면에 적던 것은 이미 물었으니, 읽어 둔 엑셀이 있을 때만 묻는다
            if (await askStay(stay, 'volNeis')) setForm(undefined);
          }}
          onDone={(r) => {
            tell(r);
            setForm(undefined);
            setWay('act');
            setOnly(undefined);
            keep(r.vol);
          }}
        />
      </>
    );
  return (
    <>
      <div className={styles.volHead}>
        <div className={styles.segment} role="group" aria-label="보는 방법">
          <button type="button" aria-pressed={way === 'act'} className={way === 'act' ? styles.segOn : ''} onClick={go(() => setWay('act'))}>
            활동별
          </button>
          <button type="button" aria-pressed={way === 'student'} className={way === 'student' ? styles.segOn : ''} onClick={go(() => setWay('student'))}>
            학생별
          </button>
        </div>
        <span className={styles.spacer} />
        <div className={styles.segment} role="group" aria-label="볼 활동">
          <button type="button" aria-pressed={!only} className={!only ? styles.segOn : ''} onClick={look(undefined)}>
            전체 {views.length + orphans.length}
          </button>
          {ORDER.map((s) => (
            <button key={s} type="button" aria-pressed={only === s} className={only === s ? styles.segOn : ''} onClick={look(only === s ? undefined : s)}>
              {s === 'todo' ? '넣을 차례' : s === 'doing' ? '활동 중' : '넣음'} {count(s)}
            </button>
          ))}
        </div>
      </div>
      {stayEl}
      {done && <VolDoneBar r={done} onClose={() => setDone(undefined)} />}
      {said && (
        <MessageBar messageBarType={MessageBarType.success} isMultiline onDismiss={() => setSaid(undefined)}>
          {said}
        </MessageBar>
      )}
      <VolunteerDups
        v={v}
        cls={cls}
        roster={roster}
        vols={vols}
        cv={cv}
        askFirst={() => askStay(stay)}
        onChange={(r, merged) => {
          setSchool(r.school);
          setCv(r.cv);
          if (!merged) return;
          // 앞의 결과 줄은 합친 뒤에는 틀린 말이 될 수 있다(저장하지 못한 것이 적혀 있으면 남긴다)
          setSaid(undefined);
          setDone((x) => (x && x.bad.length ? x : undefined));
          // 합친 활동의 카드에 옛 내용이 남지 않게 펼친 카드를 접는다
          setTurn((x) => x + 1);
        }}
      />
      {way === 'act' ? (
        <>
          <div className={styles.volHead}>
            <button type="button" className={styles.volGo} onClick={go(() => { tell(undefined); setForm('add'); })}>
              ＋ 우리 반 활동 추가
            </button>
            <span className={styles.muted}>우리 반만 하는 봉사활동을 담임 선생님이 직접 올립니다. 나이스에서 받은 엑셀로 한 번에 채울 수도 있습니다.</span>
          </div>
          <Acts key={turn} p={p} only={only} orphans={orphans} onDone={tell} onMark={() => setSaid(undefined)} />
        </>
      ) : (
        <>
          <div className={styles.volHead}>
            <button type="button" className={styles.folderBtn} onClick={() => { tell(undefined); setForm('single'); }}>
              ＋ 학생 한 명 봉사 적기
            </button>
            <span className={styles.muted}>밖에서 따로 한 개인 봉사, 나이스에만 넣은 봉사</span>
            <span className={styles.spacer} />
            <button type="button" className={styles.volGo} onClick={() => setForm('register')}>
              📄 봉사활동 관리대장 받기
            </button>
          </div>
          <Students p={p} only={only} />
        </>
      )}
      {form === 'single' && (
        <SingleSheet
          p={p}
          onClose={() => setForm(undefined)}
          onDone={(r) => {
            tell(r);
            setForm(undefined);
          }}
        />
      )}
      {form === 'register' && <RegisterSheet p={p} ctx={ctx} teacher={shortName(ctx.hr.teacherName)} onClose={() => setForm(undefined)} onSingle={() => { tell(undefined); setForm('single'); }} onNeis={go(() => { tell(undefined); setForm('neis'); })} />}
    </>
  );
}

interface IPart {
  v: IVolCtx;
  cls: string;
  roster: { id: string; name: string; formalName?: string }[];
  vols: IVol[];
  views: IClassVolView[];
  cv: IClassVol;
  setCv: (c: IClassVol) => void;
  people: IStudent[];
  keep: (x: IVol) => void;
  cut: (id: string) => void;
}

// ---------------------------------------------------------------- 활동별

function Acts({ p, only, orphans, onDone, onMark }: { p: IPart; only?: VolState; orphans: ReturnType<typeof orphanPuts>; onDone: (r: IVolDone | undefined) => void; /** 넣음 표시를 바꿈 */ onMark: () => void }): React.ReactElement {
  const [open, setOpen] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState(false);
  /** 담당 선생님께 보낼 말(활동마다). 카드가 다른 칸으로 옮겨 가거나 접혀도 적던 글이 남게 여기에 둔다 */
  const [says, setSays] = React.useState<{ [vol: string]: string }>({});
  useLeaveGuard(busy ? 'busy' : p.vols.some((x) => !!(says[x.id] || '').trim()) ? 'dirty' : undefined, 'volActs');
  const [err, setErr] = React.useState<string | undefined>();
  const { v, cls, roster } = p;
  const [ask, askEl] = useConfirm();
  const pickOpen = async (id: string): Promise<void> => {
    // 넣음 표시를 적는 중이어도 이 화면의 결과는 남는다
    if (await askStay(ask, undefined, ['volActs'])) setOpen(open === id ? undefined : id);
  };
  /** 넣음 표시를 바꾸고, 반 폴더 엑셀의 '넣은 날'도 뒤이어 고친다 */
  const change = async (fn: (put: IClassVol['put']) => IClassVol['put'], what: string, count: number, name: string): Promise<boolean> => {
    setBusy(true);
    setErr(undefined);
    try {
      const now = await v.store.changeClass(cls, (c) => {
        const put = fn(c.put);
        return { ...c, put, ok: okMap(p.vols, cls, roster, put) };
      });
      p.setCv(now);
      onMark();
      audit('volunteer', what, count, `${name} (${cls})`);
      v.store.refreshBook(cls, v.data.homerooms, now);
      return true;
    } catch (e) {
      setErr(`표시하지 못했습니다. ${friendlyError(e)}`);
      return false;
    } finally {
      setBusy(false);
    }
  };
  const groups = ORDER.filter((s) => !only || only === s).map((s) => ({ s, list: p.views.filter((x) => x.state === s).sort((a, b) => (s === 'done' ? byDate(b.vol, a.vol) : byDate(a.vol, b.vol))) }));
  const total = groups.reduce((a, g) => a + g.list.length, 0) + (!only || only === 'todo' ? orphans.length : 0);
  return (
    <>
      {askEl}
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setErr(undefined)}>
          {err}
        </MessageBar>
      )}
      {!total && <p className={styles.muted}>{only ? '여기에 해당하는 활동이 없습니다.' : '아직 우리 반 학생이 들어간 봉사활동이 없습니다. 담당 선생님이 올리면 여기에 나오고, 확정되면 채팅으로도 알려 드립니다.'}</p>}
      {groups.map(({ s, list }) => {
        const gone = s === 'todo' ? orphans : [];
        if (!list.length && !gone.length) return null;
        return (
          <div key={s}>
            <p className={styles.midSub}>
              {s === 'todo' ? '⏰' : s === 'doing' ? '🌱' : '✅'} {STATE_TEXT[s]} {list.length + gone.length}
              {s === 'doing' && <span className={styles.muted}>{list.some((x) => x.vol.own) ? ' · 우리 반 활동은 담임 선생님이 채워서 확정합니다' : ' · 지금은 할 일이 없습니다'}</span>}
            </p>
            {gone.map((o) => (
              <div key={o.vol} className={`${styles.volCard} ${styles.volBad}`}>
                <b className={styles.volName}>{o.name}</b> <span className={styles.volTagBad}>활동이 지워짐</span>
                <p>
                  이 활동 기록이 지워졌습니다. <b>나이스에서 이 봉사를 지워 주세요</b>: {o.marks.map((m) => `${numOf(m.id)}번 ${m.mark.n}(${m.mark.sig.h}시간)`).join(', ')}
                </p>
                <button type="button" className={styles.folderBtn} disabled={busy} onClick={() => change((put) => unmarkPut(put, o.vol), '봉사활동 나이스에서 지움', o.marks.length, o.name)}>
                  ✅ 나이스에서 지웠어요
                </button>
              </div>
            ))}
            {list.map((c) => (
              <ActCard key={c.vol.id} c={c} p={p} open={open === c.vol.id} busy={busy} onOpen={() => pickOpen(c.vol.id)} change={change} onDone={onDone} size={roster.length} say={says[c.vol.id] || ''} setSay={(t) => setSays((x) => ({ ...x, [c.vol.id]: t }))} />
            ))}
          </div>
        );
      })}
    </>
  );
}

type Change = (fn: (put: IClassVol['put']) => IClassVol['put'], what: string, count: number, name: string) => Promise<boolean>;

function ActCard({ c, p, open, busy, onOpen, change, onDone, size, say, setSay }: { c: IClassVolView; p: IPart; open: boolean; busy: boolean; onOpen: () => void; change: Change; onDone: (r: IVolDone | undefined) => void; size: number; say: string; setSay: (t: string) => void }): React.ReactElement {
  const { vol } = c;
  const { v } = p;
  const [edit, setEdit] = React.useState(false);
  const [ask, askEl] = useConfirm();
  const [err, setErr] = React.useState<string | undefined>();
  const own = !!vol.own && canEditVol(vol, v.me);
  const steps = c.groups.length + (c.changed.length ? 1 : 0) + (c.removed.length ? 1 : 0);
  const tone = c.state === 'todo' ? (c.changed.length || c.removed.length ? styles.volBad : styles.volWait) : c.state === 'done' ? styles.volDone : styles.volReady;
  const remove = async (): Promise<void> => {
    const put = Object.keys(p.cv.put[vol.id] || {}).length;
    if (!(await ask(`'${vol.name}' 기록을 지웁니다.${put ? `\n• 나이스에 넣었다고 표시한 학생이 ${put}명 있습니다. 나이스에서도 지워야 합니다.` : ''}`, '기록 지우기', { safe: true }))) return;
    try {
      await v.store.remove(vol);
      audit('volunteer', '우리 반 봉사활동 지움', vol.students.length, `${vol.name} (${p.cls})`);
      v.store.refreshBook(p.cls, v.data.homerooms, { ...p.cv, acts: p.cv.acts.filter((x) => x.id !== vol.id) });
      onDone(undefined);
      p.cut(vol.id);
    } catch (e) {
      setErr(`지우지 못했습니다. ${friendlyError(e)}`);
    }
  };
  return (
    <div className={`${styles.volCard} ${tone}`}>
      {askEl}
      <div className={styles.volCardRow}>
        <div className={styles.volCols}>
          <div>
            <b className={styles.volName}>{vol.name}</b>
            <div className={styles.muted}>{vol.single ? (vol.kind === '개인' ? '개인 봉사' : '학생 한 명 봉사') : vol.own ? '우리 반 활동' : `${vol.by.name} 선생님`}</div>
          </div>
          <div>
            <b>{c.students.length + c.gone.length}명</b>
            <div className={styles.muted}>{namesText(c, size)}</div>
          </div>
          <div>
            <b>{hoursText(vol, c.students.length ? c.students : c.gone)}</b>
            <div className={styles.muted}>{spanText(vol, v.year)}</div>
          </div>
        </div>
        <div className={styles.volBtns}>
          {c.state === 'todo' && (
            <button type="button" className={open ? styles.folderBtn : styles.volMain} aria-expanded={open} onClick={onOpen}>
              {open ? '접기' : c.changed.length || c.removed.length ? '바뀐 내용 보기 →' : `나이스에 넣기${steps > 1 ? ` (${steps}번)` : ''} →`}
            </button>
          )}
          {c.state === 'doing' && (
            <>
              <span className={missingOf(vol).length ? styles.volTagWarn : styles.volTag}>{own ? (missingOf(vol).length ? '채울 칸 있음' : '다 적음 · 확정 전') : missingOf(vol).length ? '나중에 정해짐' : '다 적음 · 활동 중'}</span>
              <button type="button" className={styles.linkBtn} aria-expanded={open} onClick={onOpen}>
                {open ? '접기' : own ? '이어서 적기' : '자세히'}
              </button>
            </>
          )}
          {c.state === 'done' && (
            <>
              <span className={c.empty ? styles.volTag : styles.volTagOk}>{c.empty ? '우리 반에 남은 학생 없음' : c.xl ? '✅ 나이스 엑셀로 확인' : `✅ ${dayOf(c.putAt)}에 넣음`}</span>
              <button type="button" className={styles.linkBtn} aria-expanded={open} onClick={onOpen}>
                {open ? '접기' : '자세히'}
              </button>
            </>
          )}
        </div>
      </div>
      {err && <p className={styles.badText}>{err}</p>}
      {open && edit && (
        <div className={styles.volOpen}>
          <VolunteerForm
            v={v}
            own={p.cls}
            people={p.people}
            base={vol}
            cert
            vols={p.vols}
            onCancel={() => setEdit(false)}
            onDone={(r) => {
              setEdit(false);
              onDone(r);
              p.keep(r.vol);
            }}
          />
        </div>
      )}
      {open && !edit && (
        <div className={styles.volOpen}>
          <Neis c={c} p={p} busy={busy} change={change} />
          <div className={styles.volFoot}>
            {(vol.certs || []).map((x) => (
              <ExternalLink key={x.url} href={x.url} className={styles.pillBtn} style={{ whiteSpace: 'normal', flex: '0 1 auto', minWidth: 0, overflowWrap: 'anywhere' }}>
                📎 확인서 · {x.name}
              </ExternalLink>
            ))}
            {!vol.own && <Differ vol={vol} v={v} cls={p.cls} text={say} setText={setSay} />}
            {own && (
              <>
                <button type="button" className={styles.pillBtn} disabled={busy} onClick={() => setEdit(true)}>
                  ✏️ 고치기·확인서 올리기
                </button>
                <button type="button" className={styles.linkBtn} disabled={busy} onClick={remove}>
                  🗑️ 기록 지우기
                </button>
              </>
            )}
          </div>
        </div>
      )}
    </div>
  );
}

/** 나이스 입력 화면과 같은 자리의 칸과 '넣었어요' */
function Neis({ c, p, busy, change }: { c: IClassVolView; p: IPart; busy: boolean; change: Change }): React.ReactElement {
  const { vol } = c;
  const [at, setAt] = React.useState(0);
  const [names, setNames] = React.useState(false);
  const g: IVolGroup | undefined = c.groups[Math.min(at, c.groups.length - 1)];
  const now = (): string => new Date().toISOString();
  if (!vol.fixedAt)
    return (
      <>
        <p>
          {missingOf(vol).length ? `아직 ${missingOf(vol).join(', ')}이(가) 정해지지 않았습니다. ` : '내용은 다 적었고 활동이 끝나면 확정됩니다. '}
          <b>지금은 나이스에 넣지 마세요.</b> {vol.own ? '다 되면 ‘고치기’에서 확정해 주세요.' : `${vol.by.name} 선생님이 확정하면 위로 올라오고 채팅이 갑니다.`}
        </p>
        <Names list={c.students} />
      </>
    );
  const show = g ? g.h : hoursOf(vol, c.students[0] || c.gone[0] || { id: '', name: '' });
  return (
    <>
      {c.removed.length > 0 && (
        <div className={styles.volChange}>
          <p>
            <span className={styles.volTagBad}>나이스에서 지워 주세요</span> 이 활동에서 빠진 학생입니다: {c.removed.map((r) => `${numOf(r.id)}번 ${r.mark.n}(${r.mark.sig.h}시간)`).join(', ')}
          </p>
          <button type="button" className={styles.folderBtn} disabled={busy} onClick={() => change((put) => unmarkPut(put, vol.id, c.removed.map((r) => r.id)), '봉사활동 나이스에서 지움', c.removed.length, vol.name)}>
            ✅ 나이스에서 지웠어요
          </button>
        </div>
      )}
      {c.changed.length > 0 && (
        <div className={styles.volChange}>
          <p>
            <span className={styles.volTagWarn}>나이스에서 고쳐 주세요</span> 넣은 뒤에 내용이 바뀐 학생입니다. 나머지는 그대로 두면 됩니다.
          </p>
          <ul>
            {c.changed.map((x) => (
              <li key={x.s.id}>
                {numOf(x.s.id)}번 {x.s.name}:{' '}
                {x.diff.map((d, i) => (
                  <React.Fragment key={d.label}>
                    {i > 0 && ', '}
                    {d.label} <s>{d.old}</s> → <b>{d.now}</b>
                  </React.Fragment>
                ))}
              </li>
            ))}
          </ul>
          <button type="button" className={styles.folderBtn} disabled={busy} onClick={() => change((put) => markPut(put, vol, c.changed.map((x) => x.s), now()), '봉사활동 나이스에서 고침', c.changed.length, vol.name)}>
            ✅ 나이스에서 고쳤어요
          </button>
        </div>
      )}
      {g && (
        <>
          <p>
            {c.groups.length > 1 ? (
              <>
                시간이 서로 달라 나이스에는 <b>{c.groups.length}번</b>에 나눠 넣습니다.{' '}
              </>
            ) : null}
            나이스에서 아래 학생을 체크하고, 칸을 채운 뒤 <b>적용</b>과 <b>저장</b>을 누르세요.
          </p>
          {c.groups.length > 1 && (
            <div className={styles.volGroups}>
              {c.groups.map((x, i) => (
                <button key={x.h} type="button" aria-pressed={x === g} className={x === g ? styles.volGroupOn : ''} onClick={() => setAt(i)}>
                  {CIRCLED.charAt(i)} {x.students.length === 1 ? `${numOf(x.students[0].id)}번 ${x.students[0].name}` : `${x.students.length}명`} · {x.h}시간
                </button>
              ))}
            </div>
          )}
          <div className={styles.volWho}>
            {g.mode === 'all' && (
              <>
                <b>우리 반 모두 체크</b>{' '}
                <button type="button" className={styles.pillBtn} aria-expanded={names} onClick={() => setNames(!names)}>
                  학생 {g.students.length}명 {names ? '접기 ▴' : '펼치기 ▾'}
                </button>
                {names && <Names list={g.students} />}
              </>
            )}
            {g.mode === 'except' && (
              <>
                <b>모두 체크한 뒤 이 {g.out.length}명만 빼세요</b>
                <Names list={g.out} out />
              </>
            )}
            {g.mode === 'list' && (
              <>
                <b>이 학생 {g.students.length}명 체크</b>
                <Names list={g.students} />
              </>
            )}
          </div>
        </>
      )}
      <NeisCells vol={vol} h={show} />
      {!g && c.put > 0 && (
        <>
          <p className={styles.muted}>
            {c.put}명 모두 {c.xl ? '나이스 엑셀에 있는 것을 확인했습니다' : '나이스에 넣었다고 표시했습니다'}({dayOf(c.putAt)}).{' '}
            <button type="button" className={styles.linkBtn} disabled={busy} onClick={() => change((put) => unmarkPut(put, vol.id, c.students.map((s) => s.id).filter((id) => !c.changed.some((x) => x.s.id === id))), '봉사활동 넣음 표시 되돌림', c.put, vol.name)}>
              표시 되돌리기
            </button>
          </p>
          <Names list={c.students} />
        </>
      )}
      {c.gone.length > 0 && (
        <p className={styles.volNote}>
          지금 우리 반 명단에 없는 학생이 {c.gone.length}명 있습니다(전출·반 이동·번호 바뀜 등): {c.gone.map((s) => `${numOf(s.id)}번 ${s.name}(${hoursOf(vol, s) || '?'}시간)`).join(', ')}. 넣을지는 담임 선생님이 정해 주세요. 번호만 바뀐 학생이면 {vol.own ? '‘고치기’에서 다시 골라' : '‘내용이 달라요’로 담당 선생님께 알려'} 주세요.
        </p>
      )}
      {g && (
        <div className={styles.volFoot}>
          <span className={styles.muted}>칸 이름과 자리가 나이스 입력 화면과 같습니다. 앱이 나이스에 대신 넣지는 않습니다.</span>
          <span className={styles.spacer} />
          <button
            type="button"
            className={styles.volGo}
            disabled={busy}
            onClick={async () => {
              if (await change((put) => markPut(put, vol, g.students, now()), '봉사활동 나이스에 넣음', g.students.length, vol.name)) setAt(0);
            }}
          >
            ✅ {c.groups.length > 1 ? `${CIRCLED.charAt(c.groups.indexOf(g))}번 ` : ''}나이스에 넣었어요
          </button>
        </div>
      )}
    </>
  );
}

function Names({ list, out }: { list: IVolStudent[]; out?: boolean }): React.ReactElement {
  return (
    <div className={styles.volNames}>
      {list.map((s) => (
        <span key={s.id} className={out ? styles.volOut : styles.volIn}>
          {numOf(s.id)} {s.name}
        </span>
      ))}
    </div>
  );
}

function NeisCells({ vol, h }: { vol: IVol; h?: number }): React.ReactElement {
  const cell = (label: string, text: string, need: boolean, full?: boolean, none?: string): React.ReactElement => (
    <div className={full ? styles.volFull : undefined}>
      <span className={need ? styles.volReq : styles.volOpt}>{need ? '*' : ''}{label}</span>
      <span className={styles.volVal}>{text || <span className={styles.muted}>{none || ''}</span>}</span>
      {text && label !== '학교/개인 구분' && label !== '영역구분' && <Copy text={text} label={label} />}
    </div>
  );
  return (
    <div className={styles.volNeis}>
      {cell('시작일자', neisDate(vol.from), true)}
      {cell('종료일자', neisDate(endOf(vol)), false)}
      {cell('시간', h ? String(h) : '', true)}
      {cell('영역구분', vol.area, false, false, '선택 (고르지 않음)')}
      {cell('학교/개인 구분', vol.kind, true)}
      {cell('장소 또는 주관기관명', vol.place, true)}
      {cell('봉사활동내용', vol.what, true, true)}
    </div>
  );
}

function Copy({ text, label }: { text: string; label: string }): React.ReactElement {
  const [ok, setOk] = React.useState<boolean | undefined>();
  React.useEffect(() => {
    if (ok === undefined) return undefined;
    const t = window.setTimeout(() => setOk(undefined), 1800);
    return () => window.clearTimeout(t);
  }, [ok]);
  return (
    <button type="button" className={styles.pillBtn} aria-label={`${label} 복사`} onClick={() => copyText(text).then(setOk).catch(() => setOk(false))}>
      {ok === undefined ? '📋 복사' : ok ? '✓ 복사됨' : '복사 안 됨'}
    </button>
  );
}

/** '내용이 달라요': 담당 선생님께 채팅 */
function Differ({ vol, v, cls, text, setText }: { vol: IVol; v: IVolCtx; cls: string; text: string; setText: (t: string) => void }): React.ReactElement {
  const [open, setOpen] = React.useState(!!text);
  const [busy, setBusy] = React.useState(false);
  useLeaveGuard(busy);
  const [msg, setMsg] = React.useState<{ ok: boolean; t: string } | undefined>();
  const send = async (): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      await askFix(v.graph, v.data.me, vol, cls, text, featureLink(v.appLink, 'volunteer'));
      audit('volunteer', '봉사활동 내용이 달라요', 1, `${vol.name} (${cls})`);
      setMsg({ ok: true, t: `${vol.by.name} 선생님께 채팅을 보냈습니다. 고치면 다시 알려 드립니다.` });
      setOpen(false);
      setText('');
    } catch (e) {
      setMsg({ ok: false, t: mayHaveArrived(e) ? CHAT_CUT_MSG : `보내지 못했습니다. ${chatFailText(e)}` });
    } finally {
      setBusy(false);
    }
  };
  return (
    <>
      <button type="button" className={styles.pillBtn} aria-expanded={open} disabled={busy} onClick={() => setOpen(!open)}>
        내용이 달라요
      </button>
      {msg && <span className={msg.ok ? styles.okText : styles.badText}>{msg.t}</span>}
      {open && (
        <div className={styles.volAsk}>
          <label className={styles.volField}>
            <span>{vol.by.name} 선생님께 보낼 말</span>
            <textarea rows={2} value={text} maxLength={500} placeholder="예: 7번 학생 시간이 10시간이 아니라 5시간입니다." disabled={busy} onChange={(e) => setText(e.target.value)} />
          </label>
          <button type="button" className={styles.volMain} disabled={busy || !text.trim()} onClick={send}>
            {busy ? '보내는 중...' : 'Teams 채팅으로 보내기'}
          </button>
        </div>
      )}
    </>
  );
}

// ---------------------------------------------------------------- 학생별

function Students({ p, only }: { p: IPart; only?: VolState }): React.ReactElement {
  const { roster, cv } = p;
  const views = p.views.filter((c) => !only || c.state === only).sort((a, b) => byDate(a.vol, b.vol));
  // 학생 한 명 봉사는 한 칸으로 모은다
  const acts = views.filter((c) => !c.vol.single);
  const singles = views.filter((c) => c.vol.single);
  const cellOf = (c: IClassVolView, id: string): { h?: number; put: boolean; todo: boolean } | undefined => {
    const s = c.students.filter((x) => x.id === id)[0];
    if (!s) return undefined;
    const put = !!(cv.put[c.vol.id] || {})[id] && !c.changed.some((x) => x.s.id === id);
    return { h: hoursOf(c.vol, s), put, todo: !!c.vol.fixedAt && !put };
  };
  /** 확정된 시간 합계: 위에서 고른 활동과 상관없이 모두 더한다 */
  const sumOf = (id: string): number => p.views.reduce((a, c) => a + ((c.vol.fixedAt && (cellOf(c, id) || {}).h) || 0), 0);
  if (!views.length) return <p className={styles.muted}>{only ? '여기에 해당하는 활동이 없습니다.' : '아직 기록된 봉사활동이 없습니다.'}</p>;
  return (
    <>
      {/* 우리 반 보고서 표와 같은 방식: 칸을 좁히지 않고 옆으로 밀어 본다. 번호·이름은 왼쪽에 붙어 있음 */}
      <div className={`${styles.tableWrap} ${acts.length > 3 ? styles.submitWrap : ''}`} tabIndex={0} role="region" aria-label="학생별 봉사활동 표(옆으로 밀어 보기)">
        <table className={`${styles.table} ${styles.matrix} ${styles.submitTable} ${styles.volMatrix}`}>
          <thead>
            <tr>
              <th className={styles.sticky}>번호 이름</th>
              {acts.map((c) => (
                <th key={c.vol.id} title={c.vol.name}>
                  {c.vol.name}
                </th>
              ))}
              {singles.length > 0 && <th>한 명 봉사</th>}
              <th>확정된 시간</th>
            </tr>
          </thead>
          <tbody>
            {roster.map((r) => {
              const td = (c: IClassVolView): React.ReactElement => {
                const x = cellOf(c, r.id);
                return (
                  <td key={c.vol.id} className={x && x.todo ? styles.volTodoCell : undefined}>
                    {!x ? <span className={styles.muted}>–</span> : !c.vol.fixedAt ? <span className={styles.muted}>{okHours(x.h) ? `${x.h} 예정` : '미정'}</span> : `${x.put ? '✅ ' : ''}${x.h}`}
                  </td>
                );
              };
              const cells = acts.map(td);
              const mine = singles.map((c) => ({ c, x: cellOf(c, r.id) })).filter((y) => y.x);
              return (
                <tr key={r.id}>
                  <td className={styles.sticky}>
                    {numOf(r.id)} {r.name}
                  </td>
                  {cells}
                  {singles.length > 0 && (
                    <td className={mine.some((y) => y.x!.todo) ? styles.volTodoCell : undefined} title={mine.map((y) => `${y.c.vol.name} ${y.x!.h}시간`).join(', ')}>
                      {mine.length ? mine.map((y) => `${y.x!.put ? '✅ ' : ''}${y.x!.h}`).join(' + ') : <span className={styles.muted}>–</span>}
                    </td>
                  )}
                  <td>
                    <b>{sumOf(r.id)}시간</b>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
      <p className={styles.muted}>
        <span className={styles.volTodoCell}>&nbsp;노랑&nbsp;</span> 나이스에 넣을 차례 · ✅ 나이스에 넣음 · ‘예정’과 ‘미정’은 합계에 넣지 않습니다. {only && '‘확정된 시간’은 여기에 보이지 않는 활동까지 모두 더한 것입니다. '}고치거나 지우는 것은 ‘활동별’에서 합니다.
      </p>
    </>
  );
}

/** 학생 한 명 봉사 적기: 개인 봉사, 나이스에만 넣은 봉사 */
function SingleSheet({ p, onClose, onDone }: { p: IPart; onClose: () => void; onDone: (r: IVolDone) => void }): React.ReactElement {
  const { v, cls, roster } = p;
  const [d, setD] = React.useState<IVol>(() => ({ ...blankVol({ name: v.me.name, email: v.me.emails[0] || '' }, cls), id: newVolId(), single: true, kind: '개인', place: '' }));
  const [h, setH] = React.useState('');
  const [already, setAlready] = React.useState(false);
  const [busy, setBusy] = React.useState(false);
  useLeaveGuard(busy);
  const [err, setErr] = React.useState<string | undefined>();
  const set = (o: Partial<IVol>): void => setD((x) => ({ ...x, ...o }));
  const miss = missingOf({ ...d, name: d.name || d.what });
  const save = async (): Promise<void> => {
    const now = new Date().toISOString();
    const vol: IVol = { ...d, name: (d.name || d.what).trim().slice(0, 80), place: d.place.trim(), what: d.what.trim(), to: d.to || d.from, at: now, fixedAt: now };
    const stop = saveBlock(vol) || (miss.length ? `${miss.join(', ')}을(를) 적어 주세요.` : undefined);
    if (stop) return setErr(stop);
    setBusy(true);
    setErr(undefined);
    try {
      // 활동과 '이미 넣음' 표시를 한 번에 적는다
      const next = await v.store.changeClass(cls, (c) => (c.acts.some((x) => x.id === vol.id) ? undefined : { ...c, acts: c.acts.concat([vol]), put: already ? markPut(c.put, vol, vol.students, now) : c.put }));
      p.setCv(next);
      audit('volunteer', '학생 한 명 봉사 적음', 1, `${vol.name} (${cls})`);
      v.store.refreshBook(cls, v.data.homerooms, next);
      onDone({ vol, fixed: true, tells: [], bad: [] });
    } catch (e) {
      setErr(`저장하지 못했습니다. ${friendlyError(e)}`);
      setBusy(false);
    }
  };
  const [close, closeEl] = useSheetClose(!!(d.name.trim() || d.what.trim() || d.place.trim()), onClose);
  return (
    <Sheet
      title="학생 한 명 봉사 적기"
      onClose={close}
      busy={busy}
      footer={
        <>
          <button type="button" className={styles.folderBtn} disabled={busy} onClick={close}>
            닫기
          </button>
          <button type="button" className={`${styles.volMain} ${styles.sheetMain}`} disabled={busy || miss.length > 0} onClick={save}>
            {busy ? '저장하는 중...' : '저장하기'}
          </button>
        </>
      }
    >
      <p className={styles.muted} style={{ marginTop: 0 }}>
        학생이 밖에서 따로 한 개인 봉사나, 앱에 없이 나이스에만 넣은 봉사를 적습니다. 여러 명이 함께 한 활동은 ‘활동별’의 ‘우리 반 활동 추가’로 적어 주세요.
      </p>
      <div className={styles.volFields}>
        <label className={styles.volField}>
          <span>학생 *</span>
          <select
            value={d.students[0] ? d.students[0].id : ''}
            disabled={busy}
            onChange={(e) => {
              const s = roster.filter((x) => x.id === e.target.value)[0];
              set({ students: s ? [{ id: s.id, name: s.name }] : [] });
            }}
          >
            <option value="">고르기</option>
            {roster.map((s) => (
              <option key={s.id} value={s.id}>
                {numOf(s.id)} {s.name}
              </option>
            ))}
          </select>
        </label>
        <label className={styles.volField}>
          <span>학교/개인 구분 *</span>
          <select value={d.kind} disabled={busy} onChange={(e) => set({ kind: e.target.value === '학교' ? '학교' : '개인' })}>
            <option value="개인">개인</option>
            <option value="학교">학교</option>
          </select>
        </label>
        <label className={`${styles.volField} ${styles.volNarrow}`}>
          <span>시간 *</span>
          <input
            type="text"
            inputMode="numeric"
            value={h}
            disabled={busy}
            onChange={(e) => {
              setH(e.target.value);
              set({ hours: readHours(e.target.value) });
            }}
          />
        </label>
        <label className={styles.volField}>
          <span>시작일자 *</span>
          <input type="date" value={d.from} disabled={busy} onChange={(e) => set({ from: e.target.value })} />
        </label>
        <label className={styles.volField}>
          <span>
            종료일자 <small className={styles.muted}>하루면 비워 두기</small>
          </span>
          <input type="date" value={d.to} min={d.from || undefined} disabled={busy} onChange={(e) => set({ to: e.target.value })} />
        </label>
        <label className={`${styles.volField} ${styles.volFull}`}>
          <span>장소 또는 주관기관명 *</span>
          <input type="text" value={d.place} maxLength={100} placeholder="예: 새솔구립도서관" disabled={busy} onChange={(e) => set({ place: e.target.value })} />
        </label>
        <label className={`${styles.volField} ${styles.volFull}`}>
          <span>봉사활동내용 *</span>
          <input type="text" value={d.what} maxLength={250} placeholder="예: 어린이 자료실 책 정리와 안내" disabled={busy} onChange={(e) => set({ what: e.target.value })} />
        </label>
      </div>
      <label className={styles.volCheck}>
        <input type="checkbox" checked={already} disabled={busy} onChange={(e) => setAlready(e.target.checked)} />
        나이스에는 이미 넣었습니다
      </label>
      {warnsOf({ ...d, to: d.to || d.from }, v.year).map((w) => (
        <p key={w} className={styles.volNote}>
          {w}
        </p>
      ))}
      {h.trim() && !okHours(d.hours) && <p className={styles.badText}>시간은 정수로 적어 주세요(예: 3).</p>}
      {miss.length > 0 && <p className={styles.muted}>저장하려면 채울 칸: {miss.filter((m) => m !== '활동 이름').join(', ')}</p>}
      {err && <p className={styles.badText}>{err}</p>}
      {closeEl}
    </Sheet>
  );
}

const REG_FORMS: { key: RegForm; name: string; note: string }[] = [
  { key: 'page', name: '학생마다 한 쪽', note: '활동 날짜·장소·내용과 누계 시간, 학생 서명 칸' },
  { key: 'class', name: '반 전체를 한 표로', note: '학생마다 활동·일자·시간과 누적 시간, 확인자 서명 칸' }
];

/** 봉사활동 관리대장(한글 파일) 받기: 양식 두 가지 가운데 고른다 */
function RegisterSheet({ p, ctx, teacher, onClose, onSingle, onNeis }: { p: IPart; ctx: IMyClassCtx; teacher: string; onClose: () => void; onSingle: () => void; onNeis: () => void }): React.ReactElement {
  const { v, cls, roster, vols } = p;
  const r = React.useMemo(() => registerStudents(vols, cls, roster), [vols, cls, roster]);
  const has = r.students.filter((s) => s.acts.length);
  const none = r.students.filter((s) => !s.acts.length);
  const [form, setForm] = React.useState<RegForm>('page');
  const [who, setWho] = React.useState<'all' | 'pick'>('all');
  const [picks, setPicks] = React.useState<number[]>([]);
  const [blank, setBlank] = React.useState(false);
  const [name, setName] = React.useState(teacher);
  const seal = useSeal(ctx.graph, attendOpen());
  const [busy, setBusy] = React.useState(false);
  const [msg, setMsg] = React.useState<{ ok: boolean; t: string } | undefined>();
  const [grade, c] = cls.split('-').map(Number);
  const list = r.students.filter((s) => (who === 'all' || picks.indexOf(s.num) >= 0) && (blank || s.acts.length > 0));
  const pickForm = (k: RegForm): void => {
    setForm(k);
    setMsg(undefined);
  };
  const run = async (): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      const f = await fillRegister({ year: v.year, grade, cls: c, teacher: name.trim(), students: list, seal: mySealFor(seal.seal, ctx.myName, name) }, form);
      const file = safeFileName(`${v.year}학년도 봉사활동 관리대장 ${cls}${form === 'class' ? ' (반 전체)' : ''}.hwpx`);
      const hint = saveBlob(new Blob([f.data], { type: HWPX_TYPE }), file, { note: false });
      audit('volunteer', '봉사활동 관리대장 받기', list.length, cls);
      setMsg({ ok: true, t: `'${file}' 파일 내려받기를 시작했습니다(${list.length}명${f.pages ? `, ${f.pages}쪽` : ''}).${hint ? ` ${hint}` : ''}` });
    } catch (e) {
      setMsg({ ok: false, t: `관리대장을 만들지 못했습니다. ${friendlyError(e)}` });
    } finally {
      setBusy(false);
    }
  };
  return (
    <Sheet
      title="📄 봉사활동 관리대장 받기"
      onClose={onClose}
      busy={busy}
      footer={
        <>
          <button type="button" className={styles.folderBtn} disabled={busy} onClick={onClose}>
            닫기
          </button>
          <button type="button" className={`${styles.volGo} ${styles.sheetMain}`} disabled={busy || !list.length} onClick={run}>
            {busy ? '만드는 중...' : `한글 파일 받기 (${list.length}명)`}
          </button>
        </>
      }
    >
      <p className={styles.muted} style={{ marginTop: 0 }}>
        {form === 'class' ? '학교 양식 그대로, 반 전체를 한 표에 채워 한글 파일(hwpx) 하나로 드립니다.' : '학교 양식 그대로, 학생 한 명에 한 쪽씩 채워 한글 파일(hwpx) 하나로 드립니다.'}
      </p>
      <b>양식</b>
      {REG_FORMS.map((x) => (
        <div key={x.key}>
          <label className={styles.volCheck}>
            <input type="radio" name="regForm" checked={form === x.key} disabled={busy} onChange={() => pickForm(x.key)} />
            <span>
              {x.name} <span className={styles.muted}>{x.note}</span>
            </span>
          </label>
        </div>
      ))}
      <b style={{ display: 'block', marginTop: 10 }}>누구</b>
      <div>
        <label className={styles.volCheck}>
          <input type="radio" name="regWho" checked={who === 'all'} disabled={busy} onChange={() => setWho('all')} />
          우리 반 모두 <span className={styles.muted}>봉사가 있는 {has.length}명</span>
        </label>
      </div>
      <div>
        <label className={styles.volCheck}>
          <input type="radio" name="regWho" checked={who === 'pick'} disabled={busy} onChange={() => setWho('pick')} />
          학생 고르기
        </label>
      </div>
      {who === 'pick' && (
        <div className={styles.volGrid}>
          {r.students.map((s) => (
            <label key={s.num} className={styles.volCheck}>
              <input type="checkbox" checked={picks.indexOf(s.num) >= 0} disabled={busy} onChange={() => setPicks(picks.indexOf(s.num) >= 0 ? picks.filter((x) => x !== s.num) : picks.concat(s.num))} />
              {s.num} {s.name}
            </label>
          ))}
        </div>
      )}
      {none.length > 0 && (
        <label className={styles.volCheck}>
          <input type="checkbox" checked={blank} disabled={busy} onChange={(e) => setBlank(e.target.checked)} />
          봉사가 없는 학생도 {form === 'class' ? '빈 줄로' : '빈 쪽으로'} 넣기{' '}
          <span className={styles.muted}>
            {none.slice(0, 5).map((s) => `${s.num} ${s.name}`).join(', ')}
            {none.length > 5 ? ` 외 ${none.length - 5}명` : ''}
          </span>
        </label>
      )}
      {!list.length && (
        <p className={styles.volNote}>
          {who === 'pick' && !picks.length
            ? '받을 학생을 골라 주세요.'
            : `확정된 봉사가 있는 학생이 없습니다. 빈 양식이 필요하면 ‘봉사가 없는 학생도 ${form === 'class' ? '빈 줄로' : '빈 쪽으로'} 넣기’를 체크하세요.`}
        </p>
      )}
      <p style={{ marginBottom: 4 }}>
        <b>받기 전에 확인하세요</b>
      </p>
      {r.left.length > 0 && (
        <div className={styles.volNote}>
          <b>아직 확정되지 않은 활동 {r.left.length}개는 빠집니다</b>
          <br />
          {r.left.map((x) => `${x.vol.name}(${x.count}명)`).join(', ')}
        </div>
      )}
      {r.gone.length > 0 && (
        <div className={styles.volNote}>
          <b>지금 명단과 번호나 이름이 맞지 않는 학생 {r.gone.length}명은 빠집니다</b>
          <br />
          {r.gone.map((g) => `${g.num}번 ${g.name}(${g.acts.map((a) => `${a.name} ${a.h || '?'}시간`).join(', ')})`).join(', ')}
          <br />
          전출한 학생이면 그대로 두세요. 이름이나 번호만 바뀐 학생이면 ‘활동별’에서 그 활동을 열어 ‘고치기’에서 다시 고르거나, ‘내용이 달라요’로 담당 선생님께 알려 주세요.
        </div>
      )}
      <div className={styles.volNote}>
        <b>나이스에만 넣은 봉사는 들어 있지 않습니다</b>
        <br />
        빠진 것이 있으면 나이스에서 받은 엑셀로 한 번에 채우거나, 한 명씩 적어 주세요.{' '}
        <button type="button" className={styles.linkBtn} disabled={busy} onClick={onNeis}>
          📊 나이스 엑셀로 채우기
        </button>{' '}
        <button type="button" className={styles.linkBtn} disabled={busy} onClick={onSingle}>
          ＋ 학생 한 명 봉사 적기
        </button>
      </div>
      <p className={styles.volNote}>새 학년도 명단으로 바뀌면(보통 2월 말) 올해 기록은 이 화면에서 더 볼 수 없습니다. 그 전에 받아 두세요.</p>
      <label className={styles.volField}>
        <span>지도교사</span>
        <input type="text" value={name} maxLength={20} disabled={busy} onChange={(e) => setName(e.target.value)} />
      </label>
      {attendOpen() && <SealBox s={seal} myName={ctx.myName} name={name} place="지도교사" />}
      <p className={styles.muted}>
        {attendOpen() ? (form === 'class' ? '확인자 서명 칸은' : '학생 서명 (인) 자리는') : form === 'class' ? '확인자 서명 칸과 (인) 자리는' : '서명하는 (인) 자리는'} 비워 둡니다. 인쇄해서 받으세요.
      </p>
      {msg && <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline>{msg.t}</MessageBar>}
    </Sheet>
  );
}
