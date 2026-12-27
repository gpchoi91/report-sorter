import * as React from 'react';
import { MessageBar, MessageBarType, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { audit } from '../services/audit';
import { friendlyError } from '../services/graph';
import { isoDate } from '../services/dates';
import { safeFileName, saveBlob } from '../services/download';
import { HWPX_TYPE } from '../services/volunteerRegister';
import {
  AttendDoc,
  DOC_NAME,
  IAttend,
  NEIS_PATH,
  SICK_HOWS,
  SICK_PROOFS,
  attendProblems,
  docOf,
  doctorNoteOf,
  firstDayOf,
  lastDayOf,
  newAttendKey,
  putAttendAll,
  seenOf,
  spanText,
  whenText,
  wroteOf
} from '../services/attend';
import { attendFileName, attendPages, fillAttendDocs } from '../services/attendDocs';
import { INeisDay, INeisFile, INeisPaper, matchNeis, neisPapers, neisState, readNeisFiles } from '../services/attendNeis';
import { ATTEND_NO_FILE, ATTEND_NOT_READ, attendLogOf } from '../services/attendStore';
import type { ISealImage } from '../services/hwpxSeal';
import { DropZone, More } from './AccountShared';
import { useConfirm } from './Confirm';
import { Segment } from './LookupView';
import { useLeaveGuard } from './useLeaveGuard';
import type { IMyClassCtx } from './MyClassView';

/** 엑셀에 없어 선생님이 고르는 것(고르지 않으면 양식에 빈칸으로 남는다) */
type Pick1 = Partial<Pick<IAttend, 'reason' | 'proofs' | 'proofText' | 'hows' | 'howText' | 'wrote'>> & { on?: boolean };
/** 받았거나 기록한 신고서(다시 받으면 같은 기록을 고친다) */
interface IMade {
  paper: INeisPaper;
  list: IAttend[];
  saved: boolean;
}
/** at: 누른 단추가 있는 칸(그 아래에 보인다) */
type Msg = { type: MessageBarType; text: string; at?: Kind };

export interface INeisState {
  files: INeisFile[];
  failed: { name: string; why: string }[];
  join: boolean;
  picks: { [id: string]: Pick1 };
  made: IMade[];
}
const EMPTY: INeisState = { files: [], failed: [], join: true, picks: {}, made: [] };
export interface INeisHold {
  v: INeisState;
  set: React.Dispatch<React.SetStateAction<INeisState>>;
}
/** 넣은 엑셀과 고른 것(다른 갈래에 다녀와도 남게 부른 화면이 들고 있는다) */
export function useNeis(): INeisHold {
  const [v, set] = React.useState<INeisState>(EMPTY);
  return { v, set };
}

type Kind = AttendDoc | 'none';
const KINDS: Kind[] = ['sick', 'excused', 'none'];
const kindOf = (p: INeisPaper): Kind => docOf(p.list[0].code) || 'none';
const numOf = (id: string): number => Number(id.slice(-2)) || 0;
const oneLine = (a: IAttend): string => `${whenText(a)} ${spanText(a)} ${a.what}`;
const dayLine = (d: INeisDay): string => `${Number(d.date.slice(5, 7))}월 ${Number(d.date.slice(8, 10))}일 ${numOf(d.id)}번 ${d.student} ${d.code} ${d.what}`;
const toggle = (l: string[], k: string): string[] => (l.indexOf(k) >= 0 ? l.filter((x) => x !== k) : l.concat(k));

function Chips(p: { label: string; all: { key: string }[]; on: string[]; onChange: (l: string[]) => void }): React.ReactElement {
  return (
    <div className={styles.neisPick} role="group" aria-label={p.label}>
      <b>{p.label}</b>
      <div className={styles.pickChips}>
        {p.all.map((x) => {
          const on = p.on.indexOf(x.key) >= 0;
          return (
            <button key={x.key} type="button" className={on ? styles.pickOn : ''} aria-pressed={on} onClick={() => p.onChange(toggle(p.on, x.key))}>
              {x.key}
            </button>
          );
        })}
      </div>
    </div>
  );
}

/** 우리 반 › 출결 서류·알림 › 나이스 엑셀로 입력: 월별 출결현황 엑셀을 넣으면 학생마다 신고서가 채워지고 출결 기록에 남는다 */
export function AttendNeis(p: {
  ctx: IMyClassCtx;
  neis: INeisHold;
  saveLog: (fn: (l: IAttend[]) => IAttend[]) => Promise<void>;
  teacher: string;
  stamp?: ISealImage;
  sealBox: React.ReactElement;
  onLog: () => void;
  /** 한 벌을 '출결 입력' 화면에서 고치기(열었으면 true) */
  onOpen: (l: IAttend[], saved: boolean) => Promise<boolean>;
}): React.ReactElement {
  const { ctx } = p;
  const { hr } = ctx;
  const { v, set } = p.neis;
  const today = isoDate();
  const [busy, setBusy] = React.useState<string | undefined>();
  const [msg, setMsg] = React.useState<Msg | undefined>();
  const [ask, askEl] = useConfirm();
  const patch = (x: Partial<INeisState>): void => set((s) => ({ ...s, ...x }));

  const match = React.useMemo(() => matchNeis(v.files, ctx.students, { grade: hr.grade, cls: hr.cls, year: ctx.year }), [v.files, ctx.students, hr.grade, hr.cls, ctx.year]);
  const log = React.useMemo(() => attendLogOf(ctx.detail).list, [ctx.detail]);
  const { papers, have, differ } = React.useMemo(() => {
    const mine: { [key: string]: boolean } = {};
    v.made.forEach((m) => m.list.forEach((a) => (mine[a.key] = true)));
    const done: { [key: string]: boolean } = {};
    v.made.forEach((m) => m.paper.days.forEach((d) => (done[d.key] = true)));
    const others = log.filter((a) => !mine[a.key]);
    const rest = match.days.filter((d) => !done[d.key]).map((d) => ({ d, ...neisState(d, others) }));
    const all = v.made.map((m) => m.paper).concat(neisPapers(rest.filter((x) => x.state === 'new').map((x) => x.d), v.join));
    all.sort((a, b) => (a.list[0].id < b.list[0].id ? -1 : a.list[0].id > b.list[0].id ? 1 : a.list[0].from < b.list[0].from ? -1 : a.list[0].from > b.list[0].from ? 1 : 0));
    return { papers: all, have: rest.filter((x) => x.state === 'have'), differ: rest.filter((x) => x.state === 'differ') };
  }, [match, log, v.made, v.join]);
  const madeOf = (x: INeisPaper): IMade | undefined => v.made.filter((m) => m.paper.id === x.id)[0];
  const pickOf = (x: INeisPaper): Pick1 => v.picks[x.id] || {};
  const setPick = (l: INeisPaper[], c: Pick1): void => {
    set((s) => {
      const picks = { ...s.picks };
      l.forEach((x) => (picks[x.id] = { ...picks[x.id], ...c }));
      return { ...s, picks };
    });
  };
  /** 고른 것을 넣은 건들. 이미 받은 것이면 그 기록번호를 이어 쓴다 */
  const listOf = (x: INeisPaper): IAttend[] => {
    const c = pickOf(x);
    const m = madeOf(x);
    const hows = c.hows || [];
    const from = firstDayOf(x.list);
    const to = lastDayOf(x.list);
    return x.list.map((a, i) => ({
      ...a,
      ...(m ? { key: m.list[i].key, at: m.list[i].at, group: m.list[i].group } : {}),
      reason: (c.reason === undefined ? a.reason : c.reason).trim(),
      proofs: c.proofs || [],
      proofText: (c.proofText || '').trim(),
      hows,
      howText: (c.howText || '').trim(),
      seen: hows.length ? seenOf(from, to, today) : '',
      wrote: docOf(a.code) ? c.wrote || wroteOf(to, today) : ''
    }));
  };
  const problemOf = (x: INeisPaper): string | undefined => {
    if (x.noTime) return "엑셀에 교시가 없습니다. '자세히 고치기'에서 교시를 골라 주세요.";
    const t = attendProblems(x.list);
    return t && t.text;
  };
  const isOn = (x: INeisPaper): boolean => {
    const { on } = pickOf(x);
    const m = madeOf(x);
    return !problemOf(x) && (on === undefined ? !m || !m.saved : on);
  };
  const dirty = papers.some((x) => {
    const m = madeOf(x);
    return m ? !m.saved : Object.keys(pickOf(x)).some((k) => k !== 'on');
  });
  useLeaveGuard(busy ? 'busy' : dirty && 'dirty', 'attendNeis');

  const put = async (fs: File[]): Promise<void> => {
    setBusy('엑셀을 읽는 중...');
    setMsg(undefined);
    try {
      const got = await readNeisFiles(await Promise.all(fs.map(async (f) => ({ name: f.name, data: await f.arrayBuffer() }))));
      set((s) => ({ ...s, files: s.files.concat(got.files), failed: got.failed }));
    } catch (e) {
      setMsg({ type: MessageBarType.error, text: `엑셀을 읽지 못했습니다. ${friendlyError(e)}` });
    }
    setBusy(undefined);
  };
  const clear = async (): Promise<void> => {
    if (dirty && !(await ask('엑셀에서 읽은 것과 고른 것을 비웁니다. 이미 받은 서류와 출결 기록은 그대로입니다.', '비우기', { safe: true }))) return;
    set({ ...EMPTY, join: v.join });
    setMsg(undefined);
  };

  /** 고른 신고서를 한 파일로 받고 기록을 남긴다(신고서가 없는 구분은 기록만) */
  const go = async (kind: Kind, l: INeisPaper[]): Promise<void> => {
    setBusy(kind === 'none' ? '기록하는 중...' : '서류를 만드는 중...');
    setMsg(undefined);
    // 한꺼번에 만들어도 기록번호가 겹치지 않게 때를 1밀리초씩 달리한다
    const t0 = Date.now();
    let n = 0;
    const sets = l.map((x) => {
      const list = listOf(x).map((a) => ({ ...a, key: a.key || newAttendKey(new Date(t0 + n++)), at: a.at || today }));
      const group = list[0].group || (list.length > 1 ? list[0].key : '');
      return { paper: x, list: group ? list.map((a) => ({ ...a, group })) : list };
    });
    const done: string[] = [];
    try {
      if (kind !== 'none') {
        const docs = sets.map((s) => ({ list: s.list, info: { grade: hr.grade, cls: hr.cls, num: numOf(s.list[0].id), teacher: p.teacher, seal: p.stamp } }));
        const data = await fillAttendDocs(docs);
        const months = sets
          .map((s) => Number(s.list[0].from.slice(5, 7)))
          .filter((m, i, all) => all.indexOf(m) === i)
          // 학년도 순서(3월~다음 해 2월)
          .sort((a, b) => ((a + 9) % 12) - ((b + 9) % 12));
        const file = safeFileName(docs.length === 1 ? attendFileName(docs[0].list, docs[0].info) : `${DOC_NAME[kind]} ${hr.grade}-${hr.cls} ${months.map((m) => `${m}월`).join('·')} ${docs.length}건.hwpx`);
        const hint = saveBlob(new Blob([data], { type: HWPX_TYPE }), file, { note: false });
        audit('myclass', '출결 서류 받기', docs.length, `${hr.grade}-${hr.cls}`);
        done.push(`'${file}' 파일 내려받기를 시작했습니다.${hint ? ` ${hint}` : ''}`);
      }
    } catch (e) {
      setMsg({ type: MessageBarType.error, text: `서류를 만들지 못했습니다. ${friendlyError(e)}`, at: kind });
      setBusy(undefined);
      return;
    }
    let saved = true;
    let warn = false;
    try {
      setBusy('기록을 저장하는 중...');
      await p.saveLog((old) => sets.reduce((all, s) => putAttendAll(all, s.list), old));
      done.push(`출결 기록에 ${sets.reduce((k, s) => k + s.list.length, 0)}건을 남겼습니다.`);
    } catch (e) {
      const t = friendlyError(e);
      warn = true;
      // 반 파일이 없으면 다시 해도 남길 수 없다
      saved = t === ATTEND_NO_FILE;
      done.push(saved ? t : `기록은 저장하지 못했습니다. ${t === ATTEND_NOT_READ ? '우리 반 학생 정보 파일을 아직 읽지 못했습니다.' : t} 잠시 뒤 다시 누르면 기록도 다시 저장합니다.`);
    }
    // 신고서도 없고 기록도 못 남겼으면 한 것이 없다
    if (kind !== 'none' || !warn)
      set((s) => {
        const picks = { ...s.picks };
        l.forEach((x) => (picks[x.id] = { ...picks[x.id], on: undefined }));
        return { ...s, picks, made: s.made.filter((m) => !l.some((x) => x.id === m.paper.id)).concat(sets.map((q) => ({ ...q, saved }))) };
      });
    setBusy(undefined);
    setMsg({ type: warn ? MessageBarType.warning : MessageBarType.success, text: done.join(' '), at: kind });
  };
  const open = async (x: INeisPaper): Promise<void> => {
    const m = madeOf(x);
    // 교시를 모르는 지각·조퇴는 1교시로 열고 고르게 한다
    if (!(await p.onOpen(listOf(x).map((a) => (x.noTime && !a.p ? { ...a, p: 1 } : a)), !!m && m.saved))) return;
    // 그 화면에서 고친 것을 이 목록이 옛 값으로 덮지 않게 여기서는 뺀다(저장하면 '이미 기록에 있음'으로 보인다)
    if (m) patch({ made: v.made.filter((y) => y !== m) });
  };

  const bar = (at?: Kind): React.ReactElement | null =>
    msg && msg.at === at ? (
      <MessageBar messageBarType={msg.type} isMultiline onDismiss={() => setMsg(undefined)}>
        {msg.text}
      </MessageBar>
    ) : null;
  const nFiles = v.files.map((f) => f.name).filter((n, i, all) => all.indexOf(n) === i).length;
  const section = (kind: Kind): React.ReactElement | null => {
    const l = papers.filter((x) => kindOf(x) === kind);
    if (!l.length) return null;
    const on = l.filter(isOn);
    const can = l.filter((x) => !problemOf(x));
    const name = kind === 'none' ? '신고서가 없는 출결' : DOC_NAME[kind];
    const pages = kind === 'none' ? 0 : on.reduce((n, x) => n + attendPages(x.list).length, 0);
    /** 한꺼번에 고르기에서 모두 같은 값일 때만 켜진 것으로 보인다 */
    const same = (k: 'proofs' | 'hows'): string[] => (can.length ? (pickOf(can[0])[k] || []).filter((t) => can.every((x) => (pickOf(x)[k] || []).indexOf(t) >= 0)) : []);
    const allSame = (k: 'proofs' | 'hows', next: string[]): void => {
      const was = same(k);
      const add = next.filter((t) => was.indexOf(t) < 0);
      const cut = was.filter((t) => next.indexOf(t) < 0);
      set((s) => {
        const picks = { ...s.picks };
        can.forEach((x) => {
          const c = picks[x.id] || {};
          picks[x.id] = { ...c, [k]: (c[k] || []).filter((t) => cut.indexOf(t) < 0 && add.indexOf(t) < 0).concat(add) };
        });
        return { ...s, picks };
      });
    };
    return (
      <div className={styles.section} key={kind}>
        <div className={styles.attTop}>
          <div className={styles.sectionTitle} style={{ margin: 0 }}>
            {name} <span className={styles.muted}>{l.length}건</span>
          </div>
          {can.length > 1 && (
            <button type="button" className={styles.linkBtn} onClick={() => setPick(can, { on: on.length < can.length })}>
              {on.length < can.length ? '모두 고르기' : '모두 빼기'}
            </button>
          )}
        </div>
        {kind === 'none' && <p className={styles.attHint} style={{ margin: '0 0 10px' }}>미인정과 기타는 학교 신고서 서식이 없습니다. 출결 기록에는 남길 수 있습니다.</p>}
        {kind !== 'none' && can.length > 1 && (
          <div className={styles.neisAll}>
            <span className={styles.muted}>한꺼번에 고르기(아래에서 학생마다 바꿀 수 있습니다)</span>
            {kind === 'sick' && <Chips label="확인 방법" all={SICK_HOWS.filter((h) => h.key !== '기타')} on={same('hows')} onChange={(x) => allSame('hows', x)} />}
            <label className={styles.neisPick}>
              <b>신고서 날짜</b>
              <input
                type="date"
                aria-label={`${name} 날짜 모두`}
                value={can.every((x) => (pickOf(x).wrote || '') === (pickOf(can[0]).wrote || '')) ? pickOf(can[0]).wrote || wroteOf(can.map((x) => lastDayOf(x.list)).sort().pop() || today, today) : ''}
                onChange={(e) => e.target.value && setPick(can, { wrote: e.target.value })}
              />
            </label>
          </div>
        )}
        {l.map((x) => {
          const c = pickOf(x);
          const list = listOf(x);
          const m = madeOf(x);
          const bad = problemOf(x);
          const note = doctorNoteOf(list);
          const a = list[0];
          const who = `${numOf(a.id)}번 ${a.name}`;
          return (
            <div key={x.id} className={`${styles.neisCard} ${isOn(x) ? styles.neisOn : ''}`} role="group" aria-label={`${who} ${name}`}>
              <div className={styles.neisHead}>
                <label className={styles.volCheck}>
                  <input type="checkbox" checked={isOn(x)} disabled={!!bad} onChange={(e) => setPick([x], { on: e.target.checked })} />
                  <b>{who}</b>
                </label>
                <span className={styles.neisWhen}>
                  {kind === 'none' && `${a.code} `}
                  {list.map((q) => (x.noTime && q.what !== '결석' ? `${whenText(q)} ${q.what}` : oneLine(q))).join(', ')}
                </span>
                {m && <span className={m.saved ? styles.volTagOk : styles.volTagWarn}>{kind === 'none' ? '기록함' : m.saved ? '받음' : '받음, 기록은 아직'}</span>}
                <button type="button" className={styles.linkBtn} onClick={() => open(x)}>
                  자세히 고치기
                </button>
              </div>
              {bad && <p className={styles.badText}>{bad}</p>}
              <div className={styles.neisBody}>
                <label className={`${styles.neisPick} ${styles.neisWide}`}>
                  <b>사유</b>
                  <input type="text" maxLength={60} value={c.reason === undefined ? a.reason : c.reason} placeholder="엑셀에 사유가 없습니다" onChange={(e) => setPick([x], { reason: e.target.value })} />
                  {x.guess && c.reason === undefined && <small className={styles.neisWarn}>엑셀의 사유 칸이 비어 있어 바로 앞 날과 같은 사유로 넣었습니다. 확인해 주세요.</small>}
                </label>
                {kind === 'sick' && (
                  <>
                    <Chips label="첨부 서류" all={SICK_PROOFS} on={c.proofs || []} onChange={(q) => setPick([x], { proofs: q })} />
                    {(c.proofs || []).indexOf('기타') >= 0 && (
                      <label className={styles.neisPick}>
                        <b>기타 서류</b>
                        <input type="text" maxLength={30} value={c.proofText || ''} onChange={(e) => setPick([x], { proofText: e.target.value })} />
                      </label>
                    )}
                    <Chips label="확인 방법" all={SICK_HOWS} on={c.hows || []} onChange={(q) => setPick([x], { hows: q })} />
                    {(c.hows || []).indexOf('기타') >= 0 && (
                      <label className={styles.neisPick}>
                        <b>기타 방법</b>
                        <input type="text" maxLength={30} value={c.howText || ''} onChange={(e) => setPick([x], { howText: e.target.value })} />
                      </label>
                    )}
                  </>
                )}
                {kind === 'excused' && (
                  <label className={`${styles.neisPick} ${styles.neisWide}`}>
                    <b>증빙 서류</b>
                    <input type="text" maxLength={60} value={c.proofText || ''} placeholder="예: 진료확인서" onChange={(e) => setPick([x], { proofText: e.target.value })} />
                  </label>
                )}
                {kind !== 'none' && (
                  <label className={styles.neisPick}>
                    <b>신고서 날짜</b>
                    <input type="date" value={a.wrote} onChange={(e) => e.target.value && setPick([x], { wrote: e.target.value })} />
                  </label>
                )}
              </div>
              {note && note.level === 'need' && <div className={styles.attNeed}>⚠️ {note.text}</div>}
            </div>
          );
        })}
        {bar(kind)}
        <div className={styles.attGo}>
          <span className={styles.muted}>
            {kind === 'none' ? '' : pages ? `${pages}장이 한 파일로 받아지고, 출결 기록에도 남습니다.` : '받을 학생을 골라 주세요.'}
          </span>
          <button type="button" className={styles.volGo} disabled={!on.length} onClick={() => go(kind, on)}>
            {kind === 'none' ? `📋 출결 기록에 남기기 (${on.length}건)` : `📄 ${name} 받기 (${on.length}건)`}
          </button>
        </div>
      </div>
    );
  };

  const bad = match.bad;
  return (
    <fieldset disabled={!!busy} className={styles.attForm} aria-busy={!!busy || undefined}>
      {askEl}
      <div className={styles.section}>
        <div className={styles.sectionTitle}>나이스 월별 출결현황 엑셀 넣기</div>
        <p className={styles.neisPath}>
          {NEIS_PATH.map((x, i) => (
            <React.Fragment key={x}>
              {i > 0 && ' › '}
              <b>{x}</b>
            </React.Fragment>
          ))}
        </p>
        <DropZone
          icon="📥"
          title="받은 엑셀을 여기에 놓거나 눌러서 고르세요"
          hint="압축하지 않고 그대로 넣습니다. 여러 달이면 여러 개를 한 번에 넣어도 됩니다."
          label="나이스 출결 엑셀 넣기"
          accept=".xlsx,.xls,.zip"
          disabled={!!busy}
          onFiles={put}
        />
        {busy && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" styles={{ root: { justifyContent: 'flex-start', marginTop: 8 } }} />}
        {bar()}
        {v.failed.map((f, i) => (
          <p key={i} className={styles.badText}>
            &apos;{f.name}&apos;: {f.why}
          </p>
        ))}
        {v.files.length > 0 && (
          <div className={styles.attTop} style={{ margin: '10px 0 0' }}>
            <span>
              엑셀 {nFiles}개에서 우리 반 출결 <b>{match.days.length}건</b>을 읽었습니다.
              {match.same > 0 && <span className={styles.muted}> 여러 파일에 똑같이 있는 {match.same}건은 한 번만 넣었습니다.</span>}
            </span>
            <button type="button" className={styles.linkBtn} onClick={clear}>
              비우고 다시 넣기
            </button>
          </div>
        )}
      </div>
      {v.files.length > 0 && !ctx.detail && !ctx.detailErr && <Spinner size={SpinnerSize.small} label="이미 있는 출결 기록과 맞춰 보는 중..." labelPosition="right" styles={{ root: { justifyContent: 'flex-start' } }} />}
      {bad.length > 0 && (
        <div className={styles.attNeed} style={{ margin: '0 0 12px' }}>
          넣지 못했거나 확인할 것이 {bad.length}건 있습니다.
          <ul style={{ margin: '4px 0 0', paddingLeft: 18, fontWeight: 400 }}>
            {bad.map((t, i) => (
              <li key={i}>{t}</li>
            ))}
          </ul>
        </div>
      )}
      {differ.length > 0 && (
        <div className={styles.attNeed} style={{ margin: '0 0 12px' }}>
          출결 기록과 나이스가 다른 것이 {differ.length}건 있어 넣지 않았습니다. 나이스가 맞으면 &apos;출결 기록&apos;에서 고쳐 주세요.
          <ul style={{ margin: '4px 0 0', paddingLeft: 18, fontWeight: 400 }}>
            {differ.map((x) => (
              <li key={x.d.key}>
                {dayLine(x.d)}
                {x.rec && ` (기록에는 ${x.rec.code} ${oneLine(x.rec)})`}
              </li>
            ))}
          </ul>
        </div>
      )}
      {papers.some((x) => kindOf(x) !== 'none') && (
        <>
          <div className={styles.attTop}>
            <Segment
              items={[
                { key: 'join', text: '같은 달 같은 사유는 한 장에' },
                { key: 'each', text: '한 번 빠질 때마다 한 장' }
              ]}
              value={v.join ? 'join' : 'each'}
              onChange={(k) => patch({ join: k === 'join' })}
            />
          </div>
          <p className={styles.attHint} style={{ margin: '0 0 12px' }}>
            누가, 언제, 어떻게 빠졌는지는 엑셀에서 채웠습니다. 첨부 서류와 확인 방법은 엑셀에 없으니 골라 주세요. 고르지 않으면 신고서에 빈칸으로 둡니다.
          </p>
        </>
      )}
      {papers.some((x) => kindOf(x) !== 'none') && p.sealBox}
      {KINDS.map(section)}
      {v.files.length > 0 && !papers.length && !have.length && !differ.length && !match.days.length && <p className={styles.muted}>엑셀에서 넣을 출결을 찾지 못했습니다.</p>}
      {have.length > 0 && (
        <div className={styles.section}>
          <More title={`이미 출결 기록에 있는 ${have.length}건은 뺐습니다`} items={have.map((x) => dayLine(x.d))} />
          <button type="button" className={styles.linkBtn} onClick={p.onLog}>
            출결 기록에서 보기
          </button>
        </div>
      )}
      {v.made.some((m) => m.saved) && (
        <button type="button" className={styles.linkBtn} style={{ marginTop: 8 }} onClick={p.onLog}>
          📋 출결 기록에서 학생별로 보기
        </button>
      )}
    </fieldset>
  );
}

