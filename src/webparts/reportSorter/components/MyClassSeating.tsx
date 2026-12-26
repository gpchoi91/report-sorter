import * as React from 'react';
import { Link, MessageBar, MessageBarType, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { friendlyError } from '../services/graph';
import { audit } from '../services/audit';
import { isoDate } from '../services/dates';
import { pool } from '../services/circular';
import { safeFileName, saveBlob } from '../services/download';
import { IPhotoItem, loadFull, loadThumb, photoFor, photoRowOk } from '../services/studentPhotos';
import {
  ISeatPlan,
  ISeatStudent,
  SEAT_MAX_SIZE,
  SeatNameMode,
  SeatOrder,
  SeatPhotoSize,
  cellAt,
  cellOf,
  copyPlan,
  dateText,
  fillSeats,
  isAisle,
  isSeat,
  matchRoster,
  newPlan,
  pinStudent,
  planText,
  resizePlan,
  rosterDiff,
  seatCells,
  seatLabel,
  seatOfStudent,
  seatsShort,
  shownCols,
  shownRows,
  swapSeats,
  toggleCell,
  toggleCol,
  toggleRow,
  undoSeats,
  unpinStudent
} from '../services/seating';
import { isSeatChanged, loadSeatPlans, removeSeatPlan, saveSeatPlan, seatWhere } from '../services/seatStore';
import { canvasJpeg, drawSheet, jpegPdf, printImage } from '../services/seatSheet';
import { useConfirm } from './Confirm';
import { Segment } from './LookupView';
import { Sheet } from './Sheet';
import { IPhotoCtx, usePhotoCtx } from './StudentPhoto';
import { useLeaveGuard } from './useLeaveGuard';
import type { IMyClassCtx } from './MyClassView';
import { enrollFailed } from './MyClassView';

type Step = 'setup' | 'swap' | 'view';
type Msg = { type: MessageBarType; text: string };
/** 학번·이름 → 사진 파일(없으면 undefined) */
type PhotoOf = (s: ISeatStudent) => IPhotoItem | undefined;

const names = (l: ISeatStudent[], max: number = 5): string => l.slice(0, max).map((s) => s.name).join(', ') + (l.length > max ? ` 외 ${l.length - max}명` : '');

/** 자리에 보이는 사진(누르는 단추가 아니라 그림만). 사진이 없거나 못 받으면 사람 모양 */
function SeatPhoto({ photo, item, small }: { photo: IPhotoCtx; item?: IPhotoItem; small: boolean }): React.ReactElement {
  const [url, setUrl] = React.useState<string | undefined>();
  React.useEffect(() => {
    let live = true;
    let made: string | undefined;
    setUrl(undefined);
    if (!item) return undefined;
    loadThumb(photo.graph, photo.set, item, 'medium')
      .then((b) => {
        if (!live || !b) return;
        made = URL.createObjectURL(b);
        setUrl(made);
      })
      .catch(() => undefined);
    return () => {
      live = false;
      if (made) URL.revokeObjectURL(made);
    };
    // set.ver: 목록을 다시 읽으면 한 번 다시 받는다(앞에서 받지 못한 사진이 빈 칸으로 남지 않게)
  }, [photo.graph, photo.set.driveId, photo.set.year, photo.set.ver, item]);
  const cls = `${styles.seatPhoto} ${small ? styles.seatPhotoSmall : ''}`;
  return url ? (
    <img src={url} alt="" className={cls} draggable={false} />
  ) : (
    <span className={`${cls} ${styles.seatNoPhoto}`} aria-hidden="true">
      👤
    </span>
  );
}

/** 교실 그림. 줄·칸 번호(heads)는 자리 정하기에서만 */
function SeatGrid(p: {
  plan: ISeatPlan;
  step: Step;
  photo?: IPhotoCtx;
  photoOf: PhotoOf;
  picked?: string[];
  onSeat?: (cell: string) => void;
  onRow?: (r: number) => void;
  onCol?: (c: number) => void;
}): React.ReactElement {
  const { plan, step } = p;
  const setup = step === 'setup';
  const flip = step === 'view' && plan.view.flip;
  const rows = shownRows(plan, flip);
  const cols = shownCols(plan, flip);
  const size: SeatPhotoSize = !p.photo ? 'none' : step === 'view' ? plan.view.photo : setup ? 'small' : 'large';
  const mode: SeatNameMode = step === 'view' ? plan.view.name : 'name';
  const track = (aisle: boolean): string => (aisle ? 'var(--seat-aisle)' : 'minmax(var(--seat-min), 1fr)');
  const style: React.CSSProperties = { gridTemplateColumns: (setup ? ['var(--seat-head)'] : []).concat(cols.map((c) => track(plan.offCols.indexOf(c) >= 0))).join(' ') };
  const board = (
    <div className={styles.seatBoard} key="board">
      칠판
    </div>
  );
  const cell = (r: number, c: number): React.ReactElement => {
    const k = cellOf(r, c);
    const at = `${r + 1}줄 ${c + 1}칸`;
    if (isAisle(plan, r, c)) return <span key={k} className={`${styles.seatAisle} ${setup ? styles.seatAisleOn : ''}`} aria-hidden="true" />;
    if (!isSeat(plan, r, c))
      return setup ? (
        <button key={k} type="button" className={`${styles.seat} ${styles.seatOff}`} aria-label={`${at} 비움, 누르면 다시 자리로`} onClick={() => p.onSeat && p.onSeat(k)}>
          비움
        </button>
      ) : (
        <span key={k} />
      );
    const s = plan.seats[k];
    const pin = !!s && plan.pins.indexOf(s.id) >= 0;
    const on = !!p.picked && p.picked.indexOf(k) >= 0;
    const lb = s ? seatLabel(s, mode) : undefined;
    const cls = `${styles.seat} ${s ? '' : styles.seatEmpty} ${pin && step !== 'view' ? styles.seatPin : ''} ${on ? styles.seatPick : ''}`;
    const body = (
      <>
        {s && size !== 'none' && p.photo && <SeatPhoto photo={p.photo} item={p.photoOf(s)} small={size === 'small'} />}
        {lb ? <b className={styles.seatName}>{lb.main}</b> : <span>{setup ? '자리' : '빈자리'}</span>}
        {lb && lb.sub && <span className={styles.seatSub}>{lb.sub}</span>}
        {pin && step !== 'view' && (
          <span className={styles.seatPinMark} aria-hidden="true">
            📌
          </span>
        )}
      </>
    );
    if (!p.onSeat)
      return (
        <div key={k} className={cls}>
          {body}
        </div>
      );
    return (
      <button key={k} type="button" className={cls} aria-pressed={setup ? undefined : on} aria-label={`${at} ${s ? s.name : setup ? '자리' : '빈자리'}${pin ? ', 미리 정함' : ''}`} onClick={() => p.onSeat!(k)}>
        {body}
      </button>
    );
  };
  return (
    <div className={`${styles.seatRoom} ${size === 'large' ? styles.seatBig : ''} ${setup ? styles.seatSetup : ''}`}>
      <div className={styles.seatScroll}>
        {!flip && board}
        <div className={styles.seatGrid} style={style}>
          {setup && <span />}
          {setup &&
            cols.map((c) => {
              const off = plan.offCols.indexOf(c) >= 0;
              return (
                <button key={`c${c}`} type="button" className={`${styles.seatHead} ${off ? styles.seatHeadOff : ''}`} aria-pressed={off} aria-label={`${c + 1}칸 ${off ? '통로, 누르면 다시 자리로' : '통로로 바꾸기'}`} onClick={() => p.onCol && p.onCol(c)}>
                  {off ? '통로' : `${c + 1}칸`}
                </button>
              );
            })}
          {rows.map((r) => {
            const off = plan.offRows.indexOf(r) >= 0;
            return (
              <React.Fragment key={`r${r}`}>
                {setup && (
                  <button type="button" className={`${styles.seatHead} ${off ? styles.seatHeadOff : ''}`} aria-pressed={off} aria-label={`${r + 1}줄 ${off ? '통로, 누르면 다시 자리로' : '통로로 바꾸기'}`} onClick={() => p.onRow && p.onRow(r)}>
                    {off ? '통로' : `${r + 1}줄`}
                  </button>
                )}
                {cols.map((c) => cell(r, c))}
              </React.Fragment>
            );
          })}
        </div>
        {flip && board}
      </div>
    </div>
  );
}

function Stepper(p: { label: string; unit: string; value: number; onChange: (n: number) => void }): React.ReactElement {
  return (
    <div className={styles.seatStepRow}>
      <b>{p.label}</b>
      <span className={styles.seatStepper}>
        <button type="button" aria-label={`${p.label} 줄이기`} disabled={p.value <= 1} onClick={() => p.onChange(p.value - 1)}>
          −
        </button>
        <span aria-live="polite">{p.value}</span>
        <button type="button" aria-label={`${p.label} 늘리기`} disabled={p.value >= SEAT_MAX_SIZE} onClick={() => p.onChange(p.value + 1)}>
          ＋
        </button>
      </span>
      <span>{p.unit}</span>
    </div>
  );
}

/** 자리 하나를 눌렀을 때: 학생 미리 정하기·자리 비우기 */
function SeatSheet(p: { plan: ISeatPlan; cell: string; students: ISeatStudent[]; onChange: (plan: ISeatPlan) => void; onClose: () => void }): React.ReactElement {
  const [q, setQ] = React.useState('');
  const { r, c } = cellAt(p.cell);
  const now = p.plan.seats[p.cell];
  const pinned = !!now && p.plan.pins.indexOf(now.id) >= 0;
  const list = p.students.filter((s) => !q.trim() || s.name.indexOf(q.trim()) >= 0 || String(Number(s.id.slice(-2))) === q.trim() || s.id === q.trim());
  const done = (plan: ISeatPlan): void => {
    p.onChange(plan);
    p.onClose();
  };
  return (
    <Sheet
      title={`${r + 1}줄 ${c + 1}칸${now ? ` · ${now.name}` : ''}`}
      width={380}
      onClose={p.onClose}
      footer={
        <>
          {pinned && (
            <button type="button" className={styles.folderBtn} onClick={() => done(unpinStudent(p.plan, now.id))}>
              미리 정하기 풀기
            </button>
          )}
          <button type="button" className={`${styles.folderBtn} ${styles.seatDanger}`} onClick={() => done(toggleCell(p.plan, p.cell))}>
            이 자리 비우기
          </button>
        </>
      }
    >
      <p className={styles.muted} style={{ marginTop: 0 }}>
        학생을 고르면 섞어도 이 자리에 그대로 앉습니다.
      </p>
      <input className={styles.seatInput} type="search" placeholder="이름이나 번호로 찾기" aria-label="학생 찾기" value={q} onChange={(e) => setQ(e.target.value)} />
      <div className={styles.seatPickList}>
        {list.map((s) => {
          const at = p.plan.pins.indexOf(s.id) >= 0 ? seatOfStudent(p.plan, s.id) : undefined;
          return (
            <button key={s.id} type="button" className={at === p.cell ? styles.seatPickOn : ''} onClick={() => done(pinStudent(p.plan, p.cell, s))}>
              {Number(s.id.slice(-2))}. {s.name}
              {at && at !== p.cell && (
                <span className={styles.muted}>
                  📌 {cellAt(at).r + 1}줄 {cellAt(at).c + 1}칸에 정함
                </span>
              )}
            </button>
          );
        })}
        {!list.length && <p className={styles.muted}>찾는 학생이 없습니다.</p>}
      </div>
    </Sheet>
  );
}

const toImage = (b: Blob): Promise<HTMLImageElement> =>
  new Promise((resolve, reject) => {
    const url = URL.createObjectURL(b);
    const im = new Image();
    im.onload = () => {
      URL.revokeObjectURL(url);
      resolve(im);
    };
    im.onerror = () => {
      URL.revokeObjectURL(url);
      reject(new Error('사진을 읽지 못함'));
    };
    im.src = url;
  });

/** 우리 반 › 자리 배치 */
export function MyClassSeating({ ctx }: { ctx: IMyClassCtx }): React.ReactElement {
  const { graph, hr, year } = ctx;
  const photo = usePhotoCtx(graph, ctx.data);
  const students = React.useMemo(() => ctx.students.map((s) => ({ id: s.id, name: s.name, formalName: s.formalName })), [ctx.students]);
  const photoOf = React.useCallback<PhotoOf>(
    (s) => {
      if (!photo) return undefined;
      const st = ctx.allStudents.filter((x) => x.id === s.id && photoRowOk(x))[0];
      return st ? photoFor(photo.set.index, photo.ok, s.id, s.name) : undefined;
    },
    [photo, ctx.allStudents]
  );
  // 전입·전출까지 반영된 명단이 온 뒤에 시작한다(반 인원으로 처음 교실 모양을 정하므로)
  const ready = (!!ctx.detail || !!ctx.detailErr) && ctx.enrollState !== undefined;

  const [list, setList] = React.useState<ISeatPlan[] | undefined>();
  const [plan, setPlan] = React.useState<ISeatPlan | undefined>();
  const [base, setBase] = React.useState('');
  const [step, setStep] = React.useState<Step>('setup');
  const [past, setPast] = React.useState<ISeatPlan[]>([]);
  const [picked, setPicked] = React.useState<string[]>([]);
  const [cell, setCell] = React.useState<string | undefined>();
  const [order, setOrder] = React.useState<SeatOrder>('random');
  const [dir, setDir] = React.useState<'row' | 'col'>('row');
  const [from, setFrom] = React.useState<'left' | 'right'>('left');
  const [msg, setMsg] = React.useState<Msg | undefined>();
  const [loadErr, setLoadErr] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState<'save' | 'print' | 'pdf' | 'del' | undefined>();
  const [showOld, setShowOld] = React.useState(false);
  const [ask, askEl] = useConfirm();
  const live = React.useRef(true);
  React.useEffect(() => {
    live.current = true;
    return () => {
      live.current = false;
    };
  }, []);

  const isMine = (p: ISeatPlan): boolean => p.year === year && p.grade === hr.grade && p.cls === hr.cls;
  const open = (p: ISeatPlan, to: Step, saved: boolean): void => {
    setPlan(p);
    setBase(saved ? planText(p) : '');
    setStep(to);
    setPast([]);
    setPicked([]);
    setCell(undefined);
  };
  const fresh = (like?: ISeatPlan): ISeatPlan => newPlan({ year, grade: hr.grade, cls: hr.cls, date: isoDate(), count: students.length }, like);
  const load = async (first: boolean): Promise<void> => {
    setLoadErr(undefined);
    let l: ISeatPlan[] = [];
    let err: string | undefined;
    try {
      l = await loadSeatPlans(graph);
    } catch (e) {
      err = friendlyError(e);
    }
    if (!live.current) return;
    setLoadErr(err);
    if (!err) setList(l);
    if (!first) return;
    const mine = l.filter(isMine);
    if (mine.length) open(mine[0], 'view', true);
    else open(fresh(), 'setup', false);
  };
  const started = React.useRef(false);
  React.useEffect(() => {
    if (!ready || started.current) return;
    started.current = true;
    load(true).catch(() => undefined);
  }, [ready]);

  const seated = plan ? Object.keys(plan.seats).length : 0;
  const old = !!plan && !isMine(plan);
  const dirty = !!plan && !old && seated > 0 && planText(plan) !== base;
  useLeaveGuard(busy === 'save' || busy === 'del' ? 'busy' : dirty && 'dirty', 'seating');

  if (!ready || !plan) return <Spinner size={SpinnerSize.large} label="자리표를 불러오는 중..." />;

  /** keep: 되돌리기로 돌아올 수 있게 지금 자리표를 남긴다(자리나 교실 모양이 바뀔 때) */
  const change = (p: ISeatPlan, keep: boolean = false): void => {
    if (keep) setPast((l) => l.concat([plan]).slice(-30));
    setPlan(p);
    setPicked([]);
    setMsg(undefined);
  };
  const undo = (): void => {
    if (!past.length) return;
    change(undoSeats(plan, past[past.length - 1]));
    setPast(past.slice(0, -1));
  };
  // 앉은 학생 가운데 사진이 있는 학생이 한 명도 없으면(사진을 안 올린 학년 등) 빈 사진 자리 없이 이름만 그린다
  const faces = !!photo && Object.keys(plan.seats).some((k) => !!photoOf(plan.seats[k]));
  const free = seatCells(plan).length;
  const short = seatsShort(plan, students.length);
  const diff = rosterDiff(plan, students);
  /** 저장하지 않은 자리표를 두고 다른 자리표로 갈 때 */
  const leave = async (): Promise<boolean> => !dirty || ask('저장하지 않은 자리표가 있습니다. 저장하지 않고 넘어갈까요?', '저장하지 않고 넘어가기', { cancelText: '그대로 두기', safe: true });

  const fill = (): void => {
    const next = fillSeats(plan, students, { order, dir, from });
    if (!next) return;
    // 처음 채우기는 되돌릴 자리가 없다. 섞어 둔 자리를 다시 채우면 되돌릴 수 있게 남긴다
    const had = step === 'swap' || seated > plan.pins.length;
    change(next, had);
    if (!had) setPast([]);
    setStep('swap');
  };
  const match = (): void => {
    const r = matchRoster(plan, students);
    change(r.plan, true);
    if (r.left.length) setMsg({ type: MessageBarType.warning, text: `빈자리가 모자라 ${names(r.left)} 학생은 앉히지 못했습니다. ${step === 'view' ? "맨 아래 '이 자리표 고치기'를 누른 뒤 " : ''}'교실 모양 고치기'에서 자리를 늘린 뒤 다시 눌러 주세요.` });
  };
  const pick = (k: string): void => {
    if (picked.indexOf(k) >= 0) setPicked(picked.filter((x) => x !== k));
    else if (picked.length < 2) setPicked(picked.concat([k]));
    else setPicked([k]);
  };
  const who = (k: string): string => (plan.seats[k] ? plan.seats[k].name : '빈자리');

  const save = async (): Promise<void> => {
    setBusy('save');
    setMsg(undefined);
    const mineNow = { ...plan, title: plan.title.trim() || `${hr.grade}학년 ${hr.cls}반 자리표` };
    try {
      let r: { plan: ISeatPlan; list: ISeatPlan[] };
      try {
        r = await saveSeatPlan(graph, mineNow);
      } catch (e) {
        if (!isSeatChanged(e)) throw e;
        if (!live.current) return;
        if (!(await ask('이 자리표를 연 뒤 다른 기기나 다른 창에서 고쳐 저장한 것이 있습니다. 지금 화면의 자리표로 덮어쓸까요?', '덮어쓰기', { cancelText: '저장하지 않기', safe: true }))) {
          await load(false);
          if (live.current) setMsg({ type: MessageBarType.warning, text: "저장하지 않았습니다. 다른 기기에서 저장한 자리표는 '저장한 자리표'에서 '열기'를 누르면 보입니다." });
          return;
        }
        r = await saveSeatPlan(graph, mineNow, new Date(), true);
      }
      audit('myclass', '자리표 저장', Object.keys(r.plan.seats).length, `${hr.grade}-${hr.cls}`);
      if (!live.current) return;
      setList(r.list);
      // 저장하는 동안 고친 제목·보기 등은 그대로 두고(다시 저장할 것으로 남음) 저장한 때만 넣는다
      setPlan((cur) => cur && { ...cur, title: cur.title === plan.title ? r.plan.title : cur.title, savedAt: r.plan.savedAt });
      setBase(planText(r.plan));
      setLoadErr(undefined);
      setMsg({ type: MessageBarType.success, text: `저장했습니다. ${seatWhere()}` });
    } catch (e) {
      if (live.current) setMsg({ type: MessageBarType.error, text: `저장하지 못했습니다. ${friendlyError(e)}` });
    } finally {
      if (live.current) setBusy(undefined);
    }
  };

  /** 인쇄·PDF에 쓸 그림. 사진은 원본으로 받아 또렷하게 */
  const makeSheet = async (): Promise<{ jpeg: Blob; w: number; h: number; missed: number }> => {
    const pics: { [id: string]: HTMLImageElement } = {};
    let missed = 0;
    if (photo && faces && plan.view.photo !== 'none') {
      const want = Object.keys(plan.seats)
        .map((k) => ({ s: plan.seats[k], item: photoOf(plan.seats[k]) }))
        .filter((x): x is { s: ISeatStudent; item: IPhotoItem } => !!x.item);
      await pool(want, 4, async (x) => {
        try {
          pics[x.s.id] = await toImage(await loadFull(graph, photo.set.driveId, x.item));
        } catch {
          try {
            const b = await loadThumb(graph, photo.set, x.item, 'medium');
            if (!b) throw new Error('없음');
            pics[x.s.id] = await toImage(b);
          } catch {
            missed++;
          }
        }
      });
    }
    const cv = drawSheet(faces ? plan : { ...plan, view: { ...plan.view, photo: 'none' } }, pics);
    return { jpeg: await canvasJpeg(cv), w: cv.width, h: cv.height, missed };
  };
  const output = async (kind: 'print' | 'pdf'): Promise<void> => {
    setBusy(kind);
    setMsg(undefined);
    try {
      const s = await makeSheet();
      const title = plan.title.trim() || `${plan.grade}학년 ${plan.cls}반 자리표`;
      const lost = s.missed ? ` 사진 ${s.missed}장은 받지 못해 이름만 넣었습니다.` : '';
      if (kind === 'pdf') {
        const pdf = jpegPdf(new Uint8Array(await s.jpeg.arrayBuffer()), s.w, s.h, title);
        const hint = saveBlob(new Blob([pdf as unknown as BlobPart], { type: 'application/pdf' }), safeFileName(`${title} ${plan.date}.pdf`), { note: false });
        if (live.current) setMsg({ type: s.missed ? MessageBarType.warning : MessageBarType.success, text: `PDF를 만들었습니다.${lost}${hint ? ` ${hint}` : ''}` });
      } else {
        await printImage(s.jpeg, title);
        if (live.current) setMsg({ type: s.missed ? MessageBarType.warning : MessageBarType.info, text: `인쇄 창이 뜨지 않으면 'PDF로 받기'로 받아 인쇄해 주세요.${lost}` });
      }
      audit('myclass', kind === 'pdf' ? '자리표 PDF 받기' : '자리표 인쇄', Object.keys(plan.seats).length, `${plan.grade}-${plan.cls}`);
    } catch (e) {
      if (live.current) setMsg({ type: MessageBarType.error, text: friendlyError(e) });
    } finally {
      if (live.current) setBusy(undefined);
    }
  };
  const remove = async (p: ISeatPlan): Promise<void> => {
    if (!(await ask(`'${p.title} · ${dateText(p.date)}' 자리표를 지울까요?\n• 내 원드라이브의 자리표 파일에서 빠지고, 앱에서는 되살릴 수 없습니다.`, '지우기', { safe: true }))) return;
    setBusy('del');
    try {
      const l = await removeSeatPlan(graph, p.key);
      if (!live.current) return;
      setList(l);
      setMsg({ type: MessageBarType.success, text: '자리표를 지웠습니다.' });
      if (p.key === plan.key) {
        const mine = l.filter(isMine);
        if (mine.length) open(mine[0], 'view', true);
        else open(fresh(plan), 'setup', false);
      }
    } catch (e) {
      if (live.current) setMsg({ type: MessageBarType.error, text: `지우지 못했습니다. ${friendlyError(e)}` });
    } finally {
      if (live.current) setBusy(undefined);
    }
  };

  const mine = (list || []).filter(isMine);
  const others = (list || []).filter((p) => !isMine(p));
  const savedRow = (p: ISeatPlan): React.ReactElement => (
    <div key={p.key} className={styles.seatSaved}>
      <span className={styles.seatSavedName}>
        <b>{p.title}</b>{' '}
        <span className={styles.muted}>
          {dateText(p.date)}
          {!isMine(p) && ` · ${p.year}학년도 ${p.grade}학년 ${p.cls}반`}
        </span>
        {p.key === plan.key && <span className={styles.seatNow}>지금 보는 자리</span>}
      </span>
      <button
        type="button"
        className={styles.seatMini}
        disabled={!!busy}
        onClick={async () => {
          if (await leave()) {
            setMsg(undefined);
            open(p, 'view', true);
          }
        }}
      >
        열기
      </button>
      {isMine(p) && (
        <button
          type="button"
          className={styles.seatMini}
          disabled={!!busy}
          onClick={async () => {
            if (await leave()) {
              setMsg(undefined);
              open(copyPlan(p, isoDate()), 'swap', false);
            }
          }}
        >
          이 자리로 새로 만들기
        </button>
      )}
      <button type="button" className={`${styles.seatMini} ${styles.seatDanger}`} disabled={!!busy} onClick={() => remove(p)}>
        지우기
      </button>
    </div>
  );
  const savedBox = (mine.length > 0 || others.length > 0) && (
    <div className={styles.section} style={{ marginTop: 12 }}>
      <b>저장한 자리표</b> <span className={styles.muted}>내 원드라이브에 있어서 나만 다시 열 수 있습니다</span>
      {mine.map(savedRow)}
      {others.length > 0 && (
        <p style={{ margin: '8px 0 0' }}>
          <Link onClick={() => setShowOld(!showOld)}>{showOld ? '지난 학년도·다른 반 자리표 접기' : `지난 학년도·다른 반 자리표 ${others.length}개 보기`}</Link>
        </p>
      )}
      {showOld && others.map(savedRow)}
    </div>
  );
  const title = (n: number, t: string, sub: string): React.ReactElement => (
    <div className={styles.seatTitle}>
      <span className={styles.badge}>{n}</span>
      <h3>{t}</h3>
      <span className={styles.muted}>{sub}</span>
    </div>
  );
  const changed = !old && seated > 0 && (diff.gone.length > 0 || diff.added.length > 0) && (
    <MessageBar messageBarType={MessageBarType.warning} isMultiline>
      반 명단과 자리표가 다릅니다.
      {diff.gone.length > 0 && ` 명단에 없는 학생: ${names(diff.gone)}.`}
      {diff.added.length > 0 && ` 자리가 없는 학생: ${names(diff.added)}.`} <Link onClick={match}>명단에 맞추기</Link>
    </MessageBar>
  );

  return (
    <div className={styles.seating}>
      {askEl}
      {loadErr && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          저장한 자리표를 읽지 못했습니다. {loadErr} <Link onClick={() => load(false)}>다시 시도</Link>
        </MessageBar>
      )}
      {!old && enrollFailed(ctx.enrollState) && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          학적변동 엑셀을 읽지 못해 전입·전출이 반영되지 않았습니다. 전출한 학생이 앉아 있거나 전입생이 빠졌을 수 있습니다. <Link onClick={ctx.retryEnroll}>다시 시도</Link>
        </MessageBar>
      )}
      {msg && (
        <MessageBar messageBarType={msg.type} isMultiline onDismiss={() => setMsg(undefined)} dismissButtonAriaLabel="닫기">
          {msg.text}
        </MessageBar>
      )}

      {step === 'setup' && (
        <>
          {title(1, '자리 정하기', '다음부터는 지난번 교실 모양이 그대로 나옵니다.')}
          <div className={styles.seatCols}>
            <div className={styles.seatSide}>
              <div className={`${styles.section} ${styles.seatA}`}>
                <b className={styles.seatH}>줄과 칸</b>
                <Stepper label="세로" unit="줄" value={plan.rows} onChange={(n) => change(resizePlan(plan, n, plan.cols), true)} />
                <Stepper label="가로" unit="칸(통로 포함)" value={plan.cols} onChange={(n) => change(resizePlan(plan, plan.rows, n), true)} />
                <p className={styles.muted}>
                  <b>칸 번호</b>나 <b>줄 번호</b>를 누르면 통로가 됩니다. <b>자리</b>를 누르면 학생을 미리 정하거나 그 자리를 비웁니다.
                </p>
              </div>
              {plan.pins.length > 0 && (
                <div className={`${styles.section} ${styles.seatB}`}>
                  <b className={styles.seatH}>미리 정한 학생</b>
                  <div className={styles.seatChips}>
                    {plan.pins.map((id) => {
                      const at = seatOfStudent(plan, id);
                      const s = at && plan.seats[at];
                      return s ? (
                        <button key={id} type="button" aria-label={`${s.name} 미리 정하기 풀기`} title="풀기" onClick={() => change(unpinStudent(plan, id), true)}>
                          📌 {s.name} ✕
                        </button>
                      ) : null;
                    })}
                  </div>
                </div>
              )}
              <div className={`${styles.section} ${styles.seatC}`}>
                <b className={styles.seatH}>나머지 채우기</b>
                <Segment items={[{ key: 'random', text: '랜덤' }, { key: 'id', text: '학번순' }, { key: 'name', text: '이름순' }]} value={order} onChange={(v) => setOrder(v as SeatOrder)} />
                <div className={styles.seatSegs}>
                  <Segment items={[{ key: 'row', text: '가로로' }, { key: 'col', text: '세로로' }]} value={dir} onChange={(v) => setDir(v as 'row' | 'col')} />
                  <Segment items={[{ key: 'left', text: '왼쪽부터' }, { key: 'right', text: '오른쪽부터' }]} value={from} onChange={(v) => setFrom(v as 'left' | 'right')} />
                </div>
                <button type="button" className={`${styles.seatMain} ${styles.seatWide}`} disabled={short > 0 || !students.length} onClick={fill}>
                  🎲 자리 채우기
                </button>
                {seated > plan.pins.length && (
                  <button type="button" className={`${styles.folderBtn} ${styles.seatWide}`} onClick={() => setStep('swap')}>
                    지금 자리 그대로 다음 →
                  </button>
                )}
              </div>
            </div>
            <div className={styles.seatMapBox}>
              <div className={styles.seatCount}>
                <b>학생 {students.length}명</b>
                <span className={short ? styles.seatShort : styles.seatOk}>{short ? `자리 ${free}개, ${short}개 모자랍니다` : `자리 ${free}개`}</span>
                <span className={styles.spacer} />
                {past.length > 0 && (
                  <button type="button" className={styles.seatMini} onClick={undo}>
                    되돌리기
                  </button>
                )}
                <button
                  type="button"
                  className={styles.seatMini}
                  onClick={() => {
                    const f = fresh();
                    change({ ...f, key: plan.key, title: plan.title, date: plan.date, view: plan.view, savedAt: plan.savedAt }, true);
                  }}
                >
                  처음 모양으로
                </button>
              </div>
              <SeatGrid
                plan={plan}
                step={step}
                photo={faces ? photo : undefined}
                photoOf={photoOf}
                onSeat={(k) => {
                  const { r, c } = cellAt(k);
                  if (isSeat(plan, r, c)) setCell(k);
                  else change(toggleCell(plan, k), true);
                }}
                onRow={(r) => change(toggleRow(plan, r), true)}
                onCol={(c) => change(toggleCol(plan, c), true)}
              />
            </div>
          </div>
          {cell && <SeatSheet plan={plan} cell={cell} students={students} onChange={(p) => change(p, true)} onClose={() => setCell(undefined)} />}
          {savedBox}
        </>
      )}

      {step === 'swap' && (
        <>
          {title(2, '섞고 바꾸기', '바꿀 두 자리를 차례로 누르세요. 빈자리를 누르면 그 자리로 옮깁니다.')}
          {changed}
          <div className={styles.seatCols}>
            <div className={styles.seatSide}>
              {picked.length > 0 && (
                <div className={`${styles.section} ${styles.seatPair}`}>
                  <b className={styles.seatH}>{picked.length === 2 ? `${who(picked[0])}, ${who(picked[1])}` : `${who(picked[0])} 자리와 바꿀 자리를 누르세요`}</b>
                  <div className={styles.seatBtns}>
                    <button type="button" className={styles.seatMain} disabled={picked.length < 2} onClick={() => change(swapSeats(plan, picked[0], picked[1]), true)}>
                      서로 바꾸기
                    </button>
                    <button type="button" className={styles.folderBtn} onClick={() => setPicked([])}>
                      취소
                    </button>
                  </div>
                </div>
              )}
              <div className={`${styles.section} ${styles.seatC}`}>
                <button type="button" className={`${styles.seatMain} ${styles.seatWide}`} disabled={short > 0 || !students.length} onClick={fill}>
                  {order === 'random' ? '🎲 다시 섞기' : `${order === 'id' ? '학번순' : '이름순'}으로 다시 채우기`}
                </button>
                <button
                  type="button"
                  className={`${styles.folderBtn} ${styles.seatWide}`}
                  disabled={!past.length}
                  onClick={undo}
                >
                  되돌리기
                </button>
                {plan.pins.length > 0 && <p className={styles.muted}>📌 미리 정한 학생은 섞어도 그대로 있습니다.</p>}
              </div>
              <div className={`${styles.section} ${styles.seatC}`}>
                <button
                  type="button"
                  className={`${styles.seatGo} ${styles.seatWide}`}
                  onClick={() => {
                    setPicked([]);
                    setStep('view');
                  }}
                >
                  다음: 보기와 저장 →
                </button>
                <button
                  type="button"
                  className={`${styles.folderBtn} ${styles.seatWide}`}
                  onClick={() => {
                    setPicked([]);
                    setStep('setup');
                  }}
                >
                  ← 교실 모양 고치기
                </button>
              </div>
            </div>
            <div className={styles.seatMapBox}>
              <SeatGrid plan={plan} step={step} photo={faces ? photo : undefined} photoOf={photoOf} picked={picked} onSeat={pick} />
            </div>
          </div>
        </>
      )}

      {step === 'view' && (
        <>
          {title(3, '보기와 저장', dirty ? '아직 저장하지 않았습니다.' : old ? '지난 학년도나 다른 반 자리표라 보고 인쇄만 할 수 있습니다.' : `저장한 자리표입니다. 학생 ${seated}명`)}
          {changed}
          <div className={`${styles.section} ${styles.seatOpts}`}>
            <div>
              <b>방향</b>
              <Segment items={[{ key: 'up', text: '칠판이 위로' }, { key: 'desk', text: '교탁에서 본 모습' }]} value={plan.view.flip ? 'desk' : 'up'} onChange={(v) => change({ ...plan, view: { ...plan.view, flip: v === 'desk' } })} />
            </div>
            <div>
              <b>이름</b>
              <Segment items={[{ key: 'name', text: '이름' }, { key: 'id', text: '이름과 학번' }, { key: 'num', text: '번호와 이름' }]} value={plan.view.name} onChange={(v) => change({ ...plan, view: { ...plan.view, name: v as SeatNameMode } })} />
            </div>
            {faces ? (
              <div>
                <b>사진</b>
                <Segment items={[{ key: 'none', text: '없음' }, { key: 'small', text: '작게' }, { key: 'large', text: '크게' }]} value={plan.view.photo} onChange={(v) => change({ ...plan, view: { ...plan.view, photo: v as SeatPhotoSize } })} />
              </div>
            ) : (
              <p className={styles.muted}>앱에 학생 사진이 올라오면 자리마다 얼굴이 함께 보입니다.</p>
            )}
          </div>
          <div className={`${styles.section} ${styles.seatSaveRow}`}>
            <label>
              <b>제목</b>
              <input className={styles.seatInput} value={plan.title} maxLength={60} disabled={old} onChange={(e) => setPlan({ ...plan, title: e.target.value })} />
            </label>
            <label>
              <b>날짜</b>
              <input className={styles.seatInput} type="date" value={plan.date} disabled={old} onChange={(e) => setPlan({ ...plan, date: e.target.value })} />
            </label>
            <div className={styles.seatBtns}>
              <button type="button" className={styles.folderBtn} disabled={!!busy} onClick={() => output('print')}>
                {busy === 'print' ? '만드는 중...' : '🖨️ 인쇄'}
              </button>
              <button type="button" className={styles.folderBtn} disabled={!!busy} onClick={() => output('pdf')}>
                {busy === 'pdf' ? '만드는 중...' : '📄 PDF로 받기'}
              </button>
              {!old && (
                <button type="button" className={styles.seatGo} disabled={!!busy || !dirty} onClick={save}>
                  {busy === 'save' ? '저장하는 중...' : dirty ? '✅ 내 원드라이브에 저장' : '✅ 저장됨'}
                </button>
              )}
            </div>
          </div>
          <SeatGrid plan={plan} step={step} photo={faces ? photo : undefined} photoOf={photoOf} />
          <div className={styles.seatBtns} style={{ margin: '12px 0' }}>
            {!old && (
              <button type="button" className={styles.folderBtn} disabled={!!busy} onClick={() => setStep('swap')}>
                ✏️ 이 자리표 고치기
              </button>
            )}
            <button
              type="button"
              className={styles.folderBtn}
              disabled={!!busy}
              onClick={async () => {
                if (!(await leave())) return;
                setMsg(undefined);
                open(fresh(old ? mine[0] : plan), 'setup', false);
              }}
            >
              🎲 새 자리표 만들기
            </button>
          </div>
          {savedBox}
        </>
      )}
    </div>
  );
}
