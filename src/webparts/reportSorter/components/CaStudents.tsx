import * as React from 'react';
import css from './ClassAssign.module.scss';
import tt from './TtMake.module.scss';
import {
  ICaDraft,
  ICaRange,
  ICaStudent,
  JOB_GRADE,
  MAIN,
  MAX_CLS,
  RANKS,
  SIDES,
  SIDE_NAME,
  Side,
  byKey,
  checkRoster,
  classesOf,
  dropStudents,
  dupes,
  jobAlone,
  loose,
  looseClasses,
  oldClass,
  pairsOf,
  pickCol,
  scoreOf,
  setFrom,
  setRange,
  setScore,
  setSide,
  shownName,
  sideOf,
  namesakes,
  twins
} from '../services/classAssign';
import { dropBoth, putScores } from '../services/caJob';
import { CA_ACCEPT, ICaRead, readCaFile } from '../services/caRead';
import { IStudent } from '../services/classify';
import { CertReadError } from '../services/volunteerCert';
import { studentId } from '../services/newYear';
import { CaJob } from './CaJob';
import { CaAsk, CaChange, SideTag, score } from './CaParts';

interface IProps {
  draft: ICaDraft;
  change: CaChange;
  ask: CaAsk;
  /** 앱에 있는 지금 학생들 */
  students: IStudent[];
  toGrade: (g: 1 | 2 | 3) => void;
  /** 앞서 저장한 새 3학년 배정의 직업반(새 반의 처음 값) */
  jobFirst?: ICaRange;
}
const GRADES: { g: 1 | 2 | 3; text: string }[] = [
  { g: 1, text: '새 1학년 (신입생)' },
  { g: 2, text: '새 2학년 (지금 1학년)' },
  { g: 3, text: '새 3학년 (지금 2학년)' }
];

/** 학생을 바꿔 넣으면서 사라진 쌍 */
function brokenOff(a: ICaDraft, b: ICaDraft): string[] {
  const m = byKey(a);
  const has = byKey(b);
  const care = a.care.filter((k) => m[k] && !has[k]).map((k) => `따로 챙길 학생 ${shownName(a, m[k])}`);
  const own = a.list.filter((s) => s.own && !has[s.k]).map((s) => `${s.side ? SIDE_NAME[s.side] : '한쪽'}으로 따로 정한 학생 ${shownName(a, s)}`);
  return RANKS.reduce((l: string[], r) => l.concat(pairsOf(a.groups[r]).filter(([x, y]) => (!has[x] || !has[y]) && m[x] && m[y]).map(([x, y]) => `${r}순위 ${shownName(a, m[x])}, ${shownName(a, m[y])}`)), []).concat(care, own);
}
/** 1. 학생과 성적: 성적 엑셀 하나를 넣고, 몇 반부터 몇 반까지가 일반반이고 과중반인지 고른다 */
export function CaStudents(p: IProps): React.ReactElement {
  const { draft, change } = p;
  const [read, setRead] = React.useState<{ r: ICaRead; gone: string[] } | undefined>();
  const [err, setErr] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  /** 이 화면에서 점수를 적어 넣은 학생(잘못 적었으면 고칠 수 있게 표에 남긴다) */
  const [typed, setTyped] = React.useState<string[]>([]);
  /** 엑셀을 넣은 횟수(적던 점수 칸을 새로 그리게) */
  const [round, setRound] = React.useState(0);
  const [over, setOver] = React.useState(false);
  const pick = React.useRef<HTMLInputElement>(null);
  const live = React.useRef(true);
  const now = React.useRef(draft);
  now.current = draft;
  React.useEffect(() => {
    live.current = true;
    return () => {
      live.current = false;
    };
  }, []);
  const take = async (files: File[]): Promise<void> => {
    if (busy || !files.length) return;
    if (files.length > 1) {
      setErr('엑셀은 한 번에 하나씩 넣어 주세요. 일반반과 과중반이 한 파일에 함께 있으면 됩니다.');
      return;
    }
    const f = files[0];
    const grade = now.current.grade;
    setBusy(true);
    setErr('');
    setRead(undefined);
    try {
      const r = await readCaFile(f, grade - 1);
      if (!live.current || now.current.grade !== grade) return;
      let keep = false;
      if (r.rows.length && now.current.list.length) {
        let stop = false;
        const fresh = await p.ask(`이미 넣은 학생이 ${now.current.list.length}명 있습니다. 새 엑셀에는 ${r.rows.length}명이 있습니다.\n• 새 엑셀로 바꾸기: 새 엑셀에 없는 학생은 빠집니다.\n• 더하기: 지금 학생은 그대로 두고 점수를 채우며, 없는 학생을 더합니다.\n같은 학생의 분리·같은 반 배정은 어느 쪽이든 이어집니다.`, '새 엑셀로 바꾸기', { cancelText: '더하기', title: '엑셀을 어떻게 넣을까요?', onDismiss: () => (stop = true) });
        if (stop || !live.current || now.current.grade !== grade) return;
        keep = !fresh;
      }
      let gone: string[] = [];
      if (r.rows.length) {
        gone = brokenOff(now.current, putScores(now.current, r.rows, r.cols, f.name, keep));
        change((d) => putScores(d, r.rows, r.cols, f.name, keep));
      }
      setRead({ r, gone });
      setTyped([]);
      setRound((x) => x + 1);
    } catch (e) {
      // 오류 글에 파일 내용이 섞이지 않게, 아는 오류만 그대로 보인다
      if (live.current) setErr(e instanceof CertReadError ? e.message : '엑셀을 읽지 못했습니다. 파일을 다시 저장해 올려 주세요.');
    } finally {
      if (live.current) setBusy(false);
    }
  };
  const dup = dupes(draft);
  const same = twins(draft);
  // 같은 반에 두기로 하신 학생만 있는 이름은 뺀다
  const alike = namesakes(draft).filter((x) => x.apart.length > 0 && !jobAlone(draft, x.side));
  const many = alike.filter((x) => !x.fits);
  const alikeText = (l: typeof alike): string => l.map((x) => `${x.name} ${x.ks.length}명(${SIDE_NAME[x.side]})`).join(', ');
  const free = loose(draft);
  // 한 반뿐인 직업반은 성적을 보지 않는다
  const blank = draft.list.filter((s) => scoreOf(draft, s) === undefined && !(s.side && jobAlone(draft, s.side)));
  const scored = draft.list.length > 0 && !!draft.col;
  return (
    <>
      <div className={tt.card}>
        <div className={css.head}>
          <b>어느 학년 반을 나눌까요?</b>
          <span className={`${tt.seg} ${css.grades}`}>
            {GRADES.map((x) => (
              <button key={x.g} type="button" aria-pressed={draft.grade === x.g} onClick={() => draft.grade !== x.g && p.toGrade(x.g)}>
                {x.text}
              </button>
            ))}
          </span>
        </div>
        <div
          className={`${tt.drop} ${over ? tt.dropOn : ''} ${css.gap}`}
          onDragOver={(e) => {
            e.preventDefault();
            setOver(true);
          }}
          onDragLeave={() => setOver(false)}
          onDrop={(e) => {
            e.preventDefault();
            setOver(false);
            void take(Array.from(e.dataTransfer.files));
          }}
        >
          <button type="button" className={tt.dropBtn} disabled={busy} onClick={() => pick.current && pick.current.click()}>
            {busy ? '읽는 중...' : <>📎 {draft.grade === 1 ? '반배치고사 점수' : `지금 ${draft.grade - 1}학년 성적`} 엑셀을 끌어 놓거나 <u>파일 고르기</u></>}
          </button>
          <span className={tt.muted}>{draft.grade === 1 ? '수험 번호, 이름, 점수가 있으면 됩니다.' : '1반부터 끝 반까지 한 파일로 넣습니다. 학번, 이름, 점수가 있으면 됩니다.'}</span>
          <input
            ref={pick}
            type="file"
            accept={CA_ACCEPT}
            hidden
            onChange={(e) => {
              const l = Array.from(e.target.files || []);
              e.target.value = '';
              void take(l);
            }}
          />
          {draft.files.length > 0 && (
            <div className={tt.files}>
              {draft.files.map((f) => (
                <span key={f} className={tt.file} style={{ paddingRight: 11 }}>
                  📊 {f}
                </span>
              ))}
            </div>
          )}
        </div>
        {err && (
          <p className={tt.badText} role="alert">
            {err}
          </p>
        )}
        {read && (
          <div role="status">
            {read.r.rows.length > 0 && <p className={tt.noteOk}>{read.r.rows.length}명을 넣었습니다.</p>}
            {read.gone.length > 0 && (
              <div className={tt.noteWarn} role="alert">
                새 엑셀에 없거나 이름, 학번이 달라진 학생이 있어 다음이 빠졌습니다. 같은 학생이면 다시 넣어 주세요.
                <ul className={tt.list}>
                  {read.gone.slice(0, 30).map((x) => (
                    <li key={x}>{x}</li>
                  ))}
                  {read.gone.length > 30 && <li>그 밖에 {read.gone.length - 30}가지</li>}
                </ul>
              </div>
            )}
            {read.r.notes.map((x) => (
              <p key={x} className={tt.warnText}>
                {x}
              </p>
            ))}
            {read.r.bad.length > 0 && <Bad l={read.r.bad} />}
          </div>
        )}
      </div>

      {draft.list.length > 0 && (
        <div className={css.two}>
          {MAIN.map((s) => (
            <SideCard key={s} side={s} {...p} />
          ))}
        </div>
      )}
      {draft.grade === JOB_GRADE && (
        <CaJob
          draft={draft}
          change={change}
          ask={p.ask}
          first={p.jobFirst}
          range={(value, set) => <Range value={value} label="직업반 새 반" onChange={set} />}
          table={sideOf(draft, 'j').length > 0 && <Table {...p} l={sideOf(draft, 'j')} side="j" />}
        />
      )}
      {draft.list.length > 0 && (
        <>
          {free.length > 0 && <Loose {...p} free={free} />}
          {dup.length > 0 && (
            <div className={`${tt.card} ${tt.warn}`} style={{ marginBottom: 14 }}>
              <b>두 번 들어 있는 학생이 있습니다</b>
              <ul className={css.sum}>
                {dup.map((x) => (
                  <li key={x.b.k}>
                    <span>
                      {x.a.id || x.a.exam} {x.a.name}
                      {x.a.name !== x.b.name ? `, ${x.b.name}` : ''}
                    </span>
                    <span className={tt.line}>
                      {[x.a, x.b].map((y, i) => (
                        <button key={y.k} type="button" className={tt.btn} onClick={() => change((d) => dropStudents(d, [y.k]))}>
                          {x.a.name === x.b.name ? `${i + 1}번째 것 빼기` : `${y.name} 빼기`}
                        </button>
                      ))}
                    </span>
                  </li>
                ))}
              </ul>
            </div>
          )}
          {same.length > 0 && (
            <p className={tt.noteWarn}>
              이름이 같은 학생이 있습니다: {same.map((l) => `${l[0].name} ${l.length}명`).join(', ')}. 두 번 넣은 것이 아닌지 봐 주세요.
            </p>
          )}
          {alike.length > 0 && (
            <p className={css.info}>
              이름이 같은 학생은 저절로 서로 다른 반에 넣습니다: <b>{alikeText(alike.slice(0, 10))}</b>
              {alike.length > 10 && ` 외 ${alike.length - 10}가지`}
              {many.length > 0 && `. 이 가운데 ${alikeText(many.slice(0, 10))}은 반 수보다 많아 되도록 고르게 흩어 넣습니다.`}
            </p>
          )}
          {draft.grade !== 1 && <Roster {...p} />}
          <div className={css.two}>
            <div className={tt.card}>
              <div className={tt.line} style={{ alignItems: 'flex-start', gap: 18 }}>
                <label>
                  <b style={{ display: 'block', marginBottom: 6 }}>나눌 때 볼 점수</b>
                  <select value={draft.col} disabled={!draft.cols.length} onChange={(e) => change((d) => pickCol(d, e.target.value))} style={{ minWidth: 180, maxWidth: '100%' }}>
                    {!draft.cols.length && <option value="">점수 칸이 없습니다</option>}
                    {draft.cols.map((c) => (
                      <option key={c} value={c}>
                        {c}
                      </option>
                    ))}
                  </select>
                </label>
                <div>
                  <b style={{ display: 'block', marginBottom: 6 }}>점수 읽는 법</b>
                  <span className={tt.seg}>
                    <button type="button" aria-pressed={!draft.low} onClick={() => change((d) => ({ ...d, low: false }))}>
                      높을수록 잘함
                    </button>
                    <button type="button" aria-pressed={!!draft.low} onClick={() => change((d) => ({ ...d, low: true }))}>
                      낮을수록 잘함 (등급)
                    </button>
                  </span>
                </div>
              </div>
              {!scored && <p className={tt.warnText}>점수가 없어 성적은 보지 않고 인원과 분리, 같은 반만 맞춥니다.</p>}
              {scored && (blank.length > 0 || typed.some((x) => x.indexOf(`${draft.col}|`) === 0)) && <Blank key={`${round}|${draft.col}`} draft={draft} change={change} l={draft.list.filter((s) => blank.indexOf(s) >= 0 || typed.indexOf(`${draft.col}|${s.k}`) >= 0)} n={blank.length} done={(k) => setTyped((x) => x.concat(`${draft.col}|${k}`))} />}
            </div>
            <div className={`${tt.card} ${css.slot}`}>
              <b>📚 선택 과목</b>
              <p style={{ margin: '6px 0 0' }} className={tt.muted}>
                담당자와 정한 뒤 이 자리에 넣습니다. 지금은 비워 두었습니다.
              </p>
            </div>
          </div>
        </>
      )}
      <p className={tt.muted}>🔒 넣은 성적은 담당자 본인 원드라이브에만 저장되고 AI에 보내지 않습니다.</p>
    </>
  );
}

function Bad({ l }: { l: string[] }): React.ReactElement {
  const [all, setAll] = React.useState(false);
  return (
    <div className={tt.noteWarn}>
      넣지 못한 줄이 {l.length}개 있습니다. 엑셀을 고쳐 다시 넣어 주세요.
      <ul className={tt.list}>
        {(all ? l : l.slice(0, 5)).map((x) => (
          <li key={x}>{x}</li>
        ))}
      </ul>
      {l.length > 5 && !all && (
        <button type="button" className={tt.link} onClick={() => setAll(true)}>
          {l.length - 5}개 더 보기
        </button>
      )}
    </div>
  );
}

/** 반 고르는 칸: ○반부터 ○반까지 */
function Range(p: { value?: ICaRange; label: string; onChange: (r: ICaRange | undefined) => void }): React.ReactElement {
  const v = p.value;
  const one = (which: 'from' | 'to'): React.ReactElement => (
    <select
      aria-label={`${p.label} ${which === 'from' ? '첫 반' : '끝 반'}`}
      value={v ? v[which] : ''}
      onChange={(e) => {
        const n = Number(e.target.value);
        if (!n) {
          p.onChange(undefined);
          return;
        }
        const next = v ? { ...v, [which]: n } : { from: n, to: n };
        // 첫 반을 끝 반보다 뒤로 고르면 끝 반도 함께 옮긴다
        if (which === 'from' && next.to < n) next.to = n;
        if (which === 'to' && next.from > n) next.from = n;
        p.onChange(next);
      }}
    >
      <option value="">{v ? '없음' : '고르기'}</option>
      {Array.from({ length: MAX_CLS }, (_, i) => i + 1).map((n) => (
        <option key={n} value={n}>
          {n}
        </option>
      ))}
    </select>
  );
  return (
    <>
      {one('from')} 반부터 {one('to')} 반까지
    </>
  );
}

function SideCard(p: IProps & { side: Side }): React.ReactElement {
  const { draft, change, side } = p;
  const l = sideOf(draft, side);
  const cls = classesOf(draft, side).length;
  // 신입생 파일처럼 반 번호가 하나도 없으면 지금 반은 고를 것이 없다
  const known = draft.list.some((s) => oldClass(s) !== undefined);
  const ids = l.map((s) => s.id).filter((x): x is string => !!x).sort();
  const each = cls ? [Math.floor(l.length / cls), Math.ceil(l.length / cls)] : [0, 0];
  return (
    <div className={`${tt.card} ${side === 'g' ? css.sideG : css.sideS}`}>
      <div className={css.head}>
        <h3>{SIDE_NAME[side]}</h3>
        <b className={tt.push}>{l.length}명</b>
      </div>
      {known && (
        <div className={css.pickRow}>
          <b>지금</b>
          <Range value={draft.from[side]} label={`${SIDE_NAME[side]} 지금 반`} onChange={(r) => change((d) => setFrom(d, side, r))} />
        </div>
      )}
      <div className={css.pickRow}>
        <b>새 반</b>
        <Range value={draft.range[side]} label={`${SIDE_NAME[side]} 새 반`} onChange={(r) => change((d) => setRange(d, side, r))} />
        {cls > 0 && l.length > 0 && <span className={`${tt.muted} ${tt.push}`}>한 반에 {each[0] === each[1] ? each[0] : `${each[0]}~${each[1]}`}명</span>}
      </div>
      {ids.length > 0 && (
        <p className={tt.muted} style={{ margin: '8px 0 0' }}>
          지금 학번 {ids[0]}부터 {ids[ids.length - 1]}까지
        </p>
      )}
      {l.length > 0 ? <Table {...p} l={l} /> : <p className={tt.muted}>{!loose(draft).length ? '학생이 없습니다. 없으면 이대로 두면 됩니다.' : known ? '지금 몇 반부터 몇 반까지인지 고르면 학생이 들어옵니다.' : "아래 '아직 일반반도 과중반도 아닌 학생'에서 골라 넣습니다."}</p>}
    </div>
  );
}

/** 학생 표: 처음에는 넷만, 펼치면 모두. 고른 학생은 다른 쪽으로 옮기거나 뺀다 */
function Table(p: IProps & { l: ICaStudent[]; side?: Side; all?: boolean }): React.ReactElement {
  const { draft, change, l } = p;
  const [open, setOpen] = React.useState(!!p.all);
  const [on, setOn] = React.useState<string[]>([]);
  const picked = on.filter((k) => l.some((s) => s.k === k));
  const shown = open ? l : l.slice(0, 4);
  const no = draft.grade === 1 ? '수험 번호' : '지금 학번';
  const classes = l.some((s) => oldClass(s) !== undefined);
  const move = (side: Side | undefined): void => {
    change((d) => setSide(d, picked, side));
    setOn([]);
  };
  const drop = async (): Promise<void> => {
    if (!(await p.ask(`고른 학생 ${picked.length}명을 뺄까요?\n이 학생이 든 분리와 같은 반 묶음에서도 빠집니다.`, '빼기'))) return;
    change((d) => dropBoth(d, picked));
    setOn([]);
  };
  const own = l.filter((s) => picked.indexOf(s.k) >= 0 && s.own).length > 0;
  return (
    <>
      <div className={css.tall}>
        <table className={css.list} style={classes ? undefined : { minWidth: 0 }}>
          <thead>
            <tr>
              {open && (
                <th style={{ width: 30 }}>
                  <input type="checkbox" className={tt.check} aria-label="모두 고르기" checked={picked.length === l.length} onChange={(e) => setOn(e.target.checked ? l.map((s) => s.k) : [])} />
                </th>
              )}
              <th>{no}</th>
              <th>이름</th>
              {classes && <th>지금 반</th>}
              <th>점수</th>
            </tr>
          </thead>
          <tbody>
            {shown.map((s) => (
              <tr key={s.k}>
                {open && (
                  <td>
                    <input type="checkbox" className={tt.check} aria-label={`${s.name} 고르기`} checked={picked.indexOf(s.k) >= 0} onChange={(e) => setOn(e.target.checked ? picked.concat(s.k) : picked.filter((k) => k !== s.k))} />
                  </td>
                )}
                <td>{s.id || s.exam || '없음'}</td>
                <td>
                  <b>{s.name}</b> {s.own && !!oldClass(s) && p.side !== 'j' && <span className={tt.muted}>따로 정함</span>}
                </td>
                {classes && <td>{oldClass(s) ? `${oldClass(s)}반` : ''}</td>}
                <td>{score(scoreOf(draft, s)) || <span className={tt.warnText}>없음</span>}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      {!p.all && l.length > 4 && (
        <button type="button" className={tt.link} aria-expanded={open} onClick={() => (setOpen(!open), setOn([]))}>
          {open ? '접기' : `모두 보기 (${l.length - 4}명 더)`}
        </button>
      )}
      {open && (
        <div className={tt.line} style={{ marginTop: 8 }}>
          {picked.length ? <span>{picked.length}명을</span> : <span className={tt.muted}>학생을 체크하면 다른 쪽으로 옮기거나 뺄 수 있습니다.</span>}
          {picked.length > 0 &&
            (draft.job ? SIDES : MAIN).filter((s) => s !== p.side).map((s) => (
              <button key={s} type="button" className={tt.btn} onClick={() => move(s)}>
                {SIDE_NAME[s]}으로
              </button>
            ))}
          {own && (
            <button type="button" className={tt.btn} onClick={() => move(undefined)}>
              반 번호대로 되돌리기
            </button>
          )}
          {picked.length > 0 && (
            <button type="button" className={tt.btn} onClick={() => void drop()}>
              빼기
            </button>
          )}
        </div>
      )}
    </>
  );
}

/** 어느 쪽에도 안 고른 반의 학생. 짐작해 넣지 않고 그대로 보여 준다 */
function Loose(p: IProps & { free: ICaStudent[] }): React.ReactElement {
  const { draft, free } = p;
  const l = looseClasses(draft);
  const some = l.filter((x) => x.c !== undefined);
  const none = l.filter((x) => x.c === undefined)[0];
  return (
    <div className={`${tt.card} ${tt.warn}`} style={{ marginBottom: 14 }}>
      <b>아직 일반반도 과중반도 아닌 학생 {free.length}명</b>
      {some.filter((x) => !x.both).length > 0 && (
        <p style={{ margin: '6px 0 0' }}>
          {some
            .filter((x) => !x.both)
            .map((x) => `${x.c}반(${x.n}명)`)
            .join(', ')}
          은 어느 쪽에도 고르지 않은 반입니다. 위에서 반 범위를 고르면 저절로 들어갑니다.
        </p>
      )}
      {some.filter((x) => x.both).length > 0 && <p style={{ margin: '6px 0 0' }}>{some.filter((x) => x.both).map((x) => `${x.c}반(${x.n}명)`).join(', ')}은 일반반과 과중반에 모두 고른 반입니다. 한쪽만 되게 고쳐 주세요.</p>}
      {none && <p style={{ margin: '6px 0 0' }}>{none.n}명은 엑셀에 반 번호가 없습니다. 아래에서 체크해 일반반이나 과중반으로 보내 주세요.</p>}
      <div style={{ background: 'var(--rs-card)', borderRadius: 10, padding: '0 10px 10px', marginTop: 10 }}>
        <Table {...p} l={free} all />
      </div>
    </div>
  );
}

/** 점수가 비어 있는 학생에게 적어 넣기 */
function Blank({ draft, change, l, n, done }: { draft: ICaDraft; change: CaChange; l: ICaStudent[]; n: number; done: (k: string) => void }): React.ReactElement {
  const [open, setOpen] = React.useState(false);
  const [text, setText] = React.useState<{ [k: string]: string }>({});
  const [bad, setBad] = React.useState('');
  const put = (k: string): void => {
    if (text[k] === undefined) return;
    const t = text[k].trim();
    if (!setScore(draft, k, t)) {
      setBad(k);
      return;
    }
    setBad('');
    done(k);
    change((d) => setScore(d, k, t) || d);
  };
  return (
    <div>
      <p className={tt.warnText}>
        {n ? `점수가 없는 학생이 ${n}명 있습니다. 그대로 두면 가운데 성적으로 보고 나누고, 반 평균에는 넣지 않습니다.` : '점수가 없던 학생의 점수를 모두 적었습니다.'}{' '}
        <button type="button" className={tt.link} aria-expanded={open} onClick={() => setOpen(!open)}>
          {open ? '접기' : '점수 적어 넣기'}
        </button>
      </p>
      {open && (
        <div className={css.tall}>
          <table className={css.list} style={{ minWidth: 0 }}>
            <tbody>
              {l.map((s) => (
                <tr key={s.k}>
                  <td>{s.side && <SideTag s={s.side} />}</td>
                  <td>
                    {s.id || s.exam} <b>{s.name}</b>
                  </td>
                  <td>
                    <input
                      type="text"
                      inputMode="decimal"
                      aria-label={`${s.name} ${draft.col}`}
                      aria-invalid={bad === s.k}
                      value={text[s.k] === undefined ? score(scoreOf(draft, s)) : text[s.k]}
                      onChange={(e) => setText({ ...text, [s.k]: e.target.value })}
                      onBlur={() => put(s.k)}
                      onKeyDown={(e) => e.key === 'Enter' && put(s.k)}
                    />
                    {bad === s.k && <span className={tt.badText}> 숫자로</span>}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}

/** 앱에 있는 학생 정보와 견주기(사용자 요청 2026-12-28). 이 화면 안에서만 견주고 어디에도 보내지 않는다. 신입생에는 없다 */
function Roster({ draft, students }: IProps): React.ReactElement {
  const now = draft.grade - 1;
  const base = React.useMemo(() => students.filter((s) => s.grade === now).map((s) => ({ id: studentId(s.grade, s.cls, s.num), name: s.name, formal: s.formalName })), [students, now]);
  const r = React.useMemo(() => checkRoster(draft, base), [draft, base]);
  if (!r)
    return (
      <div className={`${tt.card} ${tt.warn}`}>
        <b>앱의 학생 정보와 견주지 못했습니다</b>
        <p style={{ margin: '6px 0 0' }}>앱에서 지금 {now}학년 학생 정보를 읽지 못했습니다. 빠지거나 더 들어온 학생이 있는지 확인되지 않은 상태입니다. 앱을 새로 고친 뒤 다시 봐 주세요.</p>
      </div>
    );
  const parts: { key: string; title: string; l: string[] }[] = [
    { key: 'missing', title: '앱에는 있는데 엑셀에 없는 학생', l: r.missing.map((x) => `${x.id} ${x.name}`) },
    { key: 'extra', title: '엑셀에는 있는데 앱에 없는 학생', l: r.extra.map((s) => `${s.id || '학번 없음'} ${s.name}`) },
    { key: 'renamed', title: '학번은 같은데 이름이 다른 학생', l: r.renamed.map((x) => `${x.s.id} 엑셀 ${x.s.name}, 앱 ${x.name}`) },
    { key: 'moved', title: '이름은 같은데 학번이 다른 학생', l: r.moved.map((x) => `${x.s.name} 엑셀 ${x.s.id || '학번 없음'}, 앱 ${x.id}`) }
  ].filter((x) => x.l.length > 0);
  if (!parts.length)
    return (
      <div className={`${tt.card} ${tt.good}`} role="status">
        <b className={css.okText}>✓ 앱에 있는 지금 {now}학년 {r.total}명과 모두 맞습니다.</b> 빠지거나 더 들어온 학생이 없습니다.
      </div>
    );
  return (
    <div className={`${tt.card} ${tt.warn}`} role="status">
      <b>앱에 있는 지금 {now}학년 {r.total}명과 다른 점이 있습니다</b>
      <p className={tt.muted} style={{ margin: '4px 0 0' }}>
        전학이나 휴학처럼 까닭이 있으면 그대로 진행해도 됩니다.
      </p>
      <ul className={css.sum}>
        {parts.map((x) => (
          <Diff key={x.key} title={x.title} l={x.l} />
        ))}
      </ul>
    </div>
  );
}
function Diff({ title, l }: { title: string; l: string[] }): React.ReactElement {
  const [open, setOpen] = React.useState(false);
  return (
    <li>
      <span>
        {title} <b>{l.length}명</b>
      </span>
      <button type="button" className={tt.btn} aria-expanded={open} onClick={() => setOpen(!open)}>
        {open ? '접기' : '누구인지 보기'}
      </button>
      {open && <p>{l.join(' · ')}</p>}
    </li>
  );
}
