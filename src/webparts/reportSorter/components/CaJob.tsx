import * as React from 'react';
import css from './ClassAssign.module.scss';
import tt from './TtMake.module.scss';
import { IJobOdd, JobOddKind, addJob, dropJob, dropJobRow, jobOdds, pickJob, putJob } from '../services/caJob';
import { CA_ACCEPT, ICaRead, readCaFile } from '../services/caRead';
import { ICaDraft, ICaRange, JOB_GRADE, SIDE_NAME, classesOf, oldClass, overlaps, setRange, sideOf } from '../services/classAssign';
import { CertReadError } from '../services/volunteerCert';
import { CaAsk, CaChange, brokenOff } from './CaParts';

const WHY: { [k in JobOddKind]: string } = {
  none: '성적 엑셀에 없는 학생입니다.',
  name: '학번은 같은데 이름이 다릅니다.',
  id: '이름은 같은데 학번이 다릅니다.',
  cls: '이름은 같은데 반이 다릅니다.',
  many: '이름이 같은 학생이 여럿이라 누구인지 알 수 없습니다.',
  twice: '같은 이름이 명단에 두 번 있는데 성적 엑셀에는 한 명뿐입니다.',
  out: '지금 직업반에 없습니다.'
};
/** 명단에 점수 칸이 없는 것은 당연하므로 점수 얘기는 알리지 않는다 */
const useful = (r: ICaRead): string[] => r.notes.filter((x) => !/점수|학번을 알 수 없는/.test(x));
const plain = (x: string): string => (/^머리글 줄/.test(x) ? "머리글 줄(학번, 이름)을 찾지 못했습니다. 첫 줄에 '학번'과 '이름'을 적어 주세요." : x.replace('학번이나 점수가 없습니다', '학번이 없습니다').replace('학번도 점수도 없어', '학번이 없어'));

/** 새 3학년 직업반: 명단 엑셀(학번, 이름)을 따로 올리면 그 학생만 따로 둔다(사용자 2026-12-28) */
export function CaJob(p: { draft: ICaDraft; change: CaChange; ask: CaAsk; /** 앞서 저장한 새 3학년 배정의 직업반 */ first?: ICaRange; range: (value: ICaRange | undefined, set: (r: ICaRange | undefined) => void) => React.ReactNode; table: React.ReactNode }): React.ReactElement {
  const { draft, change } = p;
  const [busy, setBusy] = React.useState(false);
  const [err, setErr] = React.useState('');
  const [read, setRead] = React.useState<{ n: number; bad: string[]; notes: string[] } | undefined>();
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
      setErr('명단 엑셀은 한 번에 하나씩 넣어 주세요.');
      return;
    }
    setBusy(true);
    setErr('');
    setRead(undefined);
    try {
      const r = await readCaFile(files[0], JOB_GRADE - 1);
      if (!live.current) return;
      const size = now.current.list.length;
      // 성적 엑셀을 여기에 잘못 넣으면 모두 직업반이 되므로 먼저 묻는다
      if (r.rows.length && (r.cols.length > 0 || (size > 0 && r.rows.length * 2 > size))) {
        const ok = await p.ask(`${r.cols.length > 0 ? '점수가 함께 든 엑셀입니다.' : '지금 학생의 절반이 넘는 명단입니다.'} 직업반 명단이 맞나요?\n넣으면 이 엑셀의 ${r.rows.length}명을 모두 직업반으로 보냅니다.`, '직업반 명단이 맞습니다');
        if (!live.current || !ok) return;
      }
      const gone = r.rows.length ? brokenOff(now.current, putJob(now.current, r.rows, files[0].name, p.first)) : [];
      if (r.rows.length) change((d) => (d.grade === JOB_GRADE ? putJob(d, r.rows, files[0].name, p.first) : d));
      setRead({ n: r.rows.length, bad: r.bad.map(plain).concat(!r.rows.length && now.current.job ? ['앞서 올린 명단을 그대로 두었습니다.'] : []), notes: useful(r).concat(gone.length ? [`새 명단에 없는 학생이 빠지면서 함께 사라진 것: ${gone.slice(0, 10).join(' / ')}${gone.length > 10 ? ` 외 ${gone.length - 10}가지` : ''}`] : []) });
    } catch (e) {
      if (live.current) setErr(e instanceof CertReadError ? e.message : '엑셀을 읽지 못했습니다. 파일을 다시 저장해 올려 주세요.');
    } finally {
      if (live.current) setBusy(false);
    }
  };
  const clear = async (): Promise<void> => {
    const next = dropJob(draft);
    const gone = draft.list.length - next.list.length;
    const care = draft.care.length !== next.care.length;
    const pairs = JSON.stringify(draft.groups) !== JSON.stringify(next.groups);
    if (!(await p.ask(`직업반을 없앨까요?\n직업반 학생은 원래 있던 쪽으로 돌아갑니다.${gone ? ` 성적 엑셀에 없이 명단을 보고 넣은 ${gone}명은 ${pairs ? '분리나 같은 반 묶음에서도 ' : ''}빠집니다.${care ? ' 그 학생의 따로 챙길 학생 표시도 지워집니다.' : ''}` : ''}`, '없애기'))) return;
    change(dropJob);
    setRead(undefined);
  };
  const { job } = draft;
  const l = sideOf(draft, 'j');
  const odds = jobOdds(draft);
  const both = overlaps(draft).filter((x) => x.indexOf(SIDE_NAME.j) >= 0);
  const cls = classesOf(draft, 'j').length;
  return (
    <div
      className={`${tt.card} ${job ? css.sideJ : ''}`}
      style={{ marginBottom: 14 }}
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
      <div className={css.head}>
        <h3>직업반</h3>
        {job ? <b className={tt.push}>{l.length}명</b> : <span className={tt.muted}>직업반으로 갈 학생이 없으면 그대로 두면 됩니다.</span>}
      </div>
      {job && (
        <div className={css.pickRow}>
          <b>새 반</b>
          {p.range(draft.range.j, (r) => change((d) => setRange(d, 'j', r)))}
        </div>
      )}
      {both.map((x) => (
        <p key={x} className={tt.badText} role="alert">
          {x} 직업반이나 다른 쪽의 새 반을 고쳐 주세요.
        </p>
      ))}
      <div className={`${tt.drop} ${over ? tt.dropOn : ''}`} style={{ marginTop: 10 }}>
        <button type="button" className={tt.dropBtn} disabled={busy} onClick={() => pick.current && pick.current.click()}>
          {busy ? '읽는 중...' : <>📎 직업반 명단 엑셀을 끌어 놓거나 <u>{job ? '다른 명단 고르기' : '명단 고르기'}</u></>}
        </button>
        <span className={tt.muted}>학번과 이름만 있으면 됩니다. 성적은 성적 엑셀에 있는 것을 씁니다.</span>
        <input
          ref={pick}
          type="file"
          accept={CA_ACCEPT}
          aria-label="직업반 명단 엑셀"
          hidden
          onChange={(e) => {
            const f = Array.from(e.target.files || []);
            e.target.value = '';
            void take(f);
          }}
        />
        {job && (
          <div className={tt.files}>
            <span className={tt.file} style={{ paddingRight: 11 }}>
              📋 {job.file} ({job.rows.length}명)
            </span>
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
          {read.notes.concat(read.bad).map((x, i) => (
            <p key={i} className={tt.warnText}>
              {x}
            </p>
          ))}
        </div>
      )}
      {job && !draft.list.length && <p className={tt.muted}>성적 엑셀을 넣으면 명단의 학생을 찾아 직업반으로 보냅니다.</p>}
      {job && draft.list.length > 0 && !odds.length && job.rows.length > 0 && <p className={css.okText}>✓ 명단에서 읽은 {job.rows.length}명을 모두 직업반에 넣었습니다.</p>}
      {odds.length > 0 && <Odds odds={odds} change={change} n={job!.rows.length} />}
      {l.length > 0 && cls === 1 && (
        <p className={tt.muted} style={{ margin: '8px 0 0' }}>
          직업반 학생은 일반반과 과중반을 나눌 때 인원과 성적에 넣지 않습니다. 번호는 이름 가나다순입니다.
        </p>
      )}
      {p.table}
      {job && (
        <div className={tt.line} style={{ marginTop: 8 }}>
          <button type="button" className={tt.text} onClick={() => void clear()}>
            직업반 없애기
          </button>
        </div>
      )}
    </div>
  );
}

/** 직업반에 저절로 넣지 못한 줄: 누구인지 담당자가 고른다 */
function Odds({ odds, change, n }: { odds: IJobOdd[]; change: CaChange; n: number }): React.ReactElement {
  return (
    <div className={`${tt.noteWarn}`} role="alert">
      <b>
        명단 {n}명 가운데 {odds.length}명은 아직 직업반에 넣지 않았습니다. 한 명씩 정해 주세요.
      </b>
      <ul className={`${css.sum} ${css.odds}`}>
        {odds.map((x) => (
          <li key={`${x.i}|${x.row.id || ''}|${x.row.name}`}>
            <span>
              <b>
                {x.row.id || '학번 없음'} {x.row.name}
              </b>
              <br />
              {WHY[x.kind]}
            </span>
            <span className={tt.line}>
              {x.who.slice(0, 6).map((s) => (
                <button key={s.k} type="button" className={tt.btn} onClick={() => change((d) => pickJob(d, x.i, s))}>
                  {x.kind === 'out' ? '다시 직업반에 넣기' : `${s.added ? '앞서 넣은' : '성적 엑셀의'} ${s.id || (oldClass(s) ? `${oldClass(s)}반` : '')} ${s.name} 학생입니다`}
                </button>
              ))}
              {x.kind !== 'out' && x.kind !== 'name' && (
                <button type="button" className={tt.btn} onClick={() => change((d) => addJob(d, x.i))}>
                  점수 없이 직업반에 넣기
                </button>
              )}
              <button type="button" className={tt.btn} onClick={() => change((d) => dropJobRow(d, x.i))}>
                명단에서 빼기
              </button>
            </span>
          </li>
        ))}
      </ul>
    </div>
  );
}
