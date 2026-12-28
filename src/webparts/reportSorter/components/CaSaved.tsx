import * as React from 'react';
import css from './ClassAssign.module.scss';
import tt from './TtMake.module.scss';
import { bookName, buildCaBook, hasScores } from '../services/caBook';
import { ICaSaved, caWhere } from '../services/caStore';
import { ICaDraft, SIDES, SIDE_NAME, broken, draftTitle, numbered, rangeText, scoreOf } from '../services/classAssign';
import { audit } from '../services/audit';
import { XLSX_TYPE, saveBlob, safeFileName } from '../services/download';
import { score } from './CaParts';

export interface ISavedStep {
  now: ICaDraft;
  saved: ICaSaved[];
  /** 지금 열어 고치는 것 */
  from?: string;
  /** 처음에 받을 것으로 고를 것('now' 또는 저장한 것의 열쇠) */
  target: string;
  setTarget: (id: string) => void;
  open: (s: ICaSaved) => void;
  fresh: () => void;
  rename: (s: ICaSaved, name: string) => void;
  fix: (s: ICaSaved) => void;
  drop: (s: ICaSaved) => void;
  wipe: () => void;
  back?: () => void;
  busy: boolean;
}
const spans = (d: ICaDraft): string =>
  SIDES.filter((s) => d.list.some((x) => x.side === s))
    .map((s) => `${SIDE_NAME[s]} ${rangeText(d, s)}`)
    .join(', ');
const ready = (d: ICaDraft): boolean => !!d.at && d.list.length > 0 && !broken(d, d.at).length;
const when = (iso: string): string => {
  const t = new Date(iso);
  return isNaN(t.getTime()) ? '' : `${t.getMonth() + 1}월 ${t.getDate()}일 저장`;
};

/** 저장한 반 배정과 엑셀 받기 */
export function CaSaved(p: ISavedStep): React.ReactElement {
  const [scores, setScores] = React.useState(false);
  const [busy, setBusy] = React.useState<'full' | 'list' | undefined>();
  const [err, setErr] = React.useState('');
  const [name, setName] = React.useState<{ id: string; t: string } | undefined>();
  const pick = p.target === 'now' ? undefined : p.saved.filter((s) => s.id === p.target)[0];
  // 확정한 여러 학년을 한 엑셀로(새 학년도 바꾸기에 한 번에 넣을 수 있게)
  const sure = p.saved.filter((s) => s.fixed && ready(s.draft));
  const year = Math.max(0, ...sure.map((s) => s.draft.year));
  const all = sure.filter((s) => s.draft.year === year).sort((a, b) => a.draft.grade - b.draft.grade);
  const many = p.target === 'all' && all.length > 1;
  const l = many ? all.map((s) => s.draft) : [pick ? pick.draft : p.now];
  const ok = l.every(ready);
  const first = l[0];
  const rows = React.useMemo(() => (ok ? numbered(first, first.at || {}).slice(0, 7) : []), [ok, first]);
  const scored = scores && l.some((d) => !!d.col);
  // 성적과 분리 목록을 지운 것만 있으면 담당자용에 더 넣을 것이 없다
  const rich = l.some((d) => !d.wiped);
  const gone = many ? l.filter((d) => d.wiped).map((d) => `새 ${d.grade}학년`) : [];
  const get = async (full: boolean): Promise<void> => {
    setBusy(full ? 'full' : 'list');
    setErr('');
    try {
      const buf = await buildCaBook(l, { scores: scored, full });
      saveBlob(new Blob([buf], { type: XLSX_TYPE }), safeFileName(bookName(l, full)));
      audit('classAssign', full ? '새 반 엑셀 받음(담당자용)' : '새 반 엑셀 받음', l.reduce((n, d) => n + d.list.length, 0));
    } catch {
      setErr('엑셀을 만들지 못했습니다. 잠시 뒤 다시 눌러 주세요.');
    } finally {
      setBusy(undefined);
    }
  };
  return (
    <fieldset disabled={p.busy} className={`${css.plain} ${tt.cols} ${tt.colsHalf}`}>
      <div className={tt.card}>
        <div className={css.head} style={{ marginBottom: 10 }}>
          <h3>💾 저장한 반 배정</h3>
          <span className={tt.push} />
          {p.back && (
            <button type="button" className={tt.btn} onClick={p.back}>
              ← 하던 화면으로
            </button>
          )}
          <button type="button" className={tt.btn} onClick={p.fresh}>
            ＋ 새로 나누기
          </button>
        </div>
        {!p.saved.length && <p className={tt.muted}>아직 저장한 것이 없습니다. 나눈 결과에서 '저장하기'를 누르면 여기에 남습니다.</p>}
        {p.saved.map((s) => (
          <div key={s.id} className={css.saved}>
            <div>
              {name && name.id === s.id ? (
                <form
                  className={tt.line}
                  onSubmit={(e) => {
                    e.preventDefault();
                    if (name.t.trim()) p.rename(s, name.t.trim());
                    setName(undefined);
                  }}
                >
                  <input type="text" aria-label="이름" autoFocus maxLength={40} value={name.t} onChange={(e) => setName({ id: s.id, t: e.target.value })} style={{ flex: '1 1 160px', minWidth: 0 }} />
                  <button type="submit" className={tt.btn}>
                    이름 바꾸기
                  </button>
                </form>
              ) : (
                <>
                  <b>{s.name}</b> {s.fixed && <span className={tt.okTag}>확정</span>} {s.id === p.from && <span className={tt.aiTag}>고치는 중</span>} {s.draft.wiped && <span className={tt.warnTag}>명단만 남음</span>}
                  <span className={tt.muted} style={{ display: 'block' }}>
                    {[spans(s.draft), s.draft.at ? '' : '나누기 전', when(s.at)].filter((x) => !!x).join(', ')}
                  </span>
                  <span className={tt.line} style={{ gap: 2 }}>
                    <button type="button" className={tt.text} onClick={() => setName({ id: s.id, t: s.name })}>
                      이름
                    </button>
                    {(ready(s.draft) || s.fixed) && (
                      <button type="button" className={tt.text} onClick={() => p.fix(s)}>
                        {s.fixed ? '확정 풀기' : '확정'}
                      </button>
                    )}
                    <button type="button" className={tt.text} onClick={() => p.drop(s)}>
                      지우기
                    </button>
                  </span>
                </>
              )}
            </div>
            <span className={tt.line}>
              {!s.draft.wiped && (
                <button type="button" className={tt.btn} disabled={p.busy} onClick={() => p.open(s)}>
                  열어서 고치기
                </button>
              )}
              <button type="button" aria-pressed={p.target === s.id} className={`${tt.btn} ${tt.go}`} disabled={!ready(s.draft)} onClick={() => p.setTarget(s.id)}>
                📊 엑셀
              </button>
            </span>
          </div>
        ))}
        {all.length > 1 && (
          <button type="button" className={`${tt.btn} ${tt.wide}`} onClick={() => p.setTarget('all')}>
            📊 확정한 {all.map((s) => `새 ${s.draft.grade}학년`).join(', ')}을 한 엑셀로
          </button>
        )}
        <div className={tt.aiNote} style={{ background: 'var(--rs-sub)' }}>
          <b style={{ color: 'var(--rs-text)' }}>🔒 담당자 본인 원드라이브에 저장됩니다.</b> 저장한 담당자만 열 수 있습니다. 성적과 분리 목록도 함께 저장되어 이어서 고칠 수 있습니다.
          <br />
          {caWhere()}
        </div>
        {(p.saved.some((s) => !s.draft.wiped) || p.now.list.length > 0) && (
          <div className={tt.line} style={{ marginTop: 12 }}>
            <button type="button" className={`${tt.btn} ${css.danger}`} disabled={p.busy} onClick={p.wipe}>
              🗑️ 다 끝났으면 성적과 분리 목록 지우기
            </button>
            <span className={tt.muted}>저장한 반 명단만 남습니다.</span>
          </div>
        )}
      </div>
      <div className={tt.card}>
        <h3>📊 엑셀로 받기</h3>
        <p style={{ margin: '6px 0 4px' }}>
          <b>{many ? `확정한 ${all.length}개 학년` : pick ? pick.name : `지금 고치는 ${draftTitle(p.now)}`}</b>
        </p>
        <div className={css.opt} style={{ cursor: 'default' }}>
          <input type="checkbox" checked readOnly disabled aria-label="새 반 명단" />
          <b>새 반 명단</b>
          <span className={`${tt.muted} ${css.full}`} style={{ gridColumn: 2 }}>
            {l.some((d) => d.list.some((s) => s.side === 'j')) ? '일반반, 과중반, 직업반을' : '일반반과 과중반을'} 한 엑셀에 모읍니다. 전체 한 장과 반마다 한 장이고, 한 줄에 구학번, 이름, 신학번이 나란히 나옵니다. 관리의 '새 학년도 바꾸기'에 그대로 넣을 수 있습니다.
          </span>
        </div>
        {l.some((d) => !!d.col) && (
          <label className={css.opt}>
            <input type="checkbox" checked={scores} onChange={(e) => setScores(e.target.checked)} />
            <b>성적도 넣기</b>
            <span className={tt.muted} style={{ gridColumn: 2 }}>
              켜면 학생마다 점수 칸이 생깁니다. 처음에는 꺼져 있습니다.
            </span>
          </label>
        )}
        {ok ? (
          <>
            <b>이렇게 받습니다</b>
            <div className={tt.scroll}>
              <table className={css.mini}>
                <thead>
                  <tr>
                    {[first.grade === 1 ? '수험 번호' : '구학번', '이름', '신학번', '학년', '반', '번호'].concat(scored ? ['점수'] : []).map((t) => (
                      <th key={t}>{t}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {rows.map((x) => (
                    <tr key={x.s.k}>
                      <td>{first.grade === 1 ? x.s.exam || '' : x.s.id || ''}</td>
                      <td>{x.s.name}</td>
                      <td>
                        <b>{x.id}</b>
                      </td>
                      <td>{first.grade}</td>
                      <td>{x.c}</td>
                      <td>{x.num}</td>
                      {scored && <td>{score(scoreOf(first, x.s))}</td>}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <p className={tt.muted}>번호는 반마다 이름 가나다순입니다. 이름이 같으면 {first.grade === 1 ? '수험 번호가' : '구학번이'} 빠른 학생이 먼저입니다.{first.grade === 1 ? ' 신입생은 구학번 칸을 비우고 수험 번호를 따로 넣습니다.' : ''}</p>
            {err && (
              <p className={tt.badText} role="alert">
                {err}
              </p>
            )}
            <button type="button" className={`${tt.btn} ${tt.go} ${tt.wide}`} disabled={!!busy} onClick={() => void get(false)}>
              {busy === 'list' ? '만드는 중...' : '📊 나눠 줄 명단 받기'}
            </button>
            <p className={tt.muted} style={{ margin: '4px 0 12px' }}>
              {scored ? '학생마다 점수가 들어 있습니다. 분리한 학생과 반별 성적은 없습니다.' : '다른 선생님께 드려도 되는 명단입니다. 분리한 학생과 반별 성적은 없습니다.'}
            </p>
            <button type="button" className={`${tt.btn} ${tt.pri} ${tt.wide}`} disabled={!!busy || !rich} onClick={() => void get(true)}>
              {busy === 'full' ? '만드는 중...' : '🔒 담당자용 받기'}
            </button>
            <p className={tt.muted} style={{ margin: '4px 0 0' }}>
              {rich
                ? `명단에 ${l.some(hasScores) ? "'반별 성적'(평균, 최고점, 최저점)과 " : ''}'분리한 학생'(반드시 분리, 되도록 분리, 이름이 같은 학생) 시트를 더합니다. 다른 선생님께는 나눠 주지 마세요.`
                : '성적과 분리 목록을 지워 담당자용에 더 넣을 것이 없습니다.'}
              {rich && gone.length > 0 && ` ${gone.join(', ')}은 성적과 분리 목록을 지워 새로 더한 시트에 나오지 않습니다.`}
            </p>
            <p className={tt.muted} style={{ margin: '8px 0 0' }}>
              같은 반(3순위)과 따로 챙길 학생 표시는 어느 엑셀에도 넣지 않습니다.
            </p>
          </>
        ) : (
          <p className={tt.muted}>아직 다 나누지 않아 받을 수 없습니다. 저장한 것에서 '엑셀'을 누르거나, 나누기를 마쳐 주세요.</p>
        )}
      </div>
    </fieldset>
  );
}
