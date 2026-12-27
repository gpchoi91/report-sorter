import * as React from 'react';
import { MessageBar, MessageBarType } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { friendlyError } from '../services/graph';
import { audit } from '../services/audit';
import { IClassVol, IVol, IVolStudent, clsLabel, endOf, neisDate, newVolId, numOf, okMap, spanText, volsOfClass } from '../services/volunteer';
import { IDupPair, INeisAsk, INeisBook, NEIS_VOL_PATH, NeisPick, NeisVolError, applyNeis, dupPairs, mergeDup, neisBook, neisGroups, planNeis, readNeisVol } from '../services/volunteerNeis';
import { useLeaveGuard } from './useLeaveGuard';
import { IVolCtx } from './useVolunteer';
import { CertDrop } from './VolunteerCertPanel';

const whoText = (l: { id: string; name: string }[], max: number = 40): string => l.slice(0, max).map((s) => `${numOf(s.id)}번 ${s.name}`).join(', ') + (l.length > max ? ` 외 ${l.length - max}명` : '');
const ownerText = (v: IVol): string => (v.own ? '우리 반 활동' : `${v.by.name || '담당'} 선생님이 올림`);
const hoursOfList = (l: (number | undefined)[]): string => {
  const u = l.filter((h, i) => l.indexOf(h) === i).sort((a, b) => (a || 0) - (b || 0));
  return u.length ? u.map((h) => (h ? `${h}시간` : '시간 모름')).join(' · ') : '시간 모름';
};

/** 두 기록을 나란히 */
function Compare({ left, right }: { left: { title: string; name?: string; span: string; hours: string; place: string; what: string }; right: { title: string; name?: string; span: string; hours: string; place: string; what: string } }): React.ReactElement {
  const side = (x: typeof left, y: typeof left): React.ReactElement => {
    const line = (label: string, k: 'span' | 'hours' | 'place' | 'what'): React.ReactElement => (
      <div>
        <span className={styles.muted}>{label}</span> {x[k] === y[k] ? x[k] || '빈칸' : <b>{x[k] || '빈칸'}</b>}
      </div>
    );
    return (
      <div className={styles.volSide}>
        <div className={styles.volSideHead}>{x.title}</div>
        {x.name && <div>{x.name}</div>}
        {line('날짜', 'span')}
        {line('시간', 'hours')}
        {line('장소', 'place')}
        {line('내용', 'what')}
      </div>
    );
  };
  return (
    <div className={styles.volCompare}>
      {side(left, right)}
      {side(right, left)}
    </div>
  );
}

const volSide = (v: IVol, year: number, hours: (number | undefined)[], title?: string): Parameters<typeof Compare>[0]['left'] => ({
  title: title || `앱에 있는 기록 (${ownerText(v)})`,
  name: v.name,
  span: v.from ? spanText({ from: v.from, to: endOf(v) }, year) : '날짜 아직 없음',
  hours: hoursOfList(hours),
  place: v.place,
  what: v.what
});

interface IProps {
  v: IVolCtx;
  cls: string;
  roster: { id: string; name: string; formalName?: string }[];
  school: IVol[];
  cv: IClassVol;
  onCancel: () => void;
  onDone: (r: { cv: IClassVol; school: IVol[]; text: string }) => void;
}

/** 우리 반 활동 추가 › 나이스에서 받은 엑셀: 넣기 → 확인 → 저장 */
export function VolunteerNeis(p: IProps): React.ReactElement {
  const { v, cls, roster } = p;
  const [book, setBook] = React.useState<{ b: INeisBook; names: string[] } | undefined>();
  const [picks, setPicks] = React.useState<{ [ask: string]: NeisPick | undefined }>({});
  const [skip, setSkip] = React.useState<{ [key: string]: boolean }>({});
  const [reading, setReading] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState(false);
  const [err, setErr] = React.useState<string | undefined>();
  const ids = React.useRef<{ [key: string]: string }>({});
  const alive = React.useRef(true);
  React.useEffect(() => {
    alive.current = true;
    return () => {
      alive.current = false;
    };
  }, []);
  useLeaveGuard(busy ? 'busy' : book ? 'dirty' : undefined, 'volNeis', '나이스 엑셀에서 읽은 내용을 아직 저장하지 않았습니다. 저장하지 않고 나갈까요?');

  const read = async (files: File[]): Promise<void> => {
    setErr(undefined);
    setReading('엑셀을 읽는 중...');
    try {
      const list = await Promise.all(files.map(async (f) => ({ name: f.name, data: await f.arrayBuffer(), at: f.lastModified })));
      const b = neisBook(await readNeisVol(list), cls, v.year, roster);
      if (!alive.current) return;
      if (!b.rows.length && !b.away.length && !b.bad.length) throw new NeisVolError('이 엑셀에는 봉사활동이 한 건도 없습니다. 조회 기간을 봐 주세요.');
      ids.current = {};
      setPicks({});
      setSkip({});
      setBook({ b, names: files.map((f) => f.name) });
    } catch (e) {
      if (alive.current) setErr(e instanceof NeisVolError ? e.message : `엑셀을 읽지 못했습니다. ${friendlyError(e)}`);
    } finally {
      if (alive.current) setReading(undefined);
    }
  };

  const vols = React.useMemo(() => p.school.concat(p.cv.acts), [p.school, p.cv]);
  const plan = React.useMemo(() => (book ? planNeis(book.b.rows, vols, p.cv) : undefined), [book, vols, p.cv]);
  const groups = plan ? neisGroups(plan, picks) : [];
  const left = plan ? plan.asks.filter((a) => !picks[a.key]).length : 0;
  const adding = groups.filter((g) => !skip[g.key]);
  const sameCount = plan ? plan.same.reduce((a, x) => a + x.students.length, 0) : 0;
  /** 새 활동은 없어도 '나이스에 넣음' 표시를 맞출 것이 있는지 */
  const marks = plan
    ? plan.hits.filter((h) => (!h.ask || picks[h.ask] === 'same') && !((p.cv.put[h.vol.id] || {})[h.row.id] || {}).x).length
    : 0;
  const nothing = !!plan && !left && !adding.length && !marks && !plan.asks.length;

  const save = async (): Promise<void> => {
    if (!book || !plan || left) return;
    setBusy(true);
    setErr(undefined);
    try {
      // 새 활동 번호는 한 번만 정한다(응답이 끊겨 다시 눌러도 두 번 들어가지 않게)
      const all = neisGroups({ ...plan, fresh: book.b.rows }, {});
      const base = Date.now();
      all.forEach((g, i) => (ids.current[g.key] = ids.current[g.key] || newVolId(new Date(base + i))));
      const school = await v.store.school();
      const by = { name: v.me.name, email: v.me.emails[0] || '' };
      const now = new Date().toISOString();
      let made = 0;
      let grown = 0;
      const next = await v.store.changeClass(cls, (c) => {
        const r = applyNeis(c, { school, rows: book.b.rows, picks, skip, ids: ids.current, cls, by, now });
        made = r.made;
        grown = r.grown;
        return { ...r.cv, ok: okMap(volsOfClass(school, r.cv, cls), cls, roster, r.cv.put) };
      });
      const who = book.b.rows.map((r) => r.id).filter((x, i, a) => a.indexOf(x) === i).length;
      audit('volunteer', '나이스 봉사활동 엑셀로 채움', who, `새 활동 ${made}개 (${cls})`);
      v.store.refreshBook(cls, v.data.homerooms, next);
      p.onDone({
        cv: next,
        school,
        text:
          (made || grown ? `나이스 엑셀로 ${[made ? `새 활동 ${made}개를 넣었습니다` : '', grown ? `이미 있던 활동 ${grown}개에 학생을 더했습니다` : ''].filter((x) => x).join('. ')}. ` : '나이스 엑셀과 앱의 기록을 맞췄습니다. ') +
          '이미 나이스에 있는 봉사라 ‘넣음’에 있습니다.'
      });
    } catch (e) {
      if (!alive.current) return;
      setErr(e instanceof NeisVolError ? e.message : `저장하지 못했습니다. ${friendlyError(e)}`);
      setBusy(false);
    }
  };

  const same = (a: INeisAsk): string => {
    const odd = a.list.some((x) => x.app !== undefined && x.app !== x.h);
    if (a.vol.own) return a.sameDay || !a.vol.from ? '새로 넣지 않고, 앱의 기록에 나이스의 시간을 맞춰 적습니다.' : '앱의 옛 기록을 나이스 내용으로 바꿉니다.';
    return `새로 넣지 않고, ${a.vol.by.name || '담당'} 선생님 기록에 ‘나이스에 넣음’으로 표시합니다.${odd || !a.sameDay ? ' 날짜나 시간이 다른 학생은 ‘나이스에서 고쳐 주세요’에 나옵니다.' : ''}${a.vol.fixedAt ? '' : ' 담당 선생님이 확정하면 합계에 들어갑니다.'}`;
  };

  return (
    <div className={styles.volForm}>
      {!book && (
        <div className={styles.section}>
          <h4 className={styles.volStep}>📊 나이스 엑셀 넣기</h4>
          <p style={{ marginTop: 0 }}>
            <b>나이스에서 받는 곳</b> {NEIS_VOL_PATH.join(' › ')}
          </p>
          <CertDrop
            busy={reading}
            onFiles={read}
            accept=".xlsx,.xlsm,.xls"
            icon="📊"
            title="나이스에서 받은 봉사활동 엑셀을 여기로 끌어 놓으세요"
            hint="또는 눌러서 고르기 · 받은 그대로 넣으면 됩니다(압축하지 않기) · 여러 개도 한 번에"
          />
          <p className={styles.muted}>엑셀은 이 화면 안에서만 읽고 보관하지 않습니다. 저장하기 전에 무엇이 들어가는지 먼저 보여 드립니다.</p>
        </div>
      )}
      {book && plan && (
        <div className={styles.section}>
          <div className={styles.volHead}>
            <h4 className={styles.volStep}>📊 엑셀에서 읽은 봉사활동</h4>
            <span className={styles.muted}>
              {book.names[0]}
              {book.names.length > 1 ? ` 외 ${book.names.length - 1}개` : ''}
              {book.b.span ? ` · ${neisDate(book.b.span.from)} ~ ${neisDate(book.b.span.to)}` : ''}
            </span>
            <span className={styles.spacer} />
            <button
              type="button"
              className={styles.linkBtn}
              disabled={busy}
              onClick={() => {
                setBook(undefined);
                setErr(undefined);
              }}
            >
              다른 엑셀 넣기
            </button>
          </div>
          <div className={styles.volStats}>
            <div>
              <b>{book.b.rows.length}건</b>엑셀에서 읽음
            </div>
            <div>
              <b>{adding.length}개</b>새로 넣을 활동
            </div>
            <div>
              <b>{sameCount}건</b>이미 있어 넣지 않음
            </div>
            <div className={left ? styles.volWarnBox : undefined}>
              <b>{left}개</b>확인할 것
            </div>
          </div>

          {book.b.bad.length > 0 && (
            <MessageBar messageBarType={MessageBarType.severeWarning} isMultiline styles={{ root: { marginBottom: 8 } }}>
              <b>읽지 못한 줄이 있습니다.</b> {book.b.bad.map((x) => `‘${x.file}’ ${x.lines.slice(0, 10).join(', ')}${x.lines.length > 10 ? ' …' : ''}번째 줄`).join(', ')}. 날짜, 시간, 내용을 엑셀에서 보고 직접 적어 주세요.
            </MessageBar>
          )}
          {book.b.away.length > 0 && (
            <p className={styles.volNote}>
              {clsLabel(cls)} 명단에 없는 학생은 넣지 않습니다(전출, 이름이 다름 등): {book.b.away.map((x) => `${x.num}번 ${x.name}(${x.count}건)`).join(', ')}
            </p>
          )}
          {book.b.twice.length > 0 && (
            <p className={styles.volNote}>
              <b>나이스에 똑같은 봉사가 두 번 들어 있는 학생이 있습니다.</b> 앱에는 한 번만 넣으니 나이스를 확인해 주세요: {book.b.twice.map((x) => `${numOf(x.id)}번 ${x.name}(${neisDate(x.from)} ${x.what})`).join(', ')}
            </p>
          )}
          {book.b.old.length > 0 && <p className={styles.muted}>같은 기간의 엑셀이 여러 개라 가장 나중에 받은 것만 썼습니다(쓰지 않은 것: {book.b.old.join(', ')}).</p>}

          {plan.asks.length > 0 && (
            <div className={styles.volAskBox}>
              <div className={styles.volHead}>
                <h4 className={styles.volStep}>⚠️ 두 번 들어가는 것이 아닌지 확인해 주세요</h4>
                <span className={styles.spacer} />
                {plan.asks.length > 2 && left > 0 && (
                  <button type="button" className={styles.linkBtn} disabled={busy} onClick={() => setPicks(plan.asks.reduce((a: { [k: string]: NeisPick | undefined }, x) => ({ ...a, [x.key]: picks[x.key] || 'same' }), {}))}>
                    남은 것 모두 같은 봉사예요
                  </button>
                )}
              </div>
              {plan.asks.map((a) => (
                <div key={a.key} className={styles.volChange}>
                  <p>
                    <b>{whoText(a.list.map((x) => x.s))}</b> {a.sameDay ? '학생은 같은 날짜의 봉사가 이미 적혀 있습니다.' : '학생은 비슷한 봉사가 이미 적혀 있습니다.'}
                  </p>
                  <Compare
                    left={volSide(a.vol, v.year, a.list.map((x) => x.app))}
                    right={{ title: '나이스 엑셀', span: spanText(a.row, v.year), hours: hoursOfList(a.list.map((x) => x.h)), place: a.row.place, what: a.row.what }}
                  />
                  <div className={styles.volDecide}>
                    <div className={styles.segment} role="group" aria-label={`${a.row.what}: 같은 봉사인지`}>
                      {(['same', 'new'] as NeisPick[]).map((k) => (
                        <button key={k} type="button" aria-pressed={picks[a.key] === k} className={picks[a.key] === k ? styles.segOn : ''} disabled={busy} onClick={() => setPicks({ ...picks, [a.key]: k })}>
                          {k === 'same' ? '같은 봉사예요' : '다른 봉사예요'}
                        </button>
                      ))}
                    </div>
                    <span className={styles.muted}>{picks[a.key] === 'same' ? same(a) : picks[a.key] === 'new' ? '따로 새 활동으로 넣습니다.' : '하나를 골라 주세요.'}</span>
                  </div>
                </div>
              ))}
            </div>
          )}

          {groups.length > 0 && (
            <>
              <h4 className={styles.volStep}>새로 넣을 활동</h4>
              <div className={styles.tableWrap} tabIndex={0} role="region" aria-label="새로 넣을 활동 표(옆으로 밀어 보기)">
                <table className={`${styles.table} ${styles.volNeisTable}`}>
                  <thead>
                    <tr>
                      <th>넣기</th>
                      <th>봉사활동내용</th>
                      <th>날짜</th>
                      <th>시간</th>
                      <th>장소</th>
                      <th>학생</th>
                    </tr>
                  </thead>
                  <tbody>
                    {groups.map((g) => (
                      <tr key={g.key} className={skip[g.key] ? styles.volSkip : undefined}>
                        <td>
                          <input type="checkbox" aria-label={`${g.row.what} 넣기`} checked={!skip[g.key]} disabled={busy} onChange={(e) => setSkip({ ...skip, [g.key]: !e.target.checked })} />
                        </td>
                        <td>{g.row.what}</td>
                        <td>{spanText(g.row, v.year)}</td>
                        <td>{hoursOfList(g.students.map((s) => s.h))}</td>
                        <td>{g.row.place}</td>
                        <td>
                          <b>{g.students.length}명</b> <Hours list={g.students} />
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </>
          )}

          {plan.same.length > 0 && (
            <>
              <h4 className={styles.volStep} style={{ marginTop: 12 }}>
                이미 있어 넣지 않는 봉사
              </h4>
              <ul className={styles.volSame}>
                {plan.same.map((x) => (
                  <li key={x.vol.id}>
                    <b>{x.vol.name}</b> {spanText({ from: x.vol.from, to: endOf(x.vol) }, v.year)} <span className={styles.muted}>({ownerText(x.vol)})</span>: {whoText(x.students)}
                  </li>
                ))}
              </ul>
              {marks > 0 && <p className={styles.muted}>엑셀에 있으니 나이스에 넣은 것으로 표시합니다.</p>}
            </>
          )}
        </div>
      )}

      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setErr(undefined)}>
          {err}
        </MessageBar>
      )}
      <div className={styles.volFoot}>
        {book && <span className={styles.muted}>{nothing ? '새로 넣을 것이 없습니다. 앱에 모두 들어 있습니다.' : left ? `확인할 것 ${left}개를 고르면 저장할 수 있습니다.` : '채팅은 가지 않고, 이미 나이스에 넣은 봉사로 표시됩니다.'}</span>}
        <span className={styles.spacer} />
        <button type="button" className={styles.folderBtn} disabled={busy} onClick={p.onCancel}>
          닫기
        </button>
        {book && (
          <button type="button" className={styles.volGo} disabled={busy || left > 0 || nothing || (!adding.length && !marks && !plan!.asks.some((a) => picks[a.key] === 'same'))} onClick={save}>
            {busy ? '저장하는 중...' : adding.length ? `활동 ${adding.length}개 넣기` : '저장하기'}
          </button>
        )}
      </div>
    </div>
  );
}

/** 학생 이름. 시간이 서로 다르면 시간도 */
function Hours({ list }: { list: IVolStudent[] }): React.ReactElement {
  const mixed = list.some((s) => s.h !== list[0].h);
  return <>{list.map((s) => `${numOf(s.id)}번 ${s.name}${mixed ? `(${s.h}시간)` : ''}`).join(', ')}</>;
}

/** 활동별 목록 맨 위: 담당 선생님 활동과 우리 반 활동에 같은 학생이 같은 날짜로 들어 있을 때 */
export function VolunteerDups({ v, cls, roster, vols, cv, onChange }: { v: IVolCtx; cls: string; roster: { id: string; name: string; formalName?: string }[]; vols: IVol[]; cv: IClassVol; onChange: (c: IClassVol) => void }): React.ReactElement | null {
  const list = React.useMemo(() => dupPairs(vols, cv, roster), [vols, cv, roster]);
  const [busy, setBusy] = React.useState(false);
  const [err, setErr] = React.useState<string | undefined>();
  useLeaveGuard(busy, 'volActs');
  if (!list.length) return null;
  const settle = async (d: IDupPair, same: boolean): Promise<void> => {
    setBusy(true);
    setErr(undefined);
    try {
      const now = new Date().toISOString();
      const next = await v.store.changeClass(cls, (c) => {
        if (!same) return { ...c, apart: { ...(c.apart || {}), [d.key]: true } };
        // 그사이 고친 것이 있으면 지금 기록으로 다시 본다
        const cur = dupPairs(vols.filter((x) => !x.own), c, roster).filter((x) => x.key === d.key)[0];
        if (!cur) return undefined;
        const m = mergeDup(c, cur, v.me.name, now);
        return { ...m, ok: okMap(vols, cls, roster, m.put) };
      });
      audit('volunteer', same ? '겹친 봉사활동 합침' : '겹친 봉사활동 아님', d.list.length, `${d.own.name} (${cls})`);
      v.store.refreshBook(cls, v.data.homerooms, next);
      onChange(next);
    } catch (e) {
      setErr(`저장하지 못했습니다. ${friendlyError(e)}`);
    } finally {
      setBusy(false);
    }
  };
  return (
    <div className={styles.volAskBox}>
      <h4 className={styles.volStep}>⚠️ 같은 봉사가 두 번 적힌 것 같습니다 {list.length > 1 ? `(${list.length}개)` : ''}</h4>
      {err && <p className={styles.badText}>{err}</p>}
      {list.map((d) => (
        <div key={d.key} className={styles.volChange}>
          <p>
            <b>{whoText(d.list)}</b> {d.sameDay ? '학생이 같은 날짜에 두 활동에 들어 있습니다.' : '학생이 비슷한 두 활동에 들어 있습니다.'}
            {d.both && ' 둘 다 나이스에 넣었다고 되어 있으니, 나이스에도 두 번 들어 있는지 봐 주세요.'}
          </p>
          <Compare left={volSide(d.school, v.year, d.list.map((x) => x.school), `${d.school.by.name || '담당'} 선생님 활동`)} right={volSide(d.own, v.year, d.list.map((x) => x.own), '우리 반 활동')} />
          <div className={styles.volDecide}>
            <button type="button" className={styles.volMain} disabled={busy} onClick={() => settle(d, true)}>
              같은 봉사예요 · 하나로 합치기
            </button>
            <button type="button" className={styles.folderBtn} disabled={busy} onClick={() => settle(d, false)}>
              다른 봉사예요
            </button>
            <span className={styles.muted}>합치면 우리 반 활동에서 이 학생을 빼고 {d.school.by.name || '담당'} 선생님 활동만 남깁니다.</span>
          </div>
        </div>
      ))}
    </div>
  );
}
