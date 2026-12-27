import * as React from 'react';
import { MessageBar, MessageBarType, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { friendlyError } from '../services/graph';
import { audit } from '../services/audit';
import { IClassVol, IVol, IVolStudent, classView, clsLabel, endOf, neisDate, newVolId, numOf, okMap, spanText, volsOfClass } from '../services/volunteer';
import { IDupPair, INeisAsk, INeisBook, INeisDone, INeisFile, INeisPicks, NEIS_VOL_PATH, NeisMovedError, NeisPick, NeisVolError, applyNeis, dupPairs, mergeDup, neisBook, neisGroups, planNeis, readNeisVol, renumber } from '../services/volunteerNeis';
import { useLeaveGuard } from './useLeaveGuard';
import { IVolCtx } from './useVolunteer';
import { DropZone } from './AccountShared';
import { useConfirm } from './Confirm';

const whoText = (l: { id: string; name: string }[], max: number = 40): string => l.slice(0, max).map((s) => `${numOf(s.id)}번 ${s.name}`).join(', ') + (l.length > max ? ` 외 ${l.length - max}명` : '');
/** 같은 봉사끼리 묶어 '봉사(1번 누구, 2번 누구)'로(반 전체가 한 봉사를 했을 때 같은 말이 학생마다 되풀이되지 않게) */
const byWhat = (l: { id: string; name: string; what: string }[]): string => {
  const keys = l.map((x) => x.what).filter((x, i, a) => a.indexOf(x) === i);
  return keys.map((k) => `${k}(${whoText(l.filter((x) => x.what === k))})`).join(', ');
};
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
  span: v.from ? spanText({ from: v.from, to: v.fixedAt ? endOf(v) : v.to }, year) : '날짜 아직 없음',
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
  /** 다른 칸에 적던 내용이 있으면 저장하기 전에 묻는다(저장하면 이 화면이 닫힌다). 닫아도 되면 true */
  beforeSave?: () => Promise<boolean>;
  /** 저장이 시작되고 끝날 때(부른 화면이 다른 단추를 끈다) */
  onBusy?: (on: boolean) => void;
  /** 저장하려다 보니 기록이 바뀌어 있어 새로 읽은 것 */
  onFresh: (r: { cv: IClassVol; school: IVol[] }) => void;
  onDone: (r: { cv: IClassVol; school: IVol[]; text: string }) => void;
}

/** 우리 반 활동 추가 › 나이스에서 받은 엑셀: 넣기 → 확인 → 저장 */
export function VolunteerNeis(p: IProps): React.ReactElement {
  const { v, cls, roster } = p;
  const [read0, setRead] = React.useState<{ files: INeisFile[]; names: string[] } | undefined>();
  // 명단(전입·전출)이 늦게 와도 다시 맞춘다
  const book = React.useMemo((): { b: INeisBook; names: string[] } | undefined => read0 && { b: neisBook(read0.files, cls, v.year, roster), names: read0.names }, [read0, roster]);
  const [picks, setPicks] = React.useState<INeisPicks>({});
  const [skip, setSkip] = React.useState<{ [key: string]: boolean }>({});
  const [reading, setReading] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState(false);
  const [err, setErr] = React.useState<string | undefined>();
  const ids = React.useRef<{ [key: string]: string }>({});
  const title = React.useRef<HTMLHeadingElement>(null);
  const [ask, askEl] = useConfirm();
  const alive = React.useRef(true);
  React.useEffect(() => {
    alive.current = true;
    return () => {
      alive.current = false;
    };
  }, []);
  // 읽거나 비운 뒤에는 누르던 칸이 없어지니, 새로 나온 내용의 제목으로 옮겨 간다
  const opened = React.useRef(false);
  React.useEffect(() => {
    if (opened.current && title.current) title.current.focus();
    opened.current = true;
  }, [read0]);
  const onBusy = p.onBusy;
  React.useEffect(() => {
    if (!onBusy || !busy) return undefined;
    onBusy(true);
    return () => onBusy(false);
  }, [busy]);

  const read = async (files: File[]): Promise<void> => {
    setErr(undefined);
    setReading('엑셀을 읽는 중...');
    try {
      const list = await Promise.all(files.map(async (f) => ({ name: f.name, data: await f.arrayBuffer(), at: f.lastModified })));
      const found = await readNeisVol(list);
      const b = neisBook(found, cls, v.year, roster);
      if (!alive.current) return;
      if (!b.rows.length && !b.away.length && !b.bad.length) throw new NeisVolError('이 엑셀에는 봉사활동이 한 건도 없습니다. 조회 기간을 봐 주세요.');
      ids.current = {};
      setPicks({});
      setSkip({});
      setRead({ files: found, names: files.map((f) => f.name) });
    } catch (e) {
      if (alive.current) setErr(e instanceof NeisVolError ? e.message : `엑셀을 읽지 못했습니다. ${friendlyError(e)}`);
    } finally {
      if (alive.current) setReading(undefined);
    }
  };

  // 번호가 바뀐 학생은 새 번호로 놓고 견준다(저장할 때도 같게)
  const cv = React.useMemo(() => (book ? renumber(p.cv, book.b.rows, roster, p.school) : p.cv), [book, p.cv, roster, p.school]);
  const vols = React.useMemo(() => p.school.concat(cv.acts), [p.school, cv]);
  const by = { name: v.me.name, email: v.me.emails[0] || '' };
  const plan = React.useMemo(() => (book ? planNeis(book.b.rows, vols, cv, picks, book.b.spans, roster) : undefined), [book, vols, cv, picks, roster]);
  const groups = plan ? neisGroups(plan.fresh) : [];
  const left = plan ? plan.left : 0;
  const adding = groups.filter((g) => !skip[g.key]);
  const sameCount = plan ? plan.hits.length : 0;
  const make = (c: IClassVol, school: IVol[], now: string): INeisDone => {
    // 새 활동 번호는 한 번만 정한다(응답이 끊겨 다시 눌러도 두 번 들어가지 않게)
    const base = Date.now();
    neisGroups(book!.b.rows).forEach((g, i) => (ids.current[g.key] = ids.current[g.key] || newVolId(new Date(base + i))));
    return applyNeis(c, { school, rows: book!.b.rows, spans: book!.b.spans, roster, picks, skip, ids: ids.current, cls, by, now });
  };
  /** 저장하면 바뀌는 것이 있는지: 미리 한 번 얹어 본다 */
  const changes = React.useMemo((): boolean => {
    if (!book || left) return false;
    try {
      return JSON.stringify(make(p.cv, p.school, new Date().toISOString()).cv) !== JSON.stringify(p.cv);
    } catch {
      return true; // 누르면 다시 읽어 까닭을 말한다
    }
  }, [book, plan, skip]);
  // 저장할 것이 없으면(모두 이미 있음 등) 그냥 나가게 한다
  useLeaveGuard(busy ? 'busy' : left || changes ? 'dirty' : undefined, 'volNeis', '나이스 엑셀에서 읽은 내용을 아직 저장하지 않았습니다. 저장하지 않고 나갈까요?');
  const clear = async (): Promise<void> => {
    const chosen = Object.keys(picks).some((k) => !!picks[k]) || Object.keys(skip).some((k) => skip[k]);
    if (chosen && !(await ask('엑셀에서 읽은 것과 고른 것을 비우고 다른 엑셀을 넣습니다. 아직 저장한 것은 없습니다.', '비우기', { safe: true }))) return;
    setRead(undefined);
    setErr(undefined);
  };
  const foot = !book
    ? ''
    : left
      ? `확인할 것 ${left}개를 고르면 저장할 수 있습니다.`
      : changes
        ? '채팅은 가지 않고, 이미 나이스에 넣은 봉사로 표시됩니다.'
        : !book.b.rows.length
          ? '넣을 수 있는 우리 반 학생 기록이 없습니다.'
          : groups.length
            ? '체크한 활동이 없어 저장할 것이 없습니다. 넣지 않으려면 ‘닫기’를 누르세요.'
            : `새로 넣을 것이 없습니다.${plan && plan.cut.length ? '' : ' 앱에 모두 들어 있습니다.'}`;

  const save = async (): Promise<void> => {
    if (!book || !plan || left) return;
    if (p.beforeSave && !(await p.beforeSave())) return;
    setBusy(true);
    setErr(undefined);
    try {
      const school = await v.store.school();
      const now = new Date().toISOString();
      let r: INeisDone | undefined;
      const next = await v.store.changeClass(cls, (c) => {
        r = make(c, school, now);
        return { ...r.cv, ok: okMap(volsOfClass(school, r.cv, cls), cls, roster, r.cv.put) };
      });
      const { made, grown } = r!;
      const states = r!.vols.map((id) => school.concat(next.acts).filter((x) => x.id === id)[0]).filter((x) => !!x).map((x) => classView(x, cls, roster, next.put).state);
      audit('volunteer', '나이스 봉사활동 엑셀로 채움', book.b.rows.map((x) => x.id).filter((x, i, a) => a.indexOf(x) === i).length, `새 활동 ${made}개 (${cls})`);
      v.store.refreshBook(cls, v.data.homerooms, next);
      p.onDone({
        cv: next,
        school,
        text: [
          made || grown ? `나이스 엑셀로 ${[made ? `활동 ${made}개를 넣었습니다.` : '', grown ? `이미 있던 활동 ${grown}개에 학생을 더했습니다.` : ''].filter((x) => x).join(' ')}` : '나이스 엑셀과 앱의 기록을 맞췄습니다.',
          states.some((x) => x === 'done') ? '나이스에 이미 있는 봉사라 ‘넣음’에 있습니다.' : '',
          states.some((x) => x === 'todo') ? '아직 나이스에 없거나 내용이 다른 학생이 있는 활동은 ‘넣을 차례’에서 봐 주세요.' : '',
          states.some((x) => x === 'doing') ? '담당 선생님이 아직 확정하지 않은 활동은 ‘활동 중’에 있습니다.' : ''
        ]
          .filter((x) => x)
          .join(' ')
      });
    } catch (e) {
      if (e instanceof NeisMovedError) {
        // 새 활동 번호도 새로 정한다(먼저 들어간 것이 있으면 새로 읽은 기록에서 알아본다)
        ids.current = {};
        // 새로 읽은 기록으로 다시 견줘, 새로 생긴 물음이 바로 보이게 한다
        try {
          const [school, cv] = await Promise.all([v.store.school(), v.store.cls(cls)]);
          if (alive.current) p.onFresh({ school, cv });
        } catch {
          /* 다시 누르면 또 읽는다 */
        }
      }
      if (!alive.current) return;
      setErr(e instanceof NeisVolError ? e.message : `저장하지 못했습니다. ${friendlyError(e)}`);
      setBusy(false);
    }
  };

  /** '다른 봉사'로 고른 뒤 그 줄이 어떻게 되는지: 새로 넣음 / 다른 기록과 맞춤 / 체크를 끔 */
  const apartText = (a: INeisAsk): string => {
    const fresh = plan ? a.list.filter((x) => plan.fresh.some((r) => r.key === a.row.key && r.id === x.s.id)).length : 0;
    return !fresh ? '이 기록과는 다른 봉사로 봅니다.' : skip[a.row.key] ? '아래 표에서 체크를 꺼 두어 넣지 않습니다.' : '따로 새 활동으로 넣습니다.';
  };
  const same = (a: INeisAsk): string => {
    if (a.vol.own) {
      if (a.vol.fixedAt && a.sameDay && a.vol.kind === a.row.kind) return '새로 넣지 않고, 앱에 적힌 시간을 나이스와 같게 맞춥니다.';
      return a.vol.students.length > a.list.length ? '앱의 기록에서 이 학생을 빼고, 나이스에 있는 내용으로 넣습니다.' : '앱에 적어 둔 내용을 나이스에 있는 내용으로 바꿉니다.';
    }
    const odd = !a.sameDay || (!!a.vol.fixedAt && a.vol.kind !== a.row.kind) || a.list.some((x) => x.app !== undefined && x.app !== x.h);
    return `새로 넣지 않고, ${a.vol.by.name || '담당'} 선생님 기록에 ‘나이스에 넣음’으로 표시합니다.${odd ? ' 날짜, 시간, 학교/개인 구분이 다르면 ‘나이스에서 고쳐 주세요’에 나옵니다.' : ''}${a.vol.fixedAt ? '' : ' 담당 선생님이 확정하면 합계에 들어갑니다.'}`;
  };
  const askText = (a: INeisAsk): string =>
    a.moved ? '학생은 전에 엑셀로 넣은 기록이 이번 엑셀에는 없고, 비슷한 봉사가 있습니다. 나이스에서 고친 것인가요?' : a.sameDay ? '학생은 같은 날짜의 봉사가 이미 적혀 있습니다.' : '학생은 비슷한 봉사가 이미 적혀 있습니다.';

  return (
    <div className={styles.volForm}>
      {askEl}
      {!book && (
        <div className={styles.section}>
          <h4 className={styles.volStep} ref={title} tabIndex={-1} style={{ outline: 'none' }}>
            나이스 봉사활동 엑셀 넣기
          </h4>
          <p className={styles.neisPath}>
            나이스에서 이 순서로 눌러 받으세요.
            <br />
            {NEIS_VOL_PATH.map((x, i) => (
              <React.Fragment key={x}>
                {i > 0 && ' › '}
                <b>{x}</b>
              </React.Fragment>
            ))}
          </p>
          <DropZone
            icon="📥"
            title="받은 엑셀을 여기에 놓거나 눌러서 고르세요"
            hint="압축하지 않고 그대로 넣습니다. 여러 개를 한 번에 넣어도 됩니다."
            label="나이스 봉사활동 엑셀 넣기"
            accept=".xlsx,.xlsm,.xls,.zip"
            disabled={!!reading}
            onFiles={read}
          />
          {reading && <Spinner size={SpinnerSize.small} label={reading} labelPosition="right" styles={{ root: { justifyContent: 'flex-start', marginTop: 8 } }} />}
          <p className={styles.muted}>엑셀은 이 화면 안에서만 읽고 보관하지 않습니다. 저장하기 전에 무엇이 들어가는지 먼저 보여 드립니다.</p>
        </div>
      )}
      {book && plan && (
        <div className={styles.section}>
          <div className={styles.volHead}>
            <h4 className={styles.volStep} ref={title} tabIndex={-1} style={{ outline: 'none' }}>
              📊 엑셀에서 읽은 봉사활동
            </h4>
            <span className={styles.muted}>
              {book.names[0]}
              {book.names.length > 1 ? ` 외 ${book.names.length - 1}개` : ''}
              {book.b.spans.length === 1 ? ` · ${neisDate(book.b.spans[0].from)} ~ ${neisDate(book.b.spans[0].to)}` : ''}
            </span>
            <span className={styles.spacer} />
            <button
              type="button"
              className={styles.linkBtn}
              disabled={busy}
              onClick={clear}
            >
              다른 엑셀 넣기
            </button>
          </div>
          <div className={styles.volStats}>
            <div>
              <b>{book.b.rows.length + book.b.away.reduce((a, x) => a + x.count, 0)}건</b>엑셀에서 읽음
            </div>
            <div>
              <b>{adding.length}개</b>새로 넣을 활동
            </div>
            <div>
              <b>{sameCount}건</b>이미 있는 봉사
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
              <b>나이스에 똑같은 봉사가 두 번 들어 있는 학생이 있습니다.</b> 앱에는 한 번만 넣으니 나이스를 확인해 주세요: {byWhat(book.b.twice.map((x) => ({ ...x, what: `${neisDate(x.from)} ${x.what}` })))}
            </p>
          )}
          {book.b.close.length > 0 && (
            <p className={styles.volNote}>
              <b>나이스에 날짜가 같은 봉사가 두 건 이상인 학생입니다.</b> 서로 다른 봉사이면 그대로 두고, 같은 봉사가 두 번 들어간 것이면 나이스에서 하나를 지워 주세요:{' '}
              {byWhat(book.b.close.map((x) => ({ ...x, what: `${spanText(x, v.year)} ${x.what.slice().sort().join(' / ')}` })))}
            </p>
          )}
          {plan.gone.length > 0 && (
            <p className={styles.volNote}>
              <b>전에 엑셀로 넣었는데 이번 엑셀에는 없는 봉사가 있습니다.</b> 나이스에서 지운 것이면 앱에서도 빼 주세요(담당 선생님 활동은 담당 선생님이): {byWhat(plan.gone.map((x) => ({ ...x.s, what: x.vol.name })))}
            </p>
          )}
          {plan.cut.length > 0 && (
            <p className={styles.volNote}>
              <b>앱의 활동에서 뺀 학생인데 나이스에는 남아 있는 봉사입니다.</b> 다시 넣지 않습니다. 하지 않은 봉사이면 나이스에서 지우고, 잘못 뺀 것이면 그 활동에 학생을 다시 넣어 주세요(담당 선생님 활동은 담당 선생님이):{' '}
              {byWhat(plan.cut.map((x) => ({ ...x.row, what: x.vol.name })))}
            </p>
          )}
          {book.b.other.length > 0 && <p className={styles.volNote}>다른 반 엑셀은 쓰지 않았습니다: {book.b.other.map((x) => `${x.file}(${clsLabel(x.cls)})`).join(', ')}</p>}
          {book.b.old.length > 0 && <p className={styles.muted}>같은 기간의 엑셀이 여러 개라 가장 나중에 받은 것만 썼습니다(쓰지 않은 것: {book.b.old.join(', ')}).</p>}

          {plan.asks.length > 0 && (
            <div className={styles.volAskBox}>
              <div className={styles.volHead}>
                <h4 className={styles.volStep}>⚠️ 두 번 들어가는 것이 아닌지 확인해 주세요</h4>
                <span className={styles.spacer} />
                {plan.asks.length > 2 && left > 0 && (
                  <button type="button" className={styles.linkBtn} disabled={busy} onClick={() => setPicks(plan.asks.reduce((a: INeisPicks, x) => ({ ...a, [x.key]: picks[x.key] || 'same' }), { ...picks }))}>
                    남은 것 모두 같은 봉사예요
                  </button>
                )}
              </div>
              {plan.asks.map((a) => (
                <div key={a.key} className={styles.volChange}>
                  <p>
                    <b>{whoText(a.list.map((x) => x.s))}</b> {askText(a)}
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
                    <span className={styles.muted}>{picks[a.key] === 'same' ? same(a) : picks[a.key] === 'new' ? apartText(a) : '하나를 골라 주세요.'}</span>
                  </div>
                </div>
              ))}
            </div>
          )}

          {groups.length > 0 && (
            <>
              <h4 className={styles.volStep}>새로 넣을 활동</h4>
              {plan.split.length > 0 && (
                <p className={styles.volNote}>
                  <b>한 활동을 나이스에 나눠 적은 것이면 아래 표에서 체크를 꺼 주세요.</b> ‘같은 봉사’로 맞춘 기록과 날짜가 겹치고 비슷한 줄입니다. 그대로 넣으면 시간이 더 많아질 수 있습니다. 체크를 끈 뒤 그 활동에 ‘나이스에서 고쳐 주세요’가 나와도, 나눠 적은 시간을 더해 앱과 같으면 나이스는 고치지 말고 그대로 두세요:{' '}
                  {byWhat(plan.split.map((x) => ({ ...x.row, what: `${spanText(x.row, v.year)} ${x.row.what} ${x.row.h}시간` })))}
                </p>
              )}
              {plan.perhaps.length > 0 && (
                <p className={styles.volNote}>
                  <b>앱의 활동에서 뺀 학생과 날짜·시간이 같은 봉사가 있습니다.</b> 뺀 봉사를 나이스에 다르게 적은 것이면 체크를 끄고, 다른 봉사이면 그대로 두세요:{' '}
                  {byWhat(plan.perhaps.map((x) => ({ ...x.row, what: `앱 ${x.vol.name}, 나이스 ${x.row.what}` })))}
                </p>
              )}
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
        {book && <span className={styles.muted}>{foot}</span>}
        <span className={styles.spacer} />
        <button type="button" className={styles.folderBtn} disabled={busy} onClick={p.onCancel}>
          닫기
        </button>
        {book && (
          <button type="button" className={styles.volGo} disabled={busy || left > 0 || !changes} onClick={save}>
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
export function VolunteerDups({ v, cls, roster, vols, cv, askFirst, onChange }: { v: IVolCtx; cls: string; roster: { id: string; name: string; formalName?: string }[]; vols: IVol[]; cv: IClassVol; askFirst?: () => Promise<boolean>; /** merged: ‘하나로 합치기’를 눌렀음(펼친 카드의 활동이 바뀌거나 없어졌을 수 있다) */ onChange: (r: { cv: IClassVol; school: IVol[] }, merged: boolean) => void }): React.ReactElement | null {
  const list = React.useMemo(() => dupPairs(vols, cv, roster), [vols, cv, roster]);
  const [busy, setBusy] = React.useState(false);
  const [err, setErr] = React.useState<string | undefined>();
  /** 합치지 못한 까닭(겹친 것이 없어져도 보인다) */
  const [note, setNote] = React.useState<string | undefined>();
  // 겹친 것이 없어졌으면 앞의 저장 오류는 끝난 일이다
  const none = !list.length;
  React.useEffect(() => {
    if (none) setErr(undefined);
  }, [none]);
  useLeaveGuard(busy, 'volActs');
  if (!list.length)
    return note ? (
      <MessageBar messageBarType={MessageBarType.warning} isMultiline onDismiss={() => setNote(undefined)}>
        {note}
      </MessageBar>
    ) : null;
  const settle = async (d: IDupPair, same: boolean): Promise<void> => {
    // 펼친 카드에 적던 내용이 있으면 먼저 묻는다(합치면 그 카드가 없어질 수 있다)
    if (same && askFirst && !(await askFirst())) return;
    setBusy(true);
    setErr(undefined);
    setNote(undefined);
    try {
      const now = new Date().toISOString();
      // 담당 선생님이 그사이 고치거나 지웠을 수 있어 새로 읽는다
      const school = await v.store.school();
      let done = true;
      const next = await v.store.changeClass(cls, (c) => {
        if (!same) return { ...c, apart: { ...(c.apart || {}), [d.key]: true } };
        const cur = dupPairs(school, c, roster).filter((x) => x.key === d.key)[0];
        // 보여 드린 것과 남길 쪽이나 학생이 달라졌으면 합치지 않고 새로 보여 드린다
        done = !!cur && cur.keep.id === d.keep.id && JSON.stringify(cur.list) === JSON.stringify(d.list);
        if (!cur || !done) return undefined;
        const m = mergeDup(c, cur, v.me.name, now);
        return { ...m, ok: okMap(volsOfClass(school, m, cls), cls, roster, m.put) };
      });
      if (done) audit('volunteer', same ? '겹친 봉사활동 합침' : '겹친 봉사활동 아님', d.list.length, `${d.drop.name} (${cls})`);
      if (done) v.store.refreshBook(cls, v.data.homerooms, next);
      onChange({ cv: next, school }, same);
      if (!done) setNote('그사이 기록이 바뀌어 합치지 않았습니다. 겹친 봉사가 남아 있으면 다시 봐 주세요.');
    } catch (e) {
      setErr(`저장하지 못했습니다. ${friendlyError(e)}`);
    } finally {
      setBusy(false);
    }
  };
  return (
    <div className={styles.volAskBox}>
      <h4 className={styles.volStep}>⚠️ 같은 봉사가 두 번 적힌 것 같습니다 {list.length > 1 ? `(${list.length}개)` : ''}</h4>
      {(err || note) && <p className={styles.badText}>{err || note}</p>}
      {list.map((d) => (
        <div key={d.key} className={styles.volChange}>
          <p>
            <b>{whoText(d.list)}</b> {d.sameDay ? '학생이 같은 날짜에 두 활동에 들어 있습니다.' : '학생이 비슷한 두 활동에 들어 있습니다.'}
            {d.both && ' 둘 다 나이스에 넣었다고 되어 있으니, 나이스에도 두 번 들어 있는지 봐 주세요.'}
          </p>
          <Compare left={volSide(d.keep, v.year, d.list.map((x) => x.keep), d.keep.own ? '우리 반 활동 (남길 것)' : `${d.keep.by.name || '담당'} 선생님 활동 (남길 것)`)} right={volSide(d.drop, v.year, d.list.map((x) => x.drop), '우리 반 활동')} />
          <div className={styles.volDecide}>
            <button type="button" className={styles.volMain} disabled={busy} onClick={() => settle(d, true)}>
              같은 봉사예요 · 하나로 합치기
            </button>
            <button type="button" className={styles.folderBtn} disabled={busy} onClick={() => settle(d, false)}>
              다른 봉사예요
            </button>
            <span className={styles.muted}>
              합치면 ‘남길 것’에만 남기고, 다른 활동에서 이 학생을 뺍니다.{(d.drop.certs || []).length > 0 && ' 그 활동에 올린 확인서 파일은 반 폴더에 그대로 있습니다.'}
            </span>
          </div>
        </div>
      ))}
    </div>
  );
}
