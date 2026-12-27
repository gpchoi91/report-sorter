import * as React from 'react';
import { DefaultButton, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import css from './TtMake.module.scss';
import { DEFAULT_CONFIG, IAppConfig, IAppData } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { findSameName, homonymBases } from '../services/names';
import { loadSchedule } from '../services/scheduleSource';
import { loadTeacherList, teacherSource } from '../services/teachers';
import { IRosterGroup, NO_SUBJECT, rosterGroups } from '../services/ttRoster';
import { useConfirm } from './Confirm';
import { Sheet } from './Sheet';

const HAND = '직접 적은 분';

/** 학교 명단에서 눌러 고른 선생님을 한 번에 넣는다. have = 이미 시수에 있는 분 */
export function TtRoster(p: { graph: Graph; config: IAppConfig; data: IAppData; have: string[]; add: (names: string[]) => void; close: () => void }): React.ReactElement {
  const { graph, config, data } = p;
  const [groups, setGroups] = React.useState<IRosterGroup[] | undefined>();
  const [err, setErr] = React.useState('');
  const [turn, setTurn] = React.useState(0);
  const [on, setOn] = React.useState<string[]>([]);
  const [hand, setHand] = React.useState<string[]>([]);
  const [find, setFind] = React.useState('');
  const [write, setWrite] = React.useState<string | undefined>();
  const [note, setNote] = React.useState('');
  const search = React.useRef<HTMLInputElement>(null);
  const said = React.useRef<HTMLParagraphElement>(null);
  // 아래에 가려 안 보이지 않게
  React.useEffect(() => {
    if (note && said.current && said.current.scrollIntoView) said.current.scrollIntoView({ block: 'nearest' });
  }, [note]);
  const [ask, askEl] = useConfirm();
  const close = async (): Promise<void> => {
    if (!on.length || (await ask(`고른 선생님 ${on.length}명을 넣지 않고 닫을까요?`, '넣지 않고 닫기', { cancelText: '계속 고르기', safe: true }))) p.close();
  };

  React.useEffect(() => {
    let live = true;
    setGroups(undefined);
    setErr('');
    // 하나를 못 읽어도 다른 하나로 보여 준다
    let why: unknown;
    const lost = (e: unknown): undefined => {
      why = why || e;
      return undefined;
    };
    Promise.all([
      loadTeacherList(graph, teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail), data.me.userPrincipalName || data.me.mail || '').catch(lost),
      loadSchedule(graph, config, data).catch(lost)
    ]).then(
      ([list, s]) => {
        if (!live) return;
        const l = rosterGroups(list || [], s && s.teacher, data.settings.subjectGroups);
        setGroups(l);
        if (!l.length || !list) setErr(why ? `학교 명단을 ${l.length ? '다 ' : ''}읽지 못했습니다. ${friendlyError(why)}` : '학교 명단에 선생님이 없습니다. 아래에서 직접 적어 주세요.');
      },
      (e) => live && (setGroups([]), setErr(friendlyError(e)))
    );
    return () => {
      live = false;
    };
  }, [graph, turn]);
  // 닫으면 누르던 단추로 돌아간다. 휴대폰에서는 자판이 저절로 올라오지 않게 찾기 칸으로 옮기지 않는다
  React.useEffect(() => {
    const was = document.activeElement as HTMLElement | null;
    if (search.current && typeof window.matchMedia === 'function' && window.matchMedia('(pointer: fine)').matches) search.current.focus();
    return () => {
      if (was && was.focus) was.focus();
    };
  }, []);

  const all = React.useMemo(() => (groups || []).reduce((a: string[], g) => a.concat(g.people.map((x) => x.name)), []), [groups]);
  /** 이미 시수에 있는 분('김하늘'과 '김하늘(국어)'는 같은 이름이 하나뿐이면 같은 분) */
  const there = React.useMemo(() => {
    const bases = homonymBases(all.concat(p.have));
    const out: { [n: string]: boolean } = {};
    all.forEach((n) => (out[n] = p.have.indexOf(n) >= 0 || !!findSameName(p.have, n, bases)));
    return out;
  }, [all, p.have]);
  const q = find.replace(/\s/g, '');
  const shown = (hand.length ? [{ subject: HAND, people: hand.map((name) => ({ name, find: '' })) } as IRosterGroup] : [])
    .concat(groups || [])
    .map((g) => ({ ...g, people: g.people.filter((x) => !q || x.name.indexOf(q) >= 0 || x.find.replace(/\s/g, '').indexOf(q) >= 0) }))
    .filter((g) => g.people.length > 0);
  const free = (l: { name: string }[]): string[] => l.map((x) => x.name).filter((n) => !there[n]);
  const shownFree = shown.reduce((a: string[], g) => a.concat(free(g.people)), []);
  const put = (l: string[], v: boolean): void => setOn((now) => (v ? now.concat(l.filter((n) => now.indexOf(n) < 0)) : now.filter((n) => l.indexOf(n) < 0)));
  const byHand = (): void => {
    const n = (write || '').replace(/\s/g, '').replace(/선생님$/, '');
    if (!n) return;
    if (p.have.indexOf(n) >= 0 || there[n]) return setNote(`${n} 선생님은 이미 들어 있습니다. 이름이 같은 분이면 뒤에 과목을 붙여 주세요. 보기: ${n}(국어)`);
    if (all.indexOf(n) < 0 && hand.indexOf(n) < 0) setHand(hand.concat(n));
    put([n], true);
    setNote(`${n} 선생님을 골랐습니다.`);
    setFind('');
    setWrite('');
  };

  return (
    <>
      {askEl}
      <Sheet
        title="👥 명단에서 선생님 고르기"
        width={760}
        onClose={() => void close()}
        footer={
          <>
            <span className={css.muted} style={{ marginRight: 'auto' }}>
              명단에 없는 분은{' '}
              <button type="button" className={css.link} aria-expanded={write !== undefined} onClick={() => (setWrite(write === undefined ? '' : undefined), setNote(''))}>
                직접 적기
              </button>
            </span>
            <button type="button" className={css.btn} onClick={() => void close()}>
              취소
            </button>
            <button type="button" className={`${css.btn} ${css.pri} ${styles.sheetMain}`} disabled={!on.length} onClick={() => p.add(on)}>
              {on.length ? `${on.length}명 넣기` : '넣기'}
            </button>
          </>
        }
      >
        <p className={css.muted} style={{ marginTop: 0 }}>
          이름을 누르면 골라집니다. 여러 분을 한 번에 넣을 수 있습니다.
        </p>
        <div className={css.line}>
          <input ref={search} type="text" aria-label="이름이나 과목 찾기" placeholder="🔎 이름이나 과목 찾기" value={find} style={{ flex: '1 1 200px', minWidth: 0 }} onChange={(e) => setFind(e.target.value)} />
          <button type="button" className={css.btn} disabled={!shownFree.some((n) => on.indexOf(n) < 0)} onClick={() => put(shownFree, true)}>
            {q ? '보이는 분 고르기' : '전체 고르기'}
          </button>
          <button type="button" className={css.btn} disabled={!on.length} onClick={() => setOn([])}>
            모두 풀기
          </button>
        </div>
        {!groups && <Spinner size={SpinnerSize.medium} label="학교 명단을 읽는 중..." style={{ margin: '24px 0' }} />}
        {groups && err && (
          <div className={css.line} role="alert" style={{ marginTop: 12 }}>
            <span className={css.badText}>{err}</span>
            <DefaultButton text="다시 읽기" onClick={() => setTurn(turn + 1)} />
          </div>
        )}
        <div style={{ marginTop: 12 }}>
          {shown.map((g) => {
            const l = free(g.people);
            const every = l.length > 0 && l.every((n) => on.indexOf(n) >= 0);
            return (
              <div key={g.subject} className={css.group} role="group" aria-label={g.subject}>
                <b>
                  {g.subject}
                  {g.subject === NO_SUBJECT && <small>올해 시간표에 수업이 없는 분</small>}
                </b>
                <span className={css.names}>
                  {g.people.map((x) =>
                    there[x.name] ? (
                      <button key={x.name} type="button" disabled title="이미 시수에 있는 선생님입니다">
                        {x.name} <small>넣음</small>
                      </button>
                    ) : (
                      <button key={x.name} type="button" aria-pressed={on.indexOf(x.name) >= 0} onClick={() => put([x.name], on.indexOf(x.name) < 0)}>
                        {on.indexOf(x.name) >= 0 && '✓ '}
                        {x.name}
                      </button>
                    )
                  )}
                </span>
                {g.people.some((x) => x.same && !there[x.name]) && (
                  <p className={css.same}>
                    이름이 같은 분이 지금 시간표에 있습니다. 같은 분이면 한 번만 고르세요: {g.people.filter((x) => x.same && !there[x.name]).map((x) => `${x.name} ↔ ${x.same}`).join(' / ')}
                  </p>
                )}
                <button type="button" className={css.btn} aria-label={`${g.subject} ${every ? '모두 풀기' : '모두 고르기'}`} disabled={!l.length} onClick={() => put(l, !every)}>
                  {every ? '모두 풀기' : '모두 고르기'}
                </button>
              </div>
            );
          })}
          {groups && q && !shown.length && <p>‘{find.trim()}’에 맞는 선생님이 명단에 없습니다. 아래 ‘직접 적기’로 넣을 수 있습니다.</p>}
        </div>
        {write !== undefined && (
          <div className={css.line} style={{ marginTop: 12 }}>
            <input type="text" autoFocus aria-label="선생님 이름" placeholder="선생님 이름" maxLength={12} value={write} style={{ width: 160 }} onChange={(e) => (setWrite(e.target.value), setNote(''))} onKeyDown={(e) => e.key === 'Enter' && !e.nativeEvent.isComposing && byHand()} />
            <button type="button" className={css.btn} disabled={!write.trim()} onClick={byHand}>
              고르기
            </button>
          </div>
        )}
        {note && (
          <p ref={said} role="status" style={{ marginBottom: 0 }}>
            {note}
          </p>
        )}
      </Sheet>
    </>
  );
}
