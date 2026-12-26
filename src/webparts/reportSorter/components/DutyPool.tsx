import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType, PrimaryButton, SearchBox, Spinner } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { useStay } from './useStay';
import { useConfirm } from './Confirm';
import { follow, same, useFollow } from './follow';
import { IAppConfig, IAppData, IAppSettings, ITeacherSource, saveSettingsAs } from '../services/config';
import { dutyPoolNames } from '../services/dutyPoolSync';
import { Graph, IDirUser, friendlyError } from '../services/graph';
import { shortName } from '../services/classify';
import { ITeacher, dutyTeacherSource, loadTeacherList } from '../services/teachers';
import { DUTY_KINDS, DutyStore, IDutyKind, dutyFileOf, dutyPool } from '../services/duty';
import { appHomonyms, homonymLinks } from '../services/names';
import { audit } from '../services/audit';
import { DutyOpenLink } from './DutyFiles';
import { Sheet } from './Sheet';
import { shortStamp } from '../services/dates';

interface IBase {
  data: IAppData;
  graph: Graph;
}

function SaveMsg(p: { msg?: { ok: boolean; text: string } }): React.ReactElement {
  if (!p.msg) return <React.Fragment />;
  return (
    <MessageBar messageBarType={p.msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 } }}>
      {p.msg.text}
    </MessageBar>
  );
}

function LastChange(p: { settings: IAppSettings; k: string }): React.ReactElement {
  const c = p.settings.changes && p.settings.changes[p.k];
  if (!c) return <React.Fragment />;
  return (
    <span className={styles.muted} style={{ fontSize: 12 }}>
      최근 변경: {c.by} · {c.at ? shortStamp(new Date(c.at)) : ''}
    </span>
  );
}

/** 그룹 + 더한 분 − 뺀 분으로 명단 만들기(선생님 명단·지도 당번 선생님이 함께 씀) */
export function SourceEditor(p: {
  props: IBase;
  initial: ITeacherSource;
  /** 지금 저장된 것: 이것과 다르면 떠날 때 묻는다 */
  saved: ITeacherSource;
  intro: React.ReactNode;
  /** 그룹이 없으면 학교 계정 전체가 아니라 더한 분만(지도 당번 선생님, R6C-2) */
  addedOnly?: boolean;
  footer: (src: ITeacherSource, preview: ITeacher[] | undefined) => React.ReactNode;
}): React.ReactElement {
  const { data, graph } = p.props;
  const [src, setSrc] = React.useState<ITeacherSource>(p.initial);
  const saved = { groups: p.saved.groups, include: p.saved.include || [], exclude: p.saved.exclude || [] };
  useFollow(saved, (was, now) =>
    setSrc((s) => {
      const next = { groups: follow(s.groups, was.groups, now.groups), include: follow(s.include || [], was.include, now.include), exclude: follow(s.exclude || [], was.exclude, now.exclude) };
      return same({ groups: s.groups, include: s.include || [], exclude: s.exclude || [] }, next) ? s : next;
    })
  );
  useLeaveGuard(!same({ groups: src.groups, include: src.include || [], exclude: src.exclude || [] }, saved) && 'dirty');
  const [counts, setCounts] = React.useState<{ [mail: string]: number | string }>({});
  // 계정 → 이름(뺀 계정에 이름도 보이게). 그룹 구성원과 미리보기 명단에서 모은다
  const [names, setNames] = React.useState<{ [mail: string]: string }>({});
  const alive = React.useRef(true);
  React.useEffect(
    () => () => {
      alive.current = false;
    },
    []
  );
  const addNames = (list: { name: string; mail: string }[]): void => {
    if (!alive.current) return;
    setNames((n) => {
      const add = list.filter((x) => x.mail && x.name && n[x.mail.toLowerCase()] !== x.name);
      if (!add.length) return n;
      const next = { ...n };
      add.forEach((x) => (next[x.mail.toLowerCase()] = x.name));
      return next;
    });
  };
  const [gq, setGq] = React.useState('');
  const [gFound, setGFound] = React.useState<{ id: string; displayName: string; mail?: string }[] | undefined>();
  const [uq, setUq] = React.useState('');
  const [uFound, setUFound] = React.useState<IDirUser[] | undefined>();
  const [preview, setPreview] = React.useState<ITeacher[] | undefined>();
  const [pq, setPq] = React.useState('');
  const [err, setErr] = React.useState<string | undefined>();
  const upn = data.me.userPrincipalName || data.me.mail || '';

  React.useEffect(() => {
    src.groups.forEach((g) => {
      if (counts[g.mail] !== undefined) return;
      graph
        .listGroupUsers(g.mail)
        .then((u) => {
          setCounts((c) => ({ ...c, [g.mail]: u.length }));
          addNames(
            u.map((x) => ({ name: shortName(x.displayName) || x.displayName, mail: x.mail || x.userPrincipalName })).concat(
              u.map((x) => ({ name: shortName(x.displayName) || x.displayName, mail: x.userPrincipalName }))
            )
          );
        })
        .catch((e) => setCounts((c) => ({ ...c, [g.mail]: `읽지 못함: ${friendlyError(e)}` })));
    });
  }, [src.groups]);

  React.useEffect(() => {
    // 그룹을 더하고 바로 빼면 늦게 온 앞 명단은 버린다(뺀 그룹 선생님까지 저장되지 않게, R3D-1)
    let live = true;
    setPreview(undefined);
    setErr(undefined);
    loadTeacherList(graph, p.addedOnly ? dutyTeacherSource(src) : { groups: src.groups, include: src.include || [], exclude: src.exclude || [] }, upn)
      .then((list) => {
        addNames(list.map((t) => ({ name: t.name, mail: t.email })));
        if (live) setPreview(list);
      })
      .catch((e) => live && setErr(`선생님 명단을 읽지 못했습니다: ${friendlyError(e)}`));
    return () => {
      live = false;
    };
  }, [src]);

  /** 마지막에 찾은 것만 보인다(잇달아 찾을 때 늦게 온 앞 결과는 버림) */
  const gNo = React.useRef(0);
  const uNo = React.useRef(0);
  const findGroups = (): void => {
    const no = ++gNo.current;
    setGFound(undefined);
    graph
      .searchGroups(gq)
      .then((l) => no === gNo.current && setGFound(l))
      .catch((e) => no === gNo.current && setErr(`그룹을 찾지 못했습니다: ${friendlyError(e)}`));
  };
  const findUsers = (): void => {
    const no = ++uNo.current;
    setUFound(undefined);
    graph
      .searchUsers(uq)
      .then((l) => no === uNo.current && setUFound(l))
      .catch((e) => no === uNo.current && setErr(`계정을 찾지 못했습니다: ${friendlyError(e)}`));
  };
  const ex = src.exclude || [];
  const inc = src.include || [];
  // 그룹·명단에서 이름을 못 찾은 뺀 계정(공용·서비스 계정 등)은 디렉터리에서 표시 이름을 한 번 찾아본다
  const asked = React.useRef<{ [mail: string]: boolean }>({});
  React.useEffect(() => {
    const t = window.setTimeout(() => {
      ex.filter((m) => !names[m.toLowerCase()] && !asked.current[m.toLowerCase()]).forEach((m) => {
        asked.current[m.toLowerCase()] = true;
        graph
          .findUser(m)
          .then((u) => u && addNames([{ name: shortName(u.displayName) || u.displayName, mail: m }]))
          .catch(() => undefined);
      });
    }, 1500);
    return () => window.clearTimeout(t);
  }, [ex.join(','), names]);
  const shownPreview = preview ? preview.filter((t) => !pq.trim() || t.name.indexOf(pq.trim()) >= 0 || t.email.indexOf(pq.trim()) >= 0) : [];

  return (
    <div>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        {p.intro}
      </p>
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setErr(undefined)}>
          {err}
        </MessageBar>
      )}
      <div className={styles.chatSplit}>
        <div className={styles.pickPanel}>
          <div className={styles.panelTitle}>👥 그룹</div>
          {src.groups.length === 0 && <p className={styles.muted}>{p.addedOnly ? '그룹 없음 → 아래에 더한 선생님만' : '그룹 없음 → 학교 계정 전체'}</p>}
          {src.groups.map((g) => (
            <div key={g.mail} className={styles.tRow}>
              <span className={styles.tName}>{g.name || g.mail}</span>
              <span className={styles.tMeta}>
                {g.mail} · {counts[g.mail] === undefined ? '세는 중…' : typeof counts[g.mail] === 'number' ? `${counts[g.mail]}명` : counts[g.mail]}
              </span>
              <button type="button" className={styles.enBtn} onClick={() => setSrc({ ...src, groups: src.groups.filter((x) => x.mail !== g.mail) })}>
                ✕ 빼기
              </button>
            </div>
          ))}
          <div style={{ display: 'flex', gap: 6, marginTop: 10 }}>
            <SearchBox placeholder="그룹 이름이나 메일 주소" value={gq} onChange={(_, v) => setGq(v || '')} onSearch={findGroups} styles={{ root: { flex: 1 } }} />
            <DefaultButton text="찾기" onClick={findGroups} disabled={!gq.trim()} />
          </div>
          {gFound && gFound.length === 0 && <p className={styles.muted}>찾은 그룹이 없습니다(메일이 있는 그룹만 나옵니다).</p>}
          {gFound &&
            gFound.map((g) => {
              const has = src.groups.some((x) => x.mail.toLowerCase() === (g.mail || '').toLowerCase());
              return (
                <button
                  key={g.id}
                  type="button"
                  className={styles.tRow}
                  disabled={has}
                  style={{ border: 0, background: 'none', textAlign: 'left', color: 'inherit', font: 'inherit', width: '100%' }}
                  onClick={() => setSrc({ ...src, groups: src.groups.concat({ mail: g.mail!, name: g.displayName }) })}
                >
                  <span className={styles.tName}>
                    {has ? '✓ ' : '＋ '}
                    {g.displayName}
                  </span>
                  <span className={styles.tMeta}>{g.mail}</span>
                </button>
              );
            })}

          <div className={styles.panelTitle} style={{ marginTop: 16 }}>
            ＋ 그룹 밖에서 더할 선생님
          </div>
          <div className={styles.selChips}>
            {inc.length === 0 && <span className={styles.muted}>없음</span>}
            {inc.map((p) => (
              <span key={p.email} className={styles.selChip}>
                {p.name}
                <button type="button" onClick={() => setSrc({ ...src, include: inc.filter((x) => x.email !== p.email) })}>
                  ✕
                </button>
              </span>
            ))}
          </div>
          <div style={{ display: 'flex', gap: 6, marginTop: 6 }}>
            <SearchBox placeholder="이름이나 계정" value={uq} onChange={(_, v) => setUq(v || '')} onSearch={findUsers} styles={{ root: { flex: 1 } }} />
            <DefaultButton text="찾기" onClick={findUsers} disabled={!uq.trim()} />
          </div>
          {uFound &&
            uFound.map((u) => {
              const email = u.mail || u.userPrincipalName;
              const has = inc.some((x) => (x.email || '').toLowerCase() === email.toLowerCase());
              return (
                <button
                  key={u.id}
                  type="button"
                  className={styles.tRow}
                  disabled={has}
                  style={{ border: 0, background: 'none', textAlign: 'left', color: 'inherit', font: 'inherit', width: '100%' }}
                  onClick={() =>
                    setSrc({ ...src, include: inc.concat({ name: shortName(u.displayName), email }), exclude: ex.filter((x) => x !== email.toLowerCase()) })
                  }
                >
                  <span className={styles.tName}>
                    {has ? '✓ ' : '＋ '}
                    {shortName(u.displayName)}
                  </span>
                  <span className={styles.tMeta}>{[email, u.department].filter(Boolean).join(' · ')}</span>
                </button>
              );
            })}

          <div className={styles.panelTitle} style={{ marginTop: 16 }}>
            − 뺀 계정
          </div>
          <div className={styles.selChips}>
            {ex.length === 0 && <span className={styles.muted}>없음(오른쪽 명단에서 ✕로 뺍니다)</span>}
            {ex.map((m) => (
              <span key={m} className={styles.selChip}>
                {names[m.toLowerCase()] ? (
                  <>
                    <b>{names[m.toLowerCase()]}</b> <span className={styles.selMail}>{m}</span>
                  </>
                ) : (
                  m
                )}
                <button type="button" title="다시 넣기" onClick={() => setSrc({ ...src, exclude: ex.filter((x) => x !== m) })}>
                  ↺
                </button>
              </span>
            ))}
          </div>
        </div>

        <div className={styles.composePanel}>
          <div className={styles.panelTitle}>
            📋 합친 명단 {preview && <b>{preview.length}명</b>}
            <span className={styles.spacer} />
            <SearchBox placeholder="명단에서 찾기" value={pq} onChange={(_, v) => setPq(v || '')} styles={{ root: { width: 180 } }} />
          </div>
          {!preview && !err && <Spinner label="명단을 만드는 중..." />}
          <div className={styles.tList} style={{ maxHeight: 420, overflowY: 'auto' }}>
            {shownPreview.map((t) => (
              <div key={t.id} className={styles.tRow}>
                <span className={styles.tName}>{t.name}</span>
                <span className={styles.tMeta}>{[t.dept, t.title, t.email].filter(Boolean).join(' · ')}</span>
                <button
                  type="button"
                  className={styles.enBtn}
                  title="명단에서 빼기"
                  onClick={() =>
                    setSrc({ ...src, exclude: ex.concat(t.email.toLowerCase()), include: inc.filter((x) => (x.email || '').toLowerCase() !== t.email.toLowerCase()) })
                  }
                >
                  ✕
                </button>
              </div>
            ))}
          </div>
          {p.footer(src, preview)}
        </div>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------- 지도 당번 선생님

/** 지도마다 들어가는 선생님: 그룹을 고르고 그 안에서 뺄 분을 빼서, 그 지도 당번표 엑셀 '선생님' 시트에 넣는다 */
export function DutyPoolPanel(props: IBase & { config?: IAppConfig; onSettings: (s: IAppSettings) => void; kinds: IDutyKind[]; onSheet?: () => void; hideOpen?: boolean; syncAll?: boolean }): React.ReactElement {
  const { data, graph } = props;
  const [kind, setKind] = React.useState<IDutyKind>(props.kinds[0] || DUTY_KINDS[0]);
  const [st, setSt] = React.useState<{ busy: boolean; msg?: { ok: boolean; text: string } }>({ busy: false });
  /** 저장하고, 그사이 다른 분이 저장한 것까지 합친 설정을 돌려준다 */
  const save = async (next: IAppSettings, key: string, what: string): Promise<IAppSettings> => {
    setSt({ busy: true });
    try {
      const saved = await saveSettingsAs(graph, data, next, key, shortName(data.me.displayName));
      props.onSettings(saved);
      setSt({ busy: false });
      return saved;
    } catch (e) {
      setSt({ busy: false, msg: { ok: false, text: `${what}을(를) 저장하지 못했습니다: ${friendlyError(e)}` } });
      throw e;
    }
  };
  const [sheet, setSheet] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [busy, setBusy] = React.useState(false);
  useLeaveGuard(busy || st.busy);
  const pools = (data.settings.duty && data.settings.duty.pool) || {};
  const store = React.useMemo(() => new DutyStore(graph, data.settingsLoc, data.settings.files && data.settings.files.duty), [graph, data.settingsLoc, data.settings.files && data.settings.files.duty]);
  const [files, setFiles] = React.useState<{ [kind: string]: { webUrl: string } | undefined } | undefined>();
  React.useEffect(() => {
    store
      .loadSome()
      .then((b) => setFiles(b ? b.files : {}))
      .catch(() => setFiles({}));
  }, [store]);
  const [syncOpen, setSyncOpen] = React.useState(false);
  // 다른 지도로 옮기면 저장하지 않은 그룹·뺀 분이 사라진다
  const [stay, stayEl] = useStay();
  const [ask, askEl] = useConfirm();
  const [syncFrom, setSyncFrom] = React.useState<IDutyKind>(DUTY_KINDS[0]);
  const [ver, setVer] = React.useState(0);
  /** 동기화: 고른 지도의 '선생님' 시트 명단(과 그룹 설정)을 다른 두 지도에 똑같이 */
  const sync = async (from: IDutyKind): Promise<void> => {
    setBusy(true);
    setSheet(undefined);
    try {
      await store.load();
      const fb = store.parts[from.key].book;
      const list = fb ? fb.teachers : [];
      if (!fb) throw new Error(`${dutyFileOf(from)}이(가) 아직 없습니다.`);
      if (!list.length) throw new Error(`${from.name} 엑셀 '선생님' 시트가 비어 있습니다.`);
      const others = DUTY_KINDS.filter((k) => k !== from);
      const copied = (s: IAppSettings): IAppSettings => {
        const pool = { ...((s.duty && s.duty.pool) || {}) };
        const srcPool = pool[from.key];
        others.forEach((k) => {
          if (srcPool) pool[k.key] = { groups: srcPool.groups.slice(), include: (srcPool.include || []).slice(), exclude: (srcPool.exclude || []).slice() };
          else delete pool[k.key];
        });
        return { ...s, duty: { ...(s.duty || {}), pool } };
      };
      const saved = await save(copied(data.settings), 'duty.pool', '지도 당번 선생님 동기화');
      // 그사이 다른 분이 저장한 것이 섞였으면 세 지도가 달라진다: 합친 설정에서 한 번 더 맞춘다(R5D-2)
      const again = copied(saved);
      if (!same(again.duty!.pool, (saved.duty && saved.duty.pool) || {})) await save(again, 'duty.pool', '지도 당번 선생님 동기화');
      const done: string[] = [];
      const missing: string[] = [];
      for (const k of others) {
        if (!store.parts[k.key].book) {
          missing.push(dutyFileOf(k));
          continue;
        }
        await store.writeKindTeachers(k, list);
        done.push(k.name);
      }
      audit('duty', `지도 당번 선생님 동기화(${from.short} 기준)`, list.length);
      setSheet({
        ok: !missing.length,
        text:
          `${from.name} 기준으로 맞췄습니다: ${done.join(', ')}에 ${list.length}명.` +
          (missing.length ? ` ${missing.join(', ')}이(가) 아직 없어 넣지 못했습니다.` : '')
      });
      setSyncOpen(false);
      setVer((v) => v + 1);
      if (props.onSheet) props.onSheet();
    } catch (e) {
      setSheet({ ok: false, text: `동기화하지 못했습니다: ${friendlyError(e)}` });
      setSyncOpen(false);
    } finally {
      setBusy(false);
    }
  };
  /** targets: 이 명단을 넣을 지도(보통 지금 지도 하나, '세 지도 맞추기'면 모두) */
  const apply = async (src: ITeacherSource, list: ITeacher[], targets: IDutyKind[] = [kind]): Promise<void> => {
    setBusy(true);
    setSheet(undefined);
    try {
      const d = data.settings.duty || {};
      const pool = { ...(d.pool || {}) };
      targets.forEach((k) => (pool[k.key] = { groups: src.groups.slice(), include: (src.include || []).slice(), exclude: (src.exclude || []).slice() }));
      const saved = await save({ ...data.settings, duty: { ...d, pool } }, targets.length > 1 ? 'duty.pool' : `duty.pool.${kind.key}`, targets.length > 1 ? '지도 당번 선생님(세 지도)' : `${kind.short} 선생님`);
      // 그사이 다른 분이 더하고 뺀 분까지 합친 설정으로 명단을 다시 만든다(이 화면의 옛 명단을 엑셀에 쓰지 않게, R5D-2)
      const fin = saved.duty && saved.duty.pool && saved.duty.pool[kind.key];
      const merged =
        !fin || same(fin, pool[kind.key])
          ? list
          : await loadTeacherList(graph, dutyTeacherSource(fin), data.me.userPrincipalName || data.me.mail || '');
      await store.loadFor(targets);
      // 같은 이름 선생님은 계정 이름 대신 괄호 이름으로(담임 명단·지금 시트·연결표의 이메일로 찾기)
      const named = dutyPoolNames(dutyPool(merged), {
        homerooms: data.homerooms,
        links: homonymLinks(data.settings),
        sheet: store.book ? store.book.teachers.concat(...targets.map((k) => store.book!.kindTeachers[k.key] || [])) : [],
        homonyms: appHomonyms(data)
      });
      const people = named.people;
      const done: string[] = [];
      const missing: string[] = [];
      for (const k of targets) {
        if (!store.parts[k.key].book) {
          missing.push(dutyFileOf(k));
          continue;
        }
        await store.writeKindTeachers(k, people);
        done.push(k.short);
      }
      audit('duty', `${done.join('·')} 선생님 시트 반영`, people.length);
      setSheet({
        ok: !missing.length,
        text:
          (done.length ? `${done.join(', ')} 당번표 '선생님' 시트에 ${people.length}명을 넣었습니다.` : '') +
          (missing.length ? ` ${missing.join(', ')}이(가) 아직 없어 넣지 못했습니다. 지도 당번 화면에서 엑셀을 만든 뒤 다시 저장해 주세요.` : '') +
          (named.unresolved.length ? ` 같은 이름 선생님 ${named.unresolved.join(', ')}은(는) 괄호 이름을 몰라 기본 이름으로 넣었습니다. 관리 › 같은 이름 선생님에서 계정을 연결한 뒤 다시 저장해 주세요.` : '')
      });
      setFiles(store.book ? store.book.files : files);
      if (props.onSheet) props.onSheet();
    } catch (e) {
      setSheet({ ok: false, text: `엑셀에 넣지 못했습니다: ${friendlyError(e)}` });
    } finally {
      setBusy(false);
    }
  };
  /** 그룹 없이 더한 분만 넣을 때, 지금 엑셀 명단에서 빠지는 분이 있으면 먼저 묻는다(예전에는 모두 들어가 있었으므로 한꺼번에 빠질 수 있음, R6C-2) */
  const saveAsked = async (src: ITeacherSource, list: ITeacher[]): Promise<void> => {
    if (!src.groups.length) {
      setBusy(true);
      setSheet(undefined);
      try {
        await store.loadFor([kind]);
      } catch (e) {
        setSheet({ ok: false, text: `당번표 엑셀을 읽지 못해 저장하지 않았습니다: ${friendlyError(e)}` });
        return;
      } finally {
        setBusy(false);
      }
      const next = dutyPool(list);
      const key = (t: { name: string; email?: string }): string => (t.email || '').trim().toLowerCase() || t.name;
      const now = (store.book && store.book.kindTeachers[kind.key]) || [];
      const gone = now.filter((t) => !next.some((x) => key(x) === key(t) || (!t.email && x.name === t.name)));
      if (
        gone.length &&
        !(await ask(
          `그룹이 없어 더한 선생님 ${next.length}명만 들어갑니다. 지금 ${kind.short} 엑셀 '선생님' 명단에서 ${gone.length}명이 빠집니다. 저장할까요?\n` +
            `• 빠지는 분: ${gone.slice(0, 10).map((t) => t.name).join(', ')}${gone.length > 10 ? ` 외 ${gone.length - 10}명` : ''}\n` +
            '• 이름 고르기·횟수에서만 빠지고, 이미 짠 당번은 그대로입니다.',
          '저장하기'
        ))
      )
        return;
    }
    await apply(src, list);
  };
  return (
    <div>
      {stayEl}
      {askEl}
      <p className={styles.muted} style={{ marginTop: 0, wordBreak: 'keep-all' }}>
        여기서 정한 그룹·더한 분·뺀 분은 관리 › 실행기 자동 작업의 &lsquo;🧑‍🏫 지도 당번 선생님 명단 맞추기&rsquo;가 켜져 있으면 정한 요일·시각에 각 지도 엑셀 &lsquo;선생님&rsquo; 시트에 맞춥니다(켜고 끄는 것은 관리자). 바로 넣으려면 아래 &lsquo;저장하고 (지도) 엑셀에 반영&rsquo;을 누르세요.
      </p>
      {props.syncAll && (
        <div className={styles.ccSummary} style={{ marginTop: 0 }}>
          <DefaultButton
            text="🔗 지도 당번 선생님 동기화"
            disabled={busy || st.busy}
            title="한 지도의 당번 선생님 명단을 나머지 두 지도에 똑같이 넣습니다"
            onClick={() => stay(() => setSyncOpen(true))}
          />
          <span className={styles.muted}>세 지도 선생님이 같을 때, 한 지도 명단을 나머지 두 지도에 똑같이 넣습니다.</span>
        </div>
      )}
      {syncOpen && (
        <Sheet
          title="🔗 지도 당번 선생님 동기화"
          onClose={() => setSyncOpen(false)}
          busy={busy}
          footer={
            <React.Fragment>
              <PrimaryButton text={busy ? '맞추는 중...' : `${syncFrom.name} 기준으로 맞추기`} disabled={busy} onClick={() => sync(syncFrom)} />
              <DefaultButton text="닫기" disabled={busy} onClick={() => setSyncOpen(false)} />
            </React.Fragment>
          }
        >
          <p style={{ marginTop: 0 }}>어느 지도의 선생님 명단으로 맞출까요? 고른 지도의 엑셀 &lsquo;선생님&rsquo; 명단(과 그룹·뺀 분 설정)이 나머지 두 지도에 그대로 들어갑니다.</p>
          {DUTY_KINDS.map((k) => (
            <label key={k.key} className={styles.tRow} style={{ cursor: 'pointer', borderLeft: `4px solid ${k.color}`, paddingLeft: 8, marginBottom: 6 }}>
              <input type="radio" name="dutySyncFrom" checked={syncFrom === k} onChange={() => setSyncFrom(k)} />
              <b>
                {k.icon} {k.name}
              </b>
              <span className={styles.muted}>
                {pools[k.key] ? `그룹 ${pools[k.key].groups.length}개 · 뺀 분 ${(pools[k.key].exclude || []).length}명` : '그룹 설정 없음'}
              </span>
            </label>
          ))}
        </Sheet>
      )}
      {!props.hideOpen && (
      <div className={styles.dutyKindChips} style={{ alignItems: 'center' }}>
        <span className={styles.muted}>당번표 엑셀:</span>
        {files === undefined && <span className={styles.muted}>확인하는 중…</span>}
        {files &&
          props.kinds.map((k) =>
            files[k.key] ? (
              <DutyOpenLink key={k.key} kind={k} url={files[k.key]!.webUrl} />
            ) : (
              <span key={k.key} className={styles.muted}>
                {k.icon} {dutyFileOf(k)} {store.failed.some((f) => f.kind === k) ? '읽지 못함' : '없음(지도 당번 화면에서 만들기)'}
              </span>
            )
          )}
      </div>
      )}
      <div className={styles.dutyKindChips} style={{ marginBottom: 8 }}>
        {props.kinds.map((k) => (
          <button
            key={k.key}
            type="button"
            className={`${styles.dutyKindChip} ${k === kind ? styles.dutyKindOn : ''}`}
            style={{ borderLeftColor: k.color, cursor: 'pointer', color: 'inherit', font: 'inherit' }}
            onClick={() =>
              k !== kind &&
              stay(() => {
                setKind(k);
                setSheet(undefined);
              })
            }
          >
            <b>
              {k.icon} {k.name}
            </b>
            <span className={styles.muted}>{pools[k.key] ? `그룹 ${pools[k.key].groups.length}개 · 뺀 분 ${(pools[k.key].exclude || []).length}명` : '아직 정하지 않음'}</span>
          </button>
        ))}
      </div>
      <SourceEditor
        key={`${kind.key}-${ver}`}
        props={props}
        initial={pools[kind.key] || { groups: [], include: [], exclude: [] }}
        saved={pools[kind.key] || { groups: [], include: [], exclude: [] }}
        addedOnly
        intro={
          <React.Fragment>
            <b>{kind.name}</b>에 들어가는 선생님을 정합니다. 그룹을 고르면 그 구성원이 모두 들어가고, 몇 분만 정하려면 그룹 없이 선생님만 더합니다. 오른쪽 명단에서 ✕로 뺄 분을 뺍니다. 저장하면{' '}
            <b>{dutyFileOf(kind)}</b>의 &lsquo;선생님&rsquo; 시트(당번 고르기 목록·횟수)에 반영됩니다. 교사 계정(t000@)만 넣습니다.
          </React.Fragment>
        }
        footer={(src, preview) => (
          <React.Fragment>
            <div className={styles.composeSend} style={{ marginTop: 12 }}>
              <PrimaryButton
                text={busy || st.busy ? '저장 중...' : `저장하고 ${kind.short} 엑셀에 반영`}
                disabled={busy || st.busy || !preview || (!src.groups.length && !dutyPool(preview).length)}
                onClick={() => preview && saveAsked(src, preview)}
              />
              <LastChange settings={data.settings} k={`duty.pool.${kind.key}`} />
            </div>
            {!src.groups.length && (preview ? !dutyPool(preview).length : !(src.include || []).length) && (
              <p className={styles.muted}>그룹을 하나 이상 고르거나 선생님(교사 계정 t000@)을 더해 주세요. 그룹이 없으면 더한 선생님만 들어갑니다.</p>
            )}
            <SaveMsg msg={sheet || st.msg} />
          </React.Fragment>
        )}
      />
    </div>
  );
}

