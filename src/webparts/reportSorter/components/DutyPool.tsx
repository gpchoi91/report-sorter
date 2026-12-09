import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType, PrimaryButton, SearchBox, Spinner } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppConfig, IAppData, IAppSettings, ITeacherSource, saveSettingsAs } from '../services/config';
import { IPoolSyncLog, changeText, dailyPoolSync, dutyPoolNames, readPoolSyncLog } from '../services/dutyPoolSync';
import { Graph, IDirUser } from '../services/graph';
import { shortName } from '../services/classify';
import { ITeacher, loadTeacherList } from '../services/teachers';
import { useSchoolAccounts } from './useSchoolAccounts';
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
  intro: React.ReactNode;
  footer: (src: ITeacherSource, preview: ITeacher[] | undefined) => React.ReactNode;
}): React.ReactElement {
  const { data, graph } = p.props;
  const [src, setSrc] = React.useState<ITeacherSource>(p.initial);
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
        .catch((e) => setCounts((c) => ({ ...c, [g.mail]: `오류: ${(e as Error).message}` })));
    });
  }, [src.groups]);

  const loadPreview = (): void => {
    setPreview(undefined);
    setErr(undefined);
    loadTeacherList(graph, { groups: src.groups, include: src.include || [], exclude: src.exclude || [] }, upn)
      .then((list) => {
        setPreview(list);
        addNames(list.map((t) => ({ name: t.name, mail: t.email })));
      })
      .catch((e) => setErr((e as Error).message));
  };
  React.useEffect(loadPreview, [src]);

  const findGroups = (): void => {
    setGFound(undefined);
    graph
      .searchGroups(gq)
      .then(setGFound)
      .catch((e) => setErr(`그룹을 찾지 못했습니다: ${(e as Error).message}`));
  };
  const findUsers = (): void => {
    setUFound(undefined);
    graph
      .searchUsers(uq)
      .then(setUFound)
      .catch((e) => setErr(`계정을 찾지 못했습니다: ${(e as Error).message}`));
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
          {src.groups.length === 0 && <p className={styles.muted}>그룹 없음 → 학교 계정 전체</p>}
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
/** 하루 한 번 자동 반영: 마지막 확인·최근 바뀐 기록, 지금 확인하기 */
function AutoSyncBox(p: { graph: Graph; data: IAppData; config: IAppConfig; onDone: () => void }): React.ReactElement {
  // 담당자 판정은 처음 화면과 같은 학교 계정 목록으로
  const school = useSchoolAccounts();
  const [log, setLog] = React.useState<IPoolSyncLog | undefined>();
  const [busy, setBusy] = React.useState(false);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const load = (): void => {
    readPoolSyncLog(p.graph, p.data)
      .then(setLog)
      .catch(() => undefined);
  };
  React.useEffect(load, []);
  const unresolvedText = (u?: string[]): string =>
    u && u.length ? ` 같은 이름 선생님 ${u.join(', ')}은(는) 괄호 이름을 몰라 기본 이름으로 넣었습니다. 관리 › 같은 이름 선생님에서 계정을 연결해 주세요.` : '';
  const runNow = async (): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      const r = await dailyPoolSync(p.graph, p.config, p.data, shortName(p.data.me.displayName), true, school);
      if (!r) setMsg({ ok: true, text: '그룹을 정해 둔 지도가 없어 확인할 것이 없습니다.' });
      else if (r.error) setMsg({ ok: false, text: `확인하지 못했습니다: ${r.error}` });
      else if (!r.changes.length) setMsg({ ok: true, text: '세 지도 엑셀 명단이 모두 그룹과 같습니다. 바꾼 것이 없습니다.' + unresolvedText(r.unresolved) });
      else {
        setMsg({ ok: true, text: `반영했습니다: ${r.changes.map(changeText).join(' / ')}${unresolvedText(r.unresolved)}` });
        p.onDone();
      }
      load();
    } finally {
      setBusy(false);
    }
  };
  const recent = log ? log.runs.slice(0, 5) : [];
  return (
    <div className={styles.section} style={{ marginTop: 0 }}>
      <b>🔄 하루 한 번 자동 반영</b>{' '}
      <span className={styles.muted}>
        하루 중 관리자나 지도 당번 담당자가 처음 앱을 열 때, 아래에서 정한 그룹·더한 분·뺀 분으로 명단을 다시 만들어 각 지도 엑셀 &lsquo;선생님&rsquo; 시트와 다를 때만 고쳐 씁니다. 짜 둔 당번표는
        바꾸지 않습니다.
      </span>
      <div className={styles.ccSummary} style={{ marginTop: 6 }}>
        <span>
          마지막 확인: <b>{log ? `${shortStamp(new Date(log.at))} (${log.by})` : '아직 없음'}</b>
        </span>
        <DefaultButton text={busy ? '확인하는 중...' : '지금 확인하기'} disabled={busy} onClick={runNow} />
      </div>
      {recent.length > 0 && (
        <ul style={{ margin: '6px 0 0', paddingLeft: 20 }}>
          {recent.map((r) => (
            <li key={r.at}>
              {shortStamp(new Date(r.at))} 자동 반영({r.by}): {r.error ? `실패 — ${r.error}` : r.changes.map(changeText).join(' / ')}
              {unresolvedText(r.unresolved)}
            </li>
          ))}
        </ul>
      )}
      <SaveMsg msg={msg} />
    </div>
  );
}

export function DutyPoolPanel(props: IBase & { config?: IAppConfig; onSettings: (s: IAppSettings) => void; kinds: IDutyKind[]; onSheet?: () => void; hideOpen?: boolean; syncAll?: boolean }): React.ReactElement {
  const { data, graph } = props;
  const [kind, setKind] = React.useState<IDutyKind>(props.kinds[0] || DUTY_KINDS[0]);
  const [st, setSt] = React.useState<{ busy: boolean; msg?: { ok: boolean; text: string } }>({ busy: false });
  const save = async (next: IAppSettings, key: string, what: string): Promise<void> => {
    setSt({ busy: true });
    try {
      props.onSettings(await saveSettingsAs(graph, data, next, key, shortName(data.me.displayName)));
      setSt({ busy: false });
    } catch (e) {
      setSt({ busy: false, msg: { ok: false, text: `${what}을(를) 저장하지 못했습니다: ${(e as Error).message}` } });
      throw e;
    }
  };
  const [sheet, setSheet] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [busy, setBusy] = React.useState(false);
  const pools = (data.settings.duty && data.settings.duty.pool) || {};
  const store = React.useMemo(() => new DutyStore(graph, data.settingsLoc, data.settings.files && data.settings.files.duty), [graph, data.settingsLoc, data.settings.files && data.settings.files.duty]);
  const [files, setFiles] = React.useState<{ [kind: string]: { webUrl: string } | undefined } | undefined>();
  React.useEffect(() => {
    store
      .load()
      .then((b) => setFiles(b ? b.files : {}))
      .catch(() => setFiles({}));
  }, [store]);
  const [syncOpen, setSyncOpen] = React.useState(false);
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
      const d = data.settings.duty || {};
      const pool = { ...(d.pool || {}) };
      const srcPool = pool[from.key];
      others.forEach((k) => {
        if (srcPool) pool[k.key] = { groups: srcPool.groups.slice(), include: (srcPool.include || []).slice(), exclude: (srcPool.exclude || []).slice() };
        else delete pool[k.key];
      });
      await save({ ...data.settings, duty: { ...d, pool } }, 'duty.pool', '지도 당번 선생님 동기화');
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
      setSheet({ ok: false, text: `동기화하지 못했습니다: ${(e as Error).message}` });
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
      await save({ ...data.settings, duty: { ...d, pool } }, targets.length > 1 ? 'duty.pool' : `duty.pool.${kind.key}`, targets.length > 1 ? '지도 당번 선생님(세 지도)' : `${kind.short} 선생님`);
      await store.load();
      // 같은 이름 선생님은 계정 이름 대신 괄호 이름으로(담임 명단·지금 시트·연결표의 이메일로 찾기)
      const named = dutyPoolNames(dutyPool(list), {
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
      setSheet({ ok: false, text: `엑셀에 넣지 못했습니다: ${(e as Error).message}` });
    } finally {
      setBusy(false);
    }
  };
  return (
    <div>
      {props.config && (
        <AutoSyncBox
          graph={graph}
          data={data}
          config={props.config}
          onDone={() => {
            store.load().catch(() => undefined);
            setVer((v) => v + 1);
            if (props.onSheet) props.onSheet();
          }}
        />
      )}
      {props.syncAll && (
        <div className={styles.ccSummary} style={{ marginTop: 0 }}>
          <DefaultButton
            text="🔗 지도 당번 선생님 동기화"
            disabled={busy || st.busy}
            title="한 지도의 당번 선생님 명단을 나머지 두 지도에 똑같이 넣습니다"
            onClick={() => setSyncOpen(true)}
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
                {k.icon} {dutyFileOf(k)} 없음(지도 당번 화면에서 만들기)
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
            onClick={() => {
              setKind(k);
              setSheet(undefined);
            }}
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
        intro={
          <React.Fragment>
            <b>{kind.name}</b>에 들어가는 선생님을 정합니다. 그룹을 고르면 그 구성원이 모두 들어가고, 오른쪽 명단에서 ✕로 뺄 분을 뺍니다. 저장하면{' '}
            <b>{dutyFileOf(kind)}</b>의 &lsquo;선생님&rsquo; 시트(당번 고르기 목록·횟수)에 반영됩니다. 교사 계정(t000@)만 넣습니다.
          </React.Fragment>
        }
        footer={(src, preview) => (
          <React.Fragment>
            <div className={styles.composeSend} style={{ marginTop: 12 }}>
              <PrimaryButton
                text={busy || st.busy ? '저장 중...' : `저장하고 ${kind.short} 엑셀에 반영`}
                disabled={busy || st.busy || !preview || (!src.groups.length && !(src.include || []).length)}
                onClick={() => preview && apply(src, preview)}
              />
              <LastChange settings={data.settings} k={`duty.pool.${kind.key}`} />
            </div>
            {!src.groups.length && !(src.include || []).length && <p className={styles.muted}>그룹을 하나 이상 고르거나 선생님을 더해 주세요(학교 계정 전체가 들어가지 않도록).</p>}
            <SaveMsg msg={sheet || st.msg} />
          </React.Fragment>
        )}
      />
    </div>
  );
}

