import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppConfig, IAppData, IAppSettings, IPerson, SETTINGS_FILE, saveSettingsAs } from '../services/config';
import { readJson } from '../services/store';
import { Graph, friendlyError } from '../services/graph';
import { shortName } from '../services/classify';
import { loadSchedule } from '../services/scheduleSource';
import { DutyStore, rosterNames } from '../services/duty';
import { HOMONYM_GUIDE, IHomonymEdit, IHomonymLink, applyHomonymEdits, appTeacherNames, homonymBases, homonymGroups, homonymLinks, nameBase, nameKey, nameParen } from '../services/names';
import { PersonPicker } from './PersonPicker';
import { useConfirm } from './Confirm';
import { audit } from '../services/audit';

interface IProps {
  graph: Graph;
  data: IAppData;
  config: IAppConfig;
  onSettings: (s: IAppSettings) => void;
}

/** 시간표·명단·당번표에서 찾은 이름(읽지 못한 곳은 이유) */
interface IFound {
  names: string[];
  failed: string[];
  /** 당번 '선생님' 시트의 이름+이메일(괄호 이름이면 그 계정으로 확인됨) */
  people: { name: string; email?: string }[];
}

/**
 * 관리 › 같은 이름 선생님: 시간표·담임 명단·당번 명단에서 괄호(과목)만 다른 같은 이름을 자동으로 묶어 보이고,
 * 괄호 이름마다 계정(이메일)을 연결한다. 담임 명단에 이메일이 있는 분은 그대로 확인됨으로 보인다.
 */
export function HomonymsTab(props: IProps): React.ReactElement {
  const { graph, data, config } = props;
  const [found, setFound] = React.useState<IFound | undefined>();
  const [pick, setPick] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState(false);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [ask, confirmEl] = useConfirm();

  React.useEffect(() => {
    let live = true;
    const failed: string[] = [];
    const names = appTeacherNames(data);
    const people: { name: string; email?: string }[] = [];
    if (data.timetableError) failed.push('수업 편성(명단 엑셀)');
    Promise.all([
      loadSchedule(graph, config, data)
        .then((s) => (s.teacher ? s.teacher.rows.map((r) => r.name) : []))
        .catch(() => {
          failed.push('교사 시간표');
          return [] as string[];
        }),
      new DutyStore(graph, data.settingsLoc, data.settings.files && data.settings.files.duty)
        .load()
        .then((b) => {
          if (!b) return [] as string[];
          const out = rosterNames(b.days).concat(b.teachers.map((t) => t.name));
          b.teachers.forEach((t) => people.push({ name: t.name, email: t.email }));
          for (const k of Object.keys(b.kindTeachers)) (b.kindTeachers[k] || []).forEach((t) => out.push(t.name));
          return out;
        })
        .catch(() => {
          failed.push('지도 당번표');
          return [] as string[];
        })
    ])
      .then(([a, b]) => live && setFound({ names: names.concat(a, b), failed, people }))
      .catch(() => live && setFound({ names, failed, people }));
    return () => {
      live = false;
    };
  }, [graph, config, data]);

  const links = homonymLinks(data.settings);
  const byKey = (n: string): IHomonymLink | undefined => links.find((l) => nameKey(l.name) === nameKey(n));
  const hrOf = (n: string): { email: string; cls: string; what: string } | undefined => {
    const h = data.homerooms.find((x) => !!x.teacherEmail && nameKey(x.teacherName) === nameKey(n));
    if (h) return { email: h.teacherEmail!.trim().toLowerCase(), cls: `${h.grade}학년 ${h.cls}반 담임`, what: '담임 명단' };
    const t = ((found && found.people) || []).find((x) => !!(x.email || '').trim() && !!nameParen(x.name) && nameKey(x.name) === nameKey(n));
    return t ? { email: t.email!.trim().toLowerCase(), cls: '당번 선생님 명단', what: '당번 명단' } : undefined;
  };

  /** 연결된 계정 이름(연결할 때 고른 이름 → 담임 명단 → 없으면 '계정') */
  const accountOf = (l: IHomonymLink): string => {
    if (l.account) return l.account;
    const h = data.homerooms.find((x) => (x.teacherEmail || '').trim().toLowerCase() === l.email.toLowerCase());
    return h ? h.teacherName : '계정';
  };
  /** 같은 계정에 연결된 다른 괄호 이름(한 분을 다르게 적은 경우) */
  const sameAs = (n: string, l: IHomonymLink): string[] => links.filter((x) => x.email.toLowerCase() === l.email.toLowerCase() && nameKey(x.name) !== nameKey(n)).map((x) => x.name);

  const save = async (edits: IHomonymEdit[], what: string): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      const s = data.settings;
      // 저장 직전에 최신 설정을 다시 읽어 내가 더하거나 뺀 연결만 반영한다(다른 관리자가 그사이 더한 연결을 지우지 않게)
      const latest = await readJson<IAppSettings>(graph, data.settingsLoc, SETTINGS_FILE);
      const next = applyHomonymEdits(latest && Array.isArray(latest.homonyms) ? latest.homonyms : [], edits);
      const saved = await saveSettingsAs(graph, data, { ...s, homonyms: next.length ? next : undefined }, 'homonyms', shortName(data.me.displayName));
      props.onSettings(saved);
      audit('admin', '같은 이름 선생님 연결', 1, what);
      setMsg({ ok: true, text: `${what} 저장했습니다.` });
    } catch (e) {
      setMsg({ ok: false, text: `저장하지 못했습니다. ${friendlyError(e)}` });
    } finally {
      setBusy(false);
    }
  };

  const link = async (name: string, p: IPerson): Promise<void> => {
    const email = (p.email || '').trim().toLowerCase();
    if (!email) throw new Error('이메일이 있는 선생님을 골라 주세요.');
    const others = links.filter((l) => l.email.toLowerCase() === email && nameKey(l.name) !== nameKey(name)).map((l) => l.name);
    const hr = data.homerooms.find((h) => (h.teacherEmail || '').trim().toLowerCase() === email && nameKey(h.teacherName) !== nameKey(name) && nameBase(h.teacherName) === nameBase(name));
    if (hr) others.push(hr.teacherName);
    // 한 분을 파일마다 다른 괄호로 적은 경우('(국)'·'(국어)'): 한 계정에 여러 괄호 이름을 연결하면 같은 분으로 본다
    if (
      others.length &&
      !(await ask(
        `${nameKey(name)}도 ${p.name}(${email}) 계정에 연결합니다.\n• 이 계정은 이미 ${others.join(', ')}에 연결되어 있습니다.\n• 한 분을 파일마다 다르게 적은 것이면 연결해 주세요. 같은 분으로 봅니다.\n• 다른 분이면 닫고 맞는 계정을 골라 주세요.`,
        '연결'
      ))
    )
      return;
    setPick(undefined);
    await save([{ name, email, account: p.name }], `${nameKey(name)} → ${p.name}(${email}) 연결을`);
  };

  const unlink = async (l: IHomonymLink): Promise<void> => {
    if (!(await ask(`${l.name} 선생님 계정 연결을 풀까요?\n• 담임 명단에 이메일이 없으면 이 선생님은 누구인지 모르는 이름이 됩니다. 기본 이름만 적힌 칸은 같은 이름 선생님 모두에게 보이고 알림도 함께 갑니다. 권한이 필요한 일(담당자·담임 반 등)은 할 수 없습니다.`, '연결 풀기'))) return;
    await save([{ name: l.name }], `${l.name} 연결 풀기를`);
  };

  if (!found) return <Spinner size={SpinnerSize.medium} label="시간표·명단·당번표에서 이름을 모으는 중..." />;

  const groups = homonymGroups(found.names);
  const hom = homonymBases(found.names);
  // 괄호 없이 기본 이름만 적힌 곳(같은 이름 묶음인데)
  const bare = hom.filter((b) => found.names.some((n) => !nameParen(n) && nameBase(n) === b));
  // 명단에 없는 괄호 이름에 걸린 연결(이름이 바뀌었거나 전출)
  const stale = links.filter((l) => !groups.some((g) => g.names.some((n) => nameKey(n) === nameKey(l.name))));
  const cur = pick;

  return (
    <div>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        {HOMONYM_GUIDE} 시간표·담임 명단·당번표에서 괄호만 다른 같은 이름을 찾아 아래에 묶어 보입니다. 괄호 이름마다 계정을 연결하면 그 선생님 화면의 내 수업·내 당번과 채팅·알림이 맞는 분께 갑니다.
        담임 명단에 이메일이 있는 분은 따로 연결하지 않아도 됩니다.
      </p>
      {found.failed.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          {found.failed.join(', ')}을(를) 읽지 못해 그곳의 이름은 빠졌습니다. 잠시 뒤 다시 열어 주세요.
        </MessageBar>
      )}
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline onDismiss={() => setMsg(undefined)}>
          {msg.text}
        </MessageBar>
      )}
      {bare.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          괄호 없이 기본 이름만 적힌 곳이 있습니다: {bare.join(', ')}. 같은 이름 선생님이 있어 괄호로 과목을 적어 주세요(그 칸은 두 분 모두에게 보이고 알림도 함께 갑니다).
        </MessageBar>
      )}
      {!groups.length && <p>시간표·명단에 괄호만 다른 같은 이름 선생님이 없습니다. 따로 할 일이 없습니다.</p>}
      <div style={{ display: 'flex', flexDirection: 'column', gap: 12, marginTop: 8 }}>
        {groups.map((g) => (
          <section key={g.base} style={{ border: '1px solid var(--rs-border)', borderRadius: 10, padding: '10px 12px' }} aria-label={`${g.base} 선생님 묶음`}>
            <div style={{ fontWeight: 700, marginBottom: 6 }}>
              {g.base} <span className={styles.muted} style={{ fontWeight: 400 }}>· {g.names.length}분</span>
            </div>
            {g.names.map((n) => {
              const hr = hrOf(n);
              const l = byKey(n);
              return (
                <div key={n} style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', gap: '4px 10px', padding: '6px 0', borderTop: '1px dashed var(--rs-border)' }}>
                  <b style={{ minWidth: 110, overflowWrap: 'anywhere' }}>{n}</b>
                  <span style={{ flex: '1 1 180px', overflowWrap: 'anywhere' }}>
                    {hr ? (
                      <>
                        ✅ {hr.what}으로 확인됨 <span className={styles.muted}>({hr.cls} · {hr.email})</span>
                      </>
                    ) : l ? (
                      <>
                        🔗 {accountOf(l)} <span className={styles.muted}>· {l.email}</span>
                        {sameAs(n, l).length > 0 && <span className={styles.muted}> · 같은 분: {sameAs(n, l).join(', ')}</span>}
                      </>
                    ) : (
                      <span className={styles.muted}>연결 안 됨 · 연결하지 않으면 두 분 모두에게 보이고 알림도 함께 갑니다. 권한이 필요한 일은 할 수 없습니다</span>
                    )}
                  </span>
                  {!hr && (
                    <span style={{ display: 'flex', gap: 6 }}>
                      <DefaultButton text={l ? '바꾸기' : '계정 연결'} disabled={busy} onClick={() => setPick(n)} />
                      {l && <DefaultButton text="연결 풀기" disabled={busy} onClick={() => unlink(l)} />}
                    </span>
                  )}
                </div>
              );
            })}
          </section>
        ))}
      </div>
      {stale.length > 0 && (
        <div style={{ marginTop: 14 }}>
          <div style={{ fontWeight: 700 }}>명단에 없는 연결</div>
          <p className={styles.muted} style={{ margin: '2px 0 6px' }}>
            지금 시간표·명단에서 찾지 못한 이름의 연결입니다. 이 연결은 같은 이름 묶음을 만들지 않고 이름 → 계정 찾기에만 쓰입니다. 이름이 바뀌었거나 전출이면 풀어 주세요.
          </p>
          {stale.map((l) => (
            <div key={l.name} style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', gap: '4px 10px', padding: '4px 0' }}>
              <b style={{ overflowWrap: 'anywhere' }}>{l.name}</b>
              <span className={styles.muted} style={{ overflowWrap: 'anywhere' }}>
                {accountOf(l)} · {l.email}
              </span>
              <DefaultButton text="연결 풀기" disabled={busy} onClick={() => unlink(l)} />
            </div>
          ))}
        </div>
      )}
      {cur && (
        <PersonPicker
          graph={graph}
          data={data}
          config={config}
          title={`${cur} 선생님 계정 연결`}
          subText={`${cur} 선생님의 학교 계정을 이름으로 찾아 골라 주세요. 한 분만 고를 수 있어 새로 고르면 바뀝니다. 이메일로 계정을 확인해 주세요.`}
          initial={byKey(cur) ? [{ name: accountOf(byKey(cur)!), email: byKey(cur)!.email }] : []}
          minCount={1}
          single
          showEmail
          onSave={async (list: IPerson[]) => {
            if (list.length !== 1) throw new Error('한 분만 넣어 주세요.');
            await link(cur, list[0]);
          }}
          onDismiss={() => setPick(undefined)}
        />
      )}
      {confirmEl}
    </div>
  );
}
