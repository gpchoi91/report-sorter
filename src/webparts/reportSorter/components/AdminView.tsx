import * as React from 'react';
import {
  DefaultButton,
  Dropdown,
  Link,
  MessageBar,
  MessageBarType,
  Pivot,
  PivotItem,
  PrimaryButton,
  SearchBox,
  Spinner,
  TextField
} from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import {
  DEFAULT_CONFIG,
  FILE_LABEL,
  FileKind,
  IAppConfig,
  IAppData,
  IAppSettings,
  IFeatureState,
  IPerson,
  ITeacherSource,
  adminList,
  classChangeManagers,
  configuredFileUrl,
  enrollManagers,
  featureState,
  fileLink,
  openConfiguredFile,
  saveSettingsAs
} from '../services/config';
import { Graph, IDirUser } from '../services/graph';
import { shortName } from '../services/classify';
import { loadWorkbook, sheetToRows } from '../services/excelSplit';
import { parseHomerooms, parseStudents } from '../services/roster';
import { parseSchedule } from '../services/schedule';
import { EnrollmentStore } from '../services/enrollment';
import { ITeacher, loadTeacherList, teacherSource } from '../services/teachers';
import { IAuditEntry, audit, monthKey, readAuditMonth } from '../services/audit';
import { userFileName } from '../services/store';
import { REQUIRED_SCOPES, APP_VERSION } from '../services/version';
import { CHANNEL_SCOPES } from '../services/enrollment';
import { REMIND_LIST } from '../services/classChange';
import { ManagerPicker } from './ManagerPicker';
import { DUTY_KINDS, dutyManagers } from '../services/duty';
import { ChannelPicker } from './EnrollmentView';
import { AdminAutomation, AdminFilesHelp } from './AdminGuide';
import { useConfirm } from './Confirm';
import { isoDate, shortStamp } from '../services/dates';

export interface IFeatureInfo {
  key: string;
  icon: string;
  title: string;
  /** 담당자가 있는 기능이면 '관리자·담당자' 선택지를 보여 준다 */
  managed?: boolean;
}

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  appName: string;
  appLink?: string;
  /** 지금 처음 화면 순서대로 */
  features: IFeatureInfo[];
  /** 기본 순서(되돌리기용) */
  defaultOrder?: string[];
  /** '관리자만' 기능 열기 */
  onOpen?: (key: string) => void;
  onSettings: (s: IAppSettings) => void;
}

type Tab = 'people' | 'features' | 'teachers' | 'files' | 'auto' | 'log' | 'home' | 'check';

const FEATURE_NAME: { [k: string]: string } = {
  chat: '채팅 보내기',
  classChange: '수업 변경 안내',
  upload: '보고서 올리기',
  homeroom: '보고서 확인하기',
  lookup: '수업·분반 조회',
  schedule: '시간표 확인',
  enrollment: '학적변동',
  duty: '지도 당번',
  circular: '회람 확인',
  rooms: '특별실 예약',
  survey: '설문 결과 모으기',
  admin: '관리'
};

function when(iso?: string): string {
  if (!iso) return '';
  const d = new Date(iso);
  return shortStamp(d);
}

export function AdminView(props: IProps): React.ReactElement {
  const [tab, setTab] = React.useState<Tab>('people');
  return (
    <div>
      <h2 className={styles.sectionTitle}>⚙️ 관리</h2>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        관리자에게만 보이는 화면입니다. 여기서 바꾼 설정은 앱 설정 폴더의 &apos;편의 기능 설정.json&apos;에 저장되어 모든 선생님께 바로 적용됩니다.
      </p>
      <Pivot selectedKey={tab} onLinkClick={(i) => i && setTab(i.props.itemKey as Tab)} overflowBehavior="menu">
        <PivotItem headerText="담당자·권한" itemKey="people" itemIcon="People" />
        <PivotItem headerText="기능 켜기·끄기" itemKey="features" itemIcon="Switch" />
        <PivotItem headerText="선생님 명단" itemKey="teachers" itemIcon="Group" />
        <PivotItem headerText="파일·연결" itemKey="files" itemIcon="Link" />
        <PivotItem headerText="알림·자동화" itemKey="auto" itemIcon="Ringer" />
        <PivotItem headerText="사용 기록" itemKey="log" itemIcon="History" />
        <PivotItem headerText="처음 화면 공지" itemKey="home" itemIcon="Megaphone" />
        <PivotItem headerText="점검·정보" itemKey="check" itemIcon="Health" />
      </Pivot>
      <div className={styles.lookupBody}>
        {tab === 'people' && <PeopleTab {...props} />}
        {tab === 'features' && <FeaturesTab {...props} />}
        {tab === 'teachers' && <TeachersTab {...props} />}
        {tab === 'files' && <FilesTab {...props} />}
        {tab === 'auto' && <AutoTab {...props} />}
        {tab === 'log' && <LogTab {...props} />}
        {tab === 'home' && <HomeTab {...props} />}
        {tab === 'check' && <CheckTab {...props} />}
      </div>
    </div>
  );
}

function useSaver(props: IProps): [(next: IAppSettings, key: string, what: string) => Promise<void>, { busy: boolean; msg?: { ok: boolean; text: string } }] {
  const [state, setState] = React.useState<{ busy: boolean; msg?: { ok: boolean; text: string } }>({ busy: false });
  const save = async (next: IAppSettings, key: string, what: string): Promise<void> => {
    setState({ busy: true });
    try {
      const saved = await saveSettingsAs(props.graph, props.data, next, key, shortName(props.data.me.displayName));
      props.onSettings(saved);
      audit('admin', `${what} 바꿈`);
      setState({ busy: false, msg: { ok: true, text: `${what}을(를) 저장했습니다. 선생님들이 앱을 새로 열면 적용됩니다.` } });
    } catch (e) {
      setState({ busy: false, msg: { ok: false, text: `저장하지 못했습니다: ${(e as Error).message}` } });
    }
  };
  return [save, state];
}

function SaveMsg(p: { msg?: { ok: boolean; text: string } }): React.ReactElement | null {
  if (!p.msg) return null;
  return (
    <MessageBar messageBarType={p.msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 } }}>
      {p.msg.text}
    </MessageBar>
  );
}

function LastChange(p: { settings: IAppSettings; k: string }): React.ReactElement | null {
  const c = p.settings.changes && p.settings.changes[p.k];
  if (!c) return null;
  return (
    <span className={styles.muted} style={{ fontSize: 12 }}>
      최근 변경: {c.by} · {when(c.at)}
    </span>
  );
}

// ---------------------------------------------------------------- 담당자·권한

function PeopleTab(props: IProps): React.ReactElement {
  const { data, config } = props;
  const [edit, setEdit] = React.useState<string | undefined>();
  const [note, setNote] = React.useState<string | undefined>();
  const rows: { key: string; role: string; desc: string; list: IPerson[]; apply: (s: IAppSettings, l: IPerson[]) => IAppSettings }[] = [
    {
      key: 'admins',
      role: '관리자',
      desc: '이 관리 화면을 쓰고, 📮 오류·개선 요청을 받습니다. 모든 기능을 언제나 쓸 수 있습니다.',
      list: adminList(config, data.settings),
      apply: (s, l) => ({ ...s, admins: l })
    },
    {
      key: 'classChangeManagers',
      role: '수업 변경 안내 담당자',
      desc: '수업 변경 안내 타일이 보이는 선생님입니다. 담당자도 기능 화면에서 스스로 인수인계할 수 있습니다.',
      list: classChangeManagers(config, data.settings),
      apply: (s, l) => ({ ...s, classChangeManagers: l })
    },
    {
      key: 'enrollment.managers',
      role: '학적변동 입력 담당자',
      desc: '학적변동 입력 탭이 보이고 엑셀에 기록·채널 알림을 할 수 있는 선생님입니다.',
      list: enrollManagers(data.settings),
      apply: (s, l) => ({ ...s, enrollment: { ...(s.enrollment || {}), managers: l } })
    },
    ...DUTY_KINDS.map((k) => ({
      key: `duty.managers.${k.key}`,
      role: `${k.name} 담당자`,
      desc: `지도 당번에서 ${k.name} 당번을 정하고, 변경 요청을 수락·거절하고, 당번 안내를 보냅니다.`,
      list: dutyManagers(data.settings, k.key),
      apply: (s: IAppSettings, l: IPerson[]): IAppSettings => ({
        ...s,
        duty: { ...(s.duty || {}), managers: { ...((s.duty && s.duty.managers) || {}), [k.key]: l } }
      })
    }))
  ];
  const cur = rows.find((r) => r.key === edit);
  return (
    <div>
      {note && (
        <MessageBar messageBarType={MessageBarType.info} onDismiss={() => setNote(undefined)}>
          {note}
        </MessageBar>
      )}
      <div className={styles.tableWrap}>
        <table className={styles.table}>
          <thead>
            <tr>
              <th>역할</th>
              <th>지금 맡은 선생님</th>
              <th />
            </tr>
          </thead>
          <tbody>
            {rows.map((r) => (
              <tr key={r.key}>
                <td style={{ minWidth: 180 }}>
                  <b>{r.role}</b>
                  <div className={styles.muted} style={{ fontSize: 12 }}>
                    {r.desc}
                  </div>
                </td>
                <td>
                  <div className={styles.ccSummary} style={{ margin: 0 }}>
                    {r.list.length ? (
                      r.list.map((p) => (
                        <span key={p.email || p.name} className={styles.roleTag}>
                          {p.name}
                        </span>
                      ))
                    ) : (
                      <span className={styles.muted}>없음(관리자만)</span>
                    )}
                  </div>
                  <LastChange settings={data.settings} k={r.key} />
                </td>
                <td>
                  <DefaultButton text="바꾸기" onClick={() => setEdit(r.key)} />
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      {cur && (
        <ManagerPicker
          graph={props.graph}
          data={data}
          config={config}
          appName={props.appName}
          appLink={props.appLink}
          settingsKey={cur.key}
          role={cur.role}
          current={cur.list}
          apply={cur.apply}
          onSettings={props.onSettings}
          onNotified={(r) => setNote(`새로 들어온 ${r.sent}명에게 채팅으로 알렸습니다.${r.failed.length ? ` (못 보냄: ${r.failed.join(', ')})` : ''}`)}
          onDismiss={() => setEdit(undefined)}
        />
      )}
    </div>
  );
}

// ---------------------------------------------------------------- 기능 켜기·끄기

type Choice = 'all' | 'managers' | 'paused' | 'hidden';
const CHOICES: { key: Choice; text: string; tip: string }[] = [
  { key: 'all', text: '모두 사용', tip: '모든 선생님이 씁니다' },
  { key: 'managers', text: '관리자·담당자', tip: '관리자와 이 기능 담당자에게만 보이고, 다른 선생님께는 보이지 않습니다' },
  { key: 'paused', text: '점검 중', tip: '관리자만 쓰고, 선생님께는 회색 점검 중 타일로 보입니다' },
  { key: 'hidden', text: '숨김', tip: '관리자만 쓰고, 선생님께는 타일이 보이지 않습니다' }
];
const choiceOf = (v: IFeatureState): Choice => (v.mode === 'all' ? 'all' : v.mode === 'managers' ? 'managers' : v.hide ? 'hidden' : 'paused');
const fromChoice = (v: IFeatureState, c: Choice): IFeatureState =>
  c === 'all' || c === 'managers' ? { mode: c, note: v.note } : { mode: 'admin', note: v.note, hide: c === 'hidden' };

function FeaturesTab(props: IProps): React.ReactElement {
  const { data } = props;
  const [draft, setDraft] = React.useState<{ [k: string]: IFeatureState }>(() => {
    const d: { [k: string]: IFeatureState } = {};
    props.features.forEach((f) => (d[f.key] = fromChoice(featureState(data.settings, f.key), choiceOf(featureState(data.settings, f.key)))));
    return d;
  });
  const [save, st] = useSaver(props);
  const [order, setOrder] = React.useState<string[]>(() => props.features.map((f) => f.key));
  const byKey = (k: string): IFeatureInfo => props.features.find((f) => f.key === k)!;
  const rows = order.filter((k) => props.features.some((f) => f.key === k)).map(byKey);
  const orderDirty = rows.map((f) => f.key).join() !== props.features.map((f) => f.key).join();
  const move = (i: number, d: number): void => {
    const j = i + d;
    if (j < 0 || j >= order.length) return;
    const next = order.slice();
    [next[i], next[j]] = [next[j], next[i]];
    setOrder(next);
  };
  const dirty =
    orderDirty ||
    props.features.some((f) => {
      const a = featureState(data.settings, f.key);
      const b = draft[f.key];
      return a.mode !== b.mode || choiceOf(a) !== choiceOf(b) || (a.note || '') !== (b.note || '');
    });
  return (
    <div>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        <b>관리자·담당자</b>(수업 변경 안내·지도 당번처럼 담당자가 있는 기능)는 관리자와 담당자에게만 타일이 보입니다. <b>점검 중</b>·<b>숨김</b>은 관리자만 쓸 수 있고, 선생님들께는 &apos;점검 중&apos; 회색 타일로 보이거나(점검 중) 아예 보이지 않습니다(숨김). 새 기능을 먼저 시험하거나
        잠시 멈출 때 씁니다. 관리자는 회색 타일의 <b>관리자로 열기</b>나 아래 <b>열기 →</b>로 들어갑니다. 적은 안내 문구는 회색 타일에 나옵니다.
      </p>
      <p className={styles.muted}>
        <b>▲ ▼</b>로 처음 화면 타일 순서를 바꿉니다(위에 있을수록 앞). 모든 선생님 화면에 같은 순서로 보이고, ⚙️ 관리 타일은 늘 맨 끝입니다.
        {props.defaultOrder && (
          <Link style={{ marginLeft: 8 }} onClick={() => setOrder(props.defaultOrder!.filter((k) => props.features.some((f) => f.key === k)))}>
            기본 순서로
          </Link>
        )}
      </p>
      <div className={styles.tableWrap}>
        <table className={styles.table}>
          <thead>
            <tr>
              <th>순서</th>
              <th>기능</th>
              <th>상태</th>
              <th>점검 중 안내 문구(선택)</th>
            </tr>
          </thead>
          <tbody>
            {rows.map((f, i) => {
              const v = draft[f.key];
              return (
                <tr key={f.key}>
                  <td style={{ whiteSpace: 'nowrap' }}>
                    <span className={styles.muted} style={{ display: 'inline-block', width: 18 }}>
                      {i + 1}
                    </span>
                    <button type="button" className={styles.orderBtn} title="앞으로" aria-label={`${f.title} 앞으로`} disabled={i === 0} onClick={() => move(i, -1)}>
                      ▲
                    </button>
                    <button
                      type="button"
                      className={styles.orderBtn}
                      title="뒤로"
                      aria-label={`${f.title} 뒤로`}
                      disabled={i === rows.length - 1}
                      onClick={() => move(i, 1)}
                    >
                      ▼
                    </button>
                  </td>
                  <td style={{ whiteSpace: 'nowrap' }}>
                    {f.icon} <b>{f.title}</b>
                    {props.onOpen && featureState(data.settings, f.key).mode === 'admin' && (
                      <Link style={{ marginLeft: 8 }} onClick={() => props.onOpen && props.onOpen(f.key)}>
                        열기 →
                      </Link>
                    )}
                    <div>
                      <LastChange settings={data.settings} k={`features.${f.key}`} />
                    </div>
                  </td>
                  <td>
                    <div className={styles.segment}>
                      {CHOICES.filter((c) => c.key !== 'managers' || f.managed).map((c) => (
                        <button
                          key={c.key}
                          type="button"
                          title={c.tip}
                          className={choiceOf(v) === c.key ? styles.segOn : ''}
                          onClick={() => setDraft({ ...draft, [f.key]: fromChoice(v, c.key) })}
                        >
                          {c.text}
                        </button>
                      ))}
                    </div>
                  </td>
                  <td style={{ minWidth: 220 }}>
                    <TextField
                      value={v.note || ''}
                      placeholder="예: 12월 10일까지 점검합니다"
                      disabled={choiceOf(v) !== 'paused'}
                      onChange={(_, t) => setDraft({ ...draft, [f.key]: { ...v, note: t || '' } })}
                    />
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
      <div className={styles.composeSend} style={{ marginTop: 12 }}>
        <PrimaryButton
          text={st.busy ? '저장 중...' : '저장'}
          disabled={!dirty || st.busy}
          onClick={() => {
            const features: { [k: string]: IFeatureState } = {};
            props.features.forEach((f) => {
              const v = draft[f.key];
              // 기본값이 기능마다 달라(수업 변경 = 관리자·담당자) 모두 적어 둔다
              features[f.key] = { mode: v.mode, ...(v.note ? { note: v.note } : {}), ...(v.mode === 'admin' && v.hide ? { hide: true } : {}) };
            });
            const changed = props.features
              .filter((f) => {
                const a = featureState(data.settings, f.key);
                return choiceOf(a) !== choiceOf(draft[f.key]);
              })
              .map((f) => `features.${f.key}`);
            const featureOrder = rows.map((f) => f.key);
            save({ ...data.settings, features, featureOrder }, changed[0] || (orderDirty ? 'featureOrder' : 'features'), orderDirty && !changed.length ? '기능 순서' : '기능 켜기·끄기').catch(() => undefined);
          }}
        />
      </div>
      <SaveMsg msg={st.msg} />
    </div>
  );
}

// ---------------------------------------------------------------- 선생님 명단

function TeachersTab(props: IProps): React.ReactElement {
  const { data, graph, config } = props;
  const [src, setSrc] = React.useState<ITeacherSource>(() => {
    const s = teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail);
    return { groups: s.groups.slice(), include: s.include.slice(), exclude: s.exclude.slice() };
  });
  const [counts, setCounts] = React.useState<{ [mail: string]: number | string }>({});
  const [gq, setGq] = React.useState('');
  const [gFound, setGFound] = React.useState<{ id: string; displayName: string; mail?: string }[] | undefined>();
  const [uq, setUq] = React.useState('');
  const [uFound, setUFound] = React.useState<IDirUser[] | undefined>();
  const [preview, setPreview] = React.useState<ITeacher[] | undefined>();
  const [pq, setPq] = React.useState('');
  const [err, setErr] = React.useState<string | undefined>();
  const [save, st] = useSaver(props);
  const upn = data.me.userPrincipalName || data.me.mail || '';

  React.useEffect(() => {
    src.groups.forEach((g) => {
      if (counts[g.mail] !== undefined) return;
      graph
        .listGroupUsers(g.mail)
        .then((u) => setCounts((c) => ({ ...c, [g.mail]: u.length })))
        .catch((e) => setCounts((c) => ({ ...c, [g.mail]: `오류: ${(e as Error).message}` })));
    });
  }, [src.groups]);

  const loadPreview = (): void => {
    setPreview(undefined);
    setErr(undefined);
    loadTeacherList(graph, { groups: src.groups, include: src.include || [], exclude: src.exclude || [] }, upn)
      .then(setPreview)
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
  const shownPreview = preview ? preview.filter((t) => !pq.trim() || t.name.indexOf(pq.trim()) >= 0 || t.email.indexOf(pq.trim()) >= 0) : [];

  return (
    <div>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        &apos;선생님께 채팅 보내기&apos;와 담당자 고르기에 나오는 선생님 명단입니다. 그룹 구성원을 합치고(같은 사람은 한 번), 아래에서 더하거나 뺄 수
        있습니다. 그룹이 하나도 없으면 학교 계정 전체(학생 계정 제외)를 씁니다.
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
                {m}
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
          <div className={styles.composeSend} style={{ marginTop: 12 }}>
            <PrimaryButton
              text={st.busy ? '저장 중...' : '이 명단으로 저장'}
              disabled={st.busy}
              onClick={() => save({ ...data.settings, teacherSource: src }, 'teacherSource', '선생님 명단').catch(() => undefined)}
            />
            <LastChange settings={data.settings} k="teacherSource" />
          </div>
          <SaveMsg msg={st.msg} />
        </div>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------- 파일·연결

function FilesTab(props: IProps): React.ReactElement {
  const { data, graph, config } = props;
  const kinds: FileKind[] = ['roster', 'schedule', 'enroll'];
  const [urls, setUrls] = React.useState<{ [k: string]: string | undefined }>({});
  const [draft, setDraft] = React.useState<{ [k: string]: string }>({});
  const [check, setCheck] = React.useState<{ [k: string]: { busy?: boolean; ok?: boolean; text?: string } }>({});
  const [save, st] = useSaver(props);

  React.useEffect(() => {
    kinds.forEach((k) =>
      configuredFileUrl(graph, config, data, k)
        .then((u) => setUrls((x) => ({ ...x, [k]: u })))
        .catch(() => undefined)
    );
  }, [data.settings.files]);

  const runCheck = async (k: FileKind): Promise<void> => {
    const link = draft[k] !== undefined && draft[k].trim() ? draft[k].trim() : undefined;
    setCheck((c) => ({ ...c, [k]: { busy: true } }));
    try {
      let text = '';
      if (k === 'enroll') {
        const b = await new EnrollmentStore(graph, link || fileLink(config, data.settings, 'enroll') || '').load();
        text = `정상: '${b.sheet}' 시트, ${b.rows.length}줄, 집계 표 ${b.tables.length}개`;
      } else {
        const f = await openConfiguredFile(graph, config, data, k, link);
        const wb = await loadWorkbook('x.xlsx', f.buf);
        if (k === 'roster') {
          const hr = wb.getWorksheet(config.homeroomSheet);
          const stu = wb.getWorksheet(config.studentSheet);
          if (!hr || !stu) throw new Error(`'${config.homeroomSheet}' 또는 '${config.studentSheet}' 시트가 없습니다.`);
          text = `정상: 담임 ${parseHomerooms(sheetToRows(hr)).length}명, 학생 ${parseStudents(sheetToRows(stu)).length}명`;
        } else {
          const s = parseSchedule(wb.worksheets.map((w) => ({ name: w.name, rows: sheetToRows(w) })));
          if (!s.teacher && !s.cls) throw new Error('교사·학급 시간표 표를 찾지 못했습니다.');
          text = `정상: 교사 ${s.teacher ? s.teacher.rows.length : 0}명, 학급 ${s.cls ? s.cls.rows.length : 0}개`;
        }
      }
      setCheck((c) => ({ ...c, [k]: { ok: true, text } }));
    } catch (e) {
      setCheck((c) => ({ ...c, [k]: { ok: false, text: `읽지 못했습니다: ${(e as Error).message}` } }));
    }
  };

  const setLink = (k: FileKind, v: string | undefined): void => {
    const files = { ...(data.settings.files || {}) };
    if (v) files[k] = v;
    else delete files[k];
    save({ ...data.settings, files }, `files.${k}`, FILE_LABEL[k])
      .then(() => setDraft((d) => ({ ...d, [k]: '' })))
      .catch(() => undefined);
  };

  return (
    <div>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        새 학년도에 파일을 새로 만들었으면, SharePoint에서 파일의 <b>링크 복사</b>(조직 내 사용자)로 얻은 주소를 붙여 넣고 <b>연결 확인</b> 뒤 저장하세요.
      </p>
      <div className={styles.tableWrap}>
        <table className={styles.table}>
          <thead>
            <tr>
              <th>파일</th>
              <th>지금 쓰는 파일</th>
              <th>새 공유 링크</th>
            </tr>
          </thead>
          <tbody>
            {kinds.map((k) => {
              const custom = !!(data.settings.files && data.settings.files[k]);
              const c = check[k];
              return (
                <tr key={k}>
                  <td style={{ whiteSpace: 'nowrap' }}>
                    <b>{FILE_LABEL[k]}</b>
                    <div>
                      <LastChange settings={data.settings} k={`files.${k}`} />
                    </div>
                  </td>
                  <td>
                    {urls[k] ? (
                      <Link href={urls[k]} target="_blank">
                        파일 열기
                      </Link>
                    ) : (
                      <span className={styles.muted}>찾는 중…</span>
                    )}{' '}
                    <span className={styles.muted}>({custom ? '관리에서 정한 링크' : '기본 위치'})</span>
                    {c && (
                      <div className={c.busy ? styles.muted : c.ok ? styles.okText : styles.badText}>{c.busy ? '읽는 중…' : c.text}</div>
                    )}
                  </td>
                  <td style={{ minWidth: 280 }}>
                    <TextField placeholder="https://sen1098.sharepoint.com/:x:/…" value={draft[k] || ''} onChange={(_, v) => setDraft({ ...draft, [k]: v || '' })} />
                    <div style={{ display: 'flex', gap: 6, marginTop: 6, flexWrap: 'wrap' }}>
                      <DefaultButton text="연결 확인" disabled={c && c.busy} onClick={() => runCheck(k)} />
                      <PrimaryButton text="저장" disabled={!draft[k] || !draft[k].trim() || st.busy} onClick={() => setLink(k, draft[k].trim())} />
                      {custom && <DefaultButton text="기본 위치로" disabled={st.busy} onClick={() => setLink(k, undefined)} />}
                    </div>
                  </td>
                </tr>
              );
            })}
            <tr>
              <td>
                <b>앱 설정 폴더</b>
              </td>
              <td colSpan={2}>
                {data.settingsLoc.webUrl ? (
                  <Link href={data.settingsLoc.webUrl} target="_blank">
                    폴더 열기
                  </Link>
                ) : (
                  <span className={styles.badText}>공유 링크 폴더를 열지 못해 예전 위치({data.settingsLoc.path})를 쓰고 있습니다.</span>
                )}{' '}
                <span className={styles.muted}>편의 기능 설정.json, 사용자 설정, 사용 기록이 저장됩니다. 선생님들이 이 폴더를 편집할 수 있어야 합니다.</span>
              </td>
            </tr>
          </tbody>
        </table>
      </div>
      <SaveMsg msg={st.msg} />
      <AdminFilesHelp data={data} graph={graph} config={config} />
    </div>
  );
}

// ---------------------------------------------------------------- 알림·자동화

function AutoTab(props: IProps): React.ReactElement {
  const { data, graph, config } = props;
  const [chEdit, setChEdit] = React.useState(false);
  const [today, setToday] = React.useState<{ total: number; sent: number } | string | undefined>();
  const channel = data.settings.enrollment && data.settings.enrollment.channel;

  React.useEffect(() => {
    (async () => {
      const siteId = await graph.getSiteId(config.siteUrl);
      const l = await graph.getList(siteId, config.remindListName || REMIND_LIST);
      if (!l) return '목록이 아직 없습니다';
      const iso = isoDate();
      const r = await graph.call<{ value: { fields: { Sent?: boolean } }[] }>(
        'GET',
        `/sites/${siteId}/lists/${l.id}/items?$expand=fields($select=Sent,NotifyDate)&$filter=fields/NotifyDate eq '${iso}'&$top=500`,
        undefined,
        { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' }
      );
      return { total: r.value.length, sent: r.value.filter((x) => x.fields.Sent).length };
    })()
      .then(setToday)
      .catch((e) => setToday(`읽지 못함: ${(e as Error).message}`));
  }, [graph, config.siteUrl]);

  return (
    <div>
      <h4 style={{ marginTop: 0 }}>📢 학적변동 알림 채널</h4>
      <p>
        지금: <b>{channel ? `${channel.teamName} › ${channel.channelName}` : '정하지 않음'}</b> <DefaultButton text="채널 정하기" onClick={() => setChEdit(true)} />{' '}
        <LastChange settings={data.settings} k="enrollment.channel" />
      </p>
      <h4>⏰ 오늘 수업 변경 당일 알림</h4>
      <p>
        {today === undefined
          ? '확인 중…'
          : typeof today === 'string'
            ? today
            : today.total
              ? `오늘 보낼 알림 ${today.total}건 중 ${today.sent}건 보냄${today.sent < today.total ? ' (아침 7시 30분 전이면 아직 안 보낸 것이 정상입니다)' : ''}`
              : '오늘 보낼 알림이 없습니다.'}
      </p>
      <AdminAutomation data={data} graph={graph} config={config} />
      {chEdit && (
        <ChannelPicker
          graph={graph}
          initial={channel}
          onSave={async (ch) => {
            const next = await saveSettingsAs(
              graph,
              data,
              { ...data.settings, enrollment: { ...(data.settings.enrollment || {}), channel: ch } },
              'enrollment.channel',
              shortName(data.me.displayName)
            );
            props.onSettings(next);
            setChEdit(false);
          }}
          onDismiss={() => setChEdit(false)}
        />
      )}
    </div>
  );
}

// ---------------------------------------------------------------- 사용 기록

function LogTab(props: IProps): React.ReactElement {
  const { data, graph } = props;
  const months: string[] = [];
  const d = new Date();
  for (let i = 0; i < 12; i++) months.push(monthKey(new Date(d.getFullYear(), d.getMonth() - i, 1)));
  const [month, setMonth] = React.useState(months[0]);
  const [rows, setRows] = React.useState<IAuditEntry[] | undefined>();
  const [feature, setFeature] = React.useState('all');
  const [q, setQ] = React.useState('');

  React.useEffect(() => {
    setRows(undefined);
    readAuditMonth(graph, data.settingsLoc, month)
      .then(setRows)
      .catch(() => setRows([]));
  }, [graph, month]);

  const shown = (rows || []).filter(
    (r) => (feature === 'all' || r.feature === feature) && (!q.trim() || r.by.indexOf(q.trim()) >= 0 || (r.detail || '').indexOf(q.trim()) >= 0)
  );
  return (
    <div>
      <div className={styles.filterRow}>
        <Dropdown label="달" selectedKey={month} options={months.map((m) => ({ key: m, text: m }))} onChange={(_, o) => o && setMonth(String(o.key))} styles={{ root: { minWidth: 110 } }} />
        <Dropdown
          label="기능"
          selectedKey={feature}
          options={[{ key: 'all', text: '전체' }].concat(Object.keys(FEATURE_NAME).map((k) => ({ key: k, text: FEATURE_NAME[k] })))}
          onChange={(_, o) => o && setFeature(String(o.key))}
          styles={{ root: { minWidth: 130 } }}
        />
        <div style={{ alignSelf: 'flex-end', minWidth: 160 }}>
          <SearchBox placeholder="선생님·내용 검색" value={q} onChange={(_, v) => setQ(v || '')} />
        </div>
        <span className={styles.spacer} />
        <span className={styles.muted} style={{ alignSelf: 'flex-end' }}>
          {rows ? `${shown.length}건` : ''}
        </span>
      </div>
      {!rows && <Spinner label="기록을 읽는 중..." />}
      {rows && (
        <div className={styles.tableWrap}>
          <table className={styles.table}>
            <thead>
              <tr>
                <th>때</th>
                <th>선생님</th>
                <th>기능</th>
                <th>한 일</th>
                <th>수</th>
                <th>내용</th>
              </tr>
            </thead>
            <tbody>
              {shown.map((r, i) => (
                <tr key={i}>
                  <td style={{ whiteSpace: 'nowrap' }}>{when(r.at)}</td>
                  <td>{r.by}</td>
                  <td>{FEATURE_NAME[r.feature] || r.feature}</td>
                  <td>{r.action}</td>
                  <td>{r.count !== undefined ? r.count : ''}</td>
                  <td className={styles.muted}>{r.detail}</td>
                </tr>
              ))}
              {!shown.length && (
                <tr>
                  <td colSpan={6} className={styles.muted}>
                    이 달의 기록이 없습니다. (기록은 1.9.0부터 남습니다)
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}

// ---------------------------------------------------------------- 처음 화면 공지

export const DEFAULT_SOON = {
  next: '경건반 안내, 중식지도 안내, 등교 지도 안내',
  ask: '필요한 기능이 있으면 교육정보부에 알려주세요.'
};

function HomeTab(props: IProps): React.ReactElement {
  const { data } = props;
  const n = data.settings.notice;
  const [text, setText] = React.useState(n ? n.text : '');
  const [tone, setTone] = React.useState<'info' | 'warning'>(n && n.tone ? n.tone : 'info');
  const [until, setUntil] = React.useState(n && n.until ? n.until : '');
  const soon = data.settings.soon || {};
  const [next, setNext] = React.useState(soon.next !== undefined ? soon.next : DEFAULT_SOON.next);
  const [ask, setAsk] = React.useState(soon.ask !== undefined ? soon.ask : DEFAULT_SOON.ask);
  const [save, st] = useSaver(props);
  return (
    <div className={styles.chatSplit}>
      <div className={styles.pickPanel}>
        <div className={styles.panelTitle}>📣 처음 화면 맨 위 공지</div>
        <TextField label="공지 문구(비우면 공지 없음)" multiline autoAdjustHeight value={text} onChange={(_, v) => setText(v || '')} />
        <div className={styles.filterRow} style={{ marginTop: 8 }}>
          <Dropdown
            label="모양"
            selectedKey={tone}
            options={[
              { key: 'info', text: '💡 안내(파랑)' },
              { key: 'warning', text: '⚠️ 주의(노랑)' }
            ]}
            onChange={(_, o) => o && setTone(o.key as 'info' | 'warning')}
            styles={{ root: { minWidth: 140 } }}
          />
          <label className={styles.enField}>
            <span>이 날까지 보이기(선택)</span>
            <input type="date" value={until} onChange={(e) => setUntil(e.target.value)} />
          </label>
        </div>
        {text.trim() && (
          <MessageBar messageBarType={tone === 'warning' ? MessageBarType.warning : MessageBarType.info} isMultiline styles={{ root: { marginTop: 8 } }}>
            {text}
          </MessageBar>
        )}
        <div className={styles.composeSend} style={{ marginTop: 12 }}>
          <PrimaryButton
            text={st.busy ? '저장 중...' : '공지 저장'}
            disabled={st.busy}
            onClick={() =>
              save(
                { ...data.settings, notice: text.trim() ? { text: text.trim(), tone, ...(until ? { until } : {}) } : undefined },
                'notice',
                '처음 화면 공지'
              ).catch(() => undefined)
            }
          />
          <LastChange settings={data.settings} k="notice" />
        </div>
      </div>
      <div className={styles.composePanel}>
        <div className={styles.panelTitle}>🧩 &apos;새 기능 준비 중&apos; 카드</div>
        <TextField label="다음 기능 업데이트" value={next} onChange={(_, v) => setNext(v || '')} />
        <TextField label="아래 안내 문구" value={ask} onChange={(_, v) => setAsk(v || '')} />
        <div className={styles.composeSend} style={{ marginTop: 12 }}>
          <PrimaryButton text={st.busy ? '저장 중...' : '카드 문구 저장'} disabled={st.busy} onClick={() => save({ ...data.settings, soon: { next, ask } }, 'soon', '새 기능 카드 문구').catch(() => undefined)} />
          <LastChange settings={data.settings} k="soon" />
        </div>
        <SaveMsg msg={st.msg} />
      </div>
    </div>
  );
}

// ---------------------------------------------------------------- 점검·정보

function CheckTab(props: IProps): React.ReactElement {
  const { data, graph } = props;
  const [scopes, setScopes] = React.useState<string[] | undefined>();
  const [resetMail, setResetMail] = React.useState('');
  const [resetMsg, setResetMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [confirm, confirmEl] = useConfirm();

  React.useEffect(() => {
    Promise.all([graph.grantedScopes(), graph.grantedScopes(CHANNEL_SCOPES).catch(() => [] as string[])])
      .then(([a, b]) => setScopes(Array.from(new Set(a.concat(b)))))
      .catch(() => setScopes([]));
  }, [graph]);

  const has = (s: string): boolean => !!scopes && scopes.some((x) => x.toLowerCase() === s.toLowerCase());

  const reset = async (): Promise<void> => {
    const m = resetMail.trim().toLowerCase();
    if (!m) return;
    if (!(await confirm(`${m} 선생님의 개인 설정(채팅 묶음, 올린 기록, 설명 보기 등)을 지울까요? 되돌릴 수 없습니다.`, '지우기'))) return;
    try {
      const loc = data.settingsLoc;
      let ok = false;
      if (loc.folderId) ok = await graph.deleteAt(loc.driveId, loc.folderId, userFileName(m));
      else {
        const it = await graph.getItemByPath(loc.driveId, `${loc.path}/${userFileName(m)}`);
        if (it) {
          await graph.call('DELETE', `/drives/${loc.driveId}/items/${it.id}`);
          ok = true;
        }
      }
      if (ok) audit('admin', '개인 설정 초기화', 1, m);
      setResetMsg(ok ? { ok: true, text: `${m} 선생님의 개인 설정을 지웠습니다. 앱을 새로 열면 처음 상태가 됩니다.` } : { ok: false, text: '그 계정의 개인 설정 파일이 없습니다.' });
    } catch (e) {
      setResetMsg({ ok: false, text: `지우지 못했습니다: ${(e as Error).message}` });
    }
  };

  return (
    <div>
      <p>
        앱 버전: <b>{APP_VERSION}</b> · 로그인: {data.me.displayName} ({data.me.mail || data.me.userPrincipalName})
      </p>
      <h4>🔑 앱 권한(지금 로그인 기준)</h4>
      {!scopes && <Spinner label="권한을 확인하는 중..." />}
      {scopes && (
        <div className={styles.tableWrap}>
          <table className={styles.table}>
            <thead>
              <tr>
                <th>권한</th>
                <th>쓰는 곳</th>
                <th>상태</th>
              </tr>
            </thead>
            <tbody>
              {REQUIRED_SCOPES.map((r) => (
                <tr key={r.scope}>
                  <td>
                    <code>{r.scope}</code>
                  </td>
                  <td>{r.why}</td>
                  <td>{has(r.scope) ? <span className={styles.okText}>✅ 있음</span> : <span className={styles.badText}>❌ 없음</span>}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
      <p className={styles.muted}>
        ❌ 없음이 있으면 Entra 관리 센터 › 앱 등록 › 이 앱 › API 사용 권한에서 위임 권한을 추가하고 &apos;관리자 동의 허용&apos;을 누른 뒤, Teams를 완전히 닫았다
        다시 여세요. SharePoint 앱(sppkg)은 SharePoint 관리 센터 › API 액세스에서 승인합니다.
      </p>
      <h4>🧹 선생님 개인 설정 초기화</h4>
      <p className={styles.muted}>앱이 이상하게 동작한다는 선생님이 있으면 그 계정의 개인 설정 파일만 지웁니다(보고서·엑셀은 그대로).</p>
      <div style={{ display: 'flex', gap: 6, maxWidth: 460 }}>
        <TextField placeholder="t000@daejin.sen.hs.kr" value={resetMail} onChange={(_, v) => setResetMail(v || '')} styles={{ root: { flex: 1 } }} />
        <DefaultButton text="초기화" disabled={!resetMail.trim()} onClick={reset} />
      </div>
      <SaveMsg msg={resetMsg} />
      {confirmEl}
    </div>
  );
}
