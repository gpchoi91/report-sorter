import * as React from 'react';
import {
  DefaultButton,
  Dialog,
  DialogFooter,
  DialogType,
  Dropdown,
  Link,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  SearchBox,
  Spinner,
  SpinnerSize,
  TextField
} from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useStay } from './useStay';
import { PagedRows } from './Pager';
import {
  DEFAULT_CONFIG,
  EnrollShow,
  IAppConfig,
  IAppData,
  IAppSettings,
  IEnrollPrivacy,
  enrollHiddenFields,
  enrollPrivacy,
  effectiveAdmins,
  m365Managers,
  enrollManagerAmbiguous, enrollManagerUnchecked, enrollManagers, fileLink, isAdmin, isEnrollManager, saveSettingsAs } from '../services/config';
import { audit } from '../services/audit';
import { ManagerPicker } from './ManagerPicker';
import { Graph, friendlyError, isStatus, silentScopes } from '../services/graph';
import { CHANNEL_CUT_MSG, chatFailText, mayHaveArrived, maybeAskText } from '../services/limits';
import { shortName } from '../services/classify';
import { sameStudentName } from '../services/studentName';
import { enrollNotifyHtml, notifyTargets } from '../services/enrollAccounts';
import { clearEnrollTodoCache } from './EnrollTodoBox';
import {
  EnrollmentStore,
  FIELD_LABEL,
  IChannelRef,
  IEnrollBook,
  IEnrollEntry,
  IEnrollRow,
  IN_KINDS,
  KINDS,
  OUT_KINDS,
  SCHOOL,
  channelHtml,
  classLabel,
  dotDate,
  featureLink,
  findHomeroom,
  findStudent,
  studentId,
  studentsByName,
  koDate,
  rowDate,
  listChannels,
  listMyTeams,
  missingFields,
  parseId,
  postToChannel,
  prepareBannerImage,
  IBannerImage,
  CHANNEL_SCOPES,
  askChannelConsent,
  CELL_MAX,
  dateWarnings,
  maskEnrollRow,
  sameEntry,
  hiddenFieldsNote,
  refillAfterRecheck
} from '../services/enrollment';
import { Segment } from './LookupView';
import { useLeaveGuard } from './useLeaveGuard';
import { FeatureIntro, FeaturePivot, Guide, useFirstTab, FeatureTitle } from './Guide';
import { useConfirm } from './Confirm';
import { isoDate } from '../services/dates';
import { ITeacher, loadTeacherList, teacherSource } from '../services/teachers';
import { notEnrolled } from '../services/myClass';
import { IEnrollDone, IEnrollRecipient, enrollChatHtml, enrollRecipients, enrollSendConfirm, enrollSharedShown, patchDone, sentKeyOf, unsentOf } from '../services/enrollNotify';
import { HOMONYM_GUIDE, HOMONYM_SHARED_MSG, HOMONYM_TAG, appHomonyms, homonymLinks, sameName } from '../services/names';
import { ExternalLink } from './ExternalLink';

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  appName: string;
  appLink?: string;
  onSettings: (s: IAppSettings) => void;
}

type Tab = 'view' | 'input';

const REASONS = ['거주지 이전', '과정 변경', '진로 변경', '과중 포기', '질병', '유학', '개인 사유'];
const EMPTY: IEnrollEntry = { kind: '전입', id: '', name: '', birth: '', from: '', to: SCHOOL, outDate: '', inDate: '', reason: '', neis: '', teacher: '' };

const today = (): string => isoDate();

function defaultHead(): string {
  return `${koDate(new Date())} 학적변동사항입니다. 업무에 참고 부탁드립니다.`;
}

export function EnrollmentView(props: IProps): React.ReactElement {
  const { data, graph, config } = props;
  const myName = shortName(data.me.displayName);
  const admin = isAdmin(config, data);
  // 이름만 적힌 담당자를 가리려고 교사 명단도 본다. 읽는 중·실패면 이름만 적힌 담당자는 통과시키지 않고 안내한다
  const [teacherList, setTeacherList] = React.useState<ITeacher[] | undefined>();
  const [teacherErr, setTeacherErr] = React.useState(false);
  React.useEffect(() => {
    setTeacherErr(false);
    loadTeacherList(graph, teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail), data.me.userPrincipalName)
      .then(setTeacherList)
      .catch(() => {
        setTeacherList(undefined);
        setTeacherErr(true);
      });
  }, [graph, config, data.settings.teacherSource]);
  const mgrData = { ...data, teachers: teacherList };
  const manager = isEnrollManager(config, mgrData, myName);
  const unchecked = enrollManagerUnchecked(config, mgrData, myName);
  const managers = enrollManagers(data.settings);
  const ambiguous = admin ? enrollManagerAmbiguous(mgrData) : [];
  /** 안내만 하는 알림(나이스 표시 경고·실패) */
  const [notice, setNotice] = React.useState<{ ok: boolean; text: string } | undefined>();
  const channel = data.settings.enrollment && data.settings.enrollment.channel;

  const enrollLink = fileLink(config, data.settings, 'enroll') || '';
  const store = React.useMemo(() => new EnrollmentStore(graph, enrollLink), [graph, enrollLink]);
  const [book, setBook] = React.useState<IEnrollBook | undefined>();
  const [rows, setRows] = React.useState<IEnrollRow[]>([]);
  const [loadErr, setLoadErr] = React.useState<string | undefined>();
  const firstTab = useFirstTab('enrollment', { input: manager }) as Tab;
  const [tab, setTab] = React.useState<Tab>(firstTab);
  const [editing, setEditing] = React.useState<IEnrollRow | undefined>();
  const [pending, setPending] = React.useState<IEnrollDone[]>([]);
  /** 이미 1:1로 보낸 학생 줄과 받는 분(학생을 더 기록하거나 탭을 옮겨도 같은 안내가 두 번 가지 않게, R2H-5) */
  const [chatSent, setChatSent] = React.useState<{ [k: string]: boolean }>({});
  const [mgrEdit, setMgrEdit] = React.useState(false);
  const [handover, setHandover] = React.useState<string | undefined>();
  const [chEdit, setChEdit] = React.useState(false);
  const [privEdit, setPrivEdit] = React.useState(false);
  const [confirm, confirmEl] = useConfirm();
  /** 생년월일·세부사유 공개 범위(1.62.0): '담당자만'이면 일반 선생님 화면에서 그 칸을 숨긴다 */
  const hidden = enrollHiddenFields(data.settings, manager);
  const hiddenKey = hidden.join(',');
  // 숨기는 칸은 읽을 때부터 비운다(화면 상태에도 남지 않게, 1.62 I3). 담당자 판정이 바뀌면 다시 읽는다
  store.hide = hidden;

  const load = React.useCallback(() => {
    setLoadErr(undefined);
    setBook(undefined);
    store
      .load()
      .then((b) => {
        setBook(b);
        setRows(b.rows.slice());
      })
      .catch((e: Error) => setLoadErr(friendlyError(e)));
  }, [store, hiddenKey]);
  React.useEffect(load, [load]);

  const saveEnroll = async (patch: Partial<NonNullable<IAppSettings['enrollment']>>): Promise<void> => {
    const next = await saveSettingsAs(
      graph,
      data,
      { ...data.settings, enrollment: { ...(data.settings.enrollment || {}), ...patch } },
      `enrollment.${Object.keys(patch).join(',')}`,
      myName
    );
    props.onSettings(next);
  };

  const switchSheet = async (name: string): Promise<void> => {
    const b = await store.switchSheet(name);
    setBook(b);
    setRows(b.rows.slice());
    setEditing(undefined);
    setPending([]);
    setChatSent({});
  };

  const refreshRows = (): void => setRows(store.book ? store.book.rows.slice() : []);

  const toggleNeis = async (r: IEnrollRow): Promise<void> => {
    try {
      setNotice(undefined);
      await store.setNeis(r, r.neis ? '' : '완료');
      refreshRows();
      const w = store.takeWarnings();
      if (w.length) setNotice({ ok: false, text: w.join('\n') });
    } catch (e) {
      store.takeWarnings();
      setNotice({ ok: false, text: `나이스 처리 표시를 바꾸지 못했습니다: ${friendlyError(e)}` });
    }
  };
  // 기록했지만 아직 채널에 알리지 않은 학생이 있으면 창을 닫거나 새로 고칠 때 한 번 묻는다(목록은 이 창에만 있다)
  useLeaveGuard(pending.length > 0 && 'dirty', 'enrollTop', '기록했지만 아직 채널에 알리지 않은 학생이 있습니다. 나가면 이 목록이 사라집니다(엑셀 기록은 그대로). 그래도 나갈까요?');
  // 새로 읽어도 알릴 학생 목록은 남는다
  const [stay, stayEl] = useStay(['enrollTop']);

  return (
    <div>
      <FeatureTitle feature="enrollment" icon="🗂️" name="학적변동" />
      <FeatureIntro feature="enrollment" />
      <div className={styles.ccSummary} style={{ marginTop: 0 }}>
        <span className={styles.muted}>입력 담당:</span>
        {managers.length ? (
          managers.map((p) => (
            <span key={p.email || p.name} className={styles.roleTag}>
              {p.name} 선생님
            </span>
          ))
        ) : (
          <span className={styles.muted}>담당자 없음(관리자만 입력)</span>
        )}
        {manager && <DefaultButton text="👤 담당자 바꾸기" onClick={() => setMgrEdit(true)} />}
        {handover && <span className={styles.muted}>{handover}</span>}
        {manager && (
          <>
            <span className={styles.muted} style={{ marginLeft: 8 }}>
              알림 채널:
            </span>
            <span className={styles.roleTag}>{channel ? `${channel.teamName} › ${channel.channelName}` : '아직 정하지 않음'}</span>
            {admin && <DefaultButton text="📢 채널 정하기" onClick={() => setChEdit(true)} />}
            <DefaultButton text="🔒 공개 범위" onClick={() => setPrivEdit(!privEdit)} />
          </>
        )}
      </div>
      {manager && privEdit && (
        <PrivacyBox
          settings={data.settings}
          onSave={async (privacy) => {
            await saveEnroll({ privacy });
            setPrivEdit(false);
          }}
          onClose={() => setPrivEdit(false)}
        />
      )}

      <Guide id="enrollment" manager={manager} />

      {unchecked && (
        <MessageBar messageBarType={teacherErr ? MessageBarType.warning : MessageBarType.info} isMultiline>
          {teacherErr
            ? '교사 명단을 못 읽어 학적변동 담당자인지 확인하지 못했습니다. 담당자 목록에 이름만 적혀 있어 같은 이름 선생님과 가려야 합니다. 잠시 뒤 앱을 닫았다 다시 열어 주세요.'
            : '담당자 확인 중입니다. 교사 명단을 읽고 있습니다.'}
        </MessageBar>
      )}

      {ambiguous.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          이름만 등록된 담당자({ambiguous.map((n) => `${n} 선생님`).join(', ')})는 같은 이름 선생님이 여러 분이라 적용되지 않습니다. 담당자 바꾸기에서 이메일로 다시
          지정해 주세요.
        </MessageBar>
      )}
      {notice && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline onDismiss={() => setNotice(undefined)} styles={{ root: { whiteSpace: 'pre-line' } }}>
          {notice.text}
        </MessageBar>
      )}

      {loadErr && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          {/^학적변동/.test(loadErr) ? loadErr : `학적변동 엑셀을 읽지 못했습니다: ${loadErr}`}
          <br />
          {/시트|머리글/.test(loadErr) ? '' : '파일을 볼 수 있는 권한이 있는지 확인해 주세요. '}
          <Link onClick={() => load()}>다시 시도</Link>
        </MessageBar>
      )}
      {!book && !loadErr && <Spinner label="학적변동 엑셀을 읽는 중..." />}

      {book && manager && book.missingCols && book.missingCols.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 8 } }}>
          엑셀 &apos;{book.sheet}&apos; 시트에 {book.missingCols.map((f) => `'${FIELD_LABEL[f]}'`).join(', ')} 열이 없습니다. 이 칸에 적은 내용은 엑셀에 저장되지
          않습니다. 관리자에게 엑셀 머리글을 확인해 달라고 해 주세요.
        </MessageBar>
      )}
      {book && (
        <>
          <FeaturePivot feature="enrollment" selected={tab} onSelect={(k) => setTab(k as Tab)} keeps={['enrollTop']} show={{ input: manager }} icons={{ view: 'BulletedList', input: 'EditNote' }} />
          <div className={styles.lookupBody}>
            {tab === 'view' && (
              <StatusTab
                book={book}
                rows={hidden.length ? rows.map((r) => maskEnrollRow(r, hidden)) : rows}
                hidden={hidden}
                manager={manager}
                onReload={() => stay(load)}
                onEdit={(r) => {
                  setEditing(r);
                  setTab('input');
                }}
                onNeis={toggleNeis}
              />
            )}
            {tab === 'input' && manager && (
              <InputTab
                {...props}
                book={book}
                rows={rows}
                store={store}
                editing={editing}
                setEditing={setEditing}
                pending={pending}
                setPending={setPending}
                chatSent={chatSent}
                setChatSent={setChatSent}
                channel={channel}
                admin={admin}
                onChanged={refreshRows}
                confirm={confirm}
                saveHead={(head) => saveEnroll({ head })}
                onSwitch={switchSheet}
              />
            )}
          </div>
        </>
      )}

      {mgrEdit && (
        <ManagerPicker
          graph={graph}
          data={data}
          config={config}
          appName={props.appName}
          appLink={props.appLink}
          settingsKey="enrollment.managers"
          role="학적변동 입력 담당자"
          current={managers}
          apply={(st, list) => ({ ...st, enrollment: { ...(st.enrollment || {}), managers: list } })}
          onSettings={props.onSettings}
          onNotified={(r) => setHandover(`새 담당자 ${r.sent}명께 알렸습니다.${r.failed.length ? ` (못 보냄: ${r.failed.join(', ')})` : ''}`)}
          onDismiss={() => setMgrEdit(false)}
        />
      )}
      {chEdit && (
        <ChannelPicker
          graph={graph}
          initial={channel}
          onSave={async (ch) => {
            await saveEnroll({ channel: ch });
            setChEdit(false);
          }}
          onDismiss={() => setChEdit(false)}
        />
      )}
      {confirmEl}
      {stayEl}
    </div>
  );
}

// ---------------------------------------------------------------- 공개 범위(1.62.0)

const SHOW_ITEMS: { key: EnrollShow; text: string }[] = [
  { key: 'all', text: '모든 선생님' },
  { key: 'managers', text: '담당자만' }
];

/** 생년월일·세부사유를 누구에게 보일지 담당자·관리자가 고른다(설정 파일 enrollment.privacy) */
function PrivacyBox(props: { settings: IAppSettings; onSave: (p: IEnrollPrivacy) => Promise<void>; onClose: () => void }): React.ReactElement {
  const cur = enrollPrivacy(props.settings);
  const [birth, setBirth] = React.useState<EnrollShow>(cur.birth);
  const [reason, setReason] = React.useState<EnrollShow>(cur.reason);
  const [busy, setBusy] = React.useState(false);
  useLeaveGuard(busy, 'enrollTop');
  const [err, setErr] = React.useState<string | undefined>();
  const changed = birth !== cur.birth || reason !== cur.reason;
  const save = async (): Promise<void> => {
    setBusy(true);
    setErr(undefined);
    try {
      await props.onSave({ birth, reason });
    } catch (e) {
      setErr(`저장하지 못했습니다: ${friendlyError(e)}`);
    } finally {
      setBusy(false);
    }
  };
  return (
    <div className={styles.section} style={{ marginTop: 8 }}>
      <div className={styles.panelTitle}>🔒 현황 표 공개 범위</div>
      <div className={styles.row} style={{ alignItems: 'center', flexWrap: 'wrap', gap: 8, marginTop: 6 }}>
        <span style={{ minWidth: 110 }}>생년월일 보이기</span>
        <Segment items={SHOW_ITEMS} value={birth} onChange={setBirth} />
      </div>
      <div className={styles.row} style={{ alignItems: 'center', flexWrap: 'wrap', gap: 8, marginTop: 6 }}>
        <span style={{ minWidth: 110 }}>세부사유 보이기</span>
        <Segment items={SHOW_ITEMS} value={reason} onChange={setReason} />
      </div>
      <p className={styles.muted} style={{ margin: '8px 0 0' }}>
        &lsquo;담당자만&rsquo;을 고르면 일반 선생님의 학적변동 현황 표에서 그 칸을 숨깁니다. 담당자·관리자 화면에는 그대로 보입니다.
        <br />
        엑셀 파일을 직접 여는 것은 SharePoint 권한에 따릅니다.
      </p>
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          {err}
        </MessageBar>
      )}
      <div className={styles.row} style={{ gap: 8, marginTop: 8 }}>
        <PrimaryButton text={busy ? '저장하는 중...' : '저장'} disabled={busy || !changed} onClick={save} />
        <DefaultButton text="닫기" disabled={busy} onClick={props.onClose} />
      </div>
    </div>
  );
}

// ---------------------------------------------------------------- 현황 탭

function StatusTab(props: {
  book: IEnrollBook;
  rows: IEnrollRow[];
  /** 공개 범위 때문에 숨기는 칸 */
  hidden: ('birth' | 'reason')[];
  manager: boolean;
  onReload: () => void;
  onEdit: (r: IEnrollRow) => void;
  onNeis: (r: IEnrollRow) => Promise<void>;
}): React.ReactElement {
  const { book, rows } = props;
  const showBirth = props.hidden.indexOf('birth') < 0;
  const showReason = props.hidden.indexOf('reason') < 0;
  const colCount = 9 + (showBirth ? 1 : 0) + (showReason ? 1 : 0) + (props.manager ? 1 : 0);
  const [kind, setKind] = React.useState('전체');
  const [grade, setGrade] = React.useState('전체');
  const [cls, setCls] = React.useState('전체');
  const [q, setQ] = React.useState('');
  const [neis, setNeis] = React.useState('전체');
  const [busy, setBusy] = React.useState<number | undefined>();
  useLeaveGuard(busy !== undefined, 'enrollTop');

  const count = (ks: string[]): number => rows.filter((r) => ks.indexOf(r.kind) >= 0).length;
  const classes = Array.from(new Set(rows.map((r) => (parseId(r.id) ? parseId(r.id)!.cls : 0)).filter((c) => c > 0))).sort((a, b) => a - b);
  const shown = rows.filter((r) => {
    const p = parseId(r.id);
    if (kind !== '전체' && r.kind !== kind) return false;
    if (grade !== '전체' && (!p || String(p.grade) !== grade)) return false;
    if (cls !== '전체' && (!p || String(p.cls) !== cls)) return false;
    if (q.trim() && r.name.indexOf(q.trim()) < 0 && r.id.indexOf(q.trim()) < 0) return false;
    if (neis === '처리' && !r.neis) return false;
    if (neis === '미처리' && r.neis) return false;
    return true;
  });

  return (
    <div>
      <div className={styles.stats}>
        <Stat icon="📥" label="전입(편입·재입학)" value={count(IN_KINDS)} />
        <Stat icon="📤" label="전출" value={count(['전출'])} />
        <Stat icon="🚪" label="자퇴" value={count(['자퇴'])} />
        <Stat icon="⏸️" label="휴학" value={count(['휴학'])} />
      </div>
      <div className={styles.filterRow}>
        <Dropdown
          label="구분"
          selectedKey={kind}
          options={['전체', ...KINDS].map((k) => ({ key: k, text: k }))}
          onChange={(_, o) => o && setKind(String(o.key))}
          styles={{ root: { minWidth: 100 } }}
        />
        <Dropdown
          label="학년"
          selectedKey={grade}
          options={['전체', '1', '2', '3'].map((k) => ({ key: k, text: k === '전체' ? k : `${k}학년` }))}
          onChange={(_, o) => o && setGrade(String(o.key))}
          styles={{ root: { minWidth: 90 } }}
        />
        <Dropdown
          label="반"
          selectedKey={cls}
          options={[{ key: '전체', text: '전체' }, ...classes.map((c) => ({ key: String(c), text: `${c}반` }))]}
          onChange={(_, o) => o && setCls(String(o.key))}
          styles={{ root: { minWidth: 80 } }}
        />
        <Dropdown
          label="나이스 처리"
          selectedKey={neis}
          options={['전체', '처리', '미처리'].map((k) => ({ key: k, text: k }))}
          onChange={(_, o) => o && setNeis(String(o.key))}
          styles={{ root: { minWidth: 90 } }}
        />
        <div style={{ alignSelf: 'flex-end', minWidth: 160 }}>
          <SearchBox aria-label="이름·학번 검색" placeholder="이름·학번 검색" value={q} onChange={(_, v) => setQ(v || '')} />
        </div>
        <span className={styles.spacer} />
        <span className={styles.muted} style={{ alignSelf: 'flex-end' }}>
          {book.sheet} · {shown.length}건
        </span>
        <DefaultButton text="🔄 새로 읽기" onClick={props.onReload} styles={{ root: { alignSelf: 'flex-end' } }} />
      </div>
      {props.hidden.length > 0 && <p className={styles.muted}>🔒 {hiddenFieldsNote(props.hidden)}</p>}
      <PagedRows rows={shown} label="학적변동 쪽 번호" reset={[kind, grade, cls, q, neis].join('|')}>
        {(rows) => (
          <div className={styles.tableWrap}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th>구분</th>
                  <th>학번</th>
                  <th>성명</th>
                  {showBirth && <th>생년월일</th>}
                  <th className={styles.enrSchool}>전</th>
                  <th className={styles.enrSchool}>현</th>
                  <th>{FIELD_LABEL.outDate}</th>
                  <th>{FIELD_LABEL.inDate}</th>
                  {showReason && <th>세부사유</th>}
                  <th>나이스</th>
                  <th>담임교사</th>
                  {props.manager && <th />}
                </tr>
              </thead>
              <tbody>
                {rows.map((r) => (
                  <tr key={r.row} className={missingFields(r).length ? styles.bad : ''}>
                    <td>
                      <span className={`${styles.roleTag} ${IN_KINDS.indexOf(r.kind) >= 0 ? styles.roleChanged : OUT_KINDS.indexOf(r.kind) >= 0 ? styles.roleOriginal : ''}`}>
                        {r.kind || '구분 없음'}
                      </span>
                    </td>
                    <td title={classLabel(r.id)}>{r.id}</td>
                    <td>
                      <b>{r.name}</b>
                    </td>
                    {showBirth && <td className={styles.enrDate}>{dotDate(r.birth)}</td>}
                    <td className={styles.enrSchool}>{r.from}</td>
                    <td className={styles.enrSchool}>{r.to}</td>
                    <td className={styles.enrDate}>{dotDate(r.outDate)}</td>
                    <td className={styles.enrDate}>{dotDate(r.inDate)}</td>
                    {showReason && <td>{r.reason}</td>}
                    <td>
                      {props.manager ? (
                        <button
                          type="button"
                          className={styles.enBtn}
                          disabled={busy === r.row}
                          title="눌러서 완료 표시 바꾸기"
                          onClick={async () => {
                            setBusy(r.row);
                            await props.onNeis(r);
                            setBusy(undefined);
                          }}
                        >
                          {busy === r.row ? '…' : r.neis ? '✅ 완료' : '□ 미처리'}
                        </button>
                      ) : r.neis ? (
                        '✅ ' + r.neis
                      ) : (
                        ''
                      )}
                    </td>
                    <td>{r.teacher}</td>
                    {props.manager && (
                      <td>
                        <button type="button" className={styles.enBtn} title="이 줄 고치기" onClick={() => props.onEdit(r)}>
                          ✏️
                        </button>
                      </td>
                    )}
                  </tr>
                ))}
                {!shown.length && (
                  <tr>
                    <td colSpan={colCount} className={styles.muted}>
                      조건에 맞는 학생이 없습니다.
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        )}
      </PagedRows>
      {props.manager && <p className={styles.muted}>분홍 줄은 엑셀 기준 필수 항목이 빠진 줄입니다.</p>}

      {book.tables.map((t) => (
        <div key={t.title} style={{ marginTop: 18 }}>
          <div className={styles.panelTitle}>📊 {t.title}</div>
          <div className={styles.tableWrap}>
            <table className={`${styles.table} ${styles.matrix}`}>
              <thead>
                <tr>
                  {t.head.map((h, i) => (
                    <th key={i}>{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {t.rows.map((r, i) => (
                  <tr key={i} style={r[0] === '계' ? { fontWeight: 700 } : undefined}>
                    {r.map((c, j) => (
                      <td key={j}>{c}</td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      ))}
      {book.check && <p className={book.check.indexOf('✔') >= 0 ? styles.okText : styles.badText}>{book.check}</p>}
    </div>
  );
}

function Stat(p: { icon: string; label: string; value: number }): React.ReactElement {
  return (
    <div className={styles.stat}>
      <span className={styles.statIcon}>{p.icon}</span>
      <div>
        <div className={styles.statValue}>{p.value}</div>
        <div className={styles.muted}>{p.label}</div>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------- 입력 탭

function InputTab(
  props: IProps & {
    book: IEnrollBook;
    rows: IEnrollRow[];
    store: EnrollmentStore;
    editing?: IEnrollRow;
    setEditing: (r: IEnrollRow | undefined) => void;
    pending: IEnrollDone[];
    setPending: (p: IEnrollDone[]) => void;
    chatSent: { [k: string]: boolean };
    setChatSent: (m: { [k: string]: boolean }) => void;
    channel?: IChannelRef;
    admin: boolean;
    onChanged: () => void;
    confirm: (message: string, okText?: string) => Promise<boolean>;
    saveHead: (head: string) => Promise<void>;
    onSwitch: (sheet: string) => Promise<void>;
  }
): React.ReactElement {
  const { data, graph, book, store, editing, pending, channel, confirm } = props;
  const [e, setE] = React.useState<IEnrollEntry>(() => (editing ? { ...editing } : { ...EMPTY, inDate: today() }));
  const [saving, setSaving] = React.useState(false);
  const [msg, setMsg] = React.useState<{ type: MessageBarType; text: string } | undefined>();
  /** 엑셀에 썼지만 저장됐는지 확인하지 못한 줄(행 번호): '다시 확인' 버튼을 보여 준다(E-34) */
  const [checkRow, setCheckRow] = React.useState<number | undefined>();
  const [checking, setChecking] = React.useState(false);
  const savedHead = (data.settings.enrollment && data.settings.enrollment.head) || '';
  // 머리말을 만든 날의 날짜(자정을 넘겨 올려도 이 날짜를 {날짜}로 바꿔 저장한다)
  const headDate = React.useRef(koDate(new Date()));
  const [head, setHead] = React.useState(() => (savedHead ? savedHead.replace(/\{날짜\}/g, headDate.current) : defaultHead()));
  const [extra, setExtra] = React.useState('');
  /** 1:1 알림의 덧붙일 말. 고른 학생이 바뀌면 아래 칸을 새로 만들므로 여기서 들고 있다 */
  const [chatExtra, setChatExtra] = React.useState('');
  const [image, setImage] = React.useState<(IBannerImage & { dataUrl: string; name: string }) | undefined>();
  const [postMsg, setPostMsg] = React.useState<{ type: MessageBarType; text: string } | undefined>();
  const [imgOver, setImgOver] = React.useState(false);
  const loadImage = async (f: File | undefined): Promise<void> => {
    if (!f) return;
    if (f.type && f.type.indexOf('image/') !== 0) {
      setPostMsg({ type: MessageBarType.error, text: '그림 파일(jpg, png 등)만 배경 이미지로 쓸 수 있습니다.' });
      return;
    }
    try {
      const im = await prepareBannerImage(f);
      setImage({ ...im, name: f.name });
    } catch (err) {
      setPostMsg({ type: MessageBarType.error, text: friendlyError(err) });
    }
  };
  const dropProps = {
    onDragOver: (ev: React.DragEvent) => {
      ev.preventDefault();
      setImgOver(true);
    },
    onDragLeave: () => setImgOver(false),
    onDrop: (ev: React.DragEvent) => {
      ev.preventDefault();
      setImgOver(false);
      loadImage(ev.dataTransfer.files && ev.dataTransfer.files[0]).catch(() => undefined);
    }
  };
  const [subject, setSubject] = React.useState(`학적변동 안내 (${koDate(new Date())})`);
  const [posting, setPosting] = React.useState(false);
  /** 방금 채널에 알린 학생(채널 알림 뒤에도 1:1 알림을 보낼 수 있게) */
  const [posted, setPosted] = React.useState<IEnrollDone[]>([]);
  // 적던 학생(고치는 중이면 고친 것이 있을 때만)이나 덧붙일 말이 있으면 떠나기 전에 묻는다
  const typed = editing ? !sameEntry(editing, e) : [e.id, e.name, e.birth, e.reason].some((v) => !!v.trim());
  useLeaveGuard(saving || checking || posting ? 'busy' : (typed || !!extra.trim() || !!chatExtra.trim()) && 'dirty');
  const [picked, setPicked] = React.useState<boolean[]>([]);
  const [sheetPick, setSheetPick] = React.useState(book.sheet);
  const [switching, setSwitching] = React.useState(false);
  const [sheetMsg, setSheetMsg] = React.useState<{ type: MessageBarType; text: string } | undefined>();
  React.useEffect(() => {
    setSheetPick(book.sheet);
    setPosted([]);
  }, [book.sheet]);

  const doSwitch = async (): Promise<void> => {
    if (sheetPick === book.sheet) return;
    if (
      !(await confirm(
        `기록하는 시트를 '${book.sheet}'에서 '${sheetPick}'(으)로 바꿀까요?\n• 엑셀 '학적변동 현황' 시트의 조회 시트도 함께 바뀌어, 앱 현황과 엑셀 집계가 모두 새 시트를 봅니다.\n• 새 시트는 지금 시트를 복사해 만든 같은 모양이어야 합니다.`,
        '바꾸기'
      ))
    )
      return;
    setSwitching(true);
    setSheetMsg(undefined);
    try {
      await props.onSwitch(sheetPick);
      setSheetMsg({ type: MessageBarType.success, text: `이제 '${sheetPick}' 시트에 기록합니다.` });
    } catch (err) {
      setSheetMsg({ type: MessageBarType.error, text: `시트를 바꾸지 못했습니다: ${friendlyError(err)}` });
    }
    setSwitching(false);
  };

  React.useEffect(() => {
    if (editing) setE({ ...editing });
  }, [editing]);
  React.useEffect(() => setPicked(pending.map(() => true)), [pending.length]);

  const set = (patch: Partial<IEnrollEntry>): void => setE((x) => ({ ...x, ...patch }));

  const setKind = (k: string): void => {
    const isIn = IN_KINDS.indexOf(k) >= 0;
    setE((x) => {
      const wasIn = IN_KINDS.indexOf(x.kind) >= 0;
      const next = { ...x, kind: k };
      if (isIn !== wasIn) {
        // 전·현 학교와 날짜 칸을 구분에 맞게 바꿔 준다
        next.from = isIn ? (x.to === SCHOOL ? '' : x.to) : SCHOOL;
        next.to = isIn ? SCHOOL : x.from === SCHOOL ? '' : x.from;
        if (isIn && !x.inDate) next.inDate = x.outDate || today();
        if (!isIn && !x.outDate) next.outDate = x.inDate || today();
        if (isIn) next.outDate = x.outDate && x.inDate ? x.outDate : '';
        else next.inDate = '';
      }
      if (k === '자퇴' || k === '휴학') next.to = '';
      return next;
    });
  };

  // 학번으로 자동으로 채운 성명·담임(학번을 바꾸면 이 값은 새 학번 것으로 바꾸거나 비운다. 직접 고친 값은 그대로)
  const auto = React.useRef<{ name: string; teacher: string }>({ name: '', teacher: '' });
  const setId = (id: string): void => {
    const v = id.replace(/\D/g, '').slice(0, 5);
    setE((x) => {
      const next = { ...x, id: v };
      const a = auto.current;
      const nameAuto = !x.name || x.name === a.name;
      const teacherAuto = !x.teacher || x.teacher === a.teacher;
      let name = '';
      let teacher = '';
      if (parseId(v)) {
        const hr = findHomeroom(data.homerooms, v);
        if (hr) teacher = hr.teacherName;
        // 재학생(전출·자퇴·휴학)은 명단에서 이름을 채운다
        const st = findStudent(data.students, v);
        if (st && (nameAuto || OUT_KINDS.indexOf(x.kind) >= 0)) name = st.name;
      }
      if (name || nameAuto) next.name = name || (nameAuto ? '' : x.name);
      if (teacherAuto) next.teacher = teacher;
      else if (teacher) next.teacher = teacher;
      auto.current = { name: name || (nameAuto ? '' : a.name), teacher };
      return next;
    });
  };

  // 성명으로 학번 찾기: 학번이 비었거나 성명으로 채운 학번일 때만 바꾼다
  const autoId = React.useRef('');
  const setName = (name: string): void => {
    const found = studentsByName(data.students, name);
    const idAuto = !e.id || e.id === autoId.current;
    if (idAuto && found.length === 1) {
      const id = studentId(found[0]);
      const hr = findHomeroom(data.homerooms, id);
      autoId.current = id;
      auto.current = { name, teacher: hr ? hr.teacherName : '' };
      setE((x) => ({ ...x, name, id, teacher: hr ? hr.teacherName : x.teacher }));
      return;
    }
    if (idAuto && e.id && found.length !== 1) {
      autoId.current = '';
      setE((x) => ({ ...x, name, id: '', teacher: x.teacher === auto.current.teacher ? '' : x.teacher }));
      return;
    }
    set({ name });
  };
  const sameName = studentsByName(data.students, e.name);
  const pickStudent = (id: string): void => {
    autoId.current = id;
    const hr = findHomeroom(data.homerooms, id);
    auto.current = { name: e.name, teacher: hr ? hr.teacherName : '' };
    setE((x) => ({ ...x, id, teacher: hr ? hr.teacherName : x.teacher }));
  };

  const dup = e.id ? props.rows.filter((r) => r.id === e.id && (!editing || r.row !== editing.row)) : [];
  const miss = missingFields(e);
  const idBad = !!e.id && !parseId(e.id);

  const reset = (): void => {
    props.setEditing(undefined);
    auto.current = { name: '', teacher: '' };
    autoId.current = '';
    setE({ ...EMPTY, inDate: today() });
  };

  // 저장·지우기를 빠르게 두 번 눌러도 한 번만(확인창이 떠 있는 동안도)
  const busy = React.useRef(false);
  const unlock = (): void => {
    busy.current = false;
  };
  const once = async (fn: () => Promise<void>): Promise<void> => {
    if (busy.current) return;
    busy.current = true;
    try {
      await fn();
    } finally {
      unlock();
    }
  };
  /** 저장소가 남긴 경고(시트 보호 다시 걸기 실패 등)를 성공 문구에 붙인다 */
  const done = (text: string): void => {
    const w = store.takeWarnings();
    setMsg(w.length ? { type: MessageBarType.warning, text: `${text}\n⚠️ ${w.join('\n⚠️ ')}` } : { type: MessageBarType.success, text });
  };

  const notifyAccountTodo = async (x: IEnrollEntry): Promise<string | undefined> => {
    if (!parseId(x.id) || !x.name.trim()) return undefined;
    const myMail = data.me.mail || data.me.userPrincipalName || '';
    const to = notifyTargets(m365Managers(data.settings), effectiveAdmins(props.config, data.settings), myMail);
    if (!to.length) return undefined;
    const html = enrollNotifyHtml(x, featureLink(props.appLink, 'm365:enroll'));
    let ok = 0;
    let cut = false;
    for (const mail of to) {
      try {
        const u = await graph.call<{ id: string }>('GET', `/users/${encodeURIComponent(mail)}?$select=id`);
        await graph.sendOneOnOne(data.me.id, u.id, html);
        ok++;
      } catch (e) {
        /* 다음 분께 */
        cut = cut || mayHaveArrived(e);
      }
    }
    return ok ? `📨 계정 담당자 ${ok}분께 학생 계정 할 일을 알렸습니다.` : cut ? '⚠️ 계정 담당자에게 알림이 갔는지 알 수 없습니다(관리센터 처음 화면에는 그대로 뜹니다).' : '⚠️ 계정 담당자에게 알림을 보내지 못했습니다(관리센터 처음 화면에는 그대로 뜹니다).';
  };

  /** 엑셀의 줄을 고치거나(x) 지웠으면(없음) '이번에 기록한 학생'과 처음 화면 할 일도 맞춘다(R2H-1) */
  const rowChanged = (row: number, x?: IEnrollEntry): void => {
    props.setPending(patchDone(pending, row, x));
    setPosted((l) => patchDone(l, row, x));
    clearEnrollTodoCache();
  };

  const doSave = async (): Promise<void> => {
    setSaving(true);
    try {
      if (editing) {
        if (sameEntry(editing, e)) {
          setMsg({ type: MessageBarType.info, text: '고친 내용이 없습니다.' });
          setSaving(false);
          return;
        }
        await store.update(editing, e);
        // 감사 기록에는 학번·이름을 남기지 않는다(감사 파일을 보는 사람이 넓을 수 있음, E-32): 엑셀 행 번호만
        audit('enrollment', '학적변동 고침', 1, `${editing.row}행`);
        rowChanged(editing.row, { ...e });
        done(`${editing.row}행을 고쳤습니다.`);
      } else {
        const row = await store.add(e);
        setCheckRow(store.isUnverified(row) ? row : undefined);
        audit('enrollment', `학적변동 입력(${e.kind})`, 1, `${row}행`);
        clearEnrollTodoCache();
        props.setPending([...pending, { ...e, row }]);
        done(`${e.name} 학생(${e.kind})을 엑셀 ${row}행에 기록했습니다.`);
        // M365 간편 관리센터 담당자(없으면 관리자)에게 계정 할 일을 1:1 채팅으로 알린다(1.89.0). 실패해도 기록은 그대로
        notifyAccountTodo({ ...e })
          .then((n) => n && setMsg((m) => (m && m.type !== MessageBarType.error ? { ...m, text: `${m.text}\n${n}` } : m)))
          .catch(() => undefined);
      }
      props.onChanged();
      reset();
    } catch (err) {
      const w = store.takeWarnings();
      setMsg({ type: MessageBarType.error, text: `엑셀에 쓰지 못했습니다: ${friendlyError(err)}${w.length ? `\n⚠️ ${w.join('\n⚠️ ')}` : ''}` });
    }
    setSaving(false);
  };

  const recheckRow = async (): Promise<void> => {
    if (checkRow === undefined) return;
    const row = checkRow;
    // 기록되지 않은 것으로 나오면 입력 칸을 다시 채우려고 쓴 내용을 먼저 받아 둔다(E-34)
    const wrote = store.unverifiedEntry(row);
    setChecking(true);
    try {
      const r = await store.recheck(row);
      if (r === 'unknown') {
        setMsg({ type: MessageBarType.warning, text: `엑셀 ${row}행을 아직 읽지 못했습니다. 잠시 뒤 다시 눌러 주세요.` });
        return;
      }
      setCheckRow(undefined);
      if (r === 'ok') setMsg({ type: MessageBarType.success, text: `엑셀 ${row}행에 제대로 기록된 것을 확인했습니다.` });
      else {
        audit('enrollment', '학적변동 입력 확인 실패', 0, `${row}행`);
        // 적었던 내용을 입력 칸에 다시 채운다(다른 학생을 적는 중이면 덮지 않음). 기록되지 않았으니 '방금 기록한 학생'에서도 뺀다
        const refill = editing ? undefined : refillAfterRecheck(e, wrote, { ...EMPTY, inDate: today() });
        if (refill) setE(refill);
        if (wrote) props.setPending(pending.filter((x) => !(x.id === wrote.id && x.name === wrote.name && x.kind === wrote.kind)));
        const again = refill ? " 적었던 내용을 입력 칸에 다시 채워 두었으니 확인한 뒤 '저장'을 눌러 주세요." : wrote ? ` 지금 다른 학생을 적는 중이라 입력 칸은 그대로 두었습니다. 그 뒤 ${wrote.id} ${wrote.name} 학생(${wrote.kind})을 다시 기록해 주세요.` : ' 다시 기록해 주세요.';
        setMsg({
          type: MessageBarType.error,
          text: r === 'empty' ? `엑셀 ${row}행이 비어 있어 기록되지 않았습니다.${again}` : `엑셀 ${row}행에는 다른 분이 같은 때 쓴 내용이 있어 이 학생은 기록되지 않았습니다.${again}`
        });
        props.onChanged();
      }
    } finally {
      setChecking(false);
    }
  };

  const saveNow = async (): Promise<void> => {
    setMsg(undefined);
    if (!e.id || !e.name) {
      setMsg({ type: MessageBarType.error, text: '학번과 성명은 꼭 입력해 주세요.' });
      return;
    }
    if (e.reason.length > CELL_MAX - 1) {
      setMsg({ type: MessageBarType.error, text: `세부사유가 너무 깁니다. ${CELL_MAX - 1}자까지 적을 수 있습니다.` });
      return;
    }
    const warns: string[] = [];
    if (idBad) warns.push('학번이 5자리(학년1+반2+번호2) 모양이 아닙니다.');
    if (miss.length) warns.push(`빠진 항목: ${miss.map((f) => FIELD_LABEL[f]).join(', ')}`);
    const st = parseId(e.id) ? findStudent(data.students, e.id) : undefined;
    if (st && !sameStudentName(st, e.name)) warns.push(`명단에서 ${e.id}은(는) '${st.name}' 학생입니다. 학번이나 성명을 확인해 주세요.`);
    const same = dup.filter((d) => d.kind === e.kind && rowDate(d) === rowDate(e));
    if (same.length) warns.push(`같은 학번·구분·날짜의 줄이 이미 있습니다(${same.map((d) => `${d.row}행 ${d.kind} ${d.name}`).join(', ')}).`);
    else if (dup.length) warns.push(`같은 학번의 다른 기록이 있습니다(${dup.map((d) => `${d.kind} ${d.name}`).join(', ')}). 전출 뒤 재입학처럼 맞으면 저장해 주세요.`);
    warns.push(...dateWarnings(e, book.sheet, today()));
    if (
      warns.length &&
      !(await confirm(`${editing ? `${editing.row}행을 고쳐 저장할까요?` : `${e.name} 학생(${e.kind})을 엑셀에 기록할까요?`}\n${warns.map((w) => `• ${w}`).join('\n')}`, '그래도 저장'))
    )
      return;
    await doSave();
  };

  const save = (): Promise<void> => once(saveNow);

  const removeNow = async (): Promise<void> => {
    if (!editing) return;
    if (!(await confirm(`${editing.row}행(${editing.kind} ${editing.name})을 엑셀에서 지울까요? 되돌릴 수 없습니다.\n• 비고 등 다른 칸도 함께 지워집니다(그 줄 전체를 비움).`, '지우기'))) return;
    setSaving(true);
    try {
      await store.update(editing, undefined);
      audit('enrollment', '학적변동 지움', 1, `${editing.row}행`);
      rowChanged(editing.row);
      done(`${editing.row}행을 지웠습니다.`);
      props.onChanged();
      reset();
    } catch (err) {
      store.takeWarnings();
      setMsg({ type: MessageBarType.error, text: `지우지 못했습니다: ${friendlyError(err)}` });
    }
    setSaving(false);
  };

  const remove = (): Promise<void> => once(removeNow);

  const chosen = pending.filter((_, i) => picked[i] !== false);
  const link = featureLink(props.appLink, 'enrollment');
  const html = channelHtml({ head, entries: chosen, extra, appLink: link, appName: props.appName });

  const post = async (): Promise<void> => {
    if (!channel) return;
    setPosting(true);
    setPostMsg(undefined);
    // 누른 바로 그때 채널 권한부터 받는다(주간 계획과 같게, R4C-8). 권한 창에서 멈추면 로그인 쪽이 만든 쉬운 글만 보인다
    try {
      await askChannelConsent(graph);
    } catch (err) {
      setPostMsg({ type: MessageBarType.warning, text: friendlyError(err) });
      setPosting(false);
      return;
    }
    try {
      const r = await postToChannel(graph, channel, html, { title: subject.trim() || undefined, image });
      audit('enrollment', '채널 알림 올림', chosen.length, `${channel.teamName} › ${channel.channelName}`);
      const where = `${channel.teamName} › ${channel.channelName}`;
      const text: Record<string, string> = {
        bannerImage: `${where} 채널에 배경 이미지 알림으로 올렸습니다.`,
        banner: `${where} 채널에 알림으로 올렸습니다.`,
        bannerInlineImage: `${where} 채널에 알림으로 올렸습니다. 배경 이미지는 Teams가 받아 주지 않아 글 안에 그림으로 넣었습니다.`,
        plain: `${where} 채널에 올렸습니다(알림 형식이 거절되어 일반 게시로 올렸습니다).`
      };
      if (r === 'plain' && !subject.trim()) text.plain = `${where} 채널에 올렸습니다.`;
      setPostMsg({ type: MessageBarType.success, text: text[r] });
      setPosted(chosen);
      // 다음 학생 알림에 따라가지 않게 비운다(올리는 사이 고친 말은 남긴다)
      setExtra((x) => (x === extra ? '' : x));
      props.setPending(pending.filter((_, i) => picked[i] === false));
      // 머리말을 바꿨으면 날짜 부분을 {날짜}로 바꿔 저장해 다음에도 쓴다
      const tmpl = head.split(headDate.current).join('{날짜}');
      if (tmpl !== (savedHead || defaultHead().replace(koDate(new Date()), '{날짜}'))) props.saveHead(tmpl).catch(() => undefined);
    } catch (err) {
      const m = (err as Error).message;
      let hint = '';
      if (isStatus(err, 404)) hint = ' 채널이 지워졌거나 이름이 바뀌었을 수 있습니다. 관리자에게 채널을 다시 정해 달라고 해 주세요. (기록한 학생 목록은 그대로 있습니다.)';
      if (/403|Forbidden|denied|consent|Privilege/i.test(m)) {
        // 진단만: 동의 창은 띄우지 않는다(실패 뒤 누르지도 않은 권한 창이 뜨지 않게, R4F-5·R5U-7)
        const scp = await graph.grantedScopes(silentScopes(CHANNEL_SCOPES)).catch(() => [] as string[]);
        const has = scp.some((x) => x.toLowerCase() === 'channelmessage.send');
        hint = has
          ? ' 앱 권한(ChannelMessage.Send)은 있습니다. 이 팀의 구성원인지, 채널이 관리(모더레이션) 중이거나 소유자만 글을 쓸 수 있게 되어 있지 않은지 확인해 주세요.'
          : ` 로그인 토큰에 채널 글쓰기 권한(ChannelMessage.Send)이 없습니다. Entra 앱에 이 위임 권한을 추가하고 관리자 동의를 누른 뒤, 앱을 완전히 닫았다 다시 열어 주세요.${scp.length ? ` (지금 권한: ${scp.join(', ')})` : ''}`;
      }
      // 응답만 끊겼으면 이미 올라갔을 수 있다: 채널을 보고 없을 때만 다시(R3G-1)
      setPostMsg(mayHaveArrived(err) ? { type: MessageBarType.warning, text: CHANNEL_CUT_MSG } : { type: MessageBarType.error, text: `채널에 올리지 못했습니다.${isStatus(err, 404) ? '' : ` ${friendlyError(err)}`}${hint}` });
    }
    setPosting(false);
  };

  const dateInput = (f: 'birth' | 'outDate' | 'inDate', label: string): React.ReactElement => (
    <label className={styles.enField}>
      <span>{label}</span>
      <input type="date" value={e[f]} onChange={(ev) => set({ [f]: ev.target.value } as Partial<IEnrollEntry>)} />
    </label>
  );
  const isIn = IN_KINDS.indexOf(e.kind) >= 0;

  return (
    <div>
      <div className={styles.ccSummary} style={{ marginTop: 0 }}>
        <ExternalLink className={styles.folderBtn} href={book.webUrl}>
          📄 학적변동 엑셀 열기
        </ExternalLink>
        <span className={styles.muted}>기록하는 시트:</span>
        <Dropdown
          selectedKey={sheetPick}
          options={book.sheets.map((n) => ({ key: n, text: n === book.sheet ? `${n} (지금)` : n }))}
          onChange={(_, o) => o && setSheetPick(String(o.key))}
          styles={{ root: { minWidth: 200 } }}
          disabled={switching}
        />
        {sheetPick !== book.sheet && <PrimaryButton text={switching ? '바꾸는 중...' : '이 시트로 바꾸기'} disabled={switching} onClick={doSwitch} />}
      </div>
      {sheetMsg && (
        <MessageBar messageBarType={sheetMsg.type} isMultiline styles={{ root: { marginBottom: 8 } }}>
          {sheetMsg.text}
        </MessageBar>
      )}
      <div className={styles.chatSplit}>
        <div className={styles.pickPanel}>
          <div className={styles.panelTitle}>
            <span className={styles.badge}>1</span> {editing ? `${editing.row}행 고치기` : '학생 입력'}
          </div>
          {/* 저장이 끝나면 칸을 비우므로, 저장하는 동안 다음 학생을 적다 사라지지 않게 잠근다(R4B-3) */}
          <fieldset disabled={saving} aria-busy={saving || undefined} style={{ border: 0, padding: 0, margin: 0, minWidth: 0 }}>
          <div className={styles.segment} style={{ marginBottom: 10 }}>
            {KINDS.map((k) => (
              <button key={k} type="button" className={e.kind === k ? styles.segOn : ''} onClick={() => setKind(k)}>
                {k}
              </button>
            ))}
          </div>
          <div className={styles.enForm}>
            <label className={styles.enField}>
              <span>학번 *</span>
              <input inputMode="numeric" placeholder="예: 10307" value={e.id} onChange={(ev) => setId(ev.target.value)} />
              {parseId(e.id) && <em>{classLabel(e.id)}</em>}
              {idBad && <em className={styles.badText}>5자리로 입력</em>}
            </label>
            <label className={styles.enField}>
              <span>성명 *</span>
              <input value={e.name} onChange={(ev) => setName(ev.target.value)} />
              {sameName.length > 1 && (
                <span className={styles.enPick}>
                  같은 이름 {sameName.length}명:{' '}
                  {sameName.map((st) => {
                    const id = studentId(st);
                    return (
                      <button key={id} type="button" className={`${styles.pillBtn} ${e.id === id ? styles.pillOn : ''}`} onClick={() => pickStudent(id)}>
                        {id}
                      </button>
                    );
                  })}
                </span>
              )}
            </label>
            {dateInput('birth', '생년월일')}
            <label className={styles.enField}>
              <span>전(학교)</span>
              <input value={e.from} placeholder={isIn ? '예: 동화고' : ''} onChange={(ev) => set({ from: ev.target.value })} />
            </label>
            <label className={styles.enField}>
              <span>현(학교){e.kind === '전출' ? ' *' : ''}</span>
              <input value={e.to} placeholder={e.kind === '전출' ? '예: 상문고' : ''} onChange={(ev) => set({ to: ev.target.value })} />
            </label>
            {dateInput('outDate', `전출일자(자퇴일자)${OUT_KINDS.indexOf(e.kind) >= 0 ? ' *' : ''}`)}
            {dateInput('inDate', `전입일자${isIn ? ' *' : ''}`)}
            <label className={styles.enField}>
              <span>세부사유</span>
              <input list="enReasons" maxLength={CELL_MAX - 1} value={e.reason} onChange={(ev) => set({ reason: ev.target.value })} />
              <datalist id="enReasons">
                {REASONS.map((r) => (
                  <option key={r} value={r} />
                ))}
              </datalist>
            </label>
            <label className={styles.enField}>
              <span>담임교사</span>
              <input value={e.teacher} onChange={(ev) => set({ teacher: ev.target.value })} />
            </label>
            <label className={styles.enCheck}>
              <input type="checkbox" checked={!!e.neis} onChange={(ev) => set({ neis: ev.target.checked ? '완료' : '' })} /> 나이스 처리 완료
            </label>
          </div>
          </fieldset>
          {(miss.length > 0 || dup.length > 0) && (e.id || e.name) && (
            <p className={styles.muted} style={{ margin: '8px 0 0' }}>
              {miss.length > 0 && <>⚠️ 엑셀 기준 빠진 항목: {miss.map((f) => FIELD_LABEL[f]).join(', ')}. </>}
              {dup.length > 0 && <>⚠️ 같은 학번이 이미 있습니다.</>}
            </p>
          )}
          {msg && (
            <MessageBar messageBarType={msg.type} isMultiline styles={{ root: { marginTop: 8 }, text: { whiteSpace: 'pre-line' } }}>
              {msg.text}
            </MessageBar>
          )}
          {checkRow !== undefined && (
            <MessageBar
              messageBarType={MessageBarType.warning}
              isMultiline
              styles={{ root: { marginTop: 8 } }}
              actions={<DefaultButton text={checking ? '확인하는 중...' : `${checkRow}행 다시 확인`} disabled={checking} onClick={recheckRow} />}
            >
              확인 필요: 엑셀 {checkRow}행에 썼지만 저장됐는지 아직 확인하지 못했습니다.
            </MessageBar>
          )}
          <div className={styles.composeSend} style={{ marginTop: 12 }}>
            <PrimaryButton text={saving ? '엑셀에 쓰는 중...' : editing ? '고친 내용 저장' : '엑셀에 기록'} disabled={saving} onClick={save} />
            {editing && <DefaultButton text="고치기 그만" disabled={saving} onClick={reset} />}
            {editing && <DefaultButton text="🗑️ 이 줄 지우기" disabled={saving} onClick={remove} />}
          </div>
        </div>

        <div className={styles.composePanel}>
          <div className={styles.panelTitle}>
            <span className={styles.badge}>2</span> 채널에 알리기
            <span className={styles.spacer} />
            {channel && <span className={styles.roleTag}>📢 {channel.teamName} › {channel.channelName}</span>}
          </div>
          {!channel && (
            <MessageBar messageBarType={MessageBarType.warning} isMultiline>
              알림을 올릴 채널이 아직 없습니다. {props.admin ? "위의 '📢 채널 정하기'로 채널을 골라 주세요." : '관리자에게 채널을 정해 달라고 해 주세요.'}
            </MessageBar>
          )}
          {pending.length === 0 ? (
            <p className={styles.muted}>왼쪽에서 학생을 기록하면 여기에 모입니다. 다 입력한 뒤 한 번에 알려 주세요.</p>
          ) : (
            <>
              <p className={styles.muted} style={{ margin: '0 0 6px' }}>
                이번에 기록한 학생(채널에는 이름 없이 건수만 올라갑니다)
              </p>
              <div className={styles.enPending}>
                {pending.map((p, i) => (
                  <label key={i} className={styles.enCheck}>
                    <input
                      type="checkbox"
                      checked={picked[i] !== false}
                      onChange={(ev) => setPicked(pending.map((_, j) => (j === i ? ev.target.checked : picked[j] !== false)))}
                    />
                    {p.kind} · {classLabel(p.id) || p.id} {p.name}
                  </label>
                ))}
              </div>
            </>
          )}
          <TextField label="알림 제목(배너)" value={subject} onChange={(_, v) => setSubject(v || '')} />
          <div
            {...dropProps}
            className={`${styles.drop} ${styles.dropSmall} ${imgOver ? styles.active : ''}`}
            style={{ margin: '8px 0 4px', display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap', justifyContent: 'flex-start' }}
          >
            <span style={{ fontWeight: 600 }}>🖼️ 배경 이미지(선택)</span>
            <span className={styles.muted}>그림을 여기로 끌어다 놓거나</span>
            <label className={styles.enBtn}>
              {image ? '다른 그림 고르기' : '그림 고르기'}
              <input
                type="file"
                accept="image/*"
                style={{ display: 'none' }}
                onChange={(ev) => {
                  const f = ev.target.files && ev.target.files[0];
                  ev.target.value = '';
                  loadImage(f || undefined).catch(() => undefined);
                }}
              />
            </label>
            {image && (
              <>
                <span className={styles.muted}>{image.name}</span>
                <button type="button" className={styles.enBtn} onClick={() => setImage(undefined)}>
                  ✕ 빼기
                </button>
              </>
            )}
          </div>
          {image && !subject.trim() && (
            <p className={styles.badText} style={{ margin: '4px 0' }}>
              배경 그림은 알림 제목이 있어야 들어갑니다. 제목을 적어 주세요.
            </p>
          )}
          <TextField label="첫 줄" value={head} onChange={(_, v) => setHead(v || '')} />
          <TextField label="덧붙일 말(선택)" multiline autoAdjustHeight value={extra} onChange={(_, v) => setExtra(v || '')} />
          <div className={styles.muted} style={{ marginTop: 12 }}>
            미리보기
          </div>
          <div className={styles.chatBubble}>
            {subject.trim() && (
              <div
                {...dropProps}
                title="그림을 끌어다 놓으면 배경 이미지가 됩니다"
                style={{
                  outline: imgOver ? '2px dashed #28609f' : undefined,
                  background: image ? `center / cover no-repeat url(${image.dataUrl})` : 'linear-gradient(135deg,#3872b8,#28609f)',
                  color: '#fff',
                  textShadow: image ? '0 1px 4px rgba(0,0,0,.7)' : undefined,
                  borderRadius: 14,
                  padding: '28px 14px',
                  fontWeight: 700,
                  fontSize: 18,
                  marginBottom: 8
                }}
              >
                {subject}
              </div>
            )}
            <div dangerouslySetInnerHTML={{ __html: html }} />
          </div>
          {postMsg && (
            <MessageBar messageBarType={postMsg.type} isMultiline styles={{ root: { marginTop: 8 } }}>
              {postMsg.text}
            </MessageBar>
          )}
          <div className={styles.composeSend} style={{ marginTop: 12 }}>
            <PrimaryButton
              text={posting ? '올리는 중...' : '📢 채널에 알림 올리기'}
              disabled={!channel || posting || !head.trim() || chosen.length === 0}
              onClick={post}
            />
          </div>
          {(chosen.length > 0 || posted.length > 0) && (
            <EnrollChatNotify key={(chosen.length ? chosen : posted).map((x) => x.id).join(',')} {...props} entries={chosen.length ? chosen : posted} extra={chatExtra} setExtra={setChatExtra} />
          )}
        </div>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------- 담임·교과 선생님께 1:1 알림

function EnrollChatNotify(props: IProps & { entries: IEnrollDone[]; chatSent: { [k: string]: boolean }; setChatSent: (m: { [k: string]: boolean }) => void; extra: string; setExtra: React.Dispatch<React.SetStateAction<string>> }): React.ReactElement {
  const { data, graph, config, entries, extra, setExtra } = props;
  const [open, setOpen] = React.useState(false);
  const [teachers, setTeachers] = React.useState<ITeacher[] | undefined>();
  const [off, setOff] = React.useState<{ [k: string]: boolean }>({});
  const [sending, setSending] = React.useState(false);
  useLeaveGuard(sending);
  const [result, setResult] = React.useState<{ type: MessageBarType; text: string } | undefined>();
  const myName = shortName(data.me.displayName);
  const myMail = (data.me.mail || data.me.userPrincipalName || '').toLowerCase();
  React.useEffect(() => {
    if (!open || teachers) return;
    loadTeacherList(graph, teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail), data.me.userPrincipalName)
      .then(setTeachers)
      .catch(() => setTeachers([]));
  }, [open]);
  const list = enrollRecipients(entries, data.homerooms, data.timetable, homonymLinks(data.settings), teachers && teachers.length ? teachers : undefined);
  /** 수강 명단에서 (학번·이름으로) 찾지 못해 교과 선생님을 모르는 학생(새로 들어온 학생은 담임만 받는 것이 보통이라 뺀다) */
  const noCourse = entries.filter((e) => IN_KINDS.indexOf(e.kind) < 0 && notEnrolled(data.timetable, e)).map((e) => e.name);
  const hom = appHomonyms(data);
  /** 이름(·이메일)으로 학교 계정 찾기: 이메일이 있으면 그것, 없으면 이름이 한 분만 맞을 때(같은 이름 선생님인데 누구인지 모르면 찾지 않음) */
  const resolve = (r: IEnrollRecipient): ITeacher | undefined => {
    if (!teachers || r.unknown) return undefined;
    if (r.email) {
      const t = teachers.find((x) => x.email.toLowerCase() === r.email!.toLowerCase());
      if (t) return t;
    }
    const same = teachers.filter((x) => sameName(r.name, x.name, hom));
    return same.length === 1 ? same[0] : undefined;
  };
  const k = (r: IEnrollRecipient): string => (r.email || r.name).toLowerCase();
  /** 이미 보낸 학생 줄(다시 눌러도, 학생을 더 기록해도 같은 안내가 두 번 가지 않게) */
  const whoOf = (r: IEnrollRecipient): string => {
    const t = resolve(r);
    return t ? t.email : r.email || r.name;
  };
  const left = (r: IEnrollRecipient): IEnrollRecipient | undefined => unsentOf(r, props.chatSent, whoOf(r));
  const [ask, askEl] = useConfirm();
  /** 응답이 끊겨 이미 받았을 수 있는 학생 줄(다시 보내기 전에 묻는다, R3G-1). '보냄'과 같은 목록에 '?'를 앞에 붙여 적어, 화면을 옮겼다 와도 남는다 */
  const maybeKey = (e: IEnrollEntry, mail: string): string => `?${sentKeyOf(e, mail)}`;
  const isMaybe = (r: IEnrollRecipient): boolean => {
    const l = left(r);
    return !!l && l.items.some((x) => props.chatSent[maybeKey(x.entry, whoOf(r))]);
  };
  const send = async (): Promise<void> => {
    // 같은 이름 선생님께 함께 가는 줄이 있으면 보내기 전에 알린다(C3)
    const going = list.filter((r) => !off[k(r)] && !!left(r) && !!resolve(r));
    const q = enrollSendConfirm(going);
    if (q && !(await ask(q, '보내기'))) return;
    const unsure = going.filter(isMaybe).map((r) => r.name);
    if (unsure.length && !(await ask(maybeAskText(unsure), '그래도 보내기'))) return;
    setSending(true);
    setResult(undefined);
    let ok = 0;
    let self = false;
    let cut = false;
    const failed: string[] = [];
    const nowSent = { ...props.chatSent };
    for (const all of list) {
      const r = left(all);
      if (off[k(all)] || !r) continue;
      const t = resolve(r);
      if (!t) {
        failed.push(`${r.name}(${r.unknown ? '같은 이름 선생님, 누구인지 모름' : '계정 못 찾음'})`);
        continue;
      }
      if (t.email.toLowerCase() === myMail) {
        self = true;
        continue;
      }
      try {
        await graph.sendOneOnOne(data.me.id, t.id, enrollChatHtml(r, { appName: props.appName, appLink: featureLink(props.appLink, 'enrollment'), byName: myName, extra }));
        ok++;
        r.items.forEach((x) => (nowSent[sentKeyOf(x.entry, t.email)] = true));
      } catch (e) {
        failed.push(`${r.name}(${chatFailText(e)})`);
        if (mayHaveArrived(e)) {
          cut = true;
          r.items.forEach((x) => (nowSent[maybeKey(x.entry, t.email)] = true));
        }
      }
    }
    props.setChatSent(nowSent);
    // 모두 갔으면 비운다(다음 학생 알림에 따라가지 않게)
    if (ok && !failed.length) setExtra((x) => (x === extra ? '' : x));
    audit('enrollment', '담임·교과 선생님께 알림', ok, `학적변동 ${entries.length}건(${Array.from(new Set(entries.map((e) => e.kind))).join(', ')})`);
    setResult(
      failed.length
        ? { type: MessageBarType.warning, text: `${ok}분께 보냈습니다. 보내지 못한 분: ${failed.join(', ')}${cut ? '. 이미 갔을 수 있는 분은 Teams 채팅에서 확인해, 받았으면 체크를 빼고 다시 보내 주세요.' : ''}` }
        : ok
          ? { type: MessageBarType.success, text: `${ok}분께 1:1 채팅으로 보냈습니다.` }
          : { type: MessageBarType.info, text: self ? '보낼 분이 없습니다(받는 분이 본인뿐입니다).' : '보낼 분이 없습니다.' }
    );
    setSending(false);
  };
  return (
    <div style={{ marginTop: 16, paddingTop: 12, borderTop: '1px dashed var(--rs-border)' }}>
      {!open ? (
        <button type="button" className={styles.pillBtn} style={{ marginLeft: 0 }} onClick={() => setOpen(true)}>
          👥 담임·교과 선생님께 1:1로도 알리기
        </button>
      ) : (
        <>
          <div style={{ fontWeight: 700, marginBottom: 4 }}>👥 담임·교과 선생님께 1:1 알림</div>
          <p className={styles.muted} style={{ margin: '0 0 6px' }}>
            고른 학생의 반 담임과, 그 학생이 듣는 수업의 선생님께 학생 이름이 들어간 안내를 한 분씩 보냅니다(채널 알림과 따로).
          </p>
          {!teachers && <Spinner size={SpinnerSize.small} label="선생님 계정을 찾는 중..." />}
          {teachers && (
            <div className={styles.enPending}>
              {list.length === 0 && (
                <span className={styles.muted}>알릴 선생님을 찾지 못했습니다(담임 명단·수업 명단에 없음). 학년이 바뀌는 때에는 새 학번이 명단에 아직 없을 수 있습니다.</span>
              )}
              {list.map((r) => {
                const t = resolve(r);
                return (
                  <label key={k(r)} className={styles.enCheck} style={{ flexWrap: 'wrap' }} title={(left(r) || r).items.map((x) => `${x.entry.name}: ${x.why}`).join('\n')}>
                    <input
                      type="checkbox"
                      checked={!off[k(r)] && !!t && !!left(r)}
                      disabled={!t || !left(r)}
                      onChange={(ev) => setOff({ ...off, [k(r)]: !ev.target.checked })}
                    />
                    {r.name} <span className={styles.muted}>· {Array.from(new Set(r.items.map((x) => (x.why === '담임' ? '담임' : '교과')))).join('·')}</span>
                    {enrollSharedShown(r) && t && (
                      <>
                        {' '}
                        <span className={styles.roleTag} title={HOMONYM_SHARED_MSG} style={{ whiteSpace: 'nowrap' }}>
                          {HOMONYM_TAG}
                        </span>
                        {/* 이메일은 아래 줄로 따로(길어도 줄이 들쭉날쭉하지 않게, 4회차 D) */}
                        <span className={styles.muted} style={{ flexBasis: '100%', paddingLeft: 22, overflowWrap: 'anywhere', minWidth: 0 }}>
                          {t.email}
                        </span>
                      </>
                    )}
                    {!t && <span className={styles.muted}> ({r.unknown ? '같은 이름 선생님, 누구인지 모름' : '계정 못 찾음'})</span>}
                    {!left(r) && <span className={styles.muted}> ✓ 보냄</span>}
                  </label>
                );
              })}
            </div>
          )}
          {teachers && noCourse.length > 0 && (
            <p className={styles.muted} style={{ margin: '6px 0 0' }}>
              수강 명단에서 {noCourse.join(', ')} 학생을 찾지 못해(번호나 이름이 다름) 교과 선생님은 넣지 않았습니다. 필요하면 따로 알려 주세요.
            </p>
          )}
          {teachers && list.some(enrollSharedShown) && (
            <p className={styles.muted} style={{ margin: '6px 0 0' }}>
              {HOMONYM_TAG}: 기본 이름만 적힌 수업은 같은 이름 선생님 모두에게 갑니다. 아닌 분은 끄고 보내 주세요.
            </p>
          )}
          {teachers && list.some((r) => r.unknown) && (
            <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 8 } }}>
              같은 이름 선생님이 있어 누구인지 모르는 분께는 보내지 않습니다. {HOMONYM_GUIDE} 담임 명단에 이메일이 없으면 관리자가 관리 › 같은 이름 선생님에서 계정을 연결합니다.
            </MessageBar>
          )}
          <TextField label="덧붙일 말(선택)" multiline autoAdjustHeight value={extra} onChange={(_, v) => setExtra(v || '')} />
          {result && (
            <MessageBar messageBarType={result.type} isMultiline styles={{ root: { marginTop: 8 } }}>
              {result.text}
            </MessageBar>
          )}
          <div className={styles.composeSend} style={{ marginTop: 8 }}>
            {askEl}
            <PrimaryButton text={sending ? '보내는 중...' : '👥 1:1 채팅 보내기'} disabled={sending || !teachers || !list.some((r) => !off[k(r)] && !!left(r) && !!resolve(r))} onClick={send} />
          </div>
        </>
      )}
    </div>
  );
}

// ---------------------------------------------------------------- 채널 고르기

export function ChannelPicker(props: {
  graph: Graph;
  initial?: IChannelRef;
  onSave: (ch: IChannelRef) => Promise<void>;
  onDismiss: () => void;
  /** 창 안내 글(기본: 학적변동 알림) */
  subText?: string;
}): React.ReactElement {
  const [teams, setTeams] = React.useState<{ id: string; displayName: string }[] | undefined>();
  const [teamId, setTeamId] = React.useState(props.initial ? props.initial.teamId : '');
  const [channels, setChannels] = React.useState<{ id: string; displayName: string }[] | undefined>();
  const [channelId, setChannelId] = React.useState(props.initial ? props.initial.channelId : '');
  const [err, setErr] = React.useState<string | undefined>();
  const [saving, setSaving] = React.useState(false);
  useLeaveGuard(saving);

  React.useEffect(() => {
    listMyTeams(props.graph)
      .then(setTeams)
      .catch((e) => setErr(`팀 목록을 읽지 못했습니다: ${friendlyError(e)}`));
  }, [props.graph]);
  React.useEffect(() => {
    // 팀을 바로 다시 고르면 늦게 온 앞 팀의 채널은 버린다(앞 팀 채널이 새 팀 채널로 저장되지 않게)
    let live = true;
    setChannels(undefined);
    if (!teamId) return undefined;
    listChannels(props.graph, teamId)
      .then((l) => live && setChannels(l))
      .catch((e) => live && setErr(`채널 목록을 읽지 못했습니다: ${friendlyError(e)}`));
    return () => {
      live = false;
    };
  }, [props.graph, teamId]);

  const team = teams && teams.find((t) => t.id === teamId);
  const ch = channels && channels.find((c) => c.id === channelId);

  return (
    <Dialog
      hidden={false}
      onDismiss={() => !saving && props.onDismiss()}
      dialogContentProps={{ type: DialogType.normal, title: '알림 채널 정하기', subText: props.subText || '학적변동 알림을 올릴 Teams 팀과 채널을 고릅니다. 입력 담당 선생님이 그 팀의 구성원이어야 글을 올릴 수 있습니다.' }}
      modalProps={{ isBlocking: true, className: styles.reqDialog }}
      minWidth={360}
    >
      {err && <MessageBar messageBarType={MessageBarType.error} isMultiline>{err}</MessageBar>}
      {!teams && !err && <Spinner label="내 팀 목록을 읽는 중..." />}
      {teams && (
        <Dropdown
          label="팀"
          selectedKey={teamId || undefined}
          placeholder="팀 고르기"
          options={teams.map((t) => ({ key: t.id, text: t.displayName }))}
          onChange={(_, o) => {
            if (!o) return;
            setTeamId(String(o.key));
            setChannelId('');
          }}
        />
      )}
      {teamId && !channels && !err && <Spinner label="채널 목록을 읽는 중..." />}
      {channels && (
        <Dropdown
          label="채널"
          selectedKey={channelId || undefined}
          placeholder="채널 고르기"
          options={channels.map((c) => ({ key: c.id, text: c.displayName }))}
          onChange={(_, o) => o && setChannelId(String(o.key))}
        />
      )}
      <DialogFooter>
        <PrimaryButton
          text={saving ? '저장 중...' : '저장'}
          disabled={!team || !ch || saving}
          onClick={async () => {
            if (!team || !ch) return;
            setSaving(true);
            try {
              await props.onSave({ teamId: team.id, teamName: team.displayName, channelId: ch.id, channelName: ch.displayName });
            } catch (e) {
              setErr(`저장하지 못했습니다: ${friendlyError(e)}`);
            } finally {
              setSaving(false);
            }
          }}
        />
        <DefaultButton text="취소" disabled={saving} onClick={props.onDismiss} />
      </DialogFooter>
    </Dialog>
  );
}
