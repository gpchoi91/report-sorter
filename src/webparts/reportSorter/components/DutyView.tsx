import * as React from 'react';
import {
  Checkbox,
  ChoiceGroup,
  ComboBox,
  DefaultButton,
  Dialog,
  DialogFooter,
  DialogType,
  Dropdown,
  IComboBoxOption,
  Link,
  MessageBar,
  MessageBarType,
  Pivot,
  PivotItem,
  PrimaryButton,
  Spinner,
  SpinnerSize,
  TextField
} from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { DEFAULT_CONFIG, IAppConfig, IAppData, IAppSettings, adminList, isAdmin, saveSettingsAs, IPerson } from '../services/config';
import { Graph } from '../services/graph';
import { shortName } from '../services/classify';
import { ITeacher, loadTeacherList, teacherSource } from '../services/teachers';
import { sameTeacher } from '../services/timetable';
import { featureLink } from '../services/enrollment';
import { isoDate, isoMonth } from '../services/dates';
import { audit } from '../services/audit';
import { saveBlob, XLSX_TYPE } from '../services/download';
import {
  DUTY_FILE,
  DUTY_KINDS,
  DutyStore,
  IDutyBook,
  IDutyDay,
  IDutyKind,
  IDutyRequest,
  IDutyTeacher,
  IMyDuty,
  addDays,
  dayLabel,
  decisionHtml,
  dowOf,
  dutiesOf,
  dutyManagers,
  emailOf,
  isDutyManager,
  kindOf,
  kindOfSlot,
  lastBefore,
  monthRange,
  newRequestId,
  nextWeek,
  noticeHtml,
  requestHtml,
  rotate,
  shiftMonth,
  splitNames,
  weekdays
} from '../services/duty';
import { buildDutyTemplate } from '../services/dutyBook';
import { REMIND_COLUMNS, REMIND_LIST } from '../services/classChange';
import { ManagerPicker } from './ManagerPicker';
import { Segment } from './LookupView';
import { Guide } from './Guide';
import { useConfirm } from './Confirm';

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  appName: string;
  appLink?: string;
  onSettings: (s: IAppSettings) => void;
}

type Tab = 'mine' | 'table' | 'requests' | 'plan' | 'notice';

/** 이 화면에서 함께 쓰는 값 */
interface ICtx extends IProps {
  store: DutyStore;
  book: IDutyBook;
  teachers: ITeacher[] | undefined;
  myName: string;
  admin: boolean;
  /** 내가 맡은 지도(관리자는 모두) */
  myKinds: IDutyKind[];
  today: string;
  refresh: () => void;
  /** 이름(·이메일) → 앱 선생님 명단의 선생님 */
  findTeacher: (name: string, email?: string) => ITeacher | undefined;
  /** 1:1 채팅(나 자신이면 건너뜀). 보냈으면 true */
  chat: (name: string, email: string | undefined, html: string) => Promise<boolean>;
  link?: string;
}

const now = (): string => {
  const d = new Date();
  const p = (n: number): string => String(n).padStart(2, '0');
  return `${isoDate(d)} ${p(d.getHours())}:${p(d.getMinutes())}`;
};

export function DutyView(props: IProps): React.ReactElement {
  const { data, graph, config } = props;
  const store = React.useMemo(() => new DutyStore(graph, data.settingsLoc), [graph, data.settingsLoc]);
  const [book, setBook] = React.useState<IDutyBook | null | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [teachers, setTeachers] = React.useState<ITeacher[] | undefined>();
  const [tab, setTab] = React.useState<Tab>('mine');
  const [editKind, setEditKind] = React.useState<IDutyKind | undefined>();
  const [note, setNote] = React.useState<string | undefined>();
  const myName = shortName(data.me.displayName);
  const admin = isAdmin(config, data);
  const myKinds = DUTY_KINDS.filter((k) => isDutyManager(config, data, myName, k.key));
  const today = isoDate();

  const load = React.useCallback(() => {
    setErr(undefined);
    store
      .load()
      .then((b) => setBook(b || null))
      .catch((e: Error) => setErr(e.message));
  }, [store]);
  React.useEffect(load, [load]);
  React.useEffect(() => {
    loadTeacherList(graph, teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail), data.me.userPrincipalName)
      .then(setTeachers)
      .catch(() => setTeachers([]));
  }, [graph, config, data.settings.teacherSource]);

  const findTeacher = (name: string, email?: string): ITeacher | undefined => {
    const list = teachers || [];
    const mail = (email || (book ? emailOf(name, book.teachers, list) : '') || '').toLowerCase();
    if (mail) {
      const t = list.find((x) => x.email.toLowerCase() === mail);
      if (t) return t;
    }
    const same = list.filter((x) => sameTeacher(name, x.name));
    return same.length === 1 ? same[0] : undefined;
  };
  const chat = async (name: string, email: string | undefined, html: string): Promise<boolean> => {
    const t = findTeacher(name, email);
    if (!t) throw new Error(`${name} 선생님 계정을 찾지 못했습니다`);
    if (t.id === data.me.id) return false;
    await graph.sendOneOnOne(data.me.id, t.id, html);
    return true;
  };

  if (err)
    return (
      <MessageBar messageBarType={MessageBarType.error} isMultiline>
        당번표를 읽지 못했습니다: {err} <Link onClick={load}>다시 시도</Link>
      </MessageBar>
    );
  if (book === undefined) return <Spinner size={SpinnerSize.large} label="당번표를 불러오는 중..." />;

  const head = (
    <div className={styles.lookupHead}>
      <div>
        <h2 className={styles.sectionTitle}>🦺 지도 당번</h2>
        <p className={styles.muted}>
          {DUTY_KINDS.map((k) => {
            const m = dutyManagers(data.settings, k.key);
            return `${k.icon} ${k.name} 담당: ${m.length ? m.map((p) => p.name).join(', ') : '관리자'}`;
          }).join('  ·  ')}
        </p>
      </div>
      <div className={styles.detailBtns}>
        {book && myKinds.length > 0 && (
          <a className={styles.pillBtn} href={book.webUrl} target="_blank" rel="noreferrer">
            📗 당번표 엑셀 열기
          </a>
        )}
        <button type="button" className={styles.pillBtn} onClick={load}>
          🔄 새로 고침
        </button>
      </div>
    </div>
  );

  if (book === null)
    return (
      <div>
        {head}
        <NoBook {...props} store={store} teachers={teachers} canCreate={myKinds.length > 0} onCreated={load} />
      </div>
    );

  const ctx: ICtx = {
    ...props,
    store,
    book,
    teachers,
    myName,
    admin,
    myKinds,
    today,
    // 엑셀에 쓴 뒤 저장소가 가진 최신 내용으로 다시 그린다
    refresh: () => setBook(store.book ? { ...store.book } : null),
    findTeacher,
    chat,
    link: featureLink(props.appLink, 'duty')
  };
  const pending = book.requests.filter((r) => r.status === '대기' && myKinds.some((k) => kindOf(r.kind) === k || kindOfSlot(r.slot) === k));

  return (
    <div>
      {head}
      {note && (
        <MessageBar messageBarType={MessageBarType.info} onDismiss={() => setNote(undefined)}>
          {note}
        </MessageBar>
      )}
      <Guide title="지도 당번은 이렇게 씁니다">
        <ul>
          <li>
            <b>내 당번</b>에서 앞으로 설 날을 보고, 사정이 생기면 <b>변경 요청</b>을 보냅니다. 요청은 그 지도의 담당 선생님께 채팅으로 가고, 담당자가 수락하면 당번표가 바뀌고 거절하면 그대로입니다.
          </li>
          <li>
            <b>당번표</b>에서 달별 전체 당번을 봅니다. 노란 줄이 오늘, 파란 칸이 선생님 당번입니다.
          </li>
          {myKinds.length > 0 && (
            <li>
              담당자는 <b>변경 요청 처리</b>, <b>당번 정하기</b>(순번대로 한 번에 채우기), <b>안내 보내기</b>(당번 선생님께 1:1 채팅) 탭을 씁니다. 당번표는 앱 설정 폴더의 <b>{DUTY_FILE}</b>이고 엑셀에서 직접 고쳐도 됩니다.
            </li>
          )}
        </ul>
      </Guide>
      {myKinds.length > 0 && (
        <div className={styles.ccSummary}>
          {myKinds.map((k) => (
            <button key={k.key} type="button" className={styles.pillBtn} style={{ marginLeft: 0 }} onClick={() => setEditKind(k)}>
              {k.icon} {k.name} 담당자 바꾸기
            </button>
          ))}
        </div>
      )}
      <Pivot selectedKey={tab} onLinkClick={(i) => i && setTab(i.props.itemKey as Tab)} headersOnly>
        <PivotItem itemKey="mine" headerText="내 당번" />
        <PivotItem itemKey="table" headerText="당번표" />
        {myKinds.length > 0 && <PivotItem itemKey="requests" headerText="변경 요청 처리" itemCount={pending.length || undefined} />}
        {myKinds.length > 0 && <PivotItem itemKey="plan" headerText="당번 정하기" />}
        {myKinds.length > 0 && <PivotItem itemKey="notice" headerText="안내 보내기" />}
      </Pivot>
      <div style={{ marginTop: 12 }}>
        {tab === 'mine' && <MineTab {...ctx} />}
        {tab === 'table' && <TableTab {...ctx} />}
        {tab === 'requests' && myKinds.length > 0 && <RequestsTab {...ctx} />}
        {tab === 'plan' && myKinds.length > 0 && <PlanTab {...ctx} />}
        {tab === 'notice' && myKinds.length > 0 && <NoticeTab {...ctx} />}
      </div>
      {editKind && (
        <ManagerPicker
          graph={graph}
          data={data}
          config={config}
          appName={props.appName}
          appLink={props.appLink}
          settingsKey={`duty.managers.${editKind.key}`}
          role={`${editKind.name} 담당자`}
          current={dutyManagers(data.settings, editKind.key)}
          apply={(s, l) => ({ ...s, duty: { ...(s.duty || {}), managers: { ...((s.duty && s.duty.managers) || {}), [editKind.key]: l } } })}
          onSettings={props.onSettings}
          onNotified={(r) => setNote(`새로 들어온 ${r.sent}명에게 채팅으로 알렸습니다.${r.failed.length ? ` (못 보냄: ${r.failed.join(', ')})` : ''}`)}
          onDismiss={() => setEditKind(undefined)}
        />
      )}
    </div>
  );
}

// ---------------------------------------------------------------- 파일이 없을 때

function NoBook(props: IProps & { store: DutyStore; teachers: ITeacher[] | undefined; canCreate: boolean; onCreated: () => void }): React.ReactElement {
  const [busy, setBusy] = React.useState(false);
  const [err, setErr] = React.useState<string | undefined>();
  const list = (): IDutyTeacher[] => (props.teachers || []).map((t) => ({ name: t.name, email: t.email }));
  const create = async (): Promise<void> => {
    setBusy(true);
    setErr(undefined);
    try {
      await props.store.create(await buildDutyTemplate(list()));
      audit('duty', '당번표 엑셀 만들기');
      props.onCreated();
    } catch (e) {
      setErr((e as Error).message);
    } finally {
      setBusy(false);
    }
  };
  if (!props.canCreate)
    return (
      <MessageBar messageBarType={MessageBarType.info}>아직 당번표가 준비되지 않았습니다. 담당 선생님이 당번을 정하면 여기에 보입니다.</MessageBar>
    );
  return (
    <div className={styles.section}>
      <h3 className={styles.h3}>당번표 엑셀이 아직 없습니다</h3>
      <p>
        앱 설정 폴더에 <b>{DUTY_FILE}</b>을 만듭니다. 평일 날짜가 미리 들어 있고(이번 달부터 다음 학년도 2월까지), 자리 칸에서 선생님 이름을 고를 수 있으며, 선생님별 당번 횟수를 자동으로 셉니다.
      </p>
      <ul className={styles.muted} style={{ fontSize: 13 }}>
        <li>당번표: 날짜 · 요일 · 경건반 1~3 · 중식지도 1~2 · 정문 · 상생문 · 비고</li>
        <li>선생님: 이름 · 이메일 · 지도별 횟수(지금 선생님 명단 {props.teachers ? `${props.teachers.length}명` : '불러오는 중'}으로 채움)</li>
        <li>변경 요청: 앱이 요청과 수락·거절을 기록</li>
      </ul>
      {err && <MessageBar messageBarType={MessageBarType.error}>{err}</MessageBar>}
      <div className={styles.ccSummary}>
        <PrimaryButton text={busy ? '만드는 중...' : '당번표 엑셀 만들기'} disabled={busy || !props.teachers} onClick={create} />
        <DefaultButton
          text="서식만 내려받기"
          disabled={!props.teachers}
          onClick={async () => saveBlob(new Blob([await buildDutyTemplate(list())], { type: XLSX_TYPE }), DUTY_FILE)}
        />
      </div>
    </div>
  );
}

// ---------------------------------------------------------------- 내 당번

function statusTag(s: string): React.ReactElement {
  const c = s === '대기' ? styles.roleOriginal : s === '수락' ? styles.roleHomeroom : '';
  return <span className={`${styles.roleTag} ${c}`}>{s === '대기' ? '처리 기다리는 중' : s}</span>;
}

function howText(r: Pick<IDutyRequest, 'to' | 'swapDate'>): string {
  if (!r.to) return '담당자가 정함';
  return r.swapDate ? `${r.to} 선생님 ${dayLabel(r.swapDate)} 당번과 맞바꾸기` : `${r.to} 선생님이 대신`;
}

function MineTab(ctx: ICtx): React.ReactElement {
  const { book, myName, today } = ctx;
  const [ask, askEl] = useConfirm();
  const [target, setTarget] = React.useState<IMyDuty | undefined>();
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const mine = dutiesOf(book.days, myName, today);
  const past = dutiesOf(book.days, myName).filter((d) => d.date < today);
  const mail = (ctx.data.me.mail || ctx.data.me.userPrincipalName || '').toLowerCase();
  const myReqs = book.requests
    .filter((r) => (r.fromEmail ? r.fromEmail.toLowerCase() === mail : sameTeacher(r.from, myName)))
    .slice()
    .reverse();
  const pendingOf = (d: IMyDuty): IDutyRequest | undefined => myReqs.find((r) => r.status === '대기' && r.date === d.date && r.slot === d.slot);

  const cancel = async (r: IDutyRequest): Promise<void> => {
    if (!(await ask(`${dayLabel(r.date)} ${r.kind} 변경 요청을 취소할까요?`, '요청 취소'))) return;
    try {
      await ctx.store.cancel(r, myName, now());
      audit('duty', '변경 요청 취소');
      setMsg({ ok: true, text: '요청을 취소했습니다.' });
      ctx.refresh();
    } catch (e) {
      setMsg({ ok: false, text: (e as Error).message });
    }
  };

  return (
    <div>
      {askEl}
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} onDismiss={() => setMsg(undefined)} isMultiline>
          {msg.text}
        </MessageBar>
      )}
      <div className={styles.section}>
        <h3 className={styles.h3}>앞으로 설 당번 {mine.length > 0 && <span className={styles.countPill}>{mine.length}</span>}</h3>
        {!mine.length && <p className={styles.muted}>앞으로 잡힌 당번이 없습니다.</p>}
        <div className={styles.ccCards} style={{ maxHeight: 'none' }}>
          {mine.map((d) => {
            const p = pendingOf(d);
            return (
              <div key={`${d.date}-${d.slot}`} className={styles.ccCard} style={{ cursor: 'default', borderLeft: `4px solid ${d.kind.color}` }}>
                <div className={styles.ccHead}>
                  <b>{dayLabel(d.date)}</b>
                  {d.date === today && <span className={`${styles.roleTag} ${styles.roleChanged}`}>오늘</span>}
                  <span>
                    {d.kind.icon} {d.kind.name}
                  </span>
                  <span className={styles.roleTag}>{d.slot}</span>
                  <span className={styles.ccStatus}>
                    {p ? (
                      <>
                        {statusTag('대기')}{' '}
                        <button type="button" className={styles.dutyBtn} onClick={() => cancel(p)}>
                          요청 취소
                        </button>
                      </>
                    ) : (
                      <button type="button" className={styles.pillBtn} onClick={() => setTarget(d)}>
                        🔁 변경 요청
                      </button>
                    )}
                  </span>
                </div>
              </div>
            );
          })}
        </div>
        {past.length > 0 && <p className={styles.muted}>지난 당번: {past.length}번</p>}
      </div>
      {myReqs.length > 0 && (
        <div className={styles.section}>
          <h3 className={styles.h3}>내가 보낸 변경 요청</h3>
          <div className={styles.tableWrap}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th>당번</th>
                  <th>바꾸는 방법</th>
                  <th>상태</th>
                  <th>답변</th>
                </tr>
              </thead>
              <tbody>
                {myReqs.slice(0, 20).map((r) => (
                  <tr key={r.id}>
                    <td>
                      {dayLabel(r.date)} {r.kind} ({r.slot})
                    </td>
                    <td>{howText(r)}</td>
                    <td>
                      {statusTag(r.status)}
                      {r.by && r.status !== '대기' && <div className={styles.muted}>{r.by} 선생님 · {r.byAt}</div>}
                    </td>
                    <td>{r.answer}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
      {target && (
        <RequestDialog
          ctx={ctx}
          duty={target}
          onDismiss={() => setTarget(undefined)}
          onDone={(text) => {
            setTarget(undefined);
            setMsg({ ok: true, text });
            ctx.refresh();
          }}
        />
      )}
    </div>
  );
}

/** 이름 고르기 목록(앱 선생님 명단 + 엑셀 '선생님' 시트) */
function nameOptions(ctx: ICtx, except?: string): IComboBoxOption[] {
  const names: string[] = [];
  (ctx.teachers || []).forEach((t) => names.indexOf(t.name) < 0 && names.push(t.name));
  ctx.book.teachers.forEach((t) => names.indexOf(t.name) < 0 && names.push(t.name));
  return names
    .filter((n) => !except || !sameTeacher(n, except))
    .sort((a, b) => a.localeCompare(b, 'ko'))
    .map((n) => ({ key: n, text: n }));
}

function RequestDialog(p: { ctx: ICtx; duty: IMyDuty; onDismiss: () => void; onDone: (text: string) => void }): React.ReactElement {
  const { ctx, duty } = p;
  const [mode, setMode] = React.useState<'pick' | 'manager'>('pick');
  const [to, setTo] = React.useState<string>('');
  const [swap, setSwap] = React.useState<string>('');
  const [reason, setReason] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const [err, setErr] = React.useState<string | undefined>();
  const theirs = to ? dutiesOf(ctx.book.days, to, ctx.today).filter((d) => d.kind === duty.kind && d.date !== duty.date) : [];
  const managers = dutyManagers(ctx.data.settings, duty.kind.key);
  const receivers: IPerson[] = managers.length ? managers : adminList(ctx.config, ctx.data.settings);

  const submit = async (): Promise<void> => {
    if (mode === 'pick' && !to) {
      setErr('바꿀 선생님을 골라 주세요.');
      return;
    }
    setBusy(true);
    setErr(undefined);
    try {
      const toT = mode === 'pick' ? ctx.findTeacher(to) : undefined;
      const r = await ctx.store.addRequest({
        id: newRequestId(),
        at: now(),
        kind: duty.kind.name,
        date: duty.date,
        slot: duty.slot,
        from: ctx.myName,
        fromEmail: ctx.data.me.mail || ctx.data.me.userPrincipalName,
        to: mode === 'pick' ? to : '',
        toEmail: toT ? toT.email : '',
        swapDate: mode === 'pick' ? swap : '',
        reason: reason.trim(),
        status: '대기',
        by: '',
        byAt: '',
        answer: ''
      });
      audit('duty', '변경 요청');
      const html = requestHtml(r, { appName: ctx.appName, appLink: ctx.link });
      const failed: string[] = [];
      for (const m of receivers) {
        try {
          await ctx.chat(m.name, m.email, html);
        } catch {
          failed.push(m.name);
        }
      }
      p.onDone(
        `변경 요청을 보냈습니다. ${receivers.map((m) => m.name).join(', ')} 선생님이 확인하면 결과를 채팅으로 알려 드립니다.` +
          (failed.length ? ` (채팅을 못 보낸 분: ${failed.join(', ')}. 직접 알려 주세요)` : '')
      );
    } catch (e) {
      setErr((e as Error).message);
      setBusy(false);
    }
  };

  return (
    <Dialog
      hidden={false}
      onDismiss={p.onDismiss}
      dialogContentProps={{ type: DialogType.normal, title: '당번 변경 요청', subText: `${dayLabel(duty.date)} ${duty.kind.icon} ${duty.kind.name} (${duty.slot})` }}
      minWidth={420}
      modalProps={{ isBlocking: true }}
    >
      <ChoiceGroup
        selectedKey={mode}
        options={[
          { key: 'pick', text: '바꿀 선생님을 정했어요' },
          { key: 'manager', text: '담당자에게 맡길게요' }
        ]}
        onChange={(_, o) => o && setMode(o.key as 'pick' | 'manager')}
      />
      {mode === 'pick' && (
        <>
          <ComboBox
            label="대신 서거나 맞바꿀 선생님"
            allowFreeform
            autoComplete="on"
            options={nameOptions(ctx, ctx.myName)}
            selectedKey={to || null}
            text={to}
            onChange={(_, o, __, v) => {
              setTo(o ? String(o.key) : (v || '').trim());
              setSwap('');
            }}
          />
          {to && (
            <Dropdown
              label="맞바꿀 날짜"
              selectedKey={swap}
              options={[
                { key: '', text: '맞바꾸지 않음(대신 서 주심)' },
                ...theirs.map((d) => ({ key: d.date, text: `${dayLabel(d.date)} ${d.slot}` }))
              ]}
              onChange={(_, o) => setSwap(o ? String(o.key) : '')}
            />
          )}
          {to && !theirs.length && <p className={styles.muted}>{to} 선생님은 앞으로 잡힌 {duty.kind.name} 당번이 없어 대신 서기만 고를 수 있습니다.</p>}
          <p className={styles.muted}>바꿀 선생님과 먼저 이야기해 두시면 담당자가 빨리 처리할 수 있습니다.</p>
        </>
      )}
      <TextField label="사유(선택)" multiline rows={2} value={reason} onChange={(_, v) => setReason(v || '')} />
      <p className={styles.muted}>요청은 {receivers.map((m) => m.name).join(', ') || '관리자'} 선생님께 1:1 채팅으로 갑니다.</p>
      {err && <MessageBar messageBarType={MessageBarType.error}>{err}</MessageBar>}
      <DialogFooter>
        <PrimaryButton text={busy ? '보내는 중...' : '요청 보내기'} disabled={busy} onClick={submit} />
        <DefaultButton text="닫기" onClick={p.onDismiss} />
      </DialogFooter>
    </Dialog>
  );
}

// ---------------------------------------------------------------- 당번표(달별)

function MonthNav(p: { month: string; onChange: (m: string) => void }): React.ReactElement {
  const [y, m] = p.month.split('-');
  return (
    <span className={styles.ccSummary} style={{ margin: 0 }}>
      <button type="button" className={styles.tinyBtn} onClick={() => p.onChange(shiftMonth(p.month, -1))} aria-label="지난달">
        ◀
      </button>
      <b style={{ minWidth: 92, textAlign: 'center' }}>
        {y}년 {Number(m)}월
      </b>
      <button type="button" className={styles.tinyBtn} onClick={() => p.onChange(shiftMonth(p.month, 1))} aria-label="다음 달">
        ▶
      </button>
      <button type="button" className={styles.dutyBtn} onClick={() => p.onChange(isoMonth())}>
        이번 달
      </button>
    </span>
  );
}

function TableTab(ctx: ICtx): React.ReactElement {
  const { book, myName, today } = ctx;
  const [month, setMonth] = React.useState(isoMonth());
  const [kind, setKind] = React.useState<string>('all');
  const kinds = kind === 'all' ? DUTY_KINDS : DUTY_KINDS.filter((k) => k.key === kind);
  const { from, to } = monthRange(month);
  const days = book.days.filter((d) => d.date >= from && d.date <= to);
  return (
    <div>
      <div className={styles.filterRow}>
        <MonthNav month={month} onChange={setMonth} />
        <Segment items={[{ key: 'all', text: '전체' }, ...DUTY_KINDS.map((k) => ({ key: k.key, text: k.short }))]} value={kind} onChange={setKind} />
      </div>
      {!days.length ? (
        <p className={styles.muted}>이 달에는 당번표에 날짜가 없습니다.</p>
      ) : (
        <div className={styles.tableWrap}>
          <table className={`${styles.table} ${styles.dutyTable}`}>
            <thead>
              <tr>
                <th>날짜</th>
                {kinds.map((k) =>
                  k.slots.map((s, i) => (
                    <th key={s} style={{ borderTop: `3px solid ${k.color}` }}>
                      {i === 0 && <span className={styles.muted}>{k.icon} </span>}
                      {s}
                    </th>
                  ))
                )}
                <th>비고</th>
              </tr>
            </thead>
            <tbody>
              {days.map((d) => (
                <tr key={d.date} className={`${d.date === today ? styles.dutyToday : ''} ${dowOf(d.date) === '월' ? styles.dutyMon : ''} ${d.date < today ? styles.dutyPast : ''}`}>
                  <td style={{ whiteSpace: 'nowrap' }}>{dayLabel(d.date).replace(/^\d+월 /, `${Number(d.date.slice(5, 7))}/`).replace('일', '')}</td>
                  {kinds.map((k) =>
                    k.slots.map((s) => {
                      const v = d.cells[s];
                      return (
                        <td key={s} className={v && sameTeacher(v, myName) ? styles.dutyMine : ''}>
                          {v || <span className={styles.muted}>·</span>}
                        </td>
                      );
                    })
                  )}
                  <td className={styles.muted}>{d.note}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}

// ---------------------------------------------------------------- 변경 요청 처리

function RequestsTab(ctx: ICtx): React.ReactElement {
  const { book, myKinds } = ctx;
  const mineKind = (r: IDutyRequest): boolean => myKinds.some((k) => kindOf(r.kind) === k || kindOfSlot(r.slot) === k);
  const all = book.requests.filter(mineKind);
  const pending = all.filter((r) => r.status === '대기').sort((a, b) => (a.date < b.date ? -1 : 1));
  const done = all.filter((r) => r.status !== '대기').reverse().slice(0, 30);
  const [act, setAct] = React.useState<{ r: IDutyRequest; accept: boolean } | undefined>();
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  return (
    <div>
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.warning} onDismiss={() => setMsg(undefined)} isMultiline>
          {msg.text}
        </MessageBar>
      )}
      <div className={styles.section}>
        <h3 className={styles.h3}>처리할 요청 {pending.length > 0 && <span className={styles.countPill}>{pending.length}</span>}</h3>
        {!pending.length && <p className={styles.muted}>처리할 변경 요청이 없습니다.</p>}
        <div className={styles.ccCards} style={{ maxHeight: 'none' }}>
          {pending.map((r) => {
            const k = kindOf(r.kind) || kindOfSlot(r.slot);
            const past = r.date < ctx.today;
            return (
              <div key={r.id} className={styles.ccCard} style={{ cursor: 'default', borderLeft: `4px solid ${k ? k.color : '#999'}` }}>
                <div className={styles.ccHead}>
                  <b>{dayLabel(r.date)}</b>
                  <span>
                    {k && k.icon} {r.kind}
                  </span>
                  <span className={styles.roleTag}>{r.slot}</span>
                  {past && <span className={`${styles.roleTag} ${styles.roleOriginal}`}>지난 날짜</span>}
                  <span className={styles.ccStatus}>
                    <button type="button" className={styles.pillBtn} onClick={() => setAct({ r, accept: true })}>
                      ✅ 수락
                    </button>
                    <button type="button" className={styles.pillBtn} onClick={() => setAct({ r, accept: false })}>
                      ↩️ 거절
                    </button>
                  </span>
                </div>
                <div className={styles.ccLines} style={{ marginLeft: 4 }}>
                  요청: <b>{r.from}</b> 선생님 ({r.at}) · 방법: <b>{howText(r)}</b>
                  {r.reason && (
                    <>
                      <br />
                      사유: {r.reason}
                    </>
                  )}
                </div>
              </div>
            );
          })}
        </div>
      </div>
      {done.length > 0 && (
        <div className={styles.section}>
          <h3 className={styles.h3}>처리한 요청(최근 30건)</h3>
          <div className={styles.tableWrap}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th>당번</th>
                  <th>요청</th>
                  <th>방법</th>
                  <th>결과</th>
                  <th>답변</th>
                </tr>
              </thead>
              <tbody>
                {done.map((r) => (
                  <tr key={r.id}>
                    <td>
                      {dayLabel(r.date)} {r.kind} ({r.slot})
                    </td>
                    <td>{r.from}</td>
                    <td>{howText(r)}</td>
                    <td>
                      {statusTag(r.status)} <span className={styles.muted}>{r.by} · {r.byAt}</span>
                    </td>
                    <td>{r.answer}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
      {act && (
        <DecideDialog
          ctx={ctx}
          r={act.r}
          accept={act.accept}
          onDismiss={() => setAct(undefined)}
          onDone={(m) => {
            setAct(undefined);
            setMsg(m);
            ctx.refresh();
          }}
        />
      )}
    </div>
  );
}

function DecideDialog(p: {
  ctx: ICtx;
  r: IDutyRequest;
  accept: boolean;
  onDismiss: () => void;
  onDone: (m: { ok: boolean; text: string }) => void;
}): React.ReactElement {
  const { ctx, r, accept } = p;
  const [to, setTo] = React.useState(r.to);
  const [answer, setAnswer] = React.useState('');
  const [notify, setNotify] = React.useState(true);
  const [busy, setBusy] = React.useState(false);
  const [err, setErr] = React.useState<string | undefined>();
  const needPick = accept && !r.to;
  const go = async (): Promise<void> => {
    if (accept && !to) {
      setErr('대신 설 선생님을 골라 주세요.');
      return;
    }
    setBusy(true);
    setErr(undefined);
    try {
      let done: IDutyRequest;
      if (accept) {
        const t = needPick ? ctx.findTeacher(to) : undefined;
        done = await ctx.store.accept(r, ctx.myName, now(), answer.trim(), needPick ? { name: to, email: t ? t.email : '' } : undefined);
      } else {
        done = await ctx.store.reject(r, ctx.myName, now(), answer.trim());
      }
      audit('duty', accept ? '변경 수락' : '변경 거절');
      const failed: string[] = [];
      if (notify) {
        const o = { accept, by: ctx.myName, answer: answer.trim(), appName: ctx.appName, appLink: ctx.link };
        const targets: { name: string; email?: string; html: string }[] = [{ name: done.from, email: done.fromEmail, html: decisionHtml(done, o) }];
        if (accept && done.to) targets.push({ name: done.to, email: done.toEmail, html: decisionHtml(done, { ...o, forTo: true }) });
        for (const t of targets) {
          try {
            await ctx.chat(t.name, t.email || undefined, t.html);
          } catch {
            failed.push(t.name);
          }
        }
      }
      p.onDone({
        ok: !failed.length,
        text:
          (accept ? `수락했습니다. 당번표를 바꿨습니다(${dayLabel(done.date)} ${done.slot}: ${done.from} → ${done.to}).` : '거절했습니다. 당번은 그대로입니다.') +
          (notify ? (failed.length ? ` 채팅을 못 보낸 분: ${failed.join(', ')}` : ' 결과를 채팅으로 알렸습니다.') : '')
      });
    } catch (e) {
      setErr((e as Error).message);
      setBusy(false);
    }
  };
  return (
    <Dialog
      hidden={false}
      onDismiss={p.onDismiss}
      dialogContentProps={{
        type: DialogType.normal,
        title: accept ? '변경 요청 수락' : '변경 요청 거절',
        subText: `${r.from} 선생님 · ${dayLabel(r.date)} ${r.kind} (${r.slot})`
      }}
      minWidth={420}
      modalProps={{ isBlocking: true }}
    >
      {accept && (
        <>
          {needPick ? (
            <ComboBox
              label="대신 설 선생님"
              allowFreeform
              autoComplete="on"
              options={nameOptions(ctx, r.from)}
              selectedKey={to || null}
              text={to}
              onChange={(_, o, __, v) => setTo(o ? String(o.key) : (v || '').trim())}
            />
          ) : null}
          {to && (
            <ul style={{ fontSize: 13 }}>
              <li>
                {dayLabel(r.date)} {r.slot}: {r.from} → <b>{to}</b>
              </li>
              {r.swapDate && (
                <li>
                  {dayLabel(r.swapDate)}: {to} → <b>{r.from}</b>
                </li>
              )}
            </ul>
          )}
        </>
      )}
      {!accept && <p style={{ fontSize: 13 }}>당번표는 그대로 두고, 요청한 선생님께 거절했다고 알립니다.</p>}
      <TextField label="답변(선택)" multiline rows={2} value={answer} onChange={(_, v) => setAnswer(v || '')} />
      <Checkbox label="요청한 선생님(과 바뀌는 선생님)께 채팅으로 알리기" checked={notify} onChange={(_, c) => setNotify(!!c)} styles={{ root: { marginTop: 8 } }} />
      {err && <MessageBar messageBarType={MessageBarType.error}>{err}</MessageBar>}
      <DialogFooter>
        <PrimaryButton text={busy ? '처리 중...' : accept ? '수락' : '거절'} disabled={busy} onClick={go} />
        <DefaultButton text="닫기" onClick={p.onDismiss} />
      </DialogFooter>
    </Dialog>
  );
}

// ---------------------------------------------------------------- 당번 정하기

type Draft = { [date: string]: { [slot: string]: string } };

function PlanTab(ctx: ICtx): React.ReactElement {
  const { book, myKinds } = ctx;
  const [ask, askEl] = useConfirm();
  const [kindKey, setKindKey] = React.useState(myKinds[0].key);
  const kind = myKinds.find((k) => k.key === kindKey) || myKinds[0];
  const [month, setMonth] = React.useState(isoMonth());
  const [draft, setDraft] = React.useState<Draft>({});
  const [busy, setBusy] = React.useState(false);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [showRotate, setShowRotate] = React.useState(false);
  const { from, to } = monthRange(month);
  const dayMap: { [d: string]: IDutyDay } = {};
  book.days.forEach((d) => (dayMap[d.date] = d));
  const dates = weekdays(from, to);
  book.days.forEach((d) => d.date >= from && d.date <= to && dates.indexOf(d.date) < 0 && dates.push(d.date));
  dates.sort();
  const known = nameOptions(ctx).map((o) => String(o.key));
  const cur = (d: string, s: string): string => (dayMap[d] && dayMap[d].cells[s]) || '';
  const val = (d: string, s: string): string => (draft[d] && draft[d][s] !== undefined ? draft[d][s] : cur(d, s));
  const changed = (): Draft => {
    const out: Draft = {};
    for (const d of Object.keys(draft))
      for (const s of Object.keys(draft[d])) {
        const v = draft[d][s].trim();
        if (v !== cur(d, s)) {
          out[d] = out[d] || {};
          out[d][s] = v;
        }
      }
    return out;
  };
  const changes = changed();
  const nChanged = Object.keys(changes).reduce((n, d) => n + Object.keys(changes[d]).length, 0);
  const set = (d: string, s: string, v: string): void => setDraft((x) => ({ ...x, [d]: { ...(x[d] || {}), [s]: v } }));
  const unknown = (v: string): boolean => !!v.trim() && !known.some((n) => sameTeacher(v.trim(), n));

  const switchTo = async (fn: () => void): Promise<void> => {
    if (nChanged && !(await ask(`저장하지 않은 ${nChanged}칸이 있습니다. 버리고 넘어갈까요?`, '버리기'))) return;
    setDraft({});
    fn();
  };

  const save = async (): Promise<void> => {
    const bad: string[] = [];
    for (const d of Object.keys(changes)) for (const s of Object.keys(changes[d])) if (unknown(changes[d][s]) && bad.indexOf(changes[d][s]) < 0) bad.push(changes[d][s]);
    if (bad.length && !(await ask(`선생님 명단에 없는 이름이 있습니다: ${bad.join(', ')}\n그대로 저장할까요?`, '그대로 저장'))) return;
    setBusy(true);
    setMsg(undefined);
    try {
      const n = await ctx.store.setCells(changes);
      audit('duty', '당번 저장', n);
      setDraft({});
      setMsg({ ok: true, text: `${n}칸을 당번표 엑셀에 저장했습니다.` });
      ctx.refresh();
    } catch (e) {
      setMsg({ ok: false, text: (e as Error).message });
    } finally {
      setBusy(false);
    }
  };

  return (
    <div>
      {askEl}
      <datalist id="duty-names">
        {known.map((n) => (
          <option key={n} value={n} />
        ))}
      </datalist>
      <div className={styles.filterRow}>
        {myKinds.length > 1 && (
          <Segment items={myKinds.map((k) => ({ key: k.key, text: `${k.icon} ${k.short}` }))} value={kindKey} onChange={(v) => switchTo(() => setKindKey(v))} />
        )}
        <MonthNav month={month} onChange={(m) => switchTo(() => setMonth(m))} />
      </div>
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} onDismiss={() => setMsg(undefined)} isMultiline>
          {msg.text}
        </MessageBar>
      )}
      <div className={styles.ccSummary}>
        <PrimaryButton text={busy ? '저장 중...' : nChanged ? `저장 (${nChanged}칸)` : '저장'} disabled={busy || !nChanged} onClick={save} />
        <DefaultButton text="되돌리기" disabled={busy || !nChanged} onClick={() => setDraft({})} />
        <DefaultButton text={showRotate ? '순번 채우기 닫기' : '🔁 순번대로 채우기'} onClick={() => setShowRotate(!showRotate)} />
        {ctx.admin && <TeacherSheetButton ctx={ctx} />}
        <span className={styles.muted}>쉬는 날은 비워 두세요. 칸에 이름을 적거나 목록에서 고릅니다.</span>
      </div>
      {showRotate && (
        <RotatePanel
          ctx={ctx}
          kind={kind}
          from={from}
          to={to}
          value={val}
          onApply={(fill) => {
            setDraft((x) => {
              const next = { ...x };
              for (const d of Object.keys(fill)) next[d] = { ...(next[d] || {}), ...fill[d] };
              return next;
            });
            setShowRotate(false);
          }}
        />
      )}
      <div className={styles.tableWrap}>
        <table className={`${styles.table} ${styles.dutyTable}`} style={{ width: 'auto', minWidth: 420 }}>
          <thead>
            <tr>
              <th>날짜</th>
              {kind.slots.map((s) => (
                <th key={s} style={{ borderTop: `3px solid ${kind.color}` }}>
                  {s}
                </th>
              ))}
              <th>비고</th>
            </tr>
          </thead>
          <tbody>
            {dates.map((d) => (
              <tr key={d} className={`${d === ctx.today ? styles.dutyToday : ''} ${dowOf(d) === '월' ? styles.dutyMon : ''}`}>
                <td style={{ whiteSpace: 'nowrap' }}>
                  {dayLabel(d)}
                  {!dayMap[d] && <span className={styles.muted}> 새 줄</span>}
                </td>
                {kind.slots.map((s) => {
                  const v = val(d, s);
                  const dirty = v.trim() !== cur(d, s);
                  return (
                    <td key={s}>
                      <input
                        className={`${styles.dutyInput} ${dirty ? styles.dutyDirty : ''} ${unknown(v) ? styles.dutyUnknown : ''}`}
                        list="duty-names"
                        value={v}
                        onChange={(e) => set(d, s, e.target.value)}
                        aria-label={`${dayLabel(d)} ${s}`}
                      />
                    </td>
                  );
                })}
                <td className={styles.muted}>{dayMap[d] ? dayMap[d].note : ''}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

function RotatePanel(p: {
  ctx: ICtx;
  kind: IDutyKind;
  from: string;
  to: string;
  value: (d: string, s: string) => string;
  onApply: (fill: Draft) => void;
}): React.ReactElement {
  const { ctx, kind } = p;
  // 지금까지 이 지도에 선 순서대로 이름을 미리 채운다
  const used: string[] = [];
  ctx.book.days.forEach((d) => kind.slots.forEach((s) => d.cells[s] && used.indexOf(d.cells[s]) < 0 && used.push(d.cells[s])));
  const [names, setNames] = React.useState(used.join(', '));
  const [days, setDays] = React.useState<number[]>([1, 2, 3, 4, 5]);
  const [onlyEmpty, setOnlyEmpty] = React.useState(true);
  const [cont, setCont] = React.useState(true);
  const last = lastBefore(ctx.book.days, kind, p.from);
  const list = splitNames(names);
  const apply = (): void => {
    const dates = weekdays(p.from, p.to, days);
    const current: Draft = {};
    dates.forEach((d) => {
      current[d] = {};
      kind.slots.forEach((s) => {
        const v = p.value(d, s);
        if (v) current[d][s] = v;
      });
    });
    p.onApply(rotate(dates, kind.slots, list, current, onlyEmpty, cont ? last : undefined));
  };
  return (
    <div className={styles.section}>
      <h3 className={styles.h3}>
        {kind.icon} {kind.name} 순번대로 채우기
      </h3>
      <p className={styles.muted}>
        하루에 {kind.slots.length}명({kind.slots.join(', ')})씩, 적은 순서대로 돌아가며 이 달의 고른 요일을 채웁니다. 채운 뒤 표에서 고치고 <b>저장</b>을 누르세요.
      </p>
      <TextField
        label={`순서(이름을 쉼표나 줄바꿈으로) · ${list.length}명`}
        multiline
        rows={3}
        value={names}
        onChange={(_, v) => setNames(v || '')}
      />
      <div className={styles.ccSummary}>
        <button
          type="button"
          className={styles.pillBtn}
          style={{ marginLeft: 0 }}
          onClick={() => setNames(nameOptions(ctx).map((o) => o.text).join(', '))}
        >
          선생님 명단 전체(가나다순)
        </button>
        {['월', '화', '수', '목', '금'].map((t, i) => (
          <Checkbox
            key={t}
            label={t}
            checked={days.indexOf(i + 1) >= 0}
            onChange={(_, c) => setDays((x) => (c ? x.concat(i + 1).sort() : x.filter((y) => y !== i + 1)))}
          />
        ))}
      </div>
      <Checkbox label="빈 칸만 채우기(이미 적힌 칸은 그대로)" checked={onlyEmpty} onChange={(_, c) => setOnlyEmpty(!!c)} />
      <Checkbox
        label={last ? `지난번에 이어서(지난번 마지막: ${last} 선생님 다음부터)` : '지난번에 이어서(이전 당번 없음 → 처음부터)'}
        checked={cont}
        onChange={(_, c) => setCont(!!c)}
        styles={{ root: { marginTop: 6 } }}
      />
      <div className={styles.ccSummary}>
        <PrimaryButton text="이 달에 채우기" disabled={!list.length || !days.length} onClick={apply} />
      </div>
    </div>
  );
}

function TeacherSheetButton(p: { ctx: ICtx }): React.ReactElement {
  const { ctx } = p;
  const [ask, askEl] = useConfirm();
  const [busy, setBusy] = React.useState(false);
  const go = async (): Promise<void> => {
    const list = (ctx.teachers || []).map((t) => ({ name: t.name, email: t.email })).sort((a, b) => a.name.localeCompare(b.name, 'ko'));
    if (!list.length) return;
    if (!(await ask(`당번표 엑셀 '선생님' 시트의 이름·이메일을 지금 선생님 명단 ${list.length}명으로 바꿀까요? (횟수 수식은 그대로)`, '바꾸기'))) return;
    setBusy(true);
    try {
      await ctx.store.writeTeachers(list);
      audit('duty', '선생님 시트 새로 넣기', list.length);
      ctx.refresh();
    } finally {
      setBusy(false);
    }
  };
  return (
    <>
      {askEl}
      <DefaultButton text={busy ? '넣는 중...' : '선생님 명단 새로 넣기'} disabled={busy || !ctx.teachers} onClick={go} title="엑셀 '선생님' 시트(고르기 목록)를 앱 선생님 명단으로 다시 채웁니다" />
    </>
  );
}

// ---------------------------------------------------------------- 안내 보내기

function NoticeTab(ctx: ICtx): React.ReactElement {
  const { book, myKinds, data, graph } = ctx;
  const [ask, askEl] = useConfirm();
  const [kindKey, setKindKey] = React.useState(myKinds[0].key);
  const kind = myKinds.find((k) => k.key === kindKey) || myKinds[0];
  const wk = nextWeek(ctx.today);
  const [from, setFrom] = React.useState(wk.from);
  const [to, setTo] = React.useState(wk.to);
  const saved = (data.settings.duty && data.settings.duty.notices && data.settings.duty.notices[kind.key]) || '';
  const [text, setText] = React.useState<string | undefined>();
  const notice = text !== undefined ? text : saved;
  const [now1, setNow1] = React.useState(true);
  const [remind, setRemind] = React.useState(false);
  const [off, setOff] = React.useState<string[]>([]);
  const [busy, setBusy] = React.useState(false);
  const [result, setResult] = React.useState<{ ok: string[]; failed: string[]; remind?: number; remindErr?: string } | undefined>();
  const [saveMsg, setSaveMsg] = React.useState<string | undefined>();

  // 기간 안 이 지도 당번 선생님별 날짜
  const people: { name: string; duties: IMyDuty[] }[] = [];
  for (const d of book.days) {
    if (d.date < from || d.date > to) continue;
    for (const s of kind.slots) {
      const n = d.cells[s];
      if (!n) continue;
      let p = people.find((x) => sameTeacher(n, x.name));
      if (!p) people.push((p = { name: n, duties: [] }));
      p.duties.push({ date: d.date, kind, slot: s });
    }
  }
  people.sort((a, b) => (a.duties[0].date < b.duties[0].date ? -1 : a.duties[0].date > b.duties[0].date ? 1 : a.name.localeCompare(b.name, 'ko')));
  const chosen = people.filter((p) => off.indexOf(p.name) < 0);
  const html = (p: { name: string; duties: IMyDuty[] }, today?: boolean): string =>
    noticeHtml({ kind, name: p.name, duties: p.duties, notice, by: ctx.myName, appName: ctx.appName, appLink: ctx.link, today });

  const saveText = async (): Promise<void> => {
    const duty = { ...(data.settings.duty || {}), notices: { ...((data.settings.duty && data.settings.duty.notices) || {}), [kind.key]: notice } };
    try {
      const next = await saveSettingsAs(graph, data, { ...data.settings, duty }, 'duty.notices', ctx.myName);
      ctx.onSettings(next);
      setText(undefined);
      setSaveMsg('안내 문구를 저장했습니다. 이 지도 담당자가 함께 씁니다.');
    } catch (e) {
      setSaveMsg(`저장하지 못했습니다: ${(e as Error).message}`);
    }
  };

  const send = async (): Promise<void> => {
    if (!chosen.length || (!now1 && !remind)) return;
    const what = [now1 ? '지금 1:1 채팅' : '', remind ? '당번 날 아침 알림 예약' : ''].filter((x) => x).join(' + ');
    if (!(await ask(`${kind.name} 당번 ${chosen.length}명께 ${what}을(를) 할까요?`, '보내기'))) return;
    setBusy(true);
    setResult(undefined);
    const ok: string[] = [];
    const failed: string[] = [];
    if (now1)
      for (const p of chosen) {
        try {
          await ctx.chat(p.name, undefined, html(p));
          ok.push(p.name);
        } catch {
          failed.push(p.name);
        }
      }
    let remindN: number | undefined;
    let remindErr: string | undefined;
    if (remind) {
      try {
        const siteId = await graph.getSiteId(ctx.config.siteUrl);
        const name = ctx.config.remindListName || DEFAULT_CONFIG.remindListName || REMIND_LIST;
        let l = await graph.getList(siteId, name);
        if (!l) l = await graph.createList(siteId, name, REMIND_COLUMNS);
        remindN = 0;
        for (const p of chosen) {
          const t = ctx.findTeacher(p.name);
          if (!t) {
            if (failed.indexOf(p.name) < 0) failed.push(p.name);
            continue;
          }
          for (const d of p.duties) {
            await graph.addListItem(siteId, l.id, {
              Title: `${kind.short} 당번 ${d.date} ${p.name}`,
              NotifyDate: d.date,
              ToEmail: t.email,
              Message: html({ name: p.name, duties: [d] }, true),
              Sent: false,
              Sender: ctx.myName
            });
            remindN++;
          }
        }
      } catch (e) {
        remindErr = (e as Error).message;
      }
    }
    audit('duty', '당번 안내 보내기', ok.length);
    setResult({ ok, failed, remind: remindN, remindErr });
    setBusy(false);
  };

  return (
    <div>
      {askEl}
      <div className={styles.filterRow}>
        {myKinds.length > 1 && (
          <Segment
            items={myKinds.map((k) => ({ key: k.key, text: `${k.icon} ${k.short}` }))}
            value={kindKey}
            onChange={(v) => {
              setKindKey(v);
              setText(undefined);
              setOff([]);
            }}
          />
        )}
        <span className={styles.ccDate}>
          <input type="date" value={from} onChange={(e) => setFrom(e.target.value)} aria-label="시작 날짜" /> ~
          <input type="date" value={to} onChange={(e) => setTo(e.target.value)} aria-label="끝 날짜" />
        </span>
        <button
          type="button"
          className={styles.dutyBtn}
          onClick={() => {
            setFrom(addDays(ctx.today, 1));
            setTo(addDays(ctx.today, 1));
          }}
        >
          내일
        </button>
        <button
          type="button"
          className={styles.dutyBtn}
          onClick={() => {
            setFrom(wk.from);
            setTo(wk.to);
          }}
        >
          다음 주
        </button>
        <button
          type="button"
          className={styles.dutyBtn}
          onClick={() => {
            const r = monthRange(shiftMonth(isoMonth(), 1));
            setFrom(r.from);
            setTo(r.to);
          }}
        >
          다음 달
        </button>
      </div>
      <div className={styles.chatSplit}>
        <div className={styles.section} style={{ marginTop: 0 }}>
          <h3 className={styles.h3}>
            받는 선생님 {chosen.length}/{people.length}
          </h3>
          {!people.length && <p className={styles.muted}>이 기간에 {kind.name} 당번이 없습니다.</p>}
          {people.map((p) => {
            const t = ctx.findTeacher(p.name);
            return (
              <div key={p.name} style={{ display: 'flex', gap: 8, alignItems: 'flex-start', marginBottom: 6 }}>
                <Checkbox
                  checked={off.indexOf(p.name) < 0}
                  onChange={(_, c) => setOff((x) => (c ? x.filter((y) => y !== p.name) : x.concat(p.name)))}
                  ariaLabel={p.name}
                />
                <div style={{ fontSize: 13 }}>
                  <b>{p.name}</b> {!t && ctx.teachers && <span className={`${styles.roleTag} ${styles.roleOriginal}`}>계정 못 찾음</span>}
                  <div className={styles.muted}>{p.duties.map((d) => `${dayLabel(d.date)} ${d.slot}`).join(' · ')}</div>
                </div>
              </div>
            );
          })}
        </div>
        <div className={styles.section} style={{ marginTop: 0 }}>
          <h3 className={styles.h3}>안내 문구</h3>
          <TextField
            multiline
            rows={5}
            value={notice}
            placeholder="당번 선생님께 드릴 안내(위치, 시간, 할 일 등)를 적어 주세요. 비워 두면 날짜와 자리만 보냅니다."
            onChange={(_, v) => setText(v || '')}
          />
          <div className={styles.ccSummary}>
            <DefaultButton text="안내 문구 저장" disabled={text === undefined || text === saved} onClick={saveText} />
            {saveMsg && <span className={styles.muted}>{saveMsg}</span>}
          </div>
          {chosen[0] && (
            <>
              <div className={styles.muted}>미리 보기({chosen[0].name} 선생님)</div>
              <div className={styles.chatBubble}>
                <div dangerouslySetInnerHTML={{ __html: html(chosen[0]) }} />
              </div>
            </>
          )}
          <div className={styles.ccOpts}>
            <Checkbox label="지금 1:1 채팅으로 보내기" checked={now1} onChange={(_, c) => setNow1(!!c)} />
            <Checkbox
              label="당번 날 아침에 한 번 더 알리기(수업 변경 당일 알림과 같은 흐름)"
              checked={remind}
              onChange={(_, c) => setRemind(!!c)}
            />
          </div>
          <div className={styles.ccSummary}>
            <PrimaryButton text={busy ? '보내는 중...' : `${chosen.length}명께 보내기`} disabled={busy || !chosen.length || (!now1 && !remind)} onClick={send} />
          </div>
          {result && (
            <MessageBar messageBarType={result.failed.length || result.remindErr ? MessageBarType.warning : MessageBarType.success} isMultiline>
              {now1 && `채팅 ${result.ok.length}명 보냄. `}
              {result.remind !== undefined && `아침 알림 ${result.remind}건 예약. `}
              {result.failed.length > 0 && `못 보낸 분: ${result.failed.join(', ')}(계정을 찾지 못했거나 본인). `}
              {result.remindErr && `아침 알림 예약 실패: ${result.remindErr}`}
            </MessageBar>
          )}
        </div>
      </div>
    </div>
  );
}
