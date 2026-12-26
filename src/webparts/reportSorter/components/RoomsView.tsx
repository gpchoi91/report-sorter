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
  Spinner,
  SpinnerSize,
  TextField
} from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { follow, same, useFollow } from './follow';
import { reorder, useDragSort } from './DragSort';
import { IAppConfig, IAppData, IAppSettings, isAdmin, peekSettings, saveSettingsAs } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { chatFailText, failName } from '../services/limits';
import { shortName } from '../services/classify';
import { isoDate, shortStamp } from '../services/dates';
import { offDayOf } from '../services/holidays';
import { audit } from '../services/audit';
import { addDays, dayLabel, shortDay } from '../services/duty';
import { pool } from '../services/circular';
import {
  IBooking,
  IRoom,
  IRoomWeek,
  RoomStore,
  mondayOf,
  newRoomId,
  periodsOf,
  bookingNoticeHtml,
  adminCancelHtml,
  hiddenRooms,
  sendCancelNotice,
  HomonymNoticeError,
  HOMONYM_NOTICE_MSG,
  visibleRooms,
  isPastSlot,
  hasPeriodEnds,
  normTime,
  endsOutOfOrder,
  isBooker,
  slotKey,
  splitSlot
} from '../services/rooms';
import { FeatureIntro, FeaturePivot, Guide, useFirstTab, FeatureTitle } from './Guide';
import { useConfirm } from './Confirm';
import { Sheet, useSheetClose } from './Sheet';
import { IRoomNotify, RoomNotify } from './RoomNotify';
import { ITeacher } from '../services/teachers';
import { useLeaveWarning } from './useLeaveWarning';
import { IBarMsg, barType } from './barMsg';
import { BUSY_STOP_MSG, sendInTurn } from '../services/sendLoop';
import { featureLink } from '../services/enrollment';
import { appHomonyms, homonymKnown } from '../services/names';

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  onSettings: (s: IAppSettings) => void;
  appName?: string;
  appLink?: string;
}

type Tab = 'book' | 'mine' | 'setup';
const DOW = ['월', '화', '수', '목', '금'];
const REPEAT = [1, 2, 4, 8, 12, 16];
/** '앞으로 잡힌 예약 N건'(내 예약 탭은 이제 주 수 제한 없이 앞으로의 예약을 모두 읽는다) */
const aheadText = (n: number): string => `앞으로 잡힌 예약 ${n}건`;

/** 예약한 시각(저장은 UTC) → 이 기기 시각 'M/D HH:mm' */
const stampOf = (at?: string): string => {
  const d = at ? new Date(at) : undefined;
  return d && !isNaN(d.getTime()) ? shortStamp(d) : '';
};

export function RoomsView(props: IProps): React.ReactElement {
  const { data, graph, config } = props;
  const store = React.useMemo(() => new RoomStore(graph, data.settingsLoc), [graph, data.settingsLoc]);
  // 저장소도 교시 끝 시각을 알아야 오늘 지난 교시를 거부한다
  store.settings = data.settings.rooms;
  // 화면을 열어 둔 사이 관리자가 특별실을 숨겼으면 예약 직전에 다시 읽어 거부한다(1.62 검토 1회차)
  store.freshSettings = async () => {
    const s = await peekSettings(graph, data.settingsLoc);
    return s && s.rooms ? s.rooms : undefined;
  };
  const admin = isAdmin(config, data);
  /** 모든 특별실(숨긴 것 포함: 내 예약 탭에서 이미 잡힌 예약을 보이고 취소하게) */
  const allRooms = (data.settings.rooms && data.settings.rooms.list) || [];
  /** 예약 화면에 보이는 특별실(숨긴 것 빼고) */
  const rooms = visibleRooms(allRooms);
  const firstTab = useFirstTab('rooms', { setup: admin }) as Tab;
  const [tab, setTab] = React.useState<Tab>(allRooms.length || !admin ? firstTab : 'setup');
  // id도 함께: 계정 이메일이 바뀐 선생님도 자기 예약을 알아보고 취소하게(M-28)
  const me = { name: shortName(data.me.displayName), email: (data.me.mail || data.me.userPrincipalName || '').toLowerCase(), id: data.me.id };

  return (
    <div>
      <FeatureTitle feature="rooms" icon="🔬" name="특별실 예약" />
      <FeatureIntro feature="rooms" />
      <Guide id="rooms" />
      <FeaturePivot feature="rooms" selected={tab} onSelect={(k) => setTab(k as Tab)} show={{ setup: admin }} headersOnly />
      <div style={{ marginTop: 12 }}>
        {tab === 'book' && !rooms.length && (
          <MessageBar messageBarType={MessageBarType.info}>아직 등록된 특별실이 없습니다. {admin ? '특별실 설정 탭에서 더해 주세요.' : '관리자에게 알려 주세요.'}</MessageBar>
        )}
        {tab === 'book' && rooms.length > 0 && <BookTab {...props} store={store} rooms={rooms} admin={admin} me={me} />}
        {tab === 'mine' && !allRooms.length && (
          <MessageBar messageBarType={MessageBarType.info}>아직 등록된 특별실이 없습니다. {admin ? '특별실 설정 탭에서 더해 주세요.' : '관리자에게 알려 주세요.'}</MessageBar>
        )}
        {tab === 'mine' && allRooms.length > 0 && <MineTab {...props} store={store} rooms={allRooms} me={me} />}
        {tab === 'setup' && admin && <SetupTab {...props} />}
      </div>
    </div>
  );
}

interface ITabProps extends IProps {
  store: RoomStore;
  rooms: IRoom[];
  me: { name: string; email: string; id: string };
}

// ---------------------------------------------------------------- 예약하기(주별 표)

function BookTab(p: ITabProps & { admin: boolean }): React.ReactElement {
  const { store, rooms, me } = p;
  const today = isoDate();
  const [roomId, setRoomId] = React.useState(rooms[0].id);
  const [week, setWeek] = React.useState(() => {
    // 주말이면 다음 주
    const d = new Date().getDay();
    return mondayOf(d === 6 || d === 0 ? addDays(today, 2) : today);
  });
  const [data, setData] = React.useState<IRoomWeek | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [pick, setPick] = React.useState<{ date: string; period: number } | undefined>();
  const [msg, setMsg] = React.useState<IBarMsg | undefined>();
  const [ask, askEl] = useConfirm();
  const room = rooms.find((r) => r.id === roomId) || rooms[0];
  const roomSet = p.data.settings.rooms;
  const periods = periodsOf(roomSet);
  const dates = [0, 1, 2, 3, 4].map((i) => addDays(week, i));
  // 화면을 오래 열어 두어도 끝난 교시가 꺼지게 1분마다 시각을 새로 잡는다
  const [now, setNow] = React.useState(() => new Date());
  React.useEffect(() => {
    const t = setInterval(() => setNow(new Date()), 60000);
    return () => clearInterval(t);
  }, []);

  // 특별실·주를 빠르게 바꾸면 늦게 온 옛 응답은 버린다(마지막 요청만 반영)
  const reqRef = React.useRef(0);
  const load = React.useCallback(() => {
    const n = ++reqRef.current;
    setErr(undefined);
    setData(undefined);
    store
      .week(room.id, week)
      .then((w) => n === reqRef.current && setData(w))
      .catch((e) => n === reqRef.current && setErr(friendlyError(e)));
  }, [store, room.id, week]);
  React.useEffect(load, [load]);
  /** 지금 고른 특별실·주의 표일 때만 보여 준다 */
  const shown = data && data.room === room.id && data.week === week ? data : undefined;
  /** 교시 수를 줄였어도 이미 잡힌 뒤 교시 예약은 보이게 */
  const rowCount = Math.max(periods, ...Object.keys((shown && shown.slots) || {}).map((k) => splitSlot(k).period || 0));

  /** 관리자가 남의 예약을 취소할 때: 사유(선택)를 받는 확인창 */
  const [adminAsk, setAdminAsk] = React.useState<{ date: string; period: number; b: IBooking } | undefined>();
  /** 취소하고 예약한 선생님께 알리는 중: 탭을 옮기면 '직접 알려 주세요' 안내를 못 본다 */
  const [cancelling, setCancelling] = React.useState(false);
  useLeaveGuard(cancelling);
  const cancel = async (date: string, period: number, b: IBooking, reason?: string): Promise<void> => {
    const mine = isBooker(b, me);
    if (mine && !(await ask(`${room.name} ${dayLabel(date)} ${period}교시 예약을 취소할까요?`, '예약 취소하기', { cancelText: '닫기' }))) return;
    setCancelling(true);
    try {
      // 화면에서 본 그 예약일 때만 지운다(그사이 다른 분이 새로 잡았으면 지우지 않음)
      const w = await store.cancel(room.id, date, period, { byEmail: b.byEmail, at: b.at, byId: b.byId });
      // 취소하는 사이 다른 특별실·주로 옮겼으면 지금 표는 그대로 둔다(R4D-4)
      setData((now) => (now && (now.room !== w.room || now.week !== w.week) ? now : w));
      if (!w.removed) {
        setMsg({ ok: false, warn: true, text: '이미 취소됐거나 그사이 다른 선생님 예약으로 바뀌었습니다. 표를 새로 불러왔으니 다시 확인해 주세요.' });
        return;
      }
      audit('rooms', '특별실 예약 취소', 1, `${room.name} ${date} ${period}교시`);
      if (mine) {
        setMsg({ ok: true, text: `${dayLabel(date)} ${period}교시 예약을 취소했습니다.` });
        return;
      }
      // 관리자가 남의 예약을 취소: 예약한 선생님께 1:1 채팅(실패해도 취소는 그대로)
      const html = adminCancelHtml({
        room: room.name,
        date,
        period,
        admin: me.name,
        reason,
        booking: b,
        appName: p.appName || '대진고 편의 기능',
        link: featureLink(p.appLink, 'rooms')
      });
      try {
        await sendCancelNotice(p.graph, p.data.me.id, b, html, { homonyms: appHomonyms(p.data), ...homonymKnown(p.data) });
        audit('rooms', '특별실 취소 알림', 1);
        setMsg({ ok: true, text: `${dayLabel(date)} ${period}교시 예약을 취소하고 ${b.by} 선생님께 채팅으로 알렸습니다.` });
      } catch (e) {
        // 같은 이름 선생님이 있어 누구인지 모르면 보내지 않음(1.62 I5)
        if (e instanceof HomonymNoticeError) {
          setMsg({ ok: false, warn: true, text: `${dayLabel(date)} ${period}교시 예약은 취소했습니다. ${HOMONYM_NOTICE_MSG}. ${b.by} 선생님께 직접 알려 주세요.` });
          return;
        }
        setMsg({ ok: false, warn: true, text: `${dayLabel(date)} ${period}교시 예약은 취소했습니다. 다만 ${b.by} 선생님께 채팅을 보내지 못했습니다(${chatFailText(e)}). 직접 알려 주세요.` });
      }
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
    } finally {
      setCancelling(false);
    }
  };

  return (
    <div>
      {askEl}
      {adminAsk && (
        <AdminCancelDialog
          text={`${room.name} ${dayLabel(adminAsk.date)} ${adminAsk.period}교시 ${adminAsk.b.by} 선생님 예약을 취소할까요?`}
          who={adminAsk.b.by}
          onClose={() => setAdminAsk(undefined)}
          onOk={(reason) => {
            const x = adminAsk;
            setAdminAsk(undefined);
            cancel(x.date, x.period, x.b, reason).catch(() => undefined);
          }}
        />
      )}
      {/* 특별실이 많아도 주 이동 단추가 밀리지 않게: 특별실은 한 줄(넘치면 여러 줄)로 따로 */}
      <div className={styles.roomPick} role="tablist" aria-label="특별실">
        {rooms.map((r) => (
          <button key={r.id} type="button" role="tab" aria-selected={r.id === room.id} className={r.id === room.id ? styles.on : ''} onClick={() => setRoomId(r.id)} title={r.desc || r.name}>
            {r.name}
          </button>
        ))}
      </div>
      <div className={styles.filterRow}>
        <button type="button" className={styles.tinyBtn} onClick={() => setWeek(addDays(week, -7))} aria-label="지난주">
          ◀
        </button>
        <b>
          {shortDay(dates[0])} ~ {shortDay(dates[4])}
        </b>
        <button type="button" className={styles.tinyBtn} onClick={() => setWeek(addDays(week, 7))} aria-label="다음 주">
          ▶
        </button>
        <button type="button" className={styles.dutyBtn} onClick={() => setWeek(mondayOf(today))}>
          이번 주
        </button>
        <button type="button" className={styles.pillBtn} onClick={load}>
          🔄 새로 고침
        </button>
      </div>
      {room.desc && <p className={styles.muted}>{room.desc}</p>}
      {!me.email && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          내 계정에 메일 주소가 없어 예약할 수 없습니다. 관리자에게 알려 주세요.
        </MessageBar>
      )}
      {msg && (
        <MessageBar messageBarType={barType(msg)} isMultiline onDismiss={() => setMsg(undefined)}>
          {msg.text}
        </MessageBar>
      )}
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          예약을 읽지 못했습니다: {err} <Link onClick={load}>다시 시도</Link>
        </MessageBar>
      )}
      {!shown && !err && <Spinner size={SpinnerSize.medium} label="예약을 불러오는 중..." />}
      {shown && (
        <div className={styles.tableWrap}>
          <table className={styles.weekTable}>
            <thead>
              <tr>
                <th />
                {dates.map((d, i) => (
                  <th key={d} className={d === today ? styles.today : ''}>
                    {DOW[i]} {shortDay(d).split('(')[0]}
                    {d === today && <span className={styles.todayTag}>오늘</span>}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {Array.from({ length: rowCount }, (_, i) => i + 1).map((per) => (
                <tr key={per}>
                  <th className={`${styles.periodCell} ${styles.roomPeriod}`}>{per}교시</th>
                  {dates.map((d) => {
                    const b = shown.slots[slotKey(d, per)];
                    // 지난 날, 오늘 이미 끝난 교시
                    const past = isPastSlot(d, per, now, roomSet);
                    if (b) {
                      const mine = isBooker(b, me);
                      return (
                        <td key={d} className={mine ? styles.roomMine : styles.roomTaken} title={`예약한 때: ${stampOf(b.at)}`}>
                          <span className={styles.roomWho}>{b.by}</span>
                          {b.what && <span className={styles.roomWhat}>{b.what}</span>}
                          {!past && (mine || p.admin) && (
                            <button type="button" className={styles.roomX} onClick={() => (mine ? cancel(d, per, b) : setAdminAsk({ date: d, period: per, b }))}>
                              ✕ 취소
                            </button>
                          )}
                        </td>
                      );
                    }
                    // 지난 칸, 줄인 교시(예약만 보여 줌), 메일 없는 계정은 예약 단추 없음
                    if (past || per > periods || !me.email) return <td key={d} className={past ? styles.roomPast : ''} />;
                    return (
                      <td key={d} className={styles.roomFree}>
                        <button type="button" className={styles.roomAddBtn} onClick={() => setPick({ date: d, period: per })} aria-label={`${dayLabel(d)} ${per}교시 예약`}>
                          + 예약
                        </button>
                      </td>
                    );
                  })}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
      {shown && (
        <p className={styles.muted} style={{ fontSize: 12 }}>
          {hasPeriodEnds(roomSet) ? '회색 칸(지난 날, 오늘 이미 끝난 교시)은 예약할 수 없습니다.' : '회색 칸(지난 날)은 예약할 수 없습니다.'}
        </p>
      )}
      {pick && shown && (
        <BookDialog
          {...p}
          room={room}
          periods={periods}
          week={shown}
          at={pick}
          onDone={(w, m) => {
            if (w && w.room === room.id && w.week === week) setData(w);
            else load();
            setMsg(m);
            setPick(undefined);
          }}
          onDismiss={() => setPick(undefined)}
        />
      )}
    </div>
  );
}

/** 관리자가 남의 예약을 취소하기 전 확인창(첫 줄 + '• ' 줄 + 사유 칸) */
function AdminCancelDialog(p: { text: string; who: string; onOk: (reason: string) => void; onClose: () => void }): React.ReactElement {
  const [reason, setReason] = React.useState('');
  return (
    <Dialog hidden={false} onDismiss={p.onClose} dialogContentProps={{ type: DialogType.normal, title: '확인' }} modalProps={{ isBlocking: true }}>
      <div style={{ wordBreak: 'keep-all', overflowWrap: 'anywhere', lineHeight: 1.55 }}>
        <div>{p.text}</div>
        <div style={{ display: 'flex', gap: 6, paddingLeft: 4, marginTop: 4 }}>
          <span aria-hidden="true" style={{ flex: '0 0 auto' }}>•</span>
          <span style={{ flex: '1 1 auto', minWidth: 0 }}>{p.who} 선생님께 Teams 1:1 채팅으로 취소를 알립니다. 채팅을 못 보내도 취소는 그대로입니다.</span>
        </div>
      </div>
      <TextField
        label="사유(선택)"
        placeholder="예: 학교 행사로 사용"
        value={reason}
        maxLength={200}
        onChange={(_, v) => setReason(v || '')}
        styles={{ root: { marginTop: 10 } }}
      />
      <DialogFooter>
        <PrimaryButton text="예약 취소하기" onClick={() => p.onOk(reason.trim())} />
        <DefaultButton text="닫기" onClick={p.onClose} />
      </DialogFooter>
    </Dialog>
  );
}

const WEEKDAYS = ['월', '화', '수', '목', '금'];

function BookDialog(
  p: ITabProps & {
    room: IRoom;
    periods: number;
    week: IRoomWeek;
    at: { date: string; period: number };
    onDone: (w: IRoomWeek | undefined, msg: IBarMsg) => void;
    onDismiss: () => void;
  }
): React.ReactElement {
  const { store, room, me, at } = p;
  const [what, setWhat] = React.useState('');
  const [weeks, setWeeks] = React.useState(1);
  // 요일(월=0 … 금=4)×교시 칸을 골라 한 번에 예약(예: 월 7교시, 수 6·7교시). 누른 칸이 처음 골라져 있다
  const mon = mondayOf(at.date);
  const atDay = Math.round((Date.parse(`${at.date}T00:00:00`) - Date.parse(`${mon}T00:00:00`)) / 86400000);
  const cellKey = (d: number, per: number): string => `${d}|${per}`;
  const [cells, setCells] = React.useState<string[]>([cellKey(atDay, at.period)]);
  const now = new Date();
  const roomSet = p.data.settings.rooms;
  const toggleCell = (k: string, on: boolean): void => setCells((x) => (on ? x.filter((y) => y !== k).concat(k) : x.filter((y) => y !== k)));
  /** 고른 칸 × 반복 주(지난 날은 뺌) */
  const slotsOf = (): { date: string; period: number }[] => {
    const out: { date: string; period: number }[] = [];
    for (let w = 0; w < Math.max(1, weeks); w++)
      for (const k of cells) {
        const [d, per] = k.split('|').map(Number);
        const date = addDays(mon, d + w * 7);
        if (!isPastSlot(date, per, now, roomSet)) out.push({ date, period: per });
      }
    return out.sort((a, b) => (a.date !== b.date ? (a.date < b.date ? -1 : 1) : a.period - b.period));
  };
  const pickedDays = Array.from(new Set(cells.map((k) => Number(k.split('|')[0])))).sort((a, b) => a - b);
  const [busy, setBusy] = React.useState(false);
  const [err, setErr] = React.useState<string | undefined>();
  /** 고른 칸 중 이미 다른 분이 잡은 칸(고를 때마다 먼저 확인) */
  const [clashes, setClashes] = React.useState<string[] | undefined>();
  const clashText = (c: { key: string; booking: IBooking }): string => {
    const x = splitSlot(c.key);
    return `${shortDay(x.date)} ${x.period}교시(${c.booking.by})`;
  };
  const slotSig = JSON.stringify(slotsOf());
  React.useEffect(() => {
    const list = JSON.parse(slotSig) as { date: string; period: number }[];
    if (!list.length) {
      setClashes([]);
      return undefined;
    }
    let alive = true;
    setClashes(undefined);
    const t = setTimeout(() => {
      store
        .findClashes(room.id, list, me.email, me.id)
        .then((c) => alive && setClashes(c.map(clashText)))
        .catch(() => alive && setClashes([]));
    }, 250);
    return () => {
      alive = false;
      clearTimeout(t);
    };
  }, [slotSig]);
  const [notify, setNotify] = React.useState<IRoomNotify>({ on: false, ids: [], note: '' });
  // 예약하고 안내를 보내는 동안 창을 닫으면 일부만 가니 한 번 묻는다(M-29)
  useLeaveWarning(busy);
  const teachersRef = React.useRef<ITeacher[]>([]);
  /** 이번 주 그 칸을 다른 분이 잡았으면 */
  const taken = (d: number, per: number): IBooking | undefined => {
    const b = p.week.slots[slotKey(addDays(mon, d), per)];
    return b && !isBooker(b, me) ? b : undefined;
  };

  /** 자동 안내 문구 + 덧붙일 말 */
  const noticeFor = (slots: { date: string; period: number }[]): string =>
    bookingNoticeHtml({
      room: room.name,
      by: me.name,
      what,
      slots,
      dayLabel,
      note: notify.note,
      appName: p.appName || '대진고 편의 기능',
      link: featureLink(p.appLink, 'rooms')
    });
  const go = async (): Promise<void> => {
    setBusy(true);
    setErr(undefined);
    const slots = slotsOf();
    try {
      // 겹치는 칸이 하나라도 있으면 예약도 안내도 하지 않는다
      const r = await store.bookAll(room.id, slots, { by: me.name, byEmail: me.email, byId: me.id, what: what.trim(), at: new Date().toISOString() });
      if (r.clashes.length) {
        setClashes(r.clashes.map(clashText));
        setErr('이미 다른 선생님이 예약한 칸이 있어 예약하지 않았습니다. 겹치는 칸을 빼고 다시 눌러 주세요.');
        setBusy(false);
        return;
      }
      audit('rooms', '특별실 예약', r.ok.length, `${room.name} ${at.date}`);
      // 안내 채팅(켰을 때만, 실제로 잡은 칸만 알린다)
      let sent = '';
      /** 안내 채팅 일부를 보내지 못함(예약은 됐지만 노랑으로 알린다, R2U-25) */
      let notifyShort = false;
      if (notify.on && notify.ids.length && r.ok.length) {
        const html = noticeFor(r.ok.map((k) => splitSlot(k)));
        const nameOf = (id: string): string => {
          const t = teachersRef.current.find((x) => x.id === id);
          return t ? t.name : id;
        };
        // 요청이 많다는 답이 잇달아 오면 남은 분께는 보내지 않고 멈춘다(M-30)
        const sr = await sendInTurn(
          notify.ids.filter((id) => id !== p.data.me.id),
          (id) => p.graph.sendOneOnOne(p.data.me.id, id, html)
        );
        const n = sr.ok.length;
        const failed = sr.failed.map((f) => failName(nameOf(f.item), f.error));
        audit('rooms', '특별실 예약 안내', n);
        notifyShort = failed.length > 0 || sr.skipped.length > 0;
        sent = ` 안내 채팅을 ${n}분께 보냈습니다.${failed.length ? ` (못 보낸 분: ${failed.join(', ')})` : ''}${
          sr.skipped.length ? ` ${BUSY_STOP_MSG} (보내지 않은 분: ${sr.skipped.map(nameOf).join(', ')})` : ''
        }`;
      }
      const w = weeks === 1 ? await store.week(room.id, p.week.week).catch(() => undefined) : undefined;
      p.onDone(w, notifyShort ? { ok: false, warn: true, text: `${room.name} ${r.ok.length}칸을 예약했습니다.${sent}` } : { ok: true, text: `${room.name} ${r.ok.length}칸을 예약했습니다.${sent}` });
    } catch (e) {
      setErr(friendlyError(e));
      setBusy(false);
    }
  };
  /** 고른 날 가운데 공휴일(그대로 예약되니 알려 드림) */
  const offs = Array.from(new Set(slotsOf().map((x) => x.date)))
    .map((d) => ({ d, o: offDayOf(d) }))
    .filter((x) => x.o)
    .map((x) => `${shortDay(x.d)} ${x.o ? x.o.note : ''}`);

  const [close, closeEl] = useSheetClose(!!what.trim() || !!notify.note.trim(), p.onDismiss);

  return (
    <Sheet
      title={pickedDays.length === 1 ? `${room.name} 예약 · ${dayLabel(addDays(mon, pickedDays[0]))}` : `${room.name} 예약${pickedDays.length ? ` · ${pickedDays.map((d) => WEEKDAYS[d]).join('·')}요일` : ''}`}
      onClose={close}
      busy={busy}
      width={notify.on ? 760 : 480}
      footer={
        <>
          <PrimaryButton
            text={busy ? '예약 중...' : `${slotsOf().length}칸 예약${notify.on && notify.ids.length ? ` + ${notify.ids.length}분께 안내` : ''}`}
            disabled={busy || !slotsOf().length || clashes === undefined || clashes.length > 0 || (notify.on && !notify.ids.length)}
            onClick={go}
          />
          <DefaultButton text="닫기" disabled={busy} onClick={close} />
        </>
      }
    >
      {closeEl}
      <TextField label="쓰는 일" placeholder="예: 2-3 과학 실험, 동아리" value={what} onChange={(_, v) => setWhat(v || '')} disabled={busy} autoFocus />
      <div style={{ marginTop: 10, fontWeight: 600, fontSize: 14 }}>요일·교시 고르기</div>
      <div className={styles.muted} style={{ fontSize: 12 }}>
        예약할 칸을 모두 눌러 주세요(예: 월 7교시, 수 6·7교시). 이름이 적힌 칸은 다른 선생님이 이미 잡은 칸입니다.
      </div>
      <div className={styles.tableWrap} style={{ marginTop: 4 }}>
        <table className={styles.roomPickGrid}>
          <thead>
            <tr>
              <th />
              {WEEKDAYS.map((w, d) => (
                <th key={w}>
                  {w} <span className={styles.muted}>{shortDay(addDays(mon, d)).replace(/\(.\)$/, '')}</span>
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {Array.from({ length: p.periods }, (_, i) => i + 1).map((per) => (
              <tr key={per}>
                <th className={styles.roomPeriod}>{per}교시</th>
                {WEEKDAYS.map((w, d) => {
                  const k = cellKey(d, per);
                  const t = taken(d, per);
                  // 반복 마지막 주까지 다 지난 칸만 끈다(지난 주차는 예약에서 빠짐)
                  const past = isPastSlot(addDays(mon, d + (weeks - 1) * 7), per, now, roomSet);
                  const on = cells.indexOf(k) >= 0;
                  return (
                    <td key={w}>
                      {t ? (
                        <span className={styles.muted} title={t.what}>
                          {t.by}
                        </span>
                      ) : (
                        <button
                          type="button"
                          className={`${styles.roomPickCell} ${on ? styles.roomPickOn : ''}`}
                          disabled={past}
                          aria-pressed={on}
                          aria-label={`${w} ${per}교시`}
                          onClick={() => toggleCell(k, !on)}
                        >
                          {on ? '✓' : ''}
                        </button>
                      )}
                    </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <Dropdown
        label="반복"
        selectedKey={weeks}
        options={REPEAT.map((n) => ({ key: n, text: n === 1 ? '이번 주만' : `매주 같은 요일 ${n}주(${shortDay(addDays(mon, 4 + (n - 1) * 7)).replace(/\(.\)$/, '')}까지)` }))}
        onChange={(_, o) => o && setWeeks(Number(o.key))}
        styles={{ root: { marginTop: 10 } }}
      />
      <RoomNotify graph={p.graph} config={p.config} data={p.data} value={notify} onChange={setNotify} onTeachers={(t) => (teachersRef.current = t)}
        busy={busy}
        preview={noticeFor(slotsOf())}
      />
      {offs.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 10 } }}>
          공휴일이 {offs.length}일 들어 있습니다: {offs.join(', ')}. 이날도 그대로 예약됩니다.{weeks > 1 ? ' 빼려면 반복 주 수를 줄여 주세요.' : ''}
        </MessageBar>
      )}
      {clashes === undefined && slotsOf().length > 0 && <div className={styles.muted} style={{ marginTop: 8 }}>겹치는 예약이 있는지 확인하는 중…</div>}
      {clashes && clashes.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 10 } }}>
          이미 예약된 칸이 있어 예약할 수 없습니다: {clashes.join(', ')}
          <br />
          겹치는 칸을 빼거나 반복 주 수를 줄이면 예약 단추가 켜집니다. 안내 채팅도 예약이 되어야 갑니다.
        </MessageBar>
      )}
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 10 } }}>
          {err}
        </MessageBar>
      )}
    </Sheet>
  );
}

// ---------------------------------------------------------------- 내 예약

function MineTab(p: ITabProps): React.ReactElement {
  const { store, rooms, me } = p;
  const today = isoDate();
  const [list, setList] = React.useState<{ room: IRoom; date: string; period: number; b: IBooking }[] | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [msg, setMsg] = React.useState<IBarMsg | undefined>();
  const [ask, askEl] = useConfirm();
  const reqRef = React.useRef(0);

  /** 읽지 못한 특별실·주(나머지는 그대로 보여 준다, M-16) */
  const [missed, setMissed] = React.useState<string[]>([]);
  const load = React.useCallback(() => {
    const n = ++reqRef.current;
    setErr(undefined);
    setList(undefined);
    setMissed([]);
    // 특별실마다 예약 파일 목록을 한 번 읽고 이번 주부터 있는 주 파일만 읽는다(17주를 하나씩 묻지 않음, M-41·M-27)
    const start = mondayOf(today);
    pool(rooms, 4, (room) =>
      store.weeksIn(room.id, start, '9999-12-31').then(
        (r) => ({ room, weeks: r.weeks, failed: r.failed.map((w) => `${room.name} ${shortDay(w)} 주`) }),
        () => ({ room, weeks: [] as IRoomWeek[], failed: [room.name] })
      )
    )
      .then((res) => {
        const out: { room: IRoom; date: string; period: number; b: IBooking }[] = [];
        const miss: string[] = [];
        for (const { room, weeks, failed } of res) {
          miss.push(...failed);
          for (const w of weeks)
            for (const key of Object.keys(w.slots)) {
              const b = w.slots[key];
              const s = splitSlot(key);
              if (isBooker(b, me) && s.date >= today) out.push({ room, ...s, b });
            }
        }
        out.sort((a, b) => (a.date !== b.date ? (a.date < b.date ? -1 : 1) : a.period - b.period));
        if (n !== reqRef.current) return;
        // 모두 읽지 못했으면 오류로, 일부만이면 읽은 것을 보여 주고 알린다
        if (miss.length && miss.length >= rooms.length && !out.length && res.every((x) => !x.weeks.length)) setErr('예약을 읽지 못했습니다.');
        else {
          setList(out);
          setMissed(miss);
        }
      })
      .catch((e) => n === reqRef.current && setErr(friendlyError(e)));
  }, [store, rooms, today]);
  React.useEffect(load, [load]);

  const cancel = async (x: { room: IRoom; date: string; period: number; b: IBooking }): Promise<void> => {
    if (!(await ask(`${x.room.name} ${dayLabel(x.date)} ${x.period}교시 예약을 취소할까요?`, '예약 취소하기', { cancelText: '닫기' }))) return;
    try {
      const w = await store.cancel(x.room.id, x.date, x.period, { byEmail: x.b.byEmail, at: x.b.at, byId: x.b.byId });
      if (!w.removed) {
        load();
        setMsg({ ok: false, warn: true, text: '이미 취소됐거나 그사이 바뀐 예약입니다. 목록을 새로 불러왔으니 다시 확인해 주세요.' });
        return;
      }
      audit('rooms', '특별실 예약 취소', 1, `${x.room.name} ${x.date} ${x.period}교시`);
      setList((l) => (l ? l.filter((y) => !(y.room.id === x.room.id && y.date === x.date && y.period === x.period)) : l));
      setMsg({ ok: true, text: `${x.room.name} ${dayLabel(x.date)} ${x.period}교시 예약을 취소했습니다.` });
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
    }
  };

  if (err)
    return (
      <MessageBar messageBarType={MessageBarType.error} isMultiline>
        {err} <Link onClick={load}>다시 시도</Link>
      </MessageBar>
    );
  if (!list) return <Spinner size={SpinnerSize.medium} label="앞으로의 내 예약을 찾는 중..." />;
  return (
    <div>
      {askEl}
      <p className={styles.muted}>오늘부터 잡힌 내 예약을 모두 보여 줍니다(예약은 약 6달 뒤까지만 받습니다).</p>
      {missed.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          {missed.length}곳은 읽지 못해 목록에서 빠졌습니다: {missed.slice(0, 5).join(', ')}
          {missed.length > 5 ? ' 등' : ''}. <Link onClick={load}>다시 시도</Link>
        </MessageBar>
      )}
      {msg && (
        <MessageBar messageBarType={barType(msg)} isMultiline onDismiss={() => setMsg(undefined)}>
          {msg.text}
        </MessageBar>
      )}
      {!list.length ? (
        <div className={styles.empty}>
          <div className={styles.emptyIcon}>🗓️</div>
          <p>예약이 없습니다.</p>
        </div>
      ) : (
        <div className={styles.tableWrap}>
          {/* 휴대폰(480px 이하)에서는 줄마다 카드: 날짜·교시 / 특별실 / 무엇 · 취소(1.62 D3) */}
          <table className={`${styles.table} ${styles.roomMineTable}`}>
            <thead>
              <tr>
                <th>날짜</th>
                <th>교시</th>
                <th>특별실</th>
                <th>무엇</th>
                <th />
              </tr>
            </thead>
            <tbody>
              {list.map((x) => (
                <tr key={`${x.room.id}|${x.date}|${x.period}`}>
                  <td className={styles.roomMineDate}>{dayLabel(x.date)}</td>
                  <td className={`${styles.roomPeriod} ${styles.roomMinePeriod}`}>{x.period}교시</td>
                  <td className={styles.roomMineRoom}>
                    {x.room.name}
                    {x.room.hidden && <span className={`${styles.roleTag} ${styles.roomHiddenTag}`}>숨긴 특별실</span>}
                  </td>
                  <td className={styles.roomMineWhat}>{x.b.what}</td>
                  <td className={styles.roomMineAct}>
                    <button type="button" className={styles.dutyBtn} aria-label={`${dayLabel(x.date)} ${x.period}교시 ${x.room.name} 예약 취소`} onClick={() => cancel(x)}>
                      취소
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}

// ---------------------------------------------------------------- 특별실 설정(관리자)

function SetupTab(p: IProps): React.ReactElement {
  const cur = p.data.settings.rooms;
  // 보이는 특별실(표, 순서 바꾸기)과 숨긴 특별실(보관)을 따로 둔다. 저장할 때 보이는 것 뒤에 숨긴 것을 붙인다
  const init = (): IRoom[] => visibleRooms((cur && cur.list) || []).map((r) => ({ ...r }));
  const initHidden = (): IRoom[] => hiddenRooms((cur && cur.list) || []).map((r) => ({ ...r }));
  const [rows, setRows] = React.useState<IRoom[]>(init);
  const [hid, setHid] = React.useState<IRoom[]>(initHidden);
  const [periods, setPeriods] = React.useState(periodsOf(cur));
  const initEnds = (): string[] => ((cur && cur.periodEnds) || []).map((x) => normTime(x) || '');
  const [ends, setEnds] = React.useState<string[]>(initEnds);
  /** 저장할 교시 끝 시각(교시 수만큼, 뒤쪽 빈 칸은 뺌). 다 비면 undefined */
  const endsToSave = (): string[] | undefined => {
    const out = Array.from({ length: periods }, (_, i) => normTime(ends[i]) || '');
    while (out.length && !out[out.length - 1]) out.pop();
    return out.length ? out : undefined;
  };
  const [busy, setBusy] = React.useState(false);
  const [msg, setMsg] = React.useState<IBarMsg | undefined>();
  const [ask, askEl] = useConfirm();
  const store = React.useMemo(() => new RoomStore(p.graph, p.data.settingsLoc), [p.graph, p.data.settingsLoc]);
  /** 빼기 전에 앞으로의 예약 수를 세는 중인 특별실 */
  const [counting, setCounting] = React.useState<string | undefined>();
  const dirty =
    JSON.stringify(rows) !== JSON.stringify(init()) ||
    JSON.stringify(hid) !== JSON.stringify(initHidden()) || periods !== periodsOf(cur) || JSON.stringify(endsToSave() || []) !== JSON.stringify((cur && cur.periodEnds) || []);
  // 저장할 때 다른 관리자가 그사이 바꾼 것이 함께 오면, 내가 손대지 않은 칸은 그 값으로
  const saved0 = { rows: init(), hid: initHidden(), periods: periodsOf(cur), ends: initEnds() };
  useFollow(saved0, (was, now) => {
    setRows((x) => follow(x, was.rows, now.rows));
    setHid((x) => follow(x, was.hid, now.hid));
    setPeriods((x) => follow(x, was.periods, now.periods));
    setEnds((x) => follow(x, was.ends, now.ends));
  });
  useLeaveGuard(busy ? 'busy' : dirty && !same({ rows, hid, periods, ends }, saved0) && 'dirty');
  const badEnds = Array.from({ length: periods }, (_, i) => i).filter((i) => !!(ends[i] || '').trim() && !normTime(ends[i]));
  /** 앞 교시보다 끝 시각이 늦지 않은 교시(M-26) */
  const orderEnds = endsOutOfOrder(Array.from({ length: periods }, (_, i) => normTime(ends[i]) || ''));
  const set = (i: number, patch: Partial<IRoom>): void => setRows((x) => x.map((r, j) => (j === i ? { ...r, ...patch } : r)));
  const ds = useDragSort();
  const moveTo = (a: number, b: number): void => setRows((x) => reorder(x, a, b));

  /**
   * 특별실 숨기기(1.62.0: 실제로 지우지 않고 보관). 저장된 특별실이면 앞으로의 예약 수를 세어 확인받는다.
   * 아직 저장하지 않은 새 줄은 그냥 뺀다
   */
  const remove = async (i: number): Promise<void> => {
    const r = rows[i];
    const saved = ((cur && cur.list) || []).some((x) => x.id === r.id);
    let n: number | undefined = 0;
    if (saved) {
      setCounting(r.id);
      try {
        const today = isoDate();
        const got = await store.weeksIn(r.id, mondayOf(today), '9999-12-31');
        n = got.failed.length ? undefined : got.weeks.reduce((s, w) => s + Object.keys(w.slots).filter((k) => splitSlot(k).date >= today).length, 0);
      } catch {
        n = undefined;
      } finally {
        setCounting(undefined);
      }
    }
    if (!saved) {
      setRows((x) => x.filter((y) => y.id !== r.id));
      return;
    }
    const name = r.name.trim() || '이름 없는 특별실';
    const lines = [`'${name}' 특별실을 숨길까요?`, '• 예약 화면 목록에서 빠지고 새 예약을 받지 않습니다.'];
    if (n === undefined) lines.push('• 앞으로의 예약 수를 확인하지 못했습니다. 이미 잡힌 예약은 내 예약 탭에 그대로 보입니다.');
    else if (n > 0) lines.push(`• ${aheadText(n)}은 예약하신 분의 내 예약 탭에 그대로 보이고 취소할 수 있습니다.`);
    lines.push("• 아래 '숨긴 특별실'에서 다시 보이게 할 수 있습니다. 저장을 눌러야 반영됩니다.");
    if (!(await ask(lines.join('\n'), '특별실 숨기기'))) return;
    setRows((x) => x.filter((y) => y.id !== r.id));
    setHid((x) => x.concat({ ...r, hidden: true }));
  };

  /** 숨긴 특별실을 다시 보이게(표 맨 아래로). 저장을 눌러야 반영 */
  const unhide = (id: string): void => {
    const r = hid.find((x) => x.id === id);
    if (!r) return;
    const back: IRoom = { ...r };
    delete back.hidden;
    setHid((x) => x.filter((y) => y.id !== id));
    setRows((x) => x.concat(back));
  };

  const save = async (): Promise<void> => {
    const shownList = rows.map((r) => ({ ...r, name: r.name.trim(), desc: (r.desc || '').trim() || undefined })).filter((r) => r.name);
    // 숨긴 특별실은 이름이 비어도 남긴다(예약 파일과 이어지는 번호를 잃지 않게)
    const hiddenList = hid.map((r) => ({ ...r, name: r.name.trim() || '이름 없는 특별실', hidden: true }));
    const list = [...shownList, ...hiddenList];
    const names = list.map((r) => r.name);
    const dup = names.find((n, i) => names.indexOf(n) !== i);
    if (dup) {
      // 숨긴 특별실과 이름이 겹치면 까닭을 알 수 있게(1.62 2회차 C13)
      const inHidden = hiddenList.some((r) => r.name === dup);
      setMsg({
        ok: false,
        text: inHidden
          ? `'${dup}' 이름의 특별실이 이미 있습니다(숨긴 특별실 포함). 아래 숨긴 특별실을 다시 보이게 하거나 다른 이름을 적어 주세요.`
          : `'${dup}' 이름의 특별실이 둘 있습니다. 이름을 다르게 적어 주세요.`
      });
      return;
    }
    if (badEnds.length) {
      setMsg({ ok: false, text: `${badEnds.map((i) => `${i + 1}교시`).join(', ')} 끝 시각을 09:40처럼 적어 주세요.` });
      return;
    }
    if (orderEnds.length) {
      setMsg({ ok: false, text: `${orderEnds.map((i) => `${i + 1}교시`).join(', ')} 끝 시각이 앞 교시보다 늦어야 합니다. 시각을 확인해 주세요.` });
      return;
    }
    if (!shownList.length && !(await ask('특별실 목록을 저장할까요?\n• 특별실이 하나도 없어 예약 화면이 비게 됩니다.', '그래도 저장'))) return;
    setBusy(true);
    setMsg(undefined);
    try {
      const periodEnds = endsToSave();
      const next = await saveSettingsAs(
        p.graph,
        p.data,
        { ...p.data.settings, rooms: { list, periods, ...(periodEnds ? { periodEnds } : {}) } },
        'rooms',
        shortName(p.data.me.displayName)
      );
      p.onSettings(next);
      audit('rooms', '특별실 설정', list.length);
      // 저장하는 사이 이어 적은 것이 있으면 그대로 둔다(R5E-1: 저장된 것은 useFollow가 따라감)
      setRows((x) => (same(x, rows) ? shownList.map((r) => ({ ...r })) : x));
      setHid((x) => (same(x, hid) ? hiddenList.map((r) => ({ ...r })) : x));
      setMsg({ ok: true, text: `특별실 ${shownList.length}곳${hiddenList.length ? `(숨긴 특별실 ${hiddenList.length}곳 따로)` : ''}, 하루 ${periods}교시로 저장했습니다.` });
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className={styles.section} style={{ marginTop: 0 }}>
      {askEl}
      <h3 className={styles.h3} style={{ marginTop: 0 }}>
        특별실 목록 <span className={styles.countPill}>{rows.length}곳</span>
      </h3>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        이름을 바꿔도 예약은 그대로 남습니다. 특별실을 숨기면 예약 화면에서 빠지고 새 예약을 받지 않지만, 이미 잡힌 예약은 내 예약 탭에 그대로 보이고 취소할 수 있습니다. 순서는 줄 왼쪽 손잡이를 끌어서 바꿉니다.
      </p>
      <p className={styles.muted}>
        참고: 예약·투표 응답·회람 확인은 앱 설정 폴더(SharePoint)에 파일로 저장됩니다. 그 폴더에서 파일을 직접 고치거나 지우면 앱 기록도 함께 바뀌니, 선생님들께 예약은 이
        화면에서만 다뤄 달라고 안내해 주세요.
      </p>
      {rows.length === 0 && (
        <div className={styles.empty}>
          <div className={styles.emptyIcon}>🔬</div>
          <p>{hid.length ? '예약 화면에 보이는 특별실이 없습니다. 아래 숨긴 특별실을 다시 보이게 하거나 새로 더해 주세요.' : '아직 등록한 특별실이 없습니다. 아래 단추로 과학실·음악실 같은 특별실을 더해 주세요.'}</p>
        </div>
      )}
      <div className={styles.tableWrap} style={rows.length === 0 ? { display: 'none' } : undefined}>
        <table className={`${styles.table} ${styles.roomSetupTable}`}>
          <thead>
            <tr>
              <th className={styles.roomOrderCol}>순서</th>
              <th>이름</th>
              <th className={styles.roomDescCol}>설명(위치·안내)</th>
              <th className={styles.roomActCol} />
            </tr>
          </thead>
          <tbody>
            {rows.map((r, i) => (
              <tr key={r.id} ref={ds.rowRef('rooms', i)} className={ds.rowClass('rooms', i)}>
                <td className={styles.roomHandleCell}>
                  {ds.handle('rooms', i, rows.length, r.name || `${i + 1}번째 특별실`, moveTo)}
                </td>
                <td className={styles.roomNameCell}>
                  <RoomNameInput value={r.name} onChange={(v) => set(i, { name: v })} />
                </td>
                <td className={styles.roomDescCell}>
                  <input
                    className={`${styles.dutyInput} ${styles.roomDescInput}`}
                    value={r.desc || ''}
                    title={r.desc || ''}
                    aria-label="설명(위치·안내)"
                    placeholder="예: 본관 3층, 열쇠는 과학부"
                    onChange={(e) => set(i, { desc: e.target.value })}
                  />
                </td>
                <td className={styles.roomActCell}>
                  <button type="button" className={styles.dutyBtn} disabled={!!counting || busy} onClick={() => remove(i)}>
                    {counting === r.id ? '확인 중…' : ((cur && cur.list) || []).some((x) => x.id === r.id) ? '숨기기' : '빼기'}
                  </button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      {hid.length > 0 && (
        <div style={{ marginTop: 12 }}>
          <b style={{ fontSize: 13 }}>숨긴 특별실 {hid.length}곳</b>
          <p className={styles.muted} style={{ margin: '2px 0 4px' }}>
            예약 화면에 보이지 않고 새 예약을 받지 않습니다. 이미 잡힌 예약은 내 예약 탭에 그대로 있습니다.
          </p>
          <div className={styles.roomHiddenList}>
            {hid.map((r) => (
              <HiddenRoomRow
                key={r.id}
                room={r}
                store={store}
                saved={((cur && cur.list) || []).some((x) => x.id === r.id)}
                busy={busy}
                onUnhide={() => unhide(r.id)}
              />
            ))}
          </div>
        </div>
      )}
      <div className={styles.filterRow} style={{ marginTop: 10 }}>
        <button type="button" className={styles.pillBtn} style={{ marginLeft: 0 }} onClick={() => setRows((x) => x.concat({ id: newRoomId(), name: '', desc: '' }))}>
          ＋ 특별실 더하기
        </button>
        <span>하루 교시 수</span>
        <Dropdown
          selectedKey={periods}
          options={[1, 2, 3, 4, 5, 6, 7, 8, 9, 10].map((n) => ({ key: n, text: `${n}교시` }))}
          onChange={(_, o) => o && setPeriods(Number(o.key))}
          styles={{ root: { width: 100 } }}
        />
      </div>
      <div style={{ marginTop: 12 }}>
        <b style={{ fontSize: 13 }}>교시 끝 시각</b>
        <p className={styles.muted} style={{ margin: '2px 0 0' }}>
          적어 둔 교시는 오늘 그 시각이 지나면 예약을 받지 않습니다. 비워 둔 교시는 막지 않습니다(학교 시정에 맞춰 적어 주세요).
        </p>
        <div className={styles.roomEnds}>
          {Array.from({ length: periods }, (_, i) => (
            <label key={i} className={`${styles.roomEndItem} ${badEnds.indexOf(i) >= 0 || orderEnds.indexOf(i) >= 0 ? styles.roomEndBad : ''}`}>
              {i + 1}교시
              <input
                className={styles.dutyInput}
                type="time"
                value={ends[i] || ''}
                aria-label={`${i + 1}교시 끝 시각`}
                onChange={(e) => {
                  const v = e.target.value;
                  setEnds((x) => {
                    const n = x.slice();
                    while (n.length <= i) n.push('');
                    n[i] = v;
                    return n;
                  });
                }}
              />
            </label>
          ))}
        </div>
      </div>
      {periods < periodsOf(cur) && (
        <p className={styles.muted} style={{ fontSize: 12 }}>
          교시 수를 줄여도 이미 잡힌 뒤 교시 예약은 표에 계속 보이고 취소할 수 있습니다. 새 예약만 받지 않습니다.
        </p>
      )}
      <div className={styles.filterRow} style={{ marginTop: 10 }}>
        <PrimaryButton text={busy ? '저장 중...' : '저장'} disabled={busy || !dirty} onClick={save} />
        <DefaultButton
          text="되돌리기"
          disabled={busy || !dirty}
          onClick={() => {
            setRows(init());
            setHid(initHidden());
            setPeriods(periodsOf(cur));
            setEnds(initEnds());
          }}
        />
        {dirty && !msg && <span className={styles.muted}>저장하지 않은 변경이 있습니다.</span>}
        {msg && <span className={msg.ok ? styles.okText : styles.badText}>{msg.text}</span>}
      </div>
    </div>
  );
}

/**
 * 숨긴 특별실 한 줄(설정 탭): 이름 · 다시 보이기 · '예약 N건 보기'(1.62 검토 1회차).
 * 숨긴 특별실에 남은 남의 예약을 관리자가 확인할 수 있게 앞으로의 예약을 세어 펼쳐 보인다
 */
function HiddenRoomRow(p: { room: IRoom; store: RoomStore; saved: boolean; busy: boolean; onUnhide: () => void }): React.ReactElement {
  const { room, store, saved } = p;
  const [list, setList] = React.useState<{ date: string; period: number; b: IBooking }[] | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [open, setOpen] = React.useState(false);
  /** '다시 시도'를 누른 횟수(누르면 다시 센다) */
  const [tries, setTries] = React.useState(0);
  React.useEffect(() => {
    if (!saved) return;
    let alive = true;
    setErr(undefined);
    const today = isoDate();
    store
      .weeksIn(room.id, mondayOf(today), '9999-12-31')
      .then((r) => {
        if (r.failed.length) throw new Error(`${r.failed.length}주 예약 파일을 읽지 못했습니다.`);
        const out: { date: string; period: number; b: IBooking }[] = [];
        for (const w of r.weeks)
          for (const key of Object.keys(w.slots)) {
            const s = splitSlot(key);
            if (s.date >= today) out.push({ ...s, b: w.slots[key] });
          }
        out.sort((a, b) => (a.date !== b.date ? (a.date < b.date ? -1 : 1) : a.period - b.period));
        if (alive) setList(out);
      })
      .catch((e) => alive && setErr(friendlyError(e)));
    return () => {
      alive = false;
    };
  }, [store, room.id, saved, tries]);
  const name = room.name || '이름 없는 특별실';
  return (
    <div className={styles.roomHiddenRow}>
      <div className={styles.roomHiddenHead}>
        <b className={styles.roomHiddenName}>{name}</b>
        <button type="button" className={styles.roomUnhideBtn} disabled={p.busy} aria-label={`${name} 다시 보이기`} onClick={p.onUnhide}>
          다시 보이기
        </button>
        {saved && !list && !err && <span className={styles.muted}>예약 세는 중…</span>}
        {err && (
          <span className={styles.badText}>
            예약을 읽지 못했습니다({err}) <Link onClick={() => setTries((n) => n + 1)}>다시 시도</Link>
          </span>
        )}
        {list && !list.length && <span className={styles.muted}>앞으로 잡힌 예약 없음</span>}
        {list && list.length > 0 && (
          <button type="button" className={styles.roomUnhideBtn} aria-expanded={open} onClick={() => setOpen((x) => !x)}>
            {open ? '예약 닫기' : `예약 ${list.length}건 보기`}
          </button>
        )}
      </div>
      {open && list && list.length > 0 && (
        <ul className={styles.roomHiddenBookings}>
          {list.map((x) => (
            <li key={`${x.date}|${x.period}`}>
              {dayLabel(x.date)} {x.period}교시 · {x.b.by} 선생님{x.b.what ? ` · ${x.b.what}` : ''}
            </li>
          ))}
        </ul>
      )}
    </div>
  );
}

/**
 * 특별실 이름 칸: 긴 이름도 잘리지 않게 칸 폭에서 줄을 바꿔 모두 보이는 여러 줄 칸(내용 높이에 맞춰 늘어남).
 * 이름은 한 줄 글이라 줄바꿈(Enter·붙여 넣은 줄바꿈)은 넣지 않는다
 */
function RoomNameInput(p: { value: string; onChange: (v: string) => void }): React.ReactElement {
  const ref = React.useRef<HTMLTextAreaElement>(null);
  const fit = (): void => {
    const el = ref.current;
    if (!el) return;
    el.style.height = 'auto';
    el.style.height = `${el.scrollHeight + 2}px`;
  };
  React.useLayoutEffect(fit, [p.value]);
  React.useEffect(() => {
    // 화면 폭이 바뀌면(휴대폰 돌리기 등) 줄 수가 달라진다
    window.addEventListener('resize', fit);
    return () => window.removeEventListener('resize', fit);
  }, []);
  return (
    <textarea
      ref={ref}
      rows={1}
      className={`${styles.dutyInput} ${styles.roomNameInput}`}
      value={p.value}
      aria-label="특별실 이름"
      placeholder="예: 과학실 1"
      onKeyDown={(e) => {
        if (e.key === 'Enter') e.preventDefault();
      }}
      onChange={(e) => p.onChange(e.target.value.replace(/[\r\n]+/g, ' '))}
    />
  );
}
