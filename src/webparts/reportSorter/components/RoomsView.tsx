import * as React from 'react';
import {
  DefaultButton,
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
import { IAppConfig, IAppData, IAppSettings, isAdmin, saveSettingsAs } from '../services/config';
import { Graph } from '../services/graph';
import { shortName } from '../services/classify';
import { isoDate } from '../services/dates';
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
  slotKey,
  splitSlot
} from '../services/rooms';
import { FeatureIntro, FeaturePivot, Guide, useFirstTab, FeatureTitle } from './Guide';
import { useConfirm } from './Confirm';
import { Sheet } from './Sheet';
import { IRoomNotify, RoomNotify } from './RoomNotify';
import { ITeacher } from '../services/teachers';
import { featureLink } from '../services/enrollment';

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

export function RoomsView(props: IProps): React.ReactElement {
  const { data, graph, config } = props;
  const store = React.useMemo(() => new RoomStore(graph, data.settingsLoc), [graph, data.settingsLoc]);
  const admin = isAdmin(config, data);
  const rooms = (data.settings.rooms && data.settings.rooms.list) || [];
  const firstTab = useFirstTab('rooms', { setup: admin }) as Tab;
  const [tab, setTab] = React.useState<Tab>(rooms.length || !admin ? firstTab : 'setup');
  const me = { name: shortName(data.me.displayName), email: (data.me.mail || data.me.userPrincipalName || '').toLowerCase() };

  return (
    <div>
      <FeatureTitle feature="rooms" icon="🔬" name="특별실 예약" />
      <FeatureIntro feature="rooms" />
      <Guide id="rooms" />
      <FeaturePivot feature="rooms" selected={tab} onSelect={(k) => setTab(k as Tab)} show={{ setup: admin }} headersOnly />
      <div style={{ marginTop: 12 }}>
        {tab !== 'setup' && !rooms.length && (
          <MessageBar messageBarType={MessageBarType.info}>아직 등록된 특별실이 없습니다. {admin ? '특별실 설정 탭에서 더해 주세요.' : '관리자에게 알려 주세요.'}</MessageBar>
        )}
        {tab === 'book' && rooms.length > 0 && <BookTab {...props} store={store} rooms={rooms} admin={admin} me={me} />}
        {tab === 'mine' && rooms.length > 0 && <MineTab {...props} store={store} rooms={rooms} me={me} />}
        {tab === 'setup' && admin && <SetupTab {...props} />}
      </div>
    </div>
  );
}

interface ITabProps extends IProps {
  store: RoomStore;
  rooms: IRoom[];
  me: { name: string; email: string };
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
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [ask, askEl] = useConfirm();
  const room = rooms.find((r) => r.id === roomId) || rooms[0];
  const periods = periodsOf(p.data.settings.rooms);
  const dates = [0, 1, 2, 3, 4].map((i) => addDays(week, i));

  const load = React.useCallback(() => {
    setErr(undefined);
    setData(undefined);
    store
      .week(room.id, week)
      .then(setData)
      .catch((e: Error) => setErr(e.message));
  }, [store, room.id, week]);
  React.useEffect(load, [load]);

  const cancel = async (date: string, period: number, b: IBooking): Promise<void> => {
    const mine = b.byEmail === me.email;
    if (!(await ask(`${room.name} ${dayLabel(date)} ${period}교시 예약${mine ? '' : `(${b.by} 선생님)`}을 취소할까요?`, '예약 취소'))) return;
    try {
      const w = await store.cancel(room.id, date, period, mine ? me.email : undefined);
      setData(w);
      audit('rooms', '특별실 예약 취소', 1, `${room.name} ${date} ${period}교시`);
      setMsg({ ok: true, text: `${dayLabel(date)} ${period}교시 예약을 취소했습니다.` });
    } catch (e) {
      setMsg({ ok: false, text: (e as Error).message });
    }
  };

  return (
    <div>
      {askEl}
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
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.warning} isMultiline onDismiss={() => setMsg(undefined)}>
          {msg.text}
        </MessageBar>
      )}
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          예약을 읽지 못했습니다: {err} <Link onClick={load}>다시 시도</Link>
        </MessageBar>
      )}
      {!data && !err && <Spinner size={SpinnerSize.medium} label="예약을 불러오는 중..." />}
      {data && (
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
              {Array.from({ length: periods }, (_, i) => i + 1).map((per) => (
                <tr key={per}>
                  <th className={styles.periodCell}>{per}교시</th>
                  {dates.map((d) => {
                    const b = data.slots[slotKey(d, per)];
                    const past = d < today;
                    if (b) {
                      const mine = b.byEmail === me.email;
                      return (
                        <td key={d} className={mine ? styles.roomMine : styles.roomTaken} title={`예약: ${b.at ? b.at.slice(0, 16).replace('T', ' ') : ''}`}>
                          <span className={styles.roomWho}>{b.by}</span>
                          {b.what && <span className={styles.roomWhat}>{b.what}</span>}
                          {!past && (mine || p.admin) && (
                            <button type="button" className={styles.roomX} onClick={() => cancel(d, per, b)}>
                              ✕ 취소
                            </button>
                          )}
                        </td>
                      );
                    }
                    if (past) return <td key={d} />;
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
      {pick && data && (
        <BookDialog
          {...p}
          room={room}
          periods={periods}
          week={data}
          at={pick}
          onDone={(w, text, ok) => {
            if (w) setData(w);
            else load();
            setMsg({ ok, text });
            setPick(undefined);
          }}
          onDismiss={() => setPick(undefined)}
        />
      )}
    </div>
  );
}

const WEEKDAYS = ['월', '화', '수', '목', '금'];

function BookDialog(
  p: ITabProps & {
    room: IRoom;
    periods: number;
    week: IRoomWeek;
    at: { date: string; period: number };
    onDone: (w: IRoomWeek | undefined, text: string, ok: boolean) => void;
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
  const todayIso = isoDate(new Date());
  const toggleCell = (k: string, on: boolean): void => setCells((x) => (on ? x.filter((y) => y !== k).concat(k) : x.filter((y) => y !== k)));
  /** 고른 칸 × 반복 주(지난 날은 뺌) */
  const slotsOf = (): { date: string; period: number }[] => {
    const out: { date: string; period: number }[] = [];
    for (let w = 0; w < Math.max(1, weeks); w++)
      for (const k of cells) {
        const [d, per] = k.split('|').map(Number);
        const date = addDays(mon, d + w * 7);
        if (date >= todayIso) out.push({ date, period: per });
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
        .findClashes(room.id, list, me.email)
        .then((c) => alive && setClashes(c.map(clashText)))
        .catch(() => alive && setClashes([]));
    }, 250);
    return () => {
      alive = false;
      clearTimeout(t);
    };
  }, [slotSig]);
  const [notify, setNotify] = React.useState<IRoomNotify>({ on: false, ids: [], note: '' });
  const teachersRef = React.useRef<ITeacher[]>([]);
  /** 이번 주 그 칸을 다른 분이 잡았으면 */
  const taken = (d: number, per: number): IBooking | undefined => {
    const b = p.week.slots[slotKey(addDays(mon, d), per)];
    return b && b.byEmail !== me.email ? b : undefined;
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
      const r = await store.bookAll(room.id, slots, { by: me.name, byEmail: me.email, what: what.trim(), at: new Date().toISOString() });
      if (r.clashes.length) {
        setClashes(r.clashes.map(clashText));
        setErr('이미 다른 선생님이 예약한 칸이 있어 예약하지 않았습니다. 겹치는 칸을 빼고 다시 눌러 주세요.');
        setBusy(false);
        return;
      }
      audit('rooms', '특별실 예약', r.ok.length, `${room.name} ${at.date}`);
      // 안내 채팅(켰을 때만, 실제로 잡은 칸만 알린다)
      let sent = '';
      if (notify.on && notify.ids.length && r.ok.length) {
        const html = noticeFor(r.ok.map((k) => splitSlot(k)));
        const failed: string[] = [];
        let n = 0;
        for (const id of notify.ids) {
          if (id === p.data.me.id) continue;
          const t = teachersRef.current.find((x) => x.id === id);
          try {
            await p.graph.sendOneOnOne(p.data.me.id, id, html);
            n++;
          } catch {
            failed.push(t ? t.name : id);
          }
        }
        audit('rooms', '특별실 예약 안내', n);
        sent = ` 안내 채팅을 ${n}분께 보냈습니다.${failed.length ? ` (못 보낸 분: ${failed.join(', ')})` : ''}`;
      }
      const w = weeks === 1 ? await store.week(room.id, p.week.week).catch(() => undefined) : undefined;
      p.onDone(
        w,
        `${room.name} ${r.ok.length}칸을 예약했습니다.${sent}`,
        true
      );
    } catch (e) {
      setErr((e as Error).message);
      setBusy(false);
    }
  };

  return (
    <Sheet
      title={pickedDays.length === 1 ? `${room.name} 예약 · ${dayLabel(addDays(mon, pickedDays[0]))}` : `${room.name} 예약${pickedDays.length ? ` · ${pickedDays.map((d) => WEEKDAYS[d]).join('·')}요일` : ''}`}
      onClose={p.onDismiss}
      busy={busy}
      width={notify.on ? 760 : 480}
      footer={
        <>
          <PrimaryButton
            text={busy ? '예약 중...' : `${slotsOf().length}칸 예약${notify.on && notify.ids.length ? ` + ${notify.ids.length}분께 안내` : ''}`}
            disabled={busy || !slotsOf().length || clashes === undefined || clashes.length > 0 || (notify.on && !notify.ids.length)}
            onClick={go}
          />
          <DefaultButton text="닫기" onClick={p.onDismiss} />
        </>
      }
    >
      <TextField label="무엇에 쓰나요" placeholder="예: 2-3 과학 실험, 동아리" value={what} onChange={(_, v) => setWhat(v || '')} autoFocus />
      <div style={{ marginTop: 10, fontWeight: 600, fontSize: 14 }}>요일·교시 고르기</div>
      <div className={styles.muted} style={{ fontSize: 12 }}>
        예약할 칸을 모두 누르세요(예: 월 7교시, 수 6·7교시). 이름이 적힌 칸은 다른 선생님이 이미 잡은 칸입니다.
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
                <th>{per}교시</th>
                {WEEKDAYS.map((w, d) => {
                  const k = cellKey(d, per);
                  const t = taken(d, per);
                  const past = addDays(mon, d + (weeks - 1) * 7) < todayIso;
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

const MINE_WEEKS = 8;

function MineTab(p: ITabProps): React.ReactElement {
  const { store, rooms, me } = p;
  const today = isoDate();
  const [list, setList] = React.useState<{ room: IRoom; date: string; period: number; b: IBooking }[] | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [ask, askEl] = useConfirm();

  const load = React.useCallback(() => {
    setErr(undefined);
    setList(undefined);
    const start = mondayOf(today);
    const jobs: { room: IRoom; week: string }[] = [];
    for (const room of rooms) for (let i = 0; i < MINE_WEEKS; i++) jobs.push({ room, week: addDays(start, i * 7) });
    pool(jobs, 6, (j) => store.week(j.room.id, j.week).then((w) => ({ room: j.room, w })))
      .then((res) => {
        const out: { room: IRoom; date: string; period: number; b: IBooking }[] = [];
        for (const { room, w } of res)
          for (const key of Object.keys(w.slots)) {
            const b = w.slots[key];
            const s = splitSlot(key);
            if (b.byEmail === me.email && s.date >= today) out.push({ room, ...s, b });
          }
        out.sort((a, b) => (a.date !== b.date ? (a.date < b.date ? -1 : 1) : a.period - b.period));
        setList(out);
      })
      .catch((e: Error) => setErr(e.message));
  }, [store, rooms, today]);
  React.useEffect(load, [load]);

  const cancel = async (x: { room: IRoom; date: string; period: number }): Promise<void> => {
    if (!(await ask(`${x.room.name} ${dayLabel(x.date)} ${x.period}교시 예약을 취소할까요?`, '예약 취소'))) return;
    try {
      await store.cancel(x.room.id, x.date, x.period, me.email);
      audit('rooms', '특별실 예약 취소', 1, `${x.room.name} ${x.date} ${x.period}교시`);
      setList((l) => (l ? l.filter((y) => !(y.room.id === x.room.id && y.date === x.date && y.period === x.period)) : l));
    } catch (e) {
      setErr((e as Error).message);
    }
  };

  if (err)
    return (
      <MessageBar messageBarType={MessageBarType.error} isMultiline>
        {err} <Link onClick={load}>다시 시도</Link>
      </MessageBar>
    );
  if (!list) return <Spinner size={SpinnerSize.medium} label={`앞으로 ${MINE_WEEKS}주 예약을 찾는 중...`} />;
  return (
    <div>
      {askEl}
      <p className={styles.muted}>오늘부터 {MINE_WEEKS}주 안의 내 예약입니다.</p>
      {!list.length ? (
        <div className={styles.empty}>
          <div className={styles.emptyIcon}>🗓️</div>
          <p>예약이 없습니다.</p>
        </div>
      ) : (
        <div className={styles.tableWrap}>
          <table className={styles.table} style={{ width: 'auto', minWidth: 480 }}>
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
                  <td>{dayLabel(x.date)}</td>
                  <td>{x.period}교시</td>
                  <td>{x.room.name}</td>
                  <td>{x.b.what}</td>
                  <td>
                    <button type="button" className={styles.dutyBtn} onClick={() => cancel(x)}>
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
  const init = (): IRoom[] => ((cur && cur.list) || []).map((r) => ({ ...r }));
  const [rows, setRows] = React.useState<IRoom[]>(init);
  const [periods, setPeriods] = React.useState(periodsOf(cur));
  const [busy, setBusy] = React.useState(false);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const dirty = JSON.stringify(rows) !== JSON.stringify(init()) || periods !== periodsOf(cur);
  const set = (i: number, patch: Partial<IRoom>): void => setRows((x) => x.map((r, j) => (j === i ? { ...r, ...patch } : r)));
  const move = (i: number, d: number): void =>
    setRows((x) => {
      const y = x.slice();
      const [r] = y.splice(i, 1);
      y.splice(i + d, 0, r);
      return y;
    });

  const save = async (): Promise<void> => {
    const list = rows.map((r) => ({ ...r, name: r.name.trim(), desc: (r.desc || '').trim() || undefined })).filter((r) => r.name);
    const names = list.map((r) => r.name);
    if (names.some((n, i) => names.indexOf(n) !== i)) {
      setMsg({ ok: false, text: '같은 이름의 특별실이 있습니다.' });
      return;
    }
    setBusy(true);
    setMsg(undefined);
    try {
      const next = await saveSettingsAs(p.graph, p.data, { ...p.data.settings, rooms: { list, periods } }, 'rooms', shortName(p.data.me.displayName));
      p.onSettings(next);
      audit('rooms', '특별실 설정', list.length);
      setRows(list.map((r) => ({ ...r })));
      setMsg({ ok: true, text: `특별실 ${list.length}곳, 하루 ${periods}교시로 저장했습니다.` });
    } catch (e) {
      setMsg({ ok: false, text: (e as Error).message });
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className={styles.section} style={{ marginTop: 0 }}>
      <h3 className={styles.h3} style={{ marginTop: 0 }}>
        특별실 목록 <span className={styles.countPill}>{rows.length}곳</span>
      </h3>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        이름을 바꿔도 예약은 그대로 남습니다. 특별실을 빼면 그 특별실은 예약 화면에서 사라집니다(예약 기록 파일은 앱 설정 폴더 &apos;특별실 예약&apos;에 남음).
      </p>
      {rows.length === 0 && (
        <div className={styles.empty}>
          <div className={styles.emptyIcon}>🔬</div>
          <p>아직 등록한 특별실이 없어요. 아래 단추로 과학실·음악실 같은 특별실을 더해 주세요.</p>
        </div>
      )}
      <div className={styles.tableWrap} style={rows.length === 0 ? { display: 'none' } : undefined}>
        <table className={styles.table} style={{ width: '100%', minWidth: 520 }}>
          <thead>
            <tr>
              <th style={{ width: 70 }}>순서</th>
              <th>이름</th>
              <th>설명(위치·안내)</th>
              <th />
            </tr>
          </thead>
          <tbody>
            {rows.map((r, i) => (
              <tr key={r.id}>
                <td>
                  <button type="button" className={styles.tinyBtn} disabled={i === 0} onClick={() => move(i, -1)} aria-label="위로">
                    ▲
                  </button>
                  <button type="button" className={styles.tinyBtn} disabled={i === rows.length - 1} onClick={() => move(i, 1)} aria-label="아래로">
                    ▼
                  </button>
                </td>
                <td>
                  <input className={styles.dutyInput} style={{ width: 140 }} value={r.name} placeholder="예: 과학실 1" onChange={(e) => set(i, { name: e.target.value })} />
                </td>
                <td>
                  <input className={styles.dutyInput} style={{ width: 280 }} value={r.desc || ''} placeholder="예: 본관 3층, 열쇠는 과학부" onChange={(e) => set(i, { desc: e.target.value })} />
                </td>
                <td>
                  <button type="button" className={styles.dutyBtn} onClick={() => setRows((x) => x.filter((_, j) => j !== i))}>
                    빼기
                  </button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div className={styles.filterRow} style={{ marginTop: 10 }}>
        <button type="button" className={styles.pillBtn} style={{ marginLeft: 0 }} onClick={() => setRows((x) => x.concat({ id: newRoomId(), name: '', desc: '' }))}>
          ＋ 특별실 더하기
        </button>
        <span>하루 교시 수</span>
        <Dropdown
          selectedKey={periods}
          options={[6, 7, 8, 9, 10].map((n) => ({ key: n, text: `${n}교시` }))}
          onChange={(_, o) => o && setPeriods(Number(o.key))}
          styles={{ root: { width: 100 } }}
        />
      </div>
      <div className={styles.filterRow} style={{ marginTop: 10 }}>
        <PrimaryButton text={busy ? '저장 중...' : '저장'} disabled={busy || !dirty} onClick={save} />
        <DefaultButton text="되돌리기" disabled={busy || !dirty} onClick={() => setRows(init())} />
        {msg && <span className={msg.ok ? styles.okText : styles.badText}>{msg.text}</span>}
      </div>
    </div>
  );
}
