import * as React from 'react';
import { MessageBar, MessageBarType, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useStay } from './useStay';
import { SlideTabs } from './SlideTabs';
import { Graph, friendlyError } from '../services/graph';
import { IAppConfig, IAppData, IAppSettings, saveSettingsAs } from '../services/config';
import { isStoreConflict, readJson } from '../services/store';
import { safeUrl } from '../services/safeUrl';
import { isChunkLoadError } from '../services/version';
import { shortName } from '../services/classify';
import { isoDate } from '../services/dates';
import { IStoredCal, hasCalendar, loadCalendarEvents, storedCalLoader, weekEventsOf } from '../services/schoolCal';
import {
  IWpConflictText,
  IWpDept,
  IWpEntry,
  WP_DAYS,
  WP_EVENT_LABEL,
  addDaysIso,
  canAssignDept,
  canWriteDept,
  canPostWp,
  cellOf,
  combinedRows,
  cleanCopilotText,
  copilotDayPrompt,
  copilotErrorText,
  COPILOT_EXAMPLES,
  copilotPrompt,
  dayLabel,
  deadlineText,
  entryAsText,
  entryEmpty,
  entrySize,
  entryTooBig,
  folderItem,
  isFileLocked,
  isWeekReadError,
  wpConflictText,
  makeWeekPdf,
  weekPdfRelPath,
  listWeeks,
  loadWeek,
  missingDepts,
  mondayOfIso,
  monthFolderName,
  myWriteDepts,
  parseCopilot,
  readEntry,
  readEntryTagged,
  rebuildWord,
  saveEntryIf,
  schoolYearOf,
  uploadWord,
  weekDates,
  weekRangeText,
  weekRelPath,
  withWp,
  withWpDept,
  wordFolder,
  wordPathText,
  wpDepts,
  wpEventLine,
  wpEventName,
  wpSettings,
  WP_MAX_TOTAL,
  WpTagBook,
  WORD_RETRY_LEFT_TEXT,
  WORD_RETRY_RELOAD_TEXT,
  markWordRetry,
  needsWordRetry
} from '../services/weeklyPlan';
import { htmlEmpty, textToCellHtml } from '../services/weeklyHtml';
import { buildWeeklyDocx } from '../services/weeklyPlanDoc';
import { sanitizeWp, splitMedia } from './wpHtml';
import { IWpEditorHandle, WpEditor } from './WpEditor';
import { ManagerPicker } from './ManagerPicker';
import { Sheet } from './Sheet';
import { copyText, useConfirm, useCopyFallback, useSaveConfirm } from './Confirm';
import { useCloseGuard, useLeaveGuard } from './useLeaveGuard';
import { follow, followKeys, same, useFollow } from './follow';
import { reorder, useDragSort } from './DragSort';
import { ChannelPicker } from './EnrollmentView';
import { IChannelRef } from '../services/enrollment';
import { PostSheet } from './WpPostSheet';
import { ExternalLink, useExternalOpener } from './ExternalLink';
import { hasHostLinkOpener } from '../services/externalLink';

type Tab = 'table' | 'dept' | 'day' | 'archive' | 'write' | 'settings';

/** 결과 막대 단계: ok = 됨(초록), warn = 일부만 됨·알림(노랑), err = 안 됨(빨강, R2U-13) */
type WpMsgLevel = 'ok' | 'warn' | 'err';
const wpBarType = (l: WpMsgLevel): MessageBarType => (l === 'ok' ? MessageBarType.success : l === 'err' ? MessageBarType.error : MessageBarType.warning);

/** 학사 일정(날짜 → 일정 이름들) */
type WeekEvents = { [date: string]: string[] };

interface IProps {
  graph: Graph;
  data: IAppData;
  config: IAppConfig;
  admin: boolean;
  appName: string;
  appLink?: string;
  /** 바로가기로 연 주(월요일) */
  initialWeek?: string;
  /** 작성 중 저장 안 한 내용(처음 화면으로 나갈 때 묻기) */
  onDirty?: (d: boolean) => void;
  /** 밖에서 '저장하고 나가기'를 할 때 부르는 저장(작성 화면이 열려 있을 때만 채워짐). 저장에 성공하면 true */
  saveRef?: React.MutableRefObject<(() => Promise<boolean>) | undefined>;
  onSettings: (s: IAppSettings) => void;
}

/** 저장한 HTML을 화면에 그린다(한 번 더 거름) */
function Html({ html, className }: { html: string; className?: string }): React.ReactElement {
  const safe = React.useMemo(() => sanitizeWp(html), [html]);
  return <div className={`${styles.wpHtml} ${className || ''}`} dangerouslySetInnerHTML={{ __html: safe }} />;
}

export function WeeklyPlanView(props: IProps): React.ReactElement {
  const { graph, data, admin } = props;
  const settings = data.settings;
  const myMail = (data.me.mail || data.me.userPrincipalName || '').trim().toLowerCase();
  const myName = shortName(data.me.displayName);
  const [monday, setMonday] = React.useState(() => (props.initialWeek ? mondayOfIso(props.initialWeek, false) : mondayOfIso(isoDate())));
  const [tab, setTab] = React.useState<Tab>('table');
  const [entries, setEntries] = React.useState<{ [id: string]: IWpEntry } | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  /** 그 오류가 다시 불러오면 될 것(글 끝에 어디서 다시 불러오는지 붙인다) */
  const [errAgain, setErrAgain] = React.useState(false);
  const [events, setEvents] = React.useState<WeekEvents>({});
  /** 학사 일정을 다 읽었는지(읽는 중·실패면 저장할 때 다시 읽는다, W-5) */
  /** 이 주 학사일정을 (일부라도) 읽지 못함: 표에 일정이 비어 보이는 까닭을 알린다 */
  const [eventsFail, setEventsFail] = React.useState(false);
  const eventsOk = React.useRef<'loading' | 'ok' | 'fail'>('loading');
  /** 읽지 못한 부서 이름(그 부서는 '안 쓴 부서'로 보이지 않게, W-3) */
  const [failed, setFailed] = React.useState<string[]>([]);
  /** 작성 화면이 저장하는 중(그사이 주·탭을 바꾸지 않게, R1C-5) */
  const [writeBusy, setWriteBusy] = React.useState(false);
  const mondayRef = React.useRef(monday);
  mondayRef.current = monday;
  const [present, setPresent] = React.useState(false);
  const opener = useExternalOpener();
  const [wordUrl, setWordUrl] = React.useState<string | undefined>();
  const [pdfUrl, setPdfUrl] = React.useState<string | undefined>();
  const [pdfBusy, setPdfBusy] = React.useState(false);
  useLeaveGuard(pdfBusy, 'weekly');
  const [reload, setReload] = React.useState(0);
  const depts = React.useMemo(() => wpDepts(settings), [settings]);
  const shown = depts.filter((d) => !d.off);
  const writeDepts = React.useMemo(() => myWriteDepts(settings, myMail, admin), [settings, myMail, admin]);
  const assignDepts = depts.filter((d) => canAssignDept(d, myMail, admin));
  const dirty = React.useRef(false);
  const setDirtyAll = (d: boolean): void => {
    dirty.current = d;
    if (props.onDirty) props.onDirty(d);
  };
  const canPost = canPostWp(settings, myMail, admin);
  const [posting, setPosting] = React.useState(false);
  const [askSave, saveConfirmEl] = useSaveConfirm();
  const writeSave = React.useRef<(() => Promise<boolean>) | undefined>();
  if (props.saveRef) props.saveRef.current = () => (writeSave.current ? writeSave.current() : Promise.resolve(false));

  /** 그 주의 학사 일정(달력을 안 쓰면 빈 것). 학사력·NEIS를 읽지 못했으면 ok=false와 읽은 것만 */
  const fetchEvents = (m: string): Promise<{ events: WeekEvents; ok: boolean }> => {
    const neis = settings.neis;
    if (!hasCalendar(neis, settings.schoolCal)) return Promise.resolve({ events: {}, ok: true });
    return loadCalendarEvents(
      neis,
      settings.schoolCal,
      m,
      addDaysIso(m, 4),
      storedCalLoader((rel) => readJson<IStoredCal>(graph, data.settingsLoc, rel), settings.schoolCal && settings.schoolCal.file)
    ).then(weekEventsOf);
  };
  /** Word를 만들 때 쓸 학사 일정: 다 읽었으면 그것, 아니면 다시 읽는다(실패하면 ok=false: Word에 일정 줄이 빠짐을 알린다) */
  const getEvents = async (m: string): Promise<{ events: WeekEvents; ok: boolean }> => {
    if (m === mondayRef.current && eventsOk.current === 'ok') return { events, ok: true };
    try {
      return await fetchEvents(m);
    } catch {
      return { events: m === mondayRef.current ? events : {}, ok: false };
    }
  };

  // 이 주 내용·학사 일정·Word 주소
  React.useEffect(() => {
    let alive = true;
    setEntries(undefined);
    setErr(undefined);
    setErrAgain(false);
    setFailed([]);
    setWordUrl(undefined);
    loadWeek(graph, data, monday)
      .then((e) => alive && setEntries(e))
      .catch((e) => {
        if (!alive) return;
        // 일부 부서만 못 읽었으면 읽은 것은 보이고, 못 읽은 부서를 알린다('안 쓴 부서'로 보이지 않게)
        if (isWeekReadError(e)) {
          setEntries(e.partial);
          setFailed(e.failed);
          setErr(`${e.failed.join(', ')} 계획을 읽지 못해 빠져 있을 수 있습니다.`);
          setErrAgain(true);
          return;
        }
        setEntries({});
        setErr(`주간 업무 계획을 읽지 못했습니다. ${friendlyError(e)}`);
      });
    eventsOk.current = 'loading';
    setEventsFail(false);
    fetchEvents(monday)
      .then((r) => {
        if (!alive) return;
        eventsOk.current = r.ok ? 'ok' : 'fail';
        setEventsFail(!r.ok);
        setEvents(r.events);
      })
      .catch(() => {
        if (!alive) return;
        eventsOk.current = 'fail';
        setEventsFail(true);
        setEvents({});
      });
    setPdfUrl(undefined);
    wordFolder(graph, data)
      .then(async (f) => {
        const [w, pdf] = await Promise.all([folderItem(graph, f, weekRelPath(monday)), folderItem(graph, f, weekPdfRelPath(monday)).catch(() => undefined)]);
        if (!alive) return;
        setWordUrl(w ? safeUrl(w.webUrl) || '' : '');
        setPdfUrl(pdf ? safeUrl(pdf.webUrl) || '' : '');
      })
      .catch(() => {
        if (alive) {
          setWordUrl('');
          setPdfUrl('');
        }
      });
    return () => {
      alive = false;
    };
  }, [monday, reload, data.settingsLoc]);

  /** 저장하지 않은 내용이 있으면 '저장하고 / 저장하지 않고 / 취소'를 묻는다. 넘어가도 되면 true */
  const leaveWrite = async (message: string, verb: string): Promise<boolean> => {
    if (!dirty.current) return true;
    const c = await askSave(message, verb);
    if (c === 'cancel') return false;
    if (c === 'save') return writeSave.current ? writeSave.current() : false;
    return true;
  };
  const go = async (m: string): Promise<void> => {
    // 저장하는 중에는 주를 바꾸지 않는다(저장 결과가 다른 주 화면에 섞이지 않게)
    if (writeBusy) return;
    if (!(await leaveWrite('저장하지 않은 내용이 있습니다. 다른 주로 갈까요?', '이동'))) return;
    setDirtyAll(false);
    setMonday(m);
  };
  const changeTab = async (t: Tab): Promise<void> => {
    if (writeBusy && t !== tab) return;
    if (tab === 'write' && t !== 'write' && !(await leaveWrite('저장하지 않은 내용이 있습니다. 작성 화면에서 나갈까요?', '나가기'))) return;
    if (t !== 'write') setDirtyAll(false);
    setTab(t);
  };
  // 설정을 저장하는 중이면 끝날 때까지(작성 화면의 저장은 위 writeBusy가 막음)
  const [stay, stayEl] = useStay(['weekly']);
  const thisMonday = mondayOfIso(isoDate());
  // '다시 불러오기' 단추는 작성·설정 탭에는 없다(쓰던 글이 비워지지 않게, R3I-3)
  const againText = tab === 'write' || tab === 'settings' ? "잠시 뒤 '통합 표' 탭으로 가서 맨 아래 '다시 불러오기'를 눌러 주세요." : "잠시 뒤 아래 '다시 불러오기'를 눌러 주세요.";
  // 읽지 못한 부서는 '안 쓴 부서'로 보지 않는다
  const missing = entries ? missingDepts(settings, monday, entries).filter((d) => failed.indexOf(d.name) < 0) : [];
  const tabs: { k: Tab; t: string }[] = [
    { k: 'table', t: '통합 표' },
    { k: 'dept', t: '부서별' },
    { k: 'day', t: '요일별' },
    { k: 'archive', t: '🗂️ 보관함' },
    ...(writeDepts.length ? [{ k: 'write' as Tab, t: '✏️ 이번 주 작성하기' }] : []),
    ...(admin || assignDepts.length ? [{ k: 'settings' as Tab, t: '⚙️ 설정' }] : [])
  ];

  return (
    <div className={styles.wpView}>
      {opener.dialog}
      {stayEl}
      <div className={styles.wpTop}>
        <h2 className={styles.wpTitle}>📅 주간 업무 계획</h2>
        <div className={styles.wpWeekNav}>
          <button type="button" className={styles.folderBtn} onClick={() => go(addDaysIso(monday, -7))} title="지난주" disabled={writeBusy}>
            ◀
          </button>
          <span className={styles.wpRange}>
            {schoolYearOf(monday)}학년도 · {weekRangeText(monday)}
          </span>
          <button type="button" className={styles.folderBtn} onClick={() => go(addDaysIso(monday, 7))} title="다음 주" disabled={writeBusy}>
            ▶
          </button>
          {monday !== thisMonday && (
            <button type="button" className={styles.folderBtn} onClick={() => go(thisMonday)} disabled={writeBusy}>
              이번 주
            </button>
          )}
          <input
            type="date"
            className={styles.wpInput}
            aria-label="날짜로 주 고르기"
            value={monday}
            disabled={writeBusy}
            onChange={(e) => e.target.value && go(mondayOfIso(e.target.value, false))}
          />
        </div>
        <div className={styles.wpTopBtns}>
          <button type="button" className={styles.folderBtn} onClick={() => setPresent(true)} disabled={!entries}>
            📺 발표 모드
          </button>
          {canPost && (
            <button type="button" className={styles.folderBtn} onClick={() => setPosting(true)} disabled={!entries} title="이번 주 계획 링크를 배너와 함께 Teams 채널에 올립니다">
              📢 채널에 올리기
            </button>
          )}
          {wordUrl && (
            <ExternalLink className={styles.folderBtn} href={wordUrl}>
              📄 이 주 Word
            </ExternalLink>
          )}
          {wordUrl && pdfUrl && (
            <ExternalLink className={styles.folderBtn} href={pdfUrl} title="고칠 수 없는 PDF(저장할 때 같이 만듭니다)">
              📕 이 주 PDF
            </ExternalLink>
          )}
          {wordUrl && pdfUrl === '' && (
            <button
              type="button"
              className={styles.folderBtn}
              disabled={pdfBusy}
              title="이 주 PDF가 아직 없어 지금 Word로 만듭니다"
              onClick={async () => {
                // 팝업 막힘을 피하려고 누른 그때 연다(Teams 밖은 빈 창을 먼저, Teams 안은 PDF 주소가 나온 뒤 Teams에게, 12회차 g3)
                const w = opener.begin();
                setPdfBusy(true);
                try {
                  const f = await wordFolder(graph, data);
                  const pdf = await makeWeekPdf(graph, f, monday);
                  if (!pdf) throw new Error('이 주 Word 파일이 없습니다.');
                  const u = safeUrl(pdf.webUrl);
                  if (!u) throw new Error('PDF 주소가 올바르지 않습니다.');
                  setPdfUrl(u);
                  await w.go(u);
                } catch (e) {
                  w.cancel();
                  setErrAgain(false);
                  setErr(`PDF를 만들지 못했습니다. ${friendlyError(e)}`);
                } finally {
                  setPdfBusy(false);
                }
              }}
            >
              {pdfBusy ? 'PDF 만드는 중...' : '📕 이 주 PDF'}
            </button>
          )}
        </div>
      </div>
      <SlideTabs className={styles.segment} selected={tab}>
        {tabs.map((t) => (
          <button
            key={t.k}
            type="button"
            role="tab"
            aria-selected={tab === t.k}
            className={tab === t.k ? styles.segOn : ''}
            disabled={writeBusy && tab !== t.k}
            onClick={() => stay(() => changeTab(t.k))}
          >
            {t.t}
          </button>
        ))}
      </SlideTabs>
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          {err}
          {errAgain ? ` ${againText}` : ''}
        </MessageBar>
      )}
      {!shown.length && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline>
          아직 부서가 없습니다. 관리자가 ⚙️ 관리 › 부서 공간에서 부서와 부장(부서 관리자)을 정하면 여기서 부서별로 쓸 수 있습니다.
        </MessageBar>
      )}
      {missing.length > 0 && tab !== 'settings' && tab !== 'archive' && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          마감({deadlineText(settings)})이 지났는데 아직 안 쓴 부서: {missing.map((d) => d.name).join(', ')}
        </MessageBar>
      )}
      {eventsFail && tab !== 'settings' && tab !== 'archive' && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          학사일정을 읽지 못해 이 주 일정이 빠져 있을 수 있습니다. {againText}
        </MessageBar>
      )}
      {!entries && tab !== 'settings' && tab !== 'archive' && <Spinner size={SpinnerSize.large} label="주간 업무 계획을 불러오는 중..." />}
      {entries && tab === 'table' && <CombinedTable monday={monday} depts={depts} entries={entries} events={events} />}
      {entries && tab === 'dept' && <ByDept monday={monday} depts={shown} entries={entries} />}
      {entries && tab === 'day' && <ByDay monday={monday} depts={depts} entries={entries} events={events} />}
      {tab === 'archive' && (
        <Archive
          graph={graph}
          data={data}
          onOpen={(m) => {
            go(m)
              .then(() => setTab('table'))
              .catch(() => undefined);
          }}
        />
      )}
      {entries && tab === 'write' && writeDepts.length > 0 && (
        <Write
          key={monday}
          graph={graph}
          data={data}
          monday={monday}
          depts={writeDepts}
          allDepts={depts}
          events={events}
          myName={myName}
          myMail={myMail}
          onDirty={setDirtyAll}
          onBusy={setWriteBusy}
          getEvents={getEvents}
          saveRef={writeSave}
          onSaved={(e, url, pdf, m0) => {
            // 그사이 다른 주로 갔으면(막아 두었지만) 그 주 화면에 섞지 않는다
            if ((e ? e.monday : m0) !== mondayRef.current) return;
            if (e) setEntries((m) => ({ ...(m || {}), [e.deptId]: e }));
            const wu = safeUrl(url);
            const pu = safeUrl(pdf);
            if (wu) setWordUrl(wu);
            if (pu) setPdfUrl(pu);
          }}
        />
      )}
      {tab === 'settings' && <Settings {...props} depts={depts} assign={assignDepts} myName={myName} myMail={myMail} />}
      {posting && <PostSheet {...props} monday={monday} wordUrl={wordUrl} pdfUrl={pdfUrl} onPdf={setPdfUrl} myName={myName} missing={missing.map((d) => d.name)} onClose={() => setPosting(false)} />}
      {present && entries && <Present monday={monday} depts={shown} allDepts={depts} entries={entries} events={events} onClose={() => setPresent(false)} />}
      {tab !== 'write' && tab !== 'settings' && (
        <p className={styles.muted} style={{ marginTop: 12 }}>
          <button type="button" className={styles.linkBtn} onClick={() => setReload((n) => n + 1)}>
            🔄 다시 불러오기
          </button>
        </p>
      )}
      {saveConfirmEl}
    </div>
  );
}

// ---------------------------------------------------------------- 학사 일정 한 줄

/** '학사일정 : 자율22(1,2), 자율20(3)' 한 줄. 일정 하나는 중간에서 끊기지 않고, 칸이 좁으면 일정 사이에서만 줄이 바뀐다 */
function EventLine(p: { names: string[] }): React.ReactElement {
  const list = p.names.map(wpEventName).filter(Boolean);
  return (
    <div className={styles.wpEvent}>
      <span className={styles.wpEventPart}>{WP_EVENT_LABEL.trim()}</span>{' '}
      {list.map((t, i) => (
        <React.Fragment key={`${i}-${t}`}>
          <span className={styles.wpEventPart}>
            {t}
            {i < list.length - 1 ? ',' : ''}
          </span>
          {i < list.length - 1 ? ' ' : ''}
        </React.Fragment>
      ))}
    </div>
  );
}

// ---------------------------------------------------------------- 통합 표(예전 Word 모양)

function CombinedTable(p: { monday: string; depts: IWpDept[]; entries: { [id: string]: IWpEntry }; events: { [d: string]: string[] }; big?: boolean; only?: number }): React.ReactElement {
  const rows = combinedRows(p.depts, p.entries);
  const dates = weekDates(p.monday);
  const body = (items: typeof rows.note, ev: string[]): React.ReactElement => (
    <>
      {ev.length > 0 && <EventLine names={ev} />}
      {items.map((it) => (
        <div key={it.deptId} className={styles.wpItem}>
          <span className={styles.wpTag}>&lt;{it.tag}&gt;</span>
          <Html html={it.html} />
        </div>
      ))}
      {!items.length && !ev.length && <span className={styles.muted}> </span>}
    </>
  );
  const want = (i: number): boolean => p.only === undefined || p.only === i;
  return (
    <div className={`${styles.wpPaper} ${p.big ? styles.wpBig : ''}`}>
      {!p.big && (
        <>
          <div className={styles.wpPaperTitle}>주간 업무 계획</div>
          <div className={styles.wpPaperSub}>
            <span>{schoolYearOf(p.monday)}학년도</span>
            <span>{weekRangeText(p.monday)}</span>
          </div>
        </>
      )}
      <table className={styles.wpTable}>
        <thead>
          <tr>
            <th style={{ width: '11%' }}>요일</th>
            <th>추 진 업 무</th>
          </tr>
        </thead>
        <tbody>
          {[0, 1, 2, 3, 4].filter(want).map((i) => (
            <tr key={i}>
              <th className={styles.wpDayCell}>{dayLabel(p.monday, i)}</th>
              <td>{body(rows.days[i], p.events[dates[i]] || [])}</td>
            </tr>
          ))}
          {want(5) && (
            <tr>
              <th className={styles.wpDayCell}>기타</th>
              <td>{body(rows.note, [])}</td>
            </tr>
          )}
        </tbody>
      </table>
    </div>
  );
}

// ---------------------------------------------------------------- 부서별

function stamp(e: IWpEntry | undefined): string {
  if (!e || !e.at) return '';
  const d = new Date(e.at);
  return isNaN(d.getTime()) ? '' : `${e.by || ''} · ${d.getMonth() + 1}/${d.getDate()} ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
}

function DeptWeek({ monday, dept, entry, big }: { monday: string; dept: IWpDept; entry?: IWpEntry; big?: boolean }): React.ReactElement {
  return (
    <div className={`${styles.wpDeptCard} ${big ? styles.wpBig : ''}`}>
      <div className={styles.wpDeptHead}>
        <b>
          {dept.icon} {dept.name}
        </b>
        <span className={styles.muted}>{entryEmpty(entry) ? '아직 안 씀' : `작성: ${stamp(entry)}`}</span>
      </div>
      <div className={styles.wpDeptRows}>
        {WP_DAYS.map((d, i) => (
          <div key={d} className={styles.wpDeptRow}>
            <div className={styles.wpDeptRowHead}>{dayLabel(monday, i)}</div>
            <div className={styles.wpDeptRowBody}>{entry && !htmlEmpty(entry.days[i].html) ? <Html html={entry.days[i].html} /> : <span className={styles.muted}>-</span>}</div>
          </div>
        ))}
        <div className={styles.wpDeptRow}>
          <div className={styles.wpDeptRowHead}>비고</div>
          <div className={styles.wpDeptRowBody}>{entry && !htmlEmpty(entry.note.html) ? <Html html={entry.note.html} /> : <span className={styles.muted}>-</span>}</div>
        </div>
      </div>
    </div>
  );
}

function ByDept(p: { monday: string; depts: IWpDept[]; entries: { [id: string]: IWpEntry } }): React.ReactElement {
  return (
    <div className={styles.wpList}>
      {p.depts.map((d) => (
        <DeptWeek key={d.id} monday={p.monday} dept={d} entry={p.entries[d.id]} />
      ))}
    </div>
  );
}

// ---------------------------------------------------------------- 요일별

function ByDay(p: { monday: string; depts: IWpDept[]; entries: { [id: string]: IWpEntry }; events: { [d: string]: string[] } }): React.ReactElement {
  const today = isoDate();
  const dates = weekDates(p.monday);
  const [day, setDay] = React.useState(() => Math.max(0, dates.indexOf(today)));
  const rows = combinedRows(p.depts, p.entries);
  const items = day < 5 ? rows.days[day] : rows.note;
  const ev = day < 5 ? p.events[dates[day]] || [] : [];
  return (
    <div>
      <div className={styles.segment} style={{ margin: '10px 0' }}>
        {[0, 1, 2, 3, 4, 5].map((i) => (
          <button key={i} type="button" className={day === i ? styles.segOn : ''} onClick={() => setDay(i)}>
            {i < 5 ? dayLabel(p.monday, i) : '비고'}
          </button>
        ))}
      </div>
      {ev.length > 0 && <EventLine names={ev} />}
      {items.map((it) => (
        <div key={it.deptId} className={styles.wpDayItem}>
          <div className={styles.wpTag}>&lt;{it.tag}&gt;</div>
          <Html html={it.html} />
        </div>
      ))}
      {!items.length && !ev.length && <p className={styles.muted}> </p>}
    </div>
  );
}

// ---------------------------------------------------------------- 발표 모드

function Present(p: { monday: string; depts: IWpDept[]; allDepts: IWpDept[]; entries: { [id: string]: IWpEntry }; events: { [d: string]: string[] }; onClose: () => void }): React.ReactElement {
  const [mode, setMode] = React.useState<'all' | 'dept'>('all');
  const [page, setPage] = React.useState(0);
  const box = React.useRef<HTMLDivElement>(null);
  const pages = mode === 'all' ? 6 : Math.max(1, p.depts.length);
  const { onClose } = p;
  React.useEffect(() => {
    setPage(0);
  }, [mode]);
  React.useEffect(() => {
    const key = (e: KeyboardEvent): void => {
      if (e.key === 'Escape') onClose();
      else if (e.key === 'ArrowRight' || e.key === 'PageDown' || e.key === ' ') setPage((n) => Math.min(pages - 1, n + 1));
      else if (e.key === 'ArrowLeft' || e.key === 'PageUp') setPage((n) => Math.max(0, n - 1));
      else return;
      e.preventDefault();
    };
    document.addEventListener('keydown', key, true);
    return () => document.removeEventListener('keydown', key, true);
  }, [pages, onClose]);
  React.useEffect(() => {
    if (box.current) box.current.scrollTop = 0;
  }, [page, mode]);
  const full = (): void => {
    const el = box.current && box.current.parentElement;
    if (!el) return;
    if (document.fullscreenElement) document.exitFullscreen().catch(() => undefined);
    else if (el.requestFullscreen) el.requestFullscreen().catch(() => undefined);
  };
  const dept = p.depts[page];
  const title = mode === 'all' ? (page < 5 ? dayLabel(p.monday, page) : '기타(비고)') : dept ? `${dept.icon} ${dept.name}` : '';
  return (
    <div className={styles.wpPresent} role="dialog" aria-modal="true" aria-label="발표 모드">
      <div className={styles.wpPresentBar}>
        <div className={styles.segment}>
          <button type="button" className={mode === 'all' ? styles.segOn : ''} onClick={() => setMode('all')}>
            통합 발표
          </button>
          <button type="button" className={mode === 'dept' ? styles.segOn : ''} onClick={() => setMode('dept')}>
            부서별 발표
          </button>
        </div>
        <b className={styles.wpPresentTitle}>
          {weekRangeText(p.monday)} · {title}
        </b>
        <span className={styles.spacer} />
        <span>
          {page + 1} / {pages}
        </span>
        <button type="button" className={styles.folderBtn} onClick={() => setPage((n) => Math.max(0, n - 1))} disabled={page === 0}>
          ◀ 이전
        </button>
        <button type="button" className={styles.folderBtn} onClick={() => setPage((n) => Math.min(pages - 1, n + 1))} disabled={page >= pages - 1}>
          다음 ▶
        </button>
        <button type="button" className={styles.folderBtn} onClick={full}>
          ⛶ 전체 화면
        </button>
        <button type="button" className={styles.folderBtn} onClick={p.onClose}>
          ✕ 닫기
        </button>
      </div>
      <div ref={box} className={styles.wpPresentBody}>
        {mode === 'all' && <CombinedTable monday={p.monday} depts={p.allDepts} entries={p.entries} events={p.events} big only={page} />}
        {mode === 'dept' && dept && <DeptWeek monday={p.monday} dept={dept} entry={p.entries[dept.id]} big />}
        {mode === 'dept' && !dept && <p>부서가 없습니다.</p>}
      </div>
      <div className={styles.wpDots}>
        {Array.from({ length: pages }).map((_, i) => (
          <button
            key={i}
            type="button"
            className={i === page ? styles.wpDotOn : styles.wpDot}
            title={mode === 'all' ? (i < 5 ? dayLabel(p.monday, i) : '기타') : p.depts[i] ? p.depts[i].name : ''}
            onClick={() => setPage(i)}
          >
            {mode === 'all' ? (i < 5 ? WP_DAYS[i] : '기타') : p.depts[i] ? p.depts[i].tag : ''}
          </button>
        ))}
      </div>
    </div>
  );
}

// ---------------------------------------------------------------- 보관함

function Archive(p: { graph: Graph; data: IAppData; onOpen: (monday: string) => void }): React.ReactElement {
  const { graph, data } = p;
  const [weeks, setWeeks] = React.useState<string[] | undefined>();
  const [folder, setFolder] = React.useState<{ label: string; yearUrl?: string; years: { [y: number]: string } } | undefined>();
  const [msg, setMsg] = React.useState<string | undefined>();
  const opener = useExternalOpener();
  /** 목록을 읽지 못함(권한·망 오류): '저장된 계획 없음'과 구별한다(W-18) */
  const [listErr, setListErr] = React.useState<string | undefined>();
  const [again, setAgain] = React.useState(0);
  React.useEffect(() => {
    let alive = true;
    setWeeks(undefined);
    setListErr(undefined);
    listWeeks(graph, data.settingsLoc)
      .then((w) => alive && setWeeks(w))
      .catch((e) => {
        if (!alive) return;
        setListErr(`보관함 목록을 읽지 못했습니다. ${friendlyError(e)}`);
        setWeeks([]);
      });
    return () => {
      alive = false;
    };
  }, [again]);
  // 학년도 폴더 주소
  const yearsKey = (weeks || [])
    .map(schoolYearOf)
    .filter((y, i, a) => a.indexOf(y) === i)
    .join();
  React.useEffect(() => {
    if (!weeks) return undefined;
    let alive = true;
    wordFolder(graph, data)
      .then(async (f) => {
        const years: { [y: number]: string } = {};
        const ys = yearsKey ? yearsKey.split(',').map(Number) : [schoolYearOf(mondayOfIso(isoDate()))];
        await Promise.all(
          ys.map(async (y) => {
            const it = await folderItem(graph, f, `${y}학년도`).catch(() => undefined);
            const u = it && safeUrl(it.webUrl);
            if (u) years[y] = u;
          })
        );
        if (alive) setFolder({ label: f.label, years });
      })
      .catch(
        (e) =>
          alive &&
          setFolder({
            label: `저장 위치를 열지 못했습니다. ${friendlyError(e)}`,
            years: {}
          })
      );
    return () => {
      alive = false;
    };
  }, [yearsKey]);
  const openWord = async (m: string): Promise<void> => {
    setMsg(undefined);
    // 팝업 막힘을 피하려고 누른 바로 그때 연다(찾은 뒤에 빈 창을 열면 Safari가 막는다, W-17).
    // Teams 안은 빈 창을 먼저 열지 않고 주소를 찾은 뒤 Teams에게 연다(빈 창은 Teams 웹뷰가 막거나 주소를 못 따라감, 12회차 g3)
    const inTeams = hasHostLinkOpener();
    const w = opener.begin();
    try {
      const f = await wordFolder(graph, data);
      const it = await folderItem(graph, f, weekRelPath(m));
      const u = it && safeUrl(it.webUrl);
      if (u) {
        // Teams 안에서 못 열면 주소 복사 창이 뜬다(useExternalOpener)
        if ((await w.go(u)) === 'failed' && !inTeams) setMsg(`창이 막혀 Word 파일을 열지 못했습니다. 브라우저의 팝업 차단을 풀거나 위의 학년도 폴더에서 열어 주세요.`);
      } else {
        w.cancel();
        setMsg(`${weekRangeText(m)} Word 파일이 아직 없습니다. 부서에서 저장하면 만들어집니다.`);
      }
    } catch (e) {
      w.cancel();
      setMsg(`Word 파일을 열지 못했습니다. ${friendlyError(e)}`);
    }
  };
  if (!weeks) return <Spinner size={SpinnerSize.medium} label="보관함을 읽는 중..." />;
  // 학년도 → 월 폴더 → 주. 월·주는 날짜 순서(예전 폴더 파일 목록처럼), 학년도는 최근 것이 위
  const groups: {
    year: number;
    months: { name: string; weeks: string[] }[];
  }[] = [];
  weeks
    .slice()
    .sort()
    .forEach((w) => {
      const y = schoolYearOf(w);
      let g = groups.find((x) => x.year === y);
      if (!g) groups.push((g = { year: y, months: [] }));
      const mn = monthFolderName(w);
      let m = g.months.find((x) => x.name === mn);
      if (!m) g.months.push((m = { name: mn, weeks: [] }));
      m.weeks.push(w);
    });
  groups.sort((a, b) => b.year - a.year);
  return (
    <div className={styles.wpArchive}>
      {opener.dialog}
      {folder && <p className={styles.muted}>Word 저장 위치: {folder.label}</p>}
      {msg && <MessageBar messageBarType={MessageBarType.info}>{msg}</MessageBar>}
      {listErr && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          {listErr}{' '}
          <button type="button" className={styles.linkBtn} onClick={() => setAgain((n) => n + 1)}>
            다시 시도
          </button>
        </MessageBar>
      )}
      {!groups.length && !listErr && <p className={styles.muted}>아직 저장된 주간 업무 계획이 없습니다. 예전 Word 파일은 원래 폴더에 그대로 있습니다.</p>}
      {groups.map((g) => (
        <div key={g.year} className={styles.wpYear}>
          <div className={styles.wpYearHead}>
            <b>{g.year}학년도</b>
            {folder && folder.years[g.year] && (
              <ExternalLink className={styles.folderBtn} href={folder.years[g.year]}>
                📁 {g.year}학년도 폴더 열기
              </ExternalLink>
            )}
          </div>
          {g.months.map((m) => (
            <details key={m.name} className={styles.wpMonth} open={g === groups[0] && m === g.months[g.months.length - 1]}>
              <summary>
                📁 {m.name} <span className={styles.muted}>({m.weeks.length}주)</span>
              </summary>
              {m.weeks.map((w) => (
                <div key={w} className={styles.wpWeekRow}>
                  <button type="button" className={styles.linkBtn} onClick={() => p.onOpen(w)}>
                    {weekRangeText(w)}
                  </button>
                  <button type="button" className={styles.folderBtn} onClick={() => openWord(w)}>
                    📄 Word
                  </button>
                </div>
              ))}
            </details>
          ))}
        </div>
      ))}
    </div>
  );
}

// ---------------------------------------------------------------- 작성

/** Copilot으로 다듬기 전에 추가 요구사항을 적는 칸 */
function AiAskBox(p: { value: string; week?: boolean; onChange: (v: string) => void; onGo: () => void; onCancel: () => void }): React.ReactElement {
  return (
    <div className={styles.wpAiBox}>
      <div className={styles.wpAiHead}>{p.week ? '한 주 전체 Copilot으로 다듬기' : 'Copilot으로 다듬기'} · 추가 요구사항(비워 두면 짧고 분명하게 다듬어요)</div>
      <textarea
        className={styles.wpAiReq}
        rows={2}
        value={p.value}
        maxLength={500}
        placeholder="예: 과학자처럼 써 줘 / 작성한 글에 근거를 찾아서 내용을 보충해 줘"
        aria-label="Copilot 추가 요구사항"
        autoFocus
        onChange={(e) => p.onChange(e.target.value)}
        onKeyDown={(e) => {
          if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) p.onGo();
          else if (e.key === 'Escape') p.onCancel();
        }}
      />
      <div className={styles.wpAiChips}>
        {COPILOT_EXAMPLES.map((x) => (
          <button key={x} type="button" onClick={() => p.onChange(p.value.trim() ? `${p.value.trim()}, ${x}` : x)}>
            + {x}
          </button>
        ))}
      </div>
      <div className={styles.wpAiBtns}>
        <button type="button" className={`${styles.folderBtn} ${styles.wpPrimary}`} onClick={p.onGo}>
          다듬기
        </button>
        <button type="button" className={styles.folderBtn} onClick={p.onCancel}>
          취소
        </button>
      </div>
    </div>
  );
}

/** 읽기만 하는 일(기다리는 동안 처음 화면으로 나가도 된다) */
const LAST_WEEK = '지난주 내용을 불러오는 중...';
const AI_WEEK = 'Copilot이 한 주 전체를 다듬는 중... (몇십 초 걸릴 수 있습니다)';

function Write(p: {
  graph: Graph;
  data: IAppData;
  monday: string;
  depts: IWpDept[];
  allDepts: IWpDept[];
  events: WeekEvents;
  myName: string;
  myMail: string;
  onDirty: (d: boolean) => void;
  /** 저장하는 중인지(밖에서 주·탭 바꾸기를 막는다) */
  onBusy: (b: boolean) => void;
  /** Word에 넣을 학사 일정(읽지 못했으면 다시 읽음) */
  getEvents: (monday: string) => Promise<{ events: WeekEvents; ok: boolean }>;
  /** 밖(주 바꾸기·탭·처음 화면)에서 '저장하고 넘어가기'에 쓰는 저장 */
  saveRef?: React.MutableRefObject<(() => Promise<boolean>) | undefined>;
  /** 저장(e)이나 Word만 다시 만든 결과(e 없음, monday로 어느 주인지) */
  onSaved: (e: IWpEntry | undefined, wordUrl?: string, pdfUrl?: string, monday?: string) => void;
}): React.ReactElement {
  const { graph, data, monday } = p;
  // 처음에는 내가 부장·담당자인 부서(관리자는 모든 부서를 쓸 수 있어 첫 부서가 잡히던 것을 고침)
  const [deptId, setDeptId] = React.useState(() => (p.depts.find((d) => canWriteDept(d, p.myMail)) || p.depts[0]).id);
  const dept = p.depts.find((d) => d.id === deptId) || p.depts[0];
  const [entry, setEntry] = React.useState<IWpEntry | undefined | null>(null);
  const [ver, setVer] = React.useState(0);
  /** 이 부서 칸을 읽지 못했을 때의 안내. 있으면 편집기를 숨기고 저장·지난주·Copilot을 막는다(옛 내용·다른 부서 내용으로 덮어쓰지 않게) */
  const [loadErr, setLoadErr] = React.useState<string | undefined>();
  /** '다시 읽기'를 누를 때마다 늘려 다시 읽는다 */
  const [reload, setReload] = React.useState(0);
  /** 읽을 때의 파일 판(eTag)을 부서·주마다 따로 기억한다. 저장은 그 부서·주의 판으로만(R1C-5) */
  const tags = React.useRef(new WpTagBook());
  /** 저장이 한 번에 하나만(두 번 눌러 같은 판으로 두 번 보내 가짜 충돌이 나지 않게) */
  const saving = React.useRef(false);
  const setSaving = (b: boolean): void => {
    saving.current = b;
  };
  /** 저장하려는데 그사이 먼저 저장됨(누가: 다른 분·다른 창의 나·지워짐에 맞춘 말, 앞 저장 내용, 그때 내 글, R1U-6·R2U-14) */
  const [conflict, setConflict] = React.useState<{ info: IWpConflictText; theirs?: IWpEntry; mine: string } | undefined>();
  const [showTheirs, setShowTheirs] = React.useState(false);
  /** 다른 분 내용을 불러오며 버린 내 글(붙여 넣을 수 있게 남겨 둠, R1U-5) */
  const [myDraft, setMyDraft] = React.useState<string | undefined>();
  const [busy, setBusyState] = React.useState<string | undefined>();
  /** 결과 막대: ok = 됨(초록), warn = 내용은 저장했지만 Word만 못 바꿈 등(노랑), err = 저장 자체가 안 됨(빨강, R2U-13) */
  const [msg, setMsg] = React.useState<{ level: WpMsgLevel; text: string; url?: string } | undefined>();
  /** 내용은 저장했는데 Word를 못 만들었음: 'Word만 다시 만들기' 단추 */
  const [wordRetry, setWordRetry] = React.useState(false);
  /** 한 주 전체 Copilot 결과와, 보낼 때의 칸 내용(그사이 고쳤는지 견줌) */
  const [ai, setAi] = React.useState<{ text: string[]; srcCells: string[] } | undefined>();
  /** 칸 하나 Copilot: 어느 칸, 다듬은 글, 떼어 둔 표·그림, 보낼 때의 칸 내용 */
  const [dayAi, setDayAi] = React.useState<
    | {
        i: number;
        text?: string;
        media: string;
        src: string;
        srcHtml: string;
        busy?: boolean;
        err?: string;
      }
    | undefined
  >();
  /** Copilot 요청 번호: 부서·주를 바꾸거나 새로 부탁하면 늘려, 늦게 온 앞 답은 버린다(W-9) */
  const aiSeq = React.useRef(0);
  /** Copilot 추가 요청 칸: 어느 칸(-1이면 한 주 전체)과 적은 요청 */
  const [aiAsk, setAiAsk] = React.useState<{ i: number; req: string } | undefined>();
  const lastReq = React.useRef('');
  /** 보이는 칸(0~4 요일, 5 비고). 월요일은 늘 보이고 나머지는 '+ 요일 추가'나 내용이 있을 때 */
  const [shown, setShown] = React.useState<number[]>([0]);
  const [active, setActive] = React.useState(0);
  const [addOpen, setAddOpen] = React.useState(false);
  const eds = React.useRef<(IWpEditorHandle | null)[]>([]);
  /** 칸마다 마지막으로 아는 글(안 보이는 칸·새로 여는 칸의 처음 글) */
  const cellsRef = React.useRef<string[]>(['', '', '', '', '', '']);
  const dirty = React.useRef(false);
  /** 창 닫기 경고용(저장 안 한 내용이 있거나 저장 중, W-7) */
  const [dirtyOn, setDirtyOn] = React.useState(false);
  /** 용량 표시를 잠시 뒤 다시 세게 하는 신호 */
  const [sizeTick, setSizeTick] = React.useState(0);
  const sizeTimer = React.useRef<number>();
  const [askSave, saveConfirmEl] = useSaveConfirm();
  const [confirm, confirmEl] = useConfirm();
  const [showCopy, copyEl] = useCopyFallback();
  const dates = weekDates(monday);
  const label = (i: number): string => (i < 5 ? dayLabel(monday, i) : '비고');
  const setDirty = (d: boolean): void => {
    dirty.current = d;
    setDirtyOn(d);
    p.onDirty(d);
  };
  const setBusy = (b: string | undefined): void => {
    setBusyState(b);
    p.onBusy(!!b);
  };
  // 적던 글은 이 화면이 '저장하고 / 저장하지 않고'로 따로 묻는다
  useCloseGuard(dirtyOn);
  // 지난주 불러오기·Copilot 답 기다리기는 읽기만 해 나가도 잃는 것이 없다(R3A-2: 저장하는 중이라며 막지 않게)
  useLeaveGuard(!!busy && busy !== LAST_WEEK && busy !== AI_WEEK, 'weekly');
  /** 이 화면이 닫혔는지(늦게 온 지난주 내용이 없는 화면을 '저장 안 함'으로 만들지 않게, R4B-2) */
  const gone = React.useRef(false);
  React.useEffect(
    () => () => {
      gone.current = true;
      window.clearTimeout(sizeTimer.current);
      p.onBusy(false);
    },
    []
  );
  const withFilled = (base: number[], cells: string[]): number[] => {
    const out = base.slice();
    cells.forEach((h, i) => {
      if (!htmlEmpty(h) && out.indexOf(i) < 0) out.push(i);
    });
    return out.sort((a, b) => a - b);
  };
  // 다른 부서·주로 바꾸면 앞에서 버린 내 글 상자는 닫는다
  React.useEffect(() => setMyDraft(undefined), [dept.id, monday]);
  React.useEffect(() => {
    let alive = true;
    setEntry(null);
    setLoadErr(undefined);
    setConflict(undefined);
    setShowTheirs(false);
    // 앞서(앱을 다시 열기 전) Word를 못 만든 주면 'Word만 다시 만들기'를 다시 보인다(R4U-3)
    const left = needsWordRetry(monday);
    setMsg(left ? { level: 'warn', text: WORD_RETRY_LEFT_TEXT } : undefined);
    setWordRetry(left);
    setDayAi(undefined);
    setAi(undefined);
    aiSeq.current++;
    // 읽는 동안에는 이 칸의 판을 모른다(저장하지 않음)
    tags.current.forget(monday, dept.id);
    readEntryTagged(graph, data, monday, dept.id)
      .then((r) => {
        if (!alive) return;
        const e = r.entry;
        tags.current.set(monday, dept.id, r.tag);
        const cells = e ? e.days.map((c) => c.html).concat(e.note.html) : ['', '', '', '', '', ''];
        cellsRef.current = cells;
        eds.current = [];
        setShown(withFilled([0], cells));
        setActive(0);
        setEntry(e);
        setVer((v) => v + 1);
        setDirty(false);
      })
      .catch((e) => {
        if (!alive) return;
        // 앞서 연 부서·주의 내용이 칸에 남아 이 부서 파일로 저장되지 않게 비운다
        cellsRef.current = ['', '', '', '', '', ''];
        eds.current = [];
        setShown([0]);
        setActive(0);
        setDirty(false);
        setEntry(undefined);
        setLoadErr(`${dept.name} 계획을 읽지 못해 지금은 쓰거나 저장할 수 없습니다. ${friendlyError(e)}`);
      });
    return () => {
      alive = false;
    };
  }, [dept.id, monday, reload]);

  const cellHtml = (i: number): string => {
    const ed = eds.current[i];
    return shown.indexOf(i) >= 0 && ed ? ed.getHtml() : cellsRef.current[i] || '';
  };
  const allCells = (): string[] => [0, 1, 2, 3, 4, 5].map(cellHtml);
  const current = (): IWpEntry => {
    const cells = allCells().map(cellOf);
    return {
      v: 1,
      monday,
      deptId: dept.id,
      deptName: dept.name,
      days: cells.slice(0, 5),
      note: cells[5]
    };
  };
  /** 편집할 때마다: 저장 안 함 표시, 용량은 잠시 뒤 다시 센다(글자마다 세지 않게) */
  const edited = (): void => {
    if (!dirty.current) setDirty(true);
    window.clearTimeout(sizeTimer.current);
    sizeTimer.current = window.setTimeout(() => setSizeTick((n) => n + 1), 600);
  };
  const fill = (cells: string[]): void => {
    cellsRef.current = cells.slice();
    cells.forEach((h, i) => eds.current[i] && eds.current[i]!.setHtml(h));
    setShown((s) => withFilled(s, cells));
    setDirty(true);
  };
  const addDay = (i: number): void => {
    cellsRef.current[i] = cellsRef.current[i] || '';
    setShown((s) => (s.indexOf(i) >= 0 ? s : s.concat(i).sort((a, b) => a - b)));
    setActive(i);
    setAddOpen(false);
  };
  const removeDay = async (i: number): Promise<void> => {
    if (!htmlEmpty(cellHtml(i)) && !(await confirm(`${label(i)} 칸의 내용을 지우고 칸을 뺄까요?`, '빼기'))) return;
    if (!htmlEmpty(cellHtml(i))) setDirty(true);
    cellsRef.current[i] = '';
    eds.current[i] = null;
    if (dayAi && dayAi.i === i) setDayAi(undefined);
    setShown((s) => s.filter((x) => x !== i));
    setActive(0);
  };
  const selfSave = React.useRef<() => Promise<boolean>>();
  const pickDept = async (id: string): Promise<void> => {
    // 저장하는 중에는 부서를 바꾸지 않는다(저장 결과·판이 다른 부서에 섞이지 않게)
    if (saving.current || busy) return;
    if (dirty.current) {
      const c = await askSave('저장하지 않은 내용이 있습니다. 다른 부서로 바꿀까요?', '바꾸기');
      if (c === 'cancel' || (c === 'save' && !(selfSave.current && (await selfSave.current())))) return;
    }
    setDeptId(id);
  };
  const lastWeek = async (): Promise<void> => {
    if (loadErr || entry === null) return;
    setBusy(LAST_WEEK);
    setMsg(undefined);
    try {
      const e = await readEntry(graph, data, addDaysIso(monday, -7), dept.id);
      if (gone.current) return;
      if (!e || entryEmpty(e)) setMsg({ level: 'warn', text: '지난주에 쓴 내용이 없습니다.' });
      else if (!entryEmpty(current()) && !(await confirm('지금 칸의 내용을 지난주 내용으로 바꿀까요?', '바꾸기'))) return;
      else fill(e.days.map((c) => c.html).concat(e.note.html));
    } catch (e) {
      setMsg({
        level: 'err',
        text: `지난주 내용을 읽지 못했습니다. ${friendlyError(e)}`
      });
    } finally {
      setBusy(undefined);
    }
  };
  const askCopilot = async (request?: string): Promise<void> => {
    const cur = current();
    if (entryEmpty(cur)) {
      setMsg({
        level: 'warn',
        text: '다듬을 내용이 없습니다. 먼저 칸을 채워 주세요.'
      });
      return;
    }
    const seq = ++aiSeq.current;
    const srcCells = allCells();
    setBusy(AI_WEEK);
    setMsg(undefined);
    try {
      const a = await graph.askCopilot(copilotPrompt(cur, request));
      // 그사이 부서·주를 바꿨으면 늦게 온 답은 버린다
      if (seq !== aiSeq.current) return;
      const parts = parseCopilot(a);
      if (!parts) throw new Error('Copilot 답을 요일별로 나누지 못했습니다. 한 번 더 해 보세요.');
      setAi({ text: parts, srcCells });
    } catch (e) {
      if (seq === aiSeq.current) setMsg({ level: 'err', text: copilotErrorText(e) });
    } finally {
      setBusy(undefined);
    }
  };
  /** 칸 하나 다듬기(표·그림은 그대로 두고 글만) */
  const askDay = async (i: number, request?: string, base?: { media: string; src: string; srcHtml: string }): Promise<void> => {
    let parts = base;
    if (!parts) {
      const h = cellHtml(i);
      const m = splitMedia(h);
      parts = { media: m.media, src: m.text, srcHtml: h };
    }
    const { src, media, srcHtml } = parts;
    if (!src.trim()) {
      setDayAi({ i, media, src: '', srcHtml, err: '다듬을 글이 없습니다. 먼저 칸에 써 주세요.' });
      return;
    }
    const seq = ++aiSeq.current;
    setDayAi({ i, media, src, srcHtml, busy: true });
    try {
      const a = await graph.askCopilot(copilotDayPrompt(dept.name, label(i), src, request));
      // 그사이 부서·주를 바꿨거나 다른 칸을 부탁했으면 늦게 온 답은 버린다(다른 부서 칸에 들어가지 않게)
      if (seq !== aiSeq.current) return;
      const t = cleanCopilotText(a);
      if (!t) throw new Error('Copilot이 빈 답을 보냈습니다. 한 번 더 해 보세요.');
      setDayAi({ i, media, src, srcHtml, text: t });
    } catch (e) {
      if (seq === aiSeq.current) setDayAi({ i, media, src, srcHtml, err: copilotErrorText(e) });
    }
  };
  const applyDay = async (): Promise<void> => {
    const d = dayAi;
    if (!d || d.text === undefined) return;
    // 기다리는 사이 그 칸을 고쳤으면 그 고친 것이 사라진다: 묻고 나서만(W-8)
    if (cellHtml(d.i) !== d.srcHtml && !(await confirm(`Copilot에 보낸 뒤 ${label(d.i)} 칸을 고쳤습니다. 바꾸면 그 뒤에 고친 내용이 사라집니다. 바꿀까요?`, '바꾸기'))) return;
    const h = textToCellHtml(d.text) + d.media;
    cellsRef.current[d.i] = h;
    const ed = eds.current[d.i];
    if (ed) ed.setHtml(h);
    setDayAi(undefined);
    setDirty(true);
  };
  const applyWeek = async (): Promise<void> => {
    const a = ai;
    if (!a) return;
    const now = allCells();
    if (now.some((h, i) => h !== a.srcCells[i]) && !(await confirm('Copilot에 보낸 뒤 칸을 고쳤습니다. 바꾸면 그 뒤에 고친 내용이 사라집니다. 바꿀까요?', '바꾸기'))) return;
    fill(a.text.map((t) => (t.trim() ? textToCellHtml(t) : '')));
    setAi(undefined);
    setMsg({
      level: 'ok',
      text: 'Copilot이 다듬은 내용을 칸에 넣었습니다. 원문에 없던 사실·숫자가 들어가지 않았는지 확인한 뒤 저장해 주세요(글자 서식·그림은 빠졌을 수 있습니다).'
    });
  };
  /**
   * 그 주의 모든 부서 저장 내용으로 Word·PDF를 다시 만든다(mine: 방금 저장한 내 부서, 목록이 아직 옛것이어도 넣음).
   * 일부 부서를 못 읽으면 Word를 만들지 않는다(빠진 부서가 있는 Word로 덮지 않게, W-3). 결과 안내를 돌려준다.
   */
  const makeWord = async (mine?: IWpEntry): Promise<{ ok: boolean; text: string; url?: string; retry: boolean }> => {
    const done = mine ? '저장했습니다. ' : '';
    const kept = mine ? '내용은 저장했지만 ' : '';
    try {
      setBusy('Word 파일을 만드는 중...');
      const ev = await p.getEvents(monday);
      const f = await wordFolder(graph, data);
      const r = await rebuildWord({
        load: () => loadWeek(graph, data, monday),
        mine,
        build: (all) => buildWeeklyDocx({ monday, depts: p.allDepts, entries: all, events: ev.events }),
        upload: (doc) => uploadWord(graph, f, weekRelPath(monday), doc)
      });
      // 채널에 줄 PDF도 같은 폴더에(못 만들어도 저장은 된 것. 채널에 올릴 때 다시 만든다)
      setBusy('PDF 파일을 만드는 중...');
      const pdf = await makeWeekPdf(graph, f, monday, r.item).catch(() => undefined);
      if (mine) p.onSaved(mine, r.item.webUrl, pdf && pdf.webUrl);
      else p.onSaved(undefined, r.item.webUrl, pdf && pdf.webUrl, monday);
      const notes: string[] = [];
      if (r.stale) notes.push('만드는 동안 다른 부서가 계속 저장해서 Word가 가장 최신이 아닐 수 있습니다. 잠시 뒤 ‘Word만 다시 만들기’를 눌러 주세요.');
      if (!ev.ok) notes.push('학사일정을 읽지 못해 Word에 학사일정 줄이 빠졌을 수 있습니다. 잠시 뒤 ‘Word만 다시 만들기’를 눌러 주세요.');
      return {
        ok: !notes.length,
        text: `${done}Word 파일도 바꿨습니다: ${wordPathText(f, monday)}${notes.length ? ` ${notes.join(' ')}` : ''}`,
        url: safeUrl(r.item.webUrl),
        retry: notes.length > 0
      };
    } catch (x) {
      if (isWeekReadError(x))
        return {
          ok: false,
          text: `${kept}${x.failed.join(', ')} 계획을 읽지 못해 Word를 다시 만들지 않았습니다(빠진 부서가 있는 Word로 덮지 않게). 잠시 뒤 ‘Word만 다시 만들기’를 눌러 주세요.`,
          retry: true
        };
      if (isFileLocked(x))
        return {
          ok: false,
          text: `${kept}Word 파일이 열려 있어(누군가 Word로 편집 중) 바꾸지 못했습니다. 그 파일을 닫은 뒤 ‘Word만 다시 만들기’를 눌러 주세요.`,
          retry: true
        };
      // 다시 연 뒤에도 단추가 보이게 이 주를 기기에 적어 둔다(markWordRetry, R4U-3)
      if (isChunkLoadError(x))
        return {
          ok: false,
          text: `${kept}${WORD_RETRY_RELOAD_TEXT}`,
          retry: true
        };
      return {
        ok: false,
        text: `${kept}Word 파일을 바꾸지 못했습니다(그 폴더에 쓸 권한이 없거나 파일이 열려 있을 수 있습니다). ‘Word만 다시 만들기’로 다시 해 보세요. (${friendlyError(x)})`,
        retry: true
      };
    }
  };
  const save = async (): Promise<boolean> => {
    // 저장은 한 번에 하나만(두 번 눌러도 둘째는 무시)
    if (saving.current) return false;
    // 읽지 못했거나 읽는 중이면 저장하지 않는다(빈 칸·다른 부서 내용으로 덮어쓰기 방지)
    if (loadErr || entry === null) {
      if (loadErr) setMsg({ level: 'err', text: '이 부서 계획을 읽지 못해 저장할 수 없습니다. 위의 ‘다시 시도’를 눌러 주세요.' });
      return false;
    }
    // 이 부서·주를 읽을 때의 판(다른 부서·주의 판은 쓰지 않는다)
    const t = tags.current.get(monday, dept.id);
    if (!t.known) return false;
    const e: IWpEntry = {
      ...current(),
      by: p.myName,
      byEmail: p.myMail,
      at: new Date().toISOString()
    };
    const big = entryTooBig(e);
    if (big) {
      setMsg({ level: 'err', text: big });
      return false;
    }
    setSaving(true);
    setBusy('저장하는 중...');
    setMsg(undefined);
    setConflict(undefined);
    setWordRetry(false);
    try {
      // 읽은 뒤 같은 부서를 다른 분이 저장했으면 덮어쓰지 않고 충돌로 멈춘다
      const next = await saveEntryIf(graph, data.settingsLoc, e, t.tag);
      // 새 판은 저장한 그 부서·주 자리에만 넣는다
      tags.current.set(e.monday, e.deptId, next);
      setDirty(false);
      setEntry(e);
      p.onSaved(e);
      // Word에 넣을 내 부서: 서버가 매긴 판·시각을 붙여 다시 읽은 목록과 견준다(기기 시계 대신, W-23)
      const w = await makeWord({ ...e, rev: next.eTag || undefined, revAt: next.at });
      // Word 자체를 못 만들었을 때만 기기에 남긴다(만들었으면 지움)
      markWordRetry(e.monday, w.retry && !w.url);
      setWordRetry(w.retry);
      setMsg({ level: w.ok ? 'ok' : 'warn', text: w.text, url: w.url });
      // 내용은 저장했으니(Word만 못 바꿨어도) 넘어가도 내용은 남는다
      return true;
    } catch (x) {
      if (isStoreConflict(x)) {
        // 누가 언제 저장했는지·무엇을 썼는지 알려 주고, 그때 내 글을 남겨 둔다(못 읽어도 충돌 안내는 한다)
        const mine = entryAsText(e);
        const latest = await readEntryTagged(graph, data, e.monday, e.deptId).catch(() => undefined);
        const le = latest && latest.entry;
        setConflict({ info: wpConflictText(le, p.myMail, le ? stamp(le) : undefined), theirs: le, mine });
        setShowTheirs(false);
        return false;
      }
      setMsg({ level: 'err', text: `저장하지 못했습니다. ${friendlyError(x)}` });
      return false;
    } finally {
      setSaving(false);
      setBusy(undefined);
    }
  };
  /** 내용은 저장했는데 Word를 못 만든 뒤: Word·PDF만 다시 만든다(W-6) */
  const retryWord = async (): Promise<void> => {
    if (saving.current) return;
    setSaving(true);
    setMsg(undefined);
    try {
      const w = await makeWord();
      markWordRetry(monday, w.retry && !w.url);
      setWordRetry(w.retry);
      setMsg({ level: w.ok ? 'ok' : 'warn', text: w.text, url: w.url });
    } finally {
      setSaving(false);
      setBusy(undefined);
    }
  };
  /** 내 글을 요일별 글자로 복사(충돌 때 다른 분 내용을 불러오기 전에) */
  const copyMine = async (text: string): Promise<void> => {
    if (await copyText(text).catch(() => false)) setMsg({ level: 'ok', text: '내 글을 복사했습니다. 저장된 내용을 불러온 뒤 필요한 곳에 붙여 넣으세요.' });
    else showCopy('내가 쓴 내용', text);
  };
  /** 충돌 뒤: 내가 쓴 것을 버리고 다른 분이 저장한 내용을 다시 읽는다(버린 내 글은 아래 상자에 남김) */
  const reloadLatest = async (): Promise<void> => {
    const ask = conflict ? conflict.info.reloadAsk : wpConflictText(undefined, p.myMail).reloadAsk;
    if (dirty.current && !(await confirm(ask, '불러오기'))) return;
    const mine = conflict ? conflict.mine : entryAsText(current());
    setDirty(false);
    setReload((n) => n + 1);
    setMyDraft(mine || undefined);
  };
  /** 충돌 뒤: 다른 분이 저장한 내용을 지우고 내 내용으로 저장한다(묻고 나서만) */
  const overwriteMine = async (): Promise<void> => {
    if (saving.current) return;
    const ask = conflict ? conflict.info.overwriteAsk : wpConflictText(undefined, p.myMail).overwriteAsk;
    if (!(await confirm(ask, '내 내용으로 저장'))) return;
    setBusy('최신 내용을 확인하는 중...');
    const m0 = monday;
    const d0 = dept.id;
    try {
      tags.current.set(m0, d0, (await readEntryTagged(graph, data, m0, d0)).tag);
    } catch (x) {
      setBusy(undefined);
      setMsg({ level: 'err', text: `저장하지 못했습니다. ${friendlyError(x)}` });
      return;
    }
    setBusy(undefined);
    await save();
  };
  selfSave.current = save;
  if (p.saveRef) p.saveRef.current = save;
  React.useEffect(
    () => () => {
      if (p.saveRef) p.saveRef.current = undefined;
    },
    []
  );

  const hidden = [0, 1, 2, 3, 4, 5].filter((i) => shown.indexOf(i) < 0);
  const hiddenEvents = hidden.filter((i) => i < 5 && (p.events[dates[i]] || []).length > 0);
  // 용량(그림 포함): 절반을 넘으면 보여 준다(W-13). sizeTick이 바뀔 때 다시 센다
  const size = React.useMemo(() => (entry === null || loadErr ? 0 : entrySize(current())), [sizeTick, ver, entry, loadErr, shown.join()]);
  const mb = (n: number): string => (n / 1000000).toFixed(1);
  return (
    <div className={styles.wpWrite}>
      <div className={styles.wpWriteHead}>
        {p.depts.length > 1 ? (
          <div className={styles.segment}>
            {p.depts.map((d) => (
              <button key={d.id} type="button" className={d.id === dept.id ? styles.segOn : ''} disabled={!!busy && d.id !== dept.id} onClick={() => pickDept(d.id)}>
                {d.name}
              </button>
            ))}
          </div>
        ) : (
          <b>{dept.name}</b>
        )}
        <span className={styles.muted}>
          <b>{dept.name}</b> 계획을 쓰는 중 · {loadErr ? '읽지 못함' : entry ? `마지막 저장: ${stamp(entry)}` : entry === undefined ? '이 주에 아직 안 썼습니다' : ''}
        </span>
      </div>
      {loadErr ? (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          {loadErr}{' '}
          <button type="button" className={styles.linkBtn} onClick={() => setReload((n) => n + 1)}>
            다시 시도
          </button>
        </MessageBar>
      ) : entry === null ? (
        <Spinner size={SpinnerSize.medium} label="불러오는 중..." />
      ) : (
        <div key={`${dept.id}-${ver}`} className={styles.wpWriteCard}>
          {shown.map((i) => (
            <div key={i} className={styles.wpWriteRow}>
              <div className={`${styles.wpWriteDay} ${i === 5 ? styles.wpWriteNote : ''}`}>
                {label(i)}
                {i !== 0 && (
                  <button type="button" className={styles.wpDayRemove} title={`${label(i)} 칸 빼기`} aria-label={`${label(i)} 칸 빼기`} disabled={!!busy} onClick={() => removeDay(i)}>
                    ✕
                  </button>
                )}
              </div>
              <div className={styles.wpWriteCol}>
                <WpEditor
                  ref={(h) => {
                    eds.current[i] = h;
                  }}
                  initial={cellsRef.current[i] || ''}
                  label=""
                  minHeight={i < 5 ? 200 : 150}
                  disabled={!!busy}
                  active={active === i}
                  onFocus={() => setActive(i)}
                  onCopilot={() => {
                    setDayAi(undefined);
                    setAiAsk({ i, req: lastReq.current });
                  }}
                  copilotBusy={!!(dayAi && dayAi.i === i && dayAi.busy)}
                  placeholder={i < 5 ? '이날 할 일이 없으면 비워 두세요' : '기타 알릴 일이 없으면 비워 두세요'}
                  onChange={edited}
                />
                {aiAsk && aiAsk.i === i && (
                  <AiAskBox
                    value={aiAsk.req}
                    onChange={(req) => setAiAsk({ i, req })}
                    onCancel={() => setAiAsk(undefined)}
                    onGo={() => {
                      lastReq.current = aiAsk.req;
                      setAiAsk(undefined);
                      askDay(i, aiAsk.req).catch(() => undefined);
                    }}
                  />
                )}
                {dayAi && dayAi.i === i && !dayAi.busy && (
                  <div className={styles.wpAiBox}>
                    <div className={styles.wpAiHead}>Copilot이 다듬은 글 {dayAi.media ? '(표·이미지는 그대로 두고 글만 바뀌어요)' : ''}</div>
                    {dayAi.err ? <div className={styles.wpErr}>{dayAi.err}</div> : <div className={styles.wpAiText}>{dayAi.text}</div>}
                    {!dayAi.err && <div className={styles.muted}>원문에 없던 사실·숫자가 들어가지 않았는지 확인해 주세요.</div>}
                    <div className={styles.wpAiBtns}>
                      {dayAi.text !== undefined && (
                        <button type="button" className={`${styles.folderBtn} ${styles.wpPrimary}`} onClick={() => applyDay().catch(() => undefined)}>
                          바꾸기
                        </button>
                      )}
                      <button type="button" className={styles.folderBtn} onClick={() => setDayAi(undefined)}>
                        그대로 두기
                      </button>
                      <button
                        type="button"
                        className={styles.folderBtn}
                        onClick={() => {
                          setDayAi(undefined);
                          setAiAsk({ i, req: lastReq.current });
                        }}
                      >
                        요구사항 바꿔 다시
                      </button>
                      {dayAi.text !== undefined && (
                        <button
                          type="button"
                          className={styles.folderBtn}
                          onClick={() => {
                            askDay(i, '지금보다 더 짧게 줄여 주세요.', {
                              media: dayAi.media,
                              src: dayAi.src,
                              srcHtml: dayAi.srcHtml
                            }).catch(() => undefined);
                          }}
                        >
                          더 짧게
                        </button>
                      )}
                    </div>
                  </div>
                )}
                {i < 5 && (p.events[dates[i]] || []).length > 0 && <div className={styles.wpWriteEvent}>📌 {wpEventLine(p.events[dates[i]])}</div>}
              </div>
            </div>
          ))}
          {hidden.length > 0 && (
            <div className={styles.wpAddRow}>
              {addOpen ? (
                <div className={styles.wpAddList}>
                  {hidden.map((i) => (
                    <button key={i} type="button" className={styles.folderBtn} onClick={() => addDay(i)}>
                      + {label(i)}
                    </button>
                  ))}
                  <button type="button" className={styles.linkBtn} onClick={() => setAddOpen(false)}>
                    닫기
                  </button>
                </div>
              ) : (
                <button type="button" className={styles.folderBtn} disabled={!!busy} onClick={() => setAddOpen(true)}>
                  + 요일 추가
                </button>
              )}
              {hiddenEvents.length > 0 && (
                <div className={styles.muted}>
                  {hiddenEvents.map((i) => (
                    <div key={i}>
                      📌 {label(i)} {wpEventLine(p.events[dates[i]])}
                    </div>
                  ))}
                </div>
              )}
            </div>
          )}
        </div>
      )}
      {aiAsk && aiAsk.i === -1 && (
        <AiAskBox
          week
          value={aiAsk.req}
          onChange={(req) => setAiAsk({ i: -1, req })}
          onCancel={() => setAiAsk(undefined)}
          onGo={() => {
            lastReq.current = aiAsk.req;
            setAiAsk(undefined);
            askCopilot(aiAsk.req).catch(() => undefined);
          }}
        />
      )}
      {size > WP_MAX_TOTAL / 2 && (
        <p className={size > WP_MAX_TOTAL ? styles.wpErr : styles.muted}>
          용량(그림 포함): {mb(size)}MB / {mb(WP_MAX_TOTAL)}MB{size > WP_MAX_TOTAL ? ' · 너무 커서 저장할 수 없습니다. 그림을 줄여 주세요.' : ''}
        </p>
      )}
      <div className={styles.wpWriteBtns}>
        <button type="button" className={styles.folderBtn} onClick={() => setAiAsk({ i: -1, req: lastReq.current })} disabled={!!busy || entry === null || !!loadErr}>
          한 주 전체 Copilot으로 다듬기
        </button>
        <button type="button" className={styles.folderBtn} onClick={lastWeek} disabled={!!busy || entry === null || !!loadErr}>
          지난주 내용 불러오기
        </button>
        <button type="button" className={`${styles.folderBtn} ${styles.wpPrimary}`} onClick={save} disabled={!!busy || entry === null || !!loadErr}>
          저장하고 Word에 반영
        </button>
      </div>
      {busy && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" />}
      {conflict && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          {conflict.info.head}{' '}
          {conflict.theirs && conflict.info.show && (
            <>
              <button type="button" className={styles.linkBtn} disabled={!!busy} onClick={() => setShowTheirs(!showTheirs)}>
                {showTheirs ? conflict.info.hide : conflict.info.show}
              </button>{' '}
            </>
          )}
          <button type="button" className={styles.linkBtn} disabled={!!busy || !conflict.mine} onClick={() => copyMine(conflict.mine).catch(() => undefined)}>
            내 글 복사
          </button>{' '}
          <button type="button" className={styles.linkBtn} disabled={!!busy} onClick={() => reloadLatest().catch(() => undefined)}>
            다시 불러오기
          </button>{' '}
          <button type="button" className={styles.linkBtn} disabled={!!busy} onClick={() => overwriteMine().catch(() => undefined)}>
            내 내용으로 저장
          </button>
        </MessageBar>
      )}
      {conflict && showTheirs && conflict.theirs && <DeptWeek monday={monday} dept={dept} entry={conflict.theirs} />}
      {myDraft && (
        <details className={styles.wpMonth} open>
          <summary>내가 쓴 내용(저장 안 됨)</summary>
          <div style={{ whiteSpace: 'pre-wrap' }}>{myDraft}</div>
          <div className={styles.wpWriteBtns}>
            <button type="button" className={styles.folderBtn} onClick={() => copyMine(myDraft).catch(() => undefined)}>
              복사
            </button>
            <button type="button" className={styles.folderBtn} onClick={() => setMyDraft(undefined)}>
              닫기
            </button>
          </div>
        </details>
      )}
      {msg && (
        <MessageBar messageBarType={wpBarType(msg.level)} isMultiline>
          {msg.text}{' '}
          {msg.url && (
            <ExternalLink href={msg.url}>
              Word 열기
            </ExternalLink>
          )}{' '}
          {wordRetry && !busy && (
            <button type="button" className={styles.linkBtn} onClick={() => retryWord().catch(() => undefined)}>
              Word만 다시 만들기
            </button>
          )}
        </MessageBar>
      )}
      <p className={styles.muted}>
        저장하면 그 주의 모든 부서 내용을 모아 Word 파일(
        {weekRelPath(monday).split('/').pop()})을 새로 만듭니다. 그림은 붙여 넣거나 ‘이미지’로 넣고, 표는 Word·엑셀에서 복사해 붙여 넣으면 합친 칸까지 남습니다.
      </p>
      {ai && (
        <Sheet
          title="한 주 전체 Copilot으로 다듬은 내용"
          onClose={() => setAi(undefined)}
          width={720}
          footer={
            <>
              <button type="button" className={styles.folderBtn} onClick={() => setAi(undefined)}>
                그대로 두기
              </button>
              <button type="button" className={`${styles.folderBtn} ${styles.wpPrimary}`} onClick={() => applyWeek().catch(() => undefined)}>
                바꾸기
              </button>
            </>
          }
        >
          <p className={styles.muted}>
            일정·숫자가 바뀌거나 원문에 없던 사실이 들어가지 않았는지 확인해 주세요(Copilot은 인터넷을 찾아보지 않습니다). 바꾸면 지금 칸의 서식·그림은 다듬은 글로 바뀝니다.
            요일마다 다듬으려면 칸의 ‘Copilot으로 다듬기’를 쓰세요(표·그림은 그대로 남습니다).
          </p>
          {ai.text.map((t, i) => (
            <div key={i} style={{ marginBottom: 8 }}>
              <b>{i < 5 ? dayLabel(monday, i) : '비고'}</b>
              <div style={{ whiteSpace: 'pre-wrap' }}>{t || ' '}</div>
            </div>
          ))}
        </Sheet>
      )}
      {saveConfirmEl}
      {confirmEl}
      {copyEl}
    </div>
  );
}

// ---------------------------------------------------------------- 설정

function Settings(
  p: IProps & {
    depts: IWpDept[];
    assign: IWpDept[];
    myName: string;
    myMail: string;
  }
): React.ReactElement {
  const { graph, data, admin } = p;
  const wp = wpSettings(data.settings);
  const tag0: { [id: string]: string } = {};
  const off0: { [id: string]: boolean } = {};
  p.depts.forEach((d) => {
    tag0[d.id] = d.tag;
    off0[d.id] = d.off;
  });
  /** 지금 저장된 것 */
  const init = {
    order: p.depts.map((d) => d.id),
    tags: tag0,
    off: off0,
    folderUrl: wp.folderUrl || '',
    dl: {
      dow: wp.deadline && typeof wp.deadline.dow === 'number' ? wp.deadline.dow : 4,
      time: (wp.deadline && wp.deadline.time) || '16:00'
    }
  };
  const [order, setOrder] = React.useState<string[]>(init.order);
  const [tags, setTags] = React.useState<{ [id: string]: string }>(init.tags);
  const [off, setOff] = React.useState<{ [id: string]: boolean }>(init.off);
  const [folderUrl, setFolderUrl] = React.useState(init.folderUrl);
  const [dl, setDl] = React.useState(init.dl);
  const [busy, setBusy] = React.useState(false);
  // 저장할 때 다른 관리자가 그사이 바꾼 것이 함께 오면, 내가 손대지 않은 칸은 그 값으로
  useFollow(init, (was, now) => {
    setOrder((x) => follow(x, was.order, now.order));
    setTags((x) => followKeys(x, was.tags, now.tags));
    setOff((x) => followKeys(x, was.off, now.off));
    setFolderUrl((x) => follow(x, was.folderUrl, now.folderUrl));
    setDl((x) => follow(x, was.dl, now.dl));
  });
  /** 저장될 이름표(비우면 부서 이름에서 '부'를 뺀 것) */
  const tagOf = (d: IWpDept): string => (tags[d.id] || '').trim() || d.name.replace(/부$/, '');
  /** 저장될 마감(시각을 비우면 16:00) */
  const dlOf = (d: typeof dl): typeof dl => ({ dow: d.dow, time: /^\d{1,2}:\d{2}$/.test(d.time) ? d.time : '16:00' });
  const typed =
    !!admin &&
    (!same(order, init.order) || p.depts.some((d) => tagOf(d) !== d.tag || !!off[d.id] !== !!d.off) || folderUrl.trim() !== init.folderUrl || !same(dlOf(dl), init.dl));
  useLeaveGuard(busy ? 'busy' : typed && 'dirty');
  const [msg, setMsg] = React.useState<{ level: WpMsgLevel; text: string } | undefined>();
  const [pick, setPick] = React.useState<IWpDept | undefined>();
  const [posterPick, setPosterPick] = React.useState(false);
  const [chEdit, setChEdit] = React.useState(false);
  const [where, setWhere] = React.useState<string | undefined>();
  React.useEffect(() => {
    // 부서가 늘거나 줄면 순서 목록을 맞춘다
    setOrder((o) => p.depts.map((d) => d.id).sort((a, b) => (o.indexOf(a) < 0 ? 999 : o.indexOf(a)) - (o.indexOf(b) < 0 ? 999 : o.indexOf(b))));
  }, [p.depts.map((d) => d.id).join()]);
  React.useEffect(() => {
    let alive = true;
    wordFolder(graph, data)
      .then((f) => alive && setWhere(f.label))
      .catch((e) => alive && setWhere(`열지 못함: ${friendlyError(e)}`));
    return () => {
      alive = false;
    };
  }, [data.settings]);
  const byId = (id: string): IWpDept | undefined => p.depts.find((d) => d.id === id);
  const save = async (): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      let s = withWp(data.settings, {
        order,
        folderUrl: folderUrl.trim() || undefined,
        deadline: dlOf(dl)
      });
      order.forEach((id) => {
        const d = byId(id);
        const tag = (tags[id] || '').trim();
        s = withWpDept(s, id, {
          tag: d && tag === d.name.replace(/부$/, '') ? undefined : tag || undefined,
          off: off[id] ? true : undefined
        });
      });
      const next = await saveSettingsAs(graph, data, s, 'weeklyPlan', p.myName);
      p.onSettings(next);
      // 비운 마감 시각은 저장된 값(16:00)으로 보인다(R4F-2)
      setDl((x) => (same(x, dl) ? dlOf(x) : x));
      setMsg({ level: 'ok', text: '설정을 저장했습니다.' });
    } catch (e) {
      setMsg({
        level: 'err',
        text: `저장하지 못했습니다. ${friendlyError(e)}`
      });
    } finally {
      setBusy(false);
    }
  };
  const rows = admin ? order.map(byId).filter((d): d is IWpDept => !!d) : p.assign;
  const ds = useDragSort();
  return (
    <div className={styles.wpSettings}>
      <h3>부서 · 발표 순서 · 담당자</h3>
      <p className={styles.muted}>
        발표 모드·통합 표·부서별 보기·Word가 이 순서를 따릅니다. 부장은 ⚙️ 관리 › 부서 공간의 부서 관리자이고, 담당자는 부장 말고 더 쓸 수 있는 선생님입니다(관리자와 그 부서 부장이 정함).
      </p>
      <div className={styles.tableWrap}>
      <table className={styles.wpSetTable}>
        <thead>
          <tr>
            {admin && <th>순서</th>}
            <th>부서</th>
            {admin && <th>이름표</th>}
            {admin && <th>쓰기</th>}
            <th>부장</th>
            <th>담당자</th>
          </tr>
        </thead>
        <tbody>
          {rows.map((d, i) => {
            return (
              <tr key={d.id} ref={admin ? ds.rowRef('wpdept', i) : undefined} className={admin ? ds.rowClass('wpdept', i) : undefined}>
                {admin && (
                  <td className={styles.wpOrderBtns}>
                    <span>{i + 1}</span>
                    {ds.handle('wpdept', i, rows.length, `${d.name} 순서`, (a, b) => {
                      if (!busy) setOrder(reorder(rows.map((x) => x.id), a, b));
                    })}
                  </td>
                )}
                <td>
                  {d.icon} {d.name}
                </td>
                {admin && (
                  <td>
                    <input
                      className={styles.wpInput}
                      style={{ width: 90 }}
                      value={tags[d.id] || ''}
                      maxLength={20}
                      onChange={(e) => setTags({ ...tags, [d.id]: e.target.value })}
                      aria-label={`${d.name} 이름표`}
                    />
                  </td>
                )}
                {admin && (
                  <td>
                    <label>
                      <input type="checkbox" checked={!off[d.id]} onChange={(e) => setOff({ ...off, [d.id]: !e.target.checked })} /> 씀
                    </label>
                  </td>
                )}
                <td className={styles.muted}>{d.heads.map((x) => x.name).join(', ') || '없음'}</td>
                <td>
                  {d.writers.map((x) => x.name).join(', ') || <span className={styles.muted}>없음</span>}{' '}
                  {canAssignDept(d, p.myMail, admin) && (
                    <button type="button" className={styles.linkBtn} onClick={() => setPick(d)}>
                      바꾸기
                    </button>
                  )}
                </td>
              </tr>
            );
          })}
        </tbody>
      </table>
      </div>
      {admin && (
        <>
          <h3>Word 저장 위치</h3>
          <p className={styles.muted}>
            지금: {where || '확인 중...'}. 그 아래에 학년도 / 월 폴더(가. 3월 … 타. 2월) / (MMDD-MMDD)주간 업무 계획.docx로 저장하고, 없는 폴더는 처음 저장할 때 만듭니다. 바꾸려면 SharePoint 폴더의
            공유 링크를 넣으세요(비우면 01. 교무기획부 / 주간 업무 계획).
          </p>
          <TextField value={folderUrl} onChange={(_, v) => setFolderUrl(v || '')} placeholder="비우면 기본 위치" disabled={busy} />
          <h3>작성 마감</h3>
          <p className={styles.muted}>그 주 바로 앞 주의 이 요일·시각이 지나면 안 쓴 부서를 위에 보여 줍니다.</p>
          <div className={styles.wpWriteBtns}>
            <select className={styles.wpInput} value={dl.dow} onChange={(e) => setDl({ ...dl, dow: Number(e.target.value) })} aria-label="마감 요일">
              {['월', '화', '수', '목', '금', '토', '일'].map((d, i) => (
                <option key={d} value={i}>
                  {d}요일
                </option>
              ))}
            </select>
            <input className={styles.wpInput} type="time" value={dl.time} onChange={(e) => setDl({ ...dl, time: e.target.value })} aria-label="마감 시각" />
          </div>
          <div className={styles.wpWriteBtns}>
            <button type="button" className={styles.folderBtn} onClick={save} disabled={busy}>
              💾 설정 저장
            </button>
          </div>
          <h3>채널에 올리기</h3>
          <p className={styles.muted}>
            채널: {wp.channel ? `${wp.channel.teamName} › ${wp.channel.channelName}` : '아직 안 정함'}{' '}
            <button type="button" className={styles.linkBtn} onClick={() => setChEdit(true)}>
              {wp.channel ? '바꾸기' : '채널 정하기'}
            </button>
          </p>
          <p className={styles.muted}>
            올리는 선생님: {(wp.posters || []).map((x) => x.name).join(', ') || '안 정함(관리자와 교무 부서의 부장·담당자)'}{' '}
            <button type="button" className={styles.linkBtn} onClick={() => setPosterPick(true)}>
              바꾸기
            </button>
          </p>
        </>
      )}
      {chEdit && (
        <ChannelPicker
          graph={graph}
          initial={wp.channel as IChannelRef | undefined}
          subText="주간 업무 계획을 올릴 Teams 팀과 채널을 고릅니다. 올리는 선생님이 그 팀의 구성원이어야 합니다."
          onSave={async (ch: IChannelRef) => {
            const next = await saveSettingsAs(graph, data, withWp(data.settings, { channel: ch }), 'weeklyPlan', p.myName);
            p.onSettings(next);
            setChEdit(false);
          }}
          onDismiss={() => setChEdit(false)}
        />
      )}
      {posterPick && (
        <ManagerPicker
          graph={graph}
          data={data}
          config={p.config}
          appName={p.appName}
          appLink={p.appLink}
          settingsKey="weeklyPlan.posters"
          role="주간 업무 계획 채널 올리기 담당자"
          current={wp.posters || []}
          apply={(s, l) => withWp(s, { posters: l })}
          onSettings={p.onSettings}
          onNotified={(r) =>
            setMsg({
              level: r.failed.length ? 'warn' : 'ok',
              text: `새로 들어온 ${r.sent}명께 채팅으로 알렸습니다.${r.failed.length ? ` (못 보냄: ${r.failed.join(', ')})` : ''}`
            })
          }
          onDismiss={() => setPosterPick(false)}
        />
      )}
      {msg && <MessageBar messageBarType={wpBarType(msg.level)}>{msg.text}</MessageBar>}
      {pick && (
        <ManagerPicker
          graph={graph}
          data={data}
          config={p.config}
          appName={p.appName}
          appLink={p.appLink}
          settingsKey={`weeklyPlan.depts.${pick.id}.writers`}
          role={`${pick.name} 주간 업무 계획 담당자`}
          current={pick.writers}
          apply={(s, l) => withWpDept(s, pick.id, { writers: l })}
          onSettings={p.onSettings}
          onNotified={(r) =>
            setMsg({
              level: r.failed.length ? 'warn' : 'ok',
              text: `새로 들어온 ${r.sent}명께 채팅으로 알렸습니다.${r.failed.length ? ` (못 보냄: ${r.failed.join(', ')})` : ''}`
            })
          }
          onDismiss={() => setPick(undefined)}
        />
      )}
    </div>
  );
}
