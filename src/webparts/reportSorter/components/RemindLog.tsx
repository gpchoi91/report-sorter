import * as React from 'react';
import { Checkbox, DefaultButton, MessageBar, MessageBarType, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { PagedRows } from './Pager';
import { IAppConfig } from '../services/config';
import { Graph, clockSkewOf, friendlyError, serverNowOf } from '../services/graph';
import { isoDate } from '../services/dates';
import { audit } from '../services/audit';
import { KeptCounts, claimFreeAt, claimUntilLabel, isKept, keptSentence, keptTotal } from '../services/dutyRemind';
import {
  IRemindLogRow,
  LOG_TABS,
  LogTab,
  REMIND_KIND_LABEL,
  REMIND_LOG_TITLE,
  RemindLogStore,
  filterLog,
  ResendSkipCounts,
  failReason,
  logCounts,
  logStatus,
  logTabOf,
  recheckCancel,
  recheckResend,
  recipientLabel,
  resendFields,
  resendPlan,
  sentAtLabel,
  setAfterTime,
  sortLog,
  statusText
} from '../services/remindLog';
import { useConfirm } from './Confirm';
import { safeChatHtml } from './safeHtml';

export interface IRemindLogProps {
  graph: Graph;
  config: IAppConfig;
  /** 무엇의 예약인지(확인 창·빈 목록 글): '감독 예약', '당일 알림' 등 */
  what: string;
  /** 이 화면이 볼 줄(자기 종류만) */
  match: (r: IRemindLogRow) => boolean;
  /** 머리(기본 REMIND_LOG_TITLE '📋 예약 확인·보낸 기록'). 화면마다 같은 이름을 쓰고 덧붙임은 subtitle로. ⏰는 예약을 거는 곳에만(R12U-13) */
  title?: string;
  /** 머리 아래 작은 글 한 줄(지도 당번 '알림 날로 봅니다', 관리 '모든 종류' 등) */
  subtitle?: string;
  /** 머리글 단계(기본 3). 관리 화면처럼 작은 머리글(h4) 아래에 둘 때 5(R11U-13) */
  level?: 3 | 4 | 5;
  /**
   * 보내기 전 예약을 취소할 때 확인 창에 덧붙일 말(R11F-7·R11C-10). 표를 다시 저장하거나 다시 예약하면 다시 걸리는 화면에서
   * 그 사실을 알린다. 주지 않으면 시험 감독(bulk)이 아닌 화면은 일반 안내를 붙인다
   */
  cancelNote?: string;
  /** 날짜 칸 이름(기본 '알림 날') */
  dateLabel?: string;
  /** 고른 날짜를 밖에서 쥘 때(시험 감독: 시험 날을 고르면 따라감) */
  date?: string;
  setDate?: (d: string) => void;
  /** 밖에서 쥐지 않을 때 처음 날짜(기본 오늘) */
  initialDate?: string;
  /** 바뀌면 다시 읽음(새로 예약한 뒤 등) */
  refreshKey?: number;
  /** 거르는 기준(match)이 바뀌는 열쇠(지도 종류 등). 바뀌면 다시 읽음 */
  matchKey?: string;
  /** 받는 분 이름을 찾을 명단 */
  teachers?: { name: string; email: string }[];
  /** 고른 것 취소·다시 보내기를 쓸 수 있는지(담당자). 아니면 보기만 */
  canEdit?: boolean;
  /** 종류 칸을 보일지(관리 화면: 모든 예약) */
  showKind?: boolean;
  /**
   * '이 날 예약 모두 취소'·'보낸 기록 모두 지우기' 단추(시험 감독). 보낸 기록(보냄 = 예인 줄)을 고를 수 있는 것도 이 화면뿐이다(R10X-3):
   * 지도 당번·연수 독촉·수업 변경은 보낸 기록을 보고 같은 알림을 다시 걸지 않으므로, 지우면 당번표 저장·다시 예약 때 같은 알림이 다시 간다
   */
  bulk?: boolean;
  /** 사용 기록의 기능 이름 */
  feature: string;
  /** 시험용: 목록 읽기·쓰기와 지금 시각을 바꿔 넣음 */
  store?: {
    rowsOn: RemindLogStore['rowsOn'];
    remove: (id: string, etag?: string) => Promise<boolean | void>;
    /** 보내기 전 줄 취소(412면 다시 읽어 가림, R13C-1). 없으면 remove */
    cancel?: RemindLogStore['cancel'];
    resend: RemindLogStore['resend'];
    noSentAt?: boolean;
  };
  now?: () => Date;
  /**
   * 이 화면(시험 감독)이 잡았다 마무리를 확인하지 못한 줄 id(R17C-2). 15분 안이라도 '다른 화면이 바꾸는 중'이 아닌 '확인 필요'로 보인다
   * (결과 글이 '확인 필요'로 남았다고 알리므로 같게)
   */
  ownClaims?: string[];
}

/** 기록 머리(모든 화면이 같은 이름, R12U-13). 시험 감독 보내기(services/examRun)도 쓰게 서비스에 둠(R17C-3) */
export { REMIND_LOG_TITLE };

/** 정말 보낸 기록인지(보냄·보내지 않음). '못 보냄'·'확인 필요'는 보냄 = 예라도 보낸 기록이 아니다(R14U-6) */
function isSentRecord(r: IRemindLogRow): boolean {
  const t = logTabOf(r);
  return t === 'sent' || t === 'quiet';
}

/** '확인 필요' 줄을 정리하는 곳(R15F-3): 보낸 기록을 고를 수 있는 화면은 시험 감독뿐이다(앱이 잡는 줄은 시험 감독 옛 예약뿐) */
export const UNSURE_WHERE = '시험 감독 › 📋 예약 확인·보낸 기록';

/**
 * '다른 화면이 바꾸는 중' 줄의 설명(R16U-3·R16F-7): 언제까지인지(잡힌 때 + 15분, 이 PC 시계로) 적고, 끝을 단정하지 않는다.
 * 다른 화면이 지금 보내기로 끝내면 '보냄', 새 예약을 걸면 지워짐, 못 하면 원래대로, 결과를 모르면 15분 뒤 '확인 필요'
 */
export function busyText(r: { changedAt?: number }, skew?: number): string {
  const at = claimFreeAt(r);
  return (
    `다른 화면이 이 예약을 바꾸는 중입니다${at ? `(${claimUntilLabel(at, skew)}까지)` : ''}. ` +
    "끝나면 지워지거나 '보냄'으로 바뀌거나 원래대로 돌아오고, 그때까지 남아 있으면 '확인 필요'로 바뀝니다."
  );
}

/**
 * 고를 수 없는 줄(선생님 화면의 보냄 = 예 줄)의 체크칸 설명(R14U-6): 줄 상태에 맞춘다.
 * '확인 필요' 줄은 어디서 정리하는지 적는다(R15F-3: 관리 화면에서는 고를 수 없음). now를 주면 방금 잡힌 줄은 '다른 화면이 바꾸는 중'(R15U-5)
 */
export function lockedTitle(r: IRemindLogRow, now?: Date, skew?: number): string {
  const t = logTabOf(r, now);
  // 다른 화면이 일하는 중인 줄은 시험 감독 화면에서도 고르지 못한다(R16U-1). 끝을 단정하지 않는다(R16F-7)
  if (t === 'busy') return `${busyText(r, skew)} 그동안은 고를 수 없습니다.`;
  if (t === 'unsure') {
    return `'확인 필요' 줄은 받는 분께 받았는지 확인한 뒤 ${UNSURE_WHERE}에서 골라 지웁니다`;
  }
  if (t === 'failed') return "못 보낸 줄은 '못 보낸 분께 다시 보내기'로 다시 겁니다";
  return '보낸 기록이라 여기서 지우지 않습니다';
}

/**
 * 예약 확인·보낸 기록(10회차, 예약 알림 목록에 줄을 넣는 모든 화면이 함께 씀).
 * 고른 날짜의 줄을 전체 / 예약 중 / 보냄 / 못 보냄으로 걸러 보이고(칸마다 건수),
 * 받는 분·예약 시간·실제 보낸 시각·상태를 표로 보인다(좁은 화면은 줄마다 카드). 받는 분 이름·메일은 화면에만 보인다.
 */
export function RemindLog(p: IRemindLogProps): React.ReactElement {
  const { graph, config } = p;
  const now = p.now || ((): Date => new Date());
  const own = React.useMemo(() => p.store || new RemindLogStore(graph, config), [p.store, graph, config]);
  const [innerDate, setInnerDate] = React.useState(p.initialDate || isoDate(now()));
  const date = p.date !== undefined ? p.date : innerDate;
  const setDate = p.setDate || setInnerDate;
  const [rows, setRows] = React.useState<IRemindLogRow[] | string | undefined>();
  const [tab, setTab] = React.useState<LogTab>('all');
  const [picked, setPicked] = React.useState<string[]>([]);
  const [open, setOpen] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState(false);
  useLeaveGuard(busy, 'remindLog');
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  /** 목록에 보낸 시각(SentAt) 열이 아직 없어 빼고 읽었는지(R10X-13) */
  const [noSentAt, setNoSentAt] = React.useState(false);
  const [ask, askEl] = useConfirm();
  const matchRef = React.useRef(p.match);
  matchRef.current = p.match;

  const load = React.useCallback(() => {
    setRows(undefined);
    setPicked([]);
    if (!date) return setRows([]);
    let live = true;
    own
      .rowsOn(date)
      .then((list) => {
        if (!live) return;
        setNoSentAt(!!own.noSentAt);
        setRows(sortLog(list.filter((r) => matchRef.current(r))));
      })
      .catch((e) => live && setRows(friendlyError(e)));
    return () => {
      live = false;
    };
  }, [own, date, p.refreshKey, p.matchKey]);
  React.useEffect(load, [load]);
  /** 취소·다시 보내기가 끝난 뒤에는 지금 고른 날짜로 읽는다(누른 때의 날짜가 아니라, R3G-3) */
  const loadRef = React.useRef(load);
  loadRef.current = load;

  /** 이 화면이 남긴 잡힌 줄은 mine 표시(R17C-2: '다른 화면이 바꾸는 중'이 아닌 '확인 필요') */
  const ownIds = p.ownClaims || [];
  const markOwn = (list: IRemindLogRow[]): IRemindLogRow[] =>
    ownIds.length ? list.map((r) => (ownIds.indexOf(r.id) >= 0 ? { ...r, mine: true } : r)) : list;
  const all = markOwn(Array.isArray(rows) ? rows : []);
  /** 지금(서버 시각). 15분 판정·다시 보내기 계획을 서버 시각으로(R16F-2·R17U-4: 단추 수와 누른 뒤 계획이 같은 시계). 시험은 p.now로 정함 */
  const serverNow = (): Date => (p.now ? p.now() : serverNowOf(graph));
  const at0 = serverNow();
  const skew = clockSkewOf(graph);
  const counts = logCounts(all, at0);
  const shown = filterLog(all, tab, at0);
  const rp = resendPlan(all, at0);
  const failedIds = rp.targets.map((r) => r.id);
  const skippedN = skipTotal(rp.skipped);
  const openIds = all.filter((r) => !r.sent).map((r) => r.id);
  /**
   * '보낸 기록 모두 지우기'는 정말 보낸 줄(보냄·보내지 않음)만(R14U-6). '못 보냄'·'확인 필요' 줄도 보냄 = 예지만 실제로는 안 갔거나
   * 갔는지 모르는 줄이라 '보낸 기록'으로 세지 않는다(골라서는 지울 수 있음)
   */
  const sentIds = all.filter((r) => r.sent && isSentRecord(r)).map((r) => r.id);
  /** 고를 수 있는 줄: 보내기 전 줄, 그리고 시험 감독(bulk)에서만 보낸 기록도(R10X-3) */
  const pickable = (r: IRemindLogRow): boolean => (!r.sent || !!p.bulk) && !logStatus(r, at0).busy;
  const shownIds = shown.filter(pickable).map((r) => r.id);
  const pickedNow = picked.filter((id) => all.some((r) => r.id === id && pickable(r)));
  const pickedRecs = all.filter((r) => r.sent && pickedNow.indexOf(r.id) >= 0);
  const pickedSent = pickedRecs.length;
  const pickedOpen = pickedNow.length - pickedSent;
  /** 고른 기록 줄을 부르는 말: 모두 보낸 줄이면 '보낸 기록', 못 보냄·확인 필요가 섞이면 '기록'(R14U-6) */
  const recWord = pickedRecs.every(isSentRecord) ? '보낸 기록' : '기록';
  const name = (r: IRemindLogRow): string => recipientLabel(r, p.teachers);

  /** 지금 목록을 다시 읽는다(이 화면의 종류만) */
  const fresh = async (): Promise<IRemindLogRow[]> => markOwn((await own.rowsOn(date)).filter((r) => matchRef.current(r)));
  /** 그사이 바뀐 줄 안내 */
  const changedText = (n: number, what: string): string => (n ? ` 그사이 자동 보내기가 보냈거나 다른 화면에서 바뀐 ${n}건은 ${what}(두 번 가거나 보낸 기록이 사라지지 않게).` : '');

  /**
   * 고른 것 취소(보내기 전)·지우기(보낸 기록). 확인 창에서 '예'를 누른 뒤 목록을 다시 읽어, 그사이 흐름이 보낸 줄은 지우지 않는다.
   * 지울 때는 읽은 판(If-Match)을 걸어 그 짧은 사이에 바뀐 줄도 건드리지 않는다(R11C-1)
   */
  const cancel = async (ids: string[]): Promise<void> => {
    if (!ids.length) return;
    const picked = all.filter((r) => ids.indexOf(r.id) >= 0);
    const s = picked.filter((r) => r.sent).length;
    const o = picked.length - s;
    const word = picked.filter((r) => r.sent).every(isSentRecord) ? '보낸 기록' : '기록';
    const again = p.cancelNote || (p.bulk ? '' : '표를 다시 저장하거나 다시 예약하면 다시 걸릴 수 있습니다.');
    const ok = o
      ? await ask(
          `보내기 전 ${p.what} ${o}건을 취소합니다. 취소한 예약은 가지 않습니다.` +
            (again ? `\n• ${again}` : '') +
            (s ? `\n• ${word} ${s}건은 목록에서 지웁니다(이미 간 채팅·채널 글은 Teams에 그대로 남습니다).` : ''),
          '예약 취소하기',
          { cancelText: '닫기' }
        )
      : await ask(`${p.what} ${word} ${s}건을 목록에서 지웁니다.\n• 이미 간 채팅·채널 글은 Teams에 그대로 남습니다.`, '지우기');
    if (!ok) return;
    setBusy(true);
    setMsg(undefined);
    let done = 0;
    let changed = 0;
    /** 보내기 전 줄인데 지우지 못함(R13C-1). 까닭별(R15U-5: 그사이 바뀜·다른 화면이 바꾸는 중·확인하지 못함) */
    const kept: KeptCounts = {};
    let total = picked.length;
    try {
      const re = recheckCancel(picked, await fresh(), !!p.bulk, serverNow());
      changed = re.changed;
      total = re.targets.length;
      for (const r of re.targets) {
        // 보내기 전 줄: 412는 '흐름이 한 번 못 보냄(아직 안 감)'일 수도 있어 다시 읽어 가리고, 안 갔으면 새 판으로 다시 지운다(R13C-1)
        if (!r.sent && own.cancel) {
          // 읽을 때의 내용도 넘겨, 그사이 다른 화면이 새로 고친 줄은 지우지 않는다(R14C-2)
          const c = await own.cancel(r.id, r.etag, r);
          if (c === 'removed') done++;
          else if (c === 'sent') changed++;
          else if (isKept(c)) kept[c] = (kept[c] || 0) + 1;
        } else if ((await own.remove(r.id, r.etag)) === false) changed++;
        else done++;
      }
      audit(p.feature, s && !o ? `${p.what} 보낸 기록 지우기` : `${p.what} 취소`, done, date);
      const nKept = keptTotal(kept);
      const keptText = nKept ? `${keptSentence(kept)} 목록을 다시 읽었으니 남은 것을 다시 골라 취소해 주세요.` : '';
      if (changed || re.gone || nKept)
        setMsg({
          ok: !changed && !nKept,
          // R15U-9: '지우기했습니다'가 아니라 '지웠습니다'
          text: `${done}건을 ${o ? '취소했습니다' : '지웠습니다'}.${changedText(changed, '건드리지 않았습니다')}${keptText}${re.gone ? ` ${re.gone}건은 이미 없었습니다.` : ''}`
        });
    } catch (e) {
      // 일부만 됐을 수 있다: 몇 건까지 됐는지 알리고 다시 읽는다(D-24)
      setMsg({
        ok: false,
        text: `${total}건 중 ${done}건만 ${o ? '취소하고' : '지우고'} 멈췄습니다(${friendlyError(e).replace(/[.。]+\s*$/, '')}). 목록을 다시 읽었으니 남은 것을 다시 골라 주세요.`
      });
    } finally {
      setBusy(false);
      loadRef.current();
    }
  };

  /**
   * 못 보낸 분께 다시 보내기: 다시 보낼 수 있는 못 보냄·안 감 줄만 같은 줄을 다시 예약(지난 시각이면 가까운 다음 10분, 날은 옮기지 않음).
   * 확인 창에서 '예'를 누른 뒤 목록을 다시 읽고 지금 시각으로 계획을 다시 세운다. 그사이 흐름이 보냈거나 같은 알림이 새로 걸린 줄은 빼고,
   * 읽은 판(If-Match)을 걸어 그 짧은 사이에 바뀐 줄도 건드리지 않는다(R11C-1·R11C-9)
   */
  const resend = async (): Promise<void> => {
    const at = serverNow();
    const plan = resendPlan(all, at);
    const list = plan.targets;
    // 단추를 그린 뒤 시각이 지나(밤 11시 50분·저녁 9시 등) 다시 보낼 줄이 없어지면 조용히 끝내지 않고 알린다(R17U-4)
    if (!list.length) {
      setMsg({ ok: false, text: "그사이 시각이 지나 다시 보낼 줄이 없어졌습니다. '🔄 새로 고침'을 눌러 다시 확인해 주세요." });
      return;
    }
    const plans = list.map((r) => ({ r, x: resendFields(r, at) }));
    const moved = plans.filter((x) => x.x.moved);
    const when = moved.length ? `${moved[0].x.date === isoDate(at) ? '오늘' : moved[0].x.date} ${moved[0].x.time}` : '';
    const ok = await ask(
      `못 보낸 ${p.what} ${list.length}건을 다시 예약합니다.` +
        (moved.length ? `\n• 예약 시각이 지난 ${moved.length}건은 가까운 다음 10분(${when})에 갑니다.` : '') +
        resendSkipText(plan.skipped) +
        '\n• 새 줄을 더하지 않고 같은 줄을 다시 예약하며, 그 줄의 실패 표시는 지워집니다.' +
        '\n• 자동 보내기가 왜 못 보냈는지(계정·채널 문제, 자동 보내기 꺼짐 등) 먼저 확인하지 않으면 다시 못 갈 수 있습니다.',
      '다시 보내기',
      { cancelText: '닫기' }
    );
    if (!ok) return;
    setBusy(true);
    setMsg(undefined);
    let done = 0;
    let changed = 0;
    let total = list.length;
    let whenNow = '';
    try {
      // 확인 창을 보는 사이 시간이 흐르고 흐름·다른 화면이 고쳤을 수 있어 다시 읽고 지금 시각으로 다시 세운다
      const at2 = serverNow();
      const re = recheckResend(
        list.map((r) => r.id),
        await fresh(),
        at2
      );
      changed = re.changed;
      total = re.targets.length;
      for (const r of re.targets) {
        const res = await own.resend(r, at2);
        if (res && res.changed) {
          changed++;
          continue;
        }
        done++;
        if (!whenNow && res && res.moved) whenNow = `${res.date === isoDate(at2) ? '오늘' : res.date} ${res.time}`;
      }
      audit(p.feature, `${p.what} 다시 보내기`, done, date);
      setMsg({
        ok: !changed,
        text: `못 보낸 ${done}건을 다시 예약했습니다.${done && whenNow ? ` 시각이 지난 줄은 ${whenNow}에 갑니다.` : ''}${changedText(changed, '다시 보내지 않았습니다')}`
      });
    } catch (e) {
      setMsg({ ok: false, text: `${total}건 중 ${done}건만 다시 예약하고 멈췄습니다(${friendlyError(e)}). 목록을 다시 읽었으니 남은 것을 확인해 주세요.` });
    } finally {
      setBusy(false);
      loadRef.current();
    }
  };

  const tag = (r: IRemindLogRow): React.ReactElement => {
    const s = logStatus(r, at0);
    // 다른 화면이 바꾸는 중(15분 안)은 정상인 몇 분이라 빨간 경고 모양으로 보이지 않는다(R16U-2)
    const warn = !s.busy && (s.state === 'failed' || s.state === 'missed');
    const cls = warn ? styles.roleFailed : s.state === 'sent' ? styles.roleHomeroom : '';
    return (
      <span className={`${styles.roleTag} ${cls}`}>
        {warn ? '⚠ ' : s.busy ? '⏳ ' : ''}
        {statusText(s)}
      </span>
    );
  };
  /** 상태 칸 아래 작은 글: 마우스를 올리지 않아도(터치 화면) 보이게(R11U-12) */
  const why = (r: IRemindLogRow): string => {
    const s = logStatus(r, at0);
    // 방금 잡힌 줄은 다른 화면이 일하는 몇 분 사이라 받는 분께 묻지 않게(R15U-5)
    if (s.busy) return busyText(r, skew);
    if (s.unsure)
      return `앱이 이 예약을 새 예약·지금 보내기로 바꾸다 멈춰 갔는지 알 수 없습니다. 받는 분께 확인해 주세요(다시 보내기에서 뺌). 확인한 뒤 ${UNSURE_WHERE}에서 골라 지웁니다.`;
    if (s.state === 'failed') return '관리자가 Power Automate 실행 기록에서 까닭을 볼 수 있습니다.';
    if (s.state === 'missed') return '자동 보내기가 보낸 기록이 없습니다.';
    if (s.failures) return `자동 보내기가 한 번 못 보냈습니다(${failReason(r.failed) || '실패'}). 곧 다시 보냅니다.`;
    // 예약 시각이 지난 뒤 걸거나 다시 건 줄만(R13U-4). 제때 건 줄은 설명 없이 '곧 감'
    if (s.due && setAfterTime(r)) return '예약 시각이 지난 뒤 걸거나 다시 걸어, 다음 자동 보내기 때 갑니다.';
    return '';
  };
  const Head = `h${p.level || 3}` as 'h3' | 'h4' | 'h5';
  const showTab = (k: LogTab): boolean => (k !== 'quiet' && k !== 'missed' && k !== 'unsure' && k !== 'busy') || counts[k] > 0 || tab === k;

  return (
    <div className={styles.section}>
      {askEl}
      <Head className={styles.h3}>{p.title || REMIND_LOG_TITLE}</Head>
      {!!p.subtitle && (
        <p className={styles.muted} style={{ margin: '0 0 6px' }}>
          {p.subtitle}
        </p>
      )}
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.warning} isMultiline onDismiss={() => setMsg(undefined)}>
          {msg.text}
        </MessageBar>
      )}
      <div className={styles.ccSummary} style={{ alignItems: 'flex-end' }}>
        <TextField label={p.dateLabel || '알림 날'} type="date" value={date} disabled={busy} onChange={(_, v) => setDate(v || '')} styles={{ root: { width: 170 } }} />
        <DefaultButton text="🔄 새로 고침" disabled={busy} onClick={load} />
        {p.canEdit && (
          <>
            <DefaultButton
              text={
                !pickedNow.length
                  ? '고른 것 취소'
                  : pickedSent && pickedOpen
                    ? `고른 ${pickedNow.length}건 취소·지우기`
                    : pickedSent
                      ? `고른 ${recWord} ${pickedSent}건 지우기`
                      : `고른 ${pickedOpen}건 취소`
              }
              disabled={busy || !pickedNow.length}
              onClick={() => cancel(pickedNow)}
            />
            <DefaultButton
              text={`못 보낸 분께 다시 보내기${failedIds.length ? `(${failedIds.length})` : ''}`}
              disabled={busy || !failedIds.length}
              onClick={() => resend().catch(() => undefined)}
            />
            {p.bulk && <DefaultButton text="이 날 예약 모두 취소" disabled={busy || !openIds.length} onClick={() => cancel(openIds)} />}
            {p.bulk && (
              <DefaultButton text={`보낸 기록 모두 지우기${sentIds.length ? `(${sentIds.length})` : ''}`} disabled={busy || !sentIds.length} onClick={() => cancel(sentIds)} />
            )}
          </>
        )}
      </div>
      {p.canEdit && (counts.failed > 0 || counts.missed > 0) && (
        <p className={styles.muted} style={{ margin: '2px 0 0' }}>
          &apos;못 보낸 분께 다시 보내기&apos;는 못 보냄·안 감 줄만 같은 줄을 다시 예약합니다(지난 시각이면 가까운 다음 10분). 알림 날이 지난 줄·같은 알림이 따로 있는 줄은 빼고 보냅니다.
        </p>
      )}
      <div className={styles.segment} role="group" aria-label="상태로 걸러 보기" style={{ margin: '4px 0 8px' }}>
        {LOG_TABS.filter((t) => showTab(t.key)).map((t) => (
          <button key={t.key} type="button" className={t.key === tab ? styles.segOn : ''} aria-pressed={t.key === tab} onClick={() => setTab(t.key)}>
            {t.text} {counts[t.key]}
          </button>
        ))}
      </div>
      {counts.missed > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          예약 시각이 지났는데 자동 보내기가 보낸 기록이 없는 {p.what} {counts.missed}건이 있습니다(&apos;안 감&apos;). 자동 보내기(Power Automate 흐름 &apos;예약 알림
          보내기&apos;)가 꺼졌거나 연결이 끊겼을 수 있으니 관리자에게 알려 주세요. 오늘 줄은 자동 보내기가 다시 돈 뒤 &apos;못 보낸 분께 다시 보내기&apos;로 다시 걸 수 있고, 알림 날이
          지난 줄은 다시 보내지 않습니다.
        </MessageBar>
      )}
      {/* 관리자 할 일(흐름 고치기)은 관리 화면(showKind)에서만 말하고, 선생님 화면은 한 줄로(13회차 R13U-7) */}
      {noSentAt && p.showKind && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline>
          예약 알림 목록에 아직 보낸 시각(SentAt) 열이 없어 &apos;실제 보낸 시각&apos;이 모두 —로 보입니다. 관리자가 ⚙️ 관리 › 알림·자동화를 한 번 열어 열을 만든 뒤, 흐름
          &apos;예약 알림 보내기&apos;의 &apos;보냄 = 예&apos; 항목 업데이트 뒤에 보낸 시각(SentAt)을 적는 항목 업데이트를 따로 넣어야 보입니다.
        </MessageBar>
      )}
      {noSentAt && !p.showKind && <p className={styles.muted}>실제 보낸 시각은 관리자가 설정을 마치면 보입니다(그 전에는 —).</p>}
      {rows === undefined && <Spinner size={SpinnerSize.small} label="예약을 읽는 중..." />}
      {typeof rows === 'string' && <MessageBar messageBarType={MessageBarType.warning}>예약을 읽지 못했습니다: {rows}</MessageBar>}
      {Array.isArray(rows) && !shown.length && (
        <p className={styles.muted}>{!date ? '날짜를 골라 주세요.' : all.length ? '이 분류에 해당하는 줄이 없습니다.' : `이 날 걸어 둔 ${p.what}이(가) 없습니다.`}</p>
      )}
      {shown.length > 0 && (
        <PagedRows rows={shown} label="예약 알림 쪽 번호" reset={`${date}|${tab}`} picked={p.canEdit ? (r) => pickedNow.indexOf(r.id) >= 0 : undefined}>
          {(rows) => (
            <div className={styles.tableWrap}>
              <table className={`${styles.table} ${styles.logTable}${p.canEdit ? ` ${styles.logEdit}` : ''}`}>
                <thead>
                  <tr>
                    {p.canEdit && (
                      <th style={{ width: 32 }}>
                        <Checkbox
                          ariaLabel="이 분류의 줄 모두 고르기(모든 쪽)"
                          checked={shownIds.length > 0 && shownIds.every((id) => pickedNow.indexOf(id) >= 0)}
                          onChange={(_, c) => setPicked((v) => (c ? v.filter((id) => shownIds.indexOf(id) < 0).concat(shownIds) : v.filter((id) => shownIds.indexOf(id) < 0)))}
                        />
                      </th>
                    )}
                    <th>받는 분</th>
                    {p.showKind && <th>종류</th>}
                    <th>예약 시각</th>
                    <th>실제 보낸 시각</th>
                    <th>상태</th>
                    <th>내용</th>
                  </tr>
                </thead>
                <tbody>
                  {rows.map((r) => (
                    <React.Fragment key={r.id}>
                      <tr>
                        {p.canEdit && (
                          <td className={styles.logPick}>
                            <Checkbox
                              ariaLabel={`${name(r)} 고르기`}
                              title={pickable(r) ? undefined : lockedTitle(r, at0, skew)}
                              disabled={!pickable(r)}
                              checked={pickedNow.indexOf(r.id) >= 0}
                              onChange={(_, c) => setPicked((v) => (c ? v.filter((y) => y !== r.id).concat(r.id) : v.filter((y) => y !== r.id)))}
                            />
                          </td>
                        )}
                        <td data-label="받는 분" className={styles.logWho}>
                          {name(r)}
                        </td>
                        {p.showKind && <td data-label="종류">{REMIND_KIND_LABEL[r.kind]}</td>}
                        <td data-label="예약 시각">{r.time}</td>
                        <td data-label="실제 보낸 시각">{sentAtLabel(r)}</td>
                        <td data-label="상태">
                          {tag(r)}
                          {why(r) && <div className={styles.muted} style={{ fontSize: 12 }}>{why(r)}</div>}
                        </td>
                        <td data-label="내용">
                          <button type="button" className={styles.dutyBtn} onClick={() => setOpen(open === r.id ? undefined : r.id)}>
                            {open === r.id ? '접기' : '메시지 보기'}
                          </button>
                        </td>
                      </tr>
                      {open === r.id && (
                        <tr className={styles.logMsgRow}>
                          <td colSpan={(p.canEdit ? 1 : 0) + (p.showKind ? 6 : 5)}>
                            <div className={styles.chatBubble}>
                              <div dangerouslySetInnerHTML={{ __html: safeChatHtml(r.message) }} />
                            </div>
                          </td>
                        </tr>
                      )}
                    </React.Fragment>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </PagedRows>
      )}
      {p.canEdit && skippedN > 0 && <p className={styles.muted}>{`못 보냄·안 감 가운데 ${skippedN}건은 다시 보내지 않습니다:${resendSkipText(rp.skipped).replace(/\n• /g, ' ')}`}</p>}
      <p className={styles.muted} style={{ marginTop: 6 }}>
        &apos;실제 보낸 시각&apos;은 자동 보내기가 보낸 시각을 적어 둔 줄만 보입니다(비면 —). 못 보냄은 자동 보내기가 3번 실패해 멈춘 줄입니다.
        {counts.quiet > 0 && " '보내지 않음'은 아침 알림 시각이 지난 뒤 올린 오늘 수업 변경이라 채팅은 보내지 않고 '오늘 한눈에'에만 보이게 적어 둔 줄입니다."}
        {p.canEdit && !p.bulk && ' 보낸 기록은 여기서 지우지 않습니다(지우면 같은 알림이 다시 걸릴 수 있어 고르는 칸이 꺼져 있음).'}
      </p>
    </div>
  );
}

/** 빼는 줄 모두 */
function skipTotal(k: ResendSkipCounts): number {
  return k.past + k.pastAhead + k.late + k.night + k.dup + k.unsure;
}

/** 다시 보내지 않는 줄 수를 확인 창 줄로(R10X-2·R10X-7·R10X-11·R11C-3·R11F-6) */
export function resendSkipText(k: Partial<ResendSkipCounts>): string {
  return (
    (k.past ? `\n• 알림 날이 지난 ${k.past}건은 지난 일이라 다시 보내지 않습니다.` : '') +
    (k.pastAhead
      ? `\n• 알림 날이 지난 ${k.pastAhead}건은 다시 보내지 않습니다(날을 옮기면 '내일·모레' 글이 어긋남). 당번 날은 아직이니 필요하면 안내 보내기의 '지금 보내기'로 알려 주세요.`
      : '') +
    (k.late ? `\n• 오늘 마지막 자동 보내기(밤 11시 50분)가 지나 ${k.late}건은 다시 보내지 않습니다(날을 옮기면 '오늘' 글이 내일 감).` : '') +
    (k.night ? `\n• 저녁 9시가 지나 오늘 아침·낮에 갈 알림 ${k.night}건은 다시 보내지 않습니다(밤늦게 가지 않게).` : '') +
    (k.dup ? `\n• 같은 분께 같은 알림이 따로 걸려 있거나 이미 간 ${k.dup}건은 두 번 가지 않게 다시 보내지 않습니다.` : '') +
    (k.unsure ? `\n• 앱이 바꾸다 멈춰 갔는지 알 수 없는 ${k.unsure}건은 다시 보내지 않습니다(받는 분께 확인한 뒤 필요하면 '지금 바로 보내기'로).` : '')
  );
}
