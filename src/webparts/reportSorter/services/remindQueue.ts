import { IAppConfig } from './config';
import { findRemindList } from './remindList';
import { Graph, GraphError, friendlyError, isStatus } from './graph';
import { CancelResult, IRowExpect, KEPT_SHORT, KeptWhy, cancelRow, claimedItem, ifMatchCall, outcomeUnknown, pauseBeforeReread, readRowNow, rowNowState, sameEtag } from './dutyRemind';
import { htmlToText, noticeLines } from './today';
import { isExamTitle } from './examProctor';
import { QUIET_SENT_AT, gaveUp } from './remindLog';
import { allNames } from './classify';
import { IProtectGone, IPrunedRemind, SPLIT_OK_TEXT, goneSourceKind, goneSourceText } from './classChange';

/** '예약 알림' 목록에 걸려 있는(아직 안 간) 수업 변경 당일 알림. 당번 알림은 지도 당번 화면에서 다룬다 */

export interface IQueued {
  id: string;
  date: string;
  email: string;
  name: string;
  sender: string;
  lines: string[];
  /** 원래 메시지(HTML). 같은 날 새 변경을 합칠 때 머리줄을 다시 읽는다 */
  message?: string;
  /** 흐름이 보내지 못했으면 그 표시(SendError) */
  failed?: string;
  /** 실패 횟수(Tries) */
  tries?: number;
  /** 흐름이 3번 실패해 멈춤(보냄=예로 바뀌었지만 실제로는 안 감). 한두 번 실패 뒤 간 것은 아님 */
  gaveUp?: boolean;
  /** 날짜가 지났는데 아직 안 간 알림(놓친 알림) */
  missed?: boolean;
  /** 같은 사람·같은 날 알림이 앞에 또 있음(두 번 갈 수 있음) */
  dup?: boolean;
  /** 이미 보낸 알림(keepSentOn 날짜만 읽음. 3회차 C3: 7:20 뒤 오늘 항목의 내용만 고칠 때) */
  sent?: boolean;
  /** 읽을 때의 판(eTag). 고치거나 지울 때 If-Match로 걸어 그사이 흐름이 보낸 줄을 덮어쓰지 않는다(12회차) */
  etag?: string;
}

export interface IRaw {
  id: string;
  eTag?: string;
  '@odata.etag'?: string;
  fields: {
    Title?: string;
    NotifyDate?: string;
    ToEmail?: string;
    Message?: string;
    Sent?: boolean;
    Sender?: string;
    SendError?: string;
    Tries?: number;
  };
}

/** 수업 변경 당일 알림이 아닌 줄(당번·당번사본·오늘 한눈에·연수증 독촉·시험 감독). 구분자 '|'까지 보고 가린다 */
export function isOtherReminder(title: string | undefined): boolean {
  const t = (title || '').trim();
  return /^(당번|당번사본|한눈에|연수)\|/.test(t) || isExamTitle(t);
}

/** 흐름이 3번 실패해 멈춘 줄인지(예약 확인·보낸 기록과 같은 규칙) */
const rawGaveUp = (x: IRaw): boolean =>
  gaveUp({ sent: !!x.fields.Sent, failed: (x.fields.SendError || '').trim() || undefined, tries: Number(x.fields.Tries) || undefined });

/** NotifyDate가 '2026-12-10T00:00:00Z'처럼 와도 날짜만 */
const dayOf = (v: string | undefined): string => (v || '').trim().slice(0, 10);

/**
 * 목록 줄 → 알림(다른 알림·이미 보낸 것은 뺌). 받는 사람 이름은 Title '김철수 2026-12-07'에서.
 * today를 주면 그보다 앞 날짜는 missed로 표시한다.
 * keepSentOn 날짜의 이미 보낸 알림은 빼지 않고 sent로 표시한다(3회차 C3).
 */
export function toQueued(items: IRaw[], today?: string, keepSentOn?: string): IQueued[] {
  const out = items
    // 보낸 것은 빼되, 흐름이 3번 실패해 멈춘 것(보냄 = 예 + 못 보냄 표시)은 안 간 알림으로 보여 준다.
    // 한두 번 실패한 뒤 간 것(실패 횟수 1~2 + 보냄 = 예)은 보낸 것(10회차 remindLog.gaveUp)
    .filter((x) => (!x.fields.Sent || rawGaveUp(x) || (!!keepSentOn && dayOf(x.fields.NotifyDate) === keepSentOn)) && !isOtherReminder(x.fields.Title))
    .map((x) => {
      const date = dayOf(x.fields.NotifyDate);
      const title = (x.fields.Title || '').trim();
      const name = title.replace(/\s*\d{4}-\d{2}-\d{2}(T[\d:.]+Z?)?$/, '').trim();
      const failed = (x.fields.SendError || '').trim();
      const q: IQueued = {
        id: x.id,
        date,
        email: x.fields.ToEmail || '',
        name: name || x.fields.ToEmail || '',
        sender: x.fields.Sender || '',
        lines: noticeLines(htmlToText(x.fields.Message || '')),
        message: x.fields.Message || ''
      };
      // '보내지 않음'(앱이 SentAt 열 없이 조용히 적은 줄, R11F-8)은 흐름의 실패 표시가 아니다
      if (failed && failed !== QUIET_SENT_AT) q.failed = failed;
      if (rawGaveUp(x)) q.gaveUp = true;
      else if (x.fields.Sent) q.sent = true;
      if (Number(x.fields.Tries)) q.tries = Number(x.fields.Tries);
      const etag = x.eTag || x['@odata.etag'];
      if (etag) q.etag = etag;
      if (today && date && date < today && !q.gaveUp) q.missed = true;
      return q;
    })
    .sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : a.name < b.name ? -1 : a.name > b.name ? 1 : a.id < b.id ? -1 : 1));
  const seen: { [k: string]: boolean } = {};
  out.forEach((q) => {
    if (q.sent) return;
    const k = `${q.email.toLowerCase()}|${q.date}`;
    if (seen[k]) q.dup = true;
    seen[k] = true;
  });
  return out;
}

/**
 * from~to 날짜(포함)에 수업 변경 당일 알림을 받았거나 걸린 분 메일(소문자, 한 번씩). 이미 보낸 줄·지난날 줄·멈춘 줄도 센다.
 * 받는 사람에서 끈 분이 그 주에 앞서 안내받았는지만 보는 읽기다(덜어 내기·고치기·보낸 날 판단은 pending을 그대로 쓴다)
 */
export function notifiedEmails(items: IRaw[], from: string, to: string): string[] {
  const out: string[] = [];
  items.forEach((x) => {
    const d = dayOf(x.fields.NotifyDate);
    const e = (x.fields.ToEmail || '').trim().toLowerCase();
    if (!e || d < from || d > to || isOtherReminder(x.fields.Title) || out.indexOf(e) >= 0) return;
    out.push(e);
  });
  return out;
}

/** 고치려던 알림을 그사이 흐름이 보냄(R13C-9) */
export const UPDATE_SENT_MSG = "그사이 자동 보내기가 앞 알림을 보내 고치지 않았습니다. '못 건 알림 다시 걸기'를 누르면 새 알림으로 겁니다.";
/** 고치려던 알림이 그사이 다른 화면에서 바뀜(아직 안 감, R13C-9) */
export const UPDATE_CHANGED_MSG = "그사이 다른 화면에서 이 알림이 바뀌어 고치지 않았습니다(아직 가지 않았습니다). '못 건 알림 다시 걸기'를 눌러 주세요.";
/**
 * 이번 엑셀에서 빠진 분의 알림에서 빠진 수업을 덜어 내려는데(prune) 그사이 흐름이 그 알림을 보냄(R19C-2). 다시 걸 알림이 없어
 * '못 건 알림 다시 걸기'로 고칠 수 없다: 빠진 수업이 적힌 알림이 갔을 수 있으니 직접 알리게 한다
 */
export const PRUNE_SENT_MSG =
  '그사이 자동 보내기가 앞 알림을 보내 이번 엑셀에서 빠진 수업을 덜어 내지 못했습니다. 빠진 수업이 적힌 알림이 이미 갔을 수 있으니 그분께 직접 알려 주세요.';

/** 지우려던 알림을 지우지 못함(아직 갈 수 있음, R13C-1). 문장으로 따로 쓸 때 */
export const REMOVE_KEPT_MSG = '그사이 바뀌어 지우지 못했습니다. 아직 갈 수 있으니 다시 지워 주세요';
/**
 * 같은 뜻의 괄호 안 짧은 판(R14U-3): '지우지 못한 알림(아직 갈 수 있음): 김OO(그사이 바뀜)'처럼 앞말과 겹치지 않게.
 * 까닭이 셋으로 나뉘어(R15U-5) 이것은 '그사이 바뀜'(changed) 판이다. 화면은 KEPT_SHORT[까닭]을 쓴다
 */
export const REMOVE_KEPT_SHORT = KEPT_SHORT.changed;
export { KEPT_SHORT };

/** 괄호 안에 넣을 까닭 글의 끝 마침표를 뗀다(R15U-4: '…주세요.).'처럼 문장부호가 겹치지 않게) */
export const noEndDot = (t: string): string => (t || '').trim().replace(/[.。]+\s*$/, '');

/** 못 건 알림 한 건(받는 분·날짜, 짧은 까닭 shortCause) */
export interface IFailedRemind {
  who: string;
  cause: string;
}

/**
 * 못 건 알림을 까닭별로 묶은 글(R18U-1). 같은 까닭은 한 번만 적어 앞 알림이 이미 간 분(다시 걸면 한 번 더 감)과 아직 안 간 분을
 * 가려 읽게 한다: '학생1 12/17(목), 학생3 12/18(금): 그사이 자동 보내기가 … 겁니다. 학생2 12/17(목): 오류 502.'
 * 까닭은 처음 나온 차례대로, 한 까닭에 이름은 max까지(넘으면 ' 외 n건')
 */
export function failedGroupText(list: IFailedRemind[], max = 10): string {
  const causes: string[] = [];
  list.forEach((x) => causes.indexOf(x.cause) < 0 && causes.push(x.cause));
  return causes
    .map((c) => `${allNames(list.filter((x) => x.cause === c).map((x) => x.who), '건', max)}: ${noEndDot(c)}.`)
    .join(' ');
}

/**
 * 까닭 글의 짧은 판(R16U-5: teamPickErrorText와 같은 방법). 괄호 안에 넣어도 괄호·마침표가 겹치지 않는다.
 *  - 앱이 쓴 한국어 안내(UPDATE_SENT_MSG '그사이 자동 보내기가 앞 알림을 보내…' 등, R17U-1)는 그대로(끝 마침표만 뗌): 다시 걸어도 되는지
 *    가리는 정보라 '오류 412'로 줄이지 않는다
 *  - 서버 원문만 있으면 상태 번호로('오류 502'). 권한(403)·요청 과다(429)는 뜻을 붙인다
 *  - 연결 끊김·시간 초과는 '연결이 끊겼거나 응답이 늦음', 그 밖은 friendlyError에서 끝 괄호·마침표를 뗀 글
 */
export function shortCause(e: unknown): string {
  const err = (e || {}) as { status?: number; code?: string; message?: string; fromServer?: boolean; throttled?: boolean };
  const st = typeof err.status === 'number' ? err.status : undefined;
  const msg = typeof err.message === 'string' ? err.message : '';
  if (st && st > 0 && !err.fromServer && /[가-힣]/.test(msg)) return noEndDot(msg);
  if (st === 403) return '권한 없음(오류 403)';
  if (st === 429 || err.throttled) return `요청이 많아 잠시 쉬어야 함(오류 ${st})`;
  if (st && st > 0) return `오류 ${st}`;
  if (st === 0 || err.code === 'timeout' || err.code === 'network') return '연결이 끊겼거나 응답이 늦음';
  return noEndDot(noEndDot(friendlyError(e)).replace(/\s*\([^()]*\)$/, ''));
}

/** 덜어 내기가 다른 화면이 그 알림을 바꿔 실패한 까닭(짧은 판, R20U-1) */
export const PRUNE_CHANGED_SHORT = '그사이 다른 화면에서 바뀜';
/** 덜어 낼 알림이 다시 읽은 예약 목록에 없음(R20U-2 참고: 그사이 갔거나 지워짐). 다시 할 것이 없어 직접 알리라고 한다 */
export const PRUNE_GONE_MSG = '빠진 수업을 덜어 내려던 알림이 예약 목록에 없습니다. 그사이 갔다면 빠진 수업이 적힌 알림이 갔을 수 있으니 그분께 직접 알려 주세요.';
/** 덜어 내기 실패 뒤 할 일(R20U-1). 까닭이 여럿이어도 한 번만 붙인다 */
export const PRUNE_AGAIN_MSG = "그대로 두면 그 수업이 적힌 알림이 가니 '못 건 알림 다시 걸기'를 눌러 주세요.";
/** 다시 할 덜어 내기에 오늘 알림이 있고 7:20이 지남(R21C-1): 다시 걸어도 아침 알림은 이미 갔을 수 있다 */
export const PRUNE_AGAIN_LATE_MSG = '오늘 알림은 아침 7시 30분에 이미 갔을 수 있으니 그분께 직접 알려 주세요.';
/**
 * 오늘 수업이 이번 엑셀에서 빠진 분이 그 수업을 이미 안내받음(7:20 뒤, R21C-1). 흐름이 보낸 오늘 알림이든 앱이 조용히 적은 줄(앞서 보낸
 * 채팅으로 받음)이든 같은 뜻으로(R22U-2). 지우지 않고(보낸 기록을 남김) 직접 알리라고 한다.
 * PRUNE_SENT_MSG(그사이 감)와 같은 뜻이라 같은 묶음(pruneFailed, 다시 하지 않음)에 넣는다
 */
export const PRUNE_TODAY_SENT_MSG = '오늘 알림이나 앞서 보낸 채팅으로 빠진 수업을 이미 안내받았습니다. 그분께 직접 알려 주세요.';
/** 이번 엑셀에 오늘 날짜가 아예 없는데 오늘 수업 변경을 이미 안내받은 분(R22F-1). 취소인지 알 수 없어 '취소됐으면' */
export const PRUNE_TODAY_GONE_MSG = '이번 엑셀에 없는 오늘 수업 변경을 오늘 알림이나 앞서 보낸 채팅으로 이미 안내받았습니다. 오늘 것이 취소됐으면 그분께 직접 알려 주세요.';
/** 다른 날 엑셀만 올린 것이면 할 일이 아님(R23C-1·R23F-1 참고 줄 끝) */
export const OTHER_DAY_OK_MSG = '다른 날 엑셀만 올린 것이면 그대로 두셔도 됩니다.';
/** 다른 엑셀로 나눠 올린 것이면 할 일이 아님(R23F-1 참고 줄 끝. 7:20 전 글 goneSourceRemindText와 같은 글) */
export const SPLIT_OK_MSG = SPLIT_OK_TEXT;
/**
 * 오늘 날짜는 이번 엑셀에 있는데 이미 간 줄의 수업변경 시간표 변경(선생님)이 이번 엑셀에 통째로 없음(R23F-1, R24C-1: 수업변경 시간표만).
 * 취소인지 알 수 없어 '취소됐으면'
 */
export const PRUNE_SRC_GONE_MSG = '이번 엑셀에 없는 수업 변경을 오늘 알림이나 앞서 보낸 채팅으로 이미 안내받았습니다. 그 수업 변경이 취소됐으면 그분께 직접 알려 주세요.';

/**
 * 이번 엑셀에서 빠진 분의 알림 고치기(prune)가 실패한 까닭(R19C-2). retry = '못 건 알림 다시 걸기'가 그 알림을 다시 읽어 다시 덜어 낸다
 * (그사이 다른 화면이 바꿈·연결 오류 등 아직 안 간 알림). 그사이 보낸 알림은 다시 할 것이 없어 retry가 아니고 직접 알리라고 한다
 */
export function pruneFailCause(e: unknown): { cause: string; retry: boolean } {
  const msg = e && typeof (e as { message?: unknown }).message === 'string' ? (e as { message: string }).message : '';
  if (msg === UPDATE_SENT_MSG) return { cause: noEndDot(PRUNE_SENT_MSG), retry: false };
  // R20U-1: 다른 화면이 바꿈도 짧은 까닭으로. 할 일('못 건 알림 다시 걸기')은 pruneFailText가 끝에 한 번만 붙인다
  if (msg === UPDATE_CHANGED_MSG) return { cause: PRUNE_CHANGED_SHORT, retry: true };
  return { cause: shortCause(e), retry: true };
}

/**
 * 이번 엑셀에서 빠진 분의 알림 덜어 내기(prune)에 실패한 알림 한 건(R20U-1: '못 건 알림'과 따로 센다).
 * retry = '못 건 알림 다시 걸기'가 다시 덜어 냄, key = remindKey(받는 분|날짜)
 */
export interface IPruneFail extends IFailedRemind {
  retry: boolean;
  key: string;
  /** 오늘 수업을 이미 안내받아 지우지 않음(R21C-1, retry 아님). 글은 '오늘 알림이나 앞서 보낸 채팅으로 … 이미 안내받은 n명(…)'으로 묶는다 */
  sentToday?: boolean;
  /** 이번 엑셀에 오늘 날짜가 아예 없음(R22F-1). '취소됐으면 직접 알려 주세요'로 따로 묶는다 */
  dayGone?: boolean;
  /** dayGone인데 고친 엑셀이라는 근거가 없음(R23C-1: 다음 날 엑셀만 올린 평소 작업일 수 있음) */
  otherDay?: boolean;
  /** 이번 엑셀에 통째로 없는 수업변경 시간표 변경('변경|이름', R23F-1·R24C-1) */
  srcGone?: string[];
  /** 참고 줄: 결과 막대를 경고로 올리지 않는다(R23C-1·R23F-1: 앱이 할 일인지 가릴 수 없어 '…이면 그대로 두셔도 됩니다') */
  note?: boolean;
  /** 그 알림의 빠진 줄에 (취소) 표시를 붙임(R22C-2: '오늘 한눈에'에 취소로 보임) */
  marked?: boolean;
}

/**
 * 오늘 수업이 이번 엑셀에서 빠진 분의 이미 간 오늘 알림 한 건(R21C-1: planReminders의 sentPruned) → 결과 줄.
 * why = dayGone(불린, 예전 모양) 또는 sentPruned 항목의 dayGone·otherDay·srcGone
 */
export function sentTodayFail(who: string, key: string, why?: boolean | { dayGone?: boolean; otherDay?: boolean; srcGone?: string[] }): IPruneFail {
  const w = typeof why === 'object' ? why : { dayGone: !!why };
  if (w.dayGone)
    return { who, cause: PRUNE_TODAY_GONE_MSG, retry: false, key, sentToday: true, dayGone: true, ...(w.otherDay ? { otherDay: true, note: true } : {}) };
  if (w.srcGone && w.srcGone.length) return { who, cause: PRUNE_SRC_GONE_MSG, retry: false, key, sentToday: true, srcGone: w.srcGone, note: true };
  return { who, cause: PRUNE_TODAY_SENT_MSG, retry: false, key, sentToday: true };
}

/** 결과 막대를 경고로 올릴 덜어 내기 줄이 있는지(R23C-1: 참고 줄만이면 경고가 아님) */
export function pruneWarns(list: IPruneFail[] | undefined): boolean {
  return !!list && list.some((x) => !x.note);
}

/**
 * 결과 막대를 경고로 올릴 '직접 알릴' 할 일: 덜어 내기로 지우거나 줄을 뺀 알림(앞서 보낸 채팅으로 안내받은 분께 취소를 알림), 받는 사람에서 끈
 * 분의 알림에 남은 취소된 수업·바뀌거나 새로 더해진 변경(아직 안 간 것은 그대로 두면 틀린 안내가 가고, 이미 간 것은 7:20 뒤와 같은 수위)
 */
export function tellWarns(r: { pruned?: unknown[]; protectGone?: unknown[] }): boolean {
  return !!(r.pruned && r.pruned.length) || !!(r.protectGone && r.protectGone.length);
}

/**
 * 덜어 내기 실패 글(R20U-1). '못 건 알림'(새로 걸 알림을 못 검)으로 읽히면 이번 엑셀에서 일부러 뺀 분이라 그냥 둘 수 있어
 * 무엇이 안 됐는지(빠진 수업이 그대로 적혀 있음)와 할 일을 함께 적는다. 다시 할 수 없는 것(그사이 감·목록에 없음)은 까닭 글 그대로.
 * splitOk = false면 srcGone 줄 끝의 '나눠 올린 것이면 그대로'를 뺀다(같은 막대의 아직 안 간 알림 줄 끝에 한 번만 나올 때)
 */
export function pruneFailText(list: IPruneFail[], max = 10, lateDay?: string, splitOk = true): string {
  const again = list.filter((x) => x.retry);
  const today = list.filter((x) => !x.retry && x.sentToday && !x.dayGone && !x.srcGone);
  const gone = list.filter((x) => !x.retry && x.sentToday && x.dayGone && !x.otherDay);
  const goneRef = list.filter((x) => !x.retry && x.sentToday && x.dayGone && x.otherDay);
  const src = list.filter((x) => !x.retry && x.sentToday && !x.dayGone && x.srcGone);
  const done = list.filter((x) => !x.retry && !x.sentToday);
  const parts: string[] = [];
  if (again.length) {
    // R21C-1: 7:20이 지났고 다시 할 것에 오늘 알림이 있으면 다시 걸어도 아침 알림은 이미 갔을 수 있다
    const late = !!lateDay && again.some((x) => x.key.split('|')[1] === lateDay);
    parts.push(`이번 엑셀에서 빠진 수업을 덜어 내지 못한 알림 ${again.length}건. ${failedGroupText(again, max)} ${PRUNE_AGAIN_MSG}${late ? ` ${PRUNE_AGAIN_LATE_MSG}` : ''}`);
  }
  if (today.length) {
    // R22U-2: 흐름이 보낸 오늘 알림과 앱이 조용히 적은 줄(앞서 보낸 채팅으로 받음) 모두에 맞는 글
    const marked = today.filter((x) => x.marked).length;
    const mark = !marked ? '' : marked === today.length ? " '오늘 한눈에'에는 그 수업을 (취소)로 표시했습니다." : ` 그 가운데 ${marked}명의 '오늘 한눈에'에는 그 수업을 (취소)로 표시했습니다.`;
    parts.push(`오늘 알림이나 앞서 보낸 채팅으로 빠진 수업을 이미 안내받은 ${today.length}명(${allNames(today.map((x) => x.who), '명', max)}): 그분께 직접 알려 주세요.${mark}`);
  }
  const goneText = (g: IPruneFail[]): string =>
    `이번 엑셀에 없는 오늘 수업 변경을 오늘 알림이나 앞서 보낸 채팅으로 이미 안내받은 ${g.length}명(${allNames(g.map((x) => x.who), '명', max)}): 오늘 것이 취소됐으면 그분께 직접 알려 주세요.`;
  if (gone.length) parts.push(goneText(gone));
  // R23C-1: 고친 엑셀이라는 근거가 없으면 참고로(다음 날 엑셀만 올린 평소 작업이면 할 일이 아님)
  if (goneRef.length) parts.push(`${goneText(goneRef)} ${OTHER_DAY_OK_MSG}`);
  if (src.length) {
    // R23F-1: 오늘 날짜는 있는데 그 수업 변경이 이번 엑셀에 통째로 없음(R24C-1: 수업변경 시간표만)
    const keys: string[] = [];
    src.forEach((x) => (x.srcGone || []).forEach((k) => keys.indexOf(k) < 0 && keys.push(k)));
    parts.push(
      `이번 엑셀에 없는 ${goneSourceText(keys)}의 오늘 수업 변경을 오늘 알림이나 앞서 보낸 채팅으로 이미 안내받은 ${src.length}명(${allNames(src.map((x) => x.who), '명', max)}): 그 ${goneSourceKind(keys)}이 취소됐으면 그분께 직접 알려 주세요.${splitOk ? ` ${SPLIT_OK_MSG}` : ''}`
    );
  }
  if (done.length) parts.push(failedGroupText(done, max));
  return parts.join(' ');
}

/** 결과 막대에 보일 것(이번 것이나 이어 갈 할 일)이 있는지(빈 결과로 막대를 띄우지 않게, 이어 갈 할 일은 잃지 않게) */
export function remindHasNews(r: IRemindCarry & { pruneAlready?: number }): boolean {
  return (
    !!(r.stale && r.stale.length) ||
    !!(r.goneSrc && r.goneSrc.length) ||
    !!(r.protectGone && r.protectGone.length) ||
    !!(r.pruned && r.pruned.length) ||
    !!r.pruneAlready ||
    !!(r.pruneFailed && r.pruneFailed.length) ||
    !!(r.notRemoved && r.notRemoved.length) ||
    !!r.sentBefore
  );
}

/** 다시 걸기가 다시 하지 않는 앞 결과의 할 일(R20U-2): 다시 걸기 결과에 이어 붙여 사라지지 않게 */
export interface IRemindCarry {
  /** 지우려던 알림을 그사이 자동 보내기가 이미 보냄(받은 분께 알려야 함) */
  sentBefore?: number;
  /** 지우지 못한 알림(아직 갈 수 있음·확인 못 함) */
  notRemoved?: INotRemoved[];
  /** 이 엑셀에 없는 날의 예전 알림 */
  stale?: { name: string; date: string }[];
  /** 이번 엑셀에 없는 수업 변경의 아직 안 간 예약 알림(R23F-1, 참고. 수업변경 시간표만 R24C-1, mixed = 다른 수업 안내도 적힘 R24U-2) */
  goneSrc?: { name: string; date: string; from: string[]; mixed?: boolean }[];
  /** 받는 사람에서 끈 분의 알림에 남은 취소된 수업(쓰기 없음, 알리기만) */
  protectGone?: IProtectGone[];
  /** 덜어 내기로 지우거나 그 수업 줄만 뺀 알림(받는 분께 직접 알릴 할 일이 남음) */
  pruned?: IPrunedRemind[];
  /** 덜어 내기 실패 전부(다시 할 것은 이름을 찾는 데만 쓰고, 다시 하지 않는 것은 그대로 이어 붙임) */
  pruneFailed?: IPruneFail[];
}

/** 앞 결과에서 이어 갈 할 일(R20U-2) */
export function remindCarry(prev: IRemindCarry | undefined): IRemindCarry {
  if (!prev) return {};
  const c: IRemindCarry = {};
  if (prev.sentBefore) c.sentBefore = prev.sentBefore;
  if (prev.notRemoved && prev.notRemoved.length) c.notRemoved = prev.notRemoved;
  if (prev.stale && prev.stale.length) c.stale = prev.stale;
  if (prev.goneSrc && prev.goneSrc.length) c.goneSrc = prev.goneSrc;
  if (prev.protectGone && prev.protectGone.length) c.protectGone = prev.protectGone;
  if (prev.pruned && prev.pruned.length) c.pruned = prev.pruned;
  if (prev.pruneFailed && prev.pruneFailed.length) c.pruneFailed = prev.pruneFailed;
  return c;
}

/**
 * 다시 걸기 결과(next)에 앞 결과의 할 일(carry)을 이어 붙인다(R20U-2). 다시 걸기로 해결된 줄만 빠진다:
 *  - 지우려다 이미 보냄·지우지 못함: 다시 걸기는 이 알림을 다시 다루지 않으므로(덜어 내기 열쇠와 겹치지 않음) 더한다
 *  - 이 엑셀에 없는 날 예전 알림·이번 엑셀에 없는 수업 변경의 예약 알림: 다시 걸기가 새로 셌으면(처음처럼 다시 함) 그것을, 아니면 앞의 것
 *  - 덜어 내기 실패: 다시 하지 않는 것(그사이 감)은 그대로. 다시 한 것은 이번 결과만(된 것은 빠지고 또 실패한 것은 새로 들어감).
 *    다시 걸기가 쓰기 전에 멈췄으면(error) 아무것도 하지 못했으니 앞의 것 모두
 */
export function withCarry<T extends IRemindCarry & { error?: string }>(next: T, carry: IRemindCarry | undefined): T {
  if (!carry) return next;
  const out: T = { ...next };
  const sent = (next.sentBefore || 0) + (carry.sentBefore || 0);
  if (sent) out.sentBefore = sent;
  const nr = [...(carry.notRemoved || []), ...(next.notRemoved || [])];
  if (nr.length) out.notRemoved = nr;
  const stale = next.stale && next.stale.length ? next.stale : carry.stale;
  if (stale && stale.length) out.stale = stale;
  const goneSrc = next.goneSrc && next.goneSrc.length ? next.goneSrc : carry.goneSrc;
  if (goneSrc && goneSrc.length) out.goneSrc = goneSrc;
  const protectGone = next.protectGone && next.protectGone.length ? next.protectGone : carry.protectGone;
  if (protectGone && protectGone.length) out.protectGone = protectGone;
  // 덜어 낸 알림은 이미 쓴 것이라 앞의 것과 이번 것을 모두(같은 알림은 한 번)
  const pruned = [...(carry.pruned || []), ...(next.pruned || []).filter((x) => !(carry.pruned || []).some((y) => y.name === x.name && y.date === x.date))];
  if (pruned.length) out.pruned = pruned;
  const mine = next.pruneFailed || [];
  const kept = (carry.pruneFailed || []).filter((x) => (next.error || !x.retry) && !mine.some((y) => y.key === x.key));
  const pf = [...kept, ...mine];
  if (pf.length) out.pruneFailed = pf;
  return out;
}

/** 지우지 못한 알림 한 줄(R15U-4·R15U-5): 누구(이름·날짜), 까닭, 예외로 끝났으면 그 까닭(shortCause 짧은 판) */
export interface INotRemoved {
  who: string;
  why: KeptWhy;
  err?: string;
}

/**
 * 지우지 못한 알림을 두 무리로(R15U-4): 아직 갈 수 있는 알림(그사이 바뀜·다른 화면이 바꾸는 중)과
 * 지웠는지 확인하지 못한 알림(예외·결과 모름: 실제로는 지워졌을 수도 있어 '아직 갈 수 있음'으로 단정하지 않음).
 * R16U-5: 이름 뒤 까닭은 괄호가 아니라 가운뎃점('김OO 12월 16일(화) · 그사이 바뀜')으로 붙여 날짜 괄호와 겹치지 않게 하고,
 * 확인 못 한 까닭은 마지막 이름에 붙이지 않고 unreadCause로 따로 돌려 화면이 수 바로 뒤에 둔다.
 * 이름은 max(10)개까지 + ' 외 n건'(R15U-11). 문장은 화면마다 붙인다
 */
export function notRemovedGroups(
  list: INotRemoved[],
  max = 10
): { kept: number; keptNames: string; unread: number; unreadNames: string; unreadCause: string } {
  const kept = list.filter((x) => x.why !== 'unread');
  const unread = list.filter((x) => x.why === 'unread');
  const errs = unread
    .map((x) => noEndDot(x.err || ''))
    .filter((v, i, a) => !!v && a.indexOf(v) === i);
  return {
    kept: kept.length,
    keptNames: allNames(kept.map((x) => `${x.who} · ${KEPT_SHORT[x.why]}`), '건', max),
    unread: unread.length,
    unreadNames: allNames(unread.map((x) => x.who), '건', max),
    unreadCause: errs.join(' / ')
  };
}

/** '지웠는지 확인하지 못한 알림 2건(까닭: 오류 502)'의 괄호 부분(R16U-5). 까닭을 모르면 빈 글 */
export const unreadCauseText = (cause: string): string => (cause ? `(까닭: ${cause})` : '');

export class RemindQueue {
  private ref: { siteId: string; listId: string; webUrl: string } | undefined;

  constructor(private graph: Graph, private cfg: IAppConfig) {}

  /** 목록이 없으면 undefined */
  private async list(): Promise<{ siteId: string; listId: string; webUrl: string } | undefined> {
    if (this.ref) return this.ref;
    const siteId = await this.graph.getSiteId(this.cfg.siteUrl);
    const l = await findRemindList(this.graph, siteId, this.cfg);
    if (!l) return undefined;
    this.ref = { siteId, listId: l.id, webUrl: l.webUrl };
    return this.ref;
  }

  public async webUrl(): Promise<string | undefined> {
    const l = await this.list();
    return l && l.webUrl;
  }

  private async all(first: string): Promise<IRaw[]> {
    const out: IRaw[] = [];
    let url: string | undefined = first;
    while (url) {
      const r: { value: IRaw[]; '@odata.nextLink'?: string } = await this.graph.call('GET', url, undefined, {
        Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly'
      });
      out.push(...r.value);
      url = r['@odata.nextLink'];
    }
    return out;
  }

  /**
   * from 날짜(포함)부터 아직 안 간 수업 변경 알림.
   * pastDays를 주면 그만큼 지난 날의 안 간 알림도 missed 표시로 함께 돌려준다.
   * keepSentOn 날짜는 이미 보낸 알림도 sent 표시로 돌려준다(7:20 뒤 오늘 항목 고치기).
   */
  /** 마지막 pending이 날짜로 거르지 못해 목록 전체를 읽었는지('알림 날' 열 인덱스가 없을 때) */
  public readAll = false;

  public async pending(from: string, pastDays = 0, keepSentOn?: string): Promise<IQueued[]> {
    const since = pastDays > 0 ? shiftDay(from, -pastDays) : from;
    const raw = await this.readSince(since);
    return toQueued(
      raw.filter((x) => dayOf(x.fields.NotifyDate) >= since),
      from,
      keepSentOn
    );
  }

  /** from~to에 수업 변경 알림을 받았거나 걸린 분 메일(notifiedEmails, 보낸 줄 포함). 읽기만 한다 */
  public async notifiedIn(from: string, to: string): Promise<string[]> {
    return notifiedEmails(await this.readSince(from, ',Sent'), from, to);
  }

  /** since 날짜(포함)부터의 목록 줄. 날짜로 거르지 못하는 목록이면 모두 읽는다(readAll) */
  private async readSince(since: string, cols = ',Message,Sent,Sender,SendError,Tries'): Promise<IRaw[]> {
    const l = await this.list();
    if (!l) return [];
    const base = `/sites/${l.siteId}/lists/${l.listId}/items?$expand=fields($select=Title,NotifyDate,ToEmail${cols})&$top=500`;
    try {
      const raw = await this.all(`${base}&$filter=fields/NotifyDate ge '${since}'`);
      this.readAll = false;
      return raw;
    } catch {
      // 비교 거르기가 안 되는 목록이면 모두 읽어 앱에서 거른다. 해가 지나 목록이 커지면 느려지므로 화면에서 알린다(D-37)
      const raw = await this.all(base);
      this.readAll = true;
      return raw;
    }
  }

  /**
   * 이미 걸린 알림의 내용 바꾸기(같은 사람·같은 날 알림을 다시 걸 때 새로 더하지 않고 고친다).
   * etag(읽은 판)를 주면 If-Match로 건다: 읽은 뒤 흐름이 그 알림을 보냈으면 보낸 줄에 새 내용을 덮어써 새 변경이 영영 안 가게 되므로
   * 고치지 않는다(12회차). 412는 '보냈다'만이 아니라 '흐름이 한 번 못 보내 실패 횟수만 올렸다(아직 안 감)'일 수도 있어(R13C-9)
   * 다시 읽어 가린다.
   *  - 보냄: '다시 시도하면 새 알림으로 건다'는 오류(화면은 그분을 실패로 보이고 다시 시도로 새로 건다)
   *  - 아직 안 감이고 내용(before = 읽을 때의 Message)이 그대로면(흐름이 실패 표시만 고침) 새 판으로 한 번 더 고친다
   *  - 그 밖(다른 화면이 내용을 바꿈·바꾸는 중): '그사이 바뀌어 고치지 않았다, 다시 시도해 달라'는 오류
   * 결과를 모르는 실패(5xx·끊김·시간 초과, R14C-1)는 잠깐 쉬고 다시 읽어: 판이 그대로면 닿지 않은 것이라 다시 고치고, 이미 새 내용이면 고친 것으로 본다.
   * 그 뒤 다시 고치기가 412여도 앞 고치기가 늦게 적용됐을 수 있어(R15C-1) 새 내용이 들어 있으면 고친 것으로 본다('그사이 바뀜'으로 잘못 알리지 않게).
   * 다시 읽지 못하면 처음 오류를 그대로 던진다. 결과 모름만 이어지면 그 오류를 던진다(R15C-2)
   */
  public async update(id: string, fields: Record<string, unknown>, etag?: string, before?: string): Promise<void> {
    const l = await this.list();
    if (!l) throw new Error('예약 알림 목록을 찾지 못했습니다.');
    const item = `/sites/${l.siteId}/lists/${l.listId}/items/${id}`;
    let tag = etag;
    /** 앞 바퀴의 고치기가 결과를 모르게 끝남(R15C-1) */
    let mayHave = false;
    let lastUnknown: unknown;
    for (let i = 0; i < 3; i++) {
      let unknown: unknown;
      try {
        await ifMatchCall(this.graph, item, tag, (h, o) => this.graph.call('PATCH', `${item}/fields`, fields, h, undefined, undefined, o));
        return;
      } catch (e) {
        if (tag && outcomeUnknown(e)) {
          unknown = e;
          mayHave = true;
        } else {
          if (!tag || !(isStatus(e, 412) || isStatus(e, 404))) throw e;
          if (isStatus(e, 404)) throw new GraphError(412, UPDATE_SENT_MSG);
        }
      }
      lastUnknown = unknown;
      if (unknown) await pauseBeforeReread();
      let now: Awaited<ReturnType<typeof readRowNow>>;
      try {
        now = await readRowNow(this.graph, item);
      } catch {
        if (unknown) throw unknown;
        throw new GraphError(412, UPDATE_CHANGED_MSG);
      }
      if (now === 'gone') throw new GraphError(412, UPDATE_SENT_MSG);
      // 판이 그대로면 고치기가 닿지 않았다: 같은 판으로 다시
      if (unknown && sameEtag(now.etag, tag)) continue;
      lastUnknown = undefined;
      // 앞 고치기가 늦게라도 닿았을 수 있으면, 새 내용이 들어 있을 때 내가 고친 것(그 뒤 흐름이 새 내용으로 보냈어도 고친 것)
      if (mayHave && typeof fields.Message === 'string' && now.message === fields.Message && rowNowState(now) !== 'claimed') return;
      const st = rowNowState(now);
      if (st === 'sent') throw new GraphError(412, UPDATE_SENT_MSG);
      if (st === 'claimed' || !now.etag || before === undefined || (now.message || '') !== before) throw new GraphError(412, UPDATE_CHANGED_MSG);
      // 판이 바뀌었고 새 내용이 아니다: 앞 고치기(옛 판)는 더는 적용될 수 없다
      mayHave = false;
      tag = now.etag;
    }
    if (lastUnknown) throw lastUnknown;
    throw new GraphError(412, UPDATE_CHANGED_MSG);
  }

  /**
   * 이미 간(보냄 = 예) 오늘 알림의 메시지만 고친다(R22C-2: 빠진 줄에 (취소) 표시). 보냄·보낸 시각·못 보냄·실패 횟수는 보내지 않는다:
   * 흐름은 '오늘·안 보냄'(Sent eq 0) 줄만 집으므로 보냄 = 예 그대로인 줄은 다시 가지 않는다.
   * 다시 가지 않음을 지키려고 읽은 판(etag)이 있어야만 쓰고(없으면 쓰지 않음), 앱이 바꾸는 중인 줄(CLAIM_MARK)은 건드리지 않는다.
   * 412면 다시 읽어: 여전히 보냄이고 내용이 읽을 때(before) 그대로면(흐름이 보낸 시각만 적음 등) 새 판으로 다시 쓴다. 그사이 다시 걸려
   * 안 감이 됐거나(이 표시가 담긴 글이 갈 수 있음) 내용이 바뀌었거나 없어졌으면 쓰지 않는다(false).
   * 결과를 모르는 실패는 잠깐 쉬고 다시 읽어 판이 그대로면 다시, 새 메시지가 들어 있으면 쓴 것으로 본다. 표시했으면 true.
   * 다시 읽지 못하거나 412·404·결과 모름 밖의 오류는 던진다(부른 쪽은 표시 없이 '직접 알려 주세요'만 남김)
   */
  public async markSent(id: string, message: string, etag: string | undefined, before: string | undefined, failed?: string): Promise<boolean> {
    if (!etag || before === undefined || claimedItem({ sent: true, failed })) return false;
    const l = await this.list();
    if (!l) return false;
    const item = `/sites/${l.siteId}/lists/${l.listId}/items/${id}`;
    let tag = etag;
    let lastUnknown: unknown;
    for (let i = 0; i < 3; i++) {
      let unknown: unknown;
      try {
        await ifMatchCall(this.graph, item, tag, (h, o) => this.graph.call('PATCH', `${item}/fields`, { Message: message }, h, undefined, undefined, o));
        return true;
      } catch (e) {
        if (isStatus(e, 404)) return false;
        if (outcomeUnknown(e)) unknown = e;
        else if (!isStatus(e, 412)) throw e;
      }
      lastUnknown = unknown;
      if (unknown) await pauseBeforeReread();
      let now: Awaited<ReturnType<typeof readRowNow>>;
      try {
        now = await readRowNow(this.graph, item);
      } catch (e) {
        throw unknown || e;
      }
      if (now === 'gone') return false;
      if (unknown && sameEtag(now.etag, tag)) continue;
      lastUnknown = undefined;
      if (now.message === message) return true;
      if (rowNowState(now) !== 'sent' || (now.message || '') !== before || !now.etag) return false;
      tag = now.etag;
    }
    if (lastUnknown) throw lastUnknown;
    return false;
  }

  /**
   * 지우기(R13C-1). 읽은 판(etag)을 주면 If-Match로 걸고, 412면 다시 읽어
   * 흐름이 보냈으면 'sent'(보낸 기록은 지우지 않음: 옛 내용은 이미 갔다), 아직 안 갔으면(실패 횟수만 올라감) 새 판으로 다시 지운다.
   * 그래도 못 지우면 까닭('changed'·'busy'·'unread', 아직 갈 수 있음: 화면이 KEPT_SHORT로 알린다). 이미 없으면(흐름·다른 담당자가 먼저 지움) 'removed'
   */
  public async remove(id: string, etag?: string, expect?: IRowExpect): Promise<CancelResult> {
    const l = await this.list();
    if (!l) return 'removed';
    return cancelRow(this.graph, `/sites/${l.siteId}/lists/${l.listId}/items/${id}`, etag, expect);
  }
}

/** 'YYYY-MM-DD'에서 n일 앞뒤 */
function shiftDay(day: string, n: number): string {
  const [y, m, d] = day.split('-').map(Number);
  const t = new Date(y, m - 1, d + n);
  const p = (v: number): string => (v < 10 ? `0${v}` : String(v));
  return `${t.getFullYear()}-${p(t.getMonth() + 1)}-${p(t.getDate())}`;
}
