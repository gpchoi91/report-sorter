import { AUTO_BY, IDutyKind, addDays, dayLabel, dowOf } from './dutyBase';
import type { IDutyRequest } from './duty';

/** 지도 당번 채팅 문구(duty.ts에서 나눔. duty.ts가 그대로 다시 내보낸다) */

function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function nl(s: string): string {
  return esc(s).replace(/\n/g, '<br>');
}

function linkLine(appName: string, link?: string, text?: string): string {
  return link ? `<p><a href="${esc(link)}">${esc(text || `${appName}에서 열기`)}</a></p>` : '';
}

const FOOT = '<p style="color:#888">이 메시지는 자동으로 보냈습니다.</p>';

function slotText(slot: string, desc?: string): string {
  return `${esc(slot)}${desc ? ` <span style="color:#666">— ${esc(desc)}</span>` : ''}`;
}

/** 변경 요청 → 담당자에게 */
export function requestHtml(r: Pick<IDutyRequest, 'kind' | 'date' | 'slot' | 'from' | 'to' | 'swapDate' | 'reason'>, o: { appName: string; appLink?: string }): string {
  const what = r.to
    ? r.swapDate
      ? `${esc(r.to)} 선생님의 ${esc(dayLabel(r.swapDate))} 당번과 맞바꾸기`
      : `${esc(r.to)} 선생님이 대신 서기`
    : '바꿀 선생님은 담당자가 정함';
  return (
    `<p>📋 <b>[지도 당번 변경 요청]</b> ${esc(r.from)} 선생님이 변경을 요청했습니다.</p>` +
    `<p>• 당번: <b>${esc(dayLabel(r.date))} ${esc(r.kind)} (${esc(r.slot)})</b><br>• 바꾸는 방법: ${what}` +
    (r.reason ? `<br>• 사유: ${nl(r.reason)}` : '') +
    '</p>' +
    linkLine(o.appName, o.appLink, '앱에서 수락·거절하기') +
    FOOT
  );
}

/** 수락·거절 결과 → 요청한 선생님(과 바꿀 선생님)에게 */
export function decisionHtml(
  r: Pick<IDutyRequest, 'kind' | 'date' | 'slot' | 'from' | 'to' | 'swapDate'>,
  o: { accept: boolean; by: string; answer?: string; forTo?: boolean; appName: string; appLink?: string }
): string {
  const auto = o.by === AUTO_BY && o.accept;
  const title = o.accept ? (auto ? '✅ <b>[지도 당번 변경 자동 허락]</b>' : '✅ <b>[지도 당번 변경 수락]</b>') : '↩️ <b>[지도 당번 변경 거절]</b>';
  const duty = `${esc(dayLabel(r.date))} ${esc(r.kind)} (${esc(r.slot)})`;
  let body: string;
  if (!o.accept) body = `${duty} 변경 요청이 받아들여지지 않아 당번은 그대로입니다.`;
  else if (o.forTo)
    body = r.swapDate
      ? `${esc(r.from)} 선생님과 당번을 맞바꿨습니다. 이제 <b>${duty}</b>에 서 주시고, ${esc(dayLabel(r.swapDate))} 당번은 ${esc(r.from)} 선생님이 섭니다.`
      : `${esc(r.from)} 선생님 대신 <b>${duty}</b>에 서 주시게 되었습니다.`;
  else
    body = r.swapDate
      ? `${duty} 당번을 ${esc(r.to)} 선생님과 맞바꿨습니다. 대신 <b>${esc(dayLabel(r.swapDate))}</b>에 서 주세요.`
      : `${duty} 당번을 ${esc(r.to)} 선생님이 대신 섭니다.`;
  return (
    `<p>${title}</p><p>${body}</p>` +
    (auto
      ? `<p>${o.answer ? `${nl(o.answer)}<br/>` : ''}처리: 자동 허락</p>`
      : o.by === AUTO_BY
        ? `<p>${o.answer ? nl(o.answer) : ''}</p>`
        : o.answer
        ? `<p>담당 ${esc(o.by)} 선생님: ${nl(o.answer)}</p>`
        : `<p>처리: ${esc(o.by)} 선생님</p>`) +
    linkLine(o.appName, o.appLink, '내 당번 보기') +
    FOOT
  );
}

/** 자동 허락으로 바뀐 내용을 담당자에게 참고로 */
export function autoInfoHtml(r: Pick<IDutyRequest, 'kind' | 'date' | 'slot' | 'from' | 'to' | 'swapDate'>, o: { appName: string; appLink?: string }): string {
  const what = r.swapDate
    ? `${esc(r.from)} 선생님 ${esc(dayLabel(r.date))} (${esc(r.slot)}) ↔ ${esc(r.to)} 선생님 ${esc(dayLabel(r.swapDate))} 맞바꾸기`
    : `${esc(dayLabel(r.date))} (${esc(r.slot)}) ${esc(r.from)} 선생님 대신 ${esc(r.to)} 선생님`;
  return `<p>ℹ️ <b>[${esc(r.kind)} 변경 자동 허락]</b></p><p>${what}</p><p>자동 허락이 켜져 있어 담당자 확인 없이 반영했습니다. 따로 처리할 일은 없습니다(참고용).</p>${linkLine(o.appName, o.appLink, '변경 요청 보기')}${FOOT}`;
}

/**
 * 예약 알림이 가는 날(notifyDate)에서 본 당번 날: 같은 날이면 '오늘', 다음 날이면 '내일(토)', 그 밖에는 '12월 19일(토)'.
 * 주말 당번의 '당일 아침' 알림은 앞 평일로 당겨 가므로 '오늘'이라 쓰면 안 된다(R2F-4)
 */
export function dutyWhen(date: string, notifyDate?: string): string {
  if (!notifyDate || notifyDate.slice(0, 10) === date) return '오늘';
  if (addDays(notifyDate.slice(0, 10), 1) === date) return `내일(${dowOf(date)})`;
  return dayLabel(date);
}

export interface INoticeLine {
  date: string;
  slot: string;
  desc?: string;
}

/** 당번 안내 → 당번 선생님에게(지금 보내기·예약 알림) */
export function noticeHtml(o: {
  kind: IDutyKind;
  name: string;
  duties: INoticeLine[];
  notice: string;
  by: string;
  appName: string;
  appLink?: string;
  /** 예약 알림: 당번 날까지 남은 평일 수(0 = 당일 아침) */
  before?: number;
  /** 예약 알림이 실제로 가는 날. 주말 당번 '당일 아침' 알림은 앞 평일로 당겨져 당번 날과 다르다(R2F-4) */
  notifyDate?: string;
}): string {
  const lines = o.duties.map((d) => `• <b>${esc(dayLabel(d.date))}</b> ${slotText(d.slot, d.desc)}`).join('<br>');
  // 당일 아침 알림인데 당번 날보다 앞서 가면(주말 당번) '오늘'이 아니라 실제 당번 날로 적는다
  const today = o.before === 0 && dutyWhen(o.duties[0].date, o.notifyDate) === '오늘';
  const head =
    o.before === undefined
      ? `${esc(o.name)} 선생님, ${esc(o.kind.name)} 당번 일정입니다.`
      : today
        ? `${esc(o.name)} 선생님, 오늘 ${esc(o.kind.name)} 당번입니다.`
        : o.before === 0
          ? `${esc(o.name)} 선생님, ${esc(dutyWhen(o.duties[0].date, o.notifyDate))} ${esc(o.kind.name)} 당번입니다.`
          : `${esc(o.name)} 선생님, ${esc(dayLabel(o.duties[0].date))} ${esc(o.kind.name)} 당번입니다.`;
  const tag = today ? '오늘 당번' : o.before !== undefined ? '당번 미리 알림' : '당번 안내';
  return (
    `<p>${o.kind.icon} <b>[${esc(o.kind.name)} ${tag}]</b> ${head}</p>` +
    `<p>${lines}</p>` +
    (o.notice.trim() ? `<p>${nl(o.notice.trim())}</p>` : '') +
    `<p style="color:#666">문의: ${esc(o.by)} 선생님</p>` +
    linkLine(o.appName, o.appLink, '내 당번 보기·변경 요청') +
    FOOT
  );
}

/** 예약 알림 사본 → 담당자에게(그날 그 지도 당번 전체) */
export function copyHtml(o: {
  kind: IDutyKind;
  date: string;
  entries: { slot: string; name: string; desc?: string }[];
  notice: string;
  before: number;
  appName: string;
  appLink?: string;
  /** 예약 알림이 실제로 가는 날(주말 당번 당일 알림은 앞 평일, R2F-4) */
  notifyDate?: string;
}): string {
  const when = o.before === 0 ? dutyWhen(o.date, o.notifyDate) : dayLabel(o.date);
  const lines = o.entries.map((e) => `• ${slotText(e.slot, e.desc)}: <b>${esc(e.name)}</b>`).join('<br>');
  return (
    `<p>${o.kind.icon} <b>[담당자 사본]</b> ${esc(when)} ${esc(o.kind.name)} 당번 선생님들께 안내를 보냈습니다.</p>` +
    `<p>${lines || '(당번 없음)'}</p>` +
    (o.notice.trim() ? `<p style="color:#666">보낸 안내: ${nl(o.notice.trim())}</p>` : '') +
    linkLine(o.appName, o.appLink, '당번표 보기') +
    FOOT
  );
}
