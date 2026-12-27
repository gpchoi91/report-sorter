import { IHomeroom } from './classify';
import { IEnrollEntry, classLabel, dotDate, parseId, rowDate } from './enrollment';
import { ITimetable, courseLabel } from './timetable';
import { enrolledAs } from './myClass';
import { IAccount, IHomonymLink, homonymBases, homonymEmail, homonymSentNote, nameBase, nameKey, sameName, sharedEmails, splitNameCell } from './names';

/** 학적변동을 1:1 채팅으로 알릴 선생님 한 분 */
export interface IEnrollRecipient {
  name: string;
  email?: string;
  /** 학생별로 왜 받는지('담임', '화작 2학년 B블록 3반') */
  items: { entry: IEnrollEntry; why: string }[];
  /** 같은 이름 선생님인데 누구인지 모름(괄호 없음·연결 안 됨): 보내지 않고 안내 */
  unknown?: boolean;
  /** 기본 이름만 적힌 교과 칸이라 같은 이름 선생님께 함께 보냄(받는 분 수·계정을 못 찾은 분 수): 메시지 끝에 한 줄 */
  shared?: { sent: number; missing: number };
}

/** 이번에 기록한 학생 한 줄(row = 엑셀 행 번호: 그 줄을 고치거나 지우면 같이 바꾼다) */
export type IEnrollDone = IEnrollEntry & { row?: number };

/** 엑셀의 그 줄을 고쳤으면(e) 이번에 기록한 학생도 새 내용으로, 지웠으면(e 없음) 뺀다(고치기 전 내용으로 알림이 가지 않게, R2H-1) */
export function patchDone(list: IEnrollDone[], row: number, e?: IEnrollEntry): IEnrollDone[] {
  if (!list.some((x) => x.row === row)) return list;
  return e ? list.map((x) => (x.row === row ? { ...e, row } : x)) : list.filter((x) => x.row !== row);
}

/** 1:1로 보낸 기록의 열쇠: 학생 줄(알림에 적힌 내용까지, 고친 줄은 새 줄로 봄) + 받는 분(찾은 학교 계정 메일, 모르면 이름) */
export const sentKeyOf = (e: IEnrollDone, who: string): string => [e.row || '', e.kind, e.id, e.name, rowDate(e), who.trim().toLowerCase()].join('|');

/** 받는 분에게서 이미 보낸 학생 줄을 뺀 것(R2H-5: 학생을 더 기록해도 앞에 알린 학생 안내가 다시 가지 않게). 모두 보냈으면 undefined */
export function unsentOf(r: IEnrollRecipient, sent: { [k: string]: boolean }, who: string): IEnrollRecipient | undefined {
  const items = r.items.filter((x) => !sent[sentKeyOf(x.entry, who)]);
  return items.length ? { ...r, items } : undefined;
}

const keyOf = (name: string, email?: string): string => (email || name).trim().toLowerCase();

/**
 * 받는 선생님: 그 반 담임 + (학생이 지금 듣는 수업이 있으면) 그 수업 선생님.
 * 전입처럼 아직 수업 명단에 없는 학생은 담임만.
 * 같은 이름 선생님(괄호만 다름)은 괄호 이름 그대로 두고 담임 명단 이메일·연결표(links)로 계정을 정한다. 못 정하면 unknown.
 * 연결표 이름은 같은 이름 묶음을 만들지 않는다(C5: 명단에서 사라진 연결이 묶음을 계속 만들지 않게, 계정 찾기에만).
 * 기본 이름만 적힌 교과 선생님('김영수')은 알림 원칙대로 같은 이름 선생님 모두에게 보내고 끝에 한 줄(I2).
 * 계정을 못 찾은 같은 이름 선생님은 unknown 줄로 남긴다(말없이 빠지지 않게). accounts = 학교 계정 목록(읽었을 때만)
 */
export function enrollRecipients(entries: IEnrollEntry[], homerooms: IHomeroom[], tt?: ITimetable, links: IHomonymLink[] = [], accounts?: IAccount[]): IEnrollRecipient[] {
  const out: IEnrollRecipient[] = [];
  const byKey: { [k: string]: IEnrollRecipient } = {};
  const names = homerooms.map((h) => h.teacherName);
  if (tt && tt.courses) tt.courses.forEach((c) => names.push(...splitNameCell(c.teacher || '')));
  for (const e of entries) {
    const st = enrolledAs(tt, e);
    if (st) st.courses.forEach((c) => names.push(...splitNameCell(c.teacher || '')));
  }
  const hom = homonymBases(names);
  const add = (name: string, email: string | undefined, entry: IEnrollEntry, why: string, shared?: { sent: number; missing: number }): void => {
    const h = homonymEmail(name, hom, homerooms, links);
    // 기본 이름만 적힌 같은 이름 칸: 같은 이름 선생님 모두에게(계정을 찾은 분) + 못 찾은 분은 unknown 줄
    if (!email && !shared && h.kind === 'unknown' && splitNameCell(name).length === 1 && splitNameCell(name)[0] === nameBase(name)) {
      const sh = sharedEmails(name, hom, names, homerooms, links, [], accounts);
      if (sh.emails.length) {
        const cnt = { sent: sh.emails.length, missing: sh.missing.length };
        sh.emails.forEach((m, i) => {
          // 이미 이 학생의 담임으로 받는 분이면 더하지 않는다(담임이 같은 수업도 하면 한 분, 담임 줄만)
          if (out.some((r) => (r.email || '').toLowerCase() === m && r.items.some((x) => x.entry === entry && x.why === '담임'))) return;
          add(sh.names[i], m, entry, why, cnt);
        });
        sh.missing.forEach((k) => add(k, undefined, entry, why, cnt));
        return;
      }
    }
    const n = h.kind === 'normal' ? name.replace(/\(.*\)/g, '').trim() : nameKey(name);
    if (!n) return;
    if (!email && h.kind === 'email') email = h.email;
    const unknown = !email && h.kind === 'unknown';
    let k = keyOf(n, email);
    if (!byKey[k]) {
      // 같은 선생님이 담임(이메일)·교과(이름)로 따로 걸리면 한 분으로 합친다(이메일이 서로 다르면 동명이인이라 따로)
      const em = (email || '').trim().toLowerCase();
      const same = out.filter((r) => sameName(n, r.name, hom) && (!em || !r.email || r.email.trim().toLowerCase() === em));
      if (same.length === 1) {
        const r = same[0];
        if (!r.email && email) r.email = email;
        k = keyOf(r.name, r.email);
        byKey[k] = r;
        byKey[keyOf(n, email)] = r;
      }
    }
    if (!byKey[k]) out.push((byKey[k] = unknown ? { name: n, email, items: [], unknown } : { name: n, email, items: [] }));
    if (shared && !unknown) byKey[k].shared = shared;
    if (!byKey[k].items.some((x) => x.entry === entry && x.why === why)) byKey[k].items.push({ entry, why });
  };
  for (const e of entries) {
    const p = parseId(e.id);
    if (p) {
      const h = homerooms.find((x) => x.grade === p.grade && x.cls === p.cls);
      if (h && h.teacherName) add(h.teacherName, h.teacherEmail, e, '담임');
    }
    // 학번이 같아도 이름이 다르면 다른 학생의 수업이라 쓰지 않는다(R5B-2)
    const s = enrolledAs(tt, e);
    if (s) {
      for (const c of s.courses) {
        if (!c.teacher) continue;
        // '김OO, 이OO'처럼 여러 분이면 각각
        for (const t of splitNameCell(c.teacher)) {
          const name = t.trim();
          if (!name) continue;
          if (out.some((r) => sameName(name, r.name, hom) && r.items.some((x) => x.entry === e && x.why === '담임'))) continue;
          add(name, undefined, e, `${c.subject} ${courseLabel(c)}`);
        }
      }
    }
  }
  return out.sort((a, b) => a.name.localeCompare(b.name, 'ko'));
}

function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** 받는 선생님 한 분께 보낼 채팅 */
export function enrollChatHtml(r: IEnrollRecipient, o: { appName: string; appLink?: string; byName: string; extra?: string }): string {
  const lines = r.items.map(({ entry: e, why }) => {
    const d = rowDate(e);
    return `• <b>${esc(e.kind)}</b> ${esc(classLabel(e.id) || e.id)} ${esc(e.name)}${d ? ` (${esc(dotDate(d))})` : ''} <span style="color:#777">— ${esc(why)}</span>`;
  });
  return [
    `<b>🗂️ ${esc(r.name)} 선생님, 학적변동 안내입니다.</b><br>`,
    lines.join('<br>'),
    '<br>',
    o.extra && o.extra.trim() ? `<br>${esc(o.extra.trim()).replace(/\n/g, '<br>')}<br>` : '',
    o.appLink ? `<br>👉 <a href="${esc(o.appLink)}">${esc(o.appName)}에서 학적변동 보기</a><br>` : '',
    `<br><i>※ ${esc(o.byName)} 선생님이 ${esc(o.appName)} 앱으로 보낸 메시지입니다.</i>`,
    r.shared && homonymSentNote(r.shared.sent, r.shared.missing) ? `<br>${esc(homonymSentNote(r.shared.sent, r.shared.missing))}` : ''
  ].join('');
}

/** 이 줄이 실제로 같은 이름 선생님 둘 이상께 함께 가는 줄인가('⚠ 같은 이름' 표시·확인창 조건, 한 분께만 가면 아님: 4회차 I4) */
export function enrollSharedShown(r: IEnrollRecipient): boolean {
  return !!r.shared && r.shared.sent >= 2;
}

/**
 * 학적 알림 보내기 전 확인창(C3). 고른 줄 가운데 같은 이름 선생님 둘 이상께 함께 가는 줄(enrollSharedShown)이 있고
 * 그 받는 분(이메일 기준, 사람 수)이 실제로 2분 이상이면 첫 줄 + "• 같은 이름 선생님 N분께 함께 갑니다" 한 줄(짧게, 4회차 I4·D).
 * 없으면 undefined(확인 없이 보냄)
 */
export function enrollSendConfirm(chosen: IEnrollRecipient[]): string | undefined {
  const people = new Set(chosen.filter(enrollSharedShown).map((r) => (r.email || r.name).trim().toLowerCase()));
  if (people.size < 2) return undefined;
  return `학적변동 안내를 ${chosen.length}분께 1:1 채팅으로 보냅니다.\n• 같은 이름 선생님 ${people.size}분께 함께 갑니다. 가르치지 않는 분은 끄고 보내 주세요.`;
}
