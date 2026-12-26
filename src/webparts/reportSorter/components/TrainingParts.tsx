import * as React from 'react';
import { DefaultButton, PrimaryButton, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppConfig, IAppData, IAppSettings, effectiveAdmins } from '../services/config';
import { Graph } from '../services/graph';
import { failName } from '../services/limits';

import { ITeacher } from '../services/teachers';

import { dueLabel, pool } from '../services/circular';
import { currentSchoolYear } from '../services/classify';

import { CertStatus, ITrainState, ITraining, STATUS_LABEL, TrainingStore, deptList, isTarget, needsAction, rowsOf, statusOf, trainingHtml } from '../services/training';
import { TrainingReminders } from '../services/trainingRemind';

import { Sheet } from './Sheet';

export interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  appName: string;
  appLink?: string;
  /** 채팅 바로가기: 연수 번호 */
  openId?: string;
  onSettings: (s: IAppSettings) => void;
}

export type Tab = 'mine' | 'manage' | 'depts';

export const lower = (s?: string): string => (s || '').trim().toLowerCase();
export const p2 = (n: number): string => String(n).padStart(2, '0');
export function when(iso?: string): string {
  if (!iso) return '';
  const d = new Date(iso);
  return `${d.getMonth() + 1}/${d.getDate()} ${p2(d.getHours())}:${p2(d.getMinutes())}`;
}
export function fmtSize(n: number): string {
  return n < 1024 * 1024 ? `${Math.max(1, Math.round(n / 1024))}KB` : `${(n / 1024 / 1024).toFixed(1)}MB`;
}
export function period(t: ITraining): string {
  return t.start && t.start !== t.end ? `${dueLabel(t.start)} ~ ${dueLabel(t.end)}` : `${dueLabel(t.end)}까지`;
}

export const STATUS_ICON: Record<CertStatus, string> = { exempt: '➖', missing: '✖', submitted: '✔', ok: '✅', redo: '↩️' };

/** '확인 보류' 기호(현황표 칸·범례·꼬리표·선생님 화면이 같게, R3C-1·R4F-12) */
export const HOLD_ICON = '⏸';

/**
 * 내 연수증에 담당자가 남긴 확인·다시 요청을 판정 보류(권한 명단 확인 전)해 '제출'로만 보이는가(R4F-12).
 * 이때 선생님 화면에 '확인 완료'처럼 끝난 것으로 보이지 않게 '확인 보류'로 알린다
 */
export function heldForMe(s: Pick<ITrainState, 'reviewFlags'>, email: string, st: CertStatus): boolean {
  return st === 'submitted' && !!s.reviewFlags && s.reviewFlags[lower(email)] === 'hold';
}

/** 선생님 화면 '확인 보류' 안내(R4F-12) */
export const HELD_MINE_NOTE =
  '담당자가 남긴 표시(확인 또는 다시 제출 요청)를 아직 반영하지 못해 잠시 미뤄 두었습니다. 관리자가 담당자 명단을 확인하면 반영되니 조금만 기다려 주세요. 급하면 연수 담당자에게 물어봐 주세요.';

/** 상태 칸. held = 담당자 표시를 판정 보류함(제출만 된 것으로, 끝난 것처럼 보이지 않게, R4F-12) */
export function StatusChip({ st, required, late, held }: { st: CertStatus; required: boolean; late?: boolean; held?: boolean }): React.ReactElement {
  const hold = held && st === 'submitted';
  const cls = st === 'missing' ? (required ? styles.trBad : styles.trMuted) : st === 'redo' ? styles.trWarn : st === 'exempt' || hold ? styles.trMuted : styles.trOk;
  return (
    <span className={`${styles.trStatus} ${cls}`}>
      {hold ? `${HOLD_ICON} 제출 · 확인 보류` : `${STATUS_ICON[st]} ${STATUS_LABEL[st]}`}
      {late && (st === 'submitted' || st === 'ok') ? ' (늦게)' : ''}
    </span>
  );
}

export function Tag({ required }: { required: boolean }): React.ReactElement {
  return <span className={`${styles.trTag} ${required ? styles.trTagReq : ''}`}>{required ? '필수' : '선택'}</span>;
}

/** 이 화면에서 함께 쓰는 값 */
export interface ICtx extends IProps {
  store: TrainingStore;
  reminders: TrainingReminders;
  list: ITrainState[];
  year: number;
  thisYear: boolean;
  myEmail: string;
  myName: string;
  admin: boolean;
  settings: IAppSettings;
  /** 선생님 명단: undefined = 읽는 중 */
  teachers: ITeacher[] | undefined;
  /** 명단을 읽지 못함(까닭) */
  teachersErr?: string;
  reloadTeachers: () => void;
  today: string;
  update: (s: ITrainState) => void;
  remove: (id: string) => void;
  reload: () => void;
  link: (arg: string) => string | undefined;
  setSettings: (s: IAppSettings) => void;
}

/** 받는 분 id(선생님 명단에서, 없으면 디렉터리에서) */
export async function userIdOf(ctx: ICtx, p: { name: string; email?: string }): Promise<string | undefined> {
  const e = lower(p.email);
  const t = (ctx.teachers || []).find((x) => lower(x.email) === e || lower(x.upn) === e);
  if (t) return t.id;
  if (!e) return undefined;
  const u = await ctx.graph.findUser(e).catch(() => undefined);
  return u && u.id;
}

/** 관리자들에게 채팅(나는 빼고). 보낸 수 */
export async function chatAdmins(ctx: ICtx, html: string): Promise<{ sent: number; failed: string[] }> {
  const admins = effectiveAdmins(ctx.config, ctx.settings).filter((p) => lower(p.email) !== ctx.myEmail);
  let sent = 0;
  const failed: string[] = [];
  for (const p of admins) {
    try {
      const id = await userIdOf(ctx, p);
      if (!id) throw new Error('계정 없음');
      await ctx.graph.sendOneOnOne(ctx.data.me.id, id, html);
      sent++;
    } catch (e) {
      failed.push(failName(p.name, e));
    }
  }
  return { sent, failed };
}

export interface IRow {
  id?: string;
  name: string;
  email: string;
  dept?: string;
}

/** 표에 보일 선생님(대상 + 대상 밖이지만 낸 분) */
export function rowsFor(ctx: ICtx, s: ITrainState): IRow[] {
  const all: IRow[] = (ctx.teachers || []).map((t) => ({ id: t.id, name: t.name, email: lower(t.email), dept: t.dept }));
  return rowsOf<IRow>(s, all, (m) => {
    const t = (ctx.teachers || []).find((x) => lower(x.email) === m.email);
    return t ? { id: t.id, name: t.name, email: lower(t.email), dept: t.dept } : { name: m.email.split('@')[0], email: m.email };
  });
}

/** 같은 이름 선생님이 있으면 '김영수(국어)'처럼 부서를 붙인 이름 */
export function showName(r: IRow, rows: IRow[]): string {
  const nm = (r.name || '').trim();
  const same = rows.filter((x) => (x.name || '').trim() === nm && lower(x.email) !== lower(r.email));
  if (!same.length) return r.name;
  // 부서(교과)까지 같으면 계정 앞부분으로 가른다
  const dept = (r.dept || '').trim();
  if (dept && !same.some((x) => (x.dept || '').trim() === dept)) return `${nm}(${dept})`;
  return `${nm}(${lower(r.email).split('@')[0]})`;
}

/** 지금 부서 이름(부서 이름을 바꾸면 화면에는 새 이름). 설정에 없으면 만들 때 이름 */
export function deptNameOf(ctx: Pick<ICtx, 'settings'>, t: ITraining): string {
  const d = deptList(ctx.settings, true).find((x) => x.id === t.deptId);
  return (d && d.name) || t.deptName;
}

/** 쓰기(제출·확인·마감 등)가 되는 연수: 마감하지 않았고, 올해나 바로 지난 학년도(3월 초에 2월 마감 연수를 늦게 낼 수 있게) */
export function writable(ctx: Pick<ICtx, 'year'>, t: ITraining): boolean {
  // 연수 자신의 학년도로 본다(올해 화면에 함께 보이는 지난·다음 학년도 연수도 맞게)
  return !t.closed && (t.year || ctx.year) >= currentSchoolYear() - 1;
}

/** 새 연수를 등록할 수 있는 학년도: 올해와 다음 학년도(미리 등록) */
export function registerable(ctx: Pick<ICtx, 'year'>): boolean {
  const y = currentSchoolYear();
  return ctx.year === y || ctx.year === y + 1;
}

/** 담당자 관리(고치기·마감·지우기)가 되는 학년도 */
export function manageable(ctx: Pick<ICtx, 'year'>): boolean {
  return ctx.year >= currentSchoolYear() - 1;
}

/** 대상 선생님(명단 기준) 중 아직 낼 일이 있는 분 */
export function todoRows(ctx: ICtx, s: ITrainState): IRow[] {
  const all = ctx.teachers ? ctx.teachers.map((t) => t.email) : undefined;
  return rowsFor(ctx, s).filter((r) => isTarget(s.t, r.email, s.t.target === 'all' ? all : undefined) && lower(r.email) !== ctx.myEmail && needsAction(statusOf(s, r.email)));
}

/**
 * 예약 독촉 걸기(그 연수에 적힌 날 중 내일부터). 실패 수를 돌려준다.
 * 연수증을 취소했거나, 다시 내 달라고 했거나, '다시 대상으로' 돌린 분, 마감을 푼 연수에 쓴다.
 */
export async function armReminders(ctx: ICtx, t: ITraining, rows: IRow[], dates?: string[], onStep?: (done: number, total: number) => void, old: string[] = t.remindDates || []): Promise<{ ok: number; failed: number }> {
  // 마감한 연수는 독촉을 걸지 않는다
  if (t.closed) return { ok: 0, failed: 0 };
  const days = (dates || t.remindDates || []).filter((d, i, a) => d > ctx.today && d >= (t.start || '') && d <= t.end && a.indexOf(d) === i);
  // 이메일 없는 분(채팅을 받을 수 없고 나중에 지울 수도 없음)은 빼고, 같은 분은 한 번만
  const seen: { [k: string]: true } = {};
  const who = rows.filter((r) => {
    const k = lower(r.email);
    if (!k || seen[k]) return false;
    seen[k] = true;
    return true;
  });
  // 이미 걸려 있는 독촉은 다시 걸지 않는다(앞서 지우기에 실패했을 때 같은 날 두 번 가지 않게)
  const have: { [k: string]: true } = {};
  /** 이미 걸린 것을 읽지 못해 이번에 걸지 않는 날 */
  let blind: string[] = [];
  if (days.length && who.length) {
    // 한 번 더 읽어 보고, 그래도 못 읽으면 예전에 걸어 둔 날(old)은 걸지 않고 못 건 것으로 알린다(모르고 더 걸면 같은 날 두 번 간다).
    // 처음 거는 날은 겹칠 것이 없으니 그대로 건다
    const items = await ctx.reminders.itemsOn(t.id, days).catch(() => ctx.reminders.itemsOn(t.id, days).catch(() => undefined));
    if (!items) blind = days.filter((d) => old.indexOf(d) >= 0);
    (items || []).forEach((x) => {
      if (!x.sent) have[`${lower(x.email)}|${x.notifyDate}`] = true;
    });
  }
  const jobs: { r: IRow; d: string }[] = [];
  who.forEach((r) => days.forEach((d) => blind.indexOf(d) < 0 && !have[`${lower(r.email)}|${d}`] && jobs.push({ r, d })));
  let ok = 0;
  let failed = who.length * blind.length;
  let n = 0;
  await pool(jobs, 4, async (j) => {
    try {
      await ctx.reminders.add({
        trainingId: t.id,
        email: j.r.email,
        date: j.d,
        name: j.r.name,
        sender: ctx.myEmail,
        html: trainingHtml({ t, kind: 'remind', name: j.r.name, from: ctx.myName, appName: ctx.appName, link: ctx.link(t.id) })
      });
      ok++;
    } catch {
      failed++;
    }
    n++;
    if (onStep) onStep(n, jobs.length);
  });
  return { ok, failed };
}

/** 한 분의 예약 독촉을 다시 걸고, 못 걸었으면 결과 글 뒤에 붙일 말을 돌려준다(다 걸었거나 걸 것이 없으면 '') */
export async function rearmNote(ctx: ICtx, t: ITraining, r: IRow): Promise<string> {
  const failed = await armReminders(ctx, t, [r]).then(
    (x) => x.failed > 0,
    () => true
  );
  return failed ? ' 예약 독촉은 다시 걸지 못해 마감 전 알림이 가지 않을 수 있습니다.' : '';
}

export function counts(ctx: ICtx, s: ITrainState): { done: number; total: number; ok: number } {
  const rows = rowsFor(ctx, s);
  // 대상 밖인데 낸 분은 표에는 보이되 'n/전체'에는 넣지 않는다(전체가 대상보다 커지지 않게)
  const all = s.t.target === 'all' && ctx.teachers ? ctx.teachers.map((t) => t.email) : undefined;
  const live = rows.filter((r) => isTarget(s.t, r.email, all) && statusOf(s, r.email) !== 'exempt');
  const done = live.filter((r) => !needsAction(statusOf(s, r.email))).length;
  const ok = live.filter((r) => statusOf(s, r.email) === 'ok').length;
  return { done, total: live.length, ok };
}

export function ReasonSheet(p: { title: string; label: string; okText: string; onClose: () => void; onOk: (reason: string) => void }): React.ReactElement {
  const [v, setV] = React.useState('');
  return (
    <Sheet title={p.title} onClose={p.onClose} width={480}>
      <TextField label={p.label} value={v} maxLength={100} onChange={(_, x) => setV(x || '')} autoFocus />
      <div className={styles.composeSend}>
        <PrimaryButton text={p.okText} onClick={() => p.onOk(v.trim())} />
        <DefaultButton text="닫기" onClick={p.onClose} />
      </div>
    </Sheet>
  );
}

