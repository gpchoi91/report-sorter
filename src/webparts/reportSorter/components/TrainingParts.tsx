import * as React from 'react';
import { DefaultButton, PrimaryButton, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppConfig, IAppData, IAppSettings, effectiveAdmins } from '../services/config';
import { Graph } from '../services/graph';

import { ITeacher } from '../services/teachers';

import { dueLabel } from '../services/circular';

import { CertStatus, ITrainState, ITraining, STATUS_LABEL, TrainingStore, needsAction, rowsOf, statusOf } from '../services/training';
import { TrainingReminders } from '../services/trainingRemind';

import { Sheet } from './Sheet';

export interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  appName: string;
  appLink?: string;
  /** 채팅 바로가기: '연수번호' 또는 'req:요청번호' */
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

/** 상태 칸 */
export function StatusChip({ st, required, late }: { st: CertStatus; required: boolean; late?: boolean }): React.ReactElement {
  const cls = st === 'missing' ? (required ? styles.trBad : styles.trMuted) : st === 'redo' ? styles.trWarn : st === 'exempt' ? styles.trMuted : styles.trOk;
  return (
    <span className={`${styles.trStatus} ${cls}`}>
      {STATUS_ICON[st]} {STATUS_LABEL[st]}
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
  teachers: ITeacher[] | undefined;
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
    } catch {
      failed.push(p.name);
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

export function counts(ctx: ICtx, s: ITrainState): { done: number; total: number; ok: number } {
  const rows = rowsFor(ctx, s);
  const live = rows.filter((r) => statusOf(s, r.email) !== 'exempt');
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

