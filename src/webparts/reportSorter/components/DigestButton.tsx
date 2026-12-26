import * as React from 'react';
import { Checkbox, DefaultButton, PrimaryButton } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { Sheet } from './Sheet';
import { Graph, friendlyError } from '../services/graph';
import { IAppConfig, IAppData } from '../services/config';
import { DIGEST_PARTS, DigestPart, IDigestSub, readSub, refreshDigests, removeSub, saveSub } from '../services/todayDigest';
import { hasNeis } from '../services/neis';
import { hasCalendar } from '../services/schoolCal';
import { audit } from '../services/audit';

/** 처음 화면 '📁 폴더 열기' 옆: 오늘 한눈에를 아침마다 개인 채팅으로 받기(신청·고치기·그만두기) */
export function DigestButton(props: { graph: Graph; config: IAppConfig; data: IAppData; myName: string; showDuty: boolean; link?: string; compact?: boolean }): React.ReactElement {
  const { graph, data } = props;
  const email = (data.me.mail || data.me.userPrincipalName || '').toLowerCase();
  const [sub, setSub] = React.useState<IDigestSub | undefined | 'loading'>('loading');
  const [open, setOpen] = React.useState(false);
  const [parts, setParts] = React.useState<DigestPart[]>([]);
  const [busy, setBusy] = React.useState(false);
  useLeaveGuard(busy);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const neis = hasNeis(data.settings.neis);
  const cal = hasCalendar(data.settings.neis, data.settings.schoolCal);
  const offered = DIGEST_PARTS.filter((p) => (p.need === 'neis' ? neis : p.need === 'cal' ? cal : p.need === 'duty' ? props.showDuty : true));

  React.useEffect(() => {
    readSub(graph, data.settingsLoc, email)
      .then((s) => setSub(s))
      .catch(() => setSub(undefined));
  }, [email]);

  const env = { graph, config: props.config, data, link: props.link };
  const show = (): void => {
    const cur = sub && sub !== 'loading' ? sub.parts : offered.map((p) => p.key);
    setParts(cur.filter((k) => offered.some((p) => p.key === k)));
    setMsg(undefined);
    setOpen(true);
  };
  const toggle = (k: DigestPart, on: boolean): void => setParts((x) => (on ? [...x.filter((y) => y !== k), k] : x.filter((y) => y !== k)));

  const save = async (): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      const next: IDigestSub = { email, name: props.myName, parts: DIGEST_PARTS.map((p) => p.key).filter((k) => parts.indexOf(k) >= 0), at: new Date().toISOString() };
      const first = !sub || sub === 'loading';
      await saveSub(graph, data.settingsLoc, next);
      setSub(next);
      audit('today', first ? '아침 채팅 신청' : '아침 채팅 바꿈', 1, next.parts.join(','));
      await refreshDigests(env, { emails: [email] });
      setMsg({ ok: true, text: first ? '신청했습니다. 평일 아침 7시 30분쯤 채팅으로 갑니다.' : '받을 내용을 바꿨습니다. 다음 아침부터 이대로 갑니다.' });
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
    } finally {
      setBusy(false);
    }
  };

  const stop = async (): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      await removeSub(graph, data.settingsLoc, email);
      setSub(undefined);
      audit('today', '아침 채팅 그만둠', 1);
      await refreshDigests(env, { emails: [email] });
      setMsg({ ok: true, text: '그만 받기로 했습니다. 이미 예약된 것도 지웠습니다.' });
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
    } finally {
      setBusy(false);
    }
  };

  const on = !!sub && sub !== 'loading';
  return (
    <>
      <button type="button" className={props.compact ? styles.todayDigestBtn : styles.folderBtn} onClick={show} disabled={sub === 'loading'} title="오늘 한눈에를 평일 아침마다 개인 채팅으로 받습니다">
        💬 {on ? '아침 채팅 받는 중 · 바꾸기' : '아침마다 채팅으로 받기'}
      </button>
      {open && (
        <Sheet
          title="💬 오늘 한눈에 아침 채팅"
          onClose={() => setOpen(false)}
          busy={busy}
          width={460}
          footer={
            <>
              {on && <DefaultButton text="그만 받기" disabled={busy} onClick={stop} />}
              <span className={styles.spacer} />
              <DefaultButton text="닫기" disabled={busy} onClick={() => setOpen(false)} />
              <PrimaryButton text={busy ? '저장 중…' : on ? '바꾸기' : '신청하기'} disabled={busy || !parts.length} onClick={save} />
            </>
          }
        >
          <p className={styles.muted} style={{ marginTop: 0 }}>
            평일 아침 7시 30분쯤 그날의 내용을 개인 채팅으로 보내 드립니다(공휴일·휴업일은 쉼). 받을 내용을 골라 주세요. 나중에 언제든 바꾸거나 그만둘 수 있습니다.
          </p>
          <div style={{ display: 'grid', gap: 8 }}>
            {offered.map((p) => (
              <Checkbox key={p.key} label={p.label} checked={parts.indexOf(p.key) >= 0} disabled={busy} onChange={(_, v) => toggle(p.key, !!v)} />
            ))}
          </div>
          {!neis && <p className={styles.muted}>급식은 관리자가 NEIS 연결을 해 두면 고를 수 있습니다.</p>}
          {on && <p className={styles.muted}>지금 받는 내용: {(sub as IDigestSub).parts.map((k) => (DIGEST_PARTS.find((p) => p.key === k) || { label: k }).label).join(', ')}</p>}
          {msg && <div className={msg.ok ? styles.okText : styles.badText}>{msg.text}</div>}
        </Sheet>
      )}
    </>
  );
}
