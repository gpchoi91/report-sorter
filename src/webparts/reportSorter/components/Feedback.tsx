import * as React from 'react';
import { DefaultButton, Dialog, DialogFooter, DialogType, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { Graph, friendlyError } from '../services/graph';
import { CHAT_CUT_MSG, chatFailText, mayHaveArrived } from '../services/limits';
import { IAppConfig, IAppData, effectiveAdmins } from '../services/config';
import { shortName } from '../services/classify';

const KINDS = [
  { key: 'bug', text: '🐞 오류' },
  { key: 'idea', text: '💡 개선·새 기능' },
  { key: 'etc', text: '💬 기타' }
];

function esc(s: string): string {
  return s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c] as string);
}

/** 관리자에게 보낼 채팅 내용 */
export function buildFeedbackHtml(o: { appName: string; kind: string; from: string; feature: string; text: string; when: string }): string {
  return [
    `<b>📮 ${esc(o.appName)} ${esc(o.kind)} 요청</b><br>`,
    `보낸 사람: ${esc(o.from)}<br>`,
    `보던 화면: ${esc(o.feature)}<br>`,
    `보낸 때: ${esc(o.when)}<br><br>`,
    esc(o.text).replace(/\r?\n/g, '<br>'),
    `<br><br><i>※ ${esc(o.appName)} 앱의 '오류·개선 요청' 버튼으로 보낸 메시지입니다.</i>`
  ].join('');
}

/** 배너의 '오류·개선 요청' 버튼과 작성 창 */
export function FeedbackButton(props: { graph: Graph; config: IAppConfig; data: IAppData; appName: string; feature: string }): React.ReactElement {
  const [open, setOpen] = React.useState(false);
  const [kind, setKind] = React.useState('bug');
  const [text, setText] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const [result, setResult] = React.useState<{ ok: boolean; text: string } | undefined>();
  /** 이 글을 이미 받은 관리자(일부만 간 뒤 다시 눌러도 받은 분께 또 가지 않게, R3G-1) */
  const got = React.useRef<{ key: string; ids: string[] }>({ key: '', ids: [] });

  const admins = effectiveAdmins(props.config, props.data.settings);
  const toName = admins.map((p) => p.name).join(', ') || '관리자';

  const close = (): void => {
    setOpen(false);
    if (result && result.ok) {
      setText('');
      setResult(undefined);
    }
  };

  const send = async (): Promise<void> => {
    setBusy(true);
    setResult(undefined);
    try {
      const found = await Promise.all(admins.map((p) => props.graph.findUser(p.email, p.name)));
      const targets = found.filter((u): u is { id: string; displayName: string } => !!u && u.id !== props.data.me.id);
      if (!targets.length)
        throw new Error(
          found.some((u) => u && u.id === props.data.me.id)
            ? '선생님이 관리자 본인이라 자기 자신에게는 보낼 수 없습니다. 다른 관리자가 있으면 그분께 갑니다(⚙️ 관리 › 담당자·권한).'
            : `받는 사람(${toName})을 학교 계정에서 찾지 못했습니다.`
        );
      const d = new Date();
      const p = (n: number): string => (n < 10 ? `0${n}` : String(n));
      const html = buildFeedbackHtml({
        appName: props.appName,
        kind: (KINDS.find((k) => k.key === kind) || KINDS[0]).text,
        from: shortName(props.data.me.displayName),
        feature: props.feature,
        text: text.trim(),
        when: `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`
      });
      const key = `${kind}|${text.trim()}`;
      if (got.current.key !== key) got.current = { key, ids: [] };
      let bad: unknown;
      for (const t of targets) {
        if (got.current.ids.indexOf(t.id) >= 0) continue;
        try {
          await props.graph.sendOneOnOne(props.data.me.id, t.id, html);
          got.current.ids.push(t.id);
        } catch (e) {
          // 이미 갔을 수 있는 실패를 먼저 알린다(확인 없이 다시 누르지 않게)
          if (bad === undefined || mayHaveArrived(e)) bad = e;
        }
      }
      if (bad !== undefined) {
        setResult({ ok: false, text: mayHaveArrived(bad) ? CHAT_CUT_MSG : `${got.current.ids.length ? '일부 관리자께는 ' : ''}보내지 못했습니다: ${chatFailText(bad)}` });
        return;
      }
      // 모두 갔으니 잊는다(나중에 같은 글을 새로 보내면 다시 가게, R4C-1)
      got.current = { key: '', ids: [] };
      setResult({ ok: true, text: `${toName} 선생님께 Teams 채팅으로 보냈습니다. 고맙습니다!` });
    } catch (e) {
      setResult({ ok: false, text: `보내지 못했습니다: ${friendlyError(e)}` });
    } finally {
      setBusy(false);
    }
  };

  return (
    <>
      <button type="button" className={styles.navBtn} onClick={() => setOpen(true)} title="오류나 바라는 점을 관리자에게 보냅니다">
        📮 <span className={styles.navText}>오류·개선 요청</span>
      </button>
      <Dialog
        hidden={!open}
        onDismiss={busy ? undefined : close}
        minWidth={360}
        maxWidth={560}
        dialogContentProps={{
          type: DialogType.normal,
          title: '오류·개선 요청',
          subText: `적어서 보내면 ${toName} 선생님께 Teams 채팅으로 바로 전달됩니다. 보던 화면 이름이 함께 갑니다.`
        }}
      >
        <div className={styles.reqDialog}>
          <div className={styles.reqChips} style={{ marginBottom: 8 }}>
            {KINDS.map((k) => (
              <button
                key={k.key}
                type="button"
                disabled={busy}
                className={kind === k.key ? styles.kindOn : ''}
                onClick={() => setKind(k.key)}
              >
                {k.text}
              </button>
            ))}
          </div>
          <TextField
            multiline
            rows={6}
            placeholder={
              kind === 'bug'
                ? '어떤 화면에서 무엇을 눌렀더니 어떻게 되었는지 적어 주세요.\n예: 보고서 올리기에서 zip을 넣었더니 "읽지 못했습니다"가 나왔습니다.'
                : '있으면 좋겠는 기능이나 바뀌었으면 하는 점을 적어 주세요.'
            }
            value={text}
            onChange={(_, v) => setText(v || '')}
            disabled={busy || (result && result.ok)}
          />
          <p className={styles.muted} style={{ margin: '6px 0 0' }}>
            보던 화면: {props.feature}
          </p>
          {result && (
            <MessageBar messageBarType={result.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 } }}>
              {result.text}
            </MessageBar>
          )}
        </div>
        <DialogFooter>
          {busy && <Spinner size={SpinnerSize.small} label="보내는 중..." labelPosition="right" styles={{ root: { display: 'inline-flex', marginRight: 8 } }} />}
          {!(result && result.ok) && <PrimaryButton text="보내기" disabled={busy || !text.trim()} onClick={send} />}
          <DefaultButton text={result && result.ok ? '닫기' : '취소'} disabled={busy} onClick={close} />
        </DialogFooter>
      </Dialog>
    </>
  );
}
