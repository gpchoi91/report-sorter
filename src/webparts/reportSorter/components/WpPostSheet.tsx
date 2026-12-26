import * as React from 'react';
import { MessageBar, MessageBarType, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { Graph, friendlyError, isStatus, silentScopes } from '../services/graph';
import { IAppData, IAppSettings, saveSettingsAs } from '../services/config';
import { safeUrl } from '../services/safeUrl';
import { makeWeekPdf, uploadWeekAttachment, weekRangeText, withWp, wordFolder, wpPostFail, wpPostHtml, wpPostTitle, wpSettings } from '../services/weeklyPlan';
import { sanitizeWp } from './wpHtml';
import { Sheet, useSheetClose } from './Sheet';
import { useConfirm } from './Confirm';
import { ChannelPicker } from './EnrollmentView';
import { CHANNEL_SCOPES, IBannerImage, IChannelRef, askChannelConsent, featureLink, postToChannel, prepareBannerImage } from '../services/enrollment';
import { isTestEnv } from '../services/env';
import { attachmentId } from '../services/teachers';

/** 주간 업무 계획을 Teams 채널에 올리는 창(WeeklyPlanView에서 나눔) */

/** 미리보기 HTML(한 번 더 거름) */
function Html({ html }: { html: string }): React.ReactElement {
  const safe = React.useMemo(() => sanitizeWp(html), [html]);
  return <div className={styles.wpHtml} dangerouslySetInnerHTML={{ __html: safe }} />;
}

// ---------------------------------------------------------------- 채널에 올리기(학적변동 알림과 같은 배너 게시)

export function PostSheet(
  p: {
    graph: Graph;
    data: IAppData;
    admin: boolean;
    appLink?: string;
    onSettings: (s: IAppSettings) => void;
    monday: string;
    wordUrl?: string;
    pdfUrl?: string;
    onPdf: (url: string) => void;
    myName: string;
    missing: string[];
    onClose: () => void;
  }
): React.ReactElement {
  const { graph, data } = p;
  const wp = wpSettings(data.settings);
  const channel = wp.channel as IChannelRef | undefined;
  const viewUrl = featureLink(p.appLink, `weekly:${p.monday}`);
  const [first] = React.useState({ title: wpPostTitle(p.monday), text: `${weekRangeText(p.monday)} 주간 업무 계획입니다.\n아래 링크에서 부서별 계획을 확인해 주세요.` });
  const [title, setTitle] = React.useState(first.title);
  const [text, setText] = React.useState(first.text);
  const [withView, setWithView] = React.useState(!!viewUrl);
  const [withPdf, setWithPdf] = React.useState(!!p.wordUrl);
  const [files, setFiles] = React.useState<File[]>([]);
  const attachRef = React.useRef<HTMLInputElement>(null);
  const [image, setImage] = React.useState<(IBannerImage & { dataUrl: string; name: string }) | undefined>();
  const [over, setOver] = React.useState(false);
  const [busy, setBusy] = React.useState(false);
  useLeaveGuard(busy);
  /** 결과 막대: ok = 올렸음(초록), warn = 고칠 것 안내(노랑), err = 못 올림(빨강, admin = 관리자용 자세히). 진행 중은 progress(돌림표, R2U-16) */
  const [msg, setMsg] = React.useState<{ level: 'ok' | 'warn' | 'err'; text: string; admin?: string } | undefined>();
  const [progress, setProgress] = React.useState<string | undefined>();
  const [done, setDone] = React.useState(false);
  const [chEdit, setChEdit] = React.useState(false);
  const [close, closeEl] = useSheetClose(!done && (title !== first.title || text !== first.text || files.length > 0 || !!image), p.onClose);
  /** 이미 올린 첨부(다시 누를 때 같은 파일을 또 올려 '이름 1'로 쌓이지 않게, W-16) */
  const sent = React.useRef<{ [key: string]: { id: string; url: string; name: string } }>({});
  const fileKey = (x: File): string => `${x.name}|${x.size}|${x.lastModified}`;
  const remember = (k: string, a: { id: string; url: string; name: string }): void => {
    sent.current[k] = a;
  };
  const fileRef = React.useRef<HTMLInputElement>(null);
  /** 결과 막대: 누른 단추(아래 바닥줄) 가까이 보이게 나타날 때 그쪽으로 굴린다(R4U-2) */
  const msgRef = React.useRef<HTMLDivElement>(null);
  React.useEffect(() => {
    const el = msgRef.current;
    if (msg && el && el.scrollIntoView) el.scrollIntoView({ block: 'nearest' });
  }, [msg]);
  const [confirm, confirmEl] = useConfirm();
  const html = wpPostHtml({
    text,
    viewUrl: withView ? viewUrl : undefined,
    // 미리보기: PDF가 아직 없으면 올릴 때 만든다(미리보기 링크는 Word로 대신)
    pdfUrl: withPdf ? p.pdfUrl || p.wordUrl : undefined
  });
  const loadImage = async (f: File | undefined): Promise<void> => {
    if (!f) return;
    if (f.type && f.type.indexOf('image/') !== 0) {
      setMsg({
        level: 'warn',
        text: '그림 파일(jpg, png 등)만 배너 이미지로 쓸 수 있습니다.'
      });
      return;
    }
    try {
      const im = await prepareBannerImage(f);
      setImage({ ...im, name: f.name });
      setMsg(undefined);
    } catch (e) {
      setMsg({ level: 'warn', text: friendlyError(e) });
    }
  };
  const onPaste = (e: React.ClipboardEvent): void => {
    const f = Array.from(e.clipboardData.files || []).find((x) => x.type.indexOf('image/') === 0);
    if (f) {
      e.preventDefault();
      loadImage(f).catch(() => undefined);
    }
  };
  const post = async (): Promise<void> => {
    if (!channel) return;
    const test = isTestEnv();
    if (
      !(await confirm(
        test
          ? `테스트 주소라 실제 '${channel.channelName}' 채널에는 올리지 않고 나와의 채팅으로 보냅니다. 보낼까요?`
          : `'${channel.teamName} › ${channel.channelName}' 채널에 이 글을 올릴까요? 팀 구성원 모두가 봅니다.`,
        test ? '나에게 보내기' : '채널에 올리기'
      ))
    )
      return;
    setBusy(true);
    setMsg(undefined);
    // 어느 단계에서 실패했는지 알려 주려고(W-15)
    let step: 'consent' | 'pdf' | 'attach' | 'post' = 'consent';
    let failFile: string | undefined;
    try {
      // 확인 창의 '채널에 올리기'를 누른 바로 그때(PDF·첨부 같은 오래 걸리는 일 전에) 채널 권한부터 받는다(R4C-8):
      // 늦게 받으면 브라우저가 동의 창을 팝업 차단으로 막는다
      await askChannelConsent(graph);
      step = 'pdf';
      const f = withPdf || files.length ? await wordFolder(graph, data) : undefined;
      // 올리는 때의 Word로 PDF를 새로 만든다(선생님들이 고칠 수 없게 Word 대신 PDF 링크)
      let pdfUrl: string | undefined;
      if (withPdf && f) {
        setProgress('PDF 파일을 만드는 중...');
        const pdf = await makeWeekPdf(graph, f, p.monday);
        if (!pdf) throw new Error('이 주 Word 파일이 없어 PDF를 만들 수 없습니다.');
        pdfUrl = safeUrl(pdf.webUrl);
        p.onPdf(pdf.webUrl);
      }
      step = 'attach';
      const atts: { id: string; url: string; name: string }[] = [];
      for (const x of files) {
        if (!f) break;
        const k = fileKey(x);
        const had = sent.current[k];
        if (had) {
          atts.push(had);
          continue;
        }
        failFile = x.name;
        setProgress(`첨부파일 올리는 중... (${x.name})`);
        const it = await uploadWeekAttachment(graph, f, p.monday, x.name, await x.arrayBuffer());
        const id = attachmentId(it.eTag);
        if (!id) throw new Error(`첨부 정보를 만들지 못했습니다: ${x.name}`);
        const one = { id, url: it.webUrl, name: it.name };
        remember(k, one);
        atts.push(one);
      }
      failFile = undefined;
      step = 'post';
      setProgress('채널에 올리는 중...');
      const body = wpPostHtml({ text, viewUrl: withView ? viewUrl : undefined, pdfUrl });
      const r = await postToChannel(graph, channel, body, {
        title: title.trim() || undefined,
        image,
        files: atts.length ? atts : undefined
      });
      const how = r === 'bannerImage' ? '배너 이미지와 함께' : r === 'bannerInlineImage' ? '색 배너에 이미지를 본문으로 넣어' : r === 'banner' ? '색 배너로' : '일반 게시로';
      setMsg({
        level: 'ok',
        text: test ? `테스트라 나와의 채팅으로 보냈습니다(${how}).` : `'${channel.channelName}' 채널에 ${how} 올렸습니다.`
      });
      setDone(true);
    } catch (e) {
      if (step === 'consent') {
        // 권한 확인 창에서 멈춤(거절·창 닫기·팝업 차단·관리자 승인 필요): 로그인 쪽이 만든 쉬운 글을 누른 단추 바로 위 막대에 보인다(R4U-2)
        setMsg({ level: 'warn', text: friendlyError(e) });
        return;
      }
      // 권한 오류면 토큰에 채널 글쓰기 권한이 있는지 함께 알려 준다(학적변동 화면과 같은 진단). 동의 창은 다시 띄우지 않는다(R4C-8)
      const forbidden = step === 'post' && (isStatus(e, 403) || /403|Forbidden|denied|consent|Privilege/i.test((e as Error).message || ''));
      const scopes = forbidden ? await graph.grantedScopes(silentScopes(CHANNEL_SCOPES)).catch(() => undefined) : undefined;
      const fail = wpPostFail(step, e, scopes, failFile);
      setMsg({ level: 'err', text: fail.text, admin: fail.admin });
    } finally {
      setBusy(false);
      setProgress(undefined);
    }
  };

  return (
    <Sheet
      title="📢 채널에 올리기"
      onClose={close}
      busy={busy}
      width={680}
      footer={
        <>
          <button type="button" className={styles.folderBtn} onClick={close} disabled={busy}>
            {done ? '닫기' : '취소'}
          </button>
          {!done && (
            <button type="button" className={`${styles.folderBtn} ${styles.sheetMain}`} onClick={post} disabled={busy || !channel || (!text.trim() && !title.trim())}>
              {busy ? '올리는 중...' : isTestEnv() ? '나에게 보내기(테스트)' : '채널에 올리기'}
            </button>
          )}
        </>
      }
    >
      {closeEl}
      <div onPaste={onPaste}>
        <p>
          채널:{' '}
          {channel ? (
            <b>
              {channel.teamName} › {channel.channelName}
            </b>
          ) : (
            <span className={styles.muted}>아직 안 정함</span>
          )}{' '}
          {p.admin ? (
            <button type="button" className={styles.linkBtn} onClick={() => setChEdit(true)} disabled={busy}>
              {channel ? '바꾸기' : '채널 정하기'}
            </button>
          ) : (
            !channel && <span className={styles.muted}>(채널은 관리자가 정합니다. 관리자에게 알려 주세요.)</span>
          )}
        </p>
        {isTestEnv() && <MessageBar messageBarType={MessageBarType.info}>테스트 주소에서는 실제 채널에 올리지 않고 나와의 채팅으로 보냅니다.</MessageBar>}
        {p.missing.length > 0 && <MessageBar messageBarType={MessageBarType.warning}>아직 안 쓴 부서가 있습니다: {p.missing.join(', ')}</MessageBar>}
        <TextField label="알림 제목(배너)" value={title} onChange={(_, v) => setTitle(v || '')} disabled={busy || done} />
        <div
          className={`${styles.wpBanner} ${over ? styles.wpBannerOver : ''}`}
          onDragOver={(e) => {
            e.preventDefault();
            setOver(true);
          }}
          onDragLeave={() => setOver(false)}
          onDrop={(e) => {
            e.preventDefault();
            setOver(false);
            loadImage(e.dataTransfer.files && e.dataTransfer.files[0]).catch(() => undefined);
          }}
        >
          {image ? (
            <>
              <img src={image.dataUrl} alt="배너 미리보기" />
              <div className={styles.wpBannerTitle}>{title}</div>
            </>
          ) : (
            <span className={styles.muted}>배너 이미지(선택): 끌어다 놓거나, 붙여 넣거나, 아래 버튼으로 고르세요</span>
          )}
        </div>
        <div className={styles.wpWriteBtns}>
          <button type="button" className={styles.folderBtn} onClick={() => fileRef.current && fileRef.current.click()} disabled={busy || done}>
            🖼️ 배너 이미지 고르기
          </button>
          {image && (
            <button type="button" className={styles.folderBtn} onClick={() => setImage(undefined)} disabled={busy || done}>
              이미지 빼기
            </button>
          )}
          <input
            ref={fileRef}
            type="file"
            accept="image/*"
            style={{ display: 'none' }}
            onChange={(e) => {
              loadImage(e.target.files ? e.target.files[0] : undefined).catch(() => undefined);
              e.target.value = '';
            }}
          />
        </div>
        <TextField label="안내 글" multiline autoAdjustHeight value={text} onChange={(_, v) => setText(v || '')} disabled={busy || done} />
        <div className={styles.wpWriteBtns}>
          <label>
            <input type="checkbox" checked={withView} disabled={!viewUrl || busy || done} onChange={(e) => setWithView(e.target.checked)} /> 앱에서 이번 주 보기 링크
          </label>
          <label title="선생님들이 고칠 수 없게 Word 대신 PDF로 링크합니다(올릴 때 지금 Word로 새로 만듭니다)">
            <input type="checkbox" checked={withPdf} disabled={!p.wordUrl || busy || done} onChange={(e) => setWithPdf(e.target.checked)} /> PDF 파일 링크
          </label>
        </div>
        <div className={styles.wpAttach}>
          <button type="button" className={styles.folderBtn} disabled={busy || done} onClick={() => attachRef.current && attachRef.current.click()}>
            📎 첨부파일 붙이기
          </button>
          <input
            ref={attachRef}
            type="file"
            multiple
            style={{ display: 'none' }}
            onChange={(e) => {
              const list = e.target.files ? (Array.prototype.slice.call(e.target.files) as File[]) : [];
              setFiles((old) => old.concat(list.filter((x) => !old.some((o) => o.name === x.name && o.size === x.size))));
              e.target.value = '';
            }}
          />
          {files.map((x, i) => (
            <span key={`${x.name}${i}`} className={styles.wpAttachItem}>
              📄 {x.name}
              {!done && (
                <button type="button" aria-label={`${x.name} 빼기`} disabled={busy} onClick={() => setFiles((old) => old.filter((_, j) => j !== i))}>
                  ✕
                </button>
              )}
            </span>
          ))}
          {!files.length && <span className={styles.muted}>파일은 그 주 폴더의 ‘첨부’ 폴더에 올리고 글에 붙입니다.</span>}
        </div>
        {!viewUrl && <p className={styles.muted}>앱 링크를 몰라 앱 보기 링크는 넣을 수 없습니다(Teams 앱으로 열면 넣을 수 있습니다).</p>}
        {!p.wordUrl && <p className={styles.muted}>이 주 Word 파일이 아직 없습니다. 부서에서 저장하면 만들어지고, 그때 PDF 링크를 넣을 수 있습니다.</p>}
        <div className={styles.wpPreviewLabel}>미리보기</div>
        <div className={styles.wpPostPreview}>
          {title && <b>{title}</b>}
          <Html html={html} />
          {files.length > 0 && <div className={styles.muted}>📎 {files.map((x) => x.name).join(', ')}</div>}
        </div>
        {progress && <Spinner size={SpinnerSize.small} label={progress} labelPosition="right" />}
        <div ref={msgRef}>
          {msg && (
            <MessageBar messageBarType={msg.level === 'ok' ? MessageBarType.success : msg.level === 'err' ? MessageBarType.error : MessageBarType.warning} isMultiline>
              {msg.text}
              {msg.admin && (
                <details>
                  <summary>관리자용 자세히</summary>
                  {msg.admin}
                </details>
              )}
            </MessageBar>
          )}
        </div>
      </div>
      {chEdit && p.admin && (
        <ChannelPicker
          graph={graph}
          initial={channel}
          subText="주간 업무 계획을 올릴 Teams 팀과 채널을 고릅니다. 올리는 선생님이 그 팀의 구성원이어야 합니다."
          onSave={async (ch: IChannelRef) => {
            const next = await saveSettingsAs(graph, data, withWp(data.settings, { channel: ch }), 'weeklyPlan', p.myName);
            p.onSettings(next);
            setChEdit(false);
          }}
          onDismiss={() => setChEdit(false)}
        />
      )}
      {confirmEl}
    </Sheet>
  );
}
