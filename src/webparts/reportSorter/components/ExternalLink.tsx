import * as React from 'react';
import { DefaultButton, Dialog, DialogFooter, IButtonProps, Link, PrimaryButton, TextField } from '@fluentui/react';
import { IPendingOpen, OPEN_FAILED_TEXT, OPEN_FAILED_TITLE, beginOpen, hasHostLinkOpener, linkToCatch, openExternal } from '../services/externalLink';
import { copyText } from './Confirm';
import { dialogFooterStyles } from './dialogStyles';

/** 못 연 주소를 보여 주고 복사하게 하는 창. [보여 주기, 창] */
function useOpenFailedDialog(): [(url: string) => void, React.ReactElement] {
  const [failed, setFailed] = React.useState<string | undefined>();
  /** 복사 결과(R13U-6: 실패도 알리고, 화면 읽기가 읽게 role=status) */
  const [copied, setCopied] = React.useState<boolean | undefined>();
  const show = React.useCallback((url: string) => {
    setCopied(undefined);
    setFailed(url);
  }, []);
  // 못 열었을 때만 창을 그린다(링크가 많은 표에서 링크마다 숨은 창·크기 감시를 두지 않게, 12회차 g3)
  const el = !failed ? (
    <></>
  ) : (
    <Dialog hidden={false} onDismiss={() => setFailed(undefined)} dialogContentProps={{ title: OPEN_FAILED_TITLE, subText: OPEN_FAILED_TEXT }}>
      <TextField readOnly multiline autoAdjustHeight value={failed || ''} onFocus={(e) => (e.target as HTMLTextAreaElement).select()} aria-label="열 주소" />
      <p role="status" style={{ margin: copied === undefined ? 0 : undefined }}>
        {copied === true ? '주소를 복사했습니다.' : copied === false ? '복사하지 못했습니다. 위 주소를 직접 골라 복사해 주세요.' : ''}
      </p>
      <DialogFooter styles={dialogFooterStyles}>
        <PrimaryButton key="copy" text="주소 복사" onClick={() => {
            copyText(failed || '')
              .then((ok) => setCopied(!!ok))
              .catch(() => setCopied(false));
          }} />
        <DefaultButton key="close" text="닫기" onClick={() => setFailed(undefined)} />
      </DialogFooter>
    </Dialog>
  );
  return [show, el];
}

/**
 * 바깥 링크 누르기(11회차 g3). Teams 안(웹 앱이 app.openLink를 넣어 줌)에서는 링크 기본 동작을 막고 Teams에게 열게 하고,
 * 실패하면 window.open, 그래도 안 되면 주소 복사 창을 띄운다. Teams 밖(웹·SPFx)에서는 아무것도 막지 않아 보통 링크(새 탭)로 열린다.
 */
export function useExternalOpen(): [(url: string) => (e: React.MouseEvent<HTMLElement>) => void, React.ReactElement] {
  const [showFailed, el] = useOpenFailedDialog();
  const click = React.useCallback(
    (url: string) =>
      (e: React.MouseEvent<HTMLElement>): void => {
        if (!hasHostLinkOpener()) return; // 보통 링크(target=_blank) 그대로
        e.preventDefault();
        openExternal(url)
          .then((r) => {
            if (r === 'failed') showFailed(url);
          })
          .catch(() => showFailed(url));
      },
    [showFailed]
  );
  return [click, el];
}

/**
 * 코드에서 바깥 주소 열기(12회차 g3). 링크(a)가 아닌 단추·목록에서 쓴다.
 *  - open(url): 누른 그때 바로 연다. Teams 안은 app.openLink, 밖은 지금처럼 window.open 새 탭(누른 그 자리에서 바로 불림)
 *  - begin(): 주소를 찾은 뒤 여는 곳(services/externalLink beginOpen 설명). 누른 그때 부르고 주소가 나오면 go, 없으면 cancel
 * 주소 복사 창은 Teams 안에서 못 열었을 때만 띄운다(Teams 밖 실패는 지금처럼 각 화면이 알린다). dialog를 화면에 함께 그려야 한다
 */
export function useExternalOpener(): { open: (url: string) => void; begin: () => IPendingOpen; dialog: React.ReactElement } {
  const [showFailed, dialog] = useOpenFailedDialog();
  const after = React.useCallback(
    (url: string, inTeams: boolean, r: Promise<'host' | 'window' | 'failed'>): Promise<'host' | 'window' | 'failed'> =>
      r.then(
        (x) => {
          if (x === 'failed' && inTeams) showFailed(url);
          return x;
        },
        () => {
          if (inTeams) showFailed(url);
          return 'failed' as const;
        }
      ),
    [showFailed]
  );
  const open = React.useCallback((url: string): void => {
    after(url, hasHostLinkOpener(), openExternal(url)).catch(() => undefined);
  }, [after]);
  const begin = React.useCallback((): IPendingOpen => {
    const inTeams = hasHostLinkOpener();
    const p = beginOpen();
    return { go: (url) => after(url, inTeams, p.go(url)), cancel: p.cancel };
  }, [after]);
  return { open, begin, dialog };
}

/**
 * Teams 안 문서 전체의 새 창 링크 잡기(12회차 g3). 웹 앱 맨 위(web/main.tsx)에 한 번 그린다.
 * 채팅·회람·주간 계획 본문처럼 HTML로 그린 링크(safeHtml·wpHtml의 a target=_blank)와, 아직 ExternalLink로 바꾸지 않은 링크를
 * Teams에게 열게 한다. ExternalLink처럼 이미 처리한 누름은 건드리지 않는다(linkToCatch). Teams 밖에서는 아무것도 하지 않는다
 */
export function ExternalLinkCatcher(): React.ReactElement {
  const [showFailed, el] = useOpenFailedDialog();
  React.useEffect(() => {
    const onClick = (e: MouseEvent): void => {
      const url = linkToCatch(e);
      if (!url) return;
      e.preventDefault();
      openExternal(url)
        .then((r) => {
          if (r === 'failed') showFailed(url);
        })
        .catch(() => showFailed(url));
    };
    document.addEventListener('click', onClick);
    return () => document.removeEventListener('click', onClick);
  }, [showFailed]);
  return el;
}

/**
 * 바깥 링크(a). 모양·글은 children·className으로.
 * onClick을 주면 기본 열기 대신 그것을 부른다(누른 뒤 열 주소를 찾는 곳: 팀즈 단체 채팅 열기, 44회차). busy면 찾는 중 표시(aria)
 */
export function ExternalLink(props: {
  href: string;
  className?: string;
  title?: string;
  ariaLabel?: string;
  style?: React.CSSProperties;
  children?: React.ReactNode;
  onClick?: (e: React.MouseEvent<HTMLElement>) => void;
  busy?: boolean;
}): React.ReactElement {
  const [click, el] = useExternalOpen();
  return (
    <>
      <a
        className={props.className}
        style={props.style}
        href={props.href}
        target="_blank"
        rel="noopener noreferrer"
        title={props.title}
        aria-label={props.ariaLabel}
        aria-busy={props.busy || undefined}
        onClick={props.onClick || click(props.href)}
      >
        {props.children}
      </a>
      {el}
    </>
  );
}

/** 바깥 링크 단추(Fluent DefaultButton, href가 있어 a로 그려짐). onClick·busy는 ExternalLink와 같음 */
export function ExternalButton(
  props: { href: string; onClick?: (e: React.MouseEvent<HTMLElement>) => void; busy?: boolean } & Pick<IButtonProps, 'text' | 'title' | 'iconProps' | 'disabled' | 'ariaLabel'>
): React.ReactElement {
  const [click, el] = useExternalOpen();
  const { href, onClick, busy, ...rest } = props;
  return (
    <>
      <DefaultButton {...rest} aria-busy={busy || undefined} href={href} target="_blank" rel="noopener noreferrer" onClick={onClick || click(href)} />
      {el}
    </>
  );
}

/** 바깥 링크를 Fluent Link 모양으로(12회차 g3. 예전 `<Link href target="_blank">` 자리) */
export function ExternalFluentLink(props: { href: string; title?: string; children?: React.ReactNode }): React.ReactElement {
  const [click, el] = useExternalOpen();
  return (
    <>
      <Link href={props.href} target="_blank" rel="noopener noreferrer" title={props.title} onClick={click(props.href)}>
        {props.children}
      </Link>
      {el}
    </>
  );
}
