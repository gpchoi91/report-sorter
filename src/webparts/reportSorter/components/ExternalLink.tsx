import * as React from 'react';
import { DefaultButton, Dialog, DialogFooter, IButtonProps, PrimaryButton, TextField } from '@fluentui/react';
import { OPEN_FAILED_TEXT, OPEN_FAILED_TITLE, hasHostLinkOpener, openExternal } from '../services/externalLink';
import { copyText } from './Confirm';
import { dialogFooterStyles } from './dialogStyles';

/**
 * 바깥 링크 누르기(11회차 g3). Teams 안(웹 앱이 app.openLink를 넣어 줌)에서는 링크 기본 동작을 막고 Teams에게 열게 하고,
 * 실패하면 window.open, 그래도 안 되면 주소 복사 창을 띄운다. Teams 밖(웹·SPFx)에서는 아무것도 막지 않아 보통 링크(새 탭)로 열린다.
 */
export function useExternalOpen(): [(url: string) => (e: React.MouseEvent<HTMLElement>) => void, React.ReactElement] {
  const [failed, setFailed] = React.useState<string | undefined>();
  const [copied, setCopied] = React.useState(false);
  const click = React.useCallback(
    (url: string) =>
      (e: React.MouseEvent<HTMLElement>): void => {
        if (!hasHostLinkOpener()) return; // 보통 링크(target=_blank) 그대로
        e.preventDefault();
        openExternal(url)
          .then((r) => {
            if (r === 'failed') {
              setCopied(false);
              setFailed(url);
            }
          })
          .catch(() => setFailed(url));
      },
    []
  );
  const el = (
    <Dialog hidden={!failed} onDismiss={() => setFailed(undefined)} dialogContentProps={{ title: OPEN_FAILED_TITLE, subText: OPEN_FAILED_TEXT }}>
      <TextField readOnly multiline autoAdjustHeight value={failed || ''} onFocus={(e) => (e.target as HTMLTextAreaElement).select()} aria-label="열 주소" />
      {copied && <p>주소를 복사했어요.</p>}
      <DialogFooter styles={dialogFooterStyles}>
        <PrimaryButton key="copy" text="주소 복사" onClick={() => {
            copyText(failed || '')
              .then((ok) => setCopied(ok))
              .catch(() => undefined);
          }} />
        <DefaultButton key="close" text="닫기" onClick={() => setFailed(undefined)} />
      </DialogFooter>
    </Dialog>
  );
  return [click, el];
}

/** 바깥 링크(a). 모양·글은 children·className으로 */
export function ExternalLink(props: {
  href: string;
  className?: string;
  title?: string;
  ariaLabel?: string;
  children?: React.ReactNode;
}): React.ReactElement {
  const [click, el] = useExternalOpen();
  return (
    <>
      <a className={props.className} href={props.href} target="_blank" rel="noopener noreferrer" title={props.title} aria-label={props.ariaLabel} onClick={click(props.href)}>
        {props.children}
      </a>
      {el}
    </>
  );
}

/** 바깥 링크 단추(Fluent DefaultButton, href가 있어 a로 그려짐) */
export function ExternalButton(props: { href: string } & Pick<IButtonProps, 'text' | 'title' | 'iconProps' | 'disabled' | 'ariaLabel'>): React.ReactElement {
  const [click, el] = useExternalOpen();
  const { href, ...rest } = props;
  return (
    <>
      <DefaultButton {...rest} href={href} target="_blank" rel="noopener noreferrer" onClick={click(href)} />
      {el}
    </>
  );
}
