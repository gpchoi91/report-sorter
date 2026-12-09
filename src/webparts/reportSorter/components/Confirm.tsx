import * as React from 'react';
import { DefaultButton, Dialog, DialogFooter, DialogType, PrimaryButton, TextField } from '@fluentui/react';

/** Teams 안(iframe)에서는 window.confirm/prompt가 막혀 있어 앱 안 대화상자를 쓴다 */
export function useConfirm(): [(message: string, okText?: string, opts?: { cancelText?: string }) => Promise<boolean>, React.ReactElement] {
  const [state, setState] = React.useState<{ message: string; okText: string; cancelText?: string; resolve: (b: boolean) => void } | undefined>();
  const ask = React.useCallback(
    (message: string, okText = '확인', opts?: { cancelText?: string }) =>
      new Promise<boolean>((resolve) => setState({ message, okText, cancelText: opts && opts.cancelText, resolve })),
    []
  );
  const close = (v: boolean): void => {
    if (state) state.resolve(v);
    setState(undefined);
  };
  const el = (
    <Dialog
      hidden={!state}
      onDismiss={() => close(false)}
      dialogContentProps={{ type: DialogType.normal, title: '확인', subText: state?.message }}
      modalProps={{ isBlocking: true }}
    >
      <DialogFooter>
        <PrimaryButton text={state?.okText || '확인'} onClick={() => close(true)} />
        <DefaultButton text={state?.cancelText || '취소'} onClick={() => close(false)} />
      </DialogFooter>
    </Dialog>
  );
  return [ask, el];
}

/** 클립보드 복사. 막혀 있으면 예전 방식(execCommand)으로 한 번 더 시도 */
export async function copyText(text: string): Promise<boolean> {
  try {
    await navigator.clipboard.writeText(text);
    return true;
  } catch {
    try {
      const ta = document.createElement('textarea');
      ta.value = text;
      ta.style.position = 'fixed';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.select();
      const ok = document.execCommand('copy');
      ta.remove();
      return ok;
    } catch {
      return false;
    }
  }
}

/** 복사가 끝내 안 될 때 글을 보여 주고 직접 복사하게 하는 대화상자 */
export function useCopyFallback(): [(title: string, text: string) => void, React.ReactElement] {
  const [s, setS] = React.useState<{ title: string; text: string } | undefined>();
  const el = (
    <Dialog hidden={!s} onDismiss={() => setS(undefined)} dialogContentProps={{ title: s?.title, subText: 'Ctrl+C로 복사하세요.' }}>
      <TextField readOnly multiline autoAdjustHeight value={s?.text || ''} onFocus={(e) => (e.target as HTMLTextAreaElement).select()} />
      <DialogFooter>
        <PrimaryButton text="닫기" onClick={() => setS(undefined)} />
      </DialogFooter>
    </Dialog>
  );
  return [(title, text) => setS({ title, text }), el];
}
