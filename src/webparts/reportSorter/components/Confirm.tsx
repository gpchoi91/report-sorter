import * as React from 'react';
import { DefaultButton, Dialog, DialogFooter, DialogType, PrimaryButton, TextField } from '@fluentui/react';
import { KEEP_ORDER_CLASS, dialogFooterStyles } from './dialogStyles';

const red = (bg: string): { background: string; borderColor: string; color: string } => ({ background: bg, borderColor: bg, color: '#fff' });
const RED = { root: red('#b3243b'), rootHovered: red('#971c30'), rootPressed: red('#7f1728') };

/** 확인창 문구를 줄 단위로 나눈다. '• '로 시작하는 줄은 글머리 줄(내어쓰기) */
export function confirmLines(message: string): { text: string; bullet: boolean }[] {
  return String(message || '')
    .split(/\r?\n/)
    .filter((l) => l.trim() !== '')
    .map((l) => {
      const m = /^\s*[•·]\s?(.*)$/.exec(l);
      return m ? { text: m[1], bullet: true } : { text: l, bullet: false };
    });
}

export interface IConfirmOptions {
  /** 닫는 단추 이름(기본 '취소'). 취소하는 동작의 확인창은 '닫기' */
  cancelText?: string;
  /**
   * 닫는 단추(cancelText)를 기본 동작으로: 주 단추 모양·처음 포커스·앞자리에 두고, 확인 단추는 보통 단추로.
   * Enter 한 번에 되돌릴 수 없는 일(지우기 등)이 일어나지 않게 할 때 쓴다
   */
  safe?: boolean;
  /** 창 제목(기본 '확인') */
  title?: string;
  /** 많이 지우는 일: 확인 단추를 빨갛게, 처음 포커스는 '취소'에 */
  danger?: boolean;
  /** 두 단추가 모두 '하기'일 때: '취소' 단추를 하나 더 두고, 취소·Esc로 닫으면 답을 돌려주기 전에 부른다(R3I-6) */
  onDismiss?: () => void;
}

/** Teams 안(iframe)에서는 window.confirm/prompt가 막혀 있어 앱 안 대화상자를 쓴다.
 *  문구의 줄바꿈(\n)은 그대로 보이고, '• '로 시작하는 줄은 글머리 목록으로 내어쓴다. */
export function useConfirm(): [(message: string, okText?: string, opts?: IConfirmOptions) => Promise<boolean>, React.ReactElement] {
  const [state, setState] = React.useState<
    { message: string; okText: string; cancelText: string; safe?: boolean; title?: string; danger?: boolean; onDismiss?: () => void; resolve: (b: boolean) => void } | undefined
  >();
  const ask = React.useCallback(
    (message: string, okText = '확인', opts?: IConfirmOptions) =>
      new Promise<boolean>((resolve) => setState({ message, okText, cancelText: opts?.cancelText || '취소', safe: !!opts?.safe, title: opts?.title, danger: !!opts?.danger, onDismiss: opts?.onDismiss, resolve })),
    []
  );
  const close = (v: boolean): void => {
    if (state) state.resolve(v);
    setState(undefined);
  };
  const dismiss = (): void => {
    if (state && state.onDismiss) state.onDismiss();
    close(false);
  };
  const lines = confirmLines(state?.message || '');
  const el = (
    <Dialog
      hidden={!state}
      onDismiss={dismiss}
      dialogContentProps={{ type: DialogType.normal, title: state?.title || '확인', ...(state?.title ? { styles: { title: { wordBreak: 'keep-all' } } } : {}) }}
      modalProps={{ isBlocking: true, focusTrapZoneProps: state?.safe || state?.danger ? { firstFocusableSelector: 'rsConfirmSafe' } : undefined }}
    >
      <div style={{ whiteSpace: 'pre-line', wordBreak: 'keep-all', overflowWrap: 'anywhere', lineHeight: 1.55 }}>
        {lines.map((l, i) =>
          l.bullet ? (
            <div key={i} style={{ display: 'flex', gap: 6, paddingLeft: 4, marginTop: 4 }}>
              <span aria-hidden="true" style={{ flex: '0 0 auto' }}>•</span>
              <span style={{ flex: '1 1 auto', minWidth: 0 }}>{l.text}</span>
            </div>
          ) : (
            <div key={i} style={{ marginTop: i ? 6 : 0 }}>{l.text}</div>
          )
        )}
      </div>
      {/* 단추는 DialogFooter의 직접 자식으로 둔다(조각 <>…</>으로 묶으면 두 단추가 한 칸(.ms-Dialog-action)에 들어가
          단추 사이 여백·좁은 화면 세로 쌓기가 단추마다 걸리지 않음, R9U-1) */}
      <DialogFooter styles={dialogFooterStyles}>
        {state?.safe && <PrimaryButton key="safe-close" className="rsConfirmSafe" text={state.cancelText} onClick={() => close(false)} />}
        {state?.safe && <DefaultButton key="safe-ok" text={state.okText} onClick={() => close(true)} />}
        {state?.danger && <DefaultButton key="danger-close" className="rsConfirmSafe" text={state.cancelText} onClick={() => close(false)} />}
        {state?.danger && <PrimaryButton key="danger-ok" className={KEEP_ORDER_CLASS} text={state.okText} styles={RED} onClick={() => close(true)} />}
        {!state?.safe && !state?.danger && <PrimaryButton key="ok" text={state?.okText || '확인'} onClick={() => close(true)} />}
        {!state?.safe && !state?.danger && <DefaultButton key="close" text={state?.cancelText || '취소'} onClick={() => close(false)} />}
        {state?.onDismiss && <DefaultButton key="dismiss" text="취소" onClick={dismiss} />}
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
    <Dialog hidden={!s} onDismiss={() => setS(undefined)} dialogContentProps={{ title: s?.title, subText: 'Ctrl+C로 복사해 주세요.' }}>
      <TextField readOnly multiline autoAdjustHeight value={s?.text || ''} onFocus={(e) => (e.target as HTMLTextAreaElement).select()} />
      <DialogFooter styles={dialogFooterStyles}>
        <PrimaryButton text="닫기" onClick={() => setS(undefined)} />
      </DialogFooter>
    </Dialog>
  );
  return [(title, text) => setS({ title, text }), el];
}

export type SaveChoice = 'save' | 'discard' | 'cancel';

/**
 * 저장하지 않은 내용이 있을 때 묻는 창: '저장하고 {동작}'(주 단추) · '저장하지 않고 {동작}' · '취소'.
 * verb 예: '바꾸기', '이동', '나가기'
 */
export function useSaveConfirm(): [(message: string, verb: string) => Promise<SaveChoice>, React.ReactElement] {
  const [state, setState] = React.useState<{ message: string; verb: string; resolve: (c: SaveChoice) => void } | undefined>();
  const ask = React.useCallback((message: string, verb: string) => new Promise<SaveChoice>((resolve) => setState({ message, verb, resolve })), []);
  const close = (c: SaveChoice): void => {
    if (state) state.resolve(c);
    setState(undefined);
  };
  const el = (
    <Dialog
      hidden={!state}
      onDismiss={() => close('cancel')}
      dialogContentProps={{ type: DialogType.normal, title: '확인' }}
      modalProps={{ isBlocking: true }}
      minWidth={360}
      // 넓은 화면에서 세 단추(≈430px)가 한 줄에 들어가게(기본 최대 폭 340px이면 1개+2개로 들쭉날쭉, R9U-2).
      // 480~551px 폭에서도 화면 양 끝에 여백을 남기게(R10U-11: 숫자 520만 주면 Modal 기본 calc(100% - 32px)를 이겨 화면 끝에 붙음)
      maxWidth="min(520px, calc(100% - 32px))"
    >
      <div style={{ whiteSpace: 'pre-line', wordBreak: 'keep-all', overflowWrap: 'anywhere', lineHeight: 1.55 }}>{state?.message || ''}</div>
      <DialogFooter styles={dialogFooterStyles}>
        <PrimaryButton text={`저장하고 ${state?.verb || '계속'}`} onClick={() => close('save')} />
        <DefaultButton text={`저장하지 않고 ${state?.verb || '계속'}`} onClick={() => close('discard')} />
        <DefaultButton text="취소" onClick={() => close('cancel')} />
      </DialogFooter>
    </Dialog>
  );
  return [ask, el];
}
