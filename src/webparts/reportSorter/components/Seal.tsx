import * as React from 'react';
import { Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { Graph, friendlyError } from '../services/graph';
import { audit } from '../services/audit';
import { ISavedSeal, loadSeal, mySealFor, removeSeal, saveSeal, sealFromFile, sealWhere } from '../services/sealStore';
import { useConfirm } from './Confirm';

/** 직인: undefined = 읽는 중 */
export interface ISealState {
  seal?: ISavedSeal;
  ready: boolean;
  err?: string;
  busy?: string;
  put: (f: File) => Promise<void>;
  turn: (on: boolean) => Promise<void>;
  clear: () => Promise<void>;
  retry: () => void;
}

/** 내 직인(본인 OneDrive). 출결 서류와 봉사활동 관리대장이 함께 쓴다 */
export function useSeal(graph: Graph, on: boolean = true): ISealState {
  const [seal, setSeal] = React.useState<ISavedSeal | undefined>();
  const [ready, setReady] = React.useState(false);
  const [err, setErr] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState<string | undefined>();
  useLeaveGuard(!!busy, 'seal');
  const [n, setN] = React.useState(0);
  const live = React.useRef(true);
  React.useEffect(() => {
    live.current = true;
    setErr(undefined);
    if (!on) return undefined;
    loadSeal(graph)
      .then((s) => live.current && setSeal(s))
      .catch((e) => live.current && setErr(`직인을 불러오지 못했습니다. ${friendlyError(e)}`))
      .then(() => live.current && setReady(true), () => undefined);
    return () => {
      live.current = false;
    };
  }, [graph, n, on]);
  const run = async (label: string, f: () => Promise<ISavedSeal | undefined>): Promise<void> => {
    setBusy(label);
    setErr(undefined);
    try {
      const s = await f();
      if (live.current) setSeal(s);
    } catch (e) {
      if (live.current) setErr(friendlyError(e));
    } finally {
      if (live.current) setBusy(undefined);
    }
  };
  return {
    seal,
    ready,
    err,
    busy,
    put: (f) =>
      run('직인을 올리는 중...', async () => {
        const s = await saveSeal(graph, await sealFromFile(f));
        audit('myclass', '직인 올리기', 1);
        return s;
      }),
    turn: (on) => run('바꾸는 중...', () => (seal ? saveSeal(graph, { ...seal, on }) : Promise.resolve(undefined))),
    clear: () =>
      run('지우는 중...', async () => {
        await removeSeal(graph);
        return undefined;
      }),
    retry: () => setN((x) => x + 1)
  };
}

/** 직인 올리기·바꾸기·지우기·찍기 켬끔. place = 찍히는 자리 이름, name = 그 칸에 적힌 선생님 */
export function SealBox({ s, myName, name, place }: { s: ISealState; myName: string; name: string; place: string }): React.ReactElement {
  const [ask, askEl] = useConfirm();
  const input = React.useRef<HTMLInputElement>(null);
  const pick = (
    <input
      ref={input}
      type="file"
      accept="image/png,image/jpeg"
      style={{ display: 'none' }}
      aria-label="직인 그림 파일"
      onChange={(e) => {
        const f = e.target.files && e.target.files[0];
        e.target.value = '';
        if (f) s.put(f).catch(() => undefined);
      }}
    />
  );
  const open = (): void => {
    if (input.current) input.current.click();
  };
  const { seal } = s;
  const stamped = mySealFor(seal, myName, name);
  return (
    <div className={styles.sealBox}>
      {askEl}
      {pick}
      {!s.ready && <Spinner size={SpinnerSize.small} label="내 직인을 확인하는 중..." labelPosition="right" />}
      {s.ready && !seal && !s.err && (
        <>
          <span className={styles.sealText}>
            <b>내 직인</b> 한 번 올려 두면 {place} (인) 자리에 찍힙니다. 흰 종이에 찍은 도장 사진도 됩니다.
          </span>
          <button type="button" className={styles.seatMini} disabled={!!s.busy} onClick={open}>
            {s.busy || '내 직인 올리기'}
          </button>
        </>
      )}
      {seal && (
        <>
          <img className={styles.sealImg} src={`data:image/png;base64,${seal.png}`} alt="내 직인" />
          <span className={styles.sealText}>
            <label className={styles.volCheck}>
              <input type="checkbox" checked={seal.on} disabled={!!s.busy} onChange={(e) => s.turn(e.target.checked).catch(() => undefined)} />
              {place} (인) 자리에 내 직인 찍기
            </label>
            {seal.on && !stamped && (
              <span className={styles.sealNo}>
                {name.trim() ? `${name.trim()} 선생님 이름으로 된 서류라 내 직인은 찍지 않습니다.` : '이름이 비어 있어 직인을 찍지 않습니다.'}
              </span>
            )}
          </span>
          <button type="button" className={styles.seatMini} disabled={!!s.busy} onClick={open}>
            {s.busy || '바꾸기'}
          </button>
          <button
            type="button"
            className={`${styles.seatMini} ${styles.seatDanger}`}
            disabled={!!s.busy}
            onClick={async () => {
              if (await ask('올려 둔 직인을 지웁니다. 이미 받은 서류는 그대로입니다.', '지우기')) await s.clear();
            }}
          >
            지우기
          </button>
        </>
      )}
      {s.err && (
        <span className={styles.sealNo} role="alert">
          {s.err}{' '}
          <button type="button" className={styles.linkBtn} onClick={seal || s.err.indexOf('불러오지') < 0 ? open : s.retry}>
            {seal || s.err.indexOf('불러오지') < 0 ? '다른 그림 고르기' : '다시 시도'}
          </button>
        </span>
      )}
      {(seal || s.ready) && <small className={styles.muted}>나만 볼 수 있게 {sealWhere()}에 저장합니다.</small>}
    </div>
  );
}
