import * as React from 'react';
import { DefaultButton, Dialog, DialogFooter, DialogType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import css from './TtMake.module.scss';
import { audit } from '../services/audit';
import { IAppConfig, IAppData, effectiveAdmins } from '../services/config';
import { featureLabel } from '../services/featureLabels';
import { Graph } from '../services/graph';
import { CHAT_CUT_MSG, failName, mayHaveArrived } from '../services/limits';
import { textHtml } from '../services/myClass';
import { IAiAsk, IAiCond } from '../services/ttAi';
import { TT_ACCEPT } from '../services/ttRead';
import { EFFORTS, claudeWhere, effortOf, keyTail, modelHint, modelName, modelOf } from '../services/ttClaude';
import { josa } from '../services/roleGuard';
import { ExternalLink } from './ExternalLink';
import { JobChip } from './TtParts';
import { IClaudeFound, IClaudeUse } from './useClaude';
import { ITtAi } from './useTtAi';
import { DetailFold } from './ViewBoundary';
import { dialogFooterStyles } from './dialogStyles';
import { useLeaveGuard } from './useLeaveGuard';

const EXAMPLES: { t: string; add: string }[] = [
  { t: '못 하는 시간', add: '○○○ 선생님은 화요일 오후에 수업을 빼 줘.' },
  { t: '이어서 하는 수업', add: '음악은 두 시간씩 이어서 해 줘.' },
  { t: '합반', add: '1학년 1반과 2반 진로는 합반으로 해 줘.' },
  { t: '하루 최대 시간', add: '하루에 많아도 4시간까지만 넣어 줘.' }
];

interface IWho {
  graph: Graph;
  config: IAppConfig;
  data: IAppData;
}
export type AskFn = (message: string, okText?: string) => Promise<boolean>;
/** 반 배정도 함께 쓰는 AI 고르기·오류 칸이 보는 것 */
export type IAiBase = Pick<ITtAi, 'who' | 'name' | 'err' | 'clearErr' | 'admin' | 'stop'> & { busy?: { done: number; total: number } };
/** 키를 만드는 곳(공식 문서의 API keys 화면) */
const KEY_PAGE = 'https://platform.claude.com/keys/api-keys';

/** 클로드 설정 칸: 키를 확인하면 쓸 수 있는 모델과 노력을 고른다. 저장하기 전에는 아무 데도 남기지 않는다 */
function ClaudeSetup({ who, ask }: { who: IClaudeUse; ask: AskFn }): React.ReactElement {
  const id = React.useId();
  const head = React.useRef<HTMLHeadingElement>(null);
  /** 누른 단추가 사라지거나 잠기면 자판 위치를 다음 칸으로 옮긴다 */
  const move = (to: string): void => {
    setTimeout(() => {
      const el = document.getElementById(`${id}${to}`);
      if (el && (!document.activeElement || document.activeElement === document.body)) el.focus();
    });
  };
  React.useEffect(() => {
    if (who.key && head.current) head.current.focus();
  }, []);
  const [text, setText] = React.useState('');
  const [other, setOther] = React.useState(!who.key);
  const [got, setFound] = React.useState<IClaudeFound | undefined>();
  // 저장해 둔 키를 쓸 때는 늘 지금 키의 것으로(그 사이 다른 창에서 키를 바꿨어도 옛 키로 저장하지 않게)
  const found = other ? got : who.key && who.models.length ? { key: who.key, models: who.models } : undefined;
  const [pick, setPick] = React.useState<{ model?: string; line?: string; effort?: string }>({ model: who.model && who.model.id, line: who.model && who.model.line, effort: who.effort });
  const model = found && modelOf(found.models, pick.model, pick.line);
  const effort = effortOf(model, pick.effort);
  const busy = !!who.busy && who.busy !== 'look';
  const check = async (): Promise<void> => {
    const r = await who.check(other ? text : undefined);
    if (r) setFound(r);
    move(r ? 'm' : other ? 'k' : 'c');
  };
  const drop = async (): Promise<void> => {
    if (await ask('이 앱에 저장한 클로드 API 키를 지울까요?\n원드라이브의 지난 버전에는 남을 수 있습니다. 키를 완전히 못 쓰게 하려면 클로드 콘솔에서도 지워 주세요.', '키 지우기')) await who.dropKey();
  };
  return (
    <div className={css.claude}>
      <h4 ref={head} tabIndex={-1}>
        {who.key ? '클로드 설정' : '클로드를 처음 쓸 때 한 번만 정합니다'}
      </h4>
      {other ? (
        <label className={css.aiLab} htmlFor={`${id}k`}>
          API 키
        </label>
      ) : (
        <b className={css.aiLab}>API 키</b>
      )}
      <div className={css.line}>
        {other ? (
          <>
            <input
              id={`${id}k`}
              type="password"
              autoComplete="off"
              spellCheck={false}
              className={css.key}
              placeholder="sk-ant-로 시작하는 키 붙여 넣기"
              value={text}
              disabled={busy}
              onChange={(e) => {
                setText(e.target.value);
                setFound(undefined);
                if (who.err) who.clearErr();
              }}
              onKeyDown={(e) => e.key === 'Enter' && text.trim() && void check()}
            />
            <button type="button" className={css.btn} disabled={busy || !text.trim() || !!found} onClick={() => void check()}>
              {who.busy === 'check' ? '확인하는 중...' : found ? '✓ 맞는 키' : '키 확인하기'}
            </button>
          </>
        ) : (
          <>
            <span>{keyTail(who.key || '')}</span>
            {!found && (
              <button id={`${id}c`} type="button" className={css.btn} disabled={busy} onClick={() => void check()}>
                {who.busy === 'check' ? '확인하는 중...' : '키 확인하기'}
              </button>
            )}
            <button type="button" className={css.btn} disabled={busy} onClick={() => (setOther(true), setFound(undefined), who.clearErr(), move('k'))}>
              다른 키 넣기
            </button>
            <button type="button" className={css.btn} disabled={busy} title={claudeWhere()} onClick={() => void drop()}>
              키 지우기
            </button>
          </>
        )}
      </div>
      {who.err && (
        <p className={css.badText} role="alert" style={{ margin: '8px 0 0' }}>
          {typeof who.err === 'string' ? who.err : who.err.message}
        </p>
      )}
      <p className={css.muted} style={{ margin: '6px 0 0' }}>
        키는 선생님 본인의 원드라이브에만 저장됩니다. 다른 선생님과 관리자 화면에는 보이지 않습니다.
        {other && (
          <>
            {' '}
            키는 <ExternalLink href={KEY_PAGE}>클로드 콘솔</ExternalLink>에서 만듭니다.
          </>
        )}
      </p>
      <div className={css.claudeRow}>
        <div>
          <label className={css.aiLab} htmlFor={`${id}m`}>
            모델
          </label>
          <select id={`${id}m`} value={model ? model.id : ''} disabled={busy || !found} style={{ width: '100%' }} onChange={(e) => setPick({ model: e.target.value, line: ((found ? found.models : []).filter((m) => m.id === e.target.value)[0] || {}).line, effort: pick.effort })}>
            {!found && <option value="">키를 먼저 확인해 주세요</option>}
            {(found ? found.models : []).map((m) => (
              <option key={m.id} value={m.id}>
                {modelName(m)}
                {modelHint(m) ? ` (${modelHint(m)})` : ''}
              </option>
            ))}
          </select>
          <p className={css.muted}>이 키로 쓸 수 있는 모델입니다. 같은 종류의 새 모델이 나오면 저절로 바뀝니다.</p>
        </div>
        <div>
          <b className={css.aiLab}>노력</b>
          {model && !model.efforts.length ? (
            <p className={css.muted}>이 모델은 노력을 고르지 않습니다.</p>
          ) : (
            <>
              <span className={`${css.seg} ${css.segWide}`} role="group" aria-label="노력">
                {(model ? model.efforts : Object.keys(EFFORTS)).map((x) => (
                  <button key={x} type="button" aria-pressed={!!model && x === effort} disabled={busy || !model} onClick={() => setPick({ model: model && model.id, line: model && model.line, effort: x })}>
                    {EFFORTS[x] || x}
                  </button>
                ))}
              </span>
              <p className={css.muted}>높을수록 꼼꼼하지만 느리고 요금이 더 듭니다.</p>
            </>
          )}
        </div>
      </div>
      <p className={css.fee}>💳 API 요금은 클로드 구독과 따로, 키를 만든 계정으로 나옵니다.</p>
      <div className={css.line}>
        <button type="button" className={`${css.btn} ${css.aiBtn}`} disabled={busy || !found || !model} onClick={() => found && void who.save(found.key, model, effort, found.models)}>
          {who.busy === 'save' ? '저장하는 중...' : '저장하고 쓰기'}
        </button>
        <button type="button" className={css.btn} disabled={busy} onClick={who.closeSetup}>
          취소
        </button>
      </div>
    </div>
  );
}
/** 클로드를 쓰는 중: 고른 것 한 줄 */
function ClaudeLine({ ai, off }: { ai: IAiBase; off: boolean }): React.ReactElement {
  const { who } = ai;
  const { spent } = who;
  return (
    <div className={css.claude}>
      <div className={css.line}>
        <b>{(who.busy === 'check' || who.busy === 'look') && !who.models.length ? '모델을 확인하는 중...' : who.model ? modelName(who.model) : '모델 없음'}</b>
        {who.effort && <span>· 노력 {EFFORTS[who.effort] || who.effort}</span>}
        {!who.note && <span className={css.okTag}>내 키 저장됨</span>}
        <button type="button" className={`${css.btn} ${css.push}`} data-claude-set disabled={off || (!!who.busy && who.busy !== 'look')} onClick={who.openSetup}>
          설정 바꾸기
        </button>
      </div>
      {who.err && (
        <div className={css.line} role="alert" style={{ marginTop: 8 }}>
          <span className={css.badText}>{typeof who.err === 'string' ? who.err : who.err.message}</span>
          <button type="button" className={css.btn} disabled={off || !!who.busy} onClick={() => void who.check()}>
            다시 확인
          </button>
        </div>
      )}
      {typeof who.err === 'object' && ai.admin && <DetailFold detail={who.err.raw} />}
      {spent.n > 0 && (
        <p className={css.muted} style={{ margin: '6px 0 0' }}>
          이 화면에서 클로드를 {spent.n}번 불렀습니다. 쓴 양은 보낸 글 {spent.sent.toLocaleString()}토큰, 받은 글 {spent.got.toLocaleString()}토큰입니다.
        </p>
      )}
    </div>
  );
}

/** 코파일럿과 클로드 중 고르기. short = 좁은 칸(말로 고치기)이라 설명을 뺀다 */
export function AiPick({ ai, off, ask, short }: { ai: IAiBase; off: boolean; ask: AskFn; short?: boolean }): React.ReactElement | null {
  const { who } = ai;
  const id = React.useId();
  // 설정을 닫으면 '설정 바꾸기'(코파일럿으로 돌아갔으면 고른 AI)로 자판 위치를 옮긴다
  const box = React.useRef<HTMLDivElement>(null);
  const was = React.useRef(false);
  const open = who.by === 'claude' && who.setup;
  React.useEffect(() => {
    const back = (): void => {
      if (!box.current || document.activeElement !== document.body) return;
      const el = box.current.querySelector<HTMLElement>('[data-claude-set]') || box.current.querySelector<HTMLElement>('input:checked');
      if (el) el.focus();
    };
    if (was.current && !open) {
      back();
      // 키 지우기는 확인창이 사라진 뒤에
      setTimeout(back, 600);
    }
    was.current = open;
  }, [open]);
  if (!who.can) return null;
  const card = (by: 'copilot' | 'claude', name: string, text: string): React.ReactElement => (
    <label className={`${css.aiCard} ${who.by === by ? css.aiCardOn : ''}`}>
      <input type="radio" name={`${id}ai`} checked={who.by === by} onChange={() => who.choose(by)} />
      <span>
        <b>{name}</b>
        {!short && <span className={css.muted}>{text}</span>}
      </span>
    </label>
  );
  return (
    <div ref={box}>
      <fieldset className={css.aiCards} disabled={off || (!!who.busy && who.busy !== 'look')} aria-label="쓸 AI">
        {card('copilot', '코파일럿', '학교 계정의 코파일럿 라이선스로 씁니다')}
        {card('claude', '클로드', '내 API 키로 씁니다')}
      </fieldset>
      {who.by === 'claude' && (who.busy === 'load' ? null : who.setup ? <ClaudeSetup who={who} ask={ask} /> : <ClaudeLine ai={ai} off={off} />)}
      {who.note && <p className={css.warnText}>{who.note}</p>}
    </div>
  );
}
/** 클로드 설정을 정하는 동안에는 자료와 적는 칸을 감춘다 */
const setting = (ai: ITtAi): boolean => ai.who.by === 'claude' && ai.who.setup && !ai.busy && !ai.result;

/** 관리자에게 라이선스 요청 채팅: 보낼 글을 먼저 보여 주고, 누를 때만 보낸다 */
function AskAdmin(p: IWho & { denied: boolean; done: (text: string) => void; feature: string }): React.ReactElement | null {
  const mine = [p.data.me.mail, p.data.me.userPrincipalName].map((x) => String(x || '').toLowerCase());
  const to = effectiveAdmins(p.config, p.data.settings).filter((x) => mine.indexOf(String(x.email || '').trim().toLowerCase()) < 0);
  const [text, setText] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState(false);
  const [err, setErr] = React.useState('');
  useLeaveGuard(busy, 'ttAsk');
  if (!to.length) return null;
  const names = to.map((x) => x.name).join(', ');
  const send = async (): Promise<void> => {
    setBusy(true);
    setErr('');
    const lost: string[] = [];
    // 응답이 끊기면 이미 갔을 수 있어, 못 보냈다고 하지 않는다
    let cut = false;
    for (const a of to)
      try {
        const u = await p.graph.call<{ id: string }>('GET', `/users/${encodeURIComponent(a.email!.trim())}?$select=id`);
        await p.graph.sendOneOnOne(p.data.me.id, u.id, textHtml(text || ''));
      } catch (e) {
        lost.push(failName(a.name, e));
        cut = cut || mayHaveArrived(e);
      }
    setBusy(false);
    if (lost.length === to.length) {
      setErr(cut ? CHAT_CUT_MSG : '보내지 못했습니다. 잠시 뒤 다시 누르거나 관리자에게 직접 말씀해 주세요.');
      return;
    }
    audit(p.feature, '코파일럿 라이선스 요청', to.length - lost.length);
    setText(undefined);
    p.done(lost.length ? `요청을 보냈습니다. ${lost.join(', ')} 선생님께는 보내지 못했습니다.` : `${names} 선생님께 요청을 보냈습니다.`);
  };
  return (
    <>
      <button type="button" className={`${css.btn} ${css.pri}`} onClick={() =>
          setText(
            p.denied
              ? `안녕하세요. 편의 기능의 ${featureLabel(p.feature)}에서 코파일럿을 쓰려는데 제 계정에 권한이 없다고 나옵니다. 코파일럿을 쓸 수 있는지 봐 주실 수 있을까요?`
              : `안녕하세요. 편의 기능의 ${featureLabel(p.feature)}에서 코파일럿을 쓰려는데 제 계정에 라이선스가 없다고 나옵니다. 코파일럿 라이선스를 넣어 주실 수 있을까요?`
          )
        }>
        관리자에게 요청하기
      </button>
      <Dialog hidden={text === undefined} onDismiss={() => !busy && setText(undefined)} dialogContentProps={{ type: DialogType.normal, title: '관리자에게 요청하기' }} modalProps={{ isBlocking: true }} minWidth={340}>
        <p style={{ marginTop: 0, wordBreak: 'keep-all' }}>{names} 선생님께 1:1 채팅으로 보냅니다.</p>
        <TextField ariaLabel="보낼 글" multiline rows={4} styles={{ field: { wordBreak: 'keep-all' } }} value={text || ''} onChange={(_, v) => setText(v || '')} />
        {err && <p role="alert" style={{ wordBreak: 'keep-all', color: 'var(--rs-bad, #a4262c)' }}>{err}</p>}
        <DialogFooter styles={dialogFooterStyles}>
          <PrimaryButton text={busy ? '보내는 중...' : '보내기'} disabled={busy || !(text || '').trim()} onClick={() => void send()} />
          <DefaultButton text="취소" disabled={busy} onClick={() => setText(undefined)} />
        </DialogFooter>
      </Dialog>
    </>
  );
}

/** '코파일럿으로'·'클로드로'처럼 조사를 맞춘 이름 */
const by = (ai: ITtAi, a: string, b: string): string => ai.name + josa(ai.name, a, b);

/** 안 될 때는 늘 짧은 한 줄. 긴 원문은 관리자만 '자세히'에서 */
export function AiError(p: IWho & { ai: IAiBase; byHand?: () => void; keep: string; feature?: string }): React.ReactElement | null {
  const { ai } = p;
  const [sent, setSent] = React.useState('');
  React.useEffect(() => setSent(''), [ai.err]);
  if (!ai.err) return null;
  return (
    <div className={css.aiErr} role="alert">
      <b>{ai.err.message}</b>
      {sent && <p>{sent}</p>}
      <div className={css.line} style={{ marginTop: 10 }}>
        {ai.who.by === 'copilot' && (ai.err.kind === 'license' || ai.err.kind === 'denied') && !sent && <AskAdmin feature={p.feature || 'ttMake'} denied={ai.err.kind === 'denied'} graph={p.graph} config={p.config} data={p.data} done={setSent} />}
        {ai.who.by === 'claude' && ['key', 'blocked', 'model', 'denied'].indexOf(ai.err.kind) >= 0 && (
          <button type="button" className={`${css.btn} ${css.pri}`} onClick={() => (ai.clearErr(), ai.who.openSetup())}>
            클로드 설정 바꾸기
          </button>
        )}
        {p.byHand && (
          <button type="button" className={css.btn} onClick={() => (ai.clearErr(), p.byHand!())}>
            직접 넣기로 계속하기
          </button>
        )}
      </div>
      {ai.err.kind === 'license' && ai.admin && <p style={{ marginBottom: 0 }}>관리자이시면 Microsoft 365 관리 센터에서 이 계정에 라이선스를 넣으면 됩니다.</p>}
      <p className={css.muted} style={{ marginBottom: 0 }}>
        {p.keep}
      </p>
      {ai.admin && <DetailFold detail={ai.err.raw} />}
    </div>
  );
}

export function Busy({ ai, what }: { ai: Pick<IAiBase, 'busy' | 'stop'>; what: string }): React.ReactElement {
  const b = ai.busy!;
  return (
    <div className={css.line} role="status" style={{ marginTop: 10 }}>
      <Spinner size={SpinnerSize.small} />
      <span>
        {what}
        {b.total > 1 ? ` ${b.done}/${b.total}` : ''} <span className={css.muted}>창을 닫지 마세요.</span>
      </span>
      <button type="button" className={css.btn} onClick={ai.stop}>
        그만두기
      </button>
    </div>
  );
}

type IFill = IWho & { ai: ITtAi; empty: boolean; byHand: () => void; ask: AskFn };
/** AI로 채우기: 자료 올리기 + 원하는 내용 적기 */
export function TtAiFill(p: IFill): React.ReactElement {
  const { ai } = p;
  return (
    <div className={css.ai}>
      <div className={css.line}>
        <h3>✨ AI로 채우기</h3>
        {!ai.who.can && <span className={`${css.aiTag} ${css.push}`}>코파일럿 라이선스 필요</span>}
      </div>
      <AiPick ai={ai} off={!!ai.busy} ask={p.ask} />
      {!setting(ai) && <FillForm {...p} />}
    </div>
  );
}
function FillForm(p: IFill): React.ReactElement {
  const { ai } = p;
  const pick = React.useRef<HTMLInputElement>(null);
  const [over, setOver] = React.useState(false);
  const reading = ai.files.some((f) => !!f.busy);
  const ready = ai.files.some((f) => !!f.sheets) || !!ai.wish.trim();
  return (
    <>
      <AiError {...p} byHand={p.byHand} keep="올린 자료와 적은 내용은 그대로 남아 있습니다." />
      <p className={css.aiLab}>
        1. 자료 올리기 <span className={css.muted}>없으면 건너뛰어도 됩니다</span>
      </p>
      <div
        className={`${css.drop} ${over ? css.dropOn : ''}`}
        onDragOver={(e) => {
          e.preventDefault();
          setOver(true);
        }}
        onDragLeave={() => setOver(false)}
        onDrop={(e) => {
          e.preventDefault();
          setOver(false);
          if (!ai.busy) ai.add(Array.from(e.dataTransfer.files));
        }}
      >
        <button type="button" className={css.dropBtn} disabled={!!ai.busy} onClick={() => pick.current && pick.current.click()}>
          📎 여기에 끌어 놓거나 <u>파일 고르기</u>
        </button>
        <span className={css.muted}>엑셀, 한글, PDF, 사진</span>
        <input
          ref={pick}
          type="file"
          accept={TT_ACCEPT}
          multiple
          hidden
          onChange={(e) => {
            const l = Array.from(e.target.files || []);
            e.target.value = '';
            if (l.length) ai.add(l);
          }}
        />
        {ai.files.length > 0 && (
          <div className={css.files}>
            {ai.files.map((f) => (
              <span key={f.id} className={`${css.file} ${f.err ? css.fileBad : ''}`}>
                <span>
                  {f.name}
                  {f.busy && <span className={css.muted}> {f.busy}</span>}
                  {f.err && <span> {f.err}</span>}
                </span>
                <button type="button" aria-label={`${f.name} 빼기`} disabled={!!ai.busy} onClick={() => ai.drop(f.id)}>
                  ✕
                </button>
              </span>
            ))}
          </div>
        )}
      </div>
      {ai.hidden.length > 0 && (
        <div className={css.line} style={{ marginTop: 8 }}>
          <span className={css.muted}>학생 이름과 같아 가리고 보냅니다. 선생님이면 이름을 누르세요.</span>
          {ai.hidden.slice(0, 12).map((n) => (
            <button key={n} type="button" className={css.btn} onClick={() => ai.unhide(n)}>
              {n}
            </button>
          ))}
          {ai.hidden.length > 12 && <span className={css.muted}>외 {ai.hidden.length - 12}명</span>}
        </div>
      )}
      <label className={css.aiLab} htmlFor="tt-ai-wish">
        2. 원하는 내용 적기
      </label>
      <textarea
        id="tt-ai-wish"
        className={css.wish}
        rows={4}
        maxLength={2000}
        value={ai.wish}
        disabled={!!ai.busy}
        placeholder={'하고 싶은 것만 짧게 적으세요.\n보기: 김하늘 선생님은 화요일 오후를 빼 줘.'}
        onChange={(e) => ai.setWish(e.target.value)}
      />
      <div className={css.line} style={{ gap: 6, marginTop: 6 }}>
        {EXAMPLES.map((x) => (
          <button key={x.t} type="button" className={css.ex} disabled={!!ai.busy} title={x.add} onClick={() => ai.setWish(`${ai.wish.trim() ? `${ai.wish.trim()}\n` : ''}${x.add}`)}>
            + {x.t}
          </button>
        ))}
      </div>
      <div className={css.line} style={{ marginTop: 14 }}>
        {ai.busy ? (
          <Busy ai={ai} what={`${by(ai, '이', '가')} 읽는 중입니다.`} />
        ) : (
          <>
            <button type="button" className={`${css.btn} ${css.aiBtn}`} disabled={!ready || reading || !ai.who.ready} onClick={ai.run}>
              ✨ {by(ai, '으로', '로')} 정리하기
            </button>
            <span className={css.muted}>바로 채우지 않고, 읽은 내용을 먼저 보여 드립니다.</span>
          </>
        )}
      </div>
      {p.empty && !ai.files.length && !!ai.wish.trim() && !ai.busy && (
        <p className={css.warnText} style={{ marginBottom: 0 }}>
          아직 시수가 없습니다. 시수표를 함께 올리거나 ‘직접 넣기’로 시수를 먼저 넣어 주세요.
        </p>
      )}
      <p className={css.aiNote}>
        🔐 {ai.name}에 보내는 것: 올린 자료의 글, 선생님 이름·과목·반·시수, 적은 내용.{' '}
        {ai.by === 'claude' && '선생님 이름은 학교 밖 클로드로 전송됩니다. '}
        {ai.noRoster ? '학생 명단을 읽지 못해 학생 이름을 가리지 못합니다. 학생 이름이 든 자료는 올리지 마세요.' : '학생 이름과 학번, 전화번호는 가리고 보냅니다.'}
      </p>
    </>
  );
}

/** bare = 이미 줄 전체가 label 안에 있음. 아니면 손가락으로 누르기 쉽게 둘레까지 */
function Check(p: { on: boolean; label: string; bare?: boolean; set: (v: boolean) => void }): React.ReactElement {
  const box = <input type="checkbox" className={css.check} checked={p.on} aria-label={p.label} onChange={(e) => p.set(e.target.checked)} />;
  return p.bare ? box : <label className={css.checkBox}>{box}</label>;
}
function Asks({ ai }: { ai: ITtAi }): React.ReactElement | null {
  const l = ai.result!.asks;
  if (!l.length) return null;
  return (
    <div className={css.aiAsk}>
      <b style={{ display: 'block', marginBottom: 8 }}>❓ {['한', '두', '세', '네', '다섯'][l.length - 1] || l.length} 가지만 알려 주세요</b>
      {l.map((a: IAiAsk) => (
        <div key={a.id} className={css.row}>
          <span>{a.text}</span>
          <span className={`${css.line} ${css.push}`} style={{ gap: 6 }}>
            {a.options.map((x, i) => (
              <button key={x} type="button" className={`${css.btn} ${ai.answers[a.id] === i ? css.pri : ''}`} aria-pressed={ai.answers[a.id] === i} disabled={!!ai.busy} onClick={() => ai.answer(a, i)}>
                {x}
              </button>
            ))}
          </span>
        </div>
      ))}
    </div>
  );
}
function Conds({ ai, l }: { ai: ITtAi; l: IAiCond[] }): React.ReactElement {
  return (
    <div className={css.scroll}>
      <table className={css.hours}>
        <thead>
          <tr>
            <th aria-label="넣기" />
            <th>넣을 곳</th>
            <th>이렇게 채웁니다</th>
            <th>근거</th>
          </tr>
        </thead>
        <tbody>
          {l.map((x) => (
            <tr key={x.id}>
              <td>
                <Check on={!!ai.on[x.id]} label={`${x.label} ${x.text}`} set={(v) => ai.setOn(x.id, v)} />
              </td>
              <td style={{ whiteSpace: 'nowrap', fontWeight: 700 }}>{x.label}</td>
              <td>
                {x.text}
                {x.doubt && <div className={css.warnText}>확인 필요: {x.doubt}</div>}
              </td>
              <td className={css.muted}>{x.src}</td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}
function Rest({ ai }: { ai: ITtAi }): React.ReactElement | null {
  const r = ai.result!;
  if (!r.cant.length && !r.notes.length) return null;
  return (
    <div className={css.card}>
      {r.cant.length > 0 && (
        <>
          <b>넣지 못한 말</b>
          <ul className={css.list}>
            {r.cant.map((x) => (
              <li key={x.text + x.why}>
                “{x.text}”: {x.why}
              </li>
            ))}
          </ul>
        </>
      )}
      {r.notes.length > 0 && (
        <>
          {r.cant.length > 0 ? <b style={{ display: 'block', marginTop: 10 }}>알아 두세요</b> : <b>알아 두세요</b>}
          <ul className={css.list}>
            {r.notes.map((x) => (
              <li key={x}>{x}</li>
            ))}
          </ul>
        </>
      )}
    </div>
  );
}
const nothing = (ai: ITtAi): boolean => !ai.result!.teachers.length && !ai.result!.conds.length && !ai.result!.asks.length;
const countOn = (ai: ITtAi): number => ai.result!.conds.filter((x) => ai.on[x.id]).length + ai.result!.teachers.filter((x) => ai.on[x.id] && x.state !== 'same').length;

/** 읽은 내용 확인: 체크한 것만 채운다 */
export function TtAiReview(p: { ai: ITtAi; apply: () => void; done: () => void }): React.ReactElement {
  const { ai } = p;
  const head = React.useRef<HTMLHeadingElement>(null);
  // 확인 화면이 열리면 제목부터 읽히고 보이게
  React.useEffect(() => {
    if (head.current) head.current.focus();
  }, []);
  const r = ai.result!;
  const [diff, setDiff] = React.useState(true);
  const fresh = r.teachers.filter((x) => x.state !== 'same');
  const rows = diff ? fresh : r.teachers;
  const same = r.teachers.length - fresh.length;
  const hours = r.teachers.reduce((a, x) => a + x.jobs.reduce((b, j) => b + j.h * (j.join && j.cls.length > 1 ? 1 : j.cls.length + j.blk.length), 0), 0);
  const doubt = fresh.filter((x) => x.doubts.length && !ai.on[x.id]);
  const n = countOn(ai);
  return (
    <div className={`${css.ai} ${css.stack}`}>
      <div className={css.line}>
        <h3 ref={head} tabIndex={-1} style={{ outline: 'none' }}>
          ✨ {by(ai, '이', '가')} 이렇게 읽었습니다
        </h3>
        <span className={`${css.muted} ${css.push}`}>아직 채우지 않았습니다. 맞는 것만 체크해 주세요.</span>
      </div>
      {ai.busy && <Busy ai={ai} what="답을 넣어 다시 정리하는 중입니다." />}
      {ai.err && (
        <div className={css.aiErr} role="alert">
          <b>{ai.err.message}</b>
        </div>
      )}
      <Asks ai={ai} />
      {nothing(ai) && <p>채울 것을 찾지 못했습니다. 선생님, 과목, 요일을 조금 더 자세히 적어 다시 해 주세요.</p>}
      {r.conds.length > 0 && (
        <div className={css.card}>
          <h3 style={{ marginBottom: 8 }}>찾은 조건 {r.conds.length}개</h3>
          <Conds ai={ai} l={r.conds} />
        </div>
      )}
      {r.teachers.length > 0 && (
        <div className={css.card}>
          <div className={css.line} style={{ marginBottom: 8 }}>
            <h3>
              자료에서 찾은 시수 {r.teachers.length}명, {hours}시간
            </h3>
            <span className={`${css.line} ${css.push}`}>
              {doubt.length > 0 && (
                <button type="button" className={css.btn} onClick={() => ai.setAll(doubt.map((x) => x.id), true)}>
                  확인 필요 {doubt.length}명도 체크
                </button>
              )}
              {same > 0 && (
                <button type="button" className={css.btn} aria-pressed={diff} onClick={() => setDiff(!diff)}>
                  {diff ? '모두 보기' : '다른 것만 보기'}
                </button>
              )}
            </span>
          </div>
          {rows.length > 0 && (
            <div className={css.scroll}>
              <table className={css.hours}>
                <thead>
                  <tr>
                    <th aria-label="넣기" />
                    <th>선생님</th>
                    <th>맡은 수업</th>
                    <th>근거</th>
                  </tr>
                </thead>
                <tbody>
                  {rows.map((x) => (
                    <tr key={x.id}>
                      <td>{x.state !== 'same' && <Check on={!!ai.on[x.id]} label={`${x.t} 선생님`} set={(v) => ai.setOn(x.id, v)} />}</td>
                      <td style={{ whiteSpace: 'nowrap', fontWeight: 700 }}>{x.t}</td>
                      <td>
                        <span className={css.chips}>
                          {x.jobs.map((j) => (
                            <JobChip key={j.id} j={j} />
                          ))}
                          {x.state === 'new' && <span className={css.okTag}>새로 들어감</span>}
                          {x.state === 'same' && <span className={css.muted}>지금과 같음</span>}
                          {x.state === 'changed' &&
                            x.tags.map((t) => (
                              <span key={t} className={css.warnTag}>
                                {t}
                              </span>
                            ))}
                        </span>
                        {x.doubts.length > 0 && x.state !== 'same' && <div className={css.warnText}>확인 필요: {x.doubts.join(', ')}</div>}
                      </td>
                      <td className={css.muted}>{x.src}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
          {diff && same > 0 && (
            <p className={css.muted} style={{ marginBottom: 0 }}>
              {fresh.length ? `나머지 ${same}명은` : `${same}명 모두`} 지금 있는 시수와 같습니다.
            </p>
          )}
        </div>
      )}
      <Rest ai={ai} />
      <div className={css.line}>
        <button type="button" className={`${css.btn} ${css.aiBtn}`} disabled={!n || !!ai.busy} onClick={p.apply}>
          체크한 것만 채우기{n ? ` (${n}개)` : ''}
        </button>
        <button type="button" className={css.btn} onClick={() => (ai.close(), p.done())}>
          {nothing(ai) ? '돌아가기' : '취소'}
        </button>
        {n > 0 && <span className={css.muted}>채운 뒤에도 바로 앞으로 되돌릴 수 있습니다.</span>}
      </div>
    </div>
  );
}

interface INote {
  text: string;
  warn?: boolean;
  more?: string[];
}
function Note({ note }: { note?: INote }): React.ReactElement | null {
  const box = React.useRef<HTMLDivElement>(null);
  // 누른 자리 아래로 밀려 안 보이지 않게
  React.useEffect(() => {
    if (note && note.warn && box.current && box.current.scrollIntoView) box.current.scrollIntoView({ block: 'center' });
  }, [note]);
  if (!note) return null;
  return (
    <div ref={box} role="status" className={note.warn ? css.noteWarn : css.noteOk}>
      {note.text}
      {note.more && note.more.length > 0 && (
        <ul className={css.list}>
          {note.more.map((x) => (
            <li key={x}>{x}</li>
          ))}
        </ul>
      )}
    </div>
  );
}
type IFix = IWho & { ai: ITtAi; ask: AskFn; apply: () => void; running?: { ratio: number }; stop: () => void; back?: () => void; note?: INote; clearNote: () => void };
/** 말로 고치기: 적은 말 → 바꿀 조건 → 지금 시간표에서 조금만 옮겨 다시 짜기 */
export function TtAiFix(p: IFix): React.ReactElement {
  const { ai } = p;
  const r = ai.result;
  return (
    <div className={`${css.ai} ${css.aiFix}`}>
      <h3 style={{ marginBottom: 8 }}>✨ 말로 고치기</h3>
      <AiPick short ai={ai} off={!!ai.busy || !!p.running || !!r} ask={p.ask} />
      {!setting(ai) && <FixForm {...p} />}
      {p.back && !p.running && (
        <button type="button" className={`${css.btn} ${css.wide}`} onClick={p.back}>
          ↩ 방금 말로 고친 것 되돌리기
        </button>
      )}
    </div>
  );
}
function FixForm(p: IFix): React.ReactElement {
  const { ai } = p;
  const r = ai.result;
  const n = r ? countOn(ai) : 0;
  return (
    <>
      <AiError {...p} keep="적은 내용은 그대로 남아 있습니다. 칸을 눌러 손으로 옮기는 방법도 쓸 수 있습니다." />
      <textarea
        aria-label="고치고 싶은 것"
        className={css.wish}
        rows={3}
        maxLength={1000}
        value={ai.wish}
        disabled={!!ai.busy || !!p.running}
        placeholder="보기: 1학년 음악은 오전으로 옮겨 줘."
        onChange={(e) => {
          if (r) ai.close();
          if (p.note) p.clearNote();
          ai.setWish(e.target.value);
        }}
      />
      {ai.busy ? (
        <Busy ai={ai} what="바꿀 조건을 찾는 중입니다." />
      ) : p.running ? (
        <div role="status">
          <p>다시 짜는 중입니다. {Math.round(p.running.ratio * 100)}%</p>
          <button type="button" className={css.btn} onClick={p.stop}>
            여기까지만 짜기
          </button>
        </div>
      ) : (
        !r && (
          <button type="button" className={`${css.btn} ${css.aiBtn}`} style={{ marginTop: 8 }} disabled={!ai.wish.trim() || !ai.who.ready} onClick={ai.run}>
            ✨ 바꿀 조건 찾기
          </button>
        )
      )}
      {ai.by === 'claude' && !r && !p.running && (
        <p className={css.aiNote}>
          🔐 선생님 이름과 시수, 조건, 적은 내용이 학교 밖 클로드로 전송됩니다. {ai.noRoster ? '학생 명단을 읽지 못해 학생 이름을 가리지 못하니 적지 마세요.' : '학생 이름은 가리고 보냅니다.'}
        </p>
      )}
      {r && !p.running && (
        <div className={css.stack} style={{ marginTop: 12 }}>
          <Asks ai={ai} />
          {r.conds.length > 0 && (
            <div className={css.card}>
              <b style={{ display: 'block', marginBottom: 8 }}>이렇게 바꿔 다시 짭니다</b>
              {r.conds.map((x) => (
                <label key={x.id} className={css.row} style={{ flexWrap: 'nowrap' }}>
                  <Check bare on={!!ai.on[x.id]} label={x.text} set={(v) => (ai.setOn(x.id, v), p.clearNote())} />
                  <span>
                    {x.label === '못 하는 시간' && !/만 나옴$/.test(x.text) ? `${x.text} 못 함` : x.label === '과목이 피할 시간' ? `${x.text}에는 안 넣기` : x.text}
                    {x.doubt && <span className={css.warnText}> 확인 필요: {x.doubt}</span>}
                  </span>
                </label>
              ))}
              {/* 짤 수 없는 까닭은 누른 단추 바로 위에 */}
              <Note note={p.note} />
              <button type="button" className={`${css.btn} ${css.go} ${css.wide}`} disabled={!n || !!ai.busy} onClick={p.apply}>
                다시 짜기 (15초쯤)
              </button>
              <p className={css.muted} style={{ marginBottom: 0 }}>
                지금 시간표에서 꼭 필요한 수업만 옮깁니다.
              </p>
            </div>
          )}
          {nothing(ai) && !r.cant.length && <p style={{ margin: 0 }}>바꿀 것을 찾지 못했습니다. 선생님, 과목, 요일을 조금 더 자세히 적어 주세요.</p>}
          <Rest ai={ai} />
          <button type="button" className={css.btn} onClick={() => (ai.close(), p.clearNote())}>
            취소
          </button>
        </div>
      )}
      {!r && !p.running && <Note note={p.note} />}
    </>
  );
}
