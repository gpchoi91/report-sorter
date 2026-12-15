import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType, PrimaryButton, Spinner } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import {
  IAppConfig,
  IAppData,
  IAppSettings,
  IPerson,
  GUARD_FIELDS_TEXT,
  IRoleRequest,
  RequestAuthor,
  adoptRoles,
  approveRoleRequest,
  discardFileRoles,
  dropRoleRequest,
  guardDiffLines,
  guardSummary,
  migrationSources,
  onRoleNote,
  requestAuthor,
  requestResult,
  resaveRoles,
  roleActions,
  roleStatus,
  setSuccessor,
  startGuard
} from '../services/config';
import { IRoleGuard, IRoles, getAt, rolePaths, setAt } from '../services/adminRecord';
import { adoptConfirmText, requestWhoText, roleGainLose, roleName, successorAskText, unconfirmedKey, unconfirmedPeople } from '../services/roles';
import { featureLabel } from '../services/featureLabels';
import { Graph, friendlyError } from '../services/graph';
import { shortName } from '../services/classify';
import { audit } from '../services/audit';
import { useConfirm } from './Confirm';
import { PersonPicker } from './PersonPicker';

/** 관리 › 담당자·권한 맨 위: 권한 명단 상태와 할 일(AdminView에서 나눔) */
export interface IRolesPanelProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  onSettings: (s: IAppSettings) => void;
}

function SaveMsg(p: { msg?: { ok: boolean; text: string } }): React.ReactElement {
  if (!p.msg) return <></>;
  return (
    <MessageBar messageBarType={p.msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 } }}>
      {p.msg.text}
    </MessageBar>
  );
}

// ---------------------------------------------------------------- 담당자·권한

const peopleText = (l: IPerson[]): string => l.map((p) => p.name).join(', ') || '없음';
const listAt = (r: IRoles, path: string[]): IPerson[] => (getAt(r, path) as IPerson[]) || [];

/** 명단 칸별 사람(옮기기 확인 화면). doubt = '확인 필요'로 표시할 이름(unconfirmedKey, R2F-8) */
function RoleListView(p: { roles: IRoles; settings: IAppSettings; doubt?: string[] }): React.ReactElement {
  const paths = rolePaths(p.roles);
  if (!paths.length) return <div className={styles.muted}>적힌 명단이 없습니다(기본 관리자만 남습니다).</div>;
  return (
    <ul style={{ margin: '4px 0', paddingLeft: 20 }}>
      {paths.map((path) => {
        const list = listAt(p.roles, path);
        return (
          <li key={path.join('.')}>
            <b>{roleName(path, p.settings)}</b>:{' '}
            {list.length
              ? list.map((x, i) => (
                  <React.Fragment key={i}>
                    {i ? ', ' : ''}
                    {p.doubt && p.doubt.indexOf(unconfirmedKey(path, x)) >= 0 ? (
                      <span className={styles.trWarnText} title="확인된 명단에 없던 이름">
                        ⚠ {x.name}(확인 필요)
                      </span>
                    ) : (
                      x.name
                    )}
                  </React.Fragment>
                ))
              : '없음'}
          </li>
        );
      })}
    </ul>
  );
}

/** 인수인계 요청을 반영하면 명단이 어떻게 되는지(반영과 같은 계산, R3C-7) */
const afterRequest = (roles: IRoles, r: IRoleRequest): IRoles => setAt(roles, r.path, requestResult(roles, r));

/** 인수인계 요청 한 줄(R2F-7). 요청한 분은 설정 파일 판 기록으로 확인한 결과를 함께 보인다(R3F-4) */
function RequestRow(p: {
  r: IRoleRequest;
  roles: IRoles;
  settings: IAppSettings;
  author?: RequestAuthor;
  busy: boolean;
  onApprove: () => void;
  onDrop: () => void;
}): React.ReactElement {
  const now = listAt(p.roles, p.r.path);
  const next = afterRequest(p.roles, p.r);
  const gl = roleGainLose(p.roles, next, p.settings);
  const inList = now.some((x) => (x.email || '').trim().toLowerCase() === (p.r.byMail || '').toLowerCase());
  const who = requestWhoText(p.r, p.author);
  return (
    <li style={{ marginBottom: 6 }}>
      <b>{roleName(p.r.path, p.settings)}</b> — 요청한 분: <span className={who.warn ? styles.trWarnText : undefined}>{who.text}</span>
      {p.r.at ? ` (${p.r.at.slice(0, 10)})` : ''}
      {!inList && <span className={styles.trWarnText}> ⚠ 요청한 분이 지금 이 명단에 없습니다. 확인해 주세요.</span>}
      <div className={styles.muted}>
        지금: {peopleText(now)} → 반영하면: {peopleText(listAt(next, p.r.path))}
        {gl.gain.length ? ` / 새로 들어옴: ${gl.gain.join(', ')}` : ''}
        {gl.lose.length ? ` / 빠짐: ${gl.lose.join(', ')}` : ''}
      </div>
      <DefaultButton text="반영" disabled={p.busy || (!!p.author && p.author.state === 'other')} onClick={p.onApprove} />{' '}
      <DefaultButton text="반영하지 않고 지우기" disabled={p.busy} onClick={p.onDrop} />
    </li>
  );
}

/** 보호하는 칸의 값과, 견줄 값(기본 관리자가 마지막으로 저장한 설정 파일 판)보다 넓거나 다른 칸(R3F-5) */
function GuardValues(p: { settings: IAppSettings; refGuard?: IRoleGuard; refLabel?: string; loading: boolean }): React.ReactElement {
  const diff = p.refGuard ? guardDiffLines(p.settings, p.refGuard, featureLabel) : [];
  return (
    <>
      <ul style={{ margin: '4px 0', paddingLeft: 20 }}>
        {guardSummary(p.settings, featureLabel).map((l) => (
          <li key={l}>{l}</li>
        ))}
      </ul>
      {p.loading && <Spinner label="기본 관리자가 저장한 값과 견주는 중…" />}
      {!p.loading && !p.refGuard && <div className={styles.muted}>견줄 기본 관리자 저장본이 없어 다른 값을 표시하지 못했습니다. 위 값을 한 줄씩 확인해 주세요.</div>}
      {diff.length > 0 && (
        <div className={styles.trWarnText}>
          ⚠ {p.refLabel || '기본 관리자가 마지막으로 저장한 설정'}과 다른 값(누가 바꿨는지 확인되지 않음): {diff.join(' / ')}
        </div>
      )}
    </>
  );
}

/**
 * 관리자·담당자 명단 보호(권한 명단) 상태와 할 일(N-1·R1F-1·R1F-12·R1F-13, R2F-6·7·8·12·14, R2U-1·2·3).
 *  - 아직 옮기기 전·파일 없어짐·믿을 수 없음: 기본 관리자가 명단을 보고(확인되지 않은 이름은 빨갛게) '명단 옮기기 확인'
 *  - 관리자가 아닌 분이 고친 흔적: '명단 다시 저장'
 *  - 담당자 인수인계 요청: 반영·지우기
 *  - 다음 기본 관리자 정하기·인수 확인, 넓히는 칸 보호 시작
 *  - 설정 파일 명단이 권한 명단과 다름(옛 버전 화면·직접 고침): '설정 파일 명단 반영' 또는 '설정 파일 쪽 명단 버리기'
 */
export function RolesPanel(props: IRolesPanelProps): React.ReactElement {
  const [, setTick] = React.useState(0);
  React.useEffect(() => onRoleNote(() => setTick((n) => n + 1)), []);
  const [busy, setBusy] = React.useState(false);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [pickSucc, setPickSucc] = React.useState(false);
  const [sources, setSources] = React.useState<{ label: string; roles: IRoles; guard?: IRoleGuard }[] | undefined>();
  const [authors, setAuthors] = React.useState<{ [id: string]: RequestAuthor }>({});
  const [ask, askEl] = useConfirm();
  const st = roleStatus();
  const act = roleActions(props.data.me);
  // 옮기기(확인된 명단과 견주기)와 보호 시작(기본 관리자가 저장한 값과 견주기)에 쓴다
  const needSources = ((st.kind === 'absent' || st.kind === 'untrusted') && act.adopt) || act.guard;
  const reqKey = act.approve ? st.requests.map((r) => r.id).join(',') : '';
  React.useEffect(() => {
    if (!reqKey) return;
    let live = true;
    // 요청한 분을 설정 파일 판 기록으로 확인한다(처음 10건, 하나씩)
    (async () => {
      for (const r of st.requests.slice(0, 10)) {
        if (!live || authors[r.id]) continue;
        const a = await requestAuthor(props.graph, props.data, r);
        if (live) setAuthors((m) => ({ ...m, [r.id]: a }));
      }
    })().catch(() => undefined);
    return () => {
      live = false;
    };
  }, [reqKey]);
  React.useEffect(() => {
    if (!needSources || sources) return;
    let live = true;
    migrationSources(props.graph, props.data)
      .then((s) => {
        if (live) setSources(s);
      })
      .catch(() => {
        if (live) setSources([]);
      });
    return () => {
      live = false;
    };
  }, [needSources]);
  if (st.kind === 'unread') return <></>;
  const by = shortName(props.data.me.displayName);
  const origin = st.origin.map((p) => p.name).join(', ') || '기본 관리자';
  const run = async (f: () => Promise<IAppSettings | void>, done: string): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      const saved = await f();
      if (saved) props.onSettings(saved);
      audit('admin', done);
      setMsg({ ok: true, text: `${done}. 선생님들이 앱을 새로 열면 적용됩니다.` });
    } catch (e) {
      setMsg({ ok: false, text: `하지 못했습니다. ${friendlyError(e)}` });
    }
    setBusy(false);
    setTick((n) => n + 1);
  };
  // 견줄 확인된 명단이 하나도 없으면 이름마다 표시하지 않는다(모두 빨갛게 되어 경보처럼 보임, R3U-7)
  const doubtOf = (roles: IRoles): string[] | undefined =>
    sources && sources.length
      ? unconfirmedPeople(
          roles,
          sources.map((x) => x.roles)
        )
      : undefined;
  const ref = sources ? sources.filter((x) => !!x.guard)[0] : undefined;
  /** 옮기기 확인 글: 명단 + 함께 보호를 시작할 값(이름까지)과 견줄 값보다 넓은 칸(R3F-5) */
  const adopt = async (roles: IRoles, what: string, guard?: IRoleGuard): Promise<void> => {
    const doubt = doubtOf(roles) || [];
    const vals = guard ? ['권한 명단 파일에 함께 적혀 있던 보호값으로 시작합니다.'] : guardSummary(props.data.settings, featureLabel);
    const diff = !guard && ref && ref.guard ? guardDiffLines(props.data.settings, ref.guard, featureLabel) : [];
    const ok = await ask(
      [
        what,
        doubt.length ? `확인 필요로 표시된 이름이 ${doubt.length}개 있습니다. 모르는 분이면 옮긴 뒤 바로 빼 주세요.` : '',
        '옮긴 뒤에는 이 명단에 든 관리자·담당자만 권한이 있고, 설정 파일에 적힌 명단은 믿지 않습니다.',
        `${GUARD_FIELDS_TEXT}도 이 값으로 보호를 시작합니다:`,
        ...vals.map((l) => `• ${l}`),
        ...(diff.length ? [`⚠ ${ref!.label}과 다른 값(누가 바꿨는지 확인되지 않음). 모르는 값이면 옮기지 말고 그 설정부터 고쳐 주세요:`, ...diff.map((l) => `• ${l}`)] : [])
      ]
        .filter(Boolean)
        .join('\n'),
      '명단 옮기기 확인',
      { cancelText: '옮기지 않기' }
    );
    if (!ok) return;
    await run(() => adoptRoles(props.graph, props.data, roles, by, guard ? { guard } : {}), '관리자·담당자 명단을 권한 명단으로 옮겼습니다');
  };
  const body: React.ReactNode[] = [];
  if (st.kind === 'absent' || st.kind === 'untrusted') {
    const why =
      st.kind === 'untrusted'
        ? '권한 명단 파일에 기본 관리자가 저장한 판이 없어(관리자가 아닌 분이 새로 만들었거나 기본 관리자 계정이 바뀜) 이 파일은 믿지 않습니다.'
        : st.since
          ? "권한 명단 파일이 없어졌습니다(지워졌거나 이름·위치가 바뀜). 지워졌으면 새로 만들기 전에 SharePoint 사이트 휴지통에서 '권한 명단.json'을 복원해 주세요(판 기록이 함께 돌아와 명단이 그대로 이어집니다)."
          : '관리자·담당자 명단 보호를 아직 시작하지 않았습니다.';
    body.push(
      <MessageBar key="state" messageBarType={MessageBarType.warning} isMultiline>
        {why} 지금은 {st.fromCache ? '이 기기에서 마지막으로 확인한 명단과 ' : ''}기본 관리자({origin})만 믿고, 다른 관리자·담당자 권한은 멈춰 있습니다.
        {act.adopt ? ' 아래 명단이 맞는지 확인한 뒤 옮겨 주세요.' : ` 기본 관리자(${origin})가 이 화면에서 명단을 확인하고 옮겨야 돌아옵니다.`}
      </MessageBar>
    );
    if (act.adopt) {
      const fileDoubt = doubtOf(st.fileRoles);
      body.push(
        <div key="file" style={{ margin: '8px 0' }}>
          <b>설정 파일에 적힌 명단</b>(모든 선생님이 고칠 수 있는 파일입니다)
          {!sources && <Spinner label="확인된 명단과 견주는 중…" />}
          {sources && (
            <div className={styles.muted}>
              {sources.length
                ? `⚠ 표시는 확인된 명단(${sources.map((x) => x.label).join(', ')})에 없던 이름입니다. 모르는 분이면 옮긴 뒤 바로 빼 주세요.`
                : '견줄 확인된 명단(기본 관리자가 저장한 설정 파일 판, 이 기기의 기억)이 없어 이름마다 표시하지 못했습니다. 모든 이름을 한 분씩 확인해 주세요.'}
            </div>
          )}
          <RoleListView roles={st.fileRoles} settings={props.data.settings} doubt={fileDoubt} />
          <PrimaryButton text="명단 옮기기 확인" disabled={busy || !sources} onClick={() => adopt(st.fileRoles, '설정 파일에 적힌 관리자·담당자 명단을 권한 명단으로 옮길까요?')} />
        </div>
      );
      if (st.fromCache)
        body.push(
          <div key="cache" style={{ margin: '8px 0' }}>
            <b>이 기기에서 마지막으로 확인한 명단</b>
            <RoleListView roles={st.roles} settings={props.data.settings} />
            <DefaultButton text="이 명단으로 다시 만들기" disabled={busy || !sources} onClick={() => adopt(st.roles, '이 기기에서 마지막으로 확인한 명단으로 권한 명단을 다시 만들까요?')} />
          </div>
        );
      const latest = st.latest;
      if (latest) {
        const succMail = latest.successor ? String(latest.successor.email || '').toLowerCase() : '';
        const named = !!succMail && st.origin.some((o) => String(o.email || '').toLowerCase() === succMail);
        body.push(
          <div key="latest" style={{ margin: '8px 0' }}>
            <b>권한 명단 파일의 지금 내용</b>
            {named
              ? '(이전 기본 관리자가 선생님을 다음 기본 관리자로 정해 둔 명단입니다. 그 뒤 누가 고쳤는지는 확인하지 못했으니 이름을 꼭 확인해 주세요)'
              : '(누가 고쳤는지 확인하지 못한 내용입니다. 이름을 꼭 확인해 주세요)'}
            <RoleListView roles={latest.roles} settings={props.data.settings} doubt={doubtOf(latest.roles)} />
            <DefaultButton
              text="이 내용으로 다시 만들기"
              disabled={busy || !sources}
              onClick={() => adopt(latest.roles, '권한 명단 파일의 지금 내용으로 권한 명단을 다시 만들까요?', latest.guard)}
            />
          </div>
        );
      }
    }
  } else if (st.kind === 'error') {
    body.push(
      <MessageBar key="state" messageBarType={MessageBarType.warning} isMultiline>
        권한 명단을 읽지 못해 {st.fromCache ? '이 기기에서 마지막으로 확인한 명단' : `기본 관리자(${origin})만`}으로 열었습니다. 그동안 관리자·담당자 명단은 바꿀 수 없습니다. 잠시 뒤 앱을 다시 열어 주세요. ({st.why})
      </MessageBar>
    );
  } else {
    if (st.originStale && act.resave && !st.tampered)
      body.push(
        <MessageBar
          key="stale"
          messageBarType={MessageBarType.warning}
          isMultiline
          actions={<DefaultButton text="명단 다시 저장" disabled={busy} onClick={() => run(() => resaveRoles(props.graph, props.data), '권한 명단을 다시 저장했습니다')} />}
        >
          기본 관리자가 권한 명단을 저장한 지 오래되었거나 그 뒤로 저장이 많이 쌓였습니다. 라이브러리 판 수 제한·판 기록 정리로 그 판이 지워지면 다른 기기·편의 기능 API·실행기에서 모든 관리자·담당자 권한이 멈출 수 있습니다. 아래 명단이 맞으면 &apos;명단 다시 저장&apos;을 눌러 주세요(학기마다 한 번).
        </MessageBar>
      );
    if (st.tampered && act.resave)
      body.push(
        <MessageBar
          key="tampered"
          messageBarType={MessageBarType.warning}
          isMultiline
          actions={<DefaultButton text="명단 다시 저장" disabled={busy} onClick={() => run(() => resaveRoles(props.graph, props.data), '권한 명단을 다시 저장했습니다')} />}
        >
          권한 명단 파일에 관리자가 아닌 분이 고친 흔적이 있어 그 부분은 무시했습니다. 아래 표가 지금 믿는 명단입니다. 맞으면 &apos;명단 다시 저장&apos;을 눌러 주세요.
        </MessageBar>
      );
    if (st.versioningOff && act.approve)
      body.push(
        <MessageBar key="ver" messageBarType={MessageBarType.warning} isMultiline>
          앱 설정 폴더가 있는 문서 라이브러리의 판(버전) 기록이 꺼져 있어, 지금은 기본 관리자({origin})만 관리자·담당자 명단을 바꿀 수 있습니다. 사이트 소유자가 라이브러리 설정 › 버전 관리 설정에서 &apos;주 버전 만들기&apos;를 켜 주세요.
        </MessageBar>
      );
    if (act.takeOver)
      body.push(
        <MessageBar
          key="take"
          messageBarType={MessageBarType.info}
          isMultiline
          actions={<PrimaryButton text="기본 관리자 인수 확인" disabled={busy} onClick={() => run(() => resaveRoles(props.graph, props.data), '기본 관리자 인수를 확인했습니다')} />}
        >
          선생님이 다음 기본 관리자로 정해졌습니다. &apos;기본 관리자 인수 확인&apos;을 누르면 선생님 이름으로 권한 명단이 한 번 저장됩니다. 그다음 앱을 관리하는 개발 담당에게 &apos;기본 관리자를 내 계정으로 바꿔 다시 배포해 달라&apos;고 알려 주세요(⚙️ 관리 › 새 학년도 체크리스트에 순서가 있습니다).
        </MessageBar>
      );
    if (st.requests.length && act.approve)
      body.push(
        <div key="req" style={{ margin: '8px 0' }}>
          <MessageBar messageBarType={st.requestsMany ? MessageBarType.warning : MessageBarType.info} isMultiline>
            담당자 인수인계 요청이 {st.requests.length}건 있습니다. 담당자는 권한 명단 파일을 고칠 수 없어(지우거나 누가 고쳤는지 속이지 못하게) 요청으로 남깁니다. 요청은 누구나 고칠 수 있는 설정 파일에 있어, 앱이 설정 파일 판 기록으로 요청한 분을 확인해 함께 보입니다. 요청한 분과 바뀌는 이름을 확인한 뒤 반영해 주세요.
            {st.requestsMany ? ' 요청이 많아 더 쌓이면 오래된 요청부터 지워집니다. 먼저 처리해 주세요.' : ''}
          </MessageBar>
          <ul style={{ margin: '4px 0', paddingLeft: 20 }}>
            {st.requests.map((r) => (
              <RequestRow
                key={r.id}
                r={r}
                roles={st.roles}
                settings={props.data.settings}
                author={authors[r.id]}
                busy={busy}
                onApprove={async () => {
                  const gl = roleGainLose(st.roles, afterRequest(st.roles, r), props.data.settings);
                  const text = `${roleName(r.path, props.data.settings)} 명단을 요청대로 바꿀까요?\n• 새로 권한을 얻는 분: ${gl.gain.join(', ') || '없음'}\n• 권한이 빠지는 분: ${gl.lose.join(', ') || '없음'}`;
                  if (!(await ask(text, '이대로 반영', { cancelText: '그대로 두기' }))) return;
                  await run(() => approveRoleRequest(props.graph, props.data, r.id, by), '인수인계 요청을 반영했습니다');
                }}
                onDrop={async () => {
                  if (!(await ask('이 인수인계 요청을 반영하지 않고 지울까요? 요청한 분께는 따로 알려 주세요.', '지우기', { cancelText: '그대로 두기' }))) return;
                  await run(() => dropRoleRequest(props.graph, props.data, r.id), '인수인계 요청을 지웠습니다');
                }}
              />
            ))}
          </ul>
        </div>
      );
    if (act.guard)
      body.push(
        <div key="guard" style={{ margin: '8px 0' }}>
          <MessageBar messageBarType={MessageBarType.warning} isMultiline>
            {st.guarded ? '학교 자료 링크(학생·선생님 통합 자료, 학적변동 엑셀)' : GUARD_FIELDS_TEXT}는 아직 누구나 고칠 수 있는 설정 파일 값을 그대로 씁니다. 아래 값이 맞으면 &apos;지금 값으로 보호 시작&apos;을 눌러 주세요. 그 뒤로는 관리자가 앱에서 바꾼 값만 쓰고, 설정 파일을 직접 고쳐 넓히거나 바꾼 값은 무시합니다.
          </MessageBar>
          <GuardValues settings={props.data.settings} refGuard={ref && ref.guard} refLabel={ref && ref.label} loading={!sources} />
          <DefaultButton text="지금 값으로 보호 시작" disabled={busy} onClick={() => run(() => startGuard(props.graph, props.data), `${GUARD_FIELDS_TEXT} 보호를 시작했습니다`)} />
        </div>
      );
    if (act.successor) {
      const succ = st.successor;
      const succMail = succ ? String(succ.email || '').toLowerCase() : '';
      // 앱 구성의 기본 관리자를 이미 이 계정으로 바꿔 배포함(넘기기 끝)
      const done = !!succMail && st.origin.some((o) => String(o.email || '').toLowerCase() === succMail);
      const clear = async (): Promise<void> => {
        if (!succ) return;
        if (!(await ask(`다음 기본 관리자 지정(${succ.name})을 지울까요?`, '지정 지우기', { cancelText: '그대로 두기' }))) return;
        // 지정할 때 관리자 명단에도 넣었으니 뺄지 따로 묻는다(R3F-14)
        const drop = done
          ? false
          : await ask(
              `${succ.name}(${succ.email})은(는) 지정할 때 관리자 명단에도 들어갔습니다. 관리자에서도 뺄까요?\n잘못 고른 분이면 빼 주세요. 관리자로 계속 둘 분이면 그대로 두세요.`,
              '관리자에서도 빼기',
              { cancelText: '관리자로 두기' }
            );
        await run(
          () => setSuccessor(props.graph, props.data, undefined, { dropAdmin: drop }),
          drop ? '다음 기본 관리자 지정을 지우고 관리자 명단에서도 뺐습니다' : '다음 기본 관리자 지정을 지웠습니다(관리자 명단에는 남아 있습니다)'
        );
      };
      body.push(
        <div key="succ" style={{ margin: '8px 0' }} className={styles.muted}>
          {succ && done ? (
            <>
              기본 관리자 넘기기가 끝났습니다(지금 기본 관리자: {succ.name}). 아래 명단이 맞는지 보고, 앞 기본 관리자가 관리자로 더 필요 없으면 관리자 명단에서 빼 주세요.{' '}
              <DefaultButton text="지정 지우기" disabled={busy} onClick={clear} />
            </>
          ) : succ ? (
            <>
              다음 기본 관리자: <b>{succ.name}</b>({succ.email}) —{' '}
              {st.successorSaved
                ? "인수 확인을 마쳤습니다. 이제 개발 담당에게 기본 관리자를 이 계정으로 바꿔 다시 배포해 달라고 해 주세요. 배포 뒤 새 기본 관리자가 담당자·권한 맨 위에서 명단을 확인하고 '명단 다시 저장'을 누릅니다."
                : "아직 인수 확인 전입니다(지정한 뒤에 그분이 저장한 판이 없음). 그분이 앱에서 '기본 관리자 인수 확인'을 누른 뒤에 개발 담당에게 배포를 부탁해 주세요."}{' '}
              <DefaultButton text="지정 지우기" disabled={busy} onClick={clear} />
            </>
          ) : (
            <>
              기본 관리자를 넘길 때는 먼저 다음 기본 관리자를 정하고, 그분이 인수 확인을 한 뒤에 개발 담당이 기본 관리자를 바꿔 다시 배포해야 권한이 멈추지 않습니다.{' '}
              <DefaultButton text="다음 기본 관리자 정하기" disabled={busy} onClick={() => setPickSucc(true)} />
            </>
          )}
        </div>
      );
    }
    if (st.orphans.length && act.approve)
      body.push(
        <div key="orph" className={styles.muted} style={{ margin: '8px 0' }}>
          설정에 없는 부서의 명단(부서를 지웠거나 설정 파일에서 빠져 화면에 보이지 않고 쓰이지 않음):{' '}
          {st.orphans.map((d) => `${roleName(d.path, props.data.settings)} ${peopleText(d.a)}`).join(' / ')}
        </div>
      );
    if (st.fileDiff.length && (act.adopt || act.discard))
      body.push(
        <div key="diff" style={{ margin: '8px 0' }}>
          <MessageBar messageBarType={MessageBarType.warning} isMultiline>
            설정 파일에 적힌 명단이 권한 명단과 다릅니다(옛 버전 화면에서 바꿨거나 누가 파일을 직접 고침). 앱은 권한 명단만 씁니다.
          </MessageBar>
          <ul style={{ margin: '4px 0', paddingLeft: 20 }}>
            {st.fileDiff.map((d) => (
              <li key={d.path.join('.')}>
                <b>{roleName(d.path, props.data.settings)}</b>: 권한 명단 {peopleText(d.a)} / 설정 파일 {peopleText(d.b)}
              </li>
            ))}
          </ul>
          <DefaultButton
            text="설정 파일 명단 반영"
            disabled={busy || !act.adopt}
            onClick={async () => {
              if (!(await ask(adoptConfirmText(st.roles, st.fileRoles, props.data.settings), '이대로 반영', { cancelText: '그대로 두기' }))) return;
              await run(() => adoptRoles(props.graph, props.data, st.fileRoles, by), '설정 파일 명단을 권한 명단에 반영했습니다');
            }}
          />{' '}
          <DefaultButton
            text="설정 파일 쪽 명단 버리기"
            disabled={busy || !act.discard}
            onClick={async () => {
              const ok = await ask(
                '설정 파일에 적힌 다른 명단(위 목록)을 버리고, 지금 권한 명단으로 다시 적습니다. 옛 버전 화면에서 바꾼 내용이면 다시 넣어야 합니다. 버릴까요?',
                '버리기',
                { cancelText: '그대로 두기' }
              );
              if (!ok) return;
              await run(() => discardFileRoles(props.graph, props.data), '설정 파일 명단을 권한 명단으로 다시 적었습니다');
            }}
          />
        </div>
      );
  }
  if (!body.length && !msg) return <></>;
  return (
    <div style={{ marginBottom: 12 }}>
      {askEl}
      {body}
      {pickSucc && (
        <PersonPicker
          graph={props.graph}
          data={props.data}
          config={props.config}
          title="다음 기본 관리자 정하기"
          subText="한 분을 고릅니다. 고른 분은 관리자 명단에도 들어갑니다. 그분이 앱에서 '기본 관리자 인수 확인'을 누른 뒤에 개발 담당에게 기본 관리자를 바꿔 다시 배포해 달라고 해 주세요."
          initial={[]}
          minCount={1}
          single
          showEmail
          onSave={async (list: IPerson[]) => {
            setPickSucc(false);
            const p = list[0];
            if (!p) return;
            if (!(await ask(successorAskText(p), '정하기', { cancelText: '그대로 두기' }))) return;
            await run(() => setSuccessor(props.graph, props.data, p), '다음 기본 관리자를 정했습니다');
          }}
          onDismiss={() => setPickSucc(false)}
        />
      )}
      {busy && <Spinner label="명단을 저장하는 중…" />}
      <SaveMsg msg={msg} />
    </div>
  );
}
