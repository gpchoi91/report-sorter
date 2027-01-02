import * as React from 'react';
import { DefaultButton, Dialog, DialogFooter, Dropdown, IButton, IDropdown, IDropdownStyles, MessageBar, MessageBarType, PrimaryButton, Spinner, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { Graph } from '../services/graph';
import { audit } from '../services/audit';
import { GROUP_CHAT_OPEN_LABEL, IChatLinkPart, TEAM_ADD_LABEL, groupChatLinks, groupChatNote, groupChatOpenUrl } from '../services/teamsChat';
import {
  CLASS_TEAM_NOTE,
  IAddPlan,
  IAddResult,
  IOwnedTeam,
  TEAM_ADMIN_COPY_LABEL,
  TEAM_CONSENT_RETRY_LABEL,
  TEAM_MEMBER_SCOPES,
  TEAM_REREAD_LABEL,
  INTERRUPT_REASON,
  addTeamMembers,
  interruptResumeText,
  listClassTeams,
  planAdd,
  planLine,
  resultLine,
  teamAdminRequest,
  teamAdminText,
  teamErrorActions,
  teamErrorText,
  teamMemberMails,
  teamPickError
} from '../services/teamMembers';
import { latestNoStudentTeamIds } from '../services/noStudentGroups';
import { ExternalButton, ExternalLink, useExternalOpener } from './ExternalLink';
import { hasHostLinkOpener } from '../services/externalLink';
import { copyText } from './Confirm';
import { dialogFooterStyles } from './dialogStyles';

/**
 * 분반 명단·우리 반 '팀즈 단체 채팅 열기'(11회차 g3). 학생이 많아 주소가 길거나 250명을 넘으면 1/2, 2/2 단추로 나눠 연다.
 * Teams 안에서는 Teams가 채팅 화면을 열고(app.openLink), 밖에서는 새 탭(teams.microsoft.com).
 * 누르면 같은 학생들과의 단체 채팅이 이미 있는지 먼저 찾아 그 방을 열고, 없을 때만 새 채팅을 연다(44회차, groupChatOpenUrl).
 * graph가 없으면 예전처럼 새 채팅 주소를 바로 연다. 링크 주소(href)는 새 채팅 주소 그대로 둔다(오른쪽 단추 복사 등)
 */
export function GroupChatButtons(props: {
  emails: (string | undefined)[];
  me?: string;
  /** 내 계정 id(채팅 구성원에서 나를 가려 뺄 때) */
  meId?: string;
  topic?: string;
  folder?: boolean;
  graph?: Graph;
}): React.ReactElement {
  const links = React.useMemo(() => groupChatLinks(props.emails, { me: props.me, topic: props.topic }), [props.emails, props.me, props.topic]);
  const opener = useExternalOpener();
  /** 기존 방을 찾는 중인 단추 번호(찾는 동안 또 눌러 창이 두 개 열리지 않게, 화면에 '찾는 중' 표시) */
  const [finding, setFinding] = React.useState<number | undefined>();
  const busy = React.useRef(false);
  const alive = React.useRef(true);
  React.useEffect(
    () => () => {
      alive.current = false;
    },
    []
  );
  if (!links.parts.length) return <></>;
  const n = links.parts.length;
  const tip = (count: number): string => `학생 ${count}명과 팀즈 단체 채팅을 엽니다. 전에 같은 학생들과 만든 채팅이 있으면 그 채팅으로 들어갑니다`;
  const label = (i: number, count: number): string => (n === 1 ? GROUP_CHAT_OPEN_LABEL : `단체 채팅 ${i + 1}/${n} (${count}명)`);
  const shown = (i: number, count: number): string => (finding === i ? '채팅 찾는 중…' : label(i, count));
  const onClick = (p: IChatLinkPart, i: number): ((e: React.MouseEvent<HTMLElement>) => void) => (e: React.MouseEvent<HTMLElement>): void => {
    e.preventDefault();
    if (busy.current) return;
    busy.current = true;
    setFinding(i);
    // Teams 안(데스크톱·웹 Teams)은 찾은 뒤 Teams에게 열게 한다(웹 Teams도 새 탭 없이 Teams 화면이 그 채팅으로 바뀜).
    // Teams 밖은 누른 그때 빈 창을 먼저 열어 팝업 차단을 피한다(beginOpen)
    const pending = hasHostLinkOpener() ? undefined : opener.begin();
    groupChatOpenUrl(props.graph, p, { me: { id: props.meId, mail: props.me }, topic: props.topic })
      .catch(() => p.url)
      .then((url) => {
        busy.current = false;
        if (alive.current) setFinding(undefined);
        if (pending) pending.go(url).catch(() => undefined);
        else opener.open(url);
      })
      .catch(() => undefined);
  };
  // 우리 반: 앱 자체 단추(folderBtn) 모양으로, 같은 줄의 '학생 넣기'·'엑셀로 받기'와 맞춘다. 바깥(팀즈 채팅 화면)으로 가는 단추라 ↗
  if (props.folder)
    return (
      <>
        {links.parts.map((p, i) => (
          <ExternalLink
            key={i}
            className={styles.folderBtn}
            href={p.url}
            title={tip(p.count)}
            ariaLabel={`${label(i, p.count)}(팀즈 채팅 화면)`}
            busy={finding === i}
            onClick={onClick(p, i)}
          >
            💬 {shown(i, p.count)}
            <span aria-hidden="true"> ↗</span>
          </ExternalLink>
        ))}
        {opener.dialog}
      </>
    );
  return (
    <>
      {links.parts.map((p, i) => (
        <ExternalButton
          key={i}
          href={p.url}
          iconProps={{ iconName: 'Chat' }}
          text={`${shown(i, p.count)} ↗`}
          ariaLabel={`${label(i, p.count)}(팀즈 채팅 화면)`}
          busy={finding === i}
          title={tip(p.count)}
          onClick={onClick(p, i)}
        />
      ))}
      {opener.dialog}
    </>
  );
}

/**
 * '관리자에게 보낼 글 복사'(R14U-2): 창 안 글은 짧게 두고, 관리자에게 전할 Entra 경로·클라이언트 ID·두 권한 이름은 이 글로 복사한다.
 * 복사 결과는 role=status로 알리고(화면 읽기), 복사가 막히면 글을 보여 직접 골라 복사하게 한다.
 * 오류 막대(role=alert) 안에 두지 않고 막대 바로 아래에 둔다(알림 안 알림으로 두 번 읽히지 않게). 오류 글이 바뀌면 key로 새로 그려
 * 앞 오류에서 복사한 결과가 남지 않게 한다(R15U-3)
 */
export function AdminRequestCopy(): React.ReactElement {
  const [copied, setCopied] = React.useState<boolean | undefined>();
  const text = teamAdminRequest();
  return (
    <div data-admin-request="1" style={{ marginTop: 6 }}>
      <DefaultButton
        iconProps={{ iconName: 'Copy' }}
        text={TEAM_ADMIN_COPY_LABEL}
        onClick={() => {
          copyText(text)
            .then((ok) => setCopied(!!ok))
            .catch(() => setCopied(false));
        }}
      />
      <p role="status" style={{ margin: copied === undefined ? 0 : '4px 0 0' }}>
        {copied === true ? '복사했어요. 관리자에게 보내 주세요.' : copied === false ? '복사하지 못했어요. 아래 글을 골라 복사해 주세요.' : ''}
      </p>
      {copied === false && (
        <TextField readOnly multiline autoAdjustHeight value={text} ariaLabel="관리자에게 보낼 글" onFocus={(e) => (e.target as HTMLTextAreaElement).select()} />
      )}
    </div>
  );
}

const TEAM_ADD_TIP = "내가 소유자인 수업 팀(팀즈 '팀 만들기' › '수업')에 이 학생들을 구성원으로 넣습니다";

/**
 * 단체 채팅 단추 아래 안내(나눠 열기·뺀 학생). 알릴 것이 없으면 그리지 않는다.
 * gone = 학생 명단에 없어(전출 등) 미리 뺀 학생 수(분반 명단, R12F-10)
 */
export function GroupChatNote(props: { emails: (string | undefined)[]; me?: string; topic?: string; gone?: number }): React.ReactElement {
  const text = groupChatNote(groupChatLinks(props.emails, { me: props.me, topic: props.topic }), props.gone);
  return text ? <p className={styles.muted}>{text}</p> : <></>;
}

/** 팀 고르기 칸: 비슷한 팀 이름의 끝이 잘리지 않게 줄을 바꿔 다 보인다(R12U-2) */
const wrapText: React.CSSProperties = { whiteSpace: 'normal', wordBreak: 'keep-all', overflowWrap: 'anywhere', lineHeight: 1.4 };
// Fluent styles(merge-styles)는 lineHeight 숫자에 px를 붙인다(1.4 → 1.4px, 글자가 겹치거나 잘림). 배수는 꼭 글자('1.4')로 쓴다
const teamDropdownStyles: Partial<IDropdownStyles> = {
  title: ['rsWrap', { height: 'auto', minHeight: 32, lineHeight: '1.4', paddingTop: 5, paddingBottom: 5, whiteSpace: 'normal' }],
  dropdownItem: { height: 'auto', minHeight: 36, paddingTop: 6, paddingBottom: 6 },
  dropdownItemSelected: { height: 'auto', minHeight: 36, paddingTop: 6, paddingBottom: 6 },
  dropdownOptionText: { whiteSpace: 'normal', wordBreak: 'keep-all', overflowWrap: 'anywhere', lineHeight: '1.4' }
};

/** 이 기능이 남기는 사용 기록의 기능 key(분반 명단 = lookup, 우리 반 = myclass) */
export type TeamAddFeature = 'lookup' | 'myclass';

/**
 * '팀에 구성원 넣기'(11회차 g3, 분반 명단·우리 반): 창(제목 · '내가 소유자인 수업 팀' 고르기 · 'N명 중 M명 새로 넣음 · K명은 이미 있음' · 취소/'M명 넣기').
 * 단추를 누르자마자(다른 await 전에) 팀 권한부터 받는다(웹 버전 동의 창이 팝업 차단에 걸리지 않게, R4C-8).
 * 고를 수 있는 팀은 수업 팀(educationClass)이고 막힌 팀(blocked = noStudentTeamIds(settings))이 아닌 것만(11회차 g4).
 * 넣기 직전 확인은 서비스(addTeamMembers)가 다시 한다. 넣은 뒤 사용 기록(audit)에 팀 이름과 수만 남긴다(학생 이름·계정은 남기지 않음, R12C-7).
 * title: 창 설명의 대상('물리학 (2-3)', '2학년 3반'), folder: 우리 반처럼 앱 자체 단추(folderBtn) 모양,
 * gone: 학생 명단에 없어(전출 등) 미리 뺀 학생 수(분반 명단)
 */
export function TeamAddButton(props: {
  graph: Graph;
  emails: (string | undefined)[];
  myId: string;
  title: string;
  blocked: readonly string[];
  feature: TeamAddFeature;
  folder?: boolean;
  gone?: number;
}): React.ReactElement {
  const { graph } = props;
  const [open, setOpen] = React.useState(false);
  const [teams, setTeams] = React.useState<IOwnedTeam[] | undefined>();
  const [skipped, setSkipped] = React.useState(0);
  const [unknown, setUnknown] = React.useState(0);
  const [teamId, setTeamId] = React.useState<string | undefined>();
  const [plan, setPlan] = React.useState<IAddPlan | undefined>();
  const [loading, setLoading] = React.useState<string | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  /** 오류 막대의 단추(권한 확인 다시·관리자에게 보낼 글 복사, R14U-2·R14U-5, 고른 팀 다시 읽기 R15U-2) */
  const [errActs, setErrActs] = React.useState<{ retry: boolean; copy: boolean; reread?: boolean }>({ retry: false, copy: false });
  const [busy, setBusy] = React.useState<number | undefined>();
  useLeaveGuard(busy !== undefined);
  const [result, setResult] = React.useState<IAddResult | undefined>();
  const alive = React.useRef(true);
  const req = React.useRef(0);
  const closeBtn = React.useRef<IButton>(null);
  /** 다시 하기 단추를 누른 뒤 포커스 옮길 곳(R15U-3): 읽는 동안 Spinner, 끝나면 새 오류 막대의 첫 단추·팀 고르기 칸·닫기 */
  const refocus = React.useRef(false);
  const spinBox = React.useRef<HTMLDivElement>(null);
  const errBox = React.useRef<HTMLDivElement>(null);
  const dropRef = React.useRef<IDropdown>(null);
  React.useEffect(
    () => () => {
      alive.current = false;
    },
    []
  );
  /** 오류를 막대에 보인다(글과 그 오류에 맞는 단추). tail = 글 뒤에 붙일 말 */
  const fail = (e: unknown, tail = ''): void => {
    setErr(teamErrorText(e) + tail);
    setErrActs(teamErrorActions(e));
  };
  // 넣기가 끝나면 '닫기'로 포커스(눌렀던 단추가 사라져 포커스를 잃지 않게, R12U-8)
  React.useEffect(() => {
    if (result && closeBtn.current) closeBtn.current.focus();
  }, [result]);
  // 다시 하기를 누르면 그 단추가 든 막대가 사라진다: 포커스를 body로 잃지 않게 읽는 동안은 Spinner, 끝나면 다음 할 곳으로(R15U-3)
  React.useEffect(() => {
    if (!refocus.current) return;
    if (loading) {
      if (spinBox.current) spinBox.current.focus();
      return;
    }
    refocus.current = false;
    const errBtn = errBox.current ? (errBox.current.querySelector('button:not([disabled])') as HTMLButtonElement | null) : null;
    if (errBtn) errBtn.focus();
    else if (dropRef.current) dropRef.current.focus();
    else if (closeBtn.current) closeBtn.current.focus();
  });
  /** 다시 하기 단추: 포커스를 옮길 표시를 하고 fn */
  const again = (fn: () => void): void => {
    refocus.current = true;
    fn();
  };

  const pick = (id: string): void => {
    const my = ++req.current;
    setTeamId(id);
    setPlan(undefined);
    setErr(undefined);
    setResult(undefined);
    setLoading('팀 구성원을 확인하는 중...');
    teamMemberMails(graph, id)
      .then((m) => {
        if (alive.current && my === req.current) setPlan(planAdd(props.emails, m, props.gone));
      })
      .catch((e) => {
        if (!alive.current || my !== req.current) return;
        // 잠시 오류면 해요체 글과 '다시 읽기'(같은 팀을 다시 골라도 Dropdown이 부르지 않음, R15U-2). 권한 문제는 다른 오류와 같게
        const v = teamPickError(e);
        setErr(v.text);
        setErrActs(v.actions);
      })
      .then(() => {
        if (alive.current && my === req.current) setLoading(undefined);
      })
      .catch(() => undefined);
  };

  /**
   * 팀 목록 읽기. 막힌 팀은 앱을 열 때 목록에 설정 파일을 다시 읽은 최신 목록까지 더해 거른다
   * (앱을 연 뒤 관리자가 막은 팀도 고르기 칸에 나오지 않게, R13F-5).
   * keep = 고른 팀을 그대로 둘지('다시 확인': 다시 읽은 목록에 그 팀이 있으면 고른 팀·계획을 남김, R13U-10).
   * repick = 남은 고른 팀의 구성원을 다시 읽어 계획을 새로(권한 확인 다시·이어 넣기: 팀을 다시 고르지 않아도 되게, R16U-4)
   */
  const loadTeams = (keep: boolean, repick = false): void => {
    const my = ++req.current;
    const kept = keep ? teamId : undefined;
    if (!keep) {
      setTeams(undefined);
      setTeamId(undefined);
      setPlan(undefined);
    }
    setErr(undefined);
    setLoading(keep ? '팀 목록을 다시 확인하는 중...' : '팀 목록을 읽는 중...');
    graph
      .askScopes(TEAM_MEMBER_SCOPES)
      .then(() => latestNoStudentTeamIds(props.blocked))
      .then((blocked) => listClassTeams(graph, props.myId, blocked))
      .then((t) => {
        if (!alive.current || my !== req.current) return;
        setTeams(t.teams);
        setSkipped(t.skipped);
        setUnknown(t.unknown.length);
        if (kept && !t.teams.some((x) => x.id === kept)) {
          setTeamId(undefined);
          setPlan(undefined);
        } else if (kept && repick) {
          pick(kept);
          return;
        }
      })
      .catch((e) => {
        if (alive.current && my === req.current) fail(e);
      })
      .then(() => {
        if (alive.current && my === req.current) setLoading(undefined);
      })
      .catch(() => undefined);
  };

  /**
   * 권한 확인 다시(R16U-4): 누르는 순간 권한부터 받고(팝업 차단에 걸리지 않게), 고른 팀이 있으면 그 팀을 그대로 두고 구성원을 다시 읽는다.
   * 넣는 도중 끊긴 뒤(결과 막대)에도 같은 길: 이미 넣은 학생은 '이미 있음'으로 세고 남은 학생만 넣을 계획이 된다.
   * 앞 계획은 먼저 지운다: 권한 확인이 또 실패해도 끊기기 전 계획(모두 새로 넣음)과 켜진 'N명 넣기'가 남지 않게.
   * 다시 읽기가 끝나면 pick이 새 계획을 세우므로 잃는 것은 없다(R17U-2)
   */
  const consentAgain = (): void => {
    setPlan(undefined);
    setResult(undefined);
    loadTeams(true, true);
  };

  const start = (): void => {
    setOpen(true);
    setSkipped(0);
    setUnknown(0);
    setResult(undefined);
    setBusy(undefined);
    loadTeams(false);
  };

  const team = teams && teamId ? teams.find((t) => t.id === teamId) : undefined;
  const add = (): void => {
    if (!teamId || !plan || !plan.toAdd.length || busy !== undefined) return;
    const my = ++req.current;
    const teamName = team ? team.displayName : '';
    setBusy(0);
    setErr(undefined);
    addTeamMembers(graph, teamId, plan.toAdd, props.blocked, (d) => {
      if (alive.current && my === req.current) setBusy(d);
    })
      .then((r) => {
        // 사용 기록: 어느 팀에 몇 명(학생 이름·계정은 남기지 않는다). 창을 닫았어도 남긴다
        audit(props.feature, '팀에 구성원 넣기', r.ok, teamAddAuditDetail(teamName, props.title, r));
        if (alive.current && my === req.current) setResult(r);
      })
      .catch((e) => {
        if (!alive.current || my !== req.current) return;
        // 넣기 직전 확인에서 수업 팀이 아니거나 막힌(보관한) 팀으로 나오면: 그 팀을 고르기 칸에서 빼고 고른 것을 비운다
        // (같은 팀이 고른 채 남아 'M명 넣기'를 눌러도 같은 오류만 되풀이되지 않게, R13U-10). 잠시 읽기 오류(TeamReadError)는 그대로 둠
        // 표시로 판정(instanceof 대신, R15C-8): TeamReadError는 teamRead 표시만 있고 notClassTeam은 없다
        const notClass = !!e && (e as { notClassTeam?: boolean }).notClassTeam === true && (e as { teamRead?: boolean }).teamRead !== true;
        if (notClass && teamId) {
          const gone = teamId;
          setTeams((list) => (list ? list.filter((t) => t.id !== gone) : list));
          setSkipped((n) => n + 1);
          setTeamId(undefined);
          setPlan(undefined);
          // 보관한 팀: 보관을 풀어도 이 창에서는 이미 빠졌으니 다시 여는 법까지(R14U-7)
          fail(e, (e as { archivedTeam?: boolean }).archivedTeam === true ? ' 그 팀은 목록에서 뺐어요(보관을 풀었다면 이 창을 닫았다 다시 열어 주세요).' : ' 그 팀은 목록에서 뺐어요.');
        } else fail(e);
      })
      .then(() => {
        if (alive.current && my === req.current) setBusy(undefined);
      })
      .catch(() => undefined);
  };

  const close = (): void => {
    req.current++;
    setOpen(false);
  };

  const m = plan ? plan.toAdd.length : 0;
  /** 팀을 골랐는데 모두 이미 팀에 있음: 넣을 학생이 없으니 주 단추 없이 '닫기'만(R12U-6) */
  const nothing = !!plan && m === 0 && !result;
  const canAdd = !!plan && m > 0 && busy === undefined && !result && !loading;
  const ok = !!result && !result.failed.length && !result.stopped;
  const failedOnly = result ? result.failed.filter((f) => f.why !== INTERRUPT_REASON) : [];
  return (
    <>
      {props.folder ? (
        <button type="button" className={styles.folderBtn} title={TEAM_ADD_TIP} onClick={start}>
          👥 {TEAM_ADD_LABEL}
        </button>
      ) : (
        <DefaultButton iconProps={{ iconName: 'AddGroup' }} text={TEAM_ADD_LABEL} title={TEAM_ADD_TIP} onClick={start} />
      )}
      <Dialog
        hidden={!open}
        onDismiss={busy === undefined ? close : undefined}
        dialogContentProps={{ title: '팀에 구성원 넣기', subText: `${props.title} 학생을 내가 소유자인 수업 팀에 구성원으로 넣어요.` }}
        modalProps={{ isBlocking: busy !== undefined }}
        minWidth={340}
        // 팀 이름이 길어도 다 보이게 앱의 다른 창(Confirm)과 같은 폭(R12U-2)
        maxWidth="min(520px, calc(100% - 32px))"
      >
        {teams && teams.length > 0 && (
          <>
            <p className={styles.muted} data-class-note="above" style={{ margin: '0 0 4px' }}>
              {CLASS_TEAM_NOTE}
            </p>
            <Dropdown
              componentRef={dropRef}
              label="내가 소유자인 수업 팀"
              placeholder="팀을 고르세요"
              options={teams.map((t) => ({ key: t.id, text: t.displayName }))}
              selectedKey={teamId || null}
              disabled={busy !== undefined || !!result}
              styles={teamDropdownStyles}
              onRenderTitle={(o) => <span style={wrapText}>{(o || []).map((x) => x.text).join(', ')}</span>}
              onChange={(_, o) => o && pick(String(o.key))}
            />
          </>
        )}
        {teams && !teams.length && !err && (
          // 고를 수업 팀이 없으면 빈 목록 자리에 같은 안내(위에 따로 한 번 더 쓰지 않음)
          <div role="note" data-class-note="empty" className={styles.section} style={{ padding: '8px 12px', margin: 0 }}>
            <b>고를 수 있는 수업 팀이 없어요.</b>
            <div>{CLASS_TEAM_NOTE}</div>
            <div className={styles.muted}>
              {unknown > 0
                ? "팀을 만든 선생님(소유자)만 구성원을 넣을 수 있어요. 먼저 아래 '다시 확인'을 눌러 보고, 그래도 없으면 팀즈에서 수업 팀을 만들어 주세요."
                : '팀을 만든 선생님(소유자)만 구성원을 넣을 수 있어요. 팀즈에서 수업 팀을 만든 뒤 다시 눌러 주세요.'}
            </div>
          </div>
        )}
        {teams && skipped > 0 && !err && <p className={styles.muted}>수업 팀이 아니거나, 보관했거나, 학생을 넣을 수 없는 팀 {skipped}개는 목록에서 뺐어요.</p>}
        {teams && unknown > 0 && !err && (
          // 종류를 읽다가 잠시 오류가 난 팀: 수업 팀이 없다고 오해하지 않게 따로 알리고 다시 확인(R12C-9)
          <MessageBar
            messageBarType={MessageBarType.warning}
            isMultiline
            actions={<DefaultButton text="다시 확인" disabled={busy !== undefined || !!loading} onClick={() => again(() => loadTeams(true))} />}
          >
            {`잠시 오류로 수업 팀인지 확인하지 못한 팀이 ${unknown}개 있어요. 그 팀에 넣으려면 '다시 확인'을 눌러 주세요.`}
          </MessageBar>
        )}
        {loading && (
          // 다시 하기를 누른 뒤 포커스를 받는 자리(R15U-3). 글은 Spinner가 role=status로 알린다
          <div ref={spinBox} tabIndex={-1} data-loading-box="1" style={{ outline: 'none' }}>
            <Spinner label={loading} style={{ marginTop: 12 }} />
          </div>
        )}
        {plan && (
          <div role="status" data-plan-line="1">
            {team && (
              <p style={{ margin: '12px 0 0', ...wrapText }}>
                <b>{team.displayName}</b>에
              </p>
            )}
            <p style={{ marginTop: team ? 2 : undefined }}>{planLine(plan)}</p>
            {nothing && <p data-nothing="1">모두 이미 이 팀에 있어요. 넣을 학생이 없어요.</p>}
          </div>
        )}
        {busy !== undefined && <Spinner label={`넣는 중... (${busy}/${m})`} style={{ marginTop: 8 }} />}
        {result && (
          <MessageBar
            messageBarType={ok ? MessageBarType.success : MessageBarType.warning}
            isMultiline
            actions={
              // 넣는 도중 권한 확인이 끊김(팝업 차단·연결 끊김): 같은 팀에 이어서 넣는 단추(R16U-4)
              result.interrupted ? (
                <DefaultButton text={TEAM_CONSENT_RETRY_LABEL} disabled={!!loading} onClick={() => again(consentAgain)} />
              ) : undefined
            }
          >
            {resultLine(result)}
            {result.stopped && !result.ok && <div>{teamAdminText()}</div>}
            {result.stopped && result.ok > 0 && (
              <div data-resume="1">
                남은 학생은 잠시 뒤 이 창을 다시 열어 같은 팀을 고르면 이어서 넣을 수 있어요(이미 넣은 학생은 &apos;이미 있음&apos;으로 세요). 계속 안 되면 관리자에게 알려 주세요.
              </div>
            )}
            {result.interrupted && <div data-resume="interrupt">{interruptResumeText(result.interrupted)}</div>}
            {failedOnly.length > 0 && !result.stopped && (
              // 권한 확인이 끊겨 해 보지 못한 학생은 실패한 계정으로 늘어놓지 않는다(이어 넣기로 넣음, R16U-4)
              <div className={styles.muted}>
                실패한 계정: {failedOnly.slice(0, 10).map((f) => f.email).join('; ')}
                {failedOnly.length > 10 ? ` 외 ${failedOnly.length - 10}명` : ''}
              </div>
            )}
          </MessageBar>
        )}
        {/* 복사 단추는 결과 막대 밖, 바로 아래(R15U-3) */}
        {result && result.stopped && !result.ok && <AdminRequestCopy key="result" />}
        {err && (
          <div ref={errBox} data-err-box="1">
            <MessageBar
              messageBarType={MessageBarType.error}
              isMultiline
              actions={
                // 권한 확인 창을 처음 닫았거나 연결이 끊기거나 팝업이 막힘: 창 뒤 페이지 단추를 찾지 않고 여기서 바로 다시(R14U-5·R15U-1).
                // 두 번 닫아 멈춘 뒤에는 없음. 고른 팀 구성원 읽기가 잠시 실패하면 '다시 읽기'(R15U-2)
                // 고른 팀·계획은 그대로 두고 그 팀 구성원을 다시 읽는다(넣기 전에 끊겨도 팀을 다시 고르지 않게, R16U-4)
                errActs.retry ? (
                  <DefaultButton text={TEAM_CONSENT_RETRY_LABEL} disabled={!!loading || busy !== undefined} onClick={() => again(consentAgain)} />
                ) : errActs.reread && teamId ? (
                  <DefaultButton text={TEAM_REREAD_LABEL} disabled={!!loading || busy !== undefined} onClick={() => again(() => pick(teamId))} />
                ) : undefined
              }
            >
              {err}
            </MessageBar>
            {/* 오류 막대(role=alert) 밖에 두고, 오류 글이 바뀌면 새로 그린다(앞 오류의 '복사했어요'가 남지 않게, R15U-3) */}
            {errActs.copy && <AdminRequestCopy key={err} />}
          </div>
        )}
        <DialogFooter styles={dialogFooterStyles}>
          {!result && !nothing && <PrimaryButton key="add" text={plan ? `${m}명 넣기` : '넣기'} disabled={!canAdd} onClick={add} />}
          <DefaultButton
            key="close"
            componentRef={closeBtn}
            text={result || nothing ? '닫기' : '취소'}
            disabled={busy !== undefined}
            onClick={close}
          />
        </DialogFooter>
      </Dialog>
    </>
  );
}

/** 사용 기록 한 줄의 덧붙임: 팀 이름 · 대상 · 수(학생 이름·계정 없음) */
export function teamAddAuditDetail(teamName: string, target: string, r: IAddResult): string {
  const counts = [`성공 ${r.ok}`, r.already ? `이미 있음 ${r.already}` : '', r.failed.length ? `실패 ${r.failed.length}` : '', r.stopped ? '권한 없음으로 멈춤' : '']
    .filter((x) => x)
    .join(', ');
  return `${(teamName || '이름 모를 팀').slice(0, 60)} ← ${target.slice(0, 40)} · ${counts}`;
}
