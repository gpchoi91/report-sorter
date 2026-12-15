import * as React from 'react';
import { DefaultButton, Dialog, DialogFooter, Dropdown, IButton, IDropdownStyles, MessageBar, MessageBarType, PrimaryButton, Spinner } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { Graph } from '../services/graph';
import { audit } from '../services/audit';
import { groupChatLinks, groupChatNote } from '../services/teamsChat';
import {
  CLASS_TEAM_NOTE,
  IAddPlan,
  IAddResult,
  IOwnedTeam,
  TEAM_MEMBER_SCOPES,
  addTeamMembers,
  listClassTeams,
  planAdd,
  planLine,
  resultLine,
  teamAdminText,
  teamErrorText,
  teamMemberMails
} from '../services/teamMembers';
import { ExternalButton, ExternalLink } from './ExternalLink';
import { dialogFooterStyles } from './dialogStyles';

/**
 * 분반 명단 '팀즈 단체 채팅 열기'(11회차 g3). 학생이 많아 주소가 길거나 250명을 넘으면 1/2, 2/2 단추로 나눠 연다.
 * Teams 안에서는 Teams가 채팅 화면을 열고(app.openLink), 밖에서는 새 탭(teams.microsoft.com)
 */
export function GroupChatButtons(props: { emails: (string | undefined)[]; me?: string; topic?: string; folder?: boolean }): React.ReactElement {
  const links = React.useMemo(() => groupChatLinks(props.emails, { me: props.me, topic: props.topic }), [props.emails, props.me, props.topic]);
  if (!links.parts.length) return <></>;
  const n = links.parts.length;
  const tip = (count: number): string => `학생 ${count}명을 넣은 새 팀즈 단체 채팅을 엽니다(팀즈 채팅 화면, 메시지를 보내기 전까지는 만들어지지 않음)`;
  const label = (i: number, count: number): string => (n === 1 ? '팀즈 단체 채팅 열기' : `단체 채팅 ${i + 1}/${n} (${count}명)`);
  // 우리 반: 앱 자체 단추(folderBtn) 모양으로, 같은 줄의 '학생 넣기'·'엑셀로 받기'와 맞춘다. 바깥(팀즈 채팅 화면)으로 가는 단추라 ↗
  if (props.folder)
    return (
      <>
        {links.parts.map((p, i) => (
          <ExternalLink key={i} className={styles.folderBtn} href={p.url} title={tip(p.count)} ariaLabel={`${label(i, p.count)}(팀즈 채팅 화면)`}>
            💬 {label(i, p.count)}
            <span aria-hidden="true"> ↗</span>
          </ExternalLink>
        ))}
      </>
    );
  return (
    <>
      {links.parts.map((p, i) => (
        <ExternalButton
          key={i}
          href={p.url}
          iconProps={{ iconName: 'Chat' }}
          text={`${label(i, p.count)} ↗`}
          ariaLabel={`${label(i, p.count)}(팀즈 채팅 화면)`}
          title={tip(p.count)}
        />
      ))}
    </>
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
const teamDropdownStyles: Partial<IDropdownStyles> = {
  title: { height: 'auto', minHeight: 32, lineHeight: 1.4, paddingTop: 5, paddingBottom: 5, whiteSpace: 'normal' },
  dropdownItem: { height: 'auto', minHeight: 36, paddingTop: 6, paddingBottom: 6 },
  dropdownItemSelected: { height: 'auto', minHeight: 36, paddingTop: 6, paddingBottom: 6 },
  dropdownOptionText: { whiteSpace: 'normal', wordBreak: 'keep-all', overflowWrap: 'anywhere', lineHeight: 1.4 }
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
  const [busy, setBusy] = React.useState<number | undefined>();
  const [result, setResult] = React.useState<IAddResult | undefined>();
  const alive = React.useRef(true);
  const req = React.useRef(0);
  const closeBtn = React.useRef<IButton>(null);
  React.useEffect(
    () => () => {
      alive.current = false;
    },
    []
  );
  // 넣기가 끝나면 '닫기'로 포커스(눌렀던 단추가 사라져 포커스를 잃지 않게, R12U-8)
  React.useEffect(() => {
    if (result && closeBtn.current) closeBtn.current.focus();
  }, [result]);

  const start = (): void => {
    const my = ++req.current;
    setOpen(true);
    setTeams(undefined);
    setSkipped(0);
    setUnknown(0);
    setTeamId(undefined);
    setPlan(undefined);
    setErr(undefined);
    setResult(undefined);
    setBusy(undefined);
    setLoading('팀 목록을 읽는 중...');
    graph
      .askScopes(TEAM_MEMBER_SCOPES)
      .then(() => listClassTeams(graph, props.myId, props.blocked))
      .then((t) => {
        if (!alive.current || my !== req.current) return;
        setTeams(t.teams);
        setSkipped(t.skipped);
        setUnknown(t.unknown.length);
      })
      .catch((e) => {
        if (alive.current && my === req.current) setErr(teamErrorText(e));
      })
      .then(() => {
        if (alive.current && my === req.current) setLoading(undefined);
      })
      .catch(() => undefined);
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
        if (alive.current && my === req.current) setErr(teamErrorText(e));
      })
      .then(() => {
        if (alive.current && my === req.current) setLoading(undefined);
      })
      .catch(() => undefined);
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
        if (alive.current && my === req.current) setErr(teamErrorText(e));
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
  return (
    <>
      {props.folder ? (
        <button type="button" className={styles.folderBtn} title={TEAM_ADD_TIP} onClick={start}>
          👥 팀에 구성원 넣기
        </button>
      ) : (
        <DefaultButton iconProps={{ iconName: 'AddGroup' }} text="팀에 구성원 넣기" title={TEAM_ADD_TIP} onClick={start} />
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
            <div className={styles.muted}>팀을 만든 선생님(소유자)만 구성원을 넣을 수 있어요. 팀즈에서 수업 팀을 만든 뒤 다시 눌러 주세요.</div>
          </div>
        )}
        {teams && skipped > 0 && !err && <p className={styles.muted}>수업 팀이 아니거나, 보관했거나, 학생을 넣을 수 없는 팀 {skipped}개는 목록에서 뺐어요.</p>}
        {teams && unknown > 0 && !err && (
          // 종류를 읽다가 잠시 오류가 난 팀: 수업 팀이 없다고 오해하지 않게 따로 알리고 다시 확인(R12C-9)
          <MessageBar
            messageBarType={MessageBarType.warning}
            isMultiline
            actions={<DefaultButton text="다시 확인" disabled={busy !== undefined} onClick={start} />}
          >
            {`잠시 오류로 수업 팀인지 확인하지 못한 팀이 ${unknown}개 있어요. 그 팀에 넣으려면 '다시 확인'을 눌러 주세요.`}
          </MessageBar>
        )}
        {loading && <Spinner label={loading} style={{ marginTop: 12 }} />}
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
          <MessageBar messageBarType={ok ? MessageBarType.success : MessageBarType.warning} isMultiline>
            {resultLine(result)}
            {result.stopped && <div>{teamAdminText()}</div>}
            {result.failed.length > 0 && !result.stopped && (
              <div className={styles.muted}>
                실패한 계정: {result.failed.slice(0, 10).map((f) => f.email).join('; ')}
                {result.failed.length > 10 ? ` 외 ${result.failed.length - 10}명` : ''}
              </div>
            )}
          </MessageBar>
        )}
        {err && (
          <MessageBar messageBarType={MessageBarType.error} isMultiline>
            {err}
          </MessageBar>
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
