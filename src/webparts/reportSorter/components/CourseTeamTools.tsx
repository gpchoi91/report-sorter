import * as React from 'react';
import { DefaultButton, Dialog, DialogFooter, Dropdown, MessageBar, MessageBarType, PrimaryButton, Spinner } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { Graph } from '../services/graph';
import { groupChatLinks, groupChatNote } from '../services/teamsChat';
import {
  IAddPlan,
  IAddResult,
  IOwnedTeam,
  TEAM_MEMBER_SCOPES,
  addTeamMembers,
  listOwnedTeams,
  planAdd,
  planLine,
  resultLine,
  teamAdminText,
  teamErrorText,
  teamMemberMails
} from '../services/teamMembers';
import { ExternalButton } from './ExternalLink';
import { dialogFooterStyles } from './dialogStyles';

/**
 * 분반 명단 '팀즈 단체 채팅 열기'(11회차 g3). 학생이 많아 주소가 길거나 250명을 넘으면 1/2, 2/2 단추로 나눠 연다.
 * Teams 안에서는 Teams가 채팅 화면을 열고(app.openLink), 밖에서는 새 탭(teams.microsoft.com)
 */
export function GroupChatButtons(props: { emails: (string | undefined)[]; me?: string; topic?: string }): React.ReactElement {
  const links = React.useMemo(() => groupChatLinks(props.emails, { me: props.me, topic: props.topic }), [props.emails, props.me, props.topic]);
  if (!links.parts.length) return <></>;
  const n = links.parts.length;
  return (
    <>
      {links.parts.map((p, i) => (
        <ExternalButton
          key={i}
          href={p.url}
          iconProps={{ iconName: 'Chat' }}
          text={n === 1 ? '팀즈 단체 채팅 열기' : `단체 채팅 ${i + 1}/${n} (${p.count}명)`}
          title={`학생 ${p.count}명을 넣은 새 Teams 단체 채팅을 엽니다(메시지를 보내기 전까지는 만들어지지 않음)`}
        />
      ))}
    </>
  );
}

/** 단체 채팅 단추 아래 안내(나눠 열기·뺀 학생). 알릴 것이 없으면 그리지 않는다 */
export function GroupChatNote(props: { emails: (string | undefined)[]; me?: string; topic?: string }): React.ReactElement {
  const text = groupChatNote(groupChatLinks(props.emails, { me: props.me, topic: props.topic }));
  return text ? <p className={styles.muted}>{text}</p> : <></>;
}

/**
 * 분반 명단 '팀에 구성원 넣기'(11회차 g3): 창(제목 · '내가 소유자인 팀' 고르기 · 'N명 중 M명 새로 넣음 · K명은 이미 있음' · 취소/'M명 넣기').
 * 단추를 누르자마자(다른 await 전에) 팀 권한부터 받는다(웹 버전 동의 창이 팝업 차단에 걸리지 않게, R4C-8)
 */
export function TeamAddButton(props: { graph: Graph; emails: (string | undefined)[]; myId: string; title: string }): React.ReactElement {
  const { graph } = props;
  const [open, setOpen] = React.useState(false);
  const [teams, setTeams] = React.useState<IOwnedTeam[] | undefined>();
  const [teamId, setTeamId] = React.useState<string | undefined>();
  const [plan, setPlan] = React.useState<IAddPlan | undefined>();
  const [loading, setLoading] = React.useState<string | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState<number | undefined>();
  const [result, setResult] = React.useState<IAddResult | undefined>();
  const alive = React.useRef(true);
  const req = React.useRef(0);
  React.useEffect(
    () => () => {
      alive.current = false;
    },
    []
  );

  const start = (): void => {
    const my = ++req.current;
    setOpen(true);
    setTeams(undefined);
    setTeamId(undefined);
    setPlan(undefined);
    setErr(undefined);
    setResult(undefined);
    setBusy(undefined);
    setLoading('팀 목록을 읽는 중...');
    graph
      .askScopes(TEAM_MEMBER_SCOPES)
      .then(() => listOwnedTeams(graph, props.myId))
      .then((t) => {
        if (!alive.current || my !== req.current) return;
        setTeams(t);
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
        if (alive.current && my === req.current) setPlan(planAdd(props.emails, m));
      })
      .catch((e) => {
        if (alive.current && my === req.current) setErr(teamErrorText(e));
      })
      .then(() => {
        if (alive.current && my === req.current) setLoading(undefined);
      })
      .catch(() => undefined);
  };

  const add = (): void => {
    if (!teamId || !plan || !plan.toAdd.length || busy !== undefined) return;
    const my = ++req.current;
    setBusy(0);
    setErr(undefined);
    addTeamMembers(graph, teamId, plan.toAdd, (d) => {
      if (alive.current && my === req.current) setBusy(d);
    })
      .then((r) => {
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
  const canAdd = !!plan && m > 0 && busy === undefined && !result && !loading;
  return (
    <>
      <DefaultButton iconProps={{ iconName: 'AddGroup' }} text="팀에 구성원 넣기" title="내가 소유자인 Teams 팀에 이 분반 학생을 구성원으로 넣습니다" onClick={start} />
      <Dialog
        hidden={!open}
        onDismiss={busy === undefined ? close : undefined}
        dialogContentProps={{ title: '팀에 구성원 넣기', subText: `${props.title} 학생을 내가 소유자인 팀에 구성원으로 넣습니다.` }}
        modalProps={{ isBlocking: busy !== undefined }}
        minWidth={340}
      >
        {teams && (
          <Dropdown
            label="내가 소유자인 팀"
            placeholder={teams.length ? '팀을 고르세요' : '소유자인 팀이 없습니다'}
            options={teams.map((t) => ({ key: t.id, text: t.displayName }))}
            selectedKey={teamId || null}
            disabled={!teams.length || busy !== undefined}
            onChange={(_, o) => o && pick(String(o.key))}
          />
        )}
        {teams && !teams.length && !err && (
          <p className={styles.muted}>팀을 만든 선생님(소유자)만 구성원을 넣을 수 있어요. Teams에서 팀을 만든 뒤 다시 눌러 주세요.</p>
        )}
        {loading && <Spinner label={loading} style={{ marginTop: 12 }} />}
        {plan && <p data-plan-line="1">{planLine(plan)}</p>}
        {busy !== undefined && <Spinner label={`넣는 중... (${busy}/${m})`} style={{ marginTop: 8 }} />}
        {result && (
          <MessageBar messageBarType={result.failed.length ? MessageBarType.warning : MessageBarType.success} isMultiline>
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
          {!result && <PrimaryButton key="add" text={`${m}명 넣기`} disabled={!canAdd} onClick={add} />}
          <DefaultButton key="close" text={result ? '닫기' : '취소'} disabled={busy !== undefined} onClick={close} />
        </DialogFooter>
      </Dialog>
    </>
  );
}
