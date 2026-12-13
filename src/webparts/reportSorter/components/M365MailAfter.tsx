import * as React from 'react';
import styles from './ReportSorter.module.scss';
import { Graph } from '../services/graph';
import { IAppData } from '../services/config';
import { IMailAfterItem, mailAfterOps, mailAfterScript } from '../services/m365Center';
import { groupAllowed, isRunnerGroup } from '../services/exoRunner';
import { MailRunBox, useRunnerConfig } from './MailRun';

/**
 * 계정을 만든 뒤 메일 그룹 넣기(2.3.5): Microsoft가 앱(Graph)에서 메일 그룹 회원을 바꾸지 못하게 막아 두어,
 * 계정을 먼저 만들고 메일 그룹(반 메일 그룹·더 넣을 메일 그룹)은 학교 Azure 실행기(Exchange)로 바로 넣는다.
 * 실행기가 맡지 못하는 그룹은 Exchange 명령으로 안내한다.
 */
export function MailAfterCreate(p: { graph: Graph; app: IAppData; items: IMailAfterItem[]; source: string; allowed?: string[]; autoStart?: boolean }): React.ReactElement {
  const items = p.items.filter((it) => it.groups.length > 0);
  const ops = React.useMemo(() => mailAfterOps(items), [p.items]);
  const script = React.useMemo(() => mailAfterScript(items), [p.items]);
  const { cfg, loading } = useRunnerConfig(p.graph, p.app);
  if (!items.length) return <></>;
  const names: string[] = [];
  items.forEach((it) => it.groups.forEach((g) => names.indexOf(g.displayName) < 0 && names.push(g.displayName)));
  // 실행기 허용 목록에 없는 메일 그룹(관리에서 한 번 더해 두면 다음부터 바로 넣음)
  const notAllowed: string[] = [];
  if (!loading && cfg)
    items.forEach((it) => it.groups.forEach((g) => g.mail && isRunnerGroup(g) && !groupAllowed(cfg, g.mail) && notAllowed.indexOf(g.displayName) < 0 && notAllowed.push(g.displayName)));
  return (
    <div style={{ marginTop: 8, wordBreak: 'keep-all' }}>
      <p style={{ margin: '0 0 6px' }}>
        <b>{names.join(', ')}</b>은(는) 메일 그룹이라 계정을 만든 뒤 학교 Azure 실행기로 넣습니다. 새 계정이 메일 쪽에 보이기까지 몇 분 걸릴 수 있어, &apos;찾지 못함&apos;이 나오면 잠시 뒤 &apos;실패한 것만 다시&apos;를 눌러 주세요.
      </p>
      {notAllowed.length > 0 && (
        <div className={styles.mcWarn}>
          ⚠ {notAllowed.join(', ')}은(는) 실행기 허용 그룹이 아니라서 지금은 아래 명령으로 넣어야 합니다. 관리자가 &apos;⚙️ 관리 › 실행기 자동 작업 › 메일 그룹 넣기·빼기&apos;의 허용 그룹에 한 번 더해 두면 다음부터 앱에서 바로 넣습니다.
        </div>
      )}
      <MailRunBox
        graph={p.graph}
        app={p.app}
        ops={ops}
        source={p.source}
        title={`${items.length === 1 ? items[0].name : `${items[0].name} 외 ${items.length - 1}명`} → 메일 그룹 넣기`}
        heading="메일 그룹 넣기"
        runText={`앱에서 바로 넣기 (${ops.length}건)`}
        script={script}
        scriptTitle="메일 그룹에 넣기(Exchange PowerShell)"
        allowed={p.allowed}
        noConfirm
        autoStart={p.autoStart}
      />
    </div>
  );
}
