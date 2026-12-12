import * as React from 'react';
import { Graph, GraphError, silentScopes } from '../services/graph';
import { IAppData } from '../services/config';
import { isTestEnv } from '../services/env';
import { readJson } from '../services/store';
import { CenterCall, adminRolesOnly, loadRoleHolders } from '../services/m365Center';
import { loadRunnerConfig, runnerDeps } from '../services/exoRunnerStore';
import { CENTER_READ_SCOPES, ITaskConfig, TASK_FILE, cleanTaskConfig, runCenterJob, runnerCenterCall } from '../services/graphRunner';

/** 읽기 권한만 쓰는 호출(바꾸기 권한 동의 창이 뜨지 않게) */
export function readOnlyCall(direct: CenterCall): CenterCall {
  return (m, p, b, h, s) => {
    const silent = !!(s && (s as { silent?: boolean }).silent);
    return direct(m, p, b, h, s ? (silent ? silentScopes(CENTER_READ_SCOPES) : CENTER_READ_SCOPES) : s);
  };
}

/**
 * ⑤ 간편 관리센터 대신 실행: 관리 › 실행기 자동 작업에서 켜 두었고, 내 계정에 활성 관리자 역할이 없으면
 * 읽기는 내 로그인으로, 바꾸기는 실행기 작업으로 보내는 호출을 돌려준다(아니면 undefined).
 */
export function useCenterRunner(graph: Graph, data: Pick<IAppData, 'settingsLoc' | 'me'>, direct: CenterCall): { call: CenterCall } | undefined {
  const [state, setState] = React.useState<{ call: CenterCall } | undefined>();
  React.useEffect(() => {
    if (isTestEnv() || !graph.canAskScopes) return undefined;
    let live = true;
    (async () => {
      const [t, rc] = await Promise.all([readJson<ITaskConfig>(graph, data.settingsLoc, TASK_FILE), loadRunnerConfig(graph, data.settingsLoc)]);
      if (!t || !rc || !cleanTaskConfig(t).features.center.on) return;
      const roles = await loadRoleHolders(direct, silentScopes(CENTER_READ_SCOPES))
        .then(adminRolesOnly)
        .catch(() => undefined);
      const mine = roles ? (roles[data.me.id] || []).filter((x) => !/\(대기\)$/.test(x)) : [];
      if (mine.length) return;
      const d = runnerDeps(graph);
      const call = runnerCenterCall(readOnlyCall(direct), {
        run: (ops) => runCenterJob(d, rc, ops),
        makeError: (s, m) => (s ? new GraphError(s, m) : new Error(m))
      }) as CenterCall;
      if (live) setState({ call });
    })().catch(() => undefined);
    return () => {
      live = false;
    };
  }, [graph, data.settingsLoc, data.me.id, direct]);
  return state;
}
