import * as React from 'react';
import { MessageBar, MessageBarType } from '@fluentui/react';
import { appEnv } from '../services/env';
import { APP_VERSION } from '../services/version';
import { IVersionNotice, dismissNotice, liveVersionOnce, noticeDismissed, shouldCheckVersion, versionNotice } from '../services/versionCheck';

/**
 * 웹 파트(sppkg)와 운영 웹 앱 버전이 다르면 처음 화면에 알린다(8회차 더하기 D).
 * 관리자에게는 무엇이 몇 버전인지와 할 일을, 선생님에게는 짧은 한 줄을 보인다. 둘 다 닫을 수 있고,
 * 선생님이 닫으면 같은 버전 조합에서는 다시 보이지 않는다(이 브라우저). 읽기 실패는 조용히 넘어간다.
 */
export function VersionNotice(props: { admin: boolean }): React.ReactElement {
  const [live, setLive] = React.useState<string | undefined>();
  const [closed, setClosed] = React.useState(false);
  React.useEffect(() => {
    if (!shouldCheckVersion()) return undefined;
    let alive = true;
    liveVersionOnce(appEnv())
      .then((v) => {
        if (alive) setLive(v);
      })
      .catch(() => undefined);
    return () => {
      alive = false;
    };
  }, []);
  const n: IVersionNotice | undefined = live ? versionNotice(APP_VERSION, live, props.admin) : undefined;
  if (!n || closed || (!props.admin && noticeDismissed(n.key))) return <React.Fragment />;
  return (
    <MessageBar
      messageBarType={n.tone === 'warning' ? MessageBarType.warning : MessageBarType.info}
      isMultiline
      dismissButtonAriaLabel="이 안내 닫기"
      onDismiss={() => {
        // 관리자 안내는 이번 화면에서만 닫는다(맞출 때까지 다시 열면 또 보임)
        if (!props.admin) dismissNotice(n.key);
        setClosed(true);
      }}
    >
      {n.text}
    </MessageBar>
  );
}
