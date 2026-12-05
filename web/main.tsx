import * as React from 'react';
import { createRoot } from 'react-dom/client';
import { DefaultButton, initializeIcons, MessageBar, MessageBarType, PrimaryButton, Spinner } from '@fluentui/react';
import ReportSorter from '../src/webparts/reportSorter/components/ReportSorter';
import { Graph } from '../src/webparts/reportSorter/services/graph';
import { DEFAULT_CONFIG } from '../src/webparts/reportSorter/services/config';
import { app, nestedAppAuth } from '@microsoft/teams-js';
import { MsalTokenProvider, initTeams, loadWebConfig, loginErrorText } from './auth';

const WEB_URL = 'https://gpchoi91.github.io/report-sorter/';

initializeIcons();

function App(): React.ReactElement {
  const [provider, setProvider] = React.useState<MsalTokenProvider>();
  const [ready, setReady] = React.useState(false);
  const [error, setError] = React.useState<string>();
  const [diag, setDiag] = React.useState<string>('Teams 밖');
  const [appLink, setAppLink] = React.useState<string>(
    // Teams 밖에서 열면 개인 앱(테스트용 zip)의 바로가기를 쓴다
    'https://teams.microsoft.com/l/entity/92f5d9ee-09a7-4bf6-8dc9-db72b1b07c45/reportSorterWeb'
  );
  const [dark, setDark] = React.useState<boolean>(
    () => !!window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches
  );
  const [initialFeature, setInitialFeature] = React.useState<string | undefined>(
    () => new URLSearchParams(window.location.search).get('feature') || undefined
  );
  const graph = React.useMemo(() => (provider ? new Graph(provider) : undefined), [provider]);

  React.useEffect(() => {
    document.body.style.background = dark ? '#1f1f1f' : '#f5f5f5';
    document.body.style.color = dark ? '#ffffff' : '#242424';
  }, [dark]);

  React.useEffect(() => {
    (async () => {
      const cfg = await loadWebConfig();
      if (!cfg.clientId) throw new Error('app-config.json에 Entra 앱(클라이언트) ID가 아직 없습니다.');
      const teams = await initTeams();
      if (teams) {
        let naa = '확인 불가';
        try {
          naa = nestedAppAuth.isNAAChannelRecommended() ? '지원' : '미지원';
        } catch {
          /* 무시 */
        }
        setDiag(`Teams ${teams.app.host.clientType} · 중첩 로그인(NAA) ${naa}`);
        setDark(teams.app.theme !== 'default');
        if (teams.page.subPageId) setInitialFeature(teams.page.subPageId);
        const appId = teams.app.appId ? teams.app.appId.toString() : '';
        if (appId && teams.page.id) setAppLink(`https://teams.microsoft.com/l/entity/${appId}/${encodeURIComponent(teams.page.id)}`);
        try {
          app.registerOnThemeChangeHandler((t) => setDark(t !== 'default'));
        } catch {
          /* 무시 */
        }
      }
      const p = await MsalTokenProvider.create(cfg, teams);
      setProvider(p);
      setReady(await p.trySilent());
    })().catch((e) => setError(loginErrorText(e)));
  }, []);

  const login = async (): Promise<void> => {
    try {
      setError(undefined);
      await provider!.login();
      setReady(true);
    } catch (e) {
      setError(loginErrorText(e));
    }
  };

  if (error)
    return (
      <div style={{ padding: 24 }}>
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          로그인 준비 중 오류: {error}
        </MessageBar>
        <p style={{ fontSize: 12, opacity: 0.7 }}>진단 정보: {diag}</p>
        <div style={{ display: 'flex', gap: 8, marginTop: 12, flexWrap: 'wrap' }}>
          {provider && <PrimaryButton text="다시 로그인" onClick={login} />}
          <DefaultButton text="브라우저에서 열기" href={WEB_URL} target="_blank" />
        </div>
      </div>
    );
  if (!provider) return <Spinner style={{ marginTop: 48 }} label="준비 중..." />;
  if (!ready)
    return (
      <div style={{ padding: 48, textAlign: 'center' }}>
        <p>학교 Microsoft 계정으로 로그인해 주세요.</p>
        <PrimaryButton text="로그인" onClick={login} />
      </div>
    );
  return <ReportSorter graph={graph!} config={DEFAULT_CONFIG} isDarkTheme={dark} appLink={appLink} initialFeature={initialFeature} />;
}

createRoot(document.getElementById('root')!).render(<App />);
