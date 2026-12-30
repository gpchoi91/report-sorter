import * as React from 'react';
import { createRoot } from 'react-dom/client';
import { DefaultButton, IButtonStyles, initializeIcons, MessageBar, MessageBarType, PrimaryButton, Spinner } from '@fluentui/react';
import ReportSorter, { ROLE_KEY } from '../src/webparts/reportSorter/components/ReportSorter';
import { flushUserData } from '../src/webparts/reportSorter/services/store';

const SIGNED_OUT_KEY = 'reportSorter.signedOut';
import { Graph } from '../src/webparts/reportSorter/services/graph';
import { IAppConfig, envConfig } from '../src/webparts/reportSorter/services/config';
import { isTestEnv, setAppEnv, setWebClientId } from '../src/webparts/reportSorter/services/env';
import { APP_VERSION, NEW_VERSION_TEXT } from '../src/webparts/reportSorter/services/version';
import { IGuardLog, guardLogs, onGuardLog } from '../src/webparts/reportSorter/services/testGuard';
import { app, nestedAppAuth } from '@microsoft/teams-js';
import { MsalTokenProvider, initTeams, loadWebConfig, loginErrorText } from './auth';
import { SINGLE_APP_IDS, SINGLE_APPS, singleAppOf } from '../src/webparts/reportSorter/services/singleApp';
import { setHostLinkOpener } from '../src/webparts/reportSorter/services/externalLink';
import { ExternalButton, ExternalLinkCatcher } from '../src/webparts/reportSorter/components/ExternalLink';
import { copyText } from '../src/webparts/reportSorter/components/Confirm';
import { setCertReaders } from '../src/webparts/reportSorter/services/volunteerCert';
import { setClaude } from '../src/webparts/reportSorter/services/claudeEngine';
import { CloudCalf } from '../src/webparts/reportSorter/components/CloudCalf';
import './fonts.css';
import { setTtWorker } from '../src/webparts/reportSorter/services/ttRun';

// 테스트 주소(…/staging/)는 VITE_APP_ENV=test 로 빌드한다(.github/workflows/pages.yml)
setAppEnv(import.meta.env.VITE_APP_ENV === 'test' ? 'test' : 'production');
if (isTestEnv()) document.title = `[테스트] ${document.title}`;

// 봉사활동 확인서 읽기 도구(hwp·PDF·사진)는 크기가 커서 확인서를 올릴 때만 받는다
setCertReaders(() => import('./certReaders').then((m) => m.readers));

// 시간표 짜기 계산은 화면 뒤에서 따로 돈다(짤 때만 받음)
setTtWorker(() => new Worker(new URL('./ttWorker.ts', import.meta.url), { type: 'module' }));

// 시간표 짜기에서 클로드를 고른 분만 클로드에 묻는 도구를 받는다
setClaude(() => import('../src/webparts/reportSorter/services/claudeApi').then((m) => m.engine));

/** 기능 하나만 여는 전용 Teams 앱(?app=chat = 「선생님께 채팅」 앱, teams/chat-app/manifest.json) */
const ONLY = singleAppOf(window.location.search);
if (ONLY) document.title = document.title.replace(/^(\[테스트\] )?.*$/, `$1${SINGLE_APPS[ONLY].title}`);

/** 이 환경의 주소(운영: …/report-sorter/, 테스트: …/report-sorter/staging/). 전용 앱이면 ?app=도 붙인다 */
const WEB_URL = new URL('./', window.location.href).href.split('?')[0] + (ONLY ? `?app=${ONLY}` : '');

/** 테스트 환경은 보고서 폴더·예약 알림 목록과 통합 자료('01. 학교 자료(테스트)')를 따로 쓴다(API와 같은 envConfig) */
const CONFIG: IAppConfig = envConfig();

/** 로그인 화면은 앱 테마 밖이라 단추 모양만 앱과 맞춘다(2.4.40) */
const LOGIN_BUTTON: IButtonStyles = {
  root: { minWidth: 160, height: 48, borderRadius: 999, border: 0, background: '#336fbb', fontSize: 16 },
  rootHovered: { background: '#28609f' },
  rootPressed: { background: '#1f4c80' },
  label: { fontFamily: 'inherit', fontWeight: 700 }
};
const KIND_TEXT: Record<IGuardLog['kind'], string> = { redirect: '나에게로', blocked: '막음', skipped: '건너뜀' };

/** 테스트 환경 표시 띠: 무엇을 나에게 돌렸는지·막았는지 보여 준다 */
function TestBanner(): React.ReactElement | null {
  const [list, setList] = React.useState<IGuardLog[]>(guardLogs());
  const [open, setOpen] = React.useState(false);
  React.useEffect(() => onGuardLog(setList), []);
  if (!isTestEnv()) return null;
  return (
    <div style={{ background: '#fff4ce', color: '#3b2f00', borderBottom: '2px solid #c19c00', padding: '6px 12px', fontSize: 13 }}>
      <b>🧪 테스트 환경</b> v{APP_VERSION} · 채팅·채널 알림은 &apos;나와의 채팅&apos;으로만 가고, 저장은 이름에 (테스트)가 붙은 폴더·목록에만 해요. 운영
      파일은 읽기만 해요.{' '}
      <button type="button" onClick={() => setOpen(!open)} style={{ marginLeft: 4 }}>
        기록 {list.length}건 {open ? '닫기' : '보기'}
      </button>
      {open && (
        <ul style={{ margin: '6px 0 0', paddingLeft: 18, maxHeight: 200, overflowY: 'auto' }}>
          {list.length === 0 && <li>아직 없어요.</li>}
          {list.map((l, i) => (
            <li key={i}>
              {new Date(l.at).toLocaleTimeString('ko-KR')} · [{KIND_TEXT[l.kind]}] {l.what}
            </li>
          ))}
        </ul>
      )}
    </div>
  );
}

/**
 * 앱이 새 버전으로 배포되어 오래 열어 둔 화면이 필요한 조각을 못 받으면(W-47) 새로 고치라고 알린다.
 * (오류는 그대로 두어 그 기능도 '새 버전' 안내를 보이게 한다)
 */
function NewVersionBanner(): React.ReactElement | null {
  const [on, setOn] = React.useState(false);
  React.useEffect(() => {
    const f = (): void => setOn(true);
    window.addEventListener('vite:preloadError', f);
    return () => window.removeEventListener('vite:preloadError', f);
  }, []);
  if (!on) return null;
  return (
    <MessageBar
      messageBarType={MessageBarType.warning}
      isMultiline
      actions={<PrimaryButton text="새로 고침" onClick={() => window.location.reload()} />}
    >
      {NEW_VERSION_TEXT}
    </MessageBar>
  );
}

initializeIcons();

function App(): React.ReactElement {
  const [provider, setProvider] = React.useState<MsalTokenProvider>();
  const [ready, setReady] = React.useState(false);
  const [error, setError] = React.useState<string>();
  const [diag, setDiag] = React.useState<string>('Teams 밖');
  const [inTeams, setInTeams] = React.useState(false);
  const [notice, setNotice] = React.useState<string>();
  const [appLink, setAppLink] = React.useState<string>(
    // Teams 밖에서 열면 개인 앱(테스트용 zip)의 바로가기를 쓴다. 전용 앱은 Teams 밖이면 이 웹 주소(?app=)를 쓴다
    ONLY ? WEB_URL : 'https://teams.microsoft.com/l/entity/92f5d9ee-09a7-4bf6-8dc9-db72b1b07c45/reportSorterWeb'
  );
  const [dark, setDark] = React.useState<boolean>(
    () => !!window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches
  );
  const [initialFeature, setInitialFeature] = React.useState<string | undefined>(
    () => new URLSearchParams(window.location.search).get('feature') || undefined
  );
  const graph = React.useMemo(() => (provider ? new Graph(provider) : undefined), [provider]);
  /** 쓰는 중에 조용한 로그인이 끊겨 [다시 로그인]이 필요함(W-45) */
  const [relogin, setRelogin] = React.useState<string | undefined>();
  /** 오류 화면의 앱 주소 복사 결과(R13U-9) */
  const [copied, setCopied] = React.useState<boolean | undefined>();
  React.useEffect(() => (provider ? provider.onNeedLogin(() => setRelogin('로그인이 끊겼습니다. [다시 로그인]을 눌러 주세요. 쓰던 내용은 그대로 있습니다.')) : undefined), [provider]);
  /** 채널 권한 동의 창 안내(채널에 처음 올릴 때만, R3U-3) */
  const [consentNote, setConsentNote] = React.useState<string | undefined>();
  React.useEffect(() => (provider ? provider.onConsentNotice(setConsentNote) : undefined), [provider]);

  React.useEffect(() => {
    document.body.style.background = dark ? '#1d2342' : '#eef6fe';
    document.body.style.color = dark ? '#f2f5ff' : '#33405e';
  }, [dark]);

  React.useEffect(() => {
    (async () => {
      // Teams 연결을 설정 읽기보다 먼저 한다: 설정(app-config.json)을 못 읽어 오류 화면이 떠도
      // '브라우저에서 열기'가 Teams에게 열게 되어 있어야 데스크톱 탭에서 빠져나갈 길이 막히지 않는다(13회차 R13U-9)
      const teams = await initTeams();
      if (teams) {
        let naa = '확인 불가';
        try {
          naa = nestedAppAuth.isNAAChannelRecommended() ? '지원' : '미지원';
        } catch {
          /* 무시 */
        }
        setDiag(`Teams ${teams.app.host.clientType} · 중첩 로그인(NAA) ${naa}`);
        setInTeams(true);
        // Teams 탭 안에서는 a target=_blank가 열리지 않는 일이 있어 바깥 링크(도우미·채팅 딥링크)는 Teams에게 열게 한다(11회차 g3).
        // 데스크톱·웹은 기본 브라우저 새 창(탭), 모바일은 Teams가 정한 브라우저, Teams 딥링크는 Teams 화면으로.
        // 웹 Teams(브라우저)는 주소를 찾은 뒤 여는 곳에서 지금처럼 빈 창을 먼저 연다(팝업 차단, 12회차 g3 beginOpen)
        setHostLinkOpener((url) => app.openLink(url), { inBrowser: String(teams.app.host.clientType) === 'web' });
        setDark(teams.app.theme !== 'default');
        if (teams.page.subPageId) setInitialFeature(teams.page.subPageId);
        const appId = teams.app.appId ? teams.app.appId.toString() : '';
        if (appId && teams.page.id) setAppLink(`https://teams.microsoft.com/l/entity/${appId}/${encodeURIComponent(teams.page.id)}`);
        // 전용 앱인데 Teams가 앱 id를 알려 주지 않으면(일부 모바일) 매니페스트 id로(teams/chat-app, teams/chat-test-app)
        else if (ONLY) setAppLink(`https://teams.microsoft.com/l/entity/${isTestEnv() ? SINGLE_APP_IDS.test : SINGLE_APP_IDS.production}/${SINGLE_APPS[ONLY].entityId}`);
        try {
          app.registerOnThemeChangeHandler((t) => setDark(t !== 'default'));
        } catch {
          /* 무시 */
        }
      }
      const cfg = await loadWebConfig();
      if (!cfg.clientId) throw new Error('app-config.json에 Entra 앱(클라이언트) ID가 아직 없습니다.');
      // 학사력·일정 권한 오류 글이 관리자에게 같은 앱 자리(클라이언트 ID)를 알리게(R8U-6)
      setWebClientId(cfg.clientId);
      const p = await MsalTokenProvider.create(cfg, teams);
      setProvider(p);
      let signedOut = false;
      try {
        // Teams 안에서는 Teams 계정으로 들어가므로 브라우저 로그아웃 표시를 따르지 않는다
        signedOut = !teams && localStorage.getItem(SIGNED_OUT_KEY) === '1';
      } catch {
        /* 무시 */
      }
      setReady(signedOut ? false : await p.trySilent());
    })().catch((e) => setError(loginErrorText(e)));
  }, []);

  const login = async (): Promise<void> => {
    try {
      setError(undefined);
      await provider!.login();
      try {
        localStorage.removeItem(SIGNED_OUT_KEY);
      } catch {
        /* 무시 */
      }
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
          <ExternalButton text="브라우저에서 열기" href={WEB_URL} />
          <DefaultButton
            text={copied === undefined ? '주소 복사' : copied ? '복사했습니다' : '복사하지 못함'}
            onClick={() => {
              copyText(WEB_URL)
                .then((ok) => setCopied(!!ok))
                .catch(() => setCopied(false));
            }}
          />
        </div>
        {/* 단추로 열리지 않을 때 주소를 직접 골라 복사할 수 있게 글로도 보인다(R13U-9). 누르면 주소만 골라지게 주소 조각에만 userSelect all(R14U-8) */}
        <p style={{ fontSize: 12, marginTop: 8, wordBreak: 'break-all' }} data-app-url="1">
          앱 주소: <span style={{ userSelect: 'all' }}>{WEB_URL}</span>
        </p>
        {/* 복사 결과는 성공·실패 모두 화면 읽기가 읽게 따로 둔 짧은 문단에만 role=status(R14U-8) */}
        <p style={{ fontSize: 12, margin: 0 }} role="status" data-copy-result="1">
          {copied === true ? '주소를 복사했습니다.' : copied === false ? '복사하지 못했습니다. 위 주소를 직접 골라 복사해 주세요.' : ''}
        </p>
      </div>
    );
  if (!provider) return <Spinner style={{ marginTop: 48 }} label="준비 중..." />;
  if (!ready)
    return (
      <div style={{ padding: 48, textAlign: 'center' }}>
        {notice && (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { maxWidth: 520, margin: '0 auto 16px', textAlign: 'left' } }}>
            {notice}
          </MessageBar>
        )}
        <div style={{ width: 200, margin: '0 auto', '--rs-calf-1': '#ffffff', '--rs-calf-2': '#d5e8fb' } as React.CSSProperties} aria-hidden="true">
          <CloudCalf />
        </div>
        <p>학교 Microsoft 계정으로 로그인해 주세요.</p>
        <PrimaryButton text="로그인" onClick={login} styles={LOGIN_BUTTON} />
      </div>
    );
  const signOut = async (): Promise<void> => {
    // 기다리던 개인 설정 저장은 함께 보내고, 로그아웃 창은 바로 연다(기다렸다 열면 팝업이 막힌다)
    const flushing = flushUserData().catch(() => undefined);
    try {
      sessionStorage.removeItem(ROLE_KEY);
      // 새로 고치거나 새 탭에서 열어도 앞 선생님 계정으로 조용히 다시 들어가지 않게(다음 로그인은 계정 고르기부터)
      localStorage.setItem(SIGNED_OUT_KEY, '1');
    } catch {
      /* 무시 */
    }
    const full = await provider.signOut();
    await flushing;
    setReady(false);
    if (!full)
      setNotice('로그아웃 창이 막혀 이 브라우저의 로그인 정보만 지웠습니다. 공용 컴퓨터라면 브라우저 창을 모두 닫아 주세요.');
  };
  const again = async (): Promise<void> => {
    try {
      await provider.login();
      setRelogin(undefined);
    } catch (e) {
      setRelogin(loginErrorText(e));
    }
  };
  return (
    <>
      {consentNote && (
        // 권한 확인 창 안내는 화면 맨 위에 고정해 띄운다(R4U-2): 아래쪽 단추(채널에 올리기 등)를 누른 분도 스크롤 없이 보게, 열린 창(Sheet) 위에도
        <MessageBar
          messageBarType={MessageBarType.info}
          isMultiline
          onDismiss={() => setConsentNote(undefined)}
          dismissButtonAriaLabel="닫기"
          styles={{ root: { position: 'fixed', top: 0, left: 0, right: 0, zIndex: 2000000, boxShadow: '0 2px 8px rgba(0,0,0,.25)' } }}
        >
          {consentNote}
        </MessageBar>
      )}
      {relogin && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline actions={<PrimaryButton text="다시 로그인" onClick={() => void again()} />}>
          {relogin}
        </MessageBar>
      )}
      <ReportSorter
        graph={graph!}
        config={CONFIG}
        isDarkTheme={dark}
        appLink={appLink}
        initialFeature={initialFeature}
        onSignOut={inTeams ? undefined : () => void signOut()}
        only={ONLY}
      />
    </>
  );
}

createRoot(document.getElementById('root')!).render(
  <>
    <TestBanner />
    <NewVersionBanner />
    <App />
    {/* Teams 안에서 채팅·회람·주간 계획 본문(HTML) 속 새 창 링크도 Teams에게 열게(12회차 g3). Teams 밖에서는 아무것도 하지 않음 */}
    <ExternalLinkCatcher />
  </>
);
