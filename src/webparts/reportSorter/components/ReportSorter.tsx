import * as React from 'react';
import { MessageBar, MessageBarType, Spinner, SpinnerSize, Link, ThemeProvider, createTheme, Theme } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IReportSorterProps } from './IReportSorterProps';
import { IAppData, loadAppData } from '../services/config';
import { shortName } from '../services/classify';
import { UploadView } from './UploadView';
import { HomeroomView } from './HomeroomView';
import { Guide, HelpToggle } from './Guide';

type Role = 'upload' | 'homeroom';

// Teams 다크 테마에 맞춘 Fluent UI 색
const darkTheme: Theme = createTheme({
  isInverted: true,
  palette: {
    themePrimary: '#7f85f5',
    themeLighterAlt: '#05050a',
    themeLighter: '#141527',
    themeLight: '#262849',
    themeTertiary: '#4c5093',
    themeSecondary: '#7075d8',
    themeDarkAlt: '#8c91f6',
    themeDark: '#9da1f7',
    themeDarker: '#b6b9f9',
    neutralLighterAlt: '#2e2e2e',
    neutralLighter: '#363636',
    neutralLight: '#444444',
    neutralQuaternaryAlt: '#4d4d4d',
    neutralQuaternary: '#545454',
    neutralTertiaryAlt: '#727272',
    neutralTertiary: '#c8c8c8',
    neutralSecondary: '#d0d0d0',
    neutralPrimaryAlt: '#dadada',
    neutralPrimary: '#ffffff',
    neutralDark: '#f4f4f4',
    black: '#f8f8f8',
    white: '#292929'
  }
});
const lightTheme: Theme = createTheme({ palette: { themePrimary: '#5b5fc7', themeDarkAlt: '#4f52b2', themeDark: '#444791' } });
const ROLE_KEY = 'reportSorter.role';

export default function ReportSorter(props: IReportSorterProps): React.ReactElement {
  const [data, setData] = React.useState<IAppData | undefined>();
  const [error, setError] = React.useState<string | undefined>();
  const [role, setRole] = React.useState<Role | undefined>(() => {
    try {
      return (localStorage.getItem(ROLE_KEY) as Role) || undefined;
    } catch {
      return undefined;
    }
  });

  const load = React.useCallback(() => {
    setError(undefined);
    setData(undefined);
    loadAppData(props.graph, props.config)
      .then(setData)
      .catch((e: Error) => setError(e.message));
  }, [props.graph, props.config]);

  React.useEffect(load, [load]);

  const choose = (r: Role | undefined): void => {
    setRole(r);
    try {
      if (r) localStorage.setItem(ROLE_KEY, r);
      else localStorage.removeItem(ROLE_KEY);
    } catch {
      /* 무시 */
    }
  };

  const title = role === 'upload' ? '보고서 올리기' : role === 'homeroom' ? '우리 반 보고서' : '학생 보고서 분류';

  return (
    <ThemeProvider theme={props.isDarkTheme ? darkTheme : lightTheme} style={{ background: 'transparent' }}>
    <div className={`${styles.app} ${props.isDarkTheme ? styles.dark : ''}`}>
      <div className={styles.topBar}>
        <h1>{title}</h1>
        <span style={{ display: 'flex', gap: 16 }}>
          {data && <HelpToggle />}
          {role && <Link onClick={() => choose(undefined)}>역할 바꾸기</Link>}
        </span>
      </div>

      {error && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          앱 준비 중 오류가 났습니다: {error}
          <br />
          명단 엑셀 위치나 권한(관리자 승인)을 확인해 주세요. <Link onClick={load}>다시 시도</Link>
        </MessageBar>
      )}
      {!data && !error && <Spinner size={SpinnerSize.large} label="명단과 저장 위치를 불러오는 중..." />}

      {data && !role && (
        <>
          <p>
            {shortName(data.me.displayName)} 선생님, 어떤 일을 하시겠어요?
            {data.myClass && (
              <span className={styles.muted}>
                {' '}
                ({data.myClass.grade}학년 {data.myClass.cls}반 담임으로 확인되었습니다)
              </span>
            )}
          </p>
          <Guide title="처음 쓰시나요?">
            <p>이 앱은 학생 보고서를 반별로 나눠 SharePoint에 저장하고, 담임 선생님께 Teams로 알려 줍니다.</p>
            <ul>
              <li>활동을 진행하고 학생 보고서를 걷은 선생님은 <b>보고서 올리기</b>를 고르세요.</li>
              <li>우리 반 학생이 낸 보고서를 받아 보려는 담임 선생님은 <b>보고서 확인하기</b>를 고르세요.</li>
              <li>고른 역할은 기억해 두며, 오른쪽 위 &apos;역할 바꾸기&apos;로 언제든 바꿀 수 있습니다.</li>
            </ul>
          </Guide>
          <div className={styles.roleGrid}>
            <button className={styles.roleCard} onClick={() => choose('upload')}>
              <div className={styles.icon}>📤</div>
              <h2>보고서 올리기</h2>
              <p>활동을 진행한 선생님: 학생 보고서(hwp, hwpx, 엑셀, zip)를 올리면 반별로 나눠 저장하고 담임 선생님께 알려 줍니다.</p>
            </button>
            <button className={styles.roleCard} onClick={() => choose('homeroom')}>
              <div className={styles.icon}>📥</div>
              <h2>보고서 확인하기</h2>
              <p>담임 선생님: 우리 반 학생이 낸 보고서를 활동별로 보고 zip으로 내려받거나 폴더 링크를 엽니다.</p>
            </button>
          </div>
        </>
      )}

      {data && role === 'upload' && <UploadView data={data} graph={props.graph} config={props.config} appLink={props.appLink} />}
      {data && role === 'homeroom' && <HomeroomView data={data} graph={props.graph} config={props.config} />}
    </div>
    </ThemeProvider>
  );
}
