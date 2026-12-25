import * as React from 'react';
import { Spinner } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { Graph, silentScopes } from '../services/graph';
import { entraAppWhere } from '../services/env';
import { CHANNEL_SCOPES } from '../services/enrollment';
import { ADMIN_CONSENT_SCOPES, REQUIRED_SCOPES } from '../services/version';
import { isConsentError } from '../services/scopeConsent';
import { TEAM_MEMBER_PERM_NAMES } from '../services/teamMembers';

/** 관리자 동의 권한을 동의가 아닌 까닭으로 확인하지 못했을 때 표 칸(짧게, R16U-6) */
export const ADMIN_UNKNOWN_CELL = '❔ 확인하지 못함(추가 로그인·연결 문제일 수 있음, 아래 안내)';

/** ❔ 줄의 할 일(표 아래 한 번만, R16U-6). '팀에 구성원 넣기' 창은 내 수업 분반·우리 반에만 있어 수업·담임이 없으면 열 수 없다 */
export const ADMIN_UNKNOWN_NOTE =
  '‘❔ 확인하지 못함’이면 동의가 아니라 추가 로그인·연결 문제일 수 있습니다. 관리 화면은 권한 확인 창을 띄우지 않으므로 앱을 닫았다 다시 열어 로그인한 뒤 ' +
  '다시 보세요. 수업이나 담임 반이 있으면 내 수업 분반·우리 반의 ‘팀에 구성원 넣기’ 창을 한 번 연 뒤 다시 봐도 됩니다. 그래도 같으면 위 Entra ‘상태’ 칸으로 확인하고, ' +
  '계속 그러면 학교 네트워크(방화벽·프록시)를 확인합니다.';

/**
 * 관리 › 점검·정보 '🔑 앱 권한(지금 로그인 기준)' 표(AdminView에서 뺌, 13회차 g2).
 * 평소 권한(REQUIRED_SCOPES)과, 기능을 쓸 때 받는 권한 가운데 관리자 동의가 꼭 있어야 하는 것(ADMIN_CONSENT_SCOPES:
 * 팀에 구성원 넣기 TeamMember.ReadWrite.All, 팀즈 과제에서 가져오기 EduAssignments.ReadBasic)을 함께 보여, 관리자가 운영 배포 순서 ⓪-2 뒤 동의됐는지 확인한다(R13F-1·R13C-6).
 * 모든 권한은 동의 창 없이만 본다(관리 화면을 열기만 했는데 창이 뜨지 않게).
 * '✅ 이 계정에 있음'은 지금 로그인한 계정이 그 권한 토큰을 받는다는 뜻일 뿐이다: 관리자가 자기만 동의했어도 ✅라서
 * 학교 전체(조직) 동의인지는 표 아래 글대로 Entra '상태' 칸에서 본다(R14U-1·R14F-1).
 * 관리자 동의가 꼭 있어야 하는 권한은 조용히 받기 실패를 까닭별로 나눈다: 동의 오류만 '⚠️ 관리자 동의 없음',
 * 그 밖(조건부 액세스·MFA·연결 끊김 등)은 '확인하지 못함'(R14C-8)
 */
export function AdminScopeTable(props: { graph: Pick<Graph, 'grantedScopes' | 'canAskScopes'> }): React.ReactElement {
  const { graph } = props;
  const [scopes, setScopes] = React.useState<string[] | undefined>();
  /** 관리자 동의 권한을 조용히 받다가 동의가 아닌 까닭으로 실패했는지(R14C-8) */
  const [unknown, setUnknown] = React.useState<string[]>([]);
  const adminUnknown = unknown.length > 0;

  React.useEffect(() => {
    // 채널 권한은 동의 창 없이만 본다(R4C-8·R4F-5): 관리 화면을 열기만 했는데 동의 창·팝업 차단 안내가 뜨지 않게.
    // 못 받으면 '아직 동의 없음'(채널 기능을 처음 쓸 때 묻거나 관리자가 미리 동의).
    // 팀에 구성원 넣기 권한(관리자 동의 필요)도 창 없이 따로 본다: 관리자가 운영 배포 순서 ⓪-2 뒤 동의됐는지 여기서 확인(R13F-1)
    // 권한마다 따로 본다(하나가 동의 전이라고 다른 하나까지 '없음'으로 보이지 않게)
    setUnknown([]);
    Promise.all([
      graph.grantedScopes(),
      graph.grantedScopes(silentScopes(CHANNEL_SCOPES)).catch(() => [] as string[]),
      ...ADMIN_CONSENT_SCOPES.map((r) =>
        graph.grantedScopes(silentScopes([`https://graph.microsoft.com/${r.scope}`]), true).catch((e) => {
          if (!isConsentError(e)) setUnknown((prev) => prev.concat(r.scope));
          return [] as string[];
        })
      )
    ])
      .then(([a, ...rest]) => setScopes(Array.from(new Set(a.concat(...rest)))))
      .catch(() => setScopes([]));
  }, [graph]);

  const has = (s: string): boolean => !!scopes && scopes.some((x) => x.toLowerCase() === s.toLowerCase());
  const isChannelScope = (s: string): boolean => CHANNEL_SCOPES.some((x) => x.toLowerCase().split('/').pop() === s.toLowerCase());

  return (
    <>
      <h4>🔑 앱 권한(지금 로그인 기준)</h4>
      {!scopes && <Spinner label="권한을 확인하는 중..." />}
      {scopes && (
        <div className={styles.tableWrap}>
          <table className={styles.table}>
            <thead>
              <tr>
                <th>권한</th>
                <th>쓰는 곳</th>
                <th>상태</th>
              </tr>
            </thead>
            <tbody>
              {REQUIRED_SCOPES.map((r) => (
                <tr key={r.scope}>
                  <td>
                    <code>{r.scope}</code>
                  </td>
                  <td>{r.why}</td>
                  <td>
                    {has(r.scope) ? (
                      <span className={styles.okText}>✅ 이 계정에 있음</span>
                    ) : isChannelScope(r.scope) && graph.canAskScopes ? (
                      <span className={styles.muted}>
                        ⏳ 아직 동의 없음({r.scope === 'Team.ReadBasic.All' ? '채널 기능이나 팀에 구성원 넣기를' : '채널 기능을'} 처음 쓸 때 묻습니다. 관리자 동의를 해 두면 묻지 않음)
                      </span>
                    ) : (
                      <span className={styles.badText}>❌ 없음</span>
                    )}
                  </td>
                </tr>
              ))}
              {ADMIN_CONSENT_SCOPES.map((r) => (
                <tr key={r.scope} data-admin-consent={r.scope}>
                  <td>
                    <code>{r.scope}</code>
                  </td>
                  <td>{r.why}</td>
                  <td>
                    {has(r.scope) ? (
                      <span className={styles.okText}>✅ 이 계정에 있음</span>
                    ) : unknown.indexOf(r.scope) >= 0 ? (
                      // 칸 안은 짧게(좁은 팀즈 탭), 할 일은 표 아래 문단에 한 번만(R16U-6)
                      <span className={styles.muted} data-admin-unknown="1">
                        {ADMIN_UNKNOWN_CELL}
                      </span>
                    ) : (
                      <span className={styles.badText}>⚠️ 관리자 동의 없음 · {r.missing}</span>
                    )}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
      {/* Entra 경로는 한 번만(좁은 팀즈 탭에서 같은 긴 경로가 두 번 나오지 않게), 따옴표는 ‘ ’ 한 가지로(R15U-7) */}
      <p className={styles.muted} data-entra-status="1">
        위치: {entraAppWhere()}. ❌ 없음이나 ⚠️ 관리자 동의 없음이 있으면 여기서 위임 권한을 추가하고 ‘관리자 동의 허용’을 누른 뒤, Teams를 완전히 닫았다 다시
        열어 주세요. 팀에 구성원 넣기는 앱의 권한 확인 창이 두 권한({TEAM_MEMBER_PERM_NAMES})을 함께 받으므로 둘 다 관리자 동의가 있어야 합니다. ‘✅ 이 계정에 있음’은
        지금 로그인한 계정 기준이니, 학교 전체 동의인지는 같은 화면 ‘상태’ 칸이 ‘…에 대해 부여됨’인지로 확인합니다. 관리자가 자기만 동의했으면 여기는 ✅인데 선생님은 막힐
        수 있습니다.
      </p>
      {scopes && adminUnknown && (
        // ❔ 줄의 할 일(R16U-6): 관리 화면은 권한 창을 띄우지 않아 추가 로그인이 까닭이면 다시 열어도 같다. 팀 넣기 창은 수업·담임이 있어야 열 수 있음
        <p className={styles.muted} data-admin-unknown-note="1">
          {ADMIN_UNKNOWN_NOTE}
        </p>
      )}
      <p className={styles.muted}>(예전 SharePoint 웹 파트를 쓰는 경우에만: 그 앱(sppkg)의 권한은 SharePoint 관리 센터 › API 액세스에서 승인합니다.)</p>
    </>
  );
}
