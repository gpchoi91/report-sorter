/**
 * 운영/테스트 환경 구분.
 * 웹 버전은 빌드할 때(VITE_APP_ENV=test) 정해서 web/main.tsx가 setAppEnv로 알려 준다.
 * 테스트 환경에서는 services/testGuard.ts가 Graph 쓰기를 걸러 실제 선생님·운영 파일을 건드리지 않는다.
 */
export type AppEnv = 'production' | 'test';

let current: AppEnv = 'production';

export function setAppEnv(env: AppEnv): void {
  current = env;
}

export function appEnv(): AppEnv {
  return current;
}

export function isTestEnv(): boolean {
  return current === 'test';
}

/** 테스트 환경의 폴더·목록 이름에 붙는 표시. 이 표시가 있는 곳만 테스트 환경에서 고칠 수 있다 */
export const TEST_MARK = '(테스트)';

/** 테스트 환경이면 이름 뒤에 (테스트)를 붙인다 */
export function envName(name: string): string {
  return isTestEnv() ? `${name}${TEST_MARK}` : name;
}

let webClientId = '';

/** 웹 버전이 로그인하는 Entra 앱의 클라이언트 ID(web/main.tsx가 app-config.json을 읽고 알려 줌). 관리자에게 전할 위치 글에 쓴다(R8U-6) */
export function setWebClientId(id: string): void {
  webClientId = String(id || '').trim();
}

/**
 * 웹 버전이 로그인하는 Entra 앱의 자리(관리자에게 전할 위치, R5U-1·R6U-5·R8U-6). Entra에 등록한 앱 이름은 학교마다 달라
 * 이름을 단정하지 않고 클라이언트 ID로 찾게 한다. 'ID가 ○○인 앱'으로 써서 ID 끝 글자에 따라 조사가 틀리지 않게 한다.
 * 메뉴 이름은 Entra 화면과 같은 'API 사용 권한'.
 * haeyo: 해요체 글(팀에 구성원 넣기의 관리자에게 보낼 글) 안에 넣는 판(괄호 안도 해요체, R14U-2)
 */
export function entraAppWhere(clientId: string = webClientId, haeyo = false): string {
  const plain = clientId ? `클라이언트 ID가 ${clientId}인 앱(앱 이름은 학교마다 다릅니다)` : '웹 버전이 로그인하는 앱(클라이언트 ID는 웹 앱 설정 app-config.json에 있습니다)';
  const which = haeyo ? plain.replace('다릅니다)', '달라요)').replace('있습니다)', '있어요)') : plain;
  return `Entra 관리 센터 › 앱 등록 › 모든 애플리케이션에서 ${which} › API 사용 권한`;
}
