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
