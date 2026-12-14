/**
 * 서버 시간대를 한국 시각(Asia/Seoul)으로 맞춘다.
 * Azure 함수 앱(Linux)은 UTC로 돌아서, 앱 services의 isoDate()·getDay()·getHours()·currentSchoolYear()가
 * 한국 00:00~09:00에 "어제"를 쓰게 된다(급식·당번·특별실·주간 계획·학년도).
 * main.ts가 이 파일을 맨 먼저 불러서, 다른 코드가 날짜를 셈하기 전에 시간대를 바꾼다.
 * (배포 앱 설정 TZ=Asia/Seoul, start.sh의 export TZ도 같은 목적. 셋 중 하나만 있어도 된다)
 */
export const SEOUL_TZ = 'Asia/Seoul';

/** 이 프로세스의 로컬 시각이 한국 시각(UTC+9)인가 */
export function isSeoulTime(): boolean {
  // 한국은 서머타임이 없어 늘 +9시간(getTimezoneOffset은 -540)
  return [Date.UTC(2026, 0, 1, 15, 30), Date.UTC(2026, 6, 1, 15, 30)].every((t) => new Date(t).getTimezoneOffset() === -540);
}

/** 프로세스 시간대를 한국 시각으로. 바꾸지 못하면 false(시작 기록에 경고) */
export function useSeoulTime(): boolean {
  if (process.env.TZ !== SEOUL_TZ) process.env.TZ = SEOUL_TZ;
  return isSeoulTime();
}

if (!useSeoulTime()) console.error(`[rs-api] 시간대를 ${SEOUL_TZ}로 바꾸지 못했습니다. 날짜가 한국 시각과 다를 수 있습니다(앱 설정 TZ 확인).`);
