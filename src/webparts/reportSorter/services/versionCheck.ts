/**
 * 버전 맞춤 확인(8회차 더하기 C·D).
 * 같은 코드가 두 곳에서 돈다.
 *  - 쉐어포인트 웹 파트: 앱 카탈로그에 올린 report-sorter.sppkg(쉐어포인트 페이지·그 페이지를 연 팀즈 탭)
 *  - 웹 앱: 깃허브 페이지(운영 …/report-sorter/, 테스트 …/report-sorter/staging/)를 연 팀즈 앱
 * 운영 배포(release.yml)는 웹 앱·API만 바꾸고 sppkg는 관리자가 앱 카탈로그에 올려야 바뀐다.
 * 그래서 웹 파트로 돌 때 운영 웹 앱 버전을 읽어 다르면 알린다. 웹 앱으로 돌 때는 자기 자신이 운영(또는 테스트) 웹 앱이라
 * 비교하지 않는다(오래 열어 둔 탭은 W-47 '새 버전' 안내가 맡는다).
 * 웹 앱 버전은 빌드 때 내보내는 version.json(web/vite.config.ts)을 먼저 읽고, 없으면 운영 배포가 적는
 * version.txt('v2.4.0 <커밋>', pages.yml)를 읽는다. 읽기 실패·네트워크 막힘은 조용히 넘어간다.
 */
import { APP_VERSION } from './version';
import { AppEnv } from './env';

/** 편의 기능이 지금 어디서 돌고 있나 */
export type AppHost = 'sharepoint' | 'web' | 'unknown';

let host: AppHost = 'unknown';

/** 웹 파트(ReportSorterWebPart.ts)는 'sharepoint', 웹 앱(web/main.tsx)은 'web'으로 알려 준다 */
export function setAppHost(h: AppHost): void {
  host = h;
}

export function appHost(): AppHost {
  return host;
}

/** '내 설정' 창 맨 아래에 보이는 버전 글(C) */
export function appVersionLabel(version: string = APP_VERSION): string {
  return `편의 기능 ${version}`;
}

/** 깃허브 페이지 주소(운영·테스트). 테스트는 운영 주소 아래 staging/ */
export const PROD_WEB_BASE = 'https://gpchoi91.github.io/report-sorter/';
export const TEST_WEB_BASE = `${PROD_WEB_BASE}staging/`;

/** 버전을 읽을 주소(앞의 것부터). 테스트 환경이면 테스트 주소만 본다(운영과 헷갈리지 않게) */
export function versionInfoUrls(env: AppEnv): string[] {
  const base = env === 'test' ? TEST_WEB_BASE : PROD_WEB_BASE;
  return [`${base}version.json`, `${base}version.txt`];
}

/** 버전 비교에 쓸 수 있는 꼴(1.2.3)으로. 아니면 undefined */
export function cleanVersion(v: unknown): string | undefined {
  const m = /^v?(\d+)\.(\d+)\.(\d+)$/.exec(String(v === undefined || v === null ? '' : v).trim());
  return m ? `${Number(m[1])}.${Number(m[2])}.${Number(m[3])}` : undefined;
}

/**
 * version.json({"version":"2.4.0","env":"production"}) 또는 version.txt('v2.4.0 <커밋>')에서 버전을 꺼낸다.
 * 테스트 주소의 version.txt처럼 커밋만 있거나 모양이 다르면 undefined.
 * env를 주면 version.json의 env가 다를 때(운영 자리에 테스트 빌드 등) 쓰지 않는다
 */
export function parseVersionInfo(text: string, env?: AppEnv): string | undefined {
  const t = String(text || '').trim();
  if (!t) return undefined;
  if (t.charAt(0) === '{') {
    try {
      const j = JSON.parse(t) as { version?: unknown; env?: unknown };
      if (!j || typeof j !== 'object') return undefined;
      if (env && j.env !== undefined && j.env !== env) return undefined;
      return cleanVersion(j.version);
    } catch {
      return undefined;
    }
  }
  return cleanVersion(t.split(/\s+/)[0]);
}

/** a가 b보다 낮으면 -1, 같으면 0, 높으면 1. 모양이 틀리면 0(비교하지 않음) */
export function compareVersions(a: string, b: string): number {
  const x = cleanVersion(a);
  const y = cleanVersion(b);
  if (!x || !y) return 0;
  const p = x.split('.').map(Number);
  const q = y.split('.').map(Number);
  for (let i = 0; i < 3; i++) {
    if (p[i] !== q[i]) return p[i] < q[i] ? -1 : 1;
  }
  return 0;
}

/** 이 실행 환경에서 버전을 비교할까: 웹 파트(sppkg)로 돌 때만 */
export function shouldCheckVersion(h: AppHost = host): boolean {
  return h === 'sharepoint';
}

type FetchLike = (url: string, init?: RequestInit) => Promise<{ ok: boolean; text: () => Promise<string> }>;

/**
 * 운영(또는 테스트) 웹 앱 버전을 읽는다. 어떤 실패든 undefined(오류를 띄우지 않음).
 * 쿠키·주소(Referer)를 보내지 않는다(학교 쉐어포인트 주소가 밖으로 나가지 않게).
 */
export async function fetchLiveVersion(env: AppEnv, fetchFn?: FetchLike, timeoutMs: number = 8000): Promise<string | undefined> {
  const f: FetchLike | undefined = fetchFn || (typeof fetch === 'function' ? (fetch as unknown as FetchLike) : undefined);
  if (!f) return undefined;
  for (const url of versionInfoUrls(env)) {
    const ctrl = typeof AbortController === 'function' ? new AbortController() : undefined;
    const timer = ctrl ? setTimeout(() => ctrl.abort(), timeoutMs) : undefined;
    try {
      const res = await f(url, { cache: 'no-store', credentials: 'omit', referrerPolicy: 'no-referrer', signal: ctrl && ctrl.signal });
      if (!res.ok) continue;
      const v = parseVersionInfo(await res.text(), env);
      if (v) return v;
    } catch {
      // 네트워크·CORS·시간 초과: 다음 주소를 보거나 조용히 넘어간다
    } finally {
      if (timer) clearTimeout(timer);
    }
  }
  return undefined;
}

export interface IVersionNotice {
  /** 관리자 안내는 warning, 선생님 안내는 info */
  tone: 'warning' | 'info';
  text: string;
  /** 닫으면 기억할 열쇠(이 두 버전 조합에만) */
  key: string;
}

/**
 * 버전이 다를 때 보일 안내 글(D). 같거나 비교할 수 없으면 undefined.
 * 관리자: 무엇이 몇 버전인지와 할 일(앱 카탈로그에 같은 버전 sppkg 올리기). 선생님: 짧게 한 줄.
 */
export function versionNotice(mine: string, live: string | undefined, admin: boolean): IVersionNotice | undefined {
  const a = cleanVersion(mine);
  const b = cleanVersion(live);
  if (!a || !b) return undefined;
  const cmp = compareVersions(a, b);
  if (cmp === 0) return undefined;
  const key = `${a}>${b}`;
  if (!admin) {
    return {
      tone: 'info',
      key,
      text: `이 페이지의 편의 기능(${a})이 팀즈 앱(${b})과 버전이 달라 일부 화면이 다를 수 있습니다. 관리자가 곧 맞출 예정입니다.`
    };
  }
  // 버전 숫자 바로 뒤에는 조사를 붙이지 않는다(끝 숫자에 따라 '이/가'가 틀리지 않게)
  const now = `지금 버전 — 이 쉐어포인트 페이지·팀즈 탭의 웹 파트(sppkg): ${a} / 운영 웹 앱(깃허브 페이지)·API: ${b}.`;
  const where = "사이트 앱 카탈로그 › 'SharePoint용 앱'의 report-sorter.sppkg";
  const text =
    cmp < 0
      ? `(관리자에게만 보임) 웹 파트 버전이 운영보다 낮습니다. ${now} ` +
        `${b} 버전으로 만든 sppkg를 ${where} 자리에 올리고 배포해 주세요. 올리기 전까지 이 페이지에서는 옛 화면이 보입니다.`
      : `(관리자에게만 보임) 웹 파트 버전이 운영보다 높습니다. ${now} ` +
        `운영 배포(Actions › 운영 배포 / 되돌리기)로 ${a} 버전을 올리거나, ${where} 자리에 ${b} 버전 sppkg를 다시 올려 두 쪽을 맞춰 주세요.`;
  return { tone: 'warning', key, text };
}

/** 선생님이 닫은 안내를 기억하는 곳(이 브라우저). 버전 조합이 바뀌면 다시 보인다 */
export const VERSION_NOTICE_DISMISS_KEY = 'reportSorter.versionNoticeClosed';

export function noticeDismissed(key: string): boolean {
  try {
    return typeof localStorage !== 'undefined' && localStorage.getItem(VERSION_NOTICE_DISMISS_KEY) === key;
  } catch {
    return false;
  }
}

export function dismissNotice(key: string): void {
  try {
    if (typeof localStorage !== 'undefined') localStorage.setItem(VERSION_NOTICE_DISMISS_KEY, key);
  } catch {
    // 저장이 막혀 있으면 이번 화면에서만 닫힌다
  }
}

let cached: Promise<string | undefined> | undefined;

/** 한 번 열 때 한 번만 읽는다(여러 화면이 같이 불러도) */
export function liveVersionOnce(env: AppEnv): Promise<string | undefined> {
  if (!cached) cached = fetchLiveVersion(env);
  return cached;
}

/** 시험용: 읽어 둔 값을 지운다 */
export function resetVersionCheck(): void {
  cached = undefined;
  host = 'unknown';
}
