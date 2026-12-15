/**
 * 8회차 더하기 C·D 시험: 버전 글, 버전 읽기·비교, 안내 글 고르기. 실제 깃허브 페이지에는 요청하지 않는다(가짜 fetch).
 */
import { APP_VERSION } from './version';
import {
  PROD_WEB_BASE,
  TEST_WEB_BASE,
  appHost,
  appVersionLabel,
  cleanVersion,
  compareVersions,
  dismissNotice,
  fetchLiveVersion,
  noticeDismissed,
  parseVersionInfo,
  resetVersionCheck,
  setAppHost,
  shouldCheckVersion,
  versionInfoUrls,
  versionNotice
} from './versionCheck';

type Resp = { ok: boolean; text: () => Promise<string> };
const ok = (body: string): Resp => ({ ok: true, text: () => Promise.resolve(body) });
const notFound: Resp = { ok: false, text: () => Promise.resolve('') };

describe('내 설정 버전 글(C)', () => {
  it("'편의 기능 {APP_VERSION}'", () => {
    expect(appVersionLabel()).toBe(`편의 기능 ${APP_VERSION}`);
    expect(appVersionLabel('2.4.0')).toBe('편의 기능 2.4.0');
  });
});

describe('실행 환경(D)', () => {
  afterEach(() => resetVersionCheck());
  it('웹 파트(sppkg)로 돌 때만 비교한다', () => {
    expect(appHost()).toBe('unknown');
    expect(shouldCheckVersion()).toBe(false);
    setAppHost('web');
    expect(shouldCheckVersion()).toBe(false);
    setAppHost('sharepoint');
    expect(shouldCheckVersion()).toBe(true);
  });
  it('운영·테스트 주소를 헷갈리지 않는다', () => {
    expect(PROD_WEB_BASE).toBe('https://gpchoi91.github.io/report-sorter/');
    expect(versionInfoUrls('production')).toEqual([`${PROD_WEB_BASE}version.json`, `${PROD_WEB_BASE}version.txt`]);
    expect(versionInfoUrls('test')).toEqual([`${TEST_WEB_BASE}version.json`, `${TEST_WEB_BASE}version.txt`]);
    expect(versionInfoUrls('test').every((u) => u.indexOf('/staging/') > 0)).toBe(true);
    expect(versionInfoUrls('production').some((u) => u.indexOf('staging') >= 0)).toBe(false);
  });
});

describe('버전 읽기·비교(D)', () => {
  it('cleanVersion: 1.2.3 꼴만', () => {
    expect(cleanVersion('2.4.0')).toBe('2.4.0');
    expect(cleanVersion('v2.4.10')).toBe('2.4.10');
    expect(cleanVersion(' 02.4.0 ')).toBe('2.4.0');
    expect(cleanVersion('2.4.0-dev')).toBeUndefined();
    expect(cleanVersion('677af02')).toBeUndefined();
    expect(cleanVersion(undefined)).toBeUndefined();
    expect(cleanVersion('')).toBeUndefined();
  });
  it('parseVersionInfo: version.json과 운영 version.txt, 테스트 version.txt(커밋만)는 없음', () => {
    expect(parseVersionInfo('{"app":"report-sorter","version":"2.5.0","env":"production"}\n')).toBe('2.5.0');
    expect(parseVersionInfo('v2.4.0 677af021f6d5a4359b8c5f426b463c463701d6ec\n')).toBe('2.4.0');
    expect(parseVersionInfo('677af02\n')).toBeUndefined();
    expect(parseVersionInfo('<html>404</html>')).toBeUndefined();
    expect(parseVersionInfo('{oops')).toBeUndefined();
    expect(parseVersionInfo('')).toBeUndefined();
  });
  it('parseVersionInfo: version.json의 env가 다르면 쓰지 않는다', () => {
    const testJson = '{"version":"2.6.0","env":"test"}';
    expect(parseVersionInfo(testJson, 'production')).toBeUndefined();
    expect(parseVersionInfo(testJson, 'test')).toBe('2.6.0');
    expect(parseVersionInfo('{"version":"2.6.0"}', 'production')).toBe('2.6.0');
  });
  it('compareVersions: 숫자로 비교(2.10.0 > 2.9.9)', () => {
    expect(compareVersions('2.4.0', '2.4.0')).toBe(0);
    expect(compareVersions('2.3.9', '2.4.0')).toBe(-1);
    expect(compareVersions('2.10.0', '2.9.9')).toBe(1);
    expect(compareVersions('v2.4.1', '2.4.0')).toBe(1);
    expect(compareVersions('x', '2.4.0')).toBe(0);
  });
});

describe('fetchLiveVersion(D): 실패는 조용히', () => {
  it('version.json을 먼저, 없으면 version.txt', async () => {
    const seen: string[] = [];
    const f = (url: string): Promise<Resp> => {
      seen.push(url);
      return Promise.resolve(url.endsWith('.json') ? notFound : ok('v2.4.0 677af02'));
    };
    await expect(fetchLiveVersion('production', f)).resolves.toBe('2.4.0');
    expect(seen).toEqual(versionInfoUrls('production'));
  });
  it('version.json이 있으면 version.txt는 읽지 않는다', async () => {
    const seen: string[] = [];
    const f = (url: string): Promise<Resp> => {
      seen.push(url);
      return Promise.resolve(ok('{"version":"2.5.1","env":"production"}'));
    };
    await expect(fetchLiveVersion('production', f)).resolves.toBe('2.5.1');
    expect(seen.length).toBe(1);
  });
  it('쿠키·주소(Referer)를 보내지 않는다', async () => {
    let init: RequestInit | undefined;
    await fetchLiveVersion('production', (u, i) => {
      init = i;
      return Promise.resolve(ok('{"version":"2.4.0"}'));
    });
    expect(init && init.credentials).toBe('omit');
    expect(init && init.referrerPolicy).toBe('no-referrer');
    expect(init && init.cache).toBe('no-store');
  });
  it('네트워크·CORS 실패, 이상한 내용이면 undefined(던지지 않음)', async () => {
    await expect(fetchLiveVersion('production', () => Promise.reject(new TypeError('Failed to fetch')))).resolves.toBeUndefined();
    await expect(fetchLiveVersion('test', () => Promise.resolve(ok('677af02')))).resolves.toBeUndefined();
    await expect(fetchLiveVersion('production', () => Promise.resolve(notFound))).resolves.toBeUndefined();
  });
  it('시간이 지나면 멈추고 undefined', async () => {
    const f = (u: string, i?: RequestInit): Promise<Resp> =>
      new Promise((_resolve, reject) => {
        if (i && i.signal) i.signal.addEventListener('abort', () => reject(new Error('aborted')));
      });
    await expect(fetchLiveVersion('production', f, 5)).resolves.toBeUndefined();
  });
});

describe('안내 글 고르기(D)', () => {
  it('같거나 읽지 못하면 안내 없음', () => {
    expect(versionNotice('2.4.0', '2.4.0', true)).toBeUndefined();
    expect(versionNotice('2.4.0', undefined, true)).toBeUndefined();
    expect(versionNotice('2.4.0', 'abc', false)).toBeUndefined();
  });
  it('관리자: 두 버전과 할 일(앱 카탈로그에 같은 버전 sppkg)', () => {
    const n = versionNotice('2.3.9', '2.4.0', true);
    expect(n && n.tone).toBe('warning');
    const t = (n && n.text) || '';
    expect(t).toContain('관리자에게만 보임');
    expect(t).toContain('웹 파트(sppkg): 2.3.9');
    expect(t).toContain('운영 웹 앱(깃허브 페이지)·API: 2.4.0');
    expect(t).toContain("'SharePoint용 앱'의 report-sorter.sppkg");
    expect(t).toContain('2.4.0 버전으로 만든 sppkg');
    expect(t).toContain('낮습니다');
  });
  it('관리자: 웹 파트가 더 높으면 운영 배포 또는 sppkg 다시 올리기', () => {
    const t = (versionNotice('2.5.0', '2.4.0', true) || { text: '' }).text;
    expect(t).toContain('높습니다');
    expect(t).toContain('운영 배포');
    expect(t).toContain('2.4.0 버전 sppkg');
  });
  it('선생님: 짧은 한 줄, sppkg·앱 카탈로그 같은 말 없음', () => {
    const n = versionNotice('2.3.9', '2.4.0', false);
    expect(n && n.tone).toBe('info');
    const t = (n && n.text) || '';
    expect(t).toContain('2.3.9');
    expect(t).toContain('2.4.0');
    expect(t).not.toMatch(/sppkg|카탈로그|관리자에게만/);
    expect(t.length).toBeLessThan(90);
  });
  it('버전 숫자 바로 뒤에 조사를 붙이지 않는다', () => {
    const all = [versionNotice('2.3.9', '2.4.2', true), versionNotice('2.5.2', '2.4.0', true), versionNotice('2.3.2', '2.4.2', false)]
      .map((n) => (n ? n.text : ''))
      .join(' ');
    expect(all).not.toMatch(/\d(이|가|을|를|은|는|과|와|으로|로)[\s,.]/);
  });
  it('닫은 안내는 같은 버전 조합에서만 기억', () => {
    const key = (versionNotice('2.3.9', '2.4.0', false) || { key: '' }).key;
    expect(noticeDismissed(key)).toBe(false);
    dismissNotice(key);
    expect(noticeDismissed(key)).toBe(true);
    const other = (versionNotice('2.3.9', '2.4.1', false) || { key: '' }).key;
    expect(other).not.toBe(key);
    expect(noticeDismissed(other)).toBe(false);
  });
});
