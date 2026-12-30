/**
 * 개발용 화면 미리보기: Graph 호출을 가짜 데이터로 돌려 로그인 없이 화면을 본다.
 * npm run web:dev 후 http://localhost:5173/preview/?dark=1&feature=upload (채팅 보내기 전용 앱: ?app=chat)
 * (운영 빌드에는 들어가지 않는다: vite build는 web/index.html만 만든다)
 */
import * as React from 'react';
import '../fonts.css';
import { createRoot } from 'react-dom/client';
import { initializeIcons } from '@fluentui/react';
import ReportSorter from '../../src/webparts/reportSorter/components/ReportSorter';
import { Graph } from '../../src/webparts/reportSorter/services/graph';
import { DEFAULT_CONFIG } from '../../src/webparts/reportSorter/services/config';
import { neisSchedule, rosterXlsx, route } from './mockGraph';
import { setAppEnv } from '../../src/webparts/reportSorter/services/env';
import { setClaude } from '../../src/webparts/reportSorter/services/claudeEngine';
import { setTtWorker } from '../../src/webparts/reportSorter/services/ttRun';
import { singleAppOf } from '../../src/webparts/reportSorter/services/singleApp';

initializeIcons();
setTtWorker(() => new Worker(new URL('../ttWorker.ts', import.meta.url), { type: 'module' }));
setClaude(() => import('../../src/webparts/reportSorter/services/claudeApi').then((m) => m.engine));
const q = new URLSearchParams(window.location.search);
// ?env=test: 테스트 주소처럼(아직 운영에 열지 않은 기능이 보임)
if (q.get('env') === 'test') setAppEnv('test');
const dark = q.get('dark') === '1';
document.body.style.background = dark ? '#1d2342' : '#eef6fe';

(async () => {
  const roster = await rosterXlsx();
  const real = window.fetch.bind(window);
  window.fetch = async (input: RequestInfo | URL, init?: RequestInit): Promise<Response> => {
    const url = typeof input === 'string' ? input : input instanceof URL ? input.href : input.url;
    if (url.indexOf('open.neis.go.kr/hub/SchoolSchedule') >= 0) return neisSchedule();
    if (url.indexOf('graph.microsoft.com') < 0) return real(input, init);
    return route(url, (init && init.method) || 'GET', roster, q, init && init.body);
  };
  // ?scopes=1: 실행 때 권한 받기(getTokenFor)가 되는 앱처럼(관리센터 실행 단추 확인용)
  const graph = new Graph(q.get('scopes') === '1' ? { getToken: async () => 'preview', getTokenFor: async () => 'preview', getTokenSilentFor: async () => 'preview' } : { getToken: async () => 'preview' });
  createRoot(document.getElementById('root')!).render(
    <ReportSorter graph={graph} config={DEFAULT_CONFIG} isDarkTheme={dark} appLink="" initialFeature={q.get('feature') || undefined} only={singleAppOf(window.location.search)} />
  );
})().catch((e) => {
  document.body.textContent = String(e);
});
