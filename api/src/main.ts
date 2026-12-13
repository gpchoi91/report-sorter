/** 실행 시작점(Azure Functions 사용자 지정 처리기 또는 node server.js) */
import { createServer, depsFromEnv } from './server';
import { appConfig } from './context';
import { isTestEnv } from '../../src/webparts/reportSorter/services/env';

appConfig();
const port = Number(process.env.FUNCTIONS_CUSTOMHANDLER_PORT || process.env.PORT || 7071);
createServer(depsFromEnv()).listen(port, () => console.log(`[rs-api] ${isTestEnv() ? 'test' : 'production'} listening on ${port}`));
