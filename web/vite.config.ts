import { defineConfig, Plugin } from 'vite';
import react from '@vitejs/plugin-react';
import { resolve } from 'path';
import { APP_VERSION } from '../src/webparts/reportSorter/services/version';

/**
 * 빌드한 웹 앱 옆에 version.json을 내보낸다(8회차 더하기 D).
 * 쉐어포인트 웹 파트(sppkg)가 이 파일을 읽어 운영 웹 앱과 버전이 다르면 알린다(services/versionCheck.ts).
 * 운영은 …/report-sorter/version.json, 테스트(VITE_APP_ENV=test)는 …/report-sorter/staging/version.json(pages.yml이 함께 배포)
 */
function versionJson(): Plugin {
  return {
    name: 'rs-version-json',
    apply: 'build',
    generateBundle() {
      const env = process.env.VITE_APP_ENV === 'test' ? 'test' : 'production';
      this.emitFile({ type: 'asset', fileName: 'version.json', source: `${JSON.stringify({ app: 'report-sorter', version: APP_VERSION, env })}\n` });
    }
  };
}

// GitHub Pages: https://<user>.github.io/report-sorter/
export default defineConfig({
  root: __dirname,
  base: './',
  plugins: [react(), versionJson()],
  resolve: { dedupe: ['react', 'react-dom'] },
  server: { fs: { allow: [resolve(__dirname, '..')] } },
  build: { outDir: resolve(__dirname, '../web-dist'), emptyOutDir: true, chunkSizeWarningLimit: 2000 }
});
