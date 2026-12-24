import { defineConfig, type Plugin } from 'vite';
import react from '@vitejs/plugin-react';
import { cpSync, mkdirSync, readFileSync } from 'fs';
import { resolve } from 'path';

const mod = (p: string): string => resolve(__dirname, '../node_modules', p);
const ver = (p: string): string => JSON.parse(readFileSync(mod(`${p}/package.json`), 'utf8')).version;
// 버전이 바뀌면 폴더 이름도 바뀌어 옛 파일이 브라우저에 남아 섞이지 않는다
const OCR_DIR = `ocr-${ver('tesseract.js')}`;
const PDF_DIR = `pdf-${ver('pdfjs-dist')}`;

/**
 * 봉사활동 확인서 읽기 도구(web/certReaders.ts)가 실행 중에 받는 파일을 앱에 함께 담는다(web-dist/vendor).
 * 이렇게 두지 않으면 도구가 기본값인 바깥 주소(CDN)에서 받으려 한다.
 */
function vendorFiles(): Plugin {
  const out = resolve(__dirname, '../web-dist/vendor');
  return {
    name: 'vendor-files',
    apply: 'build',
    closeBundle() {
      mkdirSync(`${out}/${OCR_DIR}`, { recursive: true });
      mkdirSync(`${out}/${PDF_DIR}`, { recursive: true });
      cpSync(mod('tesseract.js/dist/worker.min.js'), `${out}/${OCR_DIR}/worker.min.js`);
      cpSync(mod('tesseract.js-core/tesseract-core-simd-lstm.wasm.js'), `${out}/${OCR_DIR}/tesseract-core-simd-lstm.wasm.js`);
      for (const l of ['kor', 'eng']) cpSync(mod(`@tesseract.js-data/${l}/4.0.0_best_int/${l}.traineddata.gz`), `${out}/${OCR_DIR}/${l}.traineddata.gz`);
      for (const d of ['cmaps', 'standard_fonts', 'wasm']) cpSync(mod(`pdfjs-dist/${d}`), `${out}/${PDF_DIR}/${d}`, { recursive: true });
    }
  };
}

// GitHub Pages: https://<user>.github.io/report-sorter/
export default defineConfig({
  root: __dirname,
  base: './',
  plugins: [react(), vendorFiles()],
  define: { __OCR_DIR__: JSON.stringify(OCR_DIR), __PDF_DIR__: JSON.stringify(PDF_DIR) },
  resolve: { dedupe: ['react', 'react-dom'] },
  server: { fs: { allow: [resolve(__dirname, '..')] } },
  build: { outDir: resolve(__dirname, '../web-dist'), emptyOutDir: true, chunkSizeWarningLimit: 2000 }
});
