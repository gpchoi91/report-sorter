declare module '*.module.scss' {
  const classes: Record<string, string>;
  export default classes;
}

interface ImportMetaEnv {
  /** 'test'면 테스트 환경(…/staging/) */
  readonly VITE_APP_ENV?: string;
}
interface ImportMeta {
  readonly env: ImportMetaEnv;
}
/** 확인서 읽기 도구 파일을 담은 폴더 이름(vite.config.ts의 define) */
declare const __OCR_DIR__: string;
declare const __PDF_DIR__: string;
declare module '*?url' {
  const url: string;
  export default url;
}
