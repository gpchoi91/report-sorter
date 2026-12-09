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
