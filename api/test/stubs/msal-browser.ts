// 시험용 가짜 @azure/msal-browser(web/auth.ts를 Node에서 불러 로그인 권한 흐름을 보려고). 진짜 로그인은 하지 않는다
export class InteractionRequiredAuthError extends Error {
  public errorCode: string;
  constructor(code: string) {
    super(code);
    this.errorCode = code;
  }
}
export type AccountInfo = { username: string };
export type AuthenticationResult = { accessToken: string; account: AccountInfo | null };
export type IPublicClientApplication = unknown;
export async function createNestablePublicClientApplication(): Promise<never> {
  throw new Error('시험에서는 쓰지 않음');
}
export async function createStandardPublicClientApplication(): Promise<never> {
  throw new Error('시험에서는 쓰지 않음');
}
