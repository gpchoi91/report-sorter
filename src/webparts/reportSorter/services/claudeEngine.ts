/**
 * 클로드에 직접 묻는 도구를 웹 앱이 알려 주는 자리(web/main.tsx → services/claudeApi.ts).
 * 부르는 부분은 클로드를 고른 분만 그때 받는다. 이 파일은 앱을 열 때 함께 받으므로 작게 둔다.
 */
export interface IClaudeModel {
  id: string;
  name: string;
  /** 고를 수 있는 노력(low, medium …). 모델마다 다르고, 없으면 못 고르는 모델 */
  efforts: string[];
  /** 모델 갈래(opus, sonnet …) */
  line?: string;
  /** 한 번에 쓸 수 있는 가장 긴 답 */
  max?: number;
}
export interface IClaudeAsk {
  key: string;
  model: string;
  effort?: string;
  max?: number;
  text: string;
  signal?: AbortSignal;
}
/** 답과 쓴 양(토큰) */
export interface IClaudeAnswer {
  text: string;
  sent: number;
  got: number;
}
export interface IClaudeEngine {
  /** 이 키로 쓸 수 있는 모델(새것부터). 키가 맞는지도 이것으로 본다 */
  models: (key: string, signal?: AbortSignal) => Promise<IClaudeModel[]>;
  ask: (o: IClaudeAsk) => Promise<IClaudeAnswer>;
}
/** claudeApi.ts가 던지는 오류: 화면 글은 ttClaude의 claudeError가 정한다 */
export interface IClaudeFail {
  claude: true;
  status?: number;
  type?: string;
  code?: string;
  message: string;
  /** 연결이 안 됨 / 너무 오래 걸림 / 답을 거절함 / 답이 너무 길어 끊김 */
  /** 안 됐어도 요금이 나간 양(토큰) */
  sent?: number;
  got?: number;
  why?: 'network' | 'timeout' | 'refusal' | 'cut' | 'stopped';
}

let loader: (() => Promise<IClaudeEngine>) | undefined;
export function setClaude(f: (() => Promise<IClaudeEngine>) | undefined): void {
  loader = f;
}
export const hasClaude = (): boolean => !!loader;
export function claudeEngine(): Promise<IClaudeEngine> {
  return loader ? loader() : Promise.reject(new Error('이 화면에서는 클로드를 쓸 수 없습니다.'));
}
