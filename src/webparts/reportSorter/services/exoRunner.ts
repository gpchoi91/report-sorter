import { CENTER_FOLDER } from './centerFolder';

/**
 * 메일 그룹(배포 목록) 자동 실행기(1.91.0, 사용자 요청 2026-12-12)
 *
 * 반 그룹(110@~311@ 등)은 Exchange 메일 그룹이라 Microsoft가 웹 앱(Graph)에서 회원을 바꾸지 못하게 막아 두었다.
 * 그래서 학교 Azure 구독에 'Azure Automation' 실행기(runbook)를 하나 두고, 앱 단추를 누르면 그 실행기가
 * Exchange Online PowerShell(관리 ID, app-only)로 Add/Remove-DistributionGroupMember를 실행한다.
 *
 *  - 누가 실행할 수 있나: Azure 권한(구독 소유자·기여자, 또는 실행기에 'Automation Operator' 역할을 받은 분)만.
 *    앱이 비밀 값(키·웹후크 주소)을 갖고 있지 않고, 앱을 쓰는 분의 로그인으로 Azure에 직접 작업을 만든다.
 *  - 실행기가 할 수 있는 일: 반 그룹 주소 모양(기본 110@처럼 숫자)에 맞는 메일 그룹(배포 목록)·메일 사용 보안 그룹의 회원 넣기·빼기만.
 *  - 설정(관리 › 실행기 자동 작업): 리소스 그룹·Automation 계정(관리 ID)·Exchange 모듈·runbook을 앱이 만들고,
 *    관리 ID에 Exchange.ManageAsApp 권한과 Exchange 관리자 역할을 준다(구독 소유자 + 전역 관리자가 한 번).
 *  - 기록: '00. 앱 설정/관리자 기록/메일 그룹 실행 기록.json'(관리자·담당자만 편집하는 폴더). 되돌리기는 실제로 바뀐 것만 반대로.
 *  - 실행기를 못 쓰면(설정 전·권한 없음·SharePoint 웹파트) 예전처럼 PowerShell 명령을 보여 준다.
 */

export const ARM = 'https://management.azure.com';
/** Azure Resource Manager 위임 권한(구독의 Azure 권한 범위 안에서만 동작) */
export const ARM_SCOPES = ['https://management.azure.com/user_impersonation'];
const S = (x: string): string => `https://graph.microsoft.com/${x}`;
/** 설정 때만 받는 Graph 권한(관리 ID에 Exchange 권한·역할 주기) */
export const RUNNER_SETUP_SCOPES = [S('AppRoleAssignment.ReadWrite.All'), S('Application.Read.All'), S('RoleManagement.ReadWrite.Directory')];

export const AUTOMATION_API = '2023-11-01';
const RG_API = '2021-04-01';
const AUTH_API = '2022-04-01';
const SUB_API = '2022-12-01';

/** Office 365 Exchange Online 앱 */
export const EXO_APP_ID = '00000002-0000-0ff1-ce00-000000000000';
/** Exchange.ManageAsApp 앱 역할 */
export const MANAGE_AS_APP_ROLE = 'dc50a0fb-09a3-484d-be87-e023b12c6440';
/** Entra 'Exchange 관리자' 역할 */
export const EXCHANGE_ADMIN_ROLE = '29232cdf-9323-42fd-ade2-1d097af3e4de';
/** Azure 'Automation Operator' 역할(작업 만들기·결과 읽기·runbook 읽기) */
export const AUTOMATION_OPERATOR_ROLE = 'd3881f73-407a-4167-8283-e981cbba0404';
/** Automation에서 관리 ID 연결이 확인된 버전(3.5.1·3.7.x는 Automation에서 연결 오류가 보고됨) */
export const EXO_MODULE_VERSION = '3.5.0';
export const EXO_MODULE = 'ExchangeOnlineManagement';
export const RUNBOOK_NAME = 'rs-mail-group-members';
/** runbook 내용을 바꾸면 올린다 → 설정 화면이 '실행기 새로 고치기'를 띄움 */
export const RUNBOOK_VERSION = 6;
/** 메일 그룹 만들기·(앱이 만든 그룹만) 지우기를 하는 runbook 버전(1.95.0) */
export const CREATE_RUNBOOK = 5;
/** 아무 메일 그룹 지우기(drop, 1.97.3 간편 관리센터 그룹 삭제)를 하는 runbook 버전 */
export const DROP_RUNBOOK = 6;
/** 앱이 만든 메일 그룹 표시(Exchange CustomAttribute15). 이 표시가 있는 그룹만 앱이 지운다 */
export const CREATED_TAG = 'report-sorter';
/** 앱이 만든 그룹을 지울 수 있는 기간(만들기 되돌리기용, 회원이 없을 때만) */
export const CREATED_DELETE_DAYS = 7;
/** 앱이 만든 그룹에 허용 목록 없이 회원을 넣을 수 있는 기간(처음 회원 '실패한 것만 다시'용) */
export const CREATED_GRACE_HOURS = 24;
/** 만들 수 없는 메일 주소(@ 앞) — 관리·사칭에 쓰일 수 있는 이름 */
export const RESERVED_ALIASES = ['admin', 'administrator', 'postmaster', 'hostmaster', 'webmaster', 'abuse', 'root', 'security', 'noreply', 'no-reply', 'it', 'helpdesk', 'support', 'principal', 'info', 'office', 'all', 'everyone', 'staff', 'teachers', 'students'];
export const RUNNER_DEFAULTS = { resourceGroup: 'rs-report-sorter', account: 'rs-mail-runner', location: 'koreacentral' };

export const RUNNER_FILE = `${CENTER_FOLDER}/메일 그룹 자동 실행기.json`;
export const RUNNER_LOG_FILE = `${CENTER_FOLDER}/메일 그룹 실행 기록.json`;
export const RUNNER_LOG_KEEP = 60;
/** 작업 하나에 넣는 최대 건수(작업 매개변수 크기·시간 여유) */
export const RUNNER_CHUNK = 400;
/** 실행기가 한 작업에서 받는 최대 건수(runbook도 같은 값으로 막음) */
export const RUNNER_MAX_PER_JOB = 600;
/** 결과를 기다리는 최대 시간(이후엔 Azure에서 계속 돌고, 기록을 다시 열면 결과를 읽는다) */
export const RUNNER_WAIT_MS = 30 * 60 * 1000;
/** 반 그룹 주소 모양 기본값(110@·201@·1010@): 실행기는 이 모양의 메일 그룹만 바꾼다 */
export const DEFAULT_GROUP_PATTERN = '^[0-9]{3,4}@';
/** Automation 변수 이름(구독 소유자만 바꿀 수 있어, 실행 권한만 있는 분이 허용 범위를 넓힐 수 없음) */
export const PATTERN_VARIABLE = 'RsGroupPattern';
/** 반 그룹 모양이 아니어도 실행기가 바꿔도 되는 메일 그룹 주소 목록(';'로 이음, 1.92.0 runbook v4부터) */
export const ALLOW_VARIABLE = 'RsGroupAllow';
/** 허용 그룹 최대 개수 */
export const ALLOW_MAX = 200;
/** 허용 목록을 읽는 runbook 버전 */
export const ALLOW_RUNBOOK = 4;
/** 앱이 만든 리소스 표시(이 표시가 없는 같은 이름 계정은 건드리지 않음) */
export const RUNNER_TAG = 'report-sorter mail group runner';
/** 새 계정·바꾼 주소를 기다리는 안내(여러 화면에서 같은 말) */
export const NEW_ACCOUNT_WAIT = "방금 만들었거나 주소를 바꾼 계정은 Exchange에 퍼지는 데 몇 분~30분 걸립니다. '찾지 못함' 실패가 나오면 30분쯤 뒤 '실패한 것만 다시'를 눌러 주세요.";

export type RunnerCall = <T>(method: string, path: string, body?: unknown, headers?: Record<string, string>, scopes?: string[], raw?: boolean) => Promise<T>;

export interface IRunnerConfig {
  v: 1;
  subscriptionId: string;
  subscriptionName?: string;
  resourceGroup: string;
  account: string;
  location: string;
  /** 학교 테넌트 처음 도메인(xxx.onmicrosoft.com): Connect-ExchangeOnline -Organization */
  organization: string;
  /** Automation 계정 관리 ID(서비스 주체 개체 id) */
  principalId?: string;
  runbookVersion?: number;
  setupAt?: string;
  setupBy?: string;
  /** 시험 실행(연결 확인)이 성공한 때 */
  checkedAt?: string;
  /** 실행기가 바꿀 수 있는 그룹 주소 모양(정규식, Automation 변수에도 같은 값) */
  groupPattern?: string;
  /** 반 그룹 모양이 아니어도 바꿔도 되는 메일 그룹 주소(소문자, Automation 변수 RsGroupAllow에도 같은 값) */
  allowGroups?: string[];
}

/** 메일 그룹 회원 바꾸기 한 건 */
export interface IMailOp {
  /** 그룹 메일 주소 */
  g: string;
  /** 회원 계정 주소(UPN). 만들기(create)는 소유자 */
  m: string;
  /** add·remove = 회원 넣기·빼기, create = 메일 그룹 만들기(1.95.0), delete = 앱이 만든 메일 그룹 지우기(만들기 되돌리기), drop = 고른 메일 그룹 지우기(1.97.3, 되살릴 수 없음) */
  op: 'add' | 'remove' | 'create' | 'delete' | 'drop';
  /** drop: 고른 그룹의 id(실행기가 그 주소의 그룹이 같은 그룹인지 확인) */
  x?: string;
  /** 화면·기록용 이름 */
  name?: string;
  /** 화면·기록용 그룹 이름(만들기는 이 이름으로 만듦) */
  gName?: string;
  /** 만들기: 메일 그룹(distribution) 또는 메일 사용 보안 그룹(security) */
  kind?: 'distribution' | 'security';
  /** 만들기: 설명 */
  desc?: string;
}

/** ok = 바꿈, already = 이미 그렇게 되어 있음, fail = 실패, skipped = 넣기 실패로 빼지 않음, dry = 시험(바꾸지 않음) */
export type MailOpState = 'ok' | 'already' | 'fail' | 'skipped' | 'dry';
export interface IMailOpResult {
  i: number;
  r: MailOpState;
  e?: string;
}

export interface IRunnerJobOut {
  ok: boolean;
  stage?: string;
  error?: string;
  results?: IMailOpResult[];
}

export type RunStatus = 'running' | 'done' | 'failed';

/** 기록 한 줄(작업 하나 또는 쪼갠 작업 여럿) */
export interface IMailRunRec {
  id: string;
  at: string;
  by: string;
  email: string;
  /** 어디서(학생 계정 전환·간편 관리센터·학적변동 계정·되돌리기) */
  source: string;
  title: string;
  ops: IMailOp[];
  /** Azure 작업 이름(시작한 순서대로, 작업은 하나씩 차례로) */
  jobs: string[];
  /** 작업마다 맡은 건 번호(ops 번호). 없으면(옛 기록) chunkOps로 다시 계산 */
  chunks?: number[][];
  status: RunStatus;
  results?: IMailOpResult[];
  error?: string;
  /** 시험 주소에서 바꾸지 않고 기록만 */
  simulated?: boolean;
  /** Exchange에서 바꾸지 않고 확인만(DryRun) */
  dry?: boolean;
  /** 이 기록이 되돌린 기록 id(여럿이면 쉼표로) */
  undoOf?: string;
  /** 이 기록을 되돌린 기록 id */
  undoneBy?: string;
  /** '실패한 것만 다시'로 만든 기록이면 처음 기록 id */
  retryOf?: string;
  finishedAt?: string;
}

export interface IMailRunLog {
  v: 1;
  runs: IMailRunRec[];
}

// ---------------------------------------------------------------- 순수 함수

/**
 * 실행기로 바꿀 수 있는 그룹 종류인지: Exchange 메일 그룹(배포 목록·메일 사용 보안 그룹, 동적·동기화 제외).
 * 어느 그룹을 바꿀지는 주소 모양(groupAllowed, 실행기의 RsGroupPattern)으로 다시 제한한다
 * — 반 그룹 모양이 아닌 메일 사용 보안 그룹(파일·팀 권한에 쓰일 수 있음)은 PowerShell 명령으로.
 */
export function isRunnerGroup(g: {
  mailEnabled?: boolean | null;
  securityEnabled?: boolean | null;
  groupTypes?: string[] | null;
  membershipRule?: string | null;
  onPremisesSyncEnabled?: boolean | null;
}): boolean {
  const t = g.groupTypes || [];
  if (t.indexOf('Unified') >= 0 || t.indexOf('DynamicMembership') >= 0 || g.membershipRule || g.onPremisesSyncEnabled) return false;
  return !!g.mailEnabled;
}

const lower = (s?: string | null): string => String(s || '').trim().toLowerCase();
const EMAIL = /^[^@\s'"`;|&<>]+@[^@\s'"`;|&<>]+\.[^@\s'"`;|&<>]+$/;

/** 실행기에 보낼 수 있는 건인지(주소 모양). 실행기도 같은 검사를 한 번 더 한다 */
export function opProblem(o: IMailOp): string | undefined {
  if (o.op !== 'add' && o.op !== 'remove' && o.op !== 'create' && o.op !== 'delete' && o.op !== 'drop') return '넣기·빼기·만들기가 아닙니다.';
  if (o.op === 'drop' && !/^[0-9a-f-]{36}$/i.test(String(o.x || ''))) return '지울 그룹 id 모양이 아닙니다.';
  if (o.op === 'create') {
    const n = String(o.gName || '').trim();
    if (!n) return '만들 그룹 이름이 없습니다.';
    // eslint-disable-next-line no-control-regex
    if (n.length > 64 || /[<>;|`"\\*?\u0000-\u001f]/.test(n)) return `그룹 이름(${n.slice(0, 20)})에 쓸 수 없는 글자가 있거나 너무 깁니다(64자까지).`;
    if (o.kind !== 'distribution' && o.kind !== 'security') return '만들 그룹 종류가 없습니다.';
    if (!/^[a-z0-9][a-z0-9._-]*@/i.test(String(o.g || '').trim())) return `그룹 주소(${o.g || '없음'})는 영문·숫자·. _ - 로만 적어 주세요.`;
    if (RESERVED_ALIASES.indexOf(lower(String(o.g).split('@')[0])) >= 0) return `'${String(o.g).split('@')[0]}'은 관리용으로 남겨 둔 주소라 만들 수 없습니다.`;
  }
  if (!EMAIL.test(String(o.g || '').trim())) return `그룹 주소(${o.g || '없음'})가 메일 주소 모양이 아닙니다.`;
  if (!EMAIL.test(String(o.m || '').trim())) return `계정 주소(${o.m || '없음'})가 메일 주소 모양이 아닙니다.`;
  return undefined;
}

/** 같은 건은 한 번만, 넣기 먼저·빼기 나중(새 반에 못 넣은 학생을 옛 반에서 빼지 않게 실행기가 순서를 씀) */
export function normalizeOps(ops: IMailOp[]): IMailOp[] {
  const seen: { [k: string]: boolean } = {};
  const out: IMailOp[] = [];
  ops.forEach((o) => {
    const x = { ...o, g: lower(o.g), m: lower(o.m) };
    const k = `${x.op}|${x.g}|${x.m}`;
    if (seen[k]) return;
    seen[k] = true;
    out.push(x);
  });
  return out
    .filter((o) => o.op === 'create')
    .concat(out.filter((o) => o.op === 'add'), out.filter((o) => o.op === 'remove'), out.filter((o) => o.op === 'delete'), out.filter((o) => o.op === 'drop'));
}

/** 이 목록에서 만드는(create) 그룹 주소 */
export function creatingGroups(ops: IMailOp[]): { [g: string]: boolean } {
  const out: { [g: string]: boolean } = {};
  ops.filter((o) => o.op === 'create').forEach((o) => (out[lower(o.g)] = true));
  return out;
}

/** 실행기가 메일 그룹을 만들 수 있는 버전인지 */
export function canCreate(cfg: Pick<IRunnerConfig, 'runbookVersion'> | undefined): boolean {
  return !!cfg && (cfg.runbookVersion || 0) >= CREATE_RUNBOOK;
}

/** 실행기가 아무 메일 그룹이나 지울 수 있는 버전인지(1.97.3) */
export function canDrop(cfg: Pick<IRunnerConfig, 'runbookVersion'> | undefined): boolean {
  return !!cfg && (cfg.runbookVersion || 0) >= DROP_RUNBOOK;
}

/** 같은 학생을 한 그룹에 넣고 빼는 건이 함께 있으면(서로 지움) 오류 */
export function conflictingOps(ops: IMailOp[]): string[] {
  const add: { [k: string]: boolean } = {};
  ops.filter((o) => o.op === 'add').forEach((o) => (add[`${lower(o.g)}|${lower(o.m)}`] = true));
  return ops.filter((o) => o.op === 'remove' && add[`${lower(o.g)}|${lower(o.m)}`]).map((o) => `${o.name || o.m} ↔ ${o.gName || o.g}`);
}

/**
 * 작업 나누기: 한 학생의 넣기·빼기는 같은 작업에 둔다(실행기가 '넣기 실패 → 빼지 않음'을 한 작업 안에서만 지킴).
 * 돌려주는 것은 작업마다 맡은 건 번호(ops 번호), 작업 안에서도 넣기 먼저.
 */
export function chunkIndexes(ops: IMailOp[], size: number = RUNNER_CHUNK): number[][] {
  const order4 = (c: number[]): number[] =>
    (['create', 'add', 'remove', 'delete', 'drop'] as IMailOp['op'][]).reduce((acc: number[], k) => acc.concat(c.filter((i) => ops[i].op === k)), []);
  // 만들기·지우기가 있으면 한 작업에(만든 뒤 넣기, 뺀 뒤 지우기). 처음 회원은 RUNNER_MAX_PER_JOB까지
  if (ops.some((o) => o.op === 'create' || o.op === 'delete' || o.op === 'drop')) return [order4(ops.map((_, i) => i))];
  const byMember: { [m: string]: number[] } = {};
  const order: string[] = [];
  ops.forEach((o, i) => {
    const k = lower(o.m);
    if (!byMember[k]) {
      byMember[k] = [];
      order.push(k);
    }
    byMember[k].push(i);
  });
  const chunks: number[][] = [];
  let cur: number[] = [];
  order.forEach((k) => {
    const list = byMember[k];
    if (cur.length && cur.length + list.length > size) {
      chunks.push(cur);
      cur = [];
    }
    cur = cur.concat(list);
  });
  if (cur.length) chunks.push(cur);
  return chunks.map(order4);
}

export function chunkOps(ops: IMailOp[], size: number = RUNNER_CHUNK): IMailOp[][] {
  return chunkIndexes(ops, size).map((c) => c.map((i) => ops[i]));
}

/** 실행기 매개변수(JSON을 base64로: Automation이 JSON 모양 매개변수를 객체로 바꾸는 일을 피함) */
export function encodeOps(ops: IMailOp[]): string {
  const json = JSON.stringify(
    ops.map((o) =>
      o.op === 'create'
        ? { g: lower(o.g), m: lower(o.m), op: o.op, n: String(o.gName || '').trim(), k: o.kind, d: String(o.desc || '').trim().slice(0, 500) }
        : o.op === 'drop'
          ? { g: lower(o.g), m: lower(o.m), op: o.op, x: lower(o.x) }
          : { g: lower(o.g), m: lower(o.m), op: o.op }
    )
  );
  // UTF-8 바이트 문자열로 바꿔 base64(TextEncoder가 없는 곳에서도)
  const bin = encodeURIComponent(json).replace(/%([0-9A-F]{2})/g, (_, h: string) => String.fromCharCode(parseInt(h, 16)));
  return btoa(bin);
}

/** 작업 출력에서 결과 줄(RS_RESULT:{…})을 찾는다. 없으면 undefined */
export function parseJobOutput(text: string): IRunnerJobOut | undefined {
  const lines = String(text || '').split(/\r?\n/);
  for (let i = lines.length - 1; i >= 0; i--) {
    const at = lines[i].indexOf('RS_RESULT:');
    if (at < 0) continue;
    try {
      const j = JSON.parse(lines[i].slice(at + 'RS_RESULT:'.length));
      if (!j || typeof j !== 'object') return undefined;
      const raw = j.results === undefined || j.results === null ? [] : Array.isArray(j.results) ? j.results : [j.results];
      const results: IMailOpResult[] = raw
        .filter((r: unknown) => r && typeof r === 'object')
        .map((r: { i?: unknown; r?: unknown; e?: unknown }) => ({
          i: Number(r.i),
          r: (['ok', 'already', 'fail', 'skipped', 'dry'].indexOf(String(r.r)) >= 0 ? String(r.r) : 'fail') as MailOpState,
          ...(r.e ? { e: String(r.e) } : {})
        }))
        .filter((r: IMailOpResult) => isFinite(r.i) && r.i >= 0);
      return { ok: !!j.ok, stage: j.stage ? String(j.stage) : undefined, error: j.error ? String(j.error) : undefined, results };
    } catch {
      return undefined;
    }
  }
  return undefined;
}

/**
 * 작업별 결과를 전체 번호로 합친다. 아직 끝나지 않은 작업(outs[i] 없음)의 건은 결과를 넣지 않는다(기다리는 중).
 * 끝난 작업에 결과 줄이 없는 건은 실패(까닭: 작업 오류).
 */
export function mergeResults(chunkIdx: number[][], outs: (IRunnerJobOut | undefined)[]): IMailOpResult[] {
  const res: IMailOpResult[] = [];
  chunkIdx.forEach((c, ci) => {
    const out = outs[ci];
    if (!out) return;
    const byI: { [i: number]: IMailOpResult } = {};
    (out.results || []).forEach((r) => (byI[r.i] = r));
    c.forEach((at, j) => {
      const r = byI[j];
      res.push(r ? { i: at, r: r.r, ...(r.e ? { e: r.e } : {}) } : { i: at, r: 'fail', e: out.error || '결과를 받지 못했습니다.' });
    });
  });
  return res.sort((a, b) => a.i - b.i);
}

export interface IRunSummary {
  ok: number;
  already: number;
  fail: number;
  skipped: number;
  dry: number;
  pending: number;
}

export function summarize(rec: Pick<IMailRunRec, 'ops' | 'results'>): IRunSummary {
  const s: IRunSummary = { ok: 0, already: 0, fail: 0, skipped: 0, dry: 0, pending: 0 };
  const by: { [i: number]: IMailOpResult } = {};
  (rec.results || []).forEach((r) => (by[r.i] = r));
  rec.ops.forEach((_, i) => {
    const r = by[i];
    if (!r) s.pending++;
    else s[r.r]++;
  });
  return s;
}

/**
 * 같은 화면에서 이어 한 기록들(처음 + 실패한 것만 다시…)을 하나로: 건마다 가장 나중 결과.
 * 되돌리기 대상(ok)은 어느 기록에서든 실제로 바뀐 건.
 */
export function combineRecs(recs: Pick<IMailRunRec, 'ops' | 'results'>[]): { ops: IMailOp[]; results: IMailOpResult[]; changed: boolean[] } {
  const key = (o: IMailOp): string => `${o.op}|${lower(o.g)}|${lower(o.m)}`;
  const ops: IMailOp[] = [];
  const at: { [k: string]: number } = {};
  const results: (IMailOpResult | undefined)[] = [];
  const changed: boolean[] = [];
  recs.forEach((rec) => {
    const by: { [i: number]: IMailOpResult } = {};
    (rec.results || []).forEach((r) => (by[r.i] = r));
    rec.ops.forEach((o, i) => {
      const k = key(o);
      if (at[k] === undefined) {
        at[k] = ops.length;
        ops.push(o);
        results.push(undefined);
        changed.push(false);
      }
      const j = at[k];
      const r = by[i];
      if (r) {
        results[j] = { ...r, i: j };
        if (r.r === 'ok') changed[j] = true;
      }
    });
  });
  return { ops, results: results.filter((r): r is IMailOpResult => !!r), changed };
}

/** 되돌리기: 실제로 바뀐 것(ok)만 반대로. 뺀 것을 먼저 다시 넣고, 넣은 것을 나중에 뺀다 */
export function undoOps(rec: Pick<IMailRunRec, 'ops' | 'results'>): IMailOp[] {
  const done: { [i: number]: boolean } = {};
  (rec.results || []).forEach((r) => r.r === 'ok' && (done[r.i] = true));
  const changed = rec.ops.filter((_, i) => done[i]);
  const readd: IMailOp[] = changed.filter((o) => o.op === 'remove').map((o) => ({ ...o, op: 'add' as const }));
  const unadd = changed.filter((o) => o.op === 'add').map((o) => ({ ...o, op: 'remove' as const }));
  // 만든 그룹은 지운다(앱이 만든 표시가 있는 그룹만, 실행기가 다시 확인). 지운 그룹은 되살리지 않음
  const uncreate = changed.filter((o) => o.op === 'create').map((o) => ({ g: o.g, m: o.m, op: 'delete' as const, name: o.name, gName: o.gName }));
  return readd.concat(unadd, uncreate);
}

/** 실패한 것만 다시 */
export function failedOps(rec: Pick<IMailRunRec, 'ops' | 'results'>): IMailOp[] {
  const bad: { [i: number]: boolean } = {};
  (rec.results || []).forEach((r) => (r.r === 'fail' || r.r === 'skipped') && (bad[r.i] = true));
  return rec.ops.filter((_, i) => bad[i]);
}

/** 기록 파일 글 → 기록(깨졌으면 빈 기록) */
export function cleanLog(x: unknown): IMailRunLog {
  const runs = x && typeof x === 'object' && Array.isArray((x as IMailRunLog).runs) ? (x as IMailRunLog).runs : [];
  return {
    v: 1,
    runs: runs.filter((r) => r && typeof r.id === 'string' && Array.isArray(r.ops) && Array.isArray(r.jobs))
  };
}

/** 기록에 넣거나 바꾸고(같은 id) 최근 것부터 KEEP개만 */
export function upsertRun(log: IMailRunLog, rec: IMailRunRec, keep: number = RUNNER_LOG_KEEP): IMailRunLog {
  const others = log.runs.filter((r) => r.id !== rec.id);
  const runs = [rec].concat(others).sort((a, b) => (a.at < b.at ? 1 : a.at > b.at ? -1 : 0));
  // 하는 중인 기록은 잘라 내지 않는다
  const kept = runs.filter((r, i) => i < keep || r.status === 'running');
  return { v: 1, runs: kept };
}

/** Azure 작업 상태 → 끝났는지 */
export function jobFinished(status: string): 'done' | 'failed' | undefined {
  const s = String(status || '');
  if (s === 'Completed') return 'done';
  if (['Failed', 'Stopped', 'Suspended', 'Blocked', 'Disconnected', 'Removing'].indexOf(s) >= 0) return 'failed';
  return undefined;
}

export function armBase(c: Pick<IRunnerConfig, 'subscriptionId' | 'resourceGroup' | 'account'>): string {
  return `${ARM}/subscriptions/${encodeURIComponent(c.subscriptionId)}/resourceGroups/${encodeURIComponent(c.resourceGroup)}/providers/Microsoft.Automation/automationAccounts/${encodeURIComponent(c.account)}`;
}

/** 설정 값 검사(이름 규칙: Azure 리소스 그룹·Automation 계정) */
export function configProblems(c: Partial<IRunnerConfig>): string[] {
  const e: string[] = [];
  if (!/^[0-9a-f-]{36}$/i.test(String(c.subscriptionId || ''))) e.push('Azure 구독을 골라 주세요.');
  if (!/^[-\w._()]{1,90}$/.test(String(c.resourceGroup || '')) || /\.$/.test(String(c.resourceGroup || ''))) e.push('리소스 그룹 이름은 영문·숫자·-_.() 90자 이하(마침표로 끝나지 않게)입니다.');
  if (!/^[A-Za-z][A-Za-z0-9-]{4,48}[A-Za-z0-9]$/.test(String(c.account || ''))) e.push('Automation 계정 이름은 영문으로 시작하는 6~50자(영문·숫자·-)입니다.');
  if (!/^[a-z0-9]+$/.test(String(c.location || ''))) e.push('지역 이름(예: koreacentral)이 올바르지 않습니다.');
  if (!/^[a-z0-9-]+\.onmicrosoft\.com$/i.test(String(c.organization || ''))) e.push('학교 테넌트 기본 도메인(…onmicrosoft.com)을 찾지 못했습니다.');
  return e;
}

/** 새 작업 이름(GUID) */
export function newJobId(rand: () => number = Math.random): string {
  const c = typeof crypto !== 'undefined' ? (crypto as Crypto & { randomUUID?: () => string }) : undefined;
  if (c && typeof c.randomUUID === 'function') return c.randomUUID();
  const h = (n: number): string =>
    Array.from({ length: n }, () =>
      Math.floor(rand() * 16)
        .toString(16)
    ).join('');
  return `${h(8)}-${h(4)}-4${h(3)}-${'89ab'[Math.floor(rand() * 4)]}${h(3)}-${h(12)}`;
}

/** Azure 오류를 선생님이 읽을 글로 */
export function armError(e: unknown): string {
  const err = e as { status?: number; message?: string; code?: string };
  const raw = String((err && err.message) || e || '');
  const st = err && err.status;
  if (/AADSTS(65001|90094|90095)|admin(istrator)? (approval|consent)/i.test(raw))
    return "이 권한은 관리자 승인이 필요합니다. 전역 관리자가 같은 단추를 눌러 동의 창에서 '조직을 대신하여 동의'에 체크하고 수락하면, 그 뒤로는 다른 선생님도 쓸 수 있습니다.";
  if (/AADSTS|consent|interaction_required|user_cancelled|popup/i.test(raw) && !st)
    return `Azure 권한 동의를 받지 못했습니다. 다시 눌러 뜨는 창에서 수락해 주세요. Teams 안에서 창이 뜨지 않으면 PC 브라우저에서 앱을 열어 주세요. (${raw.slice(0, 160)})`;
  if (st === 401) return 'Azure 로그인이 만료되었습니다. 앱을 닫았다 다시 연 뒤 다시 해 주세요.';
  if (st === 403 || /AuthorizationFailed/i.test(raw))
    return "이 계정에는 메일 그룹 자동 실행기를 쓸 Azure 권한이 없습니다. 관리자에게 '관리 › 실행기 자동 작업 › 실행 권한 맞추기'를 부탁해 주세요.";
  if (st === 404 || /ResourceNotFound|ResourceGroupNotFound|NotFound/i.test(raw)) return "메일 그룹 자동 실행기를 찾지 못했습니다(지워졌거나 이름이 바뀜). 관리자가 관리 › 실행기 자동 작업 › ① 실행기에서 '실행기 다시 설정하기'를 눌러야 합니다.";
  if (st === 409 && /MissingSubscriptionRegistration|NotRegistered/i.test(raw)) return 'Azure 구독에 Automation 서비스가 아직 등록되지 않았습니다. 잠시 뒤 다시 해 주세요.';
  if (st === 429 || st === 503 || st === 504) return 'Azure가 잠시 바쁩니다. 1~2분 뒤 다시 해 주세요.';
  return raw ? `Azure 오류: ${raw.slice(0, 300)}` : 'Azure 오류가 났습니다.';
}

/** 실행기 결과 글(한 건) */
export function stateText(r?: IMailOpResult): string {
  if (!r) return '기다리는 중';
  if (r.r === 'ok') return '✔ 바꿈';
  if (r.r === 'already') return '✔ 이미 되어 있음';
  if (r.r === 'skipped') return '건너뜀(새 반 그룹에 넣지 못해 옛 그룹에서 빼지 않음)';
  if (r.r === 'dry') return '시험(바꾸지 않음)';
  return `✖ 실패${r.e ? `: ${friendlyExo(r.e)}` : ''}`;
}

/** Exchange 영어 오류를 짧은 한국어로 */
export function friendlyExo(e: string): string {
  const s = String(e || '');
  if (/bad op/i.test(s)) return "실행기가 예전 버전이라 하지 못했습니다. 구독 소유자가 관리 › 실행기 자동 작업에서 '실행기 다시 설정하기'를 눌러 주세요.";
  if (/create failed/i.test(s)) return '그룹을 만들지 못해 넣지 않았습니다.';
  if (/tag not set, group left/i.test(s)) return '그룹을 만들었지만 앱 표시를 붙이지 못했고 다시 지우지도 못했습니다. Exchange 관리 센터에서 그 그룹을 지운 뒤 다시 만들어 주세요.';
  if (/tag not set/i.test(s)) return '그룹을 만들었지만 앱 표시를 붙이지 못해 다시 지웠습니다. 잠시 뒤 다시 만들어 주세요.';
  if (/reserved address/i.test(s)) return '관리용으로 남겨 둔 주소라 만들지 않았습니다.';
  if (/group not empty/i.test(s)) return `빼지 못한 회원이나 그 뒤 넣은 회원이 남아 그룹을 지우지 않았습니다. 회원을 뺀 뒤 ${CREATED_DELETE_DAYS}일 안에 되돌리기를 다시 누르거나 Exchange 관리 센터에서 지워 주세요.`;
  if (/too old to delete/i.test(s)) return `만든 지 ${CREATED_DELETE_DAYS}일이 지나 앱에서 지우지 않았습니다(Exchange 관리 센터에서 지워 주세요).`;
  if (/group exists/i.test(s)) return '같은 주소나 이름의 그룹·계정이 이미 있습니다. 다른 이름이나 주소로 만들어 주세요.';
  if (/synced group/i.test(s)) return '학교 서버(온-프레미스)에서 동기화된 그룹이라 지우지 않았습니다. 학교 서버에서 지워 주세요.';
  if (/different group/i.test(s)) return '그 주소의 그룹이 고른 그룹과 달라 지우지 않았습니다. 앱을 닫았다 다시 연 뒤 다시 골라 주세요.';
  if (/not created by app/i.test(s)) return '앱이 만든 그룹이 아니라 지우지 않았습니다.';
  if (/bad group name|bad kind|domain not accepted/i.test(s)) return '그룹 이름·종류·주소 도메인이 맞지 않아 만들지 않았습니다.';
  if (/group not allowed/i.test(s)) return '실행기가 맡는 반 그룹 주소 모양이 아닙니다(PowerShell 명령으로 바꿔 주세요).';
  if (/member not in school/i.test(s)) return '학교 도메인 계정이 아니라 넣거나 빼지 않았습니다.';
  if (/accepted domains unreadable/i.test(s)) return '실행기가 학교 도메인 목록을 읽지 못해 멈췄습니다(Exchange 권한 확인 필요). 관리 › 실행기 자동 작업에서 시험 실행해 주세요.';
  if (/pattern variable missing/i.test(s)) return "실행기 설정(반 그룹 주소 모양)이 없습니다. 관리 › 실행기 자동 작업에서 '실행기 다시 설정하기'를 눌러 주세요.";
  if (/couldn.?t be found|could not be found|couldn.?t find|not found/i.test(s)) return 'Exchange에서 계정이나 그룹을 아직 찾지 못했습니다(새로 만들거나 주소를 바꾼 계정은 Exchange에 퍼지는 데 30분쯤 걸림). 조금 뒤 \'실패한 것만 다시\'를 눌러 주세요.';
  if (/not allowed type/i.test(s)) return '실행기가 바꿀 수 없는 그룹 종류입니다(PowerShell 명령으로 바꿔 주세요).';
  if (/access ?denied|not authorized|unauthorized|forbidden/i.test(s)) return 'Exchange 권한이 없습니다(실행기에 Exchange 관리자 역할이 반영되지 않았을 수 있음, 최대 1시간).';
  return s.slice(0, 200);
}

// ---------------------------------------------------------------- runbook(PowerShell 5.1)

/**
 * 실행기 runbook 내용. 매개변수: OpsB64(base64 JSON [{g,m,op}]), Organization(xxx.onmicrosoft.com), DryRun('1'이면 바꾸지 않고 확인만).
 * 순수 메일 그룹(MailUniversalDistributionGroup)만, 넣기 → (새 계정이 Exchange에 퍼지기를 몇 분 기다려 다시) → 빼기 순서.
 * 넣기가 실패한 회원은 같은 작업 안에서 빼지 않는다(어느 반 그룹에도 없는 때가 없게).
 */
export function runbookScript(): string {
  return [
    '<#',
    `  ${RUNBOOK_NAME}  RS_RUNBOOK_VERSION=${RUNBOOK_VERSION}`,
    '  Created by the report-sorter app (Admin > Mail group runner). Do not edit: the app overwrites it.',
    '  Adds/removes members of mail groups (distribution or mail-enabled security) matching RsGroupPattern or listed in RsGroupAllow.',
    `  Creates mail groups in a school domain (tagged CustomAttribute15 = ${CREATED_TAG}); deletes only empty tagged groups created within ${CREATED_DELETE_DAYS} days.`,
    '  drop = delete a chosen mail group (any, not synced; the object id must match). Cannot be undone.',
    '#>',
    'param(',
    '  [Parameter(Mandatory = $true)][string]$OpsB64,',
    '  [Parameter(Mandatory = $true)][string]$Organization,',
    "  [string]$DryRun = '0'",
    ')',
    "$ErrorActionPreference = 'Stop'",
    "$ProgressPreference = 'SilentlyContinue'",
    "function Out-Result($obj) { Write-Output ('RS_RESULT:' + ($obj | ConvertTo-Json -Compress -Depth 6)) }",
    'try {',
    '  Connect-ExchangeOnline -ManagedIdentity -Organization $Organization -ShowBanner:$false | Out-Null',
    '} catch {',
    "  Out-Result @{ ok = $false; stage = 'connect'; error = [string]$_.Exception.Message }",
    '  return',
    '}',
    'try {',
    '  $json = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($OpsB64))',
    '  # Windows PowerShell ConvertFrom-Json emits an array as one object: unwrap with foreach',
    '  $parsed = ConvertFrom-Json -InputObject $json',
    '  $ops = @()',
    '  foreach ($x in $parsed) { $ops += $x }',
    '} catch {',
    "  Out-Result @{ ok = $false; stage = 'input'; error = 'bad input' }",
    '  return',
    '}',
    `if ($ops.Count -gt ${600}) { Out-Result @{ ok = $false; stage = 'input'; error = 'too many (max ${600})' }; return }`,
    '# Allowed group address pattern: an Automation variable only subscription owners can change',
    'try {',
    `  $pat = [string](Get-AutomationVariable -Name '${'RsGroupPattern'}')`,
    "  if (-not $pat) { throw 'empty' }",
    '} catch {',
    "  Out-Result @{ ok = $false; stage = 'config'; error = 'group pattern variable missing' }",
    '  return',
    '}',
    '# Extra allowed group addresses (optional): another Automation variable, separated by ;',
    '$allow = @{}',
    `try { foreach ($a in ([string](Get-AutomationVariable -Name '${'RsGroupAllow'}')).Split(';')) { $t = $a.Trim().ToLower(); if ($t) { $allow[$t] = $true } } } catch { }`,
    '# Members must be in a school (accepted) domain',
    '$domains = @{}',
    'try { foreach ($d in @(Get-AcceptedDomain -ErrorAction Stop)) { $domains[([string]$d.DomainName).ToLower()] = $true } } catch { }',
    "if ($domains.Count -eq 0) { Out-Result @{ ok = $false; stage = 'config'; error = 'accepted domains unreadable' }; try { Disconnect-ExchangeOnline -Confirm:$false | Out-Null } catch { }; return }",
    "$dry = ($DryRun -eq '1' -or $DryRun -eq 'True')",
    "$mailRe = '^[^@\\s''\"`;|&<>]+@[^@\\s''\"`;|&<>]+\\.[^@\\s''\"`;|&<>]+$'",
    '$groups = @{}',
    'function Get-G([string]$g) {',
    '  $k = $g.ToLower()',
    '  if (-not $groups.ContainsKey($k)) {',
    '    try {',
    '      $d = Get-DistributionGroup -Identity $g -ErrorAction Stop',
    `      $groups[$k] = @{ ok = (@('MailUniversalDistributionGroup', 'MailUniversalSecurityGroup') -contains [string]$d.RecipientTypeDetails); type = [string]$d.RecipientTypeDetails; mine = ([string]$d.CustomAttribute15 -eq '${CREATED_TAG}'); age = ((Get-Date).ToUniversalTime() - ([datetime]$d.WhenCreatedUTC)).TotalHours; name = [string]$d.DisplayName; synced = [bool]$d.IsDirSynced; oid = ([string]$d.ExternalDirectoryObjectId).ToLower() }`,
    '    } catch {',
    '      $groups[$k] = @{ ok = $false; type = \'notfound\'; err = [string]$_.Exception.Message }',
    '    }',
    '  }',
    '  return $groups[$k]',
    '}',
    '$res = @{}',
    '$addBad = @{}',
    'function Set-R([int]$i, [string]$r, [string]$e) { if ($e) { $res[$i] = @{ i = $i; r = $r; e = $e } } else { $res[$i] = @{ i = $i; r = $r } } }',
    '$created = @{}',
    '$createFailed = @{}',
    `$reserved = @{}; foreach ($r in @(${RESERVED_ALIASES.map((x) => `'${x}'`).join(', ')})) { $reserved[$r] = $true }`,
    'function Test-Op($o) {',
    "  if (-not ($o.op -eq 'add' -or $o.op -eq 'remove' -or $o.op -eq 'delete' -or $o.op -eq 'drop')) { return 'bad op' }",
    "  if (-not ([string]$o.g -match $mailRe) -or -not ([string]$o.m -match $mailRe)) { return 'bad address' }",
    '  $gk = ([string]$o.g).ToLower()',
    "  if ($o.op -eq 'drop') {",
    '    $gi = Get-G ([string]$o.g)',
    '    # already gone (e.g. retry after it was deleted): Do-Drop reports already',
    "    if ($gi.type -eq 'notfound') { $groups.Remove($gk); return $null }",
    "    if (-not $gi.ok) { return ('not allowed type: ' + $gi.type) }",
    "    if ($gi.synced) { return 'synced group' }",
    "    if (-not [string]$o.x -or ([string]$o.x).ToLower() -ne $gi.oid) { return 'different group' }",
    '    return $null',
    '  }',
    "  $md = ([string]$o.m).Split('@')[1].ToLower()",
    "  if (-not $domains.ContainsKey($md)) { return 'member not in school' }",
    '  $gk = ([string]$o.g).ToLower()',
    "  if ($createFailed.ContainsKey($gk)) { return 'create failed' }",
    '  # a group created in this job: known to be ours (it may not be readable for a few seconds)',
    "  if ($created.ContainsKey($gk) -and $o.op -ne 'delete') { return $null }",
    "  if ($o.op -eq 'delete') {",
    '    $gi = Get-G ([string]$o.g)',
    "    if ($gi.type -eq 'notfound') { $groups.Remove($gk); return $null }",
    `    if (-not $gi.ok -or -not $gi.mine) { return 'not created by app' }`,
    `    if ($gi.age -gt ${CREATED_DELETE_DAYS * 24}) { return 'too old to delete' }`,
    '    return $null',
    '  }',
    "  if (-not (([string]$o.g -match $pat) -or $allow.ContainsKey($gk))) {",
    `    # recently created by this app: adds for ${CREATED_GRACE_HOURS} hours (retry of first members), removes for ${CREATED_DELETE_DAYS} days (undo)`,
    '    $gi0 = Get-G ([string]$o.g)',
    `    $fresh = $gi0.ok -and $gi0.mine -and (($o.op -eq 'add' -and $gi0.age -le ${CREATED_GRACE_HOURS}) -or ($o.op -eq 'remove' -and $gi0.age -le ${CREATED_DELETE_DAYS * 24}))`,
    "    if (-not $fresh) { return 'group not allowed' }",
    '  }',
    '  $gi = Get-G ([string]$o.g)',
    "  if ($gi.type -eq 'notfound') { $groups.Remove($gk); return ('group not found: ' + $gi.err) }",
    "  if (-not $gi.ok) { return ('not allowed type: ' + $gi.type) }",
    '  return $null',
    '}',
    '# Create: a new mail group in a school domain, owner = the person who ran it, tagged as created by this app',
    'function Do-Create([int]$i, $o) {',
    '  $g = [string]$o.g; $n = ([string]$o.n).Trim(); $k = [string]$o.k',
    '  $createFailed[$g.ToLower()] = $true',
    "  if (-not ($g -match $mailRe) -or -not ([string]$o.m -match $mailRe)) { Set-R $i 'fail' 'bad address'; return }",
    "  $gd = $g.Split('@')[1].ToLower(); $alias = $g.Split('@')[0]",
    "  if (-not $domains.ContainsKey($gd)) { Set-R $i 'fail' 'domain not accepted'; return }",
    "  if (-not $domains.ContainsKey(([string]$o.m).Split('@')[1].ToLower())) { Set-R $i 'fail' 'member not in school'; return }",
    "  if (-not $n -or $n.Length -gt 64 -or $n.IndexOfAny([char[]]'<>;|`\"\\*?') -ge 0 -or $n -match '[\\x00-\\x1f]' -or -not ($alias -match '^[A-Za-z0-9][A-Za-z0-9._-]*$')) { Set-R $i 'fail' 'bad group name'; return }",
    "  if ($reserved.ContainsKey($alias.ToLower())) { Set-R $i 'fail' 'reserved address'; return }",
    "  if (-not ($k -eq 'distribution' -or $k -eq 'security')) { Set-R $i 'fail' 'bad kind'; return }",
    '  $exists = $false; try { Get-Recipient -Identity $g -ErrorAction Stop | Out-Null; $exists = $true } catch { }',
    '  if ($exists) {',
    `    # a retry after the group was really made (result lost): same name, our tag, made within ${CREATED_GRACE_HOURS} hours = done`,
    '    $groups.Remove($g.ToLower()); $ge = Get-G $g',
    `    if ($ge.ok -and $ge.mine -and $ge.age -le ${CREATED_GRACE_HOURS} -and $ge.name -eq $n) { $createFailed.Remove($g.ToLower()); $created[$g.ToLower()] = $true; Set-R $i 'ok' $null; return }`,
    "    Set-R $i 'fail' 'group exists'; return",
    '  }',
    "  if ($dry) { $createFailed.Remove($g.ToLower()); $created[$g.ToLower()] = $true; Set-R $i 'dry' $null; return }",
    '  try {',
    "    $type = 'Distribution'; if ($k -eq 'security') { $type = 'Security' }",
    '    New-DistributionGroup -Name $n -DisplayName $n -Alias $alias -PrimarySmtpAddress $g -Type $type -ManagedBy ([string]$o.m) -MemberJoinRestriction Closed -MemberDepartRestriction Closed -ErrorAction Stop | Out-Null',
    '  } catch {',
    '    $msg = [string]$_.Exception.Message',
    "    if ($msg -match 'already|in use|is being used|proxy address|not unique') { Set-R $i 'fail' ('group exists: ' + $msg) } else { Set-R $i 'fail' $msg }",
    '    return',
    '  }',
    '  # tag (needed to manage/delete later) and description; the new group can take a few seconds to appear',
    '  $tagged = $false',
    '  for ($t = 0; $t -lt 6 -and -not $tagged; $t++) {',
    `    try { Set-DistributionGroup -Identity $g -CustomAttribute15 '${CREATED_TAG}' -BypassSecurityGroupManagerCheck -ErrorAction Stop | Out-Null; $tagged = $true } catch { Start-Sleep -Seconds 10 }`,
    '  }',
    '  if (-not $tagged) {',
    '    # without the tag the app could not manage or undo it: remove it again',
    "    try { Remove-DistributionGroup -Identity $g -BypassSecurityGroupManagerCheck -Confirm:$false -ErrorAction Stop | Out-Null; Set-R $i 'fail' 'tag not set' } catch { Set-R $i 'fail' 'tag not set, group left' }",
    '    return',
    '  }',
    "  if ([string]$o.d) { try { Set-DistributionGroup -Identity $g -Description ([string]$o.d) -BypassSecurityGroupManagerCheck -ErrorAction Stop | Out-Null } catch { try { Set-Group -Identity $g -Notes ([string]$o.d) -BypassSecurityGroupManagerCheck -ErrorAction Stop | Out-Null } catch { } } }",
    '  $createFailed.Remove($g.ToLower())',
    '  $created[$g.ToLower()] = $true',
    '  $groups.Remove($g.ToLower())',
    "  Set-R $i 'ok' $null",
    '}',
    'function Do-Delete([int]$i, $o) {',
    "  try { $left = @(Get-DistributionGroupMember -Identity ([string]$o.g) -ResultSize 1 -ErrorAction Stop) } catch { Set-R $i 'fail' ([string]$_.Exception.Message); return }",
    '  # members just removed can stay listed for a few seconds',
    '  for ($t = 0; $t -lt 3 -and $left.Count -gt 0; $t++) {',
    '    Start-Sleep -Seconds 15',
    "    try { $left = @(Get-DistributionGroupMember -Identity ([string]$o.g) -ResultSize 1 -ErrorAction Stop) } catch { Set-R $i 'fail' ([string]$_.Exception.Message); return }",
    '  }',
    "  if ($left.Count -gt 0) { Set-R $i 'fail' 'group not empty'; return }",
    '  try {',
    '    Remove-DistributionGroup -Identity ([string]$o.g) -BypassSecurityGroupManagerCheck -Confirm:$false -ErrorAction Stop | Out-Null',
    "    Set-R $i 'ok' $null",
    '  } catch {',
    '    $msg = [string]$_.Exception.Message',
    "    if ($msg -match 'couldn.?t be found|could not be found|ManagementObjectNotFound') { Set-R $i 'already' $null } else { Set-R $i 'fail' $msg }",
    '  }',
    '}',
    '# Drop: delete a chosen mail group (checked in Test-Op: exists, mail group type, not synced, same object id)',
    'function Do-Drop([int]$i, $o) {',
    '  try {',
    '    Remove-DistributionGroup -Identity ([string]$o.g) -BypassSecurityGroupManagerCheck -Confirm:$false -ErrorAction Stop | Out-Null',
    "    Set-R $i 'ok' $null",
    '  } catch {',
    '    $msg = [string]$_.Exception.Message',
    "    if ($msg -match 'couldn.?t be found|could not be found|ManagementObjectNotFound') { Set-R $i 'already' $null } else { Set-R $i 'fail' $msg }",
    '  }',
    '}',
    "$busyRe = 'throttl|budget|server busy|try again|temporar|timed? ?out'",
    'function Do-Add([int]$i, $o) {',
    '  for ($t = 0; $t -lt 3; $t++) {',
    '    try {',
    '      Add-DistributionGroupMember -Identity ([string]$o.g) -Member ([string]$o.m) -BypassSecurityGroupManagerCheck -ErrorAction Stop | Out-Null',
    "      Set-R $i 'ok' $null; return 'ok'",
    '    } catch {',
    '      $msg = [string]$_.Exception.Message',
    "      if ($msg -match 'already a member') { Set-R $i 'already' $null; return 'ok' }",
    "      if ($msg -match \"couldn.?t be found|could not be found|couldn.?t find|ManagementObjectNotFound\") { Set-R $i 'fail' $msg; return 'notfound' }",
    "      if ($t -lt 2 -and $msg -match $busyRe) { Start-Sleep -Seconds 20; continue }",
    "      Set-R $i 'fail' $msg; return 'fail'",
    '    }',
    '  }',
    "  return 'fail'",
    '}',
    'function Do-Remove([int]$i, $o) {',
    '  for ($t = 0; $t -lt 3; $t++) {',
    '    try {',
    '      Remove-DistributionGroupMember -Identity ([string]$o.g) -Member ([string]$o.m) -BypassSecurityGroupManagerCheck -Confirm:$false -ErrorAction Stop | Out-Null',
    "      Set-R $i 'ok' $null; return 'ok'",
    '    } catch {',
    '      $msg = [string]$_.Exception.Message',
    "      if ($msg -match \"isn.t a member|is not a member|not a member of\") { Set-R $i 'already' $null; return 'ok' }",
    '      # member not found (address just changed?): wait and retry, never report as already removed',
    "      if ($msg -match \"couldn.?t be found|could not be found|couldn.?t find|ManagementObjectNotFound\") { Set-R $i 'fail' $msg; return 'notfound' }",
    "      if ($t -lt 2 -and $msg -match $busyRe) { Start-Sleep -Seconds 20; continue }",
    "      Set-R $i 'fail' $msg; return 'fail'",
    '    }',
    '  }',
    "  return 'fail'",
    '}',
    '$adds = @()',
    '$removes = @()',
    '$deletes = @()',
    '$drops = @()',
    '# Creates first (members are added to them below)',
    "for ($i = 0; $i -lt $ops.Count; $i++) { if ($ops[$i].op -eq 'create') { Do-Create $i $ops[$i] } }",
    'for ($i = 0; $i -lt $ops.Count; $i++) {',
    '  $o = $ops[$i]',
    "  if ($o.op -eq 'create') { continue }",
    "  if ($dry -and $created.ContainsKey(([string]$o.g).ToLower())) { try { Get-Recipient -Identity ([string]$o.m) -ErrorAction Stop | Out-Null; Set-R $i 'dry' $null } catch { Set-R $i 'fail' ([string]$_.Exception.Message) }; continue }",
    '  $p = Test-Op $o',
    "  if ($p) { Set-R $i 'fail' $p; if ($o.op -eq 'add') { $addBad[([string]$o.m).ToLower()] = $true }; continue }",
    "  if ($dry) { try { Get-Recipient -Identity ([string]$o.m) -ErrorAction Stop | Out-Null; Set-R $i 'dry' $null } catch { Set-R $i 'fail' ([string]$_.Exception.Message) }; continue }",
    "  if ($o.op -eq 'add') { $adds += $i } elseif ($o.op -eq 'delete') { $deletes += $i } elseif ($o.op -eq 'drop') { $drops += $i } else { $removes += $i }",
    '}',
    '# Adds: accounts not found yet (just created or renamed) are retried after a few minutes (max 3 rounds)',
    '$wait = @()',
    "foreach ($i in $adds) { $r = Do-Add $i $ops[$i]; if ($r -eq 'notfound') { $wait += $i } }",
    'for ($round = 0; $round -lt 3 -and $wait.Count -gt 0; $round++) {',
    '  Start-Sleep -Seconds 120',
    '  $again = @()',
    "  foreach ($i in $wait) { $r = Do-Add $i $ops[$i]; if ($r -eq 'notfound') { $again += $i } }",
    '  $wait = $again',
    '}',
    "foreach ($i in $adds) { if ($res[$i].r -eq 'fail') { $addBad[([string]$ops[$i].m).ToLower()] = $true } }",
    '# Removes: skip members whose add failed in this job (never leave a student in no class group)',
    '$wait = @()',
    'foreach ($i in $removes) {',
    '  $o = $ops[$i]',
    "  if ($addBad.ContainsKey(([string]$o.m).ToLower())) { Set-R $i 'skipped' $null; continue }",
    "  $r = Do-Remove $i $o; if ($r -eq 'notfound') { $wait += $i }",
    '}',
    'for ($round = 0; $round -lt 3 -and $wait.Count -gt 0; $round++) {',
    '  Start-Sleep -Seconds 120',
    '  $again = @()',
    "  foreach ($i in $wait) { $r = Do-Remove $i $ops[$i]; if ($r -eq 'notfound') { $again += $i } }",
    '  $wait = $again',
    '}',
    '# Deletes last (undo of a create: members were removed above)',
    'foreach ($i in $deletes) { Do-Delete $i $ops[$i] }',
    '# Drops last (chosen groups to delete; cannot be undone)',
    'foreach ($i in $drops) { Do-Drop $i $ops[$i] }',
    '$list = @()',
    'for ($i = 0; $i -lt $ops.Count; $i++) { if ($res.ContainsKey($i)) { $list += $res[$i] } }',
    "if ($ops.Count -eq 0) { try { Get-AcceptedDomain -ErrorAction Stop | Select-Object -First 1 | Out-Null } catch { Out-Result @{ ok = $false; stage = 'check'; error = [string]$_.Exception.Message }; return } }",
    'Out-Result @{ ok = $true; results = $list }',
    'try { Disconnect-ExchangeOnline -Confirm:$false | Out-Null } catch { }',
    ''
  ].join('\r\n');
}

/** 올라가 있는 runbook 내용의 버전(없으면 0) */
export function runbookVersionOf(content: string): number {
  const m = /RS_RUNBOOK_VERSION=(\d+)/.exec(String(content || ''));
  return m ? Number(m[1]) : 0;
}

// ---------------------------------------------------------------- Azure·Graph 호출

const st = (e: unknown): number | undefined => (e as { status?: number })?.status;

/** 응답 본문(ArrayBuffer 또는 글) → 글(UTF-8) */
export function bufText(buf: ArrayBuffer | string | undefined): string {
  if (buf === undefined || buf === null) return '';
  if (typeof buf === 'string') return buf;
  if (typeof TextDecoder !== 'undefined') return new TextDecoder('utf-8').decode(buf);
  const bytes = new Uint8Array(buf);
  let bin = '';
  for (let i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]);
  try {
    return decodeURIComponent(bin.replace(/[\s\S]/g, (c) => `%${c.charCodeAt(0).toString(16).padStart(2, '0')}`));
  } catch {
    return bin;
  }
}
const defaultSleep = (ms: number): Promise<void> => new Promise((resolve) => setTimeout(resolve, ms));

export interface IRunnerDeps {
  call: RunnerCall;
  sleep?: (ms: number) => Promise<void>;
  now?: () => Date;
}

const arm = <T>(d: IRunnerDeps, method: string, url: string, body?: unknown, headers?: Record<string, string>, raw?: boolean): Promise<T> =>
  d.call<T>(method, url, body, headers, ARM_SCOPES, raw);

export interface ISubscription {
  subscriptionId: string;
  displayName: string;
  state: string;
}

export async function listSubscriptions(d: IRunnerDeps): Promise<ISubscription[]> {
  const r = await arm<{ value?: ISubscription[] }>(d, 'GET', `${ARM}/subscriptions?api-version=${SUB_API}`);
  return (r.value || []).filter((s) => s.state === 'Enabled');
}

/** 학교 테넌트 처음 도메인(xxx.onmicrosoft.com) */
export async function initialDomain(d: IRunnerDeps): Promise<string> {
  const r = await d.call<{ value?: { verifiedDomains?: { name: string; isInitial?: boolean }[] }[] }>('GET', '/organization?$select=verifiedDomains');
  const doms = ((r.value && r.value[0] && r.value[0].verifiedDomains) || []).filter((x) => x.isInitial);
  return doms.length ? doms[0].name : '';
}

export interface ISetupStep {
  key: string;
  label: string;
}

export const SETUP_STEPS: ISetupStep[] = [
  { key: 'consent', label: '권한 동의 받기(Azure·Microsoft 365)' },
  { key: 'provider', label: 'Azure 구독에 자동 실행 서비스 켜기' },
  { key: 'rg', label: '리소스 그룹 만들기' },
  { key: 'account', label: '실행기 계정 만들기' },
  { key: 'module', label: 'Exchange 연결 도구 넣기(5~15분)' },
  { key: 'variable', label: '바꿀 수 있는 그룹(반 그룹 주소 모양·허용 그룹) 저장' },
  { key: 'runbook', label: '실행 프로그램 올리기' },
  { key: 'exoPerm', label: '실행기에 메일 그룹 변경 권한 주기' },
  { key: 'exoRole', label: '실행기에 Exchange 관리자 역할 주기' },
  { key: 'save', label: '설정 저장' }
];

/** 반 그룹 주소 모양 검사(정규식) */
export function patternProblem(p: string | undefined): string | undefined {
  const v = String(p || '').trim();
  if (!v) return '바꿀 수 있는 반 그룹 주소 모양을 적어 주세요.';
  if (v.length > 200) return '주소 모양이 너무 깁니다.';
  if (!/^\^/.test(v) || v.indexOf('@') < 0) return "주소 모양은 '^'로 시작하고 '@'를 넣어 주세요(예: ^[0-9]{3,4}@).";
  try {
    // eslint-disable-next-line no-new
    new RegExp(v);
  } catch {
    return '주소 모양(정규식)이 올바르지 않습니다.';
  }
  if (/^\^\.[*+]|^\^\[\^?\]|\.\*@/.test(v)) return '모든 그룹이 맞는 모양은 쓸 수 없습니다.';
  return undefined;
}

/** 허용 그룹 주소 목록 다듬기(소문자·주소 모양·중복 없음·최대 개수) */
export function cleanAllow(list: (string | null | undefined)[] | undefined): string[] {
  const seen: { [k: string]: boolean } = {};
  const out: string[] = [];
  (list || []).forEach((x) => {
    const v = lower(x);
    if (!v || !EMAIL.test(v) || seen[v] || out.length >= ALLOW_MAX) return;
    seen[v] = true;
    out.push(v);
  });
  return out.sort();
}

/** 실행기로 바꿀 수 있는 그룹 주소인지(앱 쪽 미리 거르기, 실행기도 같은 검사): 반 그룹 모양 또는 허용 목록(v4 실행기부터) */
export function groupAllowed(cfg: Pick<IRunnerConfig, 'groupPattern' | 'allowGroups' | 'runbookVersion'> | undefined, mail: string): boolean {
  const m = lower(mail);
  if (cfg && (cfg.runbookVersion || 0) >= ALLOW_RUNBOOK && (cfg.allowGroups || []).indexOf(m) >= 0) return true;
  const p = (cfg && cfg.groupPattern) || DEFAULT_GROUP_PATTERN;
  try {
    return new RegExp(p, 'i').test(m);
  } catch {
    return false;
  }
}

/** 관리자가 고른 허용 그룹인지(반 그룹 모양은 보지 않음, v4 실행기부터) */
export function allowListed(cfg: Pick<IRunnerConfig, 'allowGroups' | 'runbookVersion'> | undefined, mail: string): boolean {
  return !!cfg && (cfg.runbookVersion || 0) >= ALLOW_RUNBOOK && (cfg.allowGroups || []).indexOf(lower(mail)) >= 0;
}

/** 실행기에 저장된 허용 그룹(Automation 변수). 없으면 [] — 설정 파일 값이 아니라 이것을 기준으로 다시 설정한다 */
export async function readAllowVariable(d: IRunnerDeps, c: IRunnerConfig): Promise<string[]> {
  try {
    const r = await arm<{ properties?: { value?: string } }>(d, 'GET', `${armBase(c)}/variables/${ALLOW_VARIABLE}?api-version=${AUTOMATION_API}`);
    const raw = r && r.properties && r.properties.value;
    let v = '';
    try {
      v = String(JSON.parse(String(raw || '""')) || '');
    } catch {
      v = '';
    }
    return cleanAllow(v.split(';'));
  } catch {
    return [];
  }
}

/** 반 그룹 모양에 맞는 주소인지(허용 목록 제외) */
export function patternMatches(cfg: Pick<IRunnerConfig, 'groupPattern'> | undefined, mail: string): boolean {
  return groupAllowed(cfg ? { groupPattern: cfg.groupPattern } : undefined, mail);
}

/** Automation 변수에 허용 그룹 주소 목록 저장(';'로 이음, 비면 빈 값) */
export async function ensureAllowVariable(d: IRunnerDeps, c: IRunnerConfig): Promise<void> {
  const v = cleanAllow(c.allowGroups).join(';');
  await arm(d, 'PUT', `${armBase(c)}/variables/${ALLOW_VARIABLE}?api-version=${AUTOMATION_API}`, {
    name: ALLOW_VARIABLE,
    properties: { value: JSON.stringify(v), isEncrypted: false, description: '대진고 편의 기능: 반 그룹 모양이 아니어도 메일 그룹 자동 실행기가 바꿔도 되는 그룹 주소(;로 구분)' }
  });
}

/** Automation 변수에 그룹 주소 모양 저장 */
export async function ensurePatternVariable(d: IRunnerDeps, c: IRunnerConfig): Promise<void> {
  const v = (c.groupPattern || DEFAULT_GROUP_PATTERN).trim();
  await arm(d, 'PUT', `${armBase(c)}/variables/${PATTERN_VARIABLE}?api-version=${AUTOMATION_API}`, {
    name: PATTERN_VARIABLE,
    properties: { value: JSON.stringify(v), isEncrypted: false, description: '대진고 편의 기능: 메일 그룹 자동 실행기가 바꿀 수 있는 그룹 주소 모양' }
  });
}

export async function ensureProvider(d: IRunnerDeps, sub: string): Promise<void> {
  const sleep = d.sleep || defaultSleep;
  const url = `${ARM}/subscriptions/${encodeURIComponent(sub)}/providers/Microsoft.Automation`;
  const cur = await arm<{ registrationState?: string }>(d, 'GET', `${url}?api-version=${RG_API}`);
  if (cur.registrationState === 'Registered') return;
  if (cur.registrationState !== 'Registering') await arm(d, 'POST', `${url}/register?api-version=${RG_API}`);
  for (let i = 0; i < 60; i++) {
    await sleep(5000);
    const r = await arm<{ registrationState?: string }>(d, 'GET', `${url}?api-version=${RG_API}`);
    if (r.registrationState === 'Registered') return;
  }
  throw new Error('Azure 구독에 Automation 서비스 등록이 5분 안에 끝나지 않았습니다. 잠시 뒤 다시 눌러 주세요.');
}

export async function ensureResourceGroup(d: IRunnerDeps, c: IRunnerConfig): Promise<void> {
  const url = `${ARM}/subscriptions/${encodeURIComponent(c.subscriptionId)}/resourcegroups/${encodeURIComponent(c.resourceGroup)}?api-version=${RG_API}`;
  try {
    await arm(d, 'GET', url);
    return;
  } catch (e) {
    if (st(e) !== 404) throw e;
  }
  await arm(d, 'PUT', url, { location: c.location, tags: { purpose: RUNNER_TAG } });
}

interface IAccountRes {
  tags?: { [k: string]: string };
  identity?: { type?: string; principalId?: string };
  properties?: { state?: string };
}

/** Automation 계정(시스템 관리 ID 켬). 관리 ID 개체 id를 돌려준다 */
export async function ensureAccount(d: IRunnerDeps, c: IRunnerConfig): Promise<string> {
  const sleep = d.sleep || defaultSleep;
  const url = `${armBase(c)}?api-version=${AUTOMATION_API}`;
  let cur: IAccountRes | undefined;
  try {
    cur = await arm<IAccountRes>(d, 'GET', url);
  } catch (e) {
    if (st(e) !== 404) throw e;
  }
  if (cur && !(cur.tags && cur.tags.purpose === RUNNER_TAG))
    throw new Error(`같은 이름(${c.account})의 Automation 계정이 이미 있지만 이 앱이 만든 것이 아닙니다. 다른 이름을 적어 주세요.`);
  if (!cur || !cur.identity || !cur.identity.principalId || !/SystemAssigned/.test(cur.identity.type || '')) {
    const body = cur
      ? { identity: { type: cur.identity && /UserAssigned/.test(cur.identity.type || '') ? 'SystemAssigned, UserAssigned' : 'SystemAssigned' } }
      : { location: c.location, identity: { type: 'SystemAssigned' }, properties: { sku: { name: 'Basic' }, publicNetworkAccess: true }, tags: { purpose: RUNNER_TAG } };
    cur = await arm<IAccountRes>(d, cur ? 'PATCH' : 'PUT', url, body);
  }
  for (let i = 0; i < 24 && !(cur && cur.identity && cur.identity.principalId); i++) {
    await sleep(5000);
    cur = await arm<IAccountRes>(d, 'GET', url);
  }
  const pid = cur && cur.identity && cur.identity.principalId;
  if (!pid) throw new Error('Automation 계정의 관리 ID를 만들지 못했습니다. 잠시 뒤 다시 눌러 주세요.');
  return pid;
}

interface IModuleRes {
  properties?: { provisioningState?: string; version?: string; error?: { message?: string } };
}

/** Exchange 모듈 상태: ready | importing | failed | none */
export async function moduleState(d: IRunnerDeps, c: IRunnerConfig): Promise<{ state: 'ready' | 'importing' | 'failed' | 'none'; version?: string; error?: string }> {
  try {
    const m = await arm<IModuleRes>(d, 'GET', `${armBase(c)}/modules/${EXO_MODULE}?api-version=${AUTOMATION_API}`);
    const p = (m && m.properties) || {};
    const s = String(p.provisioningState || '');
    if (s === 'Succeeded') return { state: 'ready', version: p.version };
    if (s === 'Failed' || s === 'Cancelled') return { state: 'failed', version: p.version, error: p.error && p.error.message };
    return { state: 'importing', version: p.version };
  } catch (e) {
    if (st(e) === 404) return { state: 'none' };
    throw e;
  }
}

/** Exchange 모듈 넣기(정해 둔 버전). 다 들어갈 때까지 기다린다(최대 20분) */
export async function ensureModule(d: IRunnerDeps, c: IRunnerConfig, onWait?: (text: string) => void): Promise<void> {
  const sleep = d.sleep || defaultSleep;
  let cur = await moduleState(d, c);
  if (cur.state === 'ready' && cur.version === EXO_MODULE_VERSION) return;
  if (cur.state !== 'importing' || (cur.version && cur.version !== EXO_MODULE_VERSION)) {
    await arm(d, 'PUT', `${armBase(c)}/modules/${EXO_MODULE}?api-version=${AUTOMATION_API}`, {
      properties: { contentLink: { uri: `https://www.powershellgallery.com/api/v2/package/${EXO_MODULE}/${EXO_MODULE_VERSION}` } }
    });
  }
  const start = Date.now();
  for (let i = 0; i < 240; i++) {
    await sleep(5000);
    cur = await moduleState(d, c);
    if (cur.state === 'ready' && cur.version === EXO_MODULE_VERSION) return;
    if (cur.state === 'failed') throw new Error(`Exchange 모듈을 넣지 못했습니다: ${cur.error || '까닭 모름'}. 다시 눌러 주세요.`);
    if (onWait) onWait(`Exchange 모듈을 넣는 중… ${Math.round((Date.now() - start) / 60000)}분 지남(보통 5~15분, 이 화면을 닫아도 Azure에서 계속됩니다)`);
  }
  throw new Error('Exchange 모듈이 20분 안에 다 들어가지 않았습니다. 잠시 뒤 다시 눌러 주세요(들어가는 중이면 이어서 기다립니다).');
}

/** 올라가 있는 runbook 버전(없으면 0) */
export async function publishedRunbookVersion(d: IRunnerDeps, c: IRunnerConfig): Promise<number> {
  try {
    const buf = await arm<ArrayBuffer | string>(d, 'GET', `${armBase(c)}/runbooks/${RUNBOOK_NAME}/content?api-version=${AUTOMATION_API}`, undefined, undefined, true);
    return runbookVersionOf(bufText(buf));
  } catch (e) {
    if (st(e) === 404) return 0;
    throw e;
  }
}

/** runbook 만들기·내용 올리기·게시 */
export async function ensureRunbook(d: IRunnerDeps, c: IRunnerConfig): Promise<void> {
  const sleep = d.sleep || defaultSleep;
  if ((await publishedRunbookVersion(d, c)) === RUNBOOK_VERSION) return;
  const rb = `${armBase(c)}/runbooks/${RUNBOOK_NAME}`;
  await arm(d, 'PUT', `${rb}?api-version=${AUTOMATION_API}`, {
    location: c.location,
    properties: { runbookType: 'PowerShell', logVerbose: false, logProgress: false, draft: {}, description: `report-sorter mail group members v${RUNBOOK_VERSION}` }
  });
  const body = typeof Blob !== 'undefined' ? new Blob([runbookScript()], { type: 'text/powershell' }) : runbookScript();
  await arm(d, 'PUT', `${rb}/draft/content?api-version=${AUTOMATION_API}`, body, { 'Content-Type': 'text/powershell' });
  // 초안 저장이 끝나야 게시된다: 몇 번 다시 해 본다
  let lastErr: unknown;
  for (let i = 0; i < 6; i++) {
    await sleep(i ? 5000 : 2000);
    try {
      await arm(d, 'POST', `${rb}/publish?api-version=${AUTOMATION_API}`);
    } catch (e) {
      lastErr = e;
      continue;
    }
    for (let j = 0; j < 12; j++) {
      await sleep(5000);
      if ((await publishedRunbookVersion(d, c)) === RUNBOOK_VERSION) return;
    }
  }
  throw lastErr || new Error('실행기(runbook)를 게시하지 못했습니다. 잠시 뒤 다시 눌러 주세요.');
}

interface ISp {
  id: string;
  appId?: string;
  displayName?: string;
}

/** 방금 만든 관리 ID가 디렉터리에 퍼지기 전 400/404면 기다렸다 다시(최대 1분) */
async function postRetry(d: IRunnerDeps, path: string, body: unknown): Promise<void> {
  const sleep = d.sleep || defaultSleep;
  for (let i = 0; ; i++) {
    try {
      await d.call('POST', path, body, undefined, RUNNER_SETUP_SCOPES);
      return;
    } catch (e) {
      const s = st(e);
      if (i >= 11 || (s !== 400 && s !== 404) || /already exists|conflict/i.test(String((e as Error).message || ''))) throw e;
      await sleep(5000);
    }
  }
}

/** 관리 ID에 Exchange.ManageAsApp(앱 전용으로 Exchange 쓰기) 주기 */
export async function ensureExoPermission(d: IRunnerDeps, principalId: string): Promise<'added' | 'had'> {
  const sleep = d.sleep || defaultSleep;
  const exo = await d.call<{ value?: ISp[] }>('GET', `/servicePrincipals?$filter=appId eq '${EXO_APP_ID}'&$select=id,appId`, undefined, undefined, RUNNER_SETUP_SCOPES);
  const exoSp = exo.value && exo.value[0];
  if (!exoSp) throw new Error('학교 테넌트에서 Office 365 Exchange Online 앱을 찾지 못했습니다(Exchange 라이선스 확인).');
  // 방금 만든 관리 ID는 디렉터리에 퍼지는 데 잠깐 걸린다
  let has: { value?: { appRoleId: string; resourceId: string }[] } | undefined;
  for (let i = 0; i < 12; i++) {
    try {
      has = await d.call('GET', `/servicePrincipals/${principalId}/appRoleAssignments`, undefined, undefined, RUNNER_SETUP_SCOPES);
      break;
    } catch (e) {
      if (st(e) !== 404 || i === 11) throw e;
      await sleep(5000);
    }
  }
  if (((has && has.value) || []).some((a) => a.appRoleId === MANAGE_AS_APP_ROLE && a.resourceId === exoSp.id)) return 'had';
  await postRetry(d, `/servicePrincipals/${principalId}/appRoleAssignments`, { principalId, resourceId: exoSp.id, appRoleId: MANAGE_AS_APP_ROLE });
  return 'added';
}

/** 관리 ID에 Exchange 관리자 역할 주기 */
export async function ensureExoRole(d: IRunnerDeps, principalId: string): Promise<'added' | 'had'> {
  const r = await d.call<{ value?: { roleDefinitionId: string; directoryScopeId?: string }[] }>(
    'GET',
    `/roleManagement/directory/roleAssignments?$filter=principalId eq '${principalId}'`,
    undefined,
    undefined,
    RUNNER_SETUP_SCOPES
  );
  if ((r.value || []).some((a) => a.roleDefinitionId === EXCHANGE_ADMIN_ROLE && (a.directoryScopeId || '/') === '/')) return 'had';
  try {
    await postRetry(d, '/roleManagement/directory/roleAssignments', { principalId, roleDefinitionId: EXCHANGE_ADMIN_ROLE, directoryScopeId: '/' });
  } catch (e) {
    // 거의 동시에 다른 관리자가 준 경우
    if (st(e) === 409 || /already exists|conflict/i.test(String((e as Error).message || ''))) return 'had';
    throw e;
  }
  return 'added';
}

export interface IOperator {
  /** 역할 할당 id(전체 경로) */
  assignmentId: string;
  principalId: string;
  roleName: 'operator' | 'owner' | 'contributor' | 'other';
  principalType?: string;
  /** 이 범위에 직접 준 것인지(위에서 물려받은 것은 앱이 빼지 않음) */
  direct: boolean;
}

const ROLE_NAMES: { [id: string]: IOperator['roleName'] } = {
  [AUTOMATION_OPERATOR_ROLE]: 'operator',
  '8e3af657-a8ff-443c-a75c-2fe8c4bcb635': 'owner',
  'b24988ac-6180-42a0-ab88-20f7382dd24c': 'contributor'
};

/** 실행기에 권한이 있는 분(Azure 역할 할당) */
export async function listOperators(d: IRunnerDeps, c: IRunnerConfig): Promise<IOperator[]> {
  const scope = armBase(c).slice(ARM.length);
  const r = await arm<{ value?: { id: string; properties: { principalId: string; roleDefinitionId: string; scope: string; principalType?: string } }[] }>(
    d,
    'GET',
    `${armBase(c)}/providers/Microsoft.Authorization/roleAssignments?api-version=${AUTH_API}&$filter=atScope()`
  );
  return (r.value || []).map((a) => {
    const rid = String(a.properties.roleDefinitionId || '').split('/').pop() || '';
    return {
      assignmentId: a.id,
      principalId: a.properties.principalId,
      roleName: ROLE_NAMES[rid] || 'other',
      principalType: a.properties.principalType,
      direct: lower(a.properties.scope) === lower(scope)
    };
  });
}

/**
 * 실행 권한 맞추기: 사람(개체 id) 목록에 Automation Operator를 주고, 이 실행기에 직접 준 Operator 가운데 목록에 없는 분은 뺀다.
 * 소유자·기여자 역할이나 위에서 물려받은 역할은 건드리지 않는다.
 */
export async function syncOperators(
  d: IRunnerDeps,
  c: IRunnerConfig,
  want: string[],
  rand?: () => number,
  /** false면 빼기는 하지 않음(명단 일부를 확인하지 못했을 때) */
  allowRemove: boolean = true
): Promise<{ added: string[]; removed: string[]; failed: string[] }> {
  const cur = await listOperators(d, c);
  const ops = cur.filter((x) => x.roleName === 'operator');
  const wantSet: { [id: string]: boolean } = {};
  want.forEach((w) => (wantSet[w] = true));
  const added: string[] = [];
  const removed: string[] = [];
  const failed: string[] = [];
  for (const pid of want) {
    if (ops.some((x) => x.principalId === pid)) continue;
    const name = newJobId(rand);
    try {
      await arm(d, 'PUT', `${armBase(c)}/providers/Microsoft.Authorization/roleAssignments/${name}?api-version=${AUTH_API}`, {
        properties: {
          roleDefinitionId: `/subscriptions/${c.subscriptionId}/providers/Microsoft.Authorization/roleDefinitions/${AUTOMATION_OPERATOR_ROLE}`,
          principalId: pid,
          principalType: 'User'
        }
      });
      added.push(pid);
    } catch (e) {
      if (st(e) === 409) continue;
      failed.push(pid);
    }
  }
  for (const x of ops) {
    // 앱이 사람에게 준 역할만 뺀다(그룹·서비스 주체에 직접 준 것은 그대로)
    if (!allowRemove || wantSet[x.principalId] || !x.direct || (x.principalType && x.principalType !== 'User')) continue;
    try {
      await arm(d, 'DELETE', `${ARM}${x.assignmentId}?api-version=${AUTH_API}`);
      removed.push(x.principalId);
    } catch {
      failed.push(x.principalId);
    }
  }
  return { added, removed, failed };
}

// ---------------------------------------------------------------- 작업 실행

/** 작업 하나 만들기 */
export async function startJob(d: IRunnerDeps, c: IRunnerConfig, ops: IMailOp[], dry: boolean, jobId: string): Promise<void> {
  try {
    await arm(d, 'PUT', `${armBase(c)}/jobs/${jobId}?api-version=${AUTOMATION_API}`, {
      properties: {
        runbook: { name: RUNBOOK_NAME },
        parameters: { OpsB64: encodeOps(ops), Organization: c.organization, DryRun: dry ? '1' : '0' }
      }
    });
  } catch (e) {
    // 응답이 끊겨 같은 이름으로 다시 보낸 경우: 이미 만들어진 작업(이름은 앱이 만든 GUID라 다른 작업과 겹치지 않음)
    if (st(e) === 409 && !/MissingSubscriptionRegistration|NotRegistered/i.test(String((e as Error).message || ''))) return;
    throw e;
  }
}

export interface IJobRead {
  status: string;
  /** 끝났고 결과(또는 결과 없음 확정)가 있음 */
  finished?: 'done' | 'failed';
  out?: IRunnerJobOut;
  exception?: string;
}

/**
 * 작업 상태와(끝났으면) 결과. 끝났는데 결과 줄을 못 읽으면 몇 번 다시 읽고,
 * 그래도 없으면: 정상 끝(Completed)은 '아직'으로 두고(다음에 다시 읽음), 실패로 끝난 작업은 '결과 모름'으로 확정.
 */
export async function readJob(d: IRunnerDeps, c: IRunnerConfig, jobId: string): Promise<IJobRead> {
  const sleep = d.sleep || defaultSleep;
  const j = await arm<{ properties?: { status?: string; exception?: string; endTime?: string } }>(d, 'GET', `${armBase(c)}/jobs/${jobId}?api-version=${AUTOMATION_API}`);
  const status = String((j.properties && j.properties.status) || '');
  const finished = jobFinished(status);
  if (!finished) return { status };
  const exception = j.properties && j.properties.exception ? String(j.properties.exception) : undefined;
  let out: IRunnerJobOut | undefined;
  for (let t = 0; t < 3 && !out; t++) {
    if (t) await sleep(3000);
    try {
      const buf = await arm<ArrayBuffer | string>(d, 'GET', `${armBase(c)}/jobs/${jobId}/output?api-version=${AUTOMATION_API}`, undefined, undefined, true);
      out = parseJobOutput(bufText(buf));
    } catch {
      out = undefined;
    }
  }
  if (out) return { status, finished: finished === 'done' ? 'done' : 'failed', out, exception };
  // 정상 끝인데 결과 줄이 없음: 출력이 늦게 붙는 수가 있어 5분까지는 '아직', 그 뒤엔 '결과 모름'으로 확정
  const ended = j.properties && j.properties.endTime ? Date.parse(j.properties.endTime) : NaN;
  const nowMs = d.now ? d.now().getTime() : Date.now();
  if (finished === 'done' && !(ended && nowMs - ended > 5 * 60 * 1000)) return { status };
  return {
    status,
    finished: 'failed',
    exception,
    out: { ok: false, stage: 'job', error: `작업이 '${status}' 상태로 끝나 결과를 알 수 없습니다${exception ? `(${exception.slice(0, 200)})` : ''}. '실패한 것만 다시'는 안전합니다(이미 된 건은 '이미 되어 있음'으로 나옴).` }
  };
}

/** 작업 하나가 끝날 때까지 기다린다(마감 시각까지). 같은 권한·없음 오류가 3번 이어지면 멈춘다 */
export async function waitJob(
  d: IRunnerDeps,
  c: IRunnerConfig,
  jobId: string,
  opts: { deadline: number; every?: number; onTick?: (status: string, elapsedMs: number) => void }
): Promise<IRunnerJobOut | undefined> {
  const sleep = d.sleep || defaultSleep;
  const now = (): number => (d.now ? d.now().getTime() : Date.now());
  const start = now();
  let hard = 0;
  let status = 'New';
  for (;;) {
    try {
      const r = await readJob(d, c, jobId);
      hard = 0;
      status = r.status;
      if (r.finished) return r.out;
    } catch (e) {
      const s = st(e);
      if (s === 401 || s === 403 || s === 404) {
        hard++;
        if (hard >= 3) throw new Error(armError(e));
      }
      // 잠깐의 오류는 다음 번에 다시 읽는다(작업은 Azure에서 계속 돈다)
    }
    if (opts.onTick) opts.onTick(status, now() - start);
    if (now() >= opts.deadline) return undefined;
    await sleep(opts.every || 5000);
  }
}

/** 여러 작업을 기다린다(시험·옛 호출용). 끝나지 않은 작업은 undefined */
export async function waitJobs(
  d: IRunnerDeps,
  c: IRunnerConfig,
  jobs: string[],
  opts: { waitMs?: number; every?: number; onTick?: (status: string[], elapsedMs: number) => void } = {}
): Promise<{ outs: (IRunnerJobOut | undefined)[]; pending: boolean }> {
  const now = (): number => (d.now ? d.now().getTime() : Date.now());
  const deadline = now() + (opts.waitMs === undefined ? RUNNER_WAIT_MS : opts.waitMs);
  const outs: (IRunnerJobOut | undefined)[] = [];
  for (let i = 0; i < jobs.length; i++) {
    outs.push(
      await waitJob(d, c, jobs[i], {
        deadline,
        every: opts.every,
        onTick: (stt, ms) => opts.onTick && opts.onTick(jobs.map((_, k) => (k < i ? 'Completed' : k === i ? stt : 'New')), ms)
      })
    );
    if (!outs[i]) {
      while (outs.length < jobs.length) outs.push(undefined);
      return { outs, pending: true };
    }
  }
  return { outs, pending: false };
}

/** 결과가 다 모였을 때 기록 상태 */
export function finalStatus(rec: Pick<IMailRunRec, 'ops' | 'results'>, outs: (IRunnerJobOut | undefined)[]): RunStatus {
  if (outs.some((o) => !o)) return 'running';
  const s = summarize(rec);
  return s.fail || s.skipped || outs.some((o) => o && !o.ok) ? 'failed' : 'done';
}
