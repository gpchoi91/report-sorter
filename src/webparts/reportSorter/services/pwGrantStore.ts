import { Graph } from './graph';
import { IStoreLocation, readJson, updateJson, writeJson } from './store';
import { isTestEnv } from './env';
import { CENTER_FOLDER } from './centerFolder';
import { AUDIT_FOLDER, IAuditEntry, auditFileKey } from './audit';
import { AUTOMATION_API, IRunnerConfig, IRunnerDeps, armBase, bufText, newJobId } from './exoRunner';
import { TASK_FILE, arm, armErrorText, listJobSchedules, waitTaskJob } from './graphRunner';
import { fileTamper, loadRunnerConfig, runnerDeps } from './exoRunnerStore';
import {
  IMyGrant,
  IPwGrant,
  IPwGrantFile,
  IPwNotice,
  PW_GRANT_FILE,
  PW_NOTICE_FILE,
  auditOfGrant,
  cleanGrantFile,
  isLive,
  isoDay,
  isoTime,
  keepStudents,
  monthsOf,
  myGrants,
  noticeOf,
  nowSec,
  putGrant,
  pwGrantOpen,
  rosterMoved
} from './pwGrant';
import { PW_RUNBOOK_NAME, PW_RUNBOOK_VERSION, PW_RUN_TASK, pwGrantRunbookScript } from './pwGrantRunbook';
import { isStudentUpn } from './noStudentGroups';

/**
 * 학생 비밀번호 변경 권한: 파일 읽고 쓰기와 실행기(Azure Automation) 예약·실행.
 * 테스트 주소에서는 Azure를 한 번도 부르지 않는다(testGuard는 Graph 밖 주소를 거르지 않으므로 여기서 막는다): 파일만 (테스트) 폴더에 쓴다.
 */

/** 이 시간보다 가까운 시각에는 Azure가 예약을 받지 않는다(5분). 넉넉히 6분 */
const MIN_AHEAD = 360;
export const PW_SCHED = 'rs-pw-';
/** 날마다 한 번 훑는 예약(끝 예약이 실패했어도 하루 안에 거둠) */
export const PW_DAILY = `${PW_SCHED}daily`;
export const PW_WAIT_MS = 4 * 60 * 1000;

export interface IPwCtx {
  graph: Graph;
  loc: IStoreLocation;
  /** 관리자 메일(권한 파일을 믿는 기준) */
  admins: string[];
  /** 시험용 */
  deps?: IRunnerDeps;
  config?: IRunnerConfig;
  onStep?: (text: string) => void;
  /** 관리자가 아닌 분이 고친 목록을 관리자가 살펴보고 이어서 쓰기로 함 */
  checked?: boolean;
  /** 살펴본 목록(JSON.stringify(grants)). 저장할 때 목록이 이것과 다르면 다시 살펴보게 한다 */
  seen?: string;
  /** 지금 학생 명단의 학년도(모르면 undefined) */
  rosterYear?: number;
}
export interface IPwResult {
  ok: boolean;
  text: string;
  /** 목록 파일에 저장됨(다시 누르면 같은 권한이 하나 더 생기지 않게 화면이 창을 닫음) */
  saved?: boolean;
  /** 바로 주는 권한인데 실행기가 아직 끝나지 않아 권한이 갔는지 모름(선생님께 알리지 않게) */
  unsure?: boolean;
  /** 권한을 받은 선생님 메일(실행기가 확인한 것) */
  given?: string[];
}
type Student = { grade: number; cls: number; email?: string };

const st = (e: unknown): number | undefined => (e as { status?: number })?.status;
const closed = (): void => {
  if (!pwGrantOpen()) throw new Error('학생 비밀번호 변경 권한은 아직 열리지 않은 기능입니다.');
};

export async function loadGrantFile(graph: Graph, loc: IStoreLocation): Promise<IPwGrantFile> {
  return cleanGrantFile(await readJson<unknown>(graph, loc, PW_GRANT_FILE));
}

/** 권한 파일을 관리자가 아닌 분이 마지막으로 고쳤으면 까닭(실행기는 그 파일을 믿지 않는다) */
export const grantTamper = (c: Pick<IPwCtx, 'graph' | 'loc' | 'admins'>): Promise<string | undefined> => fileTamper(c.graph, c.loc, PW_GRANT_FILE, c.admins, '학생 비밀번호 변경 권한');

/**
 * 관리자가 저장하면 그 목록 전체를 실행기가 믿게 된다. 그러니 관리자가 아닌 분이 고친 목록은 살펴보기 전에는 저장하지 않는다
 * (남이 몰래 넣은 권한이 관리자의 다음 저장에 묻어 살아나지 않게)
 */
export const TAMPERED = '권한 목록 파일을 관리자가 아닌 분이 마지막으로 고쳤습니다. 아래 목록에 모르는 권한이 없는지 살펴본 뒤 이어서 해 주세요.';
async function guard(x: IPwCtx): Promise<void> {
  if (!x.checked && (await grantTamper(x))) throw new Error(TAMPERED);
}
export const SEEN_CHANGED = '살펴보시는 동안 권한 목록이 또 바뀌어 저장하지 않았습니다. 목록으로 돌아가 다시 살펴본 뒤 이어서 해 주세요.';
/** 살펴본 그 목록일 때만 관리자 이름으로 저장한다(그사이 끼워 넣은 권한이 묻어 살아나지 않게) */
const sameSeen = (x: IPwCtx, f: IPwGrantFile): void => {
  if (x.checked && x.seen !== undefined && JSON.stringify(f.grants) !== x.seen) throw new Error(SEEN_CHANGED);
};

/** 지금 내가 쓸 수 있는 권한. 학생 계정이면 늘 없음. 읽지 못하면 던진다(탭을 정할 때는 없음으로 봄) */
export async function loadMyGrants(graph: Graph, loc: IStoreLocation, me: { mail?: string; userPrincipalName?: string }, now: number = nowSec()): Promise<IMyGrant[]> {
  if (!pwGrantOpen() || isStudentUpn(me.userPrincipalName) || isStudentUpn(me.mail)) return [];
  return myGrants(await readJson<IPwNotice>(graph, loc, PW_NOTICE_FILE), [me.mail, me.userPrincipalName], now);
}

// ---------------------------------------------------------------- Azure 예약

const iso = (sec: number): string => `${isoDay(sec)}T${isoTime(sec)}:${String(sec % 60).padStart(2, '0')}+09:00`;
export const startSched = (g: IPwGrant): string => `${PW_SCHED}${g.id}-start-${g.from}`;
export const endSched = (g: IPwGrant): string => `${PW_SCHED}${g.id}-end-${g.until}`;

/** 있어야 하는 예약(이름 → 시각). 지난 시각은 넣지 않는다 */
export function wantedSchedules(grants: IPwGrant[], now: number): { [name: string]: number } {
  const out: { [name: string]: number } = {};
  grants
    .filter((g) => isLive(g, now))
    .forEach((g) => {
      if (g.from > now) out[startSched(g)] = g.from;
      out[endSched(g)] = g.until;
    });
  return out;
}

const url = (c: IRunnerConfig, rest: string): string => `${armBase(c)}/${rest}?api-version=${AUTOMATION_API}`;

async function listSchedules(d: IRunnerDeps, c: IRunnerConfig): Promise<string[]> {
  const out: string[] = [];
  let next: string | undefined = url(c, 'schedules');
  for (let i = 0; next && i < 30; i++) {
    const r: { value?: { name?: string }[]; nextLink?: string } = await arm(d, 'GET', next);
    (r.value || []).forEach((x) => x.name && x.name.indexOf(PW_SCHED) === 0 && out.push(x.name));
    next = r.nextLink;
  }
  return out;
}

async function putSchedule(d: IRunnerDeps, c: IRunnerConfig, name: string, at: number, daily?: boolean): Promise<void> {
  const body = (timeZone: string): unknown => ({
    name,
    properties: { description: 'report-sorter student password rights', startTime: iso(at), ...(daily ? { interval: 1, frequency: 'Day' } : { frequency: 'OneTime' }), timeZone }
  });
  try {
    await arm(d, 'PUT', url(c, `schedules/${name}`), body('Asia/Seoul'));
  } catch (e) {
    if (st(e) !== 400) throw e;
    await arm(d, 'PUT', url(c, `schedules/${name}`), body('Korea Standard Time'));
  }
}

/** 있어야 하는 예약을 만들고 실행 프로그램에 잇는다. 하나라도 못 만들면 던진다(끝 예약 없이 권한을 주지 않게) */
export async function addSchedules(d: IRunnerDeps, c: IRunnerConfig, want: { [name: string]: number }, now: number, daily?: string): Promise<void> {
  const have = await listSchedules(d, c);
  const links = await listJobSchedules(d, c);
  const linked = (n: string): boolean =>
    links.some((l) => !!l.properties && !!l.properties.schedule && l.properties.schedule.name === n && !!l.properties.runbook && l.properties.runbook.name === PW_RUNBOOK_NAME);
  for (const name of Object.keys(want)) {
    if (have.indexOf(name) < 0) {
      // 곧 지나갈 시각은 예약할 수 없다: 지금 돌리는 작업과 날마다 훑기가 대신한다
      if (want[name] < now + MIN_AHEAD) continue;
      await putSchedule(d, c, name, want[name], name === daily);
    }
    if (!linked(name))
      await arm(d, 'PUT', url(c, `jobSchedules/${newJobId()}`), {
        properties: { schedule: { name }, runbook: { name: PW_RUNBOOK_NAME }, parameters: { Task: PW_RUN_TASK, Scheduled: '1' } }
      });
  }
}

/**
 * 이제 쓰지 않는 예약 지우기(실패해도 괜찮음: 돌아도 파일대로만 맞춘다). grants는 지금 파일의 목록.
 * 목록에 없는 권한의 예약은 다른 관리자가 지금 막 주는 중일 수 있어 두고(시각이 지나면 저절로 끝남), 저장하지 못한 내 것(own)만 지운다
 */
export async function dropSchedules(d: IRunnerDeps, c: IRunnerConfig, grants: IPwGrant[], now: number, own?: string): Promise<void> {
  const want = wantedSchedules(grants, now);
  const ids = grants.map((g) => g.id).concat(own ? [own] : []);
  const have = await listSchedules(d, c);
  for (const name of have) {
    if (name === PW_DAILY || want[name] !== undefined || !ids.some((id) => name.indexOf(`${PW_SCHED}${id}-`) === 0)) continue;
    await arm(d, 'DELETE', url(c, `schedules/${name}`)).catch(() => undefined);
  }
}

// ---------------------------------------------------------------- Azure 실행 프로그램

async function runbookVersion(d: IRunnerDeps, c: IRunnerConfig): Promise<number> {
  try {
    const m = /RS_RUNBOOK_VERSION=(\d+)/.exec(bufText(await arm<ArrayBuffer | string>(d, 'GET', url(c, `runbooks/${PW_RUNBOOK_NAME}/content`), undefined, undefined, true)));
    return m ? Number(m[1]) : 0;
  } catch (e) {
    if (st(e) === 404) return 0;
    if (st(e) !== 403) throw e;
    // 실행 권한만 있는 관리자(구독 소유자 아님)는 내용을 읽을 수 없다: 게시된 실행 프로그램의 설명에 적힌 버전을 본다
    let r: { properties?: { description?: string; state?: string } };
    try {
      r = await arm(d, 'GET', url(c, `runbooks/${PW_RUNBOOK_NAME}`));
    } catch (e2) {
      if (st(e2) === 404) return 0;
      throw e;
    }
    const p = r.properties || {};
    const m = p.state === 'Published' ? / v(\d+)$/.exec(p.description || '') : null;
    return m ? Number(m[1]) : 0;
  }
}

/** 실행 프로그램을 올리는 일은 Azure 구독 소유자만 할 수 있다 */
export const OWNER_FIRST = "권한을 주고 거두는 실행 프로그램을 먼저 올려야 합니다. Azure 구독 소유자 계정으로 이 화면에서 권한을 주거나 '지금 다시 맞추기'를 한 번 눌러 주세요.";

const sleepOf = (d: IRunnerDeps): ((ms: number) => Promise<void>) => d.sleep || ((ms) => new Promise((resolve) => setTimeout(resolve, ms)));

/** 실행 프로그램이 없거나 버전이 다르면 올린다. 날마다 훑는 예약도 확인한다 */
export async function ensurePwRunbook(d: IRunnerDeps, c: IRunnerConfig, now: number = nowSec()): Promise<void> {
  if ((await runbookVersion(d, c)) !== PW_RUNBOOK_VERSION) {
    const rb = `runbooks/${PW_RUNBOOK_NAME}`;
    await arm(d, 'PUT', url(c, rb), {
      location: c.location,
      properties: { runbookType: 'PowerShell', logVerbose: false, logProgress: false, draft: {}, description: `report-sorter student password rights v${PW_RUNBOOK_VERSION}` }
    }).catch((e) => {
      throw st(e) === 403 ? new Error(OWNER_FIRST) : e;
    });
    const script = pwGrantRunbookScript();
    await arm(d, 'PUT', url(c, `${rb}/draft/content`), typeof Blob !== 'undefined' ? new Blob([script], { type: 'text/powershell' }) : script, { 'Content-Type': 'text/powershell' });
    const sleep = sleepOf(d);
    let ok = false;
    let last: unknown;
    for (let i = 0; i < 6 && !ok; i++) {
      await sleep(i ? 5000 : 2000);
      try {
        await arm(d, 'POST', url(c, `${rb}/publish`));
      } catch (e) {
        last = e;
        continue;
      }
      for (let j = 0; j < 12 && !ok; j++) {
        await sleep(5000);
        ok = (await runbookVersion(d, c)) === PW_RUNBOOK_VERSION;
      }
    }
    if (!ok) throw last || new Error('권한을 주고 거두는 실행 프로그램을 올리지 못했습니다. 잠시 뒤 다시 눌러 주세요.');
  }
  // 날마다 00:20(한국 시각)
  const kst = Math.floor((now + 9 * 3600) / 86400) * 86400 - 9 * 3600;
  let at = kst + 20 * 60;
  while (at < now + 2 * MIN_AHEAD) at += 86400;
  await addSchedules(d, c, { [PW_DAILY]: at }, now, PW_DAILY);
}

export interface IPwOut {
  ok: boolean;
  error?: string;
  stage?: string;
  trusted?: boolean;
  dropped?: string[];
  failed?: string[];
  grants?: { id: string; state: string; students?: number; missing?: number; refused?: number; given?: string[]; failed?: string[] }[];
}

const AGAIN = "목록 아래 '지금 다시 맞추기'를 눌러 주세요. 계속 같으면 이 글을 개발 담당에게 보내 주세요.";

/** 실행기가 남긴 영어 까닭 → 한국어(할 일까지) */
export function pwFailText(e?: string): string {
  const m = String(e || '');
  if (/not an admin/.test(m)) return "권한 파일을 관리자가 아닌 분이 마지막으로 고쳐 권한을 주지 않았습니다. 목록을 살펴본 뒤 목록 아래 '지금 다시 맞추기'를 눌러 주세요.";
  if (/grant file unreadable/.test(m)) return '권한 파일을 읽지 못했습니다. 잠시 뒤 다시 해 주세요.';
  if (/student account refused/.test(m)) return '학생 계정에는 권한을 줄 수 없습니다.';
  if (/teacher account not found/.test(m)) return `선생님 계정을 찾지 못했습니다(${m.split(': ').pop()}).`;
  if (/period too long/.test(m)) return '기간이 너무 깁니다(31일까지).';
  if (/notice not saved/.test(m)) return '선생님 화면 안내 파일을 저장하지 못해 탭이 보이지 않을 수 있습니다.';
  if (/licen|AadPremium/i.test(m)) return 'M365 라이선스 때문에 반별 권한을 주지 못했습니다(Entra ID P1 필요).';
  if (/Forbidden|403|Authorization_RequestDenied/i.test(m)) return "실행기 권한이 아직 없거나 퍼지지 않았습니다. ⚙️ 관리 › 실행기 자동 작업의 '자동 작업 다시 준비하기'를 누르고 한 시간쯤 뒤 다시 해 주세요.";
  if (/^take away/.test(m)) return `권한을 거두지 못했습니다(${m.slice(0, 160)}).`;
  // 실행 프로그램 1판은 까닭 없이 'error'만 남겼다
  if (/unit not ready|: 404\b|(^|\s)error$/.test(m)) return `M365가 새로 만든 학생 묶음을 아직 다 준비하지 못해 멈췄습니다. 몇 분 뒤 ${AGAIN}`;
  if (/no students in unit/.test(m)) return '넣을 수 있는 학생 계정이 하나도 없습니다. 학생 명단의 MS 계정을 확인해 주세요.';
  if (/: (429|5\d\d)\b|too many requests|throttl|temporar|unavailable|timed? ?out/i.test(m)) return `M365가 잠시 응답하지 않았습니다. 몇 분 뒤 ${AGAIN}`;
  const raw = `원문: ${m.replace(/^[a-z0-9]{6,20} (?=(unit|unit text|add member|remove member|role|unrole|stopped): )/, '').slice(0, 160)}`;
  if (/(^|\s)unit(?: text)?: /.test(m)) return `학생 묶음을 만들지 못했습니다. ${AGAIN} (${raw})`;
  if (/(^|\s)(add|remove) member: /.test(m)) return `학생을 묶음에 맞추지 못했습니다. ${AGAIN} (${raw})`;
  if (/(^|\s)(un)?role: /.test(m)) return `선생님께 비밀번호 역할을 맞추지 못했습니다. ${AGAIN} (${raw})`;
  return `실행기가 도중에 멈췄습니다. ${AGAIN} (${raw})`;
}

/** 실행 프로그램을 지금 한 번 돌리고 결과를 기다린다. 마감까지 안 끝나면 undefined */
async function runNow(d: IRunnerDeps, c: IRunnerConfig): Promise<IPwOut | undefined> {
  const job = newJobId();
  await arm(d, 'PUT', url(c, `jobs/${job}`), { properties: { runbook: { name: PW_RUNBOOK_NAME }, parameters: { Task: PW_RUN_TASK, Scheduled: '0' } } });
  return (await waitTaskJob(d, c, job, { waitMs: PW_WAIT_MS })) as IPwOut | undefined;
}

export const NO_RUNNER = "권한을 주고 거두는 실행기가 아직 준비되지 않았습니다. 먼저 ⚙️ 관리 › 실행기 자동 작업에서 실행기를 만들고 '자동 작업 준비하기'를 눌러 주세요.";

async function runner(x: IPwCtx): Promise<{ d: IRunnerDeps; c: IRunnerConfig }> {
  const c = x.config || (await loadRunnerConfig(x.graph, x.loc, true));
  if (!c || !(await readJson<unknown>(x.graph, x.loc, TASK_FILE))) throw new Error(NO_RUNNER);
  return { d: x.deps || runnerDeps(x.graph), c };
}

// ---------------------------------------------------------------- 권한 주기·바꾸기·거두기

/** 명단이 새 학년도로 바뀌면 같은 '1-3'이 다른 학생들이라, 남은 권한과 새 권한의 학생을 함께 적을 수 없다 */
export const MOVED =
  "학생 명단이 다른 학년도 것으로 바뀌어 아무것도 바꾸지 않았습니다. 바뀌기 전에 준 권한을 목록에서 '지금 거두기'(예약은 '예약 취소')로 모두 거둔 뒤 새로 주세요.";
/** 그사이 다른 관리자가 거둔 권한을 되살리지 않게 */
export const GONE = '그사이 다른 관리자가 이 권한을 거뒀거나 기간이 끝났습니다. 목록을 새로 고친 뒤 다시 해 주세요.';

async function saveFile(x: IPwCtx, by: string, roster: Student[], g: IPwGrant, mode: 'new' | 'change' | 'end', now: number): Promise<IPwGrantFile> {
  let gone = false;
  const r = await updateJson<IPwGrantFile>(x.graph, x.loc, PW_GRANT_FILE, (cur) => {
    const f = cleanGrantFile(cur);
    const old = f.grants.filter((y) => y.id === g.id)[0];
    gone = mode !== 'new' && (!old || !isLive(old, now));
    if (gone) return undefined;
    sameSeen(x, f);
    if (mode !== 'end' && rosterMoved(f, x.rosterYear, now)) throw new Error(MOVED);
    // 거둘 때는 파일에 있는 권한에 끝 표시만 얹는다(그사이 바뀐 기간·선생님을 옛 값으로 되돌리지 않게)
    const next = putGrant(f, mode === 'end' ? { ...old, ended: g.ended, endedBy: g.endedBy } : g, now);
    return { ...next, ...keepStudents(f, next.grants, roster, now, x.rosterYear, x.checked), at: new Date().toISOString(), by };
  });
  if (gone) throw new Error(GONE);
  return cleanGrantFile(r);
}

const TEST_LINE = '테스트 주소라 실제 M365 권한은 주지 않았고, 화면만 이어서 시험할 수 있습니다.';

async function testNotice(x: IPwCtx, f: IPwGrantFile, now: number): Promise<void> {
  await writeJson(x.graph, x.loc, PW_NOTICE_FILE, noticeOf(f, now, new Date().toISOString()));
}

/**
 * 권한을 새로 주거나(예약 포함) 기간·범위를 바꾼다.
 * 순서: 실행 프로그램 확인 → 끝(과 시작) 예약 만들기 → 파일 저장 → 지금 한 번 실행. 끝 예약을 못 만들면 아무것도 주지 않는다.
 */
export async function giveGrant(x: IPwCtx, g: IPwGrant, by: string, roster: Student[], change?: boolean, now: number = nowSec()): Promise<IPwResult> {
  closed();
  if (!roster.length) return { ok: false, text: '아무것도 바꾸지 않았습니다. 학생 명단을 읽지 못했습니다. 앱을 새로 고친 뒤 다시 해 주세요.' };
  await guard(x);
  const step = x.onStep || (() => undefined);
  const mode = change ? 'change' : 'new';
  if (isTestEnv()) {
    step('저장하는 중…');
    await testNotice(x, await saveFile(x, by, roster, g, mode, now), now);
    return { ok: true, saved: true, text: TEST_LINE };
  }
  let r: { d: IRunnerDeps; c: IRunnerConfig };
  try {
    step('실행기를 확인하는 중… (처음 한 번은 1~3분)');
    r = await runner(x);
    await ensurePwRunbook(r.d, r.c, now);
    step('거둘 시각을 예약하는 중…');
    await addSchedules(r.d, r.c, wantedSchedules([g], now), now);
  } catch (e) {
    return { ok: false, text: `아무것도 바꾸지 않았습니다. ${armErrorText(e)}` };
  }
  step('저장하는 중…');
  try {
    await saveFile(x, by, roster, g, mode, now);
  } catch (e) {
    // 만들어 둔 예약은 지운다(남아도 파일대로만 맞추므로 권한이 생기지는 않음)
    const cur = await loadGrantFile(x.graph, x.loc).catch(() => undefined);
    if (cur) await dropSchedules(r.d, r.c, cur.grants, now, g.id).catch(() => undefined);
    throw e;
  }
  step(g.from > now ? '반별 권한을 준비하는 중… (1~3분)' : 'M365 권한을 주는 중… (1~3분)');
  const out = await finish(x, r, now);
  if (typeof out === 'string') return { saved: true, ok: false, text: `저장은 했지만 실행기를 돌리지 못했습니다. ${out} 목록의 '지금 다시 맞추기'를 눌러 주세요.` };
  if (!out) return { saved: true, ok: true, unsure: g.from <= now, text: '저장했습니다. 실행기가 아직 도는 중입니다. 몇 분 뒤 목록을 새로 고쳐 주세요.' };
  const one = (out.grants || []).filter((y) => y.id === g.id)[0];
  const bad = (one ? one.failed || [] : out.failed || []).concat(out.error ? [out.error] : []);
  const why = Array.from(new Set(bad.map(pwFailText))).slice(0, 3).join(' ');
  const given = (one && one.given) || [];
  if (!one || one.state === 'failed') return { saved: true, ok: false, text: `저장은 했지만 권한은 아직 가지 않았습니다. ${why || pwFailText('stopped: no reason')} 선생님께 알리는 채팅도 보내지 않았습니다.`, given };
  const skipped = (one.missing || 0) + (one.refused || 0);
  const tail = `${skipped ? ` 학생 ${skipped}명은 계정을 찾지 못했거나 넣을 수 없는 계정이라 빠졌습니다.` : ''}${why ? ` 다만 ${why}` : ''}`;
  if (g.from <= now && one.state === 'waiting') return { saved: true, ok: false, text: "저장은 했지만 실행기가 아직 시작 전으로 봤습니다(이 기기 시계가 빠른지 확인). 몇 분 뒤 목록의 '지금 다시 맞추기'를 눌러 주세요." };
  if (g.from > now) return { saved: true, ok: !why, text: `예약했습니다. 시작 시각에 권한이 갑니다.${tail}`, given };
  return { saved: true, ok: !why, text: `${given.length}분께 권한을 줬습니다(학생 ${one.students || 0}명). M365에 퍼지는 데 몇 분 걸릴 수 있습니다.${tail}`, given };
}

/** 예약 정리 + 지금 한 번 실행. 글이면 실행하지 못한 까닭 */
async function finish(x: IPwCtx, r: { d: IRunnerDeps; c: IRunnerConfig }, now: number): Promise<IPwOut | undefined | string> {
  try {
    const out = await runNow(r.d, r.c);
    // 기다리는 몇 분 사이 다른 관리자가 준 권한의 예약을 지우지 않게 지금 목록을 다시 읽는다(못 읽으면 지우지 않음)
    const cur = await loadGrantFile(x.graph, x.loc).catch(() => undefined);
    if (cur) await dropSchedules(r.d, r.c, cur.grants, now).catch(() => undefined);
    return out;
  } catch (e) {
    return armErrorText(e);
  }
}

/** 지금 거두기·예약 취소 */
export async function endGrant(x: IPwCtx, g: IPwGrant, by: string, roster: Student[], now: number = nowSec()): Promise<IPwResult> {
  closed();
  await guard(x);
  const step = x.onStep || (() => undefined);
  const wait = g.from > now;
  step('저장하는 중…');
  // 실행기를 못 읽어도 파일에는 먼저 끝났다고 적는다: 다음에 도는 실행기가 거둔다
  const f = await saveFile(x, by, roster, { ...g, ended: now, endedBy: by }, 'end', now);
  if (isTestEnv()) {
    await testNotice(x, f, now);
    return { ok: true, text: wait ? '예약을 취소했습니다.' : `거뒀습니다. ${TEST_LINE}` };
  }
  step('M365 권한을 거두는 중… (1~3분)');
  let out: IPwOut | undefined | string;
  try {
    out = await finish(x, await runner(x), now);
  } catch (e) {
    out = armErrorText(e);
  }
  const again = "목록의 '지금 다시 맞추기'를 눌러 주세요.";
  if (typeof out === 'string') return { ok: false, text: `목록에는 거둔 것으로 적었지만 M365 권한은 아직 남아 있습니다. ${out} ${again}` };
  if (!out) return { ok: false, text: `실행기가 아직 도는 중이라 M365 권한을 거뒀는지 확인하지 못했습니다. 몇 분 뒤 ${again}` };
  const bad = (out.failed || []).filter((y) => y.indexOf(`take away ${g.id}`) === 0 || /not an admin|unreadable/.test(y)).concat(out.error ? [out.error] : []);
  if (bad.length) return { ok: false, text: `M365 권한을 다 거두지 못했습니다. ${pwFailText(bad[0])} ${again}` };
  return { ok: true, text: wait ? '예약을 취소했습니다.' : '권한을 거뒀습니다. 열어 둔 화면에서는 길면 한 시간 반까지 더 될 수 있습니다.' };
}

const MOVED_KEPT = ' 다만 학생 명단이 다른 학년도 것으로 바뀌어, 바뀌기 전에 준 권한에는 새 명단의 학생을 넣지 않았습니다. 더 쓰려면 거둔 뒤 새로 주세요.';

/** 지금 다시 맞추기: 실행 프로그램·예약을 확인하고 한 번 돌린다(명단이 바뀌었으면 학생도 새로 적음) */
export async function resync(x: IPwCtx, by: string, roster: Student[], now: number = nowSec()): Promise<IPwResult> {
  closed();
  await guard(x);
  const step = x.onStep || (() => undefined);
  step('학생 명단을 맞추는 중…');
  let moved = false;
  const f = cleanGrantFile(
    await updateJson<IPwGrantFile>(x.graph, x.loc, PW_GRANT_FILE, (cur) => {
      const c = cleanGrantFile(cur);
      sameSeen(x, c);
      moved = rosterMoved(c, x.rosterYear, now);
      const next = keepStudents(c, c.grants, roster, now, x.rosterYear, x.checked);
      // 관리자가 살펴본 목록은 학생이 같아도 새로 저장한다(실행기는 마지막으로 고친 분이 관리자일 때만 믿음)
      const same = !x.checked && next.rosterYear === c.rosterYear && JSON.stringify(next.students) === JSON.stringify(c.students);
      return same ? undefined : { ...c, ...next, at: new Date().toISOString(), by };
    })
  );
  if (isTestEnv()) {
    await testNotice(x, f, now);
    return { ok: true, text: TEST_LINE };
  }
  try {
    const r = await runner(x);
    await ensurePwRunbook(r.d, r.c, now);
    await addSchedules(r.d, r.c, wantedSchedules(f.grants, now), now);
    step('실행기를 돌리는 중… (1~3분)');
    const out = await finish(x, r, now);
    if (typeof out === 'string') return { ok: false, text: out };
    if (!out) return { ok: true, text: '실행기가 아직 도는 중입니다. 몇 분 뒤 다시 확인해 주세요.' };
    const bad = (out.failed || []).concat(out.error ? [out.error] : []);
    if (bad.length) return { ok: false, text: Array.from(new Set(bad.map(pwFailText))).slice(0, 3).join(' ') };
    return { ok: true, text: '목록과 M365 권한을 맞췄습니다. 선생님께 알리는 채팅은 보내지 않았습니다.' + (moved ? MOVED_KEPT : '') };
  } catch (e) {
    return { ok: false, text: armErrorText(e) };
  }
}

// ---------------------------------------------------------------- 바꾼 기록

export const PW_RESULT_FILE = `${CENTER_FOLDER}/실행기 결과 - ${PW_RUN_TASK}.json`;
/** 실행기가 마지막으로 맞춘 때와 못 한 일(없으면 undefined) */
export interface ILastRun {
  at: string;
  failed: string[];
  /** 권한마다 실행기가 실제로 한 일(권한 번호 → 결과) */
  grants: { [id: string]: { state: string; given: string[]; why: string[] } };
}
export async function lastRun(graph: Graph, loc: IStoreLocation): Promise<ILastRun | undefined> {
  const r = await readJson<IPwOut & { at?: string }>(graph, loc, PW_RESULT_FILE);
  if (!r || !r.at) return undefined;
  const grants: ILastRun['grants'] = {};
  (Array.isArray(r.grants) ? r.grants : []).forEach((g) => {
    if (g && g.id) grants[g.id] = { state: String(g.state || ''), given: (g.given || []).map((m) => String(m).toLowerCase()), why: Array.from(new Set((g.failed || []).map(pwFailText))) };
  });
  return { at: r.at, failed: Array.from(new Set((r.failed || []).concat(r.error ? [r.error] : []).map(pwFailText))), grants };
}

/**
 * 기간 안에 있는 권한이 M365에 실제로 갔는지. 목록에 저장된 것만으로 '쓰는 중'이라고 하지 않는다.
 *  ok = 모두 받음, part = 일부만 받음, no = 아무도 못 받음, wait = 실행기가 아직 확인하지 않음
 */
export type Given = 'ok' | 'part' | 'no' | 'wait';
export function givenState(g: Pick<IPwGrant, 'id' | 'from' | 'teachers'>, last: ILastRun | undefined): Given {
  const r = last && last.grants[g.id];
  if (!last || !r) return 'wait';
  // 시작 전에 돈 결과(예약 준비)는 아직 준 것이 아님
  if (r.state === 'waiting') return 'wait';
  const got = g.teachers.filter((t) => r.given.indexOf(t.email.toLowerCase()) >= 0).length;
  return got === g.teachers.length ? 'ok' : got ? 'part' : 'no';
}

/** 이 권한으로 바꾼 기록(받은 선생님들의 사용 기록 파일만 읽는다, 새것부터) */
export async function grantAudit(graph: Graph, loc: IStoreLocation, g: IPwGrant, now: number = nowSec()): Promise<IAuditEntry[]> {
  const out: IAuditEntry[] = [];
  for (const m of monthsOf(g, now))
    for (const t of g.teachers) {
      const l = await readJson<IAuditEntry[]>(graph, loc, `${AUDIT_FOLDER}/${m}/${auditFileKey(t.email)}.json`);
      if (Array.isArray(l)) out.push(...auditOfGrant(l, g.id));
    }
  return out.sort((a, b) => (a.at < b.at ? 1 : -1));
}
