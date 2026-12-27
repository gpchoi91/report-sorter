/**
 * 7회차 g1 고치기(가짜 이름·가짜 주소만 씀. 실제 학교 시스템에는 보내지 않는다)
 *  - R6U-1·R6F-1 넘기기를 마친 지정을 지워도 앞 기본 관리자가 남음
 *  - R6C-3 정한 분이 적히지 않은 넘기기(예전 앱 버전)
 *  - R6C-2 실행기 v23: 아직 상속 중인 관리자 기록 폴더는 명단 확인 전에 상속을 끊지 않음
 *  - R6F-2 명단 확인 전·예전 실행기에서 '켜기/끄기·요일·시각 저장' 막기
 *  - R6F-5·R6U-3 실행기 결과 글이 실제 까닭을 말함
 *  - R6U-2 반영 직전 다시 확인이 거절하면 줄도 바뀜
 *  - R6F-4 보호 시작 때 뺀 분 이름
 *  - R6U-4 새로 보호할 칸 안내의 조사·이미 보호 중인 칸
 */
import { IGuardPool, IRoleGuard, handoverFields, handoverRecorded, handoverUnknown } from './adminRecord';
import { IAppSettings, IPerson } from './config';
import {
  GUARD_LINKS_TEXT,
  IRoleRequest,
  REQUEST_CHANGED_MSG,
  RequestRecheckError,
  guardDiffLines,
  guardPendingText,
  guardSnapshot,
  guardSummary,
  josa,
  recheckRequest,
  requestKey
} from './roleGuard';
import { requestWhoText } from './roles';
import { GRAPH_RUNBOOK_VERSION, graphRunbookScript } from './graphRunbook';
import { ROLE_SAFE_RUNBOOK_VERSION, RUNNER_SAVE_BLOCKED_LINE, runnerSaveBlock } from './graphRunner';
import { Graph } from './graph';
import { resultText, rolesPendingText } from '../components/AdminGraphRunner';

const P = (m: string): IPerson => ({ name: m.split('@')[0], email: m });

describe('넘기기 기록(R6U-1·R6F-1·R6C-3)', () => {
  const succ = P('new@x');
  const NOW = '2026-10-01T00:00:00Z';

  it("넘기기를 마친 뒤 '명단 다시 저장' 없이 지정을 지워도 앞 기본 관리자를 적는다", () => {
    const cur = { successor: succ, successorBy: 'boss@x' };
    const out = handoverFields(cur, undefined, { def: true, me: 'new@x', named: true, originMails: ['new@x'], now: NOW });
    expect(out).toEqual({ pastOrigins: [{ email: 'boss@x', until: NOW }] });
    // 넘기기 전(아직 boss가 기본 관리자)에 지정을 지우면 아무것도 적지 않는다
    expect(handoverFields(cur, undefined, { def: true, me: 'boss@x', named: true, originMails: ['boss@x'], now: NOW })).toEqual({});
    // 기본 관리자가 아닌 분의 저장은 적지 않는다
    expect(handoverFields(cur, undefined, { def: false, me: 'a@x', named: false, originMails: ['new@x'], now: NOW })).toEqual({});
  });

  it('정한 분이 적히지 않은 넘기기: 정한 판을 고친 분(setBy)으로 적고, 지금 기본 관리자면 적지 않는다', () => {
    const out = handoverFields({ successor: succ }, succ, { def: true, me: 'new@x', named: false, originMails: ['new@x'], now: NOW, setBy: 'Boss@x' });
    expect(out).toEqual({ successorBy: 'boss@x', pastOrigins: [{ email: 'boss@x', until: NOW }] });
    expect(handoverRecorded(out)).toBe(true);
    expect(handoverFields({ successor: succ }, succ, { def: true, me: 'new@x', named: false, originMails: ['new@x'], now: NOW, setBy: 'new@x' })).toEqual({});
    expect(handoverFields({ successor: succ }, succ, { def: true, me: 'new@x', named: false, originMails: ['new@x'], now: NOW })).toEqual({});
    // 적힌 정한 분이 있으면 그쪽이 먼저
    expect(handoverFields({ successor: succ, successorBy: 'old@x' }, succ, { def: true, me: 'new@x', named: false, originMails: ['new@x'], now: NOW, setBy: 'z@x' }).successorBy).toBe('old@x');
  });

  it('handoverUnknown: 넘기기를 마쳤고 정한 분을 모를 때만', () => {
    expect(handoverUnknown({ successor: succ }, ['new@x'])).toBe(true);
    expect(handoverUnknown({ successor: succ }, ['new@x'], 'new@x')).toBe(true);
    expect(handoverUnknown({ successor: succ }, ['new@x'], 'boss@x')).toBe(false);
    expect(handoverUnknown({ successor: succ, successorBy: 'boss@x' }, ['new@x'])).toBe(false);
    expect(handoverUnknown({ successor: succ }, ['boss@x'])).toBe(false);
    expect(handoverUnknown({}, ['new@x'])).toBe(false);
  });
});

describe('실행기 v23: 아직 상속 중인 폴더는 명단 확인 전에 상속을 끊지 않는다(R6C-2)', () => {
  const ps = graphRunbookScript();
  it('버전·순서·ASCII', () => {
    expect(GRAPH_RUNBOOK_VERSION).toBe(28);
    const wait = ps.indexOf('-not $u.b.HasUniqueRoleAssignments -and -not (Roles-Confirmed)');
    const brk = ps.indexOf('breakroleinheritance(');
    expect(wait).toBeGreaterThan(0);
    expect(brk).toBeGreaterThan(wait);
    expect(ps.slice(wait, brk)).toMatch(/return @\{ ok = \$true; rolesPending = \$true; waitInherit = \$true/);
    expect(ps).toMatch(/function Roles-Source/);
    expect(ps).toMatch(/\$res\.people = \(Roles-Source\)/);
    expect((ps.match(/people = \(Roles-Source\) \} \}/g) || []).length).toBe(2);
    expect(/[^ -~\s]/.test(ps)).toBe(false);
  });
});

describe("'켜기/끄기·요일·시각 저장' 막기(R6F-2)", () => {
  it('명단 확인 전이거나 예전 실행기면 막고 다시 준비하기로 안내', () => {
    expect(runnerSaveBlock(undefined, false)).toBeUndefined();
    expect(runnerSaveBlock({ runbookVersion: GRAPH_RUNBOOK_VERSION }, true)).toBeUndefined();
    expect(runnerSaveBlock({ runbookVersion: ROLE_SAFE_RUNBOOK_VERSION }, true)).toBeUndefined();
    const a = runnerSaveBlock({ runbookVersion: GRAPH_RUNBOOK_VERSION }, false)!;
    expect(a).toContain("'명단 옮기기 확인'");
    expect(a).toContain("'자동 작업 다시 준비하기'");
    const b = runnerSaveBlock({ runbookVersion: 11 }, true)!;
    expect(b).toContain('v11');
    expect(b).toContain("'자동 작업 다시 준비하기'");
    expect(runnerSaveBlock({}, true)).toContain('버전 모름');
  });

  it('잠깐 읽지 못함은 앱 다시 열기로, 예전 실행기와 함께면 막대 하나로 순서를 말함(R8U-2)', () => {
    const e = runnerSaveBlock({ runbookVersion: GRAPH_RUNBOOK_VERSION }, 'error')!;
    expect(e).toContain('다시 열어 주세요');
    expect(e).not.toContain('명단 옮기기 확인');
    expect(runnerSaveBlock({ runbookVersion: GRAPH_RUNBOOK_VERSION }, 'record')).toBeUndefined();
    const u = runnerSaveBlock({ runbookVersion: GRAPH_RUNBOOK_VERSION }, 'untrusted')!;
    expect(u).toContain("'이 내용으로 다시 만들기'");
    expect(u).not.toContain('명단 확인 뒤 다시 만들기');
    expect(u).not.toContain('함께 새 버전');
    const old = runnerSaveBlock({ runbookVersion: 11 }, 'absent')!;
    expect(old.indexOf("'명단 옮기기 확인'")).toBeLessThan(old.indexOf('함께 새 버전'));
    expect(runnerSaveBlock({ runbookVersion: 11 }, 'error')).toContain('이 안내가 사라진 뒤');
    expect(RUNNER_SAVE_BLOCKED_LINE).not.toContain("'자동 작업 다시 준비하기'를 눌러");
  });
});

describe('실행기 결과 글(R6F-5·R6U-3)', () => {
  const AU_ERR = 'want file edited by someone who is not an admin or manager';
  it('명단 출처마다 까닭과 할 일이 다르다', () => {
    expect(rolesPendingText('default admin only (role list missing: x)').fix).toContain("'명단 옮기기 확인'");
    expect(rolesPendingText('default admin only (role list missing: x)').trusted).toBe('기본 관리자');
    const nv = rolesPendingText('config (no version saved by the default admin) narrowed to the current role list');
    expect(nv.fix).toContain("'명단 다시 저장'");
    expect(nv.fix).not.toContain('명단 옮기기 확인');
    expect(nv.trusted).not.toBe('기본 관리자');
    // 읽기 실패: '잠깐'이라 단정하지 않음(R8U-3)
    const ur = rolesPendingText('config (role list unreadable: 503) narrowed to the current role list');
    expect(ur.why).toBe('권한 명단 파일을 읽지 못해');
    expect(ur.fix).toContain("'연결 확인'");
    // 버전이 너무 많음: 다음 실행에도 똑같으므로 '명단 다시 저장'으로(R8U-3)
    const tm = rolesPendingText('config (role list unreadable: role list has too many versions to check) narrowed to the current role list');
    expect(tm.why).toContain('150개');
    expect(tm.fix).toContain("'명단 다시 저장'");
    expect(tm.why + tm.fix).not.toMatch(/잠깐|다음 실행 때 다시/);
    expect(rolesPendingText('').trusted).toBeUndefined();
  });

  it("목표 파일 거절: '관리자가 아닌 분'·'다시 저장해 주세요'·거짓 '기본 관리자만 믿었습니다'가 없다", () => {
    const t = resultText('au', { ok: false, error: AU_ERR, rolesPending: true, people: 'config (no version saved by the default admin)' });
    expect(t).not.toContain('관리자가 아닌 분');
    expect(t).not.toContain('다시 저장해 주세요');
    expect(t).not.toContain('기본 관리자만 믿었');
    expect(t).toContain('다시 저장할 필요는 없습니다');
    expect(t).toContain('담임 비밀번호 권한 목표 파일');
    const m = resultText('graduates', { ok: false, error: 'graduate list edited by someone who is not an admin', rolesPending: true, people: 'default admin only (role list missing)' });
    expect(m).toContain('졸업생 정리 명단');
    expect(m).toContain('기본 관리자만 믿었는데');
    // 명단을 믿는 때의 거절은 예전 글 그대로
    expect(resultText('au', { ok: false, error: AU_ERR })).toContain('관리자(담당자)가 아닌 분');
  });

  it('폴더: 같은 말을 두 번 하지 않고, 상속 중이면 기다렸다고 말한다', () => {
    const t = resultText('folder', { ok: true, added: [], removed: [], heldRemove: 2, rolesPending: true, people: 'default admin only (role list missing)' });
    expect(t.split('권한 명단 파일이 없어').length).toBe(2);
    expect(t).toContain('2명은 빼지 않음');
    const w = resultText('folder', { ok: true, rolesPending: true, waitInherit: true, added: [], removed: [], people: 'config (no version saved by the default admin)' });
    expect(w.startsWith('△')).toBe(true);
    expect(w).toContain('물려받고');
    expect(w).toContain("'명단 다시 저장'");
  });
});

describe('반영 직전 다시 확인이 거절하면 줄도 바뀐다(R6U-2)', () => {
  const q: IRoleRequest = { id: 'q', path: ['enrollment', 'managers'], base: [P('a@x')], want: [P('x@x')], by: 'x', byMail: 'x@x', at: '2026-03-01T00:00:00Z' };
  const g = {} as Graph;
  const d = { settingsLoc: { driveId: 'D', folderId: 'F' } };
  const fail = async (p: Promise<void>): Promise<RequestRecheckError> => {
    try {
      await p;
    } catch (e) {
      return e as RequestRecheckError;
    }
    throw new Error('거절하지 않음');
  };

  it('다른 분: 새 결과와 다음 할 일', async () => {
    const e = await fail(recheckRequest(g, d, q, { key: requestKey(q), state: 'ok' }, async () => ({ state: 'other', by: 'd@x' })));
    expect(e).toBeInstanceOf(RequestRecheckError);
    expect(e.author).toEqual({ state: 'other', by: 'd@x' });
    expect(e.message).toContain("'반영하지 않고 지우기'");
    const w = requestWhoText(q, e.author);
    expect(w.text).not.toContain('(고친 사람 기록으로도 이분)');
    expect(w.text).toContain('d@x');
    expect(w.note).toContain("'반영하지 않고 지우기'");
  });

  it('내용이 바뀜: 반영 단추를 끈다', async () => {
    const e = await fail(recheckRequest(g, d, q, { key: requestKey(q), state: 'ok' }, async () => ({ state: 'unknown', changed: true })));
    expect(e.message).toBe(REQUEST_CHANGED_MSG);
    expect(e.author).toEqual({ state: 'unknown', changed: true });
    const w = requestWhoText(q, e.author);
    expect(w.ready).toBe(false);
    expect(w.text).toContain('앱을 다시 열어');
  });

  it('잠깐 확인 못 함: 줄은 그대로(다시 누르면 됨)', async () => {
    const e = await fail(recheckRequest(g, d, q, { key: requestKey(q), state: 'ok' }, async () => ({ state: 'unknown' })));
    expect(e.author).toBeUndefined();
    expect(e.message).toContain('잠시 뒤 다시 눌러');
  });
});

describe('보호 시작 때 뺀 분 이름(R6F-4)', () => {
  const pool = (exclude: string[], include: IPerson[] = []): IGuardPool => ({ groups: [{ mail: 't@x', name: '교사' }], include, exclude });
  const settings = (p: IGuardPool): IAppSettings => ({ duty: { pool: { lunch: p } } }) as unknown as IAppSettings;

  it('요약에 뺀 분 메일이 보이고, 많으면 앞 5명 + 외 N명', () => {
    const line = guardSummary(settings(pool(['me@x', 'b@x']))).filter((l) => l.indexOf('지도 당번 선생님') === 0)[0];
    expect(line).toContain('뺀 분 b@x, me@x');
    const many = guardSummary(settings(pool(['a1@x', 'a2@x', 'a3@x', 'a4@x', 'a5@x', 'a6@x', 'a7@x']))).filter((l) => l.indexOf('지도 당번 선생님') === 0)[0];
    expect(many).toContain('외 2명');
  });

  it('기본 관리자 저장본과 다르면 더해지거나 빠진 이름만', () => {
    const ref: IRoleGuard = { ...guardSnapshot(settings(pool(['b@x'], [P('c@x')]))) };
    const lines = guardDiffLines(settings(pool(['b@x', 'me@x'])), ref);
    const l = lines.filter((x) => x.indexOf('지도 당번 선생님') === 0)[0];
    expect(l).toContain('뺀 분 새로 me@x');
    expect(l).toContain('더한 분에서 빠짐 c');
    expect(l).not.toContain('b@x');
  });
});

describe('새로 보호할 칸 안내(R6U-4)', () => {
  it('조사', () => {
    expect(josa('명단', '은', '는')).toBe('은');
    expect(josa('링크', '은', '는')).toBe('는');
    expect(josa('abc', '은', '는')).toBe('는');
    expect(GUARD_LINKS_TEXT.endsWith('명단')).toBe(true);
  });

  it('지도 당번 선생님만 빠졌으면 그것만 말하고, 링크는 이미 보호 중이라고', () => {
    const t = guardPendingText({ files: {}, dutyFiles: {} });
    expect(t).toContain('지도 당번 선생님 명단은 아직');
    expect(t).not.toContain('선생님는');
    expect(t).not.toMatch(/학교 자료 링크\(/);
    expect(t).toContain('학교 자료 링크·지도 당번표 링크와 다른 칸은 이미 보호 중');
  });

  it('보호 전이면 모든 칸, 다 보호하면 빈 글', () => {
    expect(guardPendingText(undefined)).toMatch(/링크는 아직 누구나/);
    expect(guardPendingText({ files: {}, dutyFiles: {}, dutyPool: {} })).toBe('');
    expect(guardPendingText({})).toMatch(/지도 당번 선생님 명단은 아직/);
    expect(guardPendingText({})).toContain('(다른 칸은 이미 보호 중)');
  });
});
