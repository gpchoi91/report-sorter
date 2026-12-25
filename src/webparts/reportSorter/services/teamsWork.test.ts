import { IStudent, toStudentId } from './classify';
import { Graph } from './graph';
import { ConsentGate, consentGroupOf, teamMemberConsentRules } from './scopeConsent';
import { featureState } from './config';
import { subTabState } from './subFeatures';
import {
  IRawSubmission,
  IWorkSubmission,
  STATUS_REPLACED,
  buildWorkPlan,
  classPeople,
  countSubmissions,
  listAssignments,
  listSubmissions,
  loadWorkFile,
  preload,
  readSubmission,
  retireOld,
  savedOk,
  sendWorkChanges,
  studentFinder,
  workChanges,
  workErrorText
} from './teamsWork';
import { WORK_PERM, WORK_SCOPES, workAdminRequest } from './teamsWorkPerm';
import { logKind } from './participants';
import { runPlan } from './processor';

// 모두 지어낸 학생
const stu = (id: string, name: string, email?: string): IStudent => ({ grade: +id[0], cls: +id.slice(1, 3), num: +id.slice(3), name, email });
const ROSTER = [stu('10101', '강이루', '26_10101@school.kr'), stu('10102', '고아람', '26_10102@school.kr'), stu('10203', '남다솜', '26_10203@school.kr'), stu('10204', '노을찬')];
const FILE = 'https://graph.microsoft.com/v1.0/drives/b!abc/items/01XYZ';
const word = (name: string, url = FILE): { resource: { [k: string]: string } } => ({ resource: { '@odata.type': '#microsoft.graph.educationWordResource', displayName: name, fileUrl: url } });
const DUE = '2026-12-18T14:59:00Z';
const raw = (userId: string, status: string, at?: string, res: IRawSubmission['submittedResources'] = []): IRawSubmission => ({ status, submittedDateTime: at || null, recipient: { userId }, submittedResources: res });
const NOGRAPH = {} as Graph;

describe('팀즈 과제에서 가져오기: 권한', () => {
  it('이 기능의 권한은 자기 묶음으로만 다룬다(채널·로그인 권한과 섞이지 않음)', () => {
    const channel = ['https://graph.microsoft.com/Team.ReadBasic.All'];
    expect(consentGroupOf(WORK_SCOPES, channel)).toBe('work');
    expect(consentGroupOf(channel, channel)).toBe('channel');
    expect(consentGroupOf(['https://graph.microsoft.com/TeamMember.ReadWrite.All', channel[0]], channel)).toBe('teamMember');
  });

  it('승인 필요면 곧바로, 창 닫기는 두 번째에 멈추고 다른 묶음은 그대로', () => {
    const rules = teamMemberConsentRules();
    const gate = new ConsentGate({ channel: rules, teamMember: rules });
    expect(gate.failed('work', { errorCode: 'user_cancelled' })).toContain('닫혔습니다');
    expect(gate.stoppedText('work')).toBeUndefined();
    gate.failed('work', { errorCode: 'user_cancelled' });
    expect(gate.stoppedText('work')).toContain('두 번');
    expect(gate.stoppedText('channel')).toBeUndefined();
    const g2 = new ConsentGate({ channel: rules, teamMember: rules });
    expect(g2.failed('work', { message: 'AADSTS65001' })).toContain(WORK_PERM);
    expect(g2.stoppedText('work')).toContain('관리자');
  });

  it('403은 관리자 승인과 교사 여부를 함께 알리고, 부탁 글에 권한 이름이 있다', () => {
    expect(workErrorText({ status: 403 })).toContain(WORK_PERM);
    expect(workErrorText({ status: 403 })).toContain('교사(소유자)');
    expect(workAdminRequest()).toContain(WORK_PERM);
  });

  it('처음에는 관리자에게만 보인다', () => {
    const st = featureState({} as never, 'teamsWork');
    expect(subTabState(st, false).state).toBe('hidden');
    expect(subTabState(st, true)).toEqual({ state: 'open', adminView: 'hidden' });
  });
});

describe('팀즈 과제에서 가져오기: 제출물 읽기', () => {
  it('낸 것·안 낸 것·돌려준 것·면제를 가린다', () => {
    const at = '2026-12-18T01:00:00Z';
    expect(readSubmission(raw('u', 'submitted', at)).state).toBe('in');
    expect(readSubmission(raw('u', 'returned', at)).state).toBe('in');
    // 안 낸 학생에게 돌려주기만 한 것은 낸 것이 아님
    expect(readSubmission(raw('u', 'returned')).state).toBe('none');
    expect(readSubmission(raw('u', 'working', at)).state).toBe('none');
    expect(readSubmission(raw('u', 'reassigned', at)).state).toBe('redo');
    expect(readSubmission(raw('u', 'excused')).state).toBe('excused');
  });

  it('마감 뒤에 낸 것만 늦은 것', () => {
    expect(readSubmission(raw('u', 'submitted', '2026-12-18T15:00:00Z'), DUE).late).toBe(true);
    expect(readSubmission(raw('u', 'submitted', '2026-12-18T14:58:00Z'), DUE).late).toBe(false);
    expect(readSubmission(raw('u', 'submitted', '2027-01-18T14:58:00Z')).late).toBe(false);
  });

  it('파일과 링크를 나누고, 확장자가 없으면 종류로 붙인다', () => {
    const s = readSubmission(raw('u', 'submitted', DUE, [word('제안서'), word('사진.jpg'), { resource: { '@odata.type': '#microsoft.graph.educationLinkResource', link: 'https://example.com' } }]));
    expect(s.files.map((f) => f.name)).toEqual(['제안서.docx', '사진.jpg']);
    expect(s.links).toBe(1);
  });

  it('Graph 드라이브 항목 주소가 아니면 파일로 받지 않는다(로그인 토큰이 다른 곳으로 가지 않게)', async () => {
    const bad = ['https://evil.example.com/v1.0/drives/a/items/b', 'https://graph.microsoft.com.evil.com/v1.0/drives/a/items/b', 'https://graph.microsoft.com/v1.0/me/messages', `${FILE}?x=1`, 'http://graph.microsoft.com/v1.0/drives/a/items/b'];
    bad.forEach((u) => expect(readSubmission(raw('u', 'submitted', DUE, [word('a.docx', u)])).files).toEqual([]));
    const call = jest.fn();
    await expect(loadWorkFile({ call } as never, bad[0])).rejects.toThrow('파일 주소');
    expect(call).not.toHaveBeenCalled();
  });

  it('목록은 여러 쪽을 모두 읽고, 이 기능의 권한과 상태 머리글로 부른다', async () => {
    const call = jest.fn(async (_m: string, p: string) =>
      p.indexOf('page2') >= 0
        ? { value: [raw('b', 'working')] }
        : { value: [raw('a', 'submitted', DUE, [word('a.docx')])], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/page2' }
    );
    const list = await listSubmissions({ call } as never, 'c1', { id: 'a1', due: DUE });
    expect(list.map((s) => s.state)).toEqual(['in', 'none']);
    expect(call.mock.calls[0]).toEqual(['GET', '/education/classes/c1/assignments/a1/submissions?$expand=submittedResources', undefined, { Prefer: 'include-unknown-enum-members' }, WORK_SCOPES]);
    expect(await countSubmissions({ call } as never, 'c1', 'a1')).toEqual({ done: 1, total: 2 });
  });

  it('초안·예약 과제는 빼고 최근 것부터', async () => {
    const call = async (): Promise<unknown> => ({
      value: [
        { id: '1', displayName: '옛 과제', status: 'assigned', dueDateTime: '2026-11-01T00:00:00Z' },
        { id: '2', displayName: '초안', status: 'draft' },
        { id: '3', displayName: ' 새 과제 ', status: 'assigned', dueDateTime: DUE },
        { id: '4', displayName: '예약', status: 'scheduled' }
      ]
    });
    expect((await listAssignments({ call } as never, 'c')).map((a) => a.title)).toEqual(['새 과제', '옛 과제']);
  });

  it('구성원 계정은 평소 권한으로 읽는다', async () => {
    const call = jest.fn(async (..._a: unknown[]) => ({ value: [{ id: 'U1', userPrincipalName: '26_10101@School.kr', mail: null, displayName: ' 강이루 ' }] }));
    const p = await classPeople({ call } as never, 'c');
    expect(p.accounts.get('u1')).toEqual(['26_10101@school.kr']);
    expect(p.names.get('u1')).toBe('강이루');
    expect(call.mock.calls[0][4]).toBeUndefined();
  });
});

describe('팀즈 과제에서 가져오기: 학생 맞추기', () => {
  it('명단의 MS 계정으로 찾고, 칸이 빈 학생만 올해 계정 모양의 학번으로', () => {
    const find = studentFinder(ROSTER, 2026);
    expect(find(['26_10203@school.kr'])!.name).toBe('남다솜');
    expect(find(['26_10204@school.kr'])!.name).toBe('노을찬');
    // 지난해 계정은 학번이 바뀌었을 수 있어 짐작하지 않는다
    expect(find(['25_10204@school.kr'])).toBeUndefined();
    // 명단에 다른 계정이 적힌 학생의 학번 모양 계정도 짐작하지 않는다
    expect(studentFinder([stu('10101', '강이루', 'new@school.kr')], 2026)(['26_10101@school.kr'])).toBeUndefined();
    // 같은 계정이 두 학생에게 적혀 있으면 정하지 않는다
    expect(studentFinder([stu('10101', '가', 'x@s.kr'), stu('10102', '나', 'x@s.kr')], 2026)(['x@s.kr'])).toBeUndefined();
  });

  const acc = new Map([['a', ['26_10101@school.kr']], ['b', ['26_10102@school.kr']], ['c', ['26_10203@school.kr']], ['d', ['26_10204@school.kr']], ['t', ['teacher@school.kr']]]);
  const subs = (list: IRawSubmission[]): IWorkSubmission[] => list.map((r) => readSubmission(r, DUE));

  it('반·학번을 파일 이름 없이 정하고, 안 낸 학생과 확인할 것을 나눈다', () => {
    const r = buildWorkPlan(NOGRAPH, '제안서', subs([raw('A', 'submitted', '2026-12-19T00:00:00Z', [word('보고서')]), raw('b', 'submitted', DUE, []), raw('c', 'working'), raw('d', 'reassigned', DUE), raw('t', 'working'), raw('zz', 'submitted', DUE)]), acc, ROSTER, 2026);
    expect(r.plan.items.map((i) => [i.grade, i.cls, toStudentId(i.students[0]), i.fileName, i.reason])).toEqual([[1, 1, '10101', '보고서.docx', 'account']]);
    expect(r.late.map((s) => s.name)).toEqual(['강이루']);
    expect(r.noFile.map((s) => s.name)).toEqual(['고아람']);
    expect(r.missing).toEqual(['10203']);
    expect(r.redo.map((s) => s.name)).toEqual(['노을찬']);
    expect(r.unknown.map((u) => [u.state, u.files])).toEqual([['none', 0], ['in', 0]]);
    expect(Object.keys(r.sent).sort()).toEqual(['10101', '10102']);
  });

  it('명단에 없는 학생이 낸 파일은 버리지 않고 반 미지정으로 두고, 파일 이름에 팀즈 이름을 붙인다', () => {
    const r = buildWorkPlan(NOGRAPH, '제안서', subs([raw('zz', 'submitted', DUE, [word('보고서.hwp'), word('도라온 사진.jpg')])]), acc, ROSTER, 2026, new Map([['zz', '도라온']]));
    expect(r.plan.items.map((i) => [i.fileName, i.grade, i.students.length, i.reason])).toEqual([['보고서_도라온.hwp', undefined, 0, 'none'], ['도라온 사진.jpg', undefined, 0, 'none']]);
    expect(r.unknown).toEqual([{ name: '도라온', state: 'in', files: 2 }]);
    expect(r.sent).toEqual({});
    expect(workChanges({ sent: {} }, r)).toEqual([]);
  });

  it('보낸 뒤 새로 냈거나 다시 낸 학생만 고른다', () => {
    const now = buildWorkPlan(NOGRAPH, '제안서', subs([raw('a', 'submitted', '2026-12-20T00:00:00Z', [word('고침'), word('첨부.pdf')]), raw('b', 'submitted', '2026-12-17T00:00:00Z', [word('그대로')]), raw('c', 'submitted', '2026-12-21T00:00:00Z', [word('새것')])]), acc, ROSTER, 2026);
    const ch = workChanges({ sent: { '10101': '2026-12-17T00:00:00Z', '10102': '2026-12-17T00:00:00Z' } }, now);
    expect(ch.map((c) => [toStudentId(c.student), c.kind, c.items.length])).toEqual([['10101', 'again', 2], ['10203', 'new', 1]]);
  });
});

describe('팀즈 과제에서 가져오기: 저장', () => {
  const HR = [{ grade: 1, cls: 1, teacherName: '한여름', teacherEmail: 't1@school.kr' }];
  const ME = { id: 'me', displayName: '도라온', userPrincipalName: 'me@school.kr' };
  const COLS = ['학번', '이름', '활동명', '제출일시', '담당 교사', '파일 이름', '파일 링크', '활동 설명', '생기부 영역', '비고', '제출 상태'];
  const row = (id: string, file: string, teacher = '도라온', st = '제출', act = '제안서'): string[] => [id, '', act, '', teacher, file, '', '', '', '', st];

  /** 파일·참여기록을 메모리에 둔 가짜 Graph */
  function fake(rows: string[][], over: { [k: string]: unknown } = {}): { g: Graph; rows: string[][]; log: string[] } {
    const log: string[] = [];
    const g = {
      getItemByPath: async (_d: string, p: string) => {
        if (/학년도$/.test(p)) return { id: 'year', name: 'y', webUrl: '', folder: {} };
        return { id: `item:${p.split('/').pop()}`, name: p.split('/').pop(), webUrl: `https://x/${p}`, folder: /\.\w+$/.test(p) ? undefined : {} };
      },
      listChildren: async () => [{ id: 'c101', name: '101(한여름)', webUrl: '', folder: {} }],
      ensureFolder: async (_d: string, p: string) => ({ id: `dir:${p}`, name: p, webUrl: `https://x/${p}` }),
      moveItem: async (_d: string, id: string, _t: string, to: string) => log.push(`move ${id} -> ${to}`),
      upload: async (_d: string, p: string, b: ArrayBuffer) => {
        log.push(`upload ${p.split('/').pop()} ${b.byteLength}`);
        return { id: 'n', name: p.split('/').pop(), webUrl: 'https://x/n' };
      },
      tableColumns: async () => COLS,
      addTableRows: async (_d: string, _i: string, _t: string, r: string[][]) => {
        rows.push(...r);
      },
      setTableCell: async (_d: string, _i: string, _t: string, i: number, c: number, v: string, check: (x: string[]) => boolean) => {
        if (!check(rows[i])) return false;
        rows[i][c] = v;
        return true;
      },
      beginSession: async () => undefined,
      call: async (_m: string, p: string) => {
        if (/\/rows\?/.test(p)) return { value: rows.map((r, index) => ({ index, values: [r.slice()] })) };
        if (/\/content$/.test(p)) {
          log.push('download');
          return new ArrayBuffer(7);
        }
        return {};
      },
      findUser: async () => ({ id: 'u1' }),
      ...over
    };
    return { g: g as unknown as Graph, rows, log };
  }
  const opts = (g: Graph): Parameters<typeof sendWorkChanges>[0] => ({ graph: g, driveId: 'd', rootFolder: '보고서', year: 2026, activity: '제안서', homerooms: HR, me: ME });

  it('파일 내용은 저장할 때 하나씩 받는다', async () => {
    const { g, log } = fake([]);
    const r = buildWorkPlan(g, '제안서', [readSubmission(raw('a', 'submitted', DUE, [word('보고서')]))], new Map([['a', ['26_10101@school.kr']]]), ROSTER, 2026);
    expect(log).toEqual([]);
    const res = await runPlan(r.plan.items, { ...opts(g), onLog: () => undefined });
    expect(res[0].errors).toEqual([]);
    // 이름에 학번이 없으면 학번이 붙는다
    expect(log).toEqual(['download', 'upload 보고서_10101.docx 7']);
  });

  it('고쳐 낸 학생의 예전 파일만 백업 폴더로 옮기고 그 줄을 바꾼다', async () => {
    const { g, rows, log } = fake([row('10101', '옛_10101.docx'), row('10102', '그대로_10102.docx'), row('10101', '남이 올림.docx', '다른이'), row('10101', '다른 활동.docx', '도라온', '제출', '다른 활동')]);
    expect(await retireOld({ ...opts(g), onLog: () => undefined }, HR[0], ['10101'], '2026-12-27 1000')).toBe(1);
    expect(log).toHaveLength(1);
    expect(log[0]).toContain('move item:옛_10101.docx');
    expect(log[0]).toContain('00. 원본 백업/제안서/2026-12-27 1000 도라온 (고쳐 내기 전)/101');
    expect(rows.map((r) => r[10])).toEqual([STATUS_REPLACED, '제출', '제출', '제출']);
    // 예전 판의 앱·API도 이 줄을 세지 않는다
    expect(logKind(STATUS_REPLACED, 'x.docx')).toBe('ignore');
  });

  it('여러 학생 줄이 같은 파일을 쓰면 그 파일은 옮기지 않는다', async () => {
    const { g, log } = fake([row('10101', '모둠.docx'), row('10102', '모둠.docx')]);
    expect(await retireOld({ ...opts(g), onLog: () => undefined }, HR[0], ['10101'])).toBe(0);
    expect(log).toEqual([]);
  });

  it('새 파일을 받지 못하면 예전 파일을 옮기지 않는다', async () => {
    const { g, rows, log } = fake([row('10101', '옛_10101.docx')], {
      call: async () => {
        throw Object.assign(new Error('x'), { status: 404 });
      }
    });
    const now = buildWorkPlan(g, '제안서', [readSubmission(raw('a', 'submitted', '2026-12-20T00:00:00Z', [word('고침')]))], new Map([['a', ['26_10101@school.kr']]]), ROSTER, 2026);
    const ch = workChanges({ sent: { '10101': DUE } }, now);
    const r = await sendWorkChanges(opts(g), ch);
    expect(r.sent).toEqual([]);
    expect(r.errors[0]).toContain('1학년 1반');
    expect(log).toEqual([]);
    expect(rows[0][10]).toBe('제출');
  });

  it('미리 받기는 받은 내용을 그대로 두고 다시 받지 않는다', async () => {
    const load = jest.fn(async () => new ArrayBuffer(3));
    const items = [{ id: 'x', source: '', fileName: 'a', data: new ArrayBuffer(0), load, students: [], reason: 'account' as const }];
    await preload(items);
    await preload(items);
    expect(load).toHaveBeenCalledTimes(1);
    expect(items[0].data.byteLength).toBe(3);
  });

  it('알림만 실패한 반은 파일은 보낸 것으로 본다', () => {
    const base = { grade: 1, cls: 1, uploaded: 1, students: [], notified: false };
    expect(savedOk({ ...base, errors: ['알림 실패: x'] })).toBe(true);
    expect(savedOk({ ...base, errors: ['폴더 만들기 실패: x'] })).toBe(false);
  });
});
