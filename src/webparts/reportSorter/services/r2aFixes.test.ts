import { IStudentDetail } from './myClass';
import { mergePrevious } from './myClassStore';
import { enrollUndoText } from './midYear';
import { checkClubs, checkStudents, clubsForSameYear, clubsInStudentSheet, hasErrors, keptClub, lostClubsText, planSenCarry, putClubsInRecords, readClubs, readStudents, replacedClubs, studentRecords } from './newYear';
import { INyHistory, rollbackTarget } from './newYearApply';
import { IDirStudent, ISaPlan, NameFormat, buildPlan, displayNameOf, licLateText, planCounts, restrictPlan, rosterNameOf, withRosterName } from './studentAccounts';
import { ISaDeps, ISaHistory, ISaRun, SA_LOCK_MS, UPLOAD_HEADERS, accountList, applySaPlan, rollbackSaRun, rollbackTargetRun, unlicensedUpns } from './studentAccountsApply';

// 2회차 점검 R2G(학생·선생님 계정, 학기 중, 새 학년도). 이름·주소는 모두 지어낸 것

const D = 'x.sen.hs.kr';
const clone = <T>(x: T): T => JSON.parse(JSON.stringify(x)) as T;
const E = (status: number, message: string): Error => Object.assign(new Error(message), { status });

interface ISim {
  users: { [id: string]: IDirStudent };
  hist?: ISaHistory;
  fail?: (m: string, p: string, b: { [k: string]: unknown }) => boolean;
  /** 이 요청부터는 창이 닫힌 것처럼 기록도 더 저장되지 않음 */
  dead?: boolean;
  t: number;
}

/** 다시 연결됨(창을 새로 엶) */
function heal(f: ISim): void {
  f.fail = undefined;
  f.dead = false;
}

function depsOf(f: ISim): ISaDeps {
  const call = async (m: string, p: string, b?: unknown): Promise<unknown> => {
    f.t += 1000;
    const body = (b || {}) as { [k: string]: unknown };
    if (f.fail && f.fail(m, p, body)) throw E(503, 'x');
    if (m === 'POST' && p === '/users') {
      const id = `new-${String(body.userPrincipalName)}`;
      f.users[id] = { id, assignedLicenses: [], manager: null, mail: String(body.userPrincipalName), ...(body as object) } as unknown as IDirStudent;
      return { id };
    }
    const mm = /^\/users\/([^/?]+)(\/assignLicense)?/.exec(p);
    const key = mm ? decodeURIComponent(mm[1]) : '';
    const u = f.users[key] || Object.keys(f.users).map((k) => f.users[k]).filter((x) => x.userPrincipalName === key)[0];
    if (!u) throw E(404, 'nf');
    if (mm && mm[2]) {
      const add = (body.addLicenses as { skuId: string }[]).map((l) => ({ skuId: l.skuId }));
      u.assignedLicenses = (u.assignedLicenses || []).filter((l) => (body.removeLicenses as string[]).indexOf(l.skuId) < 0).concat(add);
      return undefined;
    }
    if (m === 'GET') return clone(u);
    if (m === 'DELETE') delete f.users[u.id];
    else Object.assign(u, clone(body));
    return undefined;
  };
  return {
    call: call as ISaDeps['call'],
    loadHistory: async () => (f.hist ? clone(f.hist) : undefined),
    saveHistory: async (h) => {
      if (!f.dead) f.hist = clone(h);
    },
    me: { mail: 'admin@x' },
    test: false,
    now: () => f.t,
    waitMs: [0, 0, 0]
  };
}

// 이 학교 모양([N학년 N반 N번]이름)과 '학번 이름' 모양의 학생 넷
const NAMES = ['이나래', '김마루', '박라온', '최다솜'];
function school(fmt: NameFormat): ISim {
  const users: ISim['users'] = {};
  NAMES.forEach((name, i) => {
    const id = `1010${i + 1}`;
    users[`u${id}`] = {
      id: `u${id}`,
      userPrincipalName: `26_${id}@${D}`,
      mail: `26_${id}@${D}`,
      displayName: displayNameOf(fmt, id, name),
      surname: fmt === 'className' ? '[1학년 1반]' : name.slice(0, 1),
      givenName: fmt === 'className' ? name : name.slice(1),
      department: '1학년 1반',
      accountEnabled: true,
      manager: null,
      usageLocation: 'KR'
    };
  });
  return { users, t: Date.parse('2027-02-25T00:00:00Z') };
}
/** '지금 학생 명단을 채운 양식'에 새 학년·반·번호를 채운 줄. keep이면 '새 계정'(지금 주소)을 그대로 둠 */
function filled(f: ISim, keep: boolean, place = (i: number): string[] => ['2', '3', String(i + 4)]): ReturnType<typeof readStudents>['list'] {
  const up = accountList(Object.keys(f.users).map((k) => f.users[k]), [], {}, [], D).upload;
  const rows = up.map((r, i) => {
    const x = place(i).concat(r.slice(3));
    if (!keep) x[6] = '';
    return x;
  });
  const r = readStudents(withRosterName([UPLOAD_HEADERS.slice(), ...rows]));
  expect(hasErrors(r.issues.concat(checkStudents(r.list)))).toBe(false);
  return r.list;
}
const planOf = (f: ISim, fmt: NameFormat, list: ReturnType<typeof filled>, more: { newSku?: string; year?: number } = {}): ISaPlan =>
  buildPlan({ year: 2027, domain: D, nameFormat: fmt, list, current: [], dir: clone(Object.keys(f.users).map((k) => f.users[k])), groupOf: {}, members: {}, unlicensed: unlicensedUpns(f.hist), ...more });
const look = (f: ISim): string[] => Object.keys(f.users).map((k) => [f.users[k].userPrincipalName.split('@')[0], f.users[k].displayName, f.users[k].surname, f.users[k].department].join('|'));
const work = (p: ISaPlan): number => {
  const c = planCounts(p);
  return c.create + c.rename + c.profile + c.license + c.manager;
};
const run = (f: ISim, p: ISaPlan, trial?: boolean): Promise<ISaRun> => applySaPlan(depsOf(f), p, { resetPassword: false }, trial);

describe('R2G-1 같은 엑셀로 다시 눌러도 이미 바꾼 학생이 지난 학년·반·번호로 돌아가지 않음', () => {
  const FORMS: NameFormat[] = ['className', 'idName', 'name'];
  FORMS.forEach((fmt) =>
    [false, true].forEach((keep) => {
      const at = `${fmt} · ${keep ? '주소 그대로' : '주소 바꿈'}`;
      /** 다 바뀐 모습(주소를 그대로 두면 주소·표시 이름 속 학번도 그대로) */
      const want = NAMES.map((n, i) => {
        const id = keep && fmt === 'idName' ? `1010${i + 1}` : `2030${i + 4}`;
        return [keep ? `26_1010${i + 1}` : `27_2030${i + 4}`, displayNameOf(fmt, id, n), fmt === 'className' ? '[2학년 3반]' : n.slice(0, 1), '2학년 3반'].join('|');
      });

      it(`${at}: 한 명 먼저 → 모두 → 한 번 더`, async () => {
        const f = school(fmt);
        const list = filled(f, keep);
        await run(f, restrictPlan(planOf(f, fmt, list), '20304'), true);
        expect(look(f)[0]).toBe(want[0]);
        const p2 = planOf(f, fmt, list);
        expect((p2.profiles || []).filter((x) => x.id === '20304')).toEqual([]);
        expect(planCounts(p2).rename + planCounts(p2).profile).toBeGreaterThan(0);
        await run(f, p2);
        expect(look(f)).toEqual(want);
        expect(work(planOf(f, fmt, list))).toBe(0);
        await run(f, planOf(f, fmt, list));
        expect(look(f)).toEqual(want);
      });

      it(`${at}: 일부 실패 → 다시 읽어 남은 것만, 그사이 성공한 학생은 그대로`, async () => {
        const f = school(fmt);
        const list = filled(f, keep);
        f.fail = (m, p) => m === 'PATCH' && /u1010[23]/.test(p);
        const r = await run(f, planOf(f, fmt, list));
        expect(r.status).toBe('failed');
        f.fail = undefined;
        const p2 = planOf(f, fmt, list);
        const ids = p2.students.filter((s) => s.action === 'rename').map((s) => s.id).concat((p2.profiles || []).map((x) => x.id));
        expect(ids.filter((x) => x === '20304' || x === '20307')).toEqual([]);
        expect(ids.filter((x) => x === '20305' || x === '20306').length).toBeGreaterThan(0);
        await run(f, p2);
        expect(look(f)).toEqual(want);
        expect(work(planOf(f, fmt, list))).toBe(0);
      });

      it(`${at}: 주소만 바뀌고 성(계정 정보)이 실패해도 다시 하면 새 반으로`, async () => {
        const f = school(fmt);
        const list = filled(f, keep);
        f.fail = (m, _p, b) => m === 'PATCH' && 'surname' in b;
        await run(f, planOf(f, fmt, list));
        f.fail = undefined;
        await run(f, planOf(f, fmt, list));
        expect(look(f)).toEqual(want);
        expect(work(planOf(f, fmt, list))).toBe(0);
      });

      it(`${at}: 하는 중에 창을 닫고 새로 열어 다시`, async () => {
        const f = school(fmt);
        const list = filled(f, keep);
        let n = 0;
        f.fail = (m) => {
          if (m === 'PATCH' && ++n > 2) f.dead = true;
          return !!f.dead;
        };
        await run(f, planOf(f, fmt, list));
        heal(f);
        expect((f.hist as ISaHistory).runs[0].status).toBe('running');
        f.t += SA_LOCK_MS + 1000;
        await run(f, planOf(f, fmt, list));
        expect(look(f)).toEqual(want);
        expect(work(planOf(f, fmt, list))).toBe(0);
      });

      it(`${at}: 되돌리기 → 처음 값, 다시 바꾸기 → 새 값`, async () => {
        const f = school(fmt);
        const list = filled(f, keep);
        const first = look(f);
        await run(f, restrictPlan(planOf(f, fmt, list), '20304'), true);
        const mid = look(f);
        await run(f, planOf(f, fmt, list));
        const back = async (): Promise<void> => {
          const r = rollbackTargetRun(f.hist, f.t) as ISaRun;
          const out = await rollbackSaRun(depsOf(f), r.at, { deleteCreated: true });
          expect(out.rolledBackAt).toBeTruthy();
        };
        // '모두 바꾸기'만 되돌리면 먼저 해 본 학생은 새 값 그대로이고 다시 할 일에도 없음
        await back();
        expect(look(f)).toEqual(mid);
        expect((planOf(f, fmt, list).profiles || []).filter((x) => x.id === '20304')).toEqual([]);
        await back();
        expect(look(f)).toEqual(first);
        await run(f, planOf(f, fmt, list));
        expect(look(f)).toEqual(want);
        expect(work(planOf(f, fmt, list))).toBe(0);
      });
    })
  );

  it('먼저 주소를 그대로 두고 바꾼 뒤, 새 계정 칸을 비워 주소도 바꾸면 옛 반으로 돌아가지 않음', async () => {
    const f = school('className');
    const a = filled(f, true);
    const b = filled(f, false);
    await run(f, planOf(f, 'className', a));
    const p = planOf(f, 'className', b);
    expect(p.students.map((s) => s.action)).toEqual(['rename', 'rename', 'rename', 'rename']);
    expect(p.students[0].toDisplay).toBe('[2학년 3반 4번]이나래');
    await run(f, p);
    expect(look(f)[0]).toBe('27_20304|[2학년 3반 4번]이나래|[2학년 3반]|2학년 3반');
    expect(work(planOf(f, 'className', b))).toBe(0);
  });

  it('반 편성이 바뀌어 학년·반·번호를 고쳐 다시 올리면 마지막 반으로(지난 계정 칸은 처음 받은 그대로)', async () => {
    const f = school('className');
    const next = filled(f, true, (i) => ['2', '5', String(i + 1)]);
    await run(f, planOf(f, 'className', filled(f, true)));
    await run(f, planOf(f, 'className', next));
    expect(look(f)[0]).toBe('26_10101|[2학년 5반 1번]이나래|[2학년 5반]|2학년 5반');
    expect(work(planOf(f, 'className', next))).toBe(0);
  });

  it('새 학번·새 반으로 선생님이 적은 값은 그대로 바꿈', async () => {
    const f = school('className');
    const list = filled(f, false);
    await run(f, planOf(f, 'className', list));
    list[0].raw = { ...list[0].raw };
    const key = Object.keys(list[0].raw).filter((k) => /표시/.test(k))[0];
    list[0].raw[key] = '20304 이나래';
    const p = planOf(f, 'className', list);
    expect((p.profiles || []).map((x) => [x.id, x.after.displayName])).toEqual([['20304', '20304 이나래']]);
  });
});

describe('R2G-5 표시 이름이 영문뿐이고 성·이름이 빈 학생', () => {
  it('표시 이름의 영문 이름으로 읽음', () => {
    expect(rosterNameOf('', '', '10101 Anna Kim')).toBe('Anna Kim');
    expect(rosterNameOf('', '', 'Anna Kim(휴학)')).toBe('Anna Kim(휴학)');
    expect(rosterNameOf('', '', '[1학년 1반 2번]Anna Kim')).toBe('Anna Kim');
    expect(rosterNameOf('Kim', 'Anna', '10101 Anna Kim')).toBe('Anna');
  });
  it('학번만 적은 표시 이름은 이름이 아님', () => {
    expect(rosterNameOf('', '', '10101')).toBe('');
    expect(rosterNameOf('', '', '10101 -')).toBe('');
  });
  it('받은 양식을 채워 올리면 막히지 않고 주소·표시 이름이 바뀜', async () => {
    const f = school('idName');
    Object.assign(f.users.u10101, { displayName: '10101 Anna Kim', surname: '', givenName: '' });
    const list = filled(f, false);
    expect(list[0].name).toBe('Anna Kim');
    await run(f, planOf(f, 'idName', list));
    expect(f.users.u10101).toMatchObject({ userPrincipalName: `27_20304@${D}`, displayName: '20304 Anna Kim' });
    expect(work(planOf(f, 'idName', list))).toBe(0);
  });
});

describe('R2G-6 새 계정을 만들다 라이선스만 빠진 학생', () => {
  const rows = [UPLOAD_HEADERS.slice()].concat(['1', '2', '3'].map((n, i) => ['1', '1', n, '', '', ['새가온', '새나래', '새다솜'][i]].concat(new Array(12).fill(''))));
  const list = readStudents(withRosterName(rows)).list;
  const empty = (): ISim => ({ users: {}, t: Date.parse('2027-02-25T00:00:00Z') });
  const go = (f: ISim, sku?: string): Promise<ISaRun> => applySaPlan(depsOf(f), planOf(f, 'name', list, { newSku: sku }), { password: 'Abcd1234!', resetPassword: false, skuId: sku, usageLocation: 'KR' });
  const lic = (f: ISim): number[] => Object.keys(f.users).map((k) => (f.users[k].assignedLicenses || []).length);

  it('라이선스만 실패 → 다시 미리 보면 알리고, 고른 라이선스를 이어서 넣음', async () => {
    const f = empty();
    f.fail = (m, p) => /assignLicense/.test(p) && /10102/.test(decodeURIComponent(p));
    await go(f, 's1');
    f.fail = undefined;
    expect(lic(f)).toEqual([1, 0, 1]);
    // 라이선스를 고르지 않으면 알리기만
    const seen = planOf(f, 'name', list);
    expect([seen.licLate, seen.licenses]).toEqual([[{ id: '10102', name: '새나래' }], []]);
    expect(licLateText(seen.licLate || [], false)).toContain('1명(10102 새나래)은 라이선스가 없습니다');
    const p = planOf(f, 'name', list, { newSku: 's1' });
    expect(p.licenses.map((l) => [l.id, l.add, l.remove])).toEqual([['10102', ['s1'], []]]);
    await go(f, 's1');
    expect(lic(f)).toEqual([1, 1, 1]);
    expect(work(planOf(f, 'name', list, { newSku: 's1' }))).toBe(0);
  });
  it('만드는 중 창이 닫힘 → 이어서 만들고 라이선스도 넣음', async () => {
    const f = empty();
    f.fail = (m, p) => {
      if (/assignLicense/.test(p)) f.dead = true;
      return !!f.dead;
    };
    await go(f, 's1');
    heal(f);
    expect(lic(f).length).toBeGreaterThan(0);
    f.t += SA_LOCK_MS + 1000;
    await go(f, 's1');
    expect(lic(f)).toEqual([1, 1, 1]);
  });
  it("처음부터 '넣지 않음'으로 만든 학생(그룹으로 주는 학교)·되돌린 실행은 알리지 않음", async () => {
    const f = empty();
    await go(f);
    expect(unlicensedUpns(f.hist)).toEqual([]);
    expect(planOf(f, 'name', list, { newSku: 's1' }).licenses).toEqual([]);
    const g = empty();
    g.fail = (m, p) => /assignLicense/.test(p);
    await go(g, 's1');
    expect(unlicensedUpns(g.hist)).toHaveLength(3);
    g.fail = undefined;
    await rollbackSaRun(depsOf(g), (g.hist as ISaHistory).runs[0].at, { deleteCreated: true });
    expect(unlicensedUpns(g.hist)).toEqual([]);
  });
});

describe('R2G-2 같은 학년도 명단 다시 올리기: 번호·반이 바뀐 학생의 동아리', () => {
  const H = ['학번', '학년', '반', '번호', '이름', 'MS 계정', '센스쿨 계정', '동아리', '비고'];
  const cur = [
    H,
    ['20105', '2', '1', '5', '가나다', `27_20105@${D}`, 'sen5', '축구부', ''],
    ['20106', '2', '1', '6', '라마바', `27_20106@${D}`, 'sen6', '미술부', ''],
    ['20201', '2', '2', '1', '사아자', `27_20201@${D}`, 'sen7', '과학반', ''],
    ['20202', '2', '2', '2', '전출생', `27_20202@${D}`, 'sen8', '과학반', '']
  ];
  const up = (rows: string[][]): ReturnType<typeof readStudents>['list'] => readStudents([H, ...rows]).list;
  const records = (list: ReturnType<typeof up>): string[] => {
    const sen = planSenCarry(cur, list, true);
    return studentRecords(list, clubsForSameYear(cur, list).keep, sen.senOf, sen.formalOf, sen.nameOf).map((r) => `${r.known.id} ${r.known.sen} ${r.known.club || ''}`);
  };
  it('번호·반이 바뀌어도 센스쿨 계정과 함께 동아리도 따라감(옛 번호를 받은 다른 학생에게는 가지 않음)', () => {
    const list = up([
      ['20105', '2', '1', '5', '라마바', `27_20106@${D}`, '', '', ''],
      ['20107', '2', '1', '7', '가나다', `27_20105@${D}`, '', '', ''],
      ['20301', '2', '3', '1', '사아자', `27_20201@${D}`, '', '', '']
    ]);
    expect(records(list)).toEqual(['20105 sen6 미술부', '20107 sen5 축구부', '20301 sen7 과학반']);
    // 새 명단에 없는 전출생은 알리지 않음
    expect(clubsForSameYear(cur, list).lost).toEqual([]);
  });
  it('올린 동아리 값이 있으면 그 값, 바뀐 학생으로 셈', () => {
    const list = up([['20107', '2', '1', '7', '가나다', `27_20105@${D}`, '', '독서부', '']]);
    const keep = clubsForSameYear(cur, list).keep;
    expect(studentRecords(list, keep)[0].known.club).toBe('독서부');
    expect(replacedClubs(studentRecords(list, keep), keep)).toEqual(['20107']);
  });
  it('같은 학생인지 알 수 없으면(MS 계정·지난 학번 없음) 비우고 지금 학번을 알림', () => {
    const list = up([['20107', '2', '1', '7', '가나다', '', '', '', ''], ['20106', '2', '1', '6', '라마바', '', '', '', '']]);
    const c = clubsForSameYear(cur, list);
    expect(c.lost).toEqual(['20105']);
    expect(keptClub(c.keep, '20107', '가나다')).toBe('');
    expect(lostClubsText(c.lost)).toContain('1명(지금 학번 20105)');
    expect(lostClubsText([])).toBeUndefined();
  });
  it('번호가 그대로면 예전과 같음', () => {
    const list = up([['20105', '2', '1', '5', '가나다', '', '', '', '']]);
    expect(clubsForSameYear(cur, list)).toEqual({ keep: clubsInStudentSheet(cur), lost: [] });
  });
});

describe('R2G-3 번호가 바뀐 학생의 담임 비고·전화·상담 기록', () => {
  const s = (id: string, name: string, more: Partial<IStudentDetail> = {}): IStudentDetail => ({ id, grade: 2, cls: 1, num: Number(id.slice(3)), name, ...more });
  const talk = { date: '2027-04-01', id: '20105', name: '가나다', kind: '진로', text: 'x', by: '담임' };
  it('같은 반에 그 이름이 한 명뿐이면 새 번호로 이어받음', () => {
    const m = mergePrevious([s('20105', '라마바'), s('20107', '가나다', { birth: '2010.01.01.' })], { students: [s('20105', '가나다', { birth: '2010.01.01.', phone: '010-1', note: '담임메모' })], counsels: [talk] });
    expect(m.students.map((x) => [x.id, x.name, x.phone, x.note])).toEqual([['20105', '라마바', undefined, undefined], ['20107', '가나다', '010-1', '담임메모']]);
    expect(m.counsels).toEqual([{ ...talk, id: '20107' }]);
    expect([m.dropped, m.renamed, m.lost]).toEqual([0, 0, 0]);
  });
  it('동명이인이거나 생년월일이 다르면 이어받지 않고 수를 셈', () => {
    const two = mergePrevious([s('20107', '가나다'), s('20108', '가나다')], { students: [s('20105', '가나다', { note: '메모' })], counsels: [talk] });
    expect([two.students.map((x) => x.note), two.counsels, two.lost]).toEqual([[undefined, undefined], [talk], 1]);
    const other = mergePrevious([s('20107', '가나다', { birth: '2010.01.01.' })], { students: [s('20105', '가나다', { birth: '2010.02.02.', note: '메모' })], counsels: [] });
    expect([other.students[0].note, other.lost]).toEqual([undefined, 1]);
  });
  it("담임이 '빠짐'으로 정한 줄은 예전처럼 그대로 남김", () => {
    const m = mergePrevious([s('20107', '가나다')], { students: [s('20105', '가나다', { mark: '빠짐', note: '메모' })], counsels: [] });
    expect(m.students.map((x) => [x.id, x.mark, x.note])).toEqual([['20105', '빠짐', '메모'], ['20107', undefined, undefined]]);
  });
});

describe('R2G-4 수강과 센스쿨 계정을 함께 저장했을 때 되돌리기 안내', () => {
  const b = (id: string): INyHistory['backups'] => [{ kind: 'roster', driveId: 'd', id, name: `${id}.xlsx`, webUrl: '', target: { driveId: 'd', id: 'r', name: 'r', webUrl: '' } }];
  const h = (at: string, part: string, id: string): INyHistory => ({ at, by: 'a', year: 2027, parts: [part], backups: b(id), status: 'done' }) as INyHistory;
  it('단추는 가장 최근(센스쿨 계정) 하나만 되돌리므로 수강은 보관본을 안내', () => {
    expect((rollbackTarget([h('2027-03-10T01:01:00Z', '센스쿨 계정', 'b2'), h('2027-03-10T01:00:00Z', '수업(수강)', 'b1')]) as INyHistory).parts).toEqual(['센스쿨 계정']);
    const t = enrollUndoText('b1.xlsx', true);
    expect(t).toContain('보관 › b1.xlsx');
    expect(t).toContain('센스쿨 계정만 되돌립니다');
    expect(enrollUndoText('b1.xlsx', false)).toMatch(/^되돌리려면 .*'바꾸기 전으로 되돌리기'를 누릅니다/);
  });
});

describe('R2G-7 동아리 편성의 정식 이름·영문 대소문자', () => {
  const st = readStudents([['학번', '이름', 'MS 계정', '비고'], ['10101', '메이플', '', '정식 이름: MAPLE TESTNAME'], ['10102', 'kim ana', '', ''], ['10103', '도토리', '', '']]).list;
  const cl = readClubs([['학번', '이름', '동아리명'], ['10101', 'MAPLE TESTNAME', '미술부'], ['10102', 'KIM ANA', '미술부']]).list;
  it('실제로 넣을 수 있는 학생은 막지 않음', () => {
    expect(hasErrors(checkClubs(cl, st))).toBe(false);
    expect(putClubsInRecords(studentRecords(st), cl.map((c) => [c.id, c.name, c.club]))).toEqual({ put: 2, missing: [] });
  });
  it('정식 이름이 지금 학생 시트에만 있어도 막지 않고, 정말 다른 이름은 막음', () => {
    const c = readClubs([['학번', '이름', '동아리명'], ['10103', 'ACORN TESTNAME', '미술부']]).list;
    expect(hasErrors(checkClubs(c, st))).toBe(true);
    expect(hasErrors(checkClubs(c, st, undefined, undefined, (s) => (s.id === '10103' ? 'ACORN TESTNAME' : '')))).toBe(false);
  });
});
