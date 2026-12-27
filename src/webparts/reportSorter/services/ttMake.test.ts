jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import { DEFAULT_CONFIG, DEFAULT_FEATURE, TT_MAKE_LIVE, featureState, isTtManager, notYetLive, ttManagers } from './config';
import { pickRoles } from './adminRecord';
import { roleRows } from './roles';
import { setAppEnv } from './env';
import { sheetToRows, loadWorkbook } from './excelSplit';
import { ISchedule, parseSchedule } from './schedule';
import { buildHoursBook, buildPlanBook, readHoursBook, readHoursRows, withJobs } from './ttBook';
import { demoDouble, demoDraft } from './ttDemo';
import { ITtDraft, ITtJob, ITtPlan, allSlots, auditPlan, blockAt, checkMove, classLoads, clsKey, draftFromSchedule, draftSum, emptyDraft, idleOf, isBlank, isJoin, movePlan, pairsOf, parseRange, precheck, rangeText, readDraft, shrinkLoss, slotsText, staffOf, teacherHours, teacherSeats, teachersOf, whyMissed, withClasses, withPeriods } from './ttMake';
import { runInline, runTt } from './ttRun';
import { TtSolver } from './ttSolve';

/** 앱의 검사(auditPlan)와 따로, 가장 단순하게 다시 세는 겹침 검사: 선생님·칸마다 몇 곳, 반·칸마다 몇 수업 */
function overlaps(d: ITtDraft, p: ITtPlan): string[] {
  const seen: { [k: string]: number } = {};
  const put = (k: string): void => {
    seen[k] = (seen[k] || 0) + 1;
  };
  // 합반은 맡은 반 모두에 같은 칸이 있어야 하고, 선생님 자리는 한 번만 센다
  Object.keys(p.cells).forEach((c) => Object.keys(p.cells[c]).forEach((s) => {
    const j = d.jobs.find((x) => x.id === p.cells[c][s])!;
    const lead = !j.join || c === clsKey(j.g, j.cls[0]);
    if (lead) put(`${j.t} ${s}`);
    if (j.join) j.cls.forEach((k) => (p.cells[clsKey(j.g, k)] || {})[s] !== j.id && (seen[`합반 갈라짐 ${j.t} ${c} ${s}`] = 2));
    put(`${c} ${s}`);
  }));
  Object.keys(p.blocks).forEach((k) => {
    const g = Number(k.charAt(0));
    p.blocks[k].forEach((s) => {
      for (let c = 1; c <= d.classes[g]; c++) put(`${clsKey(g, c)} ${s}`);
      d.jobs.filter((j) => j.g === g && j.blk.indexOf(k.slice(1)) >= 0).forEach((j) => put(`${j.t} ${s}`));
    });
  });
  d.fixed.forEach((f) => f.grades.forEach((g) => {
    for (let c = 1; c <= d.classes[g]; c++) put(`${clsKey(g, c)} ${f.day}-${f.period}`);
  }));
  Object.keys(d.no).forEach((t) => d.no[t].forEach((s) => put(`${t} ${s}`)));
  return Object.keys(seen).filter((k) => seen[k] > 1);
}
/** 시계 없이 정한 횟수만 돌린다(시험이 컴퓨터 빠르기에 흔들리지 않게) */
function solve(d: ITtDraft, turns: number, seed: number): ITtPlan {
  const s = new TtSolver(d, turns, seed);
  let t = 0;
  while (!s.step(1, () => t++).done);
  return s.plan('2026-12-25');
}

const fit = demoDraft(true);
const over = demoDraft(false);
let plan: ITtPlan;
let planOver: ITtPlan;
beforeAll(() => {
  plan = solve(fit, 1600, 3);
  planOver = solve(over, 700, 5);
});

describe('시간표 짜기: 자료', () => {
  it('지어낸 학교는 60명·30개 반·900시간이고 반마다 32칸이 꼭 맞는다', () => {
    expect(teachersOf(fit).length).toBe(60);
    expect(teachersOf(fit).reduce((a, t) => a + teacherHours(fit, t), 0)).toBe(900);
    expect(classLoads(fit).every((x) => x.have === 32 && x.need === 32)).toBe(true);
    expect(allSlots(fit).length).toBe(32);
  });
  it('짜기 전에 셈으로 알 수 있는 문제를 알려 준다', () => {
    expect(precheck(fit)).toEqual([]);
    expect(precheck(emptyDraft())[0].stop).toBe(true);
    expect(precheck(over).map((x) => x.t)).toEqual(['방마루']);
    expect(precheck(over)[0].text).toContain('16시간인데');
    const many = { ...fit, no: { ...fit.no, 강가람: allSlots(fit).slice(0, 20) } };
    expect(precheck(many).some((x) => x.t === '강가람' && /하루 최대/.test(x.text))).toBe(true);
    expect(precheck({ ...fit, jobs: fit.jobs.map((j, i) => (i ? j : { ...j, sub: '' })) }).some((x) => x.stop)).toBe(true);
    // 묶음이 넣을 칸보다 많으면 짜지 않는다
    expect(precheck({ ...fit, periods: [3, 3, 6, 3, 3] }).some((x) => x.stop && /묶음/.test(x.text))).toBe(true);
  });
  it('반 적기와 칸 글', () => {
    expect(rangeText([5, 1, 2, 3])).toBe('1~3, 5');
    expect(parseRange('1~3, 5반')).toEqual([1, 2, 3, 5]);
    expect(parseRange('가')).toBeUndefined();
    expect(slotsText(fit, ['0-1', '1-1', '2-1', '3-1', '4-1'])).toBe('매일 1교시');
    expect(slotsText(fit, ['2-1', '2-2', '4-3'])).toBe('수 1~2교시, 금 3교시');
    expect(slotsText(fit, ['4-1', '4-2', '4-3', '4-4', '4-5'])).toBe('금 하루 종일');
  });
  it('시수나 조건을 바꾸면 지문이 달라지고, 순서만 바뀌면 같다', () => {
    expect(draftSum({ ...fit, jobs: fit.jobs.slice().reverse(), plan })).toBe(draftSum(fit));
    expect(draftSum({ ...fit, rules: { ...fit.rules, maxDay: 4 } })).not.toBe(draftSum(fit));
  });
  it('저장한 파일이 깨졌으면 초안으로 읽지 않는다', () => {
    expect(readDraft({ a: 1 })).toBeUndefined();
    expect(readDraft(JSON.parse(JSON.stringify({ ...fit, plan })))!.plan!.sum).toBe(plan.sum);
  });
});

describe('시간표 짜기: 자동으로 짜기', () => {
  it('우리 학교 크기를 겹침 없이 짠다', () => {
    const a = auditPlan(fit, plan);
    expect(overlaps(fit, plan)).toEqual([]);
    expect([a.clash, a.no, a.cls, a.count]).toEqual([[], [], [], []]);
    expect(a.total).toBe(900);
    expect(a.placed).toBeGreaterThanOrEqual(897);
    expect(a.placed + plan.miss.reduce((x, m) => x + m.n, 0)).toBe(900);
  });
  it('다 들어갈 수 없는 시수면 겹치게 넣지 않고 까닭과 함께 남긴다', () => {
    const a = auditPlan(over, planOver);
    expect(overlaps(over, planOver)).toEqual([]);
    expect([a.clash, a.no, a.cls, a.count]).toEqual([[], [], [], []]);
    const mine = planOver.miss.filter((m) => over.jobs.find((j) => j.id === m.job)!.t === '방마루');
    expect(mine.length).toBeGreaterThan(0);
    expect(whyMissed(over, planOver, mine[0])).toContain('한 반을 다른 분께 넘기면');
  });
  it('반 시간이 칸보다 많거나 모자라도 멈추지 않는다', () => {
    const small: ITtDraft = {
      ...emptyDraft(),
      classes: { 1: 2 },
      periods: [2, 2, 2, 2, 2],
      jobs: [
        { id: 'a', t: '가', sub: '국어', g: 1, cls: [1, 2], blk: [], h: 5 },
        { id: 'b', t: '나', sub: '수학', g: 1, cls: [1], blk: [], h: 7 },
        { id: 'c', t: '다', sub: '영어', g: 1, cls: [2], blk: [], h: 2 },
        { id: 'z', t: '라', sub: '미정', g: 1, cls: [], blk: [], h: 2 }
      ]
    };
    const p = solve(small, 60, 1);
    const a = auditPlan(small, p);
    expect(overlaps(small, p)).toEqual([]);
    expect(a.count).toEqual([]);
    expect(p.miss.reduce((x, m) => x + m.n, 0)).toBe(2);
    expect(whyMissed(small, p, p.miss[0])).toContain('시수를 줄여');
  });
  it('풀 수 없는 자료면 짜는 중에 멈춰 있지 않고 실패로 끝난다', async () => {
    const bad: ITtDraft = { ...fit, periods: [2, 2, 0, 2, 2], fixed: [] };
    expect(precheck(bad).some((x) => x.stop)).toBe(true);
    await expect(runTt(bad, 1000, 1, () => undefined).result).rejects.toThrow('시간표를 짜지 못했습니다');
  });
  it('일꾼 없이 나눠 돌려도 끝나고, 멈추면 그때까지의 결과를 준다', async () => {
    const got = await new Promise<ITtPlan>((resolve) => {
      const stop = runInline(fit, 60000, 1, (o) => {
        if (o.done) resolve(o.plan!);
        else stop();
      });
    });
    // 막 멈춰도 반마다 한 칸에 한 수업이고, 시수가 새거나 늘지 않는다
    expect([auditPlan(fit, got).cls, auditPlan(fit, got).count]).toEqual([[], []]);
    expect(Object.keys(got.cells).length).toBe(30);
  });
});

describe('시간표 짜기: 손으로 고치기', () => {
  it('바꿀 수 있다고 한 칸은 바꿔도 겹치지 않고, 안 된다고 한 칸은 까닭이 있다', () => {
    let n = 0;
    let chained = 0;
    ['1-1', '2-3', '3-10'].forEach((ck) => {
      const [g, c] = ck.split('-').map(Number);
      Object.keys(plan.cells[ck]).slice(0, 4).forEach((slot) => {
        allSlots(fit).forEach((to) => {
          if (to === slot) return;
          const m = checkMove(fit, plan, { g, c, slot }, to);
          if (m.kind === 'no') {
            expect(m.why).toBeTruthy();
            return;
          }
          const next = m.plan!;
          if (m.also && m.also.length) chained++;
          expect(overlaps(fit, next)).toEqual([]);
          expect(auditPlan(fit, next).count).toEqual([]);
          expect(next.edited).toBe(1);
          n++;
        });
      });
    });
    expect(n).toBeGreaterThan(20);
    // 다른 반까지 함께 바꿔 겹침을 없앤 것도 있다
    expect(chained).toBeGreaterThan(0);
  });
  it('묶음을 옮기면 그 학년 모든 반이 함께 움직인다', () => {
    let n = 0;
    Object.keys(plan.blocks).forEach((k) => plan.blocks[k].forEach((from) => allSlots(fit).forEach((to) => {
      const g = Number(k.charAt(0));
      const next = to === from ? undefined : movePlan(fit, plan, { g, c: 1, slot: from }, to);
      if (!next) return;
      n++;
      expect(blockAt(next, g, to)).toBe(k.slice(1));
      expect(overlaps(fit, next)).toEqual([]);
      expect(auditPlan(fit, next).count).toEqual([]);
      // 원래 것은 그대로(되돌리기)
      expect(blockAt(plan, g, from)).toBe(k.slice(1));
    })));
    expect(n).toBeGreaterThan(0);
  });
  it('못 넣은 수업을 빈 칸에 넣는다', () => {
    // 넣을 자리가 꼭 있게, 들어 있던 수업 하나를 빼서 못 넣은 것으로 둔다
    const from: ITtPlan = JSON.parse(JSON.stringify(planOver));
    const to = Object.keys(from.cells['1-1'])[0];
    const m = { job: from.cells['1-1'][to], c: 1, n: 1 };
    delete from.cells['1-1'][to];
    from.miss.push(m);
    const next = movePlan(over, from, { g: 1, c: 1, miss: m.job }, to)!;
    const sum = (p: ITtPlan): number => p.miss.reduce((a, x) => a + x.n, 0);
    expect(sum(next)).toBe(sum(from) - 1);
    expect(overlaps(over, next)).toEqual([]);
    expect(auditPlan(over, next).count).toEqual([]);
  });
});

describe('시간표 짜기: 이어서 하는 수업과 합반', () => {
  const dbl = demoDouble();
  let p: ITtPlan;
  beforeAll(() => {
    p = solve(dbl, 2600, 3);
  });
  /** 그 수업을 이어서 하는 두 시간이 몇 번인지 단순하게 센다. 점심(4교시 뒤)을 사이에 둔 것은 세지 않는다 */
  const pairs = (l: string[]): number => l.filter((s) => l.indexOf(`${s.split('-')[0]}-${Number(s.split('-')[1]) + 1}`) >= 0 && s.split('-')[1] !== '4').length;
  const slotsOf = (q: ITtPlan, j: ITtJob, c: number): string[] => Object.keys(q.cells[clsKey(j.g, c)]).filter((s) => q.cells[clsKey(j.g, c)][s] === j.id);
  const joint = dbl.jobs.filter((j) => isJoin(j));
  const twos = dbl.jobs.filter((j) => pairsOf(j) && !j.blk.length);

  it('합반은 두 반이 같은 시간에, 선생님 시수는 한 번만 센다', () => {
    expect(joint.length).toBeGreaterThan(5);
    const t = teachersOf(dbl).reduce((a, x) => a + teacherHours(dbl, x), 0);
    expect(t).toBe(900 - joint.reduce((a, j) => a + j.h * (j.cls.length - 1), 0));
    expect(overlaps(dbl, p)).toEqual([]);
    const a = auditPlan(dbl, p);
    expect([a.clash, a.no, a.cls, a.count]).toEqual([[], [], [], []]);
    expect(a.total).toBe(t);
    expect(a.placed).toBeGreaterThanOrEqual(t - 3);
    expect(a.placed + p.miss.reduce((x, m) => x + m.n, 0)).toBe(t);
  });
  it('이어서 하는 수업은 붙어 있고 점심을 사이에 두지 않는다', () => {
    let want = 0;
    let got = 0;
    twos.forEach((j) => j.cls.forEach((c) => {
      want++;
      if (pairs(slotsOf(p, j, c)) === 1) got++;
    }));
    expect(want).toBeGreaterThanOrEqual(20);
    expect(got).toBeGreaterThanOrEqual(want - 2);
    expect(pairs(p.blocks['2B'])).toBe(1);
  });
  it('손으로 옮기면 이어서 하는 두 시간과 합반이 함께 움직인다', () => {
    let two = 0;
    let both = 0;
    const tryAll = (j: ITtJob, c: number): void => {
      const at = slotsOf(p, j, c);
      allSlots(dbl).forEach((to) => {
        const m = at.length && at.indexOf(to) < 0 ? checkMove(dbl, p, { g: j.g, c, slot: at[0] }, to) : undefined;
        if (!m || m.kind === 'no') {
          if (m) expect(m.why).toBeTruthy();
          return;
        }
        expect(overlaps(dbl, m.plan!)).toEqual([]);
        expect(auditPlan(dbl, m.plan!).count).toEqual([]);
        if (pairsOf(j)) {
          expect(m.at!.length).toBe(2);
          expect(pairs(slotsOf(m.plan!, j, c))).toBe(1);
          two++;
        }
        if (isJoin(j)) both++;
      });
    };
    twos.filter((j) => pairs(slotsOf(p, j, j.cls[0])) === 1 && j.h === 2).slice(0, 6).forEach((j) => tryAll(j, j.cls[0]));
    joint.slice(0, 8).forEach((j) => tryAll(j, j.cls[1]));
    expect(two).toBeGreaterThan(0);
    expect(both).toBeGreaterThan(0);
  });
  it('못 넣은 합반은 두 반에 함께 넣는다', () => {
    const j = joint[0];
    const s = slotsOf(p, j, j.cls[0])[0];
    const cut: ITtPlan = JSON.parse(JSON.stringify(p));
    j.cls.forEach((c) => delete cut.cells[clsKey(j.g, c)][s]);
    cut.miss.push({ job: j.id, c: j.cls[0], n: 1 });
    expect(auditPlan(dbl, cut).count).toEqual([]);
    const m = checkMove(dbl, cut, { g: j.g, c: j.cls[0], miss: j.id }, s);
    expect(m.kind).not.toBe('no');
    j.cls.forEach((c) => expect(m.plan!.cells[clsKey(j.g, c)][s]).toBe(j.id));
    expect(m.plan!.miss.filter((x) => x.job === j.id)).toEqual([]);
  });
  it('한 반만 빠진 합반은 겹침 검사에 걸린다', () => {
    const j = joint[0];
    const s = slotsOf(p, j, j.cls[0])[0];
    const cut: ITtPlan = JSON.parse(JSON.stringify(p));
    delete cut.cells[clsKey(j.g, j.cls[1])][s];
    const a = auditPlan(dbl, cut);
    expect(a.cls.length + a.count.length).toBeGreaterThan(0);
  });
  it('받은 시간표에서 다시 채우면 합반을 저절로 묶고 이어서를 표시한다', async () => {
    const wb = await loadWorkbook('a.xlsx', await buildPlanBook(dbl, p, '지어낸 시간표'));
    const r = draftFromSchedule(parseSchedule(wb.worksheets.map((w) => ({ name: w.name, rows: sheetToRows(w) }))), { no: dbl.no, rules: dbl.rules });
    const lost = p.miss.reduce((a, m) => a + m.n, 0);
    const sum = (d: ITtDraft): number => teachersOf(d).reduce((a, t) => a + teacherHours(d, t), 0);
    expect(sum(r.draft)).toBe(sum(dbl) - lost);
    const key = (j: ITtJob): string => [j.t, j.g, j.sub, j.cls.join()].join('|');
    if (!lost) expect(r.draft.jobs.filter((j) => isJoin(j)).map(key).sort()).toEqual(joint.map(key).sort());
    expect(r.notes.some((x) => /합반으로 보여/.test(x))).toBe(true);
    expect(r.notes.some((x) => /이어서/.test(x))).toBe(true);
    const music = r.draft.jobs.filter((j) => j.sub === '음악' && j.pair === 1).reduce((a, j) => a + j.cls.length, 0);
    expect(music).toBeGreaterThan(5);
    expect(r.draft.jobs.filter((j) => j.g === 2 && j.blk.indexOf('B') >= 0).every((j) => j.pair === 1)).toBe(true);
    // B만 이어서이고, 한 줄에 함께 적혀 있던 다른 묶음까지 이어서가 되지 않는다(우연히 붙은 묶음은 빼고 본다)
    Object.keys(p.blocks).forEach((k) => {
      if (!pairs(p.blocks[k])) expect(r.draft.jobs.filter((j) => j.g === Number(k.charAt(0)) && j.blk.indexOf(k.slice(1)) >= 0).some((j) => pairsOf(j) > 0)).toBe(false);
    });
  });
  it('시수 양식에 이어서와 합반이 오가고, 잘못 적으면 알려 준다', async () => {
    const r = await readHoursBook('a.xlsx', await buildHoursBook(dbl), dbl);
    expect(r.bad).toEqual([]);
    const bare = (l: ITtJob[]): string[] => l.map((j) => JSON.stringify([j.t, j.g, j.sub, j.cls, j.blk, j.h, pairsOf(j), isJoin(j)])).sort();
    expect(bare(withJobs(dbl, r.jobs).jobs)).toEqual(bare(dbl.jobs));
    const head = ['선생님', '학년', '과목', '반 또는 묶음', '한 주 시간', '강의실', '이어서(주 몇 번)', '합반'];
    const x = readHoursRows([head, ['나무', '1', '국어', '1~2', '3', '', '1', 'O'], ['나무', '1', '국어', '3', '3', '', '2', ''], ['나무', '1', '국어', '3', '3', '', '', 'O']]);
    expect(x.jobs.map((j) => [j.pair, j.join])).toEqual([[1, true]]);
    expect(x.bad.length).toBe(2);
  });
  it('점심 자리를 옮기면 지문이 달라지고, 점심이 없던 옛 저장은 4교시 뒤로 읽는다', () => {
    expect(draftSum({ ...dbl, lunch: 3 })).not.toBe(draftSum(dbl));
    const old = JSON.parse(JSON.stringify(dbl));
    delete old.lunch;
    expect(readDraft(old)!.lunch).toBe(4);
  });
});

describe('시간표 짜기: 지금 시간표에서 채우기', () => {
  type Rows = { [name: string]: { [slot: string]: string } };
  /** 지어낸 교사·학급 시간표(월~금 3교시)를 앱이 읽은 모양으로 */
  const read = (teacher: Rows, cls: Rows): ISchedule => {
    const all = [0, 1, 2, 3, 4].reduce((l: string[], q) => l.concat([1, 2, 3].map((p) => `${q}-${p}`)), []);
    const sheet = (first: string, rows: Rows): string[][] => [
      ['지어낸 시간표'],
      [first].concat(all.map((s) => (s.slice(-1) === '1' ? '월화수목금'.charAt(Number(s.charAt(0))) : ''))),
      [''].concat(all.map((s) => `${s.slice(-1)}교시`)),
      ...Object.keys(rows).map((n) => [n].concat(all.map((s) => rows[n][s] || '')))
    ];
    return parseSchedule([{ name: '교사', rows: sheet('교사', teacher) }, { name: '학급', rows: sheet('학급', cls) }]);
  };
  const jobs = (d: ITtDraft): string[] => d.jobs.map((j) => `${j.t} ${j.g}${j.sub} ${j.cls.join()}${j.blk.join()} ${j.h}`);

  it('강의실 이름에 숫자가 없어도 선택과목 시수가 빠지지 않고, 받은 엑셀에서도 그대로다', async () => {
    const d: ITtDraft = {
      ...emptyDraft(), classes: { 2: 2 }, periods: [3, 3, 3, 3, 3],
      jobs: [
        { id: 'a', t: '김하나', sub: '역학', g: 2, cls: [], blk: ['A'], h: 3, rooms: { A: '물리실' } },
        { id: 'b', t: '이두리', sub: '사문', g: 2, cls: [], blk: ['A'], h: 3, rooms: { A: '201' } }
      ]
    };
    const wb = await loadWorkbook('a.xlsx', await buildPlanBook(d, solve(d, 30, 1), '지어낸 시간표'));
    const r = draftFromSchedule(parseSchedule(wb.worksheets.map((w) => ({ name: w.name, rows: sheetToRows(w) }))));
    expect(jobs(r.draft)).toEqual(['김하나 2역학 A 3', '이두리 2사문 A 3']);
    expect(r.draft.jobs[0].rooms).toEqual({ A: '물리실' });
    expect(r.notes.filter((x) => !/두 시간 이어서/.test(x))).toEqual([]);
  });
  it('한 칸에 두 분이 적혀 빠진 선생님을 알려 준다', () => {
    const r = draftFromSchedule(read({ 김하나: { '0-1': '101 통과', '1-1': '101 통과' }, 이두리: { '0-1': '101 통과' } }, { '1학년 1반': { '0-1': '통과 김하나, 이두리', '1-1': '통과 김하나' } }));
    expect(r.notes).toEqual(['교사 시간표와 채운 시수가 다른 선생님이 있습니다. 시수를 확인해 주세요: 김하나(2칸 가운데 1칸 빠짐)']);
  });
  it('교사 시간표에 없는 수업도 알려 주고, 정해진 수업과 토요일은 다르다고 하지 않는다', () => {
    const t: Rows = { 김하나: { '0-1': '101 국어', '2-1': '101 자율', '2-2': '1학년 축구반' }, 이두리: { '0-2': '102 수학' } };
    const c: Rows = { '1학년 1반': { '0-1': '국어 김하나', '2-1': '자율', '2-2': '동아리' }, '1학년 2반': { '0-2': '수학 이두리', '2-1': '자율', '2-2': '동아리' } };
    expect(draftFromSchedule(read(t, c)).notes).toEqual([]);
    c['1학년 2반']['0-3'] = '수학 이두리';
    expect(draftFromSchedule(read(t, c)).notes.filter((x) => !/두 시간 이어서/.test(x))).toEqual(['교사 시간표와 채운 시수가 다른 선생님이 있습니다. 시수를 확인해 주세요: 이두리(교사 시간표에 없는 수업 1칸)']);
  });
  it("'A/B'처럼 두 묶음이 함께 적힌 칸과 학년을 알 수 없는 묶음 수업을 알려 준다", () => {
    const two = draftFromSchedule(read({ 김하나: { '0-1': '201 A/B_역학' } }, { '2학년 1반': { '0-1': 'A/B' } }));
    expect(jobs(two.draft)).toEqual(['김하나 2역학 A/B 1']);
    expect(two.notes.length).toBe(1);
    expect(two.notes[0]).toContain('2학년 A/B처럼 두 묶음이 함께 적힌 칸');
    const same = draftFromSchedule(read({ 김하나: { '0-1': '3학년 체육관 A_운동' }, 이두리: { '0-1': '과학실1 A_화학' } }, { '2학년 1반': { '0-1': 'A' }, '3학년 1반': { '0-1': 'A' } }));
    expect(jobs(same.draft)).toEqual(['김하나 3운동 A 1', '이두리 2화학 A 1']);
    expect(same.notes.length).toBe(1);
    expect(same.notes[0]).toContain('학년을 확인해 주세요: 이두리(2학년 A_화학)');
  });
  it("다시 채워도 '함께 쓰는 곳'과 점심 자리는 그대로다", () => {
    const s = read({ 김하나: { '0-1': '101 체육' } }, { '1학년 1반': { '0-1': '체육 김하나' } });
    const first = draftFromSchedule(s, emptyDraft()).draft;
    expect([first.lunch, first.rooms]).toEqual([4, [{ name: '체육', subs: ['체육'], max: 1 }]]);
    const mine: ITtDraft = { ...first, lunch: 3, rooms: [{ name: '체육', subs: ['체육'], max: 3 }, { name: '과학실', subs: ['실험'], max: 1 }] };
    const next = draftFromSchedule(s, mine);
    expect([next.draft.lunch, next.draft.rooms, next.notes]).toEqual([3, mine.rooms, []]);
    // 체육을 지우고 과학실만 남겼으면 다시 넣지 않고, 처음 채우는 것이면 과학실을 적어 뒀어도 체육을 더한다
    const only = { ...mine, rooms: [mine.rooms[1]] };
    expect(draftFromSchedule(s, only).draft.rooms).toEqual(only.rooms);
    expect(draftFromSchedule(s, { ...only, jobs: [] }).draft.rooms.map((x) => x.name)).toEqual(['과학실', '체육']);
    // 하나도 없으면 다시 넣고 알려 준다
    const none = draftFromSchedule(s, { ...mine, rooms: [] });
    expect(none.draft.rooms.map((x) => x.name)).toEqual(['체육']);
    expect(none.notes[0]).toContain("'체육'");
  });
});

describe('시간표 짜기: 조건을 바꿨을 때', () => {
  it('교시 수나 반 수를 줄여 지워지는 것이 있으면 알 수 있다', () => {
    expect(shrinkLoss(fit, withClasses(fit, 1, 11))).toBeUndefined();
    const n = fit.jobs.filter((j) => j.g === 1 && j.cls.indexOf(10) >= 0).length;
    expect(shrinkLoss(fit, withClasses(fit, 1, 9))).toBe(`그 반에 적은 수업 ${n}개`);
    expect(shrinkLoss(fit, withPeriods(fit, 0, 6))).toBeUndefined();
    expect(shrinkLoss({ ...fit, no: { 강가람: ['2-6'], 없는분: ['2-6'] } }, withPeriods({ ...fit, no: { 강가람: ['2-6'], 없는분: ['2-6'] } }, 2, 5))).toBe("선생님 1명의 못 하는 시간, 정해진 수업 '동아리'");
  });
  it('짠 뒤 반을 줄이거나 묶음을 통째로 빼면 어긋난 것으로 안다', () => {
    expect(auditPlan(withClasses(fit, 1, 9), plan).cls).toContain('1학년 10반: 없는 반');
    const cut = { ...fit, jobs: fit.jobs.map((j) => (j.g === 2 ? { ...j, blk: j.blk.filter((b) => b !== 'A') } : j)) };
    expect(auditPlan(cut, plan).cls).toContain('2학년 A: 없는 묶음');
  });
  it('같은 묶음에 한 선생님이 두 줄이면 짜기 전에 까닭을 알려 준다', () => {
    const d: ITtDraft = { ...fit, jobs: fit.jobs.concat({ id: 'x', t: '강가람', sub: '심국', g: 2, cls: [], blk: ['A'], h: 1 }) };
    const l = precheck(d).filter((x) => /같은 시간에 겹칩니다/.test(x.text));
    expect(l.map((x) => [x.t, x.stop])).toEqual([['강가람', false]]);
    expect(l[0].text).toContain('2학년 A 묶음에 수업이 2줄(독토, 심국)');
    // 시간을 나눠 맡은 두 줄은 겹치지 않는다
    const parts = { ...d, jobs: d.jobs.map((j) => (j.id === 'x' ? { ...j, parts: { A: [2] } } : j.t === '강가람' && j.sub === '독토' ? { ...j, h: 2, parts: { A: [0, 1], B: [0, 1], C: [0, 1] } } : j)) };
    expect(precheck(parts).filter((x) => /같은 시간에 겹칩니다/.test(x.text))).toEqual([]);
  });
});

describe('시간표 짜기: 엑셀', () => {
  it('받은 시간표를 앱이 지금 쓰는 시간표처럼 읽고, 거기서 시수를 다시 채우면 같다', async () => {
    const wb = await loadWorkbook('a.xlsx', await buildPlanBook(fit, plan, '지어낸 시간표'));
    const s = parseSchedule(wb.worksheets.map((w) => ({ name: w.name, rows: sheetToRows(w) })));
    expect([s.teacher!.rows.length, s.cls!.rows.length]).toEqual([60, 30]);
    const r = draftFromSchedule(s, { no: fit.no, rules: fit.rules });
    // 우연히 붙은 두 시간을 이어서로 본다는 알림 말고는 없다
    expect(r.notes.filter((x) => !/두 시간 이어서/.test(x))).toEqual([]);
    expect([r.draft.classes, r.draft.periods]).toEqual([fit.classes, fit.periods]);
    expect(r.draft.fixed).toEqual(fit.fixed);
    const lost = plan.miss.reduce((a, m) => a + m.n, 0);
    expect(teachersOf(r.draft).reduce((a, t) => a + teacherHours(r.draft, t), 0)).toBe(900 - lost);
    const hours = (d: ITtDraft): string[] => teachersOf(d).map((t) => `${t} ${teacherHours(d, t)}`);
    if (!lost) expect(hours(r.draft)).toEqual(hours(fit));
    // 선생님마다 있는 칸도 같다
    const seats = teacherSeats(fit, plan);
    s.teacher!.rows.forEach((x) => expect(x.slots.map((q) => `${q.day}-${q.period}`).sort()).toEqual(Object.keys(seats[x.name]).sort()));
  });
  it('시수 양식을 받아 그대로 올리면 같은 시수가 된다', async () => {
    const r = await readHoursBook('a.xlsx', await buildHoursBook(fit), fit);
    expect(r.bad).toEqual([]);
    const next = withJobs(fit, r.jobs);
    const bare = (d: ITtDraft): string[] => d.jobs.map((j) => JSON.stringify([j.t, j.g, j.sub, j.cls, j.blk, j.h, j.rooms || {}])).sort();
    expect(bare(next)).toEqual(bare(fit));
  });
  it('잘못 적은 줄은 몇 번째 줄인지 알려 준다', () => {
    const head = ['선생님', '학년', '과목', '반 또는 묶음', '한 주 시간', '강의실'];
    const r = readHoursRows([head, ['나무', '1', '국어', '1~3', '3', ''], ['', '', '', '', '', ''], ['바다', '4', '수학', '1', '3', ''], ['하늘', '2', '물리', 'A, C', '세 시간', ''], ['구름', '3', '화학', '가', '3', '']]);
    expect(r.jobs.length).toBe(1);
    expect(r.bad.map((x) => x.slice(0, 5))).toEqual(['4번째 줄', '5번째 줄', '6번째 줄'].map((x) => x.slice(0, 5)));
    expect(readHoursRows([['아무 표']]).bad.length).toBe(1);
  });
});

describe('시간표 짜기: 관리자와 담당자만', () => {
  afterEach(() => setAppEnv('production'));
  it('처음에는 관리자·담당자만이고, 모두 사용으로 저장돼 있어도 모두에게 열리지 않는다', () => {
    expect(DEFAULT_FEATURE.ttMake).toEqual({ mode: 'managers' });
    expect(featureState({ features: { ttMake: { mode: 'all' } } }, 'ttMake').mode).toBe('managers');
    expect(featureState({ features: { ttMake: { mode: 'admin' } } }, 'ttMake').mode).toBe('admin');
    expect([TT_MAKE_LIVE, notYetLive('ttMake')]).toEqual([true, false]);
  });
  it('담당자는 이메일로만 가리고, 없으면 관리자만 쓴다', () => {
    const s = { ttMake: { managers: [{ name: '봄가람', email: 'Bom@x' }, { name: '하늘빛' }] } };
    expect(isTtManager(s, { mail: 'bom@X' })).toBe(true);
    expect(isTtManager(s, { mail: '', userPrincipalName: 'bom@x' })).toBe(true);
    expect(isTtManager(s, { mail: '하늘빛' })).toBe(false);
    expect(isTtManager(s, { mail: '' })).toBe(false);
    expect(isTtManager({}, { mail: 'bom@x' })).toBe(false);
  });
  it('담당자는 두세 분도 넣을 수 있고, 관리자만으로 저장돼 있던 것은 함께 연다', () => {
    const row = roleRows(DEFAULT_CONFIG, { settings: {} }).find((x) => x.key === 'ttMake.managers')!;
    const l = [{ name: '가', email: 'a@x' }, { name: '나', email: 'b@x' }, { name: '다', email: 'c@x' }];
    const next = row.apply({ features: { ttMake: { mode: 'admin', hide: true }, duty: { mode: 'all' } } }, l);
    expect(ttManagers(next)).toEqual(l);
    expect(featureState(next, 'ttMake').mode).toBe('managers');
    expect(next.features!.duty).toEqual({ mode: 'all' });
    expect(pickRoles(next).ttMake).toEqual({ managers: l });
  });
});

describe('시간표 짜기: 빈 상태와 명단에서 고른 선생님', () => {
  const picked = (): ITtDraft => ({ ...emptyDraft(), names: ['가온누리', '다솜빛'], jobs: [{ id: 'a', t: '가온누리', sub: '국어', g: 1, cls: [1], blk: [], h: 3 }] });
  it('아무것도 안 넣은 초안만 빈 것으로 본다', () => {
    expect(isBlank(emptyDraft())).toBe(true);
    expect(isBlank(readDraft(JSON.parse(JSON.stringify(emptyDraft())))!)).toBe(true);
    [{ names: ['가온누리'] }, { jobs: picked().jobs }, { no: { 가온누리: ['0-1'] } }, { lunch: 3 }, { fixed: [{ name: '자율', day: 0, period: 1, grades: [1] }] }, { rules: { ...emptyDraft().rules, maxDay: 4 } }].forEach((x) => expect(isBlank({ ...emptyDraft(), ...x })).toBe(false));
  });
  it('수업이 아직 없는 분도 한 번씩 표에 있고, 짜는 것과 지문에는 영향이 없다', () => {
    const d = picked();
    expect([staffOf(d), idleOf(d), teachersOf(d)]).toEqual([['가온누리', '다솜빛'], ['다솜빛'], ['가온누리']]);
    expect(draftSum(d)).toBe(draftSum({ ...d, names: undefined }));
    expect(readDraft(JSON.parse(JSON.stringify(d)))!.names).toEqual(d.names);
    expect(readDraft({ ...d, names: 'x' })!.names).toEqual([]);
  });
  it('엑셀 양식에 고른 이름을 적어 주고, 이름만 있는 줄은 오류가 아니라 그대로 남긴다', async () => {
    const d = picked();
    const r = await readHoursBook('a.xlsx', await buildHoursBook(d), d);
    expect([r.bad, r.jobs.length, r.names]).toEqual([[], 1, ['다솜빛']]);
    expect(staffOf(withJobs(d, r.jobs, r.names))).toEqual(['가온누리', '다솜빛']);
    // 엑셀에서 뺀 분은 빠지고, 이름만 골라 둔 분은 남는다
    expect(staffOf(withJobs(d, [{ ...d.jobs[0], t: '새로미' }]))).toEqual(['다솜빛', '새로미']);
    expect(readHoursRows([['선생님', '학년', '과목', '반 또는 묶음', '한 주 시간'], ['가온누리', '', '', '', '']]).bad).toEqual(['적힌 시수가 없습니다.']);
    // 맨 아래 합계나 안내 글은 선생님이 아니다
    ['합계', '※ 6월 1일까지 내 주세요'].forEach((x) => expect(readHoursRows([['선생님', '학년', '과목', '반 또는 묶음', '한 주 시간'], [x, '', '', '', '']])).toMatchObject({ names: [], bad: [expect.stringContaining('비었습니다')] }));
    expect(readHoursRows([['선생님', '학년', '과목', '반 또는 묶음', '한 주 시간'], ['가온누리', '1', '', '', '']]).bad.length).toBe(1);
  });
});
