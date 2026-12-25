jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import { DEFAULT_FEATURE, TT_MAKE_LIVE, featureState, notYetLive } from './config';
import { setAppEnv } from './env';
import { sheetToRows, loadWorkbook } from './excelSplit';
import { parseSchedule } from './schedule';
import { buildHoursBook, buildPlanBook, readHoursBook, readHoursRows, withJobs } from './ttBook';
import { demoDraft } from './ttDemo';
import { ITtDraft, ITtPlan, allSlots, auditPlan, blockAt, checkMove, classLoads, clsKey, draftFromSchedule, draftSum, emptyDraft, movePlan, parseRange, precheck, rangeText, readDraft, slotsText, teacherHours, teacherSeats, teachersOf, whyMissed } from './ttMake';
import { runInline, runTt } from './ttRun';
import { TtSolver } from './ttSolve';

/** 앱의 검사(auditPlan)와 따로, 가장 단순하게 다시 세는 겹침 검사: 선생님·칸마다 몇 곳, 반·칸마다 몇 수업 */
function overlaps(d: ITtDraft, p: ITtPlan): string[] {
  const seen: { [k: string]: number } = {};
  const put = (k: string): void => {
    seen[k] = (seen[k] || 0) + 1;
  };
  Object.keys(p.cells).forEach((c) => Object.keys(p.cells[c]).forEach((s) => (put(`${d.jobs.find((j) => j.id === p.cells[c][s])!.t} ${s}`), put(`${c} ${s}`))));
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
    const from = plan.blocks['2A'][0];
    const to = allSlots(fit).find((s) => s !== from && blockAt(plan, 2, s) !== 'A' && movePlan(fit, plan, { g: 2, c: 1, slot: from }, s))!;
    const next = movePlan(fit, plan, { g: 2, c: 1, slot: from }, to)!;
    expect(blockAt(next, 2, to)).toBe('A');
    expect(auditPlan(fit, next).cls).toEqual([]);
    expect(auditPlan(fit, next).count).toEqual([]);
    // 원래 것은 그대로(되돌리기)
    expect(blockAt(plan, 2, from)).toBe('A');
  });
  it('못 넣은 수업을 빈 칸에 넣는다', () => {
    const m = planOver.miss[0];
    const g = over.jobs.find((j) => j.id === m.job)!.g;
    const to = allSlots(over).find((s) => movePlan(over, planOver, { g, c: m.c, miss: m.job }, s))!;
    const next = movePlan(over, planOver, { g, c: m.c, miss: m.job }, to)!;
    const sum = (p: ITtPlan): number => p.miss.reduce((a, x) => a + x.n, 0);
    expect(sum(next)).toBe(sum(planOver) - 1);
    expect(auditPlan(over, next).count).toEqual([]);
  });
});

describe('시간표 짜기: 엑셀', () => {
  it('받은 시간표를 앱이 지금 쓰는 시간표처럼 읽고, 거기서 시수를 다시 채우면 같다', async () => {
    const wb = await loadWorkbook('a.xlsx', await buildPlanBook(fit, plan, '지어낸 시간표'));
    const s = parseSchedule(wb.worksheets.map((w) => ({ name: w.name, rows: sheetToRows(w) })));
    expect([s.teacher!.rows.length, s.cls!.rows.length]).toEqual([60, 30]);
    const r = draftFromSchedule(s, { no: fit.no, rules: fit.rules });
    expect(r.notes).toEqual([]);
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

describe('시간표 짜기: 관리자만', () => {
  afterEach(() => setAppEnv('production'));
  it('처음에는 관리자만+숨김이고, 다르게 저장돼 있어도 관리자만이다', () => {
    expect(DEFAULT_FEATURE.ttMake).toEqual({ mode: 'admin', hide: true });
    expect(featureState({ features: { ttMake: { mode: 'all' } } }, 'ttMake').mode).toBe('admin');
    expect(featureState({ features: { ttMake: { mode: 'managers' } } }, 'ttMake').mode).toBe('admin');
  });
  it('운영에 열기 전에는 테스트 주소에서만 보인다', () => {
    setAppEnv('production');
    expect(notYetLive('ttMake')).toBe(!TT_MAKE_LIVE);
    expect(notYetLive('m365')).toBe(false);
    setAppEnv('test');
    expect(notYetLive('ttMake')).toBe(false);
  });
});
