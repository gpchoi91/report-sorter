import * as fs from 'fs';
import * as path from 'path';
import { CHECK_STEPS, DOC_ONLY_STEPS, STEP_BRIEFS, YEAR_STEPS, isDocOnly, stepBrief } from './yearChecklist';
import { buildHandoverXml, IHandoverInput, orderedSteps, xmlText } from './handoverDoc';

// 2026-12-20 사용자 요청: 체크리스트 화면은 꼭 알아야 할 것만, 자세한 내용은 인수인계 문서(Word) 안에
const COMPONENTS = path.join(__dirname, '../../../../src/webparts/reportSorter/components');

function input(over: Partial<IHandoverInput> = {}): IHandoverInput {
  return {
    year: 2027,
    appName: '대진고 편의 기능',
    appVersion: '2.4.8',
    madeBy: '관리자',
    madeAt: new Date(2027, 1, 20, 9, 5),
    recs: {},
    roles: [],
    scopes: [],
    facts: [],
    ready: () => true,
    ...over
  };
}

describe('짧은 체크리스트: 화면은 한 줄 할 일과 꼭 알 점만', () => {
  it('모든 항목에 짧은 글이 있고, 없는 항목 id는 적지 않는다', () => {
    for (const s of YEAR_STEPS) expect(STEP_BRIEFS[s.id]).toBeTruthy();
    const ids = YEAR_STEPS.map((s) => s.id);
    for (const id of Object.keys(STEP_BRIEFS)) expect(ids).toContain(id);
  });
  it('짧은 글은 짧다(할 일 140자 이내, 꼭 알 점 3줄 이내)', () => {
    for (const s of YEAR_STEPS) {
      const b = stepBrief(s);
      expect(b.brief.length).toBeGreaterThan(5);
      expect(b.brief.length).toBeLessThanOrEqual(140);
      expect((b.key || []).length).toBeLessThanOrEqual(3);
    }
  });
  it('화면 글 전체가 예전(할 일·권한·주의 전체)보다 훨씬 짧다', () => {
    const before = CHECK_STEPS.map((s) => [s.what, s.perms || '', ...(s.cautions || [])].join('')).join('').length;
    const after = CHECK_STEPS.map((s) => {
      const b = stepBrief(s);
      return [b.brief, ...(b.key || [])].join('');
    }).join('').length;
    expect(after * 10).toBeLessThan(before);
  });
  it('문서에만 있는 항목은 있는 항목이고, 화면 항목에서 빠진다', () => {
    const ids = YEAR_STEPS.map((s) => s.id);
    for (const id of DOC_ONLY_STEPS) expect(ids).toContain(id);
    expect(CHECK_STEPS.length).toBe(YEAR_STEPS.length - DOC_ONLY_STEPS.length);
    expect(CHECK_STEPS.some((s) => isDocOnly(s))).toBe(false);
    // 꼭 해야 하는 일은 화면에 남는다
    for (const id of ['handover', 'ownership', 'managers', 'studentMove', 'rosterHomeroom', 'homeroomPw', 'noStudentTeams', 'smoke']) {
      expect(CHECK_STEPS.map((s) => s.id)).toContain(id);
    }
  });
  it('화면 번호와 문서 번호가 같다(화면 항목이 문서 앞쪽에 같은 순서로)', () => {
    const screen = orderedSteps(CHECK_STEPS).map((s) => s.id);
    expect(orderedSteps().map((s) => s.id).slice(0, screen.length)).toEqual(screen);
  });
  it('화면은 주의·권한 전체를 보이지 않고 짧은 글을 쓴다', () => {
    const ui = fs.readFileSync(path.join(COMPONENTS, 'AdminYearChecklist.tsx'), 'utf8');
    expect(ui).toContain('orderedSteps(CHECK_STEPS)');
    expect(ui).toContain('stepBrief(s)');
    expect(ui).not.toContain('s.cautions');
    expect(ui).not.toContain('{s.what}');
    expect(ui).not.toContain('{s.perms}');
    expect(ui).toContain('인수인계 문서(Word)');
  });
});

describe('인수인계 문서에는 빠짐없이 다 들어간다', () => {
  const x = buildHandoverXml(input());
  // 줄바꿈은 문서에서 <w:br/>로 나뉘므로 줄마다 본다
  const has = (s: string): void => s.split('\n').forEach((line) => expect(x).toContain(xmlText(line)));
  it('모든 항목의 할 일·권한·주의·요약·꼭 알 점이 문서에 있다', () => {
    for (const s of YEAR_STEPS) {
      has(s.what);
      if (s.perms) has(s.perms);
      for (const c of s.cautions || []) has(c);
      const b = stepBrief(s);
      has(b.brief);
      for (const k of b.key || []) has(k);
    }
  });
  it('참고 항목 묶음이 있고, 체크하지 않은 참고 항목은 ‘아직’(빨강)이 아니라 참고로 보인다', () => {
    expect(x).toContain('참고 항목(체크리스트 화면에는 없고 이 문서에만 있음');
    expect(x).toContain('참고(체크 없음)');
    for (const id of DOC_ONLY_STEPS) {
      const s = YEAR_STEPS.find((y) => y.id === id)!;
      expect(x).toContain(xmlText(`${s.title} (참고 · 화면 체크리스트에는 없음)`));
    }
  });
  it('참고 항목에 예전에 한 표시도 그대로 보인다', () => {
    const y = buildHandoverXml(input({ recs: { notice: { state: 'done', by: '김', email: 'k@x', at: '2027-02-01T00:00:00Z' } } }));
    expect(y).toContain('☑ 끝남 (김');
  });
});
