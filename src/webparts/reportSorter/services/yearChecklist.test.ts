import * as fs from 'fs';
import * as path from 'path';
import {
  IChecklistFile,
  IStepRecord,
  IYearStep,
  YEAR_GROUPS,
  YEAR_STEPS,
  EXTRA_SCOPES,
  changedThisPrep,
  cleanChecklist,
  parseChecklistText,
  roleCheckId,
  sameRecord,
  validId,
  defaultChecklistYear,
  goReady,
  progress,
  withRecord,
  yearRecords,
  FORMAL_NAME_RULES,
  LEGACY_PAGE_NOTE,
  ROLLBACK_24_NOTE,
  RUNNER_MARK_NOTE,
  RUNNER_REPREPARE_NOTE,
  isDocOnly
} from './yearChecklist';
import { ROSTER_RUNBOOK_VERSION, RUNNER_DOWNGRADE_HEAD, RUNNER_MARK_FAIL_LINE, RUNNER_MARK_FILE, cleanTaskConfig, runnerDowngradeText } from './graphRunner';
import { LEGACY_EDIT_HEAD, legacyEditText } from './legacyWatch';
import { FEATURE_TABS, featureTabs } from './guides';
import { NEW_VERSION_TEXT, REQUIRED_SCOPES } from './version';
import { buildHandoverXml, handoverFacts, handoverFileName, handoverParts, IHandoverInput, IHandoverRole, orderedSteps, roleStatus, xmlText } from './handoverDoc';
import { ORIGIN_STALE_DAYS, ORIGIN_STALE_VERSIONS, ROLE_RECORD_FILE, handoverGuessText } from './adminRecord';
import { LEGACY_VERSIONS_ADMIN_STEPS, SAVED_DIR, SAVED_NAME, USER_VERSIONS_BUTTON } from './savedMsgs';
import { GUARD_FIELDS_TEXT, GUARD_LINKS_TEXT, REQUESTS_MANY, REQUESTS_MAX } from './roleGuard';
import { REMIND_NOTICE_SAVED } from './dutyRemind';
import { PEOPLE_NARROWED, peopleSourceText } from '../components/AdminGraphRunner';
import { MAX_AHEAD_DAYS } from './rooms';
import { GRAPH_RUNBOOK_VERSION } from './graphRunbook';

const COMPONENTS = path.join(__dirname, '../../../../src/webparts/reportSorter/components');
const SERVICES = path.join(__dirname, '../../../../src/webparts/reportSorter/services');
const ADMIN_TABS = FEATURE_TABS.admin.map((t) => t.key);

/** AdminView.tsx의 NEW_YEAR_PARTS(갈래 key)를 소스에서 읽는다 */
function newYearParts(): string[] {
  const src = fs.readFileSync(path.join(COMPONENTS, 'AdminView.tsx'), 'utf8');
  const m = /export const NEW_YEAR_PARTS: string\[\] = \[([^\]]*)\]/.exec(src);
  expect(m).toBeTruthy();
  return (m![1].match(/'([^']+)'/g) || []).map((x) => x.slice(1, -1));
}

/** 아주 작은 XML 검사: 태그 짝, 날 '&'·'<' 없음 */
function wellFormed(xml: string): string | undefined {
  const body = xml.replace(/^<\?xml[^?]*\?>/, '');
  const stack: string[] = [];
  const re = /<([^>]*)>|([^<]+)/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(body))) {
    if (m[2] !== undefined) {
      if (/&(?!(amp|lt|gt|quot|apos);)/.test(m[2])) return `날 & : ${m[2].slice(0, 30)}`;
      continue;
    }
    const tag = m[1];
    if (tag.indexOf('<') >= 0) return `태그 안 < : ${tag.slice(0, 30)}`;
    if (tag.startsWith('/')) {
      const name = tag.slice(1).trim();
      if (stack.pop() !== name) return `짝 안 맞음: ${name}`;
    } else if (!tag.endsWith('/')) stack.push(tag.split(/\s/)[0]);
    if (/="[^"]*$/.test(tag)) return `속성 따옴표: ${tag.slice(0, 30)}`;
  }
  if (body.indexOf('<') < 0) return '태그 없음';
  return stack.length ? `안 닫힘: ${stack.join(',')}` : undefined;
}

const rec = (state: 'done' | 'skip' = 'done', extra: Partial<IStepRecord> = {}): IStepRecord => ({ state, by: '최나상', email: 'a@x', at: '2027-02-20T01:00:00.000Z', ...extra });

function input(over: Partial<IHandoverInput> = {}): IHandoverInput {
  return {
    year: 2027,
    appName: '대진고 편의 기능',
    appVersion: '1.77.0',
    madeBy: '최나상',
    madeAt: new Date(2027, 1, 20, 9, 5),
    recs: {},
    roles: [{ key: 'admins', role: '관리자', people: ['최나상'], changedThisPrep: true, changedAt: '2027-01-02T00:00:00Z', changedBy: '최나상' }],
    scopes: [{ scope: 'User.Read', why: '로그인' }],
    facts: [{ label: '앱 주소', value: 'https://x' }],
    ready: () => true,
    ...over
  };
}

// ---------------------------------------------------------------- 목록 자체(앞으로 기능이 더해져도 어긋나지 않게)

describe('새 학년도 체크리스트 목록', () => {
  it('항목 id가 겹치지 않는다', () => {
    const ids = YEAR_STEPS.map((s) => s.id);
    expect(new Set(ids).size).toBe(ids.length);
  });
  it('id는 기록 파일 열쇠로 쓸 수 있는 모양이다', () => {
    for (const s of YEAR_STEPS) expect(s.id).toMatch(/^[A-Za-z][A-Za-z0-9_-]{0,40}$/);
  });
  it('모든 항목의 묶음이 있다', () => {
    const keys = YEAR_GROUPS.map((g) => g.key);
    for (const s of YEAR_STEPS) expect(keys).toContain(s.group);
  });
  it('묶음마다 항목이 하나 이상 있다', () => {
    for (const g of YEAR_GROUPS) expect(YEAR_STEPS.some((s) => s.group === g.key)).toBe(true);
  });
  it('제목·할 일·위치가 비어 있지 않다', () => {
    for (const s of YEAR_STEPS) {
      expect(s.title.trim()).not.toBe('');
      expect(s.what.trim()).not.toBe('');
      expect(s.where.trim()).not.toBe('');
    }
  });
  it('바로 가기 탭은 지금 관리 탭에 있다', () => {
    for (const s of YEAR_STEPS) if (s.go) expect(ADMIN_TABS).toContain(s.go.tab);
  });
  it('새 학년도·학생 자료 갈래는 지금 있거나, 없으면 만드는 중 안내가 있다', () => {
    const parts = newYearParts();
    for (const s of YEAR_STEPS) {
      if (s.go && s.go.part && parts.indexOf(s.go.part) < 0) expect(s.pendingNote).toBeTruthy();
    }
  });
  it('갈래는 newYear 탭에만 쓴다', () => {
    for (const s of YEAR_STEPS) if (s.go && s.go.part) expect(s.go.tab).toBe('newYear');
  });
  it('다른 기능 열기 key는 있는 기능이다', () => {
    for (const s of YEAR_STEPS) if (s.feature) expect(Object.keys(FEATURE_TABS)).toContain(s.feature);
  });
  it('새 학년도·학생 자료에 갈래를 더하면 체크리스트에도 항목을 넣어야 한다', () => {
    // 이 시험이 깨지면: services/yearChecklist.ts에 그 갈래로 가는 항목(할 일·권한·주의점)을 더한다
    for (const p of newYearParts()) expect(YEAR_STEPS.some((s) => s.go && s.go.part === p)).toBe(true);
  });
  it('관리 탭을 더하면 체크리스트에 넣거나 여기(새 학년도에 할 일 없음)에 적는다', () => {
    // pwGrants: 임시 권한은 3월 1일을 넘길 수 없어(schoolYearEnd) 새 학년도에 저절로 비어 있음
    const noYearlyWork = ['texts', 'tabs', 'polls', 'log', 'yearList', 'pwGrants'];
    const used = YEAR_STEPS.map((s) => s.go && s.go.tab).filter((t): t is string => !!t);
    for (const t of ADMIN_TABS) if (noYearlyWork.indexOf(t) < 0) expect(used).toContain(t);
  });
  it('관리 탭에 새 학년도 체크리스트가 새 학년도·학생 자료 바로 앞에 있다', () => {
    expect(ADMIN_TABS.indexOf('yearList')).toBe(ADMIN_TABS.indexOf('newYear') - 1);
  });
  it('사용자가 말한 일이 모두 들어 있다(신입생·재학생·담임·학생·이동반·편성·동아리·시간표·학사력·담당자)', () => {
    const all = YEAR_STEPS.map((s) => s.title + s.what).join(' ');
    for (const w of ['신입생', '재학생', '담임 명단', '학생 명단', '이동반', '학생 편성', '동아리', '시간표', '학사력', '담당자', '그룹', '선생님 계정']) expect(all).toContain(w);
  });
  it('담임 비밀번호 권한은 명단 바꾼 날 바로 하라고 적혀 있다', () => {
    const s = YEAR_STEPS.find((x) => x.id === 'homeroomPw')!;
    expect(s.when).toContain('그날');
  });
  it('담당자 항목은 모든 담당자 종류를 말한다', () => {
    const s = YEAR_STEPS.find((x) => x.id === 'managers')!;
    for (const w of ['관리자', '수업 변경', '학적변동', '지도 당번', '연수']) expect(s.what).toContain(w);
  });
  it('담당자 화면(PeopleTab)과 체크리스트가 같은 역할 목록(roleRows)을 쓴다', () => {
    const src = fs.readFileSync(path.join(COMPONENTS, 'AdminView.tsx'), 'utf8');
    expect(src).toContain('const rows = roleRows(config, data);');
    expect(fs.readFileSync(path.join(COMPONENTS, 'AdminYearChecklist.tsx'), 'utf8')).toContain('roleRows(config, data)');
  });
});

// ---------------------------------------------------------------- 기록 파일 읽기(깨진 파일)

describe('cleanChecklist: 깨지거나 손으로 고친 파일', () => {
  const ok = { state: 'done', by: '김', email: 'k@x', at: '2027-02-01T00:00:00Z' };
  it.each([[undefined], [null], ['문자'], [3], [true], [[]], [{}], [{ years: null }], [{ years: [] }], [{ years: '2027' }], [{ years: 5 }]])('%p → 빈 기록', (raw) => {
    expect(cleanChecklist(raw)).toEqual({ v: 1, years: {} });
  });
  it.each(['abc', '20270', '27', '', ' 2027', '2027년'])('학년도 열쇠 %p는 버린다', (y) => {
    expect(cleanChecklist({ years: { [y]: { files: ok } } }).years).toEqual({});
  });
  it('학년도 안이 배열·null이면 그 학년도는 버린다', () => {
    expect(cleanChecklist({ years: { 2027: [], 2028: null } }).years).toEqual({});
  });
  it.each([[null], ['done'], [3], [[]]])('항목 기록이 %p이면 버린다', (r) => {
    expect(cleanChecklist({ years: { 2027: { files: r } } }).years['2027']).toEqual({});
  });
  it.each(['DONE', 'yes', '', undefined, 1])('상태 %p는 버린다', (st) => {
    expect(cleanChecklist({ years: { 2027: { files: { ...ok, state: st } } } }).years['2027']).toEqual({});
  });
  it.each([undefined, '', '어제', 12345, '2027-13-45'])('시각 %p가 잘못되면 버린다', (at) => {
    expect(cleanChecklist({ years: { 2027: { files: { ...ok, at } } } }).years['2027']).toEqual({});
  });
  it('이름이 없으면 (이름 없음)', () => {
    expect(cleanChecklist({ years: { 2027: { files: { ...ok, by: undefined } } } }).years['2027'].files.by).toBe('(이름 없음)');
  });
  it('너무 긴 이름·메모는 자른다', () => {
    const r = cleanChecklist({ years: { 2027: { files: { ...ok, by: 'ㄱ'.repeat(500), note: 'ㄴ'.repeat(5000) } } } }).years['2027'].files;
    expect(r.by.length).toBe(60);
    expect((r.note || '').length).toBeLessThanOrEqual(300);
  });
  it('빈칸뿐인 메모는 없앤다', () => {
    expect(cleanChecklist({ years: { 2027: { files: { ...ok, note: '   ' } } } }).years['2027'].files.note).toBeUndefined();
  });
  it('이메일이 글자가 아니면 빈 글자', () => {
    expect(cleanChecklist({ years: { 2027: { files: { ...ok, email: 5 } } } }).years['2027'].files.email).toBe('');
  });
  it('모르는 칸은 남기지 않는다', () => {
    const r = cleanChecklist({ years: { 2027: { files: { ...ok, evil: '<script>' } } } }).years['2027'].files as unknown as { [k: string]: unknown };
    expect(r.evil).toBeUndefined();
  });
  it('__proto__ 열쇠로 객체 모양을 바꾸지 못한다', () => {
    const raw = JSON.parse('{"years":{"2027":{"__proto__":{"state":"done","by":"x","email":"","at":"2027-01-01T00:00:00Z"},"constructor":{"state":"done","by":"x","email":"","at":"2027-01-01T00:00:00Z"}}}}');
    const y = cleanChecklist(raw).years['2027'];
    expect(Object.keys(y)).toEqual([]);
    expect(Object.getPrototypeOf(y)).toBe(Object.prototype);
  });
  it('목록에서 없어진 항목 기록도 그대로 둔다(다시 생기면 이어서)', () => {
    expect(cleanChecklist({ years: { 2027: { gone: ok } } }).years['2027'].gone).toBeTruthy();
  });
  it('해당 없음 기록도 읽는다', () => {
    expect(cleanChecklist({ years: { 2027: { files: { ...ok, state: 'skip' } } } }).years['2027'].files.state).toBe('skip');
  });
});

// ---------------------------------------------------------------- 한 항목만 바꾸기(동시에 두 관리자)

describe('withRecord', () => {
  const base: IChecklistFile = { v: 1, years: { 2026: { files: rec() }, 2027: { scopes: rec('skip') } } };
  it('새 항목을 더하고 다른 항목·학년도는 그대로', () => {
    const n = withRecord(base, 2027, 'files', rec());
    expect(Object.keys(n.years['2027']).sort()).toEqual(['files', 'scopes']);
    expect(n.years['2026'].files).toBeTruthy();
  });
  it('같은 항목은 바꾼다', () => {
    expect(withRecord(base, 2027, 'scopes', rec('done')).years['2027'].scopes.state).toBe('done');
  });
  it('rec가 없으면 지운다', () => {
    expect(withRecord(base, 2027, 'scopes', undefined).years['2027']).toEqual({});
  });
  it('없는 항목 지우기는 아무 일 없음', () => {
    expect(withRecord(base, 2027, 'nope', undefined).years['2027']).toEqual({ scopes: base.years['2027'].scopes });
  });
  it('처음 학년도도 만든다', () => {
    expect(withRecord(base, 2030, 'files', rec()).years['2030'].files).toBeTruthy();
  });
  it('원래 파일을 바꾸지 않는다', () => {
    const copy = JSON.stringify(base);
    withRecord(base, 2027, 'files', rec());
    withRecord(base, 2027, 'scopes', undefined);
    expect(JSON.stringify(base)).toBe(copy);
  });
  it('다른 관리자가 그사이 체크한 항목을 지우지 않는다', () => {
    const mine = withRecord(base, 2027, 'files', rec());
    const theirs = withRecord(cleanChecklist(JSON.parse(JSON.stringify(mine))), 2027, 'teacherList', rec('done', { by: '다른' }));
    expect(Object.keys(theirs.years['2027']).sort()).toEqual(['files', 'scopes', 'teacherList']);
  });
  it.each([[NaN], [27], [20271]])('학년도 %p는 막는다', (y) => {
    expect(() => withRecord(base, y as number, 'files', rec())).toThrow();
  });
  it.each(['__proto__', 'constructor', 'prototype', '', '1abc', 'a b', 'x'.repeat(60)])('항목 id %p는 막는다', (id) => {
    expect(() => withRecord(base, 2027, id, rec())).toThrow();
  });
  it('저장한 파일을 다시 읽어도 같다', () => {
    const n = withRecord(base, 2027, 'files', rec('done', { note: '메모\n둘째 줄' }));
    expect(cleanChecklist(JSON.parse(JSON.stringify(n)))).toEqual(n);
  });
});

describe('진행·바로 가기·담당자 기간·기본 학년도', () => {
  it('진행: 빈 기록', () => expect(progress({})).toEqual({ done: 0, skip: 0, total: YEAR_STEPS.length }));
  it('진행: 끝남·해당 없음을 따로 센다', () => {
    expect(progress({ files: rec(), scopes: rec('skip') })).toEqual({ done: 1, skip: 1, total: YEAR_STEPS.length });
  });
  it('진행: 목록에 없는 기록은 세지 않는다', () => {
    expect(progress({ gone: rec() }).done).toBe(0);
  });
  it('yearRecords: 없는 학년도는 빈 기록', () => expect(yearRecords({ v: 1, years: {} }, 2027)).toEqual({}));
  const st = (go?: IYearStep['go']): IYearStep => ({ id: 'a', group: 'prep', title: 't', what: 'w', where: 'x', go });
  it('바로 가기: go 없음 → 안 됨', () => expect(goReady(st(), ['newYear'], ['year'])).toBe(false));
  it('바로 가기: 탭 없음 → 안 됨', () => expect(goReady(st({ tab: 'gone' }), ['newYear'], [])).toBe(false));
  it('바로 가기: 갈래 없음 → 안 됨', () => expect(goReady(st({ tab: 'newYear', part: 'students' }), ['newYear'], ['year'])).toBe(false));
  it('바로 가기: 갈래가 생기면 저절로 됨', () => expect(goReady(st({ tab: 'newYear', part: 'students' }), ['newYear'], ['year', 'students'])).toBe(true));
  it('바로 가기: 탭만 있으면 됨', () => expect(goReady(st({ tab: 'files' }), ['files'], [])).toBe(true));
  it('담당자: 기록 없음 → 안 바뀜', () => expect(changedThisPrep(undefined, 2027)).toBe(false));
  it('담당자: 잘못된 시각 → 안 바뀜', () => expect(changedThisPrep('어제', 2027)).toBe(false));
  it('담당자: 지난해 10월 31일 → 안 바뀜', () => expect(changedThisPrep(new Date(2026, 9, 31, 23, 59).toISOString(), 2027)).toBe(false));
  it('담당자: 지난해 11월 1일 → 바뀜', () => expect(changedThisPrep(new Date(2026, 10, 1).toISOString(), 2027)).toBe(true));
  it('담당자: 3월 → 바뀜', () => expect(changedThisPrep(new Date(2027, 2, 3).toISOString(), 2027)).toBe(true));
  it.each([
    [new Date(2026, 9, 1), 2027],
    [new Date(2026, 11, 10), 2027],
    [new Date(2027, 0, 5), 2027],
    [new Date(2027, 1, 28), 2027],
    [new Date(2027, 2, 2), 2027],
    [new Date(2027, 8, 30), 2027]
  ])('기본 학년도 %p → %p', (d, y) => expect(defaultChecklistYear(d)).toBe(y));
});

// ---------------------------------------------------------------- 인수인계 문서

describe('인수인계 Word 문서', () => {
  it('xmlText: 특수 문자를 바꾼다', () => expect(xmlText('a&b<c>"d')).toBe('a&amp;b&lt;c&gt;&quot;d'));
  it('xmlText: 제어 문자를 뺀다', () => expect(xmlText('a\u0001b\u000Bc\u001Fd\tE\n')).toBe('abcd\tE\n'));
  it('xmlText: 짝 없는 서로게이트를 뺀다', () => expect(xmlText('a\uD83Db\uDE00c')).toBe('abc'));
  it('xmlText: 연속된 짝 없는 서로게이트도 모두 뺀다', () => expect(xmlText('a\uDE00\uDE00b\uD83D\uD83Dc\uD83D')).toBe('abc'));
  it('xmlText: 이모지는 남긴다', () => expect(xmlText('🎉✅')).toBe('🎉✅'));
  it('xmlText: undefined·null은 빈 글자', () => {
    expect(xmlText(undefined as unknown as string)).toBe('');
    expect(xmlText(null as unknown as string)).toBe('');
  });
  it('기본 문서가 올바른 XML이다', () => expect(wellFormed(buildHandoverXml(input()))).toBeUndefined());
  it('이름·메모·값에 <, &, 제어 문자가 있어도 올바른 XML이다', () => {
    const x = buildHandoverXml(
      input({
        madeBy: '<b>김&이</b>\u0002',
        recs: { files: rec('done', { by: 'A&B', note: '첫 줄\n<둘째> & "셋째"\u0007' }) },
        roles: [{ key: 'x', role: '연수 <담당>', people: ['P&Q', '"R"'], changedThisPrep: false }],
        facts: [{ label: 'x<y', value: 'a&&b]]>' }]
      })
    );
    expect(wellFormed(x)).toBeUndefined();
    expect(x).toContain('A&amp;B');
    expect(x).not.toContain('\u0007');
  });
  it('모든 항목이 같은 번호로 들어간다(체크리스트 화면과 같은 순서)', () => {
    const x = buildHandoverXml(input());
    orderedSteps().forEach((s, i) => expect(x).toContain(xmlText(`${i + 1}. ${s.title}`)));
  });
  it('순서는 묶음 순서를 따른다(화면 항목 다음에 문서에만 있는 참고 항목, 각각 묶음 순서)', () => {
    const all = orderedSteps();
    const n = all.findIndex((s) => isDocOnly(s));
    expect(n).toBeGreaterThan(0);
    expect(all.slice(n).every((s) => isDocOnly(s))).toBe(true);
    for (const part of [all.slice(0, n), all.slice(n)]) {
      const order = part.map((s) => YEAR_GROUPS.findIndex((g) => g.key === s.group));
      expect(order).toEqual(order.slice().sort((a, b) => a - b));
    }
  });
  it('묶음을 잘못 적은 항목도 빠지지 않고 맨 뒤에', () => {
    const odd: IYearStep = { id: 'odd', group: 'nope', title: '이상한 항목', what: 'w', where: 'x' };
    const list = orderedSteps([odd, ...YEAR_STEPS]);
    expect(list[list.length - 1]).toBe(odd);
    expect(wellFormed(buildHandoverXml(input({ steps: [odd, ...YEAR_STEPS] })))).toBeUndefined();
  });
  it('화면이 아직 없으면 지금 할 방법을 넣는다', () => {
    const x = buildHandoverXml(input({ ready: () => false }));
    expect(x).toContain('화면 만드는 중');
    expect(x).toContain(xmlText(YEAR_STEPS.find((s) => s.pendingNote)!.pendingNote!));
  });
  it('화면이 생기면 만드는 중 안내는 빠진다', () => {
    expect(buildHandoverXml(input({ ready: () => true }))).not.toContain('화면 만드는 중');
  });
  it('상태: 끝남·해당 없음·아직', () => {
    const x = buildHandoverXml(input({ recs: { files: rec('done'), graduates: rec('skip') } }));
    expect(x).toContain('☑ 끝남 (최나상');
    expect(x).toContain('➖ 해당 없음');
    expect(x).toContain('☐ 아직');
  });
  it('메모가 있으면 넣고, 줄바꿈은 Word 줄바꿈으로', () => {
    const x = buildHandoverXml(input({ recs: { files: rec('done', { note: '하나\n둘' }) } }));
    expect(x).toContain('하나</w:t><w:br/><w:t xml:space="preserve">둘');
  });
  it('담당자 없는 역할은 (없음), 안 바뀐 역할 표시', () => {
    const x = buildHandoverXml(input({ roles: [{ key: 'g', role: '정문 지도 담당자', people: [], changedThisPrep: false }] }));
    expect(x).toContain('(없음)');
    expect(x).toContain('⚠ 담당자 없음');
    expect(x).toContain('바꾼 기록 없음');
  });
  it('담당자 목록이 비어도 표가 깨지지 않는다', () => expect(wellFormed(buildHandoverXml(input({ roles: [] })))).toBeUndefined());
  it('권한 목록이 비어도 된다', () => expect(wellFormed(buildHandoverXml(input({ scopes: [] })))).toBeUndefined());
  it('작업 때만 필요한 권한(계정·학사력)이 들어간다', () => {
    const x = buildHandoverXml(input());
    expect(x).toContain('User.ReadWrite.All');
    expect(x).toContain('Calendars.ReadWrite.Shared');
  });
  it('만든 날이 잘못돼도 멈추지 않는다', () => expect(wellFormed(buildHandoverXml(input({ madeAt: new Date('x') })))).toBeUndefined());
  it('인계 확인 서명란이 있다', () => {
    const x = buildHandoverXml(input());
    expect(x).toContain('인계자');
    expect(x).toContain('인수자');
  });
  it('docx 부품 6개가 모두 올바른 XML이다', () => {
    const parts = handoverParts(input());
    expect(Object.keys(parts).sort()).toEqual(['[Content_Types].xml', '_rels/.rels', 'docProps/core.xml', 'word/_rels/document.xml.rels', 'word/document.xml', 'word/styles.xml']);
    for (const k of Object.keys(parts)) expect([k, wellFormed(parts[k])]).toEqual([k, undefined]);
  });
  it('Content_Types가 본문·스타일을 가리킨다', () => {
    const ct = handoverParts(input())['[Content_Types].xml'];
    expect(ct).toContain('/word/document.xml');
    expect(ct).toContain('/word/styles.xml');
  });
  it('core.xml 만든 사람 이름도 바꾼다', () => {
    expect(handoverParts(input({ madeBy: 'a<b' }))['docProps/core.xml']).toContain('a&lt;b');
  });
  it('zip으로 묶고 다시 열 수 있다', async () => {
    const JSZip = (await import(/* webpackChunkName: 'jszip' */ 'jszip')).default;
    const zip = new JSZip();
    const parts = handoverParts(input());
    for (const k of Object.keys(parts)) zip.file(k, parts[k]);
    const buf = await zip.generateAsync({ type: 'uint8array' });
    const back = await JSZip.loadAsync(buf);
    expect(await back.file('word/document.xml')!.async('string')).toBe(parts['word/document.xml']);
  });
  it('파일 이름: 학년도와 날짜', () => expect(handoverFileName(2027, new Date(2027, 1, 3))).toBe('관리자 인수인계(2027학년도) 20270203.docx'));
  it('파일 이름: 날짜가 잘못되면 날짜 없이', () => expect(handoverFileName(2027, new Date('x'))).toBe('관리자 인수인계(2027학년도).docx'));
});

// ---------------------------------------------------------------- 1차 검토 반영

describe('1차 검토 반영: 순서·빠진 일·어긋남 방지', () => {
  const idx = (id: string): number => orderedSteps().findIndex((s) => s.id === id);
  it.each([
    ['graduates', 'studentMove'],
    ['studentMove', 'studentNew'],
    ['studentMove', 'rosterStudents'],
    ['trainingDepts', 'managers'],
    ['teacherM365', 'teacherList'],
    ['teacherM365', 'managers'],
    ['enrollSheet', 'rosterHomeroom'],
    ['rosterHomeroom', 'homeroomPw'],
    ['rosterStudents', 'homeroomPw'],
    ['handover', 'ownership']
  ])('%s 다음에 %s', (a, b) => {
    expect(idx(a)).toBeGreaterThanOrEqual(0);
    expect(idx(a)).toBeLessThan(idx(b));
  });
  it('전입·전출 교사 계정, 소유권 넘기기 항목이 있다', () => {
    expect(idx('teacherM365')).toBeGreaterThanOrEqual(0);
    const o = YEAR_STEPS.find((s) => s.id === 'ownership')!;
    for (const w of ['GitHub', 'Entra', 'Teams 관리 센터', 'Power Automate', '학사력', 'NEIS']) expect(o.what).toContain(w);
  });
  it('없는 기능(예약)을 말하지 않는다', () => {
    for (const s of YEAR_STEPS) expect(`${s.when || ''}${s.what}`).not.toContain('예약 가능');
  });
  it('바로 가기 위치 글에 그 탭 이름이 들어 있다', () => {
    const names: { [k: string]: string } = {};
    featureTabs('admin').forEach((t) => (names[t.key] = t.name));
    for (const s of YEAR_STEPS) if (s.go) expect([s.id, s.where.indexOf(names[s.go.tab]) >= 0]).toEqual([s.id, true]);
  });
  it('다른 기능의 관리자·담당자 전용 탭은 체크리스트에 있거나, 새 학년도에 할 일이 없다고 적혀 있다', () => {
    const noYearlyWork = ['classChange.exam', 'duty.requests', 'duty.notice', 'training.manage', 'enrollment.input'];
    for (const f of Object.keys(FEATURE_TABS)) {
      if (f === 'admin') continue;
      for (const t of FEATURE_TABS[f]) {
        if (!t.note || !/관리자|담당자/.test(t.note)) continue;
        const k = `${f}.${t.key}`;
        const used = YEAR_STEPS.some((s) => s.feature === f && s.featureTab === t.key);
        expect([k, used || noYearlyWork.indexOf(k) >= 0]).toEqual([k, true]);
      }
    }
  });
  it('featureTab은 그 기능에 있는 탭이다', () => {
    for (const s of YEAR_STEPS) if (s.featureTab) expect((FEATURE_TABS[s.feature || ''] || []).map((t) => t.key)).toContain(s.featureTab);
  });
  it('코드가 쓰는 권한은 모두 인수인계 문서 권한 표·항목에 정확히 나온다', () => {
    const files = [SERVICES, COMPONENTS].reduce(
      (acc, dir) => acc.concat(fs.readdirSync(dir).filter((f) => /\.tsx?$/.test(f) && !/\.test\.ts$/.test(f)).map((f) => fs.readFileSync(path.join(dir, f), 'utf8'))),
      [] as string[]
    );
    const src = files.join('\n');
    const found = new Set<string>();
    let m: RegExpExecArray | null;
    const re = /graph\.microsoft\.com\/([A-Z][A-Za-z.-]+[A-Za-z])|S\('([A-Z][A-Za-z.-]+)'\)|\/(AllSites\.[A-Za-z]+)/g;
    while ((m = re.exec(src))) found.add(m[1] || m[2] || m[3]);
    // ..._SCOPES = [ '...', ... ] 모양(앞에 주소 없이 적은 것)
    const arr = /SCOPES[A-Z_]*\s*(?::[^=]*)?=\s*\[([^\]]*)\]/g;
    while ((m = arr.exec(src))) (m[1].match(/'([A-Z][A-Za-z.-]+)'/g) || []).forEach((x) => found.add(x.slice(1, -1)));
    expect(found.size).toBeGreaterThan(10);
    const listed = new Set<string>();
    REQUIRED_SCOPES.forEach((x) => listed.add(x.scope));
    EXTRA_SCOPES.forEach((x) => x.scope.split(/\s*·\s*/).forEach((y) => listed.add(y)));
    YEAR_STEPS.forEach((x) => ((x.perms || '').match(/[A-Z][A-Za-z-]*(\.[A-Za-z-]+)+/g) || []).forEach((y) => listed.add(y)));
    for (const sc of Array.from(found)) expect([sc, listed.has(sc)]).toEqual([sc, true]);
  });
  it('권한 표에 같은 권한이 두 번 나오지 않는다', () => {
    const all = REQUIRED_SCOPES.map((x) => x.scope).concat(EXTRA_SCOPES.map((x) => x.scope));
    expect(new Set(all).size).toBe(all.length);
  });
  it('공휴일 표 항목과 소유권 항목에 역할 주기·저장소 이전 주의가 있다', () => {
    expect(YEAR_STEPS.some((s) => s.id === 'holidays')).toBe(true);
    const o = YEAR_STEPS.find((s) => s.id === 'ownership')!;
    expect(o.what).toContain('Entra 역할');
    expect((o.cautions || []).join(' ')).toContain('옮기면');
  });
});

describe('1차 검토 반영: 기록 파일·담당자 확인', () => {
  it.each([[undefined], [''], ['   '], ['\uFEFF']])('빈 파일 %p → 빈 기록, 깨짐 아님', (t) => {
    expect(parseChecklistText(t as string | undefined)).toEqual({ file: { v: 1, years: {} }, broken: false });
  });
  it.each(['{', '{"years":', 'null,', '<html>', '{"years":{"2027":{]}}'])('깨진 JSON %p → 빈 기록 + 깨짐', (t) => {
    expect(parseChecklistText(t)).toEqual({ file: { v: 1, years: {} }, broken: true });
  });
  it('BOM 붙은 정상 파일도 읽는다', () => {
    const r = parseChecklistText('\uFEFF' + JSON.stringify({ v: 1, years: { 2027: { files: rec() } } }));
    expect(r.broken).toBe(false);
    expect(r.file.years['2027'].files.state).toBe('done');
  });
  it('JSON이지만 모양이 다르면 깨짐은 아니고 빈 기록', () => {
    expect(parseChecklistText('[1,2]')).toEqual({ file: { v: 1, years: {} }, broken: false });
  });
  it('sameRecord: 둘 다 없음 → 같음, 하나만 → 다름', () => {
    expect(sameRecord(undefined, undefined)).toBe(true);
    expect(sameRecord(rec(), undefined)).toBe(false);
    expect(sameRecord(undefined, rec())).toBe(false);
  });
  it('sameRecord: 시각·상태·메모·사람이 다르면 다름', () => {
    expect(sameRecord(rec(), rec())).toBe(true);
    expect(sameRecord(rec(), rec('skip'))).toBe(false);
    expect(sameRecord(rec(), rec('done', { at: '2027-02-21T00:00:00.000Z' }))).toBe(false);
    expect(sameRecord(rec(), rec('done', { note: 'x' }))).toBe(false);
    expect(sameRecord(rec(), rec('done', { email: 'b@x' }))).toBe(false);
  });
  it.each(['admins', 'enrollment.managers', 'duty.managers.gate', 'training.managers.d-1', 'training.managers.' + 'x'.repeat(80), 'training.managers.가나'])(
    '역할 확인 id(%p)는 기록 열쇠로 쓸 수 있다',
    (k) => {
      const id = roleCheckId(k);
      expect(validId(id)).toBe(true);
      expect(id.startsWith('r_')).toBe(true);
    }
  );
  it('역할 확인 기록은 진행 숫자에 들어가지 않는다', () => {
    expect(progress({ [roleCheckId('admins')]: rec() }).done).toBe(0);
  });
  it('역할 확인 기록도 저장·읽기가 된다', () => {
    const f = withRecord({ v: 1, years: {} }, 2027, roleCheckId('duty.managers.gate'), rec());
    expect(cleanChecklist(JSON.parse(JSON.stringify(f))).years['2027'][roleCheckId('duty.managers.gate')]).toBeTruthy();
  });
  const role = (o: Partial<IHandoverRole> = {}): IHandoverRole => ({ key: 'a', role: 'r', people: ['김'], changedThisPrep: false, ...o });
  it('roleStatus: 바꾼 기록만으로는 확인이 아니다(2차 검토)', () => {
    expect(roleStatus(role({ changedThisPrep: true, changedAt: '2027-01-02T00:00:00Z' })).ok).toBe(false);
  });
  it('roleStatus: 확인을 누르면 ✔', () => {
    const c = roleStatus(role({ confirmedBy: '김', confirmedAt: '2027-02-01T00:00:00Z' }));
    expect(c.ok).toBe(true);
    expect(c.text).toContain('확인(김');
  });
  it('roleStatus: 확인한 뒤 담당자를 또 바꾸면 다시 확인', () => {
    const c = roleStatus(role({ confirmedAt: '2027-02-01T00:00:00Z', changedAt: '2027-02-02T00:00:00Z', changedThisPrep: true }));
    expect(c.ok).toBe(false);
    expect(c.text).toContain('다시 확인');
  });
  it('roleStatus: 확인보다 먼저 바꾼 것은 그대로 ✔', () => {
    expect(roleStatus(role({ confirmedAt: '2027-02-03T00:00:00Z', changedAt: '2027-02-02T00:00:00Z' })).ok).toBe(true);
  });
  it('roleStatus: 담당자 없음 / 비워 둠 확인', () => {
    expect(roleStatus(role({ people: [] })).text).toContain('담당자 없음');
    expect(roleStatus(role({ people: [], confirmedAt: '2027-02-03T00:00:00Z' })).text).toContain('비워 둠');
  });
  it('roleStatus: 확인 시각이 잘못돼도 멈추지 않는다', () => {
    expect(() => roleStatus(role({ confirmedAt: 'x', changedAt: 'y' }))).not.toThrow();
  });
  it('문서: 그대로 맡음 확인이 담당자 표에 나온다', () => {
    const x = buildHandoverXml(input({ roles: [{ key: 'a', role: '관리자', people: ['김'], changedThisPrep: false, confirmedBy: '박', confirmedAt: '2027-02-01T00:00:00Z' }] }));
    expect(x).toContain('✔ 확인(박');
  });
  it('문서: 담당자 장이 순서대로 할 일보다 앞이고, 새 담당자 칸이 있다', () => {
    const x = buildHandoverXml(input());
    expect(x.indexOf('2. 담당자')).toBeLessThan(x.indexOf('3. 순서대로 할 일'));
    expect(x).toContain('새 담당자');
  });
  it('문서: 테스트 주소에서 만들면 제목에 (테스트)', () => {
    expect(buildHandoverXml(input({ test: true }))).toContain('관리자 인수인계 문서 (테스트)');
    expect(buildHandoverXml(input())).not.toContain('(테스트)</w:t>');
  });
  it('문서: 기능별 동의 권한 표가 들어간다', () => {
    const x = buildHandoverXml(input({ extraScopes: EXTRA_SCOPES }));
    expect(x).toContain('기능을 처음 쓸 때 동의 창이 뜨는 권한');
    expect(x).toContain('User-PasswordProfile.ReadWrite.All');
  });
  it('문서: 영어 낱말을 글자 단위로 끊는 wordWrap=0을 쓰지 않는다(2차 검토)', () => {
    expect(handoverParts(input())['word/styles.xml']).not.toContain('wordWrap');
  });
  it('문서: 날짜·시각 사이는 붙임 빈칸(줄바꿈 안 됨)', () => {
    expect(buildHandoverXml(input({ recs: { files: rec() } }))).toMatch(/\d{4}\.\d{2}\.\d{2}\u00A0\d{2}:\d{2}/);
  });
  it('xmlText: \\r\\n은 \\n으로', () => expect(xmlText('a\r\nb\rc')).toBe('a\nb\nc'));
  it('문서: 평소 권한이 빈 목록이어도 표가 깨지지 않는다', () => {
    expect(wellFormed(buildHandoverXml(input({ scopes: [], extraScopes: [] })))).toBeUndefined();
  });
});

describe('2.4.x 2회차 인수인계: 1~2회차에 바뀐 내용이 체크리스트·문서·안내에 있다', () => {
  const step = (id: string): IYearStep => {
    const s = YEAR_STEPS.find((x) => x.id === id);
    expect(s).toBeTruthy();
    return s!;
  };
  const all = (id: string): string => {
    const s = step(id);
    return [s.title, s.what, s.where, s.when || '', s.perms || '', ...(s.cautions || [])].join(' ');
  };
  const every = JSON.stringify(YEAR_STEPS);

  it('권한 명단: 파일 이름·명단 옮기기 확인·버전 관리·경고 막대·지우지 말 것', () => {
    const h = all('handover');
    expect(h).toContain(ROLE_RECORD_FILE);
    expect(h).toContain('명단 옮기기 확인');
    expect(h).toContain('버전 관리');
    expect(h).toMatch(/지우거나/);
    // 설정 파일 명단은 사본일 뿐
    expect(h).toContain('편의 기능 설정.json');
    expect(every).not.toContain('관리자 목록이 비면');
    // 담당자 단계: 자기 명단만, 주간 계획 부장
    const m = all('managers');
    expect(m).toContain(ROLE_RECORD_FILE);
    expect(m).toContain('자기가 맡은 명단');
    expect(m).toContain('부서 관리자');
  });

  it('API·배포·커넥터 단계(N-40~N-42)', () => {
    const api = all('apiServer');
    ['daejin-rs-api', 'rs-report-sorter', '내 키 보기·지우기', 'lastUsedAt', 'admin-keys-reconcile', 'fix: true', 'RS_TOKEN_KEY', 'Asia/Seoul', '장치 코드'].forEach((w) => expect(api).toContain(w));
    const d = all('deploy');
    ['AZURE_FUNCTIONAPP_NAME_TEST', 'AZURE_API_URL_TEST', 'RS_SMOKE_KEY_TEST', 'rs-api', 'main', 'Required reviewers', 'API 서버(피클·Claude 연결)는 그대로 두기'].forEach((w) => expect(d).toContain(w));
    const c = all('connector');
    ['/setup/callback', '공용 클라이언트 흐름 허용', 'RS_MCP_REDIRECTS'].forEach((w) => expect(c).toContain(w));
    // 통합 전환 ②: API 시험은 테스트 함수 앱(없으면 내 컴퓨터)
    expect(all('integratedSwitch')).toContain('AZURE_FUNCTIONAPP_NAME_TEST');
  });

  it('주간 업무 계획 단계(N-39)는 사람 묶음에 있고 부서 공간 뒤에 온다', () => {
    const w = step('weeklyPlan');
    expect(w.group).toBe('people');
    expect(w.where).toContain('주간 업무 계획');
    const ids = orderedSteps().map((x) => x.id);
    expect(ids.indexOf('weeklyPlan')).toBeGreaterThan(ids.indexOf('deptSpaces'));
  });

  it('실행 프로그램 버전은 상수를 따르고, 돌아가기 주의에 2.3.6 차이를 적는다', () => {
    expect(all('integratedSwitch')).toContain(`(v${GRAPH_RUNBOOK_VERSION})`);
    expect(all('runnerTasks')).toContain(`v${GRAPH_RUNBOOK_VERSION}`);
    expect(all('runnerTasks')).toContain(ROLE_RECORD_FILE);
    const r = all('integratedSwitch');
    expect(r).toContain('2.3.6');
    expect(r).toContain('저장한 메시지');
    expect(r).toContain('대표 비밀번호');
  });

  it('잠금(학생 상세 정보·연수증·관리자 기록 폴더)과 연수 확인 경고', () => {
    expect(all('studentDetails')).toContain('담임 이메일이 비어 있는 반');
    expect(all('trainingDepts')).toContain('다시 확인 필요');
    expect(all('trainingDepts')).toContain('5분마다');
    expect(all('managers')).toContain('관리자 기록 폴더');
    const e = all('enrollAccounts');
    expect(e).toContain('막은 날 넣기');
    expect(e).toContain('글자 그대로');
  });

  it('예약 알림·당번·시험·설문·특별실', () => {
    expect(every).not.toMatch(/상위 개수 500(?!0)/);
    const ch = all('channels');
    ['상위 개수 5000', '페이지 매김', 'NotifyDate', '감독배정표'].forEach((w) => expect(ch).toContain(w));
    const dp = all('dutyPlan');
    expect(dp).toContain('11시 40분');
    // 10회차: 흐름이 매일 돌아 주말 당번 당일 알림도 그날 아침(앞 평일로 당기지 않음)
    expect(dp).toContain('그날 아침에 가고');
    expect(dp).toContain('월~일');
    expect(dp).not.toContain('그 앞 평일에 가고');
    expect(all('features')).toContain('Microsoft Forms');
    expect(all('rooms')).toContain(`${MAX_AHEAD_DAYS}일`);
    expect(all('rooms')).toContain('지난 예약');
  });

  it('저장한 메시지는 각 선생님 OneDrive, 옛 판 정리, NEIS 키 발급 계정(N-45)', () => {
    const u = all('userFiles');
    expect(u).toContain(`${SAVED_DIR}/${SAVED_NAME}`);
    expect(u).toContain('모든 버전 삭제');
    expect(all('neisCal')).toContain('누구 계정으로 받았는지');
  });

  it('handoverFacts: 낡은 값이 없고 새 사실이 있다', () => {
    const f = handoverFacts({ rootFolder: '보고서', feedbackEmail: 'boss@x.kr', dataFolder: 'D', appRootFolder: 'R' });
    const txt = f.map((x) => `${x.label}: ${x.value}`).join('\n');
    expect(txt).not.toMatch(/상위 개수 500(?!0)/);
    expect(txt).not.toContain('관리자 목록이 비면');
    expect(txt).not.toContain('시험은 내 컴퓨터에서 RS_APP_ENV=test)');
    [ROLE_RECORD_FILE, '명단 옮기기 확인', '버전 관리', 'boss@x.kr', 'AZURE_FUNCTIONAPP_NAME_TEST', 'RS_TOKEN_KEY', 'Asia/Seoul', 'NEIS 인증키', `${SAVED_DIR}/${SAVED_NAME}`, '페이지 매김', '보고서'].forEach((w) =>
      expect(txt).toContain(w)
    );
    // 라벨이 겹치지 않는다
    expect(new Set(f.map((x) => x.label)).size).toBe(f.length);
    // 문서에 넣어도 올바른 XML
    expect(wellFormed(buildHandoverXml(input({ facts: f })))).toBeUndefined();
    expect(buildHandoverXml(input())).toContain(ROLE_RECORD_FILE);
  });

  it('화면은 handoverFacts를 쓰고 관리 안내는 권한 명단을 말한다(번호 4가 빠지지 않음)', () => {
    const ui = fs.readFileSync(path.join(COMPONENTS, 'AdminYearChecklist.tsx'), 'utf8');
    expect(ui).toContain('facts: handoverFacts(');
    expect(ui).not.toContain('상위 개수 500,');
    const g = fs.readFileSync(path.join(COMPONENTS, 'AdminGuide.tsx'), 'utf8');
    expect(g).toContain('{ROLE_RECORD_FILE}');
    expect(g).not.toContain('이 파일을 지우면 config.ts의 feedbackEmail');
    expect(g).toContain('<h4>4. 설정과 소스</h4>');
    expect(g).not.toContain('<h4>5. ');
    expect(g).toContain('페이지 매김 켜기, 임계값 5000');
  });
});

describe('2.4.x 3회차 인수인계: 3회차에 바뀐 내용이 체크리스트·인수인계 문서·관리 안내에 있다', () => {
  const ROOT = path.join(__dirname, '../../../..');
  const src = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');
  const comp = (name: string): string => fs.readFileSync(path.join(COMPONENTS, name), 'utf8');
  const step = (id: string): IYearStep => {
    const s = YEAR_STEPS.find((x) => x.id === id);
    expect(s).toBeTruthy();
    return s!;
  };
  const all = (id: string): string => {
    const s = step(id);
    return [s.title, s.what, s.where, s.when || '', s.perms || '', ...(s.cautions || [])].join(' ');
  };
  const facts = (): string =>
    handoverFacts({ rootFolder: '보고서', feedbackEmail: 'boss@x.kr', dataFolder: 'D', appRootFolder: 'R' })
      .map((x) => `${x.label}: ${x.value}`)
      .join('\n');

  it('인수인계 요청·보호 시작·다음 기본 관리자: 체크리스트가 말하는 단추가 담당자·권한 화면에 그대로 있다', () => {
    const h = all('handover');
    const ui = comp('AdminRoles.tsx');
    ['반영하지 않고 지우기', '지금 값으로 보호 시작', '다음 기본 관리자 정하기', '기본 관리자 인수 확인', '지정 지우기', '요청한 분이 지금 이 명단에 없습니다', '아직 인수 확인 전입니다', '인수 확인을 마쳤습니다'].forEach((w) => {
      expect(h).toContain(w);
      expect(ui).toContain(w);
    });
    expect(h).toContain('담당자 인수인계 요청이 N건 있습니다');
    expect(ui).toContain('담당자 인수인계 요청이 {st.requests.length}건 있습니다');
    // 담당자는 파일을 고치지 못함(예전 '담당자가 저장한 판은 자기 역할 명단만' 글은 없어야)
    expect(h).not.toContain('담당자가 저장한 판은 자기 역할 명단만');
    expect(all('managers')).toContain('‘반영’해야 바뀝니다');
  });

  it('넓히는 칸 보호: 기능 공개 범위·부서 인원·같은 이름 연결 단계마다 알린다', () => {
    ['features', 'deptSpaces', 'homonyms'].forEach((id) => expect(all(id)).toContain('지금 값으로 보호 시작'));
    // 부서 인원은 관리자만 바꾼다(부서 관리자는 못 바꿈: 부서 공간 화면 글과 같게)
    expect(all('deptSpaces')).not.toContain('부서 관리자가 앱에서 더한');
    expect(comp('DeptSpaceView.tsx')).toContain('부서 인원과 부서 관리자는 학교 관리자가 ⚙️ 관리 › 부서 공간에서 바꿉니다');
  });

  it('파일 권한 맞추기는 권한 명단을 믿을 때만, 파일 권한 기록 파일은 지우지 않는다', () => {
    const h = all('handover');
    const { ROLES_WAIT_NOTE } = jest.requireActual('./centerFolder') as typeof import('./centerFolder');
    const { GRANT_FILE } = jest.requireActual('./classFileLock') as typeof import('./classFileLock');
    // 화면 안내의 첫 부분을 그대로 인용한다
    const quoted = '관리자·담당자 명단(권한 명단)을 아직 확인하지 못해 파일 권한은 그대로 두었습니다';
    expect(ROLES_WAIT_NOTE.indexOf(quoted)).toBe(0);
    expect(h).toContain(quoted);
    expect(h).toContain(`관리자 기록/${GRANT_FILE}`);
    expect(all('trainingDepts')).toContain('권한 명단을 믿을 수 있을 때만');
    expect(all('studentDetails')).toContain('지난 학년도와 미리 올린 새 학년도 파일은 관리자만');
    expect(all('studentDetails')).toContain('액세스 관리');
    expect(facts()).toContain(GRANT_FILE);
    const g = comp('AdminGuide.tsx');
    expect(g).toContain('{GRANT_FILE}');
  });

  it('연수증 확인 판정: 화면 꼬리표 글과 같고, 확인 보류는 확인 완료로 세지 않는다고 쓴다(R3C-1)', () => {
    const t = all('trainingDepts');
    const ui = comp('TrainingManage.tsx');
    expect(t).toContain('확인 완료로 세지 않습니다');
    expect(t).not.toContain('확인할 기록이 없어 그대로 인정합니다');
    ['예전 담당자가 확인함', '명단 보호 전에 남긴 확인', '확인 보류', '담당자 명단 확인 전이라 판정을 미룸', '다시 확인 필요'].forEach((w) => {
      expect(t).toContain(w);
      expect(ui).toContain(w);
    });
    // 예전 글: '이 버전 전에 예전 담당자가 남긴 표시'는 이제 인정(before)이라 틀린 말
    expect(t).not.toContain('이 버전 전에 예전 담당자가 남긴 표시');
    expect(all('managers')).toContain('메일 없이 이름만');
  });

  it('실행기 v19: 기본 관리자 다시 저장과 실행기 확인 결과 글이 화면과 같다', () => {
    const r = all('runnerTasks');
    const ui = comp('AdminGraphRunner.tsx');
    expect(r).toContain(`v${GRAPH_RUNBOOK_VERSION}`);
    expect(r).toContain('관리자·담당자 명단: 권한 명단 사용');
    expect(ui).toContain('관리자·담당자 명단: 권한 명단 사용');
    expect(r).toContain('이 화면에 저장한 명단 사용');
    expect(ui).toContain('관리자·담당자 명단: 이 화면에 저장한 명단 사용');
    // 기본 관리자를 바꿔 배포하면 '기본 관리자'가 다시 저장할 것으로 뜬다
    expect(ui).toContain("? '기본 관리자' : ''");
    expect(r).toContain('기본 관리자이(가) 실행기에 저장된 것과 다릅니다');
    expect(all('handover')).toContain('기본 관리자이(가) 실행기에 저장된 것과 다릅니다');
  });

  it('배포: 운영 배포 칸 이름이 release.yml과 같고, sppkg는 올리지 않으며(팀즈 탭은 운영 웹 주소), 옛 조각은 한 번 더 남는다', () => {
    const rel = src('.github/workflows/release.yml');
    const label = 'API 서버(피클·Claude 연결)는 그대로 두기';
    expect(rel).toContain(`description: '${label}`);
    expect(rel).toContain('skip_api');
    const d = all('deploy');
    expect(d).toContain(label);
    expect(d).not.toContain('‘API 서버는 그대로 두기’');
    expect(JSON.stringify(YEAR_STEPS)).not.toContain('API 서버(피클·Claude 연결)도 같은 버전으로 다시 올리기');
    expect(d).toContain('report-sorter.sppkg는 예전 SharePoint 웹 파트용이라 올리지 않습니다');
    expect(d).not.toContain('같은 버전의 sppkg');
    expect(src('.github/workflows/pages.yml')).toContain('assets-list.txt');
    expect(d).toContain('한 번 더 남겨');
    const f = facts();
    expect(f).toContain(label);
    expect(f).toContain('Teams 탭은 운영 웹 주소를 여는 탭이라');
    expect(src('api/README.md')).toContain(label);
  });

  it('웹 채널 권한 세 가지에 관리자 동의(웹 로그인이 함께 받는 권한과 같음)', () => {
    const auth = src('web/auth.ts');
    const m = /export const CHANNEL_GRAPH_SCOPES = \[([^\]]*)\]/.exec(auth);
    expect(m).toBeTruthy();
    const scopes = (m![1].match(/graph\.microsoft\.com\/([A-Za-z.]+)/g) || []).map((x) => x.replace('graph.microsoft.com/', ''));
    expect(scopes.length).toBe(3);
    const sc = all('scopes');
    scopes.forEach((x) => expect(sc).toContain(x));
    expect(sc).toContain('관리자 동의 허용');
  });

  it('저장한 메시지 옛 판: 앱의 판 지우기·AllSites.FullControl·관리자 손 순서(코드 상수 그대로)', () => {
    const { LEGACY_VERSIONS_ADMIN_STEPS } = jest.requireActual('./savedMsgs') as typeof import('./savedMsgs');
    const u = all('userFiles');
    expect(u).toContain('DeleteAll');
    expect(u).toContain('AllSites.FullControl');
    LEGACY_VERSIONS_ADMIN_STEPS.forEach((x) => expect(u).toContain(x));
    expect(src('src/webparts/reportSorter/services/store.ts')).toContain('versions/DeleteAll()');
    // 설정 파일 고치기 단추 이름이 화면과 같다
    expect(u).toContain('설정 파일 고치기');
    expect(comp('ReportSorter.tsx')).toContain('설정 파일 고치기');
    const sc = EXTRA_SCOPES.find((x) => x.scope === 'AllSites.FullControl');
    expect(sc && sc.why).toContain('옛 버전');
    expect(facts()).toContain('AllSites.FullControl');
  });

  it('API: 사람별 자료 묶음 수(RS_DATA_CACHE_PEOPLE 기본값이 코드와 같음)와 남의 특별실 예약 취소', () => {
    const ctxSrc = src('api/src/context.ts');
    const m = /RS_DATA_CACHE_PEOPLE\) \|\| (\d+)\)/.exec(ctxSrc);
    expect(m).toBeTruthy();
    const a = all('apiServer');
    expect(a).toContain('RS_DATA_CACHE_PEOPLE');
    expect(a).toContain(`기본 ${m![1]}명`);
    expect(facts()).toContain(`기본 ${m![1]}명, 함수 앱 설정 RS_DATA_CACHE_PEOPLE`);
    expect(src('api/README.md')).toContain('`RS_DATA_CACHE_PEOPLE`');
    // 38회차 R38F-4: API 쓰기(예약 취소 포함)는 2.4.4부터 닫혀 있어 API 예약 취소 안내는 빼고 닫힌 쓰기를 알림
    expect(a).not.toContain('room-cancel');
    expect(a).toContain('쓰기 작업은 키 종류와 상관없이 닫혀 있고');
    expect(src('api/src/ops.ts')).toContain("ctx.access.admin && ctx.keyRole === 'admin'");
    expect(all('rooms')).toContain('예약한 선생님께 1:1 채팅');
  });

  it('지도 당번 주말 문구·옛 며칠 전 알림 정리: 체크리스트 예시가 실제 문구 함수와 같다', () => {
    const { dutyWhen } = jest.requireActual('./dutyHtml') as typeof import('./dutyHtml');
    // 2026-12-19는 토요일: 10회차부터 당일 알림은 그날 '오늘'로 간다(예전 버전이 당겨 건 금요일 알림은 '내일(토)')
    expect(dutyWhen('2026-12-19', '2026-12-18')).toBe('내일(토)');
    expect(dutyWhen('2026-12-19', '2026-12-19')).toBe('오늘');
    const dp = all('dutyPlan');
    expect(dp).toContain('토요일 당번의 1일 전 = 금요일');
    expect(dp).toContain('한 통씩');
    expect(dp).toContain('며칠 전');
    expect(comp('DutyView.tsx')).toContain("예전에 다른 &lsquo;며칠 전&rsquo;으로 건 알림");
  });

  it('새 도메인 확인 칸·대표 비밀번호 새 모양과 휴지통·사용 기록 고친 흔적·학사력 기록 복구', () => {
    const st = all('staffM365');
    expect(st).toContain('(아직 쓰는 계정 없음)');
    expect(st).toContain('새 도메인(@도메인)으로 처음 만듭니다');
    const cr = comp('M365Create.tsx');
    expect(cr).toContain('(아직 쓰는 계정 없음)');
    expect(cr).toContain('새 도메인(@${domain})으로 처음 만듭니다');
    const { LEGACY_PW_RECYCLE_NOTE, PRIMARY_PW_TEMP, PRIMARY_PW_FILE } = jest.requireActual('./primaryPassword') as typeof import('./primaryPassword');
    const e = all('enrollAccounts');
    expect(LEGACY_PW_RECYCLE_NOTE).toContain('두 번째 단계 휴지통');
    expect(e).toContain('두 번째 단계 휴지통');
    expect(e).toContain(PRIMARY_PW_TEMP.split('/').pop()!);
    expect(e).toContain(PRIMARY_PW_FILE.split('/').pop()!);
    expect(e).toContain('글자 그대로');
    const auditSrc = src('src/webparts/reportSorter/services/audit.ts');
    expect(auditSrc).toContain("action: '⚠️ 사용 기록 파일에 고친 흔적'");
    expect(all('handover')).toContain('⚠️ 사용 기록 파일에 고친 흔적');
    expect(all('academicCal')).toContain('기록 복구');
    expect(comp('AdminAcademic.tsx')).toContain("'기록 파일이 손상되어 읽을 수 없습니다.");
  });

  it('인수인계 문서 사실과 관리 안내: 담당자가 명단을 직접 고친다는 옛 말이 없고, 기본 관리자 넘기는 세 단계가 있다', () => {
    const f = facts();
    expect(f).not.toContain('(담당자는 자기 명단만)');
    expect(f).toContain('인수인계 요청');
    expect(f).toContain('지금 값으로 보호 시작');
    ['다음 기본 관리자 정하기', '기본 관리자 인수 확인'].forEach((w) => expect(f).toContain(w));
    expect(f).toContain('boss@x.kr');
    const g = comp('AdminGuide.tsx');
    expect(g).not.toContain('믿을 수 있는 관리자·담당자가 저장한 판만 믿습니다');
    expect(g).toContain('&apos;다음 기본 관리자 정하기&apos;');
    expect(g).toContain('&apos;인수인계 요청&apos;');
    // 문서에 넣어도 올바른 XML(새 사실 포함)
    expect(wellFormed(buildHandoverXml(input({ facts: handoverFacts({ rootFolder: 'R', dataFolder: 'D', appRootFolder: 'A' }) })))).toBeUndefined();
  });

  it('도움말: 담당자끼리 바로 넘긴다는 옛 말 대신 인수인계 요청, 관리자의 남의 예약 취소', () => {
    const txt = JSON.stringify(GUIDES_ALL());
    expect(txt).not.toContain('담당자끼리 인수인계도 할 수 있습니다');
    expect(txt).toContain('인수인계 요청으로 남고 관리자가 반영합니다');
    expect(txt).toContain('관리자는 다른 선생님의 예약도 취소할 수 있고');
    expect(txt).toContain('✔? 다시 확인 필요');
  });
});

function GUIDES_ALL(): unknown {
  return (jest.requireActual('./guides') as typeof import('./guides')).GUIDES;
}

describe('2.4.x 4회차 인수인계: 4회차에 바뀐 내용이 체크리스트·인수인계 문서·관리 안내에 있다', () => {
  const ROOT = path.join(__dirname, '../../../..');
  const src = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');
  const comp = (name: string): string => fs.readFileSync(path.join(COMPONENTS, name), 'utf8');
  const all = (id: string): string => {
    const s = YEAR_STEPS.find((x) => x.id === id);
    expect(s).toBeTruthy();
    return [s!.title, s!.what, s!.where, s!.when || '', s!.perms || '', ...(s!.cautions || [])].join(' ');
  };
  const facts = (): string =>
    handoverFacts({ rootFolder: '보고서', feedbackEmail: 'boss@x.kr', dataFolder: 'D', appRootFolder: 'R' })
      .map((x) => `${x.label}: ${x.value}`)
      .join('\n');

  it('권한 명단: 학교 자료 링크 보호·요청 한도·관리자 명단 요청 거절·오래된 기본 관리자 판', () => {
    const h = all('handover');
    expect(h).toContain(GUARD_FIELDS_TEXT);
    expect(h).toContain(GUARD_LINKS_TEXT);
    expect(GUARD_LINKS_TEXT).toContain('학교 자료 링크(학생 통합 자료·선생님 통합 자료·학적변동 엑셀)');
    expect(h).not.toContain('학생 명단·시간표·수강 신청 파일');
    expect(h).toContain(`${REQUESTS_MAX}개`);
    expect(h).toContain(`${REQUESTS_MANY}개`);
    expect(h).toContain(`${ORIGIN_STALE_DAYS}일(약 4개월)`);
    expect(h).toContain(`${ORIGIN_STALE_VERSIONS}개`);
    expect(h).toContain('명단 다시 저장');
    // 화면 문구와 같다
    expect(h).toContain('기본 관리자 넘기기가 끝났습니다');
    expect(comp('AdminRoles.tsx')).toContain('기본 관리자 넘기기가 끝났습니다');
    expect(all('managers')).toContain('관리자 명단 바꾸기는 요청으로도 받지 않음');
    const f = facts();
    expect(f).toContain(GUARD_FIELDS_TEXT);
    expect(f).toContain(`${ORIGIN_STALE_DAYS}일(약 4개월)`);
    expect(f).toContain('관리자 명단 바꾸기 요청은 받지 않음');
    expect(f).toContain('지금 기본 관리자도 관리자로 남음');
    const g = comp('AdminGuide.tsx');
    expect(g).toContain('{ORIGIN_STALE_DAYS}일(약 4개월)');
    expect(g).toContain('{GUARD_FIELDS_TEXT}도 이 파일로 보호됩니다');
    expect(GUARD_FIELDS_TEXT).toContain('학교 자료와 당번표 링크');
  });

  it('파일 잠금: 넓은 그룹은 늘 빼고, 공유 링크가 남으면 정상이 아니며, 믿지 못할 기록은 보류', () => {
    const sd = all('studentDetails');
    ['사이트 구성원·방문자 그룹', '정상(초록)으로 보이지 않습니다', '액세스 관리', '지난 학년도 학생 정보 파일'].forEach((w) => expect(sd).toContain(w));
    expect(all('trainingDepts')).toContain('사이트 구성원·방문자 그룹');
    const h = all('handover');
    expect(h).toContain('보류');
    const f = facts();
    expect(f).toContain('‘보류’로 두고 아무도 빼지 않음');
    expect(f).toContain('사이트 구성원·방문자 그룹');
    expect(comp('AdminGuide.tsx')).toContain('&apos;보류&apos;로 두고 아무도 빼지 않습니다');
  });

  it('실행기 v20: 믿을 판이 없으면 지금 권한 명단에 있는 분만 쓴다(화면 문구와 같음)', () => {
    expect(all('runnerTasks')).toContain(`‘${PEOPLE_NARROWED}’`);
    expect(comp('AdminGraphRunner.tsx')).toContain('PEOPLE_NARROWED');
    const t = peopleSourceText('config (no version saved by the default admin) narrowed to the current role list').text;
    expect(t).toContain('(기본 관리자가 저장한 권한 명단 버전이 없음');
    expect(t).toContain(PEOPLE_NARROWED);
    expect(t).not.toContain('narrowed');
    const r = peopleSourceText('config (role list unreadable: (404) Not Found.) narrowed to the current role list').text;
    expect(r).toContain(PEOPLE_NARROWED);
    expect(r).not.toContain('narrowed');
    expect(peopleSourceText('config (role list missing)').text).not.toContain(PEOPLE_NARROWED);
  });

  it('API 서버: Graph 한도 숫자가 서버 소스와 같다', () => {
    const ctx = src('api/src/context.ts');
    expect(ctx).toMatch(/requestMs: 45 \* 1000/);
    expect(ctx).toMatch(/maxWaitSec: 20,/);
    expect(ctx).toMatch(/throttleBudgetSec: 60/);
    const a = all('apiServer');
    ['호출 하나 45초', '한 번 20초·모두 60초', '200초', '2분 안에', 'X-RS-Replayed: 1', '메일 주소로 찾은 옛 키', '관리자·담당자 명단(권한 명단 파일)은 1분마다'].forEach((w) =>
      expect(a).toContain(w)
    );
    // /setup '내 키' 화면 글(api/src/pages.ts)과 같은 말(9회차 R9U-8)
    expect(src('api/src/pages.ts')).toContain('메일 주소로 찾은 옛 키');
    expect(src('api/README.md')).toContain('`메일 주소로 찾은 옛 키`');
    expect(facts()).toContain('호출은 하나 45초');
  });

  it('지도 당번: 안내 문구 저장 문구가 새 동작(내일 이후만 바꿔 끼움)과 맞고 체크리스트도 같다', () => {
    const d = comp('DutyView.tsx');
    expect(d).toContain('setRMsg(REMIND_NOTICE_SAVED)');
    expect(d).not.toContain('이미 걸어 둔 예약은 그대로이니');
    // 5회차(R4U-7): 같은 탭 아래 막대와 같은 할 일('예약하기' 한 번 더)로 맞춤
    expect(REMIND_NOTICE_SAVED).toContain('내일 이후 알림을 새 문구로 바꿔 끼웁니다. 오늘 갈 알림은 그대로');
    expect(REMIND_NOTICE_SAVED).toContain("'예약하기'");
    const p = all('dutyPlan');
    ['함께 지우기', '그대로 두기', '내일 이후', '앱의 예전 버전이 걸어 둔 주말 당번 알림 N건', '예약 현황'].forEach((w) => expect(p).toContain(w));
    expect(d).toContain("'함께 지우기'");
    expect(d).toContain('앱의 예전 버전이 걸어 둔 주말 당번 알림 {outdated.length}건');
    expect(d).toContain('이 기간 예약 현황');
  });

  it('배포: 처음 올린 뒤 할 일·점검·정보 버전 확인·새 버전 안내 문구가 실제와 같다', () => {
    const dp = all('deploy');
    expect(dp).toContain(NEW_VERSION_TEXT.split('.')[0]);
    expect(dp).toContain('점검·정보의 앱 버전이 새 버전인지 확인');
    expect(dp).not.toContain('sppkg 버전');
    expect(dp).toContain('처음 운영에 올린 뒤 한 번');
    expect(dp).toContain('예약하기');
    expect(src('.github/workflows/release.yml')).toContain('점검·정보의 버전이 새 버전인지 확인');
    expect(facts()).not.toContain('앱 카탈로그의 버전 칸');
  });

  it('선생님 설정 파일 지난 판: 관리자 한꺼번에 지우기 단추를 손으로 지우는 순서보다 먼저 안내한다', () => {
    const u = all('userFiles');
    const at = u.indexOf(`‘${USER_VERSIONS_BUTTON}’`);
    expect(at).toBeGreaterThan(-1);
    expect(at).toBeLessThan(u.indexOf(LEGACY_VERSIONS_ADMIN_STEPS[0]));
    expect(comp('UserVersionsClean.tsx')).toContain('USER_VERSIONS_BUTTON');
    const gd = fs.readFileSync(path.join(SERVICES, 'guides.ts'), 'utf8');
    expect(gd).toContain(USER_VERSIONS_BUTTON);
    expect(facts()).toContain(`‘${USER_VERSIONS_BUTTON}’`);
  });
});

describe('2.4.x 5회차 인수인계: 5회차에 바뀐 내용이 체크리스트·인수인계 문서·관리 안내·사용 안내에 있다', () => {
  const ROOT = path.join(__dirname, '../../../..');
  const src = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');
  const comp = (name: string): string => fs.readFileSync(path.join(COMPONENTS, name), 'utf8');
  const all = (id: string): string => {
    const s = YEAR_STEPS.find((x) => x.id === id);
    expect(s).toBeTruthy();
    return [s!.title, s!.what, s!.where, s!.when || '', s!.perms || '', ...(s!.cautions || [])].join(' ');
  };
  const facts = (): string =>
    handoverFacts({ rootFolder: '보고서', feedbackEmail: 'boss@x.kr', dataFolder: 'D', appRootFolder: 'R' })
      .map((x) => `${x.label}: ${x.value}`)
      .join('\n');
  const guides = (): string => fs.readFileSync(path.join(SERVICES, 'guides.ts'), 'utf8');

  it('인수인계 요청: 고친 사람 기록 문구가 화면(roles.ts)과 같고, 확인 전에는 반영하지 않는다고 안내한다', () => {
    const h = all('handover');
    const roles = src('src/webparts/reportSorter/services/roles.ts');
    ['고친 사람 기록으로도 이분', '고친 사람 기록으로는 다른 분', '누가 남겼는지 확인하지 못함', '확인 중…'].forEach((w) => {
      expect(h).toContain(w);
      expect(roles).toContain(w);
    });
    expect(h).toContain('모든 요청을 견주며');
    expect(facts()).toContain('고친 사람 기록으로도 이분');
    expect(comp('AdminGuide.tsx')).toContain('&apos;고친 사람&apos;과 견준 결과');
  });

  it('명단 옮기기 확인: 넓은 값·확인되지 않은 링크는 받지 않는다(화면 문구 그대로)', () => {
    const w = '권한 명단 파일에 적혀 있었지만 받지 않은 값';
    expect(all('handover')).toContain(w);
    expect(comp('AdminRoles.tsx')).toContain(w);
    expect(facts()).toContain(w);
    expect(comp('AdminGuide.tsx')).toContain(w);
  });

  it('기본 관리자 넘기기 끝: 명단 다시 저장 → 넘기기 기록 지우기 순서', () => {
    const ui = comp('AdminRoles.tsx');
    ['기본 관리자 넘기기가 끝났습니다', '넘기기 기록 지우기', '명단 다시 저장'].forEach((w) => {
      expect(all('handover')).toContain(w);
      expect(ui).toContain(w);
      expect(comp('AdminGuide.tsx')).toContain(w);
    });
    const h = all('handover');
    expect(h.indexOf('‘명단 다시 저장’을 먼저 누르고')).toBeGreaterThan(-1);
  });

  it('파일 권한 보류·이 사이트에 붙은 팀 그룹: 체크리스트·문서·관리 안내가 같은 말을 한다', () => {
    const lock = src('src/webparts/reportSorter/services/classFileLock.ts');
    expect(lock).toContain('앱이 전에 넣었을 수 있는 분');
    expect(all('handover')).toContain('앱이 전에 넣었을 수 있는 분');
    expect(facts()).toContain('앱이 전에 넣었을 수 있는 분');
    ['이 사이트에 붙은 팀의 구성원 그룹'].forEach((w) => {
      expect(all('handover')).toContain(w);
      expect(facts()).toContain(w);
      expect(comp('AdminGuide.tsx')).toContain(w);
    });
    // 예전 문구도 그대로(4회차 시험)
    expect(facts()).toContain('사이트 구성원·방문자 그룹');
  });

  it('연수 확인 보류: 담당자 화면과 선생님 화면 문구를 모두 안내한다', () => {
    const t = all('trainingDepts');
    expect(t).toContain('⏸ 확인 보류: 담당자 명단 확인 전이라 판정을 미룸');
    expect(t).toContain('⏸ 제출 · 확인 보류');
    expect(comp('TrainingParts.tsx')).toContain('제출 · 확인 보류');
    expect(guides()).toContain('**⏸ 제출 · 확인 보류**');
  });

  it('API: 요청 하나 200초, 끊긴 쓰기 다시 보내기 2분·X-RS-Replayed(서버 소스와 같음), 30분은 없다', () => {
    const server = src('api/src/server.ts');
    expect(server).toMatch(/RS_LATE_KEEP_MS\) \|\| 2 \* 60 \* 1000/);
    expect(server).toMatch(/RS_OP_TIMEOUT_MS\) \|\| 200 \* 1000/);
    expect(server).toContain("'X-RS-Replayed', '1'");
    const a = all('apiServer');
    ['2분 안에', 'X-RS-Replayed: 1', 'RS_LATE_KEEP_MS', 'Idempotency-Key'].forEach((w) => expect(a).toContain(w));
    expect(a).not.toContain('30분 안에');
    const f = facts();
    expect(f).toContain('2분 안에');
    expect(f).toContain('X-RS-Replayed: 1');
    expect(f).not.toContain('30분 안에');
  });

  it('웹 채널 권한: 올릴 때 묻고, 관리자 승인 안내는 승인 필요 오류일 때만(권한 이름은 코드와 같음)', () => {
    const auth = src('web/auth.ts');
    expect(auth).toContain('ChannelMessage.Send, Team.ReadBasic.All, Channel.ReadBasic.All');
    const sc = all('scopes');
    expect(sc).toContain('채널 기능에 필요한 권한을 학교 관리자가 승인해야 합니다');
    expect(auth).toContain('채널 기능에 필요한 권한을 학교 관리자가 승인해야 합니다');
    expect(all('weeklyPlan')).toContain('채널에 올리기');
  });

  it('주간 계획 Word 다시 만들기·지도 당번 예약하기 규칙·내려받기 안내', () => {
    expect(all('weeklyPlan')).toContain('Word만 다시 만들기');
    expect(src('src/webparts/reportSorter/services/weeklyPlan.ts')).toContain('Word만 다시 만들기');
    const dp = all('dutyPlan');
    ['오늘', '내일 이후', '그대로 두기', '함께 지우기'].forEach((w) => expect(dp).toContain(w));
    expect(comp('DutyView.tsx')).toContain("{ cancelText: '그대로 두기', safe: true }");
    expect(guides()).toContain('**그대로 두기**(기본)');
    const { DOWNLOAD_HINT } = jest.requireActual('./download') as typeof import('./download');
    const head = DOWNLOAD_HINT.split(' 내려받기를')[0];
    expect(all('smoke')).toContain(head);
    expect(guides()).toContain('앱을 열 때마다 한 번만');
  });

  it(`실행기 v${GRAPH_RUNBOOK_VERSION}: 권한 명단 파일이 없으면 기본 관리자만, 당번표 링크는 보호한 값`, () => {
    expect(GRAPH_RUNBOOK_VERSION).toBeGreaterThanOrEqual(21);
    expect(all('deploy')).toContain(`실행 프로그램 v${GRAPH_RUNBOOK_VERSION}`);
    const g = comp('AdminGuide.tsx');
    expect(g).toContain('v{GRAPH_RUNBOOK_VERSION} 실행기는 앱처럼 권한 명단 파일이 없으면 기본 관리자만 믿고');
    expect(src('src/webparts/reportSorter/services/graphRunbook.ts')).toContain('dutyFiles');
  });

  it("남은 '판'(파일 버전 뜻)을 '버전'으로: 체크리스트·인수인계 문서·관리 안내·사용 안내", () => {
    const texts = [
      YEAR_STEPS.map((s) => [s.title, s.what, s.where, s.when || '', s.perms || '', ...(s.cautions || [])].join(' ')).join('\n'),
      EXTRA_SCOPES.map((x) => x.why).join('\n'),
      facts(),
      comp('AdminGuide.tsx'),
      (jest.requireActual('./guides') as typeof import('./guides')).GUIDES.map((g) => g.lines.map((l) => l.text).join('\n')).join('\n')
    ].join('\n');
    // '판정'·'판단'만 남는다
    const left = (texts.match(/.{0,8}판(?!정|단).{0,4}/g) || []).filter((x) => !/게시판|칠판/.test(x));
    expect(left).toEqual([]);
  });
});

describe('2.4.x 6회차 인수인계: 6회차에 바뀐 내용이 체크리스트·인수인계 문서·관리 안내·사용 안내에 있다', () => {
  const ROOT = path.join(__dirname, '../../../..');
  const src = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');
  const comp = (name: string): string => fs.readFileSync(path.join(COMPONENTS, name), 'utf8');
  const all = (id: string): string => {
    const s = YEAR_STEPS.find((x) => x.id === id);
    expect(s).toBeTruthy();
    return [s!.title, s!.what, s!.where, s!.when || '', s!.perms || '', ...(s!.cautions || [])].join(' ');
  };
  const factList = (): { label: string; value: string }[] =>
    handoverFacts({ rootFolder: '보고서', feedbackEmail: 'boss@x.kr', dataFolder: 'D', appRootFolder: 'R' });
  const fact = (label: string): string => {
    const f = factList().find((x) => x.label === label);
    expect(f).toBeTruthy();
    return f!.value;
  };
  const guides = (): string => fs.readFileSync(path.join(SERVICES, 'guides.ts'), 'utf8');
  const before = (text: string, a: string, b: string): void => {
    expect(text.indexOf(a)).toBeGreaterThanOrEqual(0);
    expect(text.indexOf(b)).toBeGreaterThan(text.indexOf(a));
  };

  it('채널 권한: 두 번 거절은 단정하지 않고 앱을 다시 열 때까지 멈춤, 관리자 승인 글은 승인 오류일 때만(Entra 자리·클라이언트 ID)', () => {
    const auth = src('web/auth.ts');
    const sc = all('scopes');
    // 옛 설명(두 번째 거절도 관리자 승인 필요로 단정) 없음
    expect(sc).not.toContain('두 번째로 거절했거나');
    expect(sc).toContain('채널 기능을 멈췄습니다');
    expect(auth).toContain('채널 기능을 멈췄습니다');
    expect(sc).toContain('앱을 닫았다 다시 열기 전까지');
    expect(auth).toContain('앱을 닫았다 다시 열기 전까지');
    expect(sc).toContain('실제로 왔을 때만');
    // 관리자에게 알리는 자리는 코드(entraAppWhere, 학사력·일정 오류와 같은 글이 되게 env에 둠, R8U-6)와 같은 길, 클라이언트 ID는 웹 앱 설정과 같음
    expect(auth).toContain('entraAppWhere');
    expect(src('src/webparts/reportSorter/services/env.ts')).toContain('앱 등록 › 모든 애플리케이션');
    const id = (JSON.parse(src('web/public/app-config.json')) as { clientId: string }).clientId;
    expect(id).toBeTruthy();
    [sc, fact('채널 권한(웹 버전)')].forEach((t) => {
      expect(t).toContain('앱 등록 › 모든 애플리케이션');
      expect(t).toContain(id);
      expect(t).toContain('채널 기능에 필요한 권한을 학교 관리자가 승인해야 합니다');
    });
    const g = comp('AdminGuide.tsx');
    expect(g).toContain('관리자 승인 필요 오류가 실제로 왔을 때만');
    // 채널이 아닌 추가 권한 창: 같은 단추를 다시
    expect(auth).toContain("같은 단추를 다시 누르고 창에서 '동의'(Accept)를 눌러 주세요");
    expect(sc).toContain('같은 단추를 다시 누르고');
    expect(guides()).toContain('앱을 닫았다 다시 열기 전까지 창이 다시 뜨지 않으니');
  });

  it('인수인계 요청: 반영 직전 다시 확인과 반영하지 않는 까닭 세 가지가 화면 글과 같다', () => {
    const { REQUEST_CHANGED_MSG } = jest.requireActual('./roleGuard') as typeof import('./roleGuard');
    const h = all('handover');
    const rg = src('src/webparts/reportSorter/services/roleGuard.ts');
    expect(h).toContain(REQUEST_CHANGED_MSG);
    ['이 마지막으로 바꾼 요청이라 반영하지 않았습니다', '반영 직전에 요청한 분을 다시 확인하지 못해 반영하지 않았습니다. 잠시 뒤 다시 눌러 주세요.'].forEach((w) => {
      expect(h).toContain(w);
      expect(rg).toContain(w);
    });
    expect(fact('권한 명단(지우지 말 것)')).toContain('다시 확인하지 못했으면 반영하지 않고');
    expect(comp('AdminGuide.tsx')).toContain('다시 확인하지 못했으면 반영하지 않고');
  });

  it(`실행기 v${GRAPH_RUNBOOK_VERSION}: 명단 확인 전에는 더하기만, 배포 순서는 명단 확인 먼저 → 자동 작업 다시 준비하기`, () => {
    expect(GRAPH_RUNBOOK_VERSION).toBeGreaterThanOrEqual(22);
    expect(src('src/webparts/reportSorter/services/graphRunbook.ts')).toContain('heldRemove');
    expect(comp('AdminGraphRunner.tsx')).toContain('명은 빼지 않음');
    expect(all('runnerTasks')).toContain('…N명은 빼지 않음’과 그 까닭');
    // 7회차: 명단 확인 전·예전 실행기에서는 '켜기/끄기·요일·시각 저장'이 막힘(R6F-2), 상속 중인 폴더는 기다림(R6C-2)
    expect(all('runnerTasks')).toContain('막히고 ‘자동 작업 다시 준비하기’로 안내');
    expect(all('runnerTasks')).toContain('상속을 끊지 않고 기다립니다');
    const deploy = fact('소스와 배포');
    expect(deploy).toContain(`실행 프로그램 v${GRAPH_RUNBOOK_VERSION}`);
    before(deploy, '명단 옮기기 확인', '자동 작업 다시 준비하기');
    before(all('deploy'), '‘명단 옮기기 확인’(또는 ①의', '그다음 ‘자동 작업 다시 준비하기’');
    before(comp('AdminGuide.tsx'), '&apos;명단 옮기기 확인&apos;(이미 옮겼으면', '그다음 &apos;자동 작업 다시 준비하기&apos;');
  });

  it('지도 당번 선생님도 보호: 올린 뒤 지금 값으로 보호 시작을 한 번 더', () => {
    const { GUARD_FIELDS_TEXT: fields, GUARD_LINKS_TEXT: links } = jest.requireActual('./roleGuard') as typeof import('./roleGuard');
    expect(fields).toContain('지도 당번 선생님');
    expect(links).toContain('지도 당번 선생님');
    const dp = all('dutyPool');
    expect(dp).toContain('지금 값으로 보호 시작');
    expect(dp).toContain('보호한 값으로 되돌립니다');
    expect(all('deploy')).toContain('지도 당번 선생님 값을 보고 ‘지금 값으로 보호 시작’');
    expect(fact('권한 명단(지우지 말 것)')).toContain('지도 당번 선생님)을 올린 뒤에는 관리자가 한 번 더 누름');
    expect(comp('AdminGuide.tsx')).toContain('(예: 지도 당번 선생님)을 올린 뒤에는 한 번 더 누름');
  });

  it('기본 관리자 넘기기 기록: 지난 기본 관리자는 끝난 날과 함께 남고, 넘기기 전 확인 판정은 그대로', () => {
    expect(src('src/webparts/reportSorter/services/adminRecord.ts')).toContain('pastOrigins: past.slice(-20)');
    const h = all('handover');
    expect(h).toContain('다음 기본 관리자를 정한 분');
    expect(h).toContain('최근 20번');
    expect(h).toContain('판정이 그대로 유지됩니다');
    const f = fact('기본 관리자(잠김 대비)');
    expect(f).toContain('다음 기본 관리자를 정한 분');
    expect(f).toContain('최근 20번');
    expect(f).toContain('판정이 그대로');
    expect(comp('AdminGuide.tsx')).toContain('판정이 그대로입니다');
  });

  it('지도 당번 알림: 두 기기가 겹쳐도 0통·2통이 되지 않고, 오늘 예전 알림은 그대로', () => {
    // 두 화면 모두 오늘 알림 날도 다시 읽어 겹침을 정리한다
    const dv = comp('DutyView.tsx');
    expect((dv.match(/dedupeToday:/g) || []).length).toBeGreaterThanOrEqual(2);
    const dp = all('dutyPlan');
    expect(dp).not.toContain('내일 이후 것은 하나만 남깁니다');
    expect(dp).toContain('하나도 안 남거나 두 통이 남지 않고 한 통만 남습니다');
    expect(dp).toContain('이번 예약 전부터 걸려 있던 알림은');
    expect(fact('예약 알림 흐름(Power Automate)')).toContain('0통·2통이 되지 않음');
    expect(guides()).toContain('한 통만 남습니다');
  });

  it('반별 학생 정보 파일 첫 잠금: 손으로 공유한 분은 빼지 않고 이름을 보이며, 필요 없으면 액세스 관리에서 뺌', () => {
    const lock = src('src/webparts/reportSorter/services/classFileLock.ts');
    expect(lock).toContain('new GrantBook(marks, true)');
    expect(lock).toContain('외 ${list.length - max}명');
    const sd = all('studentDetails');
    expect(sd).toContain('손으로 공유한 분');
    expect(sd).toContain('외 N명');
    expect(sd).toContain('액세스 관리’에서 뺍니다');
    expect(fact('폴더 권한')).toContain('손으로 공유한 분으로 보아 빼지 않고');
    expect(comp('AdminGuide.tsx')).toContain('손으로 공유한 분으로 보아 빼지 않고');
    // 기록 파일이 없어졌을 때 설명이 학생 정보 파일과 연수증 파일을 나눠 말한다(R6C-1: 학생 정보 파일은 처음 맞출 때처럼 알림)
    expect(all('handover')).toContain('학생 정보 파일에서는 처음 맞출 때처럼 이미 있던 분(옛 담임일 수도 있음)을 빼지 않고 ‘반별로 남은 분’으로 알립니다');
    // 손 공유로 보는 것은 처음 맞출 때만, 그 뒤 줄 없는 파일은 앱이 넣은 분으로, 믿지 못한 기록은 보류, 저장 실패는 알림(R6C-1)
    expect(all('handover')).toContain('처음 맞출 때(이 앱 버전에서 처음이거나 기록 파일이 없을 때)만');
    expect(all('handover')).toContain('믿지 못하는 기록에 줄이 없으면 그 파일은 ‘보류’');
    expect(sd).toContain('반별로 남은 분');
    expect(sd).toContain('파일 권한 기록을 저장하지 못했습니다');
    expect(fact('폴더 권한')).toContain('믿지 못하는 기록에 줄이 없으면 보류');
    expect(comp('AdminGuide.tsx')).toContain('처음 맞출 때(이 앱 버전에서 처음이거나 기록 파일이 없을 때)만');
  });

  it('기능 화면 오류 카드: 한국어 안내와 접은 관리자용 자세히(화면 글과 같음)', () => {
    const vb = comp('ViewBoundary.tsx');
    ['이 화면에서 예상하지 못한 문제가 생겼습니다', '관리자용 자세히', '🔄 다시 열기'].forEach((w) => {
      expect(vb).toContain(w);
      expect(all('smoke')).toContain(w);
      expect(fact('오류·개선 요청')).toContain(w);
      expect(guides()).toContain(w);
    });
    expect(comp('AdminGuide.tsx')).toContain('관리자용 자세히');
  });
});

describe('8회차 인수인계: 8회차에 바뀐 동작이 체크리스트·인수인계 문서·관리 안내·README에 있다', () => {
  const ROOT = path.join(__dirname, '../../../..');
  const src = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');
  const all = (id: string): string => {
    const s = YEAR_STEPS.find((x) => x.id === id)!;
    return [s.title, s.what, s.where, s.when || '', s.perms || '', ...(s.cautions || [])].join(' ');
  };
  const fact = (label: string): string =>
    handoverFacts({ rootFolder: '보고서', feedbackEmail: 'boss@x.kr', dataFolder: 'D', appRootFolder: 'R' }).find((x) => x.label === label)!.value;
  const guide = (): string => fs.readFileSync(path.join(COMPONENTS, 'AdminGuide.tsx'), 'utf8');

  it('예전 SharePoint 웹 파트(2.4.0): 두 막대의 화면 글과 같은 말로 안내한다', () => {
    const down = runnerDowngradeText(cleanTaskConfig({ runbookVersion: 11 }), { runbookVersion: GRAPH_RUNBOOK_VERSION })!;
    expect(down.startsWith(RUNNER_DOWNGRADE_HEAD)).toBe(true);
    expect(LEGACY_PAGE_NOTE).toContain(`‘${RUNNER_DOWNGRADE_HEAD}’`);
    // 페이지에 남은 웹 파트는 2.3.6이 아니라 2.4.0(2026-12-15에 sppkg 2.4.0을 한 번 올림, R9F-9)
    expect(LEGACY_PAGE_NOTE).toContain('앱 2.4.0 그대로');
    expect(LEGACY_PAGE_NOTE).not.toContain('2.3.6 그대로');
    const leg = legacyEditText([{ name: 'a.xlsx', at: '2026-12-16T01:00:00Z' }])!;
    expect(leg.startsWith(`${LEGACY_EDIT_HEAD}(`)).toBe(true);
    expect(LEGACY_PAGE_NOTE).toContain(`‘${LEGACY_EDIT_HEAD}(…)에 예전 학생 파일이 고쳐졌습니다’`);
    expect(src('src/webparts/reportSorter/components/LegacyFileBar.tsx')).toContain('text="확인했습니다"');
    expect(LEGACY_PAGE_NOTE).toContain('‘확인했습니다’');
    expect(all('deploy')).toContain(LEGACY_PAGE_NOTE);
    expect(fact('예전 SharePoint 웹 파트(2.4.0)')).toContain(LEGACY_PAGE_NOTE);
    expect(guide()).toContain('{LEGACY_PAGE_NOTE}');
    expect(src('README.md')).toContain('SharePoint 페이지에 남은 예전 웹 파트는 앱 2.4.0에 머물고');
    // 예전 웹 파트가 열리는 'SharePoint'로 내려받기를 권하지 않음
    expect(all('smoke')).not.toContain('웹 Teams나 SharePoint)');
  });

  it('실행기 준비 기록 파일과 빨간 막대', () => {
    expect(RUNNER_MARK_FILE).toBe('관리자 기록/실행기 준비 기록.json');
    expect(RUNNER_MARK_NOTE).toContain(`‘00. 앱 설정/${RUNNER_MARK_FILE}’`);
    expect(all('runnerTasks')).toContain(RUNNER_MARK_NOTE);
    expect(fact('예전 SharePoint 웹 파트(2.4.0)')).toContain(RUNNER_MARK_NOTE);
    expect(guide()).toContain('{RUNNER_MARK_FILE}');
  });

  it('학생 정보 파일 맞춤 기록(classYears·classPending)과 2.4.0 학교 주의', () => {
    ['classYears', 'classPending', '‘모두 맞춤’ 표시', '앱 2.4.0이 이미 처음 맞춤을 한 학교'].forEach((w) => {
      expect(all('handover')).toContain(w);
      expect(fact('폴더 권한')).toContain(w);
    });
    expect(all('studentDetails')).toContain('처음 잠글 때 건너뛴 반');
    expect(guide()).toContain('&apos;모두 맞춤&apos; 표시');
  });

  it('기본 관리자 후보: 화면의 막대 글·단추와 같은 말', () => {
    expect(handoverGuessText('x')).toContain('앞 기본 관리자로 보이는 분: x');
    expect(src('src/webparts/reportSorter/components/AdminRoles.tsx')).toContain('text="앞 기본 관리자로 적기"');
    [all('handover'), fact('기본 관리자(잠김 대비)'), guide()].forEach((t) => {
      expect(t).toMatch(/앞 기본 관리자로 보이는 분/);
      expect(t).toMatch(/앞 기본 관리자로 적기/);
    });
    expect(fact('기본 관리자(잠김 대비)')).not.toContain('지금 담당자가 한 번 더');
    expect(fact('기본 관리자(잠김 대비)')).not.toContain('버전의 고친 분으로 앞 기본 관리자를 찾아 봄');
  });

  it('예전 커넥터 키, 내 설정 버전 글', () => {
    [all('apiServer'), fact('API 서버(피클·Claude 연결)')].forEach((t) => expect(t).toContain('앱 2.3.6 때 만든 Claude 커넥터 키로 보임'));
    // 10회차 R10C-3: 다시 연결해도 저절로 지우지 않고, 지금 쓰고 있을 수 있다는 경고
    [all('apiServer'), fact('API 서버(피클·Claude 연결)')].forEach((t) => {
      expect(t).toContain('저절로 지워지지 않습니다');
      expect(t).toContain('쓰지 않는 것이 확실할 때');
      expect(t).not.toMatch(/서버가 함께 지웁니다|\(Claude\) 커넥터 키|앞 버전\(2\.3\.6\)/);
    });
    expect(src('api/src/pages.ts')).toContain('앱 2.3.6 때 만든 Claude 커넥터 키');
    expect(fact('소스와 배포')).toContain('‘⚙️ 내 설정’ 창 맨 아래');
    expect(src('README.md')).toContain('`⚙️ 내 설정` 창 맨 아래');
    expect(src('src/webparts/reportSorter/services/version.ts')).toContain('`편의 기능 ${version}`');
  });
});

describe('9회차 인수인계: 9회차에 바뀐 동작이 체크리스트·인수인계 문서·관리 안내·README에 있다', () => {
  const ROOT = path.join(__dirname, '../../../..');
  const src = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');
  const all = (id: string): string => {
    const s = YEAR_STEPS.find((x) => x.id === id)!;
    return [s.title, s.what, s.where, s.when || '', s.perms || '', ...(s.cautions || [])].join(' ');
  };
  const fact = (label: string): string =>
    handoverFacts({ rootFolder: '보고서', feedbackEmail: 'boss@x.kr', dataFolder: 'D', appRootFolder: 'R' }).find((x) => x.label === label)!.value;
  const guide = (): string => fs.readFileSync(path.join(COMPONENTS, 'AdminGuide.tsx'), 'utf8');

  it('실행기 v24: 배포 뒤 다시 준비하기 한 번, 학생 명단 맞추기가 정식 이름을 봄', () => {
    expect(RUNNER_REPREPARE_NOTE).toContain(`이 버전은 v${GRAPH_RUNBOOK_VERSION}`);
    expect(RUNNER_REPREPARE_NOTE).toContain('‘자동 작업 다시 준비하기’를 한 번');
    expect(RUNNER_REPREPARE_NOTE).toContain(`v${ROSTER_RUNBOOK_VERSION}부터 학생 명단 맞추기가 학생 시트 비고의 정식 이름`);
    expect(all('deploy')).toContain(RUNNER_REPREPARE_NOTE);
    expect(fact('소스와 배포')).toContain(RUNNER_REPREPARE_NOTE);
    expect(guide()).toContain('{RUNNER_REPREPARE_NOTE}');
    expect(all('runnerTasks')).toContain('전출이면 그 줄을 빼고 전입이면 줄을 하나 더 넣지 않으며');
    expect(src('README.md')).toContain('`자동 작업 다시 준비하기`를 한 번 누릅니다');
  });

  it('정식 이름 규칙: 같은 줄·버리는 값·쉼표·모호·이어받기·API를 체크리스트·인수인계가 같은 글로', () => {
    ["'-'·'없음'", 'LIAN, ZHIXUN', '확인을 묻습니다', '낱말 단위', '같은 학년도 다시 올리기', '이어받지 않습니다', '번호·학번으로만 찾고 이름·정식 이름은 쓰지 않습니다'].forEach((w) =>
      expect(FORMAL_NAME_RULES).toContain(w)
    );
    // 미리 보기 글(newYear.formalCarryText)과 같은 말
    expect(src('src/webparts/reportSorter/services/newYear.ts')).toContain('같은 학생을 확실히 찾지 못해 이어받지 않습니다');
    expect(all('rosterStudents')).toContain(FORMAL_NAME_RULES);
    expect(all('rosterStudents')).not.toContain("'정식 이름을 이어받지 않습니다'");
    expect(fact('학생 정식 이름(외국 이름)')).toContain(FORMAL_NAME_RULES);
    expect(guide()).toContain('&apos;없음&apos;처럼 비어 있음을 뜻하는 값은 읽지 않음');
    expect(src('README.md')).toContain('## 학생 정식 이름');
    // 10회차 R10F-7: API 답에는 정식 이름을 넣지 않는다
    expect(src('api/README.md')).toContain('정식 이름은 찾기에만 쓰고 답');
  });

  it('배포 확인·되돌리기: 웹·API 두 실행, 2.4.0은 정식 이름을 모름', () => {
    const md = src('README.md');
    expect(md).toContain('웹(`Deploy web version to GitHub Pages`)과 API(`API 서버(피클 연결)`)');
    expect(md).not.toContain('두 실행(운영 배포·API 서버)');
    expect(md).toContain('다시 배포하지 말고');
    // 38회차 R38F-1: 2.4.0으로 되돌려도 API는 지침 전 버전이라 그대로 둠(웹만)
    expect(ROLLBACK_24_NOTE).toContain('2.4.0(웹)은 학생 시트 비고의 정식 이름을 모릅니다');
    expect(ROLLBACK_24_NOTE).toContain('지금 운영 그대로 두고 웹만 되돌아감');
    expect(ROLLBACK_24_NOTE).toContain('v23으로 내려감');
    expect(guide()).toContain('Teams를 완전히 닫았다 다시 열고');
    expect(guide()).not.toContain('SharePoint 앱(sppkg) 버전은 테넌트 속성');
  });

  it('실행기 빨간 막대·준비 기록 실패, 기본 관리자 막대 하나', () => {
    expect(RUNNER_MARK_FAIL_LINE).toContain('실행기 준비 기록');
    expect(RUNNER_MARK_NOTE).toContain('실행기 준비 기록을 적지 못했다는 말이 붙으니');
    expect(RUNNER_MARK_NOTE).toContain('②③은 ‘켜기/끄기·요일·시각 저장’만 다시 눌러도');
    [all('handover'), fact('기본 관리자(잠김 대비)'), guide()].forEach((t) => {
      expect(t).toMatch(/넘기기 기록 지우기.{0,6}를 먼저 누르면 짐작한 분도/);
    });
    [all('handover'), fact('기본 관리자(잠김 대비)')].forEach((t) => expect(t).toContain('지난 버전으로 짐작한 분이 있습니다: 이름(메일)'));
    expect(src('src/webparts/reportSorter/components/AdminRoles.tsx')).toContain('권한 명단 파일의 지난 버전으로 짐작한 분이 있습니다: ');
    expect(all('handover') + fact('폴더 권한')).toMatch(/지워지거나 다시 만들어졌으면 모든 학년도를 끝까지 맞출 때/);
  });
});
