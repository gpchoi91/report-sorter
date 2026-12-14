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
  yearRecords
} from './yearChecklist';
import { FEATURE_TABS, featureTabs } from './guides';
import { REQUIRED_SCOPES } from './version';
import { buildHandoverXml, handoverFacts, handoverFileName, handoverParts, IHandoverInput, IHandoverRole, orderedSteps, roleStatus, xmlText } from './handoverDoc';
import { ROLE_RECORD_FILE } from './adminRecord';
import { SAVED_DIR, SAVED_NAME } from './savedMsgs';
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
    const noYearlyWork = ['texts', 'tabs', 'polls', 'log', 'yearList'];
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
  it('순서는 묶음 순서를 따른다', () => {
    const order = orderedSteps().map((s) => YEAR_GROUPS.findIndex((g) => g.key === s.group));
    expect(order).toEqual(order.slice().sort((a, b) => a - b));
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
    ['AZURE_FUNCTIONAPP_NAME_TEST', 'AZURE_API_URL_TEST', 'RS_SMOKE_KEY_TEST', 'rs-api', 'main', 'Required reviewers', 'API 서버(피클·Claude 연결)도 같은 버전으로 다시 올리기'].forEach((w) => expect(d).toContain(w));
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
    expect(e).toContain('막은 날 직접 확인함');
    expect(e).toContain('글자 그대로');
  });

  it('예약 알림·당번·시험·설문·특별실', () => {
    expect(every).not.toMatch(/상위 개수 500(?!0)/);
    const ch = all('channels');
    ['상위 개수 5000', '페이지 매김', 'NotifyDate', '감독배정표'].forEach((w) => expect(ch).toContain(w));
    const dp = all('dutyPlan');
    expect(dp).toContain('6시 40분');
    expect(dp).toContain('앞 평일');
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
