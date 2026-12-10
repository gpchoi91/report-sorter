import * as fs from 'fs';
import * as path from 'path';
import {
  IChecklistFile,
  IStepRecord,
  IYearStep,
  YEAR_GROUPS,
  YEAR_STEPS,
  changedThisPrep,
  cleanChecklist,
  defaultChecklistYear,
  goReady,
  progress,
  withRecord,
  yearRecords
} from './yearChecklist';
import { FEATURE_TABS } from './guides';
import { buildHandoverXml, handoverFileName, handoverParts, IHandoverInput, orderedSteps, xmlText } from './handoverDoc';

const COMPONENTS = path.join(__dirname, '../../../../src/webparts/reportSorter/components');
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

const rec = (state: 'done' | 'skip' = 'done', extra: Partial<IStepRecord> = {}): IStepRecord => ({ state, by: '최기쁨', email: 'a@x', at: '2027-02-20T01:00:00.000Z', ...extra });

function input(over: Partial<IHandoverInput> = {}): IHandoverInput {
  return {
    year: 2027,
    appName: '대진고 편의 기능',
    appVersion: '1.76.0',
    madeBy: '최기쁨',
    madeAt: new Date(2027, 1, 20, 9, 5),
    recs: {},
    roles: [{ role: '관리자', people: ['최기쁨'], changedThisPrep: true, changedAt: '2027-01-02T00:00:00Z', changedBy: '최기쁨' }],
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
    const noYearlyWork = ['features', 'texts', 'tabs', 'polls', 'log', 'yearList'];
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
  it.each(['__proto__', '', '1abc', 'a b', 'x'.repeat(60)])('항목 id %p는 막는다', (id) => {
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
        roles: [{ role: '연수 <담당>', people: ['P&Q', '"R"'], changedThisPrep: false }],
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
    expect(x).toContain('☑ 끝남 (최기쁨');
    expect(x).toContain('➖ 해당 없음');
    expect(x).toContain('☐ 아직');
  });
  it('메모가 있으면 넣고, 줄바꿈은 Word 줄바꿈으로', () => {
    const x = buildHandoverXml(input({ recs: { files: rec('done', { note: '하나\n둘' }) } }));
    expect(x).toContain('하나</w:t><w:br/><w:t xml:space="preserve">둘');
  });
  it('담당자 없는 역할은 (없음), 안 바뀐 역할 표시', () => {
    const x = buildHandoverXml(input({ roles: [{ role: '정문 지도 담당자', people: [], changedThisPrep: false }] }));
    expect(x).toContain('(없음)');
    expect(x).toContain('이번 준비 기간에 안 바뀜');
    expect(x).toContain('기록 없음');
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
