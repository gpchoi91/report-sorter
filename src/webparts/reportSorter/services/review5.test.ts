// 검토 5회차 고침(F1, F2, F3, F6, F7, F10, F11) 되풀이 시험. 이름·계정·학번은 모두 지어낸 것이다
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import { DATA_FOLDER, DEFAULT_CONFIG, STUDENT_FILE_NAME, openConfiguredFile, resolveConfiguredFile } from './config';
import { friendlyError } from './graph';
import { graphRunbookScript, GRAPH_RUNBOOK_VERSION } from './graphRunbook';
import { midUploadFromSheets, readSenRows, senValueOk } from './midYear';
import { planSenCarry, readStudents, rowsForSheet, senCarryText, studentRecords } from './newYear';
import { REPAIR_MAX_ROUNDS, repairDeep, repairMojibake } from './textRepair';
import { BLANK_CELL, accountCell, courseListHead, senCopy, showSenColumn } from './accountCells';

const HEAD = ['학번', '학년', '반', '번호', '이름', 'MS 계정', '센스쿨 계정', '동아리', '비고'];

describe('F1 새 학년도 바꾸기: 센스쿨 계정 이어받기', () => {
  // 지금(2026학년도) 학생 시트
  const cur = [
    HEAD,
    ['10101', '1', '1', '1', '가나', '26_10101@x.kr', 'sena01', '', ''],
    ['10102', '1', '1', '2', '다라', '26_10102@x.kr', 'senb02', '', ''],
    ['30101', '3', '1', '1', '마바', '24_30101@x.kr', 'senc03', '', '']
  ];
  // 다음 학년도 명단: 학번이 바뀌고 MS 계정은 그대로, 3학년은 졸업
  const next = readStudents([
    ['학번', '학년', '반', '번호', '이름', 'MS 계정'],
    ['20301', '2', '3', '1', '가나', '26_10101@x.kr'],
    ['20502', '2', '5', '2', '다라', '26_10102@x.kr'],
    ['10101', '1', '1', '1', '사아', '27_10101@x.kr']
  ]).list;

  it('다른 학년도는 학번이 아니라 MS 계정으로 같은 학생을 찾아 이어받는다', () => {
    const c = planSenCarry(cur, next, false);
    expect(c.carried).toBe(2);
    expect(c.dropped).toBe(1);
    const rows = rowsForSheet(HEAD, studentRecords(next, undefined, c.senOf)).rows;
    expect(rows.map((r) => [r[0], r[6]])).toEqual([
      ['10101', ''],
      ['20301', 'sena01'],
      ['20502', 'senb02']
    ]);
    expect(senCarryText(c)).toMatch(/^센스쿨 계정 2명 이어받음, 1명 비워짐\./);
  });

  it('새 학년도 같은 학번(10101) 새 학생에게 작년 10101 학생 값을 넘기지 않는다', () => {
    const c = planSenCarry(cur, next, false);
    expect(c.senOf(next.find((s) => s.id === '10101')!)).toBe('');
  });

  it('MS 계정이 없으면 이름과 지난 학년(두 쪽 모두 한 명뿐)으로 찾는다(검토 6회차 G1, 생년월일은 보지 않음)', () => {
    const curB = [
      ['학번', '학년', '반', '번호', '이름', 'MS 계정', '센스쿨 계정'],
      ['10101', '1', '1', '1', '가나', '', 'sena01'],
      ['10102', '1', '1', '2', '다라', '', 'senb02'],
      ['10103', '1', '1', '3', '다라', '', 'senc03']
    ];
    const up = readStudents([
      ['학번', '학년', '반', '번호', '이름'],
      ['20101', '2', '1', '1', '가나'],
      ['20102', '2', '1', '2', '다라']
    ]).list;
    const c = planSenCarry(curB, up, false);
    expect(c.carried).toBe(1);
    expect(c.senOf(up[0])).toBe('sena01');
    expect(c.senOf(up[1])).toBe('');
  });

  it('같은 MS 계정이 둘이면 아무에게도 넘기지 않는다', () => {
    const dup = [HEAD, ['10101', '1', '1', '1', '가나', 'a@x.kr', 'sena01', '', ''], ['10102', '1', '1', '2', '다라', 'a@x.kr', 'senb02', '', '']];
    // 3학년으로 올려 이름과 지난 학년으로도 찾지 못하게 한다
    const up = readStudents([['학번', '학년', '반', '번호', '이름', 'MS 계정'], ['30101', '3', '1', '1', '가나', 'a@x.kr']]).list;
    expect(planSenCarry(dup, up, false).carried).toBe(0);
  });

  it('올린 값이 있으면 그 값을 쓰고, 같은 학년도는 학번과 이름으로 이어받는다', () => {
    const up = readStudents([
      ['학번', '학년', '반', '번호', '이름', 'MS 계정', '센스쿨 계정'],
      ['10101', '1', '1', '1', '가나', '', 'newa01'],
      ['10102', '1', '1', '2', '다라', '', '']
    ]).list;
    const c = planSenCarry(cur, up, true);
    const rows = rowsForSheet(HEAD, studentRecords(up, undefined, c.senOf)).rows;
    expect(rows.map((r) => r[6])).toEqual(['newa01', 'senb02']);
  });

  it('지금 시트에 센스쿨 계정이 하나도 없으면 미리 보기 줄을 보이지 않는다', () => {
    const blank = [HEAD, ['10101', '1', '1', '1', '가나', 'a@x.kr', '', '', '']];
    expect(senCarryText(planSenCarry(blank, next, false))).toBeUndefined();
    expect(senCarryText(planSenCarry(undefined, next, false))).toBeUndefined();
  });
});

describe('F2 학기 중 다시 올리기: 시트 판정', () => {
  it("'학생' 시트는 학번·이름·센스쿨 계정만 있어도 학생 정보로 읽고 센스쿨 열도 읽는다", () => {
    const u = midUploadFromSheets([{ file: 'f.xlsx', sheet: '학생', rows: [HEAD, ['10101', '1', '1', '1', '가나', 'a@x.kr', 'sena01', '', '']] }]);
    expect(u.sen.map((s) => [s.id, s.value])).toEqual([['10101', 'sena01']]);
    expect(u.used.join(' ')).toMatch(/센스쿨 계정 1명/);
  });

  it('다른 이름의 학번·센스쿨 계정 시트는 센스쿨 계정으로 읽는다', () => {
    const u = midUploadFromSheets([{ file: 'f.xlsx', sheet: '받은 아이디', rows: [['학번', '센스쿨 계정'], ['10101', 'sena01']] }]);
    expect(u.sen.length).toBe(1);
    expect(u.details.length).toBe(0);
  });

  it('동아리 시트에 센스쿨 계정 열이 있으면 말없이 버리지 않고 알린다', () => {
    const u = midUploadFromSheets([{ file: 'f.xlsx', sheet: '학생 동아리 편성', rows: [['학번', '이름', '동아리', '센스쿨 계정'], ['10101', '가나', '축구부', 'sena01']] }]);
    expect(u.sen).toEqual([]);
    expect(u.warnings.join(' ')).toMatch(/센스쿨 계정 열은 읽지 않았습니다/);
  });
});

describe('F3 깨진 한글 되돌리기', () => {
  const enc = (s: string): string => Buffer.from(s, 'utf8').toString('latin1');
  it.each([1, 2, 3, 4, 5, 7])('%i번 깨진 글자도 되돌린다', (k) => {
    let s = '1-3 10301 가나다';
    for (let i = 0; i < k; i++) s = enc(s);
    expect(repairMojibake(s)).toBe('1-3 10301 가나다');
    expect(repairDeep({ a: [s] })).toEqual({ a: ['1-3 10301 가나다'] });
  });
  it('한도는 20번이고 정상 글자는 그대로', () => {
    expect(REPAIR_MAX_ROUNDS).toBe(20);
    expect(repairMojibake('café 가나')).toBe('café 가나');
  });
  it('실행기 v14가 이어받는 기록을 한 번 고쳐 표시해 두고 다시 저장한다', () => {
    const s = graphRunbookScript();
    expect(GRAPH_RUNBOOK_VERSION).toBeGreaterThanOrEqual(14);
    expect(s).toMatch(/function Prev-History/);
    expect(s).toMatch(/function Fix-Text/);
    expect(s).toMatch(/\$res\.textFixed = \$true/);
    expect((s.match(/Prev-History \$prev\.body/g) || []).length).toBeGreaterThanOrEqual(2);
  });
});

describe('F6 센스쿨 계정 값 검사', () => {
  it.each(['sen 01', 'sen01/pw1234', 'sen01:abcd', 'sen01,abcd', '비밀번호 1234', 'password1'])('%s 는 받지 않는다', (v) => {
    expect(senValueOk(v)).toBe(false);
  });
  it.each(['sena01', 'kim.a_01', 'senb02@senedu.kr'])('%s 는 받는다', (v) => {
    expect(senValueOk(v)).toBe(true);
  });
  it('받지 않은 줄은 학번과 줄만 알리고 값·이름은 적지 않는다', () => {
    const r = readSenRows([
      ['학번', '이름', '센스쿨 계정'],
      ['10101', '가나', 'sena01'],
      ['10102', '다라', 'senb02 / qwer1234']
    ]);
    expect(r.list.map((x) => x.id)).toEqual(['10101']);
    const w = r.warnings.join(' ');
    expect(w).toContain('10102(엑셀 3줄)');
    expect(w).not.toContain('qwer1234');
    expect(w).not.toContain('다라');
  });
});

describe('F7 통합 자료를 찾지 못했을 때(404)', () => {
  const nf = (): Error => Object.assign(new Error('itemNotFound'), { status: 404 });
  const data = { rosterDriveId: 'D0', settings: {} } as never;

  it('기본 경로와 폴더 읽기 권한 안내를 보인다', async () => {
    const g = {
      download: async () => {
        throw nf();
      },
      getItemByPath: async () => undefined
    } as never;
    const e = await openConfiguredFile(g, DEFAULT_CONFIG, data, 'roster').catch((x) => x as Error);
    const t = friendlyError(e);
    expect((e as { status?: number }).status).toBe(404);
    expect(t).toContain(`${DATA_FOLDER}/${STUDENT_FILE_NAME}`);
    expect(t).toContain("관리자에게 알려 주세요. 관리자는 열리는데 선생님만 이 글이 보이면 '01. 학교 자료' 폴더 읽기 권한 문제입니다.");
  });

  it('선생님 통합 자료 경로가 없을 때도 같은 안내', async () => {
    const g = { getItemByPath: async () => undefined } as never;
    const e = await resolveConfiguredFile(g, DEFAULT_CONFIG, data, 'schedule').catch((x) => x as Error);
    expect(friendlyError(e)).toMatch(/폴더 읽기 권한 문제입니다/);
  });

  it('연결한 링크가 404여도 같은 안내', async () => {
    const g = {
      resolveShare: async () => {
        throw nf();
      }
    } as never;
    const d = { rosterDriveId: 'D0', settings: { files: { roster: 'https://x/a' } } } as never;
    const e = await resolveConfiguredFile(g, DEFAULT_CONFIG, d, 'roster').catch((x) => x as Error);
    expect(friendlyError(e)).toMatch(/파일·연결에 넣은 링크.*관리자에게 알려 주세요.*폴더 읽기 권한 문제입니다/);
  });

  it('다른 404는 예전처럼 짧은 안내', () => {
    expect(friendlyError(nf())).toMatch(/^파일이나 폴더를 찾지 못했습니다/);
  });
});

describe('F10, F11 수업 명단 계정 칸', () => {
  const some = [{ email: 'a@x.kr', senAccount: 'sena01' }, { email: 'b@x.kr' }, { email: '', senAccount: '' }];
  it("첫 열은 '순번', 센스쿨 계정 열은 한 명이라도 있을 때만", () => {
    expect(courseListHead(some)).toEqual(['순번', '학번', '이름', 'MS 계정', '센스쿨 계정']);
    expect(courseListHead([{ email: 'a@x.kr' }])).toEqual(['순번', '학번', '이름', 'MS 계정']);
    expect(showSenColumn([{ senAccount: ' ' }])).toBe(false);
  });
  it("빈 칸은 '—'", () => {
    expect(accountCell('')).toBe(BLANK_CELL);
    expect(accountCell(undefined)).toBe('—');
    expect(accountCell(' sena01 ')).toBe('sena01');
  });
  it('센스쿨 계정 복사: 세미콜론으로 구분(11회차 g3), 없는 학생 수를 알린다', () => {
    const c = senCopy(some)!;
    expect(c.text).toBe('sena01');
    expect(c.done).toContain('센스쿨 계정 없는 학생 2명 제외');
    const all = senCopy([{ senAccount: 'a1' }, { senAccount: 'b2' }])!;
    expect(all.text).toBe('a1; b2');
    expect(all.done).not.toContain('제외');
    expect(senCopy([{ email: 'a@x.kr' }])).toBeUndefined();
  });
});
