// 검토 6회차 고침(G1, G3, G5, G7, G9, G10, G11) 되풀이 시험. 이름·계정·학번은 모두 지어낸 것이다
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import { DATA_FOLDER, DEFAULT_CONFIG, resolveConfiguredFile } from './config';
import { friendlyError } from './graph';
import { graphRunbookScript } from './graphRunbook';
import { ROSTER_WAIT_TEXT, cleanTaskConfig, oldRunnerText } from './graphRunner';
import { midUploadFromSheets } from './midYear';
import { checkStudents, planSenCarry, readStudents, rowsForSheet, senCarryText, studentRecords } from './newYear';
import { INyHistory, withHistory } from './newYearApply';
import { msCopyDone, senCopy } from './accountCells';
import { PASSWORD_HEADERS } from './m365Center';

const HEAD = ['학번', '학년', '반', '번호', '이름', 'MS 계정', '센스쿨 계정', '동아리', '비고'];
const p2 = (n: number): string => String(n).padStart(2, '0');
const NAMES = ['가람', '나래', '다솜', '라온', '마루', '바다', '사랑', '아라', '자람', '차미', '카라', '타래', '파랑', '하늘'];

/**
 * 실제 모양을 흉내 낸 지금(2026학년도) '학생' 시트: 모든 학년 MS 계정이 26_지금학번, 생년월일 열 없음.
 * 학년마다 4개 반 × 14명, 센스쿨 계정은 모두 있음
 */
function currentSheet(): string[][] {
  const rows = [HEAD];
  for (let g = 1; g <= 3; g++)
    for (let c = 1; c <= 4; c++)
      NAMES.forEach((nm, i) => {
        const id = `${g}${p2(c)}${p2(i + 1)}`;
        rows.push([id, String(g), String(c), String(i + 1), `${nm}${g}${c}`, `26_${id}@x.kr`, `sen${id}`, '', '']);
      });
  return rows;
}

/** 다음 학년도 명단: 1·2학년이 한 학년 올라 반이 섞이고(반 = 지금 반 % 4 + 1), 3학년은 졸업, 신입생 14명 */
function nextList(mail: 'new' | 'blank' | 'old', extra: string[] = []): ReturnType<typeof readStudents> {
  const cur = currentSheet();
  const up: string[][] = [['학번', '학년', '반', '번호', '이름', 'MS 계정'].concat(extra.length ? ['지난 학번'] : [])];
  cur.slice(1).forEach((r) => {
    const g = Number(r[1]);
    if (g >= 3) return;
    const c = (Number(r[2]) % 4) + 1;
    const id = `${g + 1}${p2(c)}${r[3].padStart(2, '0')}`;
    const mailText = mail === 'new' ? `27_${id}@x.kr` : mail === 'old' ? r[5] : '';
    up.push([id, String(g + 1), String(c), r[3], r[4], mailText].concat(extra.length ? [r[0]] : []));
  });
  NAMES.forEach((nm, i) => up.push([`101${p2(i + 1)}`, '1', '1', String(i + 1), `${nm}신입`, mail === 'new' ? `27_101${p2(i + 1)}@x.kr` : '']));
  return readStudents(up);
}

describe('G1 센스쿨 계정 이어받기: 실제 모양(MS 계정이 학년 전환 때 바뀜, 생년월일 없음)', () => {
  const cur = currentSheet();
  const moving = 2 * 4 * NAMES.length; // 1·2학년 112명

  it('MS 계정이 27_새학번으로 바뀐 명단(2월 보통 순서)도 이름과 지난 학년으로 거의 모두 이어받는다', () => {
    const list = nextList('new').list;
    const c = planSenCarry(cur, list, false);
    expect(c.carried).toBe(moving);
    // 3학년 56명만 비워지고 모두 졸업생으로 센다
    expect(c.dropped).toBe(4 * NAMES.length);
    expect(c.droppedTop).toBe(c.dropped);
    const rows = rowsForSheet(HEAD, studentRecords(list, undefined, c.senOf)).rows;
    const moved = list.find((s) => s.name === '가람11')!;
    expect(rows.find((r) => r[0] === moved.id)![6]).toBe('sen10101');
    // 신입생에게는 넘어가지 않는다(같은 학번 101xx였던 지난해 1학년 값이 가지 않게)
    expect(rows.filter((r) => r[4].indexOf('신입') >= 0).every((r) => r[6] === '')).toBe(true);
  });

  it('MS 계정 칸이 비어도, 바꾸기 전 주소 그대로여도 이어받는다', () => {
    expect(planSenCarry(cur, nextList('blank').list, false).carried).toBe(moving);
    expect(planSenCarry(cur, nextList('old').list, false).carried).toBe(moving);
  });

  it("'지난 학번' 열이 있으면 이름이 겹쳐도 그 열로 찾는다", () => {
    // 지금 시트에 같은 이름·같은 학년 학생을 하나 더 둬서 이름으로는 못 찾게 한다
    const dupCur = cur.concat([['10115', '1', '1', '15', '가람11', '26_10115@x.kr', 'senDup', '', '']]);
    const byName = planSenCarry(dupCur, nextList('new').list, false);
    expect(byName.senOf(nextList('new').list.find((s) => s.name === '가람11')!)).toBe('');
    const withPrev = nextList('new', ['지난 학번']).list;
    const c = planSenCarry(dupCur, withPrev, false);
    expect(c.senOf(withPrev.find((s) => s.name === '가람11')!)).toBe('sen10101');
  });

  it("'지난 계정' 열로도 찾고, 그 학번·계정의 이름이 다르면 쓰지 않는다", () => {
    const up = readStudents([
      ['학번', '학년', '반', '번호', '이름', 'MS 계정', '지난 계정'],
      ['20201', '2', '2', '1', '가람11', '27_20201@x.kr', '26_10101@x.kr'],
      ['20202', '2', '2', '2', '다른이름', '27_20202@x.kr', '26_10102@x.kr']
    ]).list;
    const c = planSenCarry(cur, up, false);
    expect(c.senOf(up[0])).toBe('sen10101');
    expect(c.senOf(up[1])).toBe('');
  });

  it('지난해 같은 학번 학생의 주소가 새 학생 MS 계정 칸에 있어도 이름이 다르면 넘기지 않는다', () => {
    const up = readStudents([
      ['학번', '학년', '반', '번호', '이름', 'MS 계정'],
      ['10101', '1', '1', '1', '새학생', '26_10101@x.kr']
    ]).list;
    expect(planSenCarry(cur, up, false).carried).toBe(0);
  });

  it("'유급' 열에 표시한 학생은 같은 학년에서 찾고, 표시가 없으면 한 학년 낮은 학생만 본다", () => {
    const up = readStudents([
      ['학번', '학년', '반', '번호', '이름', '유급'],
      ['10301', '1', '3', '1', '가람11', '유급'],
      ['20301', '2', '3', '1', '나래12', '']
    ]).list;
    const c = planSenCarry(cur, up, false);
    expect(c.senOf(up[0])).toBe('sen10101');
    expect(c.senOf(up[1])).toBe('sen10202');
  });

  it('두 쪽 가운데 한쪽이라도 같은 이름·학년이 둘이면 비운다', () => {
    const up = readStudents([
      ['학번', '학년', '반', '번호', '이름'],
      ['20101', '2', '1', '1', '가람11'],
      ['20102', '2', '1', '2', '가람11']
    ]).list;
    expect(planSenCarry(cur, up, false).carried).toBe(0);
  });

  it("'지움'으로 적은 학생은 이어받지 않고 비운다", () => {
    const up = readStudents([
      ['학번', '학년', '반', '번호', '이름', 'MS 계정', '센스쿨 계정'],
      ['20101', '2', '1', '1', '가람11', '', '지움']
    ]).list;
    const c = planSenCarry(cur, up, false);
    expect(c.carried).toBe(0);
    expect(rowsForSheet(HEAD, studentRecords(up, undefined, c.senOf)).rows[0][6]).toBe('');
  });

  it('미리 보기 글에 생년월일이 없고, 찾는 순서·졸업생·3월에 채우기를 알린다', () => {
    const t = senCarryText(planSenCarry(cur, nextList('new').list, false))!;
    expect(t).toMatch(/^센스쿨 계정 112명 이어받음, 56명 비워짐\./);
    expect(t).not.toContain('생년월일');
    expect(t).toContain("'지난 학번'");
    expect(t).toContain('3학년(졸업생)');
    expect(t).toContain('3월');
  });
});

describe('G3 새 학년도 읽기도 센스쿨 값 검사', () => {
  const up = [
    ['학번', '학년', '반', '번호', '이름', 'MS 계정', '센스쿨 계정', '센스쿨 비밀번호'],
    ['10101', '1', '1', '1', '가가', 'a@x.kr', 'abc12 / pw9999', 'pw9999'],
    ['10102', '1', '1', '2', '나나', 'b@x.kr', '지움', ''],
    ['10103', '1', '1', '3', '다다', 'c@x.kr', 'good.id_1', '']
  ];

  it('아이디 모양이 아닌 값은 넣지 않고 학번·줄만 알리며, 비밀번호 열을 알린다', () => {
    const r = readStudents(up);
    expect(r.list.map((s) => s.senAccount || '')).toEqual(['', '', 'good.id_1']);
    expect(r.list[1].senClear).toBe(true);
    const text = r.issues.map((i) => i.text).join(' ');
    expect(text).toContain('10101(엑셀 2줄)');
    expect(text).not.toContain('pw9999');
    expect(text).not.toContain('abc12');
    expect(text).toContain('비밀번호 열은 읽지 않았습니다');
    expect(checkStudents(r.list).map((i) => i.text).join(' ')).not.toContain('pw9999');
    expect(studentRecords(r.list).map((x) => x.known.sen)).toEqual(['', '', 'good.id_1']);
  });

  it('학기 중 올리기와 같은 결과(넣는 학생은 같은 학번)', () => {
    const m = midUploadFromSheets([{ file: 'f', sheet: 'Sheet1', rows: up }]);
    const fill = m.sen.filter((x) => !x.clear).map((x) => x.id);
    const ny = readStudents(up).list.filter((s) => !!s.senAccount).map((s) => s.id);
    expect(ny).toEqual(fill);
  });
});

describe('G5 2월 새 학년도 명단은 3월 1일 전 실행기가 맞추지 않음', () => {
  const rec = (year: number, extra: Partial<INyHistory> = {}): INyHistory =>
    ({ at: '2027-02-20T00:00:00Z', by: 'a', year, parts: ['학생 명단'], backups: [{ kind: 'roster', driveId: 'd', id: 'b', name: 'n' }], status: 'done', ...extra }) as INyHistory;

  it('학생 명단을 바꾼 끝난 기록의 학년도를 설정에 적는다', () => {
    const s = withHistory({} as never, [rec(2027)]);
    expect(s.newYear!.rosterYear).toBe(2027);
  });

  it('되돌린 기록은 명단 학년도로 치지 않는다(표시가 없어짐)', () => {
    const s = withHistory({ newYear: { history: [], rosterYear: 2027 } } as never, [rec(2027, { rolledBackAt: '2027-02-21T00:00:00Z' })]);
    expect(s.newYear!.rosterYear).toBeUndefined();
  });

  it('실행기는 설정의 명단 학년도가 크면 줄을 넣거나 빼기 전에 멈추고 기록 줄을 남긴다', () => {
    const ps = graphRunbookScript();
    const at = ps.indexOf('function Task-Roster(');
    const wait = ps.indexOf('if ($ry -gt $year)', at);
    const firstWrite = ps.indexOf("Wb-Do $rf $sh 'POST'", at);
    expect(ps).toContain('$st.body.newYear.rosterYear');
    expect(wait).toBeGreaterThan(at);
    expect(wait).toBeLessThan(firstWrite);
    expect(ps.slice(wait, firstWrite)).toContain("note = 'newYearRoster'");
    expect(ROSTER_WAIT_TEXT).toBe('새 학년도 명단이라 3월 1일 전에는 맞추지 않습니다');
  });
});

describe('G7 실행기 예전 버전 글 하나', () => {
  const cfg = (v: number | undefined, on: boolean): ReturnType<typeof cleanTaskConfig> => {
    const c = cleanTaskConfig({ features: { roster: { on, days: [1], time: '06:30' } } });
    return { ...c, runbookVersion: v };
  };
  it('관리 첫 화면은 켜진 작업이 있을 때만, 실행기 탭은 늘, 같은 글을 보인다', () => {
    expect(oldRunnerText(cfg(13, false), 14)).toBeUndefined();
    const tab = oldRunnerText(cfg(13, false), 14, false)!;
    expect(tab).toContain('구독 소유자이면서 전역 관리자');
    expect(oldRunnerText(cfg(13, true), 14)).toContain('구독 소유자이면서 전역 관리자');
    expect(oldRunnerText(cfg(undefined, true), 14)).toContain('버전 모름');
    expect(oldRunnerText(cfg(14, true), 14)).toBeUndefined();
  });
});

describe('G9 학교 자료를 찾지 못한 선생님 안내', () => {
  it('관리자에게 알리라고 하고 경로는 그대로 보인다', async () => {
    const data = { rosterDriveId: 'd', settings: {} } as never;
    const g = { getItemByPath: async () => undefined } as never;
    const e = await resolveConfiguredFile(g, DEFAULT_CONFIG, data, 'schedule').catch((x) => x as Error);
    const t = friendlyError(e);
    expect((e as { status?: number }).status).toBe(404);
    expect(t).toContain(DATA_FOLDER);
    expect(t).toContain('관리자에게 알려 주세요.');
    expect(t).toContain("'01. 학교 자료' 폴더 읽기 권한 문제입니다.");
  });
});

describe('G10·G11 복사 알림과 MS 계정 낱말', () => {
  it('MS 계정·센스쿨 계정 복사 알림이 같은 모양으로 끝난다', () => {
    const sen = senCopy([{ senAccount: 'a1' }, { senAccount: '' }, { senAccount: 'b2' }] as never)!;
    expect(sen.done).toBe('2명 센스쿨 계정을 복사했습니다(세미콜론(;)으로 구분, 센스쿨 계정 없는 학생 1명 제외).');
    expect(senCopy([{ senAccount: 'a1' }] as never)!.done).toBe('1명 센스쿨 계정을 복사했습니다(세미콜론(;)으로 구분).');
    expect(msCopyDone(3, 2)).toBe('3명 MS 계정을 복사했습니다(세미콜론(;)으로 구분, Teams·Outlook 받는 사람 칸에 붙여 넣기, MS 계정 없는 학생 2명 제외).');
    expect(msCopyDone(3, 0).slice(-2)).toBe(sen.done.slice(-2));
  });
  it('비밀번호 목록 머리글은 MS 계정(로그인 주소)', () => {
    expect(PASSWORD_HEADERS[1]).toBe('MS 계정(로그인 주소)');
  });
});
